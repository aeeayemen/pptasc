"""BYOK Vision AI slide analyzer supporting Gemini and OpenAI-compatible REST APIs."""

from __future__ import annotations

import base64
import json
import re
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any, Literal

import numpy as np
from PIL import Image

from .python_analyzer import crop_rgba_asset
from .schema import ImageAssetSpec, ShapeSpec, SlideSpec, TextBlockSpec

_SYSTEM_PROMPT = """You are a slide layout extraction engine.
Given a presentation slide image, return ONLY valid JSON (no markdown fences) with this exact schema:
{
  "background_hex": "#FFFFFF",
  "shapes": [
    {
      "kind": "round_rect",
      "x": 0.05, "y": 0.2, "w": 0.4, "h": 0.5,
      "fill_hex": "#F8FAFC",
      "border_hex": "#E2E8F0"
    }
  ],
  "images": [
    {
      "label": "logo",
      "x": 0.85, "y": 0.04, "w": 0.1, "h": 0.08
    }
  ],
  "text_blocks": [
    {
      "text": "Slide Title",
      "x": 0.1, "y": 0.05, "w": 0.7, "h": 0.08,
      "is_heading": true,
      "font_size_pt": 24,
      "color_hex": "#1E293B",
      "align": "right"
    }
  ]
}
All coordinates (x, y, w, h) MUST be normalized floats in [0.0, 1.0] relative to image width/height.
Preserve exact Arabic and English text verbatim. Set is_heading=true for headings/titles/card headers, false for body text."""


def _encode_image_base64(image_path: str | Path) -> str:
    return base64.b64encode(Path(image_path).read_bytes()).decode("ascii")


def _strip_json_fences(raw_text: str) -> str:
    text = raw_text.strip()
    match = re.search(r"```(?:json)?\s*([\s\S]*?)\s*```", text)
    if match:
        return match.group(1).strip()
    return text


def _clamp01(val: Any, default: float = 0.0) -> float:
    try:
        return max(0.0, min(1.0, float(val)))
    except (TypeError, ValueError):
        return default


def _normalize_hex(val: Any, default: str | None = "#1E293B") -> str | None:
    if val is None:
        return None
    s = str(val).strip().lstrip("#")
    if len(s) == 6 and all(c in "0123456789abcdefABCDEF" for c in s):
        return f"#{s.upper()}"
    return default


def build_gemini_request(
    image_b64: str,
    model: str,
    api_key: str,
) -> tuple[str, dict[str, str], dict[str, Any]]:
    """Build URL, headers, and JSON body for Gemini generateContent Vision API."""
    chosen_model = (model or "gemini-2.5-flash").strip()
    url = (
        f"https://generativelanguage.googleapis.com/v1beta/models/"
        f"{chosen_model}:generateContent?key={api_key.strip()}"
    )
    headers = {"Content-Type": "application/json"}
    body: dict[str, Any] = {
        "contents": [
            {
                "parts": [
                    {"text": _SYSTEM_PROMPT},
                    {
                        "inline_data": {
                            "mime_type": "image/png",
                            "data": image_b64,
                        }
                    },
                ]
            }
        ],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json",
        },
    }
    return url, headers, body


def build_openai_request(
    image_b64: str,
    model: str,
    api_key: str,
    base_url: str = "",
) -> tuple[str, dict[str, str], dict[str, Any]]:
    """Build URL, headers, and JSON body for OpenAI-compatible Vision chat/completions."""
    base = (base_url or "https://api.openai.com/v1").strip().rstrip("/")
    url = f"{base}/chat/completions"
    chosen_model = (model or "gpt-4o").strip()
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {api_key.strip()}",
    }
    body: dict[str, Any] = {
        "model": chosen_model,
        "temperature": 0.1,
        "response_format": {"type": "json_object"},
        "messages": [
            {"role": "system", "content": _SYSTEM_PROMPT},
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": "Extract all layout, shapes, images, and text from this slide."},
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:image/png;base64,{image_b64}"},
                    },
                ],
            },
        ],
    }
    return url, headers, body


def parse_ai_slide_json(
    raw_text: str,
    slide_index: int,
    image_path: str | Path,
    assets_dir: str | Path,
    provider: str = "ai",
) -> SlideSpec:
    """Parse AI JSON response into SlideSpec and crop any referenced visual assets."""
    cleaned = _strip_json_fences(raw_text)
    data = json.loads(cleaned)
    if not isinstance(data, dict):
        raise ValueError("AI response JSON root must be an object")

    bg_hex = _normalize_hex(data.get("background_hex"), "#FFFFFF") or "#FFFFFF"

    shapes: list[ShapeSpec] = []
    for sh in data.get("shapes", []) or []:
        if not isinstance(sh, dict):
            continue
        kind_raw = str(sh.get("kind", "round_rect")).lower()
        kind: Literal["rect", "round_rect", "line"] = (
            kind_raw if kind_raw in ("rect", "round_rect", "line") else "round_rect"
        )
        shapes.append(
            ShapeSpec(
                kind=kind,
                x=_clamp01(sh.get("x")),
                y=_clamp01(sh.get("y")),
                w=_clamp01(sh.get("w"), 0.1),
                h=_clamp01(sh.get("h"), 0.1),
                fill_hex=_normalize_hex(sh.get("fill_hex"), None),
                border_hex=_normalize_hex(sh.get("border_hex"), None),
            )
        )

    text_blocks: list[TextBlockSpec] = []
    for tb in data.get("text_blocks", []) or []:
        if not isinstance(tb, dict):
            continue
        txt = str(tb.get("text", "")).strip()
        if not txt:
            continue
        align_raw = str(tb.get("align", "right")).lower()
        align: Literal["left", "center", "right"] = (
            align_raw if align_raw in ("left", "center", "right") else "right"
        )
        try:
            pt = max(8.0, min(60.0, float(tb.get("font_size_pt", 14.0))))
        except (TypeError, ValueError):
            pt = 14.0
        text_blocks.append(
            TextBlockSpec(
                text=txt,
                x=_clamp01(tb.get("x")),
                y=_clamp01(tb.get("y")),
                w=_clamp01(tb.get("w"), 0.2),
                h=_clamp01(tb.get("h"), 0.06),
                is_heading=bool(tb.get("is_heading", False)),
                font_size_pt=pt,
                color_hex=_normalize_hex(tb.get("color_hex"), "#1E293B") or "#1E293B",
                align=align,
            )
        )

    images: list[ImageAssetSpec] = []
    raw_images = data.get("images", []) or []
    if raw_images:
        with Image.open(image_path) as pil_im:
            rgb_img = np.array(pil_im.convert("RGB"))
        img_h, img_w, _ = rgb_img.shape
        out_assets_dir = Path(assets_dir)

        for idx, im in enumerate(raw_images, start=1):
            if not isinstance(im, dict):
                continue
            nx = _clamp01(im.get("x"))
            ny = _clamp01(im.get("y"))
            nw = _clamp01(im.get("w"))
            nh = _clamp01(im.get("h"))
            px = int(nx * img_w)
            py = int(ny * img_h)
            pw = int(nw * img_w)
            ph = int(nh * img_h)
            if pw < 10 or ph < 10:
                continue
            out_path = out_assets_dir / f"slide_{slide_index:03d}_ai_asset_{idx:02d}.png"
            crop_rgba_asset(rgb_img, px, py, pw, ph, out_path)
            images.append(
                ImageAssetSpec(
                    image_path=str(out_path),
                    x=nx,
                    y=ny,
                    w=nw,
                    h=nh,
                    label=str(im.get("label", f"asset_{idx}")),
                )
            )

    return SlideSpec(
        slide_index=slide_index,
        background_hex=bg_hex,
        shapes=shapes,
        images=images,
        text_blocks=text_blocks,
        analyzer_used=provider,
    )


def analyze_slide_ai(
    image_path: str | Path,
    slide_index: int,
    assets_dir: str | Path,
    api_key: str,
    provider: str = "gemini",
    model: str = "",
    base_url: str = "",
    timeout: int = 60,
) -> SlideSpec:
    """Analyze a slide using user-supplied Gemini or OpenAI-compatible Vision API key."""
    if not api_key or not api_key.strip():
        raise ValueError("API key is required for AI analyzer")

    image_b64 = _encode_image_base64(image_path)
    prov = provider.strip().lower()

    if prov == "gemini":
        url, headers, body = build_gemini_request(image_b64, model, api_key)
    elif prov in ("openai", "openai-compatible"):
        url, headers, body = build_openai_request(image_b64, model, api_key, base_url)
    else:
        raise ValueError(f"Unsupported AI provider: {provider!r}")

    req = urllib.request.Request(
        url,
        data=json.dumps(body).encode("utf-8"),
        headers=headers,
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            resp_json = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")[:300]
        raise RuntimeError(f"AI API HTTP {exc.code}: {detail}") from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(f"AI API connection error: {exc.reason}") from exc

    if prov == "gemini":
        try:
            raw_text = resp_json["candidates"][0]["content"]["parts"][0]["text"]
        except (KeyError, IndexError, TypeError) as exc:
            raise RuntimeError(f"Unexpected Gemini response structure: {resp_json}") from exc
    else:
        try:
            raw_text = resp_json["choices"][0]["message"]["content"]
        except (KeyError, IndexError, TypeError) as exc:
            raise RuntimeError(f"Unexpected OpenAI response structure: {resp_json}") from exc

    return parse_ai_slide_json(
        raw_text=raw_text,
        slide_index=slide_index,
        image_path=image_path,
        assets_dir=assets_dir,
        provider=prov,
    )
