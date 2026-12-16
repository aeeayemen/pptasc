"""End-to-end conversion pipeline orchestrating extraction, analysis, and PPTX build."""

from __future__ import annotations

import tempfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

from .ai_analyzer import analyze_slide_ai
from .config import AppConfig
from .extractor import extract_pptx_slides
from .pptx_builder import build_editable_pptx
from .python_analyzer import analyze_slide_offline
from .schema import ConversionResult, SlideSpec


def _is_cancelled(cancel_flag: Any) -> bool:
    if cancel_flag is None:
        return False
    if callable(cancel_flag):
        return bool(cancel_flag())
    is_set = getattr(cancel_flag, "is_set", None)
    if callable(is_set):
        return bool(is_set())
    return bool(cancel_flag)


def _report(progress_cb: Callable[[float, str], None] | None, pct: float, msg: str) -> None:
    if progress_cb is not None:
        progress_cb(pct, msg)


def convert_pptx(
    input_path: str | Path,
    output_path: str | Path,
    config: AppConfig,
    progress_cb: Callable[[float, str], None] | None = None,
    cancel_flag: Any = None,
) -> ConversionResult:
    """Convert an image-based PPTX into an editable PPTX using offline Python or BYOK AI."""
    src = Path(input_path)
    if not src.exists():
        raise FileNotFoundError(f"Input file not found: {src}")

    dst = Path(output_path)
    has_key = bool(config.api_key and config.api_key.strip())
    req_mode = (config.mode or "auto").strip().lower()
    use_ai = has_key and req_mode != "offline"

    if use_ai:
        if req_mode in ("gemini", "openai"):
            ai_provider = req_mode
        else:
            ai_provider = (config.ai_provider or "gemini").strip().lower()
        mode_label = f"ai:{ai_provider}"
    else:
        ai_provider = ""
        mode_label = "offline"

    warnings: list[str] = []

    with tempfile.TemporaryDirectory(prefix="pptx_conv_") as tmp_dir:
        work_dir = Path(tmp_dir)
        assets_dir = work_dir / "assets"
        assets_dir.mkdir(parents=True, exist_ok=True)

        _report(progress_cb, 5.0, "جاري استخراج الشرائح من العرض التقديمي...")
        if _is_cancelled(cancel_flag):
            raise InterruptedError("Conversion cancelled by user")

        width_emu, height_emu, slide_images = extract_pptx_slides(src, work_dir)
        total = len(slide_images)
        if total == 0:
            raise ValueError("No slides found in input PPTX")

        slide_specs: list[SlideSpec] = []
        for idx, img_path in enumerate(slide_images, start=1):
            if _is_cancelled(cancel_flag):
                raise InterruptedError("Conversion cancelled by user")

            pct = 10.0 + (75.0 * (idx - 1) / total)
            _report(progress_cb, pct, f"تحليل الشريحة {idx} من {total}...")

            if use_ai:
                try:
                    spec = analyze_slide_ai(
                        image_path=img_path,
                        slide_index=idx,
                        assets_dir=assets_dir,
                        api_key=config.api_key,
                        provider=ai_provider,
                        model=config.ai_model,
                        base_url=config.ai_base_url,
                    )
                except Exception as exc:
                    if not config.fallback_to_offline:
                        raise
                    warn_msg = f"Slide {idx} AI failed ({exc}); fell back to offline Python."
                    warnings.append(warn_msg)
                    _report(progress_cb, pct, f"تعذر AI للشريحة {idx}، تم التبديل للتحليل المحلي...")
                    spec = analyze_slide_offline(
                        image_path=img_path,
                        slide_index=idx,
                        assets_dir=assets_dir,
                        width_emu=width_emu,
                        height_emu=height_emu,
                    )
            else:
                spec = analyze_slide_offline(
                    image_path=img_path,
                    slide_index=idx,
                    assets_dir=assets_dir,
                    width_emu=width_emu,
                    height_emu=height_emu,
                )
            slide_specs.append(spec)

        if _is_cancelled(cancel_flag):
            raise InterruptedError("Conversion cancelled by user")

        _report(progress_cb, 90.0, "جاري بناء ملف PowerPoint القابل للتعديل...")
        built_path = build_editable_pptx(
            slide_specs=slide_specs,
            width_emu=width_emu,
            height_emu=height_emu,
            output_path=dst,
            font_name=config.font_name,
            rtl=config.rtl,
        )

        _report(progress_cb, 100.0, "اكتمل التحويل بنجاح!")
        return ConversionResult(
            output_path=built_path,
            slide_count=len(slide_specs),
            mode_used=mode_label,
            font_name=config.font_name,
            rtl=config.rtl,
            warnings=warnings,
        )
