"""100% offline Python slide analyzer using Windows.Media.Ocr + OpenCV + Pillow."""

from __future__ import annotations

import base64
import json
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Literal

import cv2
import numpy as np
from PIL import Image

from .schema import ImageAssetSpec, ShapeSpec, SlideSpec, TextBlockSpec


@dataclass
class _OcrLine:
    text: str
    x: float
    y: float
    w: float
    h: float


def _rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    r, g, b = (max(0, min(255, int(c))) for c in rgb)
    return f"#{r:02X}{g:02X}{b:02X}"


def _hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    cleaned = hex_color.strip().lstrip("#")
    return (int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


def _has_arabic(text: str) -> bool:
    return any("\u0600" <= ch <= "\u06FF" or "\u0750" <= ch <= "\u077F" for ch in text)


def _run_windows_ocr(image_path: str | Path, lang_tag: str = "ar-SA") -> list[_OcrLine]:
    """Run Windows.Media.Ocr via PowerShell WinRT and return detected lines."""
    abs_path = str(Path(image_path).resolve())
    escaped_path = abs_path.replace("'", "''")
    ps_script = f"""
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType=WindowsRuntime]

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
}})[0]

function Await($WinRtTask, $ResultType) {{
    $netTask = $asTaskGeneric.MakeGenericMethod($ResultType).Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}}

$path = '{escaped_path}'
$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($path)) ([Windows.Storage.StorageFile])
$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])

$lang = [Windows.Globalization.Language]::new('{lang_tag}')
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
if ($null -eq $engine) {{
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
}}
if ($null -eq $engine) {{
    Write-Output '[]'
    exit 0
}}

$result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
$lines = @()
foreach ($line in $result.Lines) {{
    if ($line.Words.Count -eq 0) {{ continue }}
    $minX = [double]::MaxValue
    $minY = [double]::MaxValue
    $maxR = 0.0
    $maxB = 0.0
    foreach ($w in $line.Words) {{
        $r = $w.BoundingRect
        if ($r.X -lt $minX) {{ $minX = $r.X }}
        if ($r.Y -lt $minY) {{ $minY = $r.Y }}
        if (($r.X + $r.Width) -gt $maxR) {{ $maxR = $r.X + $r.Width }}
        if (($r.Y + $r.Height) -gt $maxB) {{ $maxB = $r.Y + $r.Height }}
    }}
    $words = @()
    foreach ($w in $line.Words) {{
        $words += [PSCustomObject]@{{ text = $w.Text; x = $w.BoundingRect.X }}
    }}
    $lines += [PSCustomObject]@{{
        text = $line.Text
        words = @($words)
        x = $minX
        y = $minY
        w = ($maxR - $minX)
        h = ($maxB - $minY)
    }}
}}
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
if ($lines.Count -eq 0) {{
    Write-Output '[]'
}} else {{
    ConvertTo-Json -InputObject @($lines) -Depth 4 -Compress
}}
"""
    encoded = base64.b64encode(ps_script.encode("utf-16le")).decode("ascii")
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
        capture_output=True,
        creationflags=creationflags,
        timeout=45,
    )
    if proc.returncode != 0:
        return []

    raw = proc.stdout.decode("utf-8-sig", errors="replace").strip()
    if not raw:
        return []
    try:
        parsed = json.loads(raw)
    except json.JSONDecodeError:
        return []

    if isinstance(parsed, dict):
        parsed = [parsed]
    if not isinstance(parsed, list):
        return []

    out: list[_OcrLine] = []
    for item in parsed:
        raw_text = str(item.get("text", "")).strip()
        w = float(item.get("w", 0))
        h = float(item.get("h", 0))
        if not raw_text or w <= 2 or h < 6:
            continue
        # Windows.Media.Ocr orders words left-to-right visually; for Arabic lines,
        # sort words right-to-left (-x) to restore logical reading order.
        words = item.get("words")
        if _has_arabic(raw_text) and isinstance(words, list) and len(words) > 1 and all(isinstance(wd, dict) for wd in words):
            sorted_words = sorted(words, key=lambda wd: -float(wd.get("x", 0)))
            text = " ".join(str(wd.get("text", "")).strip() for wd in sorted_words if str(wd.get("text", "")).strip())
        else:
            text = raw_text
        if text:
            out.append(
                _OcrLine(
                    text=text,
                    x=float(item.get("x", 0)),
                    y=float(item.get("y", 0)),
                    w=w,
                    h=h,
                )
            )
    return out


def _detect_background_rgb(rgb_img: np.ndarray) -> tuple[int, int, int]:
    """Detect dominant slide background color from border strips."""
    h, w, _ = rgb_img.shape
    pad_y = max(4, min(20, h // 40))
    pad_x = max(4, min(20, w // 40))
    strips = np.concatenate(
        [
            rgb_img[:pad_y, :, :].reshape(-1, 3),
            rgb_img[-pad_y:, :, :].reshape(-1, 3),
            rgb_img[:, :pad_x, :].reshape(-1, 3),
            rgb_img[:, -pad_x:, :].reshape(-1, 3),
        ],
        axis=0,
    )
    # Quantize to buckets of 8 to find mode robustly
    quant = (strips // 8) * 8 + 4
    vals, counts = np.unique(quant, axis=0, return_counts=True)
    dominant = vals[int(np.argmax(counts))]
    return (int(dominant[0]), int(dominant[1]), int(dominant[2]))


def _iou(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> float:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    x1 = max(ax, bx)
    y1 = max(ay, by)
    x2 = min(ax + aw, bx + bw)
    y2 = min(ay + ah, by + bh)
    inter = max(0, x2 - x1) * max(0, y2 - y1)
    if inter == 0:
        return 0.0
    union = aw * ah + bw * bh - inter
    return inter / max(1, union)


def _detect_cards_and_dividers(
    rgb_img: np.ndarray,
    bg_rgb: tuple[int, int, int],
) -> tuple[list[ShapeSpec], list[tuple[int, int, int, int]]]:
    """Detect container cards/rectangles and thin divider lines."""
    img_h, img_w, _ = rgb_img.shape
    bg_arr = np.array(bg_rgb, dtype=np.float32)
    diff = np.linalg.norm(rgb_img.astype(np.float32) - bg_arr, axis=2)
    non_bg = (diff > 16).astype(np.uint8) * 255

    # Close small gaps inside cards
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5))
    closed = cv2.morphologyEx(non_bg, cv2.MORPH_CLOSE, kernel)

    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    # Also detect bordered cards via Canny edges
    gray = cv2.cvtColor(rgb_img, cv2.COLOR_RGB2GRAY)
    edges = cv2.Canny(gray, 40, 120)
    edges = cv2.dilate(edges, cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3)), iterations=1)
    edge_contours, _ = cv2.findContours(edges, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)

    card_boxes: list[tuple[int, int, int, int]] = []
    shapes: list[ShapeSpec] = []

    for cnt in list(contours) + list(edge_contours):
        x, y, w, h = cv2.boundingRect(cnt)
        if w < 0.12 * img_w or h < 0.08 * img_h:
            continue
        if w > 0.94 * img_w and h > 0.90 * img_h:
            continue
        area = cv2.contourArea(cnt)
        rect_area = w * h
        if rect_area <= 0 or (area / rect_area) < 0.78:
            continue

        box = (x, y, w, h)
        if any(_iou(box, prev) > 0.40 for prev in card_boxes):
            continue
        if len(card_boxes) >= 15:
            break

        # Sample interior fill color (quantized mode in inner 70% of box)
        ix1 = x + max(4, w // 7)
        ix2 = x + w - max(4, w // 7)
        iy1 = y + max(4, h // 7)
        iy2 = y + h - max(4, h // 7)
        if ix2 <= ix1 or iy2 <= iy1:
            continue
        patch = rgb_img[iy1:iy2, ix1:ix2].reshape(-1, 3)
        quant = (patch // 8) * 8 + 4
        vals, counts = np.unique(quant, axis=0, return_counts=True)
        fill_rgb = tuple(int(c) for c in vals[int(np.argmax(counts))])
        fill_dist = float(np.linalg.norm(np.array(fill_rgb, dtype=np.float32) - bg_arr))

        # Check if box has a distinct fill or visible border
        if fill_dist < 12.0:
            # Skip if it looks just like background without a strong border
            border_mean = float(np.mean(edges[y : y + h, x : x + w]))
            if border_mean < 12.0:
                continue

        card_boxes.append(box)
        shapes.append(
            ShapeSpec(
                kind="round_rect",
                x=x / img_w,
                y=y / img_h,
                w=w / img_w,
                h=h / img_h,
                fill_hex=_rgb_to_hex(fill_rgb),
                border_hex=None,
                corner_radius=0.06,
            )
        )

    # Detect thin horizontal & vertical divider lines
    horiz_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, img_w // 12), 1))
    vert_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(40, img_h // 10)))

    divider_boxes: list[tuple[int, int, int, int]] = []
    for morph_kernel, is_horiz in ((horiz_kernel, True), (vert_kernel, False)):
        mask = cv2.morphologyEx(non_bg, cv2.MORPH_OPEN, morph_kernel)
        d_cnts, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        for cnt in d_cnts:
            if len(divider_boxes) >= 12:
                break
            x, y, w, h = cv2.boundingRect(cnt)
            if is_horiz and (h > 6 or w < 0.15 * img_w):
                continue
            if (not is_horiz) and (w > 6 or h < 0.15 * img_h):
                continue
            patch = rgb_img[y : y + h, x : x + w].reshape(-1, 3)
            if len(patch) == 0:
                continue
            med = np.median(patch, axis=0)
            line_hex = _rgb_to_hex((int(med[0]), int(med[1]), int(med[2])))
            divider_boxes.append((x, y, w, h))
            shapes.append(
                ShapeSpec(
                    kind="rect",
                    x=x / img_w,
                    y=y / img_h,
                    w=max(1, w) / img_w,
                    h=max(1, h) / img_h,
                    fill_hex=line_hex,
                    border_hex=None,
                )
            )

    return shapes, card_boxes + divider_boxes


def _enclosing_card(
    line: _OcrLine,
    card_boxes: list[tuple[int, int, int, int]],
) -> int:
    """Return index of smallest enclosing card box, or -1 if none."""
    cx = line.x + line.w / 2.0
    cy = line.y + line.h / 2.0
    best_idx = -1
    best_area = float("inf")
    for idx, (bx, by, bw, bh) in enumerate(card_boxes):
        if bx <= cx <= bx + bw and by <= cy <= by + bh:
            area = bw * bh
            if area < best_area:
                best_area = area
                best_idx = idx
    return best_idx


def _sample_text_color_hex(
    rgb_img: np.ndarray,
    x: int,
    y: int,
    w: int,
    h: int,
) -> str:
    """Sample foreground text color contrasting with the local perimeter background."""
    img_h, img_w, _ = rgb_img.shape
    x1 = max(0, x - 3)
    y1 = max(0, y - 3)
    x2 = min(img_w, x + w + 3)
    y2 = min(img_h, y + h + 3)
    patch = rgb_img[y1:y2, x1:x2]
    if patch.size == 0:
        return "#1E293B"

    border_pixels = np.concatenate(
        [
            patch[0, :, :],
            patch[-1, :, :],
            patch[:, 0, :],
            patch[:, -1, :],
        ],
        axis=0,
    )
    local_bg = np.median(border_pixels, axis=0).astype(np.float32)

    inner = rgb_img[max(0, y) : min(img_h, y + h), max(0, x) : min(img_w, x + w)]
    if inner.size == 0:
        return "#1E293B"

    flat = inner.reshape(-1, 3).astype(np.float32)
    dists = np.linalg.norm(flat - local_bg, axis=1)
    max_d = float(np.max(dists))
    if max_d < 20.0:
        return "#1E293B"

    thresh = max(20.0, float(np.percentile(dists, 85)))
    fg = flat[dists >= thresh]
    if len(fg) == 0:
        fg = flat[dists >= max_d * 0.6]
    med = np.median(fg, axis=0)
    return _rgb_to_hex((int(med[0]), int(med[1]), int(med[2])))


def _group_ocr_lines(
    lines: list[_OcrLine],
    card_boxes: list[tuple[int, int, int, int]],
    img_w: int,
    img_h: int,
) -> list[list[_OcrLine]]:
    """Group OCR lines into logical paragraph/heading blocks."""
    if not lines:
        return []

    sorted_lines = sorted(lines, key=lambda ln: (ln.y, -ln.x))
    groups: list[list[_OcrLine]] = []
    group_cards: list[int] = []

    for ln in sorted_lines:
        ln_card = _enclosing_card(ln, card_boxes)
        placed = False
        for idx, grp in enumerate(groups):
            if group_cards[idx] != ln_card:
                continue
            last = grp[-1]
            dy = ln.y - (last.y + last.h)
            max_h = max(ln.h, last.h)
            min_h = min(ln.h, last.h)
            if dy > 0.85 * max_h or dy < -0.35 * min_h:
                continue
            # Require similar font height
            if abs(ln.h - last.h) / max(1.0, max_h) > 0.30:
                continue
            # Require horizontal alignment or overlap
            x_overlap = min(ln.x + ln.w, last.x + last.w) - max(ln.x, last.x)
            right_aligned = abs((ln.x + ln.w) - (last.x + last.w)) <= 0.04 * img_w
            center_aligned = abs((ln.x + ln.w / 2) - (last.x + last.w / 2)) <= 0.04 * img_w
            if x_overlap > 0 or right_aligned or center_aligned:
                grp.append(ln)
                placed = True
                break
        if not placed:
            groups.append([ln])
            group_cards.append(ln_card)

    return groups


def crop_rgba_asset(
    rgb_img: np.ndarray,
    x: int,
    y: int,
    w: int,
    h: int,
    out_path: str | Path,
    fallback_bg_rgb: tuple[int, int, int] = (255, 255, 255),
) -> str:
    """Crop a region from rgb_img and make its local background transparent RGBA."""
    img_h, img_w, _ = rgb_img.shape
    px1 = max(0, x - 2)
    py1 = max(0, y - 2)
    px2 = min(img_w, x + w + 2)
    py2 = min(img_h, y + h + 2)

    crop = rgb_img[py1:py2, px1:px2]
    if crop.size == 0:
        raise ValueError("Empty crop region")

    # Estimate local background from 2px border of crop
    border = np.concatenate(
        [crop[0, :, :], crop[-1, :, :], crop[:, 0, :], crop[:, -1, :]],
        axis=0,
    )
    local_bg = np.median(border, axis=0).astype(np.float32) if len(border) else np.array(fallback_bg_rgb, dtype=np.float32)

    dist = np.linalg.norm(crop.astype(np.float32) - local_bg, axis=2)
    # Smooth alpha feathering between dist 16 and 36
    alpha = np.clip((dist - 16.0) / 20.0, 0.0, 1.0) * 255.0
    rgba = np.dstack([crop, alpha.astype(np.uint8)])

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    Image.fromarray(rgba, mode="RGBA").save(out, format="PNG")
    return str(out)


def _extract_non_text_assets(
    rgb_img: np.ndarray,
    bg_rgb: tuple[int, int, int],
    shapes: list[ShapeSpec],
    ocr_lines: list[_OcrLine],
    assets_dir: Path,
    slide_index: int,
) -> list[ImageAssetSpec]:
    """Find non-text visual regions (logos, icons, illustrations) and crop as RGBA PNGs."""
    img_h, img_w, _ = rgb_img.shape
    bg_arr = np.array(bg_rgb, dtype=np.float32)

    # Start with pixels distinct from slide background
    fg_mask = (np.linalg.norm(rgb_img.astype(np.float32) - bg_arr, axis=2) > 22).astype(np.uint8)

    # Mask out card fills (so card backgrounds aren't cropped as images)
    for sh in shapes:
        if sh.kind == "round_rect" and sh.fill_hex:
            sx1 = max(0, int(sh.x * img_w))
            sy1 = max(0, int(sh.y * img_h))
            sx2 = min(img_w, int((sh.x + sh.w) * img_w))
            sy2 = min(img_h, int((sh.y + sh.h) * img_h))
            fill_arr = np.array(_hex_to_rgb(sh.fill_hex), dtype=np.float32)
            sub = rgb_img[sy1:sy2, sx1:sx2].astype(np.float32)
            card_bg_mask = np.linalg.norm(sub - fill_arr, axis=2) <= 22
            fg_mask[sy1:sy2, sx1:sx2][card_bg_mask] = 0
        elif sh.kind == "rect":
            # Mask out thin divider lines
            sx1 = max(0, int(sh.x * img_w) - 2)
            sy1 = max(0, int(sh.y * img_h) - 2)
            sx2 = min(img_w, int((sh.x + sh.w) * img_w) + 2)
            sy2 = min(img_h, int((sh.y + sh.h) * img_h) + 2)
            fg_mask[sy1:sy2, sx1:sx2] = 0

    # Mask out all OCR text lines (with small padding)
    for ln in ocr_lines:
        tx1 = max(0, int(ln.x) - 5)
        ty1 = max(0, int(ln.y) - 4)
        tx2 = min(img_w, int(ln.x + ln.w) + 5)
        ty2 = min(img_h, int(ln.y + ln.h) + 4)
        fg_mask[ty1:ty2, tx1:tx2] = 0

    # Group nearby icon/illustration parts
    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (11, 11))
    grouped = cv2.dilate(fg_mask, kernel, iterations=1)
    num_labels, _labels, stats, _centroids = cv2.connectedComponentsWithStats(grouped, connectivity=8)

    assets: list[ImageAssetSpec] = []
    asset_idx = 0
    for lbl in range(1, num_labels):
        x = int(stats[lbl, cv2.CC_STAT_LEFT])
        y = int(stats[lbl, cv2.CC_STAT_TOP])
        w = int(stats[lbl, cv2.CC_STAT_WIDTH])
        h = int(stats[lbl, cv2.CC_STAT_HEIGHT])

        if w < 18 or h < 18:
            continue
        if w > 0.88 * img_w and h > 0.88 * img_h:
            continue

        # Ensure actual non-zero foreground pixels exist (not just dilation halo)
        density = float(np.mean(fg_mask[y : y + h, x : x + w]))
        if density < 0.04:
            continue

        asset_idx += 1
        out_file = assets_dir / f"slide_{slide_index:03d}_asset_{asset_idx:02d}.png"
        crop_rgba_asset(rgb_img, x, y, w, h, out_file, fallback_bg_rgb=bg_rgb)
        assets.append(
            ImageAssetSpec(
                image_path=str(out_file),
                x=x / img_w,
                y=y / img_h,
                w=w / img_w,
                h=h / img_h,
                label=f"asset_{asset_idx}",
            )
        )

    return assets


def analyze_slide_offline(
    image_path: str | Path,
    slide_index: int,
    assets_dir: str | Path,
    width_emu: int = 12192000,
    height_emu: int = 6858000,
) -> SlideSpec:
    """Analyze a slide image 100% offline using Windows OCR + OpenCV."""
    img_path = Path(image_path)
    with Image.open(img_path) as pil_im:
        rgb_img = np.array(pil_im.convert("RGB"))

    img_h, img_w, _ = rgb_img.shape
    slide_h_pt = (height_emu / 914400.0) * 72.0

    bg_rgb = _detect_background_rgb(rgb_img)
    bg_hex = _rgb_to_hex(bg_rgb)

    shapes, card_and_div_boxes = _detect_cards_and_dividers(rgb_img, bg_rgb)
    card_boxes = [b for b, s in zip(card_and_div_boxes, shapes) if s.kind == "round_rect"]

    ocr_lines = _run_windows_ocr(img_path, lang_tag="ar-SA")
    groups = _group_ocr_lines(ocr_lines, card_boxes, img_w, img_h)

    line_heights = [ln.h for ln in ocr_lines] or [24.0]
    median_h = float(np.median(line_heights))

    text_blocks: list[TextBlockSpec] = []
    for grp in groups:
        x1 = min(ln.x for ln in grp)
        y1 = min(ln.y for ln in grp)
        x2 = max(ln.x + ln.w for ln in grp)
        y2 = max(ln.y + ln.h for ln in grp)
        bw = max(4.0, x2 - x1)
        bh = max(4.0, y2 - y1)

        avg_line_h = float(np.mean([ln.h for ln in grp]))
        joined_text = "\n".join(ln.text for ln in grp)

        # Classify heading (Bold) vs body (Regular)
        in_top_header = (y1 / img_h) < 0.16
        is_heading = (
            avg_line_h >= 1.16 * median_h
            or (in_top_header and avg_line_h >= 1.02 * median_h)
            or (len(grp) == 1 and len(joined_text) <= 45 and avg_line_h >= 1.08 * median_h)
        )

        font_size_pt = round(
            max(8.0, min(54.0, (avg_line_h / max(1, img_h)) * slide_h_pt * 0.85)),
            1,
        )
        color_hex = _sample_text_color_hex(
            rgb_img, int(x1), int(y1), int(bw), int(bh)
        )

        # Infer alignment
        center_x = (x1 + x2) / 2.0
        card_idx = _enclosing_card(grp[0], card_boxes)
        align: Literal["left", "center", "right"] = "right"
        if card_idx >= 0:
            bx, _by, card_w, _bh = card_boxes[card_idx]
            card_cx = bx + card_w / 2.0
            if abs(center_x - card_cx) <= 0.08 * card_w:
                align = "center"
            elif not _has_arabic(joined_text) and (x1 - bx) < (bx + card_w - x2):
                align = "left"
        else:
            if abs(center_x - img_w / 2.0) <= 0.06 * img_w:
                align = "center"
            elif not _has_arabic(joined_text) and x1 < (img_w - x2) * 0.7:
                align = "left"

        # Slight horizontal padding so PPTX text doesn't wrap prematurely
        pad_x = min(0.015, 12.0 / max(1, img_w))
        norm_x = max(0.0, (x1 / img_w) - pad_x / 2.0)
        norm_w = min(1.0 - norm_x, (bw / img_w) + pad_x)

        text_blocks.append(
            TextBlockSpec(
                text=joined_text,
                x=norm_x,
                y=max(0.0, y1 / img_h),
                w=norm_w,
                h=min(1.0, (bh / img_h) * 1.12),
                is_heading=is_heading,
                font_size_pt=font_size_pt,
                color_hex=color_hex,
                align=align,
            )
        )

    assets = _extract_non_text_assets(
        rgb_img=rgb_img,
        bg_rgb=bg_rgb,
        shapes=shapes,
        ocr_lines=ocr_lines,
        assets_dir=Path(assets_dir),
        slide_index=slide_index,
    )

    return SlideSpec(
        slide_index=slide_index,
        background_hex=bg_hex,
        shapes=shapes,
        images=assets,
        text_blocks=text_blocks,
        analyzer_used="offline",
    )
