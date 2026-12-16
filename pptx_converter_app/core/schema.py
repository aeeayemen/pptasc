"""Shared data structures for slide analysis and PPTX reconstruction."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal


@dataclass
class TextBlockSpec:
    """A single editable text box detected on a slide."""

    text: str
    x: float  # Normalized 0..1 from left
    y: float  # Normalized 0..1 from top
    w: float  # Normalized 0..1 width
    h: float  # Normalized 0..1 height
    is_heading: bool = False  # True -> Bold, False -> Regular
    font_size_pt: float = 14.0
    color_hex: str = "#1E293B"
    align: Literal["left", "center", "right"] = "right"


@dataclass
class ShapeSpec:
    """A native PowerPoint shape (card, badge, or divider line)."""

    kind: Literal["rect", "round_rect", "line"] = "round_rect"
    x: float = 0.0
    y: float = 0.0
    w: float = 0.1
    h: float = 0.1
    fill_hex: str | None = "#FFFFFF"
    border_hex: str | None = None
    border_pt: float = 1.0
    corner_radius: float = 0.08


@dataclass
class ImageAssetSpec:
    """A cropped non-text visual asset (logo, icon, illustration)."""

    image_path: str
    x: float
    y: float
    w: float
    h: float
    label: str = "asset"


@dataclass
class SlideSpec:
    """Complete structured representation of a single slide."""

    slide_index: int
    background_hex: str = "#FFFFFF"
    shapes: list[ShapeSpec] = field(default_factory=list)
    images: list[ImageAssetSpec] = field(default_factory=list)
    text_blocks: list[TextBlockSpec] = field(default_factory=list)
    analyzer_used: str = "offline"


@dataclass
class ConversionResult:
    """Summary returned by convert_pptx()."""

    output_path: str
    slide_count: int
    mode_used: str
    font_name: str
    rtl: bool
    warnings: list[str] = field(default_factory=list)
