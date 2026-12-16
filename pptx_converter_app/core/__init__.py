"""Core backend package for PPTX Editable Converter."""

from .config import AppConfig, list_windows_fonts, load_config, save_config
from .extractor import extract_pptx_slides
from .pipeline import convert_pptx
from .pptx_builder import build_editable_pptx
from .schema import (
    ConversionResult,
    ImageAssetSpec,
    ShapeSpec,
    SlideSpec,
    TextBlockSpec,
)

__all__ = [
    "AppConfig",
    "ConversionResult",
    "ImageAssetSpec",
    "ShapeSpec",
    "SlideSpec",
    "TextBlockSpec",
    "build_editable_pptx",
    "convert_pptx",
    "extract_pptx_slides",
    "list_windows_fonts",
    "load_config",
    "save_config",
]
