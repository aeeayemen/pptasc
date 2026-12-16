"""Application configuration persistence and Windows font discovery."""

from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass
from pathlib import Path

DEFAULT_CONFIG_PATH = Path(__file__).resolve().parent.parent / "config.json"

_FONT_SUFFIX_RE = re.compile(
    r"\s*\((?:TrueType|OpenType|All res|VGA res|8514 res|Type 1)\)\s*$",
    re.IGNORECASE,
)
_STYLE_SUFFIX_RE = re.compile(
    r"\s+(?:Regular|Bold|Italic|Bold Italic|Light|SemiBold|Semibold|Medium|"
    r"Black|Thin|ExtraBold|ExtraLight|Heavy|Condensed|Narrow|Oblique)\s*$",
    re.IGNORECASE,
)


@dataclass
class AppConfig:
    """Persistent settings for the PPTX Editable Converter."""

    font_name: str = "Arial"
    rtl: bool = True
    mode: str = "auto"  # "auto" | "offline" | "gemini" | "openai"
    api_key: str = ""
    ai_provider: str = "gemini"  # "gemini" | "openai"
    ai_model: str = "gemini-2.5-flash"
    ai_base_url: str = ""
    fallback_to_offline: bool = True
    last_input_path: str = ""
    last_output_path: str = ""


def load_config(path: str | Path | None = None) -> AppConfig:
    """Load AppConfig from JSON file, returning defaults if missing or invalid."""
    cfg_path = Path(path) if path else DEFAULT_CONFIG_PATH
    if not cfg_path.exists():
        return AppConfig(font_name=_pick_default_font())
    try:
        raw = json.loads(cfg_path.read_text(encoding="utf-8"))
        if not isinstance(raw, dict):
            return AppConfig(font_name=_pick_default_font())
        valid_fields = {f for f in AppConfig.__dataclass_fields__}
        filtered = {k: v for k, v in raw.items() if k in valid_fields}
        cfg = AppConfig(**filtered)
        if not cfg.font_name:
            cfg.font_name = _pick_default_font()
        return cfg
    except Exception:
        return AppConfig(font_name=_pick_default_font())


def save_config(config: AppConfig, path: str | Path | None = None) -> Path:
    """Save AppConfig to JSON file and return the written path."""
    cfg_path = Path(path) if path else DEFAULT_CONFIG_PATH
    cfg_path.parent.mkdir(parents=True, exist_ok=True)
    cfg_path.write_text(
        json.dumps(asdict(config), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return cfg_path


def _clean_font_display_name(raw_name: str) -> list[str]:
    """Normalize a Windows Registry font value name into family name(s)."""
    cleaned = _FONT_SUFFIX_RE.sub("", raw_name).strip()
    if not cleaned:
        return []
    parts = [p.strip() for p in cleaned.split("&") if p.strip()]
    families: list[str] = []
    for part in parts:
        # Strip trailing style words repeatedly (e.g. "Cairo Bold Italic" -> "Cairo")
        family = part
        for _ in range(3):
            stripped = _STYLE_SUFFIX_RE.sub("", family).strip()
            if stripped == family or not stripped:
                break
            family = stripped
        if family:
            families.append(family)
    return families


def list_windows_fonts() -> list[str]:
    """Return sorted, deduplicated font family names installed in Windows Registry."""
    fonts: set[str] = set()
    try:
        import winreg  # Windows-only stdlib module

        reg_locations = [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        ]
        for hive, subkey in reg_locations:
            try:
                with winreg.OpenKey(hive, subkey) as key:
                    idx = 0
                    while True:
                        try:
                            name, _val, _typ = winreg.EnumValue(key, idx)
                            idx += 1
                            for fam in _clean_font_display_name(str(name)):
                                fonts.add(fam)
                        except OSError:
                            break
            except OSError:
                continue
    except ImportError:
        pass

    if not fonts:
        fonts.update(["Arial", "Segoe UI", "Tahoma", "Calibri", "Times New Roman"])

    return sorted(fonts, key=lambda s: s.casefold())


def _pick_default_font() -> str:
    """Pick a sensible default font available on the machine."""
    installed = list_windows_fonts()
    lower_map = {f.casefold(): f for f in installed}
    for candidate in ("cairo", "segoe ui", "arial", "tahoma"):
        if candidate in lower_map:
            return lower_map[candidate]
    return installed[0] if installed else "Arial"
