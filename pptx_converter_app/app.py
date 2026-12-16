"""Windows Desktop GUI for PPTX Editable Converter (3-Step Wizard, AR/EN, Dark/Light, Tour)."""

from __future__ import annotations

import json
import os
import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

# Ensure local package imports work regardless of current working directory
APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

from core import (  # noqa: E402
    AppConfig,
    ConversionResult,
    convert_pptx,
    list_windows_fonts,
    load_config,
    save_config,
)

try:
    from PIL import Image, ImageDraw, ImageFont, ImageTk  # type: ignore

    HAS_PIL = True
except Exception:
    Image = None
    ImageDraw = None
    ImageFont = None
    ImageTk = None
    HAS_PIL = False

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD  # type: ignore

    HAS_DND = True
except Exception:
    DND_FILES = None
    TkinterDnD = None
    HAS_DND = False


UI_SETTINGS_PATH = APP_DIR / "ui_settings.json"

THEMES: dict[str, dict[str, str]] = {
    "light": {
        "BG": "#F4F6F8",
        "CARD_BG": "#FFFFFF",
        "BORDER": "#D8DEE6",
        "HEADER_BG": "#1C232B",
        "HEADER_SUB": "#A3B0C0",
        "HEADER_BTN_BG": "#2A3441",
        "HEADER_BTN_FG": "#E6EDF3",
        "TEXT": "#1C232B",
        "TEXT_SEC": "#5B6573",
        "MUTED": "#5B6573",
        "ACCENT": "#0F6CBD",
        "ACCENT_HOVER": "#0C5AA0",
        "SUCCESS": "#107C41",
        "SUCCESS_BG": "#EBF5EE",
        "SUCCESS_FG": "#107C41",
        "INFO_BG": "#EAF3FB",
        "INFO_FG": "#0C5AA0",
        "DANGER": "#C42B1C",
        "DANGER_HOVER": "#A42216",
        "DROP_BG": "#F8FAFC",
        "DROP_HOVER": "#EAF3FB",
        "DROP_BORDER": "#C2CBD6",
        "DROP_BORDER_ACTIVE": "#0F6CBD",
        "INPUT_BG": "#FFFFFF",
        "SEC_BTN_BG": "#F1F4F7",
        "SEC_BTN_HOVER": "#E2E8F0",
        "LOG_BG": "#1C232B",
        "LOG_FG": "#E6ECF2",
        "BADGE_BG": "#F1F4F7",
        "STEP_IDLE_BG": "#E2E8F0",
    },
    "dark": {
        "BG": "#11161D",
        "CARD_BG": "#1B222C",
        "BORDER": "#2A3441",
        "HEADER_BG": "#0D1117",
        "HEADER_SUB": "#9BA6B2",
        "HEADER_BTN_BG": "#212936",
        "HEADER_BTN_FG": "#E6EDF3",
        "TEXT": "#E6EDF3",
        "TEXT_SEC": "#9BA6B2",
        "MUTED": "#9BA6B2",
        "ACCENT": "#2F81F7",
        "ACCENT_HOVER": "#1F6FEB",
        "SUCCESS": "#2EA043",
        "SUCCESS_BG": "#132E1C",
        "SUCCESS_FG": "#3FB950",
        "INFO_BG": "#162A45",
        "INFO_FG": "#58A6FF",
        "DANGER": "#DA3633",
        "DANGER_HOVER": "#B62324",
        "DROP_BG": "#151B23",
        "DROP_HOVER": "#1C2736",
        "DROP_BORDER": "#30363D",
        "DROP_BORDER_ACTIVE": "#2F81F7",
        "INPUT_BG": "#0D1117",
        "SEC_BTN_BG": "#252E3A",
        "SEC_BTN_HOVER": "#303B4A",
        "LOG_BG": "#0D1117",
        "LOG_FG": "#E6EDF3",
        "BADGE_BG": "#252E3A",
        "STEP_IDLE_BG": "#2A3441",
    },
}

TRANSLATIONS: dict[str, dict[str, str]] = {
    "ar": {
        "win_title": "محول العروض التقديمية القابلة للتعديل | PPTX Editable Converter",
        "header_title": "محول العروض التقديمية إلى شرائح قابلة للتعديل",
        "header_sub": "يعمل محلياً بدون إنترنت أو عبر مفتاح ذكاء اصطناعي اختياري",
        "pill_offline": "الوضع المحلي",
        "pill_ai": "BYOK AI",
        "lang_btn": "EN",
        "theme_to_dark": "داكن",
        "theme_to_light": "فاتح",
        "tour_btn": "جولة تعريفية",
        "step_1": "اختيار العرض التقديمي",
        "step_2": "إعدادات الخط والذكاء الاصطناعي",
        "step_3": "التحويل والنتيجة",
        "s1_card_title": "الخطوة 1 — اختيار العرض التقديمي",
        "s1_badge": "PPTX → Editable",
        "drop_title_selected": "الملف المحدد: {name}",
        "drop_sub_selected": "انقر هنا أو اسحب ملف pptx آخر لتغيير الملف",
        "drop_title_dnd": "اسحب وأفلت ملف العرض التقديمي هنا، أو انقر للاختيار",
        "drop_title_click": "انقر هنا لاختيار ملف عرض تقديمي",
        "drop_sub": "يدعم ملفات PowerPoint بصيغة pptx",
        "lbl_input": "ملف الإدخال",
        "lbl_output": "ملف المخرجات",
        "btn_browse_pptx": "اختيار عرض تقديمي",
        "btn_change_out": "تغيير المسار",
        "s1_note": "يتم حفظ العرض القابل للتعديل تلقائياً بجانب الملف الأصلي بصيغة editable",
        "s2_typo_title": "الخط والاتجاه",
        "s2_font_prompt": "اختر خط ويندوز أو اكتب اسم أي خط مخصص",
        "s2_rtl_check": "اتجاه النص من اليمين لليسار RTL",
        "s2_typo_badge": "العناوين عريض Bold  |  النصوص عادي Regular",
        "s2_ai_title": "محرك التحليل الاختياري",
        "lbl_mode": "الوضع",
        "lbl_apikey": "مفتاح API",
        "lbl_model": "النموذج",
        "btn_show": "إظهار",
        "btn_hide": "إخفاء",
        "chk_fallback": "رجوع للمحلي عند فشل AI",
        "s2_ai_note": "اترك المفتاح فارغاً للعمل في الوضع المحلي بدون إنترنت",
        "s3_sum_title": "ملخص الإعدادات المختارة",
        "s3_run_title": "التنفيذ والنتيجة",
        "btn_cancel": "إلغاء",
        "btn_hide_log": "إخفاء السجل",
        "btn_show_log": "إظهار السجل",
        "btn_open_file": "فتح الملف الناتج",
        "btn_open_folder": "فتح مجلد المخرجات",
        "btn_prev": "السابق",
        "btn_next": "التالي",
        "btn_convert": "تحويل العرض",
        "btn_reconvert": "إعادة تحويل العرض",
        "status_ready": "جاهز للتحويل",
        "status_cancelling": "جاري الإلغاء",
        "status_cancelled": "تم إلغاء التحويل",
        "status_error": "حدث خطأ أثناء التحويل",
        "status_done": "تم التحويل بنجاح ({count} شرائح) — {mode}",
        "dlg_missing_title": "ملف غير موجود",
        "dlg_missing_msg": "يرجى اختيار ملف عرض تقديمي بصيغة pptx صالح أولاً",
        "dlg_bad_ext_title": "ملف غير مدعوم",
        "dlg_bad_ext_msg": "يرجى اختيار ملف عرض تقديمي بصيغة pptx",
        "dlg_done_title": "تم التحويل بنجاح",
        "dlg_done_msg": "تم إنشاء العرض القابل للتعديل ({count} شرائح):\n{path}",
        "dlg_err_title": "خطأ في التحويل",
        "sum_file": "الملف: {inp}  ←  {out}",
        "sum_typo": "الخط: {font}  •  الاتجاه: {rtl}",
        "sum_mode": "محرك التحليل: {mode}",
        "rtl_on": "مفعّل RTL",
        "rtl_off": "معطّل LTR",
        "mode_auto": "تلقائي: محلي بدون إنترنت عند ترك المفتاح فارغاً",
        "mode_offline": "الوضع المحلي (بدون إنترنت)",
        "mode_gemini": "Gemini API",
        "mode_openai": "OpenAI-Compatible",
        "tour_title": "جولة تعريفية سريعة",
        "tour_dont_show": "عدم الإظهار مجدداً",
        "tour_skip": "تخطي",
        "tour_finish": "إنهاء",
        "tour_1_t": "1. اختيار العرض التقديمي",
        "tour_1_b": "اسحب وأفلت ملف العرض التقديمي (PPTX) أو انقر لاختياره. يتم تحديد مسار الحفظ تلقائياً بجانب الملف الأصلي.",
        "tour_2_t": "2. الخطوط والمحرك الاختياري",
        "tour_2_b": "اختر أي خط مثبت على ويندوز أو اكتب اسم خط مخصص مع دعم الاتجاه من اليمين لليسار. اترك مفتاح الربط فارغاً للعمل في الوضع المحلي بدون إنترنت، أو أضف مفتاح Gemini أو OpenAI اختيارياً.",
        "tour_3_t": "3. التحويل والنتيجة",
        "tour_3_b": "تابع التقدم المباشر لكل شريحة، ويمكنك الإلغاء في أي وقت، ثم افتح الملف القابل للتعديل أو مجلد المخرجات مباشرة.",
        "tour_4_t": "4. اللغة والمظهر",
        "tour_4_b": "بدّل بين العربية والإنجليزية، أو بين المظهر الفاتح والداكن في أي وقت من الشريط العلوي.",
    },
    "en": {
        "win_title": "PPTX Editable Converter | Studio",
        "header_title": "PPTX Editable Presentation Converter",
        "header_sub": "Works offline without internet or with an optional AI key",
        "pill_offline": "Local Offline",
        "pill_ai": "BYOK AI",
        "lang_btn": "عربي",
        "theme_to_dark": "Dark",
        "theme_to_light": "Light",
        "tour_btn": "Tour Guide",
        "step_1": "Select Presentation",
        "step_2": "Font & AI Settings",
        "step_3": "Convert & Result",
        "s1_card_title": "Step 1 — Select Presentation",
        "s1_badge": "PPTX → Editable",
        "drop_title_selected": "Selected file: {name}",
        "drop_sub_selected": "Click here or drop another .pptx file to replace",
        "drop_title_dnd": "Drag & Drop your .pptx file here, or click to browse",
        "drop_title_click": "Click here to select a PowerPoint (.pptx) file",
        "drop_sub": "Supports PowerPoint .pptx presentations",
        "lbl_input": "Input File",
        "lbl_output": "Output File",
        "btn_browse_pptx": "Choose .pptx File",
        "btn_change_out": "Change Path",
        "s1_note": "The editable presentation is saved next to the original file as *_editable.pptx.",
        "s2_typo_title": "Typography & Direction",
        "s2_font_prompt": "Pick any installed Windows font or type a custom font name",
        "s2_rtl_check": "Right-to-Left text direction (RTL)",
        "s2_typo_badge": "Headings: Bold  |  Body: Regular",
        "s2_ai_title": "Analysis Engine (Optional BYOK AI)",
        "lbl_mode": "Mode",
        "lbl_apikey": "API Key",
        "lbl_model": "Model",
        "btn_show": "Show",
        "btn_hide": "Hide",
        "chk_fallback": "Fallback to offline on AI error",
        "s2_ai_note": "Leave API Key empty to run in Offline Mode without internet.",
        "s3_sum_title": "Selected Configuration Summary",
        "s3_run_title": "Execution & Output",
        "btn_cancel": "Cancel",
        "btn_hide_log": "Hide Log",
        "btn_show_log": "Show Log",
        "btn_open_file": "Open Output File",
        "btn_open_folder": "Open Output Folder",
        "btn_prev": "Previous",
        "btn_next": "Next",
        "btn_convert": "Convert Presentation",
        "btn_reconvert": "Convert Again",
        "status_ready": "Ready to convert",
        "status_cancelling": "Cancelling...",
        "status_cancelled": "Conversion cancelled.",
        "status_error": "Conversion error",
        "status_done": "Converted successfully ({count} slides) — {mode}",
        "dlg_missing_title": "File Not Found",
        "dlg_missing_msg": "Please select a valid .pptx presentation file first.",
        "dlg_bad_ext_title": "Unsupported File",
        "dlg_bad_ext_msg": "Please choose a PowerPoint (.pptx) file.",
        "dlg_done_title": "Conversion Complete",
        "dlg_done_msg": "Editable presentation created ({count} slides):\n{path}",
        "dlg_err_title": "Conversion Error",
        "sum_file": "File: {inp}  →  {out}",
        "sum_typo": "Font: {font}  •  Direction: {rtl}",
        "sum_mode": "Engine: {mode}",
        "rtl_on": "RTL Enabled",
        "rtl_off": "LTR",
        "mode_auto": "Auto: Local offline when key is empty",
        "mode_offline": "Offline Mode (No Internet)",
        "mode_gemini": "Gemini API",
        "mode_openai": "OpenAI-Compatible",
        "tour_title": "Quick Tour Guide",
        "tour_dont_show": "Don't show again",
        "tour_skip": "Skip",
        "tour_finish": "Finish",
        "tour_1_t": "1. Select Presentation",
        "tour_1_b": "Drag & drop your .pptx file or click to browse. The output path defaults to *_editable.pptx next to your input.",
        "tour_2_t": "2. Font, RTL & Optional BYOK AI",
        "tour_2_b": "Pick any Windows font or type a custom name with RTL support. Leave the API key empty for Offline Mode without internet, or add your own Gemini/OpenAI key.",
        "tour_3_t": "3. Convert & Open Output",
        "tour_3_b": "Watch live per-slide progress, cancel anytime, and open the editable .pptx or output folder directly.",
        "tour_4_t": "4. Language & Theme",
        "tour_4_b": "Switch between Arabic (RTL) and English (LTR) or Light and Dark mode anytime from the top header.",
    },
}

DEFAULT_MODELS = [
    "gemini-2.5-flash",
    "gemini-2.5-pro",
    "gpt-4o",
    "gpt-4o-mini",
]

# Font Awesome 6 Free Solid Unicode glyphs
FA_CLOUD_UPLOAD = "\uf0ee"
FA_FILE_PPTX = "\uf1c4"
FA_FONT = "\uf031"
FA_SLIDERS = "\uf1de"
FA_GEARS = "\uf085"
FA_ARROW_LEFT = "\uf060"
FA_ARROW_RIGHT = "\uf061"
FA_FOLDER_OPEN = "\uf07c"
FA_FILE_EXPORT = "\uf56e"
FA_BAN = "\uf05e"
FA_LIST_CHECK = "\uf0ae"
FA_GLOBE = "\uf0ac"
FA_MOON = "\uf186"
FA_SUN = "\uf185"
FA_COMPASS = "\uf14e"


def resource_path(rel_path: str) -> Path:
    """Resolve resource path both in source tree and PyInstaller onefile bundle."""
    base = Path(getattr(sys, "_MEIPASS", APP_DIR))
    candidate = base / rel_path
    if candidate.exists():
        return candidate
    return APP_DIR / rel_path


def load_ui_settings(path: Path = UI_SETTINGS_PATH) -> dict[str, object]:
    """Load UI preferences (ui_lang, theme, tour_seen) from ui_settings.json."""
    defaults: dict[str, object] = {"ui_lang": "ar", "theme": "light", "tour_seen": False}
    try:
        if path.exists():
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                if data.get("ui_lang") in ("ar", "en"):
                    defaults["ui_lang"] = data["ui_lang"]
                if data.get("theme") in ("light", "dark"):
                    defaults["theme"] = data["theme"]
                if isinstance(data.get("tour_seen"), bool):
                    defaults["tour_seen"] = data["tour_seen"]
    except Exception:
        pass
    return defaults


def save_ui_settings(settings: dict[str, object], path: Path = UI_SETTINGS_PATH) -> None:
    """Persist UI preferences to ui_settings.json."""
    try:
        path.write_text(json.dumps(settings, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def _load_bundled_ui_font() -> str:
    """Register bundled Cairo font privately in Windows GDI and return UI font family."""
    if sys.platform == "win32":
        try:
            import ctypes

            fr_private = 0x10
            fonts_dir = resource_path("assets/fonts")
            loaded = False
            for fname in ("Cairo.ttf", "Cairo-Regular.ttf", "Cairo-Bold.ttf"):
                fpath = fonts_dir / fname
                if fpath.exists():
                    res = ctypes.windll.gdi32.AddFontResourceExW(str(fpath), fr_private, 0)
                    if res > 0:
                        loaded = True
            if loaded:
                return "Cairo"
        except Exception:
            pass
    return "Segoe UI"


def _enable_dpi_awareness() -> None:
    """Enable sharp DPI rendering on Windows."""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            import ctypes

import utils.transport
import utils.session
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _parse_dnd_path(raw: str) -> str:
    """Extract the first file path from a tkinterdnd2 drop payload."""
    text = raw.strip()
    if text.startswith("{"):
        end = text.find("}")
        if end != -1:
            return text[1:end]
    return text.split()[0] if text else ""


def default_output_for(input_path: str | Path) -> str:
    """Return <input_dir>/<name>_editable.pptx for a given input PPTX path."""
    p = Path(input_path)
    return str(p.with_name(f"{p.stem}_editable.pptx"))


class ConverterApp:
    """Enterprise 3-Step Wizard Tkinter desktop application with AR/EN RTL/LTR, Dark/Light, and Tour."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.geometry("960x710")
        self.root.minsize(860, 650)

        self.ui_family: str = _load_bundled_ui_font()
        self.config: AppConfig = load_config()
        self.ui_settings: dict[str, object] = load_ui_settings()
        self.ui_lang: str = str(self.ui_settings.get("ui_lang", "ar"))
        self.theme_name: str = str(self.ui_settings.get("theme", "light"))
        self.fonts: list[str] = list_windows_fonts()

        self._ui_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self._cancel_event = threading.Event()
        self._worker_thread: threading.Thread | None = None
        self._is_running = False
        self._show_key = False
        self._log_visible = True
        self._log_lines: list[str] = []
        self._logo_photo: object | None = None
        self._icon_photo: object | None = None
        self._fa_icons: dict[tuple[str, int, str], object] = {}
        self.current_step: int = 1
        self.step_frames: dict[int, tk.Frame] = {}
        self._step_badges: dict[int, tuple[tk.Label, tk.Label]] = {}
        self._responsive_inners: list[tuple[tk.Frame, int]] = []
        self._last_root_w: int = 0
        self.tour_dialog: tk.Toplevel | None = None

        # Tk Variables (survive UI rebuilds)
        self.input_var = tk.StringVar(value=self.config.last_input_path or "")
        default_out = (
            self.config.last_output_path
            or (default_output_for(self.config.last_input_path) if self.config.last_input_path else "")
        )
        self.output_var = tk.StringVar(value=default_out)
        self.font_var = tk.StringVar(value=self.config.font_name or "Arial")
        self.rtl_var = tk.BooleanVar(value=bool(self.config.rtl))

        self.mode_key: str = self.config.mode if self.config.mode in ("auto", "offline", "gemini", "openai") else "auto"
        self.mode_label_var = tk.StringVar(value=self._mode_label_for(self.mode_key))
        self.api_key_var = tk.StringVar(value=self.config.api_key or "")
        self.model_var = tk.StringVar(value=self.config.ai_model or "gemini-2.5-flash")
        self.base_url_var = tk.StringVar(value=self.config.ai_base_url or "")
        self.fallback_var = tk.BooleanVar(value=bool(self.config.fallback_to_offline))

        self.status_var = tk.StringVar(value=self.tr("status_ready"))
        self.progress_var = tk.DoubleVar(value=0.0)
        self.summary_file_var = tk.StringVar(value="")
        self.summary_typo_var = tk.StringVar(value="")
        self.summary_mode_var = tk.StringVar(value="")

        self._load_icons()
        self._rebuild_ui()

        self.api_key_var.trace_add("write", lambda *_: self._update_mode_pill())
        self.root.bind("<Configure>", self._on_root_configure)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(100, self._poll_queue)
        self.root.after(350, self._maybe_show_first_run_tour)

    # ---- Theme & Translation Helpers ----

    @property
    def is_rtl(self) -> bool:
        return self.ui_lang == "ar"

    @property
    def side_start(self) -> str:
        return tk.RIGHT if self.is_rtl else tk.LEFT

    @property
    def side_end(self) -> str:
        return tk.LEFT if self.is_rtl else tk.RIGHT

    @property
    def anchor_start(self) -> str:
        return tk.E if self.is_rtl else tk.W

    @property
    def justify_start(self) -> str:
        return "right" if self.is_rtl else "left"

    @property
    def pal(self) -> dict[str, str]:
        return THEMES.get(self.theme_name, THEMES["light"])

    def tr(self, key: str, **kwargs: object) -> str:
        table = TRANSLATIONS.get(self.ui_lang, TRANSLATIONS["ar"])
        text = table.get(key, key)
        return text.format(**kwargs) if kwargs else text

    def _mode_label_for(self, mode_key: str) -> str:
        return self.tr(f"mode_{mode_key}")

    def _mode_key_from_label(self, label: str) -> str:
        for k in ("auto", "offline", "gemini", "openai"):
            if label == TRANSLATIONS["ar"][f"mode_{k}"] or label == TRANSLATIONS["en"][f"mode_{k}"]:
                return k
        return "auto"

    def _f(self, size: int = 10, weight: str = "normal") -> tuple[str, int] | tuple[str, int, str]:
        if weight == "bold":
            return (self.ui_family, size, "bold")
        return (self.ui_family, size)

    def _fa(self, glyph: str, size: int = 14, color: str = "#1C232B") -> object | None:
        key = (glyph, size, color)
        if key in self._fa_icons:
            return self._fa_icons[key]
        fa_path = resource_path("assets/fonts/fa-solid-900.ttf")
        if not (fa_path.exists() and HAS_PIL and Image and ImageDraw and ImageFont and ImageTk):
            return None
        try:
            scale = 2
            canvas_sz = size * scale + 8
            font = ImageFont.truetype(str(fa_path), size * scale)
            img = Image.new("RGBA", (canvas_sz, canvas_sz), (0, 0, 0, 0))
            draw = ImageDraw.Draw(img)
            bbox = draw.textbbox((0, 0), glyph, font=font)
            tw = bbox[2] - bbox[0]
            th = bbox[3] - bbox[1]
            x = (canvas_sz - tw) // 2 - bbox[0]
            y = (canvas_sz - th) // 2 - bbox[1]
            draw.text((x, y), glyph, font=font, fill=color)
            out = img.resize((size + 4, size + 4), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(out)
            self._fa_icons[key] = photo
            return photo
        except Exception:
            return None

    def _load_icons(self) -> None:
        ico_path = resource_path("assets/app.ico")
        png_path = resource_path("assets/logo.png")
        if ico_path.exists():
            try:
                self.root.iconbitmap(str(ico_path))
            except Exception:
                pass
        if png_path.exists() and HAS_PIL and Image is not None and ImageTk is not None:
            try:
                img = Image.open(png_path).convert("RGBA")
                header_img = img.resize((40, 40), Image.Resampling.LANCZOS)
                self._logo_photo = ImageTk.PhotoImage(header_img)
                icon_img = img.resize((64, 64), Image.Resampling.LANCZOS)
                self._icon_photo = ImageTk.PhotoImage(icon_img)
                self.root.iconphoto(True, self._icon_photo)  # type: ignore[arg-type]
            except Exception:
                self._logo_photo = None

    def _setup_styles(self) -> None:
        p = self.pal
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(".", font=self._f(10), background=p["BG"], foreground=p["TEXT"])
        style.configure("Card.TFrame", background=p["CARD_BG"])
        style.configure("Card.TLabel", background=p["CARD_BG"], foreground=p["TEXT"], font=self._f(10))
        style.configure("CardTitle.TLabel", background=p["CARD_BG"], foreground=p["TEXT"], font=self._f(11, "bold"))
        style.configure("Muted.TLabel", background=p["CARD_BG"], foreground=p["MUTED"], font=self._f(9))
        style.configure("Card.TCheckbutton", background=p["CARD_BG"], foreground=p["TEXT"], font=self._f(10))
        style.map("Card.TCheckbutton", background=[("active", p["CARD_BG"])])

        style.configure(
            "TEntry",
            fieldbackground=p["INPUT_BG"],
            foreground=p["TEXT"],
            insertcolor=p["TEXT"],
            bordercolor=p["BORDER"],
            lightcolor=p["BORDER"],
            darkcolor=p["BORDER"],
            padding=(6, 5),
        )
        style.configure(
            "TCombobox",
            fieldbackground=p["INPUT_BG"],
            background=p["SEC_BTN_BG"],
            foreground=p["TEXT"],
            arrowcolor=p["TEXT"],
            bordercolor=p["BORDER"],
            padding=(6, 4),
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", p["INPUT_BG"])],
            foreground=[("readonly", p["TEXT"])],
        )

        style.configure(
            "Primary.TButton",
            font=self._f(10, "bold"),
            padding=(18, 8),
            background=p["ACCENT"],
            foreground="#FFFFFF",
            borderwidth=0,
        )
        style.map(
            "Primary.TButton",
            background=[("active", p["ACCENT_HOVER"]), ("disabled", p["STEP_IDLE_BG"])],
            foreground=[("disabled", p["MUTED"])],
        )
        style.configure(
            "Secondary.TButton",
            font=self._f(9, "bold"),
            padding=(14, 7),
            background=p["SEC_BTN_BG"],
            foreground=p["TEXT"],
            borderwidth=1,
            bordercolor=p["BORDER"],
        )
        style.map(
            "Secondary.TButton",
            background=[("active", p["SEC_BTN_HOVER"]), ("disabled", p["BG"])],
            foreground=[("disabled", p["MUTED"])],
        )
        style.configure(
            "Danger.TButton",
            font=self._f(10, "bold"),
            padding=(14, 8),
            background=p["DANGER"],
            foreground="#FFFFFF",
            borderwidth=0,
        )
        style.map(
            "Danger.TButton",
            background=[("active", p["DANGER_HOVER"]), ("disabled", p["STEP_IDLE_BG"])],
            foreground=[("disabled", p["MUTED"])],
        )
        style.configure(
            "Custom.Horizontal.TProgressbar",
            troughcolor=p["STEP_IDLE_BG"],
            background=p["ACCENT"],
            bordercolor=p["STEP_IDLE_BG"],
            lightcolor=p["ACCENT"],
            darkcolor=p["ACCENT"],
            thickness=10,
        )

    def _make_card(
        self, parent: tk.Widget, title: str, badge_text: str = "", icon_glyph: str = ""
    ) -> tuple[tk.Frame, ttk.Frame]:
        p = self.pal
        outer = tk.Frame(
            parent,
            bg=p["CARD_BG"],
            highlightbackground=p["BORDER"],
            highlightthickness=1,
            bd=0,
        )
        inner = ttk.Frame(outer, style="Card.TFrame", padding=(18, 14))
        inner.pack(fill=tk.BOTH, expand=True)

        title_row = ttk.Frame(inner, style="Card.TFrame")
        title_row.pack(fill=tk.X, pady=(0, 10))
        if icon_glyph:
            ic = self._fa(icon_glyph, 14, p["ACCENT"])
            if ic is not None:
                pad = (8, 0) if self.is_rtl else (0, 8)
                tk.Label(title_row, image=ic, bg=p["CARD_BG"]).pack(side=self.side_start, padx=pad)  # type: ignore[arg-type]
        ttk.Label(title_row, text=title, style="CardTitle.TLabel", anchor=self.anchor_start).pack(
            side=self.side_start
        )
        if badge_text:
            tk.Label(
                title_row,
                text=badge_text,
                font=self._f(8, "bold"),
                bg=p["BADGE_BG"],
                fg=p["TEXT_SEC"],
                padx=8,
                pady=2,
            ).pack(side=self.side_end)
        return outer, inner

    # ---- Full UI Build / Rebuild ----

    MAX_CONTENT_WIDTH = 1080

    def _on_root_configure(self, event: object = None) -> None:
        if event is not None and getattr(event, "widget", None) is not self.root:
            return
        win_w = getattr(event, "width", 0) if event is not None else 0
        if not win_w:
            win_w = self.root.winfo_width()
        if win_w <= 100 or win_w == self._last_root_w:
            return
        self._last_root_w = win_w
        side_pad = max((win_w - self.MAX_CONTENT_WIDTH) // 2, 22)
        for inner, pady in self._responsive_inners:
            if inner.winfo_exists():
                inner.pack_configure(padx=side_pad, pady=pady)

    def _rebuild_ui(self) -> None:
        for child in self.root.winfo_children():
            child.destroy()
        self.step_frames.clear()
        self._step_badges.clear()
        self._responsive_inners.clear()
        self._last_root_w = 0

        p = self.pal
        self.root.title(self.tr("win_title"))
        self.root.configure(bg=p["BG"])
        self._setup_styles()
        self.mode_label_var.set(self._mode_label_for(self.mode_key))

        # ---- 1. Top Header (RTL-mirrored in AR) ----
        header_band = tk.Frame(self.root, bg=p["HEADER_BG"])
        header_band.pack(fill=tk.X)
        header = tk.Frame(header_band, bg=p["HEADER_BG"])
        header.pack(fill=tk.X, padx=22, pady=12)
        self._responsive_inners.append((header, 12))

        if self._logo_photo is not None:
            logo_pad = (14, 0) if self.is_rtl else (0, 14)
            tk.Label(header, image=self._logo_photo, bg=p["HEADER_BG"]).pack(  # type: ignore[arg-type]
                side=self.side_start, padx=logo_pad
            )

        title_box = tk.Frame(header, bg=p["HEADER_BG"])
        title_box.pack(side=self.side_start, fill=tk.X, expand=True)
        tk.Label(
            title_box,
            text=self.tr("header_title"),
            font=self._f(14, "bold"),
            bg=p["HEADER_BG"],
            fg="#FFFFFF",
            anchor=self.anchor_start,
            justify=self.justify_start,
        ).pack(fill=tk.X, anchor=self.anchor_start)
        tk.Label(
            title_box,
            text=self.tr("header_sub"),
            font=self._f(9),
            bg=p["HEADER_BG"],
            fg=p["HEADER_SUB"],
            anchor=self.anchor_start,
            justify=self.justify_start,
        ).pack(fill=tk.X, anchor=self.anchor_start, pady=(2, 0))

        # Header Controls (placed on side_end: LEFT in AR, RIGHT in EN)
        ctrl_box = tk.Frame(header, bg=p["HEADER_BG"])
        ctrl_box.pack(side=self.side_end)

        self.header_pill = tk.Label(
            ctrl_box,
            text=self.tr("pill_offline"),
            font=self._f(9, "bold"),
            bg=p["SUCCESS_BG"],
            fg=p["SUCCESS_FG"],
            padx=10,
            pady=4,
        )
        self.header_pill.pack(side=self.side_end, padx=(4, 4))

        lang_ic = self._fa(FA_GLOBE, 12, p["HEADER_BTN_FG"])
        self.lang_btn = tk.Button(
            ctrl_box,
            text=self.tr("lang_btn"),
            image=lang_ic if lang_ic else "",
            compound=tk.LEFT if lang_ic else tk.NONE,
            font=self._f(9, "bold"),
            bg=p["HEADER_BTN_BG"],
            fg=p["HEADER_BTN_FG"],
            activebackground=p["ACCENT"],
            activeforeground="#FFFFFF",
            relief="flat",
            bd=0,
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.toggle_language,
        )
        self.lang_btn.pack(side=self.side_end, padx=(4, 4))

        theme_ic = self._fa(FA_MOON if self.theme_name == "light" else FA_SUN, 12, p["HEADER_BTN_FG"])
        theme_txt = self.tr("theme_to_dark") if self.theme_name == "light" else self.tr("theme_to_light")
        self.theme_btn = tk.Button(
            ctrl_box,
            text=theme_txt,
            image=theme_ic if theme_ic else "",
            compound=tk.LEFT if theme_ic else tk.NONE,
            font=self._f(9, "bold"),
            bg=p["HEADER_BTN_BG"],
            fg=p["HEADER_BTN_FG"],
            activebackground=p["ACCENT"],
            activeforeground="#FFFFFF",
            relief="flat",
            bd=0,
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.toggle_theme,
        )
        self.theme_btn.pack(side=self.side_end, padx=(4, 4))

        tour_ic = self._fa(FA_COMPASS, 12, p["HEADER_BTN_FG"])
        self.tour_btn = tk.Button(
            ctrl_box,
            text=self.tr("tour_btn"),
            image=tour_ic if tour_ic else "",
            compound=tk.LEFT if tour_ic else tk.NONE,
            font=self._f(9, "bold"),
            bg=p["HEADER_BTN_BG"],
            fg=p["HEADER_BTN_FG"],
            activebackground=p["ACCENT"],
            activeforeground="#FFFFFF",
            relief="flat",
            bd=0,
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.open_tour_dialog,
        )
        self.tour_btn.pack(side=self.side_end, padx=(4, 4))

        tk.Frame(self.root, bg=p["ACCENT"], height=3).pack(fill=tk.X)

        # ---- 2. Top Stepper Bar (RTL: Step 1 on RIGHT, Step 3 on LEFT) ----
        stepper_bar = tk.Frame(self.root, bg=p["CARD_BG"])
        stepper_bar.pack(fill=tk.X)
        tk.Frame(self.root, bg=p["BORDER"], height=1).pack(fill=tk.X)

        stepper_inner = tk.Frame(stepper_bar, bg=p["CARD_BG"])
        stepper_inner.pack(fill=tk.X, padx=22, pady=11)
        self._responsive_inners.append((stepper_inner, 11))
        steps = [(1, self.tr("step_1")), (2, self.tr("step_2")), (3, self.tr("step_3"))]
        for idx, (step_num, step_title) in enumerate(steps):
            step_item = tk.Frame(stepper_inner, bg=p["CARD_BG"])
            step_item.pack(side=self.side_start)
            num_lbl = tk.Label(
                step_item,
                text=str(step_num),
                font=self._f(9, "bold"),
                width=3,
                pady=2,
                bg=p["ACCENT"],
                fg="#FFFFFF",
            )
            num_lbl.pack(side=self.side_start, padx=(6, 0) if self.is_rtl else (0, 6))
            txt_lbl = tk.Label(
                step_item,
                text=step_title,
                font=self._f(10, "bold"),
                bg=p["CARD_BG"],
                fg=p["TEXT"],
            )
            txt_lbl.pack(side=self.side_start)
            self._step_badges[step_num] = (num_lbl, txt_lbl)

            if idx < len(steps) - 1:
                line = tk.Frame(stepper_inner, bg=p["BORDER"], height=2)
                line.pack(side=self.side_start, fill=tk.X, expand=True, padx=14)

        # ---- 3. Wizard Stage Container ----
        stage_band = tk.Frame(self.root, bg=p["BG"])
        stage_band.pack(fill=tk.BOTH, expand=True)
        self.stage_container = tk.Frame(stage_band, bg=p["BG"])
        self.stage_container.pack(fill=tk.BOTH, expand=True, padx=22, pady=16)
        self._responsive_inners.append((self.stage_container, 16))

        self._build_step1_frame()
        self._build_step2_frame()
        self._build_step3_frame()

        # ---- 4. Bottom Navigation Bar (AR: Prev on RIGHT, Next/Convert on LEFT) ----
        tk.Frame(self.root, bg=p["BORDER"], height=1).pack(fill=tk.X)
        nav_band = tk.Frame(self.root, bg=p["CARD_BG"])
        nav_band.pack(fill=tk.X)
        nav_bar = tk.Frame(nav_band, bg=p["CARD_BG"])
        nav_bar.pack(fill=tk.X, padx=22, pady=12)
        self._responsive_inners.append((nav_bar, 12))

        prev_glyph = FA_ARROW_RIGHT if self.is_rtl else FA_ARROW_LEFT
        prev_icon = self._fa(prev_glyph, 12, p["TEXT"])
        self.prev_btn = ttk.Button(
            nav_bar,
            text=self.tr("btn_prev"),
            style="Secondary.TButton",
            image=prev_icon if prev_icon else "",
            compound=tk.RIGHT if (prev_icon and self.is_rtl) else (tk.LEFT if prev_icon else tk.NONE),
            command=self._on_prev,
        )
        self.prev_btn.pack(side=self.side_start)

        conv_icon = self._fa(FA_GEARS, 13, "#FFFFFF")
        self.convert_btn = ttk.Button(
            nav_bar,
            text=self.tr("btn_convert"),
            style="Primary.TButton",
            image=conv_icon if conv_icon else "",
            compound=tk.RIGHT if (conv_icon and self.is_rtl) else (tk.LEFT if conv_icon else tk.NONE),
            command=self._on_convert_clicked,
        )

        next_glyph = FA_ARROW_LEFT if self.is_rtl else FA_ARROW_RIGHT
        next_icon = self._fa(next_glyph, 12, "#FFFFFF")
        self.next_btn = ttk.Button(
            nav_bar,
            text=self.tr("btn_next"),
            style="Primary.TButton",
            image=next_icon if next_icon else "",
            compound=tk.LEFT if (next_icon and self.is_rtl) else (tk.RIGHT if next_icon else tk.NONE),
            command=self._on_next,
        )
        self.next_btn.pack(side=self.side_end)

        self._update_ai_fields_state()
        self._update_output_buttons()
        self._refresh_drop_zone()
        self._restore_log_lines()
        self._go_to_step(self.current_step)
        self._on_root_configure()

    def _build_step1_frame(self) -> None:
        p = self.pal
        frame = tk.Frame(self.stage_container, bg=p["BG"])
        self.step_frames[1] = frame

        file_outer, file_card = self._make_card(
            frame,
            self.tr("s1_card_title"),
            self.tr("s1_badge"),
            icon_glyph=FA_FILE_PPTX,
        )
        file_outer.pack(fill=tk.BOTH, expand=True)

        self.drop_canvas = tk.Canvas(
            file_card,
            height=150,
            bg=p["DROP_BG"],
            highlightthickness=0,
            cursor="hand2",
        )
        self.drop_canvas.pack(fill=tk.X, pady=(4, 14))
        self.drop_canvas.bind("<Configure>", lambda _e: self._draw_drop_zone())
        self.drop_canvas.bind("<Button-1>", lambda _e: self._browse_input())
        self.drop_canvas.bind("<Enter>", lambda _e: self._draw_drop_zone(hover=True))
        self.drop_canvas.bind("<Leave>", lambda _e: self._draw_drop_zone(hover=False))

        if HAS_DND and DND_FILES is not None:
            try:
                self.drop_canvas.drop_target_register(DND_FILES)
                self.drop_canvas.dnd_bind("<<Drop>>", self._on_drop_file)
            except Exception:
                pass

        self.file_pill_frame = tk.Frame(file_card, bg=p["CARD_BG"])
        self.file_pill_label = tk.Label(
            self.file_pill_frame,
            text="",
            font=self._f(9, "bold"),
            bg=p["INFO_BG"],
            fg=p["INFO_FG"],
            padx=10,
            pady=3,
        )
        self.file_pill_label.pack(side=self.side_start)

        in_row = ttk.Frame(file_card, style="Card.TFrame")
        in_row.pack(fill=tk.X, pady=(4, 10))
        ttk.Label(in_row, text=self.tr("lbl_input"), style="Card.TLabel", width=13, anchor=self.anchor_start).pack(
            side=self.side_start
        )
        self.input_entry = ttk.Entry(in_row, textvariable=self.input_var, justify=self.justify_start)
        self.input_entry.pack(side=self.side_start, fill=tk.X, expand=True, padx=(8, 8))
        browse_ic = self._fa(FA_FOLDER_OPEN, 12, p["TEXT"])
        self.browse_btn = ttk.Button(
            in_row,
            text=self.tr("btn_browse_pptx"),
            style="Secondary.TButton",
            image=browse_ic if browse_ic else "",
            compound=tk.RIGHT if (browse_ic and self.is_rtl) else (tk.LEFT if browse_ic else tk.NONE),
            command=self._browse_input,
        )
        self.browse_btn.pack(side=self.side_end)

        out_row = ttk.Frame(file_card, style="Card.TFrame")
        out_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(out_row, text=self.tr("lbl_output"), style="Card.TLabel", width=13, anchor=self.anchor_start).pack(
            side=self.side_start
        )
        self.output_entry = ttk.Entry(out_row, textvariable=self.output_var, justify=self.justify_start)
        self.output_entry.pack(side=self.side_start, fill=tk.X, expand=True, padx=(8, 8))
        self.browse_out_btn = ttk.Button(
            out_row,
            text=self.tr("btn_change_out"),
            style="Secondary.TButton",
            command=self._browse_output,
        )
        self.browse_out_btn.pack(side=self.side_end)

        ttk.Label(
            file_card,
            text=self.tr("s1_note"),
            style="Muted.TLabel",
            anchor=self.anchor_start,
            justify=self.justify_start,
        ).pack(fill=tk.X, anchor=self.anchor_start, pady=(8, 0))

    def _build_step2_frame(self) -> None:
        p = self.pal
        frame = tk.Frame(self.stage_container, bg=p["BG"])
        self.step_frames[2] = frame

        cols = tk.Frame(frame, bg=p["BG"])
        cols.pack(fill=tk.BOTH, expand=True)
        cols.columnconfigure(0, weight=1, uniform="col")
        cols.columnconfigure(1, weight=1, uniform="col")
        cols.rowconfigure(0, weight=1)

        typo_col = 1 if self.is_rtl else 0
        ai_col = 0 if self.is_rtl else 1
        typo_pad = (8, 0) if self.is_rtl else (0, 8)
        ai_pad = (0, 8) if self.is_rtl else (8, 0)

        # Typography & RTL Card
        typo_outer, typo_card = self._make_card(cols, self.tr("s2_typo_title"), icon_glyph=FA_FONT)
        typo_outer.grid(row=0, column=typo_col, sticky="nsew", padx=typo_pad)

        ttk.Label(
            typo_card,
            text=self.tr("s2_font_prompt"),
            style="Card.TLabel",
            anchor=self.anchor_start,
            justify=self.justify_start,
        ).pack(fill=tk.X, anchor=self.anchor_start, pady=(4, 6))
        self.font_combo = ttk.Combobox(
            typo_card,
            textvariable=self.font_var,
            values=self.fonts,
            justify=self.justify_start,
        )
        self.font_combo.pack(fill=tk.X, pady=(0, 14))
        self.font_combo.bind("<<ComboboxSelected>>", lambda _e: self._save_current_config())
        self.font_combo.bind("<KeyRelease>", self._filter_fonts_on_type)

        self.rtl_check = ttk.Checkbutton(
            typo_card,
            text=self.tr("s2_rtl_check"),
            variable=self.rtl_var,
            style="Card.TCheckbutton",
            command=self._save_current_config,
        )
        self.rtl_check.pack(anchor=self.anchor_start, pady=(0, 14))

        badge_box = tk.Frame(typo_card, bg=p["BADGE_BG"], padx=12, pady=10)
        badge_box.pack(fill=tk.X, side=tk.BOTTOM)
        tk.Label(
            badge_box,
            text=self.tr("s2_typo_badge"),
            font=self._f(9, "bold"),
            bg=p["BADGE_BG"],
            fg=p["TEXT_SEC"],
            anchor=self.anchor_start,
        ).pack(fill=tk.X, anchor=self.anchor_start)

        # Optional BYOK AI Card
        ai_outer, ai_card = self._make_card(cols, self.tr("s2_ai_title"), icon_glyph=FA_SLIDERS)
        ai_outer.grid(row=0, column=ai_col, sticky="nsew", padx=ai_pad)

        mode_row = ttk.Frame(ai_card, style="Card.TFrame")
        mode_row.pack(fill=tk.X, pady=(4, 8))
        ttk.Label(mode_row, text=self.tr("lbl_mode"), style="Card.TLabel", width=10, anchor=self.anchor_start).pack(
            side=self.side_start
        )
        self.mode_combo = ttk.Combobox(
            mode_row,
            textvariable=self.mode_label_var,
            values=[self._mode_label_for(k) for k in ("auto", "offline", "gemini", "openai")],
            state="readonly",
            justify=self.justify_start,
        )
        self.mode_combo.pack(side=self.side_start, fill=tk.X, expand=True, padx=(4, 4))
        self.mode_combo.bind("<<ComboboxSelected>>", self._on_mode_changed)

        key_row = ttk.Frame(ai_card, style="Card.TFrame")
        key_row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(key_row, text=self.tr("lbl_apikey"), style="Card.TLabel", width=10, anchor=self.anchor_start).pack(
            side=self.side_start
        )
        self.api_key_entry = ttk.Entry(key_row, textvariable=self.api_key_var, show="" if self._show_key else "•")
        self.api_key_entry.pack(side=self.side_start, fill=tk.X, expand=True, padx=(4, 6))
        self.toggle_key_btn = ttk.Button(
            key_row,
            text=self.tr("btn_hide") if self._show_key else self.tr("btn_show"),
            style="Secondary.TButton",
            width=7,
            command=self._toggle_key_visibility,
        )
        self.toggle_key_btn.pack(side=self.side_end)

        model_row = ttk.Frame(ai_card, style="Card.TFrame")
        model_row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(model_row, text=self.tr("lbl_model"), style="Card.TLabel", width=10, anchor=self.anchor_start).pack(
            side=self.side_start
        )
        self.model_combo = ttk.Combobox(
            model_row,
            textvariable=self.model_var,
            values=DEFAULT_MODELS,
            width=16,
        )
        self.model_combo.pack(side=self.side_start, padx=(4, 6))
        self.base_url_entry = ttk.Entry(model_row, textvariable=self.base_url_var)
        self.base_url_entry.pack(side=self.side_start, fill=tk.X, expand=True)

        ai_foot = ttk.Frame(ai_card, style="Card.TFrame")
        ai_foot.pack(fill=tk.X, pady=(4, 6))
        self.ai_status_pill = tk.Label(
            ai_foot,
            text=self.tr("pill_offline"),
            font=self._f(8, "bold"),
            bg=p["SUCCESS_BG"],
            fg=p["SUCCESS_FG"],
            padx=8,
            pady=3,
        )
        self.ai_status_pill.pack(side=self.side_start)
        self.fallback_check = ttk.Checkbutton(
            ai_foot,
            text=self.tr("chk_fallback"),
            variable=self.fallback_var,
            style="Card.TCheckbutton",
            command=self._save_current_config,
        )
        self.fallback_check.pack(side=self.side_end)

        ttk.Label(
            ai_card,
            text=self.tr("s2_ai_note"),
            style="Muted.TLabel",
            anchor=self.anchor_start,
            justify=self.justify_start,
        ).pack(fill=tk.X, anchor=self.anchor_start, side=tk.BOTTOM)

    def _build_step3_frame(self) -> None:
        p = self.pal
        frame = tk.Frame(self.stage_container, bg=p["BG"])
        self.step_frames[3] = frame

        sum_outer, sum_card = self._make_card(frame, self.tr("s3_sum_title"), icon_glyph=FA_LIST_CHECK)
        sum_outer.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(sum_card, textvariable=self.summary_file_var, style="Card.TLabel", anchor=self.anchor_start).pack(
            fill=tk.X, anchor=self.anchor_start, pady=(0, 2)
        )
        ttk.Label(sum_card, textvariable=self.summary_typo_var, style="Muted.TLabel", anchor=self.anchor_start).pack(
            fill=tk.X, anchor=self.anchor_start, pady=(0, 2)
        )
        ttk.Label(sum_card, textvariable=self.summary_mode_var, style="Muted.TLabel", anchor=self.anchor_start).pack(
            fill=tk.X, anchor=self.anchor_start
        )

        run_outer, run_card = self._make_card(frame, self.tr("s3_run_title"), icon_glyph=FA_GEARS)
        run_outer.pack(fill=tk.BOTH, expand=True)

        action_row = ttk.Frame(run_card, style="Card.TFrame")
        action_row.pack(fill=tk.X, pady=(0, 10))

        cancel_ic = self._fa(FA_BAN, 12, "#FFFFFF")
        self.cancel_btn = ttk.Button(
            action_row,
            text=self.tr("btn_cancel"),
            style="Danger.TButton",
            image=cancel_ic if cancel_ic else "",
            compound=tk.RIGHT if (cancel_ic and self.is_rtl) else (tk.LEFT if cancel_ic else tk.NONE),
            command=self._cancel_conversion,
            state=tk.NORMAL if self._is_running else tk.DISABLED,
        )
        self.cancel_btn.pack(side=self.side_start)

        self.toggle_log_btn = ttk.Button(
            action_row,
            text=self.tr("btn_hide_log") if self._log_visible else self.tr("btn_show_log"),
            style="Secondary.TButton",
            command=self._toggle_log,
        )
        self.toggle_log_btn.pack(side=self.side_end)

        folder_ic = self._fa(FA_FOLDER_OPEN, 12, p["TEXT"])
        self.open_folder_btn = ttk.Button(
            action_row,
            text=self.tr("btn_open_folder"),
            style="Secondary.TButton",
            image=folder_ic if folder_ic else "",
            compound=tk.RIGHT if (folder_ic and self.is_rtl) else (tk.LEFT if folder_ic else tk.NONE),
            command=self._open_output_folder,
        )
        self.open_folder_btn.pack(side=self.side_end, padx=(6, 6))

        export_ic = self._fa(FA_FILE_EXPORT, 12, p["TEXT"])
        self.open_file_btn = ttk.Button(
            action_row,
            text=self.tr("btn_open_file"),
            style="Secondary.TButton",
            image=export_ic if export_ic else "",
            compound=tk.RIGHT if (export_ic and self.is_rtl) else (tk.LEFT if export_ic else tk.NONE),
            command=self._open_output_file,
        )
        self.open_file_btn.pack(side=self.side_end, padx=(6, 6))

        self.progress_bar = ttk.Progressbar(
            run_card,
            variable=self.progress_var,
            maximum=100.0,
            mode="determinate",
            style="Custom.Horizontal.TProgressbar",
        )
        self.progress_bar.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(run_card, textvariable=self.status_var, style="Muted.TLabel", anchor=self.anchor_start).pack(
            fill=tk.X, anchor=self.anchor_start, pady=(0, 6)
        )

        self.log_frame = ttk.Frame(run_card, style="Card.TFrame")
        if self._log_visible:
            self.log_frame.pack(fill=tk.BOTH, expand=True)
        self.log_text = ScrolledText(
            self.log_frame,
            height=8,
            font=("Consolas", 9),
            bg=p["LOG_BG"],
            fg=p["LOG_FG"],
            insertbackground=p["LOG_FG"],
            relief="flat",
            padx=10,
            pady=8,
            state=tk.DISABLED,
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

    # ---- Language, Theme & Tour Controls ----

    def toggle_language(self) -> None:
        self.ui_lang = "en" if self.ui_lang == "ar" else "ar"
        self.ui_settings["ui_lang"] = self.ui_lang
        save_ui_settings(self.ui_settings)
        self._rebuild_ui()

    def toggle_theme(self) -> None:
        self.theme_name = "dark" if self.theme_name == "light" else "light"
        self.ui_settings["theme"] = self.theme_name
        save_ui_settings(self.ui_settings)
        self._rebuild_ui()

    def _maybe_show_first_run_tour(self) -> None:
        try:
            if not self.ui_settings.get("tour_seen", False) and self.root.state() != "withdrawn":
                self.open_tour_dialog()
        except Exception:
            pass

    def open_tour_dialog(self) -> None:
        if self.tour_dialog is not None and self.tour_dialog.winfo_exists():
            self.tour_dialog.lift()
            return

        p = self.pal
        dlg = tk.Toplevel(self.root)
        self.tour_dialog = dlg
        dlg.title(self.tr("tour_title"))
        dlg.geometry("540x340")
        dlg.resizable(False, False)
        dlg.configure(bg=p["CARD_BG"])
        dlg.transient(self.root)
        try:
            dlg.grab_set()
        except Exception:
            pass

        tour_steps = [
            (self.tr("tour_1_t"), self.tr("tour_1_b"), FA_FILE_PPTX),
            (self.tr("tour_2_t"), self.tr("tour_2_b"), FA_FONT),
            (self.tr("tour_3_t"), self.tr("tour_3_b"), FA_GEARS),
            (self.tr("tour_4_t"), self.tr("tour_4_b"), FA_COMPASS),
        ]
        idx_var = tk.IntVar(value=0)
        dont_show_var = tk.BooleanVar(value=bool(self.ui_settings.get("tour_seen", False)))

        top_bar = tk.Frame(dlg, bg=p["HEADER_BG"], padx=18, pady=12)
        top_bar.pack(fill=tk.X)
        ic = self._fa(FA_COMPASS, 15, "#FFFFFF")
        if ic is not None:
            tk.Label(top_bar, image=ic, bg=p["HEADER_BG"]).pack(  # type: ignore[arg-type]
                side=self.side_start, padx=(8, 0) if self.is_rtl else (0, 8)
            )
        tk.Label(
            top_bar,
            text=self.tr("tour_title"),
            font=self._f(12, "bold"),
            bg=p["HEADER_BG"],
            fg="#FFFFFF",
        ).pack(side=self.side_start)

        body = tk.Frame(dlg, bg=p["CARD_BG"], padx=22, pady=18)
        body.pack(fill=tk.BOTH, expand=True)

        step_title_lbl = tk.Label(
            body,
            text="",
            font=self._f(12, "bold"),
            bg=p["CARD_BG"],
            fg=p["ACCENT"],
            anchor=self.anchor_start,
            justify=self.justify_start,
        )
        step_title_lbl.pack(fill=tk.X, anchor=self.anchor_start, pady=(0, 10))

        step_body_lbl = tk.Label(
            body,
            text="",
            font=self._f(10),
            bg=p["CARD_BG"],
            fg=p["TEXT"],
            wraplength=480,
            anchor=self.anchor_start,
            justify=self.justify_start,
        )
        step_body_lbl.pack(fill=tk.X, anchor=self.anchor_start)

        dots_lbl = tk.Label(
            body,
            text="",
            font=self._f(9, "bold"),
            bg=p["CARD_BG"],
            fg=p["MUTED"],
        )
        dots_lbl.pack(side=tk.BOTTOM, pady=(10, 0))

        tk.Frame(dlg, bg=p["BORDER"], height=1).pack(fill=tk.X)
        foot = tk.Frame(dlg, bg=p["BG"], padx=18, pady=10)
        foot.pack(fill=tk.X)

        ttk.Checkbutton(
            foot,
            text=self.tr("tour_dont_show"),
            variable=dont_show_var,
        ).pack(side=self.side_start)

        def close_tour() -> None:
            if dont_show_var.get():
                self.ui_settings["tour_seen"] = True
                save_ui_settings(self.ui_settings)
            dlg.destroy()
            self.tour_dialog = None

        next_btn = ttk.Button(foot, text="", style="Primary.TButton")
        prev_btn = ttk.Button(foot, text=self.tr("btn_prev"), style="Secondary.TButton")
        skip_btn = ttk.Button(foot, text=self.tr("tour_skip"), style="Secondary.TButton", command=close_tour)

        def render_step() -> None:
            i = idx_var.get()
            t, b, _g = tour_steps[i]
            step_title_lbl.configure(text=t)
            step_body_lbl.configure(text=b)
            dots_lbl.configure(text=f"{i + 1} / {len(tour_steps)}")
            prev_btn.configure(state=tk.NORMAL if i > 0 else tk.DISABLED)
            if i == len(tour_steps) - 1:
                next_btn.configure(text=self.tr("tour_finish"), command=close_tour)
            else:
                next_btn.configure(text=self.tr("btn_next"), command=lambda: (idx_var.set(i + 1), render_step()))

        prev_btn.configure(command=lambda: (idx_var.set(max(0, idx_var.get() - 1)), render_step()))

        next_btn.pack(side=self.side_end, padx=(4, 4))
        prev_btn.pack(side=self.side_end, padx=(4, 4))
        skip_btn.pack(side=self.side_end, padx=(4, 4))

        dlg.protocol("WM_DELETE_WINDOW", close_tour)
        render_step()

    # ---- Wizard Navigation ----

    def _go_to_step(self, step: int) -> None:
        p = self.pal
        self.current_step = step
        for s_num, frame in self.step_frames.items():
            if s_num == step:
                frame.pack(fill=tk.BOTH, expand=True)
            else:
                frame.pack_forget()

        for s_num, (num_lbl, txt_lbl) in self._step_badges.items():
            if s_num < step:
                num_lbl.configure(text="✓", bg=p["SUCCESS"], fg="#FFFFFF")
                txt_lbl.configure(fg=p["SUCCESS_FG"])
            elif s_num == step:
                num_lbl.configure(text=str(s_num), bg=p["ACCENT"], fg="#FFFFFF")
                txt_lbl.configure(fg=p["TEXT"])
            else:
                num_lbl.configure(text=str(s_num), bg=p["STEP_IDLE_BG"], fg=p["MUTED"])
                txt_lbl.configure(fg=p["MUTED"])

        self.prev_btn.configure(state=tk.NORMAL if (step > 1 and not self._is_running) else tk.DISABLED)
        self.next_btn.pack_forget()
        self.convert_btn.pack_forget()

        if step == 1:
            self.next_btn.pack(side=self.side_end)
        elif step == 2:
            self.convert_btn.configure(text=self.tr("btn_convert"))
            self.convert_btn.pack(side=self.side_end)
        else:
            self._refresh_summary()
            self.convert_btn.configure(text=self.tr("btn_reconvert"))
            self.convert_btn.pack(side=self.side_end)

    def _on_prev(self) -> None:
        if self._is_running:
            return
        if self.current_step > 1:
            self._go_to_step(self.current_step - 1)

    def _on_next(self) -> None:
        if self.current_step == 1:
            in_path = self.input_var.get().strip()
            if not in_path or not Path(in_path).exists():
                messagebox.showwarning(self.tr("dlg_missing_title"), self.tr("dlg_missing_msg"))
                return
            if Path(in_path).suffix.lower() != ".pptx":
                messagebox.showwarning(self.tr("dlg_bad_ext_title"), self.tr("dlg_bad_ext_msg"))
                return
            self._save_current_config()
            self._go_to_step(2)

    def _on_convert_clicked(self) -> None:
        if self._is_running:
            return
        in_path = self.input_var.get().strip()
        if not in_path or not Path(in_path).exists():
            messagebox.showerror(self.tr("dlg_missing_title"), self.tr("dlg_missing_msg"))
            self._go_to_step(1)
            return
        self._go_to_step(3)
        self._start_conversion()

    def _refresh_summary(self) -> None:
        cfg = self._collect_config()
        in_name = Path(cfg.last_input_path).name if cfg.last_input_path else "—"
        out_name = cfg.last_output_path or default_output_for(cfg.last_input_path or "output.pptx")
        rtl_lbl = self.tr("rtl_on") if cfg.rtl else self.tr("rtl_off")
        mode_lbl = (
            self.tr("pill_offline")
            if (not cfg.api_key or cfg.mode == "offline")
            else f"BYOK AI ({cfg.ai_provider} / {cfg.ai_model})"
        )
        self.summary_file_var.set(self.tr("sum_file", inp=in_name, out=out_name))
        self.summary_typo_var.set(self.tr("sum_typo", font=cfg.font_name, rtl=rtl_lbl))
        self.summary_mode_var.set(self.tr("sum_mode", mode=mode_lbl))

    # ---- Drop Zone Canvas ----

    def _draw_drop_zone(self, hover: bool = False) -> None:
        p = self.pal
        c = self.drop_canvas
        c.delete("all")
        w = max(c.winfo_width(), 200)
        h = max(c.winfo_height(), 120)
        bg = p["DROP_HOVER"] if hover else p["DROP_BG"]
        border = p["DROP_BORDER_ACTIVE"] if hover else p["DROP_BORDER"]

        c.create_rectangle(2, 2, w - 2, h - 2, fill=bg, outline=border, width=2, dash=(6, 4))

        in_path = self.input_var.get().strip()
        has_file = bool(in_path and Path(in_path).exists())
        icon_glyph = FA_FILE_PPTX if has_file else FA_CLOUD_UPLOAD
        fa_icon = self._fa(icon_glyph, 28, p["ACCENT"])
        if fa_icon is not None:
            c.create_image(w // 2, h // 2 - 30, image=fa_icon)  # type: ignore[arg-type]
            title_y = h // 2 + 4
            sub_y = h // 2 + 28
        else:
            title_y = h // 2 - 12
            sub_y = h // 2 + 14

        if has_file:
            title_txt = self.tr("drop_title_selected", name=Path(in_path).name)
            sub_txt = self.tr("drop_sub_selected")
            title_color = p["ACCENT"]
        else:
            title_txt = self.tr("drop_title_dnd") if HAS_DND else self.tr("drop_title_click")
            sub_txt = self.tr("drop_sub")
            title_color = p["TEXT"]

        c.create_text(w // 2, title_y, text=title_txt, font=self._f(11, "bold"), fill=title_color)
        c.create_text(w // 2, sub_y, text=sub_txt, font=self._f(9), fill=p["MUTED"])

    def _refresh_drop_zone(self) -> None:
        in_path = self.input_var.get().strip()
        if in_path:
            self.file_pill_label.configure(text=f"PPTX: {Path(in_path).name}")
            if not self.file_pill_frame.winfo_ismapped():
                self.file_pill_frame.pack(fill=tk.X, pady=(0, 6))
        else:
            if self.file_pill_frame.winfo_ismapped():
                self.file_pill_frame.pack_forget()
        self._draw_drop_zone()

    # ---- Event handlers ----

    def _filter_fonts_on_type(self, _event: object = None) -> None:
        typed = self.font_var.get().strip().lower()
        if not typed:
            self.font_combo.configure(values=self.fonts)
            return
        filtered = [f for f in self.fonts if typed in f.lower()]
        self.font_combo.configure(values=filtered if filtered else self.fonts)

    def _on_drop_file(self, event: object) -> None:
        raw = getattr(event, "data", "")
        path = _parse_dnd_path(str(raw))
        if path:
            self._set_input_path(path)

    def _browse_input(self) -> None:
        if self._is_running:
            return
        initial_dir = str(Path(self.input_var.get()).parent) if self.input_var.get() else str(APP_DIR.parent)
        path = filedialog.askopenfilename(
            title=self.tr("btn_browse_pptx"),
            initialdir=initial_dir,
            filetypes=[("PowerPoint Presentations", "*.pptx"), ("All Files", "*.*")],
        )
        if path:
            self._set_input_path(path)

    def _browse_output(self) -> None:
        if self._is_running:
            return
        cur = self.output_var.get().strip()
        initial_dir = str(Path(cur).parent) if cur else str(APP_DIR.parent)
        initial_file = Path(cur).name if cur else "output_editable.pptx"
        path = filedialog.asksaveasfilename(
            title=self.tr("btn_change_out"),
            initialdir=initial_dir,
            initialfile=initial_file,
            defaultextension=".pptx",
            filetypes=[("PowerPoint Presentations", "*.pptx")],
        )
        if path:
            self.output_var.set(path)
            self._save_current_config()
            self._update_output_buttons()

    def _set_input_path(self, path: str) -> None:
        p = Path(path)
        if p.suffix.lower() != ".pptx":
            messagebox.showwarning(self.tr("dlg_bad_ext_title"), self.tr("dlg_bad_ext_msg"))
            return
        self.input_var.set(str(p))
        self.output_var.set(default_output_for(p))
        self._refresh_drop_zone()
        self._save_current_config()
        self._update_output_buttons()

    def _toggle_key_visibility(self) -> None:
        self._show_key = not self._show_key
        self.api_key_entry.configure(show="" if self._show_key else "•")
        self.toggle_key_btn.configure(text=self.tr("btn_hide") if self._show_key else self.tr("btn_show"))

    def _toggle_log(self) -> None:
        self._log_visible = not self._log_visible
        if self._log_visible:
            self.log_frame.pack(fill=tk.BOTH, expand=True)
            self.toggle_log_btn.configure(text=self.tr("btn_hide_log"))
        else:
            self.log_frame.pack_forget()
            self.toggle_log_btn.configure(text=self.tr("btn_show_log"))

    def _on_mode_changed(self, _event: object = None) -> None:
        self.mode_key = self._mode_key_from_label(self.mode_label_var.get())
        self._update_ai_fields_state()
        self._save_current_config()

    def _update_mode_pill(self) -> None:
        p = self.pal
        has_key = bool(self.api_key_var.get().strip())
        if self.mode_key == "offline" or not has_key:
            text, bg, fg = self.tr("pill_offline"), p["SUCCESS_BG"], p["SUCCESS_FG"]
        else:
            text, bg, fg = self.tr("pill_ai"), p["INFO_BG"], p["INFO_FG"]
        self.ai_status_pill.configure(text=text, bg=bg, fg=fg)
        self.header_pill.configure(text=text, bg=bg, fg=fg)

    def _update_ai_fields_state(self) -> None:
        if self.mode_key == "openai" and (not self.model_var.get().strip() or self.model_var.get().startswith("gemini")):
            self.model_var.set("gpt-4o-mini")
        elif self.mode_key == "gemini" and (not self.model_var.get().strip() or self.model_var.get().startswith("gpt")):
            self.model_var.set("gemini-2.5-flash")

        state = tk.DISABLED if self.mode_key == "offline" else tk.NORMAL
        self.api_key_entry.configure(state=state)
        self.model_combo.configure(state=state)
        self.base_url_entry.configure(state=state)
        self.toggle_key_btn.configure(state=state)
        self._update_mode_pill()

    def _collect_config(self) -> AppConfig:
        mode = self._mode_key_from_label(self.mode_label_var.get())
        self.mode_key = mode
        ai_provider = mode if mode in ("gemini", "openai") else (
            "openai" if self.model_var.get().strip().lower().startswith("gpt") else "gemini"
        )
        return AppConfig(
            font_name=self.font_var.get().strip() or "Arial",
            rtl=bool(self.rtl_var.get()),
            mode=mode,
            api_key=self.api_key_var.get().strip(),
            ai_provider=ai_provider,
            ai_model=self.model_var.get().strip() or "gemini-2.5-flash",
            ai_base_url=self.base_url_var.get().strip(),
            fallback_to_offline=bool(self.fallback_var.get()),
            last_input_path=self.input_var.get().strip(),
            last_output_path=self.output_var.get().strip(),
        )

    def _save_current_config(self) -> None:
        try:
            self.config = self._collect_config()
            save_config(self.config)
        except Exception:
            pass

    def _append_log(self, text: str) -> None:
        line = text.rstrip()
        self._log_lines.append(line)
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, line + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _restore_log_lines(self) -> None:
        if not self._log_lines:
            return
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.insert(tk.END, "\n".join(self._log_lines) + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _clear_log(self) -> None:
        self._log_lines.clear()
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _set_running_state(self, running: bool) -> None:
        self._is_running = running
        self.convert_btn.configure(state=tk.DISABLED if running else tk.NORMAL)
        self.prev_btn.configure(state=tk.NORMAL if (self.current_step > 1 and not running) else tk.DISABLED)
        self.cancel_btn.configure(state=tk.NORMAL if running else tk.DISABLED)
        self.browse_btn.configure(state=tk.DISABLED if running else tk.NORMAL)
        self.browse_out_btn.configure(state=tk.DISABLED if running else tk.NORMAL)
        self._update_output_buttons()

    def _update_output_buttons(self) -> None:
        out_path = self.output_var.get().strip()
        exists = bool(out_path and Path(out_path).exists())
        folder_exists = bool(out_path and Path(out_path).parent.exists())
        self.open_file_btn.configure(state=tk.NORMAL if (exists and not self._is_running) else tk.DISABLED)
        self.open_folder_btn.configure(state=tk.NORMAL if (folder_exists and not self._is_running) else tk.DISABLED)

    def _start_conversion(self) -> None:
        if self._is_running:
            return
        in_path = self.input_var.get().strip()
        if not in_path or not Path(in_path).exists():
            messagebox.showerror(self.tr("dlg_missing_title"), self.tr("dlg_missing_msg"))
            return

        out_path = self.output_var.get().strip() or default_output_for(in_path)
        self.output_var.set(out_path)
        cfg = self._collect_config()
        save_config(cfg)

        self._clear_log()
        self.progress_var.set(0.0)
        self._cancel_event.clear()
        self._set_running_state(True)

        mode_desc = self.tr("pill_offline") if (not cfg.api_key or cfg.mode == "offline") else f"AI ({cfg.ai_provider})"
        self._append_log(f"Input: {in_path}")
        self._append_log(f"Font: {cfg.font_name} | RTL: {cfg.rtl} | Engine: {mode_desc}")

        def worker() -> None:
            def on_progress(pct: float, msg: str) -> None:
                self._ui_queue.put(("progress", (pct, msg)))

            try:
                result = convert_pptx(
                    input_path=in_path,
                    output_path=out_path,
                    config=cfg,
                    progress_cb=on_progress,
                    cancel_flag=self._cancel_event,
                )
                self._ui_queue.put(("done", result))
            except InterruptedError:
                self._ui_queue.put(("cancelled", None))
            except Exception as exc:
                self._ui_queue.put(("error", str(exc)))

        self._worker_thread = threading.Thread(target=worker, daemon=True)
        self._worker_thread.start()

    def _cancel_conversion(self) -> None:
        if self._is_running:
            self._cancel_event.set()
            self.status_var.set(self.tr("status_cancelling"))
            self._append_log(self.tr("status_cancelling"))
            self.cancel_btn.configure(state=tk.DISABLED)

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self._ui_queue.get_nowait()
                if kind == "progress":
                    pct, msg = payload  # type: ignore[misc]
                    self.progress_var.set(float(pct))
                    self.status_var.set(f"{int(pct)}% — {msg}")
                    self._append_log(f"[{int(pct):3d}%] {msg}")
                elif kind == "done":
                    res: ConversionResult = payload  # type: ignore[assignment]
                    self.progress_var.set(100.0)
                    self.status_var.set(self.tr("status_done", count=res.slide_count, mode=res.mode_used))
                    self._append_log(f"Saved: {res.output_path}")
                    for w in res.warnings:
                        self._append_log(f"[WARN] {w}")
                    self._set_running_state(False)
                    messagebox.showinfo(
                        self.tr("dlg_done_title"),
                        self.tr("dlg_done_msg", count=res.slide_count, path=res.output_path),
                    )
                elif kind == "cancelled":
                    self.status_var.set(self.tr("status_cancelled"))
                    self._append_log(self.tr("status_cancelled"))
                    self._set_running_state(False)
                elif kind == "error":
                    err_msg = str(payload)
                    self.status_var.set(self.tr("status_error"))
                    self._append_log(f"[ERROR] {err_msg}")
                    self._set_running_state(False)
                    messagebox.showerror(self.tr("dlg_err_title"), err_msg)
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self._poll_queue)

    def _open_output_file(self) -> None:
        out_path = self.output_var.get().strip()
        if out_path and Path(out_path).exists():
            os.startfile(out_path)  # type: ignore[attr-defined]

    def _open_output_folder(self) -> None:
        out_path = self.output_var.get().strip()
        if out_path:
            folder = Path(out_path).parent
            if folder.exists():
                os.startfile(str(folder))  # type: ignore[attr-defined]

    def _on_close(self) -> None:
        self._save_current_config()
        save_ui_settings(self.ui_settings)
        if self._is_running:
            self._cancel_event.set()
        self.root.destroy()


def create_root() -> tk.Tk:
    """Create the Tk root window (TkinterDnD if available, else standard Tk)."""
    if HAS_DND and TkinterDnD is not None:
        try:
            return TkinterDnD.Tk()
        except Exception:
            pass
    return tk.Tk()


def main() -> None:
    _enable_dpi_awareness()
    root = create_root()
    ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
