"""End-to-end and unit tests for pptx_converter_app."""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
import zipfile
from io import BytesIO
from pathlib import Path
from unittest.mock import MagicMock, patch
from xml.etree import ElementTree as ET

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

APP_DIR = Path(__file__).resolve().parent.parent
WORKSPACE_DIR = APP_DIR.parent
SOURCE_PPTX = WORKSPACE_DIR / "باللغتين عربي انجليزي.pptx"

if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

from core import (  # noqa: E402
    AppConfig,
    convert_pptx,
    list_windows_fonts,
    load_config,
    save_config,
)
from core.ai_analyzer import (  # noqa: E402
    analyze_slide_ai,
    build_gemini_request,
    build_openai_request,
    parse_ai_slide_json,
)


def _create_subset_pptx(src_pptx: Path, dst_pptx: Path, num_slides: int = 3) -> None:
    """Create a valid multi-slide subset PPTX containing the first N slides of src_pptx."""
    src_prs = Presentation(str(src_pptx))
    dst_prs = Presentation()
    dst_prs.slide_width = src_prs.slide_width
    dst_prs.slide_height = src_prs.slide_height
    blank = dst_prs.slide_layouts[6]

    # Extract embedded images from src_pptx in slide order using core.extractor
    from core.extractor import extract_pptx_slides

    with tempfile.TemporaryDirectory(prefix="subset_extract_") as tmp_dir:
        _, _, img_paths = extract_pptx_slides(src_pptx, tmp_dir)
        for img_path in img_paths[:num_slides]:
            slide = dst_prs.slides.add_slide(blank)
            slide.shapes.add_picture(
                img_path, 0, 0, dst_prs.slide_width, dst_prs.slide_height
            )

    dst_prs.save(str(dst_pptx))


def _audit_pptx(
    pptx_path: Path,
    expected_slides: int,
    expected_font: str,
    expected_rtl: bool,
) -> dict[str, int]:
    """Audit generated PPTX for slide count, dimensions, font, bold/regular, RTL, shapes, and images."""
    prs = Presentation(str(pptx_path))
    assert len(prs.slides) == expected_slides, (
        f"Expected {expected_slides} slides, got {len(prs.slides)}"
    )
    assert prs.slide_width == 12192000, f"Unexpected width: {prs.slide_width}"
    assert prs.slide_height == 6858000, f"Unexpected height: {prs.slide_height}"

    textboxes = 0
    auto_shapes = 0
    pictures = 0
    total_runs = 0
    bold_runs = 0
    regular_runs = 0
    total_paragraphs = 0
    expected_rtl_val = "1" if expected_rtl else "0"

    for s_idx, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pictures += 1
            elif shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
                textboxes += 1
            elif shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                auto_shapes += 1

            if shape.has_text_frame:
                for p in shape.text_frame.paragraphs:
                    if not p.text.strip():
                        continue
                    total_paragraphs += 1
                    pPr = p._p.find(qn("a:pPr"))
                    assert pPr is not None, f"Slide {s_idx}: missing a:pPr"
                    rtl_attr = pPr.get("rtl")
                    assert rtl_attr == expected_rtl_val, (
                        f"Slide {s_idx}: expected rtl={expected_rtl_val!r}, got {rtl_attr!r}"
                    )
                    for run in p.runs:
                        if not run.text.strip():
                            continue
                        total_runs += 1
                        if run.font.bold:
                            bold_runs += 1
                        else:
                            regular_runs += 1
                        rPr = run._r.find(qn("a:rPr"))
                        assert rPr is not None, f"Slide {s_idx}: missing a:rPr"
                        for tag in ("a:latin", "a:cs", "a:ea"):
                            el = rPr.find(qn(tag))
                            assert el is not None, f"Slide {s_idx}: missing {tag}"
                            tf_name = el.get("typeface")
                            assert tf_name == expected_font, (
                                f"Slide {s_idx} {tag}: expected {expected_font!r}, got {tf_name!r}"
                            )

    return {
        "slides": len(prs.slides),
        "textboxes": textboxes,
        "auto_shapes": auto_shapes,
        "pictures": pictures,
        "paragraphs": total_paragraphs,
        "runs": total_runs,
        "bold_runs": bold_runs,
        "regular_runs": regular_runs,
    }


class TestConfigAndFonts(unittest.TestCase):
    def test_load_save_roundtrip_and_invalid_json(self) -> None:
        with tempfile.TemporaryDirectory(prefix="cfg_test_") as tmp_dir:
            cfg_path = Path(tmp_dir) / "config.json"

            # Missing file returns valid default AppConfig
            default_cfg = load_config(cfg_path)
            self.assertIsInstance(default_cfg, AppConfig)
            self.assertTrue(bool(default_cfg.font_name))

            # Save custom config and reload
            custom = AppConfig(
                font_name="Segoe UI",
                rtl=False,
                mode="offline",
                api_key="",
                ai_provider="openai",
                ai_model="gpt-4o",
                ai_base_url="https://example.com/v1",
                fallback_to_offline=False,
                last_input_path="C:/in.pptx",
                last_output_path="C:/out_editable.pptx",
            )
            saved_path = save_config(custom, cfg_path)
            self.assertEqual(saved_path, cfg_path)
            loaded = load_config(cfg_path)
            self.assertEqual(loaded, custom)

            # Corrupt JSON falls back cleanly without raising
            cfg_path.write_text("{not valid json", encoding="utf-8")
            fallback_cfg = load_config(cfg_path)
            self.assertIsInstance(fallback_cfg, AppConfig)

    def test_list_windows_fonts(self) -> None:
        fonts = list_windows_fonts()
        self.assertIsInstance(fonts, list)
        self.assertGreater(len(fonts), 10)
        lower_fonts = {f.casefold() for f in fonts}
        self.assertIn("arial", lower_fonts)
        self.assertEqual(fonts, sorted(fonts, key=lambda s: s.casefold()))


class TestAIAnalyzerMocked(unittest.TestCase):
    def test_build_gemini_request(self) -> None:
        url, headers, body = build_gemini_request(
            image_b64="QUJD",
            model="gemini-2.5-flash",
            api_key="test-gemini-key",
        )
        self.assertIn("gemini-2.5-flash:generateContent", url)
        self.assertIn("key=test-gemini-key", url)
        self.assertEqual(headers["Content-Type"], "application/json")
        parts = body["contents"][0]["parts"]
        self.assertEqual(parts[1]["inline_data"]["data"], "QUJD")
        self.assertEqual(
            body["generationConfig"]["responseMimeType"], "application/json"
        )

    def test_build_openai_request(self) -> None:
        url, headers, body = build_openai_request(
            image_b64="QUJD",
            model="gpt-4o-mini",
            api_key="test-openai-key",
            base_url="https://custom.endpoint/v1/",
        )
        self.assertEqual(url, "https://custom.endpoint/v1/chat/completions")
        self.assertEqual(headers["Authorization"], "Bearer test-openai-key")
        self.assertEqual(body["model"], "gpt-4o-mini")
        self.assertEqual(body["response_format"], {"type": "json_object"})
        img_url = body["messages"][1]["content"][1]["image_url"]["url"]
        self.assertEqual(img_url, "data:image/png;base64,QUJD")

    def test_parse_ai_slide_json_and_mocked_urlopen(self) -> None:
        with tempfile.TemporaryDirectory(prefix="ai_test_") as tmp_dir:
            tmp = Path(tmp_dir)
            img_path = tmp / "slide_01.png"
            assets_dir = tmp / "assets"
            assets_dir.mkdir()
            Image.new("RGB", (400, 225), (255, 255, 255)).save(img_path)

            sample_payload = {
                "background_hex": "#FFFFFF",
                "shapes": [
                    {
                        "kind": "round_rect",
                        "x": 0.05,
                        "y": 0.2,
                        "w": 0.4,
                        "h": 0.5,
                        "fill_hex": "#F8FAFC",
                        "border_hex": "#E2E8F0",
                    }
                ],
                "images": [
                    {"label": "logo", "x": 0.8, "y": 0.05, "w": 0.15, "h": 0.15}
                ],
                "text_blocks": [
                    {
                        "text": "عنوان تجريبي",
                        "x": 0.1,
                        "y": 0.05,
                        "w": 0.6,
                        "h": 0.1,
                        "is_heading": True,
                        "font_size_pt": 24,
                        "color_hex": "#1E293B",
                        "align": "right",
                    }
                ],
            }

            fenced = f"```json\n{json.dumps(sample_payload, ensure_ascii=False)}\n```"
            spec = parse_ai_slide_json(fenced, 1, img_path, assets_dir, provider="gemini")
            self.assertEqual(spec.background_hex, "#FFFFFF")
            self.assertEqual(len(spec.shapes), 1)
            self.assertEqual(len(spec.images), 1)
            self.assertTrue(Path(spec.images[0].image_path).exists())
            self.assertEqual(len(spec.text_blocks), 1)
            self.assertTrue(spec.text_blocks[0].is_heading)

            # Mock urlopen for Gemini
            gemini_resp = {
                "candidates": [
                    {"content": {"parts": [{"text": json.dumps(sample_payload)}]}}
                ]
            }
            mock_cm = MagicMock()
            mock_cm.__enter__.return_value.read.return_value = json.dumps(
                gemini_resp
            ).encode("utf-8")
            with patch("core.ai_analyzer.urllib.request.urlopen", return_value=mock_cm):
                ai_spec = analyze_slide_ai(
                    img_path, 1, assets_dir, api_key="fake-key", provider="gemini"
                )
            self.assertEqual(len(ai_spec.text_blocks), 1)


class TestOfflineEndToEnd(unittest.TestCase):
    def test_offline_multislide_arial_rtl_and_cairo_ltr(self) -> None:
        self.assertTrue(
            SOURCE_PPTX.exists(), f"Missing source PPTX: {SOURCE_PPTX}"
        )

        with tempfile.TemporaryDirectory(prefix="e2e_pptx_") as tmp_dir:
            tmp = Path(tmp_dir)
            subset_pptx = tmp / "subset_3slides.pptx"
            _create_subset_pptx(SOURCE_PPTX, subset_pptx, num_slides=3)

            # Run 1: Empty API key (auto -> offline), Arial, RTL=True
            out_arial = tmp / "subset_3slides_arial_editable.pptx"
            progress_events: list[tuple[float, str]] = []
            cfg_arial = AppConfig(
                font_name="Arial",
                rtl=True,
                mode="auto",
                api_key="",
            )
            res_arial = convert_pptx(
                subset_pptx,
                out_arial,
                cfg_arial,
                progress_cb=lambda p, m: progress_events.append((p, m)),
            )
            self.assertEqual(res_arial.mode_used, "offline")
            self.assertEqual(res_arial.slide_count, 3)
            self.assertEqual(res_arial.warnings, [])
            self.assertTrue(out_arial.exists())
            self.assertGreaterEqual(len(progress_events), 4)
            self.assertEqual(progress_events[-1][0], 100.0)

            stats_arial = _audit_pptx(
                out_arial, expected_slides=3, expected_font="Arial", expected_rtl=True
            )
            self.assertGreater(stats_arial["textboxes"], 0)
            self.assertGreater(stats_arial["auto_shapes"], 0)
            self.assertGreater(stats_arial["pictures"], 0)
            self.assertGreater(stats_arial["bold_runs"], 0)
            self.assertGreater(stats_arial["regular_runs"], 0)

            # Run 2: Empty API key (offline), Cairo, RTL=False
            out_cairo = tmp / "subset_3slides_cairo_editable.pptx"
            cfg_cairo = AppConfig(
                font_name="Cairo",
                rtl=False,
                mode="offline",
                api_key="",
            )
            res_cairo = convert_pptx(subset_pptx, out_cairo, cfg_cairo)
            self.assertEqual(res_cairo.mode_used, "offline")
            self.assertEqual(res_cairo.slide_count, 3)
            self.assertEqual(res_cairo.warnings, [])
            self.assertTrue(out_cairo.exists())

            stats_cairo = _audit_pptx(
                out_cairo, expected_slides=3, expected_font="Cairo", expected_rtl=False
            )
            self.assertGreater(stats_cairo["textboxes"], 0)
            self.assertGreater(stats_cairo["runs"], 0)


class TestAppInitialization(unittest.TestCase):
    def test_assets_and_launchers(self) -> None:
        logo_path = APP_DIR / "assets" / "logo.png"
        ico_path = APP_DIR / "assets" / "app.ico"
        self.assertTrue(logo_path.exists(), f"Missing {logo_path}")
        self.assertTrue(ico_path.exists(), f"Missing {ico_path}")

        with Image.open(logo_path) as logo_img:
            self.assertEqual(logo_img.size, (256, 256))
            self.assertEqual(logo_img.mode, "RGBA")

        with Image.open(ico_path) as ico_img:
            self.assertEqual(ico_img.format, "ICO")
            sizes = ico_img.info.get("sizes", set())
            self.assertIn((256, 256), sizes)
            self.assertIn((16, 16), sizes)

        run_bat = (APP_DIR / "run.bat").read_text(encoding="utf-8")
        self.assertIn("pythonw", run_bat)
        self.assertIn('start ""', run_bat)

        build_bat = (APP_DIR / "build_exe.bat").read_text(encoding="utf-8")
        self.assertIn("--windowed", build_bat)
        self.assertIn('--icon="assets\\app.ico"', build_bat)
        self.assertIn('--add-data "assets;assets"', build_bat)
        self.assertIn('--version-file="version_info.txt"', build_bat)
        self.assertIn('--name "PPTX-Editable-Converter"', build_bat)

        self.assertTrue((APP_DIR / "version_info.txt").exists())
        self.assertTrue((APP_DIR / "assets" / "fonts" / "Cairo.ttf").exists())
        self.assertTrue((APP_DIR / "assets" / "fonts" / "fa-solid-900.ttf").exists())

    def test_app_import_and_gui_init(self) -> None:
        import app as gui_app

        self.assertEqual(gui_app.THEMES["light"]["HEADER_BG"], "#1C232B")
        self.assertEqual(gui_app.THEMES["light"]["ACCENT"], "#0F6CBD")
        self.assertEqual(gui_app.THEMES["light"]["SUCCESS"], "#107C41")
        self.assertEqual(gui_app.THEMES["dark"]["BG"], "#11161D")
        self.assertEqual(gui_app.THEMES["dark"]["CARD_BG"], "#1B222C")
        self.assertEqual(gui_app.THEMES["dark"]["ACCENT"], "#2F81F7")
        self.assertEqual(
            set(gui_app.TRANSLATIONS["ar"].keys()),
            set(gui_app.TRANSLATIONS["en"].keys()),
        )
        app_src = (APP_DIR / "app.py").read_text(encoding="utf-8")
        self.assertNotIn("بايثون 100%", app_src)
        self.assertNotIn("100% Python", app_src)
        self.assertEqual(gui_app.ConverterApp.MAX_CONTENT_WIDTH, 1080)
        self.assertEqual(
            Path(gui_app.default_output_for("C:/demo/deck.pptx")).name,
            "deck_editable.pptx",
        )
        root = gui_app.create_root()
        root.withdraw()
        try:
            instance = gui_app.ConverterApp(root)
            orig_lang = instance.ui_lang
            orig_theme = instance.theme_name

            font_values = list(instance.font_combo["values"])
            self.assertGreater(len(font_values), 10)
            self.assertIn("Arial", font_values)
            self.assertIsNotNone(getattr(instance, "_logo_photo", None))
            self.assertIsNotNone(getattr(instance, "header_pill", None))
            self.assertEqual(getattr(instance, "ui_family", None), "Cairo")
            self.assertGreaterEqual(len(getattr(instance, "_fa_icons", {})), 10)

            # Force AR + Light and verify RTL nav packing
            if instance.ui_lang != "ar":
                instance.toggle_language()
            self.assertEqual(instance.ui_lang, "ar")
            self.assertEqual(instance.prev_btn.pack_info()["side"], "right")
            self.assertEqual(instance.next_btn.pack_info()["side"], "left")

            # Preserve input path across language & theme toggles
            instance.input_var.set("C:/demo/sample.pptx")
            instance.toggle_language()
            self.assertEqual(instance.ui_lang, "en")
            self.assertEqual(instance.input_var.get(), "C:/demo/sample.pptx")
            self.assertEqual(instance.prev_btn.pack_info()["side"], "left")
            self.assertEqual(instance.next_btn.pack_info()["side"], "right")

            prev_bg = instance.pal["BG"]
            instance.toggle_theme()
            self.assertNotEqual(instance.pal["BG"], prev_bg)

            # Tour dialog opens and closes cleanly
            instance.open_tour_dialog()
            self.assertIsNotNone(instance.tour_dialog)
            self.assertTrue(instance.tour_dialog.winfo_exists())
            instance.tour_dialog.destroy()

            # Wizard navigation checks
            self.assertEqual(instance.current_step, 1)
            self.assertEqual(str(instance.prev_btn["state"]), "disabled")
            instance._go_to_step(2)
            self.assertEqual(instance.current_step, 2)
            self.assertEqual(str(instance.prev_btn["state"]), "normal")
            instance._go_to_step(3)
            self.assertEqual(instance.current_step, 3)
            instance._on_prev()
            self.assertEqual(instance.current_step, 2)
            instance._on_prev()
            self.assertEqual(instance.current_step, 1)

            # Responsive centering at 1920px width
            evt = type("Evt", (), {"widget": root, "width": 1920})()
            instance._on_root_configure(evt)
            self.assertGreater(len(instance._responsive_inners), 0)
            for inner, _pady in instance._responsive_inners:
                if inner.winfo_exists():
                    self.assertEqual(int(inner.pack_info()["padx"]), 420)

            # Restore original UI preferences
            if instance.ui_lang != orig_lang:
                instance.toggle_language()
            if instance.theme_name != orig_theme:
                instance.toggle_theme()
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main(verbosity=2)
