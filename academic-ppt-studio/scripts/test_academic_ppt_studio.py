#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Comprehensive unit & integration tests for academic-ppt-studio.

Covers:
1. SKILL.md YAML frontmatter limits (name <= 64, description <= 1024) & zero personal path leaks
2. extract_pdf_figures.py (inspect, render-crop with bbox/auto-trim/pad, grid)
3. check_de_ai.py (regression fixes, BOM utf-8-sig, --include-notes, --output)
4. audit_ppt_qa.py (--profile zstu / generic / native, --check-notes, --check-de-ai, --min-fill-ratio)
5. Optional workspace real-deck verification (skipped cleanly when detached)
"""

from __future__ import annotations

import io
import json
import re
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Pt

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import audit_ppt_qa  # noqa: E402
import check_de_ai  # noqa: E402
import extract_pdf_figures  # noqa: E402
import ppt_builder_core as core  # noqa: E402


def _create_sample_png(path: Path, size: tuple[int, int] = (200, 120), color=(30, 100, 200)) -> Path:
    im = Image.new("RGB", size, (255, 255, 255))
    draw = ImageDraw.Draw(im)
    draw.rectangle([20, 15, size[0] - 20, size[1] - 15], fill=color, outline=(0, 0, 0), width=2)
    im.save(str(path), "PNG")
    return path


def _create_sample_pdf(pdf_path: Path, png_path: Path) -> Path:
    import fitz

    doc = fitz.open()
    page1 = doc.new_page(width=595, height=842)
    page1.insert_text((50, 60), "Fig. 1 Overview of orthogonal screening platform", fontsize=12)
    page1.insert_image(fitz.Rect(60, 90, 360, 270), filename=str(png_path))

    page2 = doc.new_page(width=595, height=842)
    page2.insert_text((50, 60), "Fig. S1 Supporting calibration curve", fontsize=12)
    page2.draw_rect(fitz.Rect(80, 100, 320, 280), color=(0.1, 0.4, 0.8), fill=(0.9, 0.95, 1.0))

    doc.save(str(pdf_path))
    doc.close()
    return pdf_path


class TestSkillMetadataAndHygiene(unittest.TestCase):
    def test_frontmatter_limits_and_no_personal_paths(self) -> None:
        skill_md = (SKILL_ROOT / "SKILL.md").read_text(encoding="utf-8")
        m = re.match(r"^---\r?\n(.*?)\r?\n---", skill_md, flags=re.DOTALL)
        self.assertIsNotNone(m, "SKILL.md missing YAML frontmatter")
        fm = m.group(1)

        name_m = re.search(r"^name:\s*(.+)$", fm, flags=re.MULTILINE)
        self.assertIsNotNone(name_m)
        name_val = name_m.group(1).strip()
        self.assertEqual(name_val, "academic-ppt-studio")
        self.assertLessEqual(len(name_val), 64)

        desc_m = re.search(r"^description:\s*>-\s*\r?\n((?:\s+.+\r?\n?)+)", fm, flags=re.MULTILINE)
        self.assertIsNotNone(desc_m)
        desc_val = " ".join(line.strip() for line in desc_m.group(1).splitlines() if line.strip())
        self.assertGreater(len(desc_val), 50)
        self.assertLessEqual(len(desc_val), 1024)

        forbidden_markers = [
            "wenjie" + "jiang",
            "d:" + "\\desktop\\agent",
            "d:" + "/desktop/agent",
            "C:\\Users\\" + "wenjie",
        ]
        for file_path in SKILL_ROOT.rglob("*"):
            if not file_path.is_file():
                continue
            if file_path.suffix.lower() not in {".md", ".py", ".json", ".txt"}:
                continue
            text = file_path.read_text(encoding="utf-8-sig")
            low = text.lower()
            for marker in forbidden_markers:
                self.assertNotIn(
                    marker.lower(),
                    low,
                    f"Hardcoded personal path marker {marker!r} found in {file_path}",
                )


class TestExtractPdfFigures(unittest.TestCase):
    def test_inspect_render_crop_and_grid(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            img1 = _create_sample_png(tmp / "panel1.png", (240, 150), (20, 110, 180))
            img2 = _create_sample_png(tmp / "panel2.png", (180, 180), (190, 60, 70))
            pdf_path = _create_sample_pdf(tmp / "sample.pdf", img1)

            # 1. inspect
            inspect_json = tmp / "inspect.json"
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = extract_pdf_figures.main(["inspect", "--pdf", str(pdf_path), "--output", str(inspect_json)])
            self.assertEqual(rc, 0)
            self.assertTrue(inspect_json.exists())
            data = json.loads(inspect_json.read_text(encoding="utf-8"))
            self.assertEqual(data["page_count"], 2)
            self.assertIn("Fig. 1 Overview", data["pages"][0]["figure_captions"][0])
            self.assertEqual(len(data["pages"][0]["embedded_images"]), 1)

            # 2. render-crop normalized bbox
            crop_norm = tmp / "crop_norm.png"
            with redirect_stdout(io.StringIO()):
                rc = extract_pdf_figures.main(
                    [
                        "render-crop",
                        "--pdf",
                        str(pdf_path),
                        "--page",
                        "1",
                        "--bbox",
                        "0.08,0.08,0.70,0.40",
                        "--dpi",
                        "150",
                        "--pad",
                        "16",
                        "--output",
                        str(crop_norm),
                    ]
                )
            self.assertEqual(rc, 0)
            with Image.open(crop_norm) as im:
                self.assertGreater(im.width, 100)
                self.assertGreater(im.height, 80)
                # Top-left corner pixel must be pure white padding
                self.assertEqual(im.getpixel((0, 0)), (255, 255, 255))

            # 3. render-crop auto-trim (omit --bbox)
            crop_auto = tmp / "crop_auto.png"
            with redirect_stdout(io.StringIO()):
                rc = extract_pdf_figures.main(
                    [
                        "render-crop",
                        "--pdf",
                        str(pdf_path),
                        "--page",
                        "2",
                        "--dpi",
                        "150",
                        "--pad",
                        "12",
                        "--output",
                        str(crop_auto),
                    ]
                )
            self.assertEqual(rc, 0)
            with Image.open(crop_auto) as im:
                self.assertEqual(im.getpixel((0, 0)), (255, 255, 255))
                self.assertLess(im.width, 1000)

            # 4. grid stitching
            grid_png = tmp / "grid.png"
            with redirect_stdout(io.StringIO()):
                rc = extract_pdf_figures.main(
                    [
                        "grid",
                        "--inputs",
                        f"{img1},{img2}",
                        "--cols",
                        "2",
                        "--pad",
                        "16",
                        "--gap",
                        "16",
                        "--output",
                        str(grid_png),
                    ]
                )
            self.assertEqual(rc, 0)
            with Image.open(grid_png) as im:
                self.assertGreater(im.width, 400)
                self.assertEqual(im.getpixel((0, 0)), (255, 255, 255))


class TestCheckDeAiUpgrades(unittest.TestCase):
    def test_safe_window_compound_anchored_to_end(self) -> None:
        # "时间窗口" is safe, but the second "流式窗口" must NOT be masked by the earlier "时间窗口"
        findings = check_de_ai.check_text("时间窗口和流式窗口")
        codes = [f.code for f in findings]
        self.assertEqual(codes, ["FORBIDDEN_TERM_FLOW_WINDOW"])
        self.assertEqual(findings[0].level, "ERROR")

        findings2 = check_de_ai.check_text("时间窗口和普通窗口")
        self.assertEqual([f.code for f in findings2], ["FLOW_WINDOW_ALERT"])

    def test_pptx_run_newline_no_duplicate_ai_warning_and_include_notes(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            tb = slide.shapes.add_textbox(Pt(40), Pt(40), Pt(400), Pt(100))
            p = tb.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = "深入探讨\n第二行"

            # Add Speaker Notes with an AI cliché
            notes_tf = slide.notes_slide.notes_text_frame
            notes_tf.text = "综上所述，实验完成。"

            pptx_path = tmp / "dup_and_notes.pptx"
            prs.save(pptx_path)

            # Without --include-notes: 1 NEWLINE_IN_RUN + 1 AI_PHRASE_DEEP_DIVE (NOT 2!)
            f_no_notes = check_de_ai.check_file(pptx_path, include_notes=False)
            self.assertEqual(sum(1 for f in f_no_notes if f.code == "NEWLINE_IN_RUN"), 1)
            self.assertEqual(sum(1 for f in f_no_notes if f.code == "AI_PHRASE_DEEP_DIVE"), 1)
            self.assertEqual(sum(1 for f in f_no_notes if f.code == "AI_PHRASE_SUMMARY_CLICHE"), 0)

            # With --include-notes: picks up AI_PHRASE_SUMMARY_CLICHE in Notes
            f_with_notes = check_de_ai.check_file(pptx_path, include_notes=True)
            note_hits = [f for f in f_with_notes if "Notes/" in f.location]
            self.assertEqual(len(note_hits), 1)
            self.assertEqual(note_hits[0].code, "AI_PHRASE_SUMMARY_CLICHE")

    def test_bom_utf8_sig_and_cli_output_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            bom_json = tmp / "bom.json"
            bom_json.write_bytes(
                "\ufeff".encode("utf-8") + json.dumps({"note": "进行了深入研究"}, ensure_ascii=False).encode("utf-8")
            )
            out_report = tmp / "report.json"
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = check_de_ai.main(["--file", str(bom_json), "--output", str(out_report)])
            self.assertEqual(rc, 0)
            self.assertTrue(out_report.exists())
            self.assertIn("Report written to", buf.getvalue())
            payload = json.loads(out_report.read_text(encoding="utf-8"))
            self.assertEqual(payload["summary"]["warnings"], 1)


class TestAuditPptQaProfiles(unittest.TestCase):
    def _build_deck(
        self,
        out_pptx: Path,
        *,
        include_logo: bool = True,
        include_slide2_eval: bool = True,
        with_notes: bool = False,
        sparse_card: bool = False,
        solid_card: bool = False,
        page_numbers: list[int] | None = None,
    ) -> Path:
        prs = Presentation()
        prs.slide_width = Pt(core.CANVAS_WIDTH_PT)
        prs.slide_height = Pt(core.CANVAS_HEIGHT_PT)
        logo_blob = (SKILL_ROOT / "assets" / "zstu_logo.png").read_bytes()

        total_pages = 2
        for idx in range(1, total_pages + 1):
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            fill = slide.background.fill
            fill.solid()
            fill.fore_color.rgb = core.C_WHITE

            if include_logo:
                core.add_zstu_logo(slide, logo_blob)

            _, tf_t = core.add_textbox(slide, 200.0, 8.0, 560.0, 38.5, word_wrap=False)
            rt = tf_t.paragraphs[0].add_run()
            rt.text = "文献汇报" if include_slide2_eval else "科研汇报"
            core.format_run_custom(rt, size_pt=24.0, bold=True, color_rgb=core.C_NAVY, voice="title")

            _, tf_sub = core.add_textbox(slide, 28.0, 51.0, 892.0, 30.0, word_wrap=False)
            ps = tf_sub.paragraphs[0]
            r1 = ps.add_run()
            r1.text = "/ "
            core.format_run_custom(r1, size_pt=18.0, bold=True, color_rgb=core.C_BLUE, voice="title")
            sub_txt = "综合评价：核心体系评估" if (idx == 2 and include_slide2_eval) else f"第 {idx} 页实验结果"
            core.add_rich_runs(ps, sub_txt, size_pt=16.0, bold=True, color_rgb=core.C_NAVY, voice="title")

            if idx >= 2:
                card_h = 260.0 if sparse_card else 120.0
                if solid_card:
                    core.add_dashed_card(slide, 40.0, 110.0, 880.0, card_h, border_color=core.C_BLUE, dashed=False, fill_rgb=core.C_BG_BLUE_SOFT)
                    _, tf = core.add_textbox(slide, 54.0, 126.0, 852.0, card_h - 30.0, word_wrap=True)
                    used = [False]
                else:
                    _, _, _, tf, used = core.add_card_with_legend(
                        slide, 40.0, 110.0, 880.0, card_h, "核心发现", border_color=core.C_BLUE, padding=14.0
                    )
                core.add_fact_line(
                    tf,
                    used,
                    "① 定量测定：",
                    "在 OD_{600} = 0.6 条件下获得 10^{6} 文库，信号分离度提升 3.4 倍（PDB: 8X3A）。",
                )
                if not sparse_card:
                    core.add_fact_line(
                        tf,
                        used,
                        "② 催化对照：",
                        "反应在 25 °C 下进行 4 h，产物转化率达 82%，三组平行偏差低于 4%。",
                    )
                    core.add_judge_line(
                        tf,
                        used,
                        "【批判洞察】",
                        "未设无酶阴性对照时，高底物浓度下仍存在微弱背景水解干扰。",
                    )

            if page_numbers is None:
                core.add_centered_page_badge(slide, idx)
            elif idx <= len(page_numbers) and page_numbers[idx - 1] > 0:
                core.add_centered_page_badge(slide, page_numbers[idx - 1])

            if with_notes:
                slide.notes_slide.notes_text_frame.text = f"第 {idx} 页口播备注：本页展示定量结果与对照组边界。"

        prs.save(out_pptx)
        return out_pptx

    def test_zstu_generic_and_native_profiles(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)

            # 1. Strict ZSTU deck passes zstu
            zstu_pptx = self._build_deck(tmp / "zstu_ok.pptx", include_logo=True, include_slide2_eval=True)
            rep_zstu = audit_ppt_qa.run_audit(zstu_pptx, mode="lit", profile="zstu")
            self.assertTrue(rep_zstu["passed"], f"ZSTU audit failed: {rep_zstu['findings']}")

            # 2. Deck without ZSTU logo fails zstu, passes generic
            gen_pptx = self._build_deck(tmp / "gen_ok.pptx", include_logo=False, include_slide2_eval=False, with_notes=True)
            rep_fail_zstu = audit_ppt_qa.run_audit(gen_pptx, mode="lit", profile="zstu")
            self.assertFalse(rep_fail_zstu["passed"])
            self.assertIn("MISSING_ZSTU_LOGO", {f["code"] for f in rep_fail_zstu["findings"]})

            rep_gen = audit_ppt_qa.run_audit(
                gen_pptx, mode="lit", profile="generic", check_notes=True, check_de_ai_flag=True
            )
            self.assertTrue(rep_gen["passed"], f"Generic audit failed: {rep_gen['findings']}")
            self.assertEqual(rep_gen["notes_summary"]["slides_with_notes"], 2)

            # 3. Native deck with solid card passes native, catches discontinuous page number & forbidden term
            nat_ok = self._build_deck(
                tmp / "nat_ok.pptx", include_logo=False, include_slide2_eval=False, solid_card=True, page_numbers=[1, 2]
            )
            rep_nat_ok = audit_ppt_qa.run_audit(nat_ok, mode="lit", profile="native")
            self.assertTrue(rep_nat_ok["passed"], f"Native audit failed: {rep_nat_ok['findings']}")

            nat_bad_page = self._build_deck(
                tmp / "nat_bad_page.pptx", include_logo=False, include_slide2_eval=False, solid_card=True, page_numbers=[1, 9]
            )
            rep_bad_page = audit_ppt_qa.run_audit(
                nat_bad_page, mode="lit", profile="native", forbidden_terms=["催化对照"]
            )
            self.assertFalse(rep_bad_page["passed"])
            bad_codes = {f["code"] for f in rep_bad_page["findings"] if f["severity"] == "MAJOR"}
            self.assertIn("PAGE_NUMBER_DISCONTINUOUS", bad_codes)
            self.assertIn("FORBIDDEN_TERM", bad_codes)

            # 4. Sparse card triggers INFO LOW_CARD_FILL_RATIO
            sparse_pptx = self._build_deck(tmp / "sparse.pptx", sparse_card=True)
            rep_sparse = audit_ppt_qa.run_audit(sparse_pptx, mode="lit", profile="zstu", min_fill_ratio=0.45)
            self.assertIn("LOW_CARD_FILL_RATIO", {f["code"] for f in rep_sparse["findings"]})

    def test_optional_real_native_workspace_deck(self) -> None:
        workspace_root = SKILL_ROOT.parent.parent
        real_pptx = workspace_root / "MMPA大气水收集文献汇报_赵维一_原模板优化版.pptx"
        if not real_pptx.exists():
            self.skipTest("Workspace real native PPTX not present in detached environment")

        with tempfile.TemporaryDirectory() as tmpdir:
            out_json = Path(tmpdir) / "mmpa_qa.json"
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = audit_ppt_qa.main(
                    [
                        "--pptx",
                        str(real_pptx),
                        "--profile",
                        "native",
                        "--check-notes",
                        "--check-de-ai",
                        "--strict",
                        "--output",
                        str(out_json),
                    ]
                )
            self.assertEqual(rc, 0, f"Real native PPTX failed strict audit: {buf.getvalue()}")
            report = json.loads(out_json.read_text(encoding="utf-8"))
            self.assertTrue(report["passed"])
            self.assertEqual(report["notes_summary"]["slides_with_notes"], 13)
            self.assertEqual(report["de_ai_summary"]["errors"], 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
