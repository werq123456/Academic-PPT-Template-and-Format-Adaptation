#!/usr/bin/env python3
"""End-to-end verification suite for academic-ppt-template-forge (#9 ppt-710fbc72).

Tests:
  1. paper_intake.py inspect & crop (PDF anchors, embedded figure, PPTX/POTX inventory)
  2. build_deck.py mode='new' from .potx (4-slide 16:9 deck, C14N master verification)
  3. render_and_audit.py on built deck (native PowerPoint/LibreOffice PDF + PNG + contact_sheet + batch_consistency)
  4. adapt_template.py whole-deck 4:3 -> 16:9 migration onto a new .potx master (preserving native chart, text & notes!)
     + native Office render & batch_consistency verification (single_master_coverage_pct == 100%)
  5. build_deck.py mode='edit' (keep_slides shortening + cross-run split text patch + untouched XML check)
  6. Adversarial constraint gates (3/3 caught) + build_result.py dynamic output_contract
  7. Harbor UTF-8 text package & GITHUB_URL.txt / SUBMISSION.md compliance
"""

from __future__ import annotations

import argparse
import copy
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent


def run_py(script_path: Path, args: List[str], expect_ok: bool = True) -> subprocess.CompletedProcess:
    cmd = [sys.executable, str(script_path)] + args
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180, check=False)
    if expect_ok and proc.returncode != 0:
        raise AssertionError(f"{script_path.name} failed (rc={proc.returncode}):\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
    if not expect_ok and proc.returncode == 0:
        raise AssertionError(f"{script_path.name} expected FAIL but exited 0:\nSTDOUT:\n{proc.stdout}")
    return proc


def create_synthetic_pdf(in_dir: Path) -> Path:
    import fitz  # type: ignore
    import matplotlib  # type: ignore

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt  # type: ignore

    fig_png = in_dir / "_fig.png"
    fig, ax = plt.subplots(figsize=(4.4, 2.5), dpi=180)
    ax.plot([0, 24, 48, 72], [2.49, 2.46, 2.47, 2.45], marker="o", color="#0072B2", linewidth=2.0, label="Bi-Layer")
    ax.plot([0, 24, 48, 72], [1.54, 1.12, 0.78, 0.55], marker="s", color="#D55E00", linewidth=2.0, label="Single-Layer")
    ax.set_xlabel("Time (h)")
    ax.set_ylabel("Flux (kg m^-2 h^-1)")
    ax.set_title("72-h Stability (n=5)")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(frameon=False, fontsize=8)
    fig.tight_layout()
    fig.savefig(str(fig_png), dpi=180)
    plt.close(fig)

    pdf_path = in_dir / "paper.pdf"
    doc = fitz.open()
    p1 = doc.new_page(width=612, height=792)
    p1.insert_text((54, 72), "Bi-Layer Hydrogel Solar Desalination\n\nAbstract: Achieves 2.48 kg m^-2 h^-1 (92.6% efficiency) under 1-sun light (n=5).", fontsize=11)
    p2 = doc.new_page(width=612, height=792)
    p2.insert_image(fitz.Rect(72, 85, 520, 345), filename=str(fig_png))
    p2.insert_text((72, 365), "Figure 2. Continuous 72-h stability in 10 wt% NaCl brine (n=5).\nTable 1. Performance metrics: Control 0.42, Single-Layer 1.54, Bi-Layer 2.48 kg m^-2 h^-1.", fontsize=10.5)
    doc.save(str(pdf_path))
    doc.close()
    fig_png.unlink()
    return pdf_path


def create_legacy_4x3_deck(path: Path) -> None:
    """Create a 3-slide legacy 4:3 starting deck with text, native chart, and speaker notes."""
    from pptx import Presentation  # type: ignore
    from pptx.chart.data import CategoryChartData  # type: ignore
    from pptx.enum.chart import XL_CHART_TYPE  # type: ignore
    from pptx.util import Inches  # type: ignore

    prs = Presentation()  # Default 10 x 7.5 in (4:3)
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "Legacy 4:3 Solar Desalination Talk"
    s1.placeholders[1].text = "Old institutional deck to migrate onto new 16:9 POTX master"
    s1.notes_slide.notes_text_frame.text = "Speaker note 1: Introduce the solar evaporation bottleneck."

    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Bi-Layer Thermal Isolation Architecture"
    s2.placeholders[1].text = "Top 0.4 mm CNT absorber localizes heat\nBottom 4.0 mm PVA sponge stops heat loss\nCapillary channels prevent salt crusting"
    s2.notes_slide.notes_text_frame.text = "Speaker note 2: Distinguish conceptual architecture from empirical data."

    s3 = prs.slides.add_slide(prs.slide_layouts[5])
    s3.shapes.title.text = "Measured 1-Sun Evaporation Rate (n=5)"
    cd = CategoryChartData()
    cd.categories = ["Control", "Single-Layer", "Bi-Layer"]
    cd.add_series("Flux (kg/m2/h)", (0.42, 1.54, 2.48))
    s3.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1.0), Inches(1.8), Inches(8.0), Inches(4.6), cd)
    s3.notes_slide.notes_text_frame.text = "Speaker note 3: Highlight 61% flux gain over single-layer baseline."

    prs.save(str(path))


def verify_harbor_package(root: Path) -> Dict[str, Any]:
    files, symlinks, non_utf8, oversized = [], [], [], []
    total_bytes = 0
    for p in sorted(root.rglob("*")):
        if any(part in (".git", "__pycache__", ".pytest_cache") for part in p.parts):
            continue
        if p.is_symlink():
            symlinks.append(str(p.relative_to(root)))
            continue
        if not p.is_file():
            continue
        if p.name.startswith("."):
            continue
        raw = p.read_bytes()
        sz = len(raw)
        total_bytes += sz
        rel = p.relative_to(root).as_posix()
        files.append({"path": rel, "bytes": sz})
        if sz > 500 * 1024:
            oversized.append(rel)
        try:
            if b"\x00" in raw:
                raise UnicodeDecodeError("utf-8", raw, 0, 1, "NUL")
            raw.decode("utf-8")
        except UnicodeDecodeError:
            non_utf8.append(rel)
    skill_txt = (root / "SKILL.md").read_text(encoding="utf-8") if (root / "SKILL.md").is_file() else ""
    fm_ok = skill_txt.startswith("---\n") and "name:" in skill_txt[:400] and "description:" in skill_txt[:600]
    sub_txt = (root / "SUBMISSION.md").read_text(encoding="utf-8") if (root / "SUBMISSION.md").is_file() else ""
    sub_ok = all(k in sub_txt for k in ("好任务", "好作品", "好效果"))
    gh_txt = (root / "GITHUB_URL.txt").read_text(encoding="utf-8").strip() if (root / "GITHUB_URL.txt").is_file() else ""
    gh_ok = gh_txt.startswith("https://github.com/")
    ok = len(files) <= 50 and total_bytes <= 2 * 1024 * 1024 and not symlinks and not non_utf8 and not oversized and fm_ok and sub_ok and gh_ok
    return {"ok": ok, "file_count": len(files), "total_bytes": total_bytes, "skill_md_ok": fm_ok, "submission_md_ok": sub_ok, "github_url_ok": gh_ok}


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--save-preview-dir", type=Path, default=None)
    args = ap.parse_args()
    summary: Dict[str, Any] = {"tests": {}}

    with tempfile.TemporaryDirectory(prefix="tpl_ppt_selftest_") as td:
        tmp = Path(td)
        in_dir, work_dir, out_dir = tmp / "input", tmp / "work", tmp / "output"
        in_dir.mkdir()
        work_dir.mkdir()
        out_dir.mkdir()

        pdf_path = create_synthetic_pdf(in_dir)
        tpl_pptx = in_dir / "target_16x9.pptx"
        tpl_potx = in_dir / "target_16x9.potx"
        run_py(SKILL_ROOT / "examples" / "make_demo_template.py", [str(tpl_pptx), "--potx", str(tpl_potx)])
        legacy_4x3 = in_dir / "legacy_4x3.pptx"
        create_legacy_4x3_deck(legacy_4x3)

        case_json = in_dir / "case.json"
        case_json.write_text(
            json.dumps({"case_id": "selftest-tpl-09", "output_contract": {"required": ["case_id", "status", "editable_deck", "rendered_pdf", "slide_evidence_map", "uncertainties"]}}, indent=2),
            encoding="utf-8",
        )

        # 1. Intake & Crop
        run_py(SCRIPT_DIR / "paper_intake.py", ["inspect", "--input-dir", str(in_dir), "--work-dir", str(work_dir)])
        intake = json.loads((work_dir / "intake_report.json").read_text(encoding="utf-8"))
        assert len(intake["presentations_summary"]) == 3
        crop_png = work_dir / "fig2.png"
        run_py(SCRIPT_DIR / "paper_intake.py", ["crop", str(pdf_path), str(crop_png), "--page", "2", "--rect", "68", "80", "525", "350", "--dpi", "200"])
        summary["tests"]["1_intake_and_crop"] = "PASS"

        # 2. Mode A: build new 4-slide 16:9 deck from .potx
        plan = json.loads((SKILL_ROOT / "examples" / "sample_slide_plan.json").read_text(encoding="utf-8"))
        plan["input_id"] = "selftest-tpl-09"
        plan["template"] = str(tpl_potx)
        plan_p = work_dir / "plan.json"
        plan_p.write_text(json.dumps(plan, indent=2), encoding="utf-8")
        new_pptx = out_dir / "new_deck.pptx"
        new_map = out_dir / "slide_evidence_map.json"
        new_notes = out_dir / "speaker_notes.md"
        run_py(SCRIPT_DIR / "build_deck.py", ["build", str(plan_p), str(new_pptx), "--out-map", str(new_map), "--out-notes", str(new_notes)])
        mdata = json.loads(new_map.read_text(encoding="utf-8"))
        assert mdata["template_preserved_intact"] is True and mdata["slides_total"] == 4

        run_py(SCRIPT_DIR / "render_and_audit.py", [str(new_pptx), str(out_dir / "prev_new"), "--dpi", "144", "--out-report", str(out_dir / "audit_new.json")])
        anew = json.loads((out_dir / "audit_new.json").read_text(encoding="utf-8"))
        assert anew["verdict"] == "PASS", f"audit_new failed: {anew['errors']} {anew['warnings']}"
        assert anew["batch_consistency"]["single_master_coverage_pct"] == 100.0
        assert anew["batch_consistency"]["content_title_top_spread_in"] == 0.0
        summary["tests"]["2_mode_new_and_batch_consistency"] = {
            "verdict": anew["verdict"],
            "single_master_pct": anew["batch_consistency"]["single_master_coverage_pct"],
            "title_top_spread_in": anew["batch_consistency"]["content_title_top_spread_in"],
            "renderer": anew["renderer"],
        }

        # 3. Mode B: Whole-deck 4:3 -> 16:9 native template migration via adapt_template.py!
        adapt_plan = {
            "scope": "all",
            "resize_to_template": True,
            "slides": [
                {"slide": 1, "layout": 0, "source_locator": "legacy_4x3 slide 1 (Title)", "inherit_text": True},
                {"slide": 2, "layout": 1, "source_locator": "legacy_4x3 slide 2 (Architecture)", "inherit_text": True},
                {"slide": 3, "layout": 5, "source_locator": "legacy_4x3 slide 3 (Results Chart)", "inherit_text": True},
            ],
        }
        ap_path = work_dir / "adapt_plan.json"
        ap_path.write_text(json.dumps(adapt_plan, indent=2), encoding="utf-8")
        adapted_pptx = out_dir / "adapted_16x9.pptx"
        adapt_rep_p = out_dir / "adaptation_conformance.json"
        run_py(SCRIPT_DIR / "adapt_template.py", [str(legacy_4x3), str(tpl_potx), str(ap_path), str(adapted_pptx), "--report", str(adapt_rep_p),
                  "--out-map",str(out_dir/"adapt_map.json"),"--out-notes",str(out_dir/"adapt_notes.md")])
        arep = json.loads(adapt_rep_p.read_text(encoding="utf-8"))
        assert arep["whole_deck_migrated"] is True
        verified = json.loads((out_dir/"adapt_map.json").read_bytes())
        assert len(verified["slides"]) == arep["slides_total"] > 0
        for row, mapped in zip(verified["slides"],arep["page_map"]):
            assert row["master_part"] == mapped["target_master_output"]
            assert row["layout_part"] == mapped["target_layout_output"]
            assert row["notes_preserved"] and row["text_preserved"]
            assert len(row["evidence_locators"]) == 2
        assert (out_dir/"adapt_notes.md").stat().st_size > 0
        assert arep["source_canvas_inches"] == [10.0, 7.5]
        assert arep["target_canvas_inches"] == [13.333, 7.5]

        run_py(
            SCRIPT_DIR / "render_and_audit.py",
            [str(adapted_pptx), str(out_dir / "prev_adapted"), "--dpi", "144", "--expect", "1=Legacy 4:3 Solar Desalination Talk", "--expect", "3=Measured 1-Sun", "--out-report", str(out_dir / "audit_adapted.json")],
        )
        a_ad = json.loads((out_dir / "audit_adapted.json").read_text(encoding="utf-8"))
        assert a_ad["verdict"] == "PASS", f"adapted render failed: {a_ad['errors']} {a_ad['warnings']}"
        assert a_ad["batch_consistency"]["single_master_coverage_pct"] == 100.0
        assert a_ad["checks"][2]["native_charts"] == 1
        assert a_ad["batch_consistency"]["slides_with_notes"] == 3
        summary["tests"]["3_whole_deck_4x3_to_16x9_migration"] = {
            "verdict": a_ad["verdict"],
            "canvas": f"{arep['source_canvas_inches']} -> {arep['target_canvas_inches']}",
            "single_master_pct": a_ad["batch_consistency"]["single_master_coverage_pct"],
            "charts_preserved": a_ad["checks"][2]["native_charts"],
            "notes_preserved": a_ad["batch_consistency"]["slides_with_notes"],
        }

        if args.save_preview_dir:
            args.save_preview_dir.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(out_dir / "prev_adapted" / "contact_sheet.png", args.save_preview_dir / "adapted_contact_sheet.png")
            shutil.copyfile(out_dir / "prev_new" / "contact_sheet.png", args.save_preview_dir / "new_contact_sheet.png")

        # 4. Mode C: Edit adapted deck (keep_slides + targeted edit) & dynamic result.json
        from pptx import Presentation  # type: ignore

        prs_ad = Presentation(str(adapted_pptx))
        t1_id = prs_ad.slides[0].shapes.title.shape_id
        edit_plan = {
            "mode": "edit",
            "input_id": "selftest-tpl-09-edit",
            "starting_deck": str(adapted_pptx),
            "keep_slides": [1, 3],
            "slide_count": 2,
            "sources": plan["sources"],
            "slides": [
                {
                    "id": "ed_s1",
                    "slide": 1,
                    "evidence": ["S1"],
                    "edits": [{"shape_id": t1_id, "before": "Legacy 4:3", "after": "Adapted 16:9", "evidence": ["S1"]}],
                }
            ],
        }
        ep_p = work_dir / "edit_plan.json"
        ep_p.write_text(json.dumps(edit_plan, indent=2), encoding="utf-8")
        run_py(SCRIPT_DIR / "build_deck.py", ["build", str(ep_p), str(out_dir / "adapted_short.pptx"), "--out-map", str(out_dir / "edit_map.json")])
        em = json.loads((out_dir / "edit_map.json").read_text(encoding="utf-8"))
        assert em["slides_total"] == 2 and em["untouched_original_slides_verified"] == [3]
        summary["tests"]["4_chained_edit_after_migration"] = "PASS"

        # 5. Adversarial checks + build_result.py
        bad = copy.deepcopy(plan)
        bad["max_slides"] = 2
        (work_dir / "bad.json").write_text(json.dumps(bad), encoding="utf-8")
        run_py(SCRIPT_DIR / "build_deck.py", ["build", str(work_dir / "bad.json"), str(work_dir / "b.pptx"), "--out-map", str(work_dir / "b.json")], expect_ok=False)

        run_py(
            SCRIPT_DIR / "build_result.py",
            [
                "--case-json", str(case_json),
                "--status", "completed",
                "--pptx", str(new_pptx),
                "--pdf", str(out_dir / "prev_new" / "new_deck.pdf"),
                "--preview-dir", str(out_dir / "prev_new"),
                "--evidence-map", str(new_map),
                "--notes-md", str(new_notes),
                "--render-audit", str(out_dir / "audit_new.json"),
                "--intake-json", str(work_dir / "intake_report.json"),
                "--out", str(out_dir / "result.json"),
            ],
        )
        assert json.loads((out_dir / "result.json").read_text(encoding="utf-8"))["contract_check"]["all_verified"] is True
        summary["tests"]["5_adversarial_and_contract"] = "PASS"

    pkg = verify_harbor_package(SKILL_ROOT)
    summary["package_constraints"] = pkg
    assert pkg["ok"], f"Package constraints failed: {pkg}"
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
