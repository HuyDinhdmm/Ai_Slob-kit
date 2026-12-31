"""Regression tests for jp-corporate renderer quality and check_slide_slop detectors."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
PPTX_ADAPTER = ROOT / "skills" / "slide-slop" / "scripts" / "pptx_adapter.py"
SLOP_CHECKER = ROOT / "skills" / "slide-slop" / "scripts" / "check_slide_slop.py"


def _render_spec(tmp_path: Path, spec: dict, name: str = "deck") -> Path:
    spec_path = tmp_path / f"{name}.json"
    out_pptx = tmp_path / f"{name}.pptx"
    spec_path.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
    subprocess.run(
        [sys.executable, str(PPTX_ADAPTER), "--spec", str(spec_path), "--out", str(out_pptx)],
        check=True,
        capture_output=True,
        text=True,
    )
    return out_pptx


def _run_slop_check(pptx_path: Path, style_id: str = "jp-corporate") -> dict:
    proc = subprocess.run(
        [
            sys.executable,
            str(SLOP_CHECKER),
            "--target",
            str(pptx_path),
            "--style",
            style_id,
            "--no-write",
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    return json.loads(proc.stdout)


def test_cover_defaults_vary_by_deck_type_without_split_blocks(tmp_path: Path) -> None:
    """Word/text decks should not all fall into the same 44% wide 3-block split cover."""
    for deck_type in ("proposal_ringi", "company_intro", "business_plan"):
        spec = {
            "style_id": "jp-corporate",
            "language": "ja",
            "meta": {
                "title": "テスト資料",
                "subtitle": "サブタイトル",
                "date_stamp": "2026-12-31",
                "organization": "Example Corp",
                "deck_type": deck_type,
            },
            "slides": [{"index": 1, "layout": "cover", "title": "テスト資料"}],
        }
        out = _render_spec(tmp_path, spec, name=f"cover_{deck_type}")
        prs = Presentation(str(out))
        slide = prs.slides[0]
        # None of these defaults should draw the 44%-width (~5.86 in) full-height split block
        split_panels = [
            sh for sh in slide.shapes
            if sh.shape_type == 1 and 5.0 <= sh.width.inches <= 6.5 and sh.height.inches >= 7.0
        ]
        assert not split_panels, f"deck_type={deck_type} unexpectedly drew wide split panel"


def test_two_col_open_and_as_is_to_be_compact(tmp_path: Path) -> None:
    """two_col uses open typographic columns; as_is_to_be fits height to content."""
    spec = {
        "style_id": "jp-corporate",
        "language": "vi",
        "meta": {"title": "Test", "organization": "KDN"},
        "slides": [
            {
                "index": 1,
                "layout": "two_col",
                "title": "So sánh hai phương án",
                "columns": [
                    {"title": "Công việc cũ", "bullets": ["Nhập tay thủ công.", "Nhiều biểu mẫu."]},
                    {"title": "Hệ thống mới", "bullets": ["OCR theo trường.", "Quản lý phiên bản."]},
                ],
                "source_citation": "Báo cáo nội bộ Q4/2026",
            },
            {
                "index": 2,
                "layout": "as_is_to_be",
                "title": "Chuyển đổi quy trình",
                "columns": [
                    {"title": "Hiện trạng", "bullets": ["Duyệt thủ công."]},
                    {"title": "Đề xuất", "bullets": ["Tự động hóa đối chiếu."]},
                ],
            },
        ],
    }
    out = _render_spec(tmp_path, spec, name="two_col_check")
    prs = Presentation(str(out))

    # Slide 1 (two_col): zero large boxes
    s1_boxes = [sh for sh in prs.slides[0].shapes if sh.shape_type == 1 and sh.width.inches > 3.0 and sh.height.inches > 2.5]
    assert not s1_boxes, "two_col must use open layout without giant boxes"
    s1_text = "\n".join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
    assert "Nguồn: Báo cáo nội bộ Q4/2026" in s1_text

    # Slide 2 (as_is_to_be): compact panels (< 3.0 in for 1 bullet)
    s2_panels = [sh for sh in prs.slides[1].shapes if sh.shape_type == 1 and sh.width.inches > 4.0 and sh.height.inches > 1.0]
    assert len(s2_panels) == 2
    assert max(sh.height.inches for sh in s2_panels) < 3.0

    # Must pass check_slide_slop with 0 findings
    report = _run_slop_check(out)
    assert report["findings_count"] == 0, f"Unexpected findings: {report}"


def test_incomplete_matrix_converts_to_table_and_kpi_unit_spacing_and_closing_clean(tmp_path: Path) -> None:
    """Incomplete 2x2 matrix converts to table, CJK KPI units have no awkward space, closing strips citations, logo is capped."""
    logo_path = tmp_path / "company_logo.png"
    img = Image.new("RGBA", (800, 300), (0, 114, 178, 255))
    img.save(logo_path)

    spec = {
        "style_id": "jp-corporate",
        "language": "ja",
        "meta": {"title": "会社説明資料", "organization": "Example Inc."},
        "slides": [
            {
                "index": 1,
                "layout": "kpi_highlights",
                "title": "数字で見る実績",
                "kpis": [
                    {"label": "累計案件", "value": "600+件"},
                    {"label": "アプリDL", "value": "100万+DL"},
                ],
                "source_citation": "※2026年12月末時点・自社集計",
            },
            {
                "index": 2,
                "layout": "diagram_matrix",
                "title": "方式比較",
                "quadrants": [
                    {"name": "方式A", "players": ["高コスト"]},
                    {"name": "提案方式", "players": ["低コスト・高精度"], "highlight": True},
                    {"name": "", "players": ""},
                    {"name": "方式B", "players": ["精度不足"]},
                ],
            },
            {
                "index": 3,
                "layout": "bullets",
                "title": "拠点とロゴ",
                "bullets": ["東京本社：東京都豊島区南池袋 3-8-8 3F"],
                "images": [{"path": str(logo_path), "caption": "Example Inc."}],
            },
            {
                "index": 4,
                "layout": "closing",
                "title": "ご清聴ありがとうございました",
                "bullets": [
                    "東京都豊島区南池袋 3-8-8 3F",
                    "出典：会社紹介資料",
                ],
            },
        ],
    }
    out = _render_spec(tmp_path, spec, name="full_qa")
    prs = Presentation(str(out))

    # Slide 1: no awkward space in "100万+DL" or "600+件"
    s1_text = "\n".join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
    assert "100万+DL" in s1_text and "100 万" not in s1_text
    assert "600+件" in s1_text

    # Slide 2: incomplete matrix converted to native table (1 header + 3 rows)
    s2_tables = [sh for sh in prs.slides[1].shapes if sh.has_table]
    assert len(s2_tables) == 1 and len(s2_tables[0].table.rows) == 4

    # Slide 3: single bullet has no buChar, logo is capped nicely (< 4.6 in wide)
    s3_pics = [sh for sh in prs.slides[2].shapes if sh.shape_type == 13]
    assert len(s3_pics) == 1 and s3_pics[0].width.inches < 4.6
    s3_has_bullet = any(
        "buChar" in p._p.xml
        for sh in prs.slides[2].shapes if sh.has_text_frame
        for p in sh.text_frame.paragraphs
        if "東京本社" in p.text
    )
    assert not s3_has_bullet

    # Slide 4: closing slide stripped accidental 出典 line
    s4_text = "\n".join(sh.text_frame.text for sh in prs.slides[3].shapes if sh.has_text_frame)
    assert "出典" not in s4_text

    # Entire clean deck must pass check_slide_slop with 0 findings (no false-positive SLIDE-CITE-07 on address slide!)
    report = _run_slop_check(out)
    assert report["findings_count"] == 0, f"Unexpected findings: {report}"


def test_slop_checker_catches_filler_citation_giant_empty_box_and_empty_quadrant(tmp_path: Path) -> None:
    """check_slide_slop must actively catch filler citations, giant empty boxes, and empty 2x2 quadrants."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Slide 1: filler self-referential citation + giant empty box
    s1 = prs.slides.add_slide(blank)
    box = s1.shapes.add_shape(1, Inches(0.6), Inches(1.5), Inches(5.8), Inches(4.5))
    box.fill.solid()
    tb_in = s1.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(5.2), Inches(0.9))
    p = tb_in.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "短い箇条書き1行のみ"
    r.font.size = Pt(14)
    tb_cite = s1.shapes.add_textbox(Inches(0.6), Inches(6.7), Inches(8.0), Inches(0.3))
    r2 = tb_cite.text_frame.paragraphs[0].add_run()
    r2.text = "※ 会社紹介資料に基づく"
    r2.font.size = Pt(11)

    # Slide 2: 2x2 matrix with 1 completely empty quadrant
    s2 = prs.slides.add_slide(blank)
    coords = [(2.0, 1.5), (7.2, 1.5), (2.0, 4.1), (7.2, 4.1)]
    labels = ["RL / Fine-tune", "Reflexion", "", "CoT / ReAct"]
    for (lx, ty), lbl in zip(coords, labels):
        q = s2.shapes.add_shape(1, Inches(lx), Inches(ty), Inches(4.8), Inches(2.3))
        q.fill.solid()
        if lbl:
            r3 = q.text_frame.paragraphs[0].add_run()
            r3.text = lbl
            r3.font.size = Pt(13)

    bad_pptx = tmp_path / "bad_slop.pptx"
    prs.save(str(bad_pptx))

    report = _run_slop_check(bad_pptx)
    rules = set(report["rules_triggered"])
    assert "SLIDE-COPY-06" in rules, f"Failed to catch filler citation: {report}"
    assert "SLIDE-VIS-03" in rules, f"Failed to catch giant empty box / empty quadrant: {report}"
    assert report["findings_count"] >= 3, f"Expected >=3 findings (filler + empty box + empty quadrant), got {report}"


def test_pillars_diagram_compact_height_no_empty_chasm(tmp_path: Path) -> None:
    """pillars_diagram must fit height to actual bullets instead of stretching highlighted box & foot badges to the floor."""
    spec = {
        "style_id": "jp-corporate",
        "language": "ja",
        "meta": {"title": "事業領域", "organization": "Example Inc."},
        "slides": [
            {
                "index": 1,
                "layout": "pillars_diagram",
                "title": "事業領域と技術力",
                "columns": [
                    {"title": "ソフトウェア開発", "bullets": ["業務システム", "Webアプリ", "QA"], "foot": "一貫対応"},
                    {"title": "AI・先端技術", "bullets": ["生成AI", "画像認識", "独自OCR"], "foot": "1秒未満", "highlight": True},
                    {"title": "クラウド基盤", "bullets": ["導入支援", "設計・構築", "保守運用"], "foot": "AWS認定"},
                ],
            }
        ],
    }
    out = _render_spec(tmp_path, spec, name="pillars_compact")
    prs = Presentation(str(out))
    s1 = prs.slides[0]
    # Highlighted pillar border box should be compact (< 3.4 in), NOT 4.5+ in stretched to bottom!
    tall_boxes = [sh for sh in s1.shapes if sh.shape_type == 1 and sh.width.inches > 3.0 and sh.height.inches > 3.4]
    assert not tall_boxes, f"Highlighted pillar box stretched too tall: {[round(b.height.inches, 2) for b in tall_boxes]}"
    report = _run_slop_check(out)
    assert report["findings_count"] == 0, f"Unexpected findings: {report}"


def test_mvv_milestone_left_align_and_four_zones_and_cover_dedup(tmp_path: Path) -> None:
    """Enforce 4-zone content layout (Header -> Key Message -> Body -> Footer), left-aligned >=2-line descriptions, and cover org/presenter dedup."""
    from pptx.enum.text import PP_ALIGN

    spec = {
        "style_id": "jp-corporate",
        "language": "ja",
        "meta": {
            "title": "会社説明資料",
            "date_stamp": "2026-12-31",
            "organization": "Kaopiz Holdings JSC",
            "presenter": "Kaopiz Holdings JSC / Kaopiz Inc.",
            "deck_type": "company_intro",
        },
        "slides": [
            {"index": 1, "layout": "cover", "title": "会社説明資料"},
            {
                "index": 2,
                "layout": "mvv",
                "title": "創業背景と基本価値観",
                "lead_message": "日越協力の原点から、技術力と誠実さで顧客の変革を支える",
                "mvv": {
                    "mission": "専門性の高い技術力でデジタル変革を支援",
                    "vision": "ベトナムと日本をつなぐ先端技術パートナー",
                    "values": [
                        {"title": "プロフェッショナル", "desc": "ISO品質・セキュリティ基準に沿った誠実な開発体制と高い専門性を維持します"},
                        {"title": "イノベーション", "desc": "AI・生成AI・Web3などの新技術研究を継続し、実用的な価値を創出します"},
                        {"title": "効率と成果", "desc": "業務課題の本質を見極め、スピードと品質を両立した確実な成果を実現します"},
                    ],
                },
            },
            {
                "index": 3,
                "layout": "milestone_timeline",
                "title": "沿革・グループ展開",
                "lead_message": "2014年の設立以降、日本法人やR&D部門を順次拡大",
                "milestones": [
                    {"date": "2014年", "title": "Kaopiz設立", "detail": "ハノイ工科大学の日越協力プログラム出身者により創業しました"},
                    {"date": "2016年", "title": "日本法人設立", "detail": "東京に日本法人を開設し、日本企業との直接窓口を強化しました"},
                ],
            },
        ],
    }
    out = _render_spec(tmp_path, spec, name="four_zones_align")
    prs = Presentation(str(out))

    # Slide 1 (Cover): org not duplicated when presenter already contains org
    s1_text = "\n".join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
    assert s1_text.count("Kaopiz Holdings JSC") == 1, f"Duplicate org on cover:\n{s1_text}"

    # Slide 2 (MVV): 4 zones present (Header + Key Message + Body + Footer copyright & page num) + Value descs left-aligned
    s2 = prs.slides[1]
    s2_texts = "\n".join(sh.text_frame.text for sh in s2.shapes if sh.has_text_frame)
    assert "創業背景と基本価値観" in s2_texts
    assert "日越協力の原点から" in s2_texts
    assert "© Kaopiz Holdings JSC" in s2_texts
    assert "\n2" in s2_texts or any(sh.text_frame.text.strip() == "2" for sh in s2.shapes if sh.has_text_frame)
    for sh in s2.shapes:
        if sh.has_text_frame and "ISO品質・セキュリティ基準" in sh.text_frame.text:
            assert sh.text_frame.paragraphs[0].alignment == PP_ALIGN.LEFT

    # Slide 3 (Milestone): 2-line milestone descriptions are left-aligned
    s3 = prs.slides[2]
    for sh in s3.shapes:
        if sh.has_text_frame and "ハノイ工科大学" in sh.text_frame.text:
            assert sh.text_frame.paragraphs[0].alignment == PP_ALIGN.LEFT

    report = _run_slop_check(out)
    assert report["findings_count"] == 0, f"Unexpected findings: {report}"


def test_slop_checker_catches_missing_katakana_for_foreign_ceo_name(tmp_path: Path) -> None:
    """On Japanese slides, foreign representative names like '代表者：CEO Lê Văn Hoàng' without Katakana must be flagged."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s1.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(8.0), Inches(0.8))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = "代表者：CEO Lê Văn Hoàng"
    r.font.size = Pt(14)
    p = tmp_path / "missing_katakana.pptx"
    prs.save(str(p))

    report = _run_slop_check(p, style_id="jp-corporate")
    assert "SLIDE-COPY-06" in report["rules_triggered"], f"Expected SLIDE-COPY-06 for missing Katakana: {report}"


def test_slop_checker_catches_vietnamese_address_on_ja_slide_and_table_vertical_balance(tmp_path: Path) -> None:
    """Vietnamese diacritic addresses on Japanese slides must trigger SLIDE-COPY-06, and short tables must be vertically balanced."""
    spec = {
        "style_id": "jp-corporate",
        "language": "ja",
        "meta": {"title": "拠点", "organization": "Kaopiz Holdings JSC"},
        "slides": [
            {
                "index": 1,
                "layout": "table",
                "title": "グローバル拠点ネットワーク",
                "lead_message": "ベトナム・東京・シンガポール体制で展開",
                "table": {
                    "headers": ["拠点", "位置づけ", "所在地"],
                    "rows": [
                        ["ハノイ", "本社", "Tòa nhà Bắc Hà C14, phố Tố Hữu, Hà Nội"],
                        ["東京", "日本法人", "東京都豊島区南池袋3-8-8 3F"],
                    ],
                },
            }
        ],
    }
    out = _render_spec(tmp_path, spec, name="vi_addr_balance")
    prs = Presentation(str(out))
    tbl_shapes = [sh for sh in prs.slides[0].shapes if sh.has_table]
    assert len(tbl_shapes) == 1
    # Table should be optically centered down from lead_message (top >= 2.0 in, not glued at ~1.55 in)
    assert tbl_shapes[0].top.inches >= 1.95, f"Table glued too close to header: top={tbl_shapes[0].top.inches:.2f} in"

    report = _run_slop_check(out, style_id="jp-corporate")
    assert "SLIDE-COPY-06" in report["rules_triggered"], f"Expected SLIDE-COPY-06 for Vietnamese diacritics on JP slide: {report}"


def test_mvv_layout_accepts_columns_and_divider_has_copyright(tmp_path: Path) -> None:
    """layout='mvv' with columns[] must render values (never drop content and repeat title), and section_divider must include © copyright."""
    spec = {
        "style_id": "jp-corporate",
        "language": "ja",
        "meta": {"title": "会社説明資料", "organization": "Kaopiz Holdings JSC"},
        "slides": [
            {
                "index": 1,
                "layout": "mvv",
                "title": "基本価値観（MVV）",
                "lead_message": "3つの基本価値観を軸に推進",
                "columns": [
                    {"title": "プロフェッショナル", "bullets": ["ISO基準に沿った品質管理"]},
                    {"title": "イノベーション", "bullets": ["AI・生成AIの研究開発"]},
                    {"title": "効率性", "bullets": ["スピードと品質を両立"]},
                ],
            },
            {
                "index": 2,
                "layout": "section_divider",
                "section": "03",
                "title": "事業領域・技術力",
                "subtitle": "3領域と国際認証基盤",
            },
        ],
    }
    out = _render_spec(tmp_path, spec, name="mvv_cols_divider")
    prs = Presentation(str(out))
    s1_text = "\n".join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
    assert "プロフェッショナル" in s1_text and "イノベーション" in s1_text and "効率性" in s1_text
    assert s1_text.count("基本価値観（MVV）") == 1

    s2_text = "\n".join(sh.text_frame.text for sh in prs.slides[1].shapes if sh.has_text_frame)
    assert "© Kaopiz Holdings JSC" in s2_text


def test_toc_dedup_number_and_chart_categories_and_two_col_alt_keys(tmp_path: Path) -> None:
    """TOC strips duplicate leading numbers, chart accepts categories+series[].data, two_col accepts left/right dicts."""
    spec = {
        "style_id": "jp-corporate",
        "language": "ja",
        "meta": {"title": "稟議資料", "organization": "ReENE ENERGY"},
        "slides": [
            {
                "index": 1,
                "layout": "toc",
                "title": "目次",
                "lead_message": "結論・評価・予算の順で構成",
                "bullets": ["01. 結論・決裁要旨（P.3）", "02. 背景と現状課題（P.4）"],
            },
            {
                "index": 2,
                "layout": "two_col",
                "title": "背景と現状課題",
                "lead_message": "現行予測からの高度化が必要",
                "left": {"title": "現状課題", "items": ["気象急変時に誤差拡大"]},
                "right": {"title": "導入方針", "items": ["AI予測モデルへ移行"]},
            },
            {
                "index": 3,
                "layout": "chart",
                "title": "評価結果（精度）",
                "lead_message": "推奨案でMAPEを5.4%へ低減",
                "chart": {
                    "type": "column",
                    "title": "方式別MAPE",
                    "unit": "%",
                    "categories": ["ARIMA", "LSTM", "Hybrid"],
                    "series": [{"name": "MAPE", "data": [14.8, 9.6, 5.4]}],
                },
                "bullets": ["現行比-9.4pt改善"],
                "source_citation": "※2026年12月社内PoC評価結果",
            },
        ],
    }
    out = _render_spec(tmp_path, spec, name="toc_chart_twocol")
    prs = Presentation(str(out))

    # Slide 1 (TOC): no duplicate "01. " prefix
    s1_text = "\n".join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
    assert "01." not in s1_text and "結論・決裁要旨" in s1_text

    # Slide 2 (two_col with left/right): both columns rendered!
    s2_text = "\n".join(sh.text_frame.text for sh in prs.slides[1].shapes if sh.has_text_frame)
    assert "気象急変時に誤差拡大" in s2_text and "AI予測モデルへ移行" in s2_text

    # Slide 3 (chart with categories + series[].data): native chart actually created!
    s3_charts = [sh for sh in prs.slides[2].shapes if sh.has_chart]
    assert len(s3_charts) == 1, "Chart with categories/series[].data was silently skipped!"


def test_blank_body_detector_and_malformed_chart_fallback(tmp_path: Path) -> None:
    """Malformed chart falls back cleanly to table/bullets instead of blank half-slide, and slop checker catches blank-body slides."""
    spec = {
        "style_id": "jp-corporate",
        "language": "ja",
        "meta": {"title": "検証", "organization": "ReENE"},
        "slides": [
            {"index": 1, "layout": "cover", "title": "検証"},
            {
                "index": 2,
                "layout": "table_chart",
                "title": "代替案比較",
                "lead_message": "3方式を比較",
                "table": {"columns": ["方式", "判定"], "data": [["ARIMA", "△"], ["Hybrid", "◎"]]},
                "chart": {"type": "column"},  # malformed/empty chart -> must NOT leave right half blank!
            },
            {
                "index": 3,
                "layout": "timeline",
                "title": "沿革",
                "lead_message": "主要マイルストーン",
                "timeline": [{"date": "2024年", "title": "設立", "detail": "創業"}],
            },
        ],
    }
    out = _render_spec(tmp_path, spec, name="fallback_checks")
    prs = Presentation(str(out))
    # Slide 2: table uses full width (~12.1 in) because malformed chart was skipped cleanly!
    s2_tables = [sh for sh in prs.slides[1].shapes if sh.has_table]
    assert len(s2_tables) == 1 and s2_tables[0].width.inches > 10.0
    # Slide 3: timeline list routed to milestone renderer (rendered 2024年 + 設立)
    s3_text = "\n".join(sh.text_frame.text for sh in prs.slides[2].shapes if sh.has_text_frame)
    assert "2024年" in s3_text and "設立" in s3_text

    # Blank-body slide must be caught by check_slide_slop!
    blank_prs = Presentation()
    blank_prs.slide_width = Inches(13.333)
    blank_prs.slide_height = Inches(7.5)
    b1 = blank_prs.slides.add_slide(blank_prs.slide_layouts[6])
    b1.shapes.add_textbox(Inches(0.6), Inches(2.0), Inches(8.0), Inches(1.0)).text_frame.paragraphs[0].add_run().text = "Cover"
    b2 = blank_prs.slides.add_slide(blank_prs.slide_layouts[6])
    r_hdr = b2.shapes.add_textbox(Inches(0.6), Inches(0.36), Inches(10.0), Inches(0.5)).text_frame.paragraphs[0].add_run()
    r_hdr.text = "空のスライド"
    r_hdr.font.size = Pt(24)
    blank_path = tmp_path / "blank_body.pptx"
    blank_prs.save(str(blank_path))
    rep = _run_slop_check(blank_path, style_id="jp-corporate")
    assert "SLIDE-OVER-08" in rep["rules_triggered"], f"Expected SLIDE-OVER-08 for blank body slide: {rep}"


def test_cover_multiline_title_no_rule_overlap_and_single_legend_full_width_table(tmp_path: Path) -> None:
    """Explicit \\n in editorial cover title must not cause accent line to strike through line 2; 1-line legend keeps table full-width."""
    spec = {
        "style_id": "jp-corporate",
        "language": "ja",
        "meta": {"title": "再エネ発電量・需給予測 AI\nPoC 評価報告およびパイロット稟議", "organization": "ReENE ENERGY"},
        "slides": [
            {
                "index": 1,
                "layout": "cover",
                "cover_style": "editorial",
                "title": "再エネ発電量・需給予測 AI\nPoC 評価報告およびパイロット稟議",
                "subtitle": "全国45拠点の予測高度化に向けた導入判断",
            },
            {
                "index": 2,
                "layout": "table",
                "title": "方式比較",
                "lead_message": "3方式を比較",
                "table": {
                    "headers": ["評価軸", "現状維持", "LSTM", "Hybrid"],
                    "rows": [["MAPE", "14.8%", "9.6%", "5.4%"]],
                },
                "bullets": ["凡例：◎優秀 ○良好 △要改善 ×未達"],
            },
        ],
    }
    out = _render_spec(tmp_path, spec, name="cover_nl_and_legend_tbl")
    prs = Presentation(str(out))

    # Slide 1: title textbox height must accommodate 2 lines (>= 1.2 in), and accent rule must sit below it
    s1 = prs.slides[0]
    title_boxes = [sh for sh in s1.shapes if sh.has_text_frame and "パイロット稟議" in sh.text_frame.text]
    assert len(title_boxes) == 1
    assert title_boxes[0].height.inches >= 1.25, f"Cover 2-line title box too short ({title_boxes[0].height.inches:.2f} in)"
    title_bottom = title_boxes[0].top.inches + title_boxes[0].height.inches
    rules = [sh for sh in s1.shapes if sh.shape_type == 1 and sh.height.inches < 0.08 and sh.width.inches >= 2.0]
    assert rules and rules[0].top.inches >= title_bottom, f"Accent rule overlapped title: rule_y={rules[0].top.inches:.2f} < {title_bottom:.2f}"

    # Slide 2: single-line 凡例 bullet must keep table full-width (> 10 in), not cramped into 56% left column!
    s2_tables = [sh for sh in prs.slides[1].shapes if sh.has_table]
    assert len(s2_tables) == 1 and s2_tables[0].width.inches > 10.0
