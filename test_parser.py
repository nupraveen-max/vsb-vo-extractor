"""Unit tests for parser.py (VSB parsing and clean VO-only DOCX output)."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.shared import Pt
import pytest

from parser import (
    ExtractedRow,
    build_vo_only_docx,
    convert_vsb_file,
    default_output_path,
    parse_vsb_docx,
)


def _create_standard_vsb(
    path: Path,
    *,
    title_mode: str = "paragraph",
    include_appendix: bool = True,
) -> Path:
    doc = Document()

    if title_mode == "paragraph":
        doc.add_paragraph("Video Title: Faster Triage Workflow")
    elif title_mode == "heading":
        doc.add_heading("Faster Triage Workflow", level=1)
    elif title_mode == "two_col_table":
        meta = doc.add_table(rows=2, cols=2)
        meta.rows[0].cells[0].text = "Video Title"
        meta.rows[0].cells[1].text = "Faster Triage Workflow"
        meta.rows[1].cells[0].text = "Author"
        meta.rows[1].cells[1].text = "Team"
    elif title_mode == "single_cell_table":
        meta = doc.add_table(rows=1, cols=1)
        meta.rows[0].cells[0].text = "Video Title: Faster Triage Workflow\nDuration: 02:10"

    tbl = doc.add_table(rows=6, cols=3)
    hdr = tbl.rows[0].cells
    hdr[0].text = "Approved Template"
    hdr[1].text = "On-Screen Content (OST)"
    hdr[2].text = "Production Data"

    # Row 01: Intro bumper (no VO)
    r1 = tbl.rows[1].cells
    r1[0].text = "Row 01 | ~04s"
    r1[1].text = "Intro bumper card"
    r1[2].text = "Instructions to GD\nUse standard intro card."

    # Row 02: Single paragraph VO + trailing GD Instructions
    r2 = tbl.rows[2].cells
    r2[0].text = "Row 02 • 00:04"
    r2[1].text = "TITLE: Faster Triage\nBullets here"
    r2[2].text = (
        "Instructions to GD\nShow title card.\n"
        "VO / Audio Transcript\nWelcome to Faster Triage.\n"
        "GD Instructions\nHold for 2 seconds."
    )

    # Row 03: Multi-line VO + timestamp cue stopping line
    r3 = tbl.rows[3].cells
    r3[0].text = "row 3 | 00:15"
    r3[1].text = "Diagram"
    p_hdr = r3[2].paragraphs[0]
    p_hdr.text = "VO / Audio Transcript"
    r3[2].add_paragraph("First sentence of row three.")
    r3[2].add_paragraph("Second paragraph of row three.")
    r3[2].add_paragraph("00:22 cue")
    r3[2].add_paragraph("Show overlay arrow.")

    # Row 04: Notes stopping line
    r4 = tbl.rows[4].cells
    r4[0].text = "Row 04"
    r4[1].text = "Summary"
    r4[2].text = (
        "VO / Audio Transcript\nWrap-up narration here.\n"
        "Notes:\nCheck pronunciations.\n"
        "Cue: Fade out."
    )

    # Row 05: Outro bumper with "None" placeholder under VO header
    r5 = tbl.rows[5].cells
    r5[0].text = "Row 05 | Outro"
    r5[1].text = "End card"
    r5[2].text = "VO / Audio Transcript\nNone"

    if include_appendix:
        doc.add_heading("Appendix A: Reference Assets", level=1)
        app_tbl = doc.add_table(rows=2, cols=3)
        app_tbl.rows[0].cells[0].text = "Row"
        app_tbl.rows[0].cells[1].text = "OST"
        app_tbl.rows[0].cells[2].text = "Production Data"
        app_tbl.rows[1].cells[0].text = "Row 99"
        app_tbl.rows[1].cells[1].text = "Unused"
        app_tbl.rows[1].cells[2].text = "VO / Audio Transcript\nShould never appear."

    doc.save(str(path))
    return path


@pytest.mark.parametrize("title_mode", ["paragraph", "heading", "two_col_table", "single_cell_table"])
def test_title_extraction_variants(tmp_path: Path, title_mode: str) -> None:
    src = _create_standard_vsb(tmp_path / f"sample_{title_mode}.docx", title_mode=title_mode)
    title, rows = parse_vsb_docx(src)
    assert title == "Faster Triage Workflow"
    assert len(rows) == 5


def test_row_normalization_vo_extraction_and_appendix_stop(tmp_path: Path) -> None:
    src = _create_standard_vsb(tmp_path / "Faster_Triage_VSB.docx", include_appendix=True)
    title, rows = parse_vsb_docx(src)

    assert title == "Faster Triage Workflow"
    assert [r.row_label for r in rows] == ["ROW 01", "ROW 02", "ROW 03", "ROW 04", "ROW 05"]

    assert not rows[0].has_transcript
    assert rows[1].transcript_paragraphs == ("Welcome to Faster Triage.",)
    assert rows[2].transcript_paragraphs == (
        "First sentence of row three.",
        "Second paragraph of row three.",
    )
    assert rows[3].transcript_paragraphs == ("Wrap-up narration here.",)
    assert not rows[4].has_transcript


def test_intentional_blank_line_preserved_inside_transcript(tmp_path: Path) -> None:
    src = tmp_path / "multiline.docx"
    doc = Document()
    doc.add_paragraph("Video Title: Multi-Paragraph VO")
    tbl = doc.add_table(rows=2, cols=3)
    tbl.rows[0].cells[0].text = "Visual"
    tbl.rows[0].cells[1].text = "OST"
    tbl.rows[0].cells[2].text = "Production Data"
    tbl.rows[1].cells[0].text = "Row 01"
    tbl.rows[1].cells[1].text = "OST ignored"
    tbl.rows[1].cells[2].text = (
        "VO / Audio Transcript\nParagraph one.\n\nParagraph two.\n"
        "Cue: Next slide"
    )
    doc.save(str(src))

    title, rows = parse_vsb_docx(src)
    assert title == "Multi-Paragraph VO"
    assert rows[0].transcript_paragraphs == ("Paragraph one.", "", "Paragraph two.")


def test_appendix_inside_table_stops_extraction(tmp_path: Path) -> None:
    src = tmp_path / "appendix_in_table.docx"
    doc = Document()
    doc.add_paragraph("Video Title: Table Appendix Test")
    tbl = doc.add_table(rows=4, cols=3)
    tbl.rows[0].cells[0].text = "Row"
    tbl.rows[0].cells[1].text = "OST"
    tbl.rows[0].cells[2].text = "Production Data"
    tbl.rows[1].cells[0].text = "Row 01"
    tbl.rows[1].cells[2].text = "VO / Audio Transcript\nKeep this."
    tbl.rows[2].cells[0].text = "Appendix"
    tbl.rows[2].cells[2].text = "VO / Audio Transcript\nIgnore this."
    tbl.rows[3].cells[0].text = "Row 02"
    tbl.rows[3].cells[2].text = "VO / Audio Transcript\nAlso ignore."
    doc.save(str(src))

    _, rows = parse_vsb_docx(src)
    assert len(rows) == 1
    assert rows[0].row_label == "ROW 01"


def test_convert_vsb_file_output_format_and_path(tmp_path: Path) -> None:
    src = _create_standard_vsb(tmp_path / "Faster_Triage_VSB.docx")
    result = convert_vsb_file(src)

    expected_out = tmp_path / "Faster_Triage_VSB_VO_Only.docx"
    assert default_output_path(src) == expected_out
    assert result.output_path == expected_out
    assert result.output_path.exists()
    assert result.row_count == 5
    assert result.vo_block_count == 3

    out_doc = Document(str(result.output_path))
    assert len(out_doc.tables) == 0

    texts = [p.text for p in out_doc.paragraphs]
    assert texts == [
        "Faster Triage Workflow",
        "",
        "ROW 01",
        "",
        "ROW 02",
        "VO / Audio Transcript",
        "Welcome to Faster Triage.",
        "",
        "ROW 03",
        "VO / Audio Transcript",
        "First sentence of row three.",
        "Second paragraph of row three.",
        "",
        "ROW 04",
        "VO / Audio Transcript",
        "Wrap-up narration here.",
        "",
        "ROW 05",
    ]

    # Verify bold styling and title size (14-16pt)
    title_run = out_doc.paragraphs[0].runs[0]
    assert title_run.bold is True
    assert Pt(14) <= title_run.font.size <= Pt(16)

    row02_run = out_doc.paragraphs[4].runs[0]
    assert row02_run.bold is True

    vo_hdr_run = out_doc.paragraphs[5].runs[0]
    assert vo_hdr_run.bold is True

    vo_body_run = out_doc.paragraphs[6].runs[0]
    assert not vo_body_run.bold


def test_build_vo_only_docx_standalone(tmp_path: Path) -> None:
    out = tmp_path / "out_VO_Only.docx"
    rows = [
        ExtractedRow(1, "ROW 01", ()),
        ExtractedRow(2, "ROW 02", ("Hello world.",)),
    ]
    build_vo_only_docx("Demo Title", rows, out)
    doc = Document(str(out))
    assert [p.text for p in doc.paragraphs] == [
        "Demo Title",
        "",
        "ROW 01",
        "",
        "ROW 02",
        "VO / Audio Transcript",
        "Hello world.",
    ]
