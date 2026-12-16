"""Pure python-docx VSB parser and clean VO-only DOCX generator for VSB VO Extractor."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
from typing import Iterator

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.shared import Pt
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

APP_NAME = "VSB VO Extractor"
APP_VERSION = "1.0.0"

_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

APPENDIX_HEADING_RE = re.compile(
    r"^\s*appendix(?:\s+[a-z0-9]+)?(?:\s*[:.\-–—].*)?$",
    re.IGNORECASE,
)

ROW_LABEL_RE = re.compile(
    r"^\s*row\s*[-#:]?\s*(\d+)\b",
    re.IGNORECASE,
)

EXPLICIT_TITLE_LINE_RE = re.compile(
    r"^\s*(?:video\s+title|module\s+title|lesson\s+title)\s*[:\-–—|]\s*(.+?)\s*$",
    re.IGNORECASE,
)

EXPLICIT_TITLE_LABEL_ONLY_RE = re.compile(
    r"^\s*(?:video\s+title|module\s+title|lesson\s+title|title)\s*[:\-–—]?\s*$",
    re.IGNORECASE,
)

VISUAL_STORYBOARD_PREFIX_RE = re.compile(
    r"^\s*(?:visual\s+storyboard|vsb)\s*[|:\-–—]\s*(.+?)\s*$",
    re.IGNORECASE,
)

GENERIC_STORYBOARD_BANNER_RE = re.compile(
    r"^\s*(?:visual\s+storyboard|storyboard|vsb)\s*$",
    re.IGNORECASE,
)

METADATA_BOILERPLATE_RE = re.compile(
    r"^\s*(?:"
    r"estimated\s+vo|"
    r"total\s+estimated|"
    r"duration\s*:|"
    r"video\s+code\s*:|"
    r"version\s*:|"
    r"date\s*:|"
    r"author\s*:|"
    r"visuals\s*:|"
    r"pace\s*:|"
    r"narration\s*:|"
    r"thumbnails\s+show|"
    r"approved\s+template|"
    r"on-screen\s+content|"
    r"production\s+data"
    r")\b",
    re.IGNORECASE,
)

OST_TITLE_LINE_RE = re.compile(
    r"^\s*title\s*[:\-–—]\s*(.+?)\s*$",
    re.IGNORECASE,
)

VO_HEADER_RE = re.compile(
    r"^\s*(?:vo|voice\s*over|voiceover)\s*/\s*(?:audio\s*)?transcript\s*(?:[:\-–—]\s*(.*))?$",
    re.IGNORECASE,
)

STOP_LABEL_RE = re.compile(
    r"^\s*(?:"
    r"(?:instructions?\s+(?:to|for)\s+(?:gd|graphic\s+designer)|gd\s+instructions?|graphic\s+designer\s+instructions?)(?:\s*[:\-–—|].*|\s*$)|"
    r"(?:(?:production|editor|audio|visual|gd|template)\s+)?notes(?:\s*[:\-–—|].*|\s*$)|"
    r"(?:(?:audio|visual)\s+)?cues?(?:\s+\d+)?(?:\s*[:\-–—|].*|\s*$)|"
    r"(?:\[\s*)?\d{1,2}:\d{2}(?::\d{2})?(?:\.\d+)?(?:\s*\])?\s*(?:[-–—:|]\s*)?(?:cues?|sfx|music|audio\s+cue|visual\s+cue)\b.*|"
    r"script\s+production\s+markers?(?:\s*[:\-–—|].*|\s*$)|"
    r"(?:reference\s+)?links?(?:\s*[:\-–—|].*|\s*$)|"
    r"references?(?:\s*[:\-–—|].*|\s*$)|"
    r"(?:ost|on[- ]screen\s+text|sfx|sound\s+effects?|music|visuals?|template)(?:\s*[:\-–—|].*|\s*$)"
    r")",
    re.IGNORECASE,
)

NO_VO_PLACEHOLDERS = {
    "none",
    "n a",
    "na",
    "no vo",
    "no voiceover",
    "no voice over",
    "no narration",
    "no spoken narration",
    "no audio",
    "silent",
    "silence",
    "music only",
    "instrumental",
    "tbd",
}


@dataclass(frozen=True)
class ExtractedRow:
    """Single storyboard row extracted from a VSB document."""

    row_number: int
    row_label: str
    transcript_paragraphs: tuple[str, ...]

    @property
    def has_transcript(self) -> bool:
        return any(line.strip() for line in self.transcript_paragraphs)


@dataclass(frozen=True)
class ExtractionResult:
    """Result summary for a converted VSB document."""

    source_path: Path
    output_path: Path
    video_title: str
    rows: tuple[ExtractedRow, ...]

    @property
    def row_count(self) -> int:
        return len(self.rows)

    @property
    def vo_block_count(self) -> int:
        return sum(1 for row in self.rows if row.has_transcript)


def _iter_block_items(doc: DocumentObject) -> Iterator[Paragraph | Table]:
    """Yield top-level Paragraph and Table elements in exact document order."""
    body = doc.element.body

    def _walk(container) -> Iterator[Paragraph | Table]:
        for child in container:
            if isinstance(child, CT_P):
                yield Paragraph(child, doc)
            elif isinstance(child, CT_Tbl):
                yield Table(child, doc)
            elif child.tag == f"{_W_NS}sdt":
                sdt_content = child.find(f"./{_W_NS}sdtContent")
                if sdt_content is not None:
                    yield from _walk(sdt_content)

    yield from _walk(body)


def _cell_lines(cell: _Cell) -> list[str]:
    """Return stripped lines across all paragraphs in a table cell, preserving blank lines."""
    lines: list[str] = []
    for para in cell.paragraphs:
        raw = para.text.replace("\r\n", "\n").replace("\r", "\n")
        parts = raw.split("\n")
        for part in parts:
            lines.append(part.strip())
    return lines


def _clean_single_line(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _is_appendix_paragraph(text: str) -> bool:
    stripped = text.strip()
    if not stripped or len(stripped) > 100:
        return False
    return bool(APPENDIX_HEADING_RE.match(stripped))


def _is_no_vo_placeholder(lines: list[str]) -> bool:
    joined = " ".join(line for line in lines if line).strip()
    if not joined:
        return True
    normalized = re.sub(r"[^a-z0-9]+", " ", joined.lower()).strip()
    return normalized in NO_VO_PLACEHOLDERS


def _detect_production_col_index(table: Table) -> int:
    """Identify the Production Data column index (defaults to 2, the 3rd column)."""
    if not table.rows:
        return 2
    header_cells = table.rows[0].cells
    for idx, cell in enumerate(header_cells):
        header_text = _clean_single_line(cell.text).lower()
        if "production data" in header_text or header_text in {"production", "audio / vo", "vo / audio"}:
            return idx
    return 2


def _extract_title_from_metadata_table(table: Table) -> str | None:
    """Extract Video Title from a top metadata table (single-cell or 2-column)."""
    for row in table.rows:
        cells = row.cells
        if not cells:
            continue

        # Check if this is already a storyboard row (don't confuse with metadata)
        first_cell_lines = [ln for ln in _cell_lines(cells[0]) if ln]
        if first_cell_lines and ROW_LABEL_RE.match(first_cell_lines[0]):
            return None

        # Deduplicate merged cells by underlying _tc element
        unique_cells: list[_Cell] = []
        seen_tcs = set()
        for cell in cells:
            tc_id = id(cell._tc)
            if tc_id not in seen_tcs:
                seen_tcs.add(tc_id)
                unique_cells.append(cell)

        # Two-column (or multi-column) key | value layout
        for idx, cell in enumerate(unique_cells[:-1]):
            cell_text = _clean_single_line(cell.text)
            if EXPLICIT_TITLE_LABEL_ONLY_RE.match(cell_text):
                val = _clean_single_line(unique_cells[idx + 1].text)
                if val:
                    return val

        # Single-cell "Video Title: <Title>" or "Video Title\n<Title>" layout
        for cell in unique_cells:
            lines = [ln for ln in _cell_lines(cell) if ln]
            for i, ln in enumerate(lines):
                m = EXPLICIT_TITLE_LINE_RE.match(ln)
                if m:
                    return _clean_single_line(m.group(1))
                if EXPLICIT_TITLE_LABEL_ONLY_RE.match(ln) and i + 1 < len(lines):
                    return _clean_single_line(lines[i + 1])

    return None


def _extract_video_title(
    doc: DocumentObject,
    top_paragraphs: list[Paragraph],
    top_tables: list[Table],
    fallback_rows_title: str | None,
    source_path: Path,
) -> str:
    """Resolve Video Title using explicit metadata labels first, then document headings."""
    # 1. Explicit "Video Title: <Title>" in top paragraphs
    for i, para in enumerate(top_paragraphs):
        text = _clean_single_line(para.text)
        if not text:
            continue
        m = EXPLICIT_TITLE_LINE_RE.match(text)
        if m:
            return _clean_single_line(m.group(1))
        if EXPLICIT_TITLE_LABEL_ONLY_RE.match(text):
            for nxt in top_paragraphs[i + 1 :]:
                nxt_text = _clean_single_line(nxt.text)
                if nxt_text:
                    return nxt_text

    # 2. Explicit "Video Title" in top metadata tables
    for tbl in top_tables:
        found = _extract_title_from_metadata_table(tbl)
        if found:
            return found

    # 3. Fallback: "Visual Storyboard | <Title>" or Title/Heading styled paragraph
    for para in top_paragraphs:
        text = _clean_single_line(para.text)
        if not text:
            continue
        m = VISUAL_STORYBOARD_PREFIX_RE.match(text)
        if m:
            candidate = _clean_single_line(m.group(1))
            if candidate:
                return candidate

    # Check explicitly styled Title / Heading 1 top paragraphs (ignoring generic banner)
    for para in top_paragraphs:
        text = _clean_single_line(para.text)
        if not text or GENERIC_STORYBOARD_BANNER_RE.match(text) or METADATA_BOILERPLATE_RE.match(text):
            continue
        style_name = (para.style.name or "").lower() if para.style else ""
        if any(tag in style_name for tag in ("title", "heading 1", "heading 2")):
            return text

    # First clean non-boilerplate top paragraph
    for para in top_paragraphs:
        text = _clean_single_line(para.text)
        if not text or GENERIC_STORYBOARD_BANNER_RE.match(text) or METADATA_BOILERPLATE_RE.match(text):
            continue
        return text

    # 4. Secondary fallback: OST "TITLE: ..." from a Video Title storyboard row
    if fallback_rows_title:
        return fallback_rows_title

    # 5. Core document properties title
    core_title = _clean_single_line(doc.core_properties.title or "")
    if core_title and not GENERIC_STORYBOARD_BANNER_RE.match(core_title):
        return core_title

    # 6. Final fallback: source filename stem
    stem = re.sub(r"[_-]+vsb$", "", source_path.stem, flags=re.IGNORECASE)
    return stem.replace("_", " ").strip() or source_path.stem


def extract_vo_transcript_from_cell(cell: _Cell) -> tuple[str, ...]:
    """Extract VO / Audio Transcript lines from a Production Data cell."""
    lines = _cell_lines(cell)
    if not lines:
        return ()

    vo_start_idx: int | None = None
    inline_first_line: str | None = None

    for idx, line in enumerate(lines):
        if not line:
            continue
        m = VO_HEADER_RE.match(line)
        if m:
            vo_start_idx = idx + 1
            tail = (m.group(1) or "").strip()
            if tail:
                inline_first_line = tail
            break

    if vo_start_idx is None:
        return ()

    collected: list[str] = []
    if inline_first_line:
        collected.append(inline_first_line)

    for line in lines[vo_start_idx:]:
        if line and STOP_LABEL_RE.match(line):
            break
        collected.append(line)

    # Trim leading and trailing blank lines
    while collected and not collected[0]:
        collected.pop(0)
    while collected and not collected[-1]:
        collected.pop()

    # Collapse consecutive blank lines to a single blank line
    normalized: list[str] = []
    prev_blank = False
    for line in collected:
        is_blank = not line
        if is_blank and prev_blank:
            continue
        normalized.append(line)
        prev_blank = is_blank

    if _is_no_vo_placeholder(normalized):
        return ()

    return tuple(normalized)


def parse_vsb_docx(source_path: str | Path) -> tuple[str, tuple[ExtractedRow, ...]]:
    """Parse a VSB .docx file and return (video_title, extracted_rows)."""
    path = Path(source_path)
    if not path.is_file():
        raise FileNotFoundError(f"VSB file not found: {path}")

    doc = Document(str(path))

    top_paragraphs: list[Paragraph] = []
    top_tables: list[Table] = []
    seen_storyboard_row = False
    stop_at_appendix = False

    extracted_rows: list[ExtractedRow] = []
    fallback_rows_title: str | None = None

    for block in _iter_block_items(doc):
        if stop_at_appendix:
            break

        if isinstance(block, Paragraph):
            text = block.text.strip()
            if _is_appendix_paragraph(text):
                stop_at_appendix = True
                break
            if not seen_storyboard_row:
                top_paragraphs.append(block)
            continue

        # Block is a Table
        table = block
        if not seen_storyboard_row:
            top_tables.append(table)

        prod_col_idx = _detect_production_col_index(table)

        for row in table.rows:
            cells = row.cells
            if not cells:
                continue

            col0_lines = [ln for ln in _cell_lines(cells[0]) if ln]
            if not col0_lines:
                continue

            first_col0 = col0_lines[0]
            if _is_appendix_paragraph(first_col0):
                stop_at_appendix = True
                break

            if len(cells) <= prod_col_idx or len(cells) < 3:
                continue

            # Ignore full-row merged banner cells unless they aren't merged across cols
            if cells[0]._tc is cells[prod_col_idx]._tc:
                continue

            row_match = ROW_LABEL_RE.match(first_col0)
            if not row_match:
                continue

            seen_storyboard_row = True
            row_number = int(row_match.group(1))
            row_label = f"ROW {row_number:02d}"

            # Capture OST TITLE: on Video Title slide as secondary title fallback
            if fallback_rows_title is None and "video title" in " ".join(col0_lines).lower():
                ost_lines = [ln for ln in _cell_lines(cells[1]) if ln]
                for ln in ost_lines:
                    tm = OST_TITLE_LINE_RE.match(ln)
                    if tm:
                        fallback_rows_title = _clean_single_line(tm.group(1))
                        break

            transcript = extract_vo_transcript_from_cell(cells[prod_col_idx])
            extracted_rows.append(
                ExtractedRow(
                    row_number=row_number,
                    row_label=row_label,
                    transcript_paragraphs=transcript,
                )
            )

    video_title = _extract_video_title(
        doc=doc,
        top_paragraphs=top_paragraphs,
        top_tables=top_tables,
        fallback_rows_title=fallback_rows_title,
        source_path=path,
    )
    return video_title, tuple(extracted_rows)


def build_vo_only_docx(
    video_title: str,
    rows: tuple[ExtractedRow, ...] | list[ExtractedRow],
    output_path: str | Path,
) -> Path:
    """Write a clean, plain-text-style VO-only Word document to output_path."""
    out_path = Path(output_path)
    doc = Document()

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(0)

    # Top Title: Bold, 15pt (14-16pt) + blank line
    title_para = doc.add_paragraph()
    title_run = title_para.add_run(video_title)
    title_run.bold = True
    title_run.font.name = "Calibri"
    title_run.font.size = Pt(15)

    doc.add_paragraph("")

    rows_list = list(rows)
    for idx, row in enumerate(rows_list):
        row_para = doc.add_paragraph()
        row_run = row_para.add_run(row.row_label)
        row_run.bold = True
        row_run.font.name = "Calibri"
        row_run.font.size = Pt(11)

        if row.has_transcript:
            header_para = doc.add_paragraph()
            header_run = header_para.add_run("VO / Audio Transcript")
            header_run.bold = True
            header_run.font.name = "Calibri"
            header_run.font.size = Pt(11)

            for line in row.transcript_paragraphs:
                if not line:
                    doc.add_paragraph("")
                else:
                    text_para = doc.add_paragraph()
                    text_run = text_para.add_run(line)
                    text_run.font.name = "Calibri"
                    text_run.font.size = Pt(11)

        if idx < len(rows_list) - 1:
            doc.add_paragraph("")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def default_output_path(source_path: str | Path) -> Path:
    """Compute <source_dir>/<stem>_VO_Only.docx."""
    src = Path(source_path)
    return src.with_name(f"{src.stem}_VO_Only.docx")


def convert_vsb_file(source_path: str | Path, output_path: str | Path | None = None) -> ExtractionResult:
    """Extract VO transcript from a VSB .docx file and save the _VO_Only.docx output."""
    src = Path(source_path)
    out = Path(output_path) if output_path is not None else default_output_path(src)
    video_title, rows = parse_vsb_docx(src)
    build_vo_only_docx(video_title=video_title, rows=rows, output_path=out)
    return ExtractionResult(
        source_path=src,
        output_path=out,
        video_title=video_title,
        rows=rows,
    )
