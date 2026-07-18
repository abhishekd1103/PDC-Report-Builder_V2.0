"""
TCC Coordination Report Generator (v2)
======================================
Streamlit web app that consumes:
  • Multiple TCC images in .EMF format, named  <PathID>_p.emf / <PathID>_ph.emf
    (Phase TCC) and, optionally,  <PathID>_g.emf  (Ground TCC).
  • One or more PDC settings workbooks (.xlsx). Each workbook name should
    begin with the corresponding PathID, e.g. "PH2-A1.0-Rec_PDC_...xlsx".
    The device type is inferred from the name ("...-Relay - Brief.xlsx" →
    Relay, "...-LV Circuit Breaker- Brief.xlsx" → LVCB); the two use different
    table layouts, both of which are reproduced. If there is a "Project Info"
    sheet, its fields are auto-loaded into the report metadata on first upload.

Report layout per path:
  Page 1 – A4 Portrait   →  Phase TCC (full page)
  Page 2 – A4 Portrait   →  Ground TCC (full page)  — only if a _g EMF exists
  Next   – A3 Landscape  →  Full settings table (with merged-cell header
                            preserved from Excel). When a path has no ground
                            TCC, this table follows directly after the phase TCC.
  → then a section break back to A4 Portrait for the next path.

Run:
    streamlit run app.py
"""

import io
import re
import struct
import tempfile
from dataclasses import dataclass, field
from datetime import datetime, date
from pathlib import Path
from typing import Optional, List, Dict

import streamlit as st
from openpyxl import load_workbook
from docx import Document
from docx.shared import Inches, Mm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ============================================================
# EMF support for python-docx (v1.2 has no native EMF handler)
# ============================================================
# python-docx's built-in image factory reads only 32 bytes and dispatches on
# signatures at offset 0-31. EMF's " EMF" signature sits at offset 40, so we
# add a fall-through that recognises EMF after the standard formats fail.
from docx.image.image import BaseImageHeader
from docx.image import exceptions as _docx_image_exceptions
import docx.image.image as _docx_image_module


class _EmfImageHeader(BaseImageHeader):
    """Parse an EMF (Enhanced Metafile) header for python-docx."""

    @classmethod
    def from_stream(cls, stream):
        stream.seek(0)
        data = stream.read(88)
        # Bounds RECT (device units): bytes 8..24
        left, top, right, bottom = struct.unpack("<iiii", data[8:24])
        # Frame RECT (0.01 mm units): bytes 24..40
        f_left, f_top, f_right, f_bottom = struct.unpack("<iiii", data[24:40])
        width_mm = (f_right - f_left) / 100
        height_mm = (f_bottom - f_top) / 100
        px_width = max(1, right - left + 1)
        px_height = max(1, bottom - top + 1)
        horz_dpi = int(round(px_width * 25.4 / width_mm)) if width_mm > 0 else 96
        vert_dpi = int(round(px_height * 25.4 / height_mm)) if height_mm > 0 else 96
        return cls(px_width, px_height, horz_dpi, vert_dpi)

    @property
    def content_type(self):
        return "image/x-emf"

    @property
    def default_ext(self):
        return "emf"


_original_image_factory = _docx_image_module._ImageHeaderFactory


def _patched_image_factory(stream):
    try:
        return _original_image_factory(stream)
    except _docx_image_exceptions.UnrecognizedImageError:
        pass
    stream.seek(0)
    data = stream.read(44)
    if len(data) >= 44 and data[40:44] == b" EMF":
        stream.seek(0)
        return _EmfImageHeader.from_stream(stream)
    raise _docx_image_exceptions.UnrecognizedImageError()


_docx_image_module._ImageHeaderFactory = _patched_image_factory
# ============================================================


# ============================================================
# Constants
# ============================================================

DEFAULT_SETTINGS_SHEET_HINTS = [
    "Relay", "LVCB_LVSST", "LVCB", "Breaker",
    "Settings", "PDC", "PDC Settings",
]

# Protective-device types inferred from the settings-workbook filename, and the
# human-readable label used for headings in the report.
DEVICE_LABELS = {"Relay": "Relay", "LVCB": "LV Circuit Breaker"}

# Standard Word paper sizes
A4_W, A4_H = Mm(210), Mm(297)
A3_W, A3_H = Mm(297), Mm(420)          # A3 portrait
A3_LAND_W, A3_LAND_H = A3_H, A3_W      # A3 landscape (420 × 297)


# ============================================================
# Filename parsing
# ============================================================

def parse_emf_filename(name: str):
    """
    Extract (path_id, kind) from an EMF filename.
    kind ∈ {'phase', 'ground', 'unknown'}.
      'PH2-A1.0_p.emf'  → ('PH2-A1.0', 'phase')
      'PH2-A2.0_ph.emf' → ('PH2-A2.0', 'phase')
      'PH2-A1.0_g.emf'  → ('PH2-A1.0', 'ground')

    Phase suffixes:  _p, _ph   (any case, e.g. _P, _Ph, _PH)
    Ground suffixes: _g, _gnd  (any case)
    The longer suffix is tested first so that '_ph' is not mistaken for '_p'.
    """
    stem = Path(name).stem
    low = stem.lower()
    for suf in ("_ph", "_p"):
        if low.endswith(suf):
            return stem[: -len(suf)], "phase"
    for suf in ("_gnd", "_g"):
        if low.endswith(suf):
            return stem[: -len(suf)], "ground"
    return stem, "unknown"


def detect_device_type(name: str) -> Optional[str]:
    """
    Infer the protective-device type from a settings-workbook filename.
      '...-Relay - Brief.xlsx'             → 'Relay'
      '...-LV Circuit Breaker- Brief.xlsx' → 'LVCB'
    Returns None when the type cannot be determined.
    """
    low = Path(name).stem.lower()
    if "lv circuit breaker" in low or "lvcb" in low:
        return "LVCB"
    if "relay" in low:
        return "Relay"
    return None


def match_excel_to_path(path_id: str, excel_files):
    """Longest-prefix match of Excel filename against path_id."""
    best = None
    best_len = 0
    for xf in excel_files:
        xstem = Path(xf.name).stem
        # Accept exact, or prefix followed by '-' or '_' or '.'
        if xstem == path_id or re.match(rf"^{re.escape(path_id)}[-_.]", xstem):
            if len(path_id) > best_len:
                best = xf
                best_len = len(path_id)
    if best:
        return best
    # Fallback: any Excel containing the path_id as a substring
    for xf in excel_files:
        if path_id in Path(xf.name).stem:
            return xf
    return None


# ============================================================
# Data model
# ============================================================

@dataclass
class TCCPath:
    identifier: str
    title: str
    phase_emf: Optional[object] = None
    ground_emf: Optional[object] = None
    excel_file: Optional[object] = None
    sheet_name: Optional[str] = None
    device_type: Optional[str] = None
    include: bool = True
    # Populated at generation time:
    phase_emf_path: Optional[Path] = None
    ground_emf_path: Optional[Path] = None
    wb: Optional[object] = None


def group_paths(emf_files, excel_files) -> List[TCCPath]:
    paths_dict: Dict[str, TCCPath] = {}
    for emf in emf_files:
        pid, kind = parse_emf_filename(emf.name)
        if pid not in paths_dict:
            paths_dict[pid] = TCCPath(identifier=pid, title=pid)
        p = paths_dict[pid]
        if kind == "phase":
            p.phase_emf = emf
        elif kind == "ground":
            p.ground_emf = emf
        else:
            # Unrecognised suffix – slot into whichever is empty
            if p.phase_emf is None:
                p.phase_emf = emf
            elif p.ground_emf is None:
                p.ground_emf = emf

    # Match Excel
    for pid, p in paths_dict.items():
        p.excel_file = match_excel_to_path(pid, excel_files)
        if p.excel_file is not None:
            p.device_type = detect_device_type(p.excel_file.name)

    # Sort by identifier for stable ordering
    return sorted(paths_dict.values(), key=lambda x: x.identifier)


def choose_settings_sheet(wb) -> Optional[str]:
    """Pick the most likely settings sheet."""
    if wb is None:
        return None
    for hint in DEFAULT_SETTINGS_SHEET_HINTS:
        for s in wb.sheetnames:
            if s.lower() == hint.lower():
                return s
    # Otherwise first sheet that isn't 'Project Info'
    for s in wb.sheetnames:
        if s.lower() != "project info":
            return s
    return wb.sheetnames[0] if wb.sheetnames else None


def extract_project_info(wb) -> dict:
    """Try to auto-fill project metadata from a 'Project Info' sheet."""
    if wb is None or "Project Info" not in wb.sheetnames:
        return {}
    ws = wb["Project Info"]
    label_map = {
        "project:": "project_name",
        "location:": "location",
        "contract:": "contract",
        "star view:": "star_view",
        "date:": "date",
        "revision:": "revision",
    }
    info = {}
    for row in ws.iter_rows():
        for cell in row:
            v = cell.value
            if v is None or not isinstance(v, str):
                continue
            key = v.strip().lower()
            if key not in label_map:
                continue
            # Find first non-empty cell to the right on same row
            for c in range(cell.column + 1, ws.max_column + 1):
                nv = ws.cell(cell.row, c).value
                if nv is not None and str(nv).strip() != "":
                    if isinstance(nv, (datetime, date)):
                        nv = nv.strftime("%d %B %Y")
                    info[label_map[key]] = str(nv)
                    break
    return info


# ============================================================
# DOCX low-level helpers
# ============================================================

def set_page(section, portrait: bool, size: str = "A4", margin_mm: float = 15):
    """Configure a Section for A4 portrait or A3 landscape."""
    if size == "A4" and portrait:
        section.orientation = WD_ORIENT.PORTRAIT
        section.page_width, section.page_height = A4_W, A4_H
    elif size == "A3" and not portrait:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = A3_LAND_W, A3_LAND_H
    elif size == "A3" and portrait:
        section.orientation = WD_ORIENT.PORTRAIT
        section.page_width, section.page_height = A3_W, A3_H
    else:  # A4 landscape
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = A4_H, A4_W
    section.top_margin = Mm(margin_mm)
    section.bottom_margin = Mm(margin_mm)
    section.left_margin = Mm(margin_mm)
    section.right_margin = Mm(margin_mm)


def add_page_number(paragraph):
    run = paragraph.add_run()
    for tag, text in (
        (("w:fldChar", "w:fldCharType", "begin"), None),
        (("w:instrText",), "PAGE"),
        (("w:fldChar", "w:fldCharType", "end"), None),
    ):
        elem = OxmlElement(tag[0])
        if len(tag) > 1:
            elem.set(qn(tag[1]), tag[2])
        if text:
            elem.text = text
        run._r.append(elem)


def add_toc_field(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-3" \\h \\z \\u'
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "Right-click and select 'Update Field' to populate the Table of Contents."
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    for el in (fld_begin, instr, fld_sep, placeholder, fld_end):
        run._r.append(el)


def shade_cell(cell, hex_color: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def set_cell_border(cell, color="808080", sz=4):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.find(qn("w:tcBorders"))
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)
    for edge in ("top", "left", "bottom", "right"):
        existing = tc_borders.find(qn(f"w:{edge}"))
        if existing is not None:
            tc_borders.remove(existing)
        border = OxmlElement(f"w:{edge}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), str(sz))
        border.set(qn("w:color"), color)
        tc_borders.append(border)


def apply_table_borders(table, color="808080", sz=4):
    for row in table.rows:
        for cell in row.cells:
            set_cell_border(cell, color=color, sz=sz)


# ============================================================
# Settings table with merged-cell preservation
# ============================================================

def extract_used_bounds(ws):
    min_r = min_c = None
    max_r = max_c = 0
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None and str(cell.value).strip() != "":
                r, c = cell.row, cell.column
                if min_r is None or r < min_r: min_r = r
                if min_c is None or c < min_c: min_c = c
                if r > max_r: max_r = r
                if c > max_c: max_c = c
    return min_r, max_r, min_c, max_c


def trim_title_rows(ws, min_row, max_row, min_col, max_col):
    """Skip leading rows in which only one cell has content (usually a merged title)."""
    while min_row < max_row:
        non_empty = [
            ws.cell(min_row, c).value
            for c in range(min_col, max_col + 1)
            if ws.cell(min_row, c).value is not None
            and str(ws.cell(min_row, c).value).strip() != ""
        ]
        if len(non_empty) == 1:
            min_row += 1
        else:
            break
    return min_row


def detect_header_rows(ws, start_row: int) -> int:
    """Header count = max row-span of any merged range starting at start_row, else 1."""
    max_span = 1
    for mr in ws.merged_cells.ranges:
        if mr.min_row == start_row and mr.max_row > start_row:
            span = mr.max_row - start_row + 1
            if span > max_span:
                max_span = span
    return max_span


def format_cell_value(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        # Trim trailing insignificant digits
        if v == int(v):
            return str(int(v))
        return f"{v:g}"
    if isinstance(v, (datetime, date)):
        return v.strftime("%d %b %Y")
    return str(v)


def _cell_nonempty(ws, r, c) -> bool:
    v = ws.cell(r, c).value
    return v is not None and str(v).strip() != ""


def collect_footnotes(ws) -> List[str]:
    """Gather footnote lines (strings beginning with '*'), e.g. the LVCB
    '* Library settings have been modified.' note. The bare single-character
    '*' row markers are ignored (len check)."""
    notes: List[str] = []
    for row in ws.iter_rows():
        for cell in row:
            v = cell.value
            if isinstance(v, str):
                s = v.strip()
                if s.startswith("*") and len(s) > 3 and s not in notes:
                    notes.append(s)
    return notes


def compute_table_region(ws):
    """
    Locate the real settings-table rectangle.

    Relay workbooks use a 2-row header spanning columns B..T with no marker
    column, while LVCB workbooks use a 3-row header spanning columns B..S plus
    a narrow column 'A' that only holds '*' row markers and a trailing footnote
    row. This detects the header band, restricts the table to the columns the
    header actually occupies (dropping the marker column), and ends the table at
    the last row carrying data inside those columns (dropping the footnote and
    any trailing blank rows).

    Returns (header_rows, min_row, max_row, min_col, max_col) or None if empty.
    """
    bounds = extract_used_bounds(ws)
    if bounds[0] is None:
        return None
    min_row, max_row, min_col, max_col = bounds

    # Skip the merged single-cell title row(s) at the top.
    header_start = trim_title_rows(ws, min_row, max_row, min_col, max_col)
    header_rows = detect_header_rows(ws, header_start)
    header_end = header_start + header_rows - 1

    # Columns that actually carry the header → excludes a stray marker column.
    tbl_min_col = tbl_max_col = None
    for c in range(min_col, max_col + 1):
        if any(_cell_nonempty(ws, r, c) for r in range(header_start, header_end + 1)):
            if tbl_min_col is None:
                tbl_min_col = c
            tbl_max_col = c
    if tbl_min_col is None:                       # no header detected – fall back
        tbl_min_col, tbl_max_col = min_col, max_col

    # Last row carrying data inside the table columns → drops footnote / blank
    # rows that live only in the marker column.
    tbl_max_row = header_end
    for r in range(header_end + 1, max_row + 1):
        if any(_cell_nonempty(ws, r, c) for c in range(tbl_min_col, tbl_max_col + 1)):
            tbl_max_row = r

    return header_rows, header_start, tbl_max_row, tbl_min_col, tbl_max_col


def add_settings_table(doc, ws):
    """Reproduce a worksheet's settings table in the doc, preserving merged
    cells. Works for both the Relay (2 header rows) and LVCB (3 header rows,
    marker column + footnote) layouts."""
    region = compute_table_region(ws)
    if region is None:
        p = doc.add_paragraph()
        p.add_run("[Settings sheet is empty]").italic = True
        return
    header_rows, min_row, max_row, min_col, max_col = region

    n_rows = max_row - min_row + 1
    n_cols = max_col - min_col + 1

    table = doc.add_table(rows=n_rows, cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Fill values
    for r in range(n_rows):
        for c in range(n_cols):
            src_r = min_row + r
            src_c = min_col + c
            val = ws.cell(src_r, src_c).value
            cell = table.cell(r, c)
            cell.text = format_cell_value(val)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for para in cell.paragraphs:
                para.paragraph_format.space_before = Pt(1)
                para.paragraph_format.space_after = Pt(1)
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in para.runs:
                    run.font.size = Pt(8)
                    run.font.name = "Calibri"

    # Preserve merged ranges from the worksheet
    for mr in ws.merged_cells.ranges:
        r1 = mr.min_row - min_row
        r2 = mr.max_row - min_row
        c1 = mr.min_col - min_col
        c2 = mr.max_col - min_col
        if r1 < 0 or c1 < 0 or r2 >= n_rows or c2 >= n_cols:
            continue
        if r1 == r2 and c1 == c2:
            continue
        try:
            table.cell(r1, c1).merge(table.cell(r2, c2))
        except Exception:
            pass  # merge conflicts silently ignored

    # Header row styling (header_rows comes from compute_table_region)
    for r in range(min(header_rows, n_rows)):
        for c in range(n_cols):
            cell = table.cell(r, c)
            shade_cell(cell, "1F4E78")
            for para in cell.paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in para.runs:
                    run.bold = True
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    apply_table_borders(table)

    # Footnotes (e.g. '* Library settings have been modified.') rendered below
    # the table, since the marker column they annotate has been dropped.
    for note in collect_footnotes(ws):
        fp = doc.add_paragraph()
        fr = fp.add_run(note)
        fr.italic = True
        fr.font.size = Pt(8)
        fr.font.color.rgb = RGBColor(0x40, 0x40, 0x40)


# ============================================================
# Report sections
# ============================================================

def add_footer_page_numbers(section):
    footer_para = section.footer.paragraphs[0]
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = footer_para.add_run("Page ")
    r.font.size = Pt(9)
    add_page_number(footer_para)


def add_cover_page(doc, info):
    for _ in range(4):
        doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(info.get("project_name") or "Protection Coordination Study")
    run.bold = True
    run.font.size = Pt(26)
    run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x78)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Protection Device Coordination Study")
    run.font.size = Pt(16)
    run.font.color.rgb = RGBColor(0x40, 0x40, 0x40)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("TCC Curves and Relay Settings Report")
    run.italic = True
    run.font.size = Pt(12)

    for _ in range(4):
        doc.add_paragraph()

    meta = [
        ("Client", info.get("client_name")),
        ("Location", info.get("location")),
        ("Project Number", info.get("project_number")),
        ("Star View", info.get("star_view")),
        ("Document Number", info.get("doc_number")),
        ("Revision", info.get("revision")),
        ("Prepared By", info.get("prepared_by")),
        ("Reviewed By", info.get("reviewed_by")),
        ("Date", info.get("date") or datetime.now().strftime("%d %B %Y")),
    ]
    meta = [(k, v) for k, v in meta if v]
    if meta:
        table = doc.add_table(rows=len(meta), cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, (label, value) in enumerate(meta):
            table.rows[i].cells[0].text = label
            table.rows[i].cells[1].text = str(value)
            for para in table.rows[i].cells[0].paragraphs:
                for run in para.runs:
                    run.bold = True
            shade_cell(table.rows[i].cells[0], "D9E2F3")
        apply_table_borders(table)


def add_intro_section(doc, info, n_paths):
    doc.add_heading("1. Introduction", level=1)
    intro = (
        f"This report documents the protection device coordination (PDC) study for "
        f"{info.get('project_name') or 'the subject facility'}"
    )
    if info.get("client_name"):
        intro += f" undertaken for {info['client_name']}"
    if info.get("location"):
        intro += f" at {info['location']}"
    intro += (
        ". For each coordination path, the phase time–current characteristic (TCC) "
        "curve — and, where applicable, the ground TCC — is presented on individual A4 "
        "pages, followed by the tabulated relay or low-voltage circuit-breaker settings "
        "on an A3 landscape sheet."
    )
    doc.add_paragraph(intro)
    doc.add_paragraph(
        f"A total of {n_paths} coordination path(s) are included in this report. "
        "Settings tables reproduce the applicable relay configuration exported from "
        "the coordination software, including pickup values, curve types, time delays, "
        "block/interlock features, and directional parameters."
    )

    doc.add_heading("1.1 Purpose", level=2)
    doc.add_paragraph(
        "The purpose of this document is to present the finalised relay settings and "
        "their corresponding coordination curves in a consolidated form suitable for "
        "review, approval, and site implementation."
    )

    doc.add_heading("1.2 Scope", level=2)
    doc.add_paragraph(
        "The report covers the phase and ground overcurrent coordination for the "
        "listed paths as defined in the study single-line diagram. Short-circuit "
        "levels, system impedances, and equipment damage curves used for coordination "
        "are documented in the accompanying study report and are not repeated here."
    )


def add_tcc_page(doc, title: str, emf_path: Path, image_width_mm: float, subheading: str):
    """Add a full-page TCC on the current section's page."""
    doc.add_heading(subheading, level=3)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    try:
        run.add_picture(str(emf_path), width=Mm(image_width_mm))
    except Exception as e:
        run.add_text(f"[Could not embed EMF image '{emf_path.name}': {e}]")

    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = cap.add_run(f"Figure: {subheading} – {title}")
    r.bold = True
    r.font.size = Pt(9)


def build_report(project_info, paths: List[TCCPath], options):
    doc = Document()

    # Default styles
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    # Configure section 0 – A4 Portrait for front matter
    set_page(doc.sections[0], portrait=True, size="A4", margin_mm=20)
    add_footer_page_numbers(doc.sections[0])

    # -------------------- Cover --------------------
    if options["include_cover"]:
        add_cover_page(doc, project_info)
        doc.add_page_break()

    # -------------------- TOC --------------------
    if options["include_toc"]:
        doc.add_heading("Table of Contents", level=1)
        add_toc_field(doc)
        doc.add_page_break()

    # -------------------- Intro --------------------
    active_paths = [p for p in paths if p.include]
    add_intro_section(doc, project_info, len(active_paths))

    # -------------------- Per-path sections --------------------
    doc.add_page_break()
    section2_heading_added = False

    for idx, p in enumerate(active_paths, start=1):
        # Portrait section for the TCC pages
        sec_portrait = doc.add_section(WD_SECTION.NEW_PAGE)
        set_page(sec_portrait, portrait=True, size="A4", margin_mm=15)
        add_footer_page_numbers(sec_portrait)

        if not section2_heading_added:
            doc.add_heading("2. Coordination Paths", level=1)
            section2_heading_added = True

        doc.add_heading(f"2.{idx} {p.title}", level=2)

        has_ground = p.ground_emf_path is not None

        # ---- Phase TCC page ----
        # When there is no separate ground TCC, the single curve covers the whole
        # path, so it is labelled just "TCC" rather than "Phase TCC".
        phase_label = "Phase TCC" if has_ground else "TCC"
        if p.phase_emf_path is not None:
            add_tcc_page(doc, p.title, p.phase_emf_path,
                         options["tcc_image_width_mm"], phase_label)
        else:
            msg = doc.add_paragraph()
            msg.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = msg.add_run(f"[No Phase TCC (_p/_ph.emf) provided for path '{p.identifier}']")
            r.italic = True
            r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)

        # ---- Ground TCC page (only when a ground TCC exists) ----
        # If there is no ground TCC the settings table follows directly after the
        # phase TCC — no blank ground page or placeholder is inserted.
        if has_ground:
            doc.add_page_break()
            add_tcc_page(doc, p.title, p.ground_emf_path,
                         options["tcc_image_width_mm"], "Ground TCC")

        # ---- A3 Landscape section for the settings table ----
        # The new-page section break makes the table start on its own page, so
        # with no ground TCC it lands on the page right after the phase TCC.
        sec_landscape = doc.add_section(WD_SECTION.NEW_PAGE)
        set_page(sec_landscape, portrait=False, size="A3", margin_mm=15)
        add_footer_page_numbers(sec_landscape)

        dev_label = DEVICE_LABELS.get(p.device_type)
        heading = f"Settings ({dev_label}) — {p.title}" if dev_label else f"Settings — {p.title}"
        doc.add_heading(heading, level=3)

        if p.wb is not None and p.sheet_name:
            add_settings_table(doc, p.wb[p.sheet_name])
        else:
            msg = doc.add_paragraph()
            msg.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = msg.add_run(f"[No settings workbook matched for path '{p.identifier}']")
            r.italic = True
            r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)

    # -------------------- Conclusion (back to A4 Portrait) --------------------
    if active_paths:
        sec_final = doc.add_section(WD_SECTION.NEW_PAGE)
        set_page(sec_final, portrait=True, size="A4", margin_mm=20)
        add_footer_page_numbers(sec_final)

    doc.add_heading("3. Conclusion", level=1)
    doc.add_paragraph(
        "The coordination curves and settings presented in this report have been "
        "developed to provide selective and sensitive protection while respecting "
        "equipment damage curves and grading margins. Final implementation shall "
        "follow site-specific commissioning and testing procedures."
    )

    return doc


# ============================================================
# Streamlit UI
# ============================================================

st.set_page_config(page_title="TCC Report Generator", page_icon="⚡", layout="wide")

st.title("⚡ TCC Coordination Report Generator")
st.caption(
    "Upload TCC images (_p / _ph phase and _g ground EMFs) and PDC settings "
    "workbooks (Relay or LV Circuit Breaker). The app auto-pairs each path and "
    "produces a DOCX with the TCC(s) on A4 portrait pages followed by the "
    "settings table on A3 landscape. When a path has no ground TCC, the table "
    "follows directly after the phase TCC."
)

# ---- Session state for auto-fill ----
if "auto_meta" not in st.session_state:
    st.session_state["auto_meta"] = {}

# ---- Sidebar: project metadata & options ----
with st.sidebar:
    st.header("📋 Project Information")

    def _get(k, default=""):
        return st.session_state["auto_meta"].get(k, default)

    project_name = st.text_input("Project Name", value=_get("project_name", "Protection Coordination Study"))
    client_name = st.text_input("Client", value=_get("client_name", ""))
    location = st.text_input("Location", value=_get("location", ""))
    project_number = st.text_input("Project Number", value=_get("project_number", ""))
    star_view = st.text_input("Star View", value=_get("star_view", ""))
    doc_number = st.text_input("Document Number", value=_get("doc_number", ""))
    revision = st.text_input("Revision", value=_get("revision", "R0"))
    prepared_by = st.text_input("Prepared By", value=_get("prepared_by", ""))
    reviewed_by = st.text_input("Reviewed By", value=_get("reviewed_by", ""))
    report_date = st.text_input("Date", value=_get("date", datetime.now().strftime("%d %B %Y")))

    st.markdown("---")
    st.header("🎨 Report Options")
    tcc_image_width_mm = st.slider("TCC image width (mm)", 140, 200, 180, 5,
                                   help="Width used for TCC images on the A4-portrait pages.")
    include_cover = st.checkbox("Include cover page", value=True)
    include_toc = st.checkbox("Include table of contents", value=True)

project_info = {
    "project_name": project_name,
    "client_name": client_name,
    "location": location,
    "project_number": project_number,
    "star_view": star_view,
    "doc_number": doc_number,
    "revision": revision,
    "prepared_by": prepared_by,
    "reviewed_by": reviewed_by,
    "date": report_date,
}
options = {
    "tcc_image_width_mm": tcc_image_width_mm,
    "include_cover": include_cover,
    "include_toc": include_toc,
}

# ---- Step 1: uploads ----
st.subheader("1️⃣ Upload files")
c1, c2 = st.columns(2)
with c1:
    emf_files = st.file_uploader(
        "TCC images (.emf) — name each file `<PathID>_p.emf` / `<PathID>_ph.emf` "
        "(phase) or `<PathID>_g.emf` (ground). Ground is optional.",
        type=["emf"],
        accept_multiple_files=True,
    )
with c2:
    excel_files = st.file_uploader(
        "PDC settings workbooks (.xlsx) — filename should begin with the PathID",
        type=["xlsx"],
        accept_multiple_files=True,
    )

# ---- Auto-populate metadata from first workbook that has a Project Info sheet ----
if excel_files and not st.session_state["auto_meta"]:
    for xf in excel_files:
        try:
            wb_tmp = load_workbook(io.BytesIO(xf.getvalue()), data_only=True)
            info = extract_project_info(wb_tmp)
            if info:
                st.session_state["auto_meta"] = info
                st.info(
                    f"📄 Auto-loaded project metadata from **{xf.name}** → "
                    f"{', '.join(info.keys())}. Adjust in the sidebar if needed."
                )
                st.rerun()
        except Exception:
            pass

# ---- Step 2: group & preview ----
paths: List[TCCPath] = []
if emf_files:
    st.subheader("2️⃣ Detected coordination paths")
    paths = group_paths(emf_files, excel_files or [])

    if not paths:
        st.warning("No paths detected. EMF filenames should end in `_p.emf` or `_g.emf`.")
    else:
        # Preload workbooks and choose sheets
        for p in paths:
            if p.excel_file is not None:
                try:
                    p.wb = load_workbook(io.BytesIO(p.excel_file.getvalue()), data_only=True)
                    p.sheet_name = choose_settings_sheet(p.wb)
                except Exception as e:
                    st.error(f"Failed to read {p.excel_file.name}: {e}")

        st.markdown(f"**{len(paths)} path(s) detected.** Review the pairings below.")

        for i, p in enumerate(paths):
            with st.expander(f"📁  {p.identifier}", expanded=True):
                c1, c2, c3 = st.columns([2, 2, 2])
                with c1:
                    p.title = st.text_input(
                        "Section title (in report)",
                        value=p.identifier,
                        key=f"title_{p.identifier}",
                    )
                    p.include = st.checkbox("Include in report",
                                            value=True, key=f"inc_{p.identifier}")
                with c2:
                    st.markdown("**TCC files**")
                    st.markdown(
                        f"• Phase: {'✅ ' + p.phase_emf.name if p.phase_emf else '❌ missing'}"
                    )
                    st.markdown(
                        "• Ground: " + (
                            "✅ " + p.ground_emf.name if p.ground_emf
                            else "➖ none — table follows the phase TCC"
                        )
                    )
                with c3:
                    st.markdown("**Settings workbook**")
                    if p.excel_file:
                        st.markdown(f"• File: ✅ {p.excel_file.name}")
                        if p.device_type:
                            st.markdown(
                                f"• Type: {DEVICE_LABELS.get(p.device_type, p.device_type)}"
                            )
                        if p.wb is not None:
                            sheet_options = p.wb.sheetnames
                            default_idx = (
                                sheet_options.index(p.sheet_name)
                                if p.sheet_name in sheet_options else 0
                            )
                            p.sheet_name = st.selectbox(
                                "Settings sheet",
                                options=sheet_options,
                                index=default_idx,
                                key=f"sheet_{p.identifier}",
                            )
                    else:
                        st.markdown("• ❌ No matching Excel workbook")
                        # Allow manual selection from all uploaded excels
                        if excel_files:
                            xopts = ["— none —"] + [xf.name for xf in excel_files]
                            sel = st.selectbox(
                                "Assign a workbook manually",
                                options=xopts,
                                index=0,
                                key=f"xls_manual_{p.identifier}",
                            )
                            if sel != "— none —":
                                p.excel_file = next(xf for xf in excel_files if xf.name == sel)
                                p.device_type = detect_device_type(p.excel_file.name)
                                try:
                                    p.wb = load_workbook(
                                        io.BytesIO(p.excel_file.getvalue()), data_only=True
                                    )
                                    p.sheet_name = choose_settings_sheet(p.wb)
                                except Exception as e:
                                    st.error(f"Failed to read {sel}: {e}")

# ---- Step 3: generate ----
st.subheader("3️⃣ Generate report")
active = [p for p in paths if p.include]
can_generate = bool(active) and any(p.phase_emf or p.ground_emf for p in active)

if not can_generate:
    st.info("Upload at least one EMF (with `_p`, `_ph`, or `_g` suffix) to enable report generation.")

if st.button("🚀 Generate DOCX report", type="primary", disabled=not can_generate):
    with st.spinner("Building your report..."):
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            for p in active:
                if p.phase_emf is not None:
                    fp = tmp / p.phase_emf.name
                    with open(fp, "wb") as f:
                        f.write(p.phase_emf.getvalue())
                    p.phase_emf_path = fp
                if p.ground_emf is not None:
                    fp = tmp / p.ground_emf.name
                    with open(fp, "wb") as f:
                        f.write(p.ground_emf.getvalue())
                    p.ground_emf_path = fp

            doc = build_report(project_info, active, options)
            buf = io.BytesIO()
            doc.save(buf)
            buf.seek(0)

    st.success(f"✅ Report generated with {len(active)} path(s).")

    safe_name = re.sub(r"[^A-Za-z0-9_\-]+", "_", (project_info["project_name"] or "TCC_Report"))
    st.download_button(
        "⬇️ Download report",
        data=buf.getvalue(),
        file_name=f"{safe_name}_TCC_Report.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )

# ---- Help ----
with st.expander("ℹ️ Filename conventions & tips"):
    st.markdown(
        """
        **EMF filenames**
        - `<PathID>_p.emf` **or** `<PathID>_ph.emf`  →  Phase TCC
        - `<PathID>_g.emf`  →  Ground TCC (optional)
        - Example: `PH2-A1.0_p.emf` and `PH2-A1.0_g.emf` form a pair for path `PH2-A1.0`.
        - A path may have **only a phase TCC** (e.g. `PH2-B2.0_ph.emf`). In that case the
          settings table is placed directly after the phase TCC — no blank ground page.

        **Excel filenames**
        - Should begin with the same PathID, followed by `-`, `_`, or `.`.
        - The device type is read from the name:
          `...-Relay - Brief.xlsx` → **Relay**, `...-LV Circuit Breaker- Brief.xlsx` → **LVCB**.
        - Relay and LVCB workbooks use different table layouts (2- vs 3-row headers, and the
          LVCB sheet has a `*` marker column plus a footnote); both are handled automatically.
        - The settings sheet is auto-detected (**Relay**, **LVCB_LVSST**, … falling back to the
          first non-`Project Info` sheet).
        - If a `Project Info` sheet exists with fields like Project, Location, Revision, etc.,
          those are auto-loaded into the sidebar on first upload.

        **Report layout per path**
        1. Section heading (e.g. `2.1 PH2-A1.0`)
        2. A4 portrait — Phase TCC (labelled just "TCC" when there is no ground curve)
        3. A4 portrait — Ground TCC *(only if a `_g` EMF was supplied)*
        4. A3 landscape — Settings table (reproducing merged headers), with any
           `* Library settings...` footnote shown beneath it

        **After downloading**
        - Open in Word → right-click the TOC placeholder → *Update Field* to populate contents.
        - EMFs are embedded as vector graphics, so curves stay sharp at any zoom.
        """
    )
