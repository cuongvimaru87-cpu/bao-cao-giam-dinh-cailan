#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
APEX Cảng Cái Lân Multi-Stage Draft Survey Report Generator (NO barge figures).

Supports sequential 3-stage report lifecycle:
  - INITIAL (BC 01): Full initial draft survey report (identical standard to Cyberlogs BC 01).
  - INTERMEDIATE (BC 02): Intermediate / cutting draft survey report (mớn giữa), retaining BC 01
    initial survey results and presenting 4.2 intermediate draft results by party (NO barge data).
  - FINAL (BC KẾT THÚC): Final draft survey report, summarizing initial + intermediate (if any) +
    final draft survey results by party + conclusion (NO barge data).

Automatically generates both .docx and sibling .pdf (via headless LibreOffice).
"""

import argparse
import copy
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from PIL import Image, ImageOps

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CAILAN_DIR = os.path.dirname(SCRIPT_DIR)
DEFAULT_TEMPLATE_PATH = os.path.join(CAILAN_DIR, "resources", "template_apex_bc.docx")

if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

APEX_SHARED_SCRIPTS = "/Users/macbook/Antigravity/APEX/scripts"
if APEX_SHARED_SCRIPTS not in sys.path:
    sys.path.insert(0, APEX_SHARED_SCRIPTS)

from apex_summary_formatter import build_standardized_summary_text, classify_report_mode
from cailan_state import merge_and_save_vessel_state, get_report_output_path, _atomic_write_json

TOTAL_CONTENT_WIDTH_IN = 6.69


def set_run_font(run, name="Times New Roman", size_pt=11, bold=False, italic=False, color_rgb=(0, 0, 0)):
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:cs"), name)


def set_cell_border(cell, top="A6A6A6", bottom="A6A6A6", left="A6A6A6", right="A6A6A6", sz="4"):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.xpath(".//w:tcBorders"):
        tcPr.remove(existing)
    tcBorders = parse_xml(f"""
        <w:tcBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{top}"/>
            <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{left}"/>
            <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{bottom}"/>
            <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{right}"/>
        </w:tcBorders>
    """)
    tcPr.append(tcBorders)


def set_cell_shading(cell, fill_hex="E4ECF6"):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.xpath(".//w:shd"):
        tcPr.remove(existing)
    shd = parse_xml(f"""
        <w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
               w:val="clear" w:color="auto" w:fill="{fill_hex}"/>
    """)
    tcPr.append(shd)


def set_cell_margins(cell, top_dxa=80, bottom_dxa=80, left_dxa=110, right_dxa=110):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.xpath(".//w:tcMar"):
        tcPr.remove(existing)
    tcMar = parse_xml(f"""
        <w:tcMar xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:top w:w="{top_dxa}" w:type="dxa"/>
            <w:left w:w="{left_dxa}" w:type="dxa"/>
            <w:bottom w:w="{bottom_dxa}" w:type="dxa"/>
            <w:right w:w="{right_dxa}" w:type="dxa"/>
        </w:tcMar>
    """)
    tcPr.append(tcMar)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    if not trPr.xpath(".//w:cantSplit"):
        trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    if not trPr.xpath(".//w:tblHeader"):
        trPr.append(OxmlElement("w:tblHeader"))


def set_cell_text(
    cell,
    text,
    bold=False,
    italic=False,
    font_size=10,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    color_rgb=(0, 0, 0),
    v_align=WD_ALIGN_VERTICAL.CENTER,
):
    cell.text = ""
    cell.vertical_alignment = v_align
    lines = str(text if text is not None else "").split("\n")
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.line_spacing = 1.15
        run = p.add_run(line)
        set_run_font(run, size_pt=font_size, bold=bold, italic=italic, color_rgb=color_rgb)


def insert_paragraph_before(
    anchor_p,
    text="",
    align=None,
    space_before=3,
    space_after=4,
    line_spacing=1.15,
    bold=False,
    italic=False,
    size_pt=11,
    color_rgb=(0, 0, 0),
):
    p = anchor_p.insert_paragraph_before("")
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        lines = str(text).split("\n")
        for idx, line in enumerate(lines):
            if idx > 0:
                p.add_run("\n")
            r = p.add_run(line)
            set_run_font(r, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb)
    return p


def insert_section_heading_before(anchor_p, roman_prefix, title_text):
    p = anchor_p.insert_paragraph_before("")
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(f"{roman_prefix}\t{title_text.upper()}")
    set_run_font(r, size_pt=13, bold=True)
    return p


def insert_subsection_heading_before(anchor_p, title_text):
    p = anchor_p.insert_paragraph_before("")
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title_text)
    set_run_font(r, size_pt=11, bold=True)
    return p


def _calc_col_widths(headers, rows, total_in=TOTAL_CONTENT_WIDTH_IN, explicit_widths=None):
    ncols = len(headers)
    if explicit_widths and len(explicit_widths) == ncols:
        s = sum(explicit_widths)
        return [w * total_in / s for w in explicit_widths]

    if ncols == 2:
        return [4.30, 2.39]
    if ncols == 6 and any("bên" in h.lower() or "giám định" in h.lower() for h in headers):
        return [0.55, 1.65, 1.18, 1.08, 1.15, 1.08]
    if ncols == 4 and any("b/l" in h.lower() for h in headers):
        return [0.48, 1.38, 2.86, 1.97]

    weights = []
    for ci in range(ncols):
        h_txt = str(headers[ci])
        if h_txt.strip().upper() in ("STT", "TT", "NO"):
            weights.append(0.48)
            continue
        max_len = max([len(line) for line in h_txt.split("\n")] + [4])
        for row in (rows or [])[:25]:
            if ci < len(row):
                max_len = max(max_len, min(32, len(str(row[ci]))))
        weights.append(max(0.8, min(3.2, max_len * 0.11)))

    if str(headers[0]).strip().upper() in ("STT", "TT", "NO") and ncols > 1:
        stt_w = 0.45
        rem_in = total_in - stt_w
        rem_sum = sum(weights[1:]) or 1.0
        return [stt_w] + [w * rem_in / rem_sum for w in weights[1:]]

    wsum = sum(weights) or 1.0
    return [w * total_in / wsum for w in weights]


def _is_numeric_like(val):
    s = str(val).strip()
    if not s or s in ("-", "–", "—", "…"):
        return True
    return bool(re.match(r"^[+\-−]?\d[\d.,]*(\s*(%|tấn|mt|m³))?$", s, flags=re.IGNORECASE))


def build_styled_table_before(
    doc,
    anchor_p,
    headers,
    rows,
    total_row=None,
    style_variant="navy",  # "navy" (#1F3864 + white text) or "light" (#E4ECF6 + black text)
    col_widths_in=None,
    font_size=10,
    bold_rows=None,
    right_align_cols=None,
):
    ncols = len(headers)
    all_data_rows = list(rows or [])
    if total_row:
        all_data_rows.append(total_row)

    widths = _calc_col_widths(headers, all_data_rows, TOTAL_CONTENT_WIDTH_IN, col_widths_in)

    tbl = doc.add_table(rows=1 + len(all_data_rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    anchor_p._p.addprevious(tbl._tbl)

    tblPr = tbl._tbl.tblPr
    for ex in tblPr.xpath(".//w:tblW"):
        tblPr.remove(ex)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(round(TOTAL_CONTENT_WIDTH_IN * 1440))))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    hdr_fill = "1F3864" if style_variant == "navy" else "E4ECF6"
    hdr_color = (255, 255, 255) if style_variant == "navy" else (0, 0, 0)

    for ci, h_text in enumerate(headers):
        cell = hdr_row.cells[ci]
        cell.width = Inches(widths[ci])
        set_cell_margins(cell, 80, 80, 90, 90)
        set_cell_shading(cell, hdr_fill)
        set_cell_border(cell)
        set_cell_text(
            cell,
            h_text,
            bold=True,
            font_size=font_size,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            color_rgb=hdr_color,
        )

    bold_rows_set = set(bold_rows or [])
    right_cols_set = set(right_align_cols or [])

    for ri, row_vals in enumerate(all_data_rows):
        is_total = bool(total_row is not None and ri == len(all_data_rows) - 1)
        is_bold_row = is_total or (ri in bold_rows_set)
        row_obj = tbl.rows[ri + 1]
        set_row_cant_split(row_obj)

        for ci in range(ncols):
            val = row_vals[ci] if ci < len(row_vals) else ""
            cell = row_obj.cells[ci]
            cell.width = Inches(widths[ci])
            set_cell_margins(cell, 65, 65, 90, 90)
            set_cell_border(cell)
            if is_total:
                set_cell_shading(cell, "EAF0F8")

            if ci in right_cols_set:
                align = WD_ALIGN_PARAGRAPH.RIGHT
            elif ci == 0 and str(headers[0]).strip().upper() in ("STT", "TT", "NO"):
                align = WD_ALIGN_PARAGRAPH.CENTER
            elif _is_numeric_like(val) and ncols > 2:
                align = (
                    WD_ALIGN_PARAGRAPH.RIGHT
                    if any(
                        "b/l" in h.lower() or "tấn" in h.lower() or "lượng" in h.lower() or "khối lượng" in h.lower()
                        for h in headers
                    )
                    and "%" not in str(val)
                    else WD_ALIGN_PARAGRAPH.CENTER
                )
            elif _is_numeric_like(val) and ncols == 2:
                align = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                align = WD_ALIGN_PARAGRAPH.LEFT

            set_cell_text(
                cell,
                str(val),
                bold=is_bold_row or (ci == 0 and style_variant == "light"),
                font_size=font_size,
                align=align,
                color_rgb=(0, 0, 0),
            )

    sp = insert_paragraph_before(anchor_p, "", space_before=0, space_after=4)
    sp.paragraph_format.line_spacing = 1.0
    return tbl


def render_draft_survey_table_before(doc, anchor_p, survey_dict, title_label="Cargo + Constant"):
    rows = [
        ["Lượng giãn nước sau hiệu chỉnh (Full Corrected Displacement)", survey_dict.get("displacement", "")],
        ["Nhiên liệu (FO + DO)", survey_dict.get("fuel", "")],
        ["Nước ngọt (FW)", survey_dict.get("fresh_water", "")],
        ["Nước dằn (BW)", survey_dict.get("ballast_water", "")],
        ["Hàng hóa khác", survey_dict.get("other", "0,000 tấn")],
        ["Trọng lượng tàu không (Light Ship - LS)", survey_dict.get("light_ship", "")],
        [title_label, survey_dict.get("cargo_plus_constant", "")],
    ]
    return build_styled_table_before(
        doc,
        anchor_p,
        headers=["Hạng mục", "Khối lượng"],
        rows=rows,
        style_variant="navy",
        col_widths_in=[4.30, 2.39],
        font_size=10.5,
        bold_rows=[0, 6],
        right_align_cols=[1],
    )


def render_parties_table_before(doc, anchor_p, parties):
    if not parties:
        return None
    headers = ["STT", "Các bên liên quan", "Cargo +\nConstant (tấn)", "Constant tính\ntoán (tấn)", "Dự kiến thiếu\n(tấn)", "Tỷ lệ thiếu\n(%)"]
    return build_styled_table_before(
        doc,
        anchor_p,
        headers=headers,
        rows=parties,
        style_variant="light",
        col_widths_in=[0.55, 1.65, 1.18, 1.08, 1.15, 1.08],
        font_size=10,
        bold_rows=[0],
    )


def _build_intermediate_party_rows(inter):
    """Normalize intermediate/cutting draft party records into [STT, Party, Time, Result]."""
    raw = inter.get("parties_results") or []
    rows = []
    for idx, item in enumerate(raw, start=1):
        if isinstance(item, dict):
            rows.append([
                str(item.get("stt", idx)),
                str(item.get("party") or item.get("name") or ""),
                str(item.get("time") or inter.get("survey_time") or ""),
                str(item.get("result") or item.get("discharged") or ""),
            ])
        elif isinstance(item, (list, tuple)):
            if len(item) >= 4:
                rows.append([str(item[0]), str(item[1]), str(item[2]), str(item[3])])
            elif len(item) == 3:
                rows.append([str(idx), str(item[0]), str(item[1]), str(item[2])])
            elif len(item) == 2:
                rows.append([str(idx), str(item[0]), str(inter.get("survey_time") or ""), str(item[1])])

    if not rows and (inter.get("discharged_at_anchorage_tons") or inter.get("survey_time")):
        rows.append([
            "1",
            "APEX INSPECT",
            str(inter.get("survey_time") or ""),
            str(inter.get("discharged_at_anchorage_tons") or ""),
        ])
    return rows


def _strip_bl_comparison_sentences(text):
    """Remove trailing 'So với khối lượng B/L...' comparison sentences if present."""
    s = str(text or "").strip()
    if not s:
        return ""
    return re.sub(
        r"(?:^|\s+)So với\s+(?:khối lượng\s+)?(?:theo\s+)?B/L\b.*$",
        "",
        s,
        flags=re.IGNORECASE | re.DOTALL,
    ).strip()


def render_intermediate_block_before(doc, anchor_p, inter, sub_label="4.2.", include_notes=False):
    insert_subsection_heading_before(anchor_p, f"{sub_label} Kết quả giám định mớn nước giữa (Mớn cắt)")
    if inter.get("place_of_survey"):
        insert_paragraph_before(
            anchor_p,
            f"Địa điểm giám định: {inter['place_of_survey']}",
            size_pt=11,
            space_before=2,
            space_after=4,
        )

    rows = _build_intermediate_party_rows(inter)
    if rows:
        bold_rows = [i for i, r in enumerate(rows) if "APEX" in str(r[1]).upper()] or [0]
        build_styled_table_before(
            doc,
            anchor_p,
            headers=["STT", "Các bên liên quan", "Thời gian giám định", "Kết quả lượng hàng đã dỡ (tấn)"],
            rows=rows,
            style_variant="navy",
            col_widths_in=[0.50, 1.95, 2.44, 1.80],
            font_size=10,
            bold_rows=bold_rows,
            right_align_cols=[3],
        )

    if include_notes:
        for para_txt in inter.get("summary_paragraphs", []) or []:
            cleaned_para = _strip_bl_comparison_sentences(para_txt)
            if cleaned_para:
                p_sum = insert_paragraph_before(
                    anchor_p,
                    cleaned_para,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    size_pt=11,
                    space_before=2,
                    space_after=4,
                    line_spacing=1.2,
                )
                p_sum.paragraph_format.keep_together = True
        cleaned_note = _strip_bl_comparison_sentences(inter.get("note"))
        if cleaned_note:
            p_note = insert_paragraph_before(
                anchor_p,
                cleaned_note,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                size_pt=11,
                space_before=2,
                space_after=4,
                line_spacing=1.2,
            )
            p_note.paragraph_format.keep_together = True


def _build_final_party_rows(final_data):
    """Normalize final draft party results into [STT, Party, FinalQty, Shortage, Rate]."""
    raw = final_data.get("parties_results") or []
    rows = []
    for idx, item in enumerate(raw, start=1):
        if isinstance(item, dict):
            rows.append([
                str(item.get("stt", idx)),
                str(item.get("party") or item.get("name") or ""),
                str(item.get("result") or item.get("discharged") or ""),
                str(item.get("shortage") or item.get("diff") or ""),
                str(item.get("rate") or item.get("percent") or ""),
            ])
        elif isinstance(item, (list, tuple)):
            if len(item) >= 5:
                rows.append([str(item[0]), str(item[1]), str(item[2]), str(item[3]), str(item[4])])
            elif len(item) == 4:
                rows.append([str(idx), str(item[0]), str(item[1]), str(item[2]), str(item[3])])

    if not rows and final_data.get("total_discharged_vessel_tons"):
        rows.append([
            "1",
            "APEX INSPECT",
            str(final_data.get("total_discharged_vessel_tons") or ""),
            str(final_data.get("diff_vs_bl_tons") or ""),
            str(final_data.get("diff_vs_bl_pct") or ""),
        ])
    return rows


def render_final_block_before(doc, anchor_p, final_data, sub_label="4.3.", vessel_disp=""):
    insert_subsection_heading_before(anchor_p, f"{sub_label} Kết quả giám định mớn nước tàu biển cuối cùng (Final Draft Survey)")
    if final_data.get("survey_time"):
        insert_paragraph_before(
            anchor_p,
            f"Thời gian giám định mớn cuối: {final_data['survey_time']}",
            size_pt=11,
            space_before=2,
            space_after=3,
        )
    if final_data.get("place_of_survey"):
        insert_paragraph_before(
            anchor_p,
            f"Địa điểm giám định mớn cuối: {final_data['place_of_survey']}",
            size_pt=11,
            space_before=1,
            space_after=4,
        )

    rows = _build_final_party_rows(final_data)
    if rows:
        bold_rows = [i for i, r in enumerate(rows) if "APEX" in str(r[1]).upper()] or [0]
        build_styled_table_before(
            doc,
            anchor_p,
            headers=["STT", "Các bên liên quan", "Kết quả cuối cùng (tấn)", "Thiếu hụt (tấn)", "Tỷ lệ (%)"],
            rows=rows,
            style_variant="navy",
            col_widths_in=[0.50, 2.24, 1.50, 1.35, 1.10],
            font_size=10,
            bold_rows=bold_rows,
            right_align_cols=[2, 3, 4],
        )

    conclusion = (final_data.get("conclusion_text") or "").strip()
    if not conclusion and vessel_disp:
        v_label = vessel_disp if vessel_disp.upper().startswith(("M.", "M/")) else f"M.v {vessel_disp}"
        conclusion = (
            f"Kết luận: Tàu {v_label} đã hoàn tất công tác dỡ hàng tại Khu neo Hạ Long và Cảng Cái Lân. "
            "Khối lượng hàng hóa qua cân tại các cảng sông và/hoặc Cảng Cái Lân sau khi kết thúc quá trình dỡ hàng sẽ là khối lượng kết toán cuối cùng."
        )
    if conclusion:
        p_conc = insert_paragraph_before(
            anchor_p,
            conclusion,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            size_pt=11,
            space_before=3,
            space_after=6,
            line_spacing=1.2,
        )
        p_conc.paragraph_format.keep_together = True


def _fill_top_header_and_summary(doc, data, seq, stage):
    vessel_disp = data.get("vessel_name") or data.get("particulars", {}).get("vessel_name", "")
    ref = data.get("report_ref") or ""
    if data.get("report_no"):
        report_no = data["report_no"]
    else:
        prefix = f"{ref} – " if ref else ""
        if stage == "FINAL":
            report_no = f"{prefix}BC KẾT THÚC"
        else:
            report_no = f"{prefix}BC {seq:02d}"

    # 1. Header line (Tab stop at 6.69 in, single line)
    p0 = doc.paragraphs[0]
    p0.text = ""
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(6)
    p0.paragraph_format.tab_stops.clear_all()
    p0.paragraph_format.tab_stops.add_tab_stop(Inches(TOTAL_CONTENT_WIDTH_IN), WD_TAB_ALIGNMENT.RIGHT)

    r0_no = p0.add_run(f"BC số: {report_no}")
    set_run_font(r0_no, size_pt=10, bold=True)
    p0.add_run("\t")
    r0_date = p0.add_run(data.get("date_str") or "Hải Phòng, ngày ... tháng ... năm ....")
    set_run_font(r0_date, size_pt=10, italic=True)

    # 2. Title & Subtitle
    if data.get("report_title"):
        title = data["report_title"]
    elif stage == "FINAL":
        title = "BÁO CÁO GIÁM ĐỊNH KẾT THÚC"
    else:
        title = f"BÁO CÁO GIÁM ĐỊNH SỐ {seq:02d}"

    place = data.get("place_of_survey") or "Khu neo Hạ Long & Cảng Cái Lân, Quảng Ninh"
    if data.get("report_subtitle"):
        subtitle = data["report_subtitle"]
    elif stage == "INITIAL":
        subtitle = f"(Giám định mớn nước lần đầu – {place})"
    elif stage == "INTERMEDIATE":
        subtitle = f"(Giám định mớn nước giữa (Mớn cắt) – {place})"
    else:
        subtitle = f"(Tổng hợp kết quả giám định mớn nước tàu biển cuối cùng – {place})"

    p1 = doc.paragraphs[1]
    p1.text = ""
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(6)
    p1.paragraph_format.space_after = Pt(3)
    set_run_font(p1.add_run(title), size_pt=18, bold=True)

    p2 = doc.paragraphs[2]
    p2.text = ""
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(8)
    set_run_font(p2.add_run(subtitle), size_pt=11, italic=True)

    # 3. Table 0: Summary Banner
    t0 = doc.tables[0]
    v_label = vessel_disp if vessel_disp.upper().startswith(("M.", "M/")) else f"M.v {vessel_disp}"
    for ci, (lbl, val) in enumerate([
        ("Lô hàng", data.get("cargo_name", "")),
        ("Tên tàu", v_label),
        ("Khối lượng theo B/L", data.get("bl_quantity", "")),
    ]):
        cell = t0.rows[0].cells[ci]
        set_cell_text(cell, f"{lbl}\n{val}", bold=False, font_size=10, align=WD_ALIGN_PARAGRAPH.LEFT)
        if len(cell.paragraphs) > 1 and cell.paragraphs[1].runs:
            cell.paragraphs[1].runs[0].font.bold = True
            cell.paragraphs[1].runs[0].font.size = Pt(13)

    # 4. Table 1: Ship Particulars (10 rows)
    t1 = doc.tables[1]
    part = data.get("particulars", {})
    t1_fields = [
        ("Tên tàu", part.get("vessel_name") or vessel_disp),
        ("Quốc tịch", part.get("nationality", "")),
        ("Năm đóng", part.get("year_built", "")),
        ("Chủ tàu", part.get("owner", "")),
        ("Hô hiệu / Số IMO", part.get("callsign_imo", "")),
        ("DW / GT / LS", part.get("dw_gt_ls", "")),
        ("Số hầm hàng", part.get("holds_count", "")),
        ("Cảng xếp hàng", part.get("port_loading", "")),
        ("Cảng dỡ hàng", part.get("port_discharge", "")),
        ("Thời gian tàu đến", part.get("arrival_time", "")),
    ]
    for idx, (label, val) in enumerate(t1_fields):
        set_cell_text(t1.rows[idx].cells[0], label, bold=True, font_size=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)
        set_cell_text(t1.rows[idx].cells[1], val, bold=False, font_size=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)

    # 5. Table 2: Cargo Info (3 rows)
    t2 = doc.tables[2]
    c_info = data.get("cargo_info", {})
    time_lines = []
    if c_info.get("discharge_start_time"):
        time_lines.append(c_info["discharge_start_time"])
    if stage != "INITIAL":
        if c_info.get("discharge_end_anchorage_time"):
            time_lines.append(c_info["discharge_end_anchorage_time"])
        if c_info.get("berth_arrival_time"):
            time_lines.append(c_info["berth_arrival_time"])
        if c_info.get("discharge_end_final_time"):
            time_lines.append(c_info["discharge_end_final_time"])
    time_label = "Thời gian bắt đầu dỡ hàng" if stage == "INITIAL" else "Thời gian dỡ hàng"

    t2_fields = [
        ("Tình trạng hầm hàng", c_info.get("hold_condition", "")),
        ("Tình trạng xếp hàng", c_info.get("stowage_condition", "")),
        (time_label, "\n".join(time_lines)),
    ]
    for idx, (label, val) in enumerate(t2_fields):
        set_cell_text(t2.rows[idx].cells[0], label, bold=True, font_size=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)
        set_cell_text(t2.rows[idx].cells[1], val, bold=False, font_size=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)

    # 6. Section III: Discharge Plan (Template paragraphs 7..13)
    plan_steps = data.get("discharge_plan") or [
        "Tại khu neo Hạ Long / Cảng Cái Lân, Quảng Ninh: thực hiện giám định mớn nước lần đầu cho tàu.",
        "Tàu thực hiện dỡ hàng theo kế hoạch (hạ tải ngoài khu neo và/hoặc dỡ hàng tại cầu cảng Cái Lân); nếu thực hiện giám định mớn nước giữa (mớn cắt) sẽ chốt lượng hàng đã giao tại khu neo bằng phương pháp giám định mớn nước tàu biển.",
        "Sau khi kết thúc dỡ hàng tại Cảng Cái Lân: thực hiện giám định mớn nước lần cuối để xác định tổng lượng hàng tàu đã giao. Số liệu qua cân tại Cảng Cái Lân và/hoặc các cảng nội địa là cơ sở quyết toán cuối cùng.",
    ]
    intro = data.get("discharge_intro") or f"Theo kế hoạch dự kiến, quá trình làm hàng của {v_label} được thực hiện theo trình tự sau:"
    doc.paragraphs[7].text = intro
    if doc.paragraphs[7].runs:
        set_run_font(doc.paragraphs[7].runs[0], size_pt=11)
    doc.paragraphs[7].alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    orig_plan_para_indices = [8, 9, 10, 11, 12, 13]
    num_plan = len(plan_steps)
    for i in range(min(num_plan, len(orig_plan_para_indices))):
        p = doc.paragraphs[orig_plan_para_indices[i]]
        p.text = str(plan_steps[i])
        if p.runs:
            set_run_font(p.runs[0], size_pt=11)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)

    if num_plan < len(orig_plan_para_indices):
        for idx in reversed(orig_plan_para_indices[num_plan:]):
            p = doc.paragraphs[idx]
            p._element.getparent().remove(p._element)
    elif num_plan > len(orig_plan_para_indices):
        last_plan_p = doc.paragraphs[orig_plan_para_indices[-1]]
        for extra_step in plan_steps[len(orig_plan_para_indices):]:
            new_p = copy.deepcopy(last_plan_p._p)
            last_plan_p._p.addnext(new_p)
            last_plan_p = docx.text.paragraph.Paragraph(new_p, last_plan_p._parent)
            last_plan_p.text = str(extra_step)
            if last_plan_p.runs:
                set_run_font(last_plan_p.runs[0], size_pt=11)


def _format_signoff(doc, data=None):
    data = data or {}
    signer_title = data.get("signer_title", "Giám định viên")
    signer_name = data.get("signer_name", "Đào Quang Trung")
    signer_phone = data.get("signer_phone", "")

    for i, p in enumerate(doc.paragraphs):
        if "Trân trọng kính báo!" in p.text:
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            if p.runs:
                set_run_font(p.runs[0], size_pt=11, italic=True)

            if i + 1 < len(doc.paragraphs):
                sp1 = doc.paragraphs[i + 1]
                sp1.text = signer_title
                sp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
                sp1.paragraph_format.keep_with_next = True
                if sp1.runs:
                    set_run_font(sp1.runs[0], size_pt=11, bold=True, italic=False)

            if i + 2 < len(doc.paragraphs):
                sp2 = doc.paragraphs[i + 2]
                sp2.text = signer_name
                sp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
                sp2.paragraph_format.keep_with_next = bool(signer_phone)
                if sp2.runs:
                    set_run_font(sp2.runs[0], size_pt=11, bold=True, italic=False)

            if i + 3 < len(doc.paragraphs):
                sp3 = doc.paragraphs[i + 3]
                if signer_phone:
                    sp3.text = signer_phone
                    sp3.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if sp3.runs:
                        set_run_font(sp3.runs[0], size_pt=11, bold=False, italic=True)
                else:
                    sp3._element.getparent().remove(sp3._element)
            return p
    return None


def _populate_bc01_sections(doc, init_data):
    """Fill template Section IV, V, VI in place for BC 01 (identical standard to Cyberlogs BC 01)."""
    for i, p in enumerate(doc.paragraphs):
        if "4.1. Thời gian giám định" in p.text:
            time_p = doc.paragraphs[i + 1]
            time_p.text = init_data.get("survey_time") or "Từ ... đến ... ngày ..."
            if time_p.runs:
                set_run_font(time_p.runs[0], size_pt=11)
            break

    t3 = doc.tables[3]
    t3_data = [
        ("Hạng mục", "Khối lượng"),
        ("Lượng giãn nước sau hiệu chỉnh (Full Corrected Displacement)", init_data.get("displacement", "")),
        ("Nhiên liệu (FO + DO)", init_data.get("fuel", "")),
        ("Nước ngọt (FW)", init_data.get("fresh_water", "")),
        ("Nước dằn (BW)", init_data.get("ballast_water", "")),
        ("Hàng hóa khác", init_data.get("other", "0,000 tấn")),
        ("Trọng lượng tàu không (Light Ship - LS)", init_data.get("light_ship", "")),
        ("Cargo + Constant", init_data.get("cargo_plus_constant", "")),
    ]
    for idx, (cat, val) in enumerate(t3_data):
        is_head = idx == 0
        is_imp = idx in (0, 1, 7)
        txt_color = (255, 255, 255) if is_head else (0, 0, 0)
        set_cell_text(
            t3.rows[idx].cells[0],
            cat,
            bold=is_imp,
            font_size=10.5,
            align=WD_ALIGN_PARAGRAPH.CENTER if is_head else WD_ALIGN_PARAGRAPH.LEFT,
            color_rgb=txt_color,
        )
        set_cell_text(
            t3.rows[idx].cells[1],
            val,
            bold=is_imp,
            font_size=10.5,
            align=WD_ALIGN_PARAGRAPH.CENTER if is_head else WD_ALIGN_PARAGRAPH.RIGHT,
            color_rgb=txt_color,
        )
        if is_head:
            set_cell_shading(t3.rows[idx].cells[0], "1F3864")
            set_cell_shading(t3.rows[idx].cells[1], "1F3864")
        set_cell_border(t3.rows[idx].cells[0])
        set_cell_border(t3.rows[idx].cells[1])

    for i, p in enumerate(doc.paragraphs):
        if "4.3. Nhận xét về Constant" in p.text:
            comment_p = doc.paragraphs[i + 1]
            comment_p.text = init_data.get("constant_comment", "")
            for r in comment_p.runs:
                set_run_font(r, size_pt=11)
            comment_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            comment_p.paragraph_format.line_spacing = 1.25
            comment_p.paragraph_format.space_after = Pt(6)

            note_p = doc.paragraphs[i + 2]
            note_p.text = init_data.get(
                "constant_note",
                "Lưu ý: Đây là kết quả tạm tính tại lần giám định đầu. Lượng hàng thực tế giao nhận sẽ được xác định chính xác sau khi hoàn tất giám định mớn nước lần cuối và kết quả cân tại cảng Cái Lân / cảng nội địa là cơ sở quyết toán cuối cùng.",
            )
            if note_p.runs:
                set_run_font(note_p.runs[0], size_pt=11, italic=True)
            note_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            break

    t4 = doc.tables[4]
    parties = init_data.get("parties_summary", [])
    if parties:
        while len(t4.rows) < len(parties) + 1:
            t4.add_row()
        while len(t4.rows) > len(parties) + 1:
            tr = t4.rows[-1]._tr
            tr.getparent().remove(tr)

        headers = ["STT", "Các bên liên quan", "Cargo +\nConstant (tấn)", "Constant tính\ntoán (tấn)", "Dự kiến thiếu\n(tấn)", "Tỷ lệ thiếu\n(%)"]
        for ci, h in enumerate(headers):
            set_cell_text(t4.rows[0].cells[ci], h, bold=True, font_size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
            set_cell_shading(t4.rows[0].cells[ci], "E4ECF6")
            set_cell_border(t4.rows[0].cells[ci])

        for ri, p_row in enumerate(parties, start=1):
            row_cells = t4.rows[ri].cells
            for ci, val in enumerate(p_row):
                align = WD_ALIGN_PARAGRAPH.LEFT if ci == 1 else WD_ALIGN_PARAGRAPH.CENTER
                bold = ci == 0 or ri == 1
                set_cell_text(row_cells[ci], str(val), bold=bold, font_size=10, align=align)
                set_cell_border(row_cells[ci])
    else:
        t4._tbl.getparent().remove(t4._tbl)
        for p in list(doc.paragraphs):
            if "TỔNG HỢP KẾT QUẢ CỦA CÁC BÊN LIÊN QUAN" in p.text:
                p._element.getparent().remove(p._element)
                break

    for i, p in enumerate(doc.paragraphs):
        if "KẾT QUẢ DỠ HÀNG TẠI KHU NEO" in p.text:
            if init_data.get("initial_section_vi_heading"):
                p.text = ""
                r_h = p.add_run(f"VI.\t{init_data['initial_section_vi_heading']}")
                set_run_font(r_h, size_pt=13, bold=True)
            disch_p = doc.paragraphs[i + 1]
            disch_p.text = init_data.get("initial_section_vi") or "Tàu đã hoàn thành công tác giám định mớn nước lần đầu."
            if disch_p.runs:
                set_run_font(disch_p.runs[0], size_pt=11)
            disch_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            update_p = doc.paragraphs[i + 2]
            update_p.text = "Chúng tôi sẽ cập nhật thông tin lô hàng vào các báo cáo tiếp theo."
            if update_p.runs:
                set_run_font(update_p.runs[0], size_pt=11)
            break


def _clear_template_sections_iv_to_vi(doc):
    """Remove template paragraphs/tables between Section III and Sign-off so INTERMEDIATE/FINAL rebuild cleanly."""
    body = doc.element.body
    children = list(body)
    start_removing = False
    for el in children:
        tag = el.tag.split("}")[-1]
        if tag == "p":
            txt = "".join(el.itertext())
            if "IV." in txt and "KẾT QUẢ GIÁM ĐỊNH" in txt:
                start_removing = True
            elif "Trân trọng kính báo!" in txt:
                break
        if start_removing:
            body.remove(el)


def _append_appendices_section(doc, appendix_images, section_roman="V"):
    if not appendix_images:
        return
    new_sec = doc.add_section()
    new_sec.header.is_linked_to_previous = False
    for hp in new_sec.header.paragraphs:
        hp.text = ""
        for r in list(hp.runs):
            r._r.getparent().remove(r._r)
        for d in hp._p.xpath(".//w:drawing"):
            d.getparent().remove(d)
    new_sec.footer.is_linked_to_previous = False

    p_hdr = doc.add_paragraph()
    r_hdr = p_hdr.add_run(f"{section_roman}.\tPHỤ LỤC BIÊN BẢN HIỆN TRƯỜNG & CHỨNG TỪ TÀU")
    set_run_font(r_hdr, size_pt=12, bold=True)
    p_hdr.paragraph_format.space_before = Pt(6)
    p_hdr.paragraph_format.space_after = Pt(8)

    temp_files = []
    try:
        for idx, item in enumerate(appendix_images, start=1):
            img_path = item.get("path")
            if not img_path or not os.path.exists(img_path):
                continue
            if idx > 1:
                doc.add_page_break()
            title = item.get("title") or f"• Phụ lục {idx}"
            rotate = item.get("rotate", 0)
            width_in = item.get("width_in", 5.8)

            p_title = doc.add_paragraph()
            p_title.paragraph_format.space_before = Pt(6)
            p_title.paragraph_format.space_after = Pt(6)
            p_title.paragraph_format.keep_with_next = True
            set_run_font(p_title.add_run(title), size_pt=10.5, bold=True)

            fd, temp_png = tempfile.mkstemp(suffix=".png")
            os.close(fd)
            temp_files.append(temp_png)

            im = Image.open(img_path)
            im = ImageOps.exif_transpose(im)
            if rotate:
                im = im.rotate(rotate, expand=True)
            if im.mode not in ("RGB", "RGBA"):
                im = im.convert("RGB")
            im.save(temp_png, "PNG")

            p_pic = doc.add_paragraph()
            p_pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_pic.paragraph_format.space_after = Pt(12)
            p_pic.add_run().add_picture(temp_png, width=Inches(width_in))
    finally:
        for tf in temp_files:
            try:
                os.remove(tf)
            except Exception:
                pass


def verify_generated_docx(docx_path):
    """Run automated layout, formatting & Cảng Cái Lân compliance checks on output .docx."""
    doc = docx.Document(docx_path)
    issues = []

    # 1. Header P0 single line & right tab at 6.69 in
    p0 = doc.paragraphs[0]
    if "\n" in p0.text:
        issues.append("P[0] contains unexpected newline")
    tabs = [round(ts.position.inches, 2) for ts in p0.paragraph_format.tab_stops]
    if 6.69 not in tabs:
        issues.append(f"P[0] missing 6.69 in right tab stop (found {tabs})")

    # 2. Check no dark text on #1F3864 fill and check borders
    for ti, tbl in enumerate(doc.tables):
        for ri, row in enumerate(tbl.rows):
            for ci, cell in enumerate(row.cells):
                fills = cell._tc.xpath(".//w:shd/@w:fill")
                if "1F3864" in fills:
                    for p in cell.paragraphs:
                        for r in p.runs:
                            col = str(r.font.color.rgb) if r.font.color and r.font.color.rgb else None
                            if r.text.strip() and col != "FFFFFF":
                                issues.append(f"Table {ti} R{ri}C{ci} has #1F3864 fill with non-white text ({col})")
                if ti >= 3 and not cell._tc.xpath(".//w:tcBorders"):
                    issues.append(f"Table {ti} R{ri}C{ci} missing borders")

    # 3. Appendix section header must have zero drawings (no APEX logo)
    if len(doc.sections) > 1:
        for si in range(1, len(doc.sections)):
            drawings = doc.sections[si].header._element.xpath(".//w:drawing")
            if drawings:
                issues.append(f"Appendix section {si} still contains {len(drawings)} header drawings/logos")

    # 4. Placeholder & forbidden barge-section leak check
    full_text = "\n".join(p.text for p in doc.paragraphs)
    for marker in ("…………", "[...]", "[0.000,000]"):
        if marker in full_text:
            issues.append(f"Unreplaced template placeholder found: {marker}")
    if "SỐ LIỆU SÀ LAN CUỐI CÙNG" in full_text.upper():
        issues.append("Unexpected barge section ('SỐ LIỆU SÀ LAN CUỐI CÙNG') found in Cảng Cái Lân report")

    return {"ok": len(issues) == 0, "issues": issues}


def find_soffice_bin():
    for cand in [
        shutil.which("soffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/Users/macbook/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
    ]:
        if cand and os.path.isfile(cand) and os.access(cand, os.X_OK):
            return cand
    return None


def convert_docx_to_pdf(docx_path):
    """Convert generated .docx to sibling .pdf cleanly via headless LibreOffice."""
    soffice = find_soffice_bin()
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) not found for DOCX->PDF conversion")

    abs_docx = os.path.abspath(docx_path)
    pdf_path = os.path.splitext(abs_docx)[0] + ".pdf"
    base_name = os.path.basename(abs_docx)
    stem = os.path.splitext(base_name)[0]

    with tempfile.TemporaryDirectory(prefix="apex_cailan_lo_") as tmp_dir:
        work_docx = os.path.join(tmp_dir, base_name)
        profile_dir = os.path.join(tmp_dir, "lo_profile")
        os.makedirs(profile_dir, exist_ok=True)
        shutil.copy2(abs_docx, work_docx)

        cmd = [
            soffice,
            "--headless",
            "--norestore",
            "--nodefault",
            "--nofirststartwizard",
            f"-env:UserInstallation=file://{profile_dir}",
            "--convert-to",
            "pdf",
            "--outdir",
            tmp_dir,
            work_docx,
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        tmp_pdf = os.path.join(tmp_dir, f"{stem}.pdf")
        if proc.returncode != 0 or not os.path.exists(tmp_pdf) or os.path.getsize(tmp_pdf) == 0:
            raise RuntimeError(
                f"soffice PDF conversion failed (rc={proc.returncode}): {(proc.stderr or proc.stdout).strip()}"
            )
        shutil.move(tmp_pdf, pdf_path)
    return pdf_path


def build_summary_text(data):
    """Build synchronized Case 1 formal summary Text for Cảng Cái Lân (all 2-3 draft survey stages)."""
    return build_standardized_summary_text(
        data,
        customer_default="Công ty Cổ phần Cảng Quảng Ninh",
        default_port="Cảng Cái Lân",
        is_cailan=True,
    )


def generate_report(data, template_path=DEFAULT_TEMPLATE_PATH, output_path=None, export_pdf=True):
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template not found: {template_path}")

    stage = data.get("stage", "INITIAL").upper()
    seq = int(data.get("report_seq", 1))
    doc = docx.Document(template_path)

    _fill_top_header_and_summary(doc, data, seq, stage)

    init_data = data.get("initial_survey") or data
    inter_data = data.get("intermediate_survey") or {}
    final_data = data.get("final_survey") or {}
    vessel_disp = data.get("vessel_name") or data.get("particulars", {}).get("vessel_name", "")

    if stage == "INITIAL":
        _populate_bc01_sections(doc, init_data)
        _format_signoff(doc, data)
        _append_appendices_section(doc, data.get("appendix_images", []), section_roman="VII")

    elif stage == "INTERMEDIATE":
        # BC 02 (Mớn giữa): Retain Initial draft survey (4.1) + Intermediate draft survey by party (4.2), NO barges
        _clear_template_sections_iv_to_vi(doc)
        signoff_p = _format_signoff(doc, data)
        anchor_p = signoff_p

        insert_section_heading_before(anchor_p, "IV.", "KẾT QUẢ GIÁM ĐỊNH MỚN NƯỚC")
        insert_subsection_heading_before(anchor_p, "4.1. Kết quả giám định mớn nước lần đầu")
        if init_data.get("survey_time"):
            insert_paragraph_before(
                anchor_p,
                f"Thời gian giám định mớn đầu: {init_data['survey_time']}",
                size_pt=11,
                space_before=2,
                space_after=3,
            )
        render_draft_survey_table_before(doc, anchor_p, init_data, title_label="Cargo + Constant (Mớn đầu)")
        if init_data.get("constant_comment"):
            insert_paragraph_before(
                anchor_p,
                init_data["constant_comment"],
                size_pt=11,
                space_before=2,
                space_after=4,
                line_spacing=1.2,
            )
        if init_data.get("constant_note"):
            insert_paragraph_before(
                anchor_p,
                init_data["constant_note"],
                italic=True,
                size_pt=10.5,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                space_before=1,
                space_after=4,
            )
        if init_data.get("parties_summary"):
            lbl_p = insert_paragraph_before(
                anchor_p,
                "Tổng hợp kết quả mớn nước lần đầu của các bên liên quan:",
                bold=True,
                size_pt=10.5,
                space_before=3,
                space_after=3,
            )
            lbl_p.paragraph_format.keep_with_next = True
            render_parties_table_before(doc, anchor_p, init_data["parties_summary"])

        render_intermediate_block_before(doc, anchor_p, inter_data, sub_label="4.2.", include_notes=True)
        insert_paragraph_before(
            anchor_p,
            "Chúng tôi sẽ tiếp tục cập nhật kết quả giám định mớn nước lần cuối vào báo cáo kết thúc.",
            size_pt=11,
            space_before=4,
            space_after=6,
        )
        _append_appendices_section(doc, data.get("appendix_images", []), section_roman="V")

    elif stage == "FINAL":
        # BC KẾT THÚC: Summary of initial + intermediate (if performed) + Final Draft Survey (NO barges)
        _clear_template_sections_iv_to_vi(doc)
        signoff_p = _format_signoff(doc, data)
        anchor_p = signoff_p

        insert_section_heading_before(anchor_p, "IV.", "KẾT QUẢ GIÁM ĐỊNH MỚN NƯỚC TÀU BIỂN")
        insert_subsection_heading_before(anchor_p, "4.1. Tóm tắt kết quả giám định mớn nước lần đầu")
        if init_data.get("survey_time"):
            insert_paragraph_before(
                anchor_p,
                f"Thời gian giám định mớn đầu: {init_data['survey_time']}",
                size_pt=11,
                space_before=2,
                space_after=3,
            )
        render_draft_survey_table_before(doc, anchor_p, init_data, title_label="Cargo + Constant (Mớn đầu)")
        if init_data.get("constant_comment"):
            insert_paragraph_before(
                anchor_p,
                init_data["constant_comment"],
                size_pt=11,
                space_before=2,
                space_after=4,
                line_spacing=1.2,
            )

        next_sub = "4.2."
        if inter_data.get("has_data"):
            render_intermediate_block_before(doc, anchor_p, inter_data, sub_label="4.2.", include_notes=False)
            next_sub = "4.3."

        render_final_block_before(doc, anchor_p, final_data, sub_label=next_sub, vessel_disp=vessel_disp)
        _append_appendices_section(doc, data.get("appendix_images", []), section_roman="V")
    else:
        raise ValueError(f"Unsupported stage: {stage} (expected INITIAL, INTERMEDIATE, or FINAL)")

    if not output_path:
        output_path = get_report_output_path(data.get("vessel_name", "VESSEL"), seq, stage)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    doc.save(output_path)
    check = verify_generated_docx(output_path)

    summary_txt = build_summary_text(data)
    summary_path = os.path.join(os.path.dirname(output_path), f"summary_bc_{seq:02d}.txt")
    with open(summary_path, "w", encoding="utf-8") as sf:
        sf.write(summary_txt + "\n")
    check["summary_file"] = summary_path
    check["summary_text"] = summary_txt

    check["pdf_file"] = None
    check["pdf_ok"] = False
    if export_pdf:
        try:
            pdf_path = convert_docx_to_pdf(output_path)
            check["pdf_file"] = pdf_path
            check["pdf_ok"] = os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0
            if not check["pdf_ok"]:
                check["issues"].append("Generated PDF file missing or empty")
                check["ok"] = False
        except Exception as exc:
            check["issues"].append(f"PDF conversion error: {exc}")
            check["ok"] = False
    return output_path, check


def main():
    parser = argparse.ArgumentParser(description="Generate APEX Cảng Cái Lân sequential Word + PDF report")
    parser.add_argument("--json", required=True, help="Path to incoming stage payload JSON")
    parser.add_argument("--template", default=DEFAULT_TEMPLATE_PATH, help="Path to template .docx")
    parser.add_argument("--output", default=None, help="Output .docx path")
    parser.add_argument("--batch-dir", default="", help="Incoming Telegram batch directory")
    parser.add_argument("--no-state", action="store_true", help="Skip merging/saving persistent vessel state")
    parser.add_argument("--no-pdf", action="store_true", help="Skip automatic sibling .pdf conversion")
    args = parser.parse_args()

    with open(args.json, "r", encoding="utf-8") as f:
        payload = json.load(f)

    seq = int(payload.get("report_seq", 1))
    stage = payload.get("stage", "INITIAL").upper()
    vname = payload.get("vessel_name") or payload.get("particulars", {}).get("vessel_name") or "UNKNOWN"
    out_path = args.output or get_report_output_path(vname, seq, stage)
    text_case = classify_report_mode(payload, is_cailan=True)
    fetch_field_media = True

    if args.no_state:
        merged_data = copy.deepcopy(payload)
        merged_data["text_case"] = text_case
        merged_data["fetch_field_media"] = fetch_field_media
    else:
        merged_data = merge_and_save_vessel_state(payload, output_file=out_path, batch_dir=args.batch_dir)
        merged_data["text_case"] = text_case
        merged_data["fetch_field_media"] = fetch_field_media
        merged_dump = os.path.join(os.path.dirname(out_path), f"merged_bc_{seq:02d}.json")
        _atomic_write_json(merged_dump, merged_data)

    final_path, check = generate_report(merged_data, template_path=args.template, output_path=out_path, export_pdf=not args.no_pdf)
    print(json.dumps({
        "ok": check["ok"],
        "output_file": final_path,
        "pdf_file": check.get("pdf_file"),
        "pdf_ok": check.get("pdf_ok", False),
        "summary_file": check.get("summary_file"),
        "text_case": text_case,
        "fetch_field_media": fetch_field_media,
        "verification_issues": check["issues"],
        "stage": stage,
        "report_seq": seq,
        "vessel_name": vname,
    }, ensure_ascii=False, indent=2))
    if not check["ok"]:
        sys.exit(2)


if __name__ == "__main__":
    main()
