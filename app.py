import html
import io
import re
from xml.sax.saxutils import escape as xml_escape

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.worksheet.dimensions import ColumnDimension
from openpyxl.worksheet.pagebreak import Break
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Table, TableStyle

st.set_page_config(page_title="Spreadsheet", layout="wide")

FOOTER_EQUIV_ROWS = 5


def clean_cell_str(value) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def try_float(val: str) -> float | None:
    try:
        return float(val.replace(",", "").strip())
    except ValueError:
        return None


def split_alpha_num(val: str) -> tuple[str, int] | None:
    cleaned = val.strip().lower()
    m = re.match(r"^(.*?)(\d+)$", cleaned)
    if not m:
        return None
    return (m.group(1), int(m.group(2)))


def match_range(df: pd.DataFrame, col: str, start_val: str, stop_val: str) -> list[int]:
    start_s = start_val.strip()
    stop_s = stop_val.strip()
    if not start_s and not stop_s:
        return []

    if col == "[Row Number (1-based)]":
        total = len(df)
        f_start = try_float(start_s) if start_s else None
        f_stop = try_float(stop_s) if stop_s else None
        lo = int(f_start) if f_start is not None else 1
        hi = int(f_stop) if f_stop is not None else total
        if lo > hi:
            lo, hi = hi, lo
        lo = max(1, lo)
        hi = min(total, hi)
        if lo > hi:
            return []
        return list(range(lo - 1, hi))

    series = df[col]

    f_start = try_float(start_s) if start_s else None
    f_stop = try_float(stop_s) if stop_s else None
    both_numeric = (not start_s or f_start is not None) and (not stop_s or f_stop is not None)

    if both_numeric and (
        pd.api.types.is_numeric_dtype(series)
        or pd.to_numeric(series, errors="coerce").notna().any()
    ):
        num_s = pd.to_numeric(series, errors="coerce")
        if f_start is not None and f_stop is not None:
            lo, hi = min(f_start, f_stop), max(f_start, f_stop)
            mask = num_s.between(lo, hi, inclusive="both").fillna(False)
        elif f_start is not None:
            mask = (num_s >= f_start).fillna(False)
        else:
            mask = (num_s <= f_stop).fillna(False)
        return df.index[mask].tolist()

    if pd.api.types.is_datetime64_any_dtype(series):
        d_start = pd.to_datetime(start_s, errors="coerce") if start_s else pd.NaT
        d_stop = pd.to_datetime(stop_s, errors="coerce") if stop_s else pd.NaT
        if (not start_s or pd.notna(d_start)) and (not stop_s or pd.notna(d_stop)):
            if pd.notna(d_start) and pd.notna(d_stop):
                lo, hi = min(d_start, d_stop), max(d_start, d_stop)
                mask = series.between(lo, hi, inclusive="both").fillna(False)
            elif pd.notna(d_start):
                mask = (series >= d_start).fillna(False)
            else:
                mask = (series <= d_stop).fillna(False)
            return df.index[mask].tolist()

    p_start = split_alpha_num(start_s) if start_s else None
    p_stop = split_alpha_num(stop_s) if stop_s else None
    if p_start and p_stop and (p_start[0] == p_stop[0] or p_stop[0] == ""):
        prefix = p_start[0]
        lo, hi = min(p_start[1], p_stop[1]), max(p_start[1], p_stop[1])
        matched = []
        for idx, val in enumerate(series.tolist()):
            parsed = split_alpha_num(clean_cell_str(val))
            if parsed and parsed[0] == prefix and lo <= parsed[1] <= hi:
                matched.append(idx)
        return matched
    if p_start and not stop_s and p_start[0]:
        prefix, lo = p_start
        matched = []
        for idx, val in enumerate(series.tolist()):
            parsed = split_alpha_num(clean_cell_str(val))
            if parsed and parsed[0] == prefix and parsed[1] >= lo:
                matched.append(idx)
        return matched
    if p_stop and not start_s and p_stop[0]:
        prefix, hi = p_stop
        matched = []
        for idx, val in enumerate(series.tolist()):
            parsed = split_alpha_num(clean_cell_str(val))
            if parsed and parsed[0] == prefix and parsed[1] <= hi:
                matched.append(idx)
        return matched

    s_low = series.map(clean_cell_str).str.lower()
    st_low = start_s.lower()
    sp_low = stop_s.lower()
    if st_low and sp_low:
        lo_s, hi_s = sorted([st_low, sp_low])
        mask = (s_low >= lo_s) & ((s_low <= hi_s) | s_low.str.startswith(hi_s))
    elif st_low:
        mask = s_low >= st_low
    else:
        mask = (s_low <= sp_low) | s_low.str.startswith(sp_low)
    return df.index[mask & (s_low != "")].tolist()


def guess_column_index(columns: list[str], keywords: list[str], fallback: int = 0) -> int:
    for kw in keywords:
        for idx, col in enumerate(columns):
            if kw in col.lower():
                return idx
    return min(fallback, max(0, len(columns) - 1))


def build_attendance_df(
    source_df: pd.DataFrame,
    roll_col: str,
    name_col: str,
    usn_col: str,
) -> pd.DataFrame:
    if roll_col == "[Auto 1, 2, 3...]":
        rolls = list(range(1, len(source_df) + 1))
    else:
        rolls = [clean_cell_str(v) for v in source_df[roll_col].tolist()]

    names = (
        [""] * len(source_df)
        if name_col == "[None]"
        else [clean_cell_str(v) for v in source_df[name_col].tolist()]
    )
    usns = (
        [""] * len(source_df)
        if usn_col == "[None]"
        else [clean_cell_str(v) for v in source_df[usn_col].tolist()]
    )

    return pd.DataFrame(
        {
            "Roll No.": rolls,
            "Name of the Student": names,
            "USN": usns,
            "Answer Booklet No": [""] * len(source_df),
            "Signature": [""] * len(source_df),
        }
    )


def split_into_pages(df: pd.DataFrame, rows_per_page: int) -> list[pd.DataFrame]:
    if df.empty:
        return [df]
    last_cap = max(1, int(rows_per_page))
    non_last_cap = last_cap + FOOTER_EQUIV_ROWS
    pages = []
    start = 0
    total = len(df)
    while start < total:
        remaining = total - start
        if remaining <= last_cap:
            pages.append(df.iloc[start:total].copy())
            break
        if remaining <= non_last_cap:
            pages.append(df.iloc[start : start + last_cap].copy())
            start += last_cap
        else:
            pages.append(df.iloc[start : start + non_last_cap].copy())
            start += non_last_cap
    return pages


def count_pages(total_rows: int, rows_per_page: int) -> int:
    if total_rows <= 0:
        return 0
    last_cap = max(1, int(rows_per_page))
    non_last_cap = last_cap + FOOTER_EQUIV_ROWS
    pages = 0
    start = 0
    while start < total_rows:
        remaining = total_rows - start
        pages += 1
        if remaining <= last_cap:
            break
        if remaining <= non_last_cap:
            start += last_cap
        else:
            start += non_last_cap
    return pages


def apply_border_to_range(ws, min_row: int, min_col: int, max_row: int, max_col: int, border: Border) -> None:
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = border


def to_excel_bytes(
    df: pd.DataFrame,
    college_name: str,
    department_name: str,
    branch_name: str,
    room_no: str,
    test_header: str,
    rows_per_page: int = 25,
    extra_blank_rows: int = 0,
) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Attendance Sheet"

    thin_side = Side(style="thin", color="000000")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    branch_left_border = Border(left=thin_side, right=None, top=thin_side, bottom=thin_side)
    branch_right_border = Border(left=None, right=thin_side, top=thin_side, bottom=thin_side)

    font_title = Font(name="Times New Roman", size=13, bold=True, color="000000")
    font_dept = Font(name="Times New Roman", size=12, bold=True, color="000000")
    font_header = Font(name="Times New Roman", size=11, bold=True, color="000000")
    font_sub_header = Font(name="Times New Roman", size=10.5, bold=True, color="000000")
    font_entry = Font(name="Times New Roman", size=11, bold=False, color="000000")

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_left_nowrap = Alignment(horizontal="left", vertical="center", wrap_text=False)
    align_right = Alignment(horizontal="right", vertical="center", wrap_text=True)
    align_top_center = Alignment(horizontal="center", vertical="top", wrap_text=True)
    align_top_left = Alignment(horizontal="left", vertical="top", wrap_text=True)

    room_text = f"ROOM No: {room_no.strip()}" if room_no.strip() else "ROOM No:"
    pages = split_into_pages(df, rows_per_page)
    current_row = 1

    for page_idx, page_df in enumerate(pages):
        is_last_page = page_idx == len(pages) - 1

        r1 = current_row
        ws.merge_cells(start_row=r1, start_column=1, end_row=r1, end_column=5)
        ws.cell(row=r1, column=1, value=college_name.strip()).font = font_title
        ws.cell(row=r1, column=1).alignment = align_center
        ws.row_dimensions[r1].height = 22
        apply_border_to_range(ws, r1, 1, r1, 5, cell_border)

        r2 = r1 + 1
        ws.merge_cells(start_row=r2, start_column=1, end_row=r2, end_column=5)
        ws.cell(row=r2, column=1, value=department_name.strip()).font = font_dept
        ws.cell(row=r2, column=1).alignment = align_center
        ws.row_dimensions[r2].height = 20
        apply_border_to_range(ws, r2, 1, r2, 5, cell_border)

        r3 = r1 + 2
        ws.cell(row=r3, column=1, value="BRANCH-").font = font_header
        ws.cell(row=r3, column=1).alignment = align_left_nowrap
        ws.cell(row=r3, column=1).border = branch_left_border

        ws.cell(row=r3, column=2, value=branch_name.strip()).font = font_header
        ws.cell(row=r3, column=2).alignment = align_right
        ws.cell(row=r3, column=2).border = branch_right_border

        ws.cell(row=r3, column=3, value="ATTENDANCE SHEET").font = font_sub_header
        ws.cell(row=r3, column=3).alignment = align_center
        ws.cell(row=r3, column=3).border = cell_border

        ws.merge_cells(start_row=r3, start_column=4, end_row=r3, end_column=5)
        ws.cell(row=r3, column=4, value=room_text).font = font_sub_header
        ws.cell(row=r3, column=4).alignment = align_left
        apply_border_to_range(ws, r3, 4, r3, 5, cell_border)
        ws.row_dimensions[r3].height = 20

        r4 = r1 + 3
        r5 = r1 + 4
        ws.merge_cells(start_row=r4, start_column=1, end_row=r5, end_column=1)
        ws.cell(row=r4, column=1, value="Roll\nNo.").font = font_header
        ws.cell(row=r4, column=1).alignment = align_top_center
        apply_border_to_range(ws, r4, 1, r5, 1, cell_border)

        ws.merge_cells(start_row=r4, start_column=2, end_row=r5, end_column=2)
        ws.cell(row=r4, column=2, value="Name of the Student").font = font_header
        ws.cell(row=r4, column=2).alignment = align_top_left
        apply_border_to_range(ws, r4, 2, r5, 2, cell_border)

        ws.merge_cells(start_row=r4, start_column=3, end_row=r5, end_column=3)
        ws.cell(row=r4, column=3, value="USN").font = font_header
        ws.cell(row=r4, column=3).alignment = align_top_center
        apply_border_to_range(ws, r4, 3, r5, 3, cell_border)

        ws.merge_cells(start_row=r4, start_column=4, end_row=r4, end_column=5)
        ws.cell(row=r4, column=4, value=test_header.strip()).font = font_sub_header
        ws.cell(row=r4, column=4).alignment = align_center
        apply_border_to_range(ws, r4, 4, r4, 5, cell_border)

        ws.cell(row=r5, column=4, value="Answer Booklet No").font = font_sub_header
        ws.cell(row=r5, column=4).alignment = align_center
        ws.cell(row=r5, column=4).border = cell_border

        ws.cell(row=r5, column=5, value="Signature").font = font_sub_header
        ws.cell(row=r5, column=5).alignment = align_center
        ws.cell(row=r5, column=5).border = cell_border

        ws.row_dimensions[r4].height = 19
        ws.row_dimensions[r5].height = 19

        current_row = r5 + 1
        blanks_this_page = max(0, extra_blank_rows) if is_last_page else 0
        body_row_count = len(page_df) + blanks_this_page
        available_body_height = 520.0 if is_last_page else 620.0
        entry_height = min(21.0, max(16.0, available_body_height / max(1, body_row_count)))

        for _, row in page_df.iterrows():
            roll_val = row["Roll No."]
            name_val = row["Name of the Student"]
            usn_val = row["USN"]

            roll_clean = None
            if not pd.isna(roll_val) and str(roll_val).strip() != "":
                roll_clean = int(roll_val) if str(roll_val).strip().isdigit() else str(roll_val).strip()

            c1 = ws.cell(row=current_row, column=1, value=roll_clean)
            c1.font = font_entry
            c1.alignment = align_center
            c1.border = cell_border

            c2 = ws.cell(row=current_row, column=2, value=None if pd.isna(name_val) or name_val == "" else str(name_val))
            c2.font = font_entry
            c2.alignment = align_left
            c2.border = cell_border

            c3 = ws.cell(row=current_row, column=3, value=None if pd.isna(usn_val) or usn_val == "" else str(usn_val))
            c3.font = font_entry
            c3.alignment = align_center
            c3.border = cell_border

            c4 = ws.cell(row=current_row, column=4, value=None)
            c4.font = font_entry
            c4.alignment = align_center
            c4.border = cell_border

            c5 = ws.cell(row=current_row, column=5, value=None)
            c5.font = font_entry
            c5.alignment = align_center
            c5.border = cell_border

            ws.row_dimensions[current_row].height = entry_height
            current_row += 1

        for _ in range(blanks_this_page):
            for col_idx in range(1, 6):
                c = ws.cell(row=current_row, column=col_idx, value=None)
                c.font = font_entry
                c.border = cell_border
            ws.row_dimensions[current_row].height = entry_height
            current_row += 1

        if is_last_page:
            for label in ("No. of Students Present", "No. of Students Absent", "Total"):
                ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=2)
                lbl_cell = ws.cell(row=current_row, column=1, value=label)
                lbl_cell.font = font_header
                lbl_cell.alignment = align_center
                apply_border_to_range(ws, current_row, 1, current_row, 5, cell_border)
                ws.row_dimensions[current_row].height = 19
                current_row += 1

            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=2)
            ws.cell(row=current_row, column=1, value="Name of the Invigilator").font = font_header
            ws.cell(row=current_row, column=1).alignment = align_center

            ws.cell(row=current_row, column=3, value="Department").font = font_header
            ws.cell(row=current_row, column=3).alignment = align_center

            ws.merge_cells(start_row=current_row, start_column=4, end_row=current_row, end_column=5)
            ws.cell(row=current_row, column=4, value="Signature of the Invigilator").font = font_header
            ws.cell(row=current_row, column=4).alignment = align_center

            apply_border_to_range(ws, current_row, 1, current_row, 5, cell_border)
            ws.row_dimensions[current_row].height = 19
            current_row += 1

            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=2)
            ws.merge_cells(start_row=current_row, start_column=4, end_row=current_row, end_column=5)
            apply_border_to_range(ws, current_row, 1, current_row, 5, cell_border)
            ws.row_dimensions[current_row].height = 24
            current_row += 1
        else:
            ws.row_breaks.append(Break(id=current_row - 1))

    ws.column_dimensions["A"].width = 11.5
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 21
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 18

    ws.sheet_format.baseColWidth = None
    ws.sheet_format.defaultColWidth = 0
    ws.sheet_format.defaultRowHeight = 14.4
    ws.sheet_format.zeroHeight = True

    ws.column_dimensions["F"] = ColumnDimension(
        ws,
        min=6,
        max=16384,
        width=8.88671875,
        hidden=True,
    )

    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def to_pdf_bytes(
    df: pd.DataFrame,
    college_name: str,
    department_name: str,
    branch_name: str,
    room_no: str,
    test_header: str,
    rows_per_page: int = 25,
    extra_blank_rows: int = 0,
) -> bytes:
    buffer = io.BytesIO()
    page_size = A4

    doc = SimpleDocTemplate(
        buffer,
        pagesize=page_size,
        leftMargin=26,
        rightMargin=26,
        topMargin=22,
        bottomMargin=22,
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitleCell",
        parent=styles["Normal"],
        fontName="Times-Bold",
        fontSize=12.5,
        textColor=colors.black,
        alignment=1,
        leading=14,
    )
    dept_style = ParagraphStyle(
        "DeptCell",
        parent=styles["Normal"],
        fontName="Times-Bold",
        fontSize=11.5,
        textColor=colors.black,
        alignment=1,
        leading=13,
    )
    hdr_center = ParagraphStyle(
        "HdrCenter",
        parent=styles["Normal"],
        fontName="Times-Bold",
        fontSize=10,
        textColor=colors.black,
        alignment=1,
        leading=12,
    )
    hdr_left = ParagraphStyle(
        "HdrLeft",
        parent=styles["Normal"],
        fontName="Times-Bold",
        fontSize=10.5,
        textColor=colors.black,
        alignment=0,
        leading=12.5,
    )
    hdr_right = ParagraphStyle(
        "HdrRight",
        parent=styles["Normal"],
        fontName="Times-Bold",
        fontSize=10.5,
        textColor=colors.black,
        alignment=2,
        leading=12.5,
    )
    entry_center = ParagraphStyle(
        "EntryCenter",
        parent=styles["Normal"],
        fontName="Times-Roman",
        fontSize=9.5,
        textColor=colors.black,
        alignment=1,
        leading=11,
    )
    entry_left = ParagraphStyle(
        "EntryLeft",
        parent=styles["Normal"],
        fontName="Times-Roman",
        fontSize=9.5,
        textColor=colors.black,
        alignment=0,
        leading=11,
    )

    usable_width = page_size[0] - doc.leftMargin - doc.rightMargin
    usable_height = page_size[1] - doc.topMargin - doc.bottomMargin - 14
    col_widths = [
        usable_width * 0.08,
        usable_width * 0.30,
        usable_width * 0.22,
        usable_width * 0.22,
        usable_width * 0.18,
    ]
    branch_inner_width = col_widths[0] + col_widths[1] - 8
    room_text = f"ROOM No: {room_no.strip()}" if room_no.strip() else "ROOM No:"

    pages = split_into_pages(df, rows_per_page)
    elements = []

    for page_idx, page_df in enumerate(pages):
        is_last_page = page_idx == len(pages) - 1

        branch_cell = Table(
            [[Paragraph("BRANCH-", hdr_left), Paragraph(xml_escape(branch_name.strip()), hdr_right)]],
            colWidths=[branch_inner_width * 0.45, branch_inner_width * 0.55],
        )
        branch_cell.setStyle(
            TableStyle(
                [
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ]
            )
        )

        table_data = [
            [Paragraph(xml_escape(college_name.strip()), title_style), "", "", "", ""],
            [Paragraph(xml_escape(department_name.strip()), dept_style), "", "", "", ""],
            [
                branch_cell,
                "",
                Paragraph("ATTENDANCE SHEET", hdr_center),
                Paragraph(xml_escape(room_text), hdr_left),
                "",
            ],
            [
                Paragraph("Roll<br/>No.", hdr_center),
                Paragraph("Name of the Student", hdr_left),
                Paragraph("USN", hdr_center),
                Paragraph(xml_escape(test_header.strip()), hdr_center),
                "",
            ],
            [
                "",
                "",
                "",
                Paragraph("Answer Booklet No", hdr_center),
                Paragraph("Signature", hdr_center),
            ],
        ]

        for _, row in page_df.iterrows():
            roll_s = "" if pd.isna(row["Roll No."]) else str(row["Roll No."])
            name_s = "" if pd.isna(row["Name of the Student"]) else str(row["Name of the Student"])
            usn_s = "" if pd.isna(row["USN"]) else str(row["USN"])
            table_data.append(
                [
                    Paragraph(xml_escape(roll_s), entry_center),
                    Paragraph(xml_escape(name_s), entry_left),
                    Paragraph(xml_escape(usn_s), entry_center),
                    "",
                    "",
                ]
            )

        blanks_this_page = max(0, extra_blank_rows) if is_last_page else 0
        for _ in range(blanks_this_page):
            table_data.append(["", "", "", "", ""])

        header_heights = [22, 20, 20, 18, 18]
        footer_heights = [19, 19, 19, 19, 26] if is_last_page else []
        body_count = len(page_df) + blanks_this_page
        fixed_h = sum(header_heights) + sum(footer_heights)
        entry_h = min(21.5, max(14.5, (usable_height - fixed_h) / max(1, body_count)))

        style_cmds = [
            ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
            ("SPAN", (0, 0), (4, 0)),
            ("SPAN", (0, 1), (4, 1)),
            ("SPAN", (0, 2), (1, 2)),
            ("SPAN", (3, 2), (4, 2)),
            ("SPAN", (0, 3), (0, 4)),
            ("SPAN", (1, 3), (1, 4)),
            ("SPAN", (2, 3), (2, 4)),
            ("SPAN", (3, 3), (4, 3)),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("VALIGN", (0, 3), (2, 4), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]

        if is_last_page:
            footer_start = len(table_data)
            table_data.append([Paragraph("No. of Students Present", hdr_center), "", "", "", ""])
            table_data.append([Paragraph("No. of Students Absent", hdr_center), "", "", "", ""])
            table_data.append([Paragraph("Total", hdr_center), "", "", "", ""])
            table_data.append(
                [
                    Paragraph("Name of the Invigilator", hdr_center),
                    "",
                    Paragraph("Department", hdr_center),
                    Paragraph("Signature of the Invigilator", hdr_center),
                    "",
                ]
            )
            table_data.append(["", "", "", "", ""])
            style_cmds.extend(
                [
                    ("SPAN", (0, footer_start), (1, footer_start)),
                    ("SPAN", (0, footer_start + 1), (1, footer_start + 1)),
                    ("SPAN", (0, footer_start + 2), (1, footer_start + 2)),
                    ("SPAN", (0, footer_start + 3), (1, footer_start + 3)),
                    ("SPAN", (3, footer_start + 3), (4, footer_start + 3)),
                    ("SPAN", (0, footer_start + 4), (1, footer_start + 4)),
                    ("SPAN", (3, footer_start + 4), (4, footer_start + 4)),
                ]
            )

        row_heights = header_heights + [entry_h] * body_count + footer_heights
        table = Table(table_data, colWidths=col_widths, rowHeights=row_heights)
        table.setStyle(TableStyle(style_cmds))
        elements.append(table)

        if not is_last_page:
            elements.append(PageBreak())

    doc.build(elements)
    return buffer.getvalue()


def build_single_page_html(
    page_df: pd.DataFrame,
    college_name: str,
    department_name: str,
    branch_name: str,
    room_no: str,
    test_header: str,
    extra_blank_rows: int = 0,
    include_footer: bool = True,
) -> str:
    safe_branch_val = html.escape(branch_name.strip())
    room_text = f"ROOM No: {room_no.strip()}" if room_no.strip() else "ROOM No:"

    rows_html = [
        f"<tr><th colspan='5' class='title-row'>{html.escape(college_name.strip())}</th></tr>",
        f"<tr><th colspan='5' class='dept-row'>{html.escape(department_name.strip())}</th></tr>",
        (
            "<tr>"
            f"<th colspan='2' class='branch-cell'><div class='branch-flex'><span>BRANCH-</span><span>{safe_branch_val}</span></div></th>"
            "<th class='hdr-center'>ATTENDANCE SHEET</th>"
            f"<th colspan='2' class='hdr-left'>{html.escape(room_text)}</th>"
            "</tr>"
        ),
        (
            "<tr>"
            "<th rowspan='2' class='hdr-top-center' style='width:8%;'>Roll<br/>No.</th>"
            "<th rowspan='2' class='hdr-top-left' style='width:30%;'>Name of the Student</th>"
            "<th rowspan='2' class='hdr-top-center' style='width:22%;'>USN</th>"
            f"<th colspan='2' class='hdr-center' style='width:40%;'>{html.escape(test_header.strip())}</th>"
            "</tr>"
        ),
        (
            "<tr>"
            "<th class='hdr-center' style='width:22%;'>Answer Booklet No</th>"
            "<th class='hdr-center' style='width:18%;'>Signature</th>"
            "</tr>"
        ),
    ]

    for _, row in page_df.iterrows():
        roll_s = html.escape("" if pd.isna(row["Roll No."]) else str(row["Roll No."]))
        name_s = html.escape("" if pd.isna(row["Name of the Student"]) else str(row["Name of the Student"]))
        usn_s = html.escape("" if pd.isna(row["USN"]) else str(row["USN"]))
        rows_html.append(
            "<tr>"
            f"<td class='entry-center'>{roll_s}</td>"
            f"<td class='entry-left'>{name_s}</td>"
            f"<td class='entry-center'>{usn_s}</td>"
            "<td>&nbsp;</td>"
            "<td>&nbsp;</td>"
            "</tr>"
        )

    for _ in range(max(0, extra_blank_rows)):
        rows_html.append(
            "<tr><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>"
        )

    if include_footer:
        for label in ("No. of Students Present", "No. of Students Absent", "Total"):
            rows_html.append(
                f"<tr><th colspan='2' class='hdr-center'>{label}</th><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>"
            )

        rows_html.append(
            "<tr>"
            "<th colspan='2' class='hdr-center'>Name of the Invigilator</th>"
            "<th class='hdr-center'>Department</th>"
            "<th colspan='2' class='hdr-center'>Signature of the Invigilator</th>"
            "</tr>"
        )
        rows_html.append(
            "<tr class='sig-row'><td colspan='2'>&nbsp;</td><td>&nbsp;</td><td colspan='2'>&nbsp;</td></tr>"
        )

    return f"<table class='att-table'>{''.join(rows_html)}</table>"


def build_paginated_html(
    df: pd.DataFrame,
    college_name: str,
    department_name: str,
    branch_name: str,
    room_no: str,
    test_header: str,
    rows_per_page: int = 25,
    extra_blank_rows: int = 0,
    show_page_labels: bool = False,
) -> str:
    pages = split_into_pages(df, rows_per_page)
    total_pages = len(pages)
    blocks = []
    for idx, page_df in enumerate(pages):
        is_last_page = idx == total_pages - 1
        blanks = max(0, extra_blank_rows) if is_last_page else 0
        page_table = build_single_page_html(
            page_df,
            college_name,
            department_name,
            branch_name,
            room_no,
            test_header,
            blanks,
            include_footer=is_last_page,
        )
        label_html = (
            f"<div class='page-label'>Page {idx + 1} of {total_pages} ({len(page_df)} students)</div>"
            if show_page_labels and total_pages > 1
            else ""
        )
        blocks.append(f"<div class='sheet-page'>{label_html}{page_table}</div>")
    return "".join(blocks)


SHEET_CSS = """
.sheet-page {
    margin-bottom: 20px;
}
.sheet-page:last-child {
    margin-bottom: 0;
}
.page-label {
    font-family: Arial, sans-serif;
    font-size: 12px;
    font-weight: 600;
    color: #374151;
    margin-bottom: 6px;
}
table.att-table {
    width: 100%;
    border-collapse: collapse;
    font-family: 'Times New Roman', Times, serif;
    color: #000000;
    background-color: #ffffff;
}
table.att-table th,
table.att-table td {
    border: 1px solid #000000 !important;
    padding: 5px 7px !important;
    background-color: transparent !important;
    color: #000000 !important;
}
table.att-table th {
    font-weight: 700 !important;
}
table.att-table td {
    font-weight: 400 !important;
    font-size: 14px;
}
table.att-table th.title-row {
    text-align: center !important;
    font-size: 17px;
}
table.att-table th.dept-row {
    text-align: center !important;
    font-size: 16px;
}
table.att-table th.branch-cell {
    font-size: 14px;
}
.branch-flex {
    display: flex;
    justify-content: space-between;
    align-items: center;
    width: 100%;
}
table.att-table th.hdr-center {
    text-align: center !important;
    font-size: 14px;
}
table.att-table th.hdr-left {
    text-align: left !important;
    font-size: 14px;
}
table.att-table th.hdr-top-center {
    text-align: center !important;
    vertical-align: top !important;
    font-size: 14px;
}
table.att-table th.hdr-top-left {
    text-align: left !important;
    vertical-align: top !important;
    font-size: 14px;
}
table.att-table td.entry-center {
    text-align: center !important;
}
table.att-table td.entry-left {
    text-align: left !important;
}
table.att-table tr.sig-row td {
    height: 30px;
}
"""


def render_print_button(
    df: pd.DataFrame,
    college_name: str,
    department_name: str,
    branch_name: str,
    room_no: str,
    test_header: str,
    rows_per_page: int = 25,
    extra_blank_rows: int = 0,
) -> None:
    pages_html = build_paginated_html(
        df,
        college_name,
        department_name,
        branch_name,
        room_no,
        test_header,
        rows_per_page,
        extra_blank_rows,
        show_page_labels=False,
    )

    print_component = f"""
    <style>
        body {{ margin: 0; font-family: Arial, sans-serif; }}
        .print-btn {{
            background-color: #1F2937; color: white; border: none;
            padding: 9px 18px; border-radius: 6px; font-size: 14px;
            font-weight: 600; cursor: pointer; width: 100%;
        }}
        .print-btn:hover {{ background-color: #111827; }}
        .print-area {{ display: none; }}
        {SHEET_CSS}
        @page {{
            size: A4 portrait;
            margin: 8mm;
        }}
        @media print {{
            .no-print {{ display: none !important; }}
            .print-area {{ display: block !important; }}
            .sheet-page {{
                margin-bottom: 0 !important;
                page-break-after: always;
                break-after: page;
            }}
            .sheet-page:last-child {{
                page-break-after: auto;
                break-after: auto;
            }}
            table.att-table th, table.att-table td {{ padding: 3px 6px !important; }}
            table.att-table td {{ font-size: 11.5px; line-height: 1.25; }}
            table.att-table th.title-row {{ font-size: 14.5px; }}
            table.att-table th.dept-row {{ font-size: 13.5px; }}
            table.att-table th.branch-cell,
            table.att-table th.hdr-center,
            table.att-table th.hdr-left,
            table.att-table th.hdr-top-center,
            table.att-table th.hdr-top-left {{ font-size: 11.5px; }}
            table.att-table tr.sig-row td {{ height: 24px; }}
        }}
    </style>

    <div class="no-print">
        <button class="print-btn" onclick="window.print()">Print Table</button>
    </div>
    <div class="print-area">
        {pages_html}
    </div>
    """
    components.html(print_component, height=45)


def _push_history() -> None:
    history = st.session_state.basket_history
    history.append(list(st.session_state.basket_indices))
    if len(history) > 25:
        history.pop(0)


def basket_add(indices: list[int], label: str) -> None:
    _push_history()
    current = st.session_state.basket_indices
    current_set = set(current)
    new_items = [i for i in indices if i not in current_set]
    st.session_state.basket_indices = current + new_items
    st.toast(f"Added {len(new_items)} new row(s) via {label} (Basket: {len(st.session_state.basket_indices)}).")


def basket_replace(indices: list[int], label: str) -> None:
    _push_history()
    st.session_state.basket_indices = list(dict.fromkeys(indices))
    st.toast(f"Basket replaced with {len(st.session_state.basket_indices)} row(s) via {label}.")


def basket_remove(indices: list[int], label: str) -> None:
    _push_history()
    remove_set = set(indices)
    before = len(st.session_state.basket_indices)
    st.session_state.basket_indices = [
        i for i in st.session_state.basket_indices if i not in remove_set
    ]
    removed = before - len(st.session_state.basket_indices)
    st.toast(f"Removed {removed} row(s) via {label} (Basket: {len(st.session_state.basket_indices)}).")


def basket_select_all(total_rows: int) -> None:
    _push_history()
    st.session_state.basket_indices = list(range(total_rows))
    st.toast(f"Added all {total_rows} rows to the basket.")


def basket_invert(total_rows: int) -> None:
    _push_history()
    current_set = set(st.session_state.basket_indices)
    st.session_state.basket_indices = [i for i in range(total_rows) if i not in current_set]
    st.toast(f"Inverted selection (Basket: {len(st.session_state.basket_indices)} rows).")


def basket_clear() -> None:
    _push_history()
    st.session_state.basket_indices = []
    st.toast("Selection basket cleared.")


def basket_undo() -> None:
    if st.session_state.basket_history:
        st.session_state.basket_indices = st.session_state.basket_history.pop()
        st.toast(f"Undid last change (Basket: {len(st.session_state.basket_indices)} rows).")


def render_basket_action_bar(matched_indices: list[int], key_prefix: str, source_label: str) -> None:
    disabled = len(matched_indices) == 0
    b1, b2, b3 = st.columns(3)
    b1.button(
        f"+ Add {len(matched_indices)} to Basket",
        key=f"{key_prefix}_add",
        type="primary",
        use_container_width=True,
        disabled=disabled,
        on_click=basket_add,
        args=(matched_indices, source_label),
    )
    b2.button(
        "Replace Basket with Match",
        key=f"{key_prefix}_replace",
        use_container_width=True,
        disabled=disabled,
        on_click=basket_replace,
        args=(matched_indices, source_label),
    )
    b3.button(
        "- Remove Match from Basket",
        key=f"{key_prefix}_remove",
        use_container_width=True,
        disabled=disabled or len(st.session_state.basket_indices) == 0,
        on_click=basket_remove,
        args=(matched_indices, source_label),
    )


st.title("Spreadsheet")

with st.sidebar:
    st.header("1. Import File")
    uploaded_file = st.file_uploader(
        "Upload an Excel file",
        type=["xlsx", "xls", "csv"],
    )

if uploaded_file is None:
    st.info("Upload an Excel (`.xlsx` / `.xls`) file from the sidebar to get started.")
    st.stop()

try:
    if uploaded_file.name.lower().endswith(".csv"):
        selected_sheet = "csv"
        raw_df = pd.read_csv(uploaded_file)
    else:
        excel_file = pd.ExcelFile(uploaded_file)
        sheet_names = excel_file.sheet_names
        with st.sidebar:
            selected_sheet = (
                st.selectbox("Select Sheet", sheet_names)
                if len(sheet_names) > 1
                else sheet_names[0]
            )
        raw_df = excel_file.parse(selected_sheet)
except Exception as exc:
    st.error(f"Could not read the file: {exc}")
    st.stop()

if raw_df.empty:
    st.warning("The uploaded file contains no rows.")
    st.stop()

raw_df = raw_df.reset_index(drop=True)
all_columns = [str(c) for c in raw_df.columns]
raw_df.columns = all_columns

file_signature = f"{uploaded_file.name}:{uploaded_file.size}:{selected_sheet}"
if st.session_state.get("file_signature") != file_signature:
    st.session_state.file_signature = file_signature
    st.session_state.basket_indices = []
    st.session_state.basket_history = []
    st.session_state.range_start = ""
    st.session_state.range_stop = ""

with st.sidebar:
    st.header("2. Sheet Header Details")
    college_name = st.text_input("College Name", value="R.V. COLLEGE OF ENGINEERING")
    department_name = st.text_input("Department Name", value="DEPARTMENT OF CHEMISTRY")
    branch_name = st.text_input("Branch (Optional)", value="", placeholder="e.g., CSE")
    room_no = st.text_input("Room No (Optional)", value="", placeholder="e.g., 101")
    test_header = st.text_input("Test & Date Header", value="Test -I, Date:14.10.2026")
    rows_per_page = st.number_input("Student Rows on Last Page (with Footer)", min_value=5, max_value=45, value=25, step=1)
    extra_blank_rows = st.number_input("Extra Blank Rows (Last Page)", min_value=0, max_value=20, value=0, step=1)

    st.header("3. Column Mapping")
    roll_options = ["[Auto 1, 2, 3...]"] + all_columns
    default_roll_idx = 0
    for idx, col in enumerate(all_columns):
        if any(k in col.lower() for k in ("roll", "seat", "sl")):
            default_roll_idx = idx + 1
            break

    roll_col = st.selectbox("Roll No. Column", options=roll_options, index=default_roll_idx)

    name_options = ["[None]"] + all_columns
    default_name_idx = guess_column_index(all_columns, ["name", "student"], fallback=0) + 1
    name_col = st.selectbox("Name of the Student Column", options=name_options, index=default_name_idx)

    usn_options = ["[None]"] + all_columns
    default_usn_idx = guess_column_index(all_columns, ["usn", "reg", "id"], fallback=0) + 1
    usn_col = st.selectbox("USN Column", options=usn_options, index=default_usn_idx)

st.subheader("1. Select Records by Range")

q1, q2, q3 = st.columns([1.2, 1, 1])
with q1:
    range_field = st.selectbox(
        "Field Name",
        options=all_columns + ["[Row Number (1-based)]"],
        key="range_field",
    )
with q2:
    start_range = st.text_input(
        "Start Range",
        key="range_start",
        placeholder="e.g., 1, RVCE26BAI001, A",
    )
with q3:
    stop_range = st.text_input(
        "Stop Range",
        key="range_stop",
        placeholder="e.g., 25, RVCE26BAI050, M",
    )

range_matched: list[int] = []
if start_range.strip() or stop_range.strip():
    range_matched = match_range(raw_df, range_field, start_range, stop_range)
    st.success(f"Matched **{len(range_matched)}** record(s) in `{range_field}`.")
    if range_matched:
        with st.expander(f"Preview matched rows ({len(range_matched)})", expanded=False):
            st.dataframe(
                raw_df.iloc[range_matched],
                use_container_width=True,
                hide_index=True,
            )

render_basket_action_bar(range_matched, "range", f"{range_field} Range")

st.divider()
st.subheader("2. Selection Basket & Attendance Sheet Preview")

selected_count = len(st.session_state.basket_indices)
total_pages = count_pages(selected_count, int(rows_per_page))

m1, m2, m3 = st.columns(3)
m1.metric("Total Rows in File", len(raw_df))
m2.metric("Selected Students", selected_count)
m3.metric("Total Pages", total_pages)

ctrl1, ctrl2, ctrl3, ctrl4, ctrl5 = st.columns([1, 1, 1, 1, 1.5])
ctrl1.button(
    "Select All Rows",
    use_container_width=True,
    on_click=basket_select_all,
    args=(len(raw_df),),
)
ctrl2.button(
    "Invert Selection",
    use_container_width=True,
    on_click=basket_invert,
    args=(len(raw_df),),
)
ctrl3.button(
    "Undo",
    use_container_width=True,
    disabled=len(st.session_state.basket_history) == 0,
    on_click=basket_undo,
)
ctrl4.button(
    "Clear Basket",
    use_container_width=True,
    disabled=len(st.session_state.basket_indices) == 0,
    on_click=basket_clear,
)
keep_sheet_order = ctrl5.checkbox("Keep original Excel row order", value=True)

if not st.session_state.basket_indices:
    st.info(
        "Your Selection Basket is empty. Choose a **Field Name**, enter a **Start Range** / **Stop Range**, or click **Select All Rows** above."
    )
    st.stop()

ordered_indices = (
    sorted(st.session_state.basket_indices)
    if keep_sheet_order
    else list(st.session_state.basket_indices)
)
selected_source_df = raw_df.iloc[ordered_indices].copy()
attendance_df = build_attendance_df(selected_source_df, roll_col, name_col, usn_col)

edit_basket = st.checkbox("Remove individual rows from basket")
if edit_basket:
    drop_df = attendance_df[["Roll No.", "Name of the Student", "USN"]].copy()
    drop_df.insert(0, "Remove", False)
    edited_basket = st.data_editor(
        drop_df,
        use_container_width=True,
        hide_index=True,
        column_config={"Remove": st.column_config.CheckboxColumn("Remove", default=False)},
        disabled=["Roll No.", "Name of the Student", "USN"],
        key="basket_drop_editor",
    )
    rows_to_drop = [
        ordered_indices[pos]
        for pos, flagged in enumerate(edited_basket["Remove"].tolist())
        if flagged
    ]
    st.button(
        f"Drop {len(rows_to_drop)} Ticked Row(s)",
        disabled=len(rows_to_drop) == 0,
        on_click=basket_remove,
        args=(rows_to_drop, "Basket Editor"),
    )
else:
    preview_html = build_paginated_html(
        attendance_df,
        college_name,
        department_name,
        branch_name,
        room_no,
        test_header,
        int(rows_per_page),
        int(extra_blank_rows),
        show_page_labels=True,
    )
    st.markdown(
        f"<style>{SHEET_CSS}</style><div style='background:#ffffff; padding:14px; border-radius:6px; overflow-x:auto;'>{preview_html}</div>",
        unsafe_allow_html=True,
    )

st.divider()
st.subheader("3. Export & Print")

base_filename = (
    "".join(c if c.isalnum() or c in (" ", "_", "-") else "_" for c in department_name).strip()
    or "Attendance_Sheet"
).replace(" ", "_")

c1, c2, c3 = st.columns(3)

with c1:
    st.download_button(
        label="Download Excel (.xlsx)",
        data=to_excel_bytes(
            attendance_df,
            college_name,
            department_name,
            branch_name,
            room_no,
            test_header,
            int(rows_per_page),
            int(extra_blank_rows),
        ),
        file_name=f"{base_filename}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

with c2:
    st.download_button(
        label="Download PDF (.pdf)",
        data=to_pdf_bytes(
            attendance_df,
            college_name,
            department_name,
            branch_name,
            room_no,
            test_header,
            int(rows_per_page),
            int(extra_blank_rows),
        ),
        file_name=f"{base_filename}.pdf",
        mime="application/pdf",
        use_container_width=True,
    )

with c3:
    render_print_button(
        attendance_df,
        college_name,
        department_name,
        branch_name,
        room_no,
        test_header,
        int(rows_per_page),
        int(extra_blank_rows),
    )