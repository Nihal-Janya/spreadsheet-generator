import html
import io
import re
from xml.sax.saxutils import escape as xml_escape

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

st.set_page_config(page_title="Spreadsheet", layout="wide")

HEADER_ROW_1 = "DEPARTMENT OF CHEMISTRY"
HEADER_ROW_2 = "IMPROVEMENT CIE"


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


def apply_extra_columns(
    df: pd.DataFrame, add_booklet: bool, add_signature: bool
) -> pd.DataFrame:
    out_df = df.copy()
    existing_upper = {c.strip().upper() for c in out_df.columns}

    if add_booklet and "BOOKLET NO." not in existing_upper and "BOOKLET NO" not in existing_upper:
        name_idx = None
        for idx, col_name in enumerate(out_df.columns):
            if col_name.strip().upper() == "NAME":
                name_idx = idx
                break
        if name_idx is not None:
            out_df.insert(name_idx + 1, "Booklet No.", "")
        else:
            out_df["Booklet No."] = ""

    if add_signature:
        rename_map = {
            c: "Signature" for c in out_df.columns if c.strip().upper() == "SIGN"
        }
        if rename_map:
            out_df = out_df.rename(columns=rename_map)
        elif "SIGNATURE" not in {c.strip().upper() for c in out_df.columns}:
            out_df["Signature"] = ""

    return out_df


def to_excel_bytes(df: pd.DataFrame, row1_text: str, row2_text: str) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Selected Data"

    num_cols = max(1, len(df.columns))

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    title_cell = ws.cell(row=1, column=1, value=row1_text.strip())
    title_cell.font = Font(name="Calibri", size=16, bold=True, color="1F2937")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
    subtitle_cell = ws.cell(row=2, column=1, value=row2_text.strip())
    subtitle_cell.font = Font(name="Calibri", size=14, bold=False, color="000000")
    subtitle_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18

    thin_side = Side(style="thin", color="000000")
    medium_side = Side(style="medium", color="000000")
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=medium_side)
    header_font = Font(name="Calibri", size=12, bold=True, color="000000")
    data_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    data_font = Font(name="Calibri", size=11, bold=False, color="000000")

    start_row = 3
    ws.row_dimensions[start_row].height = 22
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=str(col_name))
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = header_border

    for row_idx, row in enumerate(df.itertuples(index=False), start=start_row + 1):
        for col_idx, value in enumerate(row, start=1):
            if pd.isna(value) or value == "":
                clean_val = None
            elif hasattr(value, "tzinfo") and value.tzinfo is not None:
                clean_val = value.tz_localize(None)
            else:
                clean_val = value
            cell = ws.cell(row=row_idx, column=col_idx, value=clean_val)
            cell.font = data_font
            cell.border = data_border

    for col_idx, col_name in enumerate(df.columns, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            [len(str(col_name))] + [len(str(v)) for v in df[col_name].fillna("").tolist()]
        )
        col_upper = str(col_name).strip().upper()
        if col_upper == "SIGNATURE":
            min_width = 18
        elif col_upper in ("BOOKLET NO.", "BOOKLET NO"):
            min_width = 16
        else:
            min_width = 11
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, min_width), 45)

    ws.sheet_format.baseColWidth = None
    ws.sheet_format.defaultColWidth = 0
    ws.sheet_format.defaultRowHeight = 14.4
    ws.sheet_format.zeroHeight = True

    if num_cols < 16384:
        next_col_letter = get_column_letter(num_cols + 1)
        ws.column_dimensions[next_col_letter] = ColumnDimension(
            ws,
            min=num_cols + 1,
            max=16384,
            width=8.88671875,
            hidden=True,
        )

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def to_pdf_bytes(df: pd.DataFrame, row1_text: str, row2_text: str) -> bytes:
    buffer = io.BytesIO()
    use_landscape = len(df.columns) > 5
    page_size = landscape(A4) if use_landscape else A4

    doc = SimpleDocTemplate(
        buffer,
        pagesize=page_size,
        leftMargin=28,
        rightMargin=28,
        topMargin=28,
        bottomMargin=28,
    )

    styles = getSampleStyleSheet()
    font_size = 7.5 if len(df.columns) > 8 else 9.5

    title_style = ParagraphStyle(
        "HeaderRow1",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=15,
        textColor=colors.HexColor("#1F2937"),
        alignment=1,
        spaceAfter=4,
    )
    subtitle_style = ParagraphStyle(
        "HeaderRow2",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=12.5,
        textColor=colors.black,
        alignment=1,
        spaceAfter=10,
    )
    header_style = ParagraphStyle(
        "TableHeader",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=font_size + 0.5,
        textColor=colors.black,
        leading=font_size + 3,
    )
    cell_style = ParagraphStyle(
        "TableCell",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=font_size,
        textColor=colors.black,
        leading=font_size + 2,
    )

    elements = []
    if row1_text.strip():
        elements.append(Paragraph(xml_escape(row1_text.strip()), title_style))
    if row2_text.strip():
        elements.append(Paragraph(xml_escape(row2_text.strip()), subtitle_style))
    elements.append(Spacer(1, 4))

    table_data = [[Paragraph(xml_escape(str(col)), header_style) for col in df.columns]]
    for _, row in df.iterrows():
        table_data.append(
            [
                Paragraph(xml_escape("" if pd.isna(v) else str(v)), cell_style)
                for v in row
            ]
        )

    usable_width = page_size[0] - doc.leftMargin - doc.rightMargin
    raw_weights = []
    for col in df.columns:
        col_str = str(col).strip().upper()
        if col_str == "SIGNATURE":
            raw_weights.append(18)
        elif col_str in ("BOOKLET NO.", "BOOKLET NO"):
            raw_weights.append(16)
        else:
            max_len = max(
                [len(str(col))] + [len(str(v)) for v in df[col].fillna("").tolist()]
            )
            raw_weights.append(max(min(max_len + 3, 36), 8))
    total_weight = sum(raw_weights) or 1
    col_widths = [usable_width * (w / total_weight) for w in raw_weights]

    table = Table(table_data, colWidths=col_widths, repeatRows=1)
    table.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
                ("LINEBELOW", (0, 0), (-1, 0), 1.2, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )

    elements.append(table)
    doc.build(elements)
    return buffer.getvalue()


def render_print_button(df: pd.DataFrame, row1_text: str, row2_text: str) -> None:
    safe_row1 = f"<div class='row1'>{html.escape(row1_text.strip())}</div>" if row1_text.strip() else ""
    safe_row2 = f"<div class='row2'>{html.escape(row2_text.strip())}</div>" if row2_text.strip() else ""
    table_html = df.fillna("").to_html(index=False, escape=True, classes="styled-table")

    print_component = f"""
    <style>
        body {{ margin: 0; font-family: Calibri, Arial, sans-serif; }}
        .print-btn {{
            background-color: #1F2937; color: white; border: none;
            padding: 9px 18px; border-radius: 6px; font-size: 14px;
            font-weight: 600; cursor: pointer; width: 100%;
        }}
        .print-btn:hover {{ background-color: #111827; }}
        .print-area {{ display: none; }}

        @media print {{
            .no-print {{ display: none !important; }}
            .print-area {{ display: block !important; }}
            .row1 {{
                text-align: center; font-size: 20px; font-weight: 700;
                color: #1F2937; margin-bottom: 4px;
            }}
            .row2 {{
                text-align: center; font-size: 16px; font-weight: 400;
                color: #000000; margin-bottom: 12px;
            }}
            .styled-table {{ width: 100%; border-collapse: collapse; font-size: 12px; }}
            .styled-table th {{
                background-color: transparent !important; color: #000000 !important;
                font-weight: 800; font-size: 13px;
                text-align: left; padding: 6px;
                border: 1px solid #000000; border-bottom: 2px solid #000000;
            }}
            .styled-table td {{ padding: 6px; border: 1px solid #000000; }}
        }}
    </style>

    <div class="no-print">
        <button class="print-btn" onclick="window.print()">Print Table</button>
    </div>
    <div class="print-area">
        {safe_row1}
        {safe_row2}
        {table_html}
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
    st.header("2. Table Settings")
    selected_columns = st.multiselect(
        "Select Columns (in desired order)",
        options=all_columns,
        default=all_columns,
    )
    add_booklet_col = st.checkbox('Add "Booklet No." column after NAME', value=True)
    add_signature_col = st.checkbox('Add "Signature" column', value=True)

if not selected_columns:
    st.warning("Select at least one column from the sidebar to continue.")
    st.stop()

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
        placeholder="e.g., 40, RVCE26BAI050, M",
    )

range_matched: list[int] = []
if start_range.strip() or stop_range.strip():
    range_matched = match_range(raw_df, range_field, start_range, stop_range)
    st.success(f"Matched **{len(range_matched)}** record(s) in `{range_field}`.")
    if range_matched:
        with st.expander(f"Preview matched rows ({len(range_matched)})", expanded=False):
            st.dataframe(
                raw_df.iloc[range_matched][selected_columns],
                use_container_width=True,
                hide_index=True,
            )

render_basket_action_bar(range_matched, "range", f"{range_field} Range")

st.divider()
st.subheader("2. Selection Basket & Table Preview")

preview_col_df = apply_extra_columns(
    raw_df.iloc[:0][selected_columns], add_booklet_col, add_signature_col
)

m1, m2, m3 = st.columns(3)
m1.metric("Total Rows in File", len(raw_df))
m2.metric("Rows in Selection Basket", len(st.session_state.basket_indices))
m3.metric("Output Columns", len(preview_col_df.columns))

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
final_df = apply_extra_columns(
    raw_df.iloc[ordered_indices][selected_columns],
    add_booklet_col,
    add_signature_col,
)

st.markdown(
    f"<div style='text-align:center; font-size:22px; font-weight:700; color:#1F2937;'>{html.escape(HEADER_ROW_1)}</div>"
    f"<div style='text-align:center; font-size:17px; margin-bottom:12px;'>{html.escape(HEADER_ROW_2)}</div>",
    unsafe_allow_html=True,
)

edit_basket = st.checkbox("Remove individual rows from basket")
if edit_basket:
    drop_df = final_df.copy()
    drop_df.insert(0, "Remove", False)
    edited_basket = st.data_editor(
        drop_df,
        use_container_width=True,
        hide_index=True,
        column_config={"Remove": st.column_config.CheckboxColumn("Remove", default=False)},
        disabled=list(final_df.columns),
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
    st.dataframe(final_df, use_container_width=True, hide_index=True)

st.divider()
st.subheader("3. Export & Print")

base_filename = HEADER_ROW_1.replace(" ", "_")

c1, c2, c3 = st.columns(3)

with c1:
    st.download_button(
        label="Download Excel (.xlsx)",
        data=to_excel_bytes(final_df, HEADER_ROW_1, HEADER_ROW_2),
        file_name=f"{base_filename}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

with c2:
    st.download_button(
        label="Download PDF (.pdf)",
        data=to_pdf_bytes(final_df, HEADER_ROW_1, HEADER_ROW_2),
        file_name=f"{base_filename}.pdf",
        mime="application/pdf",
        use_container_width=True,
    )

with c3:
    render_print_button(final_df, HEADER_ROW_1, HEADER_ROW_2)