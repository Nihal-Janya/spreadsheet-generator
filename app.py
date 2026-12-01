import difflib
import html
import io
import re
from xml.sax.saxutils import escape as xml_escape

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from openpyxl.worksheet.dimensions import ColumnDimension

st.set_page_config(page_title="Spreadsheet", layout="wide")

HEADER_ROW_1 = "DEPARTMENT OF CHEMISTRY"
HEADER_ROW_2 = "IMPROVEMENT CIE"


def clean_cell_str(value) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


class QuerySyntaxError(Exception):
    pass


class TypedQueryParser:
    OPERATORS = [
        "is not empty",
        "is not blank",
        "is not null",
        "is empty",
        "is blank",
        "is null",
        "does not contain",
        "not contains",
        "not between",
        "not starts with",
        "not startswith",
        "not ends with",
        "not endswith",
        "not in",
        "starts with",
        "startswith",
        "ends with",
        "endswith",
        "contains",
        "between",
        "in",
        "<=",
        ">=",
        "!=",
        "<>",
        "==",
        "=",
        "<",
        ">",
    ]

    def __init__(self, df: pd.DataFrame, text: str):
        self.df = df
        self.text = text
        self.n = len(text)
        self.pos = 0
        self.columns_sorted = sorted(
            [str(c) for c in df.columns], key=len, reverse=True
        )
        self.col_lookup = {str(c).lower(): c for c in df.columns}

    def skip_ws(self) -> None:
        while self.pos < self.n and self.text[self.pos].isspace():
            self.pos += 1

    def peek_keyword(self, kw: str) -> bool:
        self.skip_ws()
        end = self.pos + len(kw)
        if self.text[self.pos : end].lower() != kw:
            return False
        if end < self.n and (self.text[end].isalnum() or self.text[end] == "_"):
            return False
        return True

    def consume_keyword(self, kw: str) -> bool:
        if self.peek_keyword(kw):
            self.pos += len(kw)
            return True
        return False

    def parse(self) -> pd.Series:
        self.skip_ws()
        if self.pos >= self.n:
            return pd.Series([True] * len(self.df), index=self.df.index)
        result = self.parse_or()
        self.skip_ws()
        if self.pos < self.n:
            raise QuerySyntaxError(
                f"Unexpected text near '{self.text[self.pos:]}'. "
                "Did you forget 'and' / 'or' between conditions?"
            )
        return result.fillna(False)

    def parse_or(self) -> pd.Series:
        left = self.parse_and()
        while self.consume_keyword("or"):
            right = self.parse_and()
            left = left | right
        return left

    def parse_and(self) -> pd.Series:
        left = self.parse_not()
        while self.consume_keyword("and"):
            right = self.parse_not()
            left = left & right
        return left

    def parse_not(self) -> pd.Series:
        if self.consume_keyword("not"):
            return ~self.parse_not()
        return self.parse_primary()

    def parse_primary(self) -> pd.Series:
        self.skip_ws()
        if self.pos < self.n and self.text[self.pos] == "(":
            self.pos += 1
            res = self.parse_or()
            self.skip_ws()
            if self.pos >= self.n or self.text[self.pos] != ")":
                raise QuerySyntaxError("Missing closing parenthesis ')'.")
            self.pos += 1
            return res
        return self.parse_comparison()

    def read_column(self) -> str:
        self.skip_ws()
        if self.pos >= self.n:
            raise QuerySyntaxError("Expected a column name.")

        ch = self.text[self.pos]
        if ch in ("`", "[", '"', "'"):
            close_ch = "]" if ch == "[" else ch
            self.pos += 1
            start = self.pos
            while self.pos < self.n and self.text[self.pos] != close_ch:
                self.pos += 1
            if self.pos >= self.n:
                raise QuerySyntaxError(f"Unclosed column delimiter {ch}.")
            raw_col = self.text[start : self.pos].strip()
            self.pos += 1
            if raw_col.lower() in self.col_lookup:
                return self.col_lookup[raw_col.lower()]
            return self._raise_unknown_column(raw_col)

        remaining_lower = self.text[self.pos :].lower()
        for col_name in self.columns_sorted:
            c_low = col_name.lower()
            if remaining_lower.startswith(c_low):
                end_pos = self.pos + len(col_name)
                if end_pos == self.n or self.text[end_pos] in " \t\n<>=!()":
                    self.pos = end_pos
                    return self.col_lookup[c_low]

        m = re.match(r"[^\s<>=!()]+", self.text[self.pos :])
        bad_token = m.group(0) if m else self.text[self.pos : self.pos + 15]
        return self._raise_unknown_column(bad_token)

    def _raise_unknown_column(self, name: str):
        suggestions = difflib.get_close_matches(
            name.lower(), list(self.col_lookup.keys()), n=2, cutoff=0.5
        )
        hint = ""
        if suggestions:
            real_names = [self.col_lookup[s] for s in suggestions]
            hint = f" Did you mean: {', '.join(real_names)}?"
        raise QuerySyntaxError(f"Unknown column '{name}'.{hint}")

    def read_operator(self) -> str:
        self.skip_ws()
        remaining_lower = self.text[self.pos :].lower()
        for op in self.OPERATORS:
            if remaining_lower.startswith(op):
                end_pos = self.pos + len(op)
                if op[0].isalpha():
                    if end_pos < self.n and (
                        self.text[end_pos].isalnum() or self.text[end_pos] == "_"
                    ):
                        continue
                self.pos = end_pos
                return op
        snippet = self.text[self.pos : self.pos + 20].strip()
        raise QuerySyntaxError(
            f"Expected an operator (like <, >, =, between, contains, in) near '{snippet}'."
        )

    def read_value(self, stop_on_comma: bool = False, stop_on_to: bool = False) -> str:
        self.skip_ws()
        if self.pos >= self.n:
            raise QuerySyntaxError("Expected a value at the end of the query.")

        ch = self.text[self.pos]
        if ch in ('"', "'"):
            quote = ch
            self.pos += 1
            chars: list[str] = []
            while self.pos < self.n:
                c = self.text[self.pos]
                if c == "\\" and self.pos + 1 < self.n:
                    chars.append(self.text[self.pos + 1])
                    self.pos += 2
                elif c == quote:
                    self.pos += 1
                    return "".join(chars)
                else:
                    chars.append(c)
                    self.pos += 1
            raise QuerySyntaxError(f"Unclosed quote {quote} in value.")

        start = self.pos
        while self.pos < self.n:
            c = self.text[self.pos]
            if c == ")":
                break
            if stop_on_comma and c == ",":
                break
            if c.isspace():
                saved = self.pos
                self.skip_ws()
                is_kw = self.peek_keyword("and") or self.peek_keyword("or")
                if stop_on_to and self.peek_keyword("to"):
                    is_kw = True
                self.pos = saved
                if is_kw:
                    break
            self.pos += 1

        val = self.text[start : self.pos].strip()
        if not val:
            raise QuerySyntaxError("Missing value in condition.")
        return val

    def parse_comparison(self) -> pd.Series:
        col = self.read_column()
        op = self.read_operator()
        series = self.df[col]

        if op in ("is empty", "is blank", "is null"):
            return series.isna() | (series.astype(str).str.strip() == "")
        if op in ("is not empty", "is not blank", "is not null"):
            return ~(series.isna() | (series.astype(str).str.strip() == ""))

        if op in ("between", "not between"):
            v1 = self.read_value(stop_on_to=True)
            if not (self.consume_keyword("and") or self.consume_keyword("to")):
                raise QuerySyntaxError(
                    f"Expected 'and' after '{v1}' in '{col} {op} ...' (e.g. marks between 40 and 60)."
                )
            v2 = self.read_value()
            mask = self._compare_between(series, v1, v2)
            return ~mask if op == "not between" else mask

        if op in ("in", "not in"):
            self.skip_ws()
            if self.pos >= self.n or self.text[self.pos] != "(":
                raise QuerySyntaxError(
                    f"Expected '(' after '{op}' (e.g. dept in (CSE, ECE))."
                )
            self.pos += 1
            items: list[str] = []
            while True:
                self.skip_ws()
                if self.pos < self.n and self.text[self.pos] == ")":
                    self.pos += 1
                    break
                items.append(self.read_value(stop_on_comma=True))
                self.skip_ws()
                if self.pos < self.n and self.text[self.pos] == ",":
                    self.pos += 1
                elif self.pos < self.n and self.text[self.pos] == ")":
                    self.pos += 1
                    break
                else:
                    raise QuerySyntaxError("Expected ',' or ')' inside 'in (...)' list.")
            mask = self._compare_in(series, items)
            return ~mask if op == "not in" else mask

        val = self.read_value()
        return self._compare_single(series, op, val)

    @staticmethod
    def _try_float(val: str) -> float | None:
        try:
            return float(val.replace(",", ""))
        except ValueError:
            return None

    def _compare_between(self, series: pd.Series, v1: str, v2: str) -> pd.Series:
        f1, f2 = self._try_float(v1), self._try_float(v2)
        if f1 is not None and f2 is not None:
            lo, hi = min(f1, f2), max(f1, f2)
            num_s = pd.to_numeric(series, errors="coerce")
            return num_s.between(lo, hi, inclusive="both").fillna(False)

        if pd.api.types.is_datetime64_any_dtype(series):
            d1, d2 = pd.to_datetime(v1, errors="coerce"), pd.to_datetime(v2, errors="coerce")
            if pd.notna(d1) and pd.notna(d2):
                lo, hi = min(d1, d2), max(d1, d2)
                return series.between(lo, hi, inclusive="both").fillna(False)

        s_low = series.fillna("").astype(str).str.strip().str.lower()
        lo_s, hi_s = sorted([v1.lower(), v2.lower()])
        return s_low.between(lo_s, hi_s, inclusive="both")

    def _compare_in(self, series: pd.Series, items: list[str]) -> pd.Series:
        floats = [self._try_float(x) for x in items]
        if pd.api.types.is_numeric_dtype(series) and all(f is not None for f in floats):
            return pd.to_numeric(series, errors="coerce").isin(floats).fillna(False)
        lower_items = {x.strip().lower() for x in items}
        return series.map(clean_cell_str).str.lower().isin(lower_items)

    def _compare_single(self, series: pd.Series, op: str, val: str) -> pd.Series:
        if op in (
            "contains",
            "not contains",
            "does not contain",
            "startswith",
            "starts with",
            "not startswith",
            "not starts with",
            "endswith",
            "ends with",
            "not endswith",
            "not ends with",
        ):
            s_low = series.map(clean_cell_str).str.lower()
            v_low = val.lower()
            if "contain" in op:
                mask = s_low.str.contains(v_low, regex=False, na=False)
            elif "start" in op:
                mask = s_low.str.startswith(v_low, na=False)
            else:
                mask = s_low.str.endswith(v_low, na=False)
            return ~mask if op.startswith(("not", "does not")) else mask

        num_val = self._try_float(val)
        if num_val is not None and (
            pd.api.types.is_numeric_dtype(series) or op in ("<", "<=", ">", ">=")
        ):
            num_s = pd.to_numeric(series, errors="coerce")
            if op in ("=", "=="):
                return (num_s == num_val).fillna(False)
            if op in ("!=", "<>"):
                return (num_s != num_val).fillna(False)
            if op == "<":
                return (num_s < num_val).fillna(False)
            if op == "<=":
                return (num_s <= num_val).fillna(False)
            if op == ">":
                return (num_s > num_val).fillna(False)
            if op == ">=":
                return (num_s >= num_val).fillna(False)

        if pd.api.types.is_datetime64_any_dtype(series):
            dt_val = pd.to_datetime(val, errors="coerce")
            if pd.notna(dt_val):
                if op in ("=", "=="):
                    return (series == dt_val).fillna(False)
                if op in ("!=", "<>"):
                    return (series != dt_val).fillna(False)
                if op == "<":
                    return (series < dt_val).fillna(False)
                if op == "<=":
                    return (series <= dt_val).fillna(False)
                if op == ">":
                    return (series > dt_val).fillna(False)
                if op == ">=":
                    return (series >= dt_val).fillna(False)

        s_low = series.map(clean_cell_str).str.lower()
        v_low = val.strip().lower()
        if op in ("=", "=="):
            return s_low == v_low
        if op in ("!=", "<>"):
            return s_low != v_low
        if op == "<":
            return s_low < v_low
        if op == "<=":
            return s_low <= v_low
        if op == ">":
            return s_low > v_low
        if op == ">=":
            return s_low >= v_low
        raise QuerySyntaxError(f"Unsupported operator '{op}'.")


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

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    start_row = 3
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=str(col_name))
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")

    thin_side = Side(style="thin", color="000000")
    data_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    data_font = Font(name="Calibri", size=11, bold=False, color="000000")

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
        min_width = 14 if str(col_name).strip().upper() == "SIGN" else 11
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
        fontSize=font_size,
        textColor=colors.white,
        leading=font_size + 2,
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
        if col_str == "SIGN":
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
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A8A")),
                ("GRID", (0, 1), (-1, -1), 0.5, colors.black),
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
            background-color: #1E3A8A; color: white; border: none;
            padding: 9px 18px; border-radius: 6px; font-size: 14px;
            font-weight: 600; cursor: pointer; width: 100%;
        }}
        .print-btn:hover {{ background-color: #1D4ED8; }}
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
                background-color: #1E3A8A !important; color: white !important;
                -webkit-print-color-adjust: exact; print-color-adjust: exact;
                text-align: left; padding: 6px; border: none;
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


def append_to_query(col_name: str) -> None:
    current = st.session_state.get("typed_query_input", "")
    sep = " " if current and not current.endswith((" ", "(")) else ""
    st.session_state.typed_query_input = f"{current}{sep}{col_name} "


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
    st.session_state.typed_query_input = ""

with st.sidebar:
    st.header("2. Table Settings")
    selected_columns = st.multiselect(
        "Select Columns (in desired order)",
        options=all_columns,
        default=all_columns,
    )
    add_sign_col = st.checkbox("Append SIGN column", value=True)

if not selected_columns:
    st.warning("Select at least one column from the sidebar to continue.")
    st.stop()

st.subheader("1. Find & Select Records (Typed Query)")
st.caption("Click a column to insert it into your query:")

pill_cols = st.columns(min(len(all_columns), 6))
for idx, col_name in enumerate(all_columns[:12]):
    pill_cols[idx % len(pill_cols)].button(
        col_name,
        key=f"col_pill_{idx}",
        use_container_width=True,
        on_click=append_to_query,
        args=(col_name,),
    )
if len(all_columns) > 12:
    with st.expander(f"Show remaining {len(all_columns) - 12} columns"):
        extra_cols = st.columns(6)
        for idx, col_name in enumerate(all_columns[12:]):
            extra_cols[idx % 6].button(
                col_name,
                key=f"col_pill_extra_{idx}",
                use_container_width=True,
                on_click=append_to_query,
                args=(col_name,),
            )

query_expr = st.text_input(
    "Type a condition",
    key="typed_query_input",
    placeholder='e.g., marks < 20 or (marks > 40 and dept = CSE)',
)

with st.expander("Query syntax examples", expanded=False):
    st.markdown(
        """
        * **Numbers:** `marks < 20`, `marks >= 40 and attendance > 75`, `marks between 40 and 60`
        * **Text:** `dept = CSE`, `name contains "raj"`, `usn startswith rvce26bai`, `dept in (CSE, ECE)`
        * **Combine logic:** `(marks < 20 or marks > 90) and not dept = ME`
        * **Blanks:** `phone is empty`, `email is not empty`
        * Column names are case-insensitive and spaces work directly (e.g., `SEAT NO <= 40`).
        """
    )

query_matched: list[int] = []
if query_expr.strip():
    try:
        mask = TypedQueryParser(raw_df, query_expr).parse()
        query_matched = raw_df.index[mask].tolist()
        st.success(f"Matched **{len(query_matched)}** record(s).")
        if query_matched:
            with st.expander(f"Preview matched rows ({len(query_matched)})", expanded=False):
                st.dataframe(
                    raw_df.iloc[query_matched][selected_columns],
                    use_container_width=True,
                    hide_index=True,
                )
    except QuerySyntaxError as err:
        st.error(f"Query issue: {err}")

render_basket_action_bar(query_matched, "query", "Typed Query")

st.divider()
st.subheader("2. Selection Basket & Table Preview")

output_col_count = len(selected_columns) + (
    1 if add_sign_col and not any(c.strip().upper() == "SIGN" for c in selected_columns) else 0
)

m1, m2, m3 = st.columns(3)
m1.metric("Total Rows in File", len(raw_df))
m2.metric("Rows in Selection Basket", len(st.session_state.basket_indices))
m3.metric("Output Columns", output_col_count)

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
        "Your Selection Basket is empty. Use **Typed Query** or click **Select All Rows** above to add entries to your table."
    )
    st.stop()

ordered_indices = (
    sorted(st.session_state.basket_indices)
    if keep_sheet_order
    else list(st.session_state.basket_indices)
)
final_df = raw_df.iloc[ordered_indices][selected_columns].copy()

if add_sign_col and not any(c.strip().upper() == "SIGN" for c in final_df.columns):
    final_df["SIGN"] = ""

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