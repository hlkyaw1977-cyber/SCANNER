"""
PDF -> Excel converter: Streamlit app.
Myanmar / English UI.
"""

from __future__ import annotations

import io
from datetime import datetime
from pathlib import Path

import streamlit as st
from openpyxl import Workbook, load_workbook


def pad_rows(rows: list[list]) -> list[list]:
    if not rows:
        return []
    n = max(len(r) for r in rows)
    return [list(r) + [""] * (n - len(r)) for r in rows]


def build_excel_bytes(rows: list[list]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "PDF_Data"
    for row in rows:
        ws.append(row)

    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)
    return stream.getvalue()


def make_output_name(pdf_name: str) -> str:
    stem = Path(pdf_name).stem or "converted"
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"{stem}_{ts}.xlsx"


def read_excel_table(excel_bytes: bytes) -> tuple[list[str], list[dict[str, str]]]:
    wb = load_workbook(io.BytesIO(excel_bytes), data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []

    headers = [
        str(h).strip() if h is not None and str(h).strip() else f"Column {idx + 1}"
        for idx, h in enumerate(rows[0])
    ]
    data: list[dict[str, str]] = []
    for row in rows[1:]:
        row_dict: dict[str, str] = {}
        for i, header in enumerate(headers):
            value = row[i] if i < len(row) else None
            row_dict[header] = "" if value is None else str(value).strip()
        data.append(row_dict)
    return headers, data


def find_rows_by_code(rows: list[dict[str, str]], column: str, code: str) -> list[dict[str, str]]:
    lookup = code.strip().lower()
    if not lookup:
        return []
    return [r for r in rows if r.get(column, "").strip().lower() == lookup]


def main() -> None:
    st.set_page_config(page_title="PDF -> Excel", page_icon="📄", layout="centered")
    st.title("📄 PDF -> Excel Converter")
    st.caption("PDF ထဲက table/text ကို Excel (.xlsx) ဖိုင်အဖြစ် ပြောင်းပေးပါသည်။")

    uploaded = st.file_uploader("PDF ဖိုင် ရွေးပါ", type=["pdf"])

    if st.button("Excel ပြောင်းမည်", type="primary"):
        if not uploaded:
            st.warning("PDF ဖိုင်ကို အရင်တင်ပါ။")
            return

        try:
            from pdf_extractor import extract_rows_from_pdf
        except ModuleNotFoundError as e:
            st.error(f"လိုအပ်သော package မရှိပါ: {e.name}. `py -m pip install pdfplumber` ကို run လုပ်ပါ။")
            return

        with st.spinner("PDF ဖတ်နေသည်..."):
            rows = extract_rows_from_pdf(uploaded.getvalue())

        if not rows:
            st.warning("PDF ထဲမှ ဒေတာ မတွေ့ပါ။")
            return

        values = pad_rows(rows)
        xlsx_data = build_excel_bytes(values)
        filename = make_output_name(uploaded.name)

        st.success(f"ပြောင်းပြီးပါပြီ။ Rows: {len(values)}")
        st.dataframe(values[:50], use_container_width=True)
        if len(values) > 50:
            st.caption(f"Preview: first 50 rows only (total {len(values)})")

        st.download_button(
            label="📥 Excel Download",
            data=xlsx_data,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    st.divider()
    st.subheader("📱 Excel Code Lookup (Scanner / Manual)")
    st.caption("ဖုန်းထဲက Excel ကိုတင်ပြီး barcode scanner နဲ့ scan လုပ်ပါ (သို့) code ကိုရိုက်ထည့်ပါ။")

    excel_file = st.file_uploader(
        "Excel ဖိုင် ရွေးပါ",
        type=["xlsx"],
        key="lookup_excel_uploader",
    )

    if excel_file:
        headers, table_rows = read_excel_table(excel_file.getvalue())
        if not headers:
            st.warning("Excel ဖိုင်ထဲမှာ data မတွေ့ပါ။")
            return

        code_column = st.selectbox("Code column ရွေးပါ", headers, index=0)
        code_input = st.text_input(
            "Barcode / Code",
            placeholder="scanner နဲ့ scan လုပ်ပါ၊ သို့ code ရိုက်ထည့်ပါ",
            key="barcode_code_input",
        )

        if code_input:
            matches = find_rows_by_code(table_rows, code_column, code_input)
            if matches:
                st.success(f"တွေ့ရှိပါသည်: {len(matches)} row(s)")
                st.dataframe(matches, use_container_width=True)
            else:
                st.error("ဒီ code အတွက် row မတွေ့ပါ။")


if __name__ == "__main__":
    main()
