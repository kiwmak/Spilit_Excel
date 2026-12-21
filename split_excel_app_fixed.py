#!/usr/bin/env python3
"""
App tách sheet Excel - Giao diện web với Streamlit
Chạy: streamlit run split_excel_app.py
"""

import io
import re
import zipfile
from copy import copy
from pathlib import Path

import streamlit as st
from openpyxl import Workbook, load_workbook


def sanitize_filename(name: str) -> str:
    name = re.sub(r'[\\/*?:"<>|]', "_", name)
    name = name.strip().strip(".")
    return name or "Sheet"


def copy_sheet(source_ws, target_ws):
    """Copy toàn bộ nội dung + style từ sheet nguồn sang sheet đích."""
    # Merged cells
    for merged_range in list(source_ws.merged_cells.ranges):
        try:
            target_ws.merge_cells(str(merged_range))
        except Exception:
            pass

    # Column widths (bỏ qua nếu width None)
    for col_letter, col_dim in source_ws.column_dimensions.items():
        if col_dim.width is not None:
            target_ws.column_dimensions[col_letter].width = col_dim.width
        if col_dim.hidden:
            target_ws.column_dimensions[col_letter].hidden = True

    # Row heights
    for row_num, row_dim in source_ws.row_dimensions.items():
        if row_dim.height is not None:
            target_ws.row_dimensions[row_num].height = row_dim.height
        if row_dim.hidden:
            target_ws.row_dimensions[row_num].hidden = True

    # Cells (value + style)
    for row in source_ws.iter_rows():
        for cell in row:
            new_cell = target_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell.font = copy(cell.font)
                new_cell.border = copy(cell.border)
                new_cell.fill = copy(cell.fill)
                new_cell.number_format = cell.number_format
                new_cell.protection = copy(cell.protection)
                new_cell.alignment = copy(cell.alignment)

    # Print settings — copy từng field cho an toàn
    if source_ws.print_area:
        try:
            target_ws.print_area = source_ws.print_area
        except Exception:
            pass

    try:
        target_ws.page_setup.orientation = source_ws.page_setup.orientation
        target_ws.page_setup.fitToPage    = source_ws.page_setup.fitToPage
        target_ws.page_setup.fitToWidth   = source_ws.page_setup.fitToWidth
        target_ws.page_setup.fitToHeight  = source_ws.page_setup.fitToHeight
    except Exception:
        pass

    try:
        sm, tm = source_ws.page_margins, target_ws.page_margins
        for attr in ("left", "right", "top", "bottom", "header", "footer"):
            setattr(tm, attr, getattr(sm, attr))
    except Exception:
        pass


def split_to_bytes(wb, selected_sheets: list[str], prefix: str = "") -> bytes:
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for sheet_name in selected_sheets:
            source_ws = wb[sheet_name]
            safe_name = sanitize_filename(sheet_name)
            output_name = f"{prefix}{safe_name}.xlsx" if prefix else f"{safe_name}.xlsx"

            new_wb = Workbook()
            new_ws = new_wb.active
            new_ws.title = sheet_name[:31]  # Excel giới hạn 31 ký tự
            copy_sheet(source_ws, new_ws)

            excel_buffer = io.BytesIO()
            new_wb.save(excel_buffer)
            zf.writestr(output_name, excel_buffer.getvalue())
    zip_buffer.seek(0)
    return zip_buffer.getvalue()


# ==================== GIAO DIỆN ====================

st.set_page_config(page_title="Tách Sheet Excel", page_icon="📑", layout="centered")
st.title("📑 Tách Sheet Excel")
st.caption("Upload file Excel → chọn sheet → tải về từng file riêng")

uploaded_file = st.file_uploader("Chọn file Excel (.xlsx)", type=["xlsx"])

if uploaded_file is not None:
    try:
        # ✅ Seek về đầu mỗi lần rerun (fix lỗi đọc file lần 2)
        uploaded_file.seek(0)
        wb = load_workbook(io.BytesIO(uploaded_file.read()), data_only=False)
        all_sheets = wb.sheetnames

        st.success(f"✅ Đã tải: **{uploaded_file.name}** — có **{len(all_sheets)}** sheet")

        st.subheader("Chọn sheet cần tách")

        select_all = st.checkbox("Chọn tất cả", value=True)

        if select_all:
            selected_sheets = all_sheets
        else:
            selected_sheets = st.multiselect(
                "Chọn sheet:", options=all_sheets, default=all_sheets
            )

        if not selected_sheets:
            st.warning("⚠️ Vui lòng chọn ít nhất 1 sheet.")
        else:
            st.info(f"Sẽ tách **{len(selected_sheets)}** sheet: {', '.join(selected_sheets)}")

            prefix = st.text_input(
                "Tiền tố tên file (tùy chọn)",
                placeholder="Ví dụ: 2024_",
            )

            st.divider()

            if st.button("🚀 Tách sheet & Tải về (ZIP)", type="primary", use_container_width=True):
                with st.spinner("Đang tách sheet..."):
                    try:
                        zip_data = split_to_bytes(wb, selected_sheets, prefix.strip())
                        st.session_state["zip_data"] = zip_data
                        st.session_state["zip_name"] = f"{Path(uploaded_file.name).stem}_sheets.zip"
                        st.session_state["zip_count"] = len(selected_sheets)
                    except Exception as e:
                        st.error(f"❌ Lỗi khi tách sheet: {e}")

        # ✅ Nút Download nằm NGOÀI if st.button → không bị mất khi rerun
        if "zip_data" in st.session_state:
            st.success(f"🎉 Đã tách xong {st.session_state.get('zip_count', '')} sheet!")
            st.download_button(
                label="⬇️ Tải file ZIP",
                data=st.session_state["zip_data"],
                file_name=st.session_state["zip_name"],
                mime="application/zip",
                use_container_width=True,
            )

        wb.close()

    except Exception as e:
        st.error(f"❌ Lỗi khi đọc file: {e}")
        st.info("Hãy chắc chắn file là định dạng .xlsx hợp lệ.")

else:
    st.markdown("""
    ### Hướng dẫn sử dụng
    1. **Upload** file Excel (.xlsx) ở phía trên
    2. **Chọn** các sheet muốn tách
    3. (Tùy chọn) Thêm **tiền tố** cho tên file
    4. Nhấn **Tách sheet** → tải file ZIP chứa các sheet riêng
    """)