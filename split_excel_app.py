#!/usr/bin/env python3
"""
App tách sheet Excel - Giao diện web với Streamlit
Chạy: streamlit run split_excel_app.py
"""

import io
import re
import zipfile
from pathlib import Path

import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter


def sanitize_filename(name: str) -> str:
    """Làm sạch tên sheet để dùng làm tên file."""
    name = re.sub(r'[\\/*?:"<>|]', "_", name)
    name = name.strip().strip(".")
    return name or "Sheet"


def copy_sheet(source_ws, target_ws):
    """Copy toàn bộ nội dung + style từ sheet nguồn sang sheet đích."""
    # Copy merged cells
    for merged_range in source_ws.merged_cells.ranges:
        target_ws.merge_cells(str(merged_range))

    # Copy cột width
    for col_letter, col_dim in source_ws.column_dimensions.items():
        target_ws.column_dimensions[col_letter].width = col_dim.width
        if col_dim.hidden:
            target_ws.column_dimensions[col_letter].hidden = True

    # Copy hàng height
    for row_num, row_dim in source_ws.row_dimensions.items():
        target_ws.row_dimensions[row_num].height = row_dim.height
        if row_dim.hidden:
            target_ws.row_dimensions[row_num].hidden = True

    # Copy từng cell (value + style)
    for row in source_ws.iter_rows():
        for cell in row:
            new_cell = target_ws.cell(row=cell.row, column=cell.column, value=cell.value)

            if cell.has_style:
                new_cell.font = cell.font.copy()
                new_cell.border = cell.border.copy()
                new_cell.fill = cell.fill.copy()
                new_cell.number_format = cell.number_format
                new_cell.protection = cell.protection.copy()
                new_cell.alignment = cell.alignment.copy()

    # Copy print settings
    if source_ws.print_area:
        target_ws.print_area = source_ws.print_area
    target_ws.page_setup.orientation = source_ws.page_setup.orientation
    target_ws.page_setup.fitToPage = source_ws.page_setup.fitToPage
    target_ws.page_setup.fitToWidth = source_ws.page_setup.fitToWidth
    target_ws.page_setup.fitToHeight = source_ws.page_setup.fitToHeight
    target_ws.page_margins = source_ws.page_margins


def split_to_bytes(wb, selected_sheets: list[str], prefix: str = "") -> bytes:
    """Tách các sheet được chọn và đóng gói thành file ZIP."""
    zip_buffer = io.BytesIO()

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
        for sheet_name in selected_sheets:
            source_ws = wb[sheet_name]
            safe_name = sanitize_filename(sheet_name)
            output_name = f"{prefix}{safe_name}.xlsx" if prefix else f"{safe_name}.xlsx"

            # Tạo workbook mới chỉ chứa 1 sheet
            new_wb = Workbook()
            new_ws = new_wb.active
            new_ws.title = sheet_name

            copy_sheet(source_ws, new_ws)

            # Lưu vào memory
            excel_buffer = io.BytesIO()
            new_wb.save(excel_buffer)
            excel_buffer.seek(0)

            zip_file.writestr(output_name, excel_buffer.read())

    zip_buffer.seek(0)
    return zip_buffer.getvalue()


# ==================== GIAO DIỆN ====================

st.set_page_config(
    page_title="Tách Sheet Excel",
    page_icon="📑",
    layout="centered",
)

st.title("📑 Tách Sheet Excel")
st.caption("Upload file Excel → chọn sheet → tải về từng file riêng")

# Upload
uploaded_file = st.file_uploader(
    "Chọn file Excel (.xlsx)",
    type=["xlsx"],
    help="Chỉ hỗ trợ định dạng .xlsx",
)

if uploaded_file is not None:
    try:
        # Đọc file
        wb = load_workbook(uploaded_file, data_only=False)
        all_sheets = wb.sheetnames

        st.success(f"✅ Đã tải: **{uploaded_file.name}** — có **{len(all_sheets)}** sheet")

        # Hiển thị danh sách sheet
        st.subheader("Chọn sheet cần tách")

        # Checkbox chọn tất cả
        select_all = st.checkbox("Chọn tất cả", value=True)

        if select_all:
            selected_sheets = all_sheets
        else:
            selected_sheets = st.multiselect(
                "Chọn sheet:",
                options=all_sheets,
                default=all_sheets,
            )

        if not selected_sheets:
            st.warning("⚠️ Vui lòng chọn ít nhất 1 sheet.")
        else:
            st.info(f"Sẽ tách **{len(selected_sheets)}** sheet: {', '.join(selected_sheets)}")

            # Tùy chọn tiền tố
            prefix = st.text_input(
                "Tiền tố tên file (tùy chọn)",
                placeholder="Ví dụ: 2024_",
                help="Thêm vào trước tên mỗi file",
            )

            st.divider()

            # Nút tách
            if st.button("🚀 Tách sheet & Tải về (ZIP)", type="primary", use_container_width=True):
                with st.spinner("Đang tách sheet..."):
                    zip_data = split_to_bytes(wb, selected_sheets, prefix.strip())

                # Tên file zip
                original_name = Path(uploaded_file.name).stem
                zip_filename = f"{original_name}_sheets.zip"

                st.download_button(
                    label="⬇️ Tải file ZIP",
                    data=zip_data,
                    file_name=zip_filename,
                    mime="application/zip",
                    use_container_width=True,
                )

                st.success(f"🎉 Đã tách xong {len(selected_sheets)} sheet! Nhấn nút phía trên để tải về.")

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

    ---
    *Hỗ trợ giữ nguyên định dạng, công thức, style, merged cells.*
    """)
