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
from openpyxl import load_workbook


def sanitize_filename(name: str) -> str:
    name = re.sub(r'[\\/*?:"<>|]', "_", name)
    name = name.strip().strip(".")
    return name or "Sheet"


def split_to_bytes(source_bytes: bytes, selected_sheets: list[str], prefix: str = "") -> bytes:
    """
    Tách mỗi sheet ra 1 file .xlsx bằng cách:
      - Load lại file gốc (giữ NGUYÊN mọi thứ: style, CF, DV, ảnh, chart,
        table, freeze panes, print settings, protection, hyperlink, comment...)
      - Xóa tất cả sheet khác
      - Save
    """
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for sheet_name in selected_sheets:
            wb = load_workbook(io.BytesIO(source_bytes), data_only=False)

            # Xóa mọi sheet không phải sheet đang tách
            deleted = [s for s in wb.sheetnames if s != sheet_name]
            for s in deleted:
                del wb[s]

            # Dọn defined names trỏ tới sheet đã bị xóa (tránh #REF!)
            deleted_set = set(deleted)
            try:
                for name, dn in list(wb.defined_names.items()):
                    ref = dn.value if hasattr(dn, "value") else str(dn)
                    if any(f"{d}!" in ref or f"'{d}'!" in ref for d in deleted_set):
                        del wb.defined_names[name]
            except Exception:
                pass

            wb.active = 0

            safe_name = sanitize_filename(sheet_name)
            output_name = f"{prefix}{safe_name}.xlsx" if prefix else f"{safe_name}.xlsx"

            excel_buffer = io.BytesIO()
            wb.save(excel_buffer)
            zf.writestr(output_name, excel_buffer.getvalue())
            wb.close()
    zip_buffer.seek(0)
    return zip_buffer.getvalue()


# ==================== GIAO DIỆN ====================

st.set_page_config(page_title="Tách Sheet Excel", page_icon="📑", layout="centered")
st.title("📑 Tách Sheet Excel")
st.caption("Upload file Excel → chọn sheet → tải về từng file riêng (giữ nguyên format gốc)")

uploaded_file = st.file_uploader("Chọn file Excel (.xlsx)", type=["xlsx"])

if uploaded_file is not None:
    try:
        uploaded_file.seek(0)
        source_bytes = uploaded_file.read()

        # Chỉ load để lấy danh sách sheet (đóng lại ngay)
        wb_peek = load_workbook(io.BytesIO(source_bytes), read_only=True)
        all_sheets = wb_peek.sheetnames
        wb_peek.close()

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
                        zip_data = split_to_bytes(source_bytes, selected_sheets, prefix.strip())
                        st.session_state["zip_data"] = zip_data
                        st.session_state["zip_name"] = f"{Path(uploaded_file.name).stem}_sheets.zip"
                        st.session_state["zip_count"] = len(selected_sheets)
                    except Exception as e:
                        st.error(f"❌ Lỗi khi tách sheet: {e}")

        if "zip_data" in st.session_state:
            st.success(f"🎉 Đã tách xong {st.session_state.get('zip_count', '')} sheet!")
            st.download_button(
                label="⬇️ Tải file ZIP",
                data=st.session_state["zip_data"],
                file_name=st.session_state["zip_name"],
                mime="application/zip",
                use_container_width=True,
            )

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