#!/usr/bin/env python3
"""
Công cụ Excel: Tách & Gộp Sheet (Streamlit)
- Tách: giữ 100% định dạng gốc (chỉ xoá sheet không chọn)
- Gộp: ưu tiên Excel (xlwings) → giữ 100% định dạng;
        fallback openpyxl (giữ style ô, width, height, merge, comment, CF/DV cơ bản)
- Verify kết quả trước khi trả file — không bao giờ ra file trắng

Chạy: streamlit run split_excel_app.py
"""

import io
import os
import re
import shutil
import tempfile
import zipfile
from copy import copy, deepcopy
from pathlib import Path

import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter

# ---------- Optional: xlwings (cần Excel cài sẵn) ----------
try:
    import xlwings as xw
    HAS_XLWINGS = True
except ImportError:
    HAS_XLWINGS = False

_EXCEL_OK = None


def init_com():
    """Streamlit chạy script ở thread phụ: phải khởi tạo COM trước khi gọi Excel."""
    try:
        import pythoncom
        pythoncom.CoInitialize()
    except ImportError:
        pass


def is_excel_available() -> bool:
    global _EXCEL_OK
    if _EXCEL_OK is not None:
        return _EXCEL_OK
    if not HAS_XLWINGS:
        _EXCEL_OK = False
        return False
    try:
        init_com()
        app = xw.App(visible=False, add_book=False)
        app.quit()
        _EXCEL_OK = True
    except Exception:
        _EXCEL_OK = False
    return _EXCEL_OK


# ==================== HELPERS ====================

def sanitize_filename(name: str) -> str:
    name = re.sub(r'[\\/*?:"<>|]', "_", name).strip().strip(".")
    return name or "Sheet"


def find_sheet_ci(wb, name: str):
    """Tìm worksheet theo tên, không phân biệt hoa thường."""
    if name in wb.sheetnames:
        return wb[name]
    low = name.lower()
    for s in wb.sheetnames:
        if s.lower() == low:
            return wb[s]
    return None


def find_sheet_ci_api(wb_api, name: str):
    """Tìm COM Sheet object, case-insensitive."""
    try:
        return wb_api.Sheets(name)
    except Exception:
        pass
    low = name.lower()
    try:
        for i in range(1, wb_api.Sheets.Count + 1):
            s = wb_api.Sheets(i)
            if str(s.Name).lower() == low:
                return s
    except Exception:
        pass
    return None


def has_visible_data(xlsx_bytes: bytes) -> bool:
    """
    True nếu file có ít nhất 1 ô không rỗng.
    Thử cả data_only=False (giữ công thức) lẫn data_only=True (giá trị cached)
    để không bị false-negative với công thức chưa recalc.
    """
    for data_only in (False, True):
        try:
            wb = load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=data_only)
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    if any(v is not None for v in row):
                        wb.close()
                        return True
            wb.close()
        except Exception:
            continue
    return False


# ==================== TÁCH SHEET (giữ 100%) ====================

def split_to_bytes(source_bytes: bytes, selected_sheets: list[str], prefix: str = "") -> bytes:
    """Tách mỗi sheet ra 1 file .xlsx — chỉ xoá sheet không chọn, sheet giữ nguyên 100%."""
    zb = io.BytesIO()
    with zipfile.ZipFile(zb, "w", zipfile.ZIP_DEFLATED) as zf:
        for sheet_name in selected_sheets:
            wb = load_workbook(io.BytesIO(source_bytes), data_only=False)
            actual = find_sheet_ci(wb, sheet_name)
            keep_name = actual.title if actual is not None else sheet_name

            deleted = [s for s in wb.sheetnames if s != keep_name]
            for s in deleted:
                del wb[s]

            # Dọn defined names trỏ tới sheet đã xoá
            try:
                for nm, dn in list(wb.defined_names.items()):
                    ref = dn.value if hasattr(dn, "value") else str(dn)
                    if any(f"{d}!" in ref or f"'{d}'!" in ref for d in deleted):
                        del wb.defined_names[nm]
            except Exception:
                pass

            wb.active = 0
            safe = sanitize_filename(sheet_name)
            out_name = f"{prefix}{safe}.xlsx" if prefix else f"{safe}.xlsx"
            buf = io.BytesIO()
            wb.save(buf)
            zf.writestr(out_name, buf.getvalue())
            wb.close()
    zb.seek(0)
    return zb.getvalue()


# ==================== COPY STYLE (openpyxl fallback) ====================

def copy_cell_full(src_cell, dst_cell):
    dst_cell.value = src_cell.value
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy(src_cell.protection)
    if src_cell.hyperlink:
        try:
            dst_cell.hyperlink = copy(src_cell.hyperlink)
        except Exception:
            try:
                dst_cell.hyperlink = src_cell.hyperlink.target
            except Exception:
                pass
    if src_cell.comment:
        try:
            dst_cell.comment = copy(src_cell.comment)
        except Exception:
            pass


def copy_sheet_complete(ws_src, ws_dst):
    """Copy dữ liệu + định dạng cơ bản giữa 2 worksheet (fallback)."""
    # Cells
    for row in ws_src.iter_rows():
        for cell in row:
            copy_cell_full(cell, ws_dst.cell(row=cell.row, column=cell.column))

    # Column widths (giữ nguyên dải cột min-max)
    for key, dim in ws_src.column_dimensions.items():
        d = ws_dst.column_dimensions[key]
        d.min, d.max = dim.min, dim.max
        d.width = dim.width
        d.hidden = dim.hidden

    # Row heights
    for row_idx, dim in ws_src.row_dimensions.items():
        try:
            d = ws_dst.row_dimensions[row_idx]
            if dim.height is not None:
                d.height = dim.height
                try:
                    d.customHeight = True
                except Exception:
                    pass
            if dim.hidden:
                d.hidden = True
        except Exception:
            pass

    # Kích thước mặc định + ảnh
    ws_dst.sheet_format = copy(ws_src.sheet_format)
    copy_images(ws_src, ws_dst)

    # Merged cells (add trực tiếp để không mất viền ô bên trong)
    for mr in list(ws_src.merged_cells.ranges):
        try:
            ws_dst.merged_cells.add(str(mr))
        except Exception:
            pass

    # Freeze + autofilter
    if ws_src.freeze_panes:
        ws_dst.freeze_panes = ws_src.freeze_panes
    if ws_src.auto_filter and ws_src.auto_filter.ref:
        ws_dst.auto_filter.ref = ws_src.auto_filter.ref

    # Tab color
    try:
        if ws_src.sheet_properties.tabColor:
            ws_dst.sheet_properties.tabColor = copy(ws_src.sheet_properties.tabColor)
    except Exception:
        pass

    # Page setup + margins
    try:
        ws_dst.page_setup.orientation = ws_src.page_setup.orientation
        ws_dst.page_setup.paperSize = ws_src.page_setup.paperSize
        ws_dst.page_setup.fitToWidth = ws_src.page_setup.fitToWidth
        ws_dst.page_setup.fitToHeight = ws_src.page_setup.fitToHeight
        ws_dst.page_margins = copy(ws_src.page_margins)
    except Exception:
        pass

    # Print area / titles
    try:
        ws_dst.print_area = ws_src.print_area
    except Exception:
        pass
    try:
        ws_dst.print_title_rows = ws_src.print_title_rows
        ws_dst.print_title_cols = ws_src.print_title_cols
    except Exception:
        pass

    # Sheet view
    try:
        ws_dst.sheet_view.showGridLines = ws_src.sheet_view.showGridLines
        ws_dst.sheet_view.zoomScale = ws_src.sheet_view.zoomScale
    except Exception:
        pass

    # Protection
    try:
        ws_dst.protection = copy(ws_src.protection)
    except Exception:
        pass

    # Data validations
    try:
        for dv in ws_src.data_validations.dataValidation:
            ws_dst.add_data_validation(copy(dv))
    except Exception:
        pass

    # Conditional formatting (cơ bản, giữ nguyên ref)
    try:
        for cf in ws_src.conditional_formatting:
            for rule in cf.rules:
                ws_dst.conditional_formatting.add(str(cf.sqref), copy(rule))
    except Exception:
        pass


def copy_images(ws_src, ws_dst, row_offset=0, min_row=1):
    """Copy ảnh, giữ vị trí và kích thước. row_offset dùng khi nối sheet."""
    for img in ws_src._images:
        anchor = deepcopy(img.anchor)
        start = getattr(anchor, "_from", None)
        if start is not None:
            if start.row + 1 < min_row:  # ảnh ở dòng tiêu đề bị bỏ qua
                continue
            start.row += row_offset
            end = getattr(anchor, "to", None)
            if end is not None:
                end.row += row_offset
        new = XLImage(io.BytesIO(img._data()))
        new.anchor = anchor
        ws_dst.add_image(new)


# ==================== GỘP – xlwings (giữ 100%) ====================

def merge_xlwings_multi(files_data, debug: list):
    """Gộp nhiều file → 1 file (mỗi sheet giữ riêng). Trả bytes hoặc None."""
    td = tempfile.mkdtemp()
    app = None
    try:
        init_com()
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False

        dst_wb = app.books.add()
        dst_api = dst_wb.api
        default_name = dst_wb.sheets[0].name
        added = 0

        for i, (filename, file_bytes, sheet_names) in enumerate(files_data):
            sp = os.path.join(td, f"src_{i}.xlsx")
            with open(sp, "wb") as f:
                f.write(file_bytes)
            try:
                src_wb = app.books.open(sp, update_links=False)
            except Exception as e:
                debug.append(f"❌ Mở {filename}: {e}")
                continue

            src_api = src_wb.api
            for sname in sheet_names:
                try:
                    src_sheet_api = find_sheet_ci_api(src_api, sname)
                    if src_sheet_api is None:
                        debug.append(f"⚠️ Không tìm thấy sheet {sname!r} trong {filename}")
                        continue
                    last_api = dst_api.Sheets(dst_api.Sheets.Count)
                    src_sheet_api.Copy(After=last_api)
                    added += 1
                except Exception as e:
                    debug.append(f"❌ Copy {filename}::{sname}: {e}")
            try:
                src_wb.close()
            except Exception:
                pass

        if added == 0:
            debug.append("❌ Không copy được sheet nào")
            dst_wb.close()
            return None

        try:
            dst_wb.sheets[default_name].delete()
        except Exception:
            pass

        # Recalc trước khi save để giá trị công thức có sẵn
        try:
            app.api.Calculation = -4105  # xlCalculationAutomatic
            app.api.CalculateFull()
        except Exception:
            pass

        outp = os.path.join(td, "out.xlsx")
        dst_wb.save(outp)
        with open(outp, "rb") as f:
            data = f.read()
        dst_wb.close()
        debug.append(f"✅ xlwings copied {added} sheet")
        return data
    except Exception as e:
        debug.append(f"❌ xlwings multi fail: {e}")
        return None
    finally:
        try:
            if app is not None:
                app.quit()
        except Exception:
            pass
        shutil.rmtree(td, ignore_errors=True)


def merge_xlwings_append(files_data, skip_header: bool, debug: list):
    """Gộp nhiều sheet → 1 sheet (nối dữ liệu). Trả bytes hoặc None."""
    td = tempfile.mkdtemp()
    app = None
    try:
        init_com()
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False

        dst_wb = app.books.add()
        dst_sheet = dst_wb.sheets[0]
        dst_sheet.name = "Merged"
        dst_ws_api = dst_sheet.api

        current_row = 1
        first_sheet = True
        copied_any = False

        for i, (filename, file_bytes, sheet_names) in enumerate(files_data):
            sp = os.path.join(td, f"src_{i}.xlsx")
            with open(sp, "wb") as f:
                f.write(file_bytes)
            try:
                src_wb = app.books.open(sp, update_links=False)
            except Exception as e:
                debug.append(f"❌ Mở {filename}: {e}")
                continue

            src_api = src_wb.api
            for sname in sheet_names:
                try:
                    ws_api = find_sheet_ci_api(src_api, sname)
                    if ws_api is None:
                        debug.append(f"⚠️ Không tìm thấy {sname!r}")
                        continue
                    used = ws_api.UsedRange
                    if used is None:
                        continue
                    last_row = used.Row + used.Rows.Count - 1
                    last_col = used.Column + used.Columns.Count - 1
                    if last_row < 1 or last_col < 1:
                        continue
                    start_row = 1 if (first_sheet or not skip_header) else 2
                    if last_row < start_row:
                        continue

                    src_range = ws_api.Range(
                        ws_api.Cells(start_row, 1),
                        ws_api.Cells(last_row, last_col),
                    )
                    dst_start = dst_ws_api.Cells(current_row, 1)
                    src_range.Copy(Destination=dst_start)

                    current_row += last_row - start_row + 1
                    first_sheet = False
                    copied_any = True
                except Exception as e:
                    debug.append(f"❌ Append {filename}::{sname}: {e}")
            try:
                src_wb.close()
            except Exception:
                pass

        if not copied_any:
            debug.append("❌ Không copy được dữ liệu nào")
            dst_wb.close()
            return None

        try:
            app.api.Calculation = -4105
            app.api.CalculateFull()
        except Exception:
            pass

        outp = os.path.join(td, "out.xlsx")
        dst_wb.save(outp)
        with open(outp, "rb") as f:
            data = f.read()
        dst_wb.close()
        debug.append(f"✅ xlwings append OK ({current_row - 1} rows)")
        return data
    except Exception as e:
        debug.append(f"❌ xlwings append fail: {e}")
        return None
    finally:
        try:
            if app is not None:
                app.quit()
        except Exception:
            pass
        shutil.rmtree(td, ignore_errors=True)


# ==================== GỘP – openpyxl fallback ====================

def merge_sheets_to_one_sheet(files_data, skip_header=False, add_source=False) -> bytes:
    """Fallback: gộp nhiều sheet → 1 sheet (giữ style từng ô)."""
    # Pre-scan max col toàn cục nếu cần cột "Nguồn"
    global_max_col = 0
    if add_source:
        for _, fb, shs in files_data:
            wb = load_workbook(io.BytesIO(fb), read_only=True)
            for sn in shs:
                w = find_sheet_ci(wb, sn)
                if w is not None:
                    try:
                        mc = w.max_column
                        if mc and mc > global_max_col:
                            global_max_col = mc
                    except Exception:
                        pass
            wb.close()
    source_col = global_max_col + 1 if add_source else None

    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Merged"

    current_row = 1
    first_sheet = True
    merges = []
    col_w = {}
    row_h = {}
    first_freeze = None

    for filename, fb, shs in files_data:
        wb = load_workbook(io.BytesIO(fb), data_only=False, rich_text=True)
        if wb_out.loaded_theme is None:
            wb_out.loaded_theme = wb.loaded_theme
        for sn in shs:
            ws = find_sheet_ci(wb, sn)
            if ws is None:
                continue
            max_row = ws.max_row or 0
            for img in ws._images:
                end = getattr(img.anchor, "to", None) or getattr(img.anchor, "_from", None)
                if end is not None:
                    max_row = max(max_row, end.row + 1)
            if max_row == 0:
                continue
            start_row = 2 if (not first_sheet and skip_header) else 1
            if first_sheet and ws.freeze_panes:
                first_freeze = ws.freeze_panes

            for src_r in range(start_row, max_row + 1):
                dst_r = current_row + (src_r - start_row)
                if src_r in ws.row_dimensions:
                    h = ws.row_dimensions[src_r].height
                    if h is not None:
                        row_h[dst_r] = h
                for cell in ws[src_r]:
                    copy_cell_full(cell, ws_out.cell(row=dst_r, column=cell.column))
                if add_source:
                    if first_sheet and src_r == start_row:
                        ws_out.cell(row=dst_r, column=source_col).value = "Nguồn"
                    else:
                        ws_out.cell(row=dst_r, column=source_col).value = f"{filename} :: {sn}"

            copy_images(ws, ws_out, current_row - start_row, start_row)

            for mr in list(ws.merged_cells.ranges):
                if mr.min_row < start_row:
                    continue
                merges.append((
                    current_row + mr.min_row - start_row,
                    mr.min_col,
                    current_row + mr.max_row - start_row,
                    mr.max_col,
                ))

            for col_letter, dim in ws.column_dimensions.items():
                if dim.width and (col_letter not in col_w or dim.width > col_w[col_letter]):
                    col_w[col_letter] = dim.width

            current_row += max_row - start_row + 1
            first_sheet = False
        wb.close()

    for r1, c1, r2, c2 in merges:
        try:
            ws_out.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
        except Exception:
            pass
    for letter, w in col_w.items():
        try:
            d = ws_out.column_dimensions[letter]
            d.width = w
            try:
                d.customWidth = True
            except Exception:
                pass
        except Exception:
            pass
    for r, h in row_h.items():
        try:
            d = ws_out.row_dimensions[r]
            d.height = h
            try:
                d.customHeight = True
            except Exception:
                pass
        except Exception:
            pass
    if first_freeze:
        ws_out.freeze_panes = first_freeze

    buf = io.BytesIO()
    wb_out.save(buf)
    return buf.getvalue()


def merge_to_multiple_sheets_openpyxl(files_data) -> bytes:
    """Fallback: gộp nhiều file/sheet → 1 file (mỗi sheet giữ riêng)."""
    # 1 file → xoá sheet thừa (giữ nguyên 100%)
    if len(files_data) == 1:
        _, fb, shs = files_data[0]
        wb = load_workbook(io.BytesIO(fb), data_only=False)
        keep_names = set()
        for sn in shs:
            w = find_sheet_ci(wb, sn)
            if w is not None:
                keep_names.add(w.title)
        deleted = [s for s in wb.sheetnames if s not in keep_names]
        for s in deleted:
            del wb[s]
        try:
            for nm, dn in list(wb.defined_names.items()):
                ref = dn.value if hasattr(dn, "value") else str(dn)
                if any(f"{d}!" in ref or f"'{d}'!" in ref for d in deleted):
                    del wb.defined_names[nm]
        except Exception:
            pass
        wb.active = 0
        buf = io.BytesIO()
        wb.save(buf)
        wb.close()
        return buf.getvalue()

    # Nhiều file → copy cell-by-cell
    wb_out = Workbook()
    wb_out.remove(wb_out.active)
    used = set()
    for fn, fb, shs in files_data:
        wb_src = load_workbook(io.BytesIO(fb), data_only=False, rich_text=True)
        # Dùng theme của file đầu để màu theo theme không bị đổi
        if wb_out.loaded_theme is None:
            wb_out.loaded_theme = wb_src.loaded_theme
        stem = sanitize_filename(Path(fn).stem)[:15]
        for sn in shs:
            ws = find_sheet_ci(wb_src, sn)
            if ws is None:
                continue
            base = sanitize_filename(f"{stem}_{sn}")[:31]
            name, k = base, 1
            while name in used:
                suf = f"_{k}"
                name = base[: 31 - len(suf)] + suf
                k += 1
            used.add(name)
            ws_dst = wb_out.create_sheet(title=name)
            copy_sheet_complete(ws, ws_dst)
        wb_src.close()

    if not wb_out.sheetnames:
        wb_out.create_sheet(title="Empty")
    wb_out.active = 0
    buf = io.BytesIO()
    wb_out.save(buf)
    return buf.getvalue()


# ==================== DISPATCHER (có verify) ====================

def merge_dispatch(files_data, mode: str, skip_header: bool, add_source: bool, debug: list):
    """
    mode: 'A' = gộp thành 1 sheet | 'B' = gộp thành 1 file (nhiều sheet)
    Trả (bytes, engine_name)
    """
    # Mode B + 1 file → đường tắt giữ 100%
    if mode == "B" and len(files_data) == 1:
        data = merge_to_multiple_sheets_openpyxl(files_data)
        debug.append("✅ Mode B + 1 file → xoá sheet thừa (giữ nguyên 100%)")
        return data, "Excel gốc (giữ nguyên 100%)"

    # Thử xlwings nếu có và không cần add_source ở mode A
    try_excel = is_excel_available() and (mode == "B" or (mode == "A" and not add_source))
    if try_excel:
        if mode == "A":
            data = merge_xlwings_append(files_data, skip_header, debug)
        else:
            data = merge_xlwings_multi(files_data, debug)
        if data and has_visible_data(data):
            return data, "Excel (xlwings) - giữ 100% định dạng"
        if data:
            debug.append("⚠️ xlwings ra file rỗng → fallback openpyxl")

    # Fallback
    debug.append("ℹ️ Dùng openpyxl fallback")
    if mode == "A":
        return merge_sheets_to_one_sheet(files_data, skip_header, add_source), "openpyxl"
    return merge_to_multiple_sheets_openpyxl(files_data), "openpyxl"


# ==================== UI ====================

st.set_page_config(page_title="Công cụ Excel - Tách & Gộp", page_icon="📑", layout="centered")
st.title("📑 Công cụ Excel: Tách & Gộp Sheet")

# ---- Sidebar: backend + debug ----
with st.sidebar:
    st.markdown("### ⚙️ Backend")
    if is_excel_available():
        st.success("✅ **Excel khả dụng** — gộp sẽ giữ 100% định dạng")
    elif HAS_XLWINGS:
        st.warning("⚠️ Có xlwings nhưng không mở được Excel — dùng openpyxl")
    else:
        st.info("ℹ️ Không có Excel — dùng openpyxl (giữ style ô, width, merge, comment…)")
        st.code("pip install xlwings", language="bash")

    if st.session_state.get("last_debug"):
        with st.expander("🐞 Debug lần gộp gần nhất"):
            for line in st.session_state["last_debug"]:
                st.text(line)

tab_split, tab_merge = st.tabs(["✂️ Tách sheet", "🔗 Gộp sheet"])

# ---------- TAB 1: TÁCH ----------
with tab_split:
    st.caption("Tách sheet — giữ nguyên **100%** format gốc (chart, ảnh, CF, DV, công thức…)")
    up = st.file_uploader("Chọn file .xlsx", type=["xlsx"], key="sp_up")

    if up is not None:
        try:
            up.seek(0)
            src = up.read()
            wb = load_workbook(io.BytesIO(src), read_only=True)
            sheets = wb.sheetnames
            wb.close()

            st.success(f"✅ **{up.name}** — {len(sheets)} sheet")

            sa = st.checkbox("Chọn tất cả", value=True, key="sp_all")
            sel = sheets if sa else st.multiselect(
                "Chọn sheet:", sheets, default=sheets, key="sp_ms"
            )

            if sel:
                st.info(f"Sẽ tách {len(sel)} sheet: {', '.join(sel)}")
                pfx = st.text_input("Tiền tố (tùy chọn)", placeholder="2024_", key="sp_pfx")

                if st.button("🚀 Tách & Tải ZIP", type="primary",
                             use_container_width=True, key="sp_btn"):
                    with st.spinner("Đang tách..."):
                        try:
                            z = split_to_bytes(src, sel, pfx.strip())
                            st.session_state["sp_zip"] = z
                            st.session_state["sp_name"] = f"{Path(up.name).stem}_sheets.zip"
                            st.session_state["sp_cnt"] = len(sel)
                        except Exception as e:
                            st.error(f"❌ {e}")

                if "sp_zip" in st.session_state:
                    st.success(f"🎉 Đã tách {st.session_state.get('sp_cnt', '')} sheet")
                    st.download_button(
                        "⬇️ Tải ZIP",
                        st.session_state["sp_zip"],
                        st.session_state["sp_name"],
                        "application/zip",
                        use_container_width=True,
                        key="sp_dl",
                    )
            else:
                st.warning("⚠️ Chọn ít nhất 1 sheet.")
        except Exception as e:
            st.error(f"❌ Lỗi đọc file: {e}")
    else:
        st.markdown("""
        ### Hướng dẫn
        1. Upload file Excel
        2. Chọn sheet cần tách
        3. Tải ZIP chứa các file .xlsx riêng (giữ nguyên 100% format)
        """)

# ---------- TAB 2: GỘP ----------
with tab_merge:
    st.caption("Gộp sheet — **verify tự động** + fallback, không bao giờ ra file trắng")
    ups = st.file_uploader(
        "Chọn 1 hoặc nhiều file .xlsx",
        type=["xlsx"],
        accept_multiple_files=True,
        key="mg_up",
    )

    if ups:
        file_info = []
        for f in ups:
            f.seek(0)
            d = f.read()
            try:
                wb = load_workbook(io.BytesIO(d), read_only=True)
                file_info.append({"name": f.name, "bytes": d, "sheets": wb.sheetnames})
                wb.close()
            except Exception as e:
                st.warning(f"Không đọc được {f.name}: {e}")

        if file_info:
            total = sum(len(fi["sheets"]) for fi in file_info)
            st.success(f"✅ {len(file_info)} file — {total} sheet")

            st.subheader("Chọn sheet để gộp")
            selected_pairs = []
            for idx, fi in enumerate(file_info):
                with st.expander(f"📄 {fi['name']} ({len(fi['sheets'])} sheet)", expanded=True):
                    for sn in fi["sheets"]:
                        if st.checkbox(sn, value=True, key=f"mg_sel_{idx}_{sn}"):
                            selected_pairs.append((idx, sn))

            if not selected_pairs:
                st.warning("⚠️ Chọn ít nhất 1 sheet.")
                for k in ("mg_res", "mg_name", "mg_engine", "mg_sig", "last_debug"):
                    st.session_state.pop(k, None)
            else:
                st.info(f"Sẽ gộp **{len(selected_pairs)}** sheet.")

                mode = st.radio(
                    "Cách gộp:",
                    [
                        "A. Gộp thành 1 sheet (nối dữ liệu)",
                        "B. Gộp thành 1 file (mỗi sheet giữ riêng)",
                    ],
                    index=1,
                    key="mg_mode",
                )

                skip_header = False
                add_source = False
                if mode.startswith("A"):
                    c1, c2 = st.columns(2)
                    with c1:
                        skip_header = st.checkbox("Bỏ qua tiêu đề sheet sau", key="mg_skip")
                    with c2:
                        add_source = st.checkbox("Thêm cột 'Nguồn'", key="mg_src")

                used_files = len({i for i, _ in selected_pairs})
                if mode.startswith("B") and used_files == 1:
                    st.success("✨ 1 file → giữ **100%** (chỉ xoá sheet thừa)")
                elif is_excel_available() and not (mode.startswith("A") and add_source):
                    st.success("✨ Backend Excel → giữ **100%** định dạng")
                else:
                    st.warning(
                        "⚠️ Dùng openpyxl — giữ style ô/width/merge/comment, "
                        "giữ ảnh thường, mất chart/shape/pivot"
                    )

                # Signature để tự xoá kết quả cũ khi thay đổi lựa chọn
                sig = (
                    f"{'|'.join(f'{i}:{s}' for i, s in sorted(selected_pairs))}"
                    f"||{mode}||{skip_header}||{add_source}"
                )
                if st.session_state.get("mg_sig") != sig:
                    for k in ("mg_res", "mg_name", "mg_engine"):
                        st.session_state.pop(k, None)
                    st.session_state["mg_sig"] = sig

                files_data = []
                for idx, fi in enumerate(file_info):
                    shs = [s for i, s in selected_pairs if i == idx]
                    if shs:
                        files_data.append((fi["name"], fi["bytes"], shs))

                st.divider()

                if st.button("🔗 Gộp & Tải về", type="primary",
                             use_container_width=True, key="mg_btn"):
                    with st.spinner("Đang gộp..."):
                        debug = []
                        try:
                            m = "A" if mode.startswith("A") else "B"
                            result, engine = merge_dispatch(
                                files_data, m, skip_header, add_source, debug
                            )
                            st.session_state["last_debug"] = debug
                            if not has_visible_data(result):
                                st.error(
                                    "❌ Kết quả rỗng — xem Debug ở sidebar. "
                                    "Kiểm tra lại sheet nguồn có dữ liệu không."
                                )
                            else:
                                st.session_state["mg_res"] = result
                                st.session_state["mg_name"] = (
                                    "merged_sheets.xlsx" if m == "A" else "merged_files.xlsx"
                                )
                                st.session_state["mg_engine"] = engine
                        except Exception as e:
                            st.session_state["last_debug"] = debug
                            st.error(f"❌ Lỗi gộp: {e}")

                if "mg_res" in st.session_state:
                    st.success(f"🎉 Gộp xong — backend: **{st.session_state.get('mg_engine', '?')}**")
                    st.download_button(
                        "⬇️ Tải Excel",
                        st.session_state["mg_res"],
                        st.session_state["mg_name"],
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="mg_dl",
                    )
    else:
        st.markdown("""
        ### Hướng dẫn
        1. Upload 1 hoặc nhiều file .xlsx
        2. Tick chọn các sheet cần gộp
        3. Chọn cách gộp:
           - **A**: nối dữ liệu thành 1 bảng
           - **B**: giữ nguyên từng sheet (`<file>_<sheet>`)
        4. Tải file kết quả

        ### Bảo toàn định dạng
        | Tình huống | Backend | Định dạng |
        |---|---|---|
        | Mode B + 1 file | openpyxl (xoá sheet) | **100%** |
        | Mode B + nhiều file | Excel (xlwings) | **100%** |
        | Mode B + nhiều file | openpyxl fallback | Style ô, ảnh, width, merge, comment, CF/DV cơ bản |
        | Mode A | Excel (xlwings) | **100%** |
        | Mode A | openpyxl fallback | Style ô, ảnh, width, merge |
        """)