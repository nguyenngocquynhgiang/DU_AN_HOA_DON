import streamlit as st
import pandas as pd
import io

from hoa_don_utils import (
    read_excel_file,
    process_inventory_data,
    create_kk_table,
    read_dmnl_file,
    merge_dmnl_with_kk,
    calculate_kk_results
)

# pip install streamlit-aggrid
try:
    from st_aggrid import AgGrid, GridOptionsBuilder, GridUpdateMode, DataReturnMode, JsCode
except ImportError:
    st.error("Thiếu thư viện streamlit-aggrid. Vui lòng cài bằng: pip install streamlit-aggrid")
    st.stop()

# CẤU HÌNH
st.set_page_config(page_title="Hệ thống Kiểm Kê Nguyên Liệu", layout="wide")
st.title("Hệ thống Kiểm Kê Nguyên Liệu")
st.markdown("---")

# SIDEBAR dùng để Upload files
st.sidebar.header(" Upload Files")

uploaded_file = st.sidebar.file_uploader(
    "Tải file Excel Tồn kho sổ sách",
    type=["xls", "xlsx"],
    help="Tải file Excel chứa dữ liệu tồn kho"
)

uploaded_dmnl = st.sidebar.file_uploader(
    "Tải file DMNL (Danh mục Nguyên liệu) - Tùy chọn",
    type=["xls", "xlsx"],
    help="File chứa thông tin trọng lượng tịnh và trọng lượng chứa"
)

# HELPERS
def _to_num(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").fillna(0)

def _normalize_grid_df(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["KK_Số lượng nguyên"] = _to_num(df["KK_Số lượng nguyên"])
    df["KK_Số lượng lẻ (gram)"] = _to_num(df["KK_Số lượng lẻ (gram)"])
    return df

# =========================
# MAIN
# =========================
if uploaded_file is None:
    st.info(" Vui lòng tải file Excel Tồn kho sổ sách ở sidebar bên trái để bắt đầu")
    st.stop()

try:
    # Đọc & xử lý tồn kho
    df, header_row = read_excel_file(uploaded_file)
    st.sidebar.success(f"Tìm thấy header tại dòng {header_row + 1}")

    result = process_inventory_data(df)
    st.success(f" Đã xử lý {len(result)} nguyên liệu")

    with st.expander(" Xem dữ liệu đã lọc", expanded=False):
        st.dataframe(result.head(100), use_container_width=True)

    st.markdown("---")
    st.header(" Nhập dữ liệu Kiểm Kê")

    name_col = "Nguyên liệu/ Hàng tồn"

    # Tạo bảng KK chuẩn
    kk = create_kk_table(result).copy().reset_index(drop=True)
    kk["_row_id"] = range(len(kk))

    # Reset state khi upload file mới
    file_changed = ("uploaded_file_name" not in st.session_state) or (st.session_state.uploaded_file_name != uploaded_file.name)
    if file_changed:
        st.session_state.uploaded_file_name = uploaded_file.name

        # dữ liệu gốc để xử lý/export
        st.session_state.kk_data = kk.copy()

        #  nguồn chính cho grid (tránh "trễ nhịp" gây nhập 2 lần)
        if "KK_Số lượng nguyên" not in kk.columns:
            kk["KK_Số lượng nguyên"] = 0
        if "KK_Số lượng lẻ (gram)" not in kk.columns:
            kk["KK_Số lượng lẻ (gram)"] = 0
        st.session_state.grid_data = _normalize_grid_df(
            kk[["_row_id", name_col, "Đơn vị", "KK_Số lượng nguyên", "KK_Số lượng lẻ (gram)"]]
        )

    if "kk_data" not in st.session_state:
        st.session_state.kk_data = kk.copy()
    if "grid_data" not in st.session_state:
        # fallback nếu reload session
        base = st.session_state.kk_data.copy()
        if "KK_Số lượng nguyên" not in base.columns:
            base["KK_Số lượng nguyên"] = 0
        if "KK_Số lượng lẻ (gram)" not in base.columns:
            base["KK_Số lượng lẻ (gram)"] = 0
        st.session_state.grid_data = _normalize_grid_df(
            base[["_row_id", name_col, "Đơn vị", "KK_Số lượng nguyên", "KK_Số lượng lẻ (gram)"]]
        )

    # BẢNG NHẬP NHANH 
    st.markdown("###  Nhập nhanh toàn bộ danh sách")
    st.caption("Fix 2 lỗi: nhập 1 lần là lưu, và không bị kéo về đầu khi nhập ở dòng cuối. Dùng phím ↑ ↓ ← →, Enter để xuống dòng.")

    #  Luôn render từ grid_data (nguồn chính)
    grid_df = st.session_state.grid_data.copy()

    gb = GridOptionsBuilder.from_dataframe(grid_df)

    gb.configure_column("_row_id", header_name="ID", hide=True, editable=False)
    gb.configure_column(name_col, editable=False)
    gb.configure_column("Đơn vị", editable=False)

    gb.configure_column("KK_Số lượng nguyên", editable=True, type=["numericColumn"])
    gb.configure_column("KK_Số lượng lẻ (gram)", editable=True, type=["numericColumn"])

    gb.configure_grid_options(
        singleClickEdit=True,
        stopEditingWhenCellsLoseFocus=True,
        enterMovesDown=True,
        enterMovesDownAfterEdit=True,
        enableRangeSelection=True,
        suppressScrollOnNewData=True,
        undoRedoCellEditing=True,
        undoRedoCellEditingLimit=50,
    )

    grid_options = gb.build()

    #  Giữ row identity + delta update (giảm refresh)
    grid_options["deltaRowDataMode"] = True
    grid_options["getRowId"] = JsCode("function(params) { return String(params.data._row_id); }")

    # Lưu/khôi phục scroll của grid (không bị kéo về đầu)
    scroll_key = f"kk_scroll_{st.session_state.uploaded_file_name}"
    grid_options["onBodyScroll"] = JsCode(f"""
    function(e) {{
        try {{
            var vr = e.api.getVerticalPixelRange();
            localStorage.setItem("{scroll_key}", String(vr.top));
        }} catch(err) {{}}
    }}
    """)
    grid_options["onGridReady"] = JsCode(f"""
    function(e) {{
        try {{
            var top = parseInt(localStorage.getItem("{scroll_key}") || "0");
            if (!isNaN(top)) {{
                e.api.setVerticalScrollPosition(top);
            }}
        }} catch(err) {{}}
    }}
    """)
    grid_options["onFirstDataRendered"] = JsCode(f"""
    function(e) {{
        try {{
            var top = parseInt(localStorage.getItem("{scroll_key}") || "0");
            if (!isNaN(top)) {{
                e.api.setVerticalScrollPosition(top);
            }}
        }} catch(err) {{}}
    }}
    """)

    grid_response = AgGrid(
        grid_df,
        gridOptions=grid_options,
        #  MODEL_CHANGED giúp bắt chắc thay đổi (khỏi "nhập 2 lần")
        update_mode=GridUpdateMode.MODEL_CHANGED,
        data_return_mode=DataReturnMode.AS_INPUT,
        fit_columns_on_grid_load=True,
        height=560,
        reload_data=False,
        allow_unsafe_jscode=True,
        key="kk_grid",  # 
    )
    # SYNC: grid -> grid_data + kk_data_ không cần rerun thủ công
    edited_df = _normalize_grid_df(grid_response["data"])

    #  1) cập nhật nguồn chính của grid => lần rerun sau không bị revert (hết "nhập 2 lần")
    st.session_state.grid_data = edited_df

    # 2) cập nhật kk_data để dùng tính toán/export (map theo _row_id)
    m = edited_df.set_index("_row_id")
    kk2 = st.session_state.kk_data.set_index("_row_id")
    kk2["KK_Số lượng nguyên"] = kk2.index.map(m["KK_Số lượng nguyên"]).fillna(0)
    kk2["KK_Số lượng lẻ (gram)"] = kk2.index.map(m["KK_Số lượng lẻ (gram)"]).fillna(0)
    st.session_state.kk_data = kk2.reset_index()

    # NÚT RESET
    col1, col2 = st.columns([1, 6])
    with col1:
        if st.button(" Reset tất cả", use_container_width=True):
            st.session_state.kk_data["KK_Số lượng nguyên"] = 0
            st.session_state.kk_data["KK_Số lượng lẻ (gram)"] = 0

            base = st.session_state.kk_data.copy()
            st.session_state.grid_data = _normalize_grid_df(
                base[["_row_id", name_col, "Đơn vị", "KK_Số lượng nguyên", "KK_Số lượng lẻ (gram)"]]
            )
            st.success(" Đã reset tất cả dữ liệu")
            st.rerun()

    # HIỂN THỊ DỮ LIỆU ĐÃ NHẬP
    st.markdown("###  Bảng dữ liệu đã nhập")
    kk_display = st.session_state.kk_data[[name_col, "Đơn vị", "KK_Số lượng nguyên", "KK_Số lượng lẻ (gram)"]].copy()
    kk_display = kk_display[
        (kk_display["KK_Số lượng nguyên"] > 0) |
        (kk_display["KK_Số lượng lẻ (gram)"] > 0)
    ]

    if len(kk_display) > 0:
        st.dataframe(kk_display, use_container_width=True)
        st.info(f"Đã nhập {len(kk_display)} nguyên liệu")
    else:
        st.info("Chưa có dữ liệu nào được nhập")

    # XỬ LÝ DMNL NẾU CÓ
    if uploaded_dmnl is not None:
        st.markdown("---")
        st.header(" Merge với DMNL")

        try:
            dmnl, dm_header = read_dmnl_file(uploaded_dmnl)

            kk_merge, not_match = merge_dmnl_with_kk(
                st.session_state.kk_data.drop(columns=["_row_id"], errors="ignore").copy(),
                dmnl,
                df
            )

            if len(not_match) > 0:
                st.warning(f" Có {len(not_match)} nguyên liệu chưa match DMNL:")
                st.dataframe(not_match, use_container_width=True)

            kk_merge = calculate_kk_results(kk_merge)

            st.markdown("###  Kết quả tính toán")
            export_cols = [
                name_col, "Đơn vị",
                "Số lượng cuối kỳ",
                "KK_Số lượng nguyên", "KK_Số lượng lẻ (gram)",
                "Số liệu KK (đã trừ dụng cụ chứa)",
                "Số liệu KK_Quy đổi",
                "Chênh lệch",
                "% CL_hiển_thị",
                "Đánh giá"
            ]
            export_cols = [c for c in export_cols if c in kk_merge.columns]

            result_display = kk_merge[export_cols].copy()
            st.dataframe(result_display.head(50), use_container_width=True)

            st.markdown("###  Tải file kết quả")
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                result_display.to_excel(writer, index=False, sheet_name="KK_BaoCao")

            st.download_button(
                label=" Tải Excel kết quả",
                data=output.getvalue(),
                file_name="KK_BaoCao_DaTinh.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )

            st.session_state.kk_result = kk_merge.copy()

        except Exception as e:
            st.error(f" Lỗi khi xử lý file DMNL: {str(e)}")
            st.exception(e)

    else:
        st.markdown("---")
        st.markdown("###  Tải file KK nhập liệu")
        st.info(" Tải file DMNL để tính toán chênh lệch và đánh giá")

        output = io.BytesIO()
        kk_export = st.session_state.kk_data[[name_col, "Đơn vị", "KK_Số lượng nguyên", "KK_Số lượng lẻ (gram)"]].copy()

        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            kk_export.to_excel(writer, index=False, sheet_name="KK_nhap_lieu")

        st.download_button(
            label=" Tải Excel KK nhập liệu",
            data=output.getvalue(),
            file_name="KK_nhap_lieu.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

except Exception as e:
    st.error(f" Lỗi khi xử lý file: {str(e)}")
    st.exception(e)
