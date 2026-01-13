"""
Module chứa các hàm và logic từ notebook Hoa_Don_.ipynb
"""
import pandas as pd
import numpy as np
import unicodedata
import re


def norm_text(x):
    """Chuẩn hóa text để so sánh - từ notebook Cell 4"""
    if pd.isna(x):
        return ""
    x = str(x)
    x = unicodedata.normalize("NFKC", x)
    x = re.sub(r"\s+", " ", x.strip())  # gom khoảng trắng
    return x.upper()

def vi_sort_key(s) -> str:
    """Sắp xếp kiểu tiếng Việt (bỏ dấu, Đ->D) - từ notebook Cell 12"""
    if pd.isna(s):
        return ""
    s = str(s).strip()
    s = re.sub(r"\s+", " ", s)
    s = s.replace("Đ", "D").replace("đ", "d")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s.upper()

def vi_contains(haystack, needle) -> bool:
    """Kiểm tra chứa kiểu tiếng Việt - từ notebook Cell 12"""
    return vi_sort_key(needle) in vi_sort_key(haystack)

# XỬ LÝ FILE TỒN KHO

def read_excel_file(file_path_or_buffer, engine=None):
    """
    Đọc file Excel và tìm header tự động - từ notebook Cell 1
    Returns: (df, header_row)
    """
    # Tự động chọn engine dựa trên file extension
    if engine is None:
        if hasattr(file_path_or_buffer, 'name'):
            file_name = file_path_or_buffer.name
        else:
            file_name = str(file_path_or_buffer)
        
        if file_name.endswith('.xlsx'):
            engine = 'openpyxl'
        else:
            engine = 'xlrd'
    
    raw = pd.read_excel(file_path_or_buffer, header=None, engine=engine)
    
    # Tìm dòng có chữ "Nguyên liệu" (dòng header của bảng)
    mask = raw.apply(lambda r: r.astype(str).str.contains("Nguyên liệu", na=False).any(), axis=1)
    if not mask.any():
        raise ValueError("Không tìm thấy header 'Nguyên liệu'")
    
    header_row = mask[mask].index[0]

    df = pd.read_excel(file_path_or_buffer, header=header_row, engine=engine)
    
    # Làm sạch - Cell 1, 3
    df = df.loc[:, ~df.columns.astype(str).str.contains("^Unnamed")]
    df = df.dropna(how="all").copy()
    
    # Bỏ dòng không có tên nguyên liệu
    name_col = "Nguyên liệu/ Hàng tồn"
    if name_col in df.columns:
        first_col = df.columns[0]
        df = df[df[first_col].notna()].copy()
    
    return df, header_row

def process_inventory_data(df):
    """
    Xử lý dữ liệu tồn kho - Cell 4, 5, 6, 7
    Returns: result DataFrame đã lọc và sắp xếp
    """
    name_col = "Nguyên liệu/ Hàng tồn"
    
    # Chuẩn hóa tên nguyên liệu - Cell 4
    df["_NAME_NORM"] = df[name_col].map(norm_text)
    
    # Danh sách loại trừ -  Cell 5
    exclude_list = [
        "CAM TƯƠI",
        "Ly Giấy L",
        "Ly Giấy M",
        "Ly Nhựa Cà Phê",
        "Ly Nhựa Yogurt",
        "Muỗng nhựa",
        "NẮP CÀ PHÊ",
        "NẮP LY GIẤY",
        "NẮP YOGURT",
        "Ống Hút Lớn",
        "Ống Hút Nhỏ",
    ]
    EXCLUDE = set(norm_text(x) for x in exclude_list)
    
    # Ép các cột số về numeric - Cell 6, 7
    numeric_cols = ["Số lượng đầu kỳ", "Số lượng bán", "Thêm", "Giảm", "Số lượng cuối kỳ"]
    for c in numeric_cols:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    
    # Lọc: đầu kỳ > 0 và không thuộc danh sách loại trừ -  Cell 7
    has_opening_pos = df["Số lượng đầu kỳ"] > 0
    result = df.loc[has_opening_pos & ~df["_NAME_NORM"].isin(EXCLUDE)].copy()
    
    # Cột hiển thị - Cell 7
    cols_show = [
        "Nguyên liệu/ Hàng tồn", "Đơn vị",
        "Số lượng đầu kỳ", "Số lượng bán", "Thêm", "Giảm",
        "Số lượng cuối kỳ", "Nguyên liệu sắp hết", "Giá trị tồn"
    ]
    cols_show = [c for c in cols_show if c in result.columns]
    result = result[cols_show].copy()
    
    # Sắp xếp - Cell 7, 12
    result["_SORT"] = result[name_col].map(vi_sort_key)
    result = result.sort_values("_SORT", kind="mergesort").drop(columns="_SORT").reset_index(drop=True)
    
    return result

def create_kk_table(result):
    """
    Tạo bảng KK từ result - Cell 12
    Returns: kk DataFrame
    """
    name_col = "Nguyên liệu/ Hàng tồn"
    kk = result[[name_col, "Đơn vị"]].copy()
    kk["KK_Số lượng nguyên"] = 0
    kk["KK_Số lượng lẻ (gram)"] = 0
    
    # SORT A-Z trước khi tạo items - Cell 12
    kk["_SORT"] = kk[name_col].map(vi_sort_key)
    kk = kk.sort_values("_SORT", kind="mergesort").drop(columns="_SORT").reset_index(drop=True)
    
    return kk

# XỬ LÝ DMNL VÀ TÍNH TOÁN

def read_dmnl_file(file_path_or_buffer, engine=None):
    """
    Đọc file DMNL - Cell 14
    Returns: (dmnl DataFrame, header_row)
    """
    # Tự động chọn engine dựa trên file extension
    if engine is None:
        if hasattr(file_path_or_buffer, 'name'):
            file_name = file_path_or_buffer.name
        else:
            file_name = str(file_path_or_buffer)
        
        if file_name.endswith('.xlsx'):
            engine = 'openpyxl'
        else:
            engine = 'xlrd'
    
    dm_raw = pd.read_excel(file_path_or_buffer, header=None, engine=engine)
    mask = dm_raw.apply(lambda r: r.astype(str).str.contains("Nguyên liệu", na=False).any(), axis=1)
    
    if not mask.any():
        raise ValueError("Không tìm thấy header 'Nguyên liệu' trong file DMNL")
    
    dm_header = mask[mask].index[0]
    dmnl = pd.read_excel(file_path_or_buffer, header=dm_header, engine=engine)
    dmnl.columns = [str(c).strip() for c in dmnl.columns]
    
    return dmnl, dm_header

def merge_dmnl_with_kk(kk, dmnl, df_original):
    """
    Merge DMNL với KK -Cell 14
    Returns: kk_merge DataFrame
    """
    name_col = "Nguyên liệu/ Hàng tồn"
    
    # Chuẩn hoá key để merge -  Cell 14
    dmnl["_NAME_KEY"] = dmnl[name_col].map(vi_sort_key)
    kk_merge = kk.copy()
    kk_merge["_NAME_KEY"] = kk_merge[name_col].map(vi_sort_key)
    
    # Merge
    dmnl_small = dmnl[["_NAME_KEY", "Trọng lượng tịnh", "Trọng lượng chứa"]].copy()
    dmnl_small["Trọng lượng tịnh"] = pd.to_numeric(dmnl_small["Trọng lượng tịnh"], errors="coerce")
    dmnl_small["Trọng lượng chứa"] = pd.to_numeric(dmnl_small["Trọng lượng chứa"], errors="coerce")
    
    # Tránh trùng cột nếu đã merge lần trước
    kk_merge = kk_merge.drop(
        columns=[c for c in ["Trọng lượng tịnh", "Trọng lượng chứa"] if c in kk_merge.columns],
        errors="ignore"
    )
    kk_merge = kk_merge.merge(dmnl_small, on="_NAME_KEY", how="left")
    
    # Báo các dòng không match DMNL
    not_match = kk_merge[
        kk_merge["Trọng lượng tịnh"].isna() & 
        kk_merge["Trọng lượng chứa"].isna()
    ][[name_col, "Đơn vị"]]
    
    kk_merge["Trọng lượng tịnh"] = kk_merge["Trọng lượng tịnh"].fillna(0)
    kk_merge["Trọng lượng chứa"] = kk_merge["Trọng lượng chứa"].fillna(0)
    
    # Merge Số lượng cuối kỳ từ df (để tính chênh lệch) -Cell 14
    if "Số lượng cuối kỳ" not in kk_merge.columns:
        kk_merge = kk_merge.merge(
            df_original[[name_col, "Số lượng cuối kỳ"]], 
            on=name_col, 
            how="left"
        )
    kk_merge["Số lượng cuối kỳ"] = pd.to_numeric(
        kk_merge["Số lượng cuối kỳ"], 
        errors="coerce"
    ).fillna(0)
    
    # Ép numeric cột nhập - Cell 14
    kk_merge["KK_Số lượng nguyên"] = pd.to_numeric(
        kk_merge["KK_Số lượng nguyên"], 
        errors="coerce"
    ).fillna(0)
    kk_merge["KK_Số lượng lẻ (gram)"] = pd.to_numeric(
        kk_merge["KK_Số lượng lẻ (gram)"], 
        errors="coerce"
    ).fillna(0)
    
    return kk_merge, not_match

def calculate_kk_results(kk_merge):
    """
    Tính toán kết quả KK - Cell 14
    Returns: kk_merge DataFrame đã tính toán
    """
    Q = kk_merge["KK_Số lượng nguyên"]
    R = kk_merge["KK_Số lượng lẻ (gram)"]
    D = kk_merge["Trọng lượng tịnh"]
    E = kk_merge["Trọng lượng chứa"]
    
    # S = Q*D + IF(R=0,0,R-E) - công thức Cell 14
    kk_merge["Số liệu KK (đã trừ dụng cụ chứa)"] = Q * D + np.where(R == 0, 0, R - E)
    
    # Số liệu KK_Quy đổi = S / D - công thức  Cell 14
    kk_merge["Số liệu KK_Quy đổi"] = np.where(
        D != 0, 
        kk_merge["Số liệu KK (đã trừ dụng cụ chứa)"] / D, 
        np.nan
    )
    
    # Chênh lệch = KK_Quy đổi - Số lượng cuối kỳ - công thức Cell 14
    kk_merge["Chênh lệch"] = kk_merge["Số liệu KK_Quy đổi"] - kk_merge["Số lượng cuối kỳ"]
    
    # %CL = IFERROR(Chênh lệch/KK_Quy đổi,0) - công thức  Cell 14
    kk_merge["% CL"] = np.where(
        kk_merge["Số liệu KK_Quy đổi"] != 0,
        (kk_merge["Chênh lệch"] / kk_merge["Số liệu KK_Quy đổi"]) * 100,
        0
    )
    
    # % CL_hiển_thị - format Cell 14
    kk_merge["% CL_hiển_thị"] = kk_merge["% CL"].map(lambda x: f"{x:.2f}%")
    
    # Đánh giá - logic  Cell 14
    # Good: (-9%, 5%)
    # Dư_Normal: (0%, 10%)
    # Dư_Theo dõi thêm: (0%, 20%)
    # default: Lệch cao_Cần xem ngay
    V = pd.to_numeric(kk_merge["% CL"], errors="coerce").fillna(0)
    kk_merge["Đánh giá"] = np.select(
        [
            (V < 5) & (V > -9),   # Good: (-9%, 5%)
            (V < 10) & (V > 0),   # Dư_Normal: (0%, 10%)
            (V < 20) & (V > 0),   # Dư_Theo dõi thêm: (0%, 20%)
        ],
        ["Good", "Dư_Normal", "Dư_Theo dõi thêm"],
        default="Lệch cao_Cần xem ngay"
    )
    
    # Không đánh giá nếu chưa nhập cả số lượng nguyên và lẻ
    no_kk_input = (
        (kk_merge["KK_Số lượng nguyên"] == 0) &
        (kk_merge["KK_Số lượng lẻ (gram)"] == 0)
    )
    kk_merge.loc[no_kk_input, "Đánh giá"] = np.nan
    
    return kk_merge
