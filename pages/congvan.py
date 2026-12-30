import streamlit as st
import pandas as pd
import openpyxl
from datetime import datetime, date
import json
import re
import unicodedata
import requests
import msal
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from io import BytesIO
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from google import genai
from google.genai import types

# Cấu hình trang
st.set_page_config(layout="wide", page_title="Quản lý Công văn - P.HCTH UMP")

# ==============================================================================
# 1. GIAO DIỆN & CSS ĐỒNG BỘ HỆ THỐNG UMP
# ==============================================================================
st.markdown("""
<style>
/* Ẩn mục 'app' mặc định trên sidebar (nếu dùng multipage) */
[data-testid="stSidebarNav"] ul li:first-child {
    display: none !important;
}

.top-nav-grid {
    display: grid;
    grid-template-columns: 1fr 1fr 1fr;
    gap: 6px;
    width: 100%;
    margin-bottom: 10px;
}
.top-nav-btn {
    display: flex;
    align-items: center;
    justify-content: center;
    padding: 8px 2px;
    background-color: #1877F2;
    color: #FFFFFF !important;
    border-radius: 6px;
    text-decoration: none !important;
    font-size: 13px;
    font-weight: 600;
    text-align: center;
    box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    transition: background-color 0.2s ease;
}
.top-nav-btn:hover { background-color: #145dbf; }
.top-nav-btn.active {
    background-color: #0d47a1;
    outline: 2px solid #90caf9;
}

section[data-testid="stSidebar"] div[role="radiogroup"] {
    display: flex !important;
    flex-direction: column !important;
    width: 100% !important;
    gap: 8px !important;
}
section[data-testid="stSidebar"] div[role="radiogroup"] > div,
section[data-testid="stSidebar"] div[role="radiogroup"] [data-baseweb="radio"] {
    width: 100% !important;
    display: block !important;
}
section[data-testid="stSidebar"] div[role="radiogroup"] label {
    width: 100% !important;
    min-height: 42px !important;
    background: #0f5c99 !important;
    border-radius: 8px !important;
    padding: 10px 14px !important;
    border: 1px solid #0b4a7a !important;
    display: flex !important;
    align-items: center !important;
    cursor: pointer !important;
}
section[data-testid="stSidebar"] div[role="radiogroup"] label[data-checked="true"] {
    background: #073b63 !important;
    border-left: 5px solid #facc15 !important;
}
section[data-testid="stSidebar"] div[role="radiogroup"] input[type="radio"] {
    display: none !important;
}
section[data-testid="stSidebar"] div[role="radiogroup"] label p {
    color: #ffffff !important;
    font-size: 14px !important;
    font-weight: 700 !important;
    margin: 0 !important;
}

.table-title {
    font-size: 16px;
    font-weight: 800;
    color: #020617;
    margin-top: 10px;
    margin-bottom: 8px;
}
</style>

<div class="top-nav-grid">
    <a href="./event" target="_self" class="top-nav-btn">Sự kiện</a>
    <a href="./ogsm" target="_self" class="top-nav-btn">OGSM</a>
    <a href="./congvan" target="_self" class="top-nav-btn active">Công văn</a>
</div>

<div style="font-size: 16px; font-weight: 700; color: #1f2937; margin: 4px 0 14px 0; text-transform: uppercase; letter-spacing: 0.5px;">
    HỆ THỐNG QUẢN LÝ & ĐIỀU HÀNH CÔNG VĂN - P.HCTH
</div>
""", unsafe_allow_html=True)

# ==============================================================================
# 2. CẤU HÌNH ONEDRIVE, CỘT DỮ LIỆU & SẮP XẾP NHÂN SỰ
# ==============================================================================
PORTAL_URL = "https://dhnamgh.github.io/ump/"
EXCEL_STAFF_PATH = "OGSM/EVENT/Danh_sach_nhan_su_PHCTH.xlsx"

# Đường dẫn Công văn đến
EXCEL_CV_PATH = "OGSM/EVENT/Quan_ly_cong_van.xlsx"
PDF_FOLDER_PATH = "OGSM/EVENT/PDF_CONGVAN"
PRODUCT_FOLDER_PATH = "OGSM/EVENT/SAN_PHAM_CONGVAN"

# Đường dẫn Công văn đi (Soạn thảo & Phê duyệt nội bộ)
EXCEL_CV_DI_PATH = "OGSM/EVENT/Quan_ly_cong_van_di.xlsx"
DRAFT_CV_DI_FOLDER_PATH = "OGSM/EVENT/DU_THAO_CONGVAN_DI"

CV_COLUMNS = [
    "ID",
    "Số đến",
    "Ngày đến",
    "Số ký hiệu",
    "Cơ quan ban hành",
    "Trích yếu nội dung",
    "Đầu mối BGH phê duyệt",
    "Đơn vị phối hợp / Nhận biết",
    "Phân loại yêu cầu",
    "Nội dung cần thực hiện",
    "Hạn hoàn thành CV",
    "Hạn nội bộ phòng",
    "Lãnh đạo phân công",
    "Chuyên viên chủ trì",
    "Chuyên viên phối hợp",
    "Email chuyên viên",
    "Trạng thái xử lý",
    "Ghi chú tiến độ",
    "File sản phẩm CV",
    "Ý kiến duyệt của Lãnh đạo",
    "Tên file PDF",
    "Người tải lên",
    "Thời gian cập nhật"
]

CV_DI_COLUMNS = [
    "ID",
    "Loại văn bản",
    "Tiêu đề / Trích yếu dự thảo",
    "Nội dung chỉ đạo soạn thảo",
    "Hạn hoàn thành",
    "Lãnh đạo giao việc",
    "Chuyên viên chủ trì",
    "Chuyên viên phối hợp",
    "Email chuyên viên",
    "File tài liệu giao việc",
    "Trạng thái xử lý",
    "Báo cáo của chuyên viên",
    "File dự thảo nộp",
    "Hướng xử lý tiếp theo",
    "Ý kiến chỉ đạo của Lãnh đạo",
    "File Lãnh đạo sửa trả về",
    "Thời gian cập nhật"
]

def clean_text(val):
    if val is None or pd.isna(val):
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val).strip()
    if s.lower() in ["nan", "nat", "none"]:
        return ""
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s

def norm_name(s: str) -> str:
    s = unicodedata.normalize("NFC", clean_text(s)).lower()
    return " ".join(s.split())

def has_hc_or_hcth(text: str) -> bool:
    """Nhận diện HC, P.HC, HCTH, P.HCTH và các lỗi OCR viết tay phổ biến (P.TcH, HTCH, PHCTH)."""
    t = unicodedata.normalize("NFC", clean_text(text)).lower()
    t_no_dot = re.sub(r"[\.\s\-]+", " ", t)
    if re.search(r"(?<![a-zà-ỹ])(p\s*)?hc(th)?(?![a-zà-ỹ])", t_no_dot):
        return True
    if re.search(r"(?<![a-zà-ỹ])(p\s*)?(h\s*t\s*c\s*h|t\s*c\s*h|p\s*h\s*c\s*t\s*h)(?![a-zà-ỹ])", t_no_dot):
        return True
    return False

def sort_cv_newest_first(df_in: pd.DataFrame) -> pd.DataFrame:
    """Sắp xếp Công văn đến mới nhất lên trên cùng (ID giảm dần + Thời gian cập nhật)."""
    if df_in.empty:
        return df_in
    df_s = df_in.copy()
    df_s["_id_num"] = pd.to_numeric(df_s["ID"], errors="coerce").fillna(0)
    df_s["_dt_upd"] = pd.to_datetime(df_s["Thời gian cập nhật"], format="%d/%m/%Y %H:%M", errors="coerce")
    df_s = df_s.sort_values(by=["_id_num", "_dt_upd"], ascending=[False, False]).drop(columns=["_id_num", "_dt_upd"])
    return df_s.reset_index(drop=True)

def sort_cv_di_newest_first(df_in: pd.DataFrame) -> pd.DataFrame:
    """Sắp xếp Công văn đi mới nhất lên trên cùng (ID CVDI_YYYYMMDD_HHMMSS giảm dần + Thời gian cập nhật)."""
    if df_in.empty:
        return df_in
    df_s = df_in.copy()
    df_s["_dt_upd"] = pd.to_datetime(df_s["Thời gian cập nhật"], format="%d/%m/%Y %H:%M", errors="coerce")
    df_s["_id_str"] = df_s["ID"].astype(str)
    df_s = df_s.sort_values(by=["_dt_upd", "_id_str"], ascending=[False, False]).drop(columns=["_dt_upd", "_id_str"])
    return df_s.reset_index(drop=True)

def sort_staff_priority(df_staff: pd.DataFrame):
    """
    Sắp xếp danh sách ưu tiên:
    1. Nhóm tiếp nhận ưu tiên: Trần Thị Hà (mặc định), Nguyễn Thùy Dương, Nguyễn Thị Thoan, Phan Thị Đức Hữu, Lê Phương Thùy
    2. Các chuyên viên còn lại
    3. Lãnh đạo phòng (Trưởng/Phó) ở cuối danh sách
    """
    priority_patterns = [
        "trần thị hà",
        "nguyễn thùy dương",
        "nguyễn thị thoan",
        "phan thị đức hữu",
        "phương thùy",
    ]

    all_records = df_staff.to_dict("records")
    priority_list = [None] * len(priority_patterns)
    regular_cv_list = []
    leader_list = []

    for rec in all_records:
        name_raw = clean_text(rec.get("Họ và tên", ""))
        role_raw = norm_name(rec.get("Chức vụ / Vai trò", ""))
        group_raw = norm_name(rec.get("Nhóm phân công công văn", ""))
        if not name_raw or "không tham gia" in group_raw:
            continue

        n_norm = norm_name(name_raw)
        matched_idx = None
        for idx, pat in enumerate(priority_patterns):
            if pat in n_norm and priority_list[idx] is None:
                matched_idx = idx
                break

        if matched_idx is not None:
            priority_list[matched_idx] = name_raw
        elif "lãnh đạo" in role_raw or "trưởng phòng" in role_raw or "phó" in role_raw:
            leader_list.append(name_raw)
        else:
            regular_cv_list.append(name_raw)

    fallback_names = [
        "Trần Thị Hà",
        "Nguyễn Thùy Dương",
        "Nguyễn Thị Thoan",
        "Phan Thị Đức Hữu",
        "Lê Phương Thùy"
    ]
    ordered_priority = []
    for idx, val in enumerate(priority_list):
        ordered_priority.append(val if val else fallback_names[idx])

    full_uploader_order = ordered_priority + regular_cv_list + leader_list
    return full_uploader_order, leader_list

def get_azure_token():
    azure_cfg = st.secrets["azure_ogsm"]
    app = msal.ConfidentialClientApplication(
        client_id=azure_cfg["client_id"],
        client_credential=azure_cfg["client_secret"],
        authority=f"https://login.microsoftonline.com/{azure_cfg['tenant_id']}"
    )
    res = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    return res.get("access_token")

def get_drive_url(relative_path):
    drive_id = st.secrets["onedrive_ogsm"]["drive_id"]
    return f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{relative_path}:/content"

@st.cache_data(ttl=300)
def load_staff_directory():
    try:
        token = get_azure_token()
        res = requests.get(get_drive_url(EXCEL_STAFF_PATH), headers={"Authorization": f"Bearer {token}"})
        if res.status_code == 200:
            df_st = pd.read_excel(BytesIO(res.content))
            df_st.columns = df_st.columns.astype(str).str.strip()
            for col in df_st.columns:
                df_st[col] = df_st[col].apply(clean_text)
            df_st = df_st[df_st["Họ và tên"] != ""].copy()
            return df_st
    except Exception as e:
        st.error(f"Lỗi đọc danh sách nhân sự từ OneDrive: {e}")
    return pd.DataFrame(columns=["STT", "Họ và tên", "Chức vụ / Vai trò", "Email (@ump.edu.vn)", "Nhóm phân công công văn", "Ghi chú"])
@st.cache_data(ttl=60, show_spinner=False)
def read_excel_onedrive(file_path: str, required_cols: list, _save_fn) -> pd.DataFrame:
    try:
        token = get_azure_token()
        url = get_drive_url(file_path)
        headers = {"Authorization": f"Bearer {token}"}
        res = requests.get(url, headers=headers)
        if res.status_code == 200:
            df = pd.read_excel(BytesIO(res.content))
            for col in required_cols:
                if col not in df.columns:
                    df[col] = ""
            for col in df.columns:
                df[col] = df[col].apply(clean_text)
            return df
        elif res.status_code == 404:
            df_empty = pd.DataFrame(columns=required_cols)
            _save_fn(df_empty)
            return df_empty
        else:
            st.error(f"Lỗi đọc dữ liệu ({res.status_code}): {res.text}")
            return pd.DataFrame(columns=required_cols)
    except Exception as e:
        st.error(f"Lỗi kết nối OneDrive: {e}")
        return pd.DataFrame(columns=required_cols)

def save_excel_onedrive(df: pd.DataFrame, file_path: str) -> bool:
    try:
        token = get_azure_token()
        url = get_drive_url(file_path)
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False)
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        }
        res = requests.put(url, headers=headers, data=output.getvalue())
        if res.status_code in [200, 201]:
            read_excel_onedrive.clear()
            return True
        elif res.status_code == 423:
            st.error("⚠️ File Excel đang mở trên trình duyệt/máy tính nên bị khóa! Hãy đóng tab Excel rồi thử lại.")
            return False
        else:
            st.error(f"❌ Lỗi lưu dữ liệu OneDrive ({res.status_code}): {res.text}")
            return False
    except Exception as e:
        st.error(f"❌ Lỗi ghi file: {e}")
        return False

def save_congvan_excel(df: pd.DataFrame) -> bool:
    return save_excel_onedrive(df, EXCEL_CV_PATH)

def read_congvan_excel() -> pd.DataFrame:
    return read_excel_onedrive(EXCEL_CV_PATH, CV_COLUMNS, save_congvan_excel)

def save_cv_di_excel(df: pd.DataFrame) -> bool:
    return save_excel_onedrive(df, EXCEL_CV_DI_PATH)

def read_cv_di_excel() -> pd.DataFrame:
    return read_excel_onedrive(EXCEL_CV_DI_PATH, CV_DI_COLUMNS, save_cv_di_excel)

def upload_file_to_onedrive(file_bytes: bytes, folder_path: str, stored_filename: str, content_type="application/octet-stream") -> bool:
    try:
        token = get_azure_token()
        url = get_drive_url(f"{folder_path}/{stored_filename}")
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": content_type
        }
        res = requests.put(url, headers=headers, data=file_bytes)
        return res.status_code in [200, 201]
    except Exception as e:
        st.error(f"Lỗi tải file lên OneDrive: {e}")
        return False
@st.cache_data(ttl=300, show_spinner=False)
def download_file_from_onedrive(folder_path: str, stored_filename: str) -> bytes:
    if not stored_filename:
        return b""
    try:
        token = get_azure_token()
        url = get_drive_url(f"{folder_path}/{stored_filename}")
        res = requests.get(url, headers={"Authorization": f"Bearer {token}"})
        if res.status_code == 200:
            return res.content
    except Exception:
        pass
    return b""

# ==============================================================================
# 3. AI VISION BÓC TÁCH, TÓM TẮT & SOẠN THẢO VĂN BẢN (GEMINI)
# ==============================================================================
def analyze_pdf_with_gemini(pdf_bytes: bytes) -> dict:
    api_key = st.secrets.get("gemini", {}).get("api_key", "")
    if not api_key:
        st.warning("⚠️ Chưa cấu hình [gemini] api_key trong Secrets. Vui lòng nhập tay thông tin bên dưới.")
        return {}

    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        contents = []
        max_pages = min(len(doc), 4)
        for i in range(max_pages):
            dpi_val = 200 if i == 0 else 120
            pix = doc[i].get_pixmap(dpi=dpi_val)
            img_bytes = pix.tobytes("jpeg", jpg_quality=88)
            contents.append(types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg"))

        prompt = """
        Bạn là trợ lý hành chính chuyên nghiệp tại Trường Đại học Y Dược TPHCM (UMP). Hãy đọc kỹ các trang ảnh của công văn đến này (đặc biệt là dấu công văn đến màu đỏ và phần chữ viết tay bút phê màu xanh của Ban Giám hiệu ở mục 'Chuyển:') và trích xuất chính xác thành JSON.
        LƯU Ý: Số đến, Ngày đến, Số ký hiệu, Cơ quan ban hành, Trích yếu, Hạn hoàn thành và Bút phê BGH BẮT BUỘC lấy từ TRANG 1 (không lấy tiêu đề phụ lục "Danh sách đơn vị nhận công văn" ở trang sau làm trích yếu).
        TỪ ĐIỂN VIẾT TẮT BÚT PHÊ VIẾT TAY CỦA BGH ĐHYD TPHCM (BẮT BUỘC ĐỐI CHIẾU KHI ĐỌC CHỮ VIẾT TAY):
        - "ĐU" (nét chữ Đ viết thảo dễ nhầm thành A -> TUYỆT ĐỐI không đọc là AU) = Đảng ủy
        - "BGH" = Ban Giám hiệu
        - "BVĐHYD" hoặc "BV DHYD" = Bệnh viện Đại học Y Dược
        - "Ban ĐH" / "Ban ĐH Tạm thời" (nét H viết thảo dễ nhầm thành T -> không đọc là Ban ĐT) = Ban điều hành / Ban điều hành tạm thời
        - "P.HCTH", "HCTH", "PHCTH", "HC", "P.HC" (viết dính nét rất dễ nhầm thành P.TcH hoặc HTCH) = P.HCTH (Phòng Hành chính Tổng hợp)
        - "ĐV trực thuộc" / "ĐVTT" / "đơn vị trực thuộc" (nét chữ 'trực thuộc' viết thảo dễ nhầm thành 'Tuy (Thuốc)' -> TUYỆT ĐỐI không đọc là Thuốc) = Đơn vị trực thuộc
        - "các phòng" / "các P." / "P. chức năng" (thường viết ở dòng thứ hai bên dưới chữ 'Chuyển:' cạnh P.HCTH) = các phòng
        - "các khoa" / "các trường" / "các trung tâm" = các khoa / các trường / các trung tâm
        - "P.QTCSVC" / "QTCSVC" = P.QTCSVC
        - "P.KHTC" / "KHTC" = P.KHTC
        - "P.TCNS" / "TCNS" = P.TCNS
        - "P.ĐTĐH" / "ĐTĐH" = P.ĐTĐH
        - "P.SĐH" / "SĐH" = P.SĐH
        - "P.CTSV" / "CTSV" = P.CTSV
        - "P.KHCN" / "KHCN" = P.KHCN
        - "P.HTQT" / "HTQT" = P.HTQT
        - "P.ĐBCL" = P.ĐBCL
        QUY TẮC XÁC ĐỊNH ĐƠN VỊ ĐẦU MỐI TRONG KHUNG DẤU "ĐẾN" (RẤT QUAN TRỌNG):
    - Chỉ xác định "dau_moi_bgh" dựa trên vị trí nét chữ viết tay "(đầu mối)" hoặc "đầu mối" trong khung dấu đỏ "ĐẾN".
    - Xét khoảng cách gần nhất theo CẢ CHIỀU DỌC (ngay bên dưới/bên trên) LẪN CHIỀU NGANG (bên phải/bên trái) so với từng tên đơn vị; đơn vị nào nằm GẦN SÁT cụm chữ "(đầu mối)" nhất trong khung dấu thì là đơn vị đầu mối.
    - Chú ý trường hợp hết chỗ nên người ghi viết "(đầu mối)" ngay BÊN DƯỚI tên đơn vị ở dòng trên (ví dụ dòng 1 ghi "BGH, P. HCTH", dòng 2 ghi "P. KHTC" ở bên trái và "(đầu mối)" ở ngay dưới "P. HCTH" -> đầu mối là P. HCTH, KHÔNG phải P. KHTC).
    - TUYỆT ĐỐI KHÔNG tự suy đoán đơn vị đầu mối dựa theo ký hiệu văn bản (như BYT-KHTC, BYT-TCCB...) hay nội dung chuyên môn bên dưới văn bản.
        Trả về JSON với ĐÚNG các trường sau:
        {
          "so_den": "Số đến trên dấu công văn đến của ĐHYD TPHCM (chỉ lấy số, ví dụ: 6013)",
          "ngay_den": "Ngày đến trên dấu công văn đến định dạng DD/MM/YYYY",
          "so_ky_hieu": "Số và ký hiệu văn bản (ví dụ: 199/GM-BCNYT)",
          "co_quan_ban_hanh": "Tên cơ quan ban hành văn bản",
          "trich_yeu": "Tóm tắt ngắn gọn trích yếu nội dung chính của công văn",
          "dau_moi_bgh": "Đơn vị được BGH phê làm ĐẦU MỐI chính — ưu tiên đơn vị nằm gần sát chữ '(đầu mối)' nhất theo cả chiều dọc và chiều ngang trong khung dấu ĐẾN; không suy đoán theo ký hiệu hay nội dung văn bản (nếu không có ghi chú đầu mối mới lấy đơn vị đứng đầu, đối chiếu từ điển trên)",
          "don_vi_phoi_hop": "Đọc TẤT CẢ các dòng viết tay ở mục 'Chuyển:' (cả dòng 1 lẫn dòng 2 bên dưới) trừ đơn vị đã ghi ở dau_moi_bgh, đối chiếu kỹ từ điển trên để không nhầm 'ĐV trực thuộc' thành 'Thuốc' và không bỏ sót 'các phòng'.",
          "phan_loai_yeu_cau": "Chọn 1 trong 4 nhóm: 'Lập Kế hoạch / Tổ chức', 'Lập Báo cáo tổng hợp', 'Ký xác nhận / Tiếp nhận tài liệu', 'Gửi đơn vị để biết / Lưu'",
          "noi_dung_can_lam": "Nêu rõ cụ thể phải làm gì theo nội dung công văn (kết hợp cả ghi chú trong ngoặc của BGH nếu có)",
          "han_hoan_thanh": "Thời hạn hoàn thành kế hoạch/báo cáo/ngày họp ghi trong công văn định dạng DD/MM/YYYY (nếu không ghi ngày cụ thể thì để trống chuỗi rỗng)"
        }
        Chỉ trả về duy nhất JSON hợp lệ, không thêm giải thích markdown.
        """
        contents.append(prompt)

        client = genai.Client(api_key=api_key)
        response = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=contents,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                temperature=0.1
            )
        )
        return json.loads(response.text)
    except Exception as e:
        st.error(f"Lỗi AI phân tích văn bản: {e}")
        return {}

def extract_text_from_uploaded_doc(file_bytes: bytes, filename: str) -> str:
    """Đọc toàn bộ văn bản từ file tạm (.docx) trong bộ nhớ."""
    if filename.lower().endswith(".docx"):
        wdoc = Document(BytesIO(file_bytes))
        parts = [p.text for p in wdoc.paragraphs if p.text.strip()]
        for table in wdoc.tables:
            for row in table.rows:
                row_txt = " | ".join([c.text.strip() for c in row.cells if c.text.strip()])
                if row_txt:
                    parts.append(row_txt)
        return "\n".join(parts)
    return ""

def summarize_document_with_gemini(file_bytes: bytes, filename: str) -> dict:
    """AI đọc trực tiếp từ bộ nhớ tạm (RAM), không lưu lên OneDrive, trả về 2 bản tóm tắt Ngắn & Dài."""
    api_key = st.secrets.get("gemini", {}).get("api_key", "")
    if not api_key:
        st.error("⚠️ Chưa cấu hình [gemini] api_key trong Secrets.")
        return {}

    contents = []
    if filename.lower().endswith(".pdf"):
        doc = fitz.open(stream=file_bytes, filetype="pdf")
        for i in range(min(len(doc), 10)):
            pix = doc[i].get_pixmap(dpi=150)
            contents.append(types.Part.from_bytes(data=pix.tobytes("png"), mime_type="image/png"))
    elif filename.lower().endswith(".docx"):
        doc_text = extract_text_from_uploaded_doc(file_bytes, filename)
        if not doc_text.strip():
            st.warning("Không đọc được nội dung chữ trong file Word này.")
            return {}
        contents.append(f"Nội dung văn bản:\n{doc_text}")
    else:
        st.warning("Hiện chỉ hỗ trợ file .pdf hoặc .docx.")
        return {}

    prompt = """
    Bạn là trợ lý hành chính chuyên nghiệp tại Trường Đại học Y Dược TPHCM (UMP).
    Hãy đọc kỹ văn bản đính kèm và tóm tắt thành 2 phiên bản dưới dạng JSON với ĐÚNG 3 khóa sau:
    {
      "tieu_de": "Tên ngắn gọn của văn bản (Số ký hiệu nếu có + trích yếu chính)",
      "tom_tat_ngan": "Bản tóm tắt NGẮN (khoảng 4-6 dòng gạch đầu dòng súc tích): nêu rõ cơ quan ban hành, mục đích chính, yêu cầu/hành động cần làm, thời hạn (nếu có). Phù hợp để gửi nhanh qua Zalo hoặc báo cáo nhanh Lãnh đạo.",
      "tom_tat_dai": "Bản tóm tắt DÀI (chi tiết, mạch lạc, chia rõ các mục: 1. Thông tin chung; 2. Bối cảnh & Mục đích; 3. Các nội dung/nhiệm vụ trọng tâm; 4. Tổ chức thực hiện, trách nhiệm các đơn vị; 5. Thời hạn & Lưu ý quan trọng)."
    }
    Chỉ trả về duy nhất JSON hợp lệ, không thêm giải thích markdown.
    """
    contents.append(prompt)

    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=contents,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.2
        )
    )
    return json.loads(response.text)

def build_summary_docx(title: str, short_text: str, long_text: str, mode: str = "both") -> bytes:
    """Tạo file Word (.docx) hoàn toàn trong bộ nhớ (BytesIO) để tải về."""
    doc = Document()
    heading = doc.add_heading("BẢN TÓM TẮT VĂN BẢN", level=1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_title = doc.add_paragraph()
    r_title = p_title.add_run(f"Văn bản: {title}")
    r_title.bold = True
    r_title.font.size = Pt(12)

    p_time = doc.add_paragraph(f"Ngày tóm tắt: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    p_time.runs[0].italic = True

    if mode in ("short", "both"):
        doc.add_heading("1. Tóm tắt ngắn (Báo cáo nhanh)", level=2)
        for line in short_text.splitlines():
            if line.strip():
                doc.add_paragraph(line.strip())

    if mode in ("long", "both"):
        lbl = "2. Tóm tắt chi tiết" if mode == "both" else "1. Tóm tắt chi tiết"
        doc.add_heading(lbl, level=2)
        for line in long_text.splitlines():
            if line.strip():
                doc.add_paragraph(line.strip())

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()

def draft_document_with_gemini(
    doc_type: str,
    thoi_gian: str,
    dia_diem: str,
    noi_dung_chinh: str,
    deadline: str,
    extra_info: str = "",
    template_bytes: bytes = None,
    template_name: str = ""
) -> str:
    """AI soạn thảo văn bản hành chính theo mẫu (nếu có) hoặc theo chuẩn Nghị định 30/2020/NĐ-CP."""
    api_key = st.secrets.get("gemini", {}).get("api_key", "")
    if not api_key:
        st.error("⚠️ Chưa cấu hình [gemini] api_key trong Secrets.")
        return ""

    contents = []
    template_instruction = "Không có file mẫu đính kèm. Hãy soạn thảo đầy đủ thể thức văn bản hành chính Việt Nam theo Nghị định 30/2020/NĐ-CP (Quốc hiệu, Tiêu ngữ, Tên cơ quan: ĐẠI HỌC Y DƯỢC TP. HỒ CHÍ MINH / PHÒNG HÀNH CHÍNH TỔNG HỢP, Số ký hiệu dự thảo, Địa danh & ngày tháng, Tên loại văn bản, Nội dung, Nơi nhận, Chữ ký)."
    if template_bytes and template_name:
        if template_name.lower().endswith(".pdf"):
            doc = fitz.open(stream=template_bytes, filetype="pdf")
            for i in range(min(len(doc), 5)):
                pix = doc[i].get_pixmap(dpi=150)
                contents.append(types.Part.from_bytes(data=pix.tobytes("png"), mime_type="image/png"))
            template_instruction = "Hãy bám sát bố cục, văn phong, các mục và thể thức của FILE MẪU PDF đính kèm ở trên, thay thế và điền đầy đủ thông tin mới được cung cấp."
        elif template_name.lower().endswith(".docx"):
            tpl_text = extract_text_from_uploaded_doc(template_bytes, template_name)
            if tpl_text.strip():
                contents.append(f"NỘI DUNG FILE MẪU THAM KHẢO ({template_name}):\n{tpl_text}")
                template_instruction = "Hãy bám sát bố cục, văn phong, các mục và thể thức của FILE MẪU WORD ở trên, thay thế và điền đầy đủ thông tin mới được cung cấp."

    prompt = f"""
    Bạn là chuyên viên soạn thảo văn bản hành chính giàu kinh nghiệm tại Đại học Y Dược Thành phố Hồ Chí Minh (Phòng Hành chính Tổng hợp).
    Hãy soạn thảo hoàn chỉnh một văn bản loại: **{doc_type}**.

    THÔNG TIN ĐẦU VÀO:
    - Thời gian: {thoi_gian or '(Chưa ghi cụ thể)'}
    - Địa điểm: {dia_diem or '(Chưa ghi cụ thể)'}
    - Nội dung chính: {noi_dung_chinh}
    - Thời hạn (Deadline): {deadline or '(Chưa ghi cụ thể)'}
    - Ghi chú / Kính gửi / Nơi nhận bổ sung: {extra_info or '(Tự động đề xuất phù hợp)'}

    YÊU CẦU ĐỊNH DẠNG:
    {template_instruction}

    Chỉ trả về nội dung văn bản đã soạn thảo sạch sẽ, mạch lạc, sẵn sàng để copy hoặc xuất ra file Word (.docx). Không thêm lời chào hay giải thích bên ngoài.
    """
    contents.append(prompt)

    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=contents,
        config=types.GenerateContentConfig(temperature=0.3)
    )
    return response.text

def revise_draft_with_gemini(current_draft: str, user_feedback: str, doc_type: str) -> str:
    """AI chỉnh sửa bản thảo hiện tại dựa trên yêu cầu bổ sung của người dùng."""
    api_key = st.secrets.get("gemini", {}).get("api_key", "")
    if not api_key:
        st.error("⚠️ Chưa cấu hình [gemini] api_key trong Secrets.")
        return current_draft

    prompt = f"""
    Bạn là chuyên viên soạn thảo văn bản hành chính tại Đại học Y Dược Thành phố Hồ Chí Minh.
    Dưới đây là bản thảo **{doc_type}** hiện tại:
    ---
    {current_draft}
    ---
    YÊU CẦU CHỈNH SỬA CỦA NGƯỜI DÙNG:
    "{user_feedback}"

    Hãy cập nhật lại bản thảo theo đúng yêu cầu chỉnh sửa trên, giữ nguyên toàn bộ các phần đã ổn định và thể thức hành chính chuẩn. Chỉ trả về toàn bộ văn bản sau khi chỉnh sửa, không thêm giải thích bên ngoài.
    """
    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=prompt,
        config=types.GenerateContentConfig(temperature=0.25)
    )
    return response.text

def build_draft_docx(draft_text: str) -> bytes:
    """Xuất bản thảo văn bản AI ra file Word (.docx) trong bộ nhớ (BytesIO)."""
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(13)

    for line in draft_text.splitlines():
        clean_line = line.replace("**", "").strip()
        if not clean_line:
            doc.add_paragraph("")
            continue
        p = doc.add_paragraph(clean_line)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()

# ==============================================================================
# 4. GỬI EMAIL THÔNG BÁO (CHỈ DÙNG ĐỊA CHỈ PORTAL_URL)
# ==============================================================================
def send_system_email(to_emails: list, subject: str, body: str):
    valid_emails = [e.strip() for e in to_emails if e and "@" in e]
    if not valid_emails:
        return False, "Chưa có địa chỉ Email hợp lệ trong file Danh_sach_nhan_su_PHCTH.xlsx."
    try:
        cfg = st.secrets.get("email", {})
        if not cfg or "sender_email" not in cfg:
            return False, "Chưa cấu hình mục [email] trong Secrets."
        msg = MIMEMultipart()
        msg["From"] = cfg["sender_email"]
        msg["To"] = ", ".join(valid_emails)
        msg["Subject"] = subject
        msg.attach(MIMEText(body, "plain", "utf-8"))
        server = smtplib.SMTP(cfg["smtp_server"], int(cfg["smtp_port"]))
        server.starttls()
        server.login(cfg["sender_email"], cfg["sender_password"])
        server.send_message(msg)
        server.quit()
        return True, f"Từ {cfg['sender_email']} -> tới: {', '.join(valid_emails)}"
    except Exception as e:
        return False, f"Lỗi gửi SMTP: {e}"

# ==============================================================================
# 5. XÁC THỰC TRUY CẬP (DÙNG CHUNG MẬT KHẨU ADMIN / USER HIỆN CÓ)
# ==============================================================================
def check_vanban_auth(require_leader=False) -> bool:
    if st.session_state.get("admin_logged_in", False):
        return True

    if require_leader:
        st.warning("🔒 Khu vực này dành cho **Lãnh đạo Phòng (Admin)** phân công & phê duyệt.")
        pwd = st.text_input("Nhập mật khẩu Admin:", type="password", key="pwd_vb_leader")
        if st.button("Đăng nhập Admin", key="btn_vb_leader"):
            secret_adm = st.secrets.get("admin", {}).get("password", "")
            secret_ld = st.secrets.get("van_ban", {}).get("lanh_dao_password", "")
            if pwd and (pwd == secret_adm or (secret_ld and pwd == secret_ld)):
                st.session_state["admin_logged_in"] = True
                st.rerun()
            else:
                st.error("Mật khẩu Admin không chính xác!")
        return False
    else:
        if st.session_state.get("user_logged_in", False):
            return True
        st.warning("🔒 Vui lòng nhập mật khẩu **User** để truy cập phân hệ Công văn.")
        pwd = st.text_input("Nhập mật khẩu User:", type="password", key="pwd_vb_cv")
        if st.button("Xác nhận truy cập", key="btn_vb_cv"):
            secret_usr = st.secrets.get("user", {}).get("password", "")
            secret_adm = st.secrets.get("admin", {}).get("password", "")
            secret_cv = st.secrets.get("van_ban", {}).get("chuyen_vien_password", "")
            if pwd and pwd == secret_adm:
                st.session_state["admin_logged_in"] = True
                st.rerun()
            elif pwd and (pwd == secret_usr or (secret_cv and pwd == secret_cv)):
                st.session_state["user_logged_in"] = True
                st.rerun()
            else:
                st.error("Mật khẩu không chính xác!")
        return False

def render_delete_with_confirm(
    unique_key: str,
    label_item: str,
    on_confirm_delete,
    btn_label: str = "🗑️ Xóa",
):
    """Hiển thị nút xóa kèm bước hỏi xác nhận lại trước khi thực thi."""
    state_key = f"confirm_del_{unique_key}"
    if not st.session_state.get(state_key, False):
        if st.button(btn_label, key=f"btn_ask_{unique_key}"):
            st.session_state[state_key] = True
            st.rerun()
    else:
        st.warning(f"⚠️ Bạn có chắc chắn muốn xóa **{label_item}** không? Hành động này không thể hoàn tác.")
        col_y, col_n = st.columns(2)
        with col_y:
            if st.button("✅ Chắc chắn xóa", key=f"btn_yes_{unique_key}", type="primary"):
                on_confirm_delete()
                st.session_state.pop(state_key, None)
                st.rerun()
        with col_n:
            if st.button("❌ Hủy", key=f"btn_no_{unique_key}"):
                st.session_state.pop(state_key, None)
                st.rerun()

# ==============================================================================
# 6. NẠP DỮ LIỆU & CHỌN PHÂN HỆ (MENU CON XỔ DƯỚI KHI BẤM)
# ==============================================================================
df_staff = load_staff_directory()
uploader_names, leader_names_from_excel = sort_staff_priority(df_staff)
leader_names = leader_names_from_excel if leader_names_from_excel else ["Trưởng phòng P.HCTH", "Phó Trưởng phòng P.HCTH"]

email_col = next((c for c in df_staff.columns if "email" in c.lower()), None)
staff_email_map = dict(zip(df_staff["Họ và tên"], df_staff[email_col])) if email_col else {}

if "cv_main_mode" not in st.session_state:
    st.session_state["cv_main_mode"] = "📥 Công văn đến"

if st.sidebar.button(
    "📥 Công văn đến",
    key="btn_mode_cv_den",
    use_container_width=True,
    type="primary" if st.session_state["cv_main_mode"] == "📥 Công văn đến" else "secondary",
):
    st.session_state["cv_main_mode"] = "📥 Công văn đến"
    st.rerun()

df_cv = pd.DataFrame()
pending_assign_df_global = pd.DataFrame()
num_wait_assign = num_wait_approve = num_cv_working = 0
menu_cv = None

if st.session_state["cv_main_mode"] == "📥 Công văn đến":
    df_cv = sort_cv_newest_first(read_congvan_excel())

    def get_pending_assign_df(df_in: pd.DataFrame) -> pd.DataFrame:
        if df_in.empty:
            return pd.DataFrame()
        cond_hc = df_in.apply(
            lambda r: has_hc_or_hcth(r.get("Đầu mối BGH phê duyệt", "")) or has_hc_or_hcth(r.get("Đơn vị phối hợp / Nhận biết", "")),
            axis=1
        )
        return df_in[cond_hc & (df_in["Chuyên viên chủ trì"] == "")].copy()

    pending_assign_df_global = get_pending_assign_df(df_cv)
    num_wait_assign = len(pending_assign_df_global)

    num_wait_approve = len(df_cv[
        (df_cv["Trạng thái xử lý"] == "Chờ Lãnh đạo duyệt")
    ]) if not df_cv.empty else 0

    num_cv_working = len(df_cv[
        (df_cv["Trạng thái xử lý"].isin(["Chờ chuyên viên nhận", "Đã nhận thông tin", "Đang xử lý", "Yêu cầu chỉnh sửa lại"]))
    ]) if not df_cv.empty else 0

    total_ld_badge = num_wait_assign + num_wait_approve
    lbl_lanh_dao = f"Lãnh đạo điều hành 🔴 {total_ld_badge}" if total_ld_badge > 0 else "Lãnh đạo điều hành"
    lbl_chuyen_vien = f"Tiến độ & Báo cáo CV 🟡 {num_cv_working}" if num_cv_working > 0 else "Tiến độ & Báo cáo CV"

    menu_cv = st.sidebar.radio(
        "Chức năng Công văn đến",
        ["📥 Tiếp nhận & AI đọc CV", lbl_lanh_dao, lbl_chuyen_vien, "📊 Tra cứu & Thống kê"],
        label_visibility="collapsed",
        key="menu_cv_den"
    )

if st.sidebar.button(
    "📤 Công văn đi (Soạn & Duyệt)",
    key="btn_mode_cv_di",
    use_container_width=True,
    type="primary" if st.session_state["cv_main_mode"] == "📤 Công văn đi (Soạn & Duyệt)" else "secondary",
):
    st.session_state["cv_main_mode"] = "📤 Công văn đi (Soạn & Duyệt)"
    st.rerun()

df_cv_di = pd.DataFrame()
num_di_wait_approve = num_di_in_progress = 0
lbl_di_1 = lbl_di_2 = lbl_di_3 = lbl_di_4 = ""
menu_cv_di = None

if st.session_state["cv_main_mode"] == "📤 Công văn đi (Soạn & Duyệt)":
    df_cv_di = sort_cv_di_newest_first(read_cv_di_excel())

    num_di_wait_approve = len(df_cv_di[df_cv_di["Trạng thái xử lý"] == "Chờ Lãnh đạo xét duyệt"]) if not df_cv_di.empty else 0
    num_di_in_progress = len(df_cv_di[
        ~df_cv_di["Trạng thái xử lý"].isin(["Đã hoàn thành / Ban hành", "Chờ Lãnh đạo xét duyệt"])
    ]) if not df_cv_di.empty else 0

    lbl_di_1 = f"👔 Lãnh đạo giao & Duyệt 🔴 {num_di_wait_approve}" if num_di_wait_approve > 0 else "👔 Lãnh đạo giao & Duyệt"
    lbl_di_2 = f"✍️ Chuyên viên soạn & Trình 🟡 {num_di_in_progress}" if num_di_in_progress > 0 else "✍️ Chuyên viên soạn & Trình"
    lbl_di_3 = "📋 Sổ theo dõi CV đi"
    lbl_di_4 = "🗄️ Lưu văn bản đi"

    menu_cv_di = st.sidebar.radio(
        "Chức năng Công văn đi",
        [lbl_di_1, lbl_di_2, lbl_di_3, lbl_di_4],
        label_visibility="collapsed",
        key="menu_cv_di"
    )

if st.sidebar.button(
    "📄 Tóm tắt văn bản (AI)",
    key="btn_mode_sum_ai",
    use_container_width=True,
    type="primary" if st.session_state["cv_main_mode"] == "📄 Tóm tắt văn bản (AI)" else "secondary",
):
    st.session_state["cv_main_mode"] = "📄 Tóm tắt văn bản (AI)"
    st.rerun()

cv_mode = st.session_state["cv_main_mode"]
st.sidebar.markdown("---")

# ##############################################################################
# PHÂN HỆ A: CÔNG VĂN ĐẾN
# ##############################################################################
if cv_mode == "📥 Công văn đến":
    if st.sidebar.button("🔄 Làm mới danh sách nhân sự", key="btn_refresh_staff_den"):
        st.cache_data.clear()
        st.rerun()

    if menu_cv == "📥 Tiếp nhận & AI đọc CV":
        if not check_vanban_auth(require_leader=False):
            st.stop()

        st.markdown('<div class="table-title">📥 Tải lên Công văn đến (PDF) — AI tự động nhận diện bút phê BGH & hạn xử lý</div>', unsafe_allow_html=True)

        uploaded_pdf = st.file_uploader("Chọn file PDF công văn đến (đã có dấu đến và bút phê BGH):", type=["pdf"])
        att_files = st.file_uploader(
            "📎 File gửi kèm / Phụ lục (tùy chọn — hỗ trợ .zip, .rar, .pdf, .docx, .xlsx...):",
            type=["pdf", "doc", "docx", "xls", "xlsx", "ppt", "pptx", "zip", "rar", "7z", "jpg", "jpeg", "png"],
            accept_multiple_files=True,
            key="cv_den_attachments"
        )
        if uploaded_pdf is not None:
            file_bytes = uploaded_pdf.getvalue()
            file_key = f"ai_parsed_{uploaded_pdf.name}_{len(file_bytes)}"

            if file_key not in st.session_state:
                with st.spinner("🤖 AI Vision đang đọc dấu công văn đến, bút phê viết tay của BGH và thời hạn báo cáo..."):
                    parsed = analyze_pdf_with_gemini(file_bytes)
                    st.session_state[file_key] = parsed

            ai_data = st.session_state.get(file_key, {})
            if ai_data:
                st.success("✅ AI đã đọc xong nội dung công văn! Vui lòng kiểm tra nhanh các thông tin bên dưới trước khi lưu:")

            with st.form("form_save_congvan", clear_on_submit=True):
                c1, c2, c3 = st.columns(3)
                with c1:
                    in_so_den = st.text_input("Số đến:", value=clean_text(ai_data.get("so_den", "")))
                    in_so_ky_hieu = st.text_input("Số ký hiệu văn bản:", value=clean_text(ai_data.get("so_ky_hieu", "")))
                    in_han_cv = st.text_input("Hạn hoàn thành theo CV (DD/MM/YYYY):", value=clean_text(ai_data.get("han_hoan_thanh", "")), placeholder="Để trống nếu không có hạn ngày")
                with c2:
                    in_ngay_den = st.text_input("Ngày đến (DD/MM/YYYY):", value=clean_text(ai_data.get("ngay_den", datetime.now().strftime("%d/%m/%Y"))))
                    in_co_quan = st.text_input("Cơ quan ban hành:", value=clean_text(ai_data.get("co_quan_ban_hanh", "")))
                with c3:
                    in_dau_moi = st.text_input("Đầu mối BGH phê duyệt:", value=clean_text(ai_data.get("dau_moi_bgh", "P.HCTH (đầu mối)")))
                    in_don_vi_phoi_hop = st.text_input(
                        "Đơn vị khác (phối hợp / nhận biết):",
                        value=clean_text(ai_data.get("don_vi_phoi_hop", "")),
                        placeholder="Ghi HC / HCTH nếu BGH phê phối hợp..."
                    )

                in_trich_yeu = st.text_area("Trích yếu nội dung công văn:", value=clean_text(ai_data.get("trich_yeu", "")), height=70)

                loai_options = [
                    "Lập Kế hoạch / Tổ chức",
                    "Lập Báo cáo tổng hợp",
                    "Ký xác nhận / Tiếp nhận tài liệu",
                    "Gửi đơn vị để biết / Lưu"
                ]
                ai_loai = clean_text(ai_data.get("phan_loai_yeu_cau", ""))
                default_loai_idx = loai_options.index(ai_loai) if ai_loai in loai_options else 0

                c_act1, c_act2 = st.columns([1.2, 1.8])
                with c_act1:
                    in_phan_loai = st.selectbox("Phân loại hành động:", loai_options, index=default_loai_idx)
                    in_nguoi_tai = st.selectbox("Chuyên viên tiếp nhận tải lên:", uploader_names, index=0)
                with c_act2:
                    in_noi_dung_lam = st.text_area(
                        "Nội dung cụ thể phải thực hiện (kế hoạch, báo cáo hay xác nhận...):",
                        value=clean_text(ai_data.get("noi_dung_can_lam", "")),
                        height=105
                    )

                # Kiểm tra trùng trước khi bấm lưu (theo Số đến hoặc Số ký hiệu)
                df_check_dup_den = read_congvan_excel()
                dup_den_msgs = []
                if not df_check_dup_den.empty:
                    _sd_in = norm_name(in_so_den)
                    _skh_in = norm_name(in_so_ky_hieu)
                    if _sd_in and (df_check_dup_den["Số đến"].apply(norm_name) == _sd_in).any():
                        dup_den_msgs.append(f"Số đến `{in_so_den.strip()}`")
                    if _skh_in and (df_check_dup_den["Số ký hiệu"].apply(norm_name) == _skh_in).any():
                        dup_den_msgs.append(f"Số ký hiệu `{in_so_ky_hieu.strip()}`")
                if dup_den_msgs:
                    st.warning(f"⚠️ **CẢNH BÁO TRÙNG:** Hệ thống đã có công văn đến trùng {' và '.join(dup_den_msgs)}! Nếu vẫn muốn lưu thêm bản mới, hãy tích chọn ô xác nhận bên dưới.")
                confirm_dup_den = st.checkbox("Tôi xác nhận vẫn muốn lưu (bỏ qua cảnh báo trùng)", key="chk_confirm_dup_den") if dup_den_msgs else True

                submitted_cv = st.form_submit_button("💾 Lưu Công văn lên hệ thống", type="primary")

                if submitted_cv:
                    if not in_trich_yeu.strip():
                        st.error("Vui lòng nhập Trích yếu nội dung công văn.")
                    elif dup_den_msgs and not confirm_dup_den:
                        st.error("⚠️ Vui lòng kiểm tra lại công văn bị trùng hoặc tích vào ô xác nhận vẫn muốn lưu trước khi bấm Lưu!")
                    else:
                        with st.spinner("Đang lưu file PDF gốc và ghi dữ liệu lên OneDrive..."):
                            df_cur = read_congvan_excel()
                            valid_ids = pd.to_numeric(df_cur["ID"], errors="coerce").dropna()
                            next_id = int(valid_ids.max() + 1) if not valid_ids.empty else 1

                            safe_so_den = re.sub(r"[^a-zA-Z0-9_-]", "", in_so_den) or str(next_id)
                            stored_pdf_name = f"CV_{safe_so_den}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
                            upload_file_to_onedrive(file_bytes, PDF_FOLDER_PATH, stored_pdf_name, "application/pdf")
                            stored_att_names = []
                            if att_files:
                                ts_att = datetime.now().strftime('%Y%m%d_%H%M%S')
                                for idx, f_att in enumerate(att_files, 1):
                                    safe_att_name = re.sub(r"[^a-zA-Z0-9._-]", "_", f_att.name)
                                    stored_att_name = f"CV_{safe_so_den}_DK{idx}_{ts_att}_{safe_att_name}"
                                    att_mime = f_att.type or "application/octet-stream"
                                    upload_file_to_onedrive(f_att.getvalue(), PDF_FOLDER_PATH, stored_att_name, att_mime)
                                    stored_att_names.append(stored_att_name)
                            stored_att_str = " || ".join(stored_att_names)
                            is_hcth_involved = has_hc_or_hcth(in_dau_moi) or has_hc_or_hcth(in_don_vi_phoi_hop)
                            init_status = "Chờ Lãnh đạo phòng phân công" if is_hcth_involved else "Chuyển đơn vị khác chủ trì"

                            new_record = {
                                "ID": str(next_id),
                                "Số đến": in_so_den.strip(),
                                "Ngày đến": in_ngay_den.strip(),
                                "Số ký hiệu": in_so_ky_hieu.strip(),
                                "Cơ quan ban hành": in_co_quan.strip(),
                                "Trích yếu nội dung": in_trich_yeu.strip(),
                                "Đầu mối BGH phê duyệt": in_dau_moi.strip(),
                                "Đơn vị phối hợp / Nhận biết": in_don_vi_phoi_hop.strip(),
                                "Phân loại yêu cầu": in_phan_loai,
                                "Nội dung cần thực hiện": in_noi_dung_lam.strip(),
                                "Hạn hoàn thành CV": in_han_cv.strip(),
                                "Hạn nội bộ phòng": "",
                                "Lãnh đạo phân công": "",
                                "Chuyên viên chủ trì": "",
                                "Chuyên viên phối hợp": "",
                                "Email chuyên viên": "",
                                "Trạng thái xử lý": init_status,
                                "Ghi chú tiến độ": "",
                                "File sản phẩm CV": "",
                                "File sản phẩm CV": "",
                                "File đính kèm": stored_att_str,
                                "Ý kiến duyệt của Lãnh đạo": "",
                                "Tên file PDF": stored_pdf_name,
                                "Người tải lên": in_nguoi_tai,
                                "Thời gian cập nhật": datetime.now().strftime("%d/%m/%Y %H:%M")
                            }

                            df_updated = pd.concat([df_cur, pd.DataFrame([new_record])], ignore_index=True)
                            if save_congvan_excel(df_updated):
                                st.session_state.pop(file_key, None)
                                if is_hcth_involved:
                                    st.success(f"🎉 Đã lưu công văn đến số {in_so_den} thành công! Chuyển sang tab 'Lãnh đạo điều hành' để giao chuyên viên.")
                                else:
                                    st.info(f"ℹ️ Đã lưu công văn đến số {in_so_den} (Đầu mối: {in_dau_moi or 'Đơn vị khác'}, không có HC/HCTH nên tạm lưu ở mục 'Tra cứu & Thống kê').")

    elif menu_cv.startswith("Lãnh đạo điều hành"):
        if not check_vanban_auth(require_leader=True):
            st.stop()

        if "ld_action_banner" in st.session_state:
            b_info = st.session_state.pop("ld_action_banner")
            st.success(b_info["title"])
            if b_info.get("mail_ok"):
                st.success(f"📧 {b_info['mail_msg']}")
            elif b_info.get("mail_msg"):
                st.warning(f"⚠️ {b_info['mail_msg']}")
            if b_info.get("zalo_msg"):
                st.info("📋 **Tin nhắn mẫu để Lãnh đạo copy dán ngay vào nhóm Zalo Phòng HCTH:**")
                st.code(b_info["zalo_msg"], language="text")

        assigned_not_done_df = df_cv[
            (df_cv["Chuyên viên chủ trì"] != "") &
            (df_cv["Trạng thái xử lý"] != "Đã hoàn thành")
        ].copy() if not df_cv.empty else pd.DataFrame()

        sub_ld_1, sub_ld_2, sub_ld_3 = st.tabs([
            f"📌 Phân công công văn mới ({num_wait_assign})",
            f"✅ Duyệt báo cáo & sản phẩm CV nộp ({num_wait_approve})",
            f"🔄 Phân công lại / Thu hồi ({len(assigned_not_done_df)})"
        ])

        with sub_ld_1:
            st.markdown('<div class="table-title">👔 Phân công Chuyên viên phụ trách công văn đến (Mới nhất trên cùng)</div>', unsafe_allow_html=True)
            pending_assign_df = pending_assign_df_global

            if pending_assign_df.empty:
                st.success("🎉 Tất cả công văn có liên quan HC/HCTH đều đã được phân công chuyên viên!")
            else:
                for idx, row in pending_assign_df.iterrows():
                    cv_id = row["ID"]
                    dau_moi_txt = row.get("Đầu mối BGH phê duyệt", "") or "Chưa ghi"
                    phoi_hop_txt = row.get("Đơn vị phối hợp / Nhận biết", "")
                    with st.container(border=True):
                        top_c1, top_c2 = st.columns([3, 1])
                        with top_c1:
                            st.markdown(f"#### 📄 Số đến: `{row['Số đến']}` | Ký hiệu: `{row['Số ký hiệu']}` ({row['Cơ quan ban hành']})")
                            st.markdown(
                                f"**🏛️ Đầu mối BGH phê:** :blue[**{dau_moi_txt}**]"
                                + (f" | **Đơn vị khác (phối hợp):** :green[**{phoi_hop_txt}**]" if phoi_hop_txt else "")
                            )
                            st.markdown(f"**Trích yếu:** {row['Trích yếu nội dung']}")
                            st.markdown(f"**Phân loại:** `{row['Phân loại yêu cầu']}` | **Hạn theo CV:** `{row['Hạn hoàn thành CV'] or 'Không ấn định ngày'}`")
                            st.markdown(f"**Yêu cầu thực hiện:** {row['Nội dung cần thực hiện']}")
                        with top_c2:
                            pdf_name = row.get("Tên file PDF", "")
                            if pdf_name:
                                if st.button("📥 Lấy file PDF gốc", key=f"prep_dl_ld_{cv_id}"):
                                    pdf_data = download_file_from_onedrive(PDF_FOLDER_PATH, pdf_name)
                                    if pdf_data:
                                        st.session_state[f"pdf_ready_{cv_id}"] = pdf_data
                                if f"pdf_ready_{cv_id}" in st.session_state:
                                    st.download_button(
                                        "⬇️ Tải PDF gốc",
                                        data=st.session_state[f"pdf_ready_{cv_id}"],
                                        file_name=pdf_name,
                                        mime="application/pdf",
                                        key=f"dl_ld_{cv_id}",
                                        type="primary",
                                    )

                        st.markdown("---")
                        ac1, ac2, ac3, ac4 = st.columns([1.2, 1.3, 1.3, 1.2])
                        with ac1:
                            sel_leader = st.selectbox("Lãnh đạo giao việc:", leader_names, key=f"ld_name_{cv_id}")
                        with ac2:
                            sel_main_cv = st.selectbox("Chuyên viên chủ trì:", uploader_names, key=f"ld_main_cv_{cv_id}")
                        with ac3:
                            coop_options = [s for s in uploader_names if s != sel_main_cv]
                            sel_coop_cv = st.multiselect("Chuyên viên phối hợp:", coop_options, key=f"ld_coop_cv_{cv_id}")
                        with ac4:
                            in_han_noi_bo = st.text_input(
                                "Hạn nội bộ phòng:",
                                value=row["Hạn hoàn thành CV"],
                                placeholder="DD/MM/YYYY",
                                key=f"ld_han_{cv_id}"
                            )

                        col_btn_assign, col_btn_del = st.columns([1.4, 1])
                        with col_btn_assign:
                            do_assign = st.button("🚀 Xác nhận Phân công & Gửi Email", type="primary", key=f"btn_assign_{cv_id}")
                        with col_btn_del:
                            confirm_del_key = f"confirm_del_cvden_ld_{cv_id}"
                            if not st.session_state.get(confirm_del_key, False):
                                if st.button("🗑️ Xóa công văn này", key=f"ask_del_cvden_ld_{cv_id}"):
                                    st.session_state[confirm_del_key] = True
                                    st.rerun()

                        if st.session_state.get(confirm_del_key, False):
                            st.warning(f"⚠️ Bạn có chắc chắn muốn xóa **Công văn đến số {row['Số đến']} ({row['Số ký hiệu']})** không? Hành động này không thể hoàn tác.")
                            cy, cn = st.columns(2)
                            with cy:
                                if st.button("✅ Chắc chắn xóa", key=f"yes_del_cvden_ld_{cv_id}", type="primary"):
                                    df_cur = read_congvan_excel()
                                    df_new = df_cur[df_cur["ID"].astype(str).str.strip() != str(cv_id)].copy()
                                    if save_congvan_excel(df_new):
                                        st.session_state.pop(confirm_del_key, None)
                                        st.session_state["ld_action_banner"] = {
                                            "title": f"🗑️ Đã xóa Công văn đến số {row['Số đến']} ({row['Số ký hiệu']})."
                                        }
                                        st.rerun()
                            with cn:
                                if st.button("❌ Hủy", key=f"no_del_cvden_ld_{cv_id}"):
                                    st.session_state.pop(confirm_del_key, None)
                                    st.rerun()

                        if do_assign:
                            with st.spinner("Đang lưu phân công và gửi email thông báo..."):
                                df_cur = read_congvan_excel()
                                match_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(cv_id)].tolist()
                                if match_idx:
                                    r_i = match_idx[0]
                                    main_email = staff_email_map.get(sel_main_cv, "")
                                    coop_emails = [staff_email_map.get(c, "") for c in sel_coop_cv if staff_email_map.get(c, "")]
                                    all_emails = [e for e in [main_email] + coop_emails if e]
                                    coop_str = ", ".join(sel_coop_cv)

                                    df_cur.at[r_i, "Lãnh đạo phân công"] = sel_leader
                                    df_cur.at[r_i, "Chuyên viên chủ trì"] = sel_main_cv
                                    df_cur.at[r_i, "Chuyên viên phối hợp"] = coop_str
                                    df_cur.at[r_i, "Email chuyên viên"] = ", ".join(all_emails)
                                    df_cur.at[r_i, "Hạn nội bộ phòng"] = in_han_noi_bo.strip()
                                    df_cur.at[r_i, "Trạng thái xử lý"] = "Chờ chuyên viên nhận"
                                    df_cur.at[r_i, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")

                                    if save_congvan_excel(df_cur):
                                        subj = f"📄 [P.HCTH - CÔNG VĂN ĐẾN SỐ {row['Số đến']}] {row['Trích yếu nội dung'][:80]}"
                                        body = f"""Kính gửi Anh/Chị {sel_main_cv},

Lãnh đạo Phòng Hành chính Tổng hợp ({sel_leader}) vừa phân công Anh/Chị xử lý công văn đến sau:
- Số đến: {row['Số đến']} (Ngày đến: {row['Ngày đến']})
- Số ký hiệu: {row['Số ký hiệu']} - Cơ quan ban hành: {row['Cơ quan ban hành']}
- Đầu mối BGH phê duyệt: {dau_moi_txt} {f'(Phối hợp: {phoi_hop_txt})' if phoi_hop_txt else ''}
- Trích yếu: {row['Trích yếu nội dung']}
- Yêu cầu thực hiện ({row['Phân loại yêu cầu']}): {row['Nội dung cần thực hiện']}
- Thời hạn hoàn thành nội bộ: {in_han_noi_bo.strip() or row['Hạn hoàn thành CV'] or 'Theo quy định'}
- Chuyên viên phối hợp: {coop_str or 'Không'}

Đề nghị Anh/Chị truy cập hệ thống tại địa chỉ: {PORTAL_URL} (chọn mục Công văn -> Tiến độ & Báo cáo CV) để tải file PDF gốc, bấm xác nhận đã nhận việc và gửi sản phẩm/báo cáo kết quả lên hệ thống.

Trân trọng.
"""
                                        mail_ok, mail_msg = send_system_email(all_emails, subj, body)
                                        zalo_msg = (
                                            f"📌 PHÂN CÔNG XỬ LÝ CÔNG VĂN ĐẾN (Số đến: {row['Số đến']} - {row['Số ký hiệu']})\n"
                                            f"- Nội dung: {row['Trích yếu nội dung']}\n"
                                            f"- Yêu cầu: {row['Phân loại yêu cầu']} — {row['Nội dung cần thực hiện']}\n"
                                            f"- Chủ trì: {sel_main_cv}" + (f" | Phối hợp: {coop_str}" if coop_str else "") + "\n"
                                            f"- Thời hạn hoàn thành: {in_han_noi_bo.strip() or row['Hạn hoàn thành CV'] or 'Theo quy định'}\n"
                                            f"👉 Đề nghị chuyên viên vào xác nhận và nộp báo cáo tại: {PORTAL_URL}"
                                        )
                                        st.session_state["ld_action_banner"] = {
                                            "title": f"✅ Đã phân công công văn số {row['Số đến']} cho {sel_main_cv}!",
                                            "mail_ok": mail_ok,
                                            "mail_msg": mail_msg,
                                            "zalo_msg": zalo_msg
                                        }
                                        st.rerun()

        with sub_ld_2:
            st.markdown('<div class="table-title">📑 Danh sách Báo cáo / Kế hoạch / Dự thảo Chuyên viên đã nộp chờ duyệt (Mới nhất trên cùng)</div>', unsafe_allow_html=True)
            wait_approve_df = df_cv[df_cv["Trạng thái xử lý"] == "Chờ Lãnh đạo duyệt"].copy() if not df_cv.empty else pd.DataFrame()

            if wait_approve_df.empty:
                st.info("Hiện chưa có báo cáo hay dự thảo văn bản nào đang chờ phê duyệt.")
            else:
                for idx, row in wait_approve_df.iterrows():
                    cv_id = row["ID"]
                    with st.container(border=True):
                        c1, c2 = st.columns([2.2, 1.5])
                        with c1:
                            st.markdown(f"#### 📄 Số đến `{row['Số đến']}` | `{row['Số ký hiệu']}` — Chủ trì: `{row['Chuyên viên chủ trì']}`")
                            st.write(f"**Trích yếu CV:** {row['Trích yếu nội dung']}")
                            st.write(f"**Nội dung báo cáo của chuyên viên:** {row.get('Ghi chú tiến độ', '(Không có ghi chú)')}")
                            st.caption(f"Thời gian chuyên viên nộp: {row.get('Thời gian cập nhật', '')}")

                            b_col1, b_col2 = st.columns(2)
                            with b_col1:
                                prod_file = row.get("File sản phẩm CV", "")
                                if prod_file:
                                    prod_bytes = download_file_from_onedrive(PRODUCT_FOLDER_PATH, prod_file)
                                    if prod_bytes:
                                        st.download_button(
                                            f"📥 Tải sản phẩm CV nộp ({prod_file})",
                                            data=prod_bytes,
                                            file_name=prod_file,
                                            key=f"dl_prod_ld_{cv_id}",
                                            type="primary"
                                        )
                                else:
                                    st.caption("⚠️ Chuyên viên báo cáo trực tiếp, không đính kèm file.")
                            with b_col2:
                                pdf_name = row.get("Tên file PDF", "")
                                if pdf_name:
                                    pdf_bytes = download_file_from_onedrive(PDF_FOLDER_PATH, pdf_name)
                                    if pdf_bytes:
                                        st.download_button("📄 Xem lại CV gốc (PDF)", data=pdf_bytes, file_name=pdf_name, key=f"dl_orig_ld_{cv_id}")

                        with c2:
                            st.markdown("**Quyết định phê duyệt của Lãnh đạo:**")
                            decision = st.radio(
                                "Kết quả duyệt:",
                                ["✅ Phê duyệt / Hoàn thành", "🔄 Yêu cầu chỉnh sửa lại"],
                                key=f"dec_ld_{cv_id}",
                                label_visibility="collapsed"
                            )
                            ld_comment = st.text_area(
                                "Ý kiến chỉ đạo / Góp ý chỉnh sửa:",
                                value=row.get("Ý kiến duyệt của Lãnh đạo", ""),
                                placeholder="VD: Thống nhất dự thảo, trình ký BGH; hoặc Cần bổ sung thêm số liệu mục 2...",
                                height=85,
                                key=f"cmt_ld_{cv_id}"
                            )
                            if st.button("📩 Lưu kết quả duyệt & Báo CV", type="primary", key=f"btn_app_ld_{cv_id}"):
                                with st.spinner("Đang lưu kết quả phê duyệt và gửi thông báo..."):
                                    df_cur = read_congvan_excel()
                                    m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(cv_id)].tolist()
                                    if m_idx:
                                        ri = m_idx[0]
                                        new_status = "Đã hoàn thành" if "Phê duyệt" in decision else "Yêu cầu chỉnh sửa lại"
                                        df_cur.at[ri, "Trạng thái xử lý"] = new_status
                                        df_cur.at[ri, "Ý kiến duyệt của Lãnh đạo"] = ld_comment.strip()
                                        df_cur.at[ri, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")

                                        if save_congvan_excel(df_cur):
                                            cv_emails = [e.strip() for e in row.get("Email chuyên viên", "").split(",") if "@" in e]
                                            if not cv_emails:
                                                fallback_e = staff_email_map.get(row["Chuyên viên chủ trì"], "")
                                                if fallback_e:
                                                    cv_emails = [fallback_e]

                                            subj = f"{'✅ [ĐÃ PHÊ DUYỆT]' if new_status == 'Đã hoàn thành' else '🔄 [YÊU CẦU CHỈNH SỬA]'} CV số {row['Số đến']} - {row['Trích yếu nội dung'][:60]}"
                                            body = f"""Kính gửi Anh/Chị {row['Chuyên viên chủ trì']},

Lãnh đạo Phòng Hành chính Tổng hợp ({row.get('Lãnh đạo phân công', 'Lãnh đạo phòng')}) đã xem xét kết quả xử lý công văn số {row['Số đến']} ({row['Số ký hiệu']}):
- Kết quả: {new_status}
- Ý kiến chỉ đạo / góp ý: {ld_comment.strip() or 'Thống nhất nội dung báo cáo.'}

Anh/Chị xem chi tiết trên hệ thống tại: {PORTAL_URL}

Trân trọng.
"""
                                            mail_ok, mail_msg = send_system_email(cv_emails, subj, body)
                                            zalo_msg = (
                                                f"{'✅ PHÊ DUYỆT KẾT QUẢ' if new_status == 'Đã hoàn thành' else '🔄 YÊU CẦU CHỈNH SỬA'} CÔNG VĂN SỐ {row['Số đến']}\n"
                                                f"- Chuyên viên thực hiện: {row['Chuyên viên chủ trì']}\n"
                                                f"- Ý kiến Lãnh đạo: {ld_comment.strip() or 'Thống nhất hoàn thành.'}\n"
                                                f"👉 Chi tiết tại: {PORTAL_URL}"
                                            )
                                            st.session_state["ld_action_banner"] = {
                                                "title": f"✅ Đã cập nhật trạng thái '{new_status}' cho công văn số {row['Số đến']}!",
                                                "mail_ok": mail_ok,
                                                "mail_msg": mail_msg,
                                                "zalo_msg": zalo_msg
                                            }
                                            st.rerun()
        with sub_ld_3:
            st.markdown('<div class="table-title">🔄 Thu hồi & Phân công lại các công văn đã giao (chưa hoàn thành)</div>', unsafe_allow_html=True)
            if assigned_not_done_df.empty:
                st.info("Hiện không có công văn nào đang xử lý cần thu hồi / phân công lại.")
            else:
                for idx, row in assigned_not_done_df.iterrows():
                    cv_id = row["ID"]
                    with st.container(border=True):
                        c_r1, c_r2 = st.columns([2.2, 1.3])
                        with c_r1:
                            st.markdown(f"**📄 Số đến `{row['Số đến']}`** | `{row['Số ký hiệu']}` — *{row['Cơ quan ban hành']}*")
                            st.write(f"**Trích yếu:** {row['Trích yếu nội dung']}")
                            st.caption(
                                f"Đang giao cho: **{row['Chuyên viên chủ trì']}**"
                                + (f" | Phối hợp: {row['Chuyên viên phối hợp']}" if row.get("Chuyên viên phối hợp") else "")
                                + f" | Trạng thái: `{row['Trạng thái xử lý']}`"
                            )
                        with c_r2:
                            with st.popover("↩️ Thu hồi về Chờ phân công", use_container_width=True):
                                st.warning(f"Thu hồi **Số đến {row['Số đến']}** khỏi **{row['Chuyên viên chủ trì']}** để phân công lại?")
                                if st.button("✅ Xác nhận thu hồi", key=f"btn_unassign_{cv_id}", type="primary", use_container_width=True):
                                    with st.spinner("Đang thu hồi..."):
                                        df_cur = read_congvan_excel()
                                        m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(cv_id)].tolist()
                                        if m_idx:
                                            ri = m_idx[0]
                                            df_cur.at[ri, "Chuyên viên chủ trì"] = ""
                                            df_cur.at[ri, "Chuyên viên phối hợp"] = ""
                                            df_cur.at[ri, "Email chuyên viên"] = ""
                                            df_cur.at[ri, "Hạn nội bộ phòng"] = ""
                                            df_cur.at[ri, "Trạng thái xử lý"] = "Chờ Lãnh đạo phòng phân công"
                                            df_cur.at[ri, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                                            if save_congvan_excel(df_cur):
                                                st.session_state["ld_action_banner"] = {
                                                    "title": f"↩️ Đã thu hồi công văn số {row['Số đến']} về tab 'Phân công công văn mới'!"
                                                }
                                                st.rerun()
    elif menu_cv.startswith("Tiến độ & Báo cáo CV"):
        if not check_vanban_auth(require_leader=False):
            st.stop()

        st.markdown('<div class="table-title">⚡ Xác nhận tiếp nhận & Nộp sản phẩm xử lý Công văn đến (Mới nhất trên cùng)</div>', unsafe_allow_html=True)

        if "cv_prog_msg" in st.session_state:
            st.success(st.session_state.pop("cv_prog_msg"))

        if df_cv.empty:
            st.info("Chưa có dữ liệu công văn.")
        else:
            f1, f2 = st.columns([1.5, 1.5])
            with f1:
                filter_cv_person = st.selectbox("Lọc theo Chuyên viên phụ trách:", ["Tất cả chuyên viên"] + uploader_names)
            with f2:
                filter_status = st.selectbox(
                    "Lọc theo Trạng thái:",
                    [
                        "Cần xử lý (Chưa duyệt xong)",
                        "Tất cả trạng thái",
                        "Chờ chuyên viên nhận",
                        "Đã nhận thông tin",
                        "Đang xử lý",
                        "Yêu cầu chỉnh sửa lại",
                        "Chờ Lãnh đạo duyệt",
                        "Đã hoàn thành"
                    ]
                )

            df_view = df_cv[df_cv["Chuyên viên chủ trì"] != ""].copy()

            if filter_cv_person != "Tất cả chuyên viên":
                df_view = df_view[
                    (df_view["Chuyên viên chủ trì"] == filter_cv_person) |
                    (df_view["Chuyên viên phối hợp"].str.contains(filter_cv_person, case=False, na=False))
                ]

            if filter_status == "Cần xử lý (Chưa duyệt xong)":
                df_view = df_view[df_view["Trạng thái xử lý"] != "Đã hoàn thành"]
            elif filter_status != "Tất cả trạng thái":
                df_view = df_view[df_view["Trạng thái xử lý"] == filter_status]

            if df_view.empty:
                st.info("Không có công văn nào khớp với điều kiện lọc.")
            else:
                for idx, row in df_view.iterrows():
                    cv_id = row["ID"]
                    cur_st = row["Trạng thái xử lý"]
                    han_str = row["Hạn nội bộ phòng"] or row["Hạn hoàn thành CV"]

                    deadline_alert = ""
                    if han_str and cur_st != "Đã hoàn thành":
                        dt_han = pd.to_datetime(han_str, format="%d/%m/%Y", errors="coerce")
                        if pd.notna(dt_han):
                            days_left = (dt_han.date() - date.today()).days
                            if days_left < 0:
                                deadline_alert = f"🔴 QUÁ HẠN {abs(days_left)} NGÀY ({han_str})"
                            elif days_left <= 2:
                                deadline_alert = f"🚨 SẮP ĐẾN HẠN: Còn {days_left} ngày ({han_str})"

                    with st.container(border=True):
                        c1, c2 = st.columns([1.8, 1.6])

                        with c1:
                            st.markdown(f"**📄 Số đến {row['Số đến']}** | `{row['Số ký hiệu']}` — *{row['Cơ quan ban hành']}*")
                            st.write(f"**Trích yếu:** {row['Trích yếu nội dung']}")
                            st.write(f"**Nhiệm vụ ({row['Phân loại yêu cầu']}):** {row['Nội dung cần thực hiện']}")
                            st.markdown(f"👤 **Chủ trì:** `{row['Chuyên viên chủ trì']}` | 👔 **Lãnh đạo giao:** `{row.get('Lãnh đạo phân công', '')}`")
                            if row.get("Chuyên viên phối hợp"):
                                st.caption(f"Phối hợp: {row['Chuyên viên phối hợp']}")
                            st.markdown(f"⏰ **Hạn xử lý:** `{han_str or 'Không ấn định'}` | 📌 **Trạng thái:** `{cur_st}`")
                            if deadline_alert:
                                st.markdown(f"<span style='color:#dc2626; font-weight:700;'>{deadline_alert}</span>", unsafe_allow_html=True)

                            if row.get("Ý kiến duyệt của Lãnh đạo"):
                                if cur_st == "Yêu cầu chỉnh sửa lại":
                                    st.error(f"🔄 **Ý kiến Lãnh đạo yêu cầu chỉnh sửa:** {row['Ý kiến duyệt của Lãnh đạo']}")
                                else:
                                    st.success(f"✅ **Ý kiến phê duyệt của Lãnh đạo:** {row['Ý kiến duyệt của Lãnh đạo']}")

                            b_c1, b_c2 = st.columns(2)
                            with b_c1:
                                pdf_name = row.get("Tên file PDF", "")
                                if pdf_name:
                                    pdf_bytes = download_file_from_onedrive(PDF_FOLDER_PATH, pdf_name)
                                    if pdf_bytes:
                                        st.download_button("⬇️ Tải CV gốc (PDF)", data=pdf_bytes, file_name=pdf_name, mime="application/pdf", key=f"dl_cv_{cv_id}")
                            with b_c2:
                                if cur_st == "Chờ chuyên viên nhận":
                                    if st.button("✅ Xác nhận đã nhận việc", key=f"ack_cv_{cv_id}", type="primary"):
                                        df_cur = read_congvan_excel()
                                        m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(cv_id)].tolist()
                                        if m_idx:
                                            ri = m_idx[0]
                                            df_cur.at[ri, "Trạng thái xử lý"] = "Đã nhận thông tin"
                                            df_cur.at[ri, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                                            if save_congvan_excel(df_cur):
                                                st.session_state["cv_prog_msg"] = f"✅ Đã xác nhận tiếp nhận công văn số {row['Số đến']}!"
                                                st.rerun()

                        with c2:
                            st.markdown("**📤 Báo cáo tiến độ & Nộp sản phẩm trình Lãnh đạo duyệt:**")
                            report_note = st.text_area(
                                "Nội dung báo cáo kết quả / Số văn bản dự thảo:",
                                value=row.get("Ghi chú tiến độ", ""),
                                placeholder="VD: Đã soạn dự thảo Kế hoạch/Báo cáo kèm theo, kính trình Lãnh đạo phòng xem xét phê duyệt...",
                                height=80,
                                key=f"note_st_{cv_id}"
                            )
                            uploaded_product = st.file_uploader(
                                "Đính kèm file sản phẩm (Word, PDF, Excel... nếu có):",
                                type=["docx", "doc", "pdf", "xlsx", "xls", "zip"],
                                key=f"up_prod_{cv_id}"
                            )
                            if row.get("File sản phẩm CV"):
                                st.caption(f"📎 File đã nộp trước đó: `{row['File sản phẩm CV']}`")

                            act_b1, act_b2 = st.columns(2)
                            with act_b1:
                                if st.button("💾 Lưu đang xử lý", key=f"btn_wip_{cv_id}"):
                                    df_cur = read_congvan_excel()
                                    m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(cv_id)].tolist()
                                    if m_idx:
                                        ri = m_idx[0]
                                        df_cur.at[ri, "Trạng thái xử lý"] = "Đang xử lý"
                                        df_cur.at[ri, "Ghi chú tiến độ"] = report_note.strip()
                                        df_cur.at[ri, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                                        if save_congvan_excel(df_cur):
                                            st.session_state["cv_prog_msg"] = f"💾 Đã lưu tiến độ xử lý công văn số {row['Số đến']}."
                                            st.rerun()
                            with act_b2:
                                if st.button("📤 Nộp báo cáo & Gửi duyệt", type="primary", key=f"btn_submit_ld_{cv_id}"):
                                    with st.spinner("Đang tải sản phẩm lên hệ thống và báo Lãnh đạo phòng..."):
                                        df_cur = read_congvan_excel()
                                        m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(cv_id)].tolist()
                                        if m_idx:
                                            ri = m_idx[0]
                                            stored_prod_name = row.get("File sản phẩm CV", "")
                                            if uploaded_product is not None:
                                                ext = uploaded_product.name.split(".")[-1]
                                                safe_sd = re.sub(r"[^a-zA-Z0-9_-]", "", row["Số đến"]) or str(cv_id)
                                                stored_prod_name = f"SP_CV{safe_sd}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.{ext}"
                                                upload_file_to_onedrive(uploaded_product.getvalue(), PRODUCT_FOLDER_PATH, stored_prod_name)

                                            df_cur.at[ri, "Trạng thái xử lý"] = "Chờ Lãnh đạo duyệt"
                                            df_cur.at[ri, "Ghi chú tiến độ"] = report_note.strip()
                                            df_cur.at[ri, "File sản phẩm CV"] = stored_prod_name
                                            df_cur.at[ri, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")

                                            if save_congvan_excel(df_cur):
                                                ld_name = row.get("Lãnh đạo phân công", "")
                                                ld_email = staff_email_map.get(ld_name, "")
                                                detail_note = ""
                                                if ld_email and "@" in ld_email:
                                                    subj = f"📑 [CHỜ DUYỆT - CV SỐ {row['Số đến']}] {row['Chuyên viên chủ trì']} đã nộp sản phẩm"
                                                    body = f"""Kính gửi {ld_name},

Chuyên viên {row['Chuyên viên chủ trì']} vừa nộp báo cáo/sản phẩm xử lý công văn số {row['Số đến']} ({row['Số ký hiệu']}):
- Trích yếu CV: {row['Trích yếu nội dung']}
- Báo cáo của chuyên viên: {report_note.strip() or '(Đính kèm file sản phẩm)'}
- File sản phẩm đính kèm: {stored_prod_name or 'Không có file đính kèm'}

Kính mời Lãnh đạo truy cập hệ thống tại địa chỉ: {PORTAL_URL} (vào mục Công văn -> Lãnh đạo điều hành -> Duyệt báo cáo & sản phẩm CV nộp) để tải file đọc và phê duyệt.

Trân trọng.
"""
                                                    m_ok, m_msg = send_system_email([ld_email], subj, body)
                                                    detail_note = f" ({m_msg})" if m_ok else f" (⚠️ {m_msg})"
                                                else:
                                                    detail_note = f" (⚠️ Chưa có email của '{ld_name}' trong file nhân sự)"

                                                st.session_state["cv_prog_msg"] = f"📤 Đã nộp báo cáo công văn số {row['Số đến']} gửi {ld_name or 'Lãnh đạo phòng'}{detail_note}"
                                                st.rerun()

    elif menu_cv == "📊 Tra cứu & Thống kê":
        if not check_vanban_auth(require_leader=False):
            st.stop()

        st.markdown('<div class="table-title">📊 Bảng tổng hợp theo dõi Công văn đến P.HCTH (Mới nhất trên cùng)</div>', unsafe_allow_html=True)

        if df_cv.empty:
            st.info("Chưa có dữ liệu công văn.")
        else:
            m1, m2, m3, m4, m5 = st.columns(5)
            m1.metric("Tổng số CV", len(df_cv))
            m2.metric("Chờ phân công", num_wait_assign)
            m3.metric("CV đang làm", num_cv_working)
            m4.metric("Chờ Lãnh đạo duyệt", num_wait_approve)
            m5.metric("Đã hoàn thành", len(df_cv[df_cv["Trạng thái xử lý"] == "Đã hoàn thành"]))

            search_kw = st.text_input("🔍 Tìm kiếm nhanh theo Số đến, Số ký hiệu, Trích yếu hoặc Tên chuyên viên:")
            df_disp = df_cv.copy()
            if search_kw.strip():
                kw = search_kw.strip().lower()
                df_disp = df_disp[df_disp.apply(lambda r: any(kw in str(v).lower() for v in r.values), axis=1)]

            cols_show = [
                "Số đến", "Ngày đến", "Số ký hiệu", "Cơ quan ban hành", "Đầu mối BGH phê duyệt",
                "Đơn vị phối hợp / Nhận biết", "Trích yếu nội dung", "Phân loại yêu cầu",
                "Hạn nội bộ phòng", "Chuyên viên chủ trì", "Trạng thái xử lý",
                "Ghi chú tiến độ", "Ý kiến duyệt của Lãnh đạo"
            ]
            avail_show = [c for c in cols_show if c in df_disp.columns]
            st.dataframe(df_disp[avail_show], use_container_width=True, hide_index=True)

            out_xls = BytesIO()
            with pd.ExcelWriter(out_xls, engine="openpyxl") as writer:
                df_disp[avail_show].to_excel(writer, index=False)
            st.download_button(
                "⬇️ Tải bảng theo dõi công văn đến (Excel)",
                data=out_xls.getvalue(),
                file_name=f"Theo_doi_cong_van_den_PHCTH_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            st.markdown("---")
            show_done_den = st.checkbox(
                "✅ Hiển thị danh sách thẻ Công văn đã duyệt / đã hoàn thành (kèm nút tải file)",
                value=True,
                key="chk_show_done_den"
            )
            if show_done_den:
                done_den_df = df_disp[df_disp["Trạng thái xử lý"] == "Đã hoàn thành"].copy()
                if done_den_df.empty:
                    st.info("Chưa có công văn đến nào ở trạng thái 'Đã hoàn thành' trong kết quả lọc hiện tại.")
                else:
                    st.caption(f"Tìm thấy **{len(done_den_df)}** công văn đến đã hoàn thành:")
                    is_ld_den = st.session_state.get("admin_logged_in", False)
                    for _, row in done_den_df.iterrows():
                        cv_id = row["ID"]
                        with st.container(border=True):
                            c_d1, c_d2 = st.columns([2.3, 1.4])
                            with c_d1:
                                st.markdown(f"**📄 Số đến `{row['Số đến']}`** | `{row['Số ký hiệu']}` — *{row['Cơ quan ban hành']}*")
                                st.write(f"**Trích yếu:** {row['Trích yếu nội dung']}")
                                st.caption(
                                    f"Chủ trì: **{row.get('Chuyên viên chủ trì', '')}** | "
                                    f"Lãnh đạo duyệt: **{row.get('Lãnh đạo phân công', '')}** | "
                                    f"Cập nhật: `{row.get('Thời gian cập nhật', '')}`"
                                )
                                if row.get("Ý kiến duyệt của Lãnh đạo"):
                                    st.success(f"✅ **Ý kiến duyệt:** {row['Ý kiến duyệt của Lãnh đạo']}")
                            with c_d2:
                                pdf_name = row.get("Tên file PDF", "")
                                if pdf_name:
                                    if st.button("📥 Lấy PDF gốc", key=f"prep_done_pdf_{cv_id}", use_container_width=True):
                                        pb = download_file_from_onedrive(PDF_FOLDER_PATH, pdf_name)
                                        if pb:
                                            st.session_state[f"done_pdf_{cv_id}"] = pb
                                    if f"done_pdf_{cv_id}" in st.session_state:
                                        st.download_button(
                                            "⬇️ Tải PDF gốc",
                                            data=st.session_state[f"done_pdf_{cv_id}"],
                                            file_name=pdf_name,
                                            mime="application/pdf",
                                            key=f"dl_done_pdf_{cv_id}",
                                            use_container_width=True,
                                        )

                                prod_name = row.get("File sản phẩm CV", "")
                                if prod_name:
                                    if st.button("📥 Lấy file sản phẩm", key=f"prep_done_prod_{cv_id}", use_container_width=True):
                                        prb = download_file_from_onedrive(PRODUCT_FOLDER_PATH, prod_name)
                                        if prb:
                                            st.session_state[f"done_prod_{cv_id}"] = prb
                                    if f"done_prod_{cv_id}" in st.session_state:
                                        st.download_button(
                                            "⬇️ Tải file sản phẩm",
                                            data=st.session_state[f"done_prod_{cv_id}"],
                                            file_name=prod_name,
                                            key=f"dl_done_prod_{cv_id}",
                                            type="primary",
                                            use_container_width=True,
                                        )

                                if is_ld_den:
                                    with st.popover("↩️ Thu hồi duyệt / Yêu cầu sửa lại", use_container_width=True):
                                        fix_note = st.text_area(
                                            "Lý do thu hồi / nội dung cần sửa:",
                                            key=f"fix_den_note_{cv_id}",
                                            height=80,
                                        )
                                        if st.button("✅ Xác nhận thu hồi", key=f"btn_fix_den_{cv_id}", type="primary", use_container_width=True):
                                            if not fix_note.strip():
                                                st.warning("Vui lòng nhập lý do cần sửa.")
                                            else:
                                                df_cur = read_congvan_excel()
                                                m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(cv_id)].tolist()
                                                if m_idx:
                                                    ri = m_idx[0]
                                                    stamp = datetime.now().strftime("%d/%m/%Y %H:%M")
                                                    old_cmt = clean_text(df_cur.at[ri, "Ý kiến duyệt của Lãnh đạo"])
                                                    df_cur.at[ri, "Trạng thái xử lý"] = "Yêu cầu chỉnh sửa lại"
                                                    df_cur.at[ri, "Ý kiến duyệt của Lãnh đạo"] = f"[Thu hồi duyệt {stamp}] {fix_note.strip()}" + (f"\n---\n{old_cmt}" if old_cmt else "")
                                                    df_cur.at[ri, "Thời gian cập nhật"] = stamp
                                                    if save_congvan_excel(df_cur):
                                                        st.success(f"Đã thu hồi duyệt CV số {row['Số đến']}!")
                                                        st.rerun()
# ##############################################################################
# PHÂN HỆ B: CÔNG VĂN ĐI (LÃNH ĐẠO GIAO VIỆC -> CHUYÊN VIÊN SOẠN -> DUYỆT TRẢ VỀ)
# ##############################################################################
elif cv_mode == "📤 Công văn đi (Soạn & Duyệt)":
    if st.sidebar.button("🔄 Làm mới danh sách nhân sự", key="btn_refresh_staff_di"):
        st.cache_data.clear()
        st.rerun()

    if menu_cv_di.startswith("👔 Lãnh đạo giao & Duyệt"):
        if not check_vanban_auth(require_leader=True):
            st.stop()

        if "cv_di_ld_banner" in st.session_state:
            b_di = st.session_state.pop("cv_di_ld_banner")
            st.success(b_di["title"])
            if b_di.get("mail_ok"):
                st.success(f"📧 {b_di['mail_msg']}")
            elif b_di.get("mail_msg"):
                st.warning(f"⚠️ {b_di['mail_msg']}")
            if b_di.get("zalo_msg"):
                st.info("📋 **Tin nhắn mẫu để Lãnh đạo copy dán ngay vào nhóm Zalo Phòng HCTH:**")
                st.code(b_di["zalo_msg"], language="text")

        sub_di_1, sub_di_2, sub_di_3 = st.tabs([
            "➕ Giao việc soạn thảo CV đi mới",
            f"✅ Xét duyệt dự thảo & Trả chỉ đạo ({num_di_wait_approve})",
            "📢 Gửi thông báo / Mời họp nội bộ"
        ])

        with sub_di_1:
            st.markdown('<div class="table-title">📝 Khởi tạo yêu cầu soạn thảo Công văn / Kế hoạch / Báo cáo / Thông báo đi</div>', unsafe_allow_html=True)
            with st.container(border=True):
                c1, c2, c3 = st.columns([1.2, 1.5, 1.3])
                with c1:
                    di_loai = st.selectbox(
                        "Loại văn bản dự thảo:",
                        ["Công văn", "Kế hoạch", "Báo cáo", "Thông báo", "Tờ trình", "Quyết định / Quy định", "Khác"],
                        key="di_in_loai"
                    )
                with c2:
                    di_leader = st.selectbox("Lãnh đạo giao việc:", leader_names, key="di_in_leader")
                with c3:
                    di_deadline = st.date_input("Hạn trình dự thảo:", value=None, format="DD/MM/YYYY", key="di_in_deadline")

                di_title = st.text_input(
                    "Tiêu đề / Trích yếu nội dung cần soạn thảo (*):",
                    placeholder="Ví dụ: Kế hoạch tổ chức Hội nghị tổng kết năm học 2026 - 2027",
                    key="di_in_title"
                )
                di_instruction = st.text_area(
                    "Nội dung chỉ đạo chi tiết của Lãnh đạo (*):",
                    height=100,
                    placeholder="Nêu rõ mục đích, căn cứ, các đầu mục chính cần có trong dự thảo...",
                    key="di_in_instr"
                )

                send_all_room = st.checkbox(
                    "📢 Gửi toàn phòng (tự chọn tất cả, bấm × để bỏ bớt)",
                    key="di_send_all_room"
                )

                if send_all_room:
                    di_custom_recipients = st.multiselect(
                        "👥 Danh sách người nhận:",
                        options=uploader_names,
                        default=list(uploader_names),
                        key="di_rec_all"
                    )
                    di_main_staff = di_custom_recipients[0] if di_custom_recipients else uploader_names[0]
                    di_coop_staffs = di_custom_recipients[1:] if len(di_custom_recipients) > 1 else []
                else:
                    sc1, sc2 = st.columns(2)
                    with sc1:
                        di_main_staff = st.selectbox("Chuyên viên chủ trì soạn thảo (*):", uploader_names, key="di_in_main")
                    with sc2:
                        other_staffs = [s for s in uploader_names if s != di_main_staff]
                        di_coop_staffs = st.multiselect("Chuyên viên phối hợp (nếu có):", other_staffs, key="di_in_coop")
                    di_custom_recipients = [di_main_staff] + di_coop_staffs

                di_ref_file = st.file_uploader(
                    "Đính kèm tài liệu mẫu / đề cương gợi ý (nếu có):",
                    type=["pdf", "docx", "doc", "xlsx", "xls", "zip"],
                    key="di_in_ref"
                )

                # Kiểm tra trùng tiêu đề / trích yếu dự thảo CV đi
                df_check_dup_di = read_cv_di_excel()
                dup_di_ld = False
                if not df_check_dup_di.empty and di_title.strip():
                    _t_in = norm_name(di_title)
                    if (df_check_dup_di["Tiêu đề / Trích yếu dự thảo"].apply(norm_name) == _t_in).any():
                        dup_di_ld = True
                        st.warning(f"⚠️ **CẢNH BÁO TRÙNG:** Đã tồn tại công văn đi có tiêu đề **`{di_title.strip()}`** trên hệ thống!")
                confirm_dup_di_ld = st.checkbox("Tôi xác nhận vẫn muốn tạo nhiệm vụ trùng tiêu đề này", key="chk_confirm_dup_di_ld") if dup_di_ld else True

                if st.button("🚀 Giao việc soạn thảo & Gửi Email thông báo", type="primary", key="btn_create_cv_di"):
                    if not di_title.strip() or not di_instruction.strip():
                        st.warning("⚠️ Vui lòng nhập đầy đủ Tiêu đề và Nội dung chỉ đạo soạn thảo.")
                    elif dup_di_ld and not confirm_dup_di_ld:
                        st.error("⚠️ Vui lòng kiểm tra lại tiêu đề bị trùng hoặc tích xác nhận vẫn muốn tạo trước khi giao việc!")
                    else:
                        with st.spinner("Đang tạo nhiệm vụ soạn thảo và gửi email thông báo..."):
                            new_id = f"CVDI_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
                            ref_fname = ""
                            if di_ref_file is not None:
                                ref_fname = f"{new_id}_GOIY_{di_ref_file.name}"
                                upload_file_to_onedrive(
                                    di_ref_file.getvalue(),
                                    DRAFT_CV_DI_FOLDER_PATH,
                                    ref_fname,
                                    di_ref_file.type or "application/octet-stream"
                                )

                            deadline_str = di_deadline.strftime("%d/%m/%Y") if di_deadline else ""
                            all_emails = sorted(list({
                                staff_email_map.get(s, "").strip()
                                for s in di_custom_recipients
                                if staff_email_map.get(s, "") and "@" in staff_email_map.get(s, "")
                            }))
                            if send_all_room and len(di_custom_recipients) == len(uploader_names):
                                coop_str = "Toàn thể nhân viên P.HCTH"
                            else:
                                coop_str = ", ".join(di_coop_staffs)

                            new_row = {
                                "ID": new_id,
                                "Loại văn bản": di_loai,
                                "Tiêu đề / Trích yếu dự thảo": di_title.strip(),
                                "Nội dung chỉ đạo soạn thảo": di_instruction.strip(),
                                "Hạn hoàn thành": deadline_str,
                                "Lãnh đạo giao việc": di_leader,
                                "Chuyên viên chủ trì": di_main_staff,
                                "Chuyên viên phối hợp": coop_str,
                                "Email chuyên viên": ", ".join(all_emails),
                                "File tài liệu giao việc": ref_fname,
                                "Trạng thái xử lý": "Chờ chuyên viên nhận việc",
                                "Báo cáo của chuyên viên": "",
                                "File dự thảo nộp": "",
                                "Hướng xử lý tiếp theo": "",
                                "Ý kiến chỉ đạo của Lãnh đạo": "",
                                "File Lãnh đạo sửa trả về": "",
                                "Thời gian cập nhật": datetime.now().strftime("%d/%m/%Y %H:%M")
                            }

                            df_cur = read_cv_di_excel()
                            df_cur = pd.concat([pd.DataFrame([new_row]), df_cur], ignore_index=True)
                            if save_cv_di_excel(df_cur):
                                subj = f"📝 [P.HCTH - GIAO SOẠN {di_loai.upper()}] {di_title.strip()[:80]}"
                                body = f"""Kính gửi Anh/Chị {di_main_staff},

{di_leader} vừa giao nhiệm vụ soạn thảo văn bản đi trên hệ thống UMP Smart:
- Loại văn bản: {di_loai}
- Tiêu đề / Trích yếu: {di_title.strip()}
- Chuyên viên chủ trì: {di_main_staff}
- Phối hợp: {coop_str or 'Không'}
- Hạn trình dự thảo: {deadline_str or 'Theo chỉ đạo'}
- Nội dung chỉ đạo: {di_instruction.strip()}

Vui lòng truy cập cổng thông tin {PORTAL_URL} (mục Công văn -> chọn 'Công văn đi' -> 'Chuyên viên soạn & Trình') để xác nhận nhận việc và nộp dự thảo.

Trân trọng.
"""
                                m_ok, m_msg = send_system_email(all_emails, subj, body)
                                zalo_msg = (
                                    f"📝 GIAO SOẠN THẢO {di_loai.upper()} ĐI\n"
                                    f"- Tiêu đề: {di_title.strip()}\n"
                                    f"- Chỉ đạo: {di_instruction.strip()}\n"
                                    f"- Chủ trì: {di_main_staff}" + (f" | Phối hợp: {coop_str}" if coop_str else "") + "\n"
                                    f"- Hạn trình dự thảo: {deadline_str or 'Theo chỉ đạo'}\n"
                                    f"👉 Xác nhận & nộp dự thảo tại: {PORTAL_URL}"
                                )
                                st.session_state["cv_di_ld_banner"] = {
                                    "title": f"✅ Đã giao nhiệm vụ soạn thảo '{di_title.strip()}' cho {di_main_staff}!",
                                    "mail_ok": m_ok,
                                    "mail_msg": m_msg,
                                    "zalo_msg": zalo_msg
                                }
                                st.rerun()

        with sub_di_2:
            st.markdown('<div class="table-title">✅ Xét duyệt dự thảo của Chuyên viên & Chỉ đạo bước tiếp theo (Mới nhất trên cùng)</div>', unsafe_allow_html=True)
            wait_approve_df = df_cv_di[df_cv_di["Trạng thái xử lý"] == "Chờ Lãnh đạo xét duyệt"].copy() if not df_cv_di.empty else pd.DataFrame()

            if wait_approve_df.empty:
                st.info("Hiện không có dự thảo văn bản đi nào đang chờ Lãnh đạo xét duyệt.")
            else:
                for idx, row in wait_approve_df.iterrows():
                    did = row["ID"]
                    with st.container(border=True):
                        st.markdown(f"#### 📄 [{row['Loại văn bản']}] {row['Tiêu đề / Trích yếu dự thảo']}")
                        st.markdown(f"**Chuyên viên chủ trì:** `{row['Chuyên viên chủ trì']}` | **Hạn trình:** `{row['Hạn hoàn thành'] or 'Không ấn định'}` | **Cập nhật lúc:** `{row['Thời gian cập nhật']}`")
                        st.markdown(f"**Chỉ đạo ban đầu:** {row['Nội dung chỉ đạo soạn thảo']}")
                        st.info(f"**💬 Báo cáo / Ghi chú của chuyên viên:** {row['Báo cáo của chuyên viên'] or '(Không có ghi chú kèm theo)'}")

                        draft_file = row.get("File dự thảo nộp", "")
                        if draft_file:
                            f_bytes = download_file_from_onedrive(DRAFT_CV_DI_FOLDER_PATH, draft_file)
                            if f_bytes:
                                st.download_button(
                                    label=f"⬇️ Tải file dự thảo về đọc ({draft_file})",
                                    data=f_bytes,
                                    file_name=draft_file,
                                    type="primary",
                                    key=f"dl_di_draft_{did}"
                                )

                        st.markdown("---")
                        c_dec1, c_dec2 = st.columns([1.3, 1.7])
                        with c_dec1:
                            next_action = st.selectbox(
                                "Kết quả xét duyệt & Bước tiếp theo:",
                                [
                                    "🔄 Trả về chỉnh sửa / làm lại dự thảo",
                                    "📨 Đồng ý dự thảo - Giao lấy ý kiến đơn vị khác",
                                    "🖋️ Đồng ý dự thảo - Giao hoàn thiện trình ký / ban hành",
                                    "✅ Đã hoàn thành / Đã ban hành chính thức"
                                ],
                                key=f"sel_di_next_{did}"
                            )
                        with c_dec2:
                            ld_feedback = st.text_area(
                                "Ý kiến góp ý / Chỉ đạo bước tiếp theo cho chuyên viên (*):",
                                placeholder="Nhập nội dung cần sửa, danh sách đơn vị cần gửi lấy ý kiến, hoặc hướng dẫn trình ký ban hành...",
                                height=90,
                                key=f"txt_di_fb_{did}"
                            )
                            ld_revised_file = st.file_uploader(
                                "Đính kèm file Lãnh đạo đã sửa (Word, PDF... nếu có):",
                                type=["docx", "doc", "pdf", "xlsx", "xls", "zip"],
                                key=f"up_di_ld_rev_{did}"
                            )
                        if st.button("📤 Xác nhận duyệt & Gửi chỉ đạo về cho Chuyên viên", type="primary", key=f"btn_di_approve_{did}"):
                            if "chỉnh sửa" in next_action and not ld_feedback.strip():
                                st.warning("⚠️ Vui lòng nhập nội dung góp ý chỉnh sửa để chuyên viên thực hiện.")
                            else:
                                with st.spinner("Đang lưu kết quả xét duyệt và thông báo cho chuyên viên..."):
                                    if "chỉnh sửa" in next_action:
                                        new_st = "Yêu cầu chỉnh sửa / làm lại"
                                    elif "lấy ý kiến" in next_action:
                                        new_st = "Đang lấy ý kiến đơn vị khác"
                                    elif "trình ký" in next_action:
                                        new_st = "Đang hoàn thiện trình ký / ban hành"
                                    else:
                                        new_st = "Đã hoàn thành / Ban hành"

                                    df_cur = read_cv_di_excel()
                                    m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(did)].tolist()
                                    if m_idx:
                                        ri = m_idx[0]
                                        df_cur.at[ri, "Trạng thái xử lý"] = new_st
                                        df_cur.at[ri, "Hướng xử lý tiếp theo"] = next_action
                                        df_cur.at[ri, "Ý kiến chỉ đạo của Lãnh đạo"] = ld_feedback.strip()

                                        rev_fname = row.get("File Lãnh đạo sửa trả về", "")
                                        if ld_revised_file is not None:
                                            rev_fname = ld_revised_file.name
                                            upload_file_to_onedrive(
                                                ld_revised_file.getvalue(),
                                                DRAFT_CV_DI_FOLDER_PATH,
                                                rev_fname,
                                                ld_revised_file.type or "application/octet-stream"
                                            )
                                        df_cur.at[ri, "File Lãnh đạo sửa trả về"] = rev_fname
                                        df_cur.at[ri, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                                        if save_cv_di_excel(df_cur):
                                            rec_emails = [e.strip() for e in row.get("Email chuyên viên", "").split(",") if "@" in e]
                                            if not rec_emails:
                                                fb_e = staff_email_map.get(row["Chuyên viên chủ trì"], "")
                                                if fb_e:
                                                    rec_emails = [fb_e]

                                            subj = f"📌 [KẾT QUẢ DUYỆT {row['Loại văn bản'].upper()}] {row['Tiêu đề / Trích yếu dự thảo'][:70]}"
                                            body = f"""Kính gửi Anh/Chị {row['Chuyên viên chủ trì']},

{row['Lãnh đạo giao việc']} vừa xét duyệt dự thảo văn bản đi của bạn:
- Văn bản: [{row['Loại văn bản']}] {row['Tiêu đề / Trích yếu dự thảo']}
- Kết quả & Bước tiếp theo: {next_action}
- Ý kiến chỉ đạo của Lãnh đạo: {ld_feedback.strip() or '(Đồng ý theo dự thảo)'}

Vui lòng truy cập {PORTAL_URL} (mục Công văn -> 'Công văn đi' -> 'Chuyên viên soạn & Trình') để xem chi tiết và thực hiện bước tiếp theo.

Trân trọng.
"""
                                            ok_m, msg_m = send_system_email(rec_emails, subj, body)
                                            zalo_msg = (
                                                f"📌 KẾT QUẢ DUYỆT DỰ THẢO {row['Loại văn bản'].upper()}\n"
                                                f"- Văn bản: {row['Tiêu đề / Trích yếu dự thảo']}\n"
                                                f"- Chuyên viên: {row['Chuyên viên chủ trì']}\n"
                                                f"- Chỉ đạo tiếp theo: {next_action}\n"
                                                f"- Nội dung góp ý: {ld_feedback.strip() or 'Đồng ý theo dự thảo.'}\n"
                                                f"👉 Chi tiết tại: {PORTAL_URL}"
                                            )
                                            st.session_state["cv_di_ld_banner"] = {
                                                "title": f"✅ Đã trả kết quả '{next_action}' cho chuyên viên {row['Chuyên viên chủ trì']}!",
                                                "mail_ok": ok_m,
                                                "mail_msg": msg_m,
                                                "zalo_msg": zalo_msg
                                            }
                                            st.rerun()
        with sub_di_3:
            st.subheader("📢 Gửi thông báo / Mời họp nội bộ")
            st.caption("Dùng để gửi thông báo hoặc giấy mời họp trực tiếp tới toàn phòng hoặc một nhóm nhân sự — không tạo yêu cầu soạn thảo dự thảo.")

            # Lọc danh sách nhân sự sạch (có email hợp lệ)
            tb_names = [
                n for n in uploader_names
                if n and staff_email_map.get(n, "") and "@" in staff_email_map.get(n, "")
            ]

            tb_title = st.text_input(
                "Tiêu đề thông báo / cuộc họp (*):",
                placeholder="VD: Mời họp rà soát CSVC phục vụ Hội nghị Đào tạo ngày 30/12",
                key="tb_in_title"
            )
            tb_content = st.text_area(
                "Nội dung chi tiết (thời gian, địa điểm, nội dung cần chuẩn bị) (*):",
                height=130,
                placeholder="Kính mời Quý Thầy/Cô và Anh/Chị tham dự cuộc họp...",
                key="tb_in_content"
            )

            tb_mode = st.radio(
                "Nhóm người nhận mặc định:",
                ["📢 Toàn phòng (tất cả P.HCTH)", "🏢 Khối Văn phòng (cột Ghi chú = 'Văn phòng')"],
                horizontal=True,
                key="tb_in_mode"
            )

            if "Khối Văn phòng" in tb_mode:
                tb_default_names = []
                for _, r_st in df_staff.iterrows():
                    note_txt = clean_text(r_st.get("Ghi chú", "")).lower()
                    if "văn phòng" in note_txt:
                        nm = clean_text(r_st.get("Họ và tên", ""))
                        if nm in tb_names:
                            tb_default_names.append(nm)
                tb_key_suffix = "vp"
            else:
                tb_default_names = list(tb_names)
                tb_key_suffix = "all"

            tb_recipients = st.multiselect(
                "👥 Danh sách người nhận (có thể thêm hoặc bấm × để bỏ bớt):",
                options=tb_names,
                default=tb_default_names,
                key=f"tb_rec_{tb_key_suffix}"
            )

            if st.button("📧 Gửi Email thông báo / mời họp", type="primary", key="btn_send_tb"):
                if not tb_title.strip() or not tb_content.strip():
                    st.warning("Vui lòng nhập đầy đủ **Tiêu đề** và **Nội dung chi tiết**.")
                elif not tb_recipients:
                    st.warning("Vui lòng chọn ít nhất 1 người nhận.")
                else:
                    tb_emails = sorted(list({
                        staff_email_map.get(s, "").strip()
                        for s in tb_recipients
                        if staff_email_map.get(s, "") and "@" in staff_email_map.get(s, "")
                    }))
                    if not tb_emails:
                        st.error("Không tìm thấy địa chỉ email hợp lệ cho danh sách đã chọn.")
                    else:
                        subj_tb = f"[P.HCTH] {tb_title.strip()}"
                        body_tb = (
                            f"{tb_content.strip()}\n\n"
                            f"---\n"
                            f"Người gửi: {st.session_state.get('admin_name', 'Lãnh đạo P.HCTH')}\n"
                            f"Thời gian gửi: {datetime.now().strftime('%d/%m/%Y %H:%M')}\n"
                            f"Trân trọng."
                        )
                        with st.spinner(f"Đang gửi email tới {len(tb_emails)} người..."):
                            ok_tb, msg_tb = send_system_email(tb_emails, subj_tb, body_tb)
                        if ok_tb:
                            st.success(f"✅ Đã gửi email thông báo tới **{len(tb_emails)}** người nhận!")
                        else:
                            st.warning(f"⚠️ Không gửi được email tự động ({msg_tb}) — thầy có thể copy tin nhắn mẫu Zalo bên dưới.")

                        st.markdown("**💬 Tin nhắn mẫu Zalo (copy dán vào nhóm):**")
                        zalo_msg = (
                            f"📢 {tb_title.strip().upper()}\n"
                            f"{tb_content.strip()}\n"
                            f"👥 Thành phần: " + ("Toàn thể P.HCTH" if len(tb_recipients) == len(tb_names) else ", ".join(tb_recipients))
                        )
                        st.code(zalo_msg, language=None)
    elif menu_cv_di.startswith("✍️ Chuyên viên soạn & Trình"):
        if not check_vanban_auth(require_leader=False):
            st.stop()

        sub_cv_di_task, sub_cv_di_ai = st.tabs([
            "📝 Nhiệm vụ & Trình duyệt",
            "✍️ Soạn thảo văn bản (AI)"
        ])

        with sub_cv_di_task:
            if "cv_di_staff_msg" in st.session_state:
                st.success(st.session_state.pop("cv_di_staff_msg"))

            st.markdown('<div class="table-title">✍️ Nhiệm vụ soạn thảo & Trình duyệt Công văn đi (Mới nhất trên cùng)</div>', unsafe_allow_html=True)
            with st.expander("➕ Chuyên viên chủ động soạn & trình Lãnh đạo duyệt (không chờ giao việc)", expanded=False):
                pc1, pc2, pc3 = st.columns([1.2, 1.4, 1.4])
                with pc1:
                    pro_loai = st.selectbox(
                        "Loại văn bản:",
                        ["Công văn", "Kế hoạch", "Báo cáo", "Thông báo", "Tờ trình", "Quyết định / Quy định", "Khác"],
                        key="pro_di_loai"
                    )
                with pc2:
                    pro_staff = st.selectbox("Chuyên viên trình (*):", uploader_names, key="pro_di_staff")
                with pc3:
                    pro_leader = st.selectbox("Trình Lãnh đạo duyệt (*):", leader_names, key="pro_di_leader")

                pc4, pc5 = st.columns([2, 1])
                with pc4:
                    pro_title = st.text_input(
                        "Tiêu đề / Trích yếu văn bản (*):",
                        placeholder="Ví dụ: Tờ trình về việc tổ chức Workshop ERP",
                        key="pro_di_title"
                    )
                with pc5:
                    pro_deadline = st.date_input("Hạn mong muốn duyệt:", value=None, format="DD/MM/YYYY", key="pro_di_deadline")

                pro_note = st.text_area(
                    "Nội dung tóm tắt / Đề xuất trình Lãnh đạo (*):",
                    height=80,
                    placeholder="Ghi ngắn gọn lý do trình, nội dung chính cần Lãnh đạo xem xét phê duyệt...",
                    key="pro_di_note"
                )
                pro_file = st.file_uploader(
                    "Đính kèm file dự thảo (Word, PDF, Excel...):",
                    type=["docx", "doc", "pdf", "xlsx", "xls", "zip"],
                    key="pro_di_file"
                )

                # Kiểm tra trùng tiêu đề / trích yếu khi chuyên viên chủ động trình CV đi
                df_check_dup_pro = read_cv_di_excel()
                dup_di_pro = False
                if not df_check_dup_pro.empty and pro_title.strip():
                    _pt_in = norm_name(pro_title)
                    if (df_check_dup_pro["Tiêu đề / Trích yếu dự thảo"].apply(norm_name) == _pt_in).any():
                        dup_di_pro = True
                        st.warning(f"⚠️ **CẢNH BÁO TRÙNG:** Đã tồn tại công văn đi có tiêu đề **`{pro_title.strip()}`** trên hệ thống!")
                confirm_dup_di_pro = st.checkbox("Tôi xác nhận vẫn muốn trình dự thảo trùng tiêu đề này", key="chk_confirm_dup_di_pro") if dup_di_pro else True

                if st.button("📤 Gửi Lãnh đạo xét duyệt ngay", type="primary", key="btn_pro_send_ld"):
                    if not pro_title.strip() or (not pro_note.strip() and pro_file is None):
                        st.warning("⚠️ Vui lòng nhập Tiêu đề và đính kèm file dự thảo hoặc ghi nội dung trình.")
                    elif dup_di_pro and not confirm_dup_di_pro:
                        st.error("⚠️ Vui lòng kiểm tra lại dự thảo bị trùng hoặc tích xác nhận vẫn muốn trình!")
                    else:
                        with st.spinner("Đang tải dự thảo lên hệ thống và gửi email cho Lãnh đạo..."):
                            new_id = f"CVDI_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
                            stored_draft = ""
                            if pro_file is not None:
                                short_staff_name = pro_staff.strip().split()[-1]
                                if "." in pro_file.name:
                                    base_name, ext = pro_file.name.rsplit(".", 1)
                                    base_name = re.sub(r"\s*\(Edited by [^)]+\)\s*$", "", base_name).strip()
                                    stored_draft = f"{base_name} (Edited by {short_staff_name}).{ext}"
                                else:
                                    stored_draft = pro_file.name
                                upload_file_to_onedrive(
                                    pro_file.getvalue(),
                                    DRAFT_CV_DI_FOLDER_PATH,
                                    stored_draft,
                                    pro_file.type or "application/octet-stream"
                                )

                            staff_email = staff_email_map.get(pro_staff, "")
                            deadline_str = pro_deadline.strftime("%d/%m/%Y") if pro_deadline else ""
                            new_row = {
                                "ID": new_id,
                                "Loại văn bản": pro_loai,
                                "Tiêu đề / Trích yếu dự thảo": pro_title.strip(),
                                "Nội dung chỉ đạo soạn thảo": "(Chuyên viên chủ động soạn & trình duyệt)",
                                "Hạn hoàn thành": deadline_str,
                                "Lãnh đạo giao việc": pro_leader,
                                "Chuyên viên chủ trì": pro_staff,
                                "Chuyên viên phối hợp": "",
                                "Email chuyên viên": staff_email,
                                "File tài liệu giao việc": "",
                                "Trạng thái xử lý": "Chờ Lãnh đạo xét duyệt",
                                "Báo cáo của chuyên viên": pro_note.strip(),
                                "File dự thảo nộp": stored_draft,
                                "Hướng xử lý tiếp theo": "",
                                "Ý kiến chỉ đạo của Lãnh đạo": "",
                                "File Lãnh đạo sửa trả về": "",
                                "Thời gian cập nhật": datetime.now().strftime("%d/%m/%Y %H:%M")
                            }

                            df_cur = read_cv_di_excel()
                            df_cur = pd.concat([pd.DataFrame([new_row]), df_cur], ignore_index=True)
                            if save_cv_di_excel(df_cur):
                                ld_email = staff_email_map.get(pro_leader, "")
                                m_note = ""
                                if ld_email and "@" in ld_email:
                                    subj = f"📑 [CHỦ ĐỘNG TRÌNH DUYỆT {pro_loai.upper()}] {pro_title.strip()[:70]}"
                                    body = f"""Kính gửi {pro_leader},

Chuyên viên {pro_staff} vừa chủ động soạn thảo và trình dự thảo văn bản đi lên hệ thống:
- Loại văn bản: {pro_loai}
- Tiêu đề / Trích yếu: {pro_title.strip()}
- Nội dung trình: {pro_note.strip() or '(Đính kèm file dự thảo)'}
- File đính kèm: {stored_draft or 'Không có'}
- Hạn mong muốn duyệt: {deadline_str or 'Theo sắp xếp của Lãnh đạo'}

Kính mời Lãnh đạo truy cập {PORTAL_URL} (mục Công văn -> 'Công văn đi' -> 'Lãnh đạo giao & Duyệt') để tải file đọc và phê duyệt.

Trân trọng.
"""
                                    ok_m, msg_m = send_system_email([ld_email], subj, body)
                                    m_note = f" ({msg_m})" if ok_m else f" (⚠️ {msg_m})"
                                else:
                                    m_note = f" (⚠️ Chưa có email của '{pro_leader}' trong file nhân sự)"
                                st.session_state["cv_di_staff_msg"] = f"📤 Đã gửi dự thảo '{pro_title.strip()}' trình {pro_leader}{m_note}"
                                st.rerun()
            filter_staff = st.selectbox("Lọc theo Chuyên viên:", ["Tất cả chuyên viên"] + uploader_names, key="flt_di_staff")

            active_di_df = df_cv_di[df_cv_di["Trạng thái xử lý"] != "Đã hoàn thành / Ban hành"].copy() if not df_cv_di.empty else pd.DataFrame()
            if filter_staff != "Tất cả chuyên viên" and not active_di_df.empty:
                active_di_df = active_di_df[
                    (active_di_df["Chuyên viên chủ trì"] == filter_staff) |
                    (active_di_df["Chuyên viên phối hợp"].str.contains(re.escape(filter_staff), na=False))
                ]

            if active_di_df.empty:
                st.success("🎉 Không có nhiệm vụ soạn thảo văn bản đi nào đang tồn đọng!")
            else:
                for idx, row in active_di_df.iterrows():
                    did = row["ID"]
                    cur_st = row["Trạng thái xử lý"]
                    with st.container(border=True):
                        col_l, col_r = st.columns([1.15, 1.35])
                        with col_l:
                            st.markdown(f"#### 📄 [{row['Loại văn bản']}] {row['Tiêu đề / Trích yếu dự thảo']}")
                            st.markdown(f"**Trạng thái:** :orange[**{cur_st}**]")
                            st.markdown(f"**Lãnh đạo giao:** `{row['Lãnh đạo giao việc']}` | **Chủ trì:** `{row['Chuyên viên chủ trì']}`")
                            if row.get("Chuyên viên phối hợp"):
                                st.markdown(f"**Phối hợp:** `{row['Chuyên viên phối hợp']}`")
                            st.markdown(f"**Hạn trình:** `{row['Hạn hoàn thành'] or 'Không ấn định'}`")
                            st.markdown(f"**Chỉ đạo ban đầu:** {row['Nội dung chỉ đạo soạn thảo']}")

                            if row.get("Hướng xử lý tiếp theo") or row.get("Ý kiến chỉ đạo của Lãnh đạo"):
                                st.warning(
                                    f"**📌 Chỉ đạo mới nhất từ Lãnh đạo ({row.get('Hướng xử lý tiếp theo', '')}):**\n\n"
                                    f"{row.get('Ý kiến chỉ đạo của Lãnh đạo', '')}"
                                )
                            ld_rev_f = row.get("File Lãnh đạo sửa trả về", "")
                            if ld_rev_f:
                                ld_rev_bytes = download_file_from_onedrive(DRAFT_CV_DI_FOLDER_PATH, ld_rev_f)
                                if ld_rev_bytes:
                                    st.download_button(
                                        label=f"⬇️ Tải file Lãnh đạo đã sửa ({ld_rev_f})",
                                        data=ld_rev_bytes,
                                        file_name=ld_rev_f,
                                        type="primary",
                                        key=f"dl_di_ld_rev_{did}"
                                    )

                            ref_f = row.get("File tài liệu giao việc", "")
                            if ref_f:
                                ref_bytes = download_file_from_onedrive(DRAFT_CV_DI_FOLDER_PATH, ref_f)
                                if ref_bytes:
                                    st.download_button(
                                        label=f"⬇️ Tải tài liệu gợi ý ({ref_f})",
                                        data=ref_bytes,
                                        file_name=ref_f,
                                        key=f"dl_di_ref_{did}"
                                    )
                            if st.session_state.get("admin_logged_in", False):
                                with st.expander("🔄 Gửi đè file Lãnh đạo sửa (nếu file trước bị sai)"):
                                    replace_f = st.file_uploader(
                                        "Chọn file đúng để thay thế:",
                                        type=["docx", "doc", "pdf", "xlsx", "xls", "zip"],
                                        key=f"rep_ld_f_{did}"
                                    )
                                    if st.button("💾 Cập nhật & Đè file mới", key=f"btn_rep_ld_{did}"):
                                        if replace_f is None:
                                            st.warning("Vui lòng chọn file mới trước khi bấm cập nhật.")
                                        else:
                                            with st.spinner("Đang tải file mới và cập nhật..."):
                                                new_ld_name = replace_f.name
                                                upload_file_to_onedrive(
                                                    replace_f.getvalue(),
                                                    DRAFT_CV_DI_FOLDER_PATH,
                                                    new_ld_name,
                                                    replace_f.type or "application/octet-stream"
                                                )
                                                df_cur = read_cv_di_excel()
                                                m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(did)].tolist()
                                                if m_idx:
                                                    df_cur.at[m_idx[0], "File Lãnh đạo sửa trả về"] = new_ld_name
                                                    df_cur.at[m_idx[0], "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                                                    if save_cv_di_excel(df_cur):
                                                        st.session_state["cv_di_staff_msg"] = f"✅ Đã gửi đè file mới: {new_ld_name}"
                                                        st.rerun()

                            is_leader_cur = st.session_state.get("admin_logged_in", False)
                            can_del_cur = is_leader_cur or (cur_st != "Đã hoàn thành / Ban hành")
                            if can_del_cur:
                                def _do_del_di(_id=did, _title=row["Tiêu đề / Trích yếu dự thảo"]):
                                    df_cur = read_cv_di_excel()
                                    df_new = df_cur[df_cur["ID"].astype(str).str.strip() != str(_id)].copy()
                                    if save_cv_di_excel(df_new):
                                        st.session_state["cv_di_staff_msg"] = f"🗑️ Đã xóa '{_title}'."
                                render_delete_with_confirm(
                                    unique_key=f"cvdi_{did}",
                                    label_item=f"Công văn đi '{row['Tiêu đề / Trích yếu dự thảo']}'",
                                    on_confirm_delete=_do_del_di,
                                    btn_label="🗑️ Xóa dự thảo / nhiệm vụ này",
                                )
                            if cur_st == "Chờ chuyên viên nhận việc":
                                if st.button("✅ Xác nhận đã nhận nhiệm vụ", type="primary", key=f"ack_di_{did}"):
                                    df_cur = read_cv_di_excel()
                                    m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(did)].tolist()
                                    if m_idx:
                                        df_cur.at[m_idx[0], "Trạng thái xử lý"] = "Đang soạn thảo dự thảo"
                                        df_cur.at[m_idx[0], "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                                        if save_cv_di_excel(df_cur):
                                            st.session_state["cv_di_staff_msg"] = f"✅ Đã xác nhận nhận việc soạn thảo '{row['Tiêu đề / Trích yếu dự thảo']}'."
                                            st.rerun()

                        with col_r:
                            st.markdown("**📤 Nộp bản dự thảo / Báo cáo kết quả bước tiếp theo trình Lãnh đạo**")
                            rep_note = st.text_area(
                                "Nội dung trình duyệt / Kết quả lấy ý kiến / Số văn bản ban hành:",
                                value=row.get("Báo cáo của chuyên viên", ""),
                                height=85,
                                key=f"rep_di_note_{did}"
                            )
                            up_draft = st.file_uploader(
                                "Đính kèm file dự thảo hoặc bản đã hoàn thiện (Word, PDF, Excel...):",
                                type=["docx", "doc", "pdf", "xlsx", "xls", "zip"],
                                key=f"up_di_file_{did}"
                            )
                            if row.get("File dự thảo nộp"):
                                st.caption(f"📎 File đã nộp trước đó: `{row['File dự thảo nộp']}`")

                            b_sub1, b_sub2 = st.columns([1.4, 1.2])
                            with b_sub1:
                                send_to_ld = st.button("📤 Trình Lãnh đạo xét duyệt", type="primary", key=f"sub_di_ld_{did}")
                            with b_sub2:
                                mark_done = st.button("🏁 Xác nhận đã ban hành xong", key=f"done_di_{did}")

                            if send_to_ld:
                                if not rep_note.strip() and up_draft is None and not row.get("File dự thảo nộp"):
                                    st.warning("⚠️ Vui lòng đính kèm file dự thảo hoặc nhập nội dung trình duyệt.")
                                else:
                                    with st.spinner("Đang tải dự thảo lên hệ thống và gửi thông báo cho Lãnh đạo..."):
                                        stored_draft = row.get("File dự thảo nộp", "")
                                        if up_draft is not None:
                                            base_name, ext = re.sub(r"^CVDI_\d+_\d+_(GOIY_|DUTHAO_)+", "", up_draft.name).rsplit(".", 1)
                                            base_name = re.sub(r"\s*\(Edited by [^)]+\)\s*$", "", base_name).strip()
                                            short_staff_name = row["Chuyên viên chủ trì"].strip().split()[-1]
                                            stored_draft = f"{base_name} (Edited by {short_staff_name}).{ext}"
                                            upload_file_to_onedrive(
                                                up_draft.getvalue(),
                                                DRAFT_CV_DI_FOLDER_PATH,
                                                stored_draft,
                                                up_draft.type or "application/octet-stream"
                                            )

                                        df_cur = read_cv_di_excel()
                                        m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(did)].tolist()
                                        if m_idx:
                                            ri = m_idx[0]
                                            df_cur.at[ri, "Trạng thái xử lý"] = "Chờ Lãnh đạo xét duyệt"
                                            df_cur.at[ri, "Báo cáo của chuyên viên"] = rep_note.strip()
                                            df_cur.at[ri, "File dự thảo nộp"] = stored_draft
                                            df_cur.at[ri, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                                            if save_cv_di_excel(df_cur):
                                                ld_name = row.get("Lãnh đạo giao việc", "")
                                                ld_email = staff_email_map.get(ld_name, "")
                                                m_note = ""
                                                if ld_email and "@" in ld_email:
                                                    subj = f"📑 [CHỜ DUYỆT DỰ THẢO {row['Loại văn bản'].upper()}] {row['Tiêu đề / Trích yếu dự thảo'][:70]}"
                                                    body = f"""Kính gửi {ld_name},

Chuyên viên {row['Chuyên viên chủ trì']} vừa trình dự thảo văn bản đi lên hệ thống:
- Loại văn bản: {row['Loại văn bản']}
- Tiêu đề / Trích yếu: {row['Tiêu đề / Trích yếu dự thảo']}
- Nội dung trình: {rep_note.strip() or '(Đính kèm file dự thảo)'}
- File đính kèm: {stored_draft or 'Không có'}

Kính mời Lãnh đạo truy cập {PORTAL_URL} (mục Công văn -> 'Công văn đi' -> 'Lãnh đạo giao & Duyệt') để tải file đọc và phê duyệt.

Trân trọng.
"""
                                                    ok_m, msg_m = send_system_email([ld_email], subj, body)
                                                    m_note = f" ({msg_m})" if ok_m else f" (⚠️ {msg_m})"
                                                else:
                                                    m_note = f" (⚠️ Chưa có email của '{ld_name}' trong file nhân sự)"
                                                st.session_state["cv_di_staff_msg"] = f"📤 Đã gửi dự thảo '{row['Tiêu đề / Trích yếu dự thảo']}' trình {ld_name}{m_note}"
                                                st.rerun()

                            if mark_done:
                                df_cur = read_cv_di_excel()
                                m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(did)].tolist()
                                if m_idx:
                                    ri = m_idx[0]
                                    df_cur.at[ri, "Trạng thái xử lý"] = "Đã hoàn thành / Ban hành"
                                    if rep_note.strip():
                                        df_cur.at[ri, "Báo cáo của chuyên viên"] = rep_note.strip()
                                    df_cur.at[ri, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                                    if save_cv_di_excel(df_cur):
                                        st.session_state["cv_di_staff_msg"] = f"🏁 Đã cập nhật hoàn thành / ban hành cho '{row['Tiêu đề / Trích yếu dự thảo']}'."
                                        st.rerun()

        with sub_cv_di_ai:
            import time

            GEMINI_MODEL_CHAIN = [
                "gemini-3.5-flash-lite",
                "gemini-2.5-flash",
                "gemini-2.0-flash",
            ]

            def _call_gemini_fallback(api_key: str, contents, config=None):
                client = genai.Client(api_key=api_key)
                last_err = None
                for model_name in GEMINI_MODEL_CHAIN:
                    for attempt in range(2):
                        try:
                            if config is not None:
                                return client.models.generate_content(
                                    model=model_name, contents=contents, config=config
                                )
                            return client.models.generate_content(
                                model=model_name, contents=contents
                            )
                        except Exception as e:
                            last_err = e
                            err_str = str(e)
                            if "503" in err_str or "UNAVAILABLE" in err_str or "429" in err_str:
                                time.sleep(1.5 * (attempt + 1))
                                continue
                            raise e
                raise last_err

            def _extract_parts(file_bytes: bytes, filename: str, max_pages: int = 5) -> list:
                parts = []
                lower = filename.lower()
                if lower.endswith(".pdf"):
                    doc = fitz.open(stream=file_bytes, filetype="pdf")
                    text_chunks = []
                    for i in range(min(len(doc), max_pages)):
                        page_txt = doc[i].get_text("text").strip()
                        if len(page_txt) >= 80:
                            text_chunks.append(f"--- Trang {i+1} ---\n{page_txt}")
                        else:
                            pix = doc[i].get_pixmap(dpi=120)
                            parts.append(types.Part.from_bytes(data=pix.tobytes("png"), mime_type="image/png"))
                    if text_chunks:
                        parts.insert(0, f"Nội dung trích xuất từ {filename}:\n" + "\n".join(text_chunks))
                elif lower.endswith(".docx"):
                    doc_text = extract_text_from_uploaded_doc(file_bytes, filename)
                    if doc_text.strip():
                        parts.append(f"Nội dung file {filename}:\n{doc_text}")
                elif lower.endswith(".txt"):
                    txt = file_bytes.decode("utf-8", errors="ignore").strip()
                    if txt:
                        parts.append(f"Nội dung file {filename}:\n{txt}")
                return parts

            st.markdown("""
            <style>
            .paper-preview {
                background: #ffffff;
                border: 1px solid #d1d5db;
                border-radius: 10px;
                padding: 28px 34px;
                box-shadow: 0 2px 10px rgba(0,0,0,0.06);
                font-family: "Times New Roman", Georgia, serif;
                font-size: 15px;
                line-height: 1.65;
                color: #111827;
                max-height: 560px;
                overflow-y: auto;
            }
            .paper-preview h1, .paper-preview h2, .paper-preview h3 {
                font-family: "Times New Roman", Georgia, serif;
                color: #0f172a;
            }
            </style>
            """, unsafe_allow_html=True)

            st.markdown('<div class="table-title">✍️ Studio Soạn thảo văn bản (AI) — Phong cách NotebookLM</div>', unsafe_allow_html=True)
            st.caption("Nguồn tham khảo chỉ lưu trong bộ nhớ tạm (RAM). AI chỉ học bố cục & giọng văn từ mẫu, không chép nguyên văn nội dung cũ.")

            col_src, col_studio = st.columns([0.95, 1.55])

            with col_src:
                with st.container(border=True):
                    st.markdown("##### 📚 Nguồn tham khảo / Văn bản mẫu")
                    dr_tpls = st.file_uploader(
                        "Tải 1 hoặc nhiều file (.docx, .pdf, .txt):",
                        type=["docx", "pdf", "txt"],
                        accept_multiple_files=True,
                        key="ai_dr_tpls_multi"
                    )
                    if dr_tpls:
                        st.caption(f"Đã nạp **{len(dr_tpls)}** nguồn tạm:")
                        for f in dr_tpls:
                            st.markdown(f"- `📄 {f.name}`")

                    st.markdown("---")
                    st.markdown("##### 📝 Yêu cầu soạn thảo mới")
                    dr_type = st.selectbox(
                        "Loại văn bản (*):",
                        ["Công văn", "Kế hoạch", "Thông báo", "Thư mời", "Báo cáo", "Biên bản", "Quyết định"],
                        key="ai_dr_type"
                    )
                    dr_time = st.text_input("Thời gian:", placeholder="VD: 08h30 ngày 28/12/2026", key="ai_dr_time")
                    dr_loc = st.text_input("Địa điểm:", placeholder="VD: Phòng Hội thảo - Tòa nhà K", key="ai_dr_loc")
                    dr_deadline = st.text_input("Thời hạn (deadline):", placeholder="VD: Trước 16h00 ngày 25/12/2026", key="ai_dr_deadline")
                    dr_content = st.text_area(
                        "Nội dung chính (*):",
                        height=120,
                        placeholder="Ghi rõ mục đích, thành phần, các đầu việc cần có trong văn bản mới...",
                        key="ai_dr_content"
                    )
                    dr_extra = st.text_input("Kính gửi / Nơi nhận / Ghi chú:", placeholder="VD: Trưởng các đơn vị thuộc và trực thuộc", key="ai_dr_extra")

                    if st.button("✨ Tạo bản thảo mới", type="primary", use_container_width=True, key="btn_ai_draft"):
                        if not dr_content.strip():
                            st.warning("⚠️ Vui lòng nhập mục Nội dung chính để AI soạn thảo.")
                        else:
                            api_key = st.secrets.get("gemini", {}).get("api_key", "")
                            if not api_key:
                                st.error("⚠️ Chưa cấu hình [gemini] api_key trong Secrets.")
                            else:
                                with st.spinner(f"🤖 AI đang đọc nguồn & soạn {dr_type} mới..."):
                                    try:
                                        contents = []
                                        has_sources = False
                                        if dr_tpls:
                                            for f in dr_tpls:
                                                p = _extract_parts(f.getvalue(), f.name, max_pages=5)
                                                if p:
                                                    has_sources = True
                                                    contents.extend(p)

                                        if has_sources:
                                            template_rule = (
                                                "Các tài liệu trên chỉ dùng làm NGUỒN THAM KHẢO VỀ BỐ CỤC, CẤU TRÚC MỤC VÀ VĂN PHONG HÀNH CHÍNH. "
                                                "TUYỆT ĐỐI KHÔNG sao chép nguyên văn tên sự kiện cũ, ngày tháng cũ, địa điểm cũ hoặc số liệu cũ từ tài liệu mẫu. "
                                                "Hãy viết lại hoàn toàn nội dung mới theo đúng thông tin đầu vào bên dưới."
                                            )
                                        else:
                                            template_rule = (
                                                "Soạn thảo đầy đủ thể thức văn bản hành chính Việt Nam theo Nghị định 30/2020/NĐ-CP "
                                                "(Quốc hiệu, Tiêu ngữ, Tên cơ quan: ĐẠI HỌC Y DƯỢC TP. HỒ CHÍ MINH / PHÒNG HÀNH CHÍNH TỔNG HỢP, "
                                                "Số ký hiệu dự thảo, Địa danh & ngày tháng, Tên loại văn bản, Nội dung, Nơi nhận, Chữ ký)."
                                            )

                                        prompt = f"""
                                        Bạn là chuyên viên soạn thảo văn bản hành chính tại Đại học Y Dược TP.HCM (Phòng Hành chính Tổng hợp).
                                        Hãy soạn thảo mới hoàn chỉnh một văn bản loại: **{dr_type}**.

                                        THÔNG TIN MỚI BẮT BUỘC SỬ DỤNG:
                                        - Thời gian: {dr_time.strip() or '(Chưa ghi cụ thể)'}
                                        - Địa điểm: {dr_loc.strip() or '(Chưa ghi cụ thể)'}
                                        - Nội dung chính: {dr_content.strip()}
                                        - Thời hạn (Deadline): {dr_deadline.strip() or '(Chưa ghi cụ thể)'}
                                        - Kính gửi / Nơi nhận / Ghi chú bổ sung: {dr_extra.strip() or '(Tự đề xuất phù hợp)'}

                                        QUY TẮC QUAN TRỌNG:
                                        {template_rule}
                                        - Trình bày bằng Markdown sạch đẹp (in đậm tiêu đề/mục, gạch đầu dòng rõ ràng) để hiển thị như một trang văn bản chuyên nghiệp.
                                        - Không thêm lời chào hay giải thích bên ngoài.
                                        """
                                        contents.append(prompt)

                                        resp = _call_gemini_fallback(
                                            api_key=api_key,
                                            contents=contents,
                                            config=types.GenerateContentConfig(temperature=0.45)
                                        )
                                        st.session_state["ai_draft_text"] = resp.text
                                        st.session_state["ai_draft_type"] = dr_type
                                        st.session_state["ai_draft_history"] = [
                                            {"role": "assistant", "content": f"Đã soạn xong bản thảo **{dr_type}** mới theo thông tin bạn nhập."}
                                        ]
                                        st.rerun()
                                    except Exception as e:
                                        st.error(f"Lỗi AI soạn thảo văn bản: {e}")

            with col_studio:
                with st.container(border=True):
                    h_c1, h_c2, h_c3 = st.columns([1.6, 1.1, 0.9])
                    with h_c1:
                        st.markdown("##### 📄 Bản thảo xem trước")
                    if "ai_draft_text" in st.session_state and st.session_state["ai_draft_text"]:
                        cur_draft = st.session_state["ai_draft_text"]
                        cur_dtype = st.session_state.get("ai_draft_type", dr_type)

                        with h_c2:
                            st.download_button(
                                "⬇️ Tải Word (.docx)",
                                data=build_draft_docx(cur_draft),
                                file_name=f"Ban_thao_{re.sub(r'[^a-zA-Z0-9]', '_', cur_dtype)}_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                type="primary",
                                use_container_width=True,
                                key="btn_dl_ai_draft"
                            )
                        with h_c3:
                            if st.button("🗑️ Xóa", use_container_width=True, key="btn_clear_draft"):
                                st.session_state.pop("ai_draft_text", None)
                                st.session_state.pop("ai_draft_type", None)
                                st.session_state.pop("ai_draft_history", None)
                                st.rerun()

                        tab_view, tab_edit = st.tabs(["👁️ Xem dạng văn bản", "✏️ Sửa trực tiếp"])
                        with tab_view:
                            st.markdown(f'<div class="paper-preview">\n\n{cur_draft}\n\n</div>', unsafe_allow_html=True)
                        with tab_edit:
                            edited_txt = st.text_area(
                                "Chỉnh tay trực tiếp (Markdown):",
                                value=cur_draft,
                                height=440,
                                label_visibility="collapsed",
                                key="ai_draft_manual_edit"
                            )
                            if st.button("💾 Áp dụng chỉnh sửa tay", key="btn_apply_manual_edit"):
                                st.session_state["ai_draft_text"] = edited_txt
                                st.rerun()

                        st.markdown("---")
                        st.markdown("###### 💬 Trao đổi chỉnh sửa với AI (giống NotebookLM)")
                        for msg in st.session_state.get("ai_draft_history", [])[-4:]:
                            with st.chat_message(msg["role"]):
                                st.markdown(msg["content"])

                        chat_req = st.text_input(
                            "Nhập yêu cầu sửa tiếp...",
                            key="ai_draft_chat_input",
                            label_visibility="collapsed",
                            placeholder="VD: 'Viết ngắn gọn lại mục 2', 'Thêm nơi nhận Ban Giám hiệu'..."
                        )
                        if st.button("🔄 Gửi yêu cầu sửa", key="btn_revise_draft"):
                            if chat_req.strip():
                                api_key = st.secrets.get("gemini", {}).get("api_key", "")
                                if not api_key:
                                    st.error("⚠️ Chưa cấu hình [gemini] api_key trong Secrets.")
                                else:
                                    with st.spinner("🤖 AI đang cập nhật bản thảo..."):
                                        try:
                                            rev_prompt = f"""
                                            Bạn là chuyên viên soạn thảo văn bản hành chính tại Đại học Y Dược TP.HCM.
                                            Dưới đây là bản thảo **{cur_dtype}** hiện tại:
                                            ---
                                            {cur_draft}
                                            ---
                                            YÊU CẦU CHỈNH SỬA CỦA NGƯỜI DÙNG:
                                            "{chat_req.strip()}"

                                            Hãy cập nhật lại bản thảo theo đúng yêu cầu trên, giữ nguyên các phần đã ổn định và thể thức hành chính chuẩn.
                                            Trình bày bằng Markdown sạch đẹp, chỉ trả về toàn bộ văn bản sau khi chỉnh sửa.
                                            """
                                            resp_rev = _call_gemini_fallback(
                                                api_key=api_key,
                                                contents=rev_prompt,
                                                config=types.GenerateContentConfig(temperature=0.3)
                                            )
                                            st.session_state["ai_draft_text"] = resp_rev.text
                                            hist = st.session_state.get("ai_draft_history", [])
                                            hist.append({"role": "user", "content": chat_req.strip()})
                                            hist.append({"role": "assistant", "content": "Đã cập nhật bản thảo theo yêu cầu mới."})
                                            st.session_state["ai_draft_history"] = hist
                                            st.rerun()
                                        except Exception as e:
                                            st.error(f"Lỗi AI chỉnh sửa bản thảo: {e}")
                    else:
                        st.info("👈 Tải văn bản mẫu/nguồn tham khảo (nếu có), nhập thông tin bên trái rồi bấm **Tạo bản thảo mới** để xem kết quả định dạng đẹp tại đây.")

    elif menu_cv_di == lbl_di_3:
        if not check_vanban_auth(require_leader=False):
            st.stop()

        st.markdown('<div class="table-title">📋 Sổ theo dõi & Tra cứu tiến độ Công văn đi (Mới nhất trên cùng)</div>', unsafe_allow_html=True)
        if df_cv_di.empty:
            st.info("Chưa có dữ liệu Công văn đi nào trên hệ thống.")
        else:
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Tổng CV đi", len(df_cv_di))
            m2.metric("Đang soạn / Xử lý tiếp", num_di_in_progress)
            m3.metric("Chờ Lãnh đạo duyệt", num_di_wait_approve)
            m4.metric("Đã hoàn thành / Ban hành", len(df_cv_di[df_cv_di["Trạng thái xử lý"] == "Đã hoàn thành / Ban hành"]))

            f1, f2, f3 = st.columns([1.2, 1.2, 1.6])
            with f1:
                flt_loai = st.selectbox("Lọc theo Loại văn bản:", ["Tất cả"] + sorted(df_cv_di["Loại văn bản"].unique().tolist()), key="s_di_loai")
            with f2:
                flt_st = st.selectbox("Lọc theo Trạng thái:", ["Tất cả"] + sorted(df_cv_di["Trạng thái xử lý"].unique().tolist()), key="s_di_st")
            with f3:
                kw_di = st.text_input("Tìm kiếm từ khóa tiêu đề / chuyên viên:", key="s_di_kw")

            view_di = df_cv_di.copy()
            if flt_loai != "Tất cả":
                view_di = view_di[view_di["Loại văn bản"] == flt_loai]
            if flt_st != "Tất cả":
                view_di = view_di[view_di["Trạng thái xử lý"] == flt_st]
            if kw_di.strip():
                k = kw_di.strip().lower()
                view_di = view_di[
                    view_di["Tiêu đề / Trích yếu dự thảo"].str.lower().str.contains(k, na=False) |
                    view_di["Chuyên viên chủ trì"].str.lower().str.contains(k, na=False)
                ]

            cols_show = [
                "Loại văn bản", "Tiêu đề / Trích yếu dự thảo", "Lãnh đạo giao việc",
                "Chuyên viên chủ trì", "Hạn hoàn thành", "Trạng thái xử lý",
                "Hướng xử lý tiếp theo", "Ý kiến chỉ đạo của Lãnh đạo", "Thời gian cập nhật"
            ]
            st.dataframe(view_di[cols_show], use_container_width=True, hide_index=True)

            out_di_xls = BytesIO()
            with pd.ExcelWriter(out_di_xls, engine="openpyxl") as writer:
                view_di[cols_show].to_excel(writer, index=False)
            st.download_button(
                "⬇️ Tải bảng theo dõi công văn đi (Excel)",
                data=out_di_xls.getvalue(),
                file_name=f"Theo_doi_cong_van_di_PHCTH_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            st.markdown("---")
            show_done_di = st.checkbox(
                "✅ Hiển thị danh sách thẻ Công văn đi đã duyệt / đã ban hành (kèm nút tải file)",
                value=True,
                key="chk_show_done_di"
            )
            if show_done_di:
                done_di_df = view_di[view_di["Trạng thái xử lý"] == "Đã hoàn thành / Ban hành"].copy()
                if done_di_df.empty:
                    st.info("Chưa có công văn đi nào ở trạng thái 'Đã hoàn thành / Ban hành' trong kết quả lọc hiện tại.")
                else:
                    st.caption(f"Tìm thấy **{len(done_di_df)}** công văn đi đã hoàn thành / ban hành:")
                    is_ld_di = st.session_state.get("admin_logged_in", False)
                    for _, row in done_di_df.iterrows():
                        did = row["ID"]
                        with st.container(border=True):
                            c_i1, c_i2 = st.columns([2.3, 1.4])
                            with c_i1:
                                st.markdown(f"**📄 [{row['Loại văn bản']}] {row['Tiêu đề / Trích yếu dự thảo']}**")
                                st.caption(
                                    f"Chủ trì: **{row.get('Chuyên viên chủ trì', '')}** | "
                                    f"Lãnh đạo duyệt: **{row.get('Lãnh đạo giao việc', '')}** | "
                                    f"Cập nhật: `{row.get('Thời gian cập nhật', '')}`"
                                )
                                if row.get("Ý kiến chỉ đạo của Lãnh đạo"):
                                    st.success(f"✅ **Ý kiến Lãnh đạo:** {row['Ý kiến chỉ đạo của Lãnh đạo']}")
                            with c_i2:
                                draft_f = row.get("File dự thảo nộp", "")
                                if draft_f:
                                    if st.button("📥 Lấy file dự thảo đã nộp", key=f"prep_done_di_dr_{did}", use_container_width=True):
                                        db = download_file_from_onedrive(DRAFT_CV_DI_FOLDER_PATH, draft_f)
                                        if db:
                                            st.session_state[f"done_di_dr_{did}"] = db
                                    if f"done_di_dr_{did}" in st.session_state:
                                        st.download_button(
                                            "⬇️ Tải file dự thảo",
                                            data=st.session_state[f"done_di_dr_{did}"],
                                            file_name=draft_f,
                                            key=f"dl_done_di_dr_{did}",
                                            use_container_width=True,
                                        )

                                rev_f = row.get("File Lãnh đạo sửa trả về", "")
                                if rev_f:
                                    if st.button("📥 Lấy file Lãnh đạo sửa", key=f"prep_done_di_rev_{did}", use_container_width=True):
                                        rb = download_file_from_onedrive(DRAFT_CV_DI_FOLDER_PATH, rev_f)
                                        if rb:
                                            st.session_state[f"done_di_rev_{did}"] = rb
                                    if f"done_di_rev_{did}" in st.session_state:
                                        st.download_button(
                                            "⬇️ Tải file Lãnh đạo sửa",
                                            data=st.session_state[f"done_di_rev_{did}"],
                                            file_name=rev_f,
                                            key=f"dl_done_di_rev_{did}",
                                            type="primary",
                                            use_container_width=True,
                                        )

                                if is_ld_di:
                                    with st.popover("↩️ Thu hồi duyệt / Yêu cầu sửa lại", use_container_width=True):
                                        fix_di_note = st.text_area(
                                            "Lý do thu hồi / nội dung cần sửa:",
                                            key=f"fix_di_note_{did}",
                                            height=80,
                                        )
                                        if st.button("✅ Xác nhận thu hồi", key=f"btn_fix_di_{did}", type="primary", use_container_width=True):
                                            if not fix_di_note.strip():
                                                st.warning("Vui lòng nhập lý do cần sửa.")
                                            else:
                                                df_cur = read_cv_di_excel()
                                                m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(did)].tolist()
                                                if m_idx:
                                                    ri = m_idx[0]
                                                    stamp = datetime.now().strftime("%d/%m/%Y %H:%M")
                                                    old_cmt = clean_text(df_cur.at[ri, "Ý kiến chỉ đạo của Lãnh đạo"])
                                                    df_cur.at[ri, "Trạng thái xử lý"] = "Yêu cầu chỉnh sửa / làm lại"
                                                    df_cur.at[ri, "Hướng xử lý tiếp theo"] = "🔄 Thu hồi duyệt - Yêu cầu chỉnh sửa lại"
                                                    df_cur.at[ri, "Ý kiến chỉ đạo của Lãnh đạo"] = f"[Thu hồi duyệt {stamp}] {fix_di_note.strip()}" + (f"\n---\n{old_cmt}" if old_cmt else "")
                                                    df_cur.at[ri, "Thời gian cập nhật"] = stamp
                                                    if save_cv_di_excel(df_cur):
                                                        st.success(f"Đã thu hồi duyệt '{row['Tiêu đề / Trích yếu dự thảo']}'!")
                                                        st.rerun()
            
    elif menu_cv_di == lbl_di_4:
        if not check_vanban_auth(require_leader=False):
            st.stop()

        import time
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

        LUU_VB_DI_EXCEL_PATH = "OGSM/CONGVAN/TAP_LUU_VAN_BAN_DI.xlsx"
        LUU_VB_DI_FOLDER_PATH = "OGSM/CONGVAN/FILE_LUU_VB_DI"
        LUU_VB_DI_COLUMNS = [
            "ID",
            "SỐ VB",
            "LOẠI VB",
            "ĐƠN VỊ SOẠN THẢO VB",
            "NGÀY THÁNG VB",
            "TRÍCH YẾU NỘI DUNG VB",
            "ĐƠN VỊ NHẬN",
            "NGƯỜI KÝ",
            "GHI CHÚ",
            "TÊN FILE PDF",
            "NGƯỜI LƯU",
            "THỜI GIAN CẬP NHẬT",
        ]
        LOAI_VB_OPTIONS = [
            "Quyết định", "Thông báo", "Kế hoạch", "Báo cáo",
            "Công văn", "Tờ trình", "Quy chế", "Hướng dẫn", "Khác"
        ]

        def _save_luu_vb(df_save: pd.DataFrame) -> bool:
            return save_excel_onedrive(df_save.reindex(columns=LUU_VB_DI_COLUMNS, fill_value=""), LUU_VB_DI_EXCEL_PATH)

        def _read_luu_vb() -> pd.DataFrame:
            return read_excel_onedrive(LUU_VB_DI_EXCEL_PATH, LUU_VB_DI_COLUMNS, _save_luu_vb)

        def _ai_extract_luu_vb(file_bytes: bytes, mime_type: str, file_name: str = "") -> tuple[dict, str]:
            prompt = """
Bạn là chuyên viên văn thư tại Đại học Y Dược TP. Hồ Chí Minh (ĐHYD TPHCM).
Hãy đọc kỹ văn bản đi đính kèm (tập trung trang đầu và trang cuối có chữ ký/con dấu/nơi nhận) và trích xuất CHÍNH XÁC dưới dạng JSON gồm đúng các khóa sau:
{
  "so_vb": "Số và ký hiệu văn bản, ví dụ: 6152/TB-ĐHYD, 5656/QĐ-ĐHYD, 2661/ĐHYD-HC, 5956/BC-ĐHYD",
  "loai_vb": "Chọn 1 trong: Quyết định, Thông báo, Kế hoạch, Báo cáo, Công văn, Tờ trình, Quy chế, Hướng dẫn, Khác",
  "don_vi_soan_thao": "Đơn vị soạn thảo dựa vào ký hiệu sau dấu gạch hoặc dòng 'Lưu: VT, ...' ở Nơi nhận (VD: HC, ĐTĐH, HTĐN, KHTC, TCNS, TCCB, KHCN...)",
  "ngay_vb": "Ngày tháng năm ban hành theo định dạng dd/mm/yyyy (ví dụ: 21/12/2026)",
  "trich_yeu": "Trích yếu nội dung ngắn gọn, rõ ràng của văn bản",
  "don_vi_nhan": "Kính gửi hoặc các đơn vị chính tại mục Nơi nhận (ngăn cách bởi dấu phẩy)",
  "nguoi_ky": "Họ tên người ký và chức danh ngắn gọn (ví dụ: Trần Diệp Tuấn - Hiệu trưởng, Nguyễn Phúc Hậu - Q.TP HCTH)",
  "ghi_chu": "Ghi chú ngắn nếu có (căn cứ văn bản nào, ngày hiệu lực, TL. Hiệu trưởng...)"
}
Chỉ trả về JSON thuần, không bọc markdown, không giải thích thêm.
"""
            api_key = (
                st.secrets.get("GEMINI_API_KEY")
                or st.secrets.get("GOOGLE_API_KEY")
                or ""
            )
            if not api_key and "gemini" in st.secrets:
                api_key = st.secrets["gemini"].get("api_key", "")
            if not api_key:
                return {}, "Chưa cấu hình GEMINI_API_KEY trong st.secrets."

            client = genai.Client(api_key=api_key)
            part = types.Part.from_bytes(data=file_bytes, mime_type=mime_type or "application/pdf")
            models_try = ["gemini-2.5-flash", "gemini-3.5-flash-lite", "gemini-2.0-flash"]
            last_err = ""
            for m_name in models_try:
                try:
                    resp = client.models.generate_content(
                        model=m_name,
                        contents=[part, prompt],
                    )
                    raw_text = (resp.text or "").strip()
                    m_json = re.search(r"\{.*\}", raw_text, re.DOTALL)
                    if m_json:
                        return json.loads(m_json.group(0)), ""
                    last_err = f"Model {m_name} trả về không đúng JSON: {raw_text[:120]}"
                except Exception as e:
                    last_err = f"Lỗi {m_name}: {e}"
            return {}, last_err

        def _export_luu_vb_excel(df_export: pd.DataFrame, title: str = "TẬP LƯU VĂN BẢN ĐI") -> bytes:
            wb = Workbook()
            ws = wb.active
            ws.title = "LuuVanBanDi"

            ws.merge_cells("A1:H1")
            c_title = ws["A1"]
            c_title.value = title
            c_title.font = Font(name="Times New Roman", size=14, bold=True)
            c_title.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[1].height = 28

            headers = [
                "STT", "SỐ VB", "LOẠI VB / ĐƠN VỊ\nSOẠN THẢO VB", "NGÀY THÁNG\nVB",
                "TRÍCH YẾU NỘI DUNG VB", "ĐƠN VỊ NHẬN", "NGƯỜI KÝ", "GHI CHÚ"
            ]
            thin = Side(style="thin", color="000000")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            header_fill = PatternFill("solid", fgColor="D9E1F2")
            month_fill = PatternFill("solid", fgColor="F2F2F2")

            ws.append(headers)
            for col_idx in range(1, 9):
                cell = ws.cell(row=2, column=col_idx)
                cell.font = Font(name="Times New Roman", size=11, bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.fill = header_fill
                cell.border = border
            ws.row_dimensions[2].height = 30

            df_tmp = df_export.copy()
            df_tmp["_dt"] = pd.to_datetime(df_tmp["NGÀY THÁNG VB"], format="%d/%m/%Y", errors="coerce")
            df_tmp = df_tmp.sort_values(by=["_dt", "SỐ VB"], ascending=[True, True], na_position="last")

            cur_row = 3
            last_month = None
            stt = 1
            for _, r in df_tmp.iterrows():
                dt = r["_dt"]
                m_label = f"THÁNG {dt.month:02d}/{dt.year}" if pd.notna(dt) else "CHƯA RÕ THÁNG"
                if m_label != last_month:
                    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=8)
                    mc = ws.cell(row=cur_row, column=1, value=m_label)
                    mc.font = Font(name="Times New Roman", size=11, bold=True)
                    mc.fill = month_fill
                    mc.alignment = Alignment(horizontal="left", vertical="center")
                    for ci in range(1, 9):
                        ws.cell(row=cur_row, column=ci).border = border
                    cur_row += 1
                    last_month = m_label

                dv_info = f"[{r.get('LOẠI VB', '')}] {r.get('ĐƠN VỊ SOẠN THẢO VB', '')}".strip()
                ws.append([
                    stt,
                    r.get("SỐ VB", ""),
                    dv_info,
                    r.get("NGÀY THÁNG VB", ""),
                    r.get("TRÍCH YẾU NỘI DUNG VB", ""),
                    r.get("ĐƠN VỊ NHẬN", ""),
                    r.get("NGƯỜI KÝ", ""),
                    r.get("GHI CHÚ", ""),
                ])
                for ci in range(1, 9):
                    c = ws.cell(row=cur_row, column=ci)
                    c.font = Font(name="Times New Roman", size=10.5)
                    c.border = border
                    c.alignment = Alignment(
                        horizontal="center" if ci in (1, 2, 4) else "left",
                        vertical="center",
                        wrap_text=True,
                    )
                cur_row += 1
                stt += 1

            for i, w in enumerate([6, 18, 22, 14, 48, 26, 24, 24], start=1):
                ws.column_dimensions[chr(64 + i)].width = w

            bio = BytesIO()
            wb.save(bio)
            return bio.getvalue()

        st.markdown(
            '<div class="table-title">🗄️ Lưu trữ văn bản đi (Đơn vị gửi đến) & Báo cáo thống kê</div>',
            unsafe_allow_html=True,
        )
        tab_luu, tab_bc = st.tabs(["📥 Tải hàng loạt & AI tự đọc", "📊 Báo cáo thống kê & Xuất Excel"])

        with tab_luu:
            up_files = st.file_uploader(
                "Tải 1 hoặc nhiều văn bản đi đã ký ban hành (PDF/ảnh scan) — AI sẽ tự động đọc ngay khi tải lên:",
                type=["pdf", "png", "jpg", "jpeg"],
                accept_multiple_files=True,
                key="up_luu_vb_di_batch",
            )

            if "luu_batch_rows" not in st.session_state:
                st.session_state["luu_batch_rows"] = []
            if "luu_batch_sigs" not in st.session_state:
                st.session_state["luu_batch_sigs"] = set()
            if "luu_batch_file_map" not in st.session_state:
                st.session_state["luu_batch_file_map"] = {}

            if up_files:
                new_files = [
                    f for f in up_files
                    if f"{f.name}_{f.size}" not in st.session_state["luu_batch_sigs"]
                ]
                if new_files:
                    has_err = False
                    with st.status(f"AI đang tự động đọc {len(new_files)} file văn bản...", expanded=True) as status:
                        for f in new_files:
                            sig = f"{f.name}_{f.size}"
                            f_bytes = f.getvalue()
                            f_mime = f.type or "application/pdf"
                            st.write(f"Đang đọc: **{f.name}** ...")
                            extracted, err_msg = _ai_extract_luu_vb(f_bytes, f_mime, f.name)
                            if err_msg:
                                has_err = True
                                st.error(f"`{f.name}`: {err_msg}")
                            st.session_state["luu_batch_rows"].append({
                                "Chọn lưu": True,
                                "SỐ VB": extracted.get("so_vb", ""),
                                "LOẠI VB": extracted.get("loai_vb", "Công văn") if extracted.get("loai_vb") in LOAI_VB_OPTIONS else "Công văn",
                                "ĐƠN VỊ SOẠN THẢO VB": extracted.get("don_vi_soan_thao", ""),
                                "NGÀY THÁNG VB": extracted.get("ngay_vb", datetime.now().strftime("%d/%m/%Y")),
                                "TRÍCH YẾU NỘI DUNG VB": extracted.get("trich_yeu", ""),
                                "ĐƠN VỊ NHẬN": extracted.get("don_vi_nhan", ""),
                                "NGƯỜI KÝ": extracted.get("nguoi_ky", ""),
                                "GHI CHÚ": extracted.get("ghi_chu", ""),
                                "TÊN FILE PDF": f.name,
                            })
                            st.session_state["luu_batch_sigs"].add(sig)
                            st.session_state["luu_batch_file_map"][f.name] = (f_bytes, f_mime)
                        if has_err:
                            status.update(label="Đọc có lỗi — xem chi tiết bên dưới!", state="error", expanded=True)
                        else:
                            status.update(label=f"Đã đọc xong {len(new_files)} file!", state="complete", expanded=False)

            if st.session_state["luu_batch_rows"]:
                st.markdown("**Kiểm tra & chỉnh sửa nhanh trước khi lưu (có thể sửa trực tiếp trên bảng):**")
                df_edit_src = pd.DataFrame(st.session_state["luu_batch_rows"])
                df_edited = st.data_editor(
                    df_edit_src,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Chọn lưu": st.column_config.CheckboxColumn("Lưu?", default=True, width="small"),
                        "LOẠI VB": st.column_config.SelectboxColumn("LOẠI VB", options=LOAI_VB_OPTIONS),
                        "TRÍCH YẾU NỘI DUNG VB": st.column_config.TextColumn("TRÍCH YẾU NỘI DUNG VB", width="large"),
                    },
                    key="editor_luu_vb_di_batch",
                )

                c_b1, c_b2 = st.columns([1.4, 1])
                with c_b1:
                    if st.button("💾 Lưu tất cả các dòng đã chọn lên OneDrive", type="primary", key="btn_save_batch_luu"):
                        to_save = df_edited[df_edited["Chọn lưu"] == True].copy()
                        if to_save.empty:
                            st.warning("Chưa chọn dòng nào để lưu.")
                        else:
                            with st.spinner(f"Đang tải {len(to_save)} file và lưu vào Excel (tự kiểm tra trùng)..."):
                                df_luu = _read_luu_vb()
                                now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
                                user_save = st.session_state.get("current_user_name", "")
                                added_cnt = 0
                                updated_cnt = 0

                                def _norm(val):
                                    return str(val or "").strip().lower()

                                for idx_r, r in to_save.iterrows():
                                    so_vb = str(r.get("SỐ VB", "")).strip()
                                    ngay_vb = str(r.get("NGÀY THÁNG VB", "")).strip()
                                    fname = str(r.get("TÊN FILE PDF", "")).strip()

                                    if fname in st.session_state["luu_batch_file_map"]:
                                        fb, fm = st.session_state["luu_batch_file_map"][fname]
                                        upload_file_to_onedrive(fb, LUU_VB_DI_FOLDER_PATH, fname, fm)

                                    rec = {
                                        "SỐ VB": so_vb,
                                        "LOẠI VB": str(r.get("LOẠI VB", "Công văn")).strip(),
                                        "ĐƠN VỊ SOẠN THẢO VB": str(r.get("ĐƠN VỊ SOẠN THẢO VB", "")).strip(),
                                        "NGÀY THÁNG VB": ngay_vb,
                                        "TRÍCH YẾU NỘI DUNG VB": str(r.get("TRÍCH YẾU NỘI DUNG VB", "")).strip(),
                                        "ĐƠN VỊ NHẬN": str(r.get("ĐƠN VỊ NHẬN", "")).strip(),
                                        "NGƯỜI KÝ": str(r.get("NGƯỜI KÝ", "")).strip(),
                                        "GHI CHÚ": str(r.get("GHI CHÚ", "")).strip(),
                                        "TÊN FILE PDF": fname,
                                        "NGƯỜI LƯU": user_save,
                                        "THỜI GIAN CẬP NHẬT": now_str,
                                    }

                                    dup_idx = []
                                    if not df_luu.empty:
                                        cond_so_ngay = (
                                            (df_luu["SỐ VB"].apply(_norm) == _norm(so_vb)) &
                                            (df_luu["NGÀY THÁNG VB"].apply(_norm) == _norm(ngay_vb)) &
                                            (_norm(so_vb) != "")
                                        )
                                        cond_file = (
                                            (df_luu["TÊN FILE PDF"].apply(_norm) == _norm(fname)) &
                                            (_norm(fname) != "")
                                        )
                                        dup_idx = df_luu.index[cond_so_ngay | cond_file].tolist()

                                    if dup_idx:
                                        ri = dup_idx[0]
                                        for k, v in rec.items():
                                            df_luu.at[ri, k] = v
                                        updated_cnt += 1
                                    else:
                                        rec["ID"] = f"{int(time.time())}_{idx_r}"
                                        df_luu = pd.concat([df_luu, pd.DataFrame([rec])], ignore_index=True)
                                        added_cnt += 1

                                if _save_luu_vb(df_luu):
                                    st.session_state["luu_batch_rows"] = []
                                    st.session_state["luu_batch_sigs"] = set()
                                    st.session_state["luu_batch_file_map"] = {}
                                    st.success(f"✅ Hoàn tất! Thêm mới: {added_cnt} văn bản | Cập nhật đè (do trùng): {updated_cnt} văn bản.")
                                    st.rerun()
                with c_b2:
                    if st.button("🗑️ Xóa danh sách tạm", key="btn_clear_batch_luu"):
                        st.session_state["luu_batch_rows"] = []
                        st.session_state["luu_batch_sigs"] = set()
                        st.session_state["luu_batch_file_map"] = {}
                        st.rerun()

        with tab_bc:
            df_all = _read_luu_vb()
            if df_all.empty:
                st.info("Chưa có văn bản đi nào trong tập lưu.")
            else:
                df_all["_dt"] = pd.to_datetime(df_all["NGÀY THÁNG VB"], format="%d/%m/%Y", errors="coerce")
                cb1, cb2, cb3 = st.columns([1.2, 1.2, 1.4])
                mode = cb1.selectbox("Báo cáo theo:", ["Tất cả", "Theo Ngày", "Theo Tuần", "Theo Tháng", "Theo Năm"])
                loai_filter = cb2.multiselect("Lọc loại VB:", sorted(df_all["LOẠI VB"].dropna().unique().tolist()))

                df_f = df_all.copy()
                if loai_filter:
                    df_f = df_f[df_f["LOẠI VB"].isin(loai_filter)]

                today = datetime.now().date()
                title_export = "TẬP LƯU VĂN BẢN ĐI"

                if mode == "Theo Ngày":
                    sel_d = cb3.date_input("Chọn ngày:", value=today)
                    df_f = df_f[df_f["_dt"].dt.date == sel_d]
                    title_export = f"TẬP LƯU VĂN BẢN ĐI - NGÀY {sel_d.strftime('%d/%m/%Y')}"
                elif mode == "Theo Tuần":
                    sel_d = cb3.date_input("Chọn 1 ngày trong tuần:", value=today)
                    iso_y, iso_w, _ = sel_d.isocalendar()
                    df_f = df_f[
                        (df_f["_dt"].dt.isocalendar().year == iso_y) &
                        (df_f["_dt"].dt.isocalendar().week == iso_w)
                    ]
                    title_export = f"TẬP LƯU VĂN BẢN ĐI - TUẦN {iso_w}/{iso_y}"
                elif mode == "Theo Tháng":
                    c_m, c_y = cb3.columns(2)
                    sel_m = c_m.selectbox("Tháng", list(range(1, 13)), index=today.month - 1)
                    sel_y = c_y.number_input("Năm", value=today.year, min_value=2020, max_value=2035, step=1)
                    df_f = df_f[(df_f["_dt"].dt.month == sel_m) & (df_f["_dt"].dt.year == sel_y)]
                    title_export = f"TẬP LƯU VĂN BẢN ĐI - THÁNG {sel_m:02d}/{sel_y}"
                elif mode == "Theo Năm":
                    sel_y = cb3.number_input("Chọn năm:", value=today.year, min_value=2020, max_value=2035, step=1)
                    df_f = df_f[df_f["_dt"].dt.year == sel_y]
                    title_export = f"TẬP LƯU VĂN BẢN ĐI - NĂM {sel_y}"

                st.metric("Tổng số văn bản đi trong kỳ", len(df_f))
                show_cols = [c for c in LUU_VB_DI_COLUMNS if c not in ("ID", "THỜI GIAN CẬP NHẬT")]
                st.dataframe(df_f[show_cols], use_container_width=True, hide_index=True)

                if not df_f.empty:
                    xlsx_bytes = _export_luu_vb_excel(df_f, title=title_export)
                    st.download_button(
                        label="📥 Xuất báo cáo Excel (.xlsx)",
                        data=xlsx_bytes,
                        file_name=f"Bao_Cao_Luu_Van_Ban_Di_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        key="btn_dl_bc_luu_vb_di",
                    )

                st.markdown("---")
                st.markdown("#### 🔍 Xem / Tải file gốc từ OneDrive")
                df_view_files = df_f[df_f["TÊN FILE PDF"].astype(str).str.strip() != ""].copy()
                if df_view_files.empty:
                    st.caption("Không có file đính kèm nào trong danh sách đang lọc.")
                else:
                    opts_map = {}
                    for _, rf in df_view_files.iterrows():
                        label = f"{rf.get('SỐ VB', '')} ({rf.get('NGÀY THÁNG VB', '')}) — {rf.get('TÊN FILE PDF', '')}"
                        opts_map[label] = str(rf.get("TÊN FILE PDF", "")).strip()

                    sel_label = st.selectbox("Chọn văn bản để xem hoặc tải file gốc:", list(opts_map.keys()), key="sel_view_luu_file")
                    sel_fname = opts_map[sel_label]

                    if st.button("📂 Mở / Tải file gốc", key="btn_load_orig_luu_vb"):
                        with st.spinner(f"Đang tải '{sel_fname}' từ OneDrive..."):
                            orig_bytes = download_file_from_onedrive(LUU_VB_DI_FOLDER_PATH, sel_fname)
                            if not orig_bytes:
                                st.error(f"Không tìm thấy file '{sel_fname}' trên OneDrive.")
                            else:
                                st.session_state["luu_orig_fname"] = sel_fname
                                st.session_state["luu_orig_bytes"] = orig_bytes

                    if st.session_state.get("luu_orig_fname") == sel_fname and st.session_state.get("luu_orig_bytes"):
                        ob = st.session_state["luu_orig_bytes"]
                        ext = sel_fname.rsplit(".", 1)[-1].lower() if "." in sel_fname else "pdf"
                        mime_dl = "application/pdf" if ext == "pdf" else f"image/{ext}"
                        st.download_button(
                            label=f"⬇️ Tải về máy ({sel_fname})",
                            data=ob,
                            file_name=sel_fname,
                            mime=mime_dl,
                            type="primary",
                            key="btn_dl_orig_luu_vb",
                        )
                        if ext in ("png", "jpg", "jpeg"):
                            st.image(ob, caption=sel_fname, use_container_width=True)
                        elif ext == "pdf":
                            import base64
                            b64_pdf = base64.b64encode(ob).decode("utf-8")
                            pdf_html = f'<iframe src="data:application/pdf;base64,{b64_pdf}" width="100%" height="650" type="application/pdf"></iframe>'
                            st.markdown(pdf_html, unsafe_allow_html=True)

                with st.expander("🧹 Dọn các dòng trùng lặp hiện có trong Excel"):
                    if st.button("Xóa các dòng trùng (giữ bản mới nhất)", key="btn_dedup_luu_vb"):
                        df_clean = _read_luu_vb()
                        if not df_clean.empty:
                            before_n = len(df_clean)
                            df_clean = df_clean.drop_duplicates(subset=["SỐ VB", "NGÀY THÁNG VB"], keep="last").reset_index(drop=True)
                            after_n = len(df_clean)
                            if _save_luu_vb(df_clean):
                                st.success(f"Đã dọn xong! Giảm từ {before_n} dòng xuống còn {after_n} dòng.")
                                st.rerun()

# ##############################################################################
# PHÂN HỆ D: TÓM TẮT VĂN BẢN (TỰ CHỐNG LỖI 503 - CHỈ DÙNG BỘ NHỚ TẠM)
# ##############################################################################
else:
    if not check_vanban_auth(require_leader=False):
        st.stop()

    import time

    GEMINI_MODEL_CHAIN_SUM = [
        "gemini-3.5-flash-lite",
        "gemini-2.5-flash",
        "gemini-2.0-flash",
    ]

    def _call_gemini_sum_fallback(api_key: str, contents, config=None):
        client = genai.Client(api_key=api_key)
        last_err = None
        for model_name in GEMINI_MODEL_CHAIN_SUM:
            for attempt in range(2):
                try:
                    if config is not None:
                        return client.models.generate_content(
                            model=model_name, contents=contents, config=config
                        )
                    return client.models.generate_content(
                        model=model_name, contents=contents
                    )
                except Exception as e:
                    last_err = e
                    err_str = str(e)
                    if "503" in err_str or "UNAVAILABLE" in err_str or "429" in err_str:
                        time.sleep(1.5 * (attempt + 1))
                        continue
                    raise e
        raise last_err

    def _extract_sum_parts(file_bytes: bytes, filename: str, max_pages: int = 10) -> list:
        parts = []
        lower = filename.lower()
        if lower.endswith(".pdf"):
            doc = fitz.open(stream=file_bytes, filetype="pdf")
            text_chunks = []
            for i in range(min(len(doc), max_pages)):
                page_txt = doc[i].get_text("text").strip()
                if len(page_txt) >= 80:
                    text_chunks.append(f"--- Trang {i+1} ---\n{page_txt}")
                else:
                    pix = doc[i].get_pixmap(dpi=120)
                    parts.append(types.Part.from_bytes(data=pix.tobytes("png"), mime_type="image/png"))
            if text_chunks:
                parts.insert(0, f"Nội dung trích xuất từ {filename}:\n" + "\n".join(text_chunks))
        elif lower.endswith(".docx"):
            doc_text = extract_text_from_uploaded_doc(file_bytes, filename)
            if doc_text.strip():
                parts.append(f"Nội dung file {filename}:\n{doc_text}")
        elif lower.endswith(".txt"):
            txt = file_bytes.decode("utf-8", errors="ignore").strip()
            if txt:
                parts.append(f"Nội dung file {filename}:\n{txt}")
        return parts

    st.markdown('<div class="table-title">📄 Tóm tắt văn bản nhanh bằng AI (PDF / Word / TXT)</div>', unsafe_allow_html=True)
    st.caption("ℹ️ File tải lên chỉ xử lý tạm thời trong bộ nhớ để AI tóm tắt — không lưu lên OneDrive hay ghi vào sổ công văn.")

    up_sum_file = st.file_uploader(
        "Chọn file văn bản cần tóm tắt (.pdf, .docx hoặc .txt):",
        type=["pdf", "docx", "txt"],
        key="tmp_sum_uploader"
    )

    if up_sum_file is not None:
        if st.button("🤖 Bắt đầu tóm tắt (2 phiên bản: Ngắn & Dài)", type="primary", key="btn_run_sum"):
            api_key = st.secrets.get("gemini", {}).get("api_key", "")
            if not api_key:
                st.error("⚠️ Chưa cấu hình [gemini] api_key trong Secrets.")
            else:
                with st.spinner("🤖 AI đang đọc văn bản và tạo 2 bản tóm tắt..."):
                    try:
                        contents = _extract_sum_parts(up_sum_file.getvalue(), up_sum_file.name, max_pages=10)
                        if not contents:
                            st.warning("Không đọc được nội dung từ file này.")
                        else:
                            sum_prompt = """
                            Bạn là trợ lý hành chính chuyên nghiệp tại Đại học Y Dược TPHCM (UMP).
                            Hãy đọc kỹ văn bản đính kèm và tóm tắt thành 2 phiên bản dưới dạng JSON với ĐÚNG 3 khóa sau:
                            {
                              "tieu_de": "Tên ngắn gọn của văn bản (Số ký hiệu nếu có + trích yếu chính)",
                              "tom_tat_ngan": "Bản tóm tắt NGẮN (khoảng 4-6 dòng gạch đầu dòng súc tích): cơ quan ban hành, mục đích chính, yêu cầu/hành động cần làm, thời hạn (nếu có).",
                              "tom_tat_dai": "Bản tóm tắt DÀI (chi tiết, chia rõ các mục: 1. Thông tin chung; 2. Bối cảnh & Mục đích; 3. Nội dung/nhiệm vụ trọng tâm; 4. Tổ chức thực hiện; 5. Thời hạn & Lưu ý)."
                            }
                            Chỉ trả về duy nhất JSON hợp lệ, không thêm giải thích markdown.
                            """
                            contents.append(sum_prompt)
                            resp_sum = _call_gemini_sum_fallback(
                                api_key=api_key,
                                contents=contents,
                                config=types.GenerateContentConfig(
                                    response_mime_type="application/json",
                                    temperature=0.2
                                )
                            )
                            st.session_state["tmp_sum_result"] = json.loads(resp_sum.text)
                    except Exception as e:
                        st.error(f"Lỗi AI tóm tắt văn bản: {e}")

    if "tmp_sum_result" in st.session_state and st.session_state["tmp_sum_result"]:
        res = st.session_state["tmp_sum_result"]
        doc_title = clean_text(res.get("tieu_de", "Văn bản"))
        sum_short = clean_text(res.get("tom_tat_ngan", ""))
        sum_long = clean_text(res.get("tom_tat_dai", ""))

        st.success(f"✅ Đã tóm tắt xong: **{doc_title}**")

        t_short, t_long = st.tabs(["⚡ Phiên bản Ngắn", "📘 Phiên bản Dài (Chi tiết)"])
        with t_short:
            st.markdown(sum_short)
            st.download_button(
                "⬇️ Tải bản tóm tắt Ngắn (.docx)",
                data=build_summary_docx(doc_title, sum_short, sum_long, mode="short"),
                file_name=f"Tom_tat_ngan_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key="dl_sum_short"
            )
        with t_long:
            st.markdown(sum_long)
            st.download_button(
                "⬇️ Tải bản tóm tắt Dài (.docx)",
                data=build_summary_docx(doc_title, sum_short, sum_long, mode="long"),
                file_name=f"Tom_tat_dai_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key="dl_sum_long"
            )

        st.markdown("---")
        c_dl1, c_dl2 = st.columns([1.6, 1])
        with c_dl1:
            st.download_button(
                "📦 Tải cả 2 bản tóm tắt trong 1 file Word (.docx)",
                data=build_summary_docx(doc_title, sum_short, sum_long, mode="both"),
                file_name=f"Tom_tat_van_ban_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                key="dl_sum_both"
            )
        with c_dl2:
            if st.button("🗑️ Xóa kết quả tạm", key="btn_clear_tmp_sum"):
                st.session_state.pop("tmp_sum_result", None)
                st.rerun()

st.markdown("---")
st.markdown("Copyright © 2026 Bản quyền thuộc về - Phòng Hành chính Tổng hợp, Đại học Y Dược TPHCM")
