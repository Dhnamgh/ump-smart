import streamlit as st
import pandas as pd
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
from google import genai
from google.genai import types

# Cấu hình trang
st.set_page_config(layout="wide", page_title="Quản lý Công văn đến - P.HCTH UMP")

# ==============================================================================
# 1. GIAO DIỆN & CSS ĐỒNG BỘ HỆ THỐNG UMP
# ==============================================================================
st.markdown("""
<style>
.top-nav-grid {
    display: grid;
    grid-template-columns: 1fr 1fr 1fr 1fr;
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
    <a href="./" target="_self" class="top-nav-btn">Điểm danh</a>
    <a href="./event" target="_self" class="top-nav-btn">Sự kiện</a>
    <a href="./ogsm" target="_self" class="top-nav-btn">OGSM</a>
    <a href="./congvan" target="_self" class="top-nav-btn active">Công văn</a>
</div>

<div style="font-size: 16px; font-weight: 700; color: #1f2937; margin: 4px 0 14px 0; text-transform: uppercase; letter-spacing: 0.5px;">
    HỆ THỐNG TIẾP NHẬN & ĐIỀU HÀNH CÔNG VĂN ĐẾN - P.HCTH
</div>
""", unsafe_allow_html=True)

# ==============================================================================
# 2. CẤU HÌNH ONEDRIVE, CỘT DỮ LIỆU & SẮP XẾP NHÂN SỰ
# ==============================================================================
PORTAL_URL = "https://dhnamgh.github.io/ump/"
EXCEL_CV_PATH = "OGSM/EVENT/Quan_ly_cong_van.xlsx"
EXCEL_STAFF_PATH = "OGSM/EVENT/Danh_sach_nhan_su_PHCTH.xlsx"
PDF_FOLDER_PATH = "OGSM/EVENT/PDF_CONGVAN"
PRODUCT_FOLDER_PATH = "OGSM/EVENT/SAN_PHAM_CONGVAN"

CV_COLUMNS = [
    "ID",
    "Số đến",
    "Ngày đến",
    "Số ký hiệu",
    "Cơ quan ban hành",
    "Trích yếu nội dung",
    "Đầu mối BGH phê duyệt",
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

def clean_text(val):
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    return "" if s.lower() in ["nan", "nat", "none"] else s

def norm_name(s: str) -> str:
    s = unicodedata.normalize("NFC", clean_text(s)).lower()
    return " ".join(s.split())
def has_hc_or_hcth(text: str) -> bool:
    """Nhận diện chính xác viết tắt HC, P.HC, HCTH, P.HCTH (không nhầm với từ khác)."""
    t = unicodedata.normalize("NFC", clean_text(text)).lower()
    return bool(re.search(r"(?<![a-zà-ỹ])(p\.\s*)?hc(th)?(?![a-zà-ỹ])", t))
def sort_staff_priority(df_staff: pd.DataFrame):
    """
    Sắp xếp danh sách ưu tiên cho ô chọn người tải lên:
    1. Nhóm tiếp nhận ưu tiên: Trần Thị Hà (mặc định), Nguyễn Thị Thùy Dương, Nguyễn Thị Thoan, Phan Thị Đức Hữu, Lê Phương Thùy
    2. Các chuyên viên còn lại
    3. Lãnh đạo phòng (Trưởng/Phó) ở cuối danh sách
    """
    priority_patterns = [
        "trần thị hà",
        "nguyễn thị thùy dương",
        "nguyễn thị thoan",
        "phan thị đức hữu",
        "phương thùy",  # Khớp cả "Lê Phương Thùy" và "Lê Đình Phương Thùy"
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

    # Nếu chưa có trong Excel thì vẫn chèn tên mặc định để không bị thiếu
    fallback_names = [
        "Trần Thị Hà",
        "Nguyễn Thị Thùy Dương",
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

def read_congvan_excel() -> pd.DataFrame:
    try:
        token = get_azure_token()
        url = get_drive_url(EXCEL_CV_PATH)
        headers = {"Authorization": f"Bearer {token}"}
        res = requests.get(url, headers=headers)
        if res.status_code == 200:
            df = pd.read_excel(BytesIO(res.content))
            for col in CV_COLUMNS:
                if col not in df.columns:
                    df[col] = ""
            for col in df.columns:
                df[col] = df[col].apply(clean_text)
            return df
        elif res.status_code == 404:
            df_empty = pd.DataFrame(columns=CV_COLUMNS)
            save_congvan_excel(df_empty)
            return df_empty
        else:
            st.error(f"Lỗi đọc dữ liệu công văn ({res.status_code}): {res.text}")
            return pd.DataFrame(columns=CV_COLUMNS)
    except Exception as e:
        st.error(f"Lỗi kết nối OneDrive: {e}")
        return pd.DataFrame(columns=CV_COLUMNS)

def save_congvan_excel(df: pd.DataFrame) -> bool:
    try:
        token = get_azure_token()
        url = get_drive_url(EXCEL_CV_PATH)
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False)
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        }
        res = requests.put(url, headers=headers, data=output.getvalue())
        if res.status_code in [200, 201]:
            st.cache_data.clear()
            return True
        elif res.status_code == 423:
            st.error("⚠️ File Excel công văn đang mở trên trình duyệt/máy tính nên bị khóa! Hãy đóng tab Excel rồi thử lại.")
            return False
        else:
            st.error(f"❌ Lỗi lưu dữ liệu OneDrive ({res.status_code}): {res.text}")
            return False
    except Exception as e:
        st.error(f"❌ Lỗi ghi file: {e}")
        return False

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
# 3. AI VISION BÓC TÁCH CÔNG VĂN PDF SCAN & BÚT PHÊ BGH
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
            pix = doc[i].get_pixmap(dpi=150)
            img_bytes = pix.tobytes("png")
            contents.append(types.Part.from_bytes(data=img_bytes, mime_type="image/png"))

        prompt = """
        Bạn là trợ lý hành chính tại Trường Đại học Y Dược TPHCM (UMP). Hãy đọc kỹ các trang ảnh của công văn đến này (bao gồm cả dấu công văn đến màu đỏ/xanh và chữ viết tay bút phê của Ban Giám hiệu ở góc trên trang đầu) và trích xuất chính xác thành JSON với các trường sau:

        {
          "so_den": "Số đến trên dấu công văn đến của ĐHYD TPHCM (chỉ lấy số, ví dụ: 5533 hoặc 5430)",
          "ngay_den": "Ngày đến trên dấu công văn đến định dạng DD/MM/YYYY",
          "so_ky_hieu": "Số và ký hiệu văn bản (ví dụ: 8569/BYT-VPB)",
          "co_quan_ban_hanh": "Tên cơ quan ban hành văn bản (ví dụ: Bộ Y tế, Quỹ Phòng bệnh...)",
          "trich_yeu": "Tóm tắt ngắn gọn trích yếu nội dung chính của công văn",
          "dau_moi_bgh": "Đọc phần bút phê viết tay ở mục 'Chuyển:' trên dấu công văn đến. Nếu có chữ P.HCTH hoặc HCTH ghi rõ 'P.HCTH (đầu mối)', nếu ghi đơn vị khác thì ghi tên đơn vị đó",
          "phan_loai_yeu_cau": "Chọn 1 trong 4 nhóm: 'Lập Kế hoạch / Tổ chức', 'Lập Báo cáo tổng hợp', 'Ký xác nhận / Tiếp nhận tài liệu', 'Gửi đơn vị để biết / Lưu'",
          "noi_dung_can_lam": "Nêu rõ cụ thể phải làm gì theo nội dung công văn",
          "han_hoan_thanh": "Thời hạn hoàn thành kế hoạch/báo cáo ghi trong công văn định dạng DD/MM/YYYY (nếu công văn không ghi hạn ngày cụ thể thì để trống chuỗi rỗng)"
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
        return True, f"Đã gửi email tới: {', '.join(valid_emails)}"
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

# Nạp dữ liệu nhân sự và công văn
df_staff = load_staff_directory()
df_cv = read_congvan_excel()

uploader_names, leader_names_from_excel = sort_staff_priority(df_staff)
leader_names = leader_names_from_excel if leader_names_from_excel else ["Trưởng phòng P.HCTH", "Phó Trưởng phòng P.HCTH"]

email_col = next((c for c in df_staff.columns if "email" in c.lower()), None)
staff_email_map = dict(zip(df_staff["Họ và tên"], df_staff[email_col])) if email_col else {}

# Đếm số lượng công văn theo từng trạng thái để gắn badge trên Sidebar
num_wait_assign = len(df_cv[
    (df_cv["Đầu mối BGH phê duyệt"].str.contains("HCTH", case=False, na=False)) &
    (df_cv["Chuyên viên chủ trì"] == "")
]) if not df_cv.empty else 0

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
    "Chức năng Công văn",
    ["📥 Tiếp nhận & AI đọc CV", lbl_lanh_dao, lbl_chuyen_vien, "📊 Tra cứu & Thống kê"],
    label_visibility="collapsed"
)

if st.sidebar.button("🔄 Làm mới danh sách nhân sự"):
    st.cache_data.clear()
    st.rerun()

# ==============================================================================
# TAB 1: TIẾP NHẬN CÔNG VĂN & AI TỰ ĐỘNG BÓC TÁCH
# ==============================================================================
if menu_cv == "📥 Tiếp nhận & AI đọc CV":
    if not check_vanban_auth(require_leader=False):
        st.stop()

    st.markdown('<div class="table-title">📥 Tải lên Công văn đến (PDF) — AI tự động nhận diện bút phê BGH & hạn xử lý</div>', unsafe_allow_html=True)

    uploaded_pdf = st.file_uploader("Chọn file PDF công văn đến (đã có dấu đến và bút phê BGH):", type=["pdf"])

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
            with c2:
                in_ngay_den = st.text_input("Ngày đến (DD/MM/YYYY):", value=clean_text(ai_data.get("ngay_den", datetime.now().strftime("%d/%m/%Y"))))
                in_co_quan = st.text_input("Cơ quan ban hành:", value=clean_text(ai_data.get("co_quan_ban_hanh", "")))
            with c3:
                in_dau_moi = st.text_input("Đầu mối BGH phê duyệt:", value=clean_text(ai_data.get("dau_moi_bgh", "P.HCTH (đầu mối)")))
                in_han_cv = st.text_input("Hạn hoàn thành theo CV (DD/MM/YYYY):", value=clean_text(ai_data.get("han_hoan_thanh", "")), placeholder="Để trống nếu không có hạn ngày")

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
                # Mặc định index=0 là Trần Thị Hà, tiếp theo là 4 chuyên viên thường trực
                in_nguoi_tai = st.selectbox("Chuyên viên tiếp nhận tải lên:", uploader_names, index=0)
            with c_act2:
                in_noi_dung_lam = st.text_area(
                    "Nội dung cụ thể phải thực hiện (kế hoạch, báo cáo hay xác nhận...):",
                    value=clean_text(ai_data.get("noi_dung_can_lam", "")),
                    height=105
                )

            submitted_cv = st.form_submit_button("💾 Lưu Công văn lên hệ thống", type="primary")

            if submitted_cv:
                if not in_trich_yeu.strip():
                    st.error("Vui lòng nhập Trích yếu nội dung công văn.")
                else:
                    with st.spinner("Đang lưu file PDF gốc và ghi dữ liệu lên OneDrive..."):
                        df_cur = read_congvan_excel()
                        valid_ids = pd.to_numeric(df_cur["ID"], errors="coerce").dropna()
                        next_id = int(valid_ids.max() + 1) if not valid_ids.empty else 1

                        safe_so_den = re.sub(r"[^a-zA-Z0-9_-]", "", in_so_den) or str(next_id)
                        stored_pdf_name = f"CV_{safe_so_den}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
                        upload_file_to_onedrive(file_bytes, PDF_FOLDER_PATH, stored_pdf_name, "application/pdf")

                        is_hcth = "hcth" in in_dau_moi.lower()
                        init_status = "Chờ Lãnh đạo phòng phân công" if is_hcth else "Chuyển đơn vị khác chủ trì"

                        new_record = {
                            "ID": str(next_id),
                            "Số đến": in_so_den.strip(),
                            "Ngày đến": in_ngay_den.strip(),
                            "Số ký hiệu": in_so_ky_hieu.strip(),
                            "Cơ quan ban hành": in_co_quan.strip(),
                            "Trích yếu nội dung": in_trich_yeu.strip(),
                            "Đầu mối BGH phê duyệt": in_dau_moi.strip(),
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
                            "Ý kiến duyệt của Lãnh đạo": "",
                            "Tên file PDF": stored_pdf_name,
                            "Người tải lên": in_nguoi_tai,
                            "Thời gian cập nhật": datetime.now().strftime("%d/%m/%Y %H:%M")
                        }

                        df_updated = pd.concat([df_cur, pd.DataFrame([new_record])], ignore_index=True)
                        if save_congvan_excel(df_updated):
                            st.session_state.pop(file_key, None)
                            st.success(f"🎉 Đã lưu công văn đến số {in_so_den} thành công! Chuyển sang tab 'Lãnh đạo điều hành' để giao chuyên viên.")

# ==============================================================================
# TAB 2: LÃNH ĐẠO ĐIỀU HÀNH (1. PHÂN CÔNG MỚI  &  2. DUYỆT BÁO CÁO / SẢN PHẨM CV)
# ==============================================================================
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

    sub_ld_1, sub_ld_2 = st.tabs([
        f"📌 Phân công công văn mới ({num_wait_assign})",
        f"✅ Duyệt báo cáo & sản phẩm CV nộp ({num_wait_approve})"
    ])

    # --- SUB-TAB 2.1: PHÂN CÔNG CÔNG VĂN MỚI ---
    with sub_ld_1:
        st.markdown('<div class="table-title">👔 Phân công Chuyên viên phụ trách công văn đến</div>', unsafe_allow_html=True)
        pending_assign_df = df_cv[
            (df_cv["Đầu mối BGH phê duyệt"].str.contains("HCTH", case=False, na=False)) &
            (df_cv["Chuyên viên chủ trì"] == "")
        ].copy() if not df_cv.empty else pd.DataFrame()

        if pending_assign_df.empty:
            st.success("🎉 Tất cả công văn đầu mối P.HCTH đều đã được phân công chuyên viên!")
        else:
            for idx, row in pending_assign_df.iterrows():
                cv_id = row["ID"]
                with st.container(border=True):
                    top_c1, top_c2 = st.columns([3, 1])
                    with top_c1:
                        st.markdown(f"#### 📄 Số đến: `{row['Số đến']}` | Ký hiệu: `{row['Số ký hiệu']}` ({row['Cơ quan ban hành']})")
                        st.markdown(f"**Trích yếu:** {row['Trích yếu nội dung']}")
                        st.markdown(f"**Phân loại:** `{row['Phân loại yêu cầu']}` | **Hạn theo CV:** `{row['Hạn hoàn thành CV'] or 'Không ấn định ngày'}`")
                        st.markdown(f"**Yêu cầu thực hiện:** {row['Nội dung cần thực hiện']}")
                    with top_c2:
                        pdf_name = row.get("Tên file PDF", "")
                        if pdf_name:
                            pdf_data = download_file_from_onedrive(PDF_FOLDER_PATH, pdf_name)
                            if pdf_data:
                                st.download_button(
                                    "⬇️ Tải PDF gốc",
                                    data=pdf_data,
                                    file_name=pdf_name,
                                    mime="application/pdf",
                                    key=f"dl_ld_{cv_id}"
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

                    if st.button("🚀 Xác nhận Phân công & Gửi Email", type="primary", key=f"btn_assign_{cv_id}"):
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

    # --- SUB-TAB 2.2: LÃNH ĐẠO ĐỌC & PHÊ DUYỆT SẢN PHẨM DO CHUYÊN VIÊN NỘP ---
    with sub_ld_2:
        st.markdown('<div class="table-title">📑 Danh sách Báo cáo / Kế hoạch / Dự thảo Chuyên viên đã nộp chờ duyệt</div>', unsafe_allow_html=True)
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

                        # Tải cả file CV gốc lẫn file sản phẩm chuyên viên nộp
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

# ==============================================================================
# TAB 3: CHUYÊN VIÊN XÁC NHẬN NHẬN VIỆC & NỘP BÁO CÁO / SẢN PHẨM XỬ LÝ
# ==============================================================================
elif menu_cv.startswith("Tiến độ & Báo cáo CV"):
    if not check_vanban_auth(require_leader=False):
        st.stop()

    st.markdown('<div class="table-title">⚡ Xác nhận tiếp nhận & Nộp sản phẩm xử lý Công văn</div>', unsafe_allow_html=True)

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

                    # Cột trái: Thông tin công văn + Tải PDF gốc + Nút xác nhận 1 chạm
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
                            # Nút bấm 1 chạm xác nhận đã nhận việc khi trạng thái đang là "Chờ chuyên viên nhận"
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

                    # Cột phải: Chuyên viên báo cáo tiến độ & Tải file dự thảo (Word/PDF/Excel) lên trình Lãnh đạo duyệt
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
                                            if ld_email:
                                                subj = f"📑 [CHỜ DUYỆT - CV SỐ {row['Số đến']}] {row['Chuyên viên chủ trì']} đã nộp sản phẩm"
                                                body = f"""Kính gửi {ld_name},

Chuyên viên {row['Chuyên viên chủ trì']} vừa nộp báo cáo/sản phẩm xử lý công văn số {row['Số đến']} ({row['Số ký hiệu']}):
- Trích yếu CV: {row['Trích yếu nội dung']}
- Báo cáo của chuyên viên: {report_note.strip() or '(Đính kèm file sản phẩm)'}
- File sản phẩm đính kèm: {stored_prod_name or 'Không có file đính kèm'}

Kính mời Lãnh đạo truy cập hệ thống tại địa chỉ: {PORTAL_URL} (vào mục Công văn -> Lãnh đạo điều hành -> Duyệt báo cáo & sản phẩm CV nộp) để tải file đọc và phê duyệt.

Trân trọng.
"""
                                                send_system_email([ld_email], subj, body)

                                            st.session_state["cv_prog_msg"] = f"📤 Đã nộp báo cáo công văn số {row['Số đến']} và gửi thông báo tới {ld_name or 'Lãnh đạo phòng'}!"
                                            st.rerun()

# ==============================================================================
# TAB 4: TRA CỨU & THỐNG KÊ TỔNG HỢP
# ==============================================================================
elif menu_cv == "📊 Tra cứu & Thống kê":
    if not check_vanban_auth(require_leader=False):
        st.stop()

    st.markdown('<div class="table-title">📊 Bảng tổng hợp theo dõi Công văn đến P.HCTH</div>', unsafe_allow_html=True)

    if df_cv.empty:
        st.info("Chưa có dữ liệu công văn.")
    else:
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Tổng số CV", len(df_cv))
        m2.metric("Chờ phân công", len(df_cv[df_cv["Trạng thái xử lý"] == "Chờ Lãnh đạo phòng phân công"]))
        m3.metric("CV đang làm", len(df_cv[df_cv["Trạng thái xử lý"].isin(["Chờ chuyên viên nhận", "Đã nhận thông tin", "Đang xử lý", "Yêu cầu chỉnh sửa lại"])]))
        m4.metric("Chờ Lãnh đạo duyệt", len(df_cv[df_cv["Trạng thái xử lý"] == "Chờ Lãnh đạo duyệt"]))
        m5.metric("Đã hoàn thành", len(df_cv[df_cv["Trạng thái xử lý"] == "Đã hoàn thành"]))

        search_kw = st.text_input("🔍 Tìm kiếm nhanh theo Số đến, Số ký hiệu, Trích yếu hoặc Tên chuyên viên:")
        df_disp = df_cv.copy()
        if search_kw.strip():
            kw = search_kw.strip().lower()
            df_disp = df_disp[df_disp.apply(lambda r: any(kw in str(v).lower() for v in r.values), axis=1)]

        cols_show = [
            "Số đến", "Ngày đến", "Số ký hiệu", "Cơ quan ban hành", "Trích yếu nội dung",
            "Phân loại yêu cầu", "Hạn nội bộ phòng", "Chuyên viên chủ trì",
            "Trạng thái xử lý", "Ghi chú tiến độ", "Ý kiến duyệt của Lãnh đạo"
        ]
        avail_show = [c for c in cols_show if c in df_disp.columns]
        st.dataframe(df_disp[avail_show], use_container_width=True, hide_index=True)

        out_xls = BytesIO()
        with pd.ExcelWriter(out_xls, engine="openpyxl") as writer:
            df_disp[avail_show].to_excel(writer, index=False)
        st.download_button(
            "⬇️ Tải bảng theo dõi công văn (Excel)",
            data=out_xls.getvalue(),
            file_name=f"Theo_doi_cong_van_PHCTH_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

st.markdown("---")
st.markdown("Copyright © 2026 Bản quyền thuộc về TS. Đào Hồng Nam - Phòng Hành chính Tổng hợp, Đại học Y Dược TPHCM")
