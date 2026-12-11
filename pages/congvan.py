import streamlit as st
import pandas as pd
from datetime import datetime, timedelta, date
import json
import re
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
.badge-status {
    display: inline-block;
    padding: 3px 10px;
    border-radius: 12px;
    font-size: 12px;
    font-weight: 700;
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
# 2. KẾT NỐI ONEDRIVE & ĐỌC/GHI DỮ LIỆU
# ==============================================================================
EXCEL_CV_PATH = "OGSM/EVENT/Quan_ly_cong_van.xlsx"
EXCEL_STAFF_PATH = "OGSM/EVENT/Danh_sach_nhan_su_PHCTH.xlsx"
PDF_FOLDER_PATH = "OGSM/EVENT/PDF_CONGVAN"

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
    "Tên file PDF",
    "Người tải lên",
    "Thời gian cập nhật"
]

def clean_text(val):
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    return "" if s.lower() in ["nan", "nat", "none"] else s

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
    """Đọc danh sách nhân sự từ file Danh_sach_nhan_su_PHCTH.xlsx trên OneDrive"""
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
    """Đọc file Quan_ly_cong_van.xlsx; nếu chưa tồn tại thì tự tạo mới trên OneDrive"""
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

def upload_pdf_to_onedrive(file_bytes: bytes, stored_filename: str) -> bool:
    try:
        token = get_azure_token()
        url = get_drive_url(f"{PDF_FOLDER_PATH}/{stored_filename}")
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/pdf"
        }
        res = requests.put(url, headers=headers, data=file_bytes)
        return res.status_code in [200, 201]
    except Exception as e:
        st.error(f"Lỗi tải file PDF lên OneDrive: {e}")
        return False

def download_pdf_from_onedrive(stored_filename: str) -> bytes:
    if not stored_filename:
        return b""
    try:
        token = get_azure_token()
        url = get_drive_url(f"{PDF_FOLDER_PATH}/{stored_filename}")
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
    """Chuyển tối đa 4 trang đầu PDF thành ảnh độ nét cao và dùng Gemini bóc tách JSON"""
    api_key = st.secrets.get("gemini", {}).get("api_key", "")
    if not api_key:
        st.warning("⚠️ Chưa cấu hình [gemini] api_key trong secrets.toml. Vui lòng nhập tay thông tin bên dưới.")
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
          "noi_dung_can_lam": "Nêu rõ cụ thể phải làm gì theo nội dung công văn (ví dụ: Tổ chức hưởng ứng Ngày Văn hóa VN 24/11, sử dụng biểu trưng và báo cáo kết quả về Bộ Y tế trước 25/11/2026; hoặc Ký đóng dấu treo phiếu xác nhận nhận 30 cuốn tài liệu gửi lại chuyển phát)",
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
# 4. GỬI EMAIL THÔNG BÁO PHÂN CÔNG
# ==============================================================================
def send_assignment_email(to_emails: list, cv_info: dict):
    valid_emails = [e.strip() for e in to_emails if e and "@" in e]
    if not valid_emails:
        return False, "Chuyên viên được chọn chưa có địa chỉ Email hợp lệ trong file Danh_sach_nhan_su_PHCTH.xlsx."
    try:
        cfg = st.secrets.get("email", {})
        if not cfg or "sender_email" not in cfg:
            return False, "Chưa cấu hình mục [email] trong Secrets."
        msg = MIMEMultipart()
        msg["From"] = cfg["sender_email"]
        msg["To"] = ", ".join(valid_emails)
        msg["Subject"] = f"📄 [P.HCTH - CÔNG VĂN ĐẾN SỐ {cv_info.get('Số đến', '')}] {cv_info.get('Trích yếu nội dung', '')[:80]}"
        body = f"""Kính gửi Anh/Chị {cv_info.get('Chuyên viên chủ trì', '')},

Lãnh đạo Phòng Hành chính Tổng hợp vừa phân công Anh/Chị xử lý công văn đến sau:
- Số đến: {cv_info.get('Số đến', '')} (Ngày đến: {cv_info.get('Ngày đến', '')})
- Số ký hiệu: {cv_info.get('Số ký hiệu', '')} - Cơ quan ban hành: {cv_info.get('Cơ quan ban hành', '')}
- Trích yếu: {cv_info.get('Trích yếu nội dung', '')}
- Yêu cầu thực hiện ({cv_info.get('Phân loại yêu cầu', '')}): {cv_info.get('Nội dung cần thực hiện', '')}
- Thời hạn hoàn thành nội bộ: {cv_info.get('Hạn nội bộ phòng', '') or cv_info.get('Hạn hoàn thành CV', 'Theo tiến độ')}
- Chuyên viên phối hợp: {cv_info.get('Chuyên viên phối hợp', 'Không')}

Đề nghị Anh/Chị truy cập hệ thống tại địa chỉ: https://dhnamgh.github.io/ump/ (vào mục Công văn) để tải file PDF gốc, xác nhận "Đã nhận thông tin" và cập nhật tiến độ xử lý.

Trân trọng.
"""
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
# 5. XÁC THỰC TRUY CẬP & SIDEBAR ĐIỀU HƯỚNG
# ==============================================================================
def check_vanban_auth(require_leader=False) -> bool:
    if st.session_state.get("admin_logged_in", False):
        return True

    if require_leader:
        st.warning("🔒 Khu vực này dành cho **Lãnh đạo Phòng (Admin)** phân công công việc.")
        pwd = st.text_input("Nhập mật khẩu Admin:", type="password", key="pwd_vb_leader")
        if st.button("Đăng nhập Admin", key="btn_vb_leader"):
            if pwd and pwd == st.secrets.get("admin", {}).get("password", ""):
                st.session_state["admin_logged_in"] = True
                st.rerun()
            else:
                st.error("Mật khẩu Admin không chính xác!")
        return False
    else:
        if st.session_state.get("user_logged_in", False):
            return True
        st.warning("🔒 Vui lòng nhập mật khẩu **User** để tiếp tục.")
        pwd = st.text_input("Nhập mật khẩu User:", type="password", key="pwd_vb_cv")
        if st.button("Xác nhận truy cập", key="btn_vb_cv"):
            secret_usr = st.secrets.get("user", {}).get("password", "")
            secret_adm = st.secrets.get("admin", {}).get("password", "")
            if pwd and pwd == secret_adm:
                st.session_state["admin_logged_in"] = True
                st.rerun()
            elif pwd and pwd == secret_usr:
                st.session_state["user_logged_in"] = True
                st.rerun()
            else:
                st.error("Mật khẩu không chính xác!")
        return False

# Nạp dữ liệu nhân sự và công văn
df_staff = load_staff_directory()
df_cv = read_congvan_excel()

# Lọc danh sách Lãnh đạo phòng & Chuyên viên từ Excel OneDrive
leaders_df = df_staff[df_staff["Chức vụ / Vai trò"].str.contains("Lãnh đạo", case=False, na=False)]
leader_names = leaders_df["Họ và tên"].tolist() if not leaders_df.empty else ["Trưởng phòng P.HCTH", "Phó Trưởng phòng P.HCTH"]

# Nhân sự tham gia xử lý công văn (loại trừ nhóm "Không tham gia công văn")
cv_staff_df = df_staff[~df_staff["Nhóm phân công công văn"].str.contains("Không tham gia", case=False, na=False)].copy()
staff_names = cv_staff_df["Họ và tên"].tolist()
email_col = next((c for c in cv_staff_df.columns if "email" in c.lower()), None)
if email_col:
    staff_email_map = dict(zip(cv_staff_df["Họ và tên"], cv_staff_df[email_col]))
else:
    staff_email_map = {}

# Đếm số lượng công văn chờ phân công & đang xử lý để gắn badge trên Sidebar
num_wait_assign = len(df_cv[
    (df_cv["Đầu mối BGH phê duyệt"].str.contains("HCTH", case=False, na=False)) &
    (df_cv["Chuyên viên chủ trì"] == "")
]) if not df_cv.empty else 0

num_in_progress = len(df_cv[
    (df_cv["Trạng thái xử lý"].isin(["Chờ chuyên viên nhận", "Đã nhận thông tin", "Đang xử lý"]))
]) if not df_cv.empty else 0

lbl_phan_cong = f"Lãnh đạo phân công 🔴 {num_wait_assign}" if num_wait_assign > 0 else "Lãnh đạo phân công"
lbl_xu_ly = f"Tiến độ xử lý 🟡 {num_in_progress}" if num_in_progress > 0 else "Tiến độ xử lý"

menu_cv = st.sidebar.radio(
    "Chức năng Công văn",
    ["📥 Tiếp nhận & AI đọc CV", lbl_phan_cong, lbl_xu_ly, "📊 Tra cứu & Thống kê"],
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
                in_nguoi_tai = st.selectbox("Chuyên viên tiếp nhận tải lên:", staff_names if staff_names else ["Văn thư P.HCTH"])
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
                        upload_pdf_to_onedrive(file_bytes, stored_pdf_name)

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
                            "Tên file PDF": stored_pdf_name,
                            "Người tải lên": in_nguoi_tai,
                            "Thời gian cập nhật": datetime.now().strftime("%d/%m/%Y %H:%M")
                        }

                        df_updated = pd.concat([df_cur, pd.DataFrame([new_record])], ignore_index=True)
                        if save_congvan_excel(df_updated):
                            st.session_state.pop(file_key, None)
                            st.success(f"🎉 Đã lưu công văn đến số {in_so_den} thành công! Chuyển sang tab 'Lãnh đạo phân công' để giao chuyên viên.")

# ==============================================================================
# TAB 2: LÃNH ĐẠO PHÒNG PHÂN CÔNG CHUYÊN VIÊN & XUẤT THÔNG BÁO ZALO/EMAIL
# ==============================================================================
elif menu_cv.startswith("Lãnh đạo phân công"):
    if not check_vanban_auth(require_leader=True):
        st.stop()

    st.markdown('<div class="table-title">👔 Lãnh đạo Phòng HCTH Phân công Chuyên viên phụ trách</div>', unsafe_allow_html=True)

    if "zalo_notify_box" in st.session_state:
        st.success("✅ Đã lưu phân công thành công!")
        if "mail_status_box" in st.session_state:
            m_ok, m_msg = st.session_state.pop("mail_status_box")
            if m_ok:
                st.success(f"📧 {m_msg}")
            else:
                st.warning(f"⚠️ Chưa gửi được Email ({m_msg})")
        st.info("📋 **Tin nhắn mẫu để Lãnh đạo copy dán ngay vào nhóm Zalo Phòng HCTH:**")
        st.code(st.session_state.pop("zalo_notify_box"), language="text")

    if df_cv.empty:
        st.info("Chưa có công văn nào trên hệ thống.")
    else:
        pending_assign_df = df_cv[
            (df_cv["Đầu mối BGH phê duyệt"].str.contains("HCTH", case=False, na=False)) &
            (df_cv["Chuyên viên chủ trì"] == "")
        ].copy()

        if pending_assign_df.empty:
            st.success("🎉 Tất cả công văn đầu mối P.HCTH đều đã được phân công chuyên viên!")
        else:
            st.warning(f"⚠️ Có **{len(pending_assign_df)}** công văn đầu mối P.HCTH đang chờ phân công:")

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
                            pdf_data = download_pdf_from_onedrive(pdf_name)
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
                        sel_main_cv = st.selectbox("Chuyên viên chủ trì:", staff_names, key=f"ld_main_cv_{cv_id}")
                    with ac3:
                        coop_options = [s for s in staff_names if s != sel_main_cv]
                        sel_coop_cv = st.multiselect("Chuyên viên phối hợp (nếu có):", coop_options, key=f"ld_coop_cv_{cv_id}")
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
                                    cv_payload = df_cur.loc[r_i].to_dict()
                                    mail_ok, mail_msg = send_assignment_email(all_emails, cv_payload)

                                    zalo_msg = (
                                        f"📌 PHÂN CÔNG XỬ LÝ CÔNG VĂN ĐẾN (Số đến: {row['Số đến']} - {row['Số ký hiệu']})\n"
                                        f"- Nội dung: {row['Trích yếu nội dung']}\n"
                                        f"- Yêu cầu: {row['Phân loại yêu cầu']} — {row['Nội dung cần thực hiện']}\n"
                                        f"- Chủ trì: {sel_main_cv}" + (f" | Phối hợp: {coop_str}" if coop_str else "") + "\n"
                                        f"- Thời hạn hoàn thành: {in_han_noi_bo.strip() or row['Hạn hoàn thành CV'] or 'Theo quy định'}\n"
                                        f"👉 Đề nghị chuyên viên vào xác nhận và cập nhật tiến độ tại: https://dhnamgh.github.io/ump/"
                                    )
                                    st.session_state["zalo_notify_box"] = zalo_msg
                                    st.session_state["mail_status_box"] = (mail_ok, mail_msg)
                                    st.rerun()

# ==============================================================================
# TAB 3: CHUYÊN VIÊN XÁC NHẬN & CẬP NHẬT TIẾN ĐỘ XỬ LÝ
# ==============================================================================
elif menu_cv.startswith("Tiến độ xử lý"):
    if not check_vanban_auth(require_leader=False):
        st.stop()

    st.markdown('<div class="table-title">⚡ Theo dõi & Cập nhật tiến độ xử lý Công văn</div>', unsafe_allow_html=True)

    if "cv_prog_msg" in st.session_state:
        st.success(st.session_state.pop("cv_prog_msg"))

    if df_cv.empty:
        st.info("Chưa có dữ liệu công văn.")
    else:
        f1, f2 = st.columns([1.5, 1.5])
        with f1:
            filter_cv_person = st.selectbox("Lọc theo Chuyên viên phụ trách:", ["Tất cả chuyên viên"] + staff_names)
        with f2:
            filter_status = st.selectbox(
                "Lọc theo Trạng thái:",
                ["Đang thực hiện (Chưa xong)", "Tất cả trạng thái", "Chờ chuyên viên nhận", "Đã nhận thông tin", "Đang xử lý", "Đã hoàn thành"]
            )

        df_view = df_cv[df_cv["Chuyên viên chủ trì"] != ""].copy()

        if filter_cv_person != "Tất cả chuyên viên":
            df_view = df_view[
                (df_view["Chuyên viên chủ trì"] == filter_cv_person) |
                (df_view["Chuyên viên phối hợp"].str.contains(filter_cv_person, case=False, na=False))
            ]

        if filter_status == "Đang thực hiện (Chưa xong)":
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

                # Kiểm tra cảnh báo quá hạn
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
                    c1, c2, c3 = st.columns([2.5, 1.4, 1.3])
                    with c1:
                        st.markdown(f"**📄 Số đến {row['Số đến']}** | `{row['Số ký hiệu']}` — *{row['Cơ quan ban hành']}*")
                        st.write(f"**Trích yếu:** {row['Trích yếu nội dung']}")
                        st.write(f"**Nhiệm vụ ({row['Phân loại yêu cầu']}):** {row['Nội dung cần thực hiện']}")
                        if row.get("Ghi chú tiến độ"):
                            st.caption(f"📝 Báo cáo/Ghi chú CV: {row['Ghi chú tiến độ']}")

                    with c2:
                        st.markdown(f"👤 **Chủ trì:** `{row['Chuyên viên chủ trì']}`")
                        if row.get("Chuyên viên phối hợp"):
                            st.caption(f"Phối hợp: {row['Chuyên viên phối hợp']}")
                        st.markdown(f"⏰ **Hạn xử lý:** `{han_str or 'Không ấn định'}`")
                        if deadline_alert:
                            st.markdown(f"<span style='color:#dc2626; font-weight:700;'>{deadline_alert}</span>", unsafe_allow_html=True)

                        pdf_name = row.get("Tên file PDF", "")
                        if pdf_name:
                            pdf_bytes = download_pdf_from_onedrive(pdf_name)
                            if pdf_bytes:
                                st.download_button("⬇️ Tải file PDF", data=pdf_bytes, file_name=pdf_name, mime="application/pdf", key=f"dl_cv_{cv_id}")

                    with c3:
                        st.caption(f"Trạng thái hiện tại: **{cur_st}**")
                        status_choices = ["Chờ chuyên viên nhận", "Đã nhận thông tin", "Đang xử lý", "Đã hoàn thành"]
                        st_idx = status_choices.index(cur_st) if cur_st in status_choices else 0
                        new_st = st.selectbox("Cập nhật trạng thái:", status_choices, index=st_idx, key=f"sel_st_{cv_id}")
                        note_input = st.text_input("Ghi chú / Số VB trình:", value=row.get("Ghi chú tiến độ", ""), key=f"note_st_{cv_id}")

                        if st.button("💾 Lưu tiến độ", type="primary", key=f"btn_st_{cv_id}"):
                            with st.spinner("Đang cập nhật..."):
                                df_cur = read_congvan_excel()
                                m_idx = df_cur.index[df_cur["ID"].astype(str).str.strip() == str(cv_id)].tolist()
                                if m_idx:
                                    ri = m_idx[0]
                                    df_cur.at[ri, "Trạng thái xử lý"] = new_st
                                    df_cur.at[ri, "Ghi chú tiến độ"] = note_input.strip()
                                    df_cur.at[ri, "Thời gian cập nhật"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                                    if save_congvan_excel(df_cur):
                                        st.session_state["cv_prog_msg"] = f"✅ Đã cập nhật công văn số {row['Số đến']} sang trạng thái '{new_st}'!"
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
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Tổng số công văn", len(df_cv))
        m2.metric("Chờ phân công", len(df_cv[df_cv["Trạng thái xử lý"] == "Chờ Lãnh đạo phòng phân công"]))
        m3.metric("Đang xử lý", len(df_cv[df_cv["Trạng thái xử lý"].isin(["Chờ chuyên viên nhận", "Đã nhận thông tin", "Đang xử lý"])]))
        m4.metric("Đã hoàn thành", len(df_cv[df_cv["Trạng thái xử lý"] == "Đã hoàn thành"]))

        search_kw = st.text_input("🔍 Tìm kiếm nhanh theo Số đến, Số ký hiệu, Trích yếu hoặc Tên chuyên viên:")
        df_disp = df_cv.copy()
        if search_kw.strip():
            kw = search_kw.strip().lower()
            df_disp = df_disp[df_disp.apply(lambda r: any(kw in str(v).lower() for v in r.values), axis=1)]

        cols_show = [
            "Số đến", "Ngày đến", "Số ký hiệu", "Cơ quan ban hành", "Trích yếu nội dung",
            "Đầu mối BGH phê duyệt", "Phân loại yêu cầu", "Hạn nội bộ phòng",
            "Chuyên viên chủ trì", "Trạng thái xử lý", "Ghi chú tiến độ"
        ]
        st.dataframe(df_disp[cols_show], use_container_width=True, hide_index=True)

        # Xuất Excel tổng hợp
        out_xls = BytesIO()
        with pd.ExcelWriter(out_xls, engine="openpyxl") as writer:
            df_disp[cols_show].to_excel(writer, index=False)
        st.download_button(
            "⬇️ Tải bảng theo dõi công văn (Excel)",
            data=out_xls.getvalue(),
            file_name=f"Theo_doi_cong_van_PHCTH_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

st.markdown("---")
st.markdown("Copyright © 2026 Bản quyền thuộc về TS. Đào Hồng Nam - Phòng Hành chính Tổng hợp, Đại học Y Dược TPHCM")
