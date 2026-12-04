"""
M-PAS v2 | Input Perawatan & Perbaikan (versi ringan)

Perbedaan utama dengan v1 (supaya cepat):
- TIDAK membaca seluruh isi spreadsheet saat halaman dibuka (v1 membaca semua tab bulanan).
- TIDAK mengecek/membagikan izin Spreadsheet setiap rerun.
- Koneksi Google & sheet bulanan di-cache, jadi simpan data cukup 1-2 panggilan API.
- Foto dikompres otomatis (maks 1600 px, JPEG) sebelum diunggah ke Google Drive.
- Login Google Drive memakai state stateless + refresh token yang disimpan di server,
  sehingga tidak gagal ketika halaman dimuat ulang setelah redirect Google.

Data tetap ditulis ke Google Spreadsheet yang sama dengan v1 (kolom & tab bulanan sama),
sehingga Dashboard/Riwayat/Laporan di v1 tetap membaca data dari v2.
"""
import base64
import hashlib
import hmac
import re
import time
from datetime import date, datetime
from io import BytesIO
from uuid import uuid4
from zoneinfo import ZoneInfo

import gspread
import streamlit as st
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials as OAuthCredentials
from google.oauth2.service_account import Credentials
from google_auth_oauthlib.flow import Flow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from PIL import Image, ImageOps

# Tempel isi MPAS_LOGO_BASE64 dari app.py v1 di sini (opsional; boleh dikosongkan).
MPAS_LOGO_BASE64 = ""

# --------------------------- KONFIGURASI ---------------------------
WIB = ZoneInfo("Asia/Jakarta")
LOG_SHEET_NAME = "Log Aktivitas"
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]
DRIVE_OAUTH_SCOPES = ["https://www.googleapis.com/auth/drive"]
MAX_PHOTO_MB = 10
PHOTO_MAX_SIDE = 1600
PHOTO_QUALITY = 82
BULAN_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
            "Agustus", "September", "Oktober", "November", "Desember"]

# HARUS sama dengan HEADER di v1 agar kolom cocok.
HEADERS = [
    "ID", "Tanggal perawatan", "Bulan", "Perbulan", "Tahun", "Jenis sarana",
    "Nomor Sarana", "Program pemeliharaan", "Depo/lokasi", "P24/P48 terakhir",
    "Nomor bogie 1", "Nomor bogie 2",
    "Diameter B1 R1", "Diameter B1 R2", "Diameter B1 R3", "Diameter B1 R4",
    "Diameter B2 R1", "Diameter B2 R2", "Diameter B2 R3", "Diameter B2 R4",
    "Flens B1 R1", "Flens B1 R2", "Flens B1 R3", "Flens B1 R4",
    "Flens B2 R1", "Flens B2 R2", "Flens B2 R3", "Flens B2 R4",
    "Bidang Jalan B1 R1", "Bidang Jalan B1 R2", "Bidang Jalan B1 R3", "Bidang Jalan B1 R4",
    "Bidang Jalan B2 R1", "Bidang Jalan B2 R2", "Bidang Jalan B2 R3", "Bidang Jalan B2 R4",
    "Keausan Knucle Bogie 1", "Keausan Knucle Bogie 2", "Kelengkapan Emptyload",
    "Tinggi Boffer", "Tebal Center Plate", "Brake", "Release", "Langkah torak",
    "Tekanan BC", "AC", "CD",
    "Tinggi frame B1 R1", "Tinggi frame B1 R2", "Tinggi frame B1 R3", "Tinggi frame B1 R4",
    "Tinggi frame B2 R1", "Tinggi frame B2 R2", "Tinggi frame B2 R3", "Tinggi frame B2 R4",
    "Axle Box B1 R1", "Axle Box B1 R2", "Axle Box B1 R3", "Axle Box B1 R4",
    "Axle Box B2 R1", "Axle Box B2 R2", "Axle Box B2 R3", "Axle Box B2 R4",
    "Spring plank B1 A", "Spring plank B1 B", "Spring plank B2 A", "Spring plank B2 B",
    "Back to Back B1 A", "Back to Back B1 B", "Back to Back B2 A", "Back to Back B2 B",
    "Status",
    "Foto Sarana", "Foto Sebelum", "Foto Saat Perbaikan", "Foto Sesudah",
    "Jenis Pekerjaan", "Kondisi Sebelum", "Tindakan Perawatan", "Kondisi Sesudah",
    "Lain-lain", "Keterangan", "Waktu Input", "Dibuat Oleh", "Status Approval",
    "Disetujui Oleh", "Waktu Approval",
    "Nama Petugas", "NIPP", "Nama Petugas 2", "NIPP 2", "Nama Petugas 3", "NIPP 3",
]
PROGRAMS = ["P1", "P3", "P6", "P12", "Perbaikan"]
TYPES = ["GD", "GB", "B", "Lainnya"]
IMG_TYPES = ["jpg", "jpeg", "png", "webp"]


def waktu_wib():
    return datetime.now(WIB)


def clean_text(value):
    return str(value or "").strip()


# --------------------------- HALAMAN & TEMA ---------------------------
def _logo_img():
    if not MPAS_LOGO_BASE64:
        return ""
    return f'<img src="data:image/webp;base64,{MPAS_LOGO_BASE64}" class="mpas-logo">'


_icon = "🛠️"
if MPAS_LOGO_BASE64:
    try:
        _icon = Image.open(BytesIO(base64.b64decode(MPAS_LOGO_BASE64))).convert("RGBA")
        _icon.thumbnail((64, 64))
    except Exception:
        _icon = "🛠️"

st.set_page_config(page_title="M-PAS.v2 | Input Perawatan", page_icon=_icon,
                   layout="wide", initial_sidebar_state="collapsed")

st.markdown("""
<style>
:root { color-scheme: dark; }
.stApp { background:#071827; color:#edf4fb; }
[data-testid="stHeader"] { background:rgba(7,24,39,.92); }
[data-testid="stSidebar"] { background:linear-gradient(180deg,#0b2945,#071827); border-right:1px solid #234461; }
[data-testid="stSidebar"] * { color:#edf4fb !important; }
.block-container { padding-top:1.2rem; padding-bottom:2rem; max-width:1300px; }
.hero { display:flex; align-items:center; gap:20px; background:linear-gradient(115deg,#0d3152 0%,#14578a 62%,#e87518 100%);
        border:1px solid #376b91; padding:20px 26px; border-radius:18px; margin-bottom:16px; }
.hero h1 { color:#fff !important; font-size:clamp(20px,3vw,32px); margin:0; font-weight:850; }
.hero p { color:#e6f1fb !important; margin:6px 0 0 0; }
.mpas-logo { width:96px; height:96px; object-fit:contain; flex:0 0 96px; }
.stButton>button, .stDownloadButton>button, [data-testid="stFormSubmitButton"] button
  { background:#ef8125; color:#fff; border:0; border-radius:9px; font-weight:700; }
.stButton>button:hover, [data-testid="stFormSubmitButton"] button:hover { background:#ff9b43; color:#fff; border:0; }
input, textarea, [data-baseweb="select"] > div { background-color:#f8fbff !important; color:#12283b !important; border-radius:7px !important; }
label, .stMarkdown, p, h1, h2, h3, h4 { color:#edf4fb; }
.small-muted { color:#9bb2c5; font-size:12px; }
@media (max-width:760px) {
  .block-container { padding-left:.75rem !important; padding-right:.75rem !important; }
  [data-testid="stHorizontalBlock"] { flex-wrap:wrap !important; gap:.5rem !important; }
  [data-testid="stHorizontalBlock"] > [data-testid="column"] { min-width:100% !important; flex:1 1 100% !important; }
  .hero { padding:14px; gap:10px; } .mpas-logo { width:64px; height:64px; flex-basis:64px; }
  .stButton>button, [data-testid="stFormSubmitButton"] button { min-height:46px !important; width:100% !important; }
  input, textarea { font-size:16px !important; }
}
</style>
""", unsafe_allow_html=True)


def hero(subtitle):
    st.markdown(
        f"<div class='hero'>{_logo_img()}<div><h1>M-PAS.v2 | INPUT PERAWATAN dan PERBAIKAN </h1><p>{subtitle}</p></div></div>",
        unsafe_allow_html=True,
    )


# --------------------------- LOGIN ---------------------------
def load_users():
    users = {str(k).strip(): str(v) for k, v in st.secrets.get("users", {}).items()}
    if not users:
        users = {str(st.secrets.get("app_username", "admin")).strip(): str(st.secrets.get("app_password", ""))}
    return users


if not st.session_state.get("authenticated", False):
    hero("Masuk menggunakan akun petugas yang telah terdaftar.")
    USERS = load_users()
    with st.form("login_form"):
        lu = st.text_input("Nama pengguna", placeholder="Masukkan username")
        lp = st.text_input("Password", type="password", placeholder="Masukkan password")
        ok = st.form_submit_button("MASUK", type="primary", use_container_width=True)
    if ok:
        saved = USERS.get(lu.strip())
        if saved is not None and hmac.compare_digest(lp, saved):
            st.session_state["authenticated"] = True
            st.session_state["login_user"] = lu.strip()
            st.rerun()
        else:
            st.error("Username atau password tidak sesuai.")
    st.stop()

cfg = st.secrets
user_label = clean_text(cfg.get("nama_pengguna", "")) or st.session_state.get("login_user", "Petugas aplikasi")
folder_id = clean_text(cfg.get("drive_folder_id", ""))
make_public = bool(cfg.get("share_photos_publicly", False))


# --------------------------- GOOGLE SHEETS (CACHE) ---------------------------
@st.cache_resource(show_spinner="Menghubungkan ke Google Sheets...")
def get_spreadsheet():
    if "gcp_service_account" not in st.secrets:
        raise RuntimeError("Secrets [gcp_service_account] belum diisi.")
    creds = Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=SCOPES)
    gc = gspread.authorize(creds)
    sid = clean_text(st.secrets.get("spreadsheet_id", ""))
    if not sid:
        raise RuntimeError("spreadsheet_id belum diisi di secrets.")
    return gc.open_by_key(sid)


@st.cache_resource(ttl=3600, show_spinner=False)
def get_month_ws(sheet_name, year):
    """Ambil (atau buat) tab bulanan. Hasil di-cache, jadi tidak ada pembacaan berulang."""
    sh = get_spreadsheet()
    try:
        ws = sh.worksheet(sheet_name)
    except gspread.WorksheetNotFound:
        ws = None
        template = None
        try:
            template = sh.worksheet(f"November {year}")
        except gspread.WorksheetNotFound:
            pass
        if template is not None and template.title != sheet_name:
            try:
                ws = sh.duplicate_sheet(template.id, new_sheet_name=sheet_name)
                ws.batch_clear([f"A2:ZZ{max(ws.row_count, 3000)}"])
            except Exception:
                ws = None
        if ws is None:
            ws = sh.add_worksheet(title=sheet_name, rows=3000, cols=max(len(HEADERS), 60))
            ws.update(range_name="A1", values=[HEADERS], value_input_option="RAW")

    headers = ws.row_values(1)
    if not headers:
        ws.update(range_name="A1", values=[HEADERS], value_input_option="RAW")
        headers = list(HEADERS)
    else:
        have = {h.strip().casefold() for h in headers}
        missing = [h for h in HEADERS if h.casefold() not in have]
        if missing:
            headers = headers + missing
            if ws.col_count < len(headers):
                ws.resize(cols=len(headers))
            ws.update(range_name="A1", values=[headers], value_input_option="RAW")
    return ws, headers


@st.cache_resource(ttl=3600, show_spinner=False)
def get_log_ws():
    sh = get_spreadsheet()
    log_headers = ["Waktu", "ID Data", "Aktivitas", "Pengguna", "Nomor Sarana", "Keterangan"]
    try:
        ws = sh.worksheet(LOG_SHEET_NAME)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=LOG_SHEET_NAME, rows=3000, cols=len(log_headers))
    if not ws.row_values(1):
        ws.update(range_name="A1", values=[log_headers])
    return ws


def append_row_safe(sheet_name, year, record):
    """Tambah satu baris. Bila koneksi cache kedaluwarsa, ulangi sekali dengan koneksi baru."""
    low = {str(k).lower(): v for k, v in record.items()}
    for attempt in (1, 2):
        try:
            ws, headers = get_month_ws(sheet_name, year)
            ws.append_row([low.get(h.lower(), "") for h in headers], value_input_option="RAW")
            return
        except Exception:
            if attempt == 2:
                raise
            get_month_ws.clear()
            get_spreadsheet.clear()


def log_activity(record_id, nomor, note):
    try:
        get_log_ws().append_row(
            [waktu_wib().strftime("%Y-%m-%d %H:%M:%S"), record_id, "INPUT", user_label, nomor, note],
            value_input_option="RAW",
        )
    except Exception:
        pass  # log bersifat pelengkap; jangan gagalkan penyimpanan data


# --------------------------- GOOGLE DRIVE (OAuth) ---------------------------
@st.cache_resource
def token_store():
    """Penyimpanan token di memori server, dibagi antar sesi (satu akun Drive untuk semua petugas)."""
    return {}


def oauth_cfg():
    o = cfg.get("google_oauth", {})
    cid, sec, red = (clean_text(o.get(k, "")) for k in ("client_id", "client_secret", "redirect_uri"))
    if not (cid and sec and red):
        return None
    return {"client_id": cid, "client_secret": sec, "redirect_uri": red,
            "refresh_token": clean_text(o.get("refresh_token", ""))}


def make_flow(oc):
    conf = {"web": {
        "client_id": oc["client_id"], "client_secret": oc["client_secret"],
        "auth_uri": "https://accounts.google.com/o/oauth2/auth",
        "token_uri": "https://oauth2.googleapis.com/token",
        "redirect_uris": [oc["redirect_uri"]],
    }}
    try:
        flow = Flow.from_client_config(conf, scopes=DRIVE_OAUTH_SCOPES, autogenerate_code_verifier=False)
    except TypeError:
        flow = Flow.from_client_config(conf, scopes=DRIVE_OAUTH_SCOPES)
    flow.redirect_uri = oc["redirect_uri"]
    return flow


def _sign_state(oc, nonce):
    return hmac.new(oc["client_secret"].encode(), nonce.encode(), hashlib.sha256).hexdigest()[:24]


def make_state(oc):
    nonce = f"{int(time.time())}-{uuid4().hex[:10]}"
    return f"{nonce}.{_sign_state(oc, nonce)}"


def verify_state(oc, state):
    """State stateless (HMAC), tidak bergantung pada session_state yang hilang saat redirect."""
    try:
        nonce, sig = str(state).rsplit(".", 1)
        if not hmac.compare_digest(sig, _sign_state(oc, nonce)):
            return False
        return time.time() - int(nonce.split("-")[0]) < 900
    except Exception:
        return False


def handle_oauth_callback():
    code = st.query_params.get("code")
    if not code:
        return
    oc = oauth_cfg()
    if not oc:
        st.error("Isi [google_oauth] client_id, client_secret, redirect_uri di Secrets.")
        return
    if not verify_state(oc, st.query_params.get("state", "")):
        st.error("Verifikasi OAuth gagal atau kedaluwarsa. Klik 'Hubungkan Google Drive' lagi.")
        st.query_params.clear()
        return
    try:
        flow = make_flow(oc)
        flow.fetch_token(code=code)
        creds = flow.credentials
        if not creds or not creds.refresh_token:
            raise RuntimeError("Google tidak mengirim refresh token. Cabut akses aplikasi di "
                               "myaccount.google.com/permissions lalu hubungkan ulang.")
        token_store()["refresh_token"] = creds.refresh_token
        st.session_state["new_refresh_token"] = creds.refresh_token
        st.query_params.clear()
        st.rerun()
    except Exception as exc:
        st.error(f"Otorisasi Google Drive gagal: {exc}")
        st.query_params.clear()


def current_refresh_token():
    oc = oauth_cfg()
    if not oc:
        return ""
    return oc["refresh_token"] or token_store().get("refresh_token", "")


def get_drive_service():
    """Dipanggil hanya saat ada foto yang diunggah (lazy)."""
    oc = oauth_cfg()
    rt = current_refresh_token()
    if not (oc and rt):
        return None
    creds = OAuthCredentials(
        token=None, refresh_token=rt, client_id=oc["client_id"], client_secret=oc["client_secret"],
        token_uri="https://oauth2.googleapis.com/token", scopes=DRIVE_OAUTH_SCOPES,
    )
    creds.refresh(Request())
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def compress_photo(uploaded):
    """Kecilkan foto agar upload cepat. Mengembalikan (bytes, mimetype, nama_file)."""
    raw = uploaded.getvalue()
    name = re.sub(r"[^A-Za-z0-9._ -]", "_", uploaded.name or "foto.jpg")
    try:
        img = ImageOps.exif_transpose(Image.open(BytesIO(raw)))
        img.thumbnail((PHOTO_MAX_SIDE, PHOTO_MAX_SIDE))
        if img.mode not in ("RGB", "L"):
            img = img.convert("RGB")
        buf = BytesIO()
        img.save(buf, format="JPEG", quality=PHOTO_QUALITY, optimize=True)
        data = buf.getvalue()
        if len(data) < len(raw):
            return data, "image/jpeg", re.sub(r"\.[A-Za-z0-9]+$", "", name) + ".jpg"
    except Exception:
        pass
    return raw, uploaded.type or "application/octet-stream", name


def check_folder_once(drive):
    if st.session_state.get("folder_ok") == folder_id:
        return
    if not folder_id:
        raise RuntimeError("drive_folder_id belum diisi pada Secrets.")
    f = drive.files().get(fileId=folder_id, fields="id,mimeType,trashed,capabilities",
                          supportsAllDrives=True).execute()
    if f.get("mimeType") != "application/vnd.google-apps.folder":
        raise RuntimeError("drive_folder_id bukan ID folder.")
    if f.get("trashed"):
        raise RuntimeError("Folder dokumentasi ada di Sampah.")
    if f.get("capabilities", {}).get("canAddChildren") is False:
        raise RuntimeError("Akun Drive yang terhubung tidak punya akses Editor ke folder.")
    st.session_state["folder_ok"] = folder_id


def upload_photo(drive, uploaded, filename):
    if uploaded is None:
        return ""
    if uploaded.size > MAX_PHOTO_MB * 1024 * 1024:
        raise ValueError(f"Foto {uploaded.name} melebihi {MAX_PHOTO_MB} MB.")
    data, mime, _ = compress_photo(uploaded)
    media = MediaIoBaseUpload(BytesIO(data), mimetype=mime, resumable=False)
    res = drive.files().create(
        body={"name": filename, "parents": [folder_id]},
        media_body=media, fields="id,webViewLink", supportsAllDrives=True,
    ).execute()
    fid = res.get("id")
    if not fid:
        raise RuntimeError("Google Drive tidak mengembalikan ID file.")
    if make_public:
        drive.permissions().create(fileId=fid, body={"type": "anyone", "role": "reader"},
                                   fields="id", supportsAllDrives=True).execute()
    return res.get("webViewLink") or f"https://drive.google.com/file/d/{fid}/view"


# --------------------------- SIDEBAR ---------------------------
handle_oauth_callback()

with st.sidebar:
    st.markdown("## 🚆 M-PAS v2")
    st.caption(f"Pengguna: {user_label}")
    st.divider()
    st.markdown("**Google Drive (foto)**")
    oc = oauth_cfg()
    if not oc:
        st.warning("Isi [google_oauth] di Secrets untuk mengaktifkan unggah foto.")
    elif current_refresh_token():
        st.success("Google Drive terhubung")
        if st.button("Putuskan sementara", use_container_width=True):
            token_store().pop("refresh_token", None)
            st.rerun()
    else:
        st.warning("Google Drive belum terhubung.")
        if st.button("Hubungkan Google Drive", use_container_width=True):
            flow = make_flow(oc)
            url, _ = flow.authorization_url(access_type="offline", prompt="consent",
                                            include_granted_scopes="true", state=make_state(oc))
            st.session_state["oauth_url"] = url
        if st.session_state.get("oauth_url"):
            st.link_button("Lanjut ke Google untuk memberi izin", st.session_state["oauth_url"],
                           use_container_width=True)
    if st.session_state.get("new_refresh_token"):
        with st.expander("Simpan koneksi permanen"):
            st.caption("Salin token ini ke Secrets bagian [google_oauth] sebagai refresh_token "
                       "agar tidak perlu menghubungkan ulang setelah aplikasi restart.")
            st.code(st.session_state["new_refresh_token"])
    st.divider()
    if st.button("Muat ulang koneksi Sheets", use_container_width=True):
        get_month_ws.clear()
        get_log_ws.clear()
        get_spreadsheet.clear()
        st.rerun()
    if st.button("Keluar", use_container_width=True):
        st.session_state["authenticated"] = False
        st.rerun()

# --------------------------- FORM INPUT ---------------------------
hero("Pemeriksaan · Pemeliharaan · Perbaikan | GD · GB · B · Lainnya")

if st.session_state.get("flash"):
    st.success(st.session_state.pop("flash"))

st.markdown("### 1. Identitas sarana")
jenis_sarana = st.selectbox("Jenis sarana *", TYPES, key="jenis_sarana_dynamic")
program = st.selectbox("Program pemeliharaan *", PROGRAMS, key="program_dynamic")
is_repair = program == "Perbaikan"
hide_extra = (jenis_sarana == "GD" and program in ["P1", "P3", "P6"]) or (jenis_sarana == "B" and program == "P1")
show_b_special = jenis_sarana == "B" and program in ["P3", "P6", "P12"]
show_back_to_back = show_b_special or (jenis_sarana == "GD" and program == "P12")
hide_photo_maint = show_b_special or (jenis_sarana == "GD" and program == "P12")
show_photo = is_repair or (not hide_extra and not hide_photo_maint)

with st.form("form_perawatan_v2", clear_on_submit=True):
    c1, c2, c3 = st.columns(3)
    with c1:
        jenis_lain = st.text_input("Jenis sarana lainnya", placeholder="Isi jika memilih Lainnya")
        nomor = st.text_input("Nomor sarana *", placeholder="Contoh: GD 421005")
    with c2:
        p24p48 = st.date_input("P24/P48 Terakhir", value=date.today(), format="DD/MM/YYYY")
    with c3:
        tanggal = st.date_input("Tanggal pemeriksaan / perawatan", value=date.today(), format="DD/MM/YYYY")
    lokasi = st.text_input("Depo / lokasi pemeriksaan", placeholder="Contoh: Depo Gerbong Jakarta Gudang")

    measures = {}  # nama kolom spreadsheet -> nilai
    no_bogie1 = no_bogie2 = ""

    if not is_repair:
        st.markdown("### 2. Identitas bogie")
        b1, b2 = st.columns(2)
        with b1:
            no_bogie1 = st.text_input("Nomor Bogie 1")
        with b2:
            no_bogie2 = st.text_input("Nomor Bogie 2")

        st.markdown("### 3. Pengukuran roda")
        st.caption("Gunakan koma untuk desimal, contoh: 12,5 atau 145,75.")
        for bn in (1, 2):
            st.markdown(f"**Bogie {bn}**")
            for rn in range(1, 5):
                st.markdown(f"Roda {rn}")
                cd, cf, cj = st.columns(3)
                with cd:
                    measures[f"Diameter B{bn} R{rn}"] = st.text_input("Diameter", key=f"d_{bn}_{rn}", placeholder="Diameter (mm)")
                with cf:
                    measures[f"Flens B{bn} R{rn}"] = st.text_input("Flens", key=f"f_{bn}_{rn}", placeholder="Flens (mm)")
                with cj:
                    measures[f"Bidang Jalan B{bn} R{rn}"] = st.text_input("Bidang jalan", key=f"j_{bn}_{rn}", placeholder="Bidang jalan (mm)")

    if show_b_special:
        st.markdown("### 4. Pengukuran khusus Sarana B")
        for label, col_prefix, key_prefix in (("Tinggi Frame", "Tinggi frame", "tf"), ("Axle Box", "Axle Box", "ax")):
            for bn in (1, 2):
                st.markdown(f"**{label} — Bogie {bn}**")
                for rn in range(1, 5):
                    measures[f"{col_prefix} B{bn} R{rn}"] = st.text_input(
                        f"Roda {rn} — hasil ukur", key=f"{key_prefix}_{bn}_{rn}", placeholder="Hasil ukur (mm)")
        for bn in (1, 2):
            st.markdown(f"**Spring Plank — Bogie {bn}**")
            cols = st.columns(2)
            for i, side in enumerate(("A", "B")):
                with cols[i]:
                    measures[f"Spring plank B{bn} {side}"] = st.text_input(
                        f"Bogie {bn} {side} — hasil ukur", key=f"sp_{bn}_{side}", placeholder="Hasil ukur (mm)")
    if show_back_to_back:
        st.markdown("### 4. Pengukuran Back to Back" if not show_b_special else "**Back to Back**")
        for bn in (1, 2):
            cols = st.columns(2)
            for i, side in enumerate(("A", "B")):
                with cols[i]:
                    measures[f"Back to Back B{bn} {side}"] = st.text_input(
                        f"Bogie {bn} {side} — hasil ukur", key=f"bb_{bn}_{side}", placeholder="Hasil ukur (mm)")

    center_plate = ""
    if not is_repair and not hide_extra:
        st.markdown("### 5. Pengukuran Center Plate")
        center_plate = st.text_input("Tebal Center Plate", placeholder="Isi hasil pengukuran (mis. mm)")

    knuckle1 = knuckle2 = emptyload = boffer = ""
    if not is_repair:
        st.markdown("### 6. Pemeriksaan komponen")
        k1, k2, k3 = st.columns(3)
        with k1:
            knuckle1 = st.text_input("Keausan knuckle Bogie 1")
            knuckle2 = st.text_input("Keausan knuckle Bogie 2")
        with k2:
            if jenis_sarana == "GD":
                emptyload = st.selectbox("Pemeriksaan Empty Load",
                                         ["Belum diperiksa", "Lengkap", "Tidak lengkap", "Tidak berlaku"])
            elif jenis_sarana == "B":
                st.caption("Empty Load tidak berlaku untuk Sarana B.")
            if not hide_extra:
                boffer = st.text_input("Tinggi boffer")
    status = st.selectbox("Status sarana", ["SO", "TSO", "Belum ditentukan"])

    brake = release = torak = ac = cd_ = bc = ""
    if not hide_extra and not is_repair:
        st.markdown("### 7. Pemeriksaan pengereman dan tekanan")
        p1, p2, p3 = st.columns(3)
        with p1:
            brake = st.text_input("Brake")
        with p2:
            release = st.text_input("Release")
        with p3:
            torak = st.text_input("Langkah torak")
        p4, p5, p6 = st.columns(3)
        with p4:
            ac = st.text_input("AC")
        with p5:
            cd_ = st.text_input("CD")
        with p6:
            bc = st.text_input("Tekanan BC")

    st.markdown("### 8. Temuan dan tindakan perawatan")
    pekerjaan = st.text_input("Jenis pekerjaan")
    d1, d2 = st.columns(2)
    with d1:
        sebelum = st.text_area("Kondisi sebelum", height=100)
        tindakan = st.text_area("Tindakan perawatan", height=130)
    with d2:
        sesudah = st.text_area("Kondisi sesudah", height=100)
        lainnya = st.text_area("Lain-lain / temuan pemeriksaan", height=130)
    keterangan = st.text_area("Keterangan tambahan", height=80)

    foto_sarana = foto_sebelum = foto_saat = foto_sesudah = None
    if show_photo:
        st.markdown("### 9. Dokumentasi foto")
        help_txt = f"Maksimal {MAX_PHOTO_MB} MB. Foto dikompres otomatis."
        if is_repair:
            st.caption("Perbaikan wajib 4 foto: sarana, sebelum, saat, dan setelah perbaikan.")
            f1, f2 = st.columns(2)
            with f1:
                foto_sarana = st.file_uploader("Foto sarana *", type=IMG_TYPES, key="up_sarana", help=help_txt)
                foto_sebelum = st.file_uploader("Foto sebelum perbaikan *", type=IMG_TYPES, key="up_before", help=help_txt)
            with f2:
                foto_saat = st.file_uploader("Foto saat perbaikan *", type=IMG_TYPES, key="up_during", help=help_txt)
                foto_sesudah = st.file_uploader("Foto setelah perbaikan *", type=IMG_TYPES, key="up_after", help=help_txt)
        else:
            f1, f2 = st.columns(2)
            with f1:
                foto_sebelum = st.file_uploader("Foto sebelum", type=IMG_TYPES, key="up_before", help=help_txt)
            with f2:
                foto_sesudah = st.file_uploader("Foto sesudah", type=IMG_TYPES, key="up_after", help=help_txt)

    st.markdown("### 10. Petugas (maksimal 3 orang)")
    petugas = []
    for i in range(1, 4):
        st.markdown(f"**Petugas {i}**")
        t1, t2 = st.columns(2)
        with t1:
            nm = st.text_input(f"Nama petugas {i}", key=f"nm_{i}")
        with t2:
            nip = st.text_input(f"NIPP {i}", key=f"nipp_{i}")
        petugas.append((nm, nip))

    submitted = st.form_submit_button("💾 SIMPAN DATA PERAWATAN", type="primary", use_container_width=True)

# --------------------------- SIMPAN ---------------------------
if submitted:
    photos = [("Foto sarana", "Foto Sarana", "SARANA", foto_sarana),
              ("Foto sebelum", "Foto Sebelum", "SEBELUM", foto_sebelum),
              ("Foto saat perbaikan", "Foto Saat Perbaikan", "SAAT_PERBAIKAN", foto_saat),
              ("Foto sesudah", "Foto Sesudah", "SESUDAH", foto_sesudah)]
    errors = []
    if not clean_text(nomor):
        errors.append("Nomor sarana wajib diisi.")
    if jenis_sarana == "Lainnya" and not clean_text(jenis_lain):
        errors.append("Jenis sarana lainnya wajib diisi.")
    for label, _, _, up in photos:
        if is_repair and up is None:
            errors.append(f"{label} wajib diunggah untuk Program Perbaikan.")
        if up is not None and up.size > MAX_PHOTO_MB * 1024 * 1024:
            errors.append(f"{label} melebihi {MAX_PHOTO_MB} MB.")

    if errors:
        for e in errors:
            st.error(e)
        st.info("Form sudah dikosongkan oleh sistem. Isi ulang data setelah memperbaiki isian di atas.")
    else:
        now = waktu_wib()
        record_id = "PRW-" + now.strftime("%Y%m%d-%H%M%S-") + uuid4().hex[:6].upper()
        jenis_final = clean_text(jenis_lain) if jenis_sarana == "Lainnya" else jenis_sarana
        sheet_name = f"{BULAN_ID[tanggal.month - 1]} {tanggal.year}"

        record = {h: "" for h in HEADERS}
        record.update({
            "ID": record_id, "Tanggal perawatan": tanggal.isoformat(),
            "Bulan": BULAN_ID[tanggal.month - 1], "Perbulan": sheet_name, "Tahun": str(tanggal.year),
            "Jenis sarana": jenis_final, "Nomor Sarana": clean_text(nomor).upper(),
            "Program pemeliharaan": program, "Depo/lokasi": clean_text(lokasi),
            "P24/P48 terakhir": p24p48.isoformat(),
            "Nomor bogie 1": clean_text(no_bogie1), "Nomor bogie 2": clean_text(no_bogie2),
            "Keausan Knucle Bogie 1": clean_text(knuckle1), "Keausan Knucle Bogie 2": clean_text(knuckle2),
            "Kelengkapan Emptyload": emptyload, "Tinggi Boffer": clean_text(boffer),
            "Tebal Center Plate": clean_text(center_plate),
            "Brake": clean_text(brake), "Release": clean_text(release), "Langkah torak": clean_text(torak),
            "AC": clean_text(ac), "CD": clean_text(cd_), "Tekanan BC": clean_text(bc),
            "Jenis Pekerjaan": clean_text(pekerjaan), "Kondisi Sebelum": clean_text(sebelum),
            "Tindakan Perawatan": clean_text(tindakan), "Kondisi Sesudah": clean_text(sesudah),
            "Lain-lain": clean_text(lainnya), "Status": status, "Keterangan": clean_text(keterangan),
            "Waktu Input": now.strftime("%Y-%m-%d %H:%M:%S"), "Dibuat Oleh": user_label,
            "Status Approval": "Belum Approve", "Disetujui Oleh": "", "Waktu Approval": "",
        })
        for k, v in measures.items():
            record[k] = clean_text(v)
        for idx, (nm, nip) in enumerate(petugas, start=1):
            suffix = "" if idx == 1 else f" {idx}"
            record[f"Nama Petugas{suffix}"] = clean_text(nm)
            record[f"NIPP{suffix}"] = clean_text(nip)

        try:
            with st.spinner("Menyimpan data..."):
                to_upload = [(col, tag, up) for _, col, tag, up in photos if up is not None]
                if to_upload:
                    drive = get_drive_service()
                    if drive is None:
                        raise RuntimeError("Google Drive belum terhubung. Hubungkan lewat menu samping, "
                                           "lalu ulangi pengisian.")
                    check_folder_once(drive)
                    for col, tag, up in to_upload:
                        safe = re.sub(r"[^A-Za-z0-9._ -]", "_", up.name or "foto.jpg")
                        record[col] = upload_photo(drive, up, f"{record_id}_{tag}_{safe}")
                append_row_safe(sheet_name, tanggal.year, record)
                log_activity(record_id, record["Nomor Sarana"], f"Program {program} / {status}")
            st.session_state["flash"] = f"Data berhasil disimpan. Nomor referensi: {record_id}"
            st.rerun()
        except Exception as exc:
            st.error(f"Penyimpanan belum berhasil: {exc}")
            msg = str(exc)
            if "429" in msg or "Quota exceeded" in msg:
                st.warning("Kuota Google Sheets sedang penuh. Tunggu 1–2 menit lalu coba lagi.")
            if any(record.get(c) for _, c, _, _ in photos):
                st.warning("Sebagian foto sudah terunggah tetapi baris data belum tersimpan. "
                           "Periksa folder Drive agar tidak ada foto yatim.")
            st.info("Form sudah dikosongkan oleh sistem; isi ulang data.")

st.markdown("<hr><div class='small-muted'>M-PAS v2 · Input Perawatan & Perbaikan · "
            "Dashboard, riwayat, edit, persetujuan, dan laporan ada di aplikasi v1</div>",
            unsafe_allow_html=True)

