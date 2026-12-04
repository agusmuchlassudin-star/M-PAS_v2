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

# Logo M-PAS versi 2 (WebP 256x256, base64). Dipakai di header halaman dan ikon tab browser.
MPAS_LOGO_BASE64 = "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"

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
