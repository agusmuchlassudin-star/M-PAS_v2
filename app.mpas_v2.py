"""
M-PAS v2 | Input Perawatan & Perbaikan (versi ringan)

Perbedaan utama dengan v1 (supaya cepat):
- TIDAK membaca seluruh isi spreadsheet saat halaman dibuka (v1 membaca semua tab bulanan).
- TIDAK mengecek/membagikan izin Spreadsheet setiap rerun.
- Koneksi Google & sheet bulanan di-cache, jadi simpan data cukup 1-2 panggilan API.
- Foto dikompres otomatis (maks 1600 px, JPEG) sebelum diunggah ke Google Drive.
- Login Google Drive memakai state stateless + refresh token yang disimpan di server,
  sehingga tidak gagal ketika halaman dimuat ulang setelah redirect Google.

Pembaruan tampilan:
- GD P1/P3/P6/P12: urutan di layar = knuckle B1, no bogie B1, roda B1, lalu knuckle B2,
  no bogie B2, roda B2 (urutan kolom di spreadsheet TIDAK berubah).
- Judul BOGIE 1 / BOGIE 2 berwarna merah + garis pemisah.
- Batas ukuran roda: diameter 698–774, flens 0–8, bidang jalan 27–35 mm (di luar batas = peringatan & tidak tersimpan).
- Kolom pengukuran memunculkan keyboard angka di HP.
- Notifikasi "DATA SUDAH TERSIMPAN" / "DATA GAGAL TERSIMPAN".
- Konfirmasi "Yakin anda mau keluar?" (tombol Keluar & tombol kembali/tutup browser).
- P24/P48 terakhir diisi manual (DD-MM-YYYY); tanggal perawatan juga tampil DD-MM-YYYY.
- Login bertahan walau halaman termuat ulang (token login di alamat halaman, berlaku 12 jam).
- Layar tidak meredup/hitam saat mengisi: form memakai st.fragment & efek redup dimatikan.
- Pilih nomor sarana / ganti bulan tanggal -> P24/P48 terakhir, pengukuran & nomor bogie terisi otomatis dari data bulan sebelumnya (tinggal edit yang berubah).
- Nomor sarana dipilih dari tab 'Master Sarana' (nomor tidak terdaftar tidak bisa diinput).
- Setelah simpan BERHASIL, seluruh isian (termasuk foto) otomatis dikosongkan.
- Akun yang sama boleh login di beberapa HP/tab sekaligus; draf & isian tiap perangkat terpisah.
- Simpan idempoten: tekan SIMPAN 2x / setelah notifikasi tidak muncul = data tetap masuk 1x saja.
- Isian tidak hilang bila sinyal putus / gagal simpan: disimpan sebagai draf di server
  dan dipulihkan otomatis setelah login ulang.

Data tetap ditulis ke Google Spreadsheet yang sama dengan v1 (kolom & tab bulanan sama),
sehingga Dashboard/Riwayat/Laporan di v1 tetap membaca data dari v2.
"""
import base64
import hashlib
import hmac
import json
import re
import time
from datetime import date, datetime
from io import BytesIO
from uuid import uuid4
from zoneinfo import ZoneInfo

import gspread
import streamlit as st
import streamlit.components.v1 as components
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials as OAuthCredentials
from google.oauth2.service_account import Credentials
from google_auth_oauthlib.flow import Flow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from PIL import Image, ImageOps

# ---------------------------------------------------------------------------
# LOGO. Ada 2 cara (pilih salah satu):
#  (1) Tempel isi base64 logo di antara tanda kutip di bawah ini, ATAU
#  (2) Simpan kedua baris logo di file terpisah bernama  mpas_logos.py  (satu folder
#      dengan file ini) sehingga setiap pembaruan kode tidak perlu menempel logo lagi:
#          MPAS_LOGO_BASE64 = "...."
#          MPAS_ICON_BASE64 = "...."
# Bila keduanya kosong aplikasi tetap jalan, hanya logo yang tidak tampil.
# ---------------------------------------------------------------------------
# Logo M-PAS versi 2 dengan badge "VERSI 2" (WebP 256x256, base64). Dipakai di header halaman.
MPAS_LOGO_BASE64 = ""
# Logo polos tanpa badge (WebP 64x64, base64). Dipakai sebagai ikon tab browser.
MPAS_ICON_BASE64 = ""
if not (MPAS_LOGO_BASE64 or MPAS_ICON_BASE64):
    try:
        from mpas_logos import MPAS_LOGO_BASE64, MPAS_ICON_BASE64  # noqa: F811
    except ImportError:
        pass

# --------------------------- KONFIGURASI ---------------------------
WIB = ZoneInfo("Asia/Jakarta")
LOG_SHEET_NAME = "Log Aktivitas"
MASTER_SHEET_NAME = "Master Sarana"   # tab daftar nomor sarana resmi (dipakai v1 & v2)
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
TYPES = ["GD", "GB", "B", "BP", "Lainnya"]
# Sarana BP hanya boleh 4 nomor ini (sumber utama: tab Master Sarana dengan Jenis = BP;
# daftar ini dipakai bila tab Master Sarana belum dibuat).
BP_DEFAULT_NUMBERS = ["00701", "00702", "00903", "00904"]
IMG_TYPES = ["jpg", "jpeg", "png", "webp"]

# Program GD yang memakai urutan tampilan per-bogie (knuckle -> no bogie -> roda).
GD_ORDER_PROGRAMS = ["P1", "P3", "P6", "P12"]

# Semua isian form memakai key berawalan "f_" agar bisa disimpan sebagai draf & dikosongkan.
# Key "f_up_" = unggahan foto (tidak bisa dipulihkan otomatis oleh browser).
STICKY_KEYS = ["jenis_sarana_dynamic", "program_dynamic"]   # ikut draf, tidak dikosongkan
SELECT_KEYS = {"f_status", "f_emptyload", "f_rid"}                   # pilihan bawaan, bukan "isian"


def waktu_wib():
    return datetime.now(WIB)


def clean_text(value):
    return str(value or "").strip()


def parse_tanggal_manual(text):
    """Ubah teks tanggal ketikan manual (DD-MM-YYYY) menjadi date. Kosong = boleh."""
    t = clean_text(text)
    if not t:
        return None, ""
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%d-%m-%y", "%d/%m/%y"):
        try:
            return datetime.strptime(t, fmt).date(), ""
        except ValueError:
            pass
    return None, "Format tanggal P24/P48 terakhir salah. Gunakan DD-MM-YYYY, contoh 15-03-2026."


# --------------------------- BATAS UKURAN RODA ---------------------------
# (nama, minimum, maksimum) dalam mm. Di luar batas = ada peringatan & data TIDAK bisa disimpan.
UKURAN_LIMIT = {
    "Diameter": ("Diameter", 698.0, 774.0),
    "Flens": ("Flens", 0.0, 8.0),
    "Bidang Jalan": ("Bidang jalan", 27.0, 35.0),
}
_UKURAN_RE = re.compile(r"^(Diameter|Flens|Bidang Jalan) B(\d) R(\d)$")


def cek_ukuran(jenis, nilai):
    """Kembalikan teks peringatan bila nilai ukuran tidak valid / di luar batas, selain itu ''."""
    nama, lo, hi = UKURAN_LIMIT[jenis]
    t = clean_text(nilai)
    if not t:
        return ""                      # kosong = belum diisi (diperbolehkan)
    t = re.sub(r"\s*mm$", "", t, flags=re.I).replace(",", ".")
    try:
        x = float(t)
    except ValueError:
        return f"{nama} \"{clean_text(nilai)}\" bukan angka (contoh: 12,5)."
    if x < lo or x > hi:
        return f"{nama} {clean_text(nilai)} mm di luar batas {lo:g}–{hi:g} mm."
    return ""


def validasi_ukuran(measures):
    """Periksa semua ukuran roda. Kembalikan daftar peringatan lengkap dengan Bogie/Roda."""
    out = []
    for kolom, nilai in measures.items():
        m = _UKURAN_RE.match(kolom)
        if not m:
            continue
        msg = cek_ukuran(m.group(1), nilai)
        if msg:
            out.append(f"Bogie {m.group(2)} Roda {m.group(3)}: {msg}")
    return out


# --------------------------- HALAMAN & TEMA ---------------------------
def _logo_img():
    if not MPAS_LOGO_BASE64:
        return ""
    return f'<img src="data:image/webp;base64,{MPAS_LOGO_BASE64}" class="mpas-logo">'


_icon = "🛠️"
if MPAS_ICON_BASE64 or MPAS_LOGO_BASE64:
    try:
        _icon = Image.open(BytesIO(base64.b64decode(MPAS_ICON_BASE64 or MPAS_LOGO_BASE64))).convert("RGBA")
        _icon.thumbnail((64, 64))
    except Exception:
        _icon = "🛠️"

st.set_page_config(page_title="M-PAS.v2 | Input Perawatan", page_icon=_icon,
                   layout="wide", initial_sidebar_state="collapsed")

st.markdown("""
<style>
:root { color-scheme: dark; }
html, body { overscroll-behavior-y: contain; background:#071827; }
/* Jangan meredupkan layar saat aplikasi memproses isian (penyebab layar tampak hitam) */
.stale-element, [data-stale="true"], .element-container, [data-testid="stElementContainer"]
  { opacity:1 !important; transition:none !important; }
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
/* Pemisah & judul bogie berwarna merah */
.bogie-sep { border:0; border-top:3px dashed #ff4b4b; margin:26px 0 10px 0; }
.bogie-head { color:#ff4b4b !important; font-weight:850; font-size:20px; letter-spacing:.5px;
              border-left:6px solid #ff4b4b; background:rgba(255,75,75,.12);
              padding:6px 12px; border-radius:6px; margin:10px 0 8px 0; }
.wheel-label { color:#ffd2a8; font-weight:700; margin:8px 0 0 0; }
.ukuran-warn { color:#ff8a8a !important; font-weight:700; font-size:14px; margin:2px 0 6px 0; }
/* Teks notifikasi (sukses/gagal/info/peringatan) gelap di atas latar terang */
[data-testid="stAlert"], [data-testid="stAlert"] *,
[data-testid="stSidebar"] [data-testid="stAlert"] *,
[data-testid="stToast"], [data-testid="stToast"] * { color:#12283b !important; }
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


def bogie_header(bn):
    """Judul BOGIE merah; sebelum Bogie 2 diberi garis pemisah."""
    if bn > 1:
        st.markdown("<hr class='bogie-sep'>", unsafe_allow_html=True)
    st.markdown(f"<div class='bogie-head'>BOGIE {bn}</div>", unsafe_allow_html=True)


# Kosongkan isian form bila diminta pada run sebelumnya (harus sebelum widget dibuat).
# Nilai widget diisi ulang ke nilai awal (bukan dihapus) supaya tampilan di browser ikut
# kosong. Uploader foto dikosongkan dengan mengganti versi key-nya (up_ver).
if st.session_state.pop("_reset_form", False):
    st.session_state["up_ver"] = st.session_state.get("up_ver", 0) + 1
    for _k in ("_prefill_for", "_prefill_month", "_prefilled", "_prefill_info", "_dup_changed"):
        st.session_state.pop(_k, None)
    for _k in [k for k in list(st.session_state.keys()) if str(k).startswith("f_")]:
        if str(_k).startswith("f_up_"):
            del st.session_state[_k]
        elif _k == "f_tanggal":
            st.session_state[_k] = date.today()
        elif _k == "f_status":
            st.session_state[_k] = "SO"
        elif _k == "f_emptyload":
            st.session_state[_k] = "Belum diperiksa"
        else:
            st.session_state[_k] = ""


# --------------------------- LOGIN ---------------------------
def load_users():
    users = {str(k).strip(): str(v) for k, v in st.secrets.get("users", {}).items()}
    if not users:
        users = {str(st.secrets.get("app_username", "admin")).strip(): str(st.secrets.get("app_password", ""))}
    return users


LOGIN_HOURS = 12  # lama login bertahan walau halaman termuat ulang


def _login_secret():
    """Kunci tanda tangan token login. Bisa diatur lewat session_secret di Secrets;
    bila kosong diturunkan dari daftar akun (ganti password = semua login lama batal)."""
    sec = clean_text(st.secrets.get("session_secret", ""))
    if not sec:
        sec = hashlib.sha256(repr(sorted(load_users().items())).encode()).hexdigest()
    return sec.encode()


def make_login_token(user, dev):
    """Token login: user | masa berlaku | ID perangkat. ID perangkat membuat setiap HP/tab
    punya draf sendiri walau memakai akun yang sama."""
    exp = int(time.time()) + LOGIN_HOURS * 3600
    payload = f"{user}|{exp}|{dev}"
    sig = hmac.new(_login_secret(), payload.encode(), hashlib.sha256).hexdigest()[:32]
    return base64.urlsafe_b64encode(f"{payload}|{sig}".encode()).decode().rstrip("=")


def read_login_token(token):
    """Kembalikan (username, id_perangkat) bila token sah & belum kedaluwarsa, selain itu None."""
    try:
        raw = base64.urlsafe_b64decode(str(token) + "=" * (-len(str(token)) % 4)).decode()
        user, exp, dev, sig = raw.rsplit("|", 3)
        good = hmac.new(_login_secret(), f"{user}|{exp}|{dev}".encode(), hashlib.sha256).hexdigest()[:32]
        if not hmac.compare_digest(sig, good) or int(exp) < time.time():
            return None
        return (user, dev) if user in load_users() else None
    except Exception:
        return None


def drop_login_token():
    if "s" in st.query_params:
        del st.query_params["s"]


if not st.session_state.get("authenticated", False):
    # Login otomatis bila halaman termuat ulang (token login tersimpan di alamat halaman).
    _auto = read_login_token(st.query_params.get("s", ""))
    if _auto:
        st.session_state["authenticated"] = True
        st.session_state["login_user"], st.session_state["device_id"] = _auto
        st.session_state["draft_checked"] = False
    elif st.query_params.get("s"):
        drop_login_token()  # token kedaluwarsa / tidak sah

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
            st.session_state["device_id"] = uuid4().hex[:12]
            st.session_state["draft_checked"] = False
            st.query_params["s"] = make_login_token(lu.strip(), st.session_state["device_id"])
            st.rerun()
        else:
            st.error("Username atau password tidak sesuai.")
    st.stop()

cfg = st.secrets
user_label = clean_text(cfg.get("nama_pengguna", "")) or st.session_state.get("login_user", "Petugas aplikasi")
folder_id = clean_text(cfg.get("drive_folder_id", ""))
make_public = bool(cfg.get("share_photos_publicly", False))


# --------------------------- DRAF (ANTI DATA HILANG) ---------------------------
@st.cache_resource
def draft_store():
    """Draf isian per pengguna, disimpan di memori server.
    Tetap ada walau sinyal putus / halaman dimuat ulang, selama server aplikasi tidak restart."""
    return {}


def draft_key():
    """Draf per akun + per perangkat, sehingga akun yang sama di 2 HP tidak saling mengganggu."""
    user = st.session_state.get("login_user") or user_label
    return f"{user}#{st.session_state.get('device_id', '')}"


def form_values():
    return {k: v for k, v in st.session_state.items()
            if (str(k).startswith("f_") and not str(k).startswith("f_up_")) or k in STICKY_KEYS}


def form_has_data():
    for k, v in st.session_state.items():
        k = str(k)
        if k.startswith("f_up_") and v is not None:
            return True
        if k.startswith("f_") and k not in SELECT_KEYS and isinstance(v, str) and v.strip():
            return True
    return False


def save_draft():
    if form_has_data():
        store = draft_store()
        store[draft_key()] = {"values": form_values(), "ts": time.time(),
                              "waktu": waktu_wib().strftime("%d/%m/%Y %H:%M")}
        for k in [k for k, v in store.items() if time.time() - v.get("ts", 0) > 48 * 3600]:
            store.pop(k, None)     # buang draf perangkat yang sudah lama tidak dipakai
    else:
        draft_store().pop(draft_key(), None)


def restore_draft_once():
    if st.session_state.get("draft_checked"):
        return
    st.session_state["draft_checked"] = True
    d = draft_store().get(draft_key())
    if not d:
        return
    for k, v in d["values"].items():
        st.session_state[k] = v
    st.session_state["_prefill_for"] = clean_text(d["values"].get("f_nomor"))
    _tg = d["values"].get("f_tanggal")
    _tg = _tg if isinstance(_tg, date) else date.today()
    st.session_state["_prefill_month"] = (_tg.year, _tg.month)
    st.session_state["draft_notice"] = (
        f"Isian yang belum tersimpan (terakhir {d['waktu']} WIB) sudah dipulihkan. "
        "Periksa kembali, unggah ulang foto bila ada, lalu tekan SIMPAN.")


def exit_guard(dirty):
    """Konfirmasi saat tombol kembali (back) HP/browser ditekan atau tab ditutup."""
    html_code = (f"""
<script>
(function() {{
  try {{
    var w = window.parent;
    w.__mpasDirty = {str(bool(dirty)).lower()};
    if (w.__mpasGuard) return;
    w.__mpasGuard = true;
    w.addEventListener('beforeunload', function(e) {{
      if (w.__mpasDirty && !w.__mpasLeaving) {{ e.preventDefault(); e.returnValue = ''; return ''; }}
    }});
    w.history.pushState({{mpas: 1}}, '', w.location.href);
    w.addEventListener('popstate', function() {{
      if (w.__mpasLeaving) return;
      var pesan = w.__mpasDirty
        ? 'Data belum disimpan. Yakin anda mau keluar?'
        : 'Yakin anda mau keluar?';
      if (w.confirm(pesan)) {{
        w.__mpasLeaving = true;
        w.history.back();
      }} else {{
        w.history.pushState({{mpas: 1}}, '', w.location.href);
      }}
    }});
  }} catch (err) {{}}
}})();
</script>""")
    if hasattr(st, "iframe"):          # Streamlit versi baru
        st.iframe(html_code, height=1)
    else:                              # Streamlit versi lama
        components.html(html_code, height=0)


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


# --------------------------- MASTER NOMOR SARANA ---------------------------
INACTIVE_WORDS = {"nonaktif", "non aktif", "tidak aktif", "afkir", "dihapus", "0", "false", "tidak"}


@st.cache_data(ttl=600, show_spinner=False)
def _read_master_rows():
    """Baca tab Master Sarana (di-cache 10 menit). None bila tab belum dibuat.
    Bila gagal membaca, exception dilempar sehingga hasil gagal TIDAK ikut ter-cache."""
    sh = get_spreadsheet()
    try:
        ws = sh.worksheet(MASTER_SHEET_NAME)
    except gspread.WorksheetNotFound:
        return None
    return ws.get_all_values()


def load_master_sarana():
    """Kembalikan {'state': 'ok'|'missing'|'error', 'items': [(nomor, jenis)], 'msg': str}."""
    try:
        rows = _read_master_rows()
    except Exception as exc:
        return {"state": "error", "items": [], "msg": str(exc)}
    if not rows or len(rows) < 2:
        return {"state": "missing", "items": [], "msg": ""}
    head = [clean_text(h).casefold() for h in rows[0]]
    i_no = next((i for i, h in enumerate(head) if "nomor" in h), 0)
    i_jenis = next((i for i, h in enumerate(head) if "jenis" in h), None)
    i_stat = next((i for i, h in enumerate(head) if h in ("status", "aktif")), None)
    items = []
    for r in rows[1:]:
        no = clean_text(r[i_no]) if i_no < len(r) else ""
        if not no:
            continue
        if i_stat is not None and i_stat < len(r) and clean_text(r[i_stat]).casefold() in INACTIVE_WORDS:
            continue
        jenis = clean_text(r[i_jenis]) if (i_jenis is not None and i_jenis < len(r)) else ""
        items.append((no, jenis))
    return {"state": "ok" if items else "missing", "items": items, "msg": ""}


def master_options(master, jenis):
    """Daftar nomor sarana terdaftar untuk jenis yang dipilih."""
    if jenis == "BP":     # BP ketat: hanya baris Master Sarana yang Jenis-nya tepat 'BP'
        return sorted({n for n, j in master["items"] if j.casefold() == "bp"})
    return sorted({n for n, j in master["items"]
                   if jenis == "Lainnya" or not j or j.casefold() == jenis.casefold()})


def nomor_field(jenis):
    """Kolom Nomor sarana: pilihan dari Master Sarana (tidak bisa mengetik nomor sembarang)."""
    master = load_master_sarana()
    if master["state"] == "ok":
        opts = master_options(master, jenis)
        if st.session_state.get("f_nomor") not in opts:
            st.session_state["f_nomor"] = None
        val = st.selectbox("Nomor sarana * (pilih dari daftar)", opts, index=None, key="f_nomor",
                           placeholder="Ketik untuk mencari nomor sarana")
        if not opts:
            st.warning(f"Belum ada nomor sarana jenis {jenis} di tab '{MASTER_SHEET_NAME}'.")
        else:
            st.caption(f"{len(opts)} nomor terdaftar. Nomor tidak ada di daftar = tidak bisa diinput; "
                       "hubungi admin untuk menambahkannya.")
        if st.button("🔄 Muat ulang daftar sarana", key="btn_reload_master"):
            _read_master_rows.clear()
        return val or ""
    if master["state"] == "error":
        st.error("❌ Daftar nomor sarana gagal dimuat, sehingga data belum bisa disimpan. "
                 f"Periksa sinyal lalu tekan muat ulang. ({master['msg'][:120]})")
        if st.button("🔄 Muat ulang daftar sarana", key="btn_reload_master"):
            _read_master_rows.clear()
        return ""
    # Tab Master Sarana belum dibuat / masih kosong.
    if jenis == "BP":     # BP tetap dibatasi 4 nomor, tidak boleh diketik bebas
        if st.session_state.get("f_nomor") not in BP_DEFAULT_NUMBERS:
            st.session_state["f_nomor"] = None
        val = st.selectbox("Nomor sarana * (pilih dari daftar)", BP_DEFAULT_NUMBERS, index=None,
                           key="f_nomor", placeholder="Pilih nomor sarana BP")
        return val or ""
    st.warning(f"Tab '{MASTER_SHEET_NAME}' belum ada/kosong, jadi nomor sarana belum diperiksa.")
    return st.text_input("Nomor sarana *", key="f_nomor", placeholder="Contoh: GD 421005")


@st.cache_resource
def sheet_write_lock():
    """Kunci agar dua petugas yang menyimpan bersamaan tidak menimpa baris yang sama."""
    import threading
    return threading.Lock()


def write_row_at_next_free(ws, values, record_id=None):
    """Tulis satu baris PERSIS mulai kolom A di baris kosong berikutnya.
    Bila record_id sudah ada di kolom A, TIDAK menulis lagi (cegah data ganda).
    Return (nomor_baris, sudah_ada_sebelumnya)."""
    with sheet_write_lock():
        col = ws.col_values(1)                       # kolom A = ID, selalu terisi pada tiap data
        if record_id and record_id in col:
            return col.index(record_id) + 1, True
        next_row = max(len(col), 1) + 1
        # Lewati baris yang sudah ada isinya di kolom lain (mis. baris lama yang melenceng),
        # supaya data yang sudah ada tidak tertimpa.
        for _ in range(100):
            if next_row > ws.row_count or not any(clean_text(c) for c in ws.row_values(next_row)):
                break
            next_row += 1
        if next_row > ws.row_count:
            ws.add_rows(max(500, next_row - ws.row_count))
        ws.update(range_name=f"A{next_row}", values=[values], value_input_option="RAW")
        return next_row, False


def append_row_safe(sheet_name, year, record):
    """Tambah satu baris sesuai urutan kolom sheet. Return True bila ID itu sudah tercatat
    sebelumnya (tidak ditulis ulang). Bila koneksi cache kedaluwarsa, ulangi sekali."""
    low = {str(k).lower(): v for k, v in record.items()}
    for attempt in (1, 2):
        try:
            ws, headers = get_month_ws(sheet_name, year)
            _, existed = write_row_at_next_free(ws, [low.get(h.lower(), "") for h in headers],
                                                record_id=record.get("ID"))
            return existed
        except Exception:
            if attempt == 2:
                raise
            get_month_ws.clear()
            get_spreadsheet.clear()


@st.cache_resource
def saved_forms():
    """Daftar formulir yang SUDAH tersimpan (ID -> tab, sidik isi, waktu). Memori server."""
    return {}


def remember_saved(rid, sheet_name, fp):
    reg = saved_forms()
    reg[rid] = {"sheet": sheet_name, "fp": fp, "ts": time.time()}
    for k in [k for k, v in reg.items() if time.time() - v["ts"] > 48 * 3600]:
        reg.pop(k, None)


def already_saved(rid, sheet_name, year):
    """Cek apakah formulir dengan ID ini sudah tersimpan (memori server, lalu kolom A sheet)."""
    reg = saved_forms().get(rid)
    if reg:
        return reg
    ws, _ = get_month_ws(sheet_name, year)
    if rid in ws.col_values(1):
        return {"sheet": sheet_name, "fp": None, "ts": time.time()}
    return None


def form_fingerprint(record, photos):
    """Sidik isi formulir (tanpa ID & waktu) untuk membedakan 'tekan simpan ulang' dari 'isi berubah'."""
    base = {k: v for k, v in record.items() if k not in ("ID", "Waktu Input")}
    base["_foto"] = [(up.name, up.size) for _, _, _, up in photos if up is not None]
    return hashlib.sha1(json.dumps(base, sort_keys=True, default=str).encode()).hexdigest()


def log_activity(record_id, nomor, note):
    try:
        get_log_ws().append_row(
            [waktu_wib().strftime("%Y-%m-%d %H:%M:%S"), record_id, "INPUT", user_label, nomor, note],
            value_input_option="RAW",
        )
    except Exception:
        pass  # log bersifat pelengkap; jangan gagalkan penyimpanan data


# --------------------------- DATA BULAN SEBELUMNYA (ISI OTOMATIS) ---------------------------
# Acuan = bulan dari 'Tanggal pemeriksaan / perawatan' yang dipilih di form.
PREFILL_MONTHS_BACK = 1   # hanya 1 bulan sebelumnya (mis. tanggal Januari -> data tab Desember)


@st.cache_resource(ttl=600, show_spinner=False)
def _sheet_titles():
    return [w.title for w in get_spreadsheet().worksheets()]


@st.cache_resource(ttl=300, show_spinner=False)
def _sheet_values(title):
    """Isi satu tab bulanan (di-cache 5 menit, dipakai bersama semua petugas)."""
    return get_spreadsheet().worksheet(title).get_all_values()


def _norm_no(v):
    return re.sub(r"\s+", "", str(v or "")).upper()


def _months_before(d, n):
    y, m = d.year, d.month
    for _ in range(n):
        m -= 1
        if m == 0:
            m, y = 12, y - 1
        yield f"{BULAN_ID[m - 1]} {y}"


def prefill_map(rec):
    """Ubah satu baris data (kunci = nama kolom huruf kecil) menjadi {key widget: nilai}.
    Hanya data pengukuran & nomor bogie; hasil uji rem, temuan, foto, petugas TIDAK ikut."""
    out = {}

    def put(key, header):
        v = clean_text(rec.get(header.casefold(), ""))
        if v:
            out[key] = v

    for b in (1, 2):
        put(f"f_bogie_{b}", f"Nomor bogie {b}")
        put(f"f_knuckle_{b}", f"Keausan Knucle Bogie {b}")
        for r in range(1, 5):
            put(f"f_d_{b}_{r}", f"Diameter B{b} R{r}")
            put(f"f_f_{b}_{r}", f"Flens B{b} R{r}")
            put(f"f_j_{b}_{r}", f"Bidang Jalan B{b} R{r}")
            put(f"f_tf_{b}_{r}", f"Tinggi frame B{b} R{r}")
            put(f"f_ax_{b}_{r}", f"Axle Box B{b} R{r}")
        for side in ("A", "B"):
            put(f"f_sp_{b}_{side}", f"Spring plank B{b} {side}")
            put(f"f_bb_{b}_{side}", f"Back to Back B{b} {side}")
    put("f_center_plate", "Tebal Center Plate")
    put("f_boffer", "Tinggi Boffer")
    return out


def _fmt_p24(v):
    """Tanggal P24/P48 dari sheet (umumnya YYYY-MM-DD) -> teks DD-MM-YYYY untuk kolom isian."""
    t = clean_text(v)
    if not t:
        return ""
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(t, fmt).strftime("%d-%m-%Y")
        except ValueError:
            pass
    return ""


def prefill_keys():
    """Semua kolom isian yang diisi otomatis dari data bulan sebelumnya."""
    keys = ["f_p24", "f_center_plate", "f_boffer"]
    for b in (1, 2):
        keys += [f"f_bogie_{b}", f"f_knuckle_{b}"]
        for r in range(1, 5):
            keys += [f"f_d_{b}_{r}", f"f_f_{b}_{r}", f"f_j_{b}_{r}", f"f_tf_{b}_{r}", f"f_ax_{b}_{r}"]
        keys += [f"f_sp_{b}_A", f"f_sp_{b}_B", f"f_bb_{b}_A", f"f_bb_{b}_B"]
    return keys


def find_previous_record(nomor, tanggal):
    """Cari data terakhir nomor sarana ini pada bulan-bulan sebelum tanggal pemeriksaan.
    Return (isian, nama_tab, tanggal_data) atau None."""
    want = _norm_no(nomor)
    titles = set(_sheet_titles())
    for title in _months_before(tanggal, PREFILL_MONTHS_BACK):
        if title not in titles:
            continue
        rows = _sheet_values(title)
        if len(rows) < 2:
            continue
        head = [clean_text(h).casefold() for h in rows[0]]
        if "nomor sarana" not in head:
            continue
        i_no = head.index("nomor sarana")
        i_tgl = head.index("tanggal perawatan") if "tanggal perawatan" in head else None
        cands, p24c = [], []
        for r in rows[1:]:
            if i_no < len(r) and _norm_no(r[i_no]) == want:
                rec = {head[i]: r[i] for i in range(min(len(head), len(r)))}
                tgl = clean_text(rec.get("tanggal perawatan", "")) if i_tgl is not None else ""
                p24 = _fmt_p24(rec.get("p24/p48 terakhir", ""))
                if p24:
                    p24c.append((tgl, p24))
                fills = prefill_map(rec)
                if fills:   # lewati baris tanpa pengukuran (mis. Perbaikan)
                    cands.append((tgl, fills))
        if cands or p24c:
            cands.sort(key=lambda x: x[0])
            p24c.sort()
            tgl, fills = cands[-1] if cands else (p24c[-1][0], {})
            fills = dict(fills)
            if p24c:
                fills["f_p24"] = p24c[-1][1]   # P24/P48 terakhir paling baru
            return fills, title, tgl
    return None


def apply_prefill(nomor, tanggal):
    """Dipanggil SEBELUM kolom pengukuran dibuat. Saat nomor sarana ATAU bulan pada tanggal
    pemeriksaan berganti, semua kolom pengukuran diganti dengan data bulan sebelumnya."""
    cur = clean_text(nomor)
    mkey = (tanggal.year, tanggal.month)    # ganti BULAN pada tanggal = acuan bulan sebelumnya berubah
    if st.session_state.get("_prefill_for") == cur and st.session_state.get("_prefill_month") == mkey:
        return
    same_empty = (st.session_state.get("_prefill_for") == cur and not cur)
    st.session_state["_prefill_for"] = cur
    st.session_state["_prefill_month"] = mkey
    if same_empty:      # belum ada nomor sarana: jangan hapus isian yang sudah diketik petugas
        return
    # Nomor sarana berganti = kereta lain: SEMUA isian pengukuran milik nomor sebelumnya
    # (termasuk yang sempat diedit) dikosongkan, lalu diganti data nomor yang baru.
    for k in prefill_keys():
        st.session_state[k] = ""
    st.session_state["_prefilled"] = {}
    st.session_state.pop("_prefill_info", None)
    if not cur:
        return
    try:
        with st.spinner("Mengambil data bulan sebelumnya..."):
            found = find_previous_record(cur, tanggal)
    except Exception as exc:
        st.session_state["_prefill_info"] = {"nomor": cur, "error": str(exc)[:150]}
        return
    if not found:
        st.session_state["_prefill_info"] = {"nomor": cur, "none": True,
                                             "bulan": ", ".join(_months_before(tanggal, PREFILL_MONTHS_BACK))}
        return
    fills, title, tgl = found
    done = {}
    for k, v in fills.items():
        st.session_state[k] = v
        done[k] = v
    st.session_state["_prefilled"] = done
    st.session_state["_prefill_info"] = {"nomor": cur, "title": title, "tgl": tgl, "n": len(done)}


def prefill_banner(nomor):
    info = st.session_state.get("_prefill_info")
    if not info or info.get("nomor") != clean_text(nomor):
        return
    if info.get("error"):
        st.warning("Data bulan sebelumnya belum bisa dimuat, silakan isi manual. "
                   f"({info['error']})")
    elif info.get("none"):
        bulan = f" ({info['bulan']})" if info.get("bulan") else ""
        st.caption(f"Belum ada data pengukuran {info['nomor']} pada bulan sebelumnya{bulan}, "
                   "silakan isi manual.")
    else:
        tgl = ""
        if info.get("tgl"):
            try:
                tgl = f" (tanggal {datetime.strptime(info['tgl'][:10], '%Y-%m-%d').strftime('%d-%m-%Y')})"
            except ValueError:
                tgl = f" (tanggal {info['tgl']})"
        st.info(f"📋 {info['n']} isian terisi otomatis dari data **{info['title']}**{tgl}. "
                "Ubah hanya bagian yang hasil pengukuran hari ini berbeda; yang sama biarkan saja. "
                "Bila nomor sarana atau bulan tanggal diganti, seluruh isian ini ikut berganti.")
        if st.session_state.get("_prefilled") and st.button("🧹 Kosongkan isian otomatis",
                                                            key="btn_clear_prefill"):
            for k, v in st.session_state["_prefilled"].items():
                if clean_text(st.session_state.get(k)) == clean_text(v):
                    st.session_state[k] = ""
            st.session_state["_prefilled"] = {}
            st.session_state["_prefill_info"] = {"nomor": clean_text(nomor), "none": True}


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


def clear_oauth_params():
    """Hapus parameter balikan Google saja; token login (s) tetap dipertahankan."""
    for k in ("code", "state", "scope", "authuser", "prompt", "hd", "iss"):
        if k in st.query_params:
            del st.query_params[k]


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
        clear_oauth_params()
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
        clear_oauth_params()
        st.rerun()
    except Exception as exc:
        st.error(f"Otorisasi Google Drive gagal: {exc}")
        clear_oauth_params()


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
restore_draft_once()

# Menu Google Drive & muat-ulang Sheets disembunyikan saat semuanya normal.
# Otomatis muncul lagi bila Drive belum terhubung; atau paksa tampil dengan
# menambahkan  show_admin_menu = true  di Secrets.
oc = oauth_cfg()
drive_ok = bool(oc and current_refresh_token())
show_admin = bool(cfg.get("show_admin_menu", False))

with st.sidebar:
    st.markdown("## 🚆 M-PAS v2")
    st.caption(f"Pengguna: {user_label}")

    if show_admin or not drive_ok:
        st.divider()
        st.markdown("**Google Drive (foto)**")
        if not oc:
            st.warning("Isi [google_oauth] di Secrets untuk mengaktifkan unggah foto.")
        elif drive_ok:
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

    if show_admin:
        st.divider()
        if st.button("Muat ulang koneksi Sheets", use_container_width=True):
            get_month_ws.clear()
            get_log_ws.clear()
            get_spreadsheet.clear()
            _read_master_rows.clear()
            st.rerun()

    st.divider()
    if st.session_state.get("confirm_logout"):
        st.warning("**Yakin anda mau keluar?**")
        if form_has_data():
            st.caption("⚠️ Isian yang belum disimpan akan HILANG bila Anda keluar.")
        lc1, lc2 = st.columns(2)
        with lc1:
            if st.button("Ya, keluar", use_container_width=True, key="btn_logout_yes"):
                draft_store().pop(draft_key(), None)
                st.session_state["authenticated"] = False
                st.session_state["confirm_logout"] = False
                st.session_state["draft_checked"] = False
                st.session_state["_reset_form"] = True
                drop_login_token()
                st.rerun()
        with lc2:
            if st.button("Batal", use_container_width=True, key="btn_logout_no"):
                st.session_state["confirm_logout"] = False
                st.rerun()
    else:
        if st.button("Keluar", use_container_width=True, key="btn_logout"):
            st.session_state["confirm_logout"] = True
            st.rerun()

# --------------------------- FORM INPUT ---------------------------
hero("Pemeriksaan · Pemeliharaan · Perbaikan | GD · GB · B · Lainnya")

def scroll_top():
    code = ("<script>(function(){try{var d=window.parent.document;"
            "var m=d.querySelector('[data-testid=\"stMain\"]')||d.querySelector('section.main');"
            "if(m){m.scrollTo({top:0});}window.parent.scrollTo(0,0);}catch(e){}})();</script>")
    if hasattr(st, "iframe"):
        st.iframe(code, height=1)
    else:
        components.html(code, height=0)


def numeric_keyboard():
    """Kolom pengukuran memunculkan keyboard ANGKA di HP (inputmode=decimal).
    Dipasang sekali per halaman; pengamat DOM menerapkannya juga ke kolom yang baru muncul."""
    code = """<script>(function(){try{
var w=window.parent,d=w.document; if(w.__mpasNum){return;} w.__mpasNum=true;
var pats=[/^(Diameter|Flens|Bidang jalan)$/i,/hasil ukur$/i,/^Tebal Center Plate$/i,
  /^Keausan knuckle/i,/^Tinggi boffer$/i,/^(Brake|Release|Langkah torak|AC|CD|Tekanan BC)$/i];
function apply(){d.querySelectorAll('div[data-testid="stTextInput"] input').forEach(function(i){
  var l=(i.getAttribute('aria-label')||'').trim();
  if(pats.some(function(p){return p.test(l);}) && i.getAttribute('inputmode')!=='decimal'){
    i.setAttribute('inputmode','decimal'); i.setAttribute('autocomplete','off');}});}
var t=null; function sched(){if(t){return;} t=w.setTimeout(function(){t=null;apply();},120);}
apply(); new w.MutationObserver(sched).observe(d.body,{childList:true,subtree:true});
}catch(e){}})();</script>"""
    if hasattr(st, "iframe"):
        st.iframe(code, height=1)
    else:
        components.html(code, height=0)


numeric_keyboard()
top_msg = st.empty()     # banner hasil simpan di bagian ATAS halaman
if st.session_state.pop("flash_toast", False):
    st.toast("✅ Data sudah tersimpan")
    scroll_top()             # layar kembali ke atas supaya notifikasi pasti terlihat
if st.session_state.get("draft_notice"):
    st.info(st.session_state.pop("draft_notice"))

# Bagian form dijalankan sebagai 'fragment': saat petugas mengisi kolom, hanya bagian
# form yang diproses ulang (header, logo, menu samping tidak), sehingga layar tidak
# berkedip/gelap dan lebih hemat kuota & sinyal.
_fragment = getattr(st, "fragment", None) or getattr(st, "experimental_fragment", None) or (lambda f: f)


@_fragment
def form_body():
    UV = st.session_state.get("up_ver", 0)  # versi key uploader foto
    # ID formulir dibuat sejak formulir dibuka & ikut tersimpan di draf, sehingga menekan SIMPAN
    # ulang (atau setelah halaman dimuat ulang) tetap mengacu ke data yang sama = tidak dobel.
    if not clean_text(st.session_state.get("f_rid")):
        st.session_state["f_rid"] = "PRW-" + waktu_wib().strftime("%Y%m%d-%H%M%S-") + uuid4().hex[:6].upper()
    st.markdown("### 1. Identitas sarana")
    jenis_sarana = st.selectbox("Jenis sarana *", TYPES, key="jenis_sarana_dynamic")
    program = st.selectbox("Program pemeliharaan *", PROGRAMS, key="program_dynamic")
    is_repair = program == "Perbaikan"
    # Formulir BP sama persis dengan formulir jenis B (di spreadsheet tetap tercatat "BP").
    jenis_form = "B" if jenis_sarana == "BP" else jenis_sarana
    gd_order = jenis_sarana == "GD" and program in GD_ORDER_PROGRAMS
    hide_extra = (jenis_sarana == "GD" and program in ["P1", "P3", "P6"]) or (jenis_form == "B" and program == "P1")
    show_b_special = jenis_form == "B" and program in ["P3", "P6", "P12"]
    show_back_to_back = show_b_special or (jenis_sarana == "GD" and program == "P12")
    hide_photo_maint = show_b_special or (jenis_sarana == "GD" and program == "P12")
    show_photo = is_repair or (not hide_extra and not hide_photo_maint)

    # Form TIDAK memakai st.form agar setiap isian langsung tercatat di server
    # (tidak hilang saat sinyal putus) dan tidak dikosongkan bila penyimpanan gagal.
    st.session_state.setdefault("f_tanggal", date.today())

    c1, c2 = st.columns(2)
    with c1:
        jenis_lain = st.text_input("Jenis sarana lainnya", key="f_jenis_lain", placeholder="Isi jika memilih Lainnya")
        nomor = nomor_field(jenis_sarana)
    with c2:
        tanggal = st.date_input("Tanggal pemeriksaan / perawatan", key="f_tanggal", format="DD-MM-YYYY")

    apply_prefill(nomor, tanggal)   # isi otomatis dari data bulan sebelumnya (harus sebelum kolom P24/P48)

    c3, c4 = st.columns(2)
    with c3:
        p24_text = st.text_input("P24/P48 Terakhir (otomatis dari bulan lalu, boleh diubah)", key="f_p24",
                                 placeholder="DD-MM-YYYY, contoh 15-03-2026")
    with c4:
        lokasi = st.text_input("Depo / lokasi pemeriksaan", key="f_lokasi",
                               placeholder="Contoh: Depo Gerbong Jakarta Gudang")
    prefill_banner(nomor)

    measures = {}  # nama kolom spreadsheet -> nilai
    no_bogie = {1: "", 2: ""}
    knuckle = {1: "", 2: ""}


    def wheel_inputs(bn):
        for rn in range(1, 5):
            st.markdown(f"<div class='wheel-label'>Roda {rn}</div>", unsafe_allow_html=True)
            cd, cf, cj = st.columns(3)
            with cd:
                measures[f"Diameter B{bn} R{rn}"] = st.text_input(
                    "Diameter", key=f"f_d_{bn}_{rn}", placeholder="Diameter 698–774 mm")
            with cf:
                measures[f"Flens B{bn} R{rn}"] = st.text_input(
                    "Flens", key=f"f_f_{bn}_{rn}", placeholder="Flens 0–8 mm")
            with cj:
                measures[f"Bidang Jalan B{bn} R{rn}"] = st.text_input(
                    "Bidang jalan", key=f"f_j_{bn}_{rn}", placeholder="Bidang jalan 27–35 mm")
            for jenis in ("Diameter", "Flens", "Bidang Jalan"):
                msg = cek_ukuran(jenis, measures[f"{jenis} B{bn} R{rn}"])
                if msg:
                    st.markdown(f"<div class='ukuran-warn'>⚠️ Roda {rn}: {msg}</div>", unsafe_allow_html=True)


    if not is_repair:
        if gd_order:
            # Urutan khusus GD P1/P3/P6/P12 (hanya tampilan; kolom spreadsheet tetap).
            st.markdown("### 2. Pemeriksaan per bogie")
            st.caption("Urutan: keausan knuckle → nomor bogie → ukuran roda. "
                       "Gunakan koma untuk desimal, contoh: 12,5 atau 145,75.")
            for bn in (1, 2):
                bogie_header(bn)
                knuckle[bn] = st.text_input(f"Keausan knuckle Bogie {bn}", key=f"f_knuckle_{bn}")
                no_bogie[bn] = st.text_input(f"Nomor Bogie {bn}", key=f"f_bogie_{bn}")
                st.markdown(f"**Ukuran roda Bogie {bn}**")
                wheel_inputs(bn)
        else:
            st.markdown("### 2. Identitas bogie")
            b1, b2 = st.columns(2)
            with b1:
                no_bogie[1] = st.text_input("Nomor Bogie 1", key="f_bogie_1")
            with b2:
                no_bogie[2] = st.text_input("Nomor Bogie 2", key="f_bogie_2")

            st.markdown("### 3. Pengukuran roda")
            st.caption("Gunakan koma untuk desimal, contoh: 12,5 atau 145,75.")
            for bn in (1, 2):
                bogie_header(bn)
                wheel_inputs(bn)

    if show_b_special:
        st.markdown("### 4. Pengukuran khusus Sarana B")
        for label, col_prefix, key_prefix in (("Tinggi Frame", "Tinggi frame", "tf"), ("Axle Box", "Axle Box", "ax")):
            for bn in (1, 2):
                st.markdown(f"**{label} — :red[BOGIE {bn}]**")
                for rn in range(1, 5):
                    measures[f"{col_prefix} B{bn} R{rn}"] = st.text_input(
                        f"Roda {rn} — hasil ukur", key=f"f_{key_prefix}_{bn}_{rn}", placeholder="Hasil ukur (mm)")
        for bn in (1, 2):
            st.markdown(f"**Spring Plank — :red[BOGIE {bn}]**")
            cols = st.columns(2)
            for i, side in enumerate(("A", "B")):
                with cols[i]:
                    measures[f"Spring plank B{bn} {side}"] = st.text_input(
                        f"Bogie {bn} {side} — hasil ukur", key=f"f_sp_{bn}_{side}", placeholder="Hasil ukur (mm)")
    if show_back_to_back:
        st.markdown("### 4. Pengukuran Back to Back" if not show_b_special else "**Back to Back**")
        for bn in (1, 2):
            st.markdown(f"**:red[BOGIE {bn}]**")
            cols = st.columns(2)
            for i, side in enumerate(("A", "B")):
                with cols[i]:
                    measures[f"Back to Back B{bn} {side}"] = st.text_input(
                        f"Bogie {bn} {side} — hasil ukur", key=f"f_bb_{bn}_{side}", placeholder="Hasil ukur (mm)")

    center_plate = ""
    if not is_repair and not hide_extra:
        st.markdown("### 5. Pengukuran Center Plate")
        center_plate = st.text_input("Tebal Center Plate", key="f_center_plate",
                                     placeholder="Isi hasil pengukuran (mis. mm)")

    emptyload = boffer = ""
    if not is_repair:
        st.markdown("### 6. Pemeriksaan komponen")
        k1, k2, k3 = st.columns(3)
        with k1:
            if gd_order:
                st.caption("Keausan knuckle sudah diisi di bagian BOGIE 1 dan BOGIE 2 di atas.")
            else:
                knuckle[1] = st.text_input("Keausan knuckle Bogie 1", key="f_knuckle_1")
                knuckle[2] = st.text_input("Keausan knuckle Bogie 2", key="f_knuckle_2")
        with k2:
            if jenis_sarana == "GD":
                emptyload = st.selectbox("Pemeriksaan Empty Load",
                                         ["Belum diperiksa", "Lengkap", "Tidak lengkap", "Tidak berlaku"],
                                         key="f_emptyload")
            elif jenis_form == "B":
                st.caption("Empty Load tidak berlaku untuk Sarana B/BP.")
            if not hide_extra:
                boffer = st.text_input("Tinggi boffer", key="f_boffer")
    status = st.selectbox("Status sarana", ["SO", "TSO", "Belum ditentukan"], key="f_status")

    brake = release = torak = ac = cd_ = bc = ""
    if not hide_extra and not is_repair:
        st.markdown("### 7. Pemeriksaan pengereman dan tekanan")
        p1, p2, p3 = st.columns(3)
        with p1:
            brake = st.text_input("Brake", key="f_brake")
        with p2:
            release = st.text_input("Release", key="f_release")
        with p3:
            torak = st.text_input("Langkah torak", key="f_torak")
        p4, p5, p6 = st.columns(3)
        with p4:
            ac = st.text_input("AC", key="f_ac")
        with p5:
            cd_ = st.text_input("CD", key="f_cd")
        with p6:
            bc = st.text_input("Tekanan BC", key="f_bc")

    st.markdown("### 8. Temuan dan tindakan perawatan")
    pekerjaan = st.text_input("Jenis pekerjaan", key="f_pekerjaan")
    d1, d2 = st.columns(2)
    with d1:
        sebelum = st.text_area("Kondisi sebelum", height=100, key="f_sebelum")
        tindakan = st.text_area("Tindakan perawatan", height=130, key="f_tindakan")
    with d2:
        sesudah = st.text_area("Kondisi sesudah", height=100, key="f_sesudah")
        lainnya = st.text_area("Lain-lain / temuan pemeriksaan", height=130, key="f_lainnya")
    keterangan = st.text_area("Keterangan tambahan", height=80, key="f_keterangan")

    foto_sarana = foto_sebelum = foto_saat = foto_sesudah = None
    if show_photo:
        st.markdown("### 9. Dokumentasi foto")
        help_txt = f"Maksimal {MAX_PHOTO_MB} MB. Foto dikompres otomatis."
        if is_repair:
            st.caption("Perbaikan wajib 4 foto: sarana, sebelum, saat, dan setelah perbaikan.")
            f1, f2 = st.columns(2)
            with f1:
                foto_sarana = st.file_uploader("Foto sarana *", type=IMG_TYPES, key=f"f_up_sarana_{UV}", help=help_txt)
                foto_sebelum = st.file_uploader("Foto sebelum perbaikan *", type=IMG_TYPES, key=f"f_up_before_{UV}", help=help_txt)
            with f2:
                foto_saat = st.file_uploader("Foto saat perbaikan *", type=IMG_TYPES, key=f"f_up_during_{UV}", help=help_txt)
                foto_sesudah = st.file_uploader("Foto setelah perbaikan *", type=IMG_TYPES, key=f"f_up_after_{UV}", help=help_txt)
        else:
            f1, f2 = st.columns(2)
            with f1:
                foto_sebelum = st.file_uploader("Foto sebelum", type=IMG_TYPES, key=f"f_up_before_{UV}", help=help_txt)
            with f2:
                foto_sesudah = st.file_uploader("Foto sesudah", type=IMG_TYPES, key=f"f_up_after_{UV}", help=help_txt)

    st.markdown("### 10. Petugas (maksimal 3 orang)")
    petugas = []
    for i in range(1, 4):
        st.markdown(f"**Petugas {i}**")
        t1, t2 = st.columns(2)
        with t1:
            nm = st.text_input(f"Nama petugas {i}", key=f"f_nm_{i}")
        with t2:
            nip = st.text_input(f"NIPP {i}", key=f"f_nipp_{i}")
        petugas.append((nm, nip))

    submitted = st.button("💾 SIMPAN DATA PERAWATAN", type="primary", use_container_width=True, key="btn_simpan")
    result_area = st.container()
    # Kotak hijau tetap tampil sampai petugas mulai mengisi data berikutnya.
    _msg = st.session_state.get("flash_msg")
    if _msg:
        if form_has_data():
            st.session_state.pop("flash_msg", None)
            top_msg.empty()
        else:
            result_area.success(_msg)
            top_msg.success(_msg)


    def show_failed(lines):
        st.toast("❌ Data gagal tersimpan")
        body = "\n".join(f"- {x}" for x in lines)
        result_area.error(f"❌ **DATA GAGAL TERSIMPAN**\n\n{body}\n\n"
                          "Isian Anda **tidak dihapus**. Perbaiki lalu tekan SIMPAN lagi.")


    # --------------------------- SIMPAN ---------------------------
    if submitted:
        photos = [("Foto sarana", "Foto Sarana", "SARANA", foto_sarana),
                  ("Foto sebelum", "Foto Sebelum", "SEBELUM", foto_sebelum),
                  ("Foto saat perbaikan", "Foto Saat Perbaikan", "SAAT_PERBAIKAN", foto_saat),
                  ("Foto sesudah", "Foto Sesudah", "SESUDAH", foto_sesudah)]
        p24_date, p24_err = parse_tanggal_manual(p24_text)
        errors = []
        _master = load_master_sarana()
        if not clean_text(nomor):
            errors.append("Nomor sarana wajib diisi.")
        elif _master["state"] == "ok" and clean_text(nomor).casefold() not in {
                n.casefold() for n in master_options(_master, jenis_sarana)}:
            errors.append(f"Nomor sarana {clean_text(nomor)} tidak terdaftar di Master Sarana.")
        if jenis_sarana == "Lainnya" and not clean_text(jenis_lain):
            errors.append("Jenis sarana lainnya wajib diisi.")
        if p24_err:
            errors.append(p24_err)
        if jenis_sarana == "BP" and _master["state"] != "ok" and clean_text(nomor) not in BP_DEFAULT_NUMBERS:
            errors.append("Sarana BP hanya boleh nomor " + ", ".join(BP_DEFAULT_NUMBERS) + ".")
        errors.extend(validasi_ukuran(measures))
        for label, _, _, up in photos:
            if is_repair and up is None:
                errors.append(f"{label} wajib diunggah untuk Program Perbaikan.")
            if up is not None and up.size > MAX_PHOTO_MB * 1024 * 1024:
                errors.append(f"{label} melebihi {MAX_PHOTO_MB} MB.")

        if errors:
            show_failed(errors)
        else:
            now = waktu_wib()
            record_id = st.session_state["f_rid"]
            jenis_final = clean_text(jenis_lain) if jenis_sarana == "Lainnya" else jenis_sarana
            sheet_name = f"{BULAN_ID[tanggal.month - 1]} {tanggal.year}"

            record = {h: "" for h in HEADERS}
            record.update({
                "ID": record_id, "Tanggal perawatan": tanggal.isoformat(),
                "Bulan": BULAN_ID[tanggal.month - 1], "Perbulan": sheet_name, "Tahun": str(tanggal.year),
                "Jenis sarana": jenis_final, "Nomor Sarana": clean_text(nomor).upper(),
                "Program pemeliharaan": program, "Depo/lokasi": clean_text(lokasi),
                "P24/P48 terakhir": p24_date.isoformat() if p24_date else "",
                "Nomor bogie 1": clean_text(no_bogie[1]), "Nomor bogie 2": clean_text(no_bogie[2]),
                "Keausan Knucle Bogie 1": clean_text(knuckle[1]), "Keausan Knucle Bogie 2": clean_text(knuckle[2]),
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

            fp = form_fingerprint(record, photos)
            try:
                existed = False
                prev = already_saved(record_id, sheet_name, tanggal.year)
                if prev and prev.get("fp") and prev["fp"] != fp:
                    # ID sama sudah tersimpan, tetapi isinya sekarang berbeda
                    st.session_state["_dup_changed"] = record_id
                    show_failed([f"Formulir ini SUDAH tersimpan sebelumnya (nomor referensi {record_id}) "
                                 "dan tidak disimpan dua kali.",
                                 "Isian Anda sekarang berbeda dari yang sudah tersimpan, sedangkan v2 tidak bisa "
                                 "memperbarui data lama. Koreksi data lama lewat v1.",
                                 "Bila ini data BARU, tekan tombol \"🆕 Ini data baru\" di bawah."])
                else:
                    if not prev:
                        with st.spinner("Menyimpan data..."):
                            to_upload = [(col, tag, up) for _, col, tag, up in photos if up is not None]
                            if to_upload:
                                drive = get_drive_service()
                                if drive is None:
                                    raise RuntimeError("Google Drive belum terhubung. Hubungkan lewat menu samping, "
                                                       "lalu tekan SIMPAN lagi.")
                                check_folder_once(drive)
                                for col, tag, up in to_upload:
                                    safe = re.sub(r"[^A-Za-z0-9._ -]", "_", up.name or "foto.jpg")
                                    record[col] = upload_photo(drive, up, f"{record_id}_{tag}_{safe}")
                            existed = append_row_safe(sheet_name, tanggal.year, record)
                            if not existed:
                                log_activity(record_id, record["Nomor Sarana"], f"Program {program} / {status}")
                        remember_saved(record_id, sheet_name, fp)
                    # Berhasil (juga bila ternyata data ini sudah tercatat dari penekanan SIMPAN sebelumnya).
                    note = " — sudah tercatat sebelumnya, TIDAK disimpan dua kali" if (prev or existed) else ""
                    draft_store().pop(draft_key(), None)
                    st.session_state["_reset_form"] = True
                    st.session_state["flash_msg"] = f"✅ DATA SUDAH TERSIMPAN — Nomor referensi: {record_id}{note}"
                    st.session_state["flash_toast"] = True
                    st.rerun()
            except Exception as exc:
                msg = str(exc)
                lines = [f"Penyebab: {msg}"]
                if "429" in msg or "Quota exceeded" in msg:
                    lines.append("Kuota Google Sheets sedang penuh. Tunggu 1–2 menit lalu coba lagi.")
                else:
                    lines.append("Bila sinyal lemah/terputus, tunggu sinyal kembali lalu tekan SIMPAN lagi.")
                if any(record.get(c) for _, c, _, _ in photos):
                    lines.append("Sebagian foto sudah terunggah tetapi baris data belum tersimpan. "
                                 "Periksa folder Drive agar tidak ada foto ganda.")
                show_failed(lines)

    if st.session_state.get("_dup_changed"):
        if st.button("🆕 Ini data baru — kosongkan formulir", key="btn_new_form"):
            st.session_state["_reset_form"] = True
            st.rerun()

    # Simpan draf isian (untuk dipulihkan bila sinyal putus / halaman termuat ulang).
    save_draft()
    exit_guard(form_has_data())


form_body()

st.markdown("<hr><div class='small-muted'>M-PAS v2 · Input Perawatan & Perbaikan · "
            "Dashboard, riwayat, edit, persetujuan, dan laporan ada di aplikasi v1</div>",
            unsafe_allow_html=True)
