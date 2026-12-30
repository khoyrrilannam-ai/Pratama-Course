import hashlib
import io
import json
import os
import re
import shutil
import tempfile
from datetime import datetime, timedelta, timezone
from urllib.parse import quote
from zoneinfo import ZoneInfo
import cv2
import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from fpdf import FPDF
from openpyxl.drawing.image import Image as XLImage
from PIL import Image

try:
    from zoneinfo import ZoneInfoNotFoundError
except ImportError:
    ZoneInfoNotFoundError = Exception

st.set_page_config(
    page_title="Presensi Kamera - Pratama Course",
    layout="wide"
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FOTO_DB_DIR = os.path.join(BASE_DIR, "Siswa Les")
LOG_DIR = os.path.join(BASE_DIR, "log_presensi")
CSV_PATH = os.path.join(LOG_DIR, "rekap_presensi.csv")
CSV_BACKUP_PATH = CSV_PATH + ".bak"
DAFTAR_DIRI_DB_PATH = os.path.join(LOG_DIR, "database_daftar_diri.json")
DAFTAR_DIRI_FOTO_DIR = os.path.join(LOG_DIR, "foto_daftar_diri")
PENDAFTARAN_SISWA_PATH = os.path.join(LOG_DIR, "pendaftaran_siswa_baru.json")
E_RAPORT_PATH = os.path.join(LOG_DIR, "e_raport_pratama_course.json")
KEUANGAN_TUTOR_PATH = os.path.join(LOG_DIR, "keuangan_tutor_pratama_course.json")
KONTAK_ORTU_PATH = os.path.join(LOG_DIR, "kontak_ortu.json")
KEUANGAN_CFG_PATH = os.path.join(LOG_DIR, "keuangan_config.json")
AKUN_TUTOR_PATH = os.path.join(LOG_DIR, "akun_tutor.json")
BUKTI_BAYAR_DIR = os.path.join(LOG_DIR, "bukti_pembayaran")
KEUANGAN_CSV_PATH = os.path.join(LOG_DIR, "rekap_keuangan.csv")

TARGET_PERTEMUAN_TUTOR_BULAN = 12
PERSEN_GAJI_TRAINING = 15.0
PERSEN_GAJI_SENIOR = 20.0

OPSI_AREA_TUTOR = [
    "Presensi Area Pratama Course",
    "Lainya (area 2)",
]

# Mapping pilihan area presensi Tutor ke poligon 4 titik [(lat, lon), ...]
AREA_KOORDINAT_TUTOR_MAP = {
    "Presensi Area Pratama Course": [
        (-4.898167, 105.229766),
        (-4.902326, 105.229573),
        (-4.902603, 105.233435),
        (-4.897141, 105.233124),
    ],
    "Lainya (area 2)": [
        (-4.763557, 105.221582),
        (-4.763870, 105.221837),
        (-4.763565, 105.222505),
        (-4.763286, 105.222231),
    ],
}

PROFIL_TIM_DATA = [
    {
        "nama": "Adi Putra Pratama, A.P.Par.",
        "panggilan": "Adi",
        "peran_singkat": "Pimpinan & Praktisi Perhotelan",
        "tanggal_lahir": "Marga Mulya, 25 Mei 2000",
        "pendidikan_terakhir": "Sekolah Perhotelan IDEA METRO",
        "foto_kandidat": [
            "Adi Putra Pratama, A.P.Par..jpeg",
            "Adi Putra Pratama, A.P.Par.jpg",
            "Adi Putra Pratama.jpeg",
            "Adi Putra Pratama.jpg",
            "Adi.jpeg",
            "Adi.jpg",
        ],
        "keahlian": [
            "Profesionalitas bidang Perhotelan",
            "Usaha ternak ayam hias",
        ],
        "pengalaman_kerja": [
            "Sales Sembako",
            "Sales Aksesoris",
            "IDEA Metro",
            "'El Royal Hotel Jakarta",
            "Swiss Bell Hotel Bandar Lampung",
        ],
    },
    {
        "nama": "Amalia Rahmawati",
        "panggilan": "Amel",
        "peran_singkat": "Pendidik Multilingual & Pendamping Usaha",
        "tanggal_lahir": "Bandar Agung, 9 November 2004",
        "pendidikan_terakhir": "SMA NEGERI 1 TERUSAN NUNYAI",
        "foto_kandidat": [
            "Amalia Rahmawati.jpeg",
            "Amalia Rahmawati.jpg",
            "Amalia.jpeg",
            "Amalia.jpg",
            "Amel.jpeg",
            "Amel.jpg",
        ],
        "keahlian": [
            "Bahasa multilingual (Indonesia, inggris, jepang)",
            "Memahami kondisi psikologi sekitar dari karakter dan lingkungan",
            "Membangun sistem kerja dasar dan mendalam",
            "Peserta P3H",
        ],
        "pengalaman_kerja": [
            "Mengajar sekolah",
            "Mengajar bimbel",
            "Berdagang",
            "Baby sitter lansia/bayi",
            "Pendamping Pembuatan Sertifikat Halal",
            "Pembuatan NIB",
            "Pembuatan NPWP",
        ],
    },
    {
        "nama": "Farelia Indriyani",
        "panggilan": "Farelia",
        "peran_singkat": "Pendidik & Kreator Visual / Media",
        "tanggal_lahir": "25 April 2007",
        "pendidikan_terakhir": "MAN 1 LAMPUNG TENGAH",
        "foto_kandidat": [
            "Farelia Indriyani.jpeg",
            "Farelia Indriyani.jpg",
            "Farelia.jpeg",
            "Farelia.jpg",
        ],
        "keahlian": [
            "Editor",
            "Foto/Videografer",
            "Pemahaman Bahasa Inggris",
        ],
        "pengalaman_kerja": [
            "Mengajar SMP INTEGRAL",
            "Mengajar SMA INTEGRAL",
            "Mengajar Bimbel",
        ],
    },
]

os.makedirs(FOTO_DB_DIR, exist_ok=True)
os.makedirs(LOG_DIR, exist_ok=True)
os.makedirs(DAFTAR_DIRI_FOTO_DIR, exist_ok=True)
os.makedirs(BUKTI_BAYAR_DIR, exist_ok=True)

# === SINKRONISASI GOOGLE DRIVE ===
GDRIVE_FOLDER_ID = "1v1rKD14lriV3MLraBEmWdbTyGKRKF2cK"


def get_gdrive_service():
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        if "gcp_service_account" in st.secrets:
            creds = service_account.Credentials.from_service_account_info(
                dict(st.secrets["gcp_service_account"]),
                scopes=["https://www.googleapis.com/auth/drive"],
            )
            return build("drive", "v3", credentials=creds, cache_discovery=False)
        else:
            st.error("GDrive Error: Bagian '[gcp_service_account]' tidak ditemukan di Streamlit Secrets.")
    except Exception as e:
        st.error(f"GDrive Auth Error: {e}")
    return None


GDRIVE_WEBAPP_URL = "https://script.google.com/macros/s/AKfycbxA_GrPn_aO2_c8kbXiN1Fjdg-8pKGSV7cfH1ImjL8JtJQxkVjrKSFDnHk-e88g4XGS/exec"


def gdrive_upload_file(local_path: str, remote_name: str = None, folder_id: str = None):
    if not os.path.exists(local_path):
        st.warning(f"GDrive Skip: File lokal tidak ditemukan ({local_path})")
        return False
    nama_file = remote_name or os.path.basename(local_path)
    try:
        import base64
        import mimetypes
        import requests

        mime_type, _ = mimetypes.guess_type(local_path)
        if not mime_type:
            mime_type = "application/octet-stream"

        with open(local_path, "rb") as fh:
            content_b64 = base64.b64encode(fh.read()).decode("utf-8")

        payload = {
            "name": nama_file,
            "mimeType": mime_type,
            "contentBase64": content_b64,
        }
        res = requests.post(GDRIVE_WEBAPP_URL, json=payload, timeout=30)
        data = res.json()
        if data.get("ok"):
            return True
        st.error(f"GDrive Upload Error ({nama_file}): {data.get('error', res.text)}")
        return False
    except Exception as e:
        st.error(f"GDrive Upload Error ({nama_file}): {e}")
        return False


def gdrive_download_semua(target_dir: str = LOG_DIR, folder_id: str = None):
    service = get_gdrive_service()
    if service is None:
        return 0
    target_folder = folder_id or st.secrets.get("gdrive", {}).get("folder_id", GDRIVE_FOLDER_ID)
    os.makedirs(target_dir, exist_ok=True)
    jumlah = 0
    try:
        from googleapiclient.http import MediaIoBaseDownload
        q = f"'{target_folder}' in parents and trashed = false and mimeType != 'application/vnd.google-apps.folder'"
        res = service.files().list(q=q, fields="files(id, name)", pageSize=100).execute()
        for f in res.get("files", []):
            file_id = f["id"]
            file_name = f["name"]
            out_path = os.path.join(target_dir, file_name)
            req = service.files().get_media(fileId=file_id)
            with open(out_path, "wb") as fh:
                downloader = MediaIoBaseDownload(fh, req)
                done = False
                while not done:
                    _, done = downloader.next_chunk()
            jumlah += 1
    except Exception as e:
        st.error(f"GDrive Download Error: {e}")
    return jumlah


if "gdrive_synced_awal" not in st.session_state:
    st.session_state.gdrive_synced_awal = True
    gdrive_download_semua(LOG_DIR)

PASSWORD_ROLE = {
    "Siswa": "1234",
    "Administrator": "040424",
}

KELAS_PENDAFTARAN_OPSI = ["Preschool", "TK", "Kelas 1 SD", "Kelas 2 SD"]
PROGRAM_BELAJAR_OPSI = [
    "Calistung",
    "Matematika",
    "Bahasa Inggris",
    "Bahasa Indonesia",
    "Program Bilingual",
    "Pemahaman Psikologi Dasar",
]

MATERI_RAPORT_OPSI = [
    "Matematika dasar kelas 1-2 SD",
    "Matematika dasar TK/Preschool",
    "Pelatihan montessori",
    "Pemahaman psikologi",
    "Pemahaman bahasa dasar dan bilingual",
]

SIKAP_PERILAKU_OPSI = [
    "aktif",
    "kurang aktif",
]

BAKAT_POTENSI_OPSI = [
    "Berenang",
    "Bela diri",
    "Menari",
    "Modeling",
    "Story Telling",
    "Bernyanyi",
    "another",
]

SKALA_NILAI_NUMERIK = {
    1: "1 = Belum Faham",
    2: "2 = Belum Bisa",
    3: "3 = Bisa",
    4: "4 = Sangat Bisa",
}

PREDIKAT_BULAN_OPSI = [
    "PERLU SEMANGAT LAGI",
    "CUKUP BAIK",
    "BAIK",
    "SANGAT BAIK",
]

BULAN_ID = {
    1: "Januari",
    2: "Februari",
    3: "Maret",
    4: "April",
    5: "Mei",
    6: "Juni",
    7: "Juli",
    8: "Agustus",
    9: "September",
    10: "Oktober",
    11: "November",
    12: "Desember",
}

JENIS_KELAS_OPSI = ["Reguler", "Private", "Door to door", "Tutor"]
JENIS_KELAS_TAGIHAN = ["Reguler", "Private", "Door to door"]
KOLOM_REKAP = ["Tanggal", "Jam Presensi", "Nama", "Jenis Kelas", "Status Kehadiran", "Kemiripan (%)", "Bukti Foto"]
KOLOM_PDF_PRESENSI = ["Nama", "Jam Presensi", "Jenis Kelas", "Status Kehadiran"]
KOLOM_KEUANGAN_INTI = ["Nama Anak", "Bukti Pembayaran", "Tanggal"]
KOLOM_KEUANGAN_SIMPAN = [
    "Nama Anak",
    "Bukti Pembayaran",
    "Tanggal",
    "Jenis Kelas",
    "No WA Orang Tua",
    "Nominal (Rp)",
    "Catatan"
]

FACE_CASCADE = cv2.CascadeClassifier(
    cv2.data.haarcascades + "haarcascade_frontalface_default.xml"
)
EYE_CASCADE = cv2.CascadeClassifier(
    cv2.data.haarcascades + "haarcascade_eye.xml"
)


def waktu_wib_sekarang() -> datetime:
    """Mengembalikan waktu saat ini dalam zona waktu WIB (Asia/Jakarta, UTC+7)."""
    try:
        return datetime.now(ZoneInfo("Asia/Jakarta"))
    except ZoneInfoNotFoundError:
        return datetime.now(timezone(timedelta(hours=7)))


def format_tanggal_indonesia(tgl_str: str) -> str:
    """Mengubah string tanggal DD/MM/YYYY atau YYYY-MM-DD menjadi '11 Desember 2026'."""
    s = str(tgl_str or "").strip()
    dt_obj = None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            dt_obj = datetime.strptime(s, fmt)
            break
        except ValueError:
            continue
    if dt_obj is None:
        dt_obj = waktu_wib_sekarang()
    nama_bulan = BULAN_ID.get(dt_obj.month, dt_obj.strftime("%B"))
    return f"{dt_obj.day} {nama_bulan} {dt_obj.year}"


def normalisasi_nama_kunci(nama: str) -> str:
    return " ".join(str(nama).replace("_", " ").strip().lower().split())


def ekstrak_nama_dari_item(item_name: str) -> str:
    base = os.path.splitext(item_name)[0].strip()
    for akhiran in ("_depan", "_kiri", "_kanan", "_1", "_2", "_3"):
        if base.lower().endswith(akhiran):
            base = base[: -len(akhiran)].strip()
    return " ".join(base.replace("_", " ").split()).strip()


def muat_json_aman(path_file: str, default_val):
    if os.path.exists(path_file):
        try:
            with open(path_file, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, type(default_val)):
                    return data
        except Exception:
            pass
    return default_val


def simpan_json_aman(path_file: str, data):
    with open(path_file, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    gdrive_upload_file(path_file)


def hash_password_tutor(password_polos: str, salt: str) -> str:
    return hashlib.sha256(f"{salt}:{password_polos}".encode("utf-8")).hexdigest()


def muat_akun_tutor() -> dict:
    data = muat_json_aman(AKUN_TUTOR_PATH, {})
    return data if isinstance(data, dict) else {}


def simpan_akun_tutor(akun_dict: dict):
    simpan_json_aman(AKUN_TUTOR_PATH, akun_dict)


def verifikasi_login_tutor(nama_input: str, password_input: str) -> tuple[bool, str, str, str]:
    """Memverifikasi nama lengkap Tutor dan password buatan Tutor."""
    n_key = normalisasi_nama_kunci(nama_input)
    pw_str = str(password_input or "")
    if not n_key:
        return False, "", "", "Masukkan Nama Lengkap Tutor terlebih dahulu."
    if not pw_str:
        return False, "", "", "Masukkan password Tutor terlebih dahulu."

    akun_db = muat_akun_tutor()
    for k, rec in akun_db.items():
        if not isinstance(rec, dict):
            continue
        nama_rec = str(rec.get("nama_lengkap") or k).strip()
        if normalisasi_nama_kunci(nama_rec) == n_key:
            salt = str(rec.get("salt", ""))
            expected_hash = str(rec.get("password_hash", ""))
            if salt and expected_hash and hash_password_tutor(pw_str, salt) == expected_hash:
                return True, nama_rec, expected_hash, "Login Tutor berhasil."
            return False, "", "", "Password Tutor tidak sesuai untuk akun tersebut."

    return False, "", "", "Akun Tutor belum terdaftar. Buat akun Tutor terlebih dahulu pada tab Buat Akun Tutor."


def cari_file_foto_profil(profil_item: dict):
    """Mencari file foto profil secara fleksibel di folder aplikasi atau subfolder foto_profil."""
    folder_kandidat = [
        BASE_DIR,
        os.path.join(BASE_DIR, "foto_profil"),
        os.path.join(BASE_DIR, "profil"),
    ]
    kandidat_nama = list(profil_item.get("foto_kandidat", []))
    nama_penuh = str(profil_item.get("nama", "")).strip()
    if nama_penuh:
        for ext in (".jpeg", ".jpg", ".png", ".webp"):
            kandidat_nama.append(f"{nama_penuh}{ext}")

    for folder in folder_kandidat:
        if not os.path.isdir(folder):
            continue
        for fname in kandidat_nama:
            p_cek = os.path.join(folder, fname)
            if os.path.exists(p_cek) and os.path.isfile(p_cek):
                return p_cek

        kunci_target = re.sub(r"[^a-z0-9]+", "", normalisasi_nama_kunci(nama_penuh))
        if kunci_target:
            for entri in os.listdir(folder):
                p_entri = os.path.join(folder, entri)
                if not os.path.isfile(p_entri):
                    continue
                base_e, ext_e = os.path.splitext(entri)
                if ext_e.lower() not in (".jpg", ".jpeg", ".png", ".webp"):
                    continue
                bersih_e = re.sub(r"[^a-z0-9]+", "", base_e.lower())
                if kunci_target in bersih_e or bersih_e in kunci_target:
                    return p_entri

    return None


def terapkan_tema_holographic():
    st.markdown(
        """
        <style>
        :root {
            --bg-base: #ECE8FF;
            --bg-grad: linear-gradient(125deg, #E0F2FE 0%, #EDE9FE 48%, #FCE7F3 100%);
            --surface-card: rgba(255, 255, 255, 0.80);
            --surface-card-hover: rgba(255, 255, 255, 0.92);
            --surface-sidebar: linear-gradient(180deg, rgba(238, 246, 255, 0.94) 0%, rgba(243, 234, 255, 0.94) 54%, rgba(254, 235, 248, 0.94) 100%);
            --surface-input: rgba(255, 255, 255, 0.92);
            --surface-pill: rgba(255, 255, 255, 0.90);
            --text-primary: #18203A;
            --text-secondary: #464E74;
            --text-heading: #232952;
            --text-accent: #312E81;
            --title-grad: linear-gradient(90deg, #1D4ED8 0%, #6D28D9 52%, #C026D3 100%);
            --border-soft: rgba(139, 92, 246, 0.24);
            --border-strong: rgba(168, 85, 247, 0.42);
            --shadow-soft: 0 8px 24px rgba(99, 102, 241, 0.10);
        }

        @media (prefers-color-scheme: dark) {
            :root {
                --bg-base: #121024;
                --bg-grad: linear-gradient(130deg, #0F172A 0%, #1E1638 52%, #2A1229 100%);
                --surface-card: rgba(24, 21, 48, 0.80);
                --surface-card-hover: rgba(32, 28, 64, 0.90);
                --surface-sidebar: linear-gradient(180deg, rgba(16, 20, 42, 0.95) 0%, rgba(26, 18, 52, 0.95) 55%, rgba(36, 16, 42, 0.95) 100%);
                --surface-input: rgba(30, 27, 58, 0.92);
                --surface-pill: rgba(35, 31, 68, 0.90);
                --text-primary: #F3F4FF;
                --text-secondary: #C7CBE8;
                --text-heading: #FFFFFF;
                --text-accent: #DDD6FE;
                --title-grad: linear-gradient(90deg, #7DD3FC 0%, #C4B5FD 52%, #F9A8D4 100%);
                --border-soft: rgba(167, 139, 250, 0.28);
                --border-strong: rgba(244, 114, 182, 0.45);
                --shadow-soft: 0 10px 28px rgba(4, 6, 20, 0.45);
            }
        }

        @keyframes holoShift {
            0% { background-position: 0% 50%, 100% 20%, 50% 100%, 0% 50%; }
            50% { background-position: 85% 30%, 15% 75%, 60% 10%, 100% 50%; }
            100% { background-position: 0% 50%, 100% 20%, 50% 100%, 0% 50%; }
        }

        @keyframes barFlow {
            0% { background-position: 0% 50%; }
            100% { background-position: 200% 50%; }
        }

        .stApp {
            background-color: var(--bg-base);
            background-image:
                radial-gradient(circle at 14% 18%, rgba(56, 189, 248, 0.34) 0%, transparent 45%),
                radial-gradient(circle at 86% 22%, rgba(244, 114, 182, 0.34) 0%, transparent 46%),
                radial-gradient(circle at 52% 88%, rgba(139, 92, 246, 0.34) 0%, transparent 50%),
                var(--bg-grad);
            background-size: 160% 160%, 160% 160%, 160% 160%, 220% 220%;
            animation: holoShift 18s ease-in-out infinite;
            color: var(--text-primary);
            overflow-x: clip;
        }

        .stApp::before {
            content: "";
            position: fixed;
            top: 0;
            left: 0;
            right: 0;
            height: 4px;
            background: linear-gradient(90deg, #38BDF8, #818CF8, #E879F9, #60A5FA, #38BDF8);
            background-size: 200% 100%;
            animation: barFlow 7s linear infinite;
            z-index: 9999;
            pointer-events: none;
        }

        .main .block-container {
            padding-top: 3.1rem !important;
            padding-bottom: 3.5rem !important;
            padding-left: 1.15rem !important;
            padding-right: 1.15rem !important;
            max-width: 100% !important;
        }

        .stApp p,
        .stApp label,
        .stApp span,
        .stApp li,
        .stMarkdown,
        [data-testid="stMarkdownContainer"] p,
        [data-testid="stMarkdownContainer"] li {
            color: var(--text-primary);
            overflow-wrap: anywhere;
            word-break: break-word;
        }

        [data-testid="stCaptionContainer"],
        [data-testid="stCaptionContainer"] * {
            color: var(--text-secondary) !important;
            overflow-wrap: anywhere;
        }

        [data-testid="stHeader"] {
            background: var(--surface-card);
            backdrop-filter: blur(12px);
            border-bottom: 1px solid var(--border-soft);
        }

        [data-testid="stSidebar"] {
            background: var(--surface-sidebar);
            backdrop-filter: blur(16px);
            border-right: 1px solid var(--border-soft);
        }

        [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
        [data-testid="stSidebar"] label,
        [data-testid="stSidebar"] span {
            color: var(--text-primary);
        }

        .holo-hero {
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: center;
            gap: 10px;
            padding: 13px 16px;
            margin-bottom: 14px;
            border-radius: 18px;
            background: var(--surface-card);
            backdrop-filter: blur(14px);
            border: 1px solid var(--border-soft);
            box-shadow: var(--shadow-soft);
        }

        .holo-hero-title {
            font-size: clamp(14px, 3.8vw, 16px);
            font-weight: 700;
            color: var(--text-heading) !important;
            margin: 0;
        }

        .holo-hero-sub {
            font-size: clamp(12px, 3.3vw, 13px);
            color: var(--text-secondary) !important;
            margin: 3px 0 0 0;
        }

        .holo-welcome {
            padding: 14px 16px;
            margin-bottom: 14px;
            border-radius: 16px;
            background: var(--surface-pill);
            border: 1px solid var(--border-soft);
        }

        .holo-welcome-title {
            font-size: 14px;
            font-weight: 700;
            color: var(--text-heading) !important;
            margin: 0 0 4px 0;
        }

        .holo-welcome-text {
            font-size: 13px;
            line-height: 1.5;
            color: var(--text-secondary) !important;
            margin: 0;
        }

        .rek-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(160px, 1fr));
            gap: 10px;
            margin-top: 8px;
        }

        .rek-item {
            background: var(--surface-pill);
            border: 1px solid var(--border-soft);
            border-radius: 14px;
            padding: 10px 14px;
        }

        .rek-label {
            font-size: 12px;
            color: var(--text-secondary) !important;
            margin: 0 0 4px 0;
        }

        .rek-value {
            font-size: clamp(14px, 3.8vw, 16px);
            font-weight: 750;
            color: var(--text-heading) !important;
            margin: 0;
            word-break: break-word;
            overflow-wrap: anywhere;
        }

        .profile-badge {
            display: inline-block;
            padding: 4px 11px;
            border-radius: 999px;
            font-size: 11.5px;
            font-weight: 700;
            background: linear-gradient(120deg, rgba(37, 99, 235, 0.14), rgba(124, 58, 237, 0.16));
            color: var(--text-accent) !important;
            border: 1px solid var(--border-soft);
            margin-bottom: 8px;
            max-width: 100%;
            overflow-wrap: anywhere;
        }

        .profile-meta-box {
            background: var(--surface-pill);
            border: 1px solid var(--border-soft);
            border-radius: 14px;
            padding: 11px 14px;
            margin-bottom: 12px;
        }

        .profile-meta-row {
            font-size: 13px;
            line-height: 1.55;
            margin: 0 0 4px 0;
        }

        .profile-meta-row:last-child {
            margin-bottom: 0;
        }

        .profile-sec-title {
            font-size: 13px;
            font-weight: 700;
            color: var(--text-heading) !important;
            margin: 10px 0 6px 0;
            text-transform: uppercase;
            letter-spacing: 0.04em;
        }

        .profile-chip {
            display: inline-block;
            padding: 5px 10px;
            margin: 0 6px 6px 0;
            border-radius: 10px;
            font-size: 12.5px;
            font-weight: 600;
            background: var(--surface-pill);
            color: var(--text-primary) !important;
            border: 1px solid var(--border-soft);
            max-width: 100%;
            overflow-wrap: anywhere;
        }

        .profile-exp-item {
            font-size: 13px;
            line-height: 1.48;
            padding: 6px 10px;
            margin-bottom: 5px;
            border-radius: 10px;
            background: var(--surface-pill);
            border-left: 3px solid #7C3AED;
            overflow-wrap: anywhere;
        }

        .profile-foto-placeholder {
            min-height: 220px;
            border-radius: 16px;
            border: 1px dashed var(--border-strong);
            background: var(--surface-pill);
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            text-align: center;
            padding: 16px;
        }

        h1 {
            background: var(--title-grad);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            font-weight: 750 !important;
            letter-spacing: -0.02em;
            font-size: clamp(1.45rem, 5.2vw, 2.25rem) !important;
            line-height: 1.22 !important;
            overflow-wrap: anywhere;
        }

        h2, h3 {
            color: var(--text-heading) !important;
            font-weight: 650 !important;
            overflow-wrap: anywhere;
        }

        h2 {
            font-size: clamp(1.2rem, 4.4vw, 1.65rem) !important;
        }

        h3 {
            font-size: clamp(1.05rem, 3.9vw, 1.3rem) !important;
        }

        [data-testid="stVerticalBlockBorderWrapper"] {
            background: var(--surface-card) !important;
            backdrop-filter: blur(14px);
            border: 1px solid var(--border-soft) !important;
            border-radius: 18px !important;
            box-shadow: var(--shadow-soft);
            transition: transform 0.18s ease, box-shadow 0.18s ease, border-color 0.18s ease;
            overflow: hidden;
        }

        [data-testid="stVerticalBlockBorderWrapper"]:hover {
            transform: translateY(-2px);
            border-color: var(--border-strong) !important;
            background: var(--surface-card-hover) !important;
        }

        [data-testid="stMetric"] {
            background: var(--surface-pill);
            border: 1px solid var(--border-soft);
            border-radius: 16px;
            padding: 11px 13px;
            box-shadow: var(--shadow-soft);
            transition: transform 0.16s ease, box-shadow 0.16s ease;
            min-width: 0;
            height: 100%;
        }

        [data-testid="stMetric"]:hover {
            transform: translateY(-2px);
        }

        [data-testid="stMetricLabel"],
        [data-testid="stMetricLabel"] * {
            color: var(--text-secondary) !important;
            white-space: normal !important;
            overflow-wrap: anywhere !important;
            font-size: clamp(0.78rem, 3.1vw, 0.92rem) !important;
        }

        [data-testid="stMetricValue"],
        [data-testid="stMetricValue"] * {
            color: var(--text-heading) !important;
            font-weight: 750 !important;
            white-space: normal !important;
            overflow-wrap: anywhere !important;
            word-break: break-word !important;
            text-overflow: clip !important;
            overflow: visible !important;
            font-size: clamp(1.02rem, 4.1vw, 1.48rem) !important;
            line-height: 1.25 !important;
        }

        [data-testid="stImage"] img {
            border-radius: 14px;
            max-width: 100% !important;
            height: auto !important;
        }

        .stButton > button[kind="primary"],
        .stDownloadButton > button[kind="primary"],
        .stFormSubmitButton > button[kind="primary"] {
            background: linear-gradient(120deg, #2563EB 0%, #7C3AED 55%, #DB2777 100%) !important;
            background-size: 160% 160% !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 12px !important;
            font-weight: 650 !important;
            box-shadow: 0 6px 18px rgba(124, 58, 237, 0.28);
            transition: transform 0.15s ease, box-shadow 0.15s ease, filter 0.15s ease;
        }

        .stButton > button[kind="primary"]:hover,
        .stDownloadButton > button[kind="primary"]:hover,
        .stFormSubmitButton > button[kind="primary"]:hover {
            transform: translateY(-1.5px) scale(1.01);
            box-shadow: 0 10px 24px rgba(124, 58, 237, 0.38);
            filter: brightness(1.05);
        }

        .stButton > button[kind="secondary"],
        .stDownloadButton > button[kind="secondary"] {
            background: var(--surface-pill) !important;
            color: var(--text-accent) !important;
            border: 1px solid var(--border-soft) !important;
            border-radius: 12px !important;
            font-weight: 600 !important;
            transition: transform 0.15s ease, background-color 0.15s ease;
        }

        .stButton > button[kind="secondary"]:hover,
        .stDownloadButton > button[kind="secondary"]:hover {
            transform: translateY(-1px);
            border-color: var(--border-strong) !important;
        }

        .stTextInput input,
        .stTextArea textarea,
        .stNumberInput input,
        [data-baseweb="select"] > div {
            background-color: var(--surface-input) !important;
            color: var(--text-primary) !important;
            border-radius: 11px !important;
            transition: border-color 0.15s ease, box-shadow 0.15s ease;
        }

        .stTextInput input::placeholder,
        .stTextArea textarea::placeholder {
            color: var(--text-secondary) !important;
            opacity: 0.8;
        }

        .stTextInput input:focus,
        .stTextArea textarea:focus,
        .stNumberInput input:focus {
            border-color: #7C3AED !important;
            box-shadow: 0 0 0 3px rgba(124, 58, 237, 0.20) !important;
        }

        button[data-baseweb="tab"] {
            color: var(--text-secondary) !important;
            border-radius: 12px 12px 0 0 !important;
            font-weight: 600 !important;
        }

        button[data-baseweb="tab"][aria-selected="true"] {
            color: var(--text-heading) !important;
        }

        [data-testid="stDataFrame"] {
            background: var(--surface-card);
            border-radius: 16px;
            padding: 6px;
            border: 1px solid var(--border-soft);
        }

        [data-testid="stExpander"] {
            background: var(--surface-card);
            backdrop-filter: blur(10px);
            border: 1px solid var(--border-soft);
            border-radius: 16px;
        }

        hr {
            border-color: var(--border-soft) !important;
        }

        @media (max-width: 768px) {
            .main .block-container {
                padding-top: 2.9rem !important;
                padding-bottom: 4.5rem !important;
                padding-left: 0.75rem !important;
                padding-right: 0.75rem !important;
            }

            [data-testid="stHorizontalBlock"] {
                flex-wrap: wrap !important;
                gap: 10px !important;
            }

            [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
                flex: 1 1 100% !important;
                width: 100% !important;
                min-width: 100% !important;
            }

            .profile-foto-placeholder {
                min-height: 185px;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_kartu_rekening(cfg: dict):
    bank_t = str(cfg.get("bank", "BRI"))
    rek_t = str(cfg.get("no_rekening", "5596 0101 3629 502"))
    an_t = str(cfg.get("atas_nama", "Amalia Rahmawati"))
    st.markdown(
        f"""
        <div class="rek-grid">
            <div class="rek-item">
                <p class="rek-label">Bank</p>
                <p class="rek-value">{bank_t}</p>
            </div>
            <div class="rek-item">
                <p class="rek-label">Nomor Rekening</p>
                <p class="rek-value">{rek_t}</p>
            </div>
            <div class="rek-item">
                <p class="rek-label">Atas Nama</p>
                <p class="rek-value">{an_t}</p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_kartu_profil_anggota(nomor_urut: int, profil_item: dict):
    """Menampilkan kartu foto dan biodata lengkap satu anggota tim secara responsif."""
    foto_path = cari_file_foto_profil(profil_item)
    chips_html = "".join(
        f'<span class="profile-chip">✦ {kh}</span>'
        for kh in profil_item.get("keahlian", [])
    )
    pengalaman_html = "".join(
        f'<div class="profile-exp-item"><strong>{idx_e}.</strong> {exp}</div>'
        for idx_e, exp in enumerate(profil_item.get("pengalaman_kerja", []), start=1)
    )

    with st.container(border=True):
        col_foto, col_bio = st.columns([0.95, 1.55], gap="medium")
        with col_foto:
            if foto_path and os.path.exists(foto_path):
                st.image(
                    foto_path,
                    caption=profil_item["nama"],
                    width="stretch"
                )
            else:
                st.markdown(
                    f"""
                    <div class="profile-foto-placeholder">
                        <p style="font-weight:700; margin:0 0 6px 0;">Foto Belum Ditemukan</p>
                        <p style="font-size:12px; opacity:0.85; margin:0;">
                            Simpan file <strong>{profil_item['nama']}.jpeg</strong> di folder aplikasi atau folder <code>foto_profil/</code>.
                        </p>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            st.caption(
                f"• **Jumlah Keahlian:** {len(profil_item.get('keahlian', []))}\n"
                f"• **Pengalaman Kerja:** {len(profil_item.get('pengalaman_kerja', []))} bidang"
            )

        with col_bio:
            st.markdown(
                f'<span class="profile-badge">PROFIL #{nomor_urut} • {profil_item["peran_singkat"]}</span>',
                unsafe_allow_html=True,
            )
            st.subheader(profil_item["nama"])

            st.markdown(
                f"""
                <div class="profile-meta-box">
                    <p class="profile-meta-row"><strong>Tanggal lahir :</strong> {profil_item['tanggal_lahir']}</p>
                    <p class="profile-meta-row"><strong>Pendidikan terakhir :</strong> {profil_item['pendidikan_terakhir']}</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

            st.markdown('<div class="profile-sec-title">Keahlian</div>', unsafe_allow_html=True)
            st.markdown(chips_html, unsafe_allow_html=True)

            st.markdown('<div class="profile-sec-title">Pengalaman kerja</div>', unsafe_allow_html=True)
            st.markdown(pengalaman_html, unsafe_allow_html=True)


def render_hero_banner(role_label: str, user_display: str, menu_label: str, now_dt: datetime):
    jam_wib = now_dt.strftime("%d %b %Y • %H:%M WIB")
    identitas_teks = f"{role_label} ({user_display})" if user_display and user_display != role_label else role_label
    st.markdown(
        f"""
        <div class="holo-hero">
            <div>
                <p class="holo-hero-title">Pratama Course • Ruang Kerja {identitas_teks}</p>
                <p class="holo-hero-sub">Menu aktif: <strong>{menu_label}</strong> • Waktu sistem: <strong>{jam_wib}</strong></p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


terapkan_tema_holographic()


def titik_di_dalam_poligon(lat: float, lon: float, polygon: list) -> bool:
    """Mengecek apakah koordinat (lat, lon) berada di dalam atau tepat di sisi poligon."""
    if lat is None or lon is None or not polygon or len(polygon) < 3:
        return False

    x = float(lon)
    y = float(lat)
    inside = False
    n = len(polygon)

    for i in range(n):
        lat1, lon1 = polygon[i]
        lat2, lon2 = polygon[(i + 1) % n]
        x1, y1 = float(lon1), float(lat1)
        x2, y2 = float(lon2), float(lat2)

        cross = (x - x1) * (y2 - y1) - (y - y1) * (x2 - x1)
        if abs(cross) < 1e-12:
            dot = (x - x1) * (x2 - x1) + (y - y1) * (y2 - y1)
            sq_len = (x2 - x1) ** 2 + (y2 - y1) ** 2
            if 0.0 <= dot <= sq_len:
                return True

        cond_y = (y1 > y) != (y2 > y)
        if cond_y:
            x_intersect = x1 + ((y - y1) * (x2 - x1)) / ((y2 - y1) + 1e-18)
            if x < x_intersect:
                inside = not inside

    return inside


def cek_area_tutor(lat: float, lon: float, pilihan_area: str = "Presensi Area Pratama Course") -> bool:
    """Mengecek apakah koordinat (lat, lon) berada di dalam area Tutor yang dipilih."""
    if lat is None or lon is None:
        return False
    poly = AREA_KOORDINAT_TUTOR_MAP.get(pilihan_area)
    if not poly:
        return False
    return titik_di_dalam_poligon(lat, lon, poly)


def render_komponen_gps_tutor():
    """Menampilkan widget pembacaan lokasi GPS browser via JavaScript."""
    html_gps = """
    <div style="font-family: sans-serif; padding: 9px 12px; border: 1px solid rgba(124, 58, 237, 0.28); border-radius: 12px; background: rgba(124, 58, 237, 0.08);">
        <div style="display: flex; align-items: center; gap: 10px; flex-wrap: wrap;">
            <button id="btnAmbilGps" type="button" onclick="ambilLokasiGps()"
                style="background: linear-gradient(120deg, #3B82F6 0%, #7C3AED 100%); color: white; border: none; padding: 7px 14px; border-radius: 8px; cursor: pointer; font-weight: 600;">
                Ambil / Perbarui Lokasi GPS
            </button>
            <span id="statusGps" style="font-size: 13px; color: inherit;">Klik tombol untuk mendeteksi koordinat perangkat...</span>
        </div>
        <div id="detailGps" style="font-size: 12px; opacity: 0.88; margin-top: 6px;"></div>
    </div>
    <script>
    function kirimKeStreamlit(lat, lon, acc, pesan) {
        const params = new URLSearchParams(window.parent.location.search);
        if (lat !== null && lon !== null) {
            params.set("gps_lat", Number(lat).toFixed(6));
            params.set("gps_lon", Number(lon).toFixed(6));
            params.set("gps_acc", acc ? Number(acc).toFixed(1) : "0");
            params.set("gps_ts", Date.now().toString());
            const newUrl = window.parent.location.pathname + "?" + params.toString();
            window.parent.history.replaceState({}, "", newUrl);
            window.parent.dispatchEvent(new PopStateEvent("popstate"));
        }
        const statusEl = document.getElementById("statusGps");
        const detailEl = document.getElementById("detailGps");
        if (statusEl) statusEl.innerText = pesan;
        if (detailEl && lat !== null && lon !== null) {
            detailEl.innerText = "Koordinat terdeteksi: " + Number(lat).toFixed(6) + ", " + Number(lon).toFixed(6) + (acc ? " (±" + Number(acc).toFixed(1) + "m)" : "");
        }
    }

    function ambilLokasiGps() {
        const statusEl = document.getElementById("statusGps");
        if (!navigator.geolocation) {
            if (statusEl) statusEl.innerText = "Browser tidak mendukung Geolocation.";
            return;
        }
        if (statusEl) statusEl.innerText = "Mengambil lokasi GPS...";
        navigator.geolocation.getCurrentPosition(
            function(pos) {
                kirimKeStreamlit(
                    pos.coords.latitude,
                    pos.coords.longitude,
                    pos.coords.accuracy,
                    "Lokasi GPS berhasil diperbarui."
                );
            },
            function(err) {
                let msg = "Gagal mengambil lokasi GPS (" + err.message + ").";
                if (err.code === 1) msg = "Izin lokasi ditolak di browser. Aktifkan izin Location untuk situs ini.";
                if (err.code === 2) msg = "Sinyal GPS/lokasi tidak tersedia.";
                if (err.code === 3) msg = "Waktu pengambilan lokasi habis. Coba lagi.";
                if (statusEl) statusEl.innerText = msg;
            },
            { enableHighAccuracy: true, timeout: 12000, maximumAge: 0 }
        );
    }

    window.addEventListener("load", function() {
        setTimeout(ambilLokasiGps, 300);
    });
    </script>
    """
    components.html(html_gps, height=82)


def cari_file_aset(nama_tanpa_ext: str, ekstensi_prioritas: tuple) -> str:
    for ext in ekstensi_prioritas:
        kandidat = os.path.join(BASE_DIR, f"{nama_tanpa_ext}{ext}")
        if os.path.exists(kandidat) and os.path.isfile(kandidat):
            return kandidat
    target_lower = nama_tanpa_ext.strip().lower()
    for fname in os.listdir(BASE_DIR):
        base, ext = os.path.splitext(fname)
        if base.strip().lower() == target_lower and ext.lower() in ekstensi_prioritas:
            penuh = os.path.join(BASE_DIR, fname)
            if os.path.isfile(penuh):
                return penuh
    return os.path.join(BASE_DIR, f"{nama_tanpa_ext}{ekstensi_prioritas[0]}")


LOGO_PATH = cari_file_aset("Logo Les", (".jpg", ".jpeg", ".png", ".webp"))
TTD_PATH = cari_file_aset("Tanda Tangan", (".png", ".jpg", ".jpeg", ".webp"))


def muat_db_daftar_diri() -> dict:
    """Membaca database khusus menu Daftar Diri (terpisah dari database Siswa Les)."""
    data = muat_json_aman(DAFTAR_DIRI_DB_PATH, {})
    bersih = {}
    for k, v in data.items():
        if isinstance(v, dict):
            nama_v = str(v.get("nama", k)).strip()
            kls_v = str(v.get("jenis_kelas", "Reguler")).strip()
            if kls_v not in JENIS_KELAS_OPSI:
                kls_v = "Reguler"
            foto_v = str(v.get("foto_path", "")).strip()
            if nama_v:
                bersih[nama_v] = {
                    "nama": nama_v,
                    "jenis_kelas": kls_v,
                    "foto_path": foto_v
                }
    return bersih


def simpan_db_daftar_diri(db_daftar: dict):
    simpan_json_aman(DAFTAR_DIRI_DB_PATH, db_daftar)


def muat_pendaftaran_siswa() -> list:
    return muat_json_aman(PENDAFTARAN_SISWA_PATH, [])


def simpan_pendaftaran_siswa(data_list: list):
    simpan_json_aman(PENDAFTARAN_SISWA_PATH, data_list)


def muat_e_raport() -> list:
    return muat_json_aman(E_RAPORT_PATH, [])


def simpan_e_raport(data_list: list):
    simpan_json_aman(E_RAPORT_PATH, data_list)


def muat_keuangan_tutor() -> dict:
    """Membaca data keuangan & performa tutor yang dikelola Administrator."""
    data = muat_json_aman(KEUANGAN_TUTOR_PATH, {})
    return data if isinstance(data, dict) else {}


def simpan_keuangan_tutor(data: dict):
    simpan_json_aman(KEUANGAN_TUTOR_PATH, data)


def hapus_database_siswa_les(folder_db: str = FOTO_DB_DIR) -> dict:
    """Menghapus database foto wajah 'Siswa Les' dan data terkait siswa (menjaga akun Tutor tetap utuh)."""
    os.makedirs(folder_db, exist_ok=True)
    os.makedirs(DAFTAR_DIRI_FOTO_DIR, exist_ok=True)
    os.makedirs(BUKTI_BAYAR_DIR, exist_ok=True)

    jumlah_item_dihapus = 0
    kunci_siswa_dihapus = set()

    for entri in os.listdir(folder_db):
        penuh = os.path.join(folder_db, entri)
        nama_entri = " ".join(entri.replace("_", " ").split()).strip() if os.path.isdir(penuh) else ekstrak_nama_dari_item(entri)
        if nama_entri:
            kunci_siswa_dihapus.add(normalisasi_nama_kunci(nama_entri))
        if os.path.isdir(penuh):
            shutil.rmtree(penuh, ignore_errors=True)
            jumlah_item_dihapus += 1
        elif os.path.isfile(penuh):
            try:
                os.remove(penuh)
                jumlah_item_dihapus += 1
            except OSError:
                pass

    db_dd = muat_db_daftar_diri()
    db_dd_baru = {}
    for k_dd, v_dd in db_dd.items():
        kls_dd = str(v_dd.get("jenis_kelas", "Reguler")).strip()
        if kls_dd == "Tutor":
            db_dd_baru[k_dd] = v_dd
        else:
            kunci_siswa_dihapus.add(normalisasi_nama_kunci(k_dd))
            foto_dd = str(v_dd.get("foto_path", "")).strip()
            if foto_dd and os.path.exists(foto_dd) and os.path.isfile(foto_dd):
                try:
                    os.remove(foto_dd)
                except OSError:
                    pass
    simpan_db_daftar_diri(db_dd_baru)

    for f_dd in os.listdir(DAFTAR_DIRI_FOTO_DIR):
        p_dd = os.path.join(DAFTAR_DIRI_FOTO_DIR, f_dd)
        if os.path.isfile(p_dd):
            nm_f = normalisasi_nama_kunci(ekstrak_nama_dari_item(f_dd))
            if not kunci_siswa_dihapus or nm_f in kunci_siswa_dihapus:
                try:
                    os.remove(p_dd)
                except OSError:
                    pass

    riwayat_reg = muat_pendaftaran_siswa()
    for item_r in riwayat_reg:
        if isinstance(item_r, dict) and item_r.get("nama_lengkap"):
            kunci_siswa_dihapus.add(normalisasi_nama_kunci(item_r["nama_lengkap"]))
    simpan_pendaftaran_siswa([])

    kontak_db = muat_kontak_ortu()
    kontak_baru = {
        k_o: v_o for k_o, v_o in kontak_db.items()
        if normalisasi_nama_kunci(k_o) not in kunci_siswa_dihapus
    }
    simpan_kontak_ortu(kontak_baru)

    raport_db = muat_e_raport()
    raport_baru = [
        r for r in raport_db
        if not (isinstance(r, dict) and normalisasi_nama_kunci(r.get("nama_lengkap", "")) in kunci_siswa_dihapus)
    ]
    simpan_e_raport(raport_baru)

    if os.path.exists(KEUANGAN_CSV_PATH):
        try:
            df_k_old = pd.read_csv(KEUANGAN_CSV_PATH, dtype=str)
            df_k_clean = bersihkan_df_keuangan(df_k_old)
            if not df_k_clean.empty and kunci_siswa_dihapus:
                mask_hapus_k = df_k_clean["Nama Anak"].apply(normalisasi_nama_kunci).isin(kunci_siswa_dihapus)
                for _, r_del in df_k_clean[mask_hapus_k].iterrows():
                    nf_b = str(r_del.get("Bukti Pembayaran", "")).strip()
                    pb_b = os.path.join(BUKTI_BAYAR_DIR, os.path.basename(nf_b))
                    if nf_b and os.path.exists(pb_b) and os.path.isfile(pb_b):
                        try:
                            os.remove(pb_b)
                        except OSError:
                            pass
                df_k_sisa = df_k_clean[~mask_hapus_k].reset_index(drop=True)
                df_k_sisa.to_csv(KEUANGAN_CSV_PATH, index=False)
                gdrive_upload_file(KEUANGAN_CSV_PATH)
            elif not kunci_siswa_dihapus:
                pd.DataFrame(columns=KOLOM_KEUANGAN_SIMPAN).to_csv(KEUANGAN_CSV_PATH, index=False)
                gdrive_upload_file(KEUANGAN_CSV_PATH)
        except Exception:
            pass

    return {
        "jumlah_item_dihapus": jumlah_item_dihapus,
        "jumlah_siswa_terkait": len(kunci_siswa_dihapus),
    }


def profil_default_tutor(nama_tutor: str) -> dict:
    return {
        "nama_tutor": nama_tutor,
        "masa_kerja_kategori": "Training (<= 6 bulan)",
        "total_pendapatan_acuan": 3000000,
        "bonus_ide_pembelajaran": 0,
        "bonus_karakter_anak_ortu": 0,
        "bonus_thr": 0,
        "skor_ide_pembelajaran": 4,
        "skor_karakter_anak_ortu": 4,
        "skor_kedisiplinan": 4,
        "catatan_performa": "",
        "diperbarui_oleh": "Administrator",
        "waktu_update_wib": waktu_wib_sekarang().strftime("%Y-%m-%d %H:%M:%S"),
    }


def ambil_profil_tutor(keu_tutor_db: dict, nama_tutor: str) -> dict:
    kunci = normalisasi_nama_kunci(nama_tutor)
    for k, v in keu_tutor_db.items():
        if isinstance(v, dict) and (
            normalisasi_nama_kunci(k) == kunci
            or normalisasi_nama_kunci(v.get("nama_tutor", "")) == kunci
        ):
            merged = profil_default_tutor(nama_tutor)
            merged.update(v)
            merged["nama_tutor"] = nama_tutor
            return merged
    return profil_default_tutor(nama_tutor)


def hitung_kehadiran_tutor_bulan(df_rekap_data: pd.DataFrame, nama_tutor: str, periode_ym: str) -> tuple[int, int]:
    """Menghitung jumlah kehadiran tutor pada periode YYYY-MM dan rasio pertemuan (maks 12/bulan)."""
    if not nama_tutor or df_rekap_data is None or df_rekap_data.empty:
        return 0, 0

    kunci_target = normalisasi_nama_kunci(nama_tutor)
    df_sub = df_rekap_data[
        (df_rekap_data["Nama"].apply(normalisasi_nama_kunci) == kunci_target)
        & (df_rekap_data["Tanggal"].astype(str).str.startswith(periode_ym))
    ]
    if "Status Kehadiran" in df_sub.columns and not df_sub.empty:
        df_hadir = df_sub[df_sub["Status Kehadiran"].astype(str).str.lower() == "hadir"]
    else:
        df_hadir = df_sub

    jumlah_hadir = int(len(df_hadir))
    pertemuan_terhitung = min(jumlah_hadir, TARGET_PERTEMUAN_TUTOR_BULAN)
    return jumlah_hadir, pertemuan_terhitung


def hitung_rincian_gaji_tutor(profil: dict, jumlah_hadir: int, pertemuan_terhitung: int) -> dict:
    """Menghitung gaji pokok (15% training <=6 bln, 20% >6 bln, target 12 pertemuan/bulan) + bonus."""
    kategori = str(profil.get("masa_kerja_kategori", "Training (<= 6 bulan)"))
    is_senior = ("lebih" in kategori.lower()) or ("> 6" in kategori.lower()) or ("senior" in kategori.lower())
    persen_gaji = PERSEN_GAJI_SENIOR if is_senior else PERSEN_GAJI_TRAINING
    label_masa_kerja = "> 6 bulan (Maksimal 20%)" if is_senior else "Training 6 bulan (Minimal 15%)"

    total_pendapatan = float(profil.get("total_pendapatan_acuan", 0) or 0)
    gaji_penuh_12_pertemuan = total_pendapatan * (persen_gaji / 100.0)
    rasio_pertemuan = float(pertemuan_terhitung) / float(TARGET_PERTEMUAN_TUTOR_BULAN)
    gaji_pokok = int(round(gaji_penuh_12_pertemuan * rasio_pertemuan))

    bonus_ide = int(profil.get("bonus_ide_pembelajaran", 0) or 0)
    bonus_karakter = int(profil.get("bonus_karakter_anak_ortu", 0) or 0)
    bonus_thr = int(profil.get("bonus_thr", 0) or 0)
    total_bonus = bonus_ide + bonus_karakter + bonus_thr
    total_gaji_diterima = gaji_pokok + total_bonus

    return {
        "label_masa_kerja": label_masa_kerja,
        "persen_gaji": persen_gaji,
        "total_pendapatan": int(round(total_pendapatan)),
        "gaji_penuh_12_pertemuan": int(round(gaji_penuh_12_pertemuan)),
        "jumlah_hadir": int(jumlah_hadir),
        "pertemuan_terhitung": int(pertemuan_terhitung),
        "target_pertemuan": TARGET_PERTEMUAN_TUTOR_BULAN,
        "rasio_pertemuan": rasio_pertemuan,
        "gaji_pokok": gaji_pokok,
        "bonus_ide": bonus_ide,
        "bonus_karakter": bonus_karakter,
        "bonus_thr": bonus_thr,
        "total_bonus": total_bonus,
        "total_gaji_diterima": total_gaji_diterima,
    }


def buat_pdf_slip_gaji_tutor(
    nama_tutor: str,
    periode_label: str,
    tanggal_cetak_str: str,
    rincian: dict,
    profil: dict
) -> bytes:
    with tempfile.TemporaryDirectory() as tmp_dir:
        ttd_bersih = siapkan_gambar_ttd_bersih(TTD_PATH, tmp_dir)

        pdf = ERaportPDF(logo_path=LOGO_PATH, orientation="P", unit="mm", format="A4")
        pdf.set_margins(left=14, top=14, right=14)
        pdf.set_auto_page_break(auto=True, margin=16)
        pdf.add_page()

        w_eff = max(80.0, float(pdf.w - pdf.l_margin - pdf.r_margin))

        pdf.set_font("Helvetica", "B", 12)
        pdf.set_text_color(20, 52, 108)
        pdf.cell(w_eff, 7.5, teks_aman_pdf("SLIP GAJI & APRESIASI TUTOR - PRATAMA COURSE"), ln=True)
        pdf.ln(1.5)

        identitas = [
            ("Nama Tutor", nama_tutor),
            ("Periode Gaji", periode_label),
            ("Status Masa Kerja", rincian["label_masa_kerja"]),
            ("Kehadiran Bulan Ini", f"{rincian['jumlah_hadir']}x hadir (Terhitung {rincian['pertemuan_terhitung']}/{rincian['target_pertemuan']} pertemuan)"),
        ]
        w_lbl = 56.0
        w_val = w_eff - w_lbl
        pdf.set_draw_color(205, 215, 232)
        for idx_i, (lbl, val) in enumerate(identitas):
            bg_val = (249, 251, 255) if idx_i % 2 == 0 else (255, 255, 255)
            pdf.set_x(pdf.l_margin)
            pdf.set_font("Helvetica", "B", 9)
            pdf.set_fill_color(236, 242, 251)
            pdf.set_text_color(25, 45, 80)
            pdf.cell(w_lbl, 6.8, teks_aman_pdf(f" {lbl}"), border=1, align="L", fill=True)

            pdf.set_font("Helvetica", "", 9)
            pdf.set_fill_color(*bg_val)
            pdf.set_text_color(25, 25, 25)
            pdf.cell(w_val, 6.8, teks_aman_pdf(f" {val}")[:75], border=1, align="L", fill=True)
            pdf.ln(6.8)

        pdf.ln(3.5)
        pdf.set_x(pdf.l_margin)
        pdf.set_fill_color(28, 66, 128)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 9.5)
        pdf.cell(w_eff - 48.0, 7.2, teks_aman_pdf("  Komponen Pendapatan / Apresiasi"), border=1, align="L", fill=True)
        pdf.cell(48.0, 7.2, teks_aman_pdf("Nominal"), border=1, align="R", fill=True)
        pdf.ln(7.2)

        komponen_rows = [
            (
                f"Gaji Pokok ({rincian['persen_gaji']:.0f}% x {format_rupiah(rincian['total_pendapatan'])} | {rincian['pertemuan_terhitung']}/12 pertemuan)",
                format_rupiah(rincian["gaji_pokok"])
            ),
            ("Bonus 1: Ide pembelajaran", format_rupiah(rincian["bonus_ide"])),
            ("Bonus 2: Pemahaman karakter mendalam mengenai anak dan orang tua", format_rupiah(rincian["bonus_karakter"])),
            ("Bonus 3: THR (Hari raya)", format_rupiah(rincian["bonus_thr"])),
            ("Subtotal Bonus & Apresiasi", format_rupiah(rincian["total_bonus"])),
        ]
        for idx_k, (uraian, nom_str) in enumerate(komponen_rows):
            bg_k = (249, 251, 255) if idx_k % 2 == 0 else (255, 255, 255)
            is_sub = idx_k == len(komponen_rows) - 1
            pdf.set_x(pdf.l_margin)
            pdf.set_font("Helvetica", "B" if is_sub else "", 8.8)
            pdf.set_fill_color(*bg_k)
            pdf.set_text_color(25, 25, 25)
            pdf.cell(w_eff - 48.0, 6.8, teks_aman_pdf(f" {uraian}")[:78], border=1, align="L", fill=True)
            pdf.cell(48.0, 6.8, teks_aman_pdf(f"{nom_str} "), border=1, align="R", fill=True)
            pdf.ln(6.8)

        pdf.ln(2.0)
        pdf.set_x(pdf.l_margin)
        pdf.set_fill_color(230, 244, 236)
        pdf.set_draw_color(120, 175, 140)
        pdf.set_text_color(20, 74, 42)
        pdf.set_font("Helvetica", "B", 10.0)
        pdf.cell(w_eff - 48.0, 8.2, teks_aman_pdf(" TOTAL GAJI DITERIMA"), border=1, align="L", fill=True)
        pdf.cell(48.0, 8.2, teks_aman_pdf(f"{format_rupiah(rincian['total_gaji_diterima'])} "), border=1, align="R", fill=True)
        pdf.ln(10.5)

        catatan_perf = str(profil.get("catatan_performa", "") or "").strip()
        if catatan_perf:
            pdf.set_x(pdf.l_margin)
            pdf.set_font("Helvetica", "B", 9.0)
            pdf.set_text_color(28, 56, 104)
            pdf.cell(w_eff, 5.5, teks_aman_pdf("Catatan Performa dari Administrator:"), ln=True)
            pdf.set_x(pdf.l_margin)
            pdf.set_font("Helvetica", "", 9.0)
            pdf.set_text_color(30, 30, 30)
            pdf.multi_cell(w_eff, 5.0, teks_aman_pdf(catatan_perf))
            pdf.ln(3.0)

        tgl_ttd_indo = format_tanggal_indonesia(tanggal_cetak_str)
        w_ttd_box = 86.0
        x_ttd = pdf.l_margin + w_eff - w_ttd_box

        if pdf.get_y() + 42.0 > (pdf.h - pdf.b_margin):
            pdf.add_page()

        y_ttd = pdf.get_y() + 1.0
        pdf.set_text_color(25, 35, 50)

        pdf.set_xy(x_ttd, y_ttd)
        pdf.set_font("Helvetica", "", 9.2)
        pdf.cell(w_ttd_box, 5.2, teks_aman_pdf(f"Terbanggi Besar, {tgl_ttd_indo}"), border=0, align="C")

        pdf.set_xy(x_ttd, y_ttd + 5.2)
        pdf.set_font("Helvetica", "", 9.0)
        pdf.cell(w_ttd_box, 5.0, teks_aman_pdf("Mengetahui, Pimpinan / Administrator"), border=0, align="C")

        y_img_ttd = y_ttd + 10.8
        if ttd_bersih and os.path.exists(ttd_bersih):
            try:
                pdf.image(ttd_bersih, x=x_ttd + 18.0, y=y_img_ttd, w=50.0, h=15.0)
            except Exception:
                pass

        y_nama_ttd = y_img_ttd + 16.2
        pdf.set_xy(x_ttd, y_nama_ttd)
        pdf.set_font("Helvetica", "BU", 9.5)
        pdf.cell(w_ttd_box, 5.5, teks_aman_pdf("Adi Putra Pratama, A. P. Par"), border=0, align="C")

        out = pdf.output()
        if isinstance(out, (bytes, bytearray)):
            return bytes(out)
        return str(out).encode("latin-1", errors="replace")


def tampilkan_konten_e_raport(item_r: dict, tgl_unduh_str: str, key_prefix: str):
    """Menampilkan detail E-Raport bulanan beserta tombol download PDF."""
    st.markdown("**Bagian A - IDENTITAS**")
    st.write(
        f"Nama Lengkap: **{item_r.get('nama_lengkap', '-')}** • "
        f"Tanggal: **{item_r.get('tanggal', '-')}** • "
        f"Program Belajar: **{item_r.get('program_belajar', '-')}** • "
        f"Tutor: **{item_r.get('nama_tutor', '-')}**"
    )
    st.markdown("**Bagian B - LAPORAN UTAMA**")
    st.write(f"Kehadiran Bulan Ini: {item_r.get('kehadiran_bulan_ini') or '-'}")
    st.write(f"Materi yang sudah dikuasai:\n{item_r.get('materi_dikuasai') or '-'}")
    st.write(f"Materi yang masih perlu bimbingan:\n{item_r.get('materi_bimbingan') or '-'}")
    st.write(f"Sikap dan Perilaku: {item_r.get('sikap_perilaku') or '-'}")

    st.markdown("**Bagian C - BAKAT/POTENSI & PESAN**")
    st.write(f"Pemahaman karakter anak: {item_r.get('pemahaman_karakter') or '-'}")
    st.write(f"Bakat/Potensi yang terlihat: {item_r.get('bakat_potensi') or '-'}")
    st.write(f"Catatan Kendala Anak: {item_r.get('catatan_kendala') or '-'}")
    st.write(f"Saran untuk Orang Tua: {item_r.get('saran_orang_tua') or '-'}")

    st.markdown("**Bagian D - PENILAIAN NUMERIK**")
    num_d = item_r.get("penilaian_numerik", {})
    st.write(
        f"• Matematika: **{SKALA_NILAI_NUMERIK.get(int(num_d.get('Matematika', 3)), num_d.get('Matematika'))}**\n"
        f"• Bahasa Indonesia: **{SKALA_NILAI_NUMERIK.get(int(num_d.get('Bahasa Indonesia', 3)), num_d.get('Bahasa Indonesia'))}**\n"
        f"• Bahasa Inggris: **{SKALA_NILAI_NUMERIK.get(int(num_d.get('Bahasa Inggris', 3)), num_d.get('Bahasa Inggris'))}**\n"
        f"• Ilmu Pengetahuan Alam (IPA): **{SKALA_NILAI_NUMERIK.get(int(num_d.get('Ilmu Pengetahuan Alam (IPA)', 3)), num_d.get('Ilmu Pengetahuan Alam (IPA)'))}**\n"
        f"• Nilai/Predikat Bulan Ini: **{item_r.get('predikat_bulan_ini', '-')}**"
    )

    pdf_raport_bytes = buat_pdf_e_raport(item_r)
    nama_file_r = "".join(
        c if c.isalnum() or c in (" ", "_", "-") else "_"
        for c in str(item_r.get("nama_lengkap", "Siswa"))
    ).strip().replace(" ", "_")
    st.download_button(
        label="Download E-Raport (.pdf)",
        data=pdf_raport_bytes,
        file_name=f"ERaport_{nama_file_r}_{tgl_unduh_str}.pdf",
        mime="application/pdf",
        type="primary",
        key=key_prefix
    )


def hitung_kehadiran_bulan_ini(df_rekap_data: pd.DataFrame, nama_siswa: str, tgl_obj) -> tuple[int, str]:
    """Menghitung jumlah kehadiran siswa pada bulan/tahun (YYYY-MM) dari database presensi."""
    if not nama_siswa or df_rekap_data is None or df_rekap_data.empty:
        return 0, "Hadir 0x pertemuan (Belum ada catatan di database presensi)"

    kunci_target = normalisasi_nama_kunci(nama_siswa)
    prefix_bulan = tgl_obj.strftime("%Y-%m")
    nama_bln = BULAN_ID.get(tgl_obj.month, tgl_obj.strftime("%B"))
    label_bulan = f"{nama_bln} {tgl_obj.year}"

    df_sub = df_rekap_data[
        (df_rekap_data["Nama"].apply(normalisasi_nama_kunci) == kunci_target)
        & (df_rekap_data["Tanggal"].astype(str).str.startswith(prefix_bulan))
    ]
    if "Status Kehadiran" in df_sub.columns and not df_sub.empty:
        df_hadir = df_sub[df_sub["Status Kehadiran"].astype(str).str.lower() == "hadir"]
    else:
        df_hadir = df_sub

    jumlah = int(len(df_hadir))
    teks = f"Hadir {jumlah}x pertemuan ({label_bulan})"
    return jumlah, teks


def muat_kontak_ortu() -> dict:
    return muat_json_aman(KONTAK_ORTU_PATH, {})


def simpan_kontak_ortu(kontak: dict):
    simpan_json_aman(KONTAK_ORTU_PATH, kontak)


def muat_cfg_keuangan() -> dict:
    default_cfg = {
        "bank": "BRI",
        "no_rekening": "5596 0101 3629 502",
        "atas_nama": "Amalia Rahmawati",
        "tarif_reguler": 100000,
        "tarif_private": 150000,
        "tarif_door_to_door": 300000,
        "catatan_door_to_door": "Rp. 300.000 - Rp. 600.000"
    }
    loaded = muat_json_aman(KEUANGAN_CFG_PATH, default_cfg)
    merged = dict(default_cfg)
    merged.update(loaded)
    return merged


def format_wa_internasional(no_hp: str) -> str:
    digits = re.sub(r"\D", "", str(no_hp or ""))
    if not digits:
        return ""
    if digits.startswith("0"):
        return "62" + digits[1:]
    if digits.startswith("8"):
        return "62" + digits
    return digits


def buat_link_wa(no_hp: str, pesan: str):
    nomor_wa = format_wa_internasional(no_hp)
    if not nomor_wa:
        return None
    return f"https://wa.me/{nomor_wa}?text={quote(pesan)}"


def format_rupiah(nominal: int) -> str:
    return f"Rp. {int(nominal):,}".replace(",", ".")


def info_tagihan_kelas(jenis_kelas: str, cfg: dict):
    kls = str(jenis_kelas or "Reguler").strip()
    if kls == "Tutor":
        return 0, "Tenaga Pengajar (Tidak Ditagih)"
    if kls == "Private":
        nom = int(cfg.get("tarif_private", 150000))
        return nom, format_rupiah(nom)
    if kls == "Door to door":
        nom = int(cfg.get("tarif_door_to_door", 300000))
        rentang = str(cfg.get("catatan_door_to_door", "Rp. 300.000 - Rp. 600.000"))
        return nom, f"{rentang} (Default: {format_rupiah(nom)})"
    nom = int(cfg.get("tarif_reguler", 100000))
    return nom, format_rupiah(nom)


def susun_pesan_wa(jenis_pesan: str, nama_anak: str, jenis_kelas: str, nominal_tampil: str, cfg: dict, tgl_wib: datetime) -> str:
    bank = cfg.get("bank", "BRI")
    no_rek = cfg.get("no_rekening", "5596 0101 3629 502")
    an = cfg.get("atas_nama", "Amalia Rahmawati")
    periode = f"{BULAN_ID.get(tgl_wib.month, tgl_wib.strftime('%B'))} {tgl_wib.year}"

    if jenis_pesan == "tanggal_29":
        return (
            f"Assalamu'alaikum Wr. Wb. Bapak/Ibu Wali Murid dari *{nama_anak}*.\n\n"
            f"*PENGINGAT TERAKHIR (Tanggal 29)* — Pembayaran les *Pratama Course* "
            f"periode *{periode}*.\n"
            f"• Nama Anak: *{nama_anak}*\n"
            f"• Jenis Kelas: *{jenis_kelas}*\n"
            f"• Tagihan: *{nominal_tampil}*\n"
            f"• Rekening: *{bank} {no_rek}* a.n. *{an}*\n\n"
            f"Mohon berkenan melakukan pembayaran dan mengunggah bukti pembayaran "
            f"di menu Keuangan. Terima kasih."
        )

    return (
        f"Assalamu'alaikum Wr. Wb. Bapak/Ibu Wali Murid dari *{nama_anak}*.\n\n"
        f"Pemberitahuan tagihan les *Pratama Course* (Tanggal 24) untuk periode *{periode}*:\n"
        f"• Nama Anak: *{nama_anak}*\n"
        f"• Jenis Kelas: *{jenis_kelas}*\n"
        f"• Tagihan: *{nominal_tampil}*\n"
        f"• Rekening: *{bank} {no_rek}* a.n. *{an}*\n\n"
        f"Silakan lakukan pembayaran sesuai jenis kelas dan unggah bukti pembayarannya. Terima kasih."
    )


def analisis_scan_kompleks(img_bgr: np.ndarray, ukuran=(128, 128)):
    h_orig, w_orig = img_bgr.shape[:2]
    if w_orig > 600:
        skala = 600 / w_orig
        img_bgr = cv2.resize(img_bgr, (600, int(h_orig * skala)))

    gray = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    gray_norm = clahe.apply(gray)

    faces = FACE_CASCADE.detectMultiScale(
        gray_norm,
        scaleFactor=1.12,
        minNeighbors=4,
        minSize=(45, 45)
    )

    preview_bgr = img_bgr.copy()
    h_img, w_img = gray.shape[:2]
    luas_frame = float(max(1, h_img * w_img))

    jumlah_mata = 0
    arah_tengokan = "Tidak Terdeteksi"
    skor_simetri = 30.0

    if len(faces) > 0:
        x, y, w, h = max(faces, key=lambda r: r[2] * r[3])
        terdeteksi = True
        cv2.rectangle(preview_bgr, (x, y), (x + w, y + h), (0, 220, 90), 2)

        roi_wajah_norm = gray_norm[y:y + h, x:x + w]
        roi_wajah_raw = gray[y:y + h, x:x + w]
        h_paruh = max(20, int(h * 0.6))
        eyes = EYE_CASCADE.detectMultiScale(
            roi_wajah_norm[0:h_paruh, :],
            scaleFactor=1.1,
            minNeighbors=3,
            minSize=(14, 14)
        )
        jumlah_mata = len(eyes)

        for (ex, ey, ew, eh) in eyes:
            cv2.rectangle(
                preview_bgr,
                (x + ex, y + ey),
                (x + ex + ew, y + ey + eh),
                (255, 210, 0),
                2
            )

        pusat_wajah_x = x + (w / 2.0)
        offset_x = (pusat_wajah_x - (w_img / 2.0)) / (w_img / 2.0)

        offset_mata = 0.0
        if jumlah_mata >= 1:
            rata_mata_x = np.mean([ex + (ew / 2.0) for (ex, ey, ew, eh) in eyes])
            offset_mata = ((rata_mata_x - (w / 2.0)) / (w / 2.0))

        gabungan_offset = (0.55 * offset_x) + (0.45 * offset_mata)
        if abs(gabungan_offset) < 0.14:
            arah_tengokan = "Hadap Depan"
        elif gabungan_offset < -0.14:
            arah_tengokan = "Cenderung Kiri"
        else:
            arah_tengokan = "Cenderung Kanan"

        pad_x = int(w * 0.14)
        pad_y = int(h * 0.10)
        x1 = max(0, x + pad_x)
        y1 = max(0, y + pad_y)
        x2 = min(gray_norm.shape[1], x + w - pad_x)
        y2 = min(gray_norm.shape[0], y + h - pad_y)
        if x2 > x1 and y2 > y1:
            crop = cv2.resize(gray_norm[y1:y2, x1:x2], ukuran)
            area_wajah_raw = gray[y1:y2, x1:x2]
        else:
            crop = cv2.resize(roi_wajah_norm, ukuran)
            area_wajah_raw = roi_wajah_raw

        kiri_w = crop[:, : ukuran[0] // 2].astype(np.float32)
        kanan_w_flip = cv2.flip(crop[:, ukuran[0] // 2 :], 1).astype(np.float32)
        mae_simetri = float(np.mean(np.abs(kiri_w - kanan_w_flip)))
        skor_simetri = max(0.0, min(100.0, 100.0 - (mae_simetri / 65.0) * 100.0))

        rasio_area = (w * h) / luas_frame
        if rasio_area < 0.03:
            skor_ukuran = max(25.0, (rasio_area / 0.03) * 70.0)
        elif rasio_area > 0.65:
            skor_ukuran = max(45.0, 100.0 - ((rasio_area - 0.65) * 80.0))
        else:
            skor_ukuran = 100.0

        crop_fitur_rgb = cv2.cvtColor(
            cv2.resize(preview_bgr[y:y + h, x:x + w], (192, 192)),
            cv2.COLOR_BGR2RGB
        )
    else:
        terdeteksi = False
        arah_tengokan = "Wajah Belum Terbaca"
        ch, cw = int(h_img * 0.55), int(w_img * 0.55)
        y0, x0 = max(0, (h_img - ch) // 2), max(0, (w_img - cw) // 2)
        cv2.rectangle(preview_bgr, (x0, y0), (x0 + cw, y0 + ch), (255, 180, 0), 2)
        crop = cv2.resize(gray_norm[y0:y0 + ch, x0:x0 + cw], ukuran)
        area_wajah_raw = gray[y0:y0 + ch, x0:x0 + cw]
        skor_ukuran = 20.0
        crop_fitur_rgb = cv2.cvtColor(
            cv2.resize(preview_bgr[y0:y0 + ch, x0:x0 + cw], (192, 192)),
            cv2.COLOR_BGR2RGB
        )

    lap_var = float(cv2.Laplacian(area_wajah_raw, cv2.CV_64F).var())
    skor_tajam = max(0.0, min(100.0, (lap_var / 180.0) * 100.0))

    mean_cahaya = float(np.mean(area_wajah_raw))
    std_kontras = float(np.std(area_wajah_raw))
    skor_cahaya = max(0.0, min(100.0, 100.0 - (abs(mean_cahaya - 128.0) / 110.0) * 85.0))
    skor_kontras = max(0.0, min(100.0, (std_kontras / 45.0) * 100.0))
    skor_cahaya_kontras = (skor_cahaya + skor_kontras) / 2.0

    if not terdeteksi:
        skor_deteksi_mata = 15.0
    elif jumlah_mata >= 2:
        skor_deteksi_mata = 100.0
    elif jumlah_mata == 1:
        skor_deteksi_mata = 82.0
    else:
        skor_deteksi_mata = 68.0

    persen_scan = round(
        (0.30 * skor_deteksi_mata)
        + (0.25 * skor_tajam)
        + (0.20 * skor_simetri)
        + (0.15 * skor_cahaya_kontras)
        + (0.10 * skor_ukuran),
        1
    )
    persen_scan = max(0.0, min(100.0, persen_scan))

    detail = {
        "deteksi_mata": round(skor_deteksi_mata, 1),
        "ketajaman": round(skor_tajam, 1),
        "simetri": round(skor_simetri, 1),
        "cahaya_kontras": round(skor_cahaya_kontras, 1),
        "ukuran_frame": round(skor_ukuran, 1),
        "jumlah_mata": jumlah_mata,
        "arah_tengokan": arah_tengokan,
        "lap_var": round(lap_var, 1),
        "mean_cahaya": round(mean_cahaya, 1),
        "crop_fitur_rgb": crop_fitur_rgb,
    }

    return crop, terdeteksi, cv2.cvtColor(preview_bgr, cv2.COLOR_BGR2RGB), persen_scan, detail


def hapus_database_nama_sama(folder_db: str, nama_target: str) -> bool:
    kunci_target = normalisasi_nama_kunci(nama_target)
    ekstensi_valid = (".jpg", ".jpeg", ".png", ".webp")
    ada_diganti = False

    for entri in os.listdir(folder_db):
        penuh = os.path.join(folder_db, entri)
        if os.path.isdir(penuh):
            if normalisasi_nama_kunci(entri) == kunci_target:
                shutil.rmtree(penuh, ignore_errors=True)
                ada_diganti = True
        elif entri.lower().endswith(ekstensi_valid):
            if normalisasi_nama_kunci(ekstrak_nama_dari_item(entri)) == kunci_target:
                try:
                    os.remove(penuh)
                    ada_diganti = True
                except OSError:
                    pass

    for f_dd in os.listdir(DAFTAR_DIRI_FOTO_DIR):
        p_dd = os.path.join(DAFTAR_DIRI_FOTO_DIR, f_dd)
        if os.path.isfile(p_dd) and normalisasi_nama_kunci(ekstrak_nama_dari_item(f_dd)) == kunci_target:
            try:
                os.remove(p_dd)
                ada_diganti = True
            except OSError:
                pass

    db_dd = muat_db_daftar_diri()
    keys_dd = [k for k in db_dd if normalisasi_nama_kunci(k) == kunci_target]
    if keys_dd:
        for k in keys_dd:
            del db_dd[k]
        simpan_db_daftar_diri(db_dd)
        ada_diganti = True

    return ada_diganti


def reset_seluruh_database(folder_db: str):
    for entri in os.listdir(folder_db):
        penuh = os.path.join(folder_db, entri)
        if os.path.isdir(penuh):
            shutil.rmtree(penuh, ignore_errors=True)
        else:
            try:
                os.remove(penuh)
            except OSError:
                pass

    for f_dd in os.listdir(DAFTAR_DIRI_FOTO_DIR):
        p_dd = os.path.join(DAFTAR_DIRI_FOTO_DIR, f_dd)
        if os.path.isfile(p_dd):
            try:
                os.remove(p_dd)
            except OSError:
                pass
    simpan_db_daftar_diri({})


def kumpul_sampel_database(folder_db: str):
    ekstensi_valid = (".jpg", ".jpeg", ".png", ".webp")
    rekod_per_nama = {}
    kelas_per_nama = {}

    db_dd = muat_db_daftar_diri()
    dd_by_key = {normalisasi_nama_kunci(k): v for k, v in db_dd.items()}
    if not dd_by_key:
        return rekod_per_nama, kelas_per_nama

    for entri in sorted(os.listdir(folder_db)):
        penuh = os.path.join(folder_db, entri)
        if os.path.isdir(penuh):
            nama_siswa = " ".join(entri.replace("_", " ").split()).strip()
            kunci_nama = normalisasi_nama_kunci(nama_siswa)
            if not nama_siswa or kunci_nama not in dd_by_key:
                continue
            for f in sorted(os.listdir(penuh)):
                if f.lower().endswith(ekstensi_valid):
                    rekod_per_nama.setdefault(nama_siswa, []).append(os.path.join(penuh, f))
        elif entri.lower().endswith(ekstensi_valid):
            nama_siswa = ekstrak_nama_dari_item(entri)
            kunci_nama = normalisasi_nama_kunci(nama_siswa)
            if not nama_siswa or kunci_nama not in dd_by_key:
                continue
            rekod_per_nama.setdefault(nama_siswa, []).append(penuh)

    for nama_siswa in rekod_per_nama:
        info = dd_by_key.get(normalisasi_nama_kunci(nama_siswa), {})
        kls = info.get("jenis_kelas", "Reguler")
        if kls not in JENIS_KELAS_OPSI:
            kls = "Reguler"
        kelas_per_nama[nama_siswa] = kls

    return rekod_per_nama, kelas_per_nama


@st.cache_resource(show_spinner="Memuat database wajah...")
def bangun_model_wajah(folder_db: str, _versi_db: int):
    rekod_per_nama, kelas_per_nama = kumpul_sampel_database(folder_db)

    samples = []
    labels = []
    id_to_nama = {}
    nama_to_path = {}
    ref_vecs_per_nama = {}

    label_idx = 0
    for nama_siswa in sorted(rekod_per_nama.keys()):
        senarai_fail = rekod_per_nama[nama_siswa]
        vektor_siswa = []
        laluan_utama = None

        for p in senarai_fail:
            img_arr = np.fromfile(p, dtype=np.uint8)
            img_bgr = cv2.imdecode(img_arr, cv2.IMREAD_COLOR)
            if img_bgr is None:
                continue

            if laluan_utama is None:
                laluan_utama = p

            wajah, _, _, _, _ = analisis_scan_kompleks(img_bgr)
            samples.append(wajah)
            labels.append(label_idx)
            samples.append(cv2.flip(wajah, 1))
            labels.append(label_idx)

            vec = wajah.astype(np.float32).flatten()
            vec = vec - np.mean(vec)
            vec_norm = vec / (np.linalg.norm(vec) + 1e-6)
            vektor_siswa.append(vec_norm)

        if vektor_siswa and laluan_utama:
            id_to_nama[label_idx] = nama_siswa
            nama_to_path[nama_siswa] = laluan_utama
            ref_vecs_per_nama[nama_siswa] = vektor_siswa
            label_idx += 1

    if not samples:
        return None, {}, {}, {}, {}

    recognizer = cv2.face.LBPHFaceRecognizer_create(
        radius=1, neighbors=8, grid_x=8, grid_y=8
    )
    recognizer.train(samples, np.array(labels))
    return recognizer, id_to_nama, nama_to_path, ref_vecs_per_nama, kelas_per_nama


def cocokkan_wajah(
    img_bgr: np.ndarray,
    recognizer,
    id_to_nama: dict,
    nama_to_path: dict,
    ref_vecs_per_nama: dict,
    kelas_per_nama: dict
):
    wajah_cam, terdeteksi, img_kotak_rgb, _, _ = analisis_scan_kompleks(img_bgr)
    label_id, lbph_dist = recognizer.predict(wajah_cam)
    nama_cocok = id_to_nama[label_id]
    jenis_kelas_cocok = kelas_per_nama.get(nama_cocok, "Reguler")

    vec_cam = wajah_cam.astype(np.float32).flatten()
    vec_cam = vec_cam - np.mean(vec_cam)
    vec_cam = vec_cam / (np.linalg.norm(vec_cam) + 1e-6)

    senarai_ref = ref_vecs_per_nama.get(nama_cocok, [])
    cos_sim_tertinggi = max((float(np.dot(vec_cam, rv)) for rv in senarai_ref), default=0.0)

    skor_cos = max(0.0, min(100.0, ((cos_sim_tertinggi + 0.1) / 1.1) * 100.0))
    skor_lbph = max(0.0, min(100.0, ((130.0 - float(lbph_dist)) / 85.0) * 100.0))

    skor_akhir = round((0.60 * skor_lbph) + (0.40 * skor_cos), 1)
    if not terdeteksi:
        skor_akhir = round(skor_akhir * 0.75, 1)

    return {
        "nama": nama_cocok,
        "jenis_kelas": jenis_kelas_cocok,
        "path": nama_to_path[nama_cocok],
        "skor": skor_akhir,
        "preview_rgb": img_kotak_rgb
    }


def tulis_csv_aman(df: pd.DataFrame, path_csv: str):
    """Menulis DataFrame ke CSV secara aman (backup otomatis + atomic write + upload Google Drive)."""
    folder = os.path.dirname(path_csv)
    if folder:
        os.makedirs(folder, exist_ok=True)

    if os.path.exists(path_csv) and os.path.getsize(path_csv) > 0:
        try:
            shutil.copy2(path_csv, path_csv + ".bak")
        except OSError:
            pass

    tmp_path = path_csv + ".tmp"
    df.to_csv(tmp_path, index=False, encoding="utf-8")
    os.replace(tmp_path, path_csv)
    gdrive_upload_file(path_csv)


def muat_rekap_presensi_aman() -> pd.DataFrame:
    """Memuat seluruh history presensi tanpa pernah menimpa file lama dengan data kosong."""
    os.makedirs(LOG_DIR, exist_ok=True)

    if os.path.exists(CSV_PATH) and os.path.getsize(CSV_PATH) > 0:
        try:
            df_raw = pd.read_csv(CSV_PATH, dtype=str, encoding="utf-8")
            df_ok = bersihkan_df_rekap(df_raw)
            if not df_ok.empty:
                return df_ok
        except Exception:
            pass

    if os.path.exists(CSV_BACKUP_PATH) and os.path.getsize(CSV_BACKUP_PATH) > 0:
        try:
            df_bak = pd.read_csv(CSV_BACKUP_PATH, dtype=str, encoding="utf-8")
            df_bak_ok = bersihkan_df_rekap(df_bak)
            if not df_bak_ok.empty:
                tulis_csv_aman(df_bak_ok, CSV_PATH)
                return df_bak_ok
        except Exception:
            pass

    if not os.path.exists(CSV_PATH):
        df_empty = pd.DataFrame(columns=KOLOM_REKAP)
        df_empty.to_csv(CSV_PATH, index=False, encoding="utf-8")
        return df_empty

    return pd.DataFrame(columns=KOLOM_REKAP)


def simpan_presensi(
    df_rekap: pd.DataFrame,
    nama_siswa: str,
    jenis_kelas: str,
    skor: float,
    raw_bytes: bytes,
    now_wib: datetime
) -> pd.DataFrame:
    tgl_str = now_wib.strftime("%Y-%m-%d")
    jam_str = now_wib.strftime("%H:%M:%S")
    stamp = now_wib.strftime("%Y%m%d_%H%M%S")

    nama_aman = "".join(
        c if c.isalnum() or c in (" ", "_", "-") else "_" for c in nama_siswa
    ).strip().replace(" ", "_")
    nama_bukti = f"{nama_aman}_{stamp}.jpg"
    path_bukti = os.path.join(LOG_DIR, nama_bukti)

    with open(path_bukti, "wb") as f:
        f.write(raw_bytes)
    gdrive_upload_file(path_bukti)

    baris_baru = pd.DataFrame([{
        "Tanggal": tgl_str,
        "Jam Presensi": jam_str,
        "Nama": nama_siswa,
        "Jenis Kelas": jenis_kelas,
        "Status Kehadiran": "Hadir",
        "Kemiripan (%)": skor,
        "Bukti Foto": nama_bukti
    }])

    df_lama = muat_rekap_presensi_aman()
    df_baru = pd.concat([df_lama, baris_baru], ignore_index=True)
    tulis_csv_aman(df_baru, CSV_PATH)
    return df_baru


def hapus_bukti_foto(nama_bukti: str):
    if not nama_bukti:
        return
    nama_bersih = os.path.basename(str(nama_bukti).strip())
    if not nama_bersih:
        return
    path_bukti = os.path.join(LOG_DIR, nama_bersih)
    if os.path.exists(path_bukti) and os.path.isfile(path_bukti):
        try:
            os.remove(path_bukti)
        except OSError:
            pass


def bersihkan_df_rekap(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=KOLOM_REKAP)

    df_clean = df.copy()

    if "Jam Presensi" not in df_clean.columns and "Jam" in df_clean.columns:
        df_clean["Jam Presensi"] = df_clean["Jam"]
    if "Nama" not in df_clean.columns and "Nama Siswa" in df_clean.columns:
        df_clean["Nama"] = df_clean["Nama Siswa"]
    if "Status Kehadiran" not in df_clean.columns and "Status" in df_clean.columns:
        df_clean["Status Kehadiran"] = df_clean["Status"]
    if "Jenis Kelas" not in df_clean.columns:
        df_clean["Jenis Kelas"] = "Reguler"

    for col in KOLOM_REKAP:
        if col not in df_clean.columns:
            df_clean[col] = ""
    df_clean = df_clean[KOLOM_REKAP]

    df_clean["Tanggal"] = df_clean["Tanggal"].astype(str).str.strip()
    df_clean["Jam Presensi"] = df_clean["Jam Presensi"].astype(str).str.strip()
    df_clean["Nama"] = df_clean["Nama"].astype(str).str.strip()
    df_clean["Jenis Kelas"] = df_clean["Jenis Kelas"].astype(str).str.strip()
    df_clean.loc[
        df_clean["Jenis Kelas"].isin(["", "nan", "None"]), "Jenis Kelas"
    ] = "Reguler"
    df_clean["Status Kehadiran"] = df_clean["Status Kehadiran"].astype(str).str.strip()

    mask_valid = (
        df_clean["Tanggal"].notna()
        & (df_clean["Tanggal"] != "")
        & (df_clean["Tanggal"].str.lower() != "nan")
        & df_clean["Nama"].notna()
        & (df_clean["Nama"] != "")
        & (df_clean["Nama"].str.lower() != "nan")
    )
    return df_clean[mask_valid].reset_index(drop=True)


def bersihkan_df_keuangan(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=KOLOM_KEUANGAN_SIMPAN)
    df_c = df.copy()
    for col in KOLOM_KEUANGAN_SIMPAN:
        if col not in df_c.columns:
            df_c[col] = ""
    df_c = df_c[KOLOM_KEUANGAN_SIMPAN]
    df_c["Nama Anak"] = df_c["Nama Anak"].astype(str).str.strip()
    df_c["Tanggal"] = df_c["Tanggal"].astype(str).str.strip()
    df_c["Bukti Pembayaran"] = df_c["Bukti Pembayaran"].astype(str).str.strip()
    mask_ok = (
        df_c["Nama Anak"].notna()
        & (df_c["Nama Anak"] != "")
        & (df_c["Nama Anak"].str.lower() != "nan")
        & df_c["Bukti Pembayaran"].notna()
        & (df_c["Bukti Pembayaran"] != "")
        & (df_c["Bukti Pembayaran"].str.lower() != "nan")
    )
    return df_c[mask_ok].reset_index(drop=True)


def ambil_kunci_sudah_bayar(df_keu: pd.DataFrame, filter_bulan: str = "Semua Periode") -> dict:
    """Mengembalikan mapping {nama_kunci: tanggal_bayar_terbaru} berdasarkan data Bukti Pembayaran."""
    df_ok = bersihkan_df_keuangan(df_keu)
    if df_ok.empty:
        return {}

    if filter_bulan != "Semua Periode":
        df_ok = df_ok[df_ok["Tanggal"].str.startswith(filter_bulan)]

    sudah_bayar = {}
    for _, row in df_ok.iterrows():
        kunci = normalisasi_nama_kunci(row["Nama Anak"])
        tgl_b = str(row["Tanggal"]).strip()
        if kunci:
            sudah_bayar[kunci] = tgl_b
    return sudah_bayar


def teks_aman_pdf(teks: str) -> str:
    s = str(teks if teks is not None else "-")
    s = s.replace("\u2014", "-").replace("\u2013", "-").replace("\u2022", "-")
    return s.encode("latin-1", errors="replace").decode("latin-1")


def siapkan_gambar_ttd_bersih(path_ttd: str, tmp_dir: str):
    if not path_ttd or not os.path.exists(path_ttd):
        return None
    try:
        pil_img = Image.open(path_ttd).convert("RGBA")
        arr = np.array(pil_img)
        rgb = arr[:, :, :3]
        if arr.shape[2] == 4:
            alpha = arr[:, :, 3]
            non_kosong = (alpha > 20) & (~((rgb[:, :, 0] > 242) & (rgb[:, :, 1] > 242) & (rgb[:, :, 2] > 242)))
        else:
            non_kosong = ~((rgb[:, :, 0] > 242) & (rgb[:, :, 1] > 242) & (rgb[:, :, 2] > 242))

        coords = np.argwhere(non_kosong)
        if coords.size > 0:
            y0, x0 = coords.min(axis=0)
            y1, x1 = coords.max(axis=0) + 1
            pad = 8
            y0 = max(0, int(y0) - pad)
            x0 = max(0, int(x0) - pad)
            y1 = min(pil_img.height, int(y1) + pad)
            x1 = min(pil_img.width, int(x1) + pad)
            pil_img = pil_img.crop((x0, y0, x1, y1))

        kanvas = Image.new("RGB", pil_img.size, (255, 255, 255))
        if pil_img.mode == "RGBA":
            kanvas.paste(pil_img, mask=pil_img.split()[3])
        else:
            kanvas.paste(pil_img.convert("RGB"))

        out_path = os.path.join(tmp_dir, "ttd_raport_bersih.jpg")
        kanvas.save(out_path, format="JPEG", quality=92)
        return out_path
    except Exception:
        return path_ttd


class ERaportPDF(FPDF):
    def __init__(self, logo_path: str = "", *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.logo_path = logo_path

    def header(self):
        w_eff = self.w - self.l_margin - self.r_margin
        top_y = 10.0
        box_h = 20.0

        self.set_xy(self.l_margin, top_y)
        self.set_fill_color(20, 52, 108)
        self.set_draw_color(20, 52, 108)
        self.rect(self.l_margin, top_y, w_eff, box_h, style="F")

        self.set_fill_color(218, 165, 32)
        self.rect(self.l_margin, top_y + box_h, w_eff, 1.5, style="F")

        x_teks = self.l_margin + 4.0
        w_teks = w_eff - 8.0

        if self.logo_path and os.path.exists(self.logo_path):
            try:
                logo_size = 15.0
                logo_y = top_y + (box_h - logo_size) / 2.0
                self.set_fill_color(255, 255, 255)
                self.rect(self.l_margin + 2.5, logo_y - 0.5, logo_size + 1.0, logo_size + 1.0, style="F")
                self.image(self.logo_path, x=self.l_margin + 3.0, y=logo_y, w=logo_size, h=logo_size)
                x_teks = self.l_margin + logo_size + 7.0
                w_teks = w_eff - (logo_size + 9.0)
            except Exception:
                pass

        self.set_xy(x_teks, top_y + 3.0)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 13.5)
        self.cell(w_teks, 6.5, teks_aman_pdf("PRATAMA COURSE - E-RAPORT BULANAN"), border=0, align="L")

        self.set_xy(x_teks, top_y + 10.5)
        self.set_text_color(226, 236, 252)
        self.set_font("Helvetica", "", 8.8)
        self.cell(w_teks, 5.5, teks_aman_pdf("Laporan Penilaian & Perkembangan Belajar Siswa"), border=0, align="L")

        self.set_text_color(30, 30, 30)
        self.set_y(top_y + box_h + 4.5)

    def footer(self):
        self.set_y(-11)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(115, 125, 140)
        self.cell(
            0,
            6,
            teks_aman_pdf(f"Pratama Course - Terbanggi Besar | Halaman {self.page_no()}"),
            align="C"
        )


def buat_file_pdf_per_jenis_kelas(df: pd.DataFrame) -> bytes:
    df_aman = bersihkan_df_rekap(df)
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)

    daftar_kelas = list(JENIS_KELAS_OPSI)
    for kls in df_aman["Jenis Kelas"].unique():
        if kls and kls not in daftar_kelas:
            daftar_kelas.append(kls)

    lebar_kolom = [62, 34, 46, 44]

    for kls in daftar_kelas:
        pdf.add_page()

        pdf.set_font("Helvetica", "B", 14)
        pdf.cell(0, 8, teks_aman_pdf(f"Rekap Presensi Pratama Course - {kls}"), ln=True)

        pdf.set_font("Helvetica", "", 9)
        pdf.cell(0, 6, teks_aman_pdf(f"Dicetak (WIB): {waktu_wib_sekarang().strftime('%Y-%m-%d %H:%M:%S')}"), ln=True)
        pdf.ln(3)

        sub_df = df_aman[df_aman["Jenis Kelas"] == kls][KOLOM_PDF_PRESENSI].copy()

        pdf.set_fill_color(30, 64, 120)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 9)
        for col_name, w_col in zip(KOLOM_PDF_PRESENSI, lebar_kolom):
            pdf.cell(w_col, 8, teks_aman_pdf(col_name), border=1, align="C", fill=True)
        pdf.ln()

        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Helvetica", "", 9)
        if sub_df.empty:
            pdf.cell(sum(lebar_kolom), 8, teks_aman_pdf("Belum ada data presensi untuk jenis kelas ini."), border=1, align="C")
            pdf.ln()
        else:
            for _, row in sub_df.iloc[::-1].iterrows():
                vals = [
                    teks_aman_pdf(row["Nama"])[:34],
                    teks_aman_pdf(row["Jam Presensi"]),
                    teks_aman_pdf(row["Jenis Kelas"]),
                    teks_aman_pdf(row["Status Kehadiran"]),
                ]
                for val, w_col in zip(vals, lebar_kolom):
                    pdf.cell(w_col, 7.5, val, border=1, align="L")
                pdf.ln()

    out = pdf.output()
    if isinstance(out, (bytes, bytearray)):
        return bytes(out)
    return str(out).encode("latin-1", errors="replace")


def buat_pdf_keuangan(df_keu: pd.DataFrame, cfg: dict) -> bytes:
    df_aman = bersihkan_df_keuangan(df_keu)
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 8, teks_aman_pdf("Laporan Keuangan - Pratama Course"), ln=True)

    pdf.set_font("Helvetica", "", 9)
    pdf.cell(
        0,
        6,
        teks_aman_pdf(
            f"Rekening: {cfg.get('bank', 'BRI')} {cfg.get('no_rekening', '5596 0101 3629 502')} "
            f"a.n. {cfg.get('atas_nama', 'Amalia Rahmawati')} | Dicetak: {waktu_wib_sekarang().strftime('%Y-%m-%d %H:%M:%S')} WIB"
        ),
        ln=True
    )
    pdf.ln(3)

    lebar_kolom = [56, 94, 36]

    pdf.set_fill_color(30, 64, 120)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9)
    for col_name, w_col in zip(KOLOM_KEUANGAN_INTI, lebar_kolom):
        pdf.cell(w_col, 8, teks_aman_pdf(col_name), border=1, align="C", fill=True)
    pdf.ln()

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "", 9)
    if df_aman.empty:
        pdf.cell(sum(lebar_kolom), 8, teks_aman_pdf("Belum ada data pembayaran."), border=1, align="C")
        pdf.ln()
    else:
        for _, row in df_aman.iloc[::-1].iterrows():
            nama_f = str(row["Bukti Pembayaran"]).strip()
            p_bukti = os.path.join(BUKTI_BAYAR_DIR, os.path.basename(nama_f))
            ada_gambar = (
                bool(nama_f)
                and os.path.exists(p_bukti)
                and os.path.splitext(p_bukti)[1].lower() in (".jpg", ".jpeg", ".png", ".webp")
            )

            vals = [
                teks_aman_pdf(row["Nama Anak"])[:30],
                teks_aman_pdf(nama_f)[:52] if nama_f else "-",
                teks_aman_pdf(row["Tanggal"]),
            ]
            for val, w_col in zip(vals, lebar_kolom):
                pdf.cell(w_col, 7.5, val, border=1, align="L")
            pdf.ln()

            if ada_gambar:
                try:
                    if pdf.get_y() > 235:
                        pdf.add_page()
                    pdf.image(p_bukti, x=16, y=pdf.get_y() + 1.5, h=28)
                    pdf.ln(31)
                except Exception:
                    pass

    out = pdf.output()
    if isinstance(out, (bytes, bytearray)):
        return bytes(out)
    return str(out).encode("latin-1", errors="replace")


def buat_excel_keuangan(df_keu: pd.DataFrame) -> bytes:
    df_aman = bersihkan_df_keuangan(df_keu)
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        if df_aman.empty:
            kosong = pd.DataFrame(columns=KOLOM_KEUANGAN_INTI)
            kosong.to_excel(writer, index=False, sheet_name="Keuangan")
        else:
            df_tampil = df_aman[KOLOM_KEUANGAN_INTI].iloc[::-1].reset_index(drop=True)
            df_tampil.to_excel(writer, index=False, sheet_name="Keuangan")
            ws = writer.sheets.get("Keuangan")
            if ws is not None:
                ws.column_dimensions["A"].width = 28
                ws.column_dimensions["B"].width = 42
                ws.column_dimensions["C"].width = 18

                for idx_r, (_, row) in enumerate(df_tampil.iterrows(), start=2):
                    nama_f = str(row["Bukti Pembayaran"]).strip()
                    p_bukti = os.path.join(BUKTI_BAYAR_DIR, os.path.basename(nama_f))
                    if nama_f and os.path.exists(p_bukti) and os.path.splitext(p_bukti)[1].lower() in (".jpg", ".jpeg", ".png"):
                        try:
                            ws.row_dimensions[idx_r].height = 68
                            img_xl = XLImage(p_bukti)
                            img_xl.height = 80
                            img_xl.width = 80
                            ws.add_image(img_xl, f"D{idx_r}")
                        except Exception:
                            pass

    return output.getvalue()
def buat_excel_daftar_siswa(data_list: list) -> bytes:
    """Membuat file Excel daftar siswa dari pendaftaran_siswa_baru.json."""
    rows = []
    for idx, item in enumerate(data_list, start=1):
        if not isinstance(item, dict):
            continue
        rows.append({
            "No": idx,
            "Nama Lengkap": item.get("nama_lengkap", "-"),
            "Kelas": item.get("kelas", "-"),
            "Program Belajar": item.get("program_belajar", "-"),
            "Nama Orang Tua": item.get("nama_orang_tua", "-"),
            "No. WhatsApp": item.get("no_wa", "-"),
            "Tanggal Masuk": item.get("tanggal_masuk", "-"),
            "Alamat": item.get("alamat", "-"),
            "Status": item.get("status", "Menunggu Verifikasi"),
            "Waktu Daftar (WIB)": item.get("waktu_daftar_wib", "-"),
        })

    df_siswa = pd.DataFrame(rows) if rows else pd.DataFrame(
        columns=[
            "No", "Nama Lengkap", "Kelas", "Program Belajar", "Nama Orang Tua",
            "No. WhatsApp", "Tanggal Masuk", "Alamat", "Status", "Waktu Daftar (WIB)"
        ]
    )

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_siswa.to_excel(writer, index=False, sheet_name="Daftar Siswa")
        ws = writer.sheets.get("Daftar Siswa")
        if ws is not None:
            lebar_kolom = {
                "A": 5, "B": 26, "C": 14, "D": 24, "E": 22,
                "F": 18, "G": 15, "H": 34, "I": 20, "J": 20
            }
            for col_letter, width in lebar_kolom.items():
                ws.column_dimensions[col_letter].width = width
    return output.getvalue()


def buat_pdf_daftar_siswa(data_list: list) -> bytes:
    """Membuat file PDF daftar siswa (landscape A4) dari pendaftaran_siswa_baru.json."""
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 8, teks_aman_pdf("Daftar Siswa - Pratama Course"), ln=True)
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(
        0,
        6,
        teks_aman_pdf(
            f"Sumber: Pendaftaran Siswa Baru | Dicetak (WIB): {waktu_wib_sekarang().strftime('%Y-%m-%d %H:%M:%S')}"
        ),
        ln=True
    )
    pdf.ln(3)

    kolom = ["No", "Nama Lengkap", "Kelas", "Program Belajar", "Nama Orang Tua", "No. WA", "Tgl Masuk", "Alamat", "Status"]
    lebar = [10, 42, 22, 38, 34, 28, 22, 48, 32]

    pdf.set_fill_color(30, 64, 120)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8.2)
    for nama_k, w_k in zip(kolom, lebar):
        pdf.cell(w_k, 8, teks_aman_pdf(nama_k), border=1, align="C", fill=True)
    pdf.ln()

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "", 7.8)
    if not data_list:
        pdf.cell(sum(lebar), 8, teks_aman_pdf("Belum ada data pendaftaran siswa."), border=1, align="C")
        pdf.ln()
    else:
        for idx, item in enumerate(data_list, start=1):
            if not isinstance(item, dict):
                continue
            vals = [
                str(idx),
                teks_aman_pdf(item.get("nama_lengkap", "-"))[:26],
                teks_aman_pdf(item.get("kelas", "-"))[:14],
                teks_aman_pdf(item.get("program_belajar", "-"))[:24],
                teks_aman_pdf(item.get("nama_orang_tua", "-"))[:21],
                teks_aman_pdf(item.get("no_wa", "-"))[:17],
                teks_aman_pdf(item.get("tanggal_masuk", "-"))[:12],
                teks_aman_pdf(item.get("alamat", "-"))[:30],
                teks_aman_pdf(item.get("status", "Menunggu Verifikasi"))[:18],
            ]
            for val, w_k in zip(vals, lebar):
                pdf.cell(w_k, 7.2, val, border=1, align="L")
            pdf.ln()

    out = pdf.output()
    if isinstance(out, (bytes, bytearray)):
        return bytes(out)
    return str(out).encode("latin-1", errors="replace")
        st.subheader("Download Daftar Siswa (Pendaftaran Siswa Baru)")
        semua_pendaftar = muat_pendaftaran_siswa()
        if not semua_pendaftar:
            st.info("Belum ada data di formulir Daftar Menjadi Siswa Pratama Course.")
        else:
            filter_status_dl = st.selectbox(
                "Filter Status Pendaftaran",
                options=["Semua Status", "Disetujui", "Menunggu Verifikasi", "Ditolak"],
                index=0,
                key="filter_status_dl_siswa"
            )
            if filter_status_dl == "Semua Status":
                data_dl_siswa = semua_pendaftar
            else:
                data_dl_siswa = [
                    r for r in semua_pendaftar
                    if isinstance(r, dict) and r.get("status", "Menunggu Verifikasi") == filter_status_dl
                ]

            st.caption(f"Total data siap diunduh: **{len(data_dl_siswa)} siswa**")
            tgl_dl_s = waktu_wib_sekarang().strftime("%Y-%m-%d")

            col_dl_s1, col_dl_s2 = st.columns(2)
            with col_dl_s1:
                excel_siswa_bytes = buat_excel_daftar_siswa(data_dl_siswa)
                st.download_button(
                    label="Download Daftar Siswa (.xlsx)",
                    data=excel_siswa_bytes,
                    file_name=f"Daftar_Siswa_Pratama_Course_{tgl_dl_s}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="secondary",
                    width="stretch",
                    key="btn_dl_daftar_siswa_xlsx"
                )
            with col_dl_s2:
                pdf_siswa_bytes = buat_pdf_daftar_siswa(data_dl_siswa)
                st.download_button(
                    label="Download Daftar Siswa (.pdf)",
                    data=pdf_siswa_bytes,
                    file_name=f"Daftar_Siswa_Pratama_Course_{tgl_dl_s}.pdf",
                    mime="application/pdf",
                    type="primary",
                    width="stretch",
                    key="btn_dl_daftar_siswa_pdf"
                )
        st.divider()


def buat_pdf_e_raport(raport: dict) -> bytes:
    with tempfile.TemporaryDirectory() as tmp_dir:
        ttd_bersih = siapkan_gambar_ttd_bersih(TTD_PATH, tmp_dir)

        pdf = ERaportPDF(logo_path=LOGO_PATH, orientation="P", unit="mm", format="A4")
        pdf.set_margins(left=14, top=12, right=14)
        pdf.set_auto_page_break(auto=True, margin=13)
        pdf.add_page()

        w_eff = max(80.0, float(pdf.w - pdf.l_margin - pdf.r_margin))

        def banner_bagian(judul_bagian: str):
            pdf.set_x(pdf.l_margin)
            pdf.ln(1.8)
            pdf.set_x(pdf.l_margin)
            pdf.set_fill_color(28, 66, 128)
            pdf.set_text_color(255, 255, 255)
            pdf.set_font("Helvetica", "B", 9.2)
            pdf.cell(w_eff, 6.4, teks_aman_pdf(f"  {judul_bagian}"), ln=True, align="L", fill=True)

            pdf.set_x(pdf.l_margin)
            pdf.set_fill_color(218, 165, 32)
            pdf.cell(w_eff, 0.7, "", ln=True, fill=True)

            pdf.set_text_color(25, 25, 25)
            pdf.set_x(pdf.l_margin)
            pdf.ln(1.5)

        def baris_label_nilai(label: str, nilai: str):
            pdf.set_x(pdf.l_margin)
            pdf.set_font("Helvetica", "B", 8.8)
            pdf.set_text_color(28, 56, 104)
            pdf.cell(w_eff, 4.6, teks_aman_pdf(label), ln=True)

            pdf.set_x(pdf.l_margin)
            pdf.set_font("Helvetica", "", 8.8)
            pdf.set_text_color(30, 30, 30)
            bersih = teks_aman_pdf(nilai if str(nilai or "").strip() else "-")
            pdf.multi_cell(w_eff, 4.4, bersih)
            pdf.set_x(pdf.l_margin)
            pdf.ln(1.2)

        banner_bagian("Bagian A - IDENTITAS")
        identitas_rows = [
            ("Nama Lengkap", raport.get("nama_lengkap", "-")),
            ("Tanggal", raport.get("tanggal", "-")),
            ("Program Belajar", raport.get("program_belajar", "-")),
            ("Nama Tutor yang Mengisi", raport.get("nama_tutor", "-")),
        ]
        w_lbl = 54.0
        w_val = w_eff - w_lbl
        pdf.set_draw_color(205, 215, 232)
        for idx_i, (lbl, val) in enumerate(identitas_rows):
            bg_val = (249, 251, 255) if idx_i % 2 == 0 else (255, 255, 255)
            pdf.set_x(pdf.l_margin)
            pdf.set_font("Helvetica", "B", 8.6)
            pdf.set_fill_color(236, 242, 251)
            pdf.set_text_color(25, 45, 80)
            pdf.cell(w_lbl, 6.0, teks_aman_pdf(f" {lbl}"), border=1, align="L", fill=True)

            pdf.set_font("Helvetica", "", 8.6)
            pdf.set_fill_color(*bg_val)
            pdf.set_text_color(25, 25, 25)
            pdf.cell(w_val, 6.0, teks_aman_pdf(f" {val}")[:75], border=1, ln=True, align="L", fill=True)
        pdf.set_x(pdf.l_margin)
        pdf.ln(1.2)

        banner_bagian("Bagian B - LAPORAN UTAMA")
        baris_label_nilai("Kehadiran Bulan Ini", raport.get("kehadiran_bulan_ini", "-"))

        dikuasai_list = raport.get("materi_dikuasai_list", [])
        bimbingan_list = raport.get("materi_bimbingan_list", [])
        teks_dikuasai = "\n".join(f"- {m}" for m in dikuasai_list) if dikuasai_list else (raport.get("materi_dikuasai") or "-")
        teks_bimbingan = "\n".join(f"- {m}" for m in bimbingan_list) if bimbingan_list else (raport.get("materi_bimbingan") or "-")

        baris_label_nilai("Materi yang sudah dikuasai", teks_dikuasai)
        baris_label_nilai("Materi yang masih perlu bimbingan", teks_bimbingan)
        baris_label_nilai("Sikap dan Perilaku", raport.get("sikap_perilaku", "-"))

        banner_bagian("Bagian C - BAKAT/POTENSI & PESAN")
        baris_label_nilai("Pemahaman karakter anak", raport.get("pemahaman_karakter", "-"))
        baris_label_nilai("Bakat/Potensi yang terlihat", raport.get("bakat_potensi", "-"))
        baris_label_nilai("Catatan Kendala Anak", raport.get("catatan_kendala", "-"))
        baris_label_nilai("Saran untuk Orang Tua", raport.get("saran_orang_tua", "-"))

        banner_bagian("Bagian D - PENILAIAN NUMERIK")
        pdf.set_x(pdf.l_margin)
        pdf.set_font("Helvetica", "I", 8.0)
        pdf.set_text_color(75, 85, 100)
        pdf.multi_cell(
            w_eff,
            4.2,
            teks_aman_pdf("Skala: 1 = Belum Faham | 2 = Belum Bisa | 3 = Bisa | 4 = Sangat Bisa")
        )
        pdf.set_x(pdf.l_margin)
        pdf.ln(1.2)

        w_mapel = w_eff - 56.0
        w_skor = 56.0
        pdf.set_draw_color(205, 215, 232)
        pdf.set_x(pdf.l_margin)
        pdf.set_fill_color(222, 232, 248)
        pdf.set_text_color(20, 38, 70)
        pdf.set_font("Helvetica", "B", 8.5)
        pdf.cell(w_mapel, 6.0, teks_aman_pdf(" Mata Pelajaran / Aspek"), border=1, align="L", fill=True)
        pdf.cell(w_skor, 6.0, teks_aman_pdf("Penilaian"), border=1, ln=True, align="C", fill=True)

        numerik = raport.get("penilaian_numerik", {})
        for idx_m, mapel_label in enumerate([
            "Matematika",
            "Bahasa Indonesia",
            "Bahasa Inggris",
            "Ilmu Pengetahuan Alam (IPA)",
        ]):
            skor_m = int(numerik.get(mapel_label, 3))
            ket_m = SKALA_NILAI_NUMERIK.get(skor_m, str(skor_m))
            bg_m = (250, 252, 255) if idx_m % 2 == 0 else (255, 255, 255)

            pdf.set_x(pdf.l_margin)
            pdf.set_font("Helvetica", "", 8.5)
            pdf.set_fill_color(*bg_m)
            pdf.set_text_color(25, 25, 25)
            pdf.cell(w_mapel, 6.0, teks_aman_pdf(f" {mapel_label}"), border=1, align="L", fill=True)

            pdf.set_font("Helvetica", "B", 8.5)
            pdf.cell(w_skor, 6.0, teks_aman_pdf(ket_m), border=1, ln=True, align="C", fill=True)

        pdf.set_x(pdf.l_margin)
        pdf.ln(1.5)
        pdf.set_x(pdf.l_margin)
        pdf.set_fill_color(230, 244, 236)
        pdf.set_draw_color(120, 175, 140)
        pdf.set_text_color(20, 74, 42)
        pdf.set_font("Helvetica", "B", 9.2)
        predikat_teks = teks_aman_pdf(f" Nilai/Predikat Bulan Ini: {raport.get('predikat_bulan_ini', '-')}")
        pdf.cell(w_eff, 7.0, predikat_teks, border=1, ln=True, align="L", fill=True)
        pdf.ln(3.0)

        tgl_ttd_indo = format_tanggal_indonesia(raport.get("tanggal", ""))
        w_ttd_box = 84.0
        x_ttd = pdf.l_margin + w_eff - w_ttd_box

        if pdf.get_y() + 32.0 > (pdf.h - pdf.b_margin):
            pdf.add_page()

        y_ttd = pdf.get_y()
        pdf.set_text_color(25, 35, 50)

        pdf.set_xy(x_ttd, y_ttd)
        pdf.set_font("Helvetica", "", 8.8)
        pdf.cell(w_ttd_box, 4.6, teks_aman_pdf(f"Terbanggi Besar, {tgl_ttd_indo}"), border=0, align="C")

        pdf.set_xy(x_ttd, y_ttd + 4.6)
        pdf.set_font("Helvetica", "", 8.6)
        pdf.cell(w_ttd_box, 4.5, teks_aman_pdf("Tanda tangan"), border=0, align="C")

        y_img_ttd = y_ttd + 9.4
        if ttd_bersih and os.path.exists(ttd_bersih):
            try:
                pdf.image(ttd_bersih, x=x_ttd + 19.0, y=y_img_ttd, w=46.0, h=13.0)
            except Exception:
                pass

        y_nama_ttd = y_img_ttd + 13.8
        pdf.set_xy(x_ttd, y_nama_ttd)
        pdf.set_font("Helvetica", "BU", 9.0)
        pdf.cell(w_ttd_box, 5.0, teks_aman_pdf("Adi Putra Pratama, A. P. Par"), border=0, align="C")

        out = pdf.output()
        if isinstance(out, (bytes, bytearray)):
            return bytes(out)
        return str(out).encode("latin-1", errors="replace")


def muat_df_keuangan_aman() -> pd.DataFrame:
    if os.path.exists(KEUANGAN_CSV_PATH):
        try:
            df_keu_raw = pd.read_csv(KEUANGAN_CSV_PATH, dtype=str)
            return bersihkan_df_keuangan(df_keu_raw)
        except Exception:
            return pd.DataFrame(columns=KOLOM_KEUANGAN_SIMPAN)
    df_empty = pd.DataFrame(columns=KOLOM_KEUANGAN_SIMPAN)
    df_empty.to_csv(KEUANGAN_CSV_PATH, index=False)
    return df_empty


@st.dialog("Pendaftaran Berhasil Dikirim")
def tampilkan_popup_selamat_bergabung(info_sukses: dict):
    st.success(f"Terima kasih, **{info_sukses['nama_lengkap']}**! Pendaftaran Anda telah diterima.")
    st.write(f"**Nama Lengkap:** {info_sukses['nama_lengkap']}")
    st.write(f"**Kelas:** {info_sukses['kelas']} | **Program Belajar:** {info_sukses['program_belajar']}")
    st.write(f"**Nama Orang Tua:** {info_sukses['nama_orang_tua']} | **Nomor WhatsApp:** `{info_sukses['no_wa']}`")
    st.write(f"**Tanggal Masuk:** {info_sukses['tanggal_masuk']} | **Alamat:** {info_sukses['alamat']}")
    st.write(f"**Bukti Pembayaran & Administrasi:** `{info_sukses['bukti_pembayaran']}`")
    st.warning(
        "**Status: Menunggu Verifikasi Administrator**\n\n"
        "Data dan bukti pembayaran Anda sedang diperiksa. Setelah disetujui oleh Administrator, "
        "Anda akan terdaftar secara resmi di Pratama Course dan dapat login sebagai **Siswa**."
    )
    if st.button("Tutup", type="primary", width="stretch", key="btn_tutup_popup_daftar"):
        st.rerun()


def render_bagian_bukti_pembayaran(
    df_keuangan: pd.DataFrame,
    daftar_nama_tagihan: list,
    db_daftar_diri: dict,
    kontak_by_key: dict,
    cfg_keu: dict,
    now_wib: datetime,
    allow_delete: bool = True
) -> pd.DataFrame:
    st.subheader("Bukti Pembayaran Orang Tua")

    if not daftar_nama_tagihan:
        st.warning("Belum ada nama siswa (non-Tutor) di database **Daftar Diri**. Silakan daftarkan di menu **Daftar Diri** terlebih dahulu.")
    else:
        anak_pilih_byr = st.selectbox(
            "Nama Anak (Database Daftar Diri)",
            options=daftar_nama_tagihan,
            key="pilih_anak_bayar"
        )
        info_anak_byr = db_daftar_diri.get(anak_pilih_byr, {})
        kls_anak_byr = info_anak_byr.get("jenis_kelas", "Reguler")
        nom_default, desk_tagihan_byr = info_tagihan_kelas(kls_anak_byr, cfg_keu)
        no_wa_byr = kontak_by_key.get(normalisasi_nama_kunci(anak_pilih_byr), {}).get("no_wa", "-")

        st.caption(
            f"Kelas: **{kls_anak_byr}** • Tagihan: **{desk_tagihan_byr}** • "
            f"Transfer: **{cfg_keu['bank']} {cfg_keu['no_rekening']} a.n. {cfg_keu['atas_nama']}**"
        )

        file_bukti = st.file_uploader(
            "Unggah Bukti Pembayaran",
            type=["jpg", "jpeg", "png", "webp", "pdf"],
            key="uploader_bukti_bayar"
        )
        if file_bukti is not None and os.path.splitext(file_bukti.name)[1].lower() in (".jpg", ".jpeg", ".png", ".webp"):
            st.image(file_bukti.getvalue(), caption="Pratonton Bukti Pembayaran", width=240)

        if st.button("Simpan Bukti Pembayaran", type="primary", key="btn_simpan_bayar"):
            if file_bukti is None:
                st.error("Unggah bukti pembayaran terlebih dahulu.")
            else:
                ext_asli = os.path.splitext(file_bukti.name)[1].lower()
                if ext_asli not in (".jpg", ".jpeg", ".png", ".webp", ".pdf"):
                    ext_asli = ".jpg"
                nama_aman = "".join(
                    c if c.isalnum() or c in (" ", "_", "-") else "_" for c in anak_pilih_byr
                ).strip().replace(" ", "_")
                stamp_b = now_wib.strftime("%Y%m%d_%H%M%S")
                nama_file_bukti = f"bukti_{nama_aman}_{stamp_b}{ext_asli}"
                path_file_bukti = os.path.join(BUKTI_BAYAR_DIR, nama_file_bukti)

                with open(path_file_bukti, "wb") as f:
                    f.write(file_bukti.getvalue())
                gdrive_upload_file(path_file_bukti)

                baris_bayar = pd.DataFrame([{
                    "Nama Anak": anak_pilih_byr,
                    "Bukti Pembayaran": nama_file_bukti,
                    "Tanggal": now_wib.strftime("%Y-%m-%d"),
                    "Jenis Kelas": kls_anak_byr,
                    "No WA Orang Tua": no_wa_byr,
                    "Nominal (Rp)": format_rupiah(int(nom_default)),
                    "Catatan": ""
                }])
                df_keuangan = pd.concat([df_keuangan, baris_bayar], ignore_index=True)
                df_keuangan = bersihkan_df_keuangan(df_keuangan)
                df_keuangan.to_csv(KEUANGAN_CSV_PATH, index=False)
                gdrive_upload_file(KEUANGAN_CSV_PATH)
                st.success(
                    f"Bukti pembayaran **{anak_pilih_byr}** ({now_wib.strftime('%Y-%m-%d')}) berhasil disimpan."
                )
                st.rerun()

    st.divider()
    st.subheader("Rekap Bukti Pembayaran")
    if df_keuangan.empty:
        st.info("Belum ada data bukti pembayaran.")
    else:
        st.dataframe(
            df_keuangan[KOLOM_KEUANGAN_INTI].iloc[::-1].reset_index(drop=True),
            width="stretch",
            hide_index=True
        )

        with st.expander("Pratonton Bukti Pembayaran", expanded=False):
            for idx_k, row_k in df_keuangan.iloc[::-1].iterrows():
                nama_f_bukti = str(row_k.get("Bukti Pembayaran", "")).strip()
                p_bukti = os.path.join(BUKTI_BAYAR_DIR, os.path.basename(nama_f_bukti))
                with st.container(border=True):
                    if allow_delete:
                        cb1, cb2, cb3 = st.columns([1, 2.2, 0.8])
                    else:
                        cb1, cb2 = st.columns([1, 3.0])
                        cb3 = None

                    with cb1:
                        if nama_f_bukti and os.path.exists(p_bukti) and os.path.splitext(p_bukti)[1].lower() in (".jpg", ".jpeg", ".png", ".webp"):
                            st.image(p_bukti, caption=nama_f_bukti, width=150)
                        else:
                            st.caption(nama_f_bukti or "-")
                    with cb2:
                        st.markdown(f"**{row_k['Nama Anak']}** — Tanggal: **{row_k['Tanggal']}**")
                        st.caption(f"Bukti: {nama_f_bukti}")
                    if cb3 is not None:
                        with cb3:
                            if st.button("Hapus", key=f"del_keu_{idx_k}", type="secondary"):
                                if nama_f_bukti and os.path.exists(p_bukti) and os.path.isfile(p_bukti):
                                    try:
                                        os.remove(p_bukti)
                                    except OSError:
                                        pass
                                df_keuangan = df_keuangan.drop(index=idx_k).reset_index(drop=True)
                                df_keuangan.to_csv(KEUANGAN_CSV_PATH, index=False)
                                gdrive_upload_file(KEUANGAN_CSV_PATH)
                                st.success("Data bukti pembayaran dihapus.")
                                st.rerun()

    return df_keuangan


# State aplikasi & login
if "versi_db" not in st.session_state:
    st.session_state.versi_db = 0
if "last_hash" not in st.session_state:
    st.session_state.last_hash = None
if "last_result" not in st.session_state:
    st.session_state.last_result = None
if "saved_hash" not in st.session_state:
    st.session_state.saved_hash = None
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
if "user_role" not in st.session_state:
    st.session_state.user_role = None
if "user_display" not in st.session_state:
    st.session_state.user_display = ""
if "tutor_auth_hash" not in st.session_state:
    st.session_state.tutor_auth_hash = ""
if "pendaftaran_sukses" not in st.session_state:
    st.session_state.pendaftaran_sukses = None
if "buka_popup_daftar" not in st.session_state:
    st.session_state.buka_popup_daftar = False
if "gps_lat" not in st.session_state:
    st.session_state.gps_lat = None
if "gps_lon" not in st.session_state:
    st.session_state.gps_lon = None
if "gps_acc" not in st.session_state:
    st.session_state.gps_acc = None
if "area_tutor_pilihan" not in st.session_state:
    st.session_state.area_tutor_pilihan = OPSI_AREA_TUTOR[0]

q_params = st.query_params
if "gps_lat" in q_params and "gps_lon" in q_params:
    try:
        st.session_state.gps_lat = float(q_params["gps_lat"])
        st.session_state.gps_lon = float(q_params["gps_lon"])
        if "gps_acc" in q_params:
            st.session_state.gps_acc = float(q_params["gps_acc"])
    except (ValueError, TypeError):
        pass

if not st.session_state.logged_in:
    _, col_awal, _ = st.columns([0.2, 2.6, 0.2])
    with col_awal:
        with st.container(border=True):
            if os.path.exists(LOGO_PATH):
                st.image(LOGO_PATH, width=110)
            st.title("Pratama Course")

            st.markdown(
                """
                <div class="holo-welcome">
                    <p class="holo-welcome-title">Selamat Datang di Pratama Course</p>
                    <p class="holo-welcome-text">
                        Halo! Selamat datang bagi <strong>pengunjung, calon siswa, tutor, dan keluarga besar Pratama Course</strong>.
                        Platform ini mendukung pencatatan presensi kamera, pendaftaran siswa baru, pembuatan akun &amp; login tutor,
                        laporan perkembangan belajar (E-Raport), serta administrasi keuangan dengan nyaman di perangkat HP maupun desktop.
                    </p>
                </div>
                """,
                unsafe_allow_html=True,
            )

            tab_login, tab_buat_tutor, tab_daftar, tab_cek_status = st.tabs([
                "Log in",
                "Buat Akun Tutor",
                "Daftar Menjadi Siswa Pratama Course",
                "Cek Status Pendaftaran"
            ])

            with tab_login:
                st.subheader("Log in")
                role_pilih = st.selectbox(
                    "Pilih Peran",
                    options=["Siswa", "Tutor", "Administrator"],
                    key="login_role_select"
                )

                if role_pilih == "Tutor":
                    st.caption("Tutor masuk menggunakan **Nama Lengkap Tutor** dan **Password** miliknya sendiri (menentukan akses Apresiasi pribadi).")
                    nama_tutor_login = st.text_input(
                        "Nama Lengkap Tutor",
                        placeholder="Masukkan nama lengkap Tutor...",
                        key="login_tutor_nama"
                    )
                    password_tutor_login = st.text_input(
                        "Password Tutor",
                        type="password",
                        placeholder="Masukkan password Tutor...",
                        key="login_tutor_password"
                    )
                    if st.button("Masuk sebagai Tutor", type="primary", width="stretch", key="btn_masuk_tutor"):
                        ok_tutor, nama_tutor_login_res, hash_tutor_res, pesan_tutor = verifikasi_login_tutor(
                            nama_tutor_login, password_tutor_login
                        )
                        if ok_tutor:
                            st.session_state.logged_in = True
                            st.session_state.user_role = "Tutor"
                            st.session_state.user_display = nama_tutor_login_res
                            st.session_state.tutor_auth_hash = hash_tutor_res
                            st.rerun()
                        else:
                            st.error(pesan_tutor)
                else:
                    password_input = st.text_input(
                        "Password",
                        type="password",
                        placeholder="Masukkan password...",
                        key="login_password_input"
                    )

                    if st.button("Masuk", type="primary", width="stretch", key="btn_masuk_login"):
                        if password_input == PASSWORD_ROLE.get(role_pilih):
                            st.session_state.logged_in = True
                            st.session_state.user_role = role_pilih
                            st.session_state.user_display = role_pilih
                            st.session_state.tutor_auth_hash = ""
                            st.rerun()
                        else:
                            st.error("Password salah untuk peran yang dipilih.")

            with tab_buat_tutor:
                st.subheader("Buat Akun Tutor")
                st.caption(
                    "Isi **Nama Lengkap Tutor** dan **Buat Password** Anda sendiri (minimal 4 karakter). "
                    "Setelah tersimpan, gunakan nama lengkap dan password tersebut pada tab **Log in** dengan peran **Tutor**."
                )
                akun_tutor_tersimpan = muat_akun_tutor()

                with st.form("form_buat_akun_tutor", clear_on_submit=True):
                    nama_lengkap_tutor = st.text_input(
                        "Nama Lengkap Tutor",
                        placeholder="Contoh: Amalia Rahmawati"
                    )
                    c_pw1, c_pw2 = st.columns(2)
                    with c_pw1:
                        pw_tutor_baru = st.text_input(
                            "Buat Password",
                            type="password",
                            placeholder="Minimal 4 karakter..."
                        )
                    with c_pw2:
                        pw_tutor_konfirmasi = st.text_input(
                            "Ulangi Password",
                            type="password",
                            placeholder="Ketik ulang password..."
                        )

                    submit_buat_tutor = st.form_submit_button(
                        "Simpan Akun Tutor",
                        type="primary",
                        width="stretch"
                    )

                if submit_buat_tutor:
                    nama_t_bersih = " ".join(str(nama_lengkap_tutor or "").strip().split())
                    nama_t_kunci = normalisasi_nama_kunci(nama_t_bersih)

                    if not nama_t_bersih:
                        st.error("Nama Lengkap Tutor wajib diisi.")
                    elif len(pw_tutor_baru or "") < 4:
                        st.error("Password minimal 4 karakter.")
                    elif pw_tutor_baru != pw_tutor_konfirmasi:
                        st.error("Konfirmasi password tidak sama.")
                    else:
                        sudah_ada = any(
                            normalisasi_nama_kunci(rec.get("nama_lengkap", k)) == nama_t_kunci
                            for k, rec in akun_tutor_tersimpan.items()
                            if isinstance(rec, dict)
                        )
                        if sudah_ada:
                            st.error(f"Akun Tutor atas nama **{nama_t_bersih}** sudah terdaftar.")
                        else:
                            salt_baru = os.urandom(8).hex()
                            pw_hash_baru = hash_password_tutor(pw_tutor_baru, salt_baru)
                            now_t = waktu_wib_sekarang()
                            akun_tutor_tersimpan[nama_t_bersih] = {
                                "nama_lengkap": nama_t_bersih,
                                "salt": salt_baru,
                                "password_hash": pw_hash_baru,
                                "dibuat_wib": now_t.strftime("%Y-%m-%d %H:%M:%S")
                            }
                            simpan_akun_tutor(akun_tutor_tersimpan)

                            db_dd_t = muat_db_daftar_diri()
                            if nama_t_bersih not in db_dd_t:
                                db_dd_t[nama_t_bersih] = {
                                    "nama": nama_t_bersih,
                                    "jenis_kelas": "Tutor",
                                    "foto_path": ""
                                }
                                simpan_db_daftar_diri(db_dd_t)

                            st.success(
                                f"Akun Tutor untuk **{nama_t_bersih}** berhasil dibuat! "
                                "Silakan buka tab **Log in**, pilih **Tutor**, lalu masuk memakai nama lengkap dan password Anda."
                            )

                if akun_tutor_tersimpan:
                    daftar_nama_t = [
                        str(rec.get("nama_lengkap", k)).strip()
                        for k, rec in akun_tutor_tersimpan.items()
                        if isinstance(rec, dict)
                    ]
                    if daftar_nama_t:
                        st.caption(f"Akun Tutor terdaftar: {', '.join(f'**{nm}**' for nm in daftar_nama_t)}")

            with tab_daftar:
                st.subheader("Daftar Menjadi Siswa Pratama Course")
                cfg_awal = muat_cfg_keuangan()
                st.caption(
                    f"Rekening Pembayaran & Administrasi: **{cfg_awal['bank']} {cfg_awal['no_rekening']} "
                    f"a.n. {cfg_awal['atas_nama']}**"
                )

                now_wib_awal = waktu_wib_sekarang()

                with st.form("form_daftar_siswa_baru", clear_on_submit=False):
                    nama_lengkap_baru = st.text_input("Nama Lengkap", placeholder="Contoh: Ahmad Pratama")

                    c_kls, c_prg = st.columns(2)
                    with c_kls:
                        kelas_baru = st.selectbox("Kelas", options=KELAS_PENDAFTARAN_OPSI, index=0)
                    with c_prg:
                        program_baru = st.selectbox("Program Belajar", options=PROGRAM_BELAJAR_OPSI, index=0)

                    c_ortu, c_wa = st.columns(2)
                    with c_ortu:
                        nama_ortu_baru = st.text_input("Nama Orang Tua", placeholder="Contoh: Budi Santoso")
                    with c_wa:
                        no_wa_baru = st.text_input(
                            "Nomor Whatsapp",
                            placeholder="Contoh: 081234567890 (terhubung langsung ke database keuangan)"
                        )

                    c_tgl, c_almt = st.columns([0.85, 1.15])
                    with c_tgl:
                        tanggal_masuk_baru = st.date_input("Tanggal Masuk", value=now_wib_awal.date())
                    with c_almt:
                        alamat_baru = st.text_input("Alamat", placeholder="Masukkan alamat lengkap...")

                    bukti_adm_baru = st.file_uploader(
                        "Bukti Pembayaran dan Administrasi",
                        type=["jpg", "jpeg", "png", "webp", "pdf"],
                        key="uploader_bukti_daftar_siswa"
                    )

                    submit_daftar = st.form_submit_button(
                        "Kirim Pendaftaran Siswa",
                        type="primary",
                        width="stretch"
                    )

                if submit_daftar:
                    nama_bersih = " ".join(str(nama_lengkap_baru or "").strip().split())
                    ortu_bersih = " ".join(str(nama_ortu_baru or "").strip().split())
                    wa_bersih = format_wa_internasional(no_wa_baru)
                    alamat_bersih = " ".join(str(alamat_baru or "").strip().split())

                    if not nama_bersih:
                        st.error("Nama Lengkap wajib diisi.")
                    elif not ortu_bersih:
                        st.error("Nama Orang Tua wajib diisi.")
                    elif len(wa_bersih) < 10:
                        st.error("Nomor Whatsapp wajib diisi dengan nomor yang valid.")
                    elif not alamat_bersih:
                        st.error("Alamat wajib diisi.")
                    elif bukti_adm_baru is None:
                        st.error("Bukti Pembayaran dan Administrasi wajib diunggah.")
                    else:
                        stamp_reg = now_wib_awal.strftime("%Y%m%d_%H%M%S")
                        nama_aman = "".join(
                            c if c.isalnum() or c in (" ", "_", "-") else "_" for c in nama_bersih
                        ).strip().replace(" ", "_")

                        ext_bukti = os.path.splitext(bukti_adm_baru.name)[1].lower()
                        if ext_bukti not in (".jpg", ".jpeg", ".png", ".webp", ".pdf"):
                            ext_bukti = ".jpg"
                        nama_file_bukti = f"bukti_adm_{nama_aman}_{stamp_reg}{ext_bukti}"
                        path_file_bukti = os.path.join(BUKTI_BAYAR_DIR, nama_file_bukti)
                        with open(path_file_bukti, "wb") as f:
                            f.write(bukti_adm_baru.getvalue())
                        gdrive_upload_file(path_file_bukti)

                        tgl_masuk_str = tanggal_masuk_baru.strftime("%Y-%m-%d")
                        riwayat_daftar = muat_pendaftaran_siswa()
                        riwayat_daftar.append({
                            "id": now_wib_awal.strftime("%Y%m%d%H%M%S%f"),
                            "nama_lengkap": nama_bersih,
                            "kelas": kelas_baru,
                            "program_belajar": program_baru,
                            "nama_orang_tua": ortu_bersih,
                            "no_wa": wa_bersih,
                            "tanggal_masuk": tgl_masuk_str,
                            "alamat": alamat_bersih,
                            "bukti_pembayaran": nama_file_bukti,
                            "status": "Menunggu Verifikasi",
                            "waktu_daftar_wib": now_wib_awal.strftime("%Y-%m-%d %H:%M:%S")
                        })
                        simpan_pendaftaran_siswa(riwayat_daftar)

                        st.session_state.pendaftaran_sukses = {
                            "nama_lengkap": nama_bersih,
                            "kelas": kelas_baru,
                            "program_belajar": program_baru,
                            "nama_orang_tua": ortu_bersih,
                            "no_wa": wa_bersih,
                            "tanggal_masuk": tgl_masuk_str,
                            "alamat": alamat_bersih,
                            "bukti_pembayaran": nama_file_bukti,
                            "status": "Menunggu Verifikasi",
                        }
                        st.session_state.buka_popup_daftar = True
                        st.rerun()

                if st.session_state.pendaftaran_sukses:
                    if st.session_state.buka_popup_daftar:
                        st.session_state.buka_popup_daftar = False
                        tampilkan_popup_selamat_bergabung(st.session_state.pendaftaran_sukses)
                    else:
                        info_s = st.session_state.pendaftaran_sukses
                        if st.button(
                            f"Lihat Status Pendaftaran ({info_s['nama_lengkap']})",
                            type="secondary",
                            width="stretch",
                            key="btn_buka_ulang_popup_daftar"
                        ):
                            tampilkan_popup_selamat_bergabung(info_s)

            with tab_cek_status:
                st.subheader("Cek Status Pendaftaran")
                st.caption("Masukkan **Nama Lengkap** sesuai yang Anda daftarkan sebelumnya.")

                nama_cek = st.text_input(
                    "Nama Lengkap Siswa",
                    placeholder="Contoh: Ahmad Pratama",
                    key="input_cek_status_nama"
                )

                if st.button("Cek Status", type="primary", width="stretch", key="btn_cek_status"):
                    kunci_cari = normalisasi_nama_kunci(nama_cek)
                    if not kunci_cari:
                        st.error("Masukkan Nama Lengkap terlebih dahulu.")
                    else:
                        riwayat_cek = muat_pendaftaran_siswa()
                        hasil_cari = [
                            item for item in reversed(riwayat_cek)
                            if isinstance(item, dict)
                            and normalisasi_nama_kunci(item.get("nama_lengkap", "")) == kunci_cari
                        ]

                        if not hasil_cari:
                            st.warning(
                                f"Data pendaftaran atas nama **{nama_cek.strip()}** tidak ditemukan. "
                                "Pastikan ejaan nama sudah sesuai."
                            )
                        else:
                            data_terbaru = hasil_cari[0]
                            status_p = data_terbaru.get("status", "Menunggu Verifikasi")

                            with st.container(border=True):
                                st.write(f"**Nama Lengkap:** {data_terbaru.get('nama_lengkap', '-')}")
                                st.write(
                                    f"**Kelas:** {data_terbaru.get('kelas', '-')} | "
                                    f"**Program:** {data_terbaru.get('program_belajar', '-')}"
                                )
                                st.write(f"**Tanggal Daftar:** {data_terbaru.get('waktu_daftar_wib', '-')}")

                                if status_p == "Disetujui":
                                    st.success(
                                        "**Status: Disetujui / Resmi Terdaftar**\n\n"
                                        "Pendaftaran Anda sudah diverifikasi oleh Administrator. "
                                        "Silakan masuk melalui tab **Log in** → pilih peran **Siswa** (password: `1234`)."
                                    )
                                elif status_p == "Ditolak":
                                    st.error(
                                        "**Status: Ditolak**\n\n"
                                        "Mohon maaf, pendaftaran Anda belum dapat disetujui. "
                                        "Silakan hubungi Administrator Pratama Course untuk informasi lebih lanjut."
                                    )
                                else:
                                    st.warning(
                                        "**Status: Menunggu Verifikasi Administrator**\n\n"
                                        "Data dan bukti pembayaran Anda sedang diperiksa. Silakan cek kembali secara berkala."
                                    )

    st.stop()

role_aktif = st.session_state.user_role
user_display = st.session_state.user_display or role_aktif
tutor_auth_hash = st.session_state.tutor_auth_hash

# Validasi sesi Tutor tetap terikat pada akun dan password miliknya
if role_aktif == "Tutor":
    akun_tutor_cek = muat_akun_tutor()
    sesi_tutor_valid = False
    for k_c, rec_c in akun_tutor_cek.items():
        if not isinstance(rec_c, dict):
            continue
        nama_c = str(rec_c.get("nama_lengkap") or k_c).strip()
        if normalisasi_nama_kunci(nama_c) == normalisasi_nama_kunci(user_display):
            if tutor_auth_hash and str(rec_c.get("password_hash", "")) == tutor_auth_hash:
                sesi_tutor_valid = True
                user_display = nama_c
            break
    if not sesi_tutor_valid:
        st.session_state.logged_in = False
        st.session_state.user_role = None
        st.session_state.user_display = ""
        st.session_state.tutor_auth_hash = ""
        st.rerun()

if role_aktif == "Siswa":
    menu_tersedia = ["Presensi", "Keuangan", "Laporan Pembelajaran", "Profile"]
elif role_aktif == "Tutor":
    menu_tersedia = ["Presensi", "Daftar Diri", "E-Raport Pratama Course", "Apresiasi", "Profile"]
else:
    menu_tersedia = ["Presensi", "Daftar Diri", "Keuangan", "Keuangan Tutor", "E-Raport Pratama Course", "Profile"]

if os.path.exists(LOGO_PATH):
    st.sidebar.image(LOGO_PATH, width="stretch")

st.sidebar.success(
    f"Login sebagai: **{role_aktif}**" + (f" — **{user_display}**" if user_display and user_display != role_aktif else "")
)
if st.sidebar.button("Logout", type="secondary", width="stretch"):
    st.session_state.logged_in = False
    st.session_state.user_role = None
    st.session_state.user_display = ""
    st.session_state.tutor_auth_hash = ""
    st.session_state.last_result = None
    st.session_state.last_hash = None
    st.rerun()

st.sidebar.divider()
st.sidebar.title("Menu")
menu_aktif = st.sidebar.radio(
    "Pilih Menu",
    options=menu_tersedia,
    index=0
)

st.sidebar.divider()
batas_cocok = st.sidebar.slider(
    "Batas Minimal Kemiripan (%)",
    min_value=30.0,
    max_value=95.0,
    value=58.0,
    step=1.0
)

recognizer, id_to_nama, nama_to_path, ref_vecs_per_nama, kelas_per_nama = bangun_model_wajah(
    FOTO_DB_DIR, st.session_state.versi_db
)
daftar_nama_siswa = sorted(list(nama_to_path.keys()))
st.sidebar.info(f"Database Terdaftar: **{len(daftar_nama_siswa)} orang**")

df_rekap = muat_rekap_presensi_aman()
df_keuangan = muat_df_keuangan_aman()

render_hero_banner(
    role_label=role_aktif,
    user_display=user_display,
    menu_label=menu_aktif,
    now_dt=waktu_wib_sekarang()
)

if menu_aktif == "Profile":
    st.title("Profile — Tim & Pengelola Pratama Course")
    st.caption("Urutan profil: **Adi Putra Pratama, A.P.Par.** • **Amalia Rahmawati** • **Farelia Indriyani**.")

    p_m1, p_m2, p_m3 = st.columns(3)
    p_m1.metric("Anggota Profil", f"{len(PROFIL_TIM_DATA)} Orang")
    p_m2.metric("Urutan #1", "Adi Putra Pratama, A.P.Par.")
    p_m3.metric("Urutan #2 & #3", "Amalia Rahmawati • Farelia Indriyani")

    filter_profil_pilih = st.radio(
        "Tampilan Profil",
        options=["Semua (Urutan Adi, Amel, Farelia)", "Adi Putra Pratama, A.P.Par.", "Amalia Rahmawati", "Farelia Indriyani"],
        horizontal=True,
        key="radio_filter_profil_tim"
    )

    if filter_profil_pilih == "Semua (Urutan Adi, Amel, Farelia)":
        daftar_tampil_profil = list(enumerate(PROFIL_TIM_DATA, start=1))
    else:
        daftar_tampil_profil = [
            (idx_p, item_p)
            for idx_p, item_p in enumerate(PROFIL_TIM_DATA, start=1)
            if item_p["nama"] == filter_profil_pilih
        ]

    for idx_urutan, profil_obj in daftar_tampil_profil:
        render_kartu_profil_anggota(idx_urutan, profil_obj)

elif menu_aktif == "Laporan Pembelajaran":
    now_wib_lap = waktu_wib_sekarang()
    tgl_unduh_lap = now_wib_lap.strftime("%Y-%m-%d")

    st.title("Laporan Pembelajaran — E-Raport Siswa")
    st.caption("Tampilan E-Raport bulanan siswa dan unduhan dokumen PDF.")

    daftar_raport_siswa = muat_e_raport()
    if not daftar_raport_siswa:
        st.info("Belum ada data E-Raport yang tersedia.")
    else:
        daftar_nama_raport = sorted(
            {
                str(item.get("nama_lengkap", "")).strip()
                for item in daftar_raport_siswa
                if str(item.get("nama_lengkap", "")).strip()
            }
        )
        filter_nama_lap = st.selectbox(
            "Filter Nama Siswa",
            options=["Semua Siswa"] + daftar_nama_raport,
            index=0,
            key="filter_nama_laporan_siswa"
        )

        if filter_nama_lap == "Semua Siswa":
            raport_tersaring = list(reversed(daftar_raport_siswa))
        else:
            kunci_flt = normalisasi_nama_kunci(filter_nama_lap)
            raport_tersaring = [
                item for item in reversed(daftar_raport_siswa)
                if normalisasi_nama_kunci(item.get("nama_lengkap", "")) == kunci_flt
            ]

        if not raport_tersaring:
            st.info("Belum ada E-Raport untuk siswa yang dipilih.")
        else:
            for idx_lap, item_lap in enumerate(raport_tersaring):
                judul_lap = (
                    f"{item_lap.get('nama_lengkap', '-')} — {item_lap.get('tanggal', '-')} "
                    f"| Predikat: {item_lap.get('predikat_bulan_ini', '-')} (Tutor: {item_lap.get('nama_tutor', '-')})"
                )
                with st.container(border=True):
                    st.subheader(judul_lap)
                    tampilkan_konten_e_raport(
                        item_lap,
                        tgl_unduh_str=tgl_unduh_lap,
                        key_prefix=f"dl_raport_siswa_{idx_lap}_{item_lap.get('id', idx_lap)}"
                    )

elif menu_aktif == "Apresiasi":
    if role_aktif != "Tutor":
        st.error("Menu **Apresiasi** khusus untuk peran **Tutor**.")
        st.stop()

    now_wib_apr = waktu_wib_sekarang()
    keu_tutor_db = muat_keuangan_tutor()

    tutor_pilih_apr = str(user_display or "").strip()

    st.title("Apresiasi — Gaji, Bonus & Slip Gaji Tutor")
    st.caption(
        f"Akun terverifikasi password untuk **{tutor_pilih_apr}** — Anda hanya dapat melihat dan mengunduh data Apresiasi milik Anda sendiri. "
        "Perhitungan gaji 1 bulan berdasarkan presensi (target **12x pertemuan/bulan**): "
        "**Training 6 bulan = 15%** total pendapatan, **> 6 bulan = 20%** total pendapatan."
    )

    if not tutor_pilih_apr:
        st.error("Identitas akun Tutor tidak ditemukan. Silakan login ulang.")
    else:
        opsi_ym_apr = []
        for offset_bln in range(0, 6):
            thn_b = now_wib_apr.year
            bln_b = now_wib_apr.month - offset_bln
            while bln_b <= 0:
                bln_b += 12
                thn_b -= 1
            ym_str = f"{thn_b:04d}-{bln_b:02d}"
            label_bln = f"{BULAN_ID.get(bln_b, str(bln_b))} {thn_b}"
            opsi_ym_apr.append((ym_str, label_bln))

        col_ap1, col_ap2 = st.columns(2)
        with col_ap1:
            st.text_input(
                "Nama Tutor (Terkunci Sesuai Password Login)",
                value=tutor_pilih_apr,
                disabled=True,
                key="apr_nama_terkunci"
            )
        with col_ap2:
            periode_pilih_apr = st.selectbox(
                "Periode Bulan Presensi & Gaji",
                options=[x[0] for x in opsi_ym_apr],
                format_func=lambda ym: dict(opsi_ym_apr).get(ym, ym),
                index=0,
                key="apr_pilih_periode"
            )

        profil_apr = ambil_profil_tutor(keu_tutor_db, tutor_pilih_apr)
        jumlah_hadir_apr, pertemuan_terhitung_apr = hitung_kehadiran_tutor_bulan(
            df_rekap, tutor_pilih_apr, periode_pilih_apr
        )
        rincian_apr = hitung_rincian_gaji_tutor(
            profil_apr, jumlah_hadir_apr, pertemuan_terhitung_apr
        )
        periode_label_apr = dict(opsi_ym_apr).get(periode_pilih_apr, periode_pilih_apr)

        m_ap1, m_ap2, m_ap3, m_ap4 = st.columns(4)
        m_ap1.metric("Presensi Bulan Ini", f"{jumlah_hadir_apr}x hadir")
        m_ap2.metric("Pertemuan Terhitung", f"{pertemuan_terhitung_apr} / {TARGET_PERTEMUAN_TUTOR_BULAN}")
        m_ap3.metric("Gaji Pokok", format_rupiah(rincian_apr["gaji_pokok"]))
        m_ap4.metric("Total Gaji Diterima", format_rupiah(rincian_apr["total_gaji_diterima"]))

        st.divider()

        col_rinc1, col_rinc2 = st.columns(2, gap="large")
        with col_rinc1:
            with st.container(border=True):
                st.subheader("Rincian Perhitungan Gaji Pokok")
                st.write(f"• **Status Masa Kerja:** {rincian_apr['label_masa_kerja']}")
                st.write(f"• **Persentase Gaji:** {rincian_apr['persen_gaji']:.0f}% dari Total Pendapatan")
                st.write(f"• **Total Pendapatan Acuan:** {format_rupiah(rincian_apr['total_pendapatan'])}")
                st.write(f"• **Gaji Penuh (12 Pertemuan):** {format_rupiah(rincian_apr['gaji_penuh_12_pertemuan'])}")
                st.write(
                    f"• **Proporsi Kehadiran:** {rincian_apr['pertemuan_terhitung']}/{rincian_apr['target_pertemuan']} "
                    f"({rincian_apr['rasio_pertemuan'] * 100:.1f}%)"
                )
                st.markdown(f"**Gaji Pokok Diterima:** `{format_rupiah(rincian_apr['gaji_pokok'])}`")

        with col_rinc2:
            with st.container(border=True):
                st.subheader("Aturan Bonus & Apresiasi")
                st.write(f"• **1. Ide pembelajaran:** `{format_rupiah(rincian_apr['bonus_ide'])}`")
                st.write(
                    f"• **2. Pemahaman karakter mendalam mengenai anak dan orang tua:** "
                    f"`{format_rupiah(rincian_apr['bonus_karakter'])}`"
                )
                st.write(f"• **3. THR (Hari raya):** `{format_rupiah(rincian_apr['bonus_thr'])}`")
                st.markdown(f"**Total Bonus:** `{format_rupiah(rincian_apr['total_bonus'])}`")
                st.success(f"**Total Gaji & Apresiasi:** {format_rupiah(rincian_apr['total_gaji_diterima'])}")

        if str(profil_apr.get("catatan_performa", "") or "").strip():
            st.info(f"**Catatan Performa dari Administrator:** {profil_apr['catatan_performa']}")

        st.divider()
        st.subheader("Unduh Slip Gaji (.pdf)")
        pdf_slip_bytes = buat_pdf_slip_gaji_tutor(
            nama_tutor=tutor_pilih_apr,
            periode_label=periode_label_apr,
            tanggal_cetak_str=now_wib_apr.strftime("%Y-%m-%d"),
            rincian=rincian_apr,
            profil=profil_apr
        )
        nama_file_slip = "".join(
            c if c.isalnum() or c in (" ", "_", "-") else "_"
            for c in tutor_pilih_apr
        ).strip().replace(" ", "_")
        st.download_button(
            label="Download Slip Gaji (.pdf)",
            data=pdf_slip_bytes,
            file_name=f"Slip_Gaji_Tutor_{nama_file_slip}_{periode_pilih_apr}.pdf",
            mime="application/pdf",
            type="primary",
            key="btn_download_slip_gaji_tutor"
        )

elif menu_aktif == "Keuangan Tutor":
    if role_aktif != "Administrator":
        st.error("Akses ditolak. Menu **Keuangan Tutor** khusus untuk **Administrator**.")
        st.stop()

    now_wib_kt = waktu_wib_sekarang()
    db_dd_kt = muat_db_daftar_diri()
    keu_tutor_db = muat_keuangan_tutor()

    kandidat_tutor_kt = [
        n for n in sorted(list(db_dd_kt.keys()))
        if db_dd_kt[n].get("jenis_kelas", "Reguler") == "Tutor"
    ]
    for k_t, v_t in keu_tutor_db.items():
        nm_t = str(v_t.get("nama_tutor", k_t) if isinstance(v_t, dict) else k_t).strip()
        if nm_t and nm_t not in kandidat_tutor_kt:
            kandidat_tutor_kt.append(nm_t)

    st.title("Keuangan Tutor — Gaji, Bonus & Performa Tutor")
    st.caption(
        "Kelola komponen gaji pokok (15% training <= 6 bulan, 20% > 6 bulan, basis **12 pertemuan/bulan**), "
        "bonus (1. Ide pembelajaran, 2. Pemahaman karakter mendalam mengenai anak dan orang tua, 3. THR), "
        "serta penilaian performa Tutor."
    )

    if not kandidat_tutor_kt:
        st.warning(
            "Belum ada Tutor terdaftar di database **Daftar Diri**. Tambahkan nama dengan jenis kelas **Tutor** di menu **Daftar Diri** terlebih dahulu."
        )
    else:
        col_kt_top1, col_kt_top2 = st.columns(2)
        with col_kt_top1:
            tutor_pilih_kt = st.selectbox(
                "Pilih Tutor",
                options=kandidat_tutor_kt,
                index=0,
                key="kt_pilih_tutor"
            )
        with col_kt_top2:
            opsi_ym_kt = []
            for offset_bln in range(0, 6):
                thn_b = now_wib_kt.year
                bln_b = now_wib_kt.month - offset_bln
                while bln_b <= 0:
                    bln_b += 12
                    thn_b -= 1
                ym_str = f"{thn_b:04d}-{bln_b:02d}"
                label_bln = f"{BULAN_ID.get(bln_b, str(bln_b))} {thn_b}"
                opsi_ym_kt.append((ym_str, label_bln))

            periode_pilih_kt = st.selectbox(
                "Periode Bulan Presensi",
                options=[x[0] for x in opsi_ym_kt],
                format_func=lambda ym: dict(opsi_ym_kt).get(ym, ym),
                index=0,
                key="kt_pilih_periode"
            )

        profil_kt = ambil_profil_tutor(keu_tutor_db, tutor_pilih_kt)
        hadir_kt, terhitung_kt = hitung_kehadiran_tutor_bulan(
            df_rekap, tutor_pilih_kt, periode_pilih_kt
        )
        periode_label_kt = dict(opsi_ym_kt).get(periode_pilih_kt, periode_pilih_kt)

        opsi_masa_kerja = [
            "Training (<= 6 bulan)",
            "Lebih dari 6 bulan (> 6 bulan)",
        ]
        idx_masa_kerja = 1 if (
            "lebih" in str(profil_kt.get("masa_kerja_kategori", "")).lower()
            or "> 6" in str(profil_kt.get("masa_kerja_kategori", "")).lower()
        ) else 0

        with st.form("form_keuangan_performa_tutor", clear_on_submit=False):
            st.subheader("Pengaturan Gaji Pokok & Masa Kerja")
            fk1, fk2, fk3 = st.columns(3)
            with fk1:
                masa_kerja_baru = st.selectbox(
                    "Status Masa Kerja",
                    options=opsi_masa_kerja,
                    index=idx_masa_kerja
                )
            with fk2:
                pendapatan_baru = st.number_input(
                    "Total Pendapatan Acuan (Rp)",
                    min_value=0,
                    max_value=1000000000,
                    value=int(profil_kt.get("total_pendapatan_acuan", 3000000) or 0),
                    step=100000
                )
            with fk3:
                st.text_input(
                    "Presensi Terbaca (Target 12x/bulan)",
                    value=f"{hadir_kt}x hadir (Terhitung {terhitung_kt}/12)",
                    disabled=True
                )

            st.subheader("Aturan Bonus (Rp)")
            fb1, fb2, fb3 = st.columns(3)
            with fb1:
                bonus_ide_baru = st.number_input(
                    "1. Bonus Ide Pembelajaran (Rp)",
                    min_value=0,
                    max_value=100000000,
                    value=int(profil_kt.get("bonus_ide_pembelajaran", 0) or 0),
                    step=25000
                )
            with fb2:
                bonus_karakter_baru = st.number_input(
                    "2. Bonus Pemahaman Karakter Anak & Orang Tua (Rp)",
                    min_value=0,
                    max_value=100000000,
                    value=int(profil_kt.get("bonus_karakter_anak_ortu", 0) or 0),
                    step=25000
                )
            with fb3:
                bonus_thr_baru = st.number_input(
                    "3. Bonus THR (Hari Raya) (Rp)",
                    min_value=0,
                    max_value=100000000,
                    value=int(profil_kt.get("bonus_thr", 0) or 0),
                    step=50000
                )

            st.subheader("Penilaian Performa Tutor")
            fp1, fp2, fp3 = st.columns(3)
            with fp1:
                skor_ide_baru = st.selectbox(
                    "Skor Ide Pembelajaran",
                    options=[1, 2, 3, 4],
                    index=max(0, min(3, int(profil_kt.get("skor_ide_pembelajaran", 4)) - 1)),
                    format_func=lambda v: SKALA_NILAI_NUMERIK[v]
                )
            with fp2:
                skor_karakter_baru = st.selectbox(
                    "Skor Pemahaman Karakter Anak & Ortu",
                    options=[1, 2, 3, 4],
                    index=max(0, min(3, int(profil_kt.get("skor_karakter_anak_ortu", 4)) - 1)),
                    format_func=lambda v: SKALA_NILAI_NUMERIK[v]
                )
            with fp3:
                skor_disiplin_baru = st.selectbox(
                    "Skor Kedisiplinan & Presensi",
                    options=[1, 2, 3, 4],
                    index=max(0, min(3, int(profil_kt.get("skor_kedisiplinan", 4)) - 1)),
                    format_func=lambda v: SKALA_NILAI_NUMERIK[v]
                )

            catatan_performa_baru = st.text_area(
                "Catatan Performa Tutor",
                value=str(profil_kt.get("catatan_performa", "") or ""),
                height=90,
                placeholder="Tuliskan evaluasi ide mengajar, pendekatan ke anak/orang tua, dan catatan performa tutor..."
            )

            simpan_kt_submit = st.form_submit_button(
                "Simpan Keuangan & Performa Tutor",
                type="primary",
                width="stretch"
            )

        if simpan_kt_submit:
            keu_tutor_db[tutor_pilih_kt] = {
                "nama_tutor": tutor_pilih_kt,
                "masa_kerja_kategori": masa_kerja_baru,
                "total_pendapatan_acuan": int(pendapatan_baru),
                "bonus_ide_pembelajaran": int(bonus_ide_baru),
                "bonus_karakter_anak_ortu": int(bonus_karakter_baru),
                "bonus_thr": int(bonus_thr_baru),
                "skor_ide_pembelajaran": int(skor_ide_baru),
                "skor_karakter_anak_ortu": int(skor_karakter_baru),
                "skor_kedisiplinan": int(skor_disiplin_baru),
                "catatan_performa": catatan_performa_baru.strip(),
                "diperbarui_oleh": role_aktif,
                "waktu_update_wib": now_wib_kt.strftime("%Y-%m-%d %H:%M:%S"),
            }
            simpan_keuangan_tutor(keu_tutor_db)
            st.success(f"Data keuangan dan performa untuk Tutor **{tutor_pilih_kt}** berhasil disimpan.")
            st.rerun()

        st.divider()
        st.subheader("Rekap Keuangan & Performa Seluruh Tutor")

        rows_rekap_kt = []
        for nm_t in kandidat_tutor_kt:
            pr_t = ambil_profil_tutor(keu_tutor_db, nm_t)
            hd_t, th_t = hitung_kehadiran_tutor_bulan(df_rekap, nm_t, periode_pilih_kt)
            rn_t = hitung_rincian_gaji_tutor(pr_t, hd_t, th_t)
            rata_skor = (
                int(pr_t.get("skor_ide_pembelajaran", 4))
                + int(pr_t.get("skor_karakter_anak_ortu", 4))
                + int(pr_t.get("skor_kedisiplinan", 4))
            ) / 3.0
            rows_rekap_kt.append({
                "Nama Tutor": nm_t,
                "Masa Kerja": rn_t["label_masa_kerja"],
                "Presensi": f"{hd_t}x ({th_t}/12)",
                "Gaji Pokok": format_rupiah(rn_t["gaji_pokok"]),
                "Total Bonus": format_rupiah(rn_t["total_bonus"]),
                "Total Gaji": format_rupiah(rn_t["total_gaji_diterima"]),
                "Rata Performa": f"{rata_skor:.1f} / 4.0",
            })

        st.dataframe(pd.DataFrame(rows_rekap_kt), width="stretch", hide_index=True)

        for idx_t, nm_t in enumerate(kandidat_tutor_kt):
            pr_t = ambil_profil_tutor(keu_tutor_db, nm_t)
            hd_t, th_t = hitung_kehadiran_tutor_bulan(df_rekap, nm_t, periode_pilih_kt)
            rn_t = hitung_rincian_gaji_tutor(pr_t, hd_t, th_t)
            with st.expander(f"Detail Performa & Slip Gaji — {nm_t} ({periode_label_kt})", expanded=(nm_t == tutor_pilih_kt)):
                st.write(
                    f"**Masa Kerja:** {rn_t['label_masa_kerja']} • "
                    f"**Presensi:** {hd_t}x hadir (Terhitung {th_t}/12 pertemuan) • "
                    f"**Total Gaji:** **{format_rupiah(rn_t['total_gaji_diterima'])}**"
                )
                st.write(
                    f"• Bonus Ide Pembelajaran: **{format_rupiah(rn_t['bonus_ide'])}** "
                    f"(Skor: {SKALA_NILAI_NUMERIK.get(int(pr_t.get('skor_ide_pembelajaran', 4)), '-')})\n"
                    f"• Bonus Pemahaman Karakter Anak & Orang Tua: **{format_rupiah(rn_t['bonus_karakter'])}** "
                    f"(Skor: {SKALA_NILAI_NUMERIK.get(int(pr_t.get('skor_karakter_anak_ortu', 4)), '-')})\n"
                    f"• Bonus THR (Hari Raya): **{format_rupiah(rn_t['bonus_thr'])}** • "
                    f"Skor Kedisiplinan: **{SKALA_NILAI_NUMERIK.get(int(pr_t.get('skor_kedisiplinan', 4)), '-')}**"
                )
                st.write(f"**Catatan Performa:** {pr_t.get('catatan_performa') or '-'}")

                pdf_slip_admin = buat_pdf_slip_gaji_tutor(
                    nama_tutor=nm_t,
                    periode_label=periode_label_kt,
                    tanggal_cetak_str=now_wib_kt.strftime("%Y-%m-%d"),
                    rincian=rn_t,
                    profil=pr_t
                )
                nama_file_sl_adm = "".join(
                    c if c.isalnum() or c in (" ", "_", "-") else "_"
                    for c in nm_t
                ).strip().replace(" ", "_")
                st.download_button(
                    label="Download Slip Gaji (.pdf)",
                    data=pdf_slip_admin,
                    file_name=f"Slip_Gaji_Tutor_{nama_file_sl_adm}_{periode_pilih_kt}.pdf",
                    mime="application/pdf",
                    type="primary",
                    key=f"dl_slip_admin_{idx_t}_{periode_pilih_kt}"
                )

elif menu_aktif == "Daftar Diri":
    st.title("Daftar Diri — Scan Wajah Database")
    st.caption("Jenis kelas 'Tutor' ditandai sebagai tenaga pengajar dan otomatis tidak masuk ke penagihan.")

    if role_aktif == "Administrator":
        riwayat_reg_admin = muat_pendaftaran_siswa()
        pendaftar_pending = [
            (idx_r, r) for idx_r, r in enumerate(riwayat_reg_admin)
            if isinstance(r, dict) and r.get("status", "Disetujui") == "Menunggu Verifikasi"
        ]
        if pendaftar_pending:
            st.warning(f"Ada **{len(pendaftar_pending)} pendaftar baru** yang menunggu verifikasi persetujuan Administrator.")
            with st.expander("Verifikasi Pendaftaran Siswa Baru", expanded=True):
                cfg_verif = muat_cfg_keuangan()
                for idx_r, item_r in pendaftar_pending:
                    nama_p = item_r.get("nama_lengkap", "-")
                    bukti_p = str(item_r.get("bukti_pembayaran", "")).strip()
                    path_bukti_p = os.path.join(BUKTI_BAYAR_DIR, os.path.basename(bukti_p))
                    with st.container(border=True):
                        cv1, cv2 = st.columns([1, 2.2])
                        with cv1:
                            if bukti_p and os.path.exists(path_bukti_p) and os.path.splitext(path_bukti_p)[1].lower() in (".jpg", ".jpeg", ".png", ".webp"):
                                st.image(path_bukti_p, caption="Bukti Pembayaran", width="stretch")
                            else:
                                st.caption(f"File: {bukti_p}")
                        with cv2:
                            st.markdown(f"**{nama_p}** ({item_r.get('kelas', '-')} — {item_r.get('program_belajar', '-')})")
                            st.write(
                                f"Ortu: **{item_r.get('nama_orang_tua', '-')}** • WA: `{item_r.get('no_wa', '-')}`\n\n"
                                f"Tanggal Masuk: **{item_r.get('tanggal_masuk', '-')}** • Alamat: {item_r.get('alamat', '-')}"
                            )
                            b_ok, b_tolak = st.columns(2)
                            with b_ok:
                                if st.button("Setujui & Masukkan ke Database", type="primary", key=f"approve_reg_{idx_r}", width="stretch"):
                                    # 1. Simpan ke kontak_ortu.json
                                    kontak_db = muat_kontak_ortu()
                                    kontak_db[nama_p] = {
                                        "nama_anak": nama_p,
                                        "nama_orang_tua": item_r.get("nama_orang_tua", "-"),
                                        "kelas": item_r.get("kelas", "-"),
                                        "program_belajar": item_r.get("program_belajar", "-"),
                                        "jenis_kelas": "Reguler",
                                        "no_wa": item_r.get("no_wa", ""),
                                    }
                                    simpan_kontak_ortu(kontak_db)

                                    # 2. Simpan ke database_daftar_diri.json
                                    db_dd_v = muat_db_daftar_diri()
                                    if nama_p not in db_dd_v:
                                        db_dd_v[nama_p] = {
                                            "nama": nama_p,
                                            "jenis_kelas": "Reguler",
                                            "foto_path": "",
                                        }
                                        simpan_db_daftar_diri(db_dd_v)

                                    # 3. Simpan ke rekap_keuangan.csv
                                    df_keu_v = muat_df_keuangan_aman()
                                    baris_keu_v = pd.DataFrame([{
                                        "Nama Anak": nama_p,
                                        "Bukti Pembayaran": bukti_p,
                                        "Tanggal": item_r.get("tanggal_masuk", waktu_wib_sekarang().strftime("%Y-%m-%d")),
                                        "Jenis Kelas": f"{item_r.get('kelas', '-')} - {item_r.get('program_belajar', '-')}",
                                        "No WA Orang Tua": item_r.get("no_wa", ""),
                                        "Nominal (Rp)": format_rupiah(int(cfg_verif.get("tarif_reguler", 100000))),
                                        "Catatan": f"Pendaftaran Disetujui | Ortu: {item_r.get('nama_orang_tua', '-')} | Alamat: {item_r.get('alamat', '-')}",
                                    }])
                                    df_keu_v = pd.concat([df_keu_v, baris_keu_v], ignore_index=True)
                                    df_keu_v = bersihkan_df_keuangan(df_keu_v)
                                    df_keu_v.to_csv(KEUANGAN_CSV_PATH, index=False)
                                    gdrive_upload_file(KEUANGAN_CSV_PATH)

                                    # 4. Update status pendaftaran
                                    riwayat_reg_admin[idx_r]["status"] = "Disetujui"
                                    riwayat_reg_admin[idx_r]["waktu_verifikasi_wib"] = waktu_wib_sekarang().strftime("%Y-%m-%d %H:%M:%S")
                                    simpan_pendaftaran_siswa(riwayat_reg_admin)

                                    st.success(f"Pendaftaran **{nama_p}** berhasil disetujui!")
                                    st.rerun()
                            with b_tolak:
                                if st.button("Tolak Pendaftaran", type="secondary", key=f"reject_reg_{idx_r}", width="stretch"):
                                    riwayat_reg_admin[idx_r]["status"] = "Ditolak"
                                    riwayat_reg_admin[idx_r]["waktu_verifikasi_wib"] = waktu_wib_sekarang().strftime("%Y-%m-%d %H:%M:%S")
                                    simpan_pendaftaran_siswa(riwayat_reg_admin)
                                    st.info(f"Pendaftaran **{nama_p}** telah ditolak.")
                                    st.rerun()
        st.divider()
        st.subheader("Download Daftar Siswa (Pendaftaran Siswa Baru)")
        semua_pendaftar = muat_pendaftaran_siswa()
        if not semua_pendaftar:
            st.info("Belum ada data di formulir Daftar Menjadi Siswa Pratama Course.")
        else:
            filter_status_dl = st.selectbox(
                "Filter Status Pendaftaran",
                options=["Semua Status", "Disetujui", "Menunggu Verifikasi", "Ditolak"],
                index=0,
                key="filter_status_dl_siswa"
            )
            if filter_status_dl == "Semua Status":
                data_dl_siswa = semua_pendaftar
            else:
                data_dl_siswa = [
                    r for r in semua_pendaftar
                    if isinstance(r, dict) and r.get("status", "Menunggu Verifikasi") == filter_status_dl
                ]

            st.caption(f"Total data siap diunduh: **{len(data_dl_siswa)} siswa**")
            tgl_dl_s = waktu_wib_sekarang().strftime("%Y-%m-%d")

            col_dl_s1, col_dl_s2 = st.columns(2)
            with col_dl_s1:
                excel_siswa_bytes = buat_excel_daftar_siswa(data_dl_siswa)
                st.download_button(
                    label="Download Daftar Siswa (.xlsx)",
                    data=excel_siswa_bytes,
                    file_name=f"Daftar_Siswa_Pratama_Course_{tgl_dl_s}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="secondary",
                    width="stretch",
                    key="btn_dl_daftar_siswa_xlsx"
                )
            with col_dl_s2:
                pdf_siswa_bytes = buat_pdf_daftar_siswa(data_dl_siswa)
                st.download_button(
                    label="Download Daftar Siswa (.pdf)",
                    data=pdf_siswa_bytes,
                    file_name=f"Daftar_Siswa_Pratama_Course_{tgl_dl_s}.pdf",
                    mime="application/pdf",
                    type="primary",
                    width="stretch",
                    key="btn_dl_daftar_siswa_pdf"
                )
        st.divider()

    col_d1, col_d2 = st.columns([1.05, 1.25], gap="large")
    with col_d1:
        nama_daftar = st.text_input("Nama Siswa / Tutor")
        jenis_kelas_daftar = st.selectbox("Jenis Kelas", options=JENIS_KELAS_OPSI, index=0)
        foto_daftar = st.camera_input("Scan Wajah", key="cam_daftar_diri")

    with col_d2:
        if foto_daftar is not None:
            raw_daftar = foto_daftar.getvalue()
            pil_daftar = Image.open(io.BytesIO(raw_daftar)).convert("RGB")
            bgr_daftar = cv2.cvtColor(np.array(pil_daftar), cv2.COLOR_RGB2BGR)
            _, terdeteksi_wajah, preview_daftar_rgb, persen_scan, detail = analisis_scan_kompleks(bgr_daftar)

            st.subheader("Analisis Scan Wajah")
            m1, m2, m3 = st.columns(3)
            m1.metric("Skor Scan Total", f"{persen_scan}%")
            m2.metric("Arah Tengokan", detail["arah_tengokan"])
            m3.metric("Mata Terdeteksi", f"{detail['jumlah_mata']} mata")

            st.progress(min(1.0, max(0.0, persen_scan / 100.0)))

            p_col1, p_col2 = st.columns(2)
            with p_col1:
                st.image(preview_daftar_rgb, caption="Deteksi Wajah & Mata", width="stretch")
            with p_col2:
                st.image(detail["crop_fitur_rgb"], caption="Crop Area Wajah", width="stretch")

            st.markdown("**Rincian Kualitas Scan:**")
            r1, r2 = st.columns(2)
            with r1:
                st.caption(f"• Deteksi & Mata: **{detail['deteksi_mata']}%**")
                st.caption(f"• Ketajaman (Fokus): **{detail['ketajaman']}%** (Var: {detail['lap_var']})")
                st.caption(f"• Simetri Wajah: **{detail['simetri']}%**")
            with r2:
                st.caption(f"• Cahaya & Kontras: **{detail['cahaya_kontras']}%** (Lum: {detail['mean_cahaya']})")
                st.caption(f"• Proporsi Frame: **{detail['ukuran_frame']}%**")

            if terdeteksi_wajah and persen_scan >= 65.0:
                st.success(f"Scan sangat baik ({persen_scan}%) — siap disimpan ke database.")
            elif terdeteksi_wajah:
                st.info(f"Scan terbaca ({persen_scan}%) — bisa disimpan atau scan ulang agar lebih jelas.")
            else:
                st.warning(f"Wajah belum terdeteksi optimal ({persen_scan}%) — hadapkan wajah ke kamera dengan cahaya cukup.")

            if st.button("Simpan ke Database", type="primary"):
                nama_bersih = " ".join(nama_daftar.strip().split())
                nama_aman = "".join(
                    c if c.isalnum() or c in (" ", "_", "-") else "_" for c in nama_bersih
                ).strip()

                if not nama_aman:
                    st.error("Isi nama terlebih dahulu.")
                else:
                    diganti = hapus_database_nama_sama(FOTO_DB_DIR, nama_aman)
                    folder_siswa = os.path.join(FOTO_DB_DIR, nama_aman)
                    os.makedirs(folder_siswa, exist_ok=True)

                    now_wib = waktu_wib_sekarang()
                    stamp_scan = now_wib.strftime("%Y%m%d_%H%M%S_%f")
                    path_simpan = os.path.join(folder_siswa, f"{nama_aman}_{stamp_scan}.jpg")
                    with open(path_simpan, "wb") as f:
                        f.write(raw_daftar)
                    gdrive_upload_file(path_simpan)

                    path_foto_dd = os.path.join(DAFTAR_DIRI_FOTO_DIR, f"{nama_aman}_{stamp_scan}.jpg")
                    with open(path_foto_dd, "wb") as f:
                        f.write(raw_daftar)
                    gdrive_upload_file(path_foto_dd)

                    db_dd = muat_db_daftar_diri()
                    db_dd[nama_aman] = {
                        "nama": nama_aman,
                        "jenis_kelas": jenis_kelas_daftar,
                        "foto_path": path_foto_dd
                    }
                    simpan_db_daftar_diri(db_dd)

                    st.session_state.versi_db += 1
                    st.session_state.last_result = None
                    st.session_state.last_hash = None
                    st.cache_resource.clear()

                    if diganti:
                        st.success(f"Nama **{nama_aman}** ({jenis_kelas_daftar}) sudah ada — data lama otomatis digantikan dengan scan baru ({persen_scan}%).")
                    else:
                        st.success(f"Scan **{nama_aman}** ({jenis_kelas_daftar} | {persen_scan}%) berhasil disimpan ke database.")
                    st.rerun()

    st.divider()
    db_dd_tampil = muat_db_daftar_diri()
    daftar_nama_dd = sorted(list(db_dd_tampil.keys()))
    col_db_list, col_db_reset = st.columns([2.2, 1], gap="large")

    with col_db_list:
        st.subheader("Daftar Nama & Jenis Kelas di Database Daftar Diri")
        if daftar_nama_dd:
            ringkasan_db = [f"{n} ({db_dd_tampil[n].get('jenis_kelas', 'Reguler')})" for n in daftar_nama_dd]
            st.write(", ".join(ringkasan_db))
        else:
            st.info("Belum ada data di database Daftar Diri. Lakukan scan di menu **Daftar Diri**.")

    with col_db_reset:
        if role_aktif == "Administrator":
            st.subheader("Hapus Database Siswa Les")
            st.caption("Menghapus data wajah di **Siswa Les** beserta data siswa terkait (akun **Tutor** tetap dipertahankan).")
            konfirmasi_hapus_siswa = st.checkbox(
                "Saya yakin ingin menghapus database yang terhubung ke Siswa Les",
                key="chk_hapus_db_siswa_les"
            )
            if st.button(
                "Hapus Database Siswa Les",
                type="primary",
                disabled=not konfirmasi_hapus_siswa,
                key="btn_hapus_db_siswa_les"
            ):
                hasil_hapus = hapus_database_siswa_les(FOTO_DB_DIR)
                st.session_state.versi_db += 1
                st.session_state.last_result = None
                st.session_state.last_hash = None
                st.session_state.pendaftaran_sukses = None
                st.cache_resource.clear()
                st.success(
                    f"Database **Siswa Les** berhasil dihapus ({hasil_hapus['jumlah_item_dihapus']} item folder/file wajah, "
                    f"{hasil_hapus['jumlah_siswa_terkait']} entri siswa terkait dibersihkan)."
                )
                st.rerun()

            st.divider()
            st.subheader("Reset Seluruh Database")
            konfirmasi_reset = st.checkbox("Saya yakin ingin menghapus seluruh database wajah")
            if st.button("Reset Database", type="secondary", disabled=not konfirmasi_reset):
                reset_seluruh_database(FOTO_DB_DIR)
                st.session_state.versi_db += 1
                st.session_state.last_result = None
                st.session_state.last_hash = None
                st.cache_resource.clear()
                st.success("Seluruh database wajah berhasil di-reset.")
                st.rerun()

elif menu_aktif == "E-Raport Pratama Course":
    if role_aktif not in ("Administrator", "Tutor"):
        st.error("Akses ditolak. Menu **E-Raport Pratama Course** hanya dapat diakses oleh **Administrator** dan **Tutor**.")
        st.stop()

    now_wib_raport = waktu_wib_sekarang()
    db_dd_raport = muat_db_daftar_diri()
    riwayat_reg_raport = muat_pendaftaran_siswa()
    kontak_raport_db = muat_kontak_ortu()
    kontak_raport_by_key = {normalisasi_nama_kunci(k): v for k, v in kontak_raport_db.items()}

    reg_by_key = {}
    for item_reg in riwayat_reg_raport:
        nm_r = str(item_reg.get("nama_lengkap", "")).strip()
        if nm_r:
            reg_by_key[normalisasi_nama_kunci(nm_r)] = item_reg

    kandidat_siswa_raport = []
    for n in sorted(list(db_dd_raport.keys())):
        if db_dd_raport[n].get("jenis_kelas", "Reguler") != "Tutor" and n not in kandidat_siswa_raport:
            kandidat_siswa_raport.append(n)
    for item_reg in riwayat_reg_raport:
        nm_r = str(item_reg.get("nama_lengkap", "")).strip()
        if nm_r and nm_r not in kandidat_siswa_raport:
            kandidat_siswa_raport.append(nm_r)

    st.title("E-Raport Pratama Course — REPORT BULANAN")
    st.caption("Penilaian Bulanan Siswa • Khusus akses **Administrator** dan **Tutor**.")

    st.subheader("Bagian A - IDENTITAS")
    col_a_kiri, col_a_kanan = st.columns(2)
    with col_a_kiri:
        if kandidat_siswa_raport:
            nama_lengkap_raport = st.selectbox(
                "Nama Lengkap (Terintegrasi Database Daftar Diri)",
                options=kandidat_siswa_raport,
                index=0,
                key="raport_nama_terintegrasi"
            )
        else:
            st.warning("Belum ada nama siswa di database **Daftar Diri**.")
            nama_lengkap_raport = ""

        kunci_siswa_r = normalisasi_nama_kunci(nama_lengkap_raport)
        info_reg_r = reg_by_key.get(kunci_siswa_r, {})
        info_knt_r = kontak_raport_by_key.get(kunci_siswa_r, {})
        info_dd_r = db_dd_raport.get(nama_lengkap_raport, {})

        prog_terintegrasi = (
            str(info_reg_r.get("program_belajar", "")).strip()
            or str(info_knt_r.get("program_belajar", "")).strip()
            or f"Kelas {info_dd_r.get('jenis_kelas', 'Reguler')}"
        )

        st.text_input(
            "Program Belajar (Terkunci — Terintegrasi Daftar Diri)",
            value=prog_terintegrasi,
            disabled=True,
            key=f"raport_prog_{kunci_siswa_r}"
        )

    with col_a_kanan:
        tanggal_raport_date = st.date_input(
            "Tanggal",
            value=now_wib_raport.date(),
            key="raport_tgl_date"
        )
        tanggal_raport_str = tanggal_raport_date.strftime("%d/%m/%Y")
        default_tutor_raport = user_display if (role_aktif == "Tutor" and user_display != "Tutor") else ("Amalia Rahmawati" if role_aktif == "Tutor" else "")
        nama_tutor_raport = st.text_input(
            "Nama Tutor yang Mengisi",
            value=default_tutor_raport,
            placeholder="Contoh: Amalia Rahmawati",
            key="raport_nama_tutor"
        )

    st.divider()

    st.subheader("Bagian B - LAPORAN UTAMA (Laporan Pembelajaran)")
    _, teks_kehadiran_otomatis = hitung_kehadiran_bulan_ini(
        df_rekap, nama_lengkap_raport, tanggal_raport_date
    )

    col_b1, col_b2 = st.columns(2)
    with col_b1:
        st.text_input(
            "Kehadiran Bulan Ini (Terkunci — Terintegrasi Database Presensi)",
            value=teks_kehadiran_otomatis,
            disabled=True,
            key=f"raport_hadir_{kunci_siswa_r}_{tanggal_raport_date.strftime('%Y%m')}"
        )
        sikap_raport = st.selectbox(
            "Sikap dan Perilaku",
            options=SIKAP_PERILAKU_OPSI,
            index=0,
            key="raport_sikap"
        )

    with col_b2:
        materi_dikuasai_pilih = st.multiselect(
            "Materi yang sudah dikuasai",
            options=MATERI_RAPORT_OPSI,
            default=[],
            key="raport_materi_dikuasai"
        )

        sisa_bimbingan_otomatis = [
            m for m in MATERI_RAPORT_OPSI if m not in materi_dikuasai_pilih
        ]
        materi_bimbingan_pilih = st.multiselect(
            "Materi yang masih perlu bimbingan (Otomatis dari sisa materi di luar yang sudah dikuasai)",
            options=sisa_bimbingan_otomatis,
            default=sisa_bimbingan_otomatis,
            key=f"raport_materi_bimbingan_{len(materi_dikuasai_pilih)}_{'_'.join(materi_dikuasai_pilih)}"
        )

    st.divider()

    st.subheader("Bagian C - BAKAT/POTENSI & PESAN")
    col_c1, col_c2 = st.columns(2)
    with col_c1:
        pemahaman_karakter_raport = st.text_area(
            "Pemahaman karakter anak",
            height=95,
            placeholder="Tuliskan pemahaman karakter anak...",
            key="raport_karakter"
        )
        bakat_potensi_pilih = st.selectbox(
            "Bakat/Potensi yang terlihat",
            options=BAKAT_POTENSI_OPSI,
            index=0,
            key="raport_bakat_pilih"
        )
        if bakat_potensi_pilih == "another":
            bakat_potensi_manual = st.text_input(
                "Isi Manual Bakat/Potensi (another)",
                placeholder="Tuliskan bakat atau potensi anak...",
                key="raport_bakat_manual"
            )
            bakat_potensi_final = bakat_potensi_manual.strip()
        else:
            bakat_potensi_final = bakat_potensi_pilih

    with col_c2:
        catatan_kendala_raport = st.text_area(
            "Catatan Kendala Anak",
            height=95,
            placeholder="Tuliskan perkembangan maupun kendala anak...",
            key="raport_kendala"
        )
        saran_ortu_raport = st.text_area(
            "Saran untuk Orang Tua",
            height=95,
            placeholder="Tuliskan saran atau pesan untuk orang tua...",
            key="raport_saran_ortu"
        )

    st.divider()

    st.subheader("Bagian D - PENILAIAN NUMERIK")
    st.caption("Skala penilaian: **1 = Belum Faham** | **2 = Belum Bisa** | **3 = Bisa** | **4 = Sangat Bisa**")

    n1, n2, n3, n4 = st.columns(4)
    with n1:
        nilai_mtk = st.selectbox(
            "Matematika",
            options=[1, 2, 3, 4],
            index=2,
            format_func=lambda v: SKALA_NILAI_NUMERIK[v],
            key="raport_num_mtk"
        )
    with n2:
        nilai_bindo = st.selectbox(
            "Bahasa Indonesia",
            options=[1, 2, 3, 4],
            index=2,
            format_func=lambda v: SKALA_NILAI_NUMERIK[v],
            key="raport_num_bindo"
        )
    with n3:
        nilai_bing = st.selectbox(
            "Bahasa Inggris",
            options=[1, 2, 3, 4],
            index=2,
            format_func=lambda v: SKALA_NILAI_NUMERIK[v],
            key="raport_num_bing"
        )
    with n4:
        nilai_ipa = st.selectbox(
            "Ilmu Pengetahuan Alam (IPA)",
            options=[1, 2, 3, 4],
            index=2,
            format_func=lambda v: SKALA_NILAI_NUMERIK[v],
            key="raport_num_ipa"
        )

    predikat_pilih = st.selectbox(
        "Nilai/Predikat Bulan Ini",
        options=PREDIKAT_BULAN_OPSI,
        index=0,
        key="raport_predikat_bulan"
    )

    st.write("")
    if st.button("Simpan E-Raport Bulanan", type="primary", width="stretch", key="btn_simpan_raport"):
        nama_r_bersih = " ".join(str(nama_lengkap_raport or "").strip().split())
        tutor_r_bersih = " ".join(str(nama_tutor_raport or "").strip().split())
        prog_r_bersih = str(prog_terintegrasi or "").strip() or "-"
        hadir_r_bersih = str(teks_kehadiran_otomatis or "").strip()
        bakat_r_bersih = str(bakat_potensi_final or "").strip()

        if not nama_r_bersih:
            st.error("Nama Lengkap pada Bagian A - IDENTITAS wajib dipilih.")
        elif not tutor_r_bersih:
            st.error("Nama Tutor yang Mengisi pada Bagian A - IDENTITAS wajib diisi.")
        elif bakat_potensi_pilih == "another" and not bakat_r_bersih:
            st.error("Silakan isi Bakat/Potensi secara manual karena memilih 'another'.")
        else:
            bimbingan_tersaring = [m for m in materi_bimbingan_pilih if m not in materi_dikuasai_pilih]
            data_raport_baru = {
                "id": now_wib_raport.strftime("%Y%m%d%H%M%S%f"),
                "nama_lengkap": nama_r_bersih,
                "tanggal": tanggal_raport_str,
                "program_belajar": prog_r_bersih,
                "nama_tutor": tutor_r_bersih,
                "kehadiran_bulan_ini": hadir_r_bersih,
                "materi_dikuasai_list": list(materi_dikuasai_pilih),
                "materi_bimbingan_list": bimbingan_tersaring,
                "materi_dikuasai": "\n".join(f"• {m}" for m in materi_dikuasai_pilih),
                "materi_bimbingan": "\n".join(f"• {m}" for m in bimbingan_tersaring),
                "sikap_perilaku": str(sikap_raport or "aktif").strip(),
                "pemahaman_karakter": str(pemahaman_karakter_raport or "").strip(),
                "bakat_potensi": bakat_r_bersih,
                "catatan_kendala": str(catatan_kendala_raport or "").strip(),
                "saran_orang_tua": str(saran_ortu_raport or "").strip(),
                "penilaian_numerik": {
                    "Matematika": int(nilai_mtk),
                    "Bahasa Indonesia": int(nilai_bindo),
                    "Bahasa Inggris": int(nilai_bing),
                    "Ilmu Pengetahuan Alam (IPA)": int(nilai_ipa),
                },
                "predikat_bulan_ini": str(predikat_pilih),
                "role_penginput": role_aktif,
                "waktu_simpan_wib": now_wib_raport.strftime("%Y-%m-%d %H:%M:%S"),
            }

            daftar_raport = muat_e_raport()
            daftar_raport.append(data_raport_baru)
            simpan_e_raport(daftar_raport)
            st.success(f"E-Raport Bulanan untuk **{nama_r_bersih}** ({tanggal_raport_str}) berhasil disimpan.")
            st.rerun()

    st.divider()
    st.subheader("Arsip E-Raport Bulanan Tersimpan")
    daftar_raport_arsip = muat_e_raport()
    if not daftar_raport_arsip:
        st.info("Belum ada E-Raport Bulanan yang tersimpan.")
    else:
        for idx_r, item_r in enumerate(reversed(daftar_raport_arsip)):
            idx_asli = len(daftar_raport_arsip) - 1 - idx_r
            judul_exp = (
                f"{item_r.get('nama_lengkap', '-')} — {item_r.get('tanggal', '-')} "
                f"| Predikat: {item_r.get('predikat_bulan_ini', '-')} (Tutor: {item_r.get('nama_tutor', '-')})"
            )
            with st.expander(judul_exp, expanded=(idx_r == 0)):
                tampilkan_konten_e_raport(
                    item_r,
                    tgl_unduh_str=now_wib_raport.strftime("%Y-%m-%d"),
                    key_prefix=f"dl_raport_{idx_asli}"
                )
                if role_aktif == "Administrator" and st.button(
                    "Hapus E-Raport",
                    type="secondary",
                    key=f"del_raport_{idx_asli}"
                ):
                    daftar_raport_arsip.pop(idx_asli)
                    simpan_e_raport(daftar_raport_arsip)
                    st.success("Data E-Raport dihapus.")
                    st.rerun()

elif menu_aktif == "Keuangan":
    now_wib = waktu_wib_sekarang()
    cfg_keu = muat_cfg_keuangan()
    db_daftar_diri = muat_db_daftar_diri()

    daftar_nama_keu = [
        n for n in sorted(list(db_daftar_diri.keys()))
        if db_daftar_diri[n].get("jenis_kelas", "Reguler") != "Tutor"
    ]
    daftar_nama_tutor = [
        n for n in sorted(list(db_daftar_diri.keys()))
        if db_daftar_diri[n].get("jenis_kelas", "Reguler") == "Tutor"
    ]

    kontak_ortu = muat_kontak_ortu()
    kontak_by_key = {normalisasi_nama_kunci(k): v for k, v in kontak_ortu.items()}

    if role_aktif == "Siswa":
        st.title("Keuangan — Bukti Pembayaran Orang Tua")
        st.caption(
            f"Rekening Tujuan: **{cfg_keu['bank']} {cfg_keu['no_rekening']} a.n. {cfg_keu['atas_nama']}** • "
            "Tarif: Reguler Rp. 100.000 | Private Rp. 150.000 | Door to door Rp. 300.000 - 600.000."
        )
        with st.container(border=True):
            st.subheader("Rekening Tujuan Pembayaran")
            render_kartu_rekening(cfg_keu)

        st.divider()
        df_keuangan = render_bagian_bukti_pembayaran(
            df_keuangan=df_keuangan,
            daftar_nama_tagihan=daftar_nama_keu,
            db_daftar_diri=db_daftar_diri,
            kontak_by_key=kontak_by_key,
            cfg_keu=cfg_keu,
            now_wib=now_wib,
            allow_delete=False
        )

    else:
        st.title("Keuangan — Pembayaran & Daftar Tagihan Orang Tua")
        st.caption("Jenis kelas 'Tutor' (tenaga pengajar) otomatis dikecualikan dari penagihan.")

        with st.container(border=True):
            st.subheader("Rekening Tujuan Pembayaran")
            render_kartu_rekening(cfg_keu)

        if daftar_nama_tutor:
            st.info(
                f"Tenaga Pengajar (Tutor — tidak masuk penagihan): **{', '.join(daftar_nama_tutor)}**"
            )

        st.divider()

        if not daftar_nama_keu:
            st.warning("Belum ada nama siswa (non-Tutor) di database **Daftar Diri** untuk ditagih.")
        else:
            col_kiri, col_kanan = st.columns([1.05, 1.25], gap="large")

            with col_kiri:
                st.subheader("Nomor WhatsApp Orang Tua")
                anak_pilih_wa = st.selectbox(
                    "Nama Anak (Database Daftar Diri)",
                    options=daftar_nama_keu,
                    key="pilih_anak_wa"
                )
                info_anak_wa = db_daftar_diri.get(anak_pilih_wa, {})
                kls_anak_wa = info_anak_wa.get("jenis_kelas", "Reguler")
                foto_anak_wa = info_anak_wa.get("foto_path", "")
                _, desk_tagihan_wa = info_tagihan_kelas(kls_anak_wa, cfg_keu)
                no_wa_tersimpan = kontak_by_key.get(normalisasi_nama_kunci(anak_pilih_wa), {}).get("no_wa", "")

                if foto_anak_wa and os.path.exists(foto_anak_wa):
                    c_f, c_d = st.columns([0.42, 1])
                    with c_f:
                        st.image(foto_anak_wa, caption=anak_pilih_wa, width="stretch")
                    with c_d:
                        st.write(f"**Nama Anak:** {anak_pilih_wa}")
                        st.write(f"**Jenis Kelas:** {kls_anak_wa}")
                        st.write(f"**Tagihan:** {desk_tagihan_wa}")
                        st.write(f"**No. WA:** {no_wa_tersimpan if no_wa_tersimpan else 'Belum diisi'}")

                no_wa_input = st.text_input(
                    "Nomor WhatsApp Orang Tua",
                    value=no_wa_tersimpan,
                    placeholder="Contoh: 081234567890",
                    key=f"inp_wa_{normalisasi_nama_kunci(anak_pilih_wa)}"
                )

                if st.button("Simpan Nomor WA", type="primary", key="btn_simpan_wa"):
                    no_bersih = format_wa_internasional(no_wa_input)
                    if len(no_bersih) < 10:
                        st.error("Nomor WhatsApp tidak valid.")
                    else:
                        kontak_ortu[anak_pilih_wa] = {
                            "nama_anak": anak_pilih_wa,
                            "jenis_kelas": kls_anak_wa,
                            "no_wa": no_bersih
                        }
                        simpan_kontak_ortu(kontak_ortu)
                        st.success(f"Nomor WA orang tua untuk **{anak_pilih_wa}** disimpan.")
                        st.rerun()

            with col_kanan:
                st.subheader("Bukti Pembayaran Orang Tua")
                anak_pilih_byr = st.selectbox(
                    "Nama Anak (Database Daftar Diri)",
                    options=daftar_nama_keu,
                    key="pilih_anak_bayar"
                )
                info_anak_byr = db_daftar_diri.get(anak_pilih_byr, {})
                kls_anak_byr = info_anak_byr.get("jenis_kelas", "Reguler")
                nom_default, desk_tagihan_byr = info_tagihan_kelas(kls_anak_byr, cfg_keu)
                no_wa_byr = kontak_by_key.get(normalisasi_nama_kunci(anak_pilih_byr), {}).get("no_wa", "-")

                st.caption(
                    f"Kelas: **{kls_anak_byr}** • Tagihan: **{desk_tagihan_byr}** • "
                    f"Transfer: **{cfg_keu['bank']} {cfg_keu['no_rekening']} a.n. {cfg_keu['atas_nama']}**"
                )

                file_bukti = st.file_uploader(
                    "Unggah Bukti Pembayaran",
                    type=["jpg", "jpeg", "png", "webp", "pdf"],
                    key="uploader_bukti_bayar"
                )
                if file_bukti is not None and os.path.splitext(file_bukti.name)[1].lower() in (".jpg", ".jpeg", ".png", ".webp"):
                    st.image(file_bukti.getvalue(), caption="Pratonton Bukti Pembayaran", width=240)

                if st.button("Simpan Bukti Pembayaran", type="primary", key="btn_simpan_bayar"):
                    if file_bukti is None:
                        st.error("Unggah bukti pembayaran terlebih dahulu.")
                    else:
                        ext_asli = os.path.splitext(file_bukti.name)[1].lower()
                        if ext_asli not in (".jpg", ".jpeg", ".png", ".webp", ".pdf"):
                            ext_asli = ".jpg"
                        nama_aman = "".join(
                            c if c.isalnum() or c in (" ", "_", "-") else "_" for c in anak_pilih_byr
                        ).strip().replace(" ", "_")
                        stamp_b = now_wib.strftime("%Y%m%d_%H%M%S")
                        nama_file_bukti = f"bukti_{nama_aman}_{stamp_b}{ext_asli}"
                        path_file_bukti = os.path.join(BUKTI_BAYAR_DIR, nama_file_bukti)

                        with open(path_file_bukti, "wb") as f:
                            f.write(file_bukti.getvalue())
                        gdrive_upload_file(path_file_bukti)

                        baris_bayar = pd.DataFrame([{
                            "Nama Anak": anak_pilih_byr,
                            "Bukti Pembayaran": nama_file_bukti,
                            "Tanggal": now_wib.strftime("%Y-%m-%d"),
                            "Jenis Kelas": kls_anak_byr,
                            "No WA Orang Tua": no_wa_byr,
                            "Nominal (Rp)": format_rupiah(int(nom_default)),
                            "Catatan": ""
                        }])
                        df_keuangan = pd.concat([df_keuangan, baris_bayar], ignore_index=True)
                        df_keuangan = bersihkan_df_keuangan(df_keuangan)
                        df_keuangan.to_csv(KEUANGAN_CSV_PATH, index=False)
                        gdrive_upload_file(KEUANGAN_CSV_PATH)
                        st.success(
                            f"Bukti pembayaran **{anak_pilih_byr}** ({now_wib.strftime('%Y-%m-%d')}) tersimpan — "
                            "otomatis dipindahkan ke daftar Sudah Bayar dan dikeluarkan dari Daftar Tagihan."
                        )
                        st.rerun()

        st.divider()

        daftar_bulan = sorted(
            {str(t)[:7] for t in df_keuangan["Tanggal"] if len(str(t)) >= 7},
            reverse=True
        )
        opsi_periode_bayar = ["Semua Periode"] + daftar_bulan
        periode_bayar_aktif = st.selectbox(
            "Acuan Status Pembayaran (Berdasarkan Bukti Pembayaran)",
            options=opsi_periode_bayar,
            index=0,
            key="filter_periode_bayar"
        )

        map_sudah_bayar = ambil_kunci_sudah_bayar(df_keuangan, periode_bayar_aktif)
        anak_belum_bayar = [
            n for n in daftar_nama_keu if normalisasi_nama_kunci(n) not in map_sudah_bayar
        ]
        anak_sudah_bayar = [
            n for n in daftar_nama_keu if normalisasi_nama_kunci(n) in map_sudah_bayar
        ]

        st.subheader(f"Daftar Tagihan (Belum Bayar) — {len(anak_belum_bayar)} Anak")
        hari_ini = now_wib.day
        if hari_ini == 24:
            st.success("Hari ini **Tanggal 24** — Jadwal pesan tagihan pembayaran untuk yang belum bayar.")
        elif hari_ini == 29:
            st.warning("Hari ini **Tanggal 29** — Jadwal pesan pengingat terakhir untuk yang belum bayar.")

        if not daftar_nama_keu:
            st.info("Belum ada siswa yang masuk penagihan.")
        elif not anak_belum_bayar:
            st.success("Semua siswa pada database Daftar Diri sudah terdata membayar berdasarkan Bukti Pembayaran.")
        else:
            jenis_pesan_pilih = st.radio(
                "Jenis Pesan Tagihan",
                options=["tanggal_24", "tanggal_29"],
                format_func=lambda x: (
                    "Tanggal 24 (Pesan Tagihan)"
                    if x == "tanggal_24"
                    else "Tanggal 29 (Pengingat Terakhir)"
                ),
                index=1 if hari_ini >= 29 else 0,
                horizontal=True
            )

            kumpulan_pesan_tagihan = []
            jumlah_siap_wa = 0

            for nama_anak in anak_belum_bayar:
                kls_a = db_daftar_diri.get(nama_anak, {}).get("jenis_kelas", "Reguler")
                _, desk_a = info_tagihan_kelas(kls_a, cfg_keu)
                no_wa_a = kontak_by_key.get(normalisasi_nama_kunci(nama_anak), {}).get("no_wa", "")
                pesan_jadi = susun_pesan_wa(jenis_pesan_pilih, nama_anak, kls_a, desk_a, cfg_keu, now_wib)
                link_wa_a = buat_link_wa(no_wa_a, pesan_jadi)

                if no_wa_a:
                    jumlah_siap_wa += 1
                kumpulan_pesan_tagihan.append(f"--- {nama_anak} (WA: {no_wa_a or 'Belum diisi'}) ---\n{pesan_jadi}")

                with st.container(border=True):
                    c1_w, c2_w = st.columns([2.4, 1])
                    with c1_w:
                        st.markdown(
                            f"**{nama_anak}** • Status: **Belum Bayar** • Kelas: **{kls_a}** ({desk_a}) • "
                            f"WA: `{no_wa_a if no_wa_a else 'Belum diisi'}`"
                        )
                        st.text(pesan_jadi)
                    with c2_w:
                        st.write("")
                        if link_wa_a:
                            st.link_button("Buka WhatsApp", url=link_wa_a, type="primary", width="stretch")
                        else:
                            st.button(
                                "WA Belum Diisi",
                                disabled=True,
                                key=f"no_wa_btn_{normalisasi_nama_kunci(nama_anak)}",
                                width="stretch"
                            )

            st.caption(f"Total Belum Bayar: **{len(anak_belum_bayar)}** • Nomor WA siap dikirim: **{jumlah_siap_wa}**")
            with st.expander("Salin Semua Pesan Daftar Tagihan (Belum Bayar)", expanded=False):
                st.text_area(
                    "Semua Pesan Belum Bayar",
                    value="\n\n".join(kumpulan_pesan_tagihan),
                    height=200,
                    key="semua_pesan_belum_bayar"
                )

        st.divider()

        st.subheader(f"Sudah Bayar (Tidak Ditagih) — {len(anak_sudah_bayar)} Anak")
        if not anak_sudah_bayar:
            st.info("Belum ada anak yang terdata membayar pada acuan yang dipilih.")
        else:
            for nama_sb in anak_sudah_bayar:
                kunci_sb = normalisasi_nama_kunci(nama_sb)
                tgl_sb = map_sudah_bayar.get(kunci_sb, "-")
                kls_sb = db_daftar_diri.get(nama_sb, {}).get("jenis_kelas", "Reguler")
                row_bukti_anak = df_keuangan[
                    df_keuangan["Nama Anak"].apply(normalisasi_nama_kunci) == kunci_sb
                ]
                bukti_terakhir = str(row_bukti_anak.iloc[-1]["Bukti Pembayaran"]) if not row_bukti_anak.empty else "-"

                with st.container(border=True):
                    cs1, cs2 = st.columns([2.5, 1])
                    with cs1:
                        st.markdown(f"**{nama_sb}** ({kls_sb}) — Status: **Sudah Bayar** (Tanggal: **{tgl_sb}**)")
                        st.caption(f"Bukti Pembayaran: `{bukti_terakhir}`")
                    with cs2:
                        if st.button(
                            "Tagih Ulang (Hapus Bukti)",
                            key=f"tagih_ulang_{kunci_sb}",
                            type="secondary",
                            width="stretch"
                        ):
                            mask_anak = df_keuangan["Nama Anak"].apply(normalisasi_nama_kunci) == kunci_sb
                            for _, r_del in df_keuangan[mask_anak].iterrows():
                                nf_b = str(r_del.get("Bukti Pembayaran", "")).strip()
                                pb_b = os.path.join(BUKTI_BAYAR_DIR, os.path.basename(nf_b))
                                if nf_b and os.path.exists(pb_b) and os.path.isfile(pb_b):
                                    try:
                                        os.remove(pb_b)
                                    except OSError:
                                        pass
                            df_keuangan = df_keuangan[~mask_anak].reset_index(drop=True)
                            df_keuangan.to_csv(KEUANGAN_CSV_PATH, index=False)
                            gdrive_upload_file(KEUANGAN_CSV_PATH)
                            st.success(f"**{nama_sb}** dikembalikan ke Daftar Tagihan.")
                            st.rerun()

        st.divider()

        if role_aktif == "Administrator":
            col_hk, col_dl_ex, col_dl_pdf = st.columns([2.2, 1, 1])
            with col_hk:
                st.subheader("Rekap Bukti Pembayaran (Excel & PDF)")
            with col_dl_ex:
                excel_keu_bytes = buat_excel_keuangan(df_keuangan)
                st.download_button(
                    label="Download Excel (.xlsx)",
                    data=excel_keu_bytes,
                    file_name=f"Keuangan_Pratama_Course_{now_wib.strftime('%Y-%m-%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="secondary",
                    width="stretch"
                )
            with col_dl_pdf:
                pdf_keu_bytes = buat_pdf_keuangan(df_keuangan, cfg_keu)
                st.download_button(
                    label="Download PDF (.pdf)",
                    data=pdf_keu_bytes,
                    file_name=f"Keuangan_Pratama_Course_{now_wib.strftime('%Y-%m-%d')}.pdf",
                    mime="application/pdf",
                    type="primary",
                    width="stretch"
                )
        else:
            st.subheader("Rekap Bukti Pembayaran")

        if df_keuangan.empty:
            st.info("Belum ada data bukti pembayaran.")
        else:
            st.dataframe(
                df_keuangan[KOLOM_KEUANGAN_INTI].iloc[::-1].reset_index(drop=True),
                width="stretch",
                hide_index=True
            )

            with st.expander("Pratonton Bukti Pembayaran & Hapus Baris", expanded=False):
                for idx_k, row_k in df_keuangan.iloc[::-1].iterrows():
                    nama_f_bukti = str(row_k.get("Bukti Pembayaran", "")).strip()
                    p_bukti = os.path.join(BUKTI_BAYAR_DIR, os.path.basename(nama_f_bukti))
                    with st.container(border=True):
                        cb1, cb2, cb3 = st.columns([1, 2.2, 0.8])
                        with cb1:
                            if nama_f_bukti and os.path.exists(p_bukti) and os.path.splitext(p_bukti)[1].lower() in (".jpg", ".jpeg", ".png", ".webp"):
                                st.image(p_bukti, caption=nama_f_bukti, width=150)
                            else:
                                st.caption(nama_f_bukti or "-")
                        with cb2:
                            st.markdown(f"**{row_k['Nama Anak']}** — Tanggal: **{row_k['Tanggal']}**")
                            st.caption(f"Bukti: {nama_f_bukti}")
                        with cb3:
                            if st.button("Hapus", key=f"del_keu_{idx_k}", type="secondary"):
                                if nama_f_bukti and os.path.exists(p_bukti) and os.path.isfile(p_bukti):
                                    try:
                                        os.remove(p_bukti)
                                    except OSError:
                                        pass
                                df_keuangan = df_keuangan.drop(index=idx_k).reset_index(drop=True)
                                df_keuangan.to_csv(KEUANGAN_CSV_PATH, index=False)
                                gdrive_upload_file(KEUANGAN_CSV_PATH)
                                st.success("Data bukti pembayaran dihapus.")
                                st.rerun()

elif menu_aktif == "Presensi":
    st.title("Presensi — Ambil Foto Absen")
    st.caption("Cukup ambil foto absen: Nama, Jenis Kelas, Jam Presensi (WIB), dan Status Kehadiran otomatis menyesuaikan dari database.")

    wajib_cek_lokasi = role_aktif == "Tutor"
    lat_aktif = st.session_state.gps_lat
    lon_aktif = st.session_state.gps_lon
    area_tutor_aktif = st.session_state.area_tutor_pilihan
    di_dalam_area_tutor = cek_area_tutor(lat_aktif, lon_aktif, area_tutor_aktif)

    if wajib_cek_lokasi:
        with st.container(border=True):
            st.subheader("Validasi Koordinat Area Presensi Tutor")
            area_tutor_aktif = st.radio(
                "Pilih Area Presensi Tutor",
                options=OPSI_AREA_TUTOR,
                index=OPSI_AREA_TUTOR.index(area_tutor_aktif) if area_tutor_aktif in OPSI_AREA_TUTOR else 0,
                horizontal=True,
                key="radio_area_presensi_tutor"
            )
            st.session_state.area_tutor_pilihan = area_tutor_aktif

            titik_aktif = AREA_KOORDINAT_TUTOR_MAP[area_tutor_aktif]
            titik_teks = " • ".join(f"({lat_p:.6f}, {lon_p:.6f})" for lat_p, lon_p in titik_aktif)
            st.caption(f"**Titik Koordinat {area_tutor_aktif}:** {titik_teks}")
            render_komponen_gps_tutor()

            with st.expander("Input / Koreksi Koordinat Manual (Cadangan bila GPS browser diblokir)", expanded=False):
                cg1, cg2 = st.columns(2)
                with cg1:
                    lat_man = st.number_input(
                        "Latitude",
                        value=float(lat_aktif) if lat_aktif is not None else titik_aktif[0][0],
                        format="%.6f",
                        step=0.000010,
                        key="tutor_lat_manual"
                    )
                with cg2:
                    lon_man = st.number_input(
                        "Longitude",
                        value=float(lon_aktif) if lat_aktif is not None else titik_aktif[0][1],
                        format="%.6f",
                        step=0.000010,
                        key="tutor_lon_manual"
                    )
                if st.button("Gunakan Koordinat Manual Ini", key="btn_pakai_latlon_manual"):
                    st.session_state.gps_lat = float(lat_man)
                    st.session_state.gps_lon = float(lon_man)
                    lat_aktif = float(lat_man)
                    lon_aktif = float(lon_man)
                    st.rerun()

            if lat_aktif is not None and lon_aktif is not None:
                acc_teks = f" (±{st.session_state.gps_acc:.1f} m)" if st.session_state.gps_acc else ""
                if di_dalam_area_tutor:
                    st.success(
                        f"Lokasi **DI DALAM** area **{area_tutor_aktif}**: `{lat_aktif:.6f}, {lon_aktif:.6f}`{acc_teks}"
                    )
                else:
                    st.error(
                        f"Lokasi **DI LUAR** area **{area_tutor_aktif}**: `{lat_aktif:.6f}, {lon_aktif:.6f}`{acc_teks}. "
                        "Presensi Tutor tidak dapat dilakukan di luar area yang dipilih."
                    )
            else:
                st.warning("Koordinat lokasi belum terbaca. Izinkan akses lokasi di browser atau klik **Ambil / Perbarui Lokasi GPS**.")

    if recognizer is None or not id_to_nama:
        st.warning("Database wajah masih kosong. Silakan buka menu **Daftar Diri** di sidebar terlebih dahulu.")
    else:
        col_p1, col_p2 = st.columns([1.2, 1], gap="large")

        with col_p1:
            st.subheader("Ambil Foto Absen")
            foto_absen = st.camera_input("Ambil Foto Absen", key="cam_presensi")

            if foto_absen is not None:
                raw_bytes = foto_absen.getvalue()
                img_hash = hash(raw_bytes)

                if st.session_state.last_hash != img_hash:
                    pil_img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
                    img_bgr = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)

                    hasil = cocokkan_wajah(
                        img_bgr, recognizer, id_to_nama, nama_to_path, ref_vecs_per_nama, kelas_per_nama
                    )
                    is_cocok = hasil["skor"] >= batas_cocok
                    is_tutor_record = (role_aktif == "Tutor") or (hasil["jenis_kelas"] == "Tutor")

                    if is_tutor_record and (lat_aktif is None or lon_aktif is None):
                        lokasi_valid = False
                        alasan_lokasi = "Koordinat GPS belum tersedia / izin lokasi belum diberikan."
                    elif is_tutor_record:
                        lokasi_valid = cek_area_tutor(lat_aktif, lon_aktif, area_tutor_aktif)
                        alasan_lokasi = (
                            f"Koordinat ({lat_aktif:.6f}, {lon_aktif:.6f}) berada di luar area '{area_tutor_aktif}'."
                            if not lokasi_valid else ""
                        )
                    else:
                        lokasi_valid = True
                        alasan_lokasi = ""

                    now_wib = waktu_wib_sekarang()
                    tgl_str = now_wib.strftime("%Y-%m-%d")
                    jam_str = now_wib.strftime("%H:%M:%S")

                    if is_cocok and lokasi_valid and st.session_state.saved_hash != img_hash:
                        df_rekap = simpan_presensi(
                            df_rekap,
                            hasil["nama"],
                            hasil["jenis_kelas"],
                            hasil["skor"],
                            raw_bytes,
                            now_wib
                        )
                        st.session_state.saved_hash = img_hash

                    st.session_state.last_result = {
                        "hash": img_hash,
                        "cocok": is_cocok,
                        "lokasi_valid": lokasi_valid,
                        "area_tutor": area_tutor_aktif if is_tutor_record else None,
                        "alasan_lokasi": alasan_lokasi,
                        "is_tutor": is_tutor_record,
                        "lat": lat_aktif,
                        "lon": lon_aktif,
                        "nama_terdekat": hasil["nama"],
                        "jenis_kelas": hasil["jenis_kelas"],
                        "skor": hasil["skor"],
                        "tanggal": tgl_str,
                        "jam": jam_str,
                        "now_wib": now_wib,
                        "foto_db": hasil["path"],
                        "foto_cam": raw_bytes,
                        "preview_rgb": hasil["preview_rgb"]
                    }
                    st.session_state.last_hash = img_hash

        with col_p2:
            st.subheader("Status Pencocokan")
            res = st.session_state.last_result
            if res is None:
                st.info("Ambil foto absen melalui kamera untuk mencatat kehadiran otomatis.")
            elif res["cocok"] and res.get("lokasi_valid", True):
                info_area = f" [{res['area_tutor']}]" if res.get("area_tutor") else ""
                st.success(
                    f"**{res['nama_terdekat']}** — Kelas: **{res['jenis_kelas']}**{info_area} — "
                    f"Status: **Hadir** ({res['tanggal']} {res['jam']} WIB | Kemiripan: {res['skor']}%)"
                )
                c1, c2 = st.columns(2)
                with c1:
                    st.image(res["preview_rgb"], caption="Foto Absen", width="stretch")
                with c2:
                    st.image(res["foto_db"], caption=f"Database: {res['nama_terdekat']}", width="stretch")
            elif res["cocok"] and not res.get("lokasi_valid", True):
                st.error(
                    f"**Presensi Ditolak (Di Luar Area Koordinat Tutor)** — Wajah cocok dengan **{res['nama_terdekat']}**, "
                    f"tetapi {res.get('alasan_lokasi', 'koordinat tidak sesuai.')}"
                )
                st.image(res["preview_rgb"], caption="Foto Absen (Lokasi Tidak Sesuai)", width=260)
            else:
                st.warning(
                    f"**Tidak Cocok** — Kemiripan tertinggi ({res['skor']}%) di bawah batas ({batas_cocok}%). "
                    "Wajah belum cocok dengan database."
                )
                st.image(res["preview_rgb"], caption="Foto Absen (Tidak Cocok)", width=260)

    st.divider()

    if role_aktif != "Siswa":
        col_judul, col_dl = st.columns([3, 1])
        with col_judul:
            st.subheader("Rekap Kehadiran (Dikelompokkan Per Tanggal)")
        with col_dl:
            pdf_data = buat_file_pdf_per_jenis_kelas(df_rekap)
            tgl_unduh = waktu_wib_sekarang().strftime("%Y-%m-%d")
            st.download_button(
                label="Download PDF (.pdf)",
                data=pdf_data,
                file_name=f"Presensi_Pratama_Course_{tgl_unduh}.pdf",
                mime="application/pdf",
                type="primary",
                width="stretch"
            )
    else:
        st.subheader("Rekap Kehadiran (Dikelompokkan Per Tanggal)")

    if df_rekap.empty:
        st.info("Belum ada data rekap kehadiran.")
    else:
        daftar_tanggal = sorted(df_rekap["Tanggal"].astype(str).unique(), reverse=True)
        c_flt1, c_flt2 = st.columns(2)
        with c_flt1:
            filter_tgl = st.selectbox("Filter Kelompok Tanggal", options=["Semua Tanggal"] + daftar_tanggal)
        with c_flt2:
            filter_kelas = st.selectbox("Filter Jenis Kelas", options=["Semua Kelas"] + JENIS_KELAS_OPSI)

        if role_aktif == "Administrator":
            with st.expander("Hapus Data Rekap Kehadiran", expanded=False):
                df_dengan_idx = df_rekap.reset_index().rename(columns={"index": "Baris"})
                label_baris = {
                    int(row["Baris"]): (
                        f"#{int(row['Baris']) + 1} | {row['Tanggal']} {row['Jam Presensi']} — "
                        f"{row['Nama']} [{row['Jenis Kelas']}] ({row['Status Kehadiran']})"
                    )
                    for _, row in df_dengan_idx.iloc[::-1].iterrows()
                }
                baris_dipilih = st.multiselect(
                    "Pilih baris yang ingin dihapus:",
                    options=list(label_baris.keys()),
                    format_func=lambda idx_val: label_baris[idx_val]
                )
                if st.button("Hapus Baris Terpilih", type="secondary", disabled=not baris_dipilih):
                    for idx_val in baris_dipilih:
                        if idx_val in df_rekap.index:
                            hapus_bukti_foto(df_rekap.loc[idx_val, "Bukti Foto"])
                    df_rekap = df_rekap.drop(index=baris_dipilih).reset_index(drop=True)
                    tulis_csv_aman(df_rekap, CSV_PATH)
                    st.success(f"{len(baris_dipilih)} baris rekap berhasil dihapus.")
                    st.rerun()

                if daftar_tanggal:
                    c_ht1, c_ht2 = st.columns([2, 1])
                    with c_ht1:
                        tgl_hapus = st.selectbox(
                            "Atau hapus seluruh data pada tanggal:",
                            options=daftar_tanggal,
                            key="tgl_hapus_select"
                        )
                    with c_ht2:
                        st.write("")
                        st.write("")
                        if st.button("Hapus Tanggal Ini", key="btn_hapus_tgl"):
                            mask_tgl = df_rekap["Tanggal"].astype(str) == str(tgl_hapus)
                            for _, r_del in df_rekap[mask_tgl].iterrows():
                                hapus_bukti_foto(r_del["Bukti Foto"])
                            df_rekap = df_rekap[~mask_tgl].reset_index(drop=True)
                            tulis_csv_aman(df_rekap, CSV_PATH)
                            st.success(f"Seluruh rekap tanggal **{tgl_hapus}** berhasil dihapus.")
                            st.rerun()

        df_tampil = df_rekap.copy()
        if filter_kelas != "Semua Kelas":
            df_tampil = df_tampil[df_tampil["Jenis Kelas"] == filter_kelas]

        tanggal_tampil = daftar_tanggal if filter_tgl == "Semua Tanggal" else [filter_tgl]
        for tgl in tanggal_tampil:
            sub_df = df_tampil[df_tampil["Tanggal"].astype(str) == str(tgl)][KOLOM_PDF_PRESENSI].copy()
            sub_df = sub_df.iloc[::-1].reset_index(drop=True)
            if sub_df.empty:
                continue
            with st.container(border=True):
                st.markdown(f"**Tanggal: {tgl}** ({len(sub_df)} catatan)")
                st.dataframe(sub_df, width="stretch", hide_index=True)
