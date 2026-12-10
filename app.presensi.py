import io
import os
from datetime import datetime
import cv2
import numpy as np
import pandas as pd
import streamlit as st
from PIL import Image

st.set_page_config(
    page_title="Presensi Kamera - Pratama Course",
    layout="wide"
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FOTO_DB_DIR = os.path.join(BASE_DIR, "Siswa Les")
LOG_DIR = os.path.join(BASE_DIR, "log_presensi")
CSV_PATH = os.path.join(LOG_DIR, "rekap_presensi.csv")
LOGO_PATH = os.path.join(BASE_DIR, "Logo Les.jpg")

os.makedirs(FOTO_DB_DIR, exist_ok=True)
os.makedirs(LOG_DIR, exist_ok=True)

FACE_CASCADE = cv2.CascadeClassifier(
    cv2.data.haarcascades + "haarcascade_frontalface_default.xml"
)


def siapkan_fitur_wajah(img_bgr: np.ndarray, ukuran=(160, 160)) -> np.ndarray:
    """Mengambil area wajah (atau bagian tengah jika wajah tidak terdeteksi) lalu menormalisasinya."""
    h_orig, w_orig = img_bgr.shape[:2]
    if w_orig > 640:
        skala = 640 / w_orig
        img_bgr = cv2.resize(img_bgr, (640, int(h_orig * skala)))

    gray = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
    faces = FACE_CASCADE.detectMultiScale(
        cv2.equalizeHist(gray),
        scaleFactor=1.1,
        minNeighbors=4,
        minSize=(50, 50)
    )

    if len(faces) > 0:
        x, y, w, h = max(faces, key=lambda r: r[2] * r[3])
        crop = gray[y:y + h, x:x + w]
    else:
        h, w = gray.shape[:2]
        ch, cw = int(h * 0.65), int(w * 0.65)
        y0, x0 = (h - ch) // 2, (w - cw) // 2
        crop = gray[y0:y0 + ch, x0:x0 + cw]

    return cv2.resize(cv2.equalizeHist(crop), ukuran)


@st.cache_resource(show_spinner="Memuat database foto siswa...")
def muat_database_foto(folder_db: str):
    """Membaca semua foto di folder Siswa Les dan memakai nama file sebagai nama siswa."""
    ekstensi_valid = (".jpg", ".jpeg", ".png", ".webp")
    file_list = sorted([
        f for f in os.listdir(folder_db)
        if f.lower().endswith(ekstensi_valid)
    ])

    data_siswa = []
    for nama_file in file_list:
        nama_siswa = os.path.splitext(nama_file)[0].strip()
        full_path = os.path.join(folder_db, nama_file)

        img_arr = np.fromfile(full_path, dtype=np.uint8)
        img_bgr = cv2.imdecode(img_arr, cv2.IMREAD_COLOR)
        if img_bgr is None:
            continue

        fitur = siapkan_fitur_wajah(img_bgr)
        hist = cv2.calcHist([fitur], [0], None, [64], [0, 256])
        cv2.normalize(hist, hist)

        data_siswa.append({
            "nama": nama_siswa,
            "path": full_path,
            "fitur": fitur,
            "hist": hist
        })

    return data_siswa


def cocokkan_dengan_database(img_bgr: np.ndarray, data_siswa: list):
    """Mencocokkan foto kamera ke database foto siswa dan mengembalikan kecocokan terbaik."""
    fitur_cam = siapkan_fitur_wajah(img_bgr)
    hist_cam = cv2.calcHist([fitur_cam], [0], None, [64], [0, 256])
    cv2.normalize(hist_cam, hist_cam)

    cam_f = fitur_cam.astype(np.float32)

    terbaik = None
    skor_terbaik = -1.0

    for item in data_siswa:
        db_f = item["fitur"].astype(np.float32)
        # Selisih intensitas piksel (0 = identik)
        mae = float(np.mean(np.abs(cam_f - db_f)))
        skor_piksel = max(0.0, 100.0 - (mae * 1.45))

        # Korelasi histogram (-1 s/d 1 -> dikonversi ke 0 s/d 100)
        corr = float(cv2.compareHist(hist_cam, item["hist"], cv2.HISTCMP_CORREL))
        skor_hist = max(0.0, min(100.0, ((corr + 1.0) / 2.0) * 100.0))

        # Gabungan bobot kemiripan
        skor_gabungan = round((0.65 * skor_piksel) + (0.35 * skor_hist), 1)
        if skor_gabungan > skor_terbaik:
            skor_terbaik = skor_gabungan
            terbaik = item

    return terbaik, skor_terbaik


def buat_file_excel(df: pd.DataFrame) -> bytes:
    """Membuat file Excel (.xlsx) dari rekap kehadiran."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Presensi")
        ws = writer.sheets["Presensi"]
        for col_cells in ws.columns:
            lebar_maks = max(len(str(cell.value or "")) for cell in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = max(lebar_maks + 4, 14)
    return output.getvalue()


if os.path.exists(LOGO_PATH):
    st.sidebar.image(LOGO_PATH, width="stretch")

st.sidebar.title("Pengaturan Presensi")
ambang_cocok = st.sidebar.slider(
    "Batas Minimal Kemiripan (%)",
    min_value=40.0,
    max_value=95.0,
    value=68.0,
    step=1.0,
    help="Jika kemiripan di bawah batas ini, hasil akan ditandai Tidak Cocok."
)

st.title("Presensi Kamera — Pratama Course")
st.caption("Ambil foto lewat kamera → Cocokkan dengan database foto → Mirip = Hadir (sesuai nama file), Beda/Tidak Mirip = Tidak Cocok.")

data_siswa = muat_database_foto(FOTO_DB_DIR)
if not data_siswa:
    st.error(f"Tidak ada foto di folder `{FOTO_DB_DIR}`.")
    st.stop()

st.sidebar.info(f"Total Foto Database: **{len(data_siswa)} siswa**")

kolom_rekap = ["Tanggal", "Jam", "Nama Siswa", "Status", "Kemiripan (%)", "Bukti Foto"]
if os.path.exists(CSV_PATH):
    df_rekap = pd.read_csv(CSV_PATH)
    for col in kolom_rekap:
        if col not in df_rekap.columns:
            df_rekap[col] = ""
    df_rekap = df_rekap[kolom_rekap]
else:
    df_rekap = pd.DataFrame(columns=kolom_rekap)
    df_rekap.to_csv(CSV_PATH, index=False)

if "last_hash" not in st.session_state:
    st.session_state.last_hash = None
if "last_result" not in st.session_state:
    st.session_state.last_result = None

col_cam, col_info = st.columns([1.2, 1], gap="large")

with col_cam:
    st.subheader("1. Ambil Gambar Melalui Kamera")
    foto_kamera = st.camera_input("Ambil Foto Siswa")

    if foto_kamera is not None:
        raw_bytes = foto_kamera.getvalue()
        img_hash = hash(raw_bytes)

        if st.session_state.last_hash != img_hash:
            pil_img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
            img_bgr = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)

            cocok, skor = cocokkan_dengan_database(img_bgr, data_siswa)
            is_cocok = (cocok is not None) and (skor >= ambang_cocok)

            now = datetime.now()
            tgl_str = now.strftime("%Y-%m-%d")
            jam_str = now.strftime("%H:%M:%S")
            stamp = now.strftime("%Y%m%d_%H%M%S")

            if is_cocok:
                nama_tampil = cocok["nama"]
                status_tampil = "Hadir"
                nama_aman = "".join(
                    c if c.isalnum() or c in (" ", "_", "-") else "_" for c in nama_tampil
                ).strip().replace(" ", "_")
                nama_bukti = f"{nama_aman}_{stamp}.jpg"
                path_bukti = os.path.join(LOG_DIR, nama_bukti)

                with open(path_bukti, "wb") as f:
                    f.write(raw_bytes)

                baris_baru = pd.DataFrame([{
                    "Tanggal": tgl_str,
                    "Jam": jam_str,
                    "Nama Siswa": nama_tampil,
                    "Status": "Hadir",
                    "Kemiripan (%)": skor,
                    "Bukti Foto": nama_bukti
                }])

                df_rekap = pd.concat([df_rekap, baris_baru], ignore_index=True)
                df_rekap.to_csv(CSV_PATH, index=False)

                st.session_state.last_result = {
                    "cocok": True,
                    "nama": nama_tampil,
                    "status": "Hadir",
                    "skor": skor,
                    "tanggal": tgl_str,
                    "jam": jam_str,
                    "foto_db": cocok["path"],
                    "foto_cam": raw_bytes
                }
            else:
                st.session_state.last_result = {
                    "cocok": False,
                    "nama": "Tidak Cocok",
                    "status": "Tidak Cocok",
                    "skor": skor,
                    "tanggal": tgl_str,
                    "jam": jam_str,
                    "foto_db": cocok["path"] if cocok else None,
                    "foto_cam": raw_bytes
                }

            st.session_state.last_hash = img_hash

with col_info:
    st.subheader("2. Hasil Pencocokan & Status")
    res = st.session_state.last_result
    if res is None:
        st.info("Ambil foto melalui kamera untuk mencatat kehadiran.")
    elif res["cocok"]:
        st.success(
            f"**{res['nama']}** — Status: **{res['status']}** "
            f"({res['tanggal']} {res['jam']} | Kemiripan: {res['skor']}%)"
        )
        c1, c2 = st.columns(2)
        with c1:
            st.image(res["foto_cam"], caption="Foto Kamera", width="stretch")
        with c2:
            st.image(res["foto_db"], caption=f"Database: {res['nama']}", width="stretch")
    else:
        st.error(
            f"**Tidak Cocok** — Foto yang diambil beda / tidak cukup mirip dengan database "
            f"(Kemiripan tertinggi: {res['skor']}% < batas {ambang_cocok}%)."
        )
        st.image(res["foto_cam"], caption="Foto Kamera (Tidak Cocok)", width=280)

st.divider()

col_judul, col_dl = st.columns([3, 1])
with col_judul:
    st.subheader("Rekap Kehadiran")
with col_dl:
    excel_data = buat_file_excel(df_rekap)
    st.download_button(
        label="Download Excel (.xlsx)",
        data=excel_data,
        file_name=f"Presensi_Pratama_Course_{datetime.now().strftime('%Y-%m-%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch"
    )

st.dataframe(df_rekap.iloc[::-1], width="stretch", hide_index=True)