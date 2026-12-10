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


def ambil_crop_wajah(img_bgr: np.ndarray, ukuran=(128, 128)):
    """Mendeteksi wajah & mengambil area wajah (mengurangi latar belakang/baju)."""
    h_orig, w_orig = img_bgr.shape[:2]
    if w_orig > 540:
        skala = 540 / w_orig
        img_bgr = cv2.resize(img_bgr, (540, int(h_orig * skala)))

    gray = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    gray_norm = clahe.apply(gray)

    faces = FACE_CASCADE.detectMultiScale(
        gray_norm,
        scaleFactor=1.12,
        minNeighbors=4,
        minSize=(45, 45)
    )

    if len(faces) > 0:
        x, y, w, h = max(faces, key=lambda r: r[2] * r[3])
        pad_x = int(w * 0.12)
        pad_y = int(h * 0.08)
        x1 = max(0, x + pad_x)
        y1 = max(0, y + pad_y)
        x2 = min(gray_norm.shape[1], x + w - pad_x)
        y2 = min(gray_norm.shape[0], y + h - pad_y)
        if x2 > x1 and y2 > y1:
            return cv2.resize(gray_norm[y1:y2, x1:x2], ukuran), True

    h, w = gray_norm.shape[:2]
    ch, cw = int(h * 0.58), int(w * 0.58)
    y0, x0 = max(0, (h - ch) // 2), max(0, (w - cw) // 2)
    return cv2.resize(gray_norm[y0:y0 + ch, x0:x0 + cw], ukuran), False


@st.cache_resource(show_spinner="Memuat database foto siswa...")
def bangun_model_wajah(folder_db: str):
    ekstensi_valid = (".jpg", ".jpeg", ".png", ".webp")
    file_list = sorted([
        f for f in os.listdir(folder_db)
        if f.lower().endswith(ekstensi_valid)
    ])

    samples = []
    labels = []
    id_to_nama = {}
    nama_to_path = {}
    ref_vecs = {}

    label_idx = 0
    for nama_file in file_list:
        nama_siswa = os.path.splitext(nama_file)[0].strip()
        full_path = os.path.join(folder_db, nama_file)

        img_arr = np.fromfile(full_path, dtype=np.uint8)
        img_bgr = cv2.imdecode(img_arr, cv2.IMREAD_COLOR)
        if img_bgr is None:
            continue

        wajah, _ = ambil_crop_wajah(img_bgr)
        samples.append(wajah)
        labels.append(label_idx)
        samples.append(cv2.flip(wajah, 1))
        labels.append(label_idx)

        id_to_nama[label_idx] = nama_siswa
        nama_to_path[nama_siswa] = full_path

        vec = wajah.astype(np.float32).flatten()
        vec = vec - np.mean(vec)
        ref_vecs[nama_siswa] = vec / (np.linalg.norm(vec) + 1e-6)
        label_idx += 1

    if not samples:
        return None, {}, {}, {}

    recognizer = cv2.face.LBPHFaceRecognizer_create(
        radius=1, neighbors=8, grid_x=8, grid_y=8
    )
    recognizer.train(samples, np.array(labels))
    return recognizer, id_to_nama, nama_to_path, ref_vecs


def cocokkan_wajah(img_bgr: np.ndarray, recognizer, id_to_nama: dict, nama_to_path: dict, ref_vecs: dict):
    wajah_cam, terdeteksi = ambil_crop_wajah(img_bgr)
    label_id, lbph_dist = recognizer.predict(wajah_cam)
    nama_cocok = id_to_nama[label_id]

    vec_cam = wajah_cam.astype(np.float32).flatten()
    vec_cam = vec_cam - np.mean(vec_cam)
    vec_cam = vec_cam / (np.linalg.norm(vec_cam) + 1e-6)

    cos_sim = float(np.dot(vec_cam, ref_vecs[nama_cocok]))  # -1 s/d 1
    skor_cos = max(0.0, min(100.0, ((cos_sim + 0.1) / 1.1) * 100.0))
    skor_lbph = max(0.0, min(100.0, ((130.0 - float(lbph_dist)) / 85.0) * 100.0))

    skor_akhir = round((0.60 * skor_lbph) + (0.40 * skor_cos), 1)
    if not terdeteksi:
        skor_akhir = round(skor_akhir * 0.75, 1)

    return {
        "nama": nama_cocok,
        "path": nama_to_path[nama_cocok],
        "skor": skor_akhir,
        "terdeteksi": terdeteksi
    }


def buat_file_excel(df: pd.DataFrame) -> bytes:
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

st.sidebar.title("Pengaturan")
batas_cocok = st.sidebar.slider(
    "Batas Minimal Kemiripan (%)",
    min_value=20.0,
    max_value=90.0,
    value=42.0,
    step=1.0,
    help="Sesuaikan jika foto siswa asli sering ditolak atau foto orang lain sering dianggap cocok."
)

st.title("Presensi Kamera — Pratama Course")
st.caption("Ambil foto lewat kamera → Cocokkan wajah dengan database Siswa Les → Mirip = Hadir (sesuai nama file), Beda = Tidak Cocok.")

recognizer, id_to_nama, nama_to_path, ref_vecs = bangun_model_wajah(FOTO_DB_DIR)
if recognizer is None or not id_to_nama:
    st.error(f"Tidak ada foto di folder `{FOTO_DB_DIR}`.")
    st.stop()

st.sidebar.info(f"Database Siswa: **{len(id_to_nama)} orang**")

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

            hasil = cocokkan_wajah(img_bgr, recognizer, id_to_nama, nama_to_path, ref_vecs)
            is_cocok = hasil["skor"] >= batas_cocok

            now = datetime.now()
            tgl_str = now.strftime("%Y-%m-%d")
            jam_str = now.strftime("%H:%M:%S")
            stamp = now.strftime("%Y%m%d_%H%M%S")

            if is_cocok:
                nama_tampil = hasil["nama"]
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
                    "Kemiripan (%)": hasil["skor"],
                    "Bukti Foto": nama_bukti
                }])

                df_rekap = pd.concat([df_rekap, baris_baru], ignore_index=True)
                df_rekap.to_csv(CSV_PATH, index=False)

                st.session_state.last_result = {
                    "cocok": True,
                    "nama": nama_tampil,
                    "status": "Hadir",
                    "skor": hasil["skor"],
                    "tanggal": tgl_str,
                    "jam": jam_str,
                    "foto_db": hasil["path"],
                    "foto_cam": raw_bytes
                }
            else:
                st.session_state.last_result = {
                    "cocok": False,
                    "nama": "Tidak Cocok",
                    "status": "Tidak Cocok",
                    "skor": hasil["skor"],
                    "terdekat": hasil["nama"],
                    "tanggal": tgl_str,
                    "jam": jam_str,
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
            f"**Tidak Cocok** — Kemiripan tertinggi ({res['skor']}%) di bawah batas ({batas_cocok}%)."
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