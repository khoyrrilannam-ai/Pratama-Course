import io
import os
import shutil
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


def deteksi_dan_crop_wajah(img_bgr: np.ndarray, ukuran=(128, 128)):
    """Mengesan wajah & mengembalikan potongan wajah ternormalisasi + pratonton berbingkai."""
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

    preview_bgr = img_bgr.copy()
    if len(faces) > 0:
        x, y, w, h = max(faces, key=lambda r: r[2] * r[3])
        cv2.rectangle(preview_bgr, (x, y), (x + w, y + h), (0, 220, 90), 2)

        pad_x = int(w * 0.14)
        pad_y = int(h * 0.10)
        x1 = max(0, x + pad_x)
        y1 = max(0, y + pad_y)
        x2 = min(gray_norm.shape[1], x + w - pad_x)
        y2 = min(gray_norm.shape[0], y + h - pad_y)
        if x2 > x1 and y2 > y1:
            crop = cv2.resize(gray_norm[y1:y2, x1:x2], ukuran)
            return crop, True, cv2.cvtColor(preview_bgr, cv2.COLOR_BGR2RGB)

    h, w = gray_norm.shape[:2]
    ch, cw = int(h * 0.55), int(w * 0.55)
    y0, x0 = max(0, (h - ch) // 2), max(0, (w - cw) // 2)
    cv2.rectangle(preview_bgr, (x0, y0), (x0 + cw, y0 + ch), (255, 180, 0), 2)
    crop = cv2.resize(gray_norm[y0:y0 + ch, x0:x0 + cw], ukuran)
    return crop, False, cv2.cvtColor(preview_bgr, cv2.COLOR_BGR2RGB)


def ekstrak_nama_dari_item(item_name: str) -> str:
    """Menyokong format fail 'Nama Siswa.jpg' atau sub-folder 'Nama Siswa/'."""
    base = os.path.splitext(item_name)[0].strip()
    for akhiran in ("_depan", "_kiri", "_kanan", "_1", "_2", "_3"):
        if base.lower().endswith(akhiran):
            base = base[: -len(akhiran)].strip()
    return base.replace("_", " ").strip()


def kumpul_sampel_database(folder_db: str):
    """Mengumpul semua sampel foto rujukan per nama pelajar (sama ada fail terus atau sub-folder)."""
    ekstensi_valid = (".jpg", ".jpeg", ".png", ".webp")
    rekod_per_nama = {}

    for entri in sorted(os.listdir(folder_db)):
        penuh = os.path.join(folder_db, entri)
        if os.path.isdir(penuh):
            nama_pelajar = entri.replace("_", " ").strip()
            if not nama_pelajar:
                continue
            for f in sorted(os.listdir(penuh)):
                if f.lower().endswith(ekstensi_valid):
                    rekod_per_nama.setdefault(nama_pelajar, []).append(os.path.join(penuh, f))
        elif entri.lower().endswith(ekstensi_valid):
            nama_pelajar = ekstrak_nama_dari_item(entri)
            if not nama_pelajar:
                continue
            rekod_per_nama.setdefault(nama_pelajar, []).append(penuh)

    return rekod_per_nama


@st.cache_resource(show_spinner="Memuat pangkalan data wajah...")
def bangun_model_wajah(folder_db: str, _versi_db: int):
    rekod_per_nama = kumpul_sampel_database(folder_db)

    samples = []
    labels = []
    id_to_nama = {}
    nama_to_path = {}
    ref_vecs_per_nama = {}

    label_idx = 0
    for nama_pelajar in sorted(rekod_per_nama.keys()):
        senarai_fail = rekod_per_nama[nama_pelajar]
        vektor_pelajar = []
        laluan_utama = None

        for p in senarai_fail:
            img_arr = np.fromfile(p, dtype=np.uint8)
            img_bgr = cv2.imdecode(img_arr, cv2.IMREAD_COLOR)
            if img_bgr is None:
                continue

            if laluan_utama is None:
                laluan_utama = p

            wajah, _, _ = deteksi_dan_crop_wajah(img_bgr)
            samples.append(wajah)
            labels.append(label_idx)
            samples.append(cv2.flip(wajah, 1))
            labels.append(label_idx)

            vec = wajah.astype(np.float32).flatten()
            vec = vec - np.mean(vec)
            vec_norm = vec / (np.linalg.norm(vec) + 1e-6)
            vektor_pelajar.append(vec_norm)

        if vektor_pelajar and laluan_utama:
            id_to_nama[label_idx] = nama_pelajar
            nama_to_path[nama_pelajar] = laluan_utama
            ref_vecs_per_nama[nama_pelajar] = vektor_pelajar
            label_idx += 1

    if not samples:
        return None, {}, {}, {}

    recognizer = cv2.face.LBPHFaceRecognizer_create(
        radius=1, neighbors=8, grid_x=8, grid_y=8
    )
    recognizer.train(samples, np.array(labels))
    return recognizer, id_to_nama, nama_to_path, ref_vecs_per_nama


def cocokkan_wajah(img_bgr: np.ndarray, recognizer, id_to_nama: dict, nama_to_path: dict, ref_vecs_per_nama: dict):
    wajah_cam, terdeteksi, img_kotak_rgb = deteksi_dan_crop_wajah(img_bgr)
    label_id, lbph_dist = recognizer.predict(wajah_cam)
    nama_cocok = id_to_nama[label_id]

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
        "path": nama_to_path[nama_cocok],
        "skor": skor_akhir,
        "preview_rgb": img_kotak_rgb
    }


def simpan_presensi(df_rekap: pd.DataFrame, nama_siswa: str, skor: float, raw_bytes: bytes, tgl_str: str, jam_str: str) -> pd.DataFrame:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    nama_aman = "".join(
        c if c.isalnum() or c in (" ", "_", "-") else "_" for c in nama_siswa
    ).strip().replace(" ", "_")
    nama_bukti = f"{nama_aman}_{stamp}.jpg"
    path_bukti = os.path.join(LOG_DIR, nama_bukti)

    with open(path_bukti, "wb") as f:
        f.write(raw_bytes)

    baris_baru = pd.DataFrame([{
        "Tanggal": tgl_str,
        "Jam": jam_str,
        "Nama Siswa": nama_siswa,
        "Status": "Hadir",
        "Kemiripan (%)": skor,
        "Bukti Foto": nama_bukti
    }])

    df_baru = pd.concat([df_rekap, baris_baru], ignore_index=True)
    df_baru.to_csv(CSV_PATH, index=False)
    return df_baru


def buat_file_excel(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Presensi")
        ws = writer.sheets["Presensi"]
        for col_cells in ws.columns:
            lebar_maks = max(len(str(cell.value or "")) for cell in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = max(lebar_maks + 4, 14)
    return output.getvalue()


if "versi_db" not in st.session_state:
    st.session_state.versi_db = 0
if "last_hash" not in st.session_state:
    st.session_state.last_hash = None
if "last_result" not in st.session_state:
    st.session_state.last_result = None
if "saved_hash" not in st.session_state:
    st.session_state.saved_hash = None

if os.path.exists(LOGO_PATH):
    st.sidebar.image(LOGO_PATH, width="stretch")

st.sidebar.title("Menu")
menu_aktif = st.sidebar.radio(
    "Pilih Menu",
    options=["Presensi", "Daftar Diri"],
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

recognizer, id_to_nama, nama_to_path, ref_vecs_per_nama = bangun_model_wajah(
    FOTO_DB_DIR, st.session_state.versi_db
)
daftar_nama_siswa = sorted(list(nama_to_path.keys()))
st.sidebar.info(f"Pangkalan Data Terdaftar: **{len(daftar_nama_siswa)} orang**")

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

if menu_aktif == "Daftar Diri":
    st.title("Daftar Diri — Imbasan Wajah Pelbagai Sudut")
    st.caption("Ambil beberapa pose (Hadap Depan, Tengok Kiri, Tengok Kanan) supaya pengecaman lebih stabil.")

    nama_daftar = st.text_input("Nama Lengkap Pelajar")
    st.markdown("**Ambil Foto Sudut Wajah (boleh ambil satu atau ketiga-tiganya):**")

    c_depan, c_kiri, c_kanan = st.columns(3, gap="medium")
    with c_depan:
        foto_depan = st.camera_input("1. Hadap Depan", key="scan_depan")
    with c_kiri:
        foto_kiri = st.camera_input("2. Tengok Kiri Sedikit", key="scan_kiri")
    with c_kanan:
        foto_kanan = st.camera_input("3. Tengok Kanan Sedikit", key="scan_kanan")

    foto_terkumpul = [
        ("depan", foto_depan),
        ("kiri", foto_kiri),
        ("kanan", foto_kanan),
    ]
    ada_foto = [f for _, f in foto_terkumpul if f is not None]

    if ada_foto:
        st.markdown("**Pratonton Imbasan Wajah:**")
        cols_prev = st.columns(len(ada_foto))
        for idx, (label_sudut, f_obj) in enumerate([(s, f) for s, f in foto_terkumpul if f is not None]):
            pil_s = Image.open(io.BytesIO(f_obj.getvalue())).convert("RGB")
            bgr_s = cv2.cvtColor(np.array(pil_s), cv2.COLOR_RGB2BGR)
            _, ok_wajah, prev_rgb = deteksi_dan_crop_wajah(bgr_s)
            with cols_prev[idx]:
                st.image(prev_rgb, caption=f"Sudut: {label_sudut}", width="stretch")
                if ok_wajah:
                    st.caption("Wajah dikesan")
                else:
                    st.caption("Wajah kurang jelas")

    if st.button("Simpan Semua Sudut ke Pangkalan Data", type="primary"):
        nama_bersih = " ".join(nama_daftar.strip().split())
        nama_aman = "".join(
            c if c.isalnum() or c in (" ", "_", "-") else "_" for c in nama_bersih
        ).strip()

        if not nama_aman:
            st.error("Sila isi nama pelajar terlebih dahulu.")
        elif not ada_foto:
            st.error("Ambil sekurang-kurangnya satu foto wajah terlebih dahulu.")
        else:
            # Jika dahulunya pernah ada fail tunggal 'Nama.jpg', alihkan ke sub-folder agar kemas
            fail_tunggal_lama = os.path.join(FOTO_DB_DIR, f"{nama_aman}.jpg")
            folder_pelajar = os.path.join(FOTO_DB_DIR, nama_aman)
            os.makedirs(folder_pelajar, exist_ok=True)
            if os.path.exists(fail_tunggal_lama):
                shutil.move(fail_tunggal_lama, os.path.join(folder_pelajar, f"{nama_aman}_asal.jpg"))

            jumlah_tersimpan = 0
            for label_sudut, f_obj in foto_terkumpul:
                if f_obj is not None:
                    laluan_simpan = os.path.join(folder_pelajar, f"{nama_aman}_{label_sudut}.jpg")
                    with open(laluan_simpan, "wb") as f:
                        f.write(f_obj.getvalue())
                    jumlah_tersimpan += 1

            st.session_state.versi_db += 1
            st.cache_resource.clear()
            st.success(f"**{nama_aman}** berjaya disimpan ({jumlah_tersimpan} sudut foto) ke pangkalan data.")
            st.rerun()

    st.divider()
    st.subheader("Senarai Nama di Pangkalan Data")
    if daftar_nama_siswa:
        st.write(", ".join(daftar_nama_siswa))
    else:
        st.info("Belum ada data wajah. Sila lakukan imbasan di menu **Daftar Diri**.")

else:  # menu_aktif == "Presensi"
    st.title("Presensi — Ambil Foto Absen")
    st.caption("Ambil foto absen → Padankan dengan pangkalan data Daftar Diri → Padan = Hadir, Beza = Tidak Cocok.")

    if recognizer is None or not id_to_nama:
        st.warning("Pangkalan data wajah masih kosong. Sila buka menu **Daftar Diri** di bar sisi terlebih dahulu.")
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

                    hasil = cocokkan_wajah(img_bgr, recognizer, id_to_nama, nama_to_path, ref_vecs_per_nama)
                    is_cocok = hasil["skor"] >= batas_cocok

                    now = datetime.now()
                    tgl_str = now.strftime("%Y-%m-%d")
                    jam_str = now.strftime("%H:%M:%S")

                    if is_cocok and st.session_state.saved_hash != img_hash:
                        df_rekap = simpan_presensi(df_rekap, hasil["nama"], hasil["skor"], raw_bytes, tgl_str, jam_str)
                        st.session_state.saved_hash = img_hash

                    st.session_state.last_result = {
                        "hash": img_hash,
                        "cocok": is_cocok,
                        "nama_terdekat": hasil["nama"],
                        "skor": hasil["skor"],
                        "tanggal": tgl_str,
                        "jam": jam_str,
                        "foto_db": hasil["path"],
                        "foto_cam": raw_bytes,
                        "preview_rgb": hasil["preview_rgb"]
                    }
                    st.session_state.last_hash = img_hash

        with col_p2:
            st.subheader("Status Pencocokan")
            res = st.session_state.last_result
            if res is None:
                st.info("Ambil foto absen melalui kamera untuk menyemak padanan.")
            elif res["cocok"]:
                st.success(
                    f"**{res['nama_terdekat']}** — Status: **Hadir** "
                    f"({res['tanggal']} {res['jam']} | Kemiripan: {res['skor']}%)"
                )
                c1, c2 = st.columns(2)
                with c1:
                    st.image(res["preview_rgb"], caption="Foto Absen", width="stretch")
                with c2:
                    st.image(res["foto_db"], caption=f"Pangkalan Data: {res['nama_terdekat']}", width="stretch")
            else:
                st.warning(
                    f"**Tidak Cocok** — Kemiripan tertinggi ({res['skor']}%) di bawah had ({batas_cocok}%)."
                )
                st.image(res["preview_rgb"], caption="Foto Absen (Tidak Cocok)", width=260)

                pilihan_manual = st.selectbox(
                    "Pilih Nama Manual (jika ingin direkodkan Hadir):",
                    options=daftar_nama_siswa,
                    index=daftar_nama_siswa.index(res["nama_terdekat"]) if res["nama_terdekat"] in daftar_nama_siswa else 0,
                    key=f"pilih_{res['hash']}"
                )
                if st.button("Catat Hadir", type="primary", key=f"btn_{res['hash']}"):
                    df_rekap = simpan_presensi(df_rekap, pilihan_manual, res["skor"], res["foto_cam"], res["tanggal"], res["jam"])
                    st.session_state.saved_hash = res["hash"]
                    st.success(f"**{pilihan_manual}** berjaya direkodkan **Hadir**.")
                    st.rerun()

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