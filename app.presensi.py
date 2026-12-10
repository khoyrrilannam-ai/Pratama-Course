import os
from datetime import datetime
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Presensi Online - Pratama Course",
    layout="wide"
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FOTO_REFERENSI_DIR = os.path.join(BASE_DIR, "Siswa Les")
LOG_DIR = os.path.join(BASE_DIR, "log_presensi")
CSV_PATH = os.path.join(LOG_DIR, "rekap_presensi.csv")
LOGO_PATH = os.path.join(BASE_DIR, "Logo Les.jpg")

os.makedirs(FOTO_REFERENSI_DIR, exist_ok=True)
os.makedirs(LOG_DIR, exist_ok=True)

# Tampilkan logo jika tersedia
if os.path.exists(LOGO_PATH):
    st.sidebar.image(LOGO_PATH, use_container_width=True)

st.sidebar.title("Navigasi Pratama Course")
st.sidebar.caption("Presensi Online Berbasis Kamera")

# Muat database nama & foto siswa otomatis dari folder "Siswa Les"
EKSTENSI_VALID = (".jpg", ".jpeg", ".png", ".webp")
daftar_file_foto = sorted([
    f for f in os.listdir(FOTO_REFERENSI_DIR)
    if f.lower().endswith(EKSTENSI_VALID)
])

database_siswa = {
    os.path.splitext(nama_file)[0]: os.path.join(FOTO_REFERENSI_DIR, nama_file)
    for nama_file in daftar_file_foto
}

# Load atau buat file CSV rekap presensi
kolom_rekap = ["tanggal", "jam", "nama_siswa", "status", "foto_bukti"]
if os.path.exists(CSV_PATH):
    df_rekap = pd.read_csv(CSV_PATH)
    for col in kolom_rekap:
        if col not in df_rekap.columns:
            df_rekap[col] = ""
    df_rekap = df_rekap[kolom_rekap]
else:
    df_rekap = pd.DataFrame(columns=kolom_rekap)
    df_rekap.to_csv(CSV_PATH, index=False)

st.title("Presensi Online — Pratama Course")
st.caption("Pilih nama siswa, cocokkan foto database, lalu ambil foto bukti presensi melalui kamera.")

if not database_siswa:
    st.warning(f"Tidak ada file foto siswa ditemukan di folder `{FOTO_REFERENSI_DIR}`.")
    st.stop()

st.sidebar.info(f"Total Siswa Terdaftar: **{len(database_siswa)}**")

col_kiri, col_kanan = st.columns([1, 1.35], gap="large")

with col_kiri:
    st.subheader("1. Pilih Siswa & Cek Foto")
    daftar_nama = list(database_siswa.keys())
    nama_terpilih = st.selectbox("Nama Siswa", daftar_nama)
    foto_ref_path = database_siswa[nama_terpilih]

    st.image(
        foto_ref_path,
        caption=f"Foto Database: {nama_terpilih}",
        width=250
    )

    status_presensi = st.radio(
        "Status Presensi",
        ["Hadir", "Izin", "Sakit"],
        horizontal=True
    )

with col_kanan:
    st.subheader("2. Koneksi Kamera & Simpan Presensi")
    foto_kamera = st.camera_input("Ambil Foto Bukti Presensi")

    if foto_kamera is not None:
        st.image(foto_kamera, caption="Preview Foto Kamera", width=250)

    if st.button("Simpan Presensi", type="primary", use_container_width=True):
        if status_presensi == "Hadir" and foto_kamera is None:
            st.error("Untuk status **Hadir**, ambil foto melalui kamera terlebih dahulu.")
            st.stop()

        now = datetime.now()
        tgl_str = now.strftime("%Y-%m-%d")
        jam_str = now.strftime("%H:%M:%S")
        stamp_file = now.strftime("%Y%m%d_%H%M%S")

        nama_aman = "".join(c if c.isalnum() or c in (" ", "_", "-") else "_" for c in nama_terpilih).strip().replace(" ", "_")
        path_bukti = ""

        if foto_kamera is not None:
            nama_file_bukti = f"{nama_aman}_{stamp_file}.jpg"
            path_bukti_penuh = os.path.join(LOG_DIR, nama_file_bukti)
            with open(path_bukti_penuh, "wb") as f:
                f.write(foto_kamera.getbuffer())
            path_bukti = os.path.join("log_presensi", nama_file_bukti)

        baris_baru = pd.DataFrame([{
            "tanggal": tgl_str,
            "jam": jam_str,
            "nama_siswa": nama_terpilih,
            "status": status_presensi,
            "foto_bukti": path_bukti
        }])

        df_rekap = pd.concat([df_rekap, baris_baru], ignore_index=True)
        df_rekap.to_csv(CSV_PATH, index=False)

        st.success(f"Presensi **{nama_terpilih}** ({status_presensi}) berhasil disimpan pada **{tgl_str}** pukul **{jam_str}**.")
        st.rerun()

st.divider()
st.subheader("Rekap Presensi Tersimpan")

col_f1, col_f2, col_f3 = st.columns(3)
with col_f1:
    filter_tanggal = st.text_input("Filter Tanggal (YYYY-MM-DD)", value="")
with col_f2:
    filter_nama = st.selectbox("Filter Siswa", ["Semua Siswa"] + daftar_nama)
with col_f3:
    filter_status = st.selectbox("Filter Status", ["Semua Status", "Hadir", "Izin", "Sakit"])

df_tampil = df_rekap.copy()
if not df_tampil.empty:
    if filter_tanggal.strip():
        df_tampil = df_tampil[df_tampil["tanggal"].astype(str) == filter_tanggal.strip()]
    if filter_nama != "Semua Siswa":
        df_tampil = df_tampil[df_tampil["nama_siswa"] == filter_nama]
    if filter_status != "Semua Status":
        df_tampil = df_tampil[df_tampil["status"] == filter_status]

st.dataframe(df_tampil.iloc[::-1], use_container_width=True, hide_index=True)

if not df_rekap.empty:
    with open(CSV_PATH, "rb") as f:
        st.download_button(
            label="Unduh Rekap Presensi (CSV)",
            data=f.read(),
            file_name="rekap_presensi_pratama_course.csv",
            mime="text/csv"
        )