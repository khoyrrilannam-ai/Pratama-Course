import io
import json
import os
import re
import shutil
from datetime import datetime, timedelta, timezone
from urllib.parse import quote
from zoneinfo import ZoneInfo
import cv2
import numpy as np
import pandas as pd
import streamlit as st
from fpdf import FPDF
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
DB_META_PATH = os.path.join(FOTO_DB_DIR, "database_siswa.json")
LOG_DIR = os.path.join(BASE_DIR, "log_presensi")
CSV_PATH = os.path.join(LOG_DIR, "rekap_presensi.csv")
KONTAK_ORTU_PATH = os.path.join(LOG_DIR, "kontak_ortu.json")
KEUANGAN_CFG_PATH = os.path.join(LOG_DIR, "keuangan_config.json")
BUKTI_BAYAR_DIR = os.path.join(LOG_DIR, "bukti_pembayaran")
KEUANGAN_CSV_PATH = os.path.join(LOG_DIR, "rekap_keuangan.csv")
LOGO_PATH = os.path.join(BASE_DIR, "Logo Les.jpg")

os.makedirs(FOTO_DB_DIR, exist_ok=True)
os.makedirs(LOG_DIR, exist_ok=True)
os.makedirs(BUKTI_BAYAR_DIR, exist_ok=True)

JENIS_KELAS_OPSI = ["Reguler", "Private", "Door to door"]
KOLOM_REKAP = ["Tanggal", "Jam Presensi", "Nama", "Jenis Kelas", "Status Kehadiran", "Kemiripan (%)", "Bukti Foto"]
KOLOM_PDF = ["Nama", "Jam Presensi", "Jenis Kelas", "Status Kehadiran"]
KOLOM_KEUANGAN = [
    "Tanggal",
    "Jam",
    "Nama Anak",
    "Jenis Kelas",
    "No WA Orang Tua",
    "Nominal Tagihan (Rp)",
    "Status Pembayaran",
    "Bukti Pembayaran",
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


def muat_metadata_db() -> dict:
    return muat_json_aman(DB_META_PATH, {})


def simpan_metadata_db(meta: dict):
    simpan_json_aman(DB_META_PATH, meta)


def muat_kontak_ortu() -> dict:
    return muat_json_aman(KONTAK_ORTU_PATH, {})


def simpan_kontak_ortu(kontak: dict):
    simpan_json_aman(KONTAK_ORTU_PATH, kontak)


def muat_cfg_keuangan() -> dict:
    default_cfg = {
        "bank": "BCA",
        "no_rekening": "1234567890",
        "atas_nama": "Pratama Course",
        "tarif_reguler": 100000,
        "tarif_private": 150000,
        "tarif_door_to_door": 300000,
        "catatan_door_to_door": "Rp. 300.000 - Rp. 600.000"
    }
    loaded = muat_json_aman(KEUANGAN_CFG_PATH, default_cfg)
    merged = dict(default_cfg)
    merged.update(loaded)
    return merged


def simpan_cfg_keuangan(cfg: dict):
    simpan_json_aman(KEUANGAN_CFG_PATH, cfg)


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
    if kls == "Private":
        nom = int(cfg.get("tarif_private", 150000))
        return nom, format_rupiah(nom), f"{format_rupiah(nom)}"
    if kls == "Door to door":
        nom = int(cfg.get("tarif_door_to_door", 300000))
        rentang = str(cfg.get("catatan_door_to_door", "Rp. 300.000 - Rp. 600.000"))
        return nom, format_rupiah(nom), f"{rentang} (Default: {format_rupiah(nom)})"
    nom = int(cfg.get("tarif_reguler", 100000))
    return nom, format_rupiah(nom), f"{format_rupiah(nom)}"


def susun_pesan_wa(jenis_pesan: str, nama_anak: str, jenis_kelas: str, nominal_tampil: str, cfg: dict, tgl_wib: datetime) -> str:
    bank = cfg.get("bank", "BCA")
    no_rek = cfg.get("no_rekening", "-")
    an = cfg.get("atas_nama", "Pratama Course")
    periode = tgl_wib.strftime("%B %Y")

    if jenis_pesan == "tanggal_29":
        return (
            f"Assalamu'alaikum Wr. Wb. Bapak/Ibu Wali Murid dari *{nama_anak}*.\n\n"
            f"*PENGINGAT TERAKHIR (Tanggal 29)* — Pembayaran les *Pratama Course* "
            f"periode *{periode}*.\n"
            f"• Nama Anak: *{nama_anak}*\n"
            f"• Jenis Kelas: *{jenis_kelas}*\n"
            f"• Tagihan: *{nominal_tampil}*\n"
            f"• Rekening Pembayaran: *{bank} {no_rek}* a.n. *{an}*\n\n"
            f"Mohon berkenan menyelesaikan pembayaran dan mengunggah bukti pembayaran "
            f"di menu Keuangan aplikasi Pratama Course. Terima kasih."
        )

    return (
        f"Assalamu'alaikum Wr. Wb. Bapak/Ibu Wali Murid dari *{nama_anak}*.\n\n"
        f"Informasi tagihan les *Pratama Course* (Pemberitahuan Tanggal 24) untuk periode *{periode}*:\n"
        f"• Nama Anak: *{nama_anak}*\n"
        f"• Jenis Kelas: *{jenis_kelas}*\n"
        f"• Tagihan: *{nominal_tampil}*\n"
        f"• Rekening Pembayaran: *{bank} {no_rek}* a.n. *{an}*\n\n"
        f"Silakan lakukan pembayaran sesuai nominal kelas dan unggah bukti pembayarannya. Terima kasih."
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
        if entri == os.path.basename(DB_META_PATH):
            continue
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

    meta = muat_metadata_db()
    keys_hapus = [k for k in meta if normalisasi_nama_kunci(k) == kunci_target]
    if keys_hapus:
        for k in keys_hapus:
            del meta[k]
        simpan_metadata_db(meta)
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
    simpan_metadata_db({})


def kumpul_sampel_database(folder_db: str):
    ekstensi_valid = (".jpg", ".jpeg", ".png", ".webp")
    rekod_per_nama = {}
    meta = muat_metadata_db()
    meta_by_key = {normalisasi_nama_kunci(k): v for k, v in meta.items()}

    for entri in sorted(os.listdir(folder_db)):
        if entri == os.path.basename(DB_META_PATH):
            continue
        penuh = os.path.join(folder_db, entri)
        if os.path.isdir(penuh):
            nama_siswa = " ".join(entri.replace("_", " ").split()).strip()
            if not nama_siswa:
                continue
            for f in sorted(os.listdir(penuh)):
                if f.lower().endswith(ekstensi_valid):
                    rekod_per_nama.setdefault(nama_siswa, []).append(os.path.join(penuh, f))
        elif entri.lower().endswith(ekstensi_valid):
            nama_siswa = ekstrak_nama_dari_item(entri)
            if not nama_siswa:
                continue
            rekod_per_nama.setdefault(nama_siswa, []).append(penuh)

    kelas_per_nama = {}
    for nama_siswa in rekod_per_nama:
        info = meta_by_key.get(normalisasi_nama_kunci(nama_siswa), {})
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

    baris_baru = pd.DataFrame([{
        "Tanggal": tgl_str,
        "Jam Presensi": jam_str,
        "Nama": nama_siswa,
        "Jenis Kelas": jenis_kelas,
        "Status Kehadiran": "Hadir",
        "Kemiripan (%)": skor,
        "Bukti Foto": nama_bukti
    }])

    df_baru = pd.concat([df_rekap, baris_baru], ignore_index=True)
    df_baru.to_csv(CSV_PATH, index=False)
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
        return pd.DataFrame(columns=KOLOM_KEUANGAN)
    df_c = df.copy()
    for col in KOLOM_KEUANGAN:
        if col not in df_c.columns:
            df_c[col] = ""
    df_c = df_c[KOLOM_KEUANGAN]
    df_c["Nama Anak"] = df_c["Nama Anak"].astype(str).str.strip()
    mask_ok = df_c["Nama Anak"].notna() & (df_c["Nama Anak"] != "") & (df_c["Nama Anak"].str.lower() != "nan")
    return df_c[mask_ok].reset_index(drop=True)


def teks_aman_pdf(teks: str) -> str:
    return str(teks or "").encode("latin-1", errors="replace").decode("latin-1")


def buat_file_pdf_per_jenis_kelas(df: pd.DataFrame) -> bytes:
    """
    Membuat file PDF (.pdf) terpisah per Jenis Kelas (Reguler, Private, Door to door).
    Kolom: Nama, Jam Presensi, Jenis Kelas, Status Kehadiran.
    """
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
        pdf.cell(0, 8, teks_aman_pdf(f"Rekap Presensi Pratama Course — {kls}"), ln=True)

        pdf.set_font("Helvetica", "", 9)
        pdf.cell(0, 6, teks_aman_pdf(f"Dicetak (WIB): {waktu_wib_sekarang().strftime('%Y-%m-%d %H:%M:%S')}"), ln=True)
        pdf.ln(3)

        sub_df = df_aman[df_aman["Jenis Kelas"] == kls][KOLOM_PDF].copy()

        pdf.set_fill_color(30, 64, 120)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 9)
        for col_name, w_col in zip(KOLOM_PDF, lebar_kolom):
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
    options=["Presensi", "Daftar Diri", "Keuangan"],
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

if os.path.exists(CSV_PATH):
    try:
        df_raw = pd.read_csv(CSV_PATH, dtype=str)
        df_rekap = bersihkan_df_rekap(df_raw)
        df_rekap.to_csv(CSV_PATH, index=False)
    except Exception:
        df_rekap = pd.DataFrame(columns=KOLOM_REKAP)
        df_rekap.to_csv(CSV_PATH, index=False)
else:
    df_rekap = pd.DataFrame(columns=KOLOM_REKAP)
    df_rekap.to_csv(CSV_PATH, index=False)

if os.path.exists(KEUANGAN_CSV_PATH):
    try:
        df_keu_raw = pd.read_csv(KEUANGAN_CSV_PATH, dtype=str)
        df_keuangan = bersihkan_df_keuangan(df_keu_raw)
    except Exception:
        df_keuangan = pd.DataFrame(columns=KOLOM_KEUANGAN)
else:
    df_keuangan = pd.DataFrame(columns=KOLOM_KEUANGAN)
    df_keuangan.to_csv(KEUANGAN_CSV_PATH, index=False)

if menu_aktif == "Daftar Diri":
    st.title("Daftar Diri — Scan Wajah Database")
    st.caption("Nama dan Jenis Kelas yang didaftarkan di sini akan otomatis dipakai saat presensi foto dan rekap keuangan.")

    col_d1, col_d2 = st.columns([1.05, 1.25], gap="large")
    with col_d1:
        nama_daftar = st.text_input("Nama Siswa")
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
                    st.error("Isi nama siswa terlebih dahulu.")
                else:
                    diganti = hapus_database_nama_sama(FOTO_DB_DIR, nama_aman)
                    folder_siswa = os.path.join(FOTO_DB_DIR, nama_aman)
                    os.makedirs(folder_siswa, exist_ok=True)

                    now_wib = waktu_wib_sekarang()
                    stamp_scan = now_wib.strftime("%Y%m%d_%H%M%S_%f")
                    path_simpan = os.path.join(folder_siswa, f"{nama_aman}_{stamp_scan}.jpg")
                    with open(path_simpan, "wb") as f:
                        f.write(raw_daftar)

                    meta = muat_metadata_db()
                    meta[nama_aman] = {
                        "nama": nama_aman,
                        "jenis_kelas": jenis_kelas_daftar
                    }
                    simpan_metadata_db(meta)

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
    col_db_list, col_db_reset = st.columns([2.2, 1], gap="large")

    with col_db_list:
        st.subheader("Daftar Nama & Jenis Kelas di Database")
        if daftar_nama_siswa:
            ringkasan_db = [f"{n} ({kelas_per_nama.get(n, 'Reguler')})" for n in daftar_nama_siswa]
            st.write(", ".join(ringkasan_db))
        else:
            st.info("Belum ada data wajah. Lakukan scan di menu **Daftar Diri**.")

    with col_db_reset:
        st.subheader("Reset Database")
        konfirmasi_reset = st.checkbox("Saya yakin ingin menghapus seluruh database wajah")
        if st.button("Reset Database", type="secondary", disabled=not konfirmasi_reset):
            reset_seluruh_database(FOTO_DB_DIR)
            st.session_state.versi_db += 1
            st.session_state.last_result = None
            st.session_state.last_hash = None
            st.cache_resource.clear()
            st.success("Seluruh database wajah berhasil di-reset.")
            st.rerun()

elif menu_aktif == "Keuangan":
    st.title("Keuangan — Pembayaran & Notifikasi Tagihan Orang Tua")
    st.caption("Mengacu langsung pada database foto diri siswa. Tarif: Reguler Rp. 100.000 | Private Rp. 150.000 | Door to door Rp. 300.000 - 600.000.")

    now_wib = waktu_wib_sekarang()
    cfg_keu = muat_cfg_keuangan()
    kontak_ortu = muat_kontak_ortu()
    kontak_by_key = {normalisasi_nama_kunci(k): v for k, v in kontak_ortu.items()}

    # Ringkasan Rekening & Tarif
    with st.container(border=True):
        st.subheader("Informasi Rekening Pembayaran & Tarif Kelas")
        rk1, rk2, rk3 = st.columns(3)
        rk1.metric("Bank & No. Rekening", f"{cfg_keu['bank']} - {cfg_keu['no_rekening']}")
        rk2.metric("Atas Nama", cfg_keu["atas_nama"])
        rk3.metric("Tanggal Hari Ini (WIB)", now_wib.strftime("%Y-%m-%d"))

        st.markdown(
            f"**Tarif Bulanan:** Reguler **{format_rupiah(cfg_keu['tarif_reguler'])}** • "
            f"Private **{format_rupiah(cfg_keu['tarif_private'])}** • "
            f"Door to door **{cfg_keu['catatan_door_to_door']}**"
        )

        with st.expander("Ubah Pengaturan Nomor Rekening / Tarif", expanded=False):
            ec1, ec2, ec3 = st.columns(3)
            with ec1:
                bank_inp = st.text_input("Nama Bank", value=cfg_keu["bank"])
            with ec2:
                rek_inp = st.text_input("Nomor Rekening", value=cfg_keu["no_rekening"])
            with ec3:
                an_inp = st.text_input("Atas Nama Rekening", value=cfg_keu["atas_nama"])

            et1, et2, et3, et4 = st.columns(4)
            with et1:
                tarif_reg_inp = st.number_input("Tarif Reguler (Rp)", min_value=0, step=10000, value=int(cfg_keu["tarif_reguler"]))
            with et2:
                tarif_prv_inp = st.number_input("Tarif Private (Rp)", min_value=0, step=10000, value=int(cfg_keu["tarif_private"]))
            with et3:
                tarif_dtd_inp = st.number_input("Tarif Door to door Default (Rp)", min_value=0, step=10000, value=int(cfg_keu["tarif_door_to_door"]))
            with et4:
                rentang_dtd_inp = st.text_input("Rentang Door to door", value=cfg_keu["catatan_door_to_door"])

            if st.button("Simpan Pengaturan Keuangan", type="primary"):
                cfg_baru = {
                    "bank": bank_inp.strip() or "BCA",
                    "no_rekening": rek_inp.strip() or "-",
                    "atas_nama": an_inp.strip() or "Pratama Course",
                    "tarif_reguler": int(tarif_reg_inp),
                    "tarif_private": int(tarif_prv_inp),
                    "tarif_door_to_door": int(tarif_dtd_inp),
                    "catatan_door_to_door": rentang_dtd_inp.strip() or "Rp. 300.000 - Rp. 600.000",
                }
                simpan_cfg_keuangan(cfg_baru)
                st.success("Pengaturan rekening dan tarif berhasil disimpan.")
                st.rerun()

    st.divider()

    if not daftar_nama_siswa:
        st.warning("Belum ada data anak di database foto diri. Silakan daftarkan wajah siswa di menu **Daftar Diri** terlebih dahulu.")
    else:
        col_wa, col_bayar = st.columns([1.05, 1.25], gap="large")

        # Bagian 1: Tombol & Form Input Nomor WhatsApp Orang Tua (Mengacu Database Foto Diri)
        with col_wa:
            st.subheader("1. Input Nomor WhatsApp Orang Tua")
            st.caption("Nama anak mengacu langsung pada database foto diri (Daftar Diri).")

            anak_pilih_wa = st.selectbox(
                "Pilih Nama Anak (Database Foto Diri)",
                options=daftar_nama_siswa,
                key="pilih_anak_wa"
            )
            kls_anak_wa = kelas_per_nama.get(anak_pilih_wa, "Reguler")
            _, _, desk_tagihan_wa = info_tagihan_kelas(kls_anak_wa, cfg_keu)

            info_kontak_saat_ini = kontak_by_key.get(normalisasi_nama_kunci(anak_pilih_wa), {})
            no_wa_tersimpan = info_kontak_saat_ini.get("no_wa", "")

            if anak_pilih_wa in nama_to_path and os.path.exists(nama_to_path[anak_pilih_wa]):
                c_foto_k, c_det_k = st.columns([0.45, 1])
                with c_foto_k:
                    st.image(nama_to_path[anak_pilih_wa], caption=anak_pilih_wa, width="stretch")
                with c_det_k:
                    st.write(f"**Nama Anak:** {anak_pilih_wa}")
                    st.write(f"**Jenis Kelas:** {kls_anak_wa}")
                    st.write(f"**Tagihan:** {desk_tagihan_wa}")
                    st.write(f"**No. WA Tersimpan:** {no_wa_tersimpan if no_wa_tersimpan else 'Belum diisi'}")

            no_wa_input = st.text_input(
                "Nomor WhatsApp Orang Tua",
                value=no_wa_tersimpan,
                placeholder="Contoh: 081234567890 atau 6281234567890",
                key=f"inp_wa_{normalisasi_nama_kunci(anak_pilih_wa)}"
            )

            if st.button("Simpan Nomor WhatsApp Orang Tua", type="primary", key="btn_simpan_wa"):
                no_bersih = format_wa_internasional(no_wa_input)
                if len(no_bersih) < 10:
                    st.error("Masukkan nomor WhatsApp orang tua yang valid (minimal 10 digit).")
                else:
                    kontak_ortu[anak_pilih_wa] = {
                        "nama_anak": anak_pilih_wa,
                        "jenis_kelas": kls_anak_wa,
                        "no_wa": no_bersih,
                        "diperbarui": now_wib.strftime("%Y-%m-%d %H:%M:%S WIB")
                    }
                    simpan_kontak_ortu(kontak_ortu)
                    st.success(f"Nomor WA orang tua untuk **{anak_pilih_wa}** ({no_bersih}) berhasil disimpan.")
                    st.rerun()

        # Bagian 2: Pembayaran & Upload Bukti Pembayaran Orang Tua
        with col_bayar:
            st.subheader("2. Pembayaran & Bukti Pembayaran Orang Tua")
            st.caption("Pilih nama anak (dari database foto diri), cek nomor rekening, lalu unggah bukti pembayaran.")

            anak_pilih_byr = st.selectbox(
                "Nama Anak (Database Foto Diri)",
                options=daftar_nama_siswa,
                key="pilih_anak_bayar"
            )
            kls_anak_byr = kelas_per_nama.get(anak_pilih_byr, "Reguler")
            nom_default, _, desk_tagihan_byr = info_tagihan_kelas(kls_anak_byr, cfg_keu)
            no_wa_byr = kontak_by_key.get(normalisasi_nama_kunci(anak_pilih_byr), {}).get("no_wa", "-")

            st.info(
                f"**Anak:** {anak_pilih_byr} • **Kelas:** {kls_anak_byr} • **Tagihan:** {desk_tagihan_byr}\n\n"
                f"**Transfer ke:** {cfg_keu['bank']} **{cfg_keu['no_rekening']}** a.n. **{cfg_keu['atas_nama']}** • **WA Ortu:** {no_wa_byr}"
            )

            nominal_bayar = st.number_input(
                "Nominal Pembayaran (Rp)",
                min_value=0,
                step=10000,
                value=int(nom_default),
                key=f"nom_bayar_{normalisasi_nama_kunci(anak_pilih_byr)}"
            )
            catatan_bayar = st.text_input(
                "Catatan (opsional, misal: bulan / cicilan)",
                placeholder="Contoh: Pembayaran bulan Desember",
                key="catatan_bayar_inp"
            )
            file_bukti = st.file_uploader(
                "Unggah Bukti Pembayaran",
                type=["jpg", "jpeg", "png", "webp", "pdf"],
                key="uploader_bukti_bayar"
            )

            if file_bukti is not None:
                nama_ext = os.path.splitext(file_bukti.name)[1].lower()
                if nama_ext in (".jpg", ".jpeg", ".png", ".webp"):
                    st.image(file_bukti.getvalue(), caption="Pratonton Bukti Pembayaran", width=280)

            if st.button("Kirim & Simpan Bukti Pembayaran", type="primary", key="btn_simpan_bayar"):
                if file_bukti is None:
                    st.error("Silakan unggah file bukti pembayaran terlebih dahulu.")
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

                    baris_bayar = pd.DataFrame([{
                        "Tanggal": now_wib.strftime("%Y-%m-%d"),
                        "Jam": now_wib.strftime("%H:%M:%S"),
                        "Nama Anak": anak_pilih_byr,
                        "Jenis Kelas": kls_anak_byr,
                        "No WA Orang Tua": no_wa_byr,
                        "Nominal Tagihan (Rp)": format_rupiah(int(nominal_bayar)),
                        "Status Pembayaran": "Menunggu Verifikasi / Lunas",
                        "Bukti Pembayaran": nama_file_bukti,
                        "Catatan": catatan_bayar.strip()
                    }])
                    df_keuangan = pd.concat([df_keuangan, baris_bayar], ignore_index=True)
                    df_keuangan = bersihkan_df_keuangan(df_keuangan)
                    df_keuangan.to_csv(KEUANGAN_CSV_PATH, index=False)
                    st.success(f"Bukti pembayaran untuk **{anak_pilih_byr}** ({kls_anak_byr}) berhasil disimpan.")
                    st.rerun()

    st.divider()

    # Bagian 3: Jadwal & Pengiriman Pesan WhatsApp Tanggal 24 & Pengingat Terakhir Tanggal 29
    st.subheader("3. Pesan Tagihan WhatsApp (Tanggal 24 & Pengingat Terakhir Tanggal 29)")

    hari_ini_tgl = now_wib.day
    if hari_ini_tgl == 24:
        st.success("Hari ini **Tanggal 24** — Jadwal pengiriman **Pesan Tagihan Pembayaran** kepada orang tua.")
    elif hari_ini_tgl == 29:
        st.warning("Hari ini **Tanggal 29** — Jadwal pengiriman **Pesan Pengingat Terakhir** kepada orang tua.")
    else:
        st.info(
            f"Hari ini tanggal **{now_wib.strftime('%d %B %Y')}** (WIB). "
            "Sistem menyediakan template **Pesan Tanggal 24** dan **Pengingat Terakhir Tanggal 29** untuk setiap anak di database."
        )

    if daftar_nama_siswa:
        jenis_pesan_pilih = st.radio(
            "Pilih Jenis Pesan WhatsApp",
            options=["tanggal_24", "tanggal_29"],
            format_func=lambda x: (
                "Pesan Tanggal 24 (Tagihan Pembayaran)"
                if x == "tanggal_24"
                else "Pesan Tanggal 29 (Pengingat Terakhir)"
            ),
            index=1 if hari_ini_tgl >= 29 else 0,
            horizontal=True
        )

        for nama_anak in daftar_nama_siswa:
            kls_a = kelas_per_nama.get(nama_anak, "Reguler")
            _, nom_rp_a, desk_a = info_tagihan_kelas(kls_a, cfg_keu)
            no_wa_a = kontak_by_key.get(normalisasi_nama_kunci(nama_anak), {}).get("no_wa", "")
            pesan_jadi = susun_pesan_wa(jenis_pesan_pilih, nama_anak, kls_a, desk_a, cfg_keu, now_wib)
            link_wa_a = buat_link_wa(no_wa_a, pesan_jadi)

            with st.container(border=True):
                c_info_wa, c_aksi_wa = st.columns([2.3, 1])
                with c_info_wa:
                    st.markdown(f"**{nama_anak}** — Kelas: **{kls_a}** — Tagihan: **{desk_a}**")
                    st.caption(f"No. WA Orang Tua: `{no_wa_a if no_wa_a else 'Belum diisi'}`")
                    with st.expander("Lihat Isi Pesan WhatsApp", expanded=False):
                        st.text(pesan_jadi)
                with c_aksi_wa:
                    st.write("")
                    if link_wa_a:
                        st.link_button(
                            "Kirim Pesan WA",
                            url=link_wa_a,
                            type="primary",
                            width="stretch"
                        )
                    else:
                        st.button(
                            "No. WA Belum Diisi",
                            disabled=True,
                            key=f"wa_dis_{normalisasi_nama_kunci(nama_anak)}",
                            width="stretch"
                        )

    st.divider()

    # Bagian 4: Rekap & Bukti Pembayaran Tersimpan
    st.subheader("4. Rekap & Bukti Pembayaran Masuk")
    if df_keuangan.empty:
        st.info("Belum ada bukti pembayaran yang tercatat.")
    else:
        st.dataframe(df_keuangan.iloc[::-1].reset_index(drop=True), width="stretch", hide_index=True)

        with st.expander("Lihat Gambar Bukti Pembayaran & Hapus Data Keuangan", expanded=False):
            for idx_k, row_k in df_keuangan.iloc[::-1].iterrows():
                nama_f_bukti = str(row_k.get("Bukti Pembayaran", "")).strip()
                p_bukti = os.path.join(BUKTI_BAYAR_DIR, os.path.basename(nama_f_bukti))
                with st.container(border=True):
                    cb1, cb2, cb3 = st.columns([1, 2.2, 0.8])
                    with cb1:
                        if nama_f_bukti and os.path.exists(p_bukti) and os.path.splitext(p_bukti)[1].lower() in (".jpg", ".jpeg", ".png", ".webp"):
                            st.image(p_bukti, caption=nama_f_bukti, width=160)
                        else:
                            st.caption(f"File: {nama_f_bukti or '-'}")
                    with cb2:
                        st.markdown(f"**{row_k['Nama Anak']}** ({row_k['Jenis Kelas']}) — {row_k['Nominal Tagihan (Rp)']}")
                        st.caption(f"Waktu: {row_k['Tanggal']} {row_k['Jam']} | WA: {row_k['No WA Orang Tua']}")
                        if row_k["Catatan"]:
                            st.caption(f"Catatan: {row_k['Catatan']}")
                    with cb3:
                        if st.button("Hapus", key=f"del_keu_{idx_k}", type="secondary"):
                            if nama_f_bukti and os.path.exists(p_bukti) and os.path.isfile(p_bukti):
                                try:
                                    os.remove(p_bukti)
                                except OSError:
                                    pass
                            df_keuangan = df_keuangan.drop(index=idx_k).reset_index(drop=True)
                            df_keuangan.to_csv(KEUANGAN_CSV_PATH, index=False)
                            st.success("Data pembayaran dihapus.")
                            st.rerun()

elif menu_aktif == "Presensi":
    st.title("Presensi — Ambil Foto Absen")
    st.caption("Cukup ambil foto absen: Nama, Jenis Kelas, Jam Presensi (WIB), dan Status Kehadiran otomatis menyesuaikan dari database.")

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

                    now_wib = waktu_wib_sekarang()
                    tgl_str = now_wib.strftime("%Y-%m-%d")
                    jam_str = now_wib.strftime("%H:%M:%S")

                    if is_cocok and st.session_state.saved_hash != img_hash:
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
            elif res["cocok"]:
                st.success(
                    f"**{res['nama_terdekat']}** — Kelas: **{res['jenis_kelas']}** — "
                    f"Status: **Hadir** ({res['tanggal']} {res['jam']} WIB | Kemiripan: {res['skor']}%)"
                )
                c1, c2 = st.columns(2)
                with c1:
                    st.image(res["preview_rgb"], caption="Foto Absen", width="stretch")
                with c2:
                    st.image(res["foto_db"], caption=f"Database: {res['nama_terdekat']}", width="stretch")
            else:
                st.warning(
                    f"**Tidak Cocok** — Kemiripan tertinggi ({res['skor']}%) di bawah batas ({batas_cocok}%). "
                    "Wajah belum cocok dengan database."
                )
                st.image(res["preview_rgb"], caption="Foto Absen (Tidak Cocok)", width=260)

    st.divider()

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

    if df_rekap.empty:
        st.info("Belum ada data rekap kehadiran.")
    else:
        daftar_tanggal = sorted(df_rekap["Tanggal"].astype(str).unique(), reverse=True)
        c_flt1, c_flt2 = st.columns(2)
        with c_flt1:
            filter_tgl = st.selectbox("Filter Kelompok Tanggal", options=["Semua Tanggal"] + daftar_tanggal)
        with c_flt2:
            filter_kelas = st.selectbox("Filter Jenis Kelas", options=["Semua Kelas"] + JENIS_KELAS_OPSI)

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
                df_rekap.to_csv(CSV_PATH, index=False)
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
                        df_rekap.to_csv(CSV_PATH, index=False)
                        st.success(f"Seluruh rekap tanggal **{tgl_hapus}** berhasil dihapus.")
                        st.rerun()

        df_tampil = df_rekap.copy()
        if filter_kelas != "Semua Kelas":
            df_tampil = df_tampil[df_tampil["Jenis Kelas"] == filter_kelas]

        tanggal_tampil = daftar_tanggal if filter_tgl == "Semua Tanggal" else [filter_tgl]
        for tgl in tanggal_tampil:
            sub_df = df_tampil[df_tampil["Tanggal"].astype(str) == str(tgl)][KOLOM_PDF].copy()
            sub_df = sub_df.iloc[::-1].reset_index(drop=True)
            if sub_df.empty:
                continue
            with st.container(border=True):
                st.markdown(f"**Tanggal: {tgl}** ({len(sub_df)} catatan)")
                st.dataframe(sub_df, width="stretch", hide_index=True)