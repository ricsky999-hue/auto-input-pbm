import hashlib
import io
import json
import os
import re
import time
import openpyxl
import pandas as pd
import streamlit as st
from pydantic import BaseModel
from google import genai
from google.genai import types

# ==========================================
# 1. SKEMA DATA & KAMUS PEMETAAN PBM
# ==========================================
class BarisLaporan(BaseModel):
    size_type_status: str
    disch_y: int
    disch_t: int
    total_disch_box: int
    total_disch_teus: int
    load_y: int
    load_t: int
    total_load_box: int
    total_load_teus: int
    trans_disch: int
    trans_load: int
    total_trans_box: int
    total_trans_teus: int
    shift_landed: int
    shift_unlanded: int
    total_shift_box: int
    total_shift_teus: int
    hatch_palka: int


class DokumenKontainer(BaseModel):
    name_of_vessel: str = ""
    voyage: str = ""
    shipping_line: str = ""
    arrival: str = ""
    departure: str = ""
    service: str = ""
    rows: list[BarisLaporan]
    grand_total_box: int
    grand_total_teus: int


KATEGORI_PBM_URUT = [
    "Dry Full 20", "Dry Full 40", "Dry Full 45",
    "Dry Empty 20", "Dry Empty 40", "Dry Empty 45",
    "Flat Rack Full 20", "Flat Rack Full 40", "Flat Rack Full 45",
    "Flat Rack Empty 20", "Flat Rack Empty 40", "Flat Rack Empty 45",
    "Open Top Full 20", "Open Top Full 40", "Open Top Full 45",
    "Open Top Empty 20", "Open Top Empty 40", "Open Top Empty 45",
    "Reefer Full 20", "Reefer Full 40", "Reefer Full 45",
    "Reefer Empty 20", "Reefer Empty 40", "Reefer Empty 45",
    "Isotank Full 20", "Isotank Full 40", "Isotank Full 45",
    "Isotank Empty 20", "Isotank Empty 40", "Isotank Empty 45",
    "Over Dimention (OOG) 20", "Over Dimention (OOG) 40", "Over Dimention (OOG) 45",
    "Uncontainerized Cargo",
]

MAP_KONTAINER_PBM = {
    # Dry (DRY / GP / DC / HQ / HC)
    "20 DRY FULL": "Dry Full 20",
    "40 DRY FULL": "Dry Full 40",
    "40 HQ FULL": "Dry Full 40",
    "40 HC FULL": "Dry Full 40",
    "45 DRY FULL": "Dry Full 45",
    "45 HQ FULL": "Dry Full 45",
    "45 HC FULL": "Dry Full 45",
    "20 DRY EMPTY": "Dry Empty 20",
    "40 DRY EMPTY": "Dry Empty 40",
    "40 HQ EMPTY": "Dry Empty 40",
    "40 HC EMPTY": "Dry Empty 40",
    "45 DRY EMPTY": "Dry Empty 45",
    "45 HQ EMPTY": "Dry Empty 45",
    "45 HC EMPTY": "Dry Empty 45",
    # Flat Rack (FR / FLT)
    "20 FR FULL": "Flat Rack Full 20",
    "40 FR FULL": "Flat Rack Full 40",
    "45 FR FULL": "Flat Rack Full 45",
    "20 FLT FULL": "Flat Rack Full 20",
    "40 FLT FULL": "Flat Rack Full 40",
    "45 FLT FULL": "Flat Rack Full 45",
    "20 FR EMPTY": "Flat Rack Empty 20",
    "40 FR EMPTY": "Flat Rack Empty 40",
    "45 FR EMPTY": "Flat Rack Empty 45",
    "20 FLT EMPTY": "Flat Rack Empty 20",
    "40 FLT EMPTY": "Flat Rack Empty 40",
    "45 FLT EMPTY": "Flat Rack Empty 45",
    # Open Top (OT / OPT)
    "20 OT FULL": "Open Top Full 20",
    "40 OT FULL": "Open Top Full 40",
    "45 OT FULL": "Open Top Full 45",
    "20 OPT FULL": "Open Top Full 20",
    "40 OPT FULL": "Open Top Full 40",
    "45 OPT FULL": "Open Top Full 45",
    "20 OT EMPTY": "Open Top Empty 20",
    "40 OT EMPTY": "Open Top Empty 40",
    "45 OT EMPTY": "Open Top Empty 45",
    "20 OPT EMPTY": "Open Top Empty 20",
    "40 OPT EMPTY": "Open Top Empty 40",
    "45 OPT EMPTY": "Open Top Empty 45",
    # Reefer (RFR / RF / REF)
    "20 RFR FULL": "Reefer Full 20",
    "20 RF FULL": "Reefer Full 20",
    "20 REF FULL": "Reefer Full 20",
    "40 RFR FULL": "Reefer Full 40",
    "40 RF FULL": "Reefer Full 40",
    "40 REF FULL": "Reefer Full 40",
    "45 RFR FULL": "Reefer Full 45",
    "45 RF FULL": "Reefer Full 45",
    "45 REF FULL": "Reefer Full 45",
    "20 RFR EMPTY": "Reefer Empty 20",
    "20 RF EMPTY": "Reefer Empty 20",
    "20 REF EMPTY": "Reefer Empty 20",
    "40 RFR EMPTY": "Reefer Empty 40",
    "40 RF EMPTY": "Reefer Empty 40",
    "40 REF EMPTY": "Reefer Empty 40",
    "45 RFR EMPTY": "Reefer Empty 45",
    "45 RF EMPTY": "Reefer Empty 45",
    "45 REF EMPTY": "Reefer Empty 45",
    # Isotank (TNK / TK / ISO)
    "20 TNK FULL": "Isotank Full 20",
    "20 TK FULL": "Isotank Full 20",
    "40 TNK FULL": "Isotank Full 40",
    "40 TK FULL": "Isotank Full 40",
    "45 TNK FULL": "Isotank Full 45",
    "45 TK FULL": "Isotank Full 45",
    "20 TNK EMPTY": "Isotank Empty 20",
    "20 TK EMPTY": "Isotank Empty 20",
    "40 TNK EMPTY": "Isotank Empty 40",
    "40 TK EMPTY": "Isotank Empty 40",
    "45 TNK EMPTY": "Isotank Empty 45",
    "45 TK EMPTY": "Isotank Empty 45",
    # Over Dimension (OOG / FLTOOG / OTOOG)
    "20 OOG FULL": "Over Dimention (OOG) 20",
    "40 OOG FULL": "Over Dimention (OOG) 40",
    "45 OOG FULL": "Over Dimention (OOG) 45",
    "20 OOG EMPTY": "Over Dimention (OOG) 20",
    "40 OOG EMPTY": "Over Dimention (OOG) 40",
    "45 OOG EMPTY": "Over Dimention (OOG) 45",
    "20 FLTOOG FULL": "Over Dimention (OOG) 20",
    "40 FLTOOG FULL": "Over Dimention (OOG) 40",
    "45 FLTOOG FULL": "Over Dimention (OOG) 45",
    "20 FLTOOG EMPTY": "Over Dimention (OOG) 20",
    "40 FLTOOG EMPTY": "Over Dimention (OOG) 40",
    "45 FLTOOG EMPTY": "Over Dimention (OOG) 45",
    "20 OTOOG FULL": "Over Dimention (OOG) 20",
    "40 OTOOG FULL": "Over Dimention (OOG) 40",
    "45 OTOOG FULL": "Over Dimention (OOG) 45",
    # Uncontainerized Cargo
    "UNCONTAINERIZED": "Uncontainerized Cargo",
    "UNCONTAINERIZED CARGO": "Uncontainerized Cargo",
    "BREAKBULK": "Uncontainerized Cargo",
    "BBK": "Uncontainerized Cargo",
}


def bersihkan_teks(teks: str) -> str:
    return " ".join(str(teks or "").split()).strip()


def petakan_kode_kontainer(raw_kode: str) -> str:
    bersih = (
        raw_kode.replace("'", "")
        .replace("’", "")
        .replace('"', "")
        .replace("-", " ")
        .strip()
        .upper()
    )
    bersih = " ".join(bersih.split())
    if bersih in MAP_KONTAINER_PBM:
        return MAP_KONTAINER_PBM[bersih]

    alias_tipe = {
        "GP": "DRY", "DC": "DRY", "DV": "DRY", "STD": "DRY",
        "FLT": "FR", "FLATRACK": "FR",
        "OPT": "OT", "OPENTOP": "OT",
        "RF": "RFR", "REF": "RFR", "REEFER": "RFR",
        "TK": "TNK", "ISO": "TNK", "TANK": "TNK", "ISOTANK": "TNK",
        "OD": "OOG",
    }
    alias_status = {
        "MT": "EMPTY", "MTY": "EMPTY", "EMPT": "EMPTY",
        "FL": "FULL", "FCL": "FULL",
    }
    tokens = bersih.split()
    tokens_norm = [alias_status.get(alias_tipe.get(t, t), alias_tipe.get(t, t)) for t in tokens]
    kunci_norm = " ".join(tokens_norm)
    if kunci_norm in MAP_KONTAINER_PBM:
        return MAP_KONTAINER_PBM[kunci_norm]

    size = next((t for t in tokens_norm if t in {"20", "40", "45"}), None)
    if size and any("OOG" in t or t == "OD" for t in tokens_norm):
        return f"Over Dimention (OOG) {size}"

    if any(k in bersih for k in ["UNCONTAINER", "BREAKBULK", "BBK"]):
        return "Uncontainerized Cargo"

    raise ValueError(f"Kode kontainer '{bersih}' belum terdaftar di MAP_KONTAINER_PBM.")


# ==========================================
# 2. HELPER KONFIGURASI SERVER & LOGIN TIM
# ==========================================
def ambil_konfigurasi(nama_key: str) -> str:
    try:
        if nama_key in st.secrets:
            return str(st.secrets[nama_key]).strip()
    except Exception:
        pass
    return os.environ.get(nama_key, "").strip()


def cek_login_tim() -> bool:
    sandi_server = ambil_konfigurasi("APP_PASSWORD")
    if not sandi_server:
        return True

    if st.session_state.get("autentikasi_berhasil"):
        return True

    st.title("Auto-Input Laporan Bongkar Muat (PT. PBM)")
    st.info("Aplikasi ini dilindungi sandi tim. Masukkan sandi akses untuk melanjutkan.")
    with st.form("form_login_tim"):
        sandi_input = st.text_input("Sandi Akses Tim", type="password")
        submit = st.form_submit_button("Masuk", type="primary")
        if submit:
            if sandi_input == sandi_server:
                st.session_state["autentikasi_berhasil"] = True
                st.rerun()
            else:
                st.error("Sandi salah. Silakan periksa kembali atau hubungi admin tim.")
    return False


# ==========================================
# 3. FUNGSI EKSTRAKSI AI (PDF & EXCEL MULTI-SHEET)
# ==========================================
def proses_dokumen_ai(file_bytes: bytes, filename: str, api_key: str) -> dict:
    client = genai.Client(api_key=api_key)
    ext = filename.lower().split(".")[-1]

    prompt = (
        "Ekstrak informasi kapal dan seluruh baris rincian kontainer dari laporan RBM ini. "
        "Aturan penting: "
        "1. Jika terdapat beberapa sheet/tabel dan salah satunya berisi angka 0 semua, abaikan tabel kosong tersebut dan ambil tabel yang berisi angka realisasi. "
        "2. Petakan metadata kapal: Vessel ID -> name_of_vessel, SHIPPING atau Owner -> shipping_line, Route -> service, "
        "Arrival / ETA / ATA -> arrival, Departure / Depature / ETD / ATD -> departure. "
        "3. Abaikan baris 'Total' dan 'Grand Total' pada array 'rows', masukkan angkanya ke grand_total_box dan grand_total_teus. "
        "4. Salin nilai kolom Hatch/Palka (merged) ke setiap baris item."
    )

    if ext in ["pdf", "png", "jpg", "jpeg"]:
        mime_map = {
            "pdf": "application/pdf",
            "png": "image/png",
            "jpg": "image/jpeg",
            "jpeg": "image/jpeg",
        }
        contents = [types.Part.from_bytes(data=file_bytes, mime_type=mime_map[ext]), prompt]
    elif ext in ["xlsx", "xls"]:
        semua_sheet = pd.read_excel(io.BytesIO(file_bytes), sheet_name=None, header=None)
        gabungan_csv = []
        for nama_sheet, df_sheet in semua_sheet.items():
            df_bersih = df_sheet.dropna(how="all").dropna(axis=1, how="all")
            if not df_bersih.empty:
                gabungan_csv.append(
                    f"=== SHEET: {nama_sheet} ===\n{df_bersih.to_csv(index=False, header=False)}"
                )
        contents = [f"{prompt}\n\nData Excel:\n" + "\n\n".join(gabungan_csv)]
    else:
        raise ValueError("Format file tidak didukung. Unggah PDF, Excel (.xlsx/.xls), atau Gambar.")

    response = None
    error_terakhir = None
    for model_cadangan in ["gemini-3.5-flash-lite", "gemini-3-flash", "gemini-2.5-flash-lite"]:
        for percobaan in range(3):
            try:
                response = client.models.generate_content(
                    model=model_cadangan,
                    contents=contents,
                    config={
                        "response_mime_type": "application/json",
                        "response_schema": DokumenKontainer,
                    },
                )
                break
            except Exception as e:
                error_terakhir = e
                if any(k in str(e).upper() for k in ["503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED"]):
                    time.sleep(2 * (percobaan + 1))
                    continue
                raise
        if response is not None:
            break
    if response is None:
        raise error_terakhir

    data = json.loads(response.text)

    for k in ["name_of_vessel", "voyage", "shipping_line", "arrival", "departure", "service"]:
        data[k] = bersihkan_teks(data.get(k, ""))

    rekap = {}
    tot_disch_box = tot_disch_teus = 0
    tot_load_box = tot_load_teus = 0
    tot_trans_box = tot_trans_teus = 0
    tot_shift_box = tot_shift_teus = 0
    tot_shift_land_box = tot_shift_unland_box = 0
    hatch_cover = 0

    for r in data["rows"]:
        target = petakan_kode_kontainer(r["size_type_status"])

        if target not in rekap:
            rekap[target] = {
                "disch_n": 0, "disch_y": 0, "load_n": 0, "load_y": 0,
                "trans_disch_n": 0, "trans_disch_y": 0, "trans_load_n": 0, "trans_load_y": 0,
                "shift_land_n": 0, "shift_land_y": 0, "shift_unland_n": 0, "shift_unland_y": 0,
            }

        rekap[target]["disch_n"] += r["disch_t"]
        rekap[target]["disch_y"] += r["disch_y"]
        rekap[target]["load_n"] += r["load_t"]
        rekap[target]["load_y"] += r["load_y"]
        rekap[target]["trans_disch_n"] += r["trans_disch"]
        rekap[target]["trans_load_n"] += r["trans_load"]
        rekap[target]["shift_land_n"] += r["shift_landed"]
        rekap[target]["shift_unland_n"] += r["shift_unlanded"]

        tot_disch_box += r["total_disch_box"]
        tot_disch_teus += r["total_disch_teus"]
        tot_load_box += r["total_load_box"]
        tot_load_teus += r["total_load_teus"]
        tot_trans_box += r["total_trans_box"]
        tot_trans_teus += r["total_trans_teus"]
        tot_shift_box += r["total_shift_box"]
        tot_shift_teus += r["total_shift_teus"]
        tot_shift_land_box += r["shift_landed"]
        tot_shift_unland_box += r["shift_unlanded"]
        hatch_cover = r["hatch_palka"]

    hitung_box = tot_disch_box + tot_load_box + tot_trans_box + tot_shift_box
    hitung_teus = tot_disch_teus + tot_load_teus + tot_trans_teus + tot_shift_teus
    if hitung_box != data["grand_total_box"] or hitung_teus != data["grand_total_teus"]:
        raise ValueError(
            f"Validasi Gagal! Hitungan ({hitung_box} Box / {hitung_teus} TEUs) tidak sama dengan "
            f"Grand Total dokumen ({data['grand_total_box']} Box / {data['grand_total_teus']} TEUs)."
        )

    return {
        "header": data,
        "rekap": rekap,
        "summary": {
            "Total Discharge": (tot_disch_box, tot_disch_teus),
            "Total Loading": (tot_load_box, tot_load_teus),
            "Total Transhipment": (tot_trans_box, tot_trans_teus),
            "Total Shifting Landed": (tot_shift_land_box, tot_shift_teus),
            "Total Shifting Unlanded": (tot_shift_unland_box, None),
            "Hatch Cover": (hatch_cover, None),
        },
    }


# ==========================================
# 4. FUNGSI TULIS KE FILE EXCEL (.xlsx)
# ==========================================
def buat_nama_sheet_valid(vessel: str, voyage: str) -> str:
    v_clean = bersihkan_teks(vessel)
    voy_clean = bersihkan_teks(voyage)
    if v_clean and voy_clean:
        prefix = "" if v_clean.upper().startswith("MV") else "MV. "
        nama = f"{prefix}{v_clean} V. {voy_clean}"
    elif v_clean:
        nama = v_clean
    else:
        return ""
    nama = re.sub(r'[\\/*?:\[\]]', '', nama).strip()
    return nama[:31]


def normalisasi_label_kategori(teks: str) -> str:
    s = bersihkan_teks(teks).lower()
    s = s.replace("dimension", "dimention")
    return s


def isi_template_excel(
    hasil: dict,
    template_path: str,
    meta_manual: dict,
    hide_baris_kosong: bool = True,
    hide_kolom_kosong: bool = False,
) -> bytes:
    wb = openpyxl.load_workbook(template_path)
    ws = wb["Template Master"] if "Template Master" in wb.sheetnames else wb.active

    label_col = 1
    for r in range(1, min(30, ws.max_row +
