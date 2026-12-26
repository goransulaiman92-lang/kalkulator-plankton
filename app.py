import streamlit as st
import pandas as pd
import numpy as np
import requests
import os
import re
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.utils import get_column_letter
from decimal import Decimal, ROUND_HALF_UP

# --- KONFIGURASI HALAMAN ---
st.set_page_config(page_title="Kalkulator Plankton & Bentos", layout="wide")

DB_FILE = "database_genus.csv"

# ==========================================
# FUNGSI PEMBULATAN STANDAR EXCEL (HALF UP)
# ==========================================
def round_excel(val):
    """Membulatkan angka seperti rumus ROUND(x, 0) di Excel (0.5 dibulatkan ke atas)."""
    return int(Decimal(str(val)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

# ==========================================
# 1. FUNGSI DATABASE GENUS & API WoRMS
# ==========================================
def load_genus_db():
    if not os.path.exists(DB_FILE):
        data = [
            ["Fitoplankton", "BACILLARIOPHYCEAE", "Chaetoceros sp."],
            ["Fitoplankton", "BACILLARIOPHYCEAE", "Skeletonema sp."],
            ["Fitoplankton", "BACILLARIOPHYCEAE", "Biddulphia sp."],
            ["Fitoplankton", "BACILLARIOPHYCEAE", "Thalassiothrix sp."],
            ["Fitoplankton", "DINOPHYCEAE", "Ceratium sp."],
            ["Fitoplankton", "DINOPHYCEAE", "Peridinium sp."],
            ["Fitoplankton", "CYANOPHYCEAE", "Trichodesmium sp."],
            ["Zooplankton", "CRUSTACEAE", "Nauplius (stadia)"],
            ["Zooplankton", "CRUSTACEAE", "Paracalanus sp."],
            ["Zooplankton", "PROTOZOA", "Tintinnopsis sp."],
            ["Bentos", "POLYCHAETA", "Nereis sp."],
        ]
        df = pd.DataFrame(data, columns=["Jenis", "Kelas", "Genus"])
        df.to_csv(DB_FILE, index=False)
        return df
    return pd.read_csv(DB_FILE)

def save_new_genus(jenis, kelas, genus):
    df = load_genus_db()
    genus_clean = genus.strip()
    if genus_clean.lower() not in df["Genus"].str.lower().values:
        new_row = pd.DataFrame(
            [[jenis, kelas.upper().strip(), genus_clean]],
            columns=["Jenis", "Kelas", "Genus"]
        )
        df = pd.concat([df, new_row], ignore_index=True).sort_values(["Jenis", "Kelas", "Genus"])
        df.to_csv(DB_FILE, index=False)
        return True
    return False

def cari_takson_worms(nama_genus):
    """Menghubungi WoRMS REST API untuk mencari Kelas & Filum dari suatu genus."""
    query = nama_genus.replace(" sp.", "").replace(" spp.", "").strip()
    url = f"https://www.marinespecies.org/rest/AphiaRecordsByName/{requests.utils.quote(query)}?like=true&marine_only=false"
    try:
        resp = requests.get(url, timeout=10)
        if resp.status_code == 200:
            data = resp.json()
            if data and isinstance(data, list):
                accepted = [r for r in data if r.get("status") == "accepted"]
                target_list = accepted if accepted else data
                genus_match = [r for r in target_list if r.get("rank") == "Genus"]
                best = genus_match[0] if genus_match else target_list[0]
                return {
                    "ditemukan": True,
                    "nama_resmi": best.get("scientificname", query),
                    "kelas": best.get("class") or "TIDAK DIKETAHUI",
                    "filum": best.get("phylum") or "-",
                    "status": best.get("status") or "-",
                    "aphia_id": best.get("AphiaID")
                }
        return {"ditemukan": False, "pesan": "Genus tidak ditemukan di WoRMS."}
    except Exception as e:
        return {"ditemukan": False, "pesan": f"Gagal terhubung ke API WoRMS: {e}"}

# ==========================================
# 2. FUNGSI FORMATTING ILMIAH & TABEL EXCEL
# ==========================================
def format_nama_ilmiah(nama):
    """Nama genus dicetak miring (italic) huruf kapital awal; akhiran sp./spp./(stadia) tegak."""
    nama = str(nama).strip()
    f_italic = InlineFont(rFont="Calibri", sz=10, i=True)
    f_regular = InlineFont(rFont="Calibri", sz=10, i=False)

    if nama.lower().startswith("larva") or nama.lower().startswith("nauplius"):
        return CellRichText([TextBlock(f_regular, nama)])

    match = re.match(r"^([A-Za-z\-]+)(\s+.*)?$", nama)
    if match:
        genus_part = match.group(1)
        genus_part = genus_part[0].upper() + genus_part[1:].lower()
        suffix_part = match.group(2) or ""
        blocks = [TextBlock(f_italic, genus_part)]
        if suffix_part:
            blocks.append(TextBlock(f_regular, suffix_part))
        return CellRichText(blocks)

    return CellRichText([TextBlock(f_regular, nama)])

thin_side = Side(border_style="thin", color="000000")
double_side = Side(border_style="double", color="000000")

BORDER_ALL = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
BORDER_SUMMARY_BOTTOM = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side)

FILL_HEADER = PatternFill("solid", fgColor="1F4E78")
FILL_CLASS = PatternFill("solid", fgColor="D9E1F2")
FILL_SUMMARY = PatternFill("solid", fgColor="F2F2F2")

FONT_TITLE = Font(name="Calibri", size=12, bold=True)
FONT_SUBTITLE = Font(name="Calibri", size=10, bold=True)
FONT_HEADER = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_CLASS = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_DATA = Font(name="Calibri", size=10)
FONT_BOLD = Font(name="Calibri", size=10, bold=True)
FONT_NOTE = Font(name="Calibri", size=9, italic=True)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

def auto_fit_columns(ws, min_width=10, max_width=38):
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = min_width
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                length = len(str(val))
                if length > max_len:
                    max_len = length
        ws.column_dimensions[col_letter].width = min(max_len + 3, max_width)

def build_sheet_ni(wb, sheet_name, df_jenis, jenis_label, include_calc_cols=True):
    """Membuat sheet 'ni hit fito/zoo' atau laporan bersih 'Fito/Zoo' tanpa angka di belakang koma."""
    ws = wb.create_sheet(title=sheet_name)
    stasiuns = sorted(df_jenis["Stasiun"].unique().tolist())
    n_st = len(stasiuns)

    ws["A1"] = "HASIL ANALISIS LABORATORIUM"
    ws["A1"].font = FONT_TITLE
    ws["A2"] = "Kode Sampel"
    ws["A2"].font = FONT_SUBTITLE
    ws["B2"] = f": {', '.join(stasiuns)}"
    ws["B2"].font = FONT_DATA

    satuan_label = "sel/m³" if "Fito" in jenis_label else "Ind/m³"
    ws["A4"] = f"Kelimpahan {jenis_label} ({satuan_label})"
    ws["A4"].font = FONT_SUBTITLE

    ws.merge_cells("A5:A6")
    ws["A5"] = "ORGANISME"
    ws["A5"].font = FONT_HEADER
    ws["A5"].fill = FILL_HEADER
    ws["A5"].alignment = ALIGN_CENTER

    if n_st > 1:
        ws.merge_cells(start_row=5, start_column=2, end_row=5, end_column=1 + n_st)
    ws.cell(row=5, column=2, value="Kode Lab").font = FONT_HEADER
    ws.cell(row=5, column=2).fill = FILL_HEADER
    ws.cell(row=5, column=2).alignment = ALIGN_CENTER

    for i, st_id in enumerate(stasiuns):
        c = ws.cell(row=6, column=2 + i, value=st_id)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER

    col_pi_ln = 2 + n_st + 1
    col_pi2 = col_pi_ln + n_st + 1

    if include_calc_cols:
        if n_st > 1:
            ws.merge_cells(start_row=5, start_column=col_pi_ln, end_row=5, end_column=col_pi_ln + n_st - 1)
            ws.merge_cells(start_row=5, start_column=col_pi2, end_row=5, end_column=col_pi2 + n_st - 1)
        ws.cell(row=5, column=col_pi_ln, value="pilnpi").font = FONT_HEADER
        ws.cell(row=5, column=col_pi_ln).fill = FILL_HEADER
        ws.cell(row=5, column=col_pi_ln).alignment = ALIGN_CENTER

        ws.cell(row=5, column=col_pi2, value="pi²").font = FONT_HEADER
        ws.cell(row=5, column=col_pi2).fill = FILL_HEADER
        ws.cell(row=5, column=col_pi2).alignment = ALIGN_CENTER

        for i, st_id in enumerate(stasiuns):
            c1 = ws.cell(row=6, column=col_pi_ln + i, value=st_id)
            c1.font = FONT_HEADER
            c1.fill = FILL_HEADER
            c1.alignment = ALIGN_CENTER

            c2 = ws.cell(row=6, column=col_pi2 + i, value=st_id)
            c2.font = FONT_HEADER
            c2.fill = FILL_HEADER
            c2.alignment = ALIGN_CENTER

    last_main_col = 1 + n_st
    for r in (5, 6):
        for col in range(1, last_main_col + 1):
            ws.cell(row=r, column=col).border = BORDER_ALL
        if include_calc_cols:
            for col in range(col_pi_ln, col_pi_ln + n_st):
                ws.cell(row=r, column=col).border = BORDER_ALL
            for col in range(col_pi2, col_pi2 + n_st):
                ws.cell(row=r, column=col).border = BORDER_ALL

    pivot = df_jenis.pivot_table(
        index=["Kelas", "Genus"], columns="Stasiun", values="Kelimpahan", aggfunc="sum", fill_value=0
    )
    # Sudah diperbaiki: menggunakan .map() (kompatibel pandas terbaru)
    pivot_int = pivot.map(round_excel)
    totals = {s: int(pivot_int[s].sum()) if s in pivot_int.columns else 0 for s in stasiuns}

    row_idx = 7
    for kelas, grp in pivot_int.groupby(level=0):
        ws.cell(row=row_idx, column=1, value=str(kelas).upper()).font = FONT_CLASS
        for col in range(1, last_main_col + 1):
            cell = ws.cell(row=row_idx, column=col)
            cell.fill = FILL_CLASS
            cell.border = BORDER_ALL
        if include_calc_cols:
            for col in range(col_pi_ln, col_pi_ln + n_st):
                ws.cell(row=row_idx, column=col).fill = FILL_CLASS
                ws.cell(row=row_idx, column=col).border = BORDER_ALL
            for col in range(col_pi2, col_pi2 + n_st):
                ws.cell(row=row_idx, column=col).fill = FILL_CLASS
                ws.cell(row=row_idx, column=col).border = BORDER_ALL
        row_idx += 1

        for (_, genus), vals in grp.iterrows():
            c_name = ws.cell(row=row_idx, column=1, value=format_nama_ilmiah(genus))
            c_name.alignment = ALIGN_LEFT
            c_name.border = BORDER_ALL

            for i, s in enumerate(stasiuns):
                n_val = int(vals.get(s, 0))
                c_val = ws.cell(row=row_idx, column=2 + i, value=n_val)
                c_val.font = FONT_DATA
                c_val.number_format = "#,##0"
                c_val.alignment = ALIGN_RIGHT
                c_val.border = BORDER_ALL

                if include_calc_cols:
                    p = (n_val / totals[s]) if (totals[s] > 0 and n_val > 0) else 0
                    c_pi = ws.cell(row=row_idx, column=col_pi_ln + i, value=round(-p * np.log(p), 6) if p > 0 else 0)
                    c_pi.font = FONT_DATA
                    c_pi.number_format = "0.000000"
                    c_pi.alignment = ALIGN_RIGHT
                    c_pi.border = BORDER_ALL

                    c_p2 = ws.cell(row=row_idx, column=col_pi2 + i, value=round(p ** 2, 6) if p > 0 else 0)
                    c_p2.font = FONT_DATA
                    c_p2.number_format = "0.000000"
                    c_p2.alignment = ALIGN_RIGHT
                    c_p2.border = BORDER_ALL
            row_idx += 1

    summary_defs = [
        ("Jumlah Taksa", "#,##0"),
        (f"Kelimpahan ({satuan_label})", "#,##0"),
        ("Indeks Keragaman (H')", "0.0000"),
        ("Indeks Keseragaman (E)", "0.0000"),
        ("Indeks Dominansi (C)", "0.0000"),
    ]

    for offset, (lbl, num_fmt) in enumerate(summary_defs):
        r = row_idx + offset
        bdr = BORDER_SUMMARY_BOTTOM if offset == len(summary_defs) - 1 else BORDER_ALL
        c_lbl = ws.cell(row=r, column=1, value=lbl)
        c_lbl.font = FONT_BOLD
        c_lbl.fill = FILL_SUMMARY
        c_lbl.border = bdr
        c_lbl.alignment = ALIGN_LEFT

        for i, s in enumerate(stasiuns):
            col_vals = pivot_int[s].values if s in pivot_int.columns else np.array([])
            present = col_vals[col_vals > 0]
            S = int(len(present))
            N_tot = int(present.sum())
            if N_tot > 0 and S > 0:
                pi = present / N_tot
                H = -np.sum(pi * np.log(pi))
                E = H / np.log(S) if S > 1 else 0.0
                C = np.sum(pi ** 2)
            else:
                H = E = C = 0.0

            val_map = [S, N_tot, round(float(H), 6), round(float(E), 6), round(float(C), 6)]
            c_v = ws.cell(row=r, column=2 + i, value=val_map[offset])
            c_v.font = FONT_BOLD
            c_v.fill = FILL_SUMMARY
            c_v.number_format = num_fmt
            c_v.alignment = ALIGN_RIGHT
            c_v.border = bdr

    note_row = row_idx + len(summary_defs) + 1
    ws.cell(row=note_row, column=1, value="Perhitungan Plankton menggunakan Ln").font = FONT_NOTE

    ws.views.sheetView[0].showGridLines = True
    auto_fit_columns(ws)


def build_sheet_hit(wb, sheet_name, df_jenis, jenis_label, params_map):
    """Membuat sheet 'Fito hit' atau 'Zoo hit' dengan parameter berbeda untuk setiap kode stasiun."""
    ws = wb.create_sheet(title=sheet_name)
    stasiuns = sorted(df_jenis["Stasiun"].unique().tolist())
    n_st = len(stasiuns)

    ws["A1"] = "No/mL"
    ws["A1"].font = FONT_HEADER
    ws["A1"].fill = FILL_HEADER
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    ws["C1"] = "= (C × 1000 mm³) / (L × D × W × S)"
    ws["C1"].font = FONT_HEADER
    ws["C1"].fill = FILL_HEADER
    for col in range(1, 4):
        ws.cell(row=1, column=col).border = BORDER_ALL

    for i, st_id in enumerate(stasiuns):
        c = ws.cell(row=2, column=4 + i, value=st_id)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_ALL

    param_labels_1 = [
        ("L (panjang strip, mm)", "L"),
        ("D (kedalaman strip, mm)", "D"),
        ("W (lebar setiap strip, mm)", "W"),
        ("S (jumlah strip yg dicacah)", "S"),
    ]
    for idx, (label, key) in enumerate(param_labels_1, start=3):
        ws.cell(row=idx, column=1, value=label).font = FONT_DATA
        ws.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=2)
        c_eq = ws.cell(row=idx, column=3, value="=")
        c_eq.alignment = ALIGN_CENTER
        for col in range(1, 4):
            ws.cell(row=idx, column=col).border = BORDER_ALL
        for i, st_id in enumerate(stasiuns):
            p = params_map.get((st_id, jenis_label), {})
            cv = ws.cell(row=idx, column=4 + i, value=p.get(key, 0))
            cv.font = FONT_DATA
            cv.alignment = ALIGN_RIGHT
            cv.border = BORDER_ALL

    ws["A8"] = "Kelimpahan (ni)"
    ws["A8"].font = FONT_HEADER
    ws["A8"].fill = FILL_HEADER
    ws.merge_cells("A8:B8")
    ws["C8"] = "= No/mL × Vt/Vd × fp"
    ws["C8"].font = FONT_HEADER
    ws["C8"].fill = FILL_HEADER
    for col in range(1, 4):
        ws.cell(row=8, column=col).border = BORDER_ALL

    for i, st_id in enumerate(stasiuns):
        c = ws.cell(row=9, column=4 + i, value=st_id)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_ALL

    param_labels_2 = [
        ("Volume air yang disaring (Vd)", "Vd"),
        ("Volume air tersaring (Vt)", "Vt"),
        ("Faktor pengencer (fp)", "fp"),
    ]
    for idx, (label, key) in enumerate(param_labels_2, start=10):
        ws.cell(row=idx, column=1, value=label).font = FONT_DATA
        ws.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=2)
        c_eq = ws.cell(row=idx, column=3, value="=")
        c_eq.alignment = ALIGN_CENTER
        for col in range(1, 4):
            ws.cell(row=idx, column=col).border = BORDER_ALL
        for i, st_id in enumerate(stasiuns):
            p = params_map.get((st_id, jenis_label), {})
            cv = ws.cell(row=idx, column=4 + i, value=p.get(key, 0))
            cv.font = FONT_DATA
            cv.alignment = ALIGN_RIGHT
            cv.border = BORDER_ALL

    pivot_c = df_jenis.pivot_table(
        index=["Kelas", "Genus"], columns="Stasiun", values="n (Tercacah)", aggfunc="sum", fill_value=0
    )
    row_idx = 15
    c_org = ws.cell(row=row_idx, column=1, value="ORGANISME")
    c_org.font = FONT_HEADER
    c_org.fill = FILL_HEADER
    c_org.alignment = ALIGN_CENTER
    c_org.border = BORDER_ALL

    for i, s in enumerate(stasiuns):
        cs = ws.cell(row=row_idx, column=2 + i, value=s)
        cs.font = FONT_HEADER
        cs.fill = FILL_HEADER
        cs.alignment = ALIGN_CENTER
        cs.border = BORDER_ALL
    row_idx += 1

    last_col = 1 + n_st
    for kelas, grp in pivot_c.groupby(level=0):
        ws.cell(row=row_idx, column=1, value=str(kelas).upper()).font = FONT_CLASS
        for col in range(1, last_col + 1):
            cell = ws.cell(row=row_idx, column=col)
            cell.fill = FILL_CLASS
            cell.border = BORDER_ALL
        row_idx += 1

        for (_, genus), vals in grp.iterrows():
            c_name = ws.cell(row=row_idx, column=1, value=format_nama_ilmiah(genus))
            c_name.alignment = ALIGN_LEFT
            c_name.border = BORDER_ALL
            for i, s in enumerate(stasiuns):
                c_val = int(vals.get(s, 0))
                cv = ws.cell(row=row_idx, column=2 + i, value=c_val)
                cv.font = FONT_DATA
                cv.number_format = "#,##0"
                cv.alignment = ALIGN_RIGHT
                cv.border = BORDER_ALL
            row_idx += 1

    auto_fit_columns(ws)

# ==========================================
# 3. INISIALISASI SESSION STATE
# ==========================================
if "data_input" not in st.session_state:
    st.session_state.data_input = []
if "params_per_stasiun" not in st.session_state:
    st.session_state.params_per_stasiun = {}
if "hasil_worms" not in st.session_state:
    st.session_state.hasil_worms = None

db_genus = load_genus_db()

# ==========================================
# 4. SIDEBAR: KATEGORI, DEFAULT & API WoRMS
# ==========================================
with st.sidebar:
    st.header("⚙️ Pengaturan Umum")
    jenis_aktif = st.radio("Kategori Organisme", ["Fitoplankton", "Zooplankton", "Bentos"])

    if jenis_aktif == "Bentos":
        metode_aktif = "Bentos (Luas Area)"
    else:
        metode_aktif = st.selectbox("Metode Pencacahan", ["Strip SRC", "Sensus SRC (1 mL)"])
        st.caption("Ukuran dasar SRC (berlaku untuk semua stasiun):")
        L_def = st.number_input("Panjang Strip (L) mm", value=20.0, step=1.0)
        D_def = st.number_input("Kedalaman Strip (D) mm", value=1.0, step=0.5)
        W_def = st.number_input("Lebar Strip (W) mm", value=1.0, step=0.5)

    st.divider()
    st.header("🌐 Cari Genus Baru di WoRMS")
    input_cari = st.text_input("Ketik nama genus (tanpa 'sp.')", placeholder="Misal: Nereis atau Noctiluca")
    if st.button("🔍 Cari di API WoRMS"):
        if input_cari.strip():
            with st.spinner("Menghubungi marinespecies.org..."):
                st.session_state.hasil_worms = cari_takson_worms(input_cari)
        else:
            st.warning("Masukkan nama genus dulu.")

    if st.session_state.hasil_worms:
        hw = st.session_state.hasil_worms
        if hw["ditemukan"]:
            st.success(f"**Ditemukan:** *{hw['nama_resmi']}* ({hw['status']})\n\n"
                       f"**Kelas:** {hw['kelas']} | **Filum:** {hw['filum']}")
            with st.form("simpan_worms"):
                pil_jenis = st.selectbox("Simpan sebagai kategori:", ["Fitoplankton", "Zooplankton", "Bentos"])
                nama_simpan = st.text_input("Nama tampil di dropdown", value=f"{hw['nama_resmi']} sp.")
                if st.form_submit_button("💾 Simpan ke Database Lokal"):
                    if save_new_genus(pil_jenis, hw["kelas"], nama_simpan):
                        st.success(f"'{nama_simpan}' berhasil disimpan ke database!")
                        st.session_state.hasil_worms = None
                        st.rerun()
                    else:
                        st.warning("Genus ini sudah ada di database.")
        else:
            st.error(hw["pesan"])

# ==========================================
# 5. HALAMAN UTAMA: PARAMETER PER STASIUN & FORM INPUT
# ==========================================
st.title("🔬 Kalkulator & Input Data Plankton / Bentos")
st.caption("Setiap **Kode Stasiun** kini dapat memiliki nilai **Vd, Vt, fp, dan Jumlah Strip (S)** yang berbeda-beda. Cukup ubah kode stasiun lalu atur parameternya sebelum klik **Tambah Data**.")

# Input Kode Stasiun aktif (di luar form agar parameter stasiun langsung terbaca)
stasiun_input = st.text_input("📍 Kode Stasiun Aktif", value="2884").strip()
key_param = (stasiun_input, jenis_aktif)

# Ambil nilai tersimpan untuk stasiun ini jika sudah pernah diinput
saved_p = st.session_state.params_per_stasiun.get(key_param, {})

with st.expander(f"⚙️ Atur Parameter Khusus Stasiun **{stasiun_input}** ({jenis_aktif})", expanded=True):
    if jenis_aktif == "Bentos":
        pc1, pc2 = st.columns(2)
        with pc1:
            luas_st = st.number_input("Luas bukaan grab/transect (m²)", value=float(saved_p.get("luas_area", 0.05)), step=0.01, format="%.3f", key=f"luas_{stasiun_input}_{jenis_aktif}")
        with pc2:
            ulangan_st = st.number_input("Jumlah ulangan grab", value=int(saved_p.get("jumlah_ulangan", 1)), min_value=1, step=1, key=f"ul_{stasiun_input}_{jenis_aktif}")
        current_params = {
            "metode": metode_aktif, "luas_area": luas_st, "jumlah_ulangan": ulangan_st,
            "L": 20.0, "D": 1.0, "W": 1.0, "S": 15.0, "Vd": 0.05, "Vt": 50.0, "fp": 1.0
        }
    else:
        pc1, pc2, pc3, pc4 = st.columns(4)
        with pc1:
            s_val = st.number_input(
                "Jumlah Strip (S)",
                value=float(saved_p.get("S", 15.0 if jenis_aktif == "Fitoplankton" else 100.0)),
                step=1.0,
                key=f"S_{stasiun_input}_{jenis_aktif}"
            )
        with pc2:
            vd_val = st.number_input(
                "Volume Disaring (Vd) L/m³",
                value=float(saved_p.get("Vd", 0.05)),
                step=0.01,
                format="%.3f",
                key=f"Vd_{stasiun_input}_{jenis_aktif}"
            )
        with pc3:
            vt_val = st.number_input(
                "Volume Tersaring (Vt) mL",
                value=float(saved_p.get("Vt", 50.0)),
                step=1.0,
                key=f"Vt_{stasiun_input}_{jenis_aktif}"
            )
        with pc4:
            fp_val = st.number_input(
                "Faktor Pengencer (fp)",
                value=float(saved_p.get("fp", 1.0)),
                step=0.5,
                key=f"fp_{stasiun_input}_{jenis_aktif}"
            )
        current_params = {
            "metode": metode_aktif,
            "L": L_def, "D": D_def, "W": W_def,
            "S": s_val, "Vd": vd_val, "Vt": vt_val, "fp": fp_val
        }

# Simpan otomatis parameter stasiun aktif
st.session_state.params_per_stasiun[key_param] = current_params

filtered_db = db_genus[db_genus["Jenis"] == jenis_aktif].copy()
filtered_db["Label"] = filtered_db["Genus"] + "  —  [" + filtered_db["Kelas"] + "]"
opsi_genus = filtered_db["Label"].tolist()

with st.form("form_input_organisme", clear_on_submit=True):
    col1, col2, col3 = st.columns([3, 1, 1])
    with col1:
        pilihan_label = st.selectbox(
            f"Cari & Pilih Genus ({jenis_aktif})",
            options=opsi_genus,
            index=None,
            placeholder="Ketik beberapa huruf..."
        )
    with col2:
        jumlah = st.number_input("Jumlah (n)", min_value=1, step=1, value=1)
    with col3:
        st.write("")
        st.write("")
        tambah_btn = st.form_submit_button("➕ Tambah Data", use_container_width=True)

    if tambah_btn:
        if not stasiun_input:
            st.error("Isi Kode Stasiun terlebih dahulu.")
        elif pilihan_label is None:
            st.error("Silakan pilih genus terlebih dahulu.")
        else:
            row_info = filtered_db[filtered_db["Label"] == pilihan_label].iloc[0]
            st.session_state.params_per_stasiun[key_param] = current_params
            st.session_state.data_input.append({
                "Stasiun": stasiun_input,
                "Jenis": jenis_aktif,
                "Kelas": row_info["Kelas"],
                "Genus": row_info["Genus"],
                "n (Tercacah)": jumlah
            })
            st.success(f"Ditambahkan: {row_info['Genus']} ({jumlah}) di Stasiun {stasiun_input}")

# ==========================================
# 6. KALKULASI PER STASIUN & EXPORT EXCEL
# ==========================================
def hitung_faktor_stasiun(st_id, jenis):
    p = st.session_state.params_per_stasiun.get((st_id, jenis), {})
    if jenis == "Bentos":
        luas = p.get("luas_area", 0.05)
        ul = p.get("jumlah_ulangan", 1)
        return 1.0 / (luas * ul)
    else:
        if p.get("metode") == "Sensus SRC (1 mL)":
            vol_obs_ml = 1.0
        else:
            L_v = p.get("L", 20.0)
            D_v = p.get("D", 1.0)
            W_v = p.get("W", 1.0)
            S_v = p.get("S", 15.0)
            vol_obs_ml = (L_v * D_v * W_v * S_v) / 1000.0
        Vd_v = p.get("Vd", 0.05)
        Vt_v = p.get("Vt", 50.0)
        fp_v = p.get("fp", 1.0)
        return (Vt_v / (vol_obs_ml * Vd_v)) * fp_v

if st.session_state.data_input:
    df_raw = pd.DataFrame(st.session_state.data_input)
    df_grouped = df_raw.groupby(["Stasiun", "Jenis", "Kelas", "Genus"], as_index=False)["n (Tercacah)"].sum()

    # Hitung faktor pengali dan kelimpahan unik untuk setiap stasiun
    df_grouped["Faktor Pengali"] = df_grouped.apply(
        lambda r: hitung_faktor_stasiun(r["Stasiun"], r["Jenis"]), axis=1
    )
    df_grouped["Kelimpahan"] = df_grouped.apply(
        lambda r: round_excel(r["n (Tercacah)"] * r["Faktor Pengali"]), axis=1
    )

    rekap_list = []
    for (stasiun_id, jns), grp in df_grouped.groupby(["Stasiun", "Jenis"]):
        abund = grp["Kelimpahan"].values
        abund = abund[abund > 0]
        S = int(len(abund))
        N_tot = int(abund.sum())
        faktor_st = float(grp["Faktor Pengali"].iloc[0])
        p_info = st.session_state.params_per_stasiun.get((stasiun_id, jns), {})

        if N_tot > 0 and S > 0:
            pi = abund / N_tot
            H = -np.sum(pi * np.log(pi))
            E = H / np.log(S) if S > 1 else 0.0
            C = np.sum(pi ** 2)
            d = (S - 1) / np.log(N_tot) if N_tot > 1 else 0.0
        else:
            H = E = C = d = 0.0

        rekap_list.append({
            "Stasiun": stasiun_id,
            "Jenis": jns,
            "S (Strip)": p_info.get("S", "-"),
            "Vd": p_info.get("Vd", "-"),
            "Vt": p_info.get("Vt", "-"),
            "fp": p_info.get("fp", "-"),
            "Jumlah Taksa": S,
            "n (Tercacah)": int(grp["n (Tercacah)"].sum()),
            "Faktor Pengali": round(faktor_st, 2),
            "Kelimpahan Total": N_tot,
            "H' (Shannon)": round(float(H), 4),
            "E (Keseragaman)": round(float(E), 4),
            "C (Dominansi)": round(float(C), 4),
            "d (Margalef)": round(float(d), 4)
        })
    df_indeks = pd.DataFrame(rekap_list)

    st.divider()
    tab1, tab2, tab3 = st.tabs(["📊 Hasil Indeks Ekologi", "📋 Tabel Input & Kelimpahan", "🗄️ Lihat Database Genus"])
    with tab1:
        st.dataframe(df_indeks, use_container_width=True, hide_index=True)
    with tab2:
        st.dataframe(df_grouped, use_container_width=True, hide_index=True)
    with tab3:
        st.dataframe(db_genus, use_container_width=True, hide_index=True)

    # File 1: Hitung Data Plankton (4 sheet)
    buf_hitung = BytesIO()
    wb_hit = openpyxl.Workbook()
    wb_hit.remove(wb_hit.active)

    df_fito = df_grouped[df_grouped["Jenis"] == "Fitoplankton"]
    df_zoo = df_grouped[df_grouped["Jenis"] == "Zooplankton"]

    if not df_fito.empty:
        build_sheet_hit(wb_hit, "Fito hit", df_fito, "Fitoplankton", st.session_state.params_per_stasiun)
        build_sheet_ni(wb_hit, "ni hit fito", df_fito, "Fitoplankton", include_calc_cols=True)
    if not df_zoo.empty:
        build_sheet_hit(wb_hit, "Zoo hit", df_zoo, "Zooplankton", st.session_state.params_per_stasiun)
        build_sheet_ni(wb_hit, "ni hit zoo", df_zoo, "Zooplankton", include_calc_cols=True)
    if df_fito.empty and df_zoo.empty:
        wb_hit.create_sheet(title="Data")
    wb_hit.save(buf_hitung)

    # File 2: Hasil Data Plankton (2 sheet)
    buf_hasil = BytesIO()
    wb_has = openpyxl.Workbook()
    wb_has.remove(wb_has.active)
    if not df_fito.empty:
        build_sheet_ni(wb_has, "Fito", df_fito, "Fitoplankton", include_calc_cols=False)
    if not df_zoo.empty:
        build_sheet_ni(wb_has, "Zoo", df_zoo, "Zooplankton", include_calc_cols=False)
    if df_fito.empty and df_zoo.empty:
        wb_has.create_sheet(title="Data")
    wb_has.save(buf_hasil)

    col_dl1, col_dl2, col_del = st.columns([2, 2, 1])
    with col_dl1:
        st.download_button(
            "📥 Download Hitung Data Plankton (4 Sheet)",
            data=buf_hitung.getvalue(),
            file_name="Hitung_Data_Plankton.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )
    with col_dl2:
        st.download_button(
            "📥 Download Hasil Data Plankton (2 Sheet)",
            data=buf_hasil.getvalue(),
            file_name="Hasil_Data_Plankton.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
    with col_del:
        if st.button("🗑️ Kosongkan", use_container_width=True):
            st.session_state.data_input = []
            st.session_state.params_per_stasiun = {}
            st.rerun()
else:
    st.info("Belum ada data yang diinput. Gunakan form di atas untuk mulai memasukkan hasil identifikasi.")
