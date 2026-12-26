import streamlit as st
import pandas as pd
import numpy as np
import requests
import os
from io import BytesIO
import openpyxl
from openpyxl.styles import Font

# --- KONFIGURASI HALAMAN ---
st.set_page_config(page_title="Kalkulator Plankton & Bentos", layout="wide")

DB_FILE = "database_genus.csv"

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
# 2. FUNGSI PEMBUAT SHEET EXCEL FORMAT LAB
# ==========================================
def build_sheet_ni(wb, sheet_name, df_jenis, jenis_label, include_calc_cols=True):
    """Membuat sheet format 'ni hit fito/zoo' atau laporan bersih 'Fito/Zoo'."""
    ws = wb.create_sheet(title=sheet_name)
    stasiuns = sorted(df_jenis["Stasiun"].unique().tolist())

    # Header Laporan
    ws["A1"] = "HASIL ANALISIS LABORATORIUM"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "Kode"
    ws["B2"] = f": {', '.join(stasiuns)}"
    satuan_label = "sel/m3" if "Fito" in jenis_label else "Ind/m3"
    ws["A4"] = f"Kelimpahan {jenis_label} ({satuan_label})"
    ws["A4"].font = Font(bold=True)

    ws["A5"] = "ORGANISME"
    ws["A5"].font = Font(bold=True)
    ws["B5"] = "Kode Lab"
    ws["B5"].font = Font(bold=True)
    for i, st_id in enumerate(stasiuns):
        ws.cell(row=6, column=2 + i, value=st_id).font = Font(bold=True)

    n_st = len(stasiuns)
    col_pi_ln = 2 + n_st + 1       # Kolom mulai pilnpi
    col_pi2 = col_pi_ln + n_st + 1 # Kolom mulai pi2

    if include_calc_cols:
        ws.cell(row=6, column=col_pi_ln, value="pilnpi").font = Font(bold=True)
        ws.cell(row=6, column=col_pi2, value="pi2").font = Font(bold=True)
        for i, st_id in enumerate(stasiuns):
            ws.cell(row=5, column=col_pi_ln + i, value=st_id).font = Font(bold=True)
            ws.cell(row=5, column=col_pi2 + i, value=st_id).font = Font(bold=True)

    # Susun Pivot per Kelas & Genus
    pivot = df_jenis.pivot_table(
        index=["Kelas", "Genus"], columns="Stasiun", values="Kelimpahan", aggfunc="sum", fill_value=0
    )
    totals = {s: pivot[s].sum() if s in pivot.columns else 0 for s in stasiuns}

    row_idx = 7
    for kelas, grp in pivot.groupby(level=0):
        ws.cell(row=row_idx, column=1, value=kelas).font = Font(bold=True)
        row_idx += 1
        for (_, genus), vals in grp.iterrows():
            ws.cell(row=row_idx, column=1, value=genus)
            for i, s in enumerate(stasiuns):
                n_val = round(float(vals.get(s, 0)), 0)
                ws.cell(row=row_idx, column=2 + i, value=n_val)
                if include_calc_cols and totals[s] > 0 and n_val > 0:
                    p = n_val / totals[s]
                    ws.cell(row=row_idx, column=col_pi_ln + i, value=round(-p * np.log(p), 6))
                    ws.cell(row=row_idx, column=col_pi2 + i, value=round(p ** 2, 6))
            row_idx += 1

    # Baris Ringkasan Indeks Ekologi
    row_idx += 1
    labels = [
        "Jumlah Taksa",
        f"Kelimpahan ({satuan_label})",
        "Indeks Keragaman",
        "Indeks Keseragaman",
        "Indeks Dominansi",
    ]
    for offset, lbl in enumerate(labels):
        ws.cell(row=row_idx + offset, column=1, value=lbl).font = Font(bold=True)

    for i, s in enumerate(stasiuns):
        col_vals = pivot[s].values if s in pivot.columns else np.array([])
        present = col_vals[col_vals > 0]
        S = len(present)
        N_tot = present.sum()
        if N_tot > 0 and S > 0:
            pi = present / N_tot
            H = -np.sum(pi * np.log(pi))
            E = H / np.log(S) if S > 1 else 0.0
            C = np.sum(pi ** 2)
        else:
            H = E = C = 0.0

        ws.cell(row=row_idx, column=2 + i, value=S)
        ws.cell(row=row_idx + 1, column=2 + i, value=round(N_tot, 0))
        ws.cell(row=row_idx + 2, column=2 + i, value=round(H, 6))
        ws.cell(row=row_idx + 3, column=2 + i, value=round(E, 6))
        ws.cell(row=row_idx + 4, column=2 + i, value=round(C, 6))

    ws.cell(row=row_idx + 5, column=1, value="Perhitungan Plankton menggunakan Ln")


def build_sheet_hit(wb, sheet_name, df_jenis, params):
    """Membuat sheet format 'Fito hit' atau 'Zoo hit'."""
    ws = wb.create_sheet(title=sheet_name)
    stasiuns = sorted(df_jenis["Stasiun"].unique().tolist())

    ws["A1"] = "No/ml"
    ws["C1"] = "= (C x 1000 mm3)/(L x D x W x S)"
    param_rows = [
        ("L (panjang strip, mm)", params["L"]),
        ("D (kedalaman strip, mm)", params["D"]),
        ("W (lebar setiap strip, mm)", params["W"]),
        ("S (jumlah strip yg dicacah)", params["S"]),
    ]
    for idx, (label, val) in enumerate(param_rows, start=3):
        ws.cell(row=idx, column=1, value=label)
        ws.cell(row=idx, column=3, value="=")
        for i in range(len(stasiuns)):
            ws.cell(row=idx, column=4 + i, value=val)

    ws["A8"] = "Kelimpahan (ni)"
    ws["C8"] = "= No/mL x Vt/Vd x fp"
    param_rows2 = [
        ("Volume air yang disaring (Vd)", params["Vd"]),
        ("Volume air tersaring (Vt)", params["Vt"]),
        ("Faktor pengencer (fp)", params["fp"]),
    ]
    for idx, (label, val) in enumerate(param_rows2, start=10):
        ws.cell(row=idx, column=1, value=label)
        ws.cell(row=idx, column=3, value="=")
        for i in range(len(stasiuns)):
            ws.cell(row=idx, column=4 + i, value=val)

    # Header Tabel Cacahan (C)
    pivot_c = df_jenis.pivot_table(
        index=["Kelas", "Genus"], columns="Stasiun", values="n (Tercacah)", aggfunc="sum", fill_value=0
    )
    row_idx = 16
    ws.cell(row=row_idx, column=1, value="ORGANISME").font = Font(bold=True)
    for i, s in enumerate(stasiuns):
        ws.cell(row=row_idx, column=2 + i, value=s).font = Font(bold=True)
    row_idx += 1

    for kelas, grp in pivot_c.groupby(level=0):
        ws.cell(row=row_idx, column=1, value=kelas).font = Font(bold=True)
        row_idx += 1
        for (_, genus), vals in grp.iterrows():
            ws.cell(row=row_idx, column=1, value=genus)
            for i, s in enumerate(stasiuns):
                c_val = float(vals.get(s, 0))
                ws.cell(row=row_idx, column=2 + i, value=c_val if c_val > 0 else None)
            row_idx += 1

# ==========================================
# 3. INISIALISASI SESSION STATE
# ==========================================
if "data_input" not in st.session_state:
    st.session_state.data_input = []
if "hasil_worms" not in st.session_state:
    st.session_state.hasil_worms = None

db_genus = load_genus_db()

# ==========================================
# 4. SIDEBAR: PARAMETER & API WoRMS
# ==========================================
with st.sidebar:
    st.header("⚙️ Pengaturan & Parameter")
    jenis_aktif = st.radio("Kategori Organisme", ["Fitoplankton", "Zooplankton", "Bentos"])

    if jenis_aktif == "Bentos":
        metode = "Bentos (Luas Area)"
        st.subheader("Parameter Luas Sampling Bentos")
        luas_area = st.number_input("Luas bukaan grab/transect (m²)", value=0.05, step=0.01, format="%.3f")
        jumlah_ulangan = st.number_input("Jumlah ulangan grab", value=1, min_value=1, step=1)
        # Nilai default agar tidak error saat export
        L, D, W, s_strip, Vd, Vt, fp = 20.0, 1.0, 1.0, 15.0, 0.05, 50.0, 1.0
    else:
        metode = st.selectbox("Metode Pencacahan", ["Strip SRC", "Sensus SRC (1 mL)"])
        st.subheader("Parameter Rumus Plankton")
        L = st.number_input("Panjang Strip (L) mm", value=20.0, step=1.0)
        D = st.number_input("Kedalaman Strip (D) mm", value=1.0, step=0.5)
        W = st.number_input("Lebar Strip (W) mm", value=1.0, step=0.5)
        s_strip = st.number_input(
            "Jumlah Strip (s)",
            value=15.0 if jenis_aktif == "Fitoplankton" else 100.0,
            step=1.0
        )
        Vd = st.number_input("Volume Disaring (Vd) L/m³", value=0.05, step=0.01, format="%.3f")
        Vt = st.number_input("Volume Tersaring (Vt) mL", value=50.0, step=1.0)
        fp = st.number_input("Faktor Pengenceran (fp)", value=1.0, step=0.5)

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
            st.success(f"**Ditemukan:** {hw['nama_resmi']} ({hw['status']})\n\n"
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
# 5. HALAMAN UTAMA: FORM INPUT
# ==========================================
st.title("🔬 Kalkulator & Input Data Plankton / Bentos")
st.caption("Ketik beberapa huruf pada kolom Genus untuk tebakan otomatis dari database lokal. Jika belum ada, cari lewat sidebar **API WoRMS**.")

filtered_db = db_genus[db_genus["Jenis"] == jenis_aktif].copy()
filtered_db["Label"] = filtered_db["Genus"] + "  —  [" + filtered_db["Kelas"] + "]"
opsi_genus = filtered_db["Label"].tolist()

with st.form("form_input_organisme", clear_on_submit=True):
    col1, col2, col3, col4 = st.columns([1.2, 2.8, 1, 1])
    with col1:
        stasiun = st.text_input("Kode Stasiun", value="2884")
    with col2:
        pilihan_label = st.selectbox(
            f"Cari & Pilih Genus ({jenis_aktif})",
            options=opsi_genus,
            index=None,
            placeholder="Ketik beberapa huruf..."
        )
    with col3:
        jumlah = st.number_input("Jumlah (n)", min_value=1, step=1, value=1)
    with col4:
        st.write("")
        st.write("")
        tambah_btn = st.form_submit_button("➕ Tambah Data", use_container_width=True)

    if tambah_btn:
        if pilihan_label is None:
            st.error("Silakan pilih genus terlebih dahulu.")
        else:
            row_info = filtered_db[filtered_db["Label"] == pilihan_label].iloc[0]
            st.session_state.data_input.append({
                "Stasiun": stasiun.strip(),
                "Jenis": jenis_aktif,
                "Kelas": row_info["Kelas"],
                "Genus": row_info["Genus"],
                "n (Tercacah)": jumlah
            })
            st.success(f"Ditambahkan: {row_info['Genus']} ({jumlah}) di Stasiun {stasiun}")

# ==========================================
# 6. KALKULASI, TAMPILAN & EXPORT EXCEL
# ==========================================
if st.session_state.data_input:
    df_raw = pd.DataFrame(st.session_state.data_input)
    df_grouped = df_raw.groupby(["Stasiun", "Jenis", "Kelas", "Genus"], as_index=False)["n (Tercacah)"].sum()

    # Hitung faktor kelimpahan
    if jenis_aktif == "Bentos":
        faktor = 1.0 / (luas_area * jumlah_ulangan)
        satuan = "ind/m²"
    else:
        if metode == "Sensus SRC (1 mL)":
            vol_obs_ml = 1.0
        else:
            vol_obs_ml = (L * D * W * s_strip) / 1000.0
        faktor = (Vt / (vol_obs_ml * Vd)) * fp
        satuan = "ind/sat.Vd"

    df_grouped["Kelimpahan"] = (df_grouped["n (Tercacah)"] * faktor).round(2)

    # Hitung Indeks Ekologi per Stasiun
    rekap_list = []
    for stasiun_id, grp in df_grouped.groupby("Stasiun"):
        abund = grp["Kelimpahan"].values
        abund = abund[abund > 0]
        S = len(abund)
        N_tot = abund.sum()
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
            "S (Spesies)": S,
            "n (Total Tercacah)": int(grp["n (Tercacah)"].sum()),
            "Faktor Pengali": round(faktor, 2),
            f"Kelimpahan Total ({satuan})": round(N_tot, 2),
            "H' (Shannon)": round(H, 4),
            "E (Keseragaman)": round(E, 4),
            "C (Dominansi)": round(C, 4),
            "d (Margalef)": round(d, 4)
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

    # Siapkan File 1: Hitung Data Plankton (4 sheet)
    buf_hitung = BytesIO()
    wb_hit = openpyxl.Workbook()
    wb_hit.remove(wb_hit.active)
    params_dict = {"L": L, "D": D, "W": W, "S": s_strip, "Vd": Vd, "Vt": Vt, "fp": fp}

    df_fito = df_grouped[df_grouped["Jenis"] == "Fitoplankton"]
    df_zoo = df_grouped[df_grouped["Jenis"] == "Zooplankton"]

    if not df_fito.empty:
        build_sheet_hit(wb_hit, "Fito hit", df_fito, params_dict)
        build_sheet_ni(wb_hit, "ni hit fito", df_fito, "Fitoplankton", include_calc_cols=True)
    if not df_zoo.empty:
        build_sheet_hit(wb_hit, "Zoo hit", df_zoo, params_dict)
        build_sheet_ni(wb_hit, "ni hit zoo", df_zoo, "Zooplankton", include_calc_cols=True)
    if df_fito.empty and df_zoo.empty:
        wb_hit.create_sheet(title="Data")
    wb_hit.save(buf_hitung)

    # Siapkan File 2: Hasil Data Plankton (2 sheet)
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
            st.rerun()
else:
    st.info("Belum ada data yang diinput. Gunakan form di atas untuk mulai memasukkan hasil identifikasi.")
