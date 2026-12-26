import streamlit as st
import pandas as pd
import numpy as np
import os
from io import BytesIO

st.set_page_config(page_title="Kalkulator Plankton", layout="wide")

DB_FILE = "database_genus.csv"

# --- Fungsi Load & Save Database Genus ---
def load_genus_db():
    if not os.path.exists(DB_FILE):
        # Buat database awal otomatis jika file belum ada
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
        ]
        df = pd.DataFrame(data, columns=["Jenis", "Kelas", "Genus"])
        df.to_csv(DB_FILE, index=False)
        return df
    return pd.read_csv(DB_FILE)

def save_new_genus(jenis, kelas, genus):
    df = load_genus_db()
    if genus.strip() not in df["Genus"].values:
        new_row = pd.DataFrame([[jenis, kelas.upper(), genus.strip()]], columns=["Jenis", "Kelas", "Genus"])
        df = pd.concat([df, new_row], ignore_index=True).sort_values(["Jenis", "Kelas", "Genus"])
        df.to_csv(DB_FILE, index=False)
        return True
    return False

# --- Inisialisasi Session State untuk menyimpan data input sementara ---
if "data_input" not in st.session_state:
    st.session_state.data_input = []

db_genus = load_genus_db()

# --- SIDEBAR: Tambah Genus Baru & Parameter Sampel ---
with st.sidebar:
    st.header("⚙️ Parameter Sampel")
    jenis_aktif = st.radio("Pilih Jenis Plankton", ["Fitoplankton", "Zooplankton"])
    metode = st.selectbox("Metode Pencacahan", ["Strip SRC", "Sensus SRC (1 mL)"])
    
    st.subheader("Parameter Rumus")
    L = st.number_input("Panjang Strip (L) mm", value=20.0, step=1.0)
    D = st.number_input("Kedalaman Strip (D) mm", value=1.0, step=0.5)
    W = st.number_input("Lebar Strip (W) mm", value=1.0, step=0.5)
    s_strip = st.number_input("Jumlah Strip (s)", value=15.0 if jenis_aktif == "Fitoplankton" else 100.0, step=1.0)
    Vd = st.number_input("Volume Disaring (Vd) L/m³", value=0.05, step=0.01, format="%.3f")
    Vt = st.number_input("Volume Tersaring (Vt) mL", value=50.0, step=1.0)
    fp = st.number_input("Faktor Pengenceran (fp)", value=1.0, step=0.5)

    st.divider()
    st.header("➕ Tambah Genus ke Database")
    with st.form("form_tambah_genus", clear_on_submit=True):
        new_jenis = st.selectbox("Jenis", ["Fitoplankton", "Zooplankton"])
        new_kelas = st.text_input("Kelas (misal: BACILLARIOPHYCEAE)")
        new_genus = st.text_input("Nama Genus (misal: Navicula sp.)")
        submit_db = st.form_submit_button("Simpan ke Database")
        if submit_db and new_genus and new_kelas:
            if save_new_genus(new_jenis, new_kelas, new_genus):
                st.success(f"'{new_genus}' berhasil ditambahkan!")
                st.rerun()
            else:
                st.warning("Genus sudah ada di database.")

# --- HALAMAN UTAMA ---
st.title("🔬 Input & Kalkulator Plankton")
st.caption("Ketik beberapa huruf pada kolom Genus untuk memunculkan tebakan otomatis, lalu klik dan isi angkanya.")

# Filter database genus sesuai jenis plankton yang sedang dipilih
filtered_db = db_genus[db_genus["Jenis"] == jenis_aktif].copy()
# Format tampilan dropdown: "Genus (Kelas)"
filtered_db["Label"] = filtered_db["Genus"] + "  —  [" + filtered_db["Kelas"] + "]"
opsi_genus = filtered_db["Label"].tolist()

# Form Input Identifikasi
with st.form("form_input_plankton", clear_on_submit=True):
    col1, col2, col3, col4 = st.columns([1.2, 2.8, 1, 1])
    with col1:
        stasiun = st.text_input("Kode Stasiun", value="2884")
    with col2:
        # Di sinilah fitur autocomplete bekerja!
        pilihan_label = st.selectbox(
            "Cari & Pilih Genus (ketik beberapa huruf)",
            options=opsi_genus,
            index=None,
            placeholder="Contoh: ketik 'Ske' atau 'Chae'..."
        )
    with col3:
        jumlah = st.number_input("Jumlah (n)", min_value=1, step=1, value=1)
    with col4:
        st.write("") # spasi agar tombol sejajar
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

# --- TAMPILAN DATA & HASIL PERHITUNGAN ---
if st.session_state.data_input:
    df_raw = pd.DataFrame(st.session_state.data_input)
    
    # Gabungkan jika ada genus & stasiun yang sama diinput dua kali
    df_grouped = df_raw.groupby(["Stasiun", "Jenis", "Kelas", "Genus"], as_index=False)["n (Tercacah)"].sum()

    # Hitung Faktor Kelimpahan
    if metode == "Sensus SRC (1 mL)":
        vol_obs_ml = 1.0
    else:
        vol_obs_ml = (L * D * W * s_strip) / 1000.0
    faktor = (Vt / (vol_obs_ml * Vd)) * fp

    df_grouped["Kelimpahan (N)"] = (df_grouped["n (Tercacah)"] * faktor).round(2)

    # Hitung Indeks Ekologi per Stasiun
    rekap_list = []
    for stasiun_id, grp in df_grouped.groupby("Stasiun"):
        abund = grp["Kelimpahan (N)"].values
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
            "Kelimpahan Total": round(N_tot, 2),
            "H' (Shannon)": round(H, 4),
            "E (Keseragaman)": round(E, 4),
            "C (Dominansi)": round(C, 4),
            "d (Margalef)": round(d, 4)
        })
    df_indeks = pd.DataFrame(rekap_list)

    st.divider()
    tab1, tab2 = st.tabs(["📊 Hasil Indeks Ekologi", "📋 Tabel Input & Kelimpahan"])
    with tab1:
        st.dataframe(df_indeks, use_container_width=True, hide_index=True)
    with tab2:
        st.dataframe(df_grouped, use_container_width=True, hide_index=True)

    # Tombol Export Excel & Hapus Data
    col_a, col_b = st.columns([2, 1])
    with col_a:
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df_indeks.to_excel(writer, sheet_name="Indeks_Ekologi", index=False)
            df_grouped.to_excel(writer, sheet_name="Data_Kelimpahan", index=False)
        st.download_button(
            label="📥 Download Hasil ke Excel (.xlsx)",
            data=output.getvalue(),
            file_name="Hasil_Analisis_Plankton.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
    with col_b:
        if st.button("🗑️ Kosongkan Tabel Input"):
            st.session_state.data_input = []
            st.rerun()
else:
    st.info("Belum ada data yang diinput. Gunakan form di atas untuk mulai memasukkan hasil identifikasi.")