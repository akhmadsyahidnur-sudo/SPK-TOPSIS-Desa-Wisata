import os
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from io import BytesIO

# Konfigurasi Halaman
st.set_page_config(
    page_title="SPK Desa Wisata Jawa Barat - TOPSIS",
    page_icon="🏞️",
    layout="wide"
)

st.title("🏞️ Sistem Pendukung Keputusan Desa Wisata Terpadu Jawa Barat")
st.markdown("Pemeringkatan Desa/Kelurahan Wisata menggunakan Metode **TOPSIS** *(Technique for Order of Preference by Similarity to Ideal Solution)*")

# --- FUNGSI BACA EXCEL/CSV DENGAN DETEKSI HEADER OTOMATIS ---
def load_dataset(source, is_csv=False):
    if is_csv:
        return pd.read_csv(source)
    # Cek 15 baris pertama untuk melewati baris judul atas di Excel
    df_preview = pd.read_excel(source, header=None, nrows=15)
    header_row = 0
    for idx, row in df_preview.iterrows():
        row_str = " ".join(row.dropna().astype(str)).lower()
        if any(k in row_str for k in ["alam", "buatan", "budaya", "kecamatan", "kabupaten"]):
            header_row = idx
            break
    if hasattr(source, "seek"):
        source.seek(0)
    return pd.read_excel(source, header=header_row)

# --- BACA OTOMATIS DATASET EXCEL DI FOLDER ---
base_dir = os.path.dirname(os.path.abspath(__file__))
default_excel = os.path.join(base_dir, "Dataset_Desa_Wisata_Jabar_2024.xlsx")

st.sidebar.header("📂 1. Sumber Data")
uploaded_file = st.sidebar.file_uploader(
    "Ganti / Upload Dataset Lain (.xlsx / .csv)",
    type=["xlsx", "xls", "csv"]
)

if uploaded_file is not None:
    df_raw = load_dataset(uploaded_file, is_csv=uploaded_file.name.lower().endswith(".csv"))
    st.sidebar.success(f"Memuat file upload: {uploaded_file.name}")
elif os.path.exists(default_excel):
    df_raw = load_dataset(default_excel, is_csv=False)
    st.sidebar.success("Terhubung: Dataset_Desa_Wisata_Jabar_2024.xlsx")
else:
    st.error("File 'Dataset_Desa_Wisata_Jabar_2024.xlsx' tidak ditemukan di folder yang sama dengan app.py!")
    st.stop()

# Bersihkan kolom kosong
df_raw = df_raw.loc[:, ~df_raw.columns.astype(str).str.startswith("Unnamed:")]
all_cols = df_raw.columns.tolist()

st.sidebar.header("⚙️ 2. Mapping Kolom Dataset")

def guess_col(keywords, exclude=None, default_idx=0):
    exclude = exclude or []
    for k in keywords:
        for i, col in enumerate(all_cols):
            col_l = str(col).lower()
            if k in col_l and not any(ex in col_l for ex in exclude):
                return i
    return min(default_idx, len(all_cols) - 1)

col_desa = st.sidebar.selectbox("Kolom Nama Desa/Kelurahan", all_cols, index=guess_col(["desa", "kelurahan", "nama"], exclude=["status", "kode"], default_idx=1))
col_wilayah = st.sidebar.selectbox("Kolom Kab/Kota atau Kecamatan", all_cols, index=guess_col(["kab", "kota", "kecamatan", "wilayah"], default_idx=3))
col_c1 = st.sidebar.selectbox("C1 - Ragam Wisata Alam (Benefit)", all_cols, index=guess_col(["alam"], default_idx=4))
col_c2 = st.sidebar.selectbox("C2 - Ragam Wisata Buatan (Benefit)", all_cols, index=guess_col(["buatan"], default_idx=5))
col_c3 = st.sidebar.selectbox("C3 - Ragam Wisata Budaya & Tradisi (Benefit)", all_cols, index=guess_col(["budaya", "tradisi"], default_idx=6))
col_c4 = st.sidebar.selectbox("C4 - Status Desa Wisata (Benefit)", all_cols, index=guess_col(["status"], default_idx=7))

st.sidebar.header("⚖️ 3. Bobot Kriteria (%)")
w1 = st.sidebar.slider("Bobot C1 (Wisata Alam)", 0, 100, 35)
w2 = st.sidebar.slider("Bobot C2 (Wisata Buatan)", 0, 100, 20)
w3 = st.sidebar.slider("Bobot C3 (Wisata Budaya)", 0, 100, 25)
w4 = st.sidebar.slider("Bobot C4 (Status Desa)", 0, 100, 20)

total_w = w1 + w2 + w3 + w4
if total_w == 0:
    st.error("Total bobot tidak boleh 0%!")
    st.stop()
elif total_w != 100:
    st.sidebar.warning(f"Total bobot saat ini {total_w}%. Sistem otomatis menormalisasi proporsi bobot ke 100%.")

weights = np.array([w1, w2, w3, w4], dtype=float) / total_w

# --- PRA-PEMROSESAN DATA ---
df_calc = df_raw[[col_desa, col_wilayah, col_c1, col_c2, col_c3, col_c4]].copy()
df_calc.columns = ["Desa/Kelurahan", "Wilayah", "C1_Alam", "C2_Buatan", "C3_Budaya", "C4_Status"]
df_calc = df_calc.dropna(subset=["Desa/Kelurahan"]).reset_index(drop=True)

# Konversi otomatis jika Status Desa masih berupa teks (Rintisan/Berkembang/Maju/Mandiri)
status_map = {"rintisan": 1, "berkembang": 2, "maju": 3, "mandiri": 4}
if df_calc["C4_Status"].dtype == object:
    df_calc["C4_Status"] = (
        df_calc["C4_Status"].astype(str).str.lower().str.strip().map(status_map).fillna(df_calc["C4_Status"])
    )

for c in ["C1_Alam", "C2_Buatan", "C3_Budaya", "C4_Status"]:
    df_calc[c] = pd.to_numeric(df_calc[c], errors="coerce")

# Buang baris sisa sub-header/total yang bukan angka
df_calc = df_calc.dropna(subset=["C1_Alam", "C2_Buatan", "C3_Budaya", "C4_Status"]).reset_index(drop=True)

# --- PERHITUNGAN TOPSIS ---
X = df_calc[["C1_Alam", "C2_Buatan", "C3_Budaya", "C4_Status"]].values

# 1. Matriks Normalisasi (R)
pembagi = np.sqrt((X ** 2).sum(axis=0))
pembagi[pembagi == 0] = 1
R = X / pembagi

# 2. Matriks Normalisasi Terbobot (Y)
Y = R * weights

# 3. Solusi Ideal Positif (A+) & Negatif (A-) [Semua Benefit]
A_pos = Y.max(axis=0)
A_neg = Y.min(axis=0)

# 4. Jarak Solusi Ideal (D+ & D-)
D_pos = np.sqrt(((Y - A_pos) ** 2).sum(axis=1))
D_neg = np.sqrt(((Y - A_neg) ** 2).sum(axis=1))

# 5. Nilai Preferensi (V)
denom_v = D_pos + D_neg
V = np.where(denom_v == 0, 0, D_neg / denom_v)

# Susun DataFrame Hasil Akhir
df_hasil = df_calc[["Desa/Kelurahan", "Wilayah"]].copy()
df_hasil["D+ (Ideal Positif)"] = np.round(D_pos, 4)
df_hasil["D- (Ideal Negatif)"] = np.round(D_neg, 4)
df_hasil["Nilai Preferensi (Vi)"] = np.round(V, 4)
df_hasil = df_hasil.sort_values(by="Nilai Preferensi (Vi)", ascending=False).reset_index(drop=True)
df_hasil.insert(0, "Peringkat", df_hasil.index + 1)

# --- TAMPILAN UTAMA (TABS) ---
tab1, tab2, tab3, tab4 = st.tabs([
    "🏆 Hasil Perangkingan",
    "📊 Data Awal (X)",
    "📐 Normalisasi (R) & Terbobot (Y)",
    "🎯 Solusi Ideal & Jarak (D+/D-)"
])

with tab1:
    total_data = len(df_hasil)
    st.subheader("Ringkasan Hasil Pemeringkatan")
    col_m1, col_m2, col_m3 = st.columns(3)
    col_m1.metric("Total Alternatif", f"{total_data} Desa")
    col_m2.metric("Peringkat #1", df_hasil.loc[0, "Desa/Kelurahan"], f"Vi = {df_hasil.loc[0, 'Nilai Preferensi (Vi)']:.4f}")
    col_m3.metric("Wilayah Peringkat #1", df_hasil.loc[0, "Wilayah"])

    if total_data > 1:
        top_n = st.slider("Jumlah Desa pada Grafik Batang:", 1, total_data, min(15, total_data))
    else:
        top_n = total_data

    fig = px.bar(
        df_hasil.head(top_n),
        x="Nilai Preferensi (Vi)",
        y="Desa/Kelurahan",
        color="Wilayah",
        orientation="h",
        text="Nilai Preferensi (Vi)",
        title=f"Top {top_n} dari {total_data} Desa Wisata Berdasarkan Nilai Preferensi TOPSIS (Vi)"
    )
    fig.update_layout(yaxis=dict(autorange="reversed"), height=max(450, top_n * 24))
    st.plotly_chart(fig, width="stretch")

    st.subheader(f"Tabel Peringkat Lengkap ({total_data} Desa)")
    search_q = st.text_input("🔍 Cari Nama Desa atau Kabupaten/Kota:")
    df_show = df_hasil[
        df_hasil["Desa/Kelurahan"].astype(str).str.contains(search_q, case=False, na=False) |
        df_hasil["Wilayah"].astype(str).str.contains(search_q, case=False, na=False)
    ] if search_q else df_hasil
    st.dataframe(df_show, width="stretch", hide_index=True)

    # Export ke Excel
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_hasil.to_excel(writer, index=False, sheet_name="Hasil_TOPSIS")
    st.download_button(
        label="📥 Download Hasil Perangkingan (.xlsx)",
        data=buffer.getvalue(),
        file_name="Hasil_SPK_TOPSIS_Desa_Wisata.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

with tab2:
    st.subheader("Matriks Keputusan Awal (X)")
    st.dataframe(df_calc, width="stretch")

with tab3:
    st.subheader("1. Matriks Normalisasi (R)")
    df_R = pd.DataFrame(np.round(R, 4), columns=["R1_Alam", "R2_Buatan", "R3_Budaya", "R4_Status"])
    df_R.insert(0, "Desa/Kelurahan", df_calc["Desa/Kelurahan"])
    st.dataframe(df_R, width="stretch")

    st.subheader("2. Matriks Normalisasi Terbobot (Y)")
    df_Y = pd.DataFrame(np.round(Y, 4), columns=["Y1_Alam", "Y2_Buatan", "Y3_Budaya", "Y4_Status"])
    df_Y.insert(0, "Desa/Kelurahan", df_calc["Desa/Kelurahan"])
    st.dataframe(df_Y, width="stretch")

with tab4:
    st.subheader("Solusi Ideal Positif (A+) dan Negatif (A-)")
    df_ideal = pd.DataFrame(
        [np.round(A_pos, 4), np.round(A_neg, 4)],
        index=["A+ (Ideal Positif)", "A- (Ideal Negatif)"],
        columns=["C1_Alam", "C2_Buatan", "C3_Budaya", "C4_Status"]
    )
    st.dataframe(df_ideal, width="stretch")

    st.subheader("Jarak Solusi Ideal (D+ dan D-)")
    st.dataframe(df_hasil[["Peringkat", "Desa/Kelurahan", "Wilayah", "D+ (Ideal Positif)", "D- (Ideal Negatif)", "Nilai Preferensi (Vi)"]], width="stretch", hide_index=True)