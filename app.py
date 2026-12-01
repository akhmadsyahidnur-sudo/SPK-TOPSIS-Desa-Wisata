import os
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO

# --- KONFIGURASI HALAMAN ---
st.set_page_config(
    page_title="SPK Desa Wisata Jawa Barat | TOPSIS",
    page_icon="🏞️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- KOORDINAT 27 KABUPATEN/KOTA PROVINSI JAWA BARAT ---
JABAR_COORDS = {
    "KABUPATEN BOGOR": (-6.4797, 106.8249),
    "KABUPATEN SUKABUMI": (-6.9856, 106.5501),
    "KABUPATEN CIANJUR": (-6.8226, 107.1394),
    "KABUPATEN BANDUNG": (-7.0128, 107.5286),
    "KABUPATEN GARUT": (-7.2279, 107.9087),
    "KABUPATEN TASIKMALAYA": (-7.3506, 108.1072),
    "KABUPATEN CIAMIS": (-7.3257, 108.3514),
    "KABUPATEN KUNINGAN": (-6.9765, 108.4841),
    "KABUPATEN CIREBON": (-6.7647, 108.4789),
    "KABUPATEN MAJALENGKA": (-6.8364, 108.2274),
    "KABUPATEN SUMEDANG": (-6.8586, 107.9200),
    "KABUPATEN INDRAMAYU": (-6.3276, 108.3249),
    "KABUPATEN SUBANG": (-6.5715, 107.7587),
    "KABUPATEN PURWAKARTA": (-6.5569, 107.4433),
    "KABUPATEN KARAWANG": (-6.3227, 107.3376),
    "KABUPATEN BEKASI": (-6.3646, 107.1725),
    "KABUPATEN BANDUNG BARAT": (-6.8452, 107.5125),
    "KABUPATEN PANGANDARAN": (-7.6844, 108.6494),
    "KOTA BOGOR": (-6.5971, 106.8060),
    "KOTA SUKABUMI": (-6.9277, 106.9300),
    "KOTA BANDUNG": (-6.9175, 107.6191),
    "KOTA CIREBON": (-6.7320, 108.5523),
    "KOTA BEKASI": (-6.2383, 106.9756),
    "KOTA DEPOK": (-6.4025, 106.7942),
    "KOTA CIMAHI": (-6.8841, 107.5413),
    "KOTA TASIKMALAYA": (-7.3274, 108.2207),
    "KOTA BANJAR": (-7.3746, 108.5345),
}

def normalize_kabkota(name):
    s = str(name).upper().strip()
    s = " ".join(s.split())
    if s.startswith("KAB."):
        s = s.replace("KAB.", "KABUPATEN", 1)
    elif s.startswith("KAB "):
        s = s.replace("KAB ", "KABUPATEN ", 1)
    if s in JABAR_COORDS:
        return s
    if f"KABUPATEN {s}" in JABAR_COORDS:
        return f"KABUPATEN {s}"
    if f"KOTA {s}" in JABAR_COORDS:
        return f"KOTA {s}"
    return s

def get_dominant_category(row):
    scores = {
        "🌿 Wisata Alam": row["C1_Alam"],
        "🎡 Wisata Buatan": row["C2_Buatan"],
        "🎭 Wisata Budaya": row["C3_Budaya"],
    }
    max_val = max(scores.values())
    if max_val <= 0:
        return "Belum Terkategori"
    top_cats = [k for k, v in scores.items() if v == max_val]
    if len(top_cats) > 1:
        return "✨ Terpadu (Seimbang)"
    return top_cats[0]

# --- CUSTOM CSS UNTUK TAMPILAN MODERN ---
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }

    .hero-box {
        background: linear-gradient(135deg, #0f2027 0%, #203a43 50%, #2c5364 100%);
        padding: 2rem 2.2rem;
        border-radius: 16px;
        border: 1px solid rgba(255, 255, 255, 0.12);
        box-shadow: 0 10px 30px rgba(0, 0, 0, 0.25);
        margin-bottom: 1.5rem;
        color: #ffffff;
    }
    .hero-badge {
        display: inline-block;
        background: rgba(16, 185, 129, 0.2);
        color: #34d399;
        border: 1px solid rgba(52, 211, 153, 0.4);
        padding: 0.25rem 0.75rem;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 600;
        letter-spacing: 0.5px;
        margin-bottom: 0.75rem;
    }
    .hero-title {
        font-size: 1.95rem;
        font-weight: 800;
        margin: 0 0 0.4rem 0;
        line-height: 1.2;
        color: #ffffff;
    }
    .hero-sub {
        font-size: 0.95rem;
        color: #cbd5e1;
        margin: 0;
    }

    .kpi-card {
        background: rgba(255, 255, 255, 0.03);
        border: 1px solid rgba(148, 163, 184, 0.2);
        border-radius: 14px;
        padding: 1.1rem 1.25rem;
        transition: transform 0.2s ease, border-color 0.2s ease;
    }
    .kpi-card:hover {
        transform: translateY(-2px);
        border-color: #10b981;
    }
    .kpi-label {
        font-size: 0.8rem;
        text-transform: uppercase;
        letter-spacing: 0.6px;
        color: #94a3b8;
        font-weight: 600;
        margin-bottom: 0.3rem;
    }
    .kpi-value {
        font-size: 1.55rem;
        font-weight: 800;
        color: #10b981;
        margin: 0;
    }
    .kpi-foot {
        font-size: 0.82rem;
        color: #cbd5e1;
        margin-top: 0.25rem;
    }

    /* Kartu Kategori Wisata */
    .cat-card {
        border-radius: 14px;
        padding: 1.15rem 1.3rem;
        border: 1px solid rgba(148, 163, 184, 0.22);
        background: rgba(255, 255, 255, 0.025);
        margin-bottom: 0.6rem;
    }
    .cat-alam { border-left: 5px solid #10b981; }
    .cat-buatan { border-left: 5px solid #3b82f6; }
    .cat-budaya { border-left: 5px solid #f59e0b; }
    .cat-title {
        font-size: 0.9rem;
        font-weight: 700;
        margin-bottom: 0.35rem;
    }
    .cat-main-num {
        font-size: 1.65rem;
        font-weight: 800;
        line-height: 1.15;
    }
    .cat-sub-info {
        font-size: 0.82rem;
        color: #94a3b8;
        margin-top: 0.3rem;
    }

    /* Podium Top 3 Cards */
    .podium-card {
        border-radius: 16px;
        padding: 1.3rem 1.4rem;
        border: 1px solid rgba(148, 163, 184, 0.22);
        background: rgba(255, 255, 255, 0.02);
        position: relative;
        overflow: hidden;
        margin-bottom: 0.75rem;
    }
    .podium-1 {
        border-top: 4px solid #f59e0b;
        background: linear-gradient(180deg, rgba(245, 158, 11, 0.10) 0%, rgba(255, 255, 255, 0.02) 100%);
    }
    .podium-2 {
        border-top: 4px solid #94a3b8;
        background: linear-gradient(180deg, rgba(148, 163, 184, 0.10) 0%, rgba(255, 255, 255, 0.02) 100%);
    }
    .podium-3 {
        border-top: 4px solid #d97706;
        background: linear-gradient(180deg, rgba(217, 119, 6, 0.10) 0%, rgba(255, 255, 255, 0.02) 100%);
    }
    .podium-rank {
        font-size: 0.82rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.6px;
        margin-bottom: 0.35rem;
    }
    .podium-name {
        font-size: 1.3rem;
        font-weight: 800;
        margin: 0.1rem 0;
    }
    .podium-wilayah {
        font-size: 0.85rem;
        color: #94a3b8;
        margin-bottom: 0.75rem;
    }
    .podium-score {
        display: inline-block;
        padding: 0.3rem 0.75rem;
        border-radius: 8px;
        background: rgba(16, 185, 129, 0.15);
        color: #10b981;
        font-weight: 700;
        font-size: 0.92rem;
    }
    .podium-dist {
        font-size: 0.78rem;
        color: #94a3b8;
        margin-top: 0.5rem;
    }

    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background-color: rgba(148, 163, 184, 0.08);
        padding: 6px;
        border-radius: 12px;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        padding: 8px 16px;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

# --- HERO HEADER ---
st.markdown("""
<div class="hero-box">
    <div class="hero-badge">SISTEM PENDUKUNG KEPUTUSAN • METODE TOPSIS</div>
    <h1 class="hero-title">🏞️ Pemeringkatan Desa Wisata Terpadu Jawa Barat</h1>
    <p class="hero-sub">
        Evaluasi multi-kriteria berbasis jarak solusi ideal positif (D⁺) dan negatif (D⁻) terhadap 498 Desa/Kelurahan Wisata Provinsi Jawa Barat.
    </p>
</div>
""", unsafe_allow_html=True)

# --- FUNGSI BACA EXCEL/CSV DENGAN DETEKSI HEADER OTOMATIS ---
def load_dataset(source, is_csv=False):
    if is_csv:
        return pd.read_csv(source)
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

st.sidebar.markdown("## 🎛️ Panel Kontrol SPK")
st.sidebar.caption("Atur sumber data, pemetaan kolom, dan simulasi bobot kriteria.")

st.sidebar.markdown("### 📂 1. Sumber Dataset")
uploaded_file = st.sidebar.file_uploader(
    "Upload Dataset Alternatif (.xlsx / .csv)",
    type=["xlsx", "xls", "csv"],
    label_visibility="collapsed"
)

if uploaded_file is not None:
    df_raw = load_dataset(uploaded_file, is_csv=uploaded_file.name.lower().endswith(".csv"))
    st.sidebar.success(f"Aktif: **{uploaded_file.name}**")
elif os.path.exists(default_excel):
    df_raw = load_dataset(default_excel, is_csv=False)
    st.sidebar.success("Aktif: **Dataset_Desa_Wisata_Jabar_2024.xlsx**")
else:
    st.error("File 'Dataset_Desa_Wisata_Jabar_2024.xlsx' tidak ditemukan di folder yang sama dengan app.py!")
    st.stop()

df_raw = df_raw.loc[:, ~df_raw.columns.astype(str).str.startswith("Unnamed:")]
all_cols = df_raw.columns.tolist()

def guess_col(keywords, exclude=None, default_idx=0):
    exclude = exclude or []
    for k in keywords:
        for i, col in enumerate(all_cols):
            col_l = str(col).lower()
            if k in col_l and not any(ex in col_l for ex in exclude):
                return i
    return min(default_idx, len(all_cols) - 1)

with st.sidebar.expander("⚙️ 2. Mapping Kolom Dataset", expanded=False):
    col_desa = st.selectbox("Nama Desa/Kelurahan", all_cols, index=guess_col(["desa", "kelurahan", "nama"], exclude=["status", "kode", "kab", "kota", "kecamatan"], default_idx=1))
    col_wilayah = st.selectbox("Kabupaten/Kota (Untuk Peta Jabar)", all_cols, index=guess_col(["kab", "kota", "wilayah", "kecamatan"], default_idx=2))
    col_c1 = st.selectbox("C1 - Wisata Alam (Benefit)", all_cols, index=guess_col(["alam"], default_idx=4))
    col_c2 = st.selectbox("C2 - Wisata Buatan (Benefit)", all_cols, index=guess_col(["buatan"], default_idx=5))
    col_c3 = st.selectbox("C3 - Wisata Budaya (Benefit)", all_cols, index=guess_col(["budaya", "tradisi"], default_idx=6))
    col_c4 = st.selectbox("C4 - Status Desa (Benefit)", all_cols, index=guess_col(["status"], default_idx=7))

st.sidebar.markdown("### ⚖️ 3. Simulasi Bobot Kriteria")
w1 = st.sidebar.slider("C1 • Ragam Wisata Alam (%)", 0, 100, 35)
w2 = st.sidebar.slider("C2 • Ragam Wisata Buatan (%)", 0, 100, 20)
w3 = st.sidebar.slider("C3 • Ragam Wisata Budaya (%)", 0, 100, 25)
w4 = st.sidebar.slider("C4 • Status Desa Wisata (%)", 0, 100, 20)

total_w = w1 + w2 + w3 + w4
if total_w == 0:
    st.error("Total bobot tidak boleh 0%!")
    st.stop()
elif total_w == 100:
    st.sidebar.info(f"✅ Total Bobot Ideal: **{total_w}%**")
else:
    st.sidebar.warning(f"⚠️ Total Bobot: **{total_w}%** (Otomatis dinormalisasi ke 100%)")

weights = np.array([w1, w2, w3, w4], dtype=float) / total_w

# --- PRA-PEMROSESAN DATA ---
df_calc = df_raw[[col_desa, col_wilayah, col_c1, col_c2, col_c3, col_c4]].copy()
df_calc.columns = ["Desa/Kelurahan", "Wilayah", "C1_Alam", "C2_Buatan", "C3_Budaya", "C4_Status"]
df_calc = df_calc.dropna(subset=["Desa/Kelurahan"]).reset_index(drop=True)

status_map = {"rintisan": 1, "berkembang": 2, "maju": 3, "mandiri": 4}
reverse_status_map = {1: "Rintisan", 2: "Berkembang", 3: "Maju", 4: "Mandiri"}

if df_calc["C4_Status"].dtype == object:
    df_calc["C4_Status"] = (
        df_calc["C4_Status"].astype(str).str.lower().str.strip().map(status_map).fillna(df_calc["C4_Status"])
    )

for c in ["C1_Alam", "C2_Buatan", "C3_Budaya", "C4_Status"]:
    df_calc[c] = pd.to_numeric(df_calc[c], errors="coerce")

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

# Susun DataFrame Hasil Akhir Lengkap
df_hasil = df_calc.copy()
df_hasil["Kategori Dominan"] = df_hasil.apply(get_dominant_category, axis=1)
df_hasil["Status Desa"] = df_hasil["C4_Status"].astype(int).map(reverse_status_map).fillna("Lainnya")
df_hasil["D+ (Ideal Positif)"] = np.round(D_pos, 4)
df_hasil["D- (Ideal Negatif)"] = np.round(D_neg, 4)
df_hasil["Nilai Preferensi (Vi)"] = np.round(V, 4)
df_hasil = df_hasil.sort_values(by="Nilai Preferensi (Vi)", ascending=False).reset_index(drop=True)
df_hasil.insert(0, "Peringkat", df_hasil.index + 1)

# --- AGREGASI DATA UNTUK PETA PROVINSI JAWA BARAT ---
df_map_prep = df_hasil.copy()
df_map_prep["KabKota_Std"] = df_map_prep["Wilayah"].apply(normalize_kabkota)

agg_records = []
for kab_name, group in df_map_prep.groupby("KabKota_Std"):
    if kab_name in JABAR_COORDS:
        lat, lon = JABAR_COORDS[kab_name]
        best_row = group.iloc[0]
        agg_records.append({
            "Kabupaten/Kota": kab_name.title(),
            "lat": lat,
            "lon": lon,
            "Jumlah Desa Wisata": int(len(group)),
            "Rata-rata Vi": round(float(group["Nilai Preferensi (Vi)"].mean()), 4),
            "Skor Vi Tertinggi": round(float(group["Nilai Preferensi (Vi)"].max()), 4),
            "Desa Unggulan": f"{best_row['Desa/Kelurahan']} (#{int(best_row['Peringkat'])})"
        })

df_peta = pd.DataFrame(agg_records)
if not df_peta.empty:
    df_peta = df_peta.sort_values(by="Rata-rata Vi", ascending=False).reset_index(drop=True)
    df_peta.insert(0, "Rank Wilayah", df_peta.index + 1)

# --- KPI SUMMARY CARDS ---
total_data = len(df_hasil)
avg_vi = df_hasil["Nilai Preferensi (Vi)"].mean()
top1 = df_hasil.iloc[0]
jumlah_wilayah = df_hasil["Wilayah"].nunique()

k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Total Alternatif</div>
        <div class="kpi-value">{total_data}</div>
        <div class="kpi-foot">Desa/Kelurahan Wisata</div>
    </div>""", unsafe_allow_html=True)
with k2:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Cakupan Wilayah</div>
        <div class="kpi-value">{jumlah_wilayah}</div>
        <div class="kpi-foot">Kabupaten/Kota di Jabar</div>
    </div>""", unsafe_allow_html=True)
with k3:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Peringkat #1 Terbaik</div>
        <div class="kpi-value" style="font-size:1.35rem;">{top1['Desa/Kelurahan']}</div>
        <div class="kpi-foot">{top1['Wilayah']} • Vi = {top1['Nilai Preferensi (Vi)']:.4f}</div>
    </div>""", unsafe_allow_html=True)
with k4:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Rata-Rata Skor Vi</div>
        <div class="kpi-value">{avg_vi:.4f}</div>
        <div class="kpi-foot">Rentang 0.0000 – 1.0000</div>
    </div>""", unsafe_allow_html=True)

st.write("")

# --- TABS UTAMA ---
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "🏆 Dashboard & Peta Jabar",
    "📊 Matriks Awal (X)",
    "📐 Normalisasi (R) & Terbobot (Y)",
    "🎯 Solusi Ideal & Jarak (D⁺/D⁻)",
    "📘 Metodologi & Rumus"
])

with tab1:
    # --- REKAPITULASI KATEGORI WISATA & STATUS DESA ---
    st.markdown("### 🗂️ Jumlah & Sebaran Kategori Wisata Jawa Barat")
    desa_alam = int((df_hasil["C1_Alam"] > 0).sum())
    desa_buatan = int((df_hasil["C2_Buatan"] > 0).sum())
    desa_budaya = int((df_hasil["C3_Budaya"] > 0).sum())

    ragam_alam = int(df_hasil["C1_Alam"].sum())
    ragam_buatan = int(df_hasil["C2_Buatan"].sum())
    ragam_budaya = int(df_hasil["C3_Budaya"].sum())

    c_cat1, c_cat2, c_cat3 = st.columns(3)
    with c_cat1:
        pct_alam = (desa_alam / total_data * 100) if total_data else 0
        st.markdown(f"""
        <div class="cat-card cat-alam">
            <div class="cat-title" style="color:#10b981;">🌿 KATEGORI WISATA ALAM (C1)</div>
            <div class="cat-main-num">{desa_alam} Desa <span style="font-size:0.95rem; font-weight:600; color:#94a3b8;">({pct_alam:.1f}%)</span></div>
            <div class="cat-sub-info">Total Ragam Potensi Alam: <b>{ragam_alam:,}</b> • Rata-rata: <b>{df_hasil['C1_Alam'].mean():.2f}</b>/desa</div>
        </div>
        """, unsafe_allow_html=True)

    with c_cat2:
        pct_buatan = (desa_buatan / total_data * 100) if total_data else 0
        st.markdown(f"""
        <div class="cat-card cat-buatan">
            <div class="cat-title" style="color:#3b82f6;">🎡 KATEGORI WISATA BUATAN (C2)</div>
            <div class="cat-main-num">{desa_buatan} Desa <span style="font-size:0.95rem; font-weight:600; color:#94a3b8;">({pct_buatan:.1f}%)</span></div>
            <div class="cat-sub-info">Total Ragam Potensi Buatan: <b>{ragam_buatan:,}</b> • Rata-rata: <b>{df_hasil['C2_Buatan'].mean():.2f}</b>/desa</div>
        </div>
        """, unsafe_allow_html=True)

    with c_cat3:
        pct_budaya = (desa_budaya / total_data * 100) if total_data else 0
        st.markdown(f"""
        <div class="cat-card cat-budaya">
            <div class="cat-title" style="color:#f59e0b;">🎭 KATEGORI WISATA BUDAYA & TRADISI (C3)</div>
            <div class="cat-main-num">{desa_budaya} Desa <span style="font-size:0.95rem; font-weight:600; color:#94a3b8;">({pct_budaya:.1f}%)</span></div>
            <div class="cat-sub-info">Total Ragam Potensi Budaya: <b>{ragam_budaya:,}</b> • Rata-rata: <b>{df_hasil['C3_Budaya'].mean():.2f}</b>/desa</div>
        </div>
        """, unsafe_allow_html=True)

    # Grafik Perbandingan Kategori Wisata & Klasifikasi Status Desa
    g_cat1, g_cat2 = st.columns([1.2, 1])
    with g_cat1:
        df_kat_summary = pd.DataFrame({
            "Kategori Wisata": ["Wisata Alam", "Wisata Buatan", "Wisata Budaya & Tradisi"],
            "Jumlah Desa Memiliki": [desa_alam, desa_buatan, desa_budaya],
            "Total Ragam Wisata": [ragam_alam, ragam_buatan, ragam_budaya]
        })
        df_kat_melt = df_kat_summary.melt(
            id_vars="Kategori Wisata",
            value_vars=["Jumlah Desa Memiliki", "Total Ragam Wisata"],
            var_name="Metrik",
            value_name="Jumlah"
        )
        fig_kat = px.bar(
            df_kat_melt,
            x="Kategori Wisata",
            y="Jumlah",
            color="Metrik",
            barmode="group",
            text="Jumlah",
            color_discrete_map={
                "Jumlah Desa Memiliki": "#10b981",
                "Total Ragam Wisata": "#3b82f6"
            },
            title="Perbandingan Jumlah Desa & Total Ragam per Kategori Wisata"
        )
        fig_kat.update_traces(textposition="outside")
        fig_kat.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            xaxis_title="",
            yaxis_title="Jumlah",
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            height=340,
            margin=dict(l=10, r=10, t=50, b=10)
        )
        st.plotly_chart(fig_kat, width="stretch")

    with g_cat2:
        status_order = ["Mandiri", "Maju", "Berkembang", "Rintisan"]
        df_status_cnt = (
            df_hasil["Status Desa"]
            .value_counts()
            .reindex(status_order)
            .dropna()
            .reset_index()
        )
        df_status_cnt.columns = ["Status Desa", "Jumlah Desa"]
        fig_status = px.pie(
            df_status_cnt,
            names="Status Desa",
            values="Jumlah Desa",
            hole=0.52,
            color="Status Desa",
            color_discrete_map={
                "Mandiri": "#10b981",
                "Maju": "#3b82f6",
                "Berkembang": "#f59e0b",
                "Rintisan": "#94a3b8"
            },
            title="Proporsi Klasifikasi Status Desa Wisata (C4)"
        )
        fig_status.update_traces(textinfo="label+value+percent")
        fig_status.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            showlegend=False,
            height=340,
            margin=dict(l=10, r=10, t=50, b=10)
        )
        st.plotly_chart(fig_status, width="stretch")

    st.divider()

    # --- PODIUM TOP 3 ---
    st.markdown("### 🥇 Podium 3 Besar Desa Wisata Terbaik")
    p_cols = st.columns(3)
    medals = [("🥇 PERINGKAT #1", "podium-1", "#f59e0b"), ("🥈 PERINGKAT #2", "podium-2", "#94a3b8"), ("🥉 PERINGKAT #3", "podium-3", "#d97706")]
    for idx in range(min(3, total_data)):
        row = df_hasil.iloc[idx]
        label, css_cls, color_hex = medals[idx]
        with p_cols[idx]:
            st.markdown(f"""
            <div class="podium-card {css_cls}">
                <div class="podium-rank" style="color:{color_hex};">{label}</div>
                <div class="podium-name">{row['Desa/Kelurahan']}</div>
                <div class="podium-wilayah">📍 {row['Wilayah']} • {row['Status Desa']}</div>
                <div class="podium-score">Preferensi Vi = {row['Nilai Preferensi (Vi)']:.4f}</div>
                <div class="podium-dist">D⁺ = {row['D+ (Ideal Positif)']:.4f} &nbsp;|&nbsp; D⁻ = {row['D- (Ideal Negatif)']:.4f}</div>
            </div>
            """, unsafe_allow_html=True)

    st.divider()

    # --- PETA PROVINSI JAWA BARAT ---
    st.markdown("### 🗺️ Peta Sebaran & Skor TOPSIS Provinsi Jawa Barat")
    if not df_peta.empty:
        m_ctrl1, m_ctrl2 = st.columns([1.2, 2])
        with m_ctrl1:
            metrik_peta = st.selectbox(
                "Indikator Warna & Ukuran Titik Peta:",
                ["Rata-rata Vi", "Skor Vi Tertinggi", "Jumlah Desa Wisata"]
            )
        with m_ctrl2:
            st.caption("Arahkan kursor ke titik Kabupaten/Kota pada peta untuk melihat detail nilai preferensi TOPSIS dan desa peringkat tertinggi di wilayah tersebut.")

        map_col1, map_col2 = st.columns([1.45, 1])
        with map_col1:
            map_kwargs = dict(
                data_frame=df_peta,
                lat="lat",
                lon="lon",
                size=metrik_peta,
                color=metrik_peta,
                hover_name="Kabupaten/Kota",
                hover_data={
                    "lat": False,
                    "lon": False,
                    "Rank Wilayah": True,
                    "Jumlah Desa Wisata": True,
                    "Rata-rata Vi": ":.4f",
                    "Skor Vi Tertinggi": ":.4f",
                    "Desa Unggulan": True
                },
                color_continuous_scale="YlGnBu",
                size_max=34,
                zoom=7.2,
                center={"lat": -6.95, "lon": 107.65},
                height=470
            )
            if hasattr(px, "scatter_map"):
                fig_map = px.scatter_map(**map_kwargs, map_style="open-street-map")
            else:
                fig_map = px.scatter_mapbox(**map_kwargs, mapbox_style="open-street-map")

            fig_map.update_layout(
                margin=dict(l=0, r=0, t=0, b=0),
                coloraxis_colorbar=dict(title=metrik_peta)
            )
            st.plotly_chart(fig_map, width="stretch")

        with map_col2:
            st.markdown("**Peringkat Kabupaten/Kota (Berdasarkan Rata-rata Vi)**")
            st.dataframe(
                df_peta[["Rank Wilayah", "Kabupaten/Kota", "Jumlah Desa Wisata", "Rata-rata Vi", "Desa Unggulan"]],
                width="stretch",
                hide_index=True,
                height=430,
                column_config={
                    "Rank Wilayah": st.column_config.NumberColumn("Rank", format="%d"),
                    "Jumlah Desa Wisata": st.column_config.NumberColumn("Desa", format="%d"),
                    "Rata-rata Vi": st.column_config.ProgressColumn(
                        "Rata-rata Vi",
                        format="%.4f",
                        min_value=0.0,
                        max_value=1.0
                    ),
                }
            )
    else:
        st.info("Pastikan kolom **Kabupaten/Kota** terpilih pada menu *Mapping Kolom Dataset* di panel kiri untuk menampilkan peta Provinsi Jawa Barat.")

    st.divider()

    # --- GRAFIK INTERAKTIF (2 KOLOM) ---
    col_chart1, col_chart2 = st.columns([1.45, 1])

    with col_chart1:
        st.markdown("### 📈 Grafik Peringkat Nilai Preferensi (Vi)")
        top_n = st.slider("Tampilkan Top-N Desa pada Grafik:", 5, total_data, min(15, total_data))
        fig_bar = px.bar(
            df_hasil.head(top_n),
            x="Nilai Preferensi (Vi)",
            y="Desa/Kelurahan",
            color="Nilai Preferensi (Vi)",
            color_continuous_scale="Tealgrn",
            orientation="h",
            text="Nilai Preferensi (Vi)",
            hover_data=["Wilayah", "Kategori Dominan", "Status Desa", "D+ (Ideal Positif)", "D- (Ideal Negatif)"]
        )
        fig_bar.update_traces(texttemplate="%{text:.4f}", textposition="outside")
        fig_bar.update_layout(
            yaxis=dict(autorange="reversed", title=""),
            xaxis=dict(title="Nilai Preferensi (Vi)", range=[0, 1.12]),
            coloraxis_showscale=False,
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            height=max(420, top_n * 26),
            margin=dict(l=10, r=20, t=20, b=20)
        )
        st.plotly_chart(fig_bar, width="stretch")

    with col_chart2:
        st.markdown("### 🕸️ Profil Kriteria Top 5 Desa")
        st.caption("Perbandingan skor mentah 4 kriteria unggulan pada 5 peringkat teratas.")
        categories = ["Wisata Alam", "Wisata Buatan", "Wisata Budaya", "Status Desa"]
        fig_radar = go.Figure()
        palette = ["#10b981", "#3b82f6", "#f59e0b", "#ec4899", "#8b5cf6"]
        for i in range(min(5, total_data)):
            r_data = df_hasil.iloc[i]
            vals = [r_data["C1_Alam"], r_data["C2_Buatan"], r_data["C3_Budaya"], r_data["C4_Status"]]
            fig_radar.add_trace(go.Scatterpolar(
                r=vals + [vals[0]],
                theta=categories + [categories[0]],
                fill="toself",
                name=f"#{i+1} {r_data['Desa/Kelurahan']}",
                line=dict(color=palette[i % len(palette)], width=2),
                opacity=0.65
            ))
        fig_radar.update_layout(
            polar=dict(
                bgcolor="rgba(0,0,0,0)",
                radialaxis=dict(visible=True, gridcolor="rgba(148,163,184,0.25)"),
                angularaxis=dict(gridcolor="rgba(148,163,184,0.25)")
            ),
            paper_bgcolor="rgba(0,0,0,0)",
            legend=dict(orientation="h", yanchor="bottom", y=-0.28, xanchor="center", x=0.5),
            height=430,
            margin=dict(l=30, r=30, t=30, b=40)
        )
        st.plotly_chart(fig_radar, width="stretch")

    st.divider()

    # --- TABEL PERINGKAT LENGKAP DENGAN FILTER KATEGORI & PROGRESS BAR ---
    st.markdown(f"### 📋 Tabel Peringkat Lengkap ({total_data} Desa/Kelurahan)")
    f_col1, f_col2, f_col3, f_col4 = st.columns([1.4, 1, 1, 1])
    with f_col1:
        search_q = st.text_input("🔍 Cari Nama Desa:", placeholder="Ketik nama desa...")
    with f_col2:
        wilayah_list = ["Semua Wilayah"] + sorted(df_hasil["Wilayah"].astype(str).unique().tolist())
        selected_wilayah = st.selectbox("📍 Filter Wilayah:", wilayah_list)
    with f_col3:
        kat_list = ["Semua Kategori"] + sorted(df_hasil["Kategori Dominan"].unique().tolist())
        selected_kat = st.selectbox("🗂️ Kategori Dominan:", kat_list)
    with f_col4:
        stat_list = ["Semua Status"] + [s for s in ["Mandiri", "Maju", "Berkembang", "Rintisan"] if s in df_hasil["Status Desa"].values]
        selected_stat = st.selectbox("🏅 Status Desa:", stat_list)

    df_show = df_hasil.copy()
    if search_q:
        df_show = df_show[df_show["Desa/Kelurahan"].astype(str).str.contains(search_q, case=False, na=False)]
    if selected_wilayah != "Semua Wilayah":
        df_show = df_show[df_show["Wilayah"].astype(str) == selected_wilayah]
    if selected_kat != "Semua Kategori":
        df_show = df_show[df_show["Kategori Dominan"] == selected_kat]
    if selected_stat != "Semua Status":
        df_show = df_show[df_show["Status Desa"] == selected_stat]

    cols_display = [
        "Peringkat", "Desa/Kelurahan", "Wilayah", "Kategori Dominan", "Status Desa",
        "C1_Alam", "C2_Buatan", "C3_Budaya", "C4_Status",
        "D+ (Ideal Positif)", "D- (Ideal Negatif)", "Nilai Preferensi (Vi)"
    ]

    st.dataframe(
        df_show[cols_display],
        width="stretch",
        hide_index=True,
        column_config={
            "Peringkat": st.column_config.NumberColumn("🏆 Rank", format="%d"),
            "C1_Alam": st.column_config.NumberColumn("C1 Alam", format="%d"),
            "C2_Buatan": st.column_config.NumberColumn("C2 Buatan", format="%d"),
            "C3_Budaya": st.column_config.NumberColumn("C3 Budaya", format="%d"),
            "C4_Status": st.column_config.NumberColumn("Skor C4", format="%d"),
            "D+ (Ideal Positif)": st.column_config.NumberColumn("Jarak D⁺", format="%.4f"),
            "D- (Ideal Negatif)": st.column_config.NumberColumn("Jarak D⁻", format="%.4f"),
            "Nilai Preferensi (Vi)": st.column_config.ProgressColumn(
                "Nilai Preferensi (Vi)",
                help="Skor kedekatan relatif terhadap solusi ideal positif (0.0000 - 1.0000)",
                format="%.4f",
                min_value=0.0,
                max_value=1.0,
            ),
        }
    )

    # Export ke Excel
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_hasil[cols_display].to_excel(writer, index=False, sheet_name="Hasil_TOPSIS")
        df_kat_summary.to_excel(writer, index=False, sheet_name="Statistik_Kategori")
        if not df_peta.empty:
            df_peta.drop(columns=["lat", "lon"]).to_excel(writer, index=False, sheet_name="Rekap_KabKota_Jabar")
    st.download_button(
        label="📥 Download Laporan Hasil Perangkingan (.xlsx)",
        data=buffer.getvalue(),
        file_name="Hasil_SPK_TOPSIS_Desa_Wisata_Jabar.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

with tab2:
    st.markdown("### 📊 Matriks Keputusan Awal ($X$)")
    st.caption("Data kriteria mentah setelah pra-pemrosesan dan konversi skala numerik.")
    st.dataframe(df_calc, width="stretch", hide_index=True)

with tab3:
    st.markdown("### 📐 Tahap 1: Matriks Normalisasi Euclidean ($R$)")
    df_R = pd.DataFrame(np.round(R, 4), columns=["R1 (Alam)", "R2 (Buatan)", "R3 (Budaya)", "R4 (Status)"])
    df_R.insert(0, "Wilayah", df_calc["Wilayah"])
    df_R.insert(0, "Desa/Kelurahan", df_calc["Desa/Kelurahan"])
    st.dataframe(df_R, width="stretch", hide_index=True)

    st.markdown("### ⚖️ Tahap 2: Matriks Normalisasi Terbobot ($Y$)")
    df_Y = pd.DataFrame(np.round(Y, 4), columns=["Y1 (Alam)", "Y2 (Buatan)", "Y3 (Budaya)", "Y4 (Status)"])
    df_Y.insert(0, "Wilayah", df_calc["Wilayah"])
    df_Y.insert(0, "Desa/Kelurahan", df_calc["Desa/Kelurahan"])
    st.dataframe(df_Y, width="stretch", hide_index=True)

with tab4:
    st.markdown("### 🎯 Tahap 3: Solusi Ideal Positif ($A^+$) dan Negatif ($A^-$)")
    df_ideal = pd.DataFrame(
        [np.round(A_pos, 4), np.round(A_neg, 4)],
        index=["A⁺ (Solusi Ideal Positif - Max)", "A⁻ (Solusi Ideal Negatif - Min)"],
        columns=["C1 • Wisata Alam", "C2 • Wisata Buatan", "C3 • Wisata Budaya", "C4 • Status Desa"]
    )
    st.dataframe(df_ideal, width="stretch")

    st.markdown("### 📏 Tahap 4 & 5: Jarak Solusi Ideal ($D^+$, $D^-$) dan Preferensi ($V_i$)")
    st.dataframe(
        df_hasil[["Peringkat", "Desa/Kelurahan", "Wilayah", "D+ (Ideal Positif)", "D- (Ideal Negatif)", "Nilai Preferensi (Vi)"]],
        width="stretch",
        hide_index=True
    )

with tab5:
    st.markdown("### 📘 Alur Matematis Metode TOPSIS")
    st.markdown("""
    Metode **TOPSIS** *(Technique for Order of Preference by Similarity to Ideal Solution)* memilih alternatif terbaik yang memiliki **jarak terdekat dari solusi ideal positif ($A^+$)** dan **jarak terjauh dari solusi ideal negatif ($A^-$)**.
    """)
    st.latex(r"1.\ \text{Normalisasi Matriks } (r_{ij}) = \frac{x_{ij}}{\sqrt{\sum_{i=1}^{m} x_{ij}^2}}")
    st.latex(r"2.\ \text{Normalisasi Terbobot } (y_{ij}) = w_j \cdot r_{ij}")
    st.latex(r"3.\ \text{Solusi Ideal Positif } (A^+) = \{\max_i y_{ij}\}, \quad \text{Negatif } (A^-) = \{\min_i y_{ij}\} \quad (\text{Kriteria Benefit})")
    st.latex(r"4.\ \text{Jarak Solusi Ideal: } D_i^+ = \sqrt{\sum_{j=1}^{n} (y_{ij} - A_j^+)^2}, \quad D_i^- = \sqrt{\sum_{j=1}^{n} (y_{ij} - A_j^-)^2}")
    st.latex(r"5.\ \text{Nilai Preferensi Akhir } (V_i) = \frac{D_i^-}{D_i^+ + D_i^-}, \quad 0 \le V_i \le 1")