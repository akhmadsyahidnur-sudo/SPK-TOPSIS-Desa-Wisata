import os
import re
import json
from io import BytesIO
from datetime import datetime

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# KONFIGURASI HALAMAN
# ==============================================================================
st.set_page_config(
    page_title="SPK Desa Wisata Jawa Barat | TOPSIS",
    page_icon="🏞️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==============================================================================
# KONSTANTA & KOORDINAT JAWA BARAT
# ==============================================================================
PAGE_LIST = [
    "Home",
    "Dataset",
    "Kriteria",
    "Method",
    "Learning Center",
    "Results",
    "Visualisasi",
    "Export Result",
    "User Guide",
    "About",
]

PAGE_ICONS = {
    "Home": "🏠",
    "Dataset": "📂",
    "Kriteria": "⚙️",
    "Method": "📐",
    "Learning Center": "📚",
    "Results": "🏆",
    "Visualisasi": "🗺️",
    "Export Result": "📥",
    "User Guide": "📖",
    "About": "ℹ️",
}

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

DEFAULT_EXCEL_NAME = "Dataset_Desa_Wisata_Jabar_2024.xlsx"

TEXT_MAPPINGS = {
    "status_desa": {
        "rintisan": 1,
        "berkembang": 2,
        "maju": 3,
        "mandiri": 4,
    },
    "biner": {
        "tidak ada": 0,
        "tidak": 0,
        "no": 0,
        "none": 0,
        "ada": 1,
        "ya": 1,
        "yes": 1,
    },
    "kualitas": {
        "sangat buruk": 1,
        "buruk": 2,
        "kurang": 2,
        "cukup": 3,
        "sedang": 3,
        "baik": 4,
        "tinggi": 4,
        "sangat baik": 5,
        "sangat tinggi": 5,
        "rendah": 1,
    },
}

REVERSE_STATUS_MAP = {1: "Rintisan", 2: "Berkembang", 3: "Maju", 4: "Mandiri"}

# ==============================================================================
# CUSTOM CSS MODERN & ADAPTIF (DARK / LIGHT MODE FRIENDLY)
# ==============================================================================
st.markdown(
    """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }

    .hero-box {
        background: linear-gradient(135deg, #0f2027 0%, #203a43 52%, #1b4d3e 100%);
        padding: 1.9rem 2.1rem;
        border-radius: 16px;
        border: 1px solid rgba(255, 255, 255, 0.14);
        box-shadow: 0 10px 28px rgba(0, 0, 0, 0.22);
        margin-bottom: 1.25rem;
        color: #ffffff;
    }
    .hero-badge {
        display: inline-block;
        background: rgba(16, 185, 129, 0.22);
        color: #6ee7b7;
        border: 1px solid rgba(110, 231, 183, 0.45);
        padding: 0.22rem 0.72rem;
        border-radius: 999px;
        font-size: 0.75rem;
        font-weight: 700;
        letter-spacing: 0.55px;
        margin-bottom: 0.65rem;
    }
    .hero-title {
        font-size: 1.85rem;
        font-weight: 800;
        margin: 0 0 0.35rem 0;
        line-height: 1.2;
        color: #ffffff;
    }
    .hero-sub {
        font-size: 0.94rem;
        color: #cbd5e1;
        margin: 0;
    }

    .kpi-card {
        background: rgba(148, 163, 184, 0.06);
        border: 1px solid rgba(148, 163, 184, 0.24);
        border-radius: 14px;
        padding: 1.05rem 1.2rem;
        height: 100%;
    }
    .kpi-label {
        font-size: 0.75rem;
        text-transform: uppercase;
        letter-spacing: 0.6px;
        color: #94a3b8;
        font-weight: 700;
        margin-bottom: 0.28rem;
    }
    .kpi-value {
        font-size: 1.45rem;
        font-weight: 800;
        color: #10b981;
        margin: 0;
        line-height: 1.2;
    }
    .kpi-foot {
        font-size: 0.8rem;
        color: #94a3b8;
        margin-top: 0.28rem;
    }

    .cat-card {
        border-radius: 14px;
        padding: 1.1rem 1.25rem;
        border: 1px solid rgba(148, 163, 184, 0.24);
        background: rgba(148, 163, 184, 0.05);
        margin-bottom: 0.6rem;
    }
    .cat-alam { border-left: 5px solid #10b981; }
    .cat-buatan { border-left: 5px solid #3b82f6; }
    .cat-budaya { border-left: 5px solid #f59e0b; }
    .cat-title { font-size: 0.85rem; font-weight: 700; margin-bottom: 0.28rem; }
    .cat-main-num { font-size: 1.5rem; font-weight: 800; line-height: 1.15; }
    .cat-sub-info { font-size: 0.8rem; color: #94a3b8; margin-top: 0.25rem; }

    .podium-card {
        border-radius: 16px;
        padding: 1.2rem 1.35rem;
        border: 1px solid rgba(148, 163, 184, 0.24);
        background: rgba(148, 163, 184, 0.05);
        margin-bottom: 0.75rem;
    }
    .podium-1 { border-top: 4px solid #f59e0b; background: linear-gradient(180deg, rgba(245, 158, 11, 0.10) 0%, rgba(148, 163, 184, 0.03) 100%); }
    .podium-2 { border-top: 4px solid #94a3b8; background: linear-gradient(180deg, rgba(148, 163, 184, 0.10) 0%, rgba(148, 163, 184, 0.03) 100%); }
    .podium-3 { border-top: 4px solid #d97706; background: linear-gradient(180deg, rgba(217, 119, 6, 0.10) 0%, rgba(148, 163, 184, 0.03) 100%); }
    .podium-rank { font-size: 0.78rem; font-weight: 800; letter-spacing: 0.6px; margin-bottom: 0.28rem; }
    .podium-name { font-size: 1.24rem; font-weight: 800; margin: 0.08rem 0; }
    .podium-wilayah { font-size: 0.83rem; color: #94a3b8; margin-bottom: 0.65rem; }
    .podium-score {
        display: inline-block;
        padding: 0.28rem 0.72rem;
        border-radius: 8px;
        background: rgba(16, 185, 129, 0.16);
        color: #10b981;
        font-weight: 700;
        font-size: 0.9rem;
    }
    .podium-dist { font-size: 0.76rem; color: #94a3b8; margin-top: 0.45rem; }

    .step-card {
        border-radius: 12px;
        padding: 0.95rem 1.15rem;
        border: 1px solid rgba(148, 163, 184, 0.24);
        border-left: 4px solid #10b981;
        background: rgba(148, 163, 184, 0.04);
        margin: 0.6rem 0 0.85rem 0;
    }
    .step-badge {
        font-size: 0.74rem;
        font-weight: 800;
        color: #10b981;
        letter-spacing: 0.6px;
        text-transform: uppercase;
    }
    .step-title { font-size: 1.12rem; font-weight: 700; margin: 0.15rem 0 0.2rem 0; }
    .step-desc { font-size: 0.86rem; color: #94a3b8; margin: 0; }

    .sidebar-stat {
        background: rgba(16, 185, 129, 0.09);
        border: 1px solid rgba(16, 185, 129, 0.28);
        border-radius: 12px;
        padding: 0.75rem 0.9rem;
        font-size: 0.8rem;
        margin-top: 0.6rem;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        background-color: rgba(148, 163, 184, 0.08);
        padding: 5px;
        border-radius: 12px;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        padding: 7px 14px;
        font-weight: 600;
    }
</style>
""",
    unsafe_allow_html=True,
)


# ==============================================================================
# FUNGSI UTILITAS DATA & MAPPING
# ==============================================================================
def normalize_kabkota(name: str) -> str:
    s = " ".join(str(name).upper().strip().split())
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


def detect_header_row(df_preview: pd.DataFrame) -> int:
    keywords = [
        "alam", "buatan", "budaya", "tradisi", "status", "desa", "kelurahan",
        "kecamatan", "kabupaten", "kota", "kode", "alternatif", "kriteria",
        "c1", "c2", "c3", "c4", "nama", "bobot",
    ]
    best_row, best_score = 0, -1
    for idx, row in df_preview.iterrows():
        non_null = row.dropna().astype(str).str.strip()
        non_null = non_null[non_null != ""]
        if len(non_null) < 2:
            continue
        row_lower = " ".join(non_null).lower()
        kw_hits = sum(1 for kw in keywords if kw in row_lower)
        # Penalti bila baris berisi kalimat judul panjang saja
        avg_len = non_null.str.len().mean()
        len_bonus = 1 if avg_len <= 40 else -1
        score = kw_hits * 3 + len(non_null) + len_bonus
        if score > best_score:
            best_score = score
            best_row = int(idx)
    return best_row


def get_excel_sheets(file_bytes: bytes) -> list:
    xls = pd.ExcelFile(BytesIO(file_bytes))
    return xls.sheet_names


def load_dataset_from_bytes(file_bytes: bytes, filename: str, sheet_name=None):
    ext = filename.lower().rsplit(".", 1)[-1]
    if ext == "csv":
        # Deteksi delimiter umum (, atau ;) dan encoding
        for enc in ("utf-8-sig", "utf-8", "latin1"):
            try:
                text = file_bytes.decode(enc)
                first_line = text.splitlines()[0] if text.splitlines() else ""
                sep = ";" if first_line.count(";") > first_line.count(",") else ","
                df = pd.read_csv(BytesIO(file_bytes), sep=sep, encoding=enc)
                header_row = 0
                break
            except Exception:
                continue
        else:
            df = pd.read_csv(BytesIO(file_bytes))
            header_row = 0
    else:
        preview = pd.read_excel(BytesIO(file_bytes), sheet_name=sheet_name, header=None, nrows=15)
        header_row = detect_header_row(preview)
        df = pd.read_excel(BytesIO(file_bytes), sheet_name=sheet_name, header=header_row)

    # Bersihkan kolom Unnamed/kosong dan rapikan nama kolom
    df = df.dropna(how="all").reset_index(drop=True)
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed:")]
    df = df.loc[:, df.notna().any(axis=0)]
    df.columns = [" ".join(str(c).replace("\n", " ").split()) for c in df.columns]
    # Buang duplikasi nama kolom
    seen = {}
    new_cols = []
    for c in df.columns:
        if c in seen:
            seen[c] += 1
            new_cols.append(f"{c}_{seen[c]}")
        else:
            seen[c] = 0
            new_cols.append(c)
    df.columns = new_cols
    return df, header_row


def make_sample_template_df() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "Kode": ["A1", "A2", "A3", "A4", "A5"],
            "Nama_Desa": ["Mekarharja", "Rejasari", "Ciburial", "Alam Endah", "Panjalu"],
            "Kecamatan": ["Purwaharja", "Langensari", "Cimenyan", "Rancabali", "Panjalu"],
            "Kabupaten_Kota": ["Kota Banjar", "Kota Banjar", "Kabupaten Bandung", "Kabupaten Bandung", "Kabupaten Ciamis"],
            "Ragam_Wisata_Alam": [5, 4, 4, 5, 4],
            "Ragam_Wisata_Buatan": [4, 4, 3, 3, 2],
            "Ragam_Wisata_Budaya": [4, 4, 3, 2, 4],
            "Status_Desa_Wisata": ["Mandiri", "Mandiri", "Maju", "Mandiri", "Maju"],
        }
    )


def guess_col_name(cols, keywords, exclude=None, allow_none=False):
    exclude = exclude or []
    for kw in keywords:
        for c in cols:
            cl = c.lower()
            if kw in cl and not any(ex in cl for ex in exclude):
                return c
    return None if allow_none else (cols[0] if cols else None)


def convert_series_to_numeric(series: pd.Series):
    """Konversi kolom ke numerik dengan deteksi otomatis teks ordinal (mis. Status Desa)."""
    s_num = pd.to_numeric(series, errors="coerce")
    non_null_orig = series.dropna()
    if len(non_null_orig) == 0:
        return s_num.fillna(0.0), None

    valid_ratio = s_num.notna().sum() / max(1, len(non_null_orig))
    if valid_ratio >= 0.8:
        return s_num, None

    # Coba pemetaan teks ordinal yang dikenali
    s_str = series.astype(str).str.lower().str.strip()
    unique_vals = set(s_str[series.notna()].unique())
    for map_name, mapping in TEXT_MAPPINGS.items():
        hits = sum(1 for v in unique_vals if v in mapping)
        if hits >= 2 or (hits == len(unique_vals) and hits >= 1):
            mapped = s_str.map(mapping)
            note = f"Auto-konversi teks ({map_name}): " + ", ".join(
                f"{k.title()}={v}" for k, v in mapping.items() if k in unique_vals
            )
            return pd.to_numeric(mapped, errors="coerce"), note

    return s_num, None


def build_default_criteria_df(df: pd.DataFrame) -> pd.DataFrame:
    cols = df.columns.tolist()
    c_alam = guess_col_name(cols, ["alam", "c1"], exclude=["kode", "nama", "desa", "status"], allow_none=True)
    c_buatan = guess_col_name(cols, ["buatan", "c2"], exclude=["kode", "nama", "desa", "status"], allow_none=True)
    c_budaya = guess_col_name(cols, ["budaya", "tradisi", "c3"], exclude=["kode", "nama", "desa", "status"], allow_none=True)
    c_status = guess_col_name(cols, ["status", "c4"], exclude=["kode"], allow_none=True)

    # Jika cocok dengan struktur dataset Desa Wisata Jabar
    if all(x is not None for x in [c_alam, c_buatan, c_budaya, c_status]):
        rows = [
            {"Aktif": True, "Kode": "C1", "Nama Kriteria": "Ragam Wisata Alam", "Kolom Dataset": c_alam, "Atribut": "Benefit", "Bobot": 35.0, "Prioritas Rank": 1},
            {"Aktif": True, "Kode": "C2", "Nama Kriteria": "Ragam Wisata Buatan", "Kolom Dataset": c_buatan, "Atribut": "Benefit", "Bobot": 20.0, "Prioritas Rank": 3},
            {"Aktif": True, "Kode": "C3", "Nama Kriteria": "Ragam Wisata Budaya & Tradisi", "Kolom Dataset": c_budaya, "Atribut": "Benefit", "Bobot": 25.0, "Prioritas Rank": 2},
            {"Aktif": True, "Kode": "C4", "Nama Kriteria": "Status Desa Wisata", "Kolom Dataset": c_status, "Atribut": "Benefit", "Bobot": 20.0, "Prioritas Rank": 4},
        ]
        return pd.DataFrame(rows)

    # Fallback umum untuk dataset custom apa pun: ambil semua kolom numerik / ordinal
    exclude_tokens = {"kode", "id", "no", "nomor", "nama", "desa", "kelurahan", "kecamatan", "kabupaten", "kota", "wilayah", "provinsi", "alternatif", "alamat"}
    cand_cols = []
    for c in cols:
        toks = set(re.split(r"[^a-z0-9]+", c.lower()))
        if toks & exclude_tokens:
            continue
        ser_num, _ = convert_series_to_numeric(df[c])
        if ser_num.notna().sum() >= max(1, int(0.5 * len(df))):
            cand_cols.append(c)

    if not cand_cols:
        cand_cols = cols[-min(4, len(cols)):]

    eq_w = round(100.0 / len(cand_cols), 2)
    rows = []
    for i, col in enumerate(cand_cols, start=1):
        rows.append(
            {
                "Aktif": True,
                "Kode": f"C{i}",
                "Nama Kriteria": col,
                "Kolom Dataset": col,
                "Atribut": "Benefit",
                "Bobot": eq_w,
                "Prioritas Rank": i,
            }
        )
    return pd.DataFrame(rows)


def build_default_col_mapping(df: pd.DataFrame) -> dict:
    cols = df.columns.tolist()
    return {
        "kode": guess_col_name(cols, ["kode", "id_alt", "alternatif", "id"], exclude=["nama", "status", "desa", "kecamatan", "kabupaten"], allow_none=True),
        "nama": guess_col_name(cols, ["desa", "kelurahan", "nama", "objek", "alternatif"], exclude=["kode", "status", "kab", "kota", "kecamatan", "id"], allow_none=True) or (cols[0] if cols else None),
        "kabkota": guess_col_name(cols, ["kabupaten", "kab", "kota", "wilayah"], exclude=["kecamatan", "desa", "kode", "status"], allow_none=True),
        "kecamatan": guess_col_name(cols, ["kecamatan", "kec"], exclude=["kabupaten", "kota", "desa"], allow_none=True),
    }


def get_dominant_category(row: pd.Series, col_alam: str, col_buatan: str, col_budaya: str) -> str:
    scores = {
        "🌿 Wisata Alam": float(row.get(col_alam, 0)),
        "🎡 Wisata Buatan": float(row.get(col_buatan, 0)),
        "🎭 Wisata Budaya": float(row.get(col_budaya, 0)),
    }
    max_val = max(scores.values())
    if max_val <= 0:
        return "Belum Terkategori"
    top_cats = [k for k, v in scores.items() if v == max_val]
    if len(top_cats) > 1:
        return "✨ Terpadu (Seimbang)"
    return top_cats[0]


# ==============================================================================
# ENGINE PEMBOBOTAN & METODE SPK (TOPSIS, SAW, WP)
# ==============================================================================
def compute_weights(X: np.ndarray, crit_df: pd.DataFrame, method: str):
    """Mengembalikan (raw_weights, normalized_weights, info_text)."""
    n = len(crit_df)
    m = X.shape[0]
    if n == 0:
        return np.array([]), np.array([]), "Tidak ada kriteria aktif."

    if method == "Equal Weight":
        raw = np.full(n, 100.0 / n)
        norm = np.full(n, 1.0 / n)
        return raw, norm, f"Setiap kriteria mendapat bobot sama rata: 1/{n} = {norm[0]:.4f} ({raw[0]:.2f}%)."

    if method == "ROC (Rank Order Centroid)":
        ranks = pd.to_numeric(crit_df["Prioritas Rank"], errors="coerce").fillna(n).to_numpy(dtype=float)
        # Urutkan ranking stabil agar 1..n unik
        order = np.argsort(ranks, kind="mergesort")
        norm = np.zeros(n, dtype=float)
        for pos, idx in enumerate(order, start=1):
            norm[idx] = (1.0 / n) * sum(1.0 / k for k in range(pos, n + 1))
        raw = norm * 100.0
        return raw, norm, "Bobot dihitung dari urutan prioritas kriteria menggunakan rumus Rank Order Centroid (ROC)."

    if method == "Entropy (Objektif)":
        if m <= 1:
            norm = np.full(n, 1.0 / n)
            return norm * 100.0, norm, "Jumlah alternatif ≤ 1; fallback ke bobot sama rata."
        X_pos = np.where(X < 0, 0.0, X).astype(float)
        col_sums = X_pos.sum(axis=0)
        e = np.ones(n, dtype=float)
        k_const = 1.0 / np.log(m)
        for j in range(n):
            if col_sums[j] > 0:
                p = X_pos[:, j] / col_sums[j]
                nz = p > 0
                e[j] = -k_const * np.sum(p[nz] * np.log(p[nz]))
        d = np.maximum(0.0, 1.0 - e)
        if d.sum() == 0:
            norm = np.full(n, 1.0 / n)
            return norm * 100.0, norm, "Semua kriteria memiliki variasi nol; fallback ke bobot sama rata."
        norm = d / d.sum()
        return norm * 100.0, norm, "Bobot dihitung objektif berdasarkan tingkat dispersi/keragaman nilai data (Shannon Entropy)."

    # Default: Manual
    raw = pd.to_numeric(crit_df["Bobot"], errors="coerce").fillna(0.0).to_numpy(dtype=float)
    raw = np.maximum(0.0, raw)
    total = raw.sum()
    if total == 0:
        norm = np.full(n, 1.0 / n)
        return raw, norm, "Total bobot manual = 0; sistem sementara memakai bobot sama rata agar tidak error."
    norm = raw / total
    if abs(total - 100.0) > 1e-6:
        info = f"Total bobot manual = {total:.2f}% (otomatis dinormalisasi proporsional sehingga ∑wⱼ = 1,0000)."
    else:
        info = "Total bobot manual ideal = 100% (∑wⱼ = 1,0000)."
    return raw, norm, info


def run_topsis(X: np.ndarray, weights: np.ndarray, attrs: list) -> dict:
    pembagi = np.sqrt((X ** 2).sum(axis=0))
    pembagi_safe = np.where(pembagi == 0, 1.0, pembagi)
    R = X / pembagi_safe
    Y = R * weights

    A_pos = np.zeros(len(attrs))
    A_neg = np.zeros(len(attrs))
    for j, attr in enumerate(attrs):
        if str(attr).lower() == "cost":
            A_pos[j] = Y[:, j].min()
            A_neg[j] = Y[:, j].max()
        else:
            A_pos[j] = Y[:, j].max()
            A_neg[j] = Y[:, j].min()

    D_pos = np.sqrt(((Y - A_pos) ** 2).sum(axis=1))
    D_neg = np.sqrt(((Y - A_neg) ** 2).sum(axis=1))
    denom = D_pos + D_neg
    V = np.where(denom == 0, 0.0, D_neg / np.where(denom == 0, 1.0, denom))
    ranks = pd.Series(-V).rank(method="min").astype(int).to_numpy()
    return {
        "X": X,
        "pembagi": pembagi,
        "R": R,
        "weights": weights,
        "Y": Y,
        "A_pos": A_pos,
        "A_neg": A_neg,
        "D_pos": D_pos,
        "D_neg": D_neg,
        "V": V,
        "ranks": ranks,
    }


def run_saw(X: np.ndarray, weights: np.ndarray, attrs: list) -> dict:
    m, n = X.shape
    R = np.zeros_like(X, dtype=float)
    notes = []
    for j, attr in enumerate(attrs):
        col = X[:, j].astype(float)
        if str(attr).lower() == "cost":
            if (col <= 0).any():
                # Shift +1 agar tidak terjadi pembagian dengan nol
                col_s = col + 1.0
                R[:, j] = col_s.min() / col_s
                notes.append(f"C{j+1} (Cost) memiliki nilai 0 → digeser +1 untuk menghindari pembagian nol.")
            else:
                R[:, j] = col.min() / col
        else:
            cmax = col.max()
            R[:, j] = col / cmax if cmax != 0 else 0.0
    V = R @ weights
    ranks = pd.Series(-V).rank(method="min").astype(int).to_numpy()
    return {"X": X, "R": R, "V": V, "ranks": ranks, "note": " | ".join(notes)}


def run_wp(X: np.ndarray, weights: np.ndarray, attrs: list) -> dict:
    exponents = np.array([-w if str(a).lower() == "cost" else w for w, a in zip(weights, attrs)], dtype=float)
    shifted = bool((X <= 0).any())
    X_used = X + 1.0 if shifted else X.astype(float)
    # Perhitungan log-space stabil terhadap overflow/underflow
    log_S = (np.log(X_used) * exponents).sum(axis=1)
    S = np.exp(log_S)
    total_S = S.sum()
    V = S / total_S if total_S > 0 else np.zeros_like(S)
    ranks = pd.Series(-V).rank(method="min").astype(int).to_numpy()
    note = "Dataset memuat nilai ≤ 0; sistem menggeser x' = x + 1 agar pangkat negatif/nol pada Weighted Product tetap terdefinisi." if shifted else ""
    return {"X_used": X_used, "shifted": shifted, "exponents": exponents, "S": S, "V": V, "ranks": ranks, "note": note}


def spearman_corr_no_scipy(rank_a, rank_b) -> float:
    sa = pd.Series(rank_a, dtype=float).rank()
    sb = pd.Series(rank_b, dtype=float).rank()
    if sa.std() == 0 or sb.std() == 0:
        return 1.0 if (sa == sb).all() else 0.0
    return float(sa.corr(sb, method="pearson"))


def build_excel_report(sheets_dict: dict) -> bytes:
    """Membuat file Excel multi-sheet terformat rapi dengan openpyxl."""
    buf = BytesIO()
    header_fill = PatternFill(start_color="1F4E5F", end_color="1F4E5F", fill_type="solid")
    zebra_fill = PatternFill(start_color="F2F7F8", end_color="F2F7F8", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    cell_font = Font(size=10, color="1E293B")
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet_name, df_s in sheets_dict.items():
            safe_name = sheet_name[:31]
            df_out = df_s.copy()
            df_out.to_excel(writer, index=False, sheet_name=safe_name)
            ws = writer.sheets[safe_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            # Styling header
            for col_idx in range(1, len(df_out.columns) + 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = border
            ws.row_dimensions[1].height = 24

            # Styling data rows
            for r_idx in range(2, len(df_out) + 2):
                is_even = (r_idx % 2 == 0)
                for c_idx in range(1, len(df_out.columns) + 1):
                    cell = ws.cell(row=r_idx, column=c_idx)
                    cell.font = cell_font
                    cell.border = border
                    if is_even:
                        cell.fill = zebra_fill
                    if isinstance(cell.value, float):
                        cell.number_format = "0.0000"
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    elif isinstance(cell.value, int):
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center")

            # Lebar kolom otomatis
            for c_idx, col_name in enumerate(df_out.columns, start=1):
                max_len = len(str(col_name))
                sample_vals = df_out.iloc[:200, c_idx - 1].astype(str)
                if not sample_vals.empty:
                    max_len = max(max_len, int(sample_vals.str.len().max()))
                ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 3, 12), 42)

    return buf.getvalue()


def generate_markdown_summary(
    dataset_name: str,
    spk_method: str,
    weight_method: str,
    crit_active: pd.DataFrame,
    norm_weights: np.ndarray,
    df_hasil: pd.DataFrame,
    df_compare: pd.DataFrame,
) -> str:
    top5 = df_hasil.head(5)
    bot5 = df_hasil.tail(5)
    lines = [
        "# Ringkasan Eksekutif Hasil SPK Desa Wisata Jawa Barat",
        "",
        f"- **Tanggal Ekspor**: {datetime.now().strftime('%d %B %Y, %H:%M WIB')}",
        f"- **Dataset**: {dataset_name} ({len(df_hasil)} alternatif)",
        f"- **Metode SPK Aktif**: {spk_method}",
        f"- **Metode Pembobotan**: {weight_method}",
        "",
        "## Konfigurasi Kriteria",
        "| Kode | Kriteria | Kolom Dataset | Atribut | Bobot (%) | wⱼ |",
        "| --- | --- | --- | --- | --- | --- |",
    ]
    for i, (_, r) in enumerate(crit_active.iterrows()):
        lines.append(
            f"| {r['Kode']} | {r['Nama Kriteria']} | {r['Kolom Dataset']} | {r['Atribut']} | {norm_weights[i]*100:.2f}% | {norm_weights[i]:.4f} |"
        )

    lines += ["", "## Top 5 Alternatif Terbaik", "| Rank | Kode | Alternatif | Wilayah | Skor Akhir |", "| --- | --- | --- | --- | --- |"]
    for _, r in top5.iterrows():
        lines.append(f"| {int(r['Peringkat'])} | {r['Kode']} | {r['Alternatif']} | {r['Wilayah']} | {r['Skor Akhir']:.4f} |")

    lines += ["", "## Bottom 5 Alternatif", "| Rank | Kode | Alternatif | Wilayah | Skor Akhir |", "| --- | --- | --- | --- | --- |"]
    for _, r in bot5.iterrows():
        lines.append(f"| {int(r['Peringkat'])} | {r['Kode']} | {r['Alternatif']} | {r['Wilayah']} | {r['Skor Akhir']:.4f} |")

    sp_ts = spearman_corr_no_scipy(df_compare["Rank TOPSIS"], df_compare["Rank SAW"])
    sp_tw = spearman_corr_no_scipy(df_compare["Rank TOPSIS"], df_compare["Rank WP"])
    lines += [
        "",
        "## Validasi Perbandingan Metode (Korelasi Spearman)",
        f"- TOPSIS vs SAW: **{sp_ts:.4f}**",
        f"- TOPSIS vs WP: **{sp_tw:.4f}**",
    ]
    return "\n".join(lines)


def render_step_header(badge: str, title: str, desc: str):
    st.markdown(
        f"""
        <div class="step-card">
            <div class="step-badge">{badge}</div>
            <div class="step-title">{title}</div>
            <div class="step-desc">{desc}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def go_to(page_name: str):
    st.session_state["nav_page"] = page_name


# ==============================================================================
# INISIALISASI SESSION STATE
# ==============================================================================
if "nav_page" not in st.session_state:
    st.session_state["nav_page"] = "Home"
if "spk_method" not in st.session_state:
    st.session_state["spk_method"] = "TOPSIS"
if "weight_method" not in st.session_state:
    st.session_state["weight_method"] = "Manual"
if "auto_normalize" not in st.session_state:
    st.session_state["auto_normalize"] = True
if "uploaded_bytes" not in st.session_state:
    st.session_state["uploaded_bytes"] = None
if "uploaded_name" not in st.session_state:
    st.session_state["uploaded_name"] = None
if "selected_sheet" not in st.session_state:
    st.session_state["selected_sheet"] = 0
if "edited_df_override" not in st.session_state:
    st.session_state["edited_df_override"] = None
if "dataset_signature" not in st.session_state:
    st.session_state["dataset_signature"] = None


# ==============================================================================
# PEMUATAN DATASET AKTIF (DEFAULT / UPLOADED)
# ==============================================================================
base_dir = os.path.dirname(os.path.abspath(__file__))
default_excel_path = os.path.join(base_dir, DEFAULT_EXCEL_NAME)

if st.session_state["uploaded_bytes"] is not None:
    raw_bytes = st.session_state["uploaded_bytes"]
    active_filename = st.session_state["uploaded_name"]
    is_default_file = False
elif os.path.exists(default_excel_path):
    with open(default_excel_path, "rb") as f:
        raw_bytes = f.read()
    active_filename = DEFAULT_EXCEL_NAME
    is_default_file = True
else:
    # Cadangan bila app dijalankan terpisah tanpa file Excel lokal
    tmp_buf = BytesIO()
    make_sample_template_df().to_excel(tmp_buf, index=False)
    raw_bytes = tmp_buf.getvalue()
    active_filename = "Sample_Template_Desa_Wisata.xlsx"
    is_default_file = False

is_excel_active = active_filename.lower().endswith((".xlsx", ".xls"))
sheet_names = get_excel_sheets(raw_bytes) if is_excel_active else []
active_sheet = 0
if is_excel_active:
    sel_sh = st.session_state["selected_sheet"]
    if isinstance(sel_sh, str) and sel_sh in sheet_names:
        active_sheet = sel_sh
    elif isinstance(sel_sh, int) and 0 <= sel_sh < len(sheet_names):
        active_sheet = sheet_names[sel_sh]
    else:
        active_sheet = sheet_names[0]

df_loaded, header_row_used = load_dataset_from_bytes(raw_bytes, active_filename, sheet_name=active_sheet if is_excel_active else None)

sig = f"{active_filename}|{active_sheet}|{len(df_loaded)}|{'||'.join(df_loaded.columns.tolist())}"
if st.session_state["dataset_signature"] != sig:
    st.session_state["dataset_signature"] = sig
    st.session_state["col_mapping"] = build_default_col_mapping(df_loaded)
    st.session_state["criteria_df"] = build_default_criteria_df(df_loaded)
    st.session_state["edited_df_override"] = None

df_work_raw = st.session_state["edited_df_override"] if st.session_state["edited_df_override"] is not None else df_loaded.copy()

# ==============================================================================
# SIAPKAN DATA ALTERNATIF, KRITERIA & PERHITUNGAN GLOBAL
# ==============================================================================
col_map = st.session_state["col_mapping"]
crit_df_all = st.session_state["criteria_df"].copy()

# Validasi kolom mapping masih ada
all_cols_now = df_work_raw.columns.tolist()
for k in ("kode", "nama", "kabkota", "kecamatan"):
    if col_map.get(k) not in all_cols_now:
        col_map[k] = None
if col_map.get("nama") is None and all_cols_now:
    col_map["nama"] = all_cols_now[0]

# Filter kriteria aktif yang kolomnya tersedia
crit_df_all["Aktif"] = crit_df_all["Aktif"].fillna(False).astype(bool)
crit_active = crit_df_all[
    crit_df_all["Aktif"] & crit_df_all["Kolom Dataset"].isin(all_cols_now)
].reset_index(drop=True)

if crit_active.empty:
    crit_active = build_default_criteria_df(df_work_raw)
    st.session_state["criteria_df"] = crit_active.copy()

# Susun DataFrame alternatif bersih
alt_meta = pd.DataFrame(index=df_work_raw.index)
if col_map["kode"]:
    raw_k = df_work_raw[col_map["kode"]].fillna("").astype(str).str.strip()
    alt_meta["Kode"] = [rk if rk and rk.lower() != "nan" else f"A{i}" for i, rk in enumerate(raw_k, start=1)]
else:
    alt_meta["Kode"] = [f"A{i}" for i in range(1, len(df_work_raw) + 1)]

alt_meta["Alternatif"] = df_work_raw[col_map["nama"]].astype(str).str.strip() if col_map["nama"] else alt_meta["Kode"]
alt_meta["Kecamatan"] = df_work_raw[col_map["kecamatan"]].astype(str).str.strip() if col_map["kecamatan"] else ""
alt_meta["Kabupaten/Kota"] = df_work_raw[col_map["kabkota"]].astype(str).str.strip() if col_map["kabkota"] else ""

if col_map["kabkota"] and col_map["kecamatan"]:
    alt_meta["Wilayah"] = alt_meta.apply(
        lambda r: f"Kec. {r['Kecamatan']}, {r['Kabupaten/Kota']}" if r["Kecamatan"] not in ("", "nan", "None") else r["Kabupaten/Kota"],
        axis=1,
    )
elif col_map["kabkota"]:
    alt_meta["Wilayah"] = alt_meta["Kabupaten/Kota"]
elif col_map["kecamatan"]:
    alt_meta["Wilayah"] = alt_meta["Kecamatan"]
else:
    alt_meta["Wilayah"] = "-"

# Hapus baris tanpa nama alternatif valid
valid_mask = df_work_raw[col_map["nama"]].notna() & (alt_meta["Alternatif"].str.lower() != "nan") & (alt_meta["Alternatif"] != "")
alt_meta = alt_meta[valid_mask].reset_index(drop=True)
df_valid = df_work_raw[valid_mask].reset_index(drop=True)

# Konversi kriteria numerik + catatan konversi
conv_notes = []
X_df = pd.DataFrame(index=df_valid.index)
crit_codes = []
crit_names = []
crit_attrs = []
missing_counts = {}
for idx_c, (_, crow) in enumerate(crit_active.iterrows()):
    base_ccode = str(crow["Kode"]).strip() or f"C{idx_c+1}"
    ccode = base_ccode
    dup_n = 2
    while ccode in crit_codes:
        ccode = f"{base_ccode}_{dup_n}"
        dup_n += 1
    cname = str(crow["Nama Kriteria"]).strip() or str(crow["Kolom Dataset"])
    ccol = crow["Kolom Dataset"]
    cattr = crow["Atribut"] if crow["Atribut"] in ("Benefit", "Cost") else "Benefit"
    ser_num, note = convert_series_to_numeric(df_valid[ccol])
    n_miss = int(ser_num.isna().sum())
    if n_miss > 0:
        missing_counts[ccode] = n_miss
    if note:
        conv_notes.append(f"**{ccode} ({cname})** — {note}")
    X_df[ccode] = ser_num.fillna(0.0).to_numpy(dtype=float)
    crit_codes.append(ccode)
    crit_names.append(cname)
    crit_attrs.append(cattr)

X_mat = X_df.to_numpy(dtype=float)

# Hitung bobot & ketiga metode SPK
weight_method = st.session_state["weight_method"]
spk_method = st.session_state["spk_method"]
raw_weights, norm_weights, weight_info_text = compute_weights(X_mat, crit_active, weight_method)

topsis_res = run_topsis(X_mat, norm_weights, crit_attrs)
saw_res = run_saw(X_mat, norm_weights, crit_attrs)
wp_res = run_wp(X_mat, norm_weights, crit_attrs)

# Deteksi apakah kolom kategori wisata Jabar tersedia
k_alam = next((c for idx_k, c in enumerate(crit_codes) if "alam" in crit_names[idx_k].lower() or "alam" in str(crit_active.iloc[idx_k]["Kolom Dataset"]).lower()), None)
k_buatan = next((c for idx_k, c in enumerate(crit_codes) if "buatan" in crit_names[idx_k].lower() or "buatan" in str(crit_active.iloc[idx_k]["Kolom Dataset"]).lower()), None)
k_budaya = next((c for idx_k, c in enumerate(crit_codes) if any(x in crit_names[idx_k].lower() or x in str(crit_active.iloc[idx_k]["Kolom Dataset"]).lower() for x in ["budaya", "tradisi"])), None)
k_status = next((c for idx_k, c in enumerate(crit_codes) if "status" in crit_names[idx_k].lower() or "status" in str(crit_active.iloc[idx_k]["Kolom Dataset"]).lower()), None)
has_wisata_cats = all(x is not None for x in (k_alam, k_buatan, k_budaya))

# Susun DataFrame Hasil Utama sesuai metode aktif
df_master = alt_meta.copy()
for code in crit_codes:
    df_master[code] = X_df[code].to_numpy()

if has_wisata_cats:
    df_master["Kategori Dominan"] = df_master.apply(lambda r: get_dominant_category(r, k_alam, k_buatan, k_budaya), axis=1)
if k_status is not None:
    df_master["Status Desa"] = df_master[k_status].round().astype(int).map(REVERSE_STATUS_MAP).fillna("Lainnya")

df_master["D+ (Ideal Positif)"] = np.round(topsis_res["D_pos"], 6)
df_master["D- (Ideal Negatif)"] = np.round(topsis_res["D_neg"], 6)
df_master["Skor TOPSIS (Vi)"] = np.round(topsis_res["V"], 6)
df_master["Rank TOPSIS"] = topsis_res["ranks"]
df_master["Skor SAW"] = np.round(saw_res["V"], 6)
df_master["Rank SAW"] = saw_res["ranks"]
df_master["Skor WP"] = np.round(wp_res["V"], 6)
df_master["Rank WP"] = wp_res["ranks"]

if spk_method == "TOPSIS":
    df_master["Skor Akhir"] = df_master["Skor TOPSIS (Vi)"]
    df_master["Peringkat"] = df_master["Rank TOPSIS"]
elif spk_method == "SAW":
    df_master["Skor Akhir"] = df_master["Skor SAW"]
    df_master["Peringkat"] = df_master["Rank SAW"]
else:
    df_master["Skor Akhir"] = df_master["Skor WP"]
    df_master["Peringkat"] = df_master["Rank WP"]

df_hasil = df_master.sort_values(by=["Skor Akhir", "D+ (Ideal Positif)"], ascending=[False, True]).reset_index(drop=True)
df_hasil["Peringkat"] = df_hasil.index + 1  # urutan tegas 1..N

# Agregasi Peta Provinsi Jawa Barat
df_peta = pd.DataFrame()
if col_map["kabkota"] is not None:
    tmp_peta = df_hasil.copy()
    tmp_peta["KabKota_Std"] = tmp_peta["Kabupaten/Kota"].apply(normalize_kabkota)
    agg_rows = []
    for kab_std, grp in tmp_peta.groupby("KabKota_Std"):
        if kab_std in JABAR_COORDS:
            lat, lon = JABAR_COORDS[kab_std]
            best = grp.iloc[0]
            agg_rows.append(
                {
                    "Kabupaten/Kota": kab_std.title(),
                    "lat": lat,
                    "lon": lon,
                    "Jumlah Desa Wisata": int(len(grp)),
                    "Rata-rata Skor": round(float(grp["Skor Akhir"].mean()), 4),
                    "Skor Tertinggi": round(float(grp["Skor Akhir"].max()), 4),
                    "Desa Unggulan": f"{best['Alternatif']} ({best['Kode']} • #{int(best['Peringkat'])})",
                }
            )
    if agg_rows:
        df_peta = pd.DataFrame(agg_rows).sort_values(by="Rata-rata Skor", ascending=False).reset_index(drop=True)
        df_peta.insert(0, "Rank Wilayah", df_peta.index + 1)

# ==============================================================================
# SIDEBAR NAVIGASI (10 HALAMAN)
# ==============================================================================
with st.sidebar:
    st.markdown("## 🏞️ SPK Desa Wisata")
    st.caption("Sistem Pendukung Keputusan • Jawa Barat")

    selected_page = st.radio(
        "Navigasi Halaman",
        options=PAGE_LIST,
        format_func=lambda p: f"{PAGE_ICONS[p]}  {p}",
        key="nav_page",
        label_visibility="collapsed",
    )

    st.markdown(
        f"""
        <div class="sidebar-stat">
            <div><b>📂 Dataset:</b> {active_filename[:28]}{'...' if len(active_filename)>28 else ''}</div>
            <div><b>🏘️ Alternatif:</b> {len(df_hasil)} data</div>
            <div><b>🧩 Kriteria Aktif:</b> {len(crit_active)} kriteria</div>
            <div><b>📐 Metode SPK:</b> {spk_method}</div>
            <div><b>⚖️ Bobot:</b> {weight_method}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("---")
    st.caption("Cepat atur metode:")
    quick_spk = st.selectbox(
        "Metode Perhitungan",
        ["TOPSIS", "SAW", "WP"],
        index=["TOPSIS", "SAW", "WP"].index(st.session_state["spk_method"]),
        label_visibility="collapsed",
    )
    if quick_spk != st.session_state["spk_method"]:
        st.session_state["spk_method"] = quick_spk
        st.rerun()

# Helper label untuk kolom bobot / tabel kriteria
crit_summary_df = pd.DataFrame(
    {
        "Kode": crit_codes,
        "Nama Kriteria": crit_names,
        "Kolom Dataset": crit_active["Kolom Dataset"].tolist(),
        "Atribut": crit_attrs,
        "Bobot Awal": np.round(raw_weights, 2),
        "Bobot (%)": np.round(norm_weights * 100, 2),
        "wⱼ (Ternormalisasi)": np.round(norm_weights, 4),
    }
)

# ==============================================================================
# HALAMAN 1: HOME
# ==============================================================================
if selected_page == "Home":
    st.markdown(
        f"""
        <div class="hero-box">
            <div class="hero-badge">SISTEM PENDUKUNG KEPUTUSAN • {spk_method} • {weight_method.upper()}</div>
            <h1 class="hero-title">🏞️ Pemeringkatan Desa Wisata Terpadu Provinsi Jawa Barat</h1>
            <p class="hero-sub">
                Platform analisis keputusan multi-kriteria interaktif lengkap dengan manajemen alternatif dataset, konfigurasi kriteria dinamis (metode, bobot, atribut), seluruh tahapan perhitungan TOPSIS, peta Jawa Barat, hingga ekspor laporan Excel.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    top1 = df_hasil.iloc[0]
    k1, k2, k3, k4, k5 = st.columns(5)
    with k1:
        st.markdown(f'<div class="kpi-card"><div class="kpi-label">Total Alternatif</div><div class="kpi-value">{len(df_hasil)}</div><div class="kpi-foot">{active_filename[:22]}</div></div>', unsafe_allow_html=True)
    with k2:
        st.markdown(f'<div class="kpi-card"><div class="kpi-label">Kriteria Aktif</div><div class="kpi-value">{len(crit_active)}</div><div class="kpi-foot">Benefit: {crit_attrs.count("Benefit")} • Cost: {crit_attrs.count("Cost")}</div></div>', unsafe_allow_html=True)
    with k3:
        st.markdown(f'<div class="kpi-card"><div class="kpi-label">Metode Aktif</div><div class="kpi-value">{spk_method}</div><div class="kpi-foot">Bobot: {weight_method}</div></div>', unsafe_allow_html=True)
    with k4:
        st.markdown(f'<div class="kpi-card"><div class="kpi-label">Peringkat #1</div><div class="kpi-value" style="font-size:1.18rem;">{top1["Alternatif"]}</div><div class="kpi-foot">{top1["Kode"]} • Skor = {top1["Skor Akhir"]:.4f}</div></div>', unsafe_allow_html=True)
    with k5:
        st.markdown(f'<div class="kpi-card"><div class="kpi-label">Rata-rata Skor</div><div class="kpi-value">{df_hasil["Skor Akhir"].mean():.4f}</div><div class="kpi-foot">Wilayah: {df_hasil["Wilayah"].nunique()} lokasi</div></div>', unsafe_allow_html=True)

    st.write("")

    # Ringkasan Kategori Wisata (otomatis jika ada)
    if has_wisata_cats:
        st.markdown("### 🗂️ Ringkasan Kategori Wisata")
        d_alam = int((df_hasil[k_alam] > 0).sum())
        d_buatan = int((df_hasil[k_buatan] > 0).sum())
        d_budaya = int((df_hasil[k_budaya] > 0).sum())
        r_alam = int(df_hasil[k_alam].sum())
        r_buatan = int(df_hasil[k_buatan].sum())
        r_budaya = int(df_hasil[k_budaya].sum())
        n_tot = max(1, len(df_hasil))

        cc1, cc2, cc3 = st.columns(3)
        with cc1:
            st.markdown(f'<div class="cat-card cat-alam"><div class="cat-title" style="color:#10b981;">🌿 WISATA ALAM ({k_alam})</div><div class="cat-main-num">{d_alam} Desa <span style="font-size:0.9rem;color:#94a3b8;">({d_alam/n_tot*100:.1f}%)</span></div><div class="cat-sub-info">Total ragam objek: <b>{r_alam:,}</b> • Rata-rata: <b>{df_hasil[k_alam].mean():.2f}</b>/desa</div></div>', unsafe_allow_html=True)
        with cc2:
            st.markdown(f'<div class="cat-card cat-buatan"><div class="cat-title" style="color:#3b82f6;">🎡 WISATA BUATAN ({k_buatan})</div><div class="cat-main-num">{d_buatan} Desa <span style="font-size:0.9rem;color:#94a3b8;">({d_buatan/n_tot*100:.1f}%)</span></div><div class="cat-sub-info">Total ragam objek: <b>{r_buatan:,}</b> • Rata-rata: <b>{df_hasil[k_buatan].mean():.2f}</b>/desa</div></div>', unsafe_allow_html=True)
        with cc3:
            st.markdown(f'<div class="cat-card cat-budaya"><div class="cat-title" style="color:#f59e0b;">🎭 WISATA BUDAYA & TRADISI ({k_budaya})</div><div class="cat-main-num">{d_budaya} Desa <span style="font-size:0.9rem;color:#94a3b8;">({d_budaya/n_tot*100:.1f}%)</span></div><div class="cat-sub-info">Total ragam objek: <b>{r_budaya:,}</b> • Rata-rata: <b>{df_hasil[k_budaya].mean():.2f}</b>/desa</div></div>', unsafe_allow_html=True)

    # Podium Top 3
    st.markdown(f"### 🥇 Top 3 Alternatif Terbaik ({spk_method})")
    pcols = st.columns(3)
    medals = [("🥇 PERINGKAT #1", "podium-1", "#f59e0b"), ("🥈 PERINGKAT #2", "podium-2", "#94a3b8"), ("🥉 PERINGKAT #3", "podium-3", "#d97706")]
    for i in range(min(3, len(df_hasil))):
        r = df_hasil.iloc[i]
        lbl, cls, clr = medals[i]
        status_txt = f" • {r['Status Desa']}" if "Status Desa" in r else ""
        with pcols[i]:
            st.markdown(
                f"""
                <div class="podium-card {cls}">
                    <div class="podium-rank" style="color:{clr};">{lbl} • {r['Kode']}</div>
                    <div class="podium-name">{r['Alternatif']}</div>
                    <div class="podium-wilayah">📍 {r['Wilayah']}{status_txt}</div>
                    <div class="podium-score">Skor {spk_method} = {r['Skor Akhir']:.4f}</div>
                    <div class="podium-dist">TOPSIS D⁺ = {r['D+ (Ideal Positif)']:.4f} &nbsp;|&nbsp; D⁻ = {r['D- (Ideal Negatif)']:.4f}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    st.divider()
    st.markdown("### 🚀 Pintasan Alur Kerja SPK")
    sc1, sc2, sc3, sc4 = st.columns(4)
    with sc1:
        st.info("**1. Dataset & Alternatif**\nUpload Excel/CSV, cek semua alternatif, atau edit baris data.")
        st.button("Buka Dataset →", on_click=go_to, args=("Dataset",))
    with sc2:
        st.info("**2. Edit Kriteria**\nUbah metode (TOPSIS/SAW/WP), bobot (Manual/ROC/Entropy), & atribut.")
        st.button("Buka Kriteria →", on_click=go_to, args=("Kriteria",))
    with sc3:
        st.info("**3. Tahapan TOPSIS**\nLihat matriks X, R, Y, A⁺/A⁻, D⁺/D⁻, Vᵢ & hitung manual.")
        st.button("Buka Method →", on_click=go_to, args=("Method",))
    with sc4:
        st.info("**4. Hasil & Visualisasi**\nPeringkat lengkap, peta Jabar, grafik interaktif & ekspor laporan.")
        st.button("Buka Visualisasi →", on_click=go_to, args=("Visualisasi",))


# ==============================================================================
# HALAMAN 2: DATASET (UPLOAD & ALTERNATIF DATASET)
# ==============================================================================
elif selected_page == "Dataset":
    st.title("📂 Dataset & Alternatif Dataset")
    st.caption("Upload dataset alternatif baru (.xlsx / .xls / .csv), kelola daftar alternatif (A1–An), dan periksa pra-pemrosesan data.")

    up_col1, up_col2 = st.columns([2, 1])
    with up_col1:
        uploaded = st.file_uploader(
            "Upload File Dataset Baru (.xlsx / .xls / .csv)",
            type=["xlsx", "xls", "csv"],
            key="dataset_uploader_widget",
        )
        if uploaded is not None:
            new_bytes = uploaded.getvalue()
            if st.session_state["uploaded_bytes"] != new_bytes or st.session_state["uploaded_name"] != uploaded.name:
                st.session_state["uploaded_bytes"] = new_bytes
                st.session_state["uploaded_name"] = uploaded.name
                st.session_state["selected_sheet"] = 0
                st.session_state["edited_df_override"] = None
                st.success(f"Berhasil mengunggah **{uploaded.name}**!")
                st.rerun()

    with up_col2:
        st.markdown("**Opsi Cepat Dataset**")
        if is_excel_active and len(sheet_names) > 1:
            chosen_sheet = st.selectbox("Pilih Sheet Excel:", sheet_names, index=sheet_names.index(active_sheet))
            if chosen_sheet != active_sheet:
                st.session_state["selected_sheet"] = chosen_sheet
                st.session_state["edited_df_override"] = None
                st.rerun()

        if st.button("🔄 Gunakan Dataset Default Jabar"):
            st.session_state["uploaded_bytes"] = None
            st.session_state["uploaded_name"] = None
            st.session_state["selected_sheet"] = 0
            st.session_state["edited_df_override"] = None
            st.rerun()

        tmpl_buf = BytesIO()
        make_sample_template_df().to_excel(tmpl_buf, index=False)
        st.download_button(
            "📄 Download Template Excel",
            data=tmpl_buf.getvalue(),
            file_name="Template_Dataset_SPK.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    st.success(
        f"Dataset aktif: **{active_filename}** | Baris header terdeteksi: baris ke-{header_row_used + 1} | "
        f"Total alternatif valid: **{len(df_hasil)}** | Kolom terbaca: **{len(df_work_raw.columns)}**"
    )
    if st.session_state["edited_df_override"] is not None:
        st.warning("Dataset saat ini menggunakan hasil **editan manual** di sesi ini.")

    dt_tab1, dt_tab2, dt_tab3 = st.tabs([
        "📋 Daftar Alternatif Dataset",
        "✏️ Edit / Tambah Alternatif",
        "🧩 Mapping Kolom & Statistik Data",
    ])

    with dt_tab1:
        st.markdown(f"### 📋 Daftar Lengkap Alternatif Dataset ({len(alt_meta)} Alternatif)")
        st.caption("Menampilkan seluruh alternatif dataset beserta kode alternatif (A1–An), identitas wilayah, dan nilai kriteria yang telah diproses.")

        fc1, fc2 = st.columns([2, 1])
        with fc1:
            q_alt = st.text_input("🔍 Cari Kode / Nama Alternatif / Wilayah:", key="ds_search")
        with fc2:
            if col_map["kabkota"]:
                kab_opts = ["Semua Kabupaten/Kota"] + sorted(alt_meta["Kabupaten/Kota"].dropna().unique().tolist())
                f_kab = st.selectbox("📍 Filter Kabupaten/Kota:", kab_opts, key="ds_kab_filter")
            else:
                f_kab = "Semua Kabupaten/Kota"

        df_alt_view = df_master[["Kode", "Alternatif", "Kecamatan", "Kabupaten/Kota"] + crit_codes].copy()
        if "Kategori Dominan" in df_master.columns:
            df_alt_view["Kategori Dominan"] = df_master["Kategori Dominan"]
        if "Status Desa" in df_master.columns:
            df_alt_view["Status Desa"] = df_master["Status Desa"]
        if not col_map["kecamatan"]:
            df_alt_view = df_alt_view.drop(columns=["Kecamatan"])
        if not col_map["kabkota"]:
            df_alt_view = df_alt_view.drop(columns=["Kabupaten/Kota"])

        if q_alt:
            mask_q = (
                df_alt_view["Kode"].astype(str).str.contains(q_alt, case=False, na=False)
                | df_alt_view["Alternatif"].astype(str).str.contains(q_alt, case=False, na=False)
            )
            if "Kabupaten/Kota" in df_alt_view.columns:
                mask_q = mask_q | df_alt_view["Kabupaten/Kota"].astype(str).str.contains(q_alt, case=False, na=False)
            if "Kecamatan" in df_alt_view.columns:
                mask_q = mask_q | df_alt_view["Kecamatan"].astype(str).str.contains(q_alt, case=False, na=False)
            df_alt_view = df_alt_view[mask_q]
        if f_kab != "Semua Kabupaten/Kota" and "Kabupaten/Kota" in df_alt_view.columns:
            df_alt_view = df_alt_view[df_alt_view["Kabupaten/Kota"] == f_kab]

        st.dataframe(df_alt_view, width="stretch", hide_index=True, height=460)
        st.caption(f"Menampilkan **{len(df_alt_view)}** dari **{len(alt_meta)}** alternatif dataset.")

        if conv_notes:
            with st.expander("ℹ️ Log Konversi Otomatis Nilai Teks → Numerik"):
                for n in conv_notes:
                    st.markdown(f"- {n}")
        if missing_counts:
            st.warning(f"Nilai kosong / non-numerik diisi `0` pada: {missing_counts}")

    with dt_tab2:
        st.markdown("### ✏️ Edit, Tambah, atau Hapus Baris Alternatif")
        st.caption("Klik dua kali pada sel untuk mengedit, gunakan baris paling bawah untuk menambah alternatif baru, atau centang & hapus baris. Perubahan langsung memengaruhi perhitungan TOPSIS.")
        edited_rows = st.data_editor(
            df_work_raw,
            num_rows="dynamic",
            width="stretch",
            height=430,
            key="alt_row_editor",
        )
        b_col1, b_col2 = st.columns([1, 3])
        with b_col1:
            if st.button("💾 Simpan Editan Alternatif"):
                st.session_state["edited_df_override"] = edited_rows.reset_index(drop=True)
                st.success("Perubahan dataset alternatif berhasil disimpan!")
                st.rerun()
        with b_col2:
            if st.button("↩️ Kembalikan ke Data Asli File"):
                st.session_state["edited_df_override"] = None
                st.rerun()

    with dt_tab3:
        st.markdown("### 🧩 Mapping Kolom Identitas Alternatif")
        opt_none = ["(Tidak Ada)"] + all_cols_now
        mc1, mc2, mc3, mc4 = st.columns(4)
        with mc1:
            cur_k = col_map["kode"] if col_map["kode"] in all_cols_now else "(Tidak Ada)"
            sel_k = st.selectbox("Kolom Kode Alternatif", opt_none, index=opt_none.index(cur_k))
        with mc2:
            cur_n = col_map["nama"] if col_map["nama"] in all_cols_now else all_cols_now[0]
            sel_n = st.selectbox("Kolom Nama Alternatif", all_cols_now, index=all_cols_now.index(cur_n))
        with mc3:
            cur_kab = col_map["kabkota"] if col_map["kabkota"] in all_cols_now else "(Tidak Ada)"
            sel_kab = st.selectbox("Kolom Kabupaten/Kota (Peta)", opt_none, index=opt_none.index(cur_kab))
        with mc4:
            cur_kec = col_map["kecamatan"] if col_map["kecamatan"] in all_cols_now else "(Tidak Ada)"
            sel_kec = st.selectbox("Kolom Kecamatan (Opsional)", opt_none, index=opt_none.index(cur_kec))

        if st.button("💾 Simpan Mapping Identitas"):
            st.session_state["col_mapping"] = {
                "kode": None if sel_k == "(Tidak Ada)" else sel_k,
                "nama": sel_n,
                "kabkota": None if sel_kab == "(Tidak Ada)" else sel_kab,
                "kecamatan": None if sel_kec == "(Tidak Ada)" else sel_kec,
            }
            st.success("Mapping kolom identitas berhasil diperbarui!")
            st.rerun()

        st.divider()
        st.markdown("### 📊 Statistik Deskriptif Kriteria Aktif")
        desc = X_df.describe().T[["count", "mean", "std", "min", "50%", "max"]]
        desc.columns = ["Jumlah", "Rata-rata", "Std Dev", "Min", "Median", "Max"]
        desc.insert(0, "Nama Kriteria", crit_names)
        desc.insert(1, "Atribut", crit_attrs)
        st.dataframe(desc.round(4), width="stretch")


# ==============================================================================
# HALAMAN 3: KRITERIA (EDIT METHOD, BOBOT, ATRIBUT)
# ==============================================================================
elif selected_page == "Kriteria":
    st.title("⚙️ Pengaturan Kriteria, Metode, Bobot & Atribut")
    st.caption("Edit seluruh parameter pengambilan keputusan secara dinamis. Semua perubahan langsung memperbarui halaman Method, Results, Visualisasi, dan Export Result.")

    mcol1, mcol2, mcol3 = st.columns([1.2, 1.4, 1])
    with mcol1:
        sel_spk = st.selectbox(
            "🧠 Metode SPK Utama",
            ["TOPSIS", "SAW", "WP"],
            index=["TOPSIS", "SAW", "WP"].index(st.session_state["spk_method"]),
            help="TOPSIS adalah metode utama laporan. SAW & WP disediakan sebagai metode alternatif/pembanding.",
        )
    with mcol2:
        w_opts = ["Manual", "Equal Weight", "ROC (Rank Order Centroid)", "Entropy (Objektif)"]
        sel_wm = st.selectbox(
            "⚖️ Metode Pembobotan Kriteria",
            w_opts,
            index=w_opts.index(st.session_state["weight_method"]),
            help="Manual: isi persen bobot sendiri | Equal: rata | ROC: berdasarkan urutan prioritas | Entropy: objektif dari variasi data.",
        )
    with mcol3:
        st.write("")
        st.write("")
        st.caption(f"Kriteria aktif saat ini: **{len(crit_active)}**")

    if sel_spk != st.session_state["spk_method"] or sel_wm != st.session_state["weight_method"]:
        st.session_state["spk_method"] = sel_spk
        st.session_state["weight_method"] = sel_wm
        st.rerun()

    st.info(f"ℹ️ **Info Pembobotan ({sel_wm}):** {weight_info_text}")

    st.markdown("### 📝 Tabel Editor Kriteria")
    st.caption(
        "Ubah kolom **Atribut** (`Benefit` = semakin besar semakin baik; `Cost` = semakin kecil semakin baik), "
        "**Bobot** (untuk metode Manual), **Prioritas Rank** (untuk metode ROC), atau tambah/hapus baris kriteria."
    )

    editor_input = st.session_state["criteria_df"].copy()
    edited_crit = st.data_editor(
        editor_input,
        num_rows="dynamic",
        width="stretch",
        hide_index=True,
        key="criteria_editor_table",
        column_config={
            "Aktif": st.column_config.CheckboxColumn("Aktif", default=True),
            "Kode": st.column_config.TextColumn("Kode", help="Contoh: C1, C2, C3"),
            "Nama Kriteria": st.column_config.TextColumn("Nama Kriteria"),
            "Kolom Dataset": st.column_config.SelectboxColumn(
                "Kolom Dataset",
                options=all_cols_now,
                required=True,
            ),
            "Atribut": st.column_config.SelectboxColumn(
                "Atribut",
                options=["Benefit", "Cost"],
                required=True,
            ),
            "Bobot": st.column_config.NumberColumn(
                "Bobot Manual (%)",
                min_value=0.0,
                max_value=1000.0,
                step=1.0,
                format="%.2f",
            ),
            "Prioritas Rank": st.column_config.NumberColumn(
                "Rank ROC",
                min_value=1,
                max_value=50,
                step=1,
                help="1 = Paling Penting (dipakai saat memilih metode pembobotan ROC)",
            ),
        },
    )

    bt1, bt2, bt3 = st.columns([1.2, 1.3, 1.5])
    with bt1:
        if st.button("💾 Terapkan Perubahan Kriteria", type="primary"):
            cleaned = edited_crit.dropna(subset=["Kolom Dataset"]).copy()
            cleaned["Aktif"] = cleaned["Aktif"].fillna(True).astype(bool)
            cleaned["Atribut"] = cleaned["Atribut"].fillna("Benefit")
            cleaned["Bobot"] = pd.to_numeric(cleaned["Bobot"], errors="coerce").fillna(0.0)
            cleaned["Prioritas Rank"] = pd.to_numeric(cleaned["Prioritas Rank"], errors="coerce").fillna(1).astype(int)
            for i in cleaned.index:
                if not str(cleaned.at[i, "Kode"]).strip():
                    cleaned.at[i, "Kode"] = f"C{i+1}"
                if not str(cleaned.at[i, "Nama Kriteria"]).strip():
                    cleaned.at[i, "Nama Kriteria"] = str(cleaned.at[i, "Kolom Dataset"])
            if not cleaned["Aktif"].any():
                st.error("Minimal harus ada 1 kriteria yang aktif!")
            else:
                st.session_state["criteria_df"] = cleaned.reset_index(drop=True)
                st.success("Konfigurasi kriteria, bobot, dan atribut berhasil diterapkan!")
                st.rerun()
    with bt2:
        if st.button("🔄 Reset ke Default Laporan"):
            st.session_state["criteria_df"] = build_default_criteria_df(df_work_raw)
            st.session_state["spk_method"] = "TOPSIS"
            st.session_state["weight_method"] = "Manual"
            st.rerun()
    with bt3:
        if st.button("⚡ Deteksi Semua Kolom Numerik"):
            exclude_tokens = {"kode", "id", "no", "nomor", "nama", "desa", "kelurahan", "kecamatan", "kabupaten", "kota", "wilayah", "provinsi", "alternatif", "alamat"}
            num_cols = []
            for c in all_cols_now:
                toks = set(re.split(r"[^a-z0-9]+", c.lower()))
                if toks & exclude_tokens:
                    continue
                s, _ = convert_series_to_numeric(df_valid[c])
                if s.notna().sum() >= max(1, int(0.5 * len(df_valid))):
                    num_cols.append(c)
            if num_cols:
                eq_w = round(100.0 / len(num_cols), 2)
                st.session_state["criteria_df"] = pd.DataFrame(
                    [
                        {"Aktif": True, "Kode": f"C{i}", "Nama Kriteria": c, "Kolom Dataset": c, "Atribut": "Benefit", "Bobot": eq_w, "Prioritas Rank": i}
                        for i, c in enumerate(num_cols, start=1)
                    ]
                )
                st.rerun()
            else:
                st.warning("Tidak ditemukan kolom numerik tambahan.")

    st.divider()
    st.markdown("### 📊 Ringkasan Bobot Aktif yang Digunakan dalam Perhitungan")
    g1, g2 = st.columns([1.2, 1])
    with g1:
        st.dataframe(crit_summary_df, width="stretch", hide_index=True)
    with g2:
        fig_w = px.pie(
            crit_summary_df,
            names="Kode",
            values="Bobot (%)",
            hole=0.48,
            hover_data=["Nama Kriteria", "Atribut"],
            title=f"Distribusi Bobot ({weight_method})",
            color_discrete_sequence=px.colors.qualitative.Set2,
        )
        fig_w.update_traces(textinfo="label+percent")
        fig_w.update_layout(paper_bgcolor="rgba(0,0,0,0)", height=320, margin=dict(l=10, r=10, t=45, b=10))
        st.plotly_chart(fig_w, width="stretch")


# ==============================================================================
# HALAMAN 4: METHOD (SETIAP TAHAPAN TOPSIS LENGKAP + PEMBANDING SAW/WP)
# ==============================================================================
elif selected_page == "Method":
    st.title("📐 Tahapan Perhitungan Metode TOPSIS & Pembanding")
    st.caption(
        f"Menampilkan seluruh tahapan matematis **TOPSIS** secara transparan berdasarkan **{len(df_hasil)} alternatif**, "
        f"**{len(crit_active)} kriteria aktif**, bobot **{weight_method}**, dan atribut yang telah diatur."
    )

    m_tab1, m_tab2, m_tab3 = st.tabs([
        "🔄 Setiap Tahapan TOPSIS (Lengkap)",
        "🧮 Simulasi Hitung Manual per Alternatif",
        "⚖️ Tahapan SAW & WP (Pembanding)",
    ])

    with m_tab1:
        # ---- TAHAP 0: ALTERNATIF, KRITERIA, ATRIBUT, BOBOT ----
        render_step_header(
            "Tahap 0 • Parameter Model",
            "Alternatif Dataset, Kriteria, Atribut & Bobot Ternormalisasi",
            f"Menentukan himpunan alternatif ({alt_meta['Kode'].iloc[0]}–{alt_meta['Kode'].iloc[-1]}, total {len(alt_meta)} data), kriteria (C1–C{len(crit_codes)}), jenis atribut (Benefit/Cost), dan bobot ternormalisasi (∑wⱼ = 1).",
        )
        st.dataframe(crit_summary_df, width="stretch", hide_index=True)

        # ---- TAHAP 1: MATRIKS KEPUTUSAN (X) ----
        render_step_header(
            "Tahap 1 • Decision Matrix",
            "Matriks Keputusan Awal (X)",
            "Menyusun nilai mentah (setelah konversi numerik bila diperlukan) untuk setiap alternatif terhadap setiap kriteria.",
        )
        st.latex(r"X = \begin{bmatrix} x_{11} & x_{12} & \cdots & x_{1n} \\ x_{21} & x_{22} & \cdots & x_{2n} \\ \vdots & \vdots & \ddots & \vdots \\ x_{m1} & x_{m2} & \cdots & x_{mn} \end{bmatrix}")
        df_X_show = pd.concat([alt_meta[["Kode", "Alternatif", "Wilayah"]], X_df], axis=1)
        st.dataframe(df_X_show, width="stretch", hide_index=True, height=340)

        # ---- TAHAP 2: PEMBAGI & MATRIKS NORMALISASI (R) ----
        render_step_header(
            "Tahap 2 • Normalisasi Euclidean",
            "Nilai Pembagi Normalisasi & Matriks Normalisasi (R)",
            "Menyamakan skala antar kriteria menggunakan normalisasi vektor Euclidean agar seluruh kriteria dapat dibandingkan secara adil.",
        )
        st.latex(r"r_{ij} = \frac{x_{ij}}{\sqrt{\sum_{i=1}^{m} x_{ij}^2}}")
        df_div = pd.DataFrame(
            {
                "Kriteria": crit_codes,
                "Nama Kriteria": crit_names,
                "∑ xᵢⱼ² (Jumlah Kuadrat)": np.round((X_mat ** 2).sum(axis=0), 4),
                "Pembagi √(∑ xᵢⱼ²)": np.round(topsis_res["pembagi"], 6),
            }
        )
        st.markdown("**Tabel Nilai Pembagi per Kriteria:**")
        st.dataframe(df_div, width="stretch", hide_index=True)

        df_R_show = pd.concat(
            [alt_meta[["Kode", "Alternatif", "Wilayah"]], pd.DataFrame(np.round(topsis_res["R"], 6), columns=[f"R_{c}" for c in crit_codes])],
            axis=1,
        )
        st.markdown("**Matriks Normalisasi (R):**")
        st.dataframe(df_R_show, width="stretch", hide_index=True, height=340)

        # ---- TAHAP 3: MATRIKS NORMALISASI TERBOBOT (Y) ----
        render_step_header(
            "Tahap 3 • Weighted Normalized Matrix",
            "Matriks Normalisasi Terbobot (Y)",
            "Mengalikan setiap elemen matriks normalisasi (rᵢⱼ) dengan bobot ternormalisasi masing-masing kriteria (wⱼ).",
        )
        st.latex(r"y_{ij} = w_j \cdot r_{ij}")
        df_Y_show = pd.concat(
            [alt_meta[["Kode", "Alternatif", "Wilayah"]], pd.DataFrame(np.round(topsis_res["Y"], 6), columns=[f"Y_{c}" for c in crit_codes])],
            axis=1,
        )
        st.dataframe(df_Y_show, width="stretch", hide_index=True, height=340)

        # ---- TAHAP 4: SOLUSI IDEAL POSITIF (A+) & NEGATIF (A-) ----
        render_step_header(
            "Tahap 4 • Ideal Solutions",
            "Solusi Ideal Positif (A⁺) dan Solusi Ideal Negatif (A⁻)",
            "Untuk kriteria Benefit: A⁺ = nilai maksimum & A⁻ = nilai minimum. Untuk kriteria Cost: A⁺ = nilai minimum & A⁻ = nilai maksimum.",
        )
        st.latex(r"A^+ = (y_1^+, y_2^+, \dots, y_n^+), \quad A^- = (y_1^-, y_2^-, \dots, y_n^-)")
        df_ideal_show = pd.DataFrame(
            {
                "Kriteria": crit_codes,
                "Nama Kriteria": crit_names,
                "Atribut": crit_attrs,
                "Aturan A⁺": ["MAX" if a == "Benefit" else "MIN" for a in crit_attrs],
                "A⁺ (Ideal Positif)": np.round(topsis_res["A_pos"], 6),
                "Aturan A⁻": ["MIN" if a == "Benefit" else "MAX" for a in crit_attrs],
                "A⁻ (Ideal Negatif)": np.round(topsis_res["A_neg"], 6),
            }
        )
        st.dataframe(df_ideal_show, width="stretch", hide_index=True)

        # ---- TAHAP 5: JARAK SOLUSI IDEAL (D+ & D-) ----
        render_step_header(
            "Tahap 5 • Separation Measures",
            "Jarak Solusi Ideal Positif (Dᵢ⁺) dan Negatif (Dᵢ⁻)",
            "Menghitung jarak Euclidean setiap alternatif terhadap titik ideal positif (A⁺) dan titik ideal negatif (A⁻).",
        )
        st.latex(r"D_i^+ = \sqrt{\sum_{j=1}^{n} (y_{ij} - A_j^+)^2}, \qquad D_i^- = \sqrt{\sum_{j=1}^{n} (y_{ij} - A_j^-)^2}")
        df_dist_show = df_master[["Kode", "Alternatif", "Wilayah", "D+ (Ideal Positif)", "D- (Ideal Negatif)"]].copy()
        st.dataframe(df_dist_show, width="stretch", hide_index=True, height=340)

        # ---- TAHAP 6: NILAI PREFERENSI (Vi) & PERINGKAT ----
        render_step_header(
            "Tahap 6 • Preference Score & Ranking",
            "Nilai Preferensi Akhir (Vᵢ) dan Pemeringkatan",
            "Menghitung kedekatan relatif terhadap solusi ideal positif. Semakin mendekati 1, semakin baik kualitas alternatif.",
        )
        st.latex(r"V_i = \frac{D_i^-}{D_i^+ + D_i^-}, \qquad 0 \le V_i \le 1")
        df_v_show = df_master.sort_values(by=["Skor TOPSIS (Vi)", "D+ (Ideal Positif)"], ascending=[False, True]).copy()
        df_v_show["_orig_idx"] = df_v_show.index
        df_v_show = df_v_show.reset_index(drop=True)
        df_v_show["Rank TOPSIS"] = df_v_show.index + 1
        st.dataframe(
            df_v_show[["Rank TOPSIS", "Kode", "Alternatif", "Wilayah", "D+ (Ideal Positif)", "D- (Ideal Negatif)", "Skor TOPSIS (Vi)"]],
            width="stretch",
            hide_index=True,
            height=380,
            column_config={
                "Skor TOPSIS (Vi)": st.column_config.ProgressColumn("Nilai Preferensi (Vᵢ)", format="%.6f", min_value=0.0, max_value=1.0)
            },
        )

    with m_tab2:
        st.markdown("### 🧮 Audit & Simulasi Hitung Manual Langkah-demi-Langkah")
        st.caption("Pilih salah satu alternatif untuk melihat substitusi angka nyata di setiap tahapan TOPSIS (berguna untuk verifikasi laporan & tanya-jawab dosen).")

        label_list = [f"#{int(r['Rank TOPSIS'])} — {r['Kode']} | {r['Alternatif']} ({r['Wilayah']})" for _, r in df_v_show.iterrows()]
        selected_lbl = st.selectbox("Pilih Alternatif:", label_list, index=0)
        sel_pos = label_list.index(selected_lbl)
        sel_kode = df_v_show.iloc[sel_pos]["Kode"]
        sel_nama = df_v_show.iloc[sel_pos]["Alternatif"]

        # Temukan indeks asli di array perhitungan
        orig_idx = int(df_v_show.iloc[sel_pos]["_orig_idx"])

        rows_manual = []
        sq_pos_sum = 0.0
        sq_neg_sum = 0.0
        for j in range(len(crit_codes)):
            xij = float(topsis_res["X"][orig_idx, j])
            divj = float(topsis_res["pembagi"][j])
            rij = float(topsis_res["R"][orig_idx, j])
            wj = float(norm_weights[j])
            yij = float(topsis_res["Y"][orig_idx, j])
            ap = float(topsis_res["A_pos"][j])
            an = float(topsis_res["A_neg"][j])
            sp = (yij - ap) ** 2
            sn = (yij - an) ** 2
            sq_pos_sum += sp
            sq_neg_sum += sn
            rows_manual.append(
                {
                    "Kriteria": f"{crit_codes[j]} ({crit_names[j]})",
                    "Atribut": crit_attrs[j],
                    "xᵢⱼ": round(xij, 4),
                    "Pembagi": round(divj, 6),
                    "rᵢⱼ = x/pembagi": round(rij, 6),
                    "wⱼ": round(wj, 4),
                    "yᵢⱼ = w·r": round(yij, 6),
                    "Aⱼ⁺": round(ap, 6),
                    "Aⱼ⁻": round(an, 6),
                    "(yᵢⱼ - Aⱼ⁺)²": round(sp, 8),
                    "(yᵢⱼ - Aⱼ⁻)²": round(sn, 8),
                }
            )
        st.dataframe(pd.DataFrame(rows_manual), width="stretch", hide_index=True)

        dp = float(topsis_res["D_pos"][orig_idx])
        dn = float(topsis_res["D_neg"][orig_idx])
        vi = float(topsis_res["V"][orig_idx])

        st.markdown("**Substitusi Akhir Jarak & Preferensi:**")
        st.latex(rf"D^+ = \sqrt{{{sq_pos_sum:.8f}}} = {dp:.6f}")
        st.latex(rf"D^- = \sqrt{{{sq_neg_sum:.8f}}} = {dn:.6f}")
        st.latex(rf"V_i = \frac{{{dn:.6f}}}{{{dp:.6f} + {dn:.6f}}} = \mathbf{{{vi:.6f}}}")

    with m_tab3:
        st.markdown("### ⚖️ Perhitungan Metode Pembanding: SAW & Weighted Product (WP)")
        st.caption("Kedua metode ini dihitung otomatis menggunakan matriks keputusan (X), atribut, dan bobot yang sama agar Anda dapat membandingkan konsistensi pemeringkatan.")

        st.markdown("#### 1. Simple Additive Weighting (SAW)")
        st.latex(r"r_{ij} = \begin{cases} x_{ij} / \max_i(x_{ij}), & \text{Benefit} \\ \min_i(x_{ij}) / x_{ij}, & \text{Cost} \end{cases}, \qquad V_i = \sum_{j=1}^{n} w_j r_{ij}")
        if saw_res["note"]:
            st.warning(saw_res["note"])
        df_saw_m = pd.concat(
            [alt_meta[["Kode", "Alternatif"]], pd.DataFrame(np.round(saw_res["R"], 4), columns=[f"R_{c}" for c in crit_codes])],
            axis=1,
        )
        df_saw_m["Skor SAW"] = np.round(saw_res["V"], 6)
        df_saw_m["Rank SAW"] = saw_res["ranks"]
        st.dataframe(df_saw_m.sort_values(by="Skor SAW", ascending=False).head(30), width="stretch", hide_index=True)

        st.markdown("#### 2. Weighted Product (WP)")
        st.latex(r"S_i = \prod_{j=1}^{n} x_{ij}^{w_j} \quad (+w_j \text{ Benefit},\ -w_j \text{ Cost}), \qquad V_i = \frac{S_i}{\sum_{k=1}^{m} S_k}")
        if wp_res["note"]:
            st.warning(wp_res["note"])
        df_wp_m = alt_meta[["Kode", "Alternatif"]].copy()
        df_wp_m["Vektor Sᵢ"] = np.round(wp_res["S"], 6)
        df_wp_m["Vektor Vᵢ (Skor WP)"] = np.round(wp_res["V"], 6)
        df_wp_m["Rank WP"] = wp_res["ranks"]
        st.dataframe(df_wp_m.sort_values(by="Vektor Vᵢ (Skor WP)", ascending=False).head(30), width="stretch", hide_index=True)


# ==============================================================================
# HALAMAN 5: LEARNING CENTER
# ==============================================================================
elif selected_page == "Learning Center":
    st.title("📚 Learning Center — Pusat Edukasi SPK & TOPSIS")
    st.caption("Materi ringkas, kalkulator konsep interaktif, dan persiapan tanya-jawab presentasi/sidang UAS.")

    lc1, lc2, lc3, lc4 = st.tabs([
        "🧠 Konsep Dasar SPK",
        "📐 Perbandingan Metode",
        "🧪 Mini-Simulasi Interaktif",
        "🎤 Tanya-Jawab Sidang UAS",
    ])

    with lc1:
        st.markdown("### Apa itu Sistem Pendukung Keputusan (SPK)?")
        st.write(
            "SPK adalah sistem berbasis komputer yang membantu pengambil keputusan mengevaluasi berbagai alternatif "
            "berdasarkan banyak kriteria (Multi-Attribute Decision Making / MADM) secara objektif, terukur, dan transparan."
        )
        col_a, col_b = st.columns(2)
        with col_a:
            st.success(
                "**Atribut Benefit (Keuntungan)**\n\n"
                "Semakin **besar** nilainya, semakin **baik**.\n"
                "- Contoh: Ragam Wisata Alam, Wisata Buatan, Wisata Budaya, Status Desa Wisata.\n"
                "- Pada TOPSIS: $A_j^+ = \\max(y_{ij})$, $A_j^- = \\min(y_{ij})$."
            )
        with col_b:
            st.warning(
                "**Atribut Cost (Biaya)**\n\n"
                "Semakin **kecil** nilainya, semakin **baik**.\n"
                "- Contoh: Jarak tempuh, biaya pengembangan, tingkat kerusakan lingkungan.\n"
                "- Pada TOPSIS: $A_j^+ = \\min(y_{ij})$, $A_j^- = \\max(y_{ij})$."
            )

        st.markdown("### Metode Pembobotan Kriteria")
        st.markdown(
            """
            - **Manual (Direct Weighting):** Pengambil keputusan menetapkan persentase bobot sesuai prioritas kebijakan atau kajian pustaka.
            - **Equal Weight:** Seluruh kriteria dianggap sama penting ($w_j = 1/n$).
            - **ROC (Rank Order Centroid):** Pengguna hanya mengurutkan prioritas kriteria dari 1 (terpenting) hingga $n$, lalu rumus menghitung bobot matematis secara otomatis.
            - **Entropy (Objektif):** Bobot ditentukan otomatis dari tingkat variasi data di dataset — semakin beragam nilainya, semakin tinggi bobotnya.
            """
        )

    with lc2:
        st.markdown("### Perbandingan Karakteristik TOPSIS vs SAW vs WP")
        df_edu = pd.DataFrame(
            {
                "Aspek": ["Prinsip Utama", "Normalisasi", "Penanganan Kriteria Benefit & Cost", "Skor Akhir", "Kelebihan", "Kekurangan"],
                "TOPSIS": [
                    "Jarak terdekat ke solusi ideal positif & terjauh dari negatif",
                    "Vektor Euclidean rᵢⱼ = xᵢⱼ / √∑x²",
                    "Otomatis menentukan A⁺ dan A⁻ berbeda untuk Benefit & Cost",
                    "Vᵢ ∈ [0, 1] (tidak selalu berjumlah 1)",
                    "Konsep intuitif, komprehensif, membedakan alternatif dengan baik",
                    "Sensitif terhadap outlier ekstrem pada nilai max/min",
                ],
                "SAW": [
                    "Penjumlahan terbobot sederhana",
                    "Linear rᵢⱼ = x/max (Benefit) atau min/x (Cost)",
                    "Rasio linear min/max (perlu hindari 0 pada Cost)",
                    "Vᵢ ∈ [0, 1]",
                    "Paling sederhana dan mudah dijelaskan manual",
                    "Tidak mengukur jarak ke kondisi terburuk",
                ],
                "WP": [
                    "Perkalian berpangkat bobot",
                    "Tidak perlu normalisasi awal terpisah",
                    "Pangkat +wⱼ (Benefit) dan -wⱼ (Cost)",
                    "Vᵢ ∈ [0, 1] dengan ∑Vᵢ = 1",
                    "Cepat dan langsung menangani perbedaan satuan",
                    "Tidak mendukung nilai nol pada data asli tanpa pergeseran (+1)",
                ],
            }
        )
        st.dataframe(df_edu, width="stretch", hide_index=True)

    with lc3:
        st.markdown("### 🧪 Mini-Simulasi TOPSIS (3 Desa × 3 Kriteria)")
        st.caption("Ubah angka pada tabel kecil di bawah ini untuk langsung melihat bagaimana perubahan skor & bobot memengaruhi hasil TOPSIS.")
        mini_df = pd.DataFrame(
            {
                "Desa": ["Desa A", "Desa B", "Desa C"],
                "Alam (Benefit)": [5.0, 3.0, 4.0],
                "Budaya (Benefit)": [3.0, 5.0, 4.0],
                "Jarak/Biaya (Cost)": [2.0, 4.0, 1.0],
            }
        )
        mini_edit = st.data_editor(mini_df, width="stretch", hide_index=True, key="mini_sim")
        mw1, mw2, mw3 = st.columns(3)
        b1 = mw1.slider("Bobot Alam", 0, 100, 40, key="mb1")
        b2 = mw2.slider("Bobot Budaya", 0, 100, 30, key="mb2")
        b3 = mw3.slider("Bobot Jarak (Cost)", 0, 100, 30, key="mb3")
        tot_b = max(1, b1 + b2 + b3)
        X_mini = mini_edit[["Alam (Benefit)", "Budaya (Benefit)", "Jarak/Biaya (Cost)"]].fillna(0).to_numpy(dtype=float)
        res_mini = run_topsis(X_mini, np.array([b1, b2, b3]) / tot_b, ["Benefit", "Benefit", "Cost"])
        out_mini = mini_edit.copy()
        out_mini["D+"] = np.round(res_mini["D_pos"], 4)
        out_mini["D-"] = np.round(res_mini["D_neg"], 4)
        out_mini["Vi"] = np.round(res_mini["V"], 4)
        out_mini["Rank"] = res_mini["ranks"]
        st.dataframe(out_mini.sort_values(by="Rank"), width="stretch", hide_index=True)

    with lc4:
        st.markdown("### 🎤 Prediksi Pertanyaan Dosen & Panduan Jawaban")
        faqs = [
            (
                "1. Mengapa memilih metode TOPSIS dibanding SAW atau AHP?",
                "TOPSIS mempertimbangkan dua titik acuan sekaligus: jarak terdekat ke solusi ideal positif (A⁺) dan jarak terjauh ke solusi ideal negatif (A⁻). Hal ini cocok untuk memeringkat 498 desa wisata agar rekomendasi desa unggulan benar-benar seimbang di semua kriteria, bukan hanya tinggi di satu aspek. Selain itu, halaman Method juga membandingkan hasil TOPSIS dengan SAW dan WP sebagai validasi konsistensi.",
            ),
            (
                "2. Apa dasar pembobotan Alam 35%, Budaya 25%, Buatan 20%, Status 20%?",
                "Potensi alam menjadi daya tarik utama wisata desa (35%), diikuti keunikan budaya & tradisi lokal (25%). Wisata buatan (20%) dan tingkat kelembagaan/status desa wisata (20%) melengkapi kesiapan destinasi. Pada aplikasi ini bobot tetap bisa disimulasikan secara dinamis melalui halaman Kriteria (Manual, Equal, ROC, maupun Entropy).",
            ),
            (
                "3. Apa artinya jika sebuah desa mendapat nilai preferensi Vi = 1,0000?",
                "Nilai Vi = 1,0000 (seperti Mekarharja pada bobot default) berarti alternatif tersebut mencapai nilai maksimum pada seluruh kriteria benefit secara bersamaan (D⁺ = 0,0000), sehingga menempati tepat pada titik Solusi Ideal Positif (A⁺) relatif terhadap seluruh dataset.",
            ),
            (
                "4. Bagaimana aplikasi memastikan perhitungan ini akurat dan bukan sekadar tampilan?",
                "Seluruh tahapan matematis (Matriks X, Pembagi Euclidean, Matriks R, Matriks Y, A⁺/A⁻, D⁺/D⁻, dan Vᵢ) dihitung langsung menggunakan NumPy dan ditampilkan secara terbuka pada halaman Method, lengkap dengan tab Simulasi Hitung Manual per alternatif.",
            ),
        ]
        for q, a in faqs:
            with st.expander(q):
                st.write(a)


# ==============================================================================
# HALAMAN 6: RESULTS (PERINGKAT LENGKAP, TOP/BOTTOM & PERBANDINGAN METODE)
# ==============================================================================
elif selected_page == "Results":
    st.title(f"🏆 Hasil Pemeringkatan ({spk_method})")
    st.caption(f"Hasil akhir perangkingan seluruh **{len(df_hasil)} alternatif** dengan bobot **{weight_method}**.")

    r_tab1, r_tab2 = st.tabs(["📋 Tabel Peringkat & Top/Bottom 5", "⚖️ Perbandingan TOPSIS vs SAW vs WP"])

    with r_tab1:
        # Podium Top 3
        pcols = st.columns(3)
        medals = [("🥇 PERINGKAT #1", "podium-1", "#f59e0b"), ("🥈 PERINGKAT #2", "podium-2", "#94a3b8"), ("🥉 PERINGKAT #3", "podium-3", "#d97706")]
        for i in range(min(3, len(df_hasil))):
            r = df_hasil.iloc[i]
            lbl, cls, clr = medals[i]
            with pcols[i]:
                st.markdown(
                    f"""
                    <div class="podium-card {cls}">
                        <div class="podium-rank" style="color:{clr};">{lbl} • {r['Kode']}</div>
                        <div class="podium-name">{r['Alternatif']}</div>
                        <div class="podium-wilayah">📍 {r['Wilayah']}</div>
                        <div class="podium-score">Skor {spk_method} = {r['Skor Akhir']:.4f}</div>
                        <div class="podium-dist">D⁺ = {r['D+ (Ideal Positif)']:.4f} &nbsp;|&nbsp; D⁻ = {r['D- (Ideal Negatif)']:.4f}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        # Top 5 & Bottom 5
        tb1, tb2 = st.columns(2)
        with tb1:
            st.markdown("#### 🔝 Top 5 Alternatif Terbaik")
            st.dataframe(
                df_hasil.head(5)[["Peringkat", "Kode", "Alternatif", "Wilayah", "Skor Akhir"]],
                width="stretch",
                hide_index=True,
            )
        with tb2:
            st.markdown("#### 🔻 Bottom 5 Alternatif Terendah")
            st.dataframe(
                df_hasil.tail(5)[["Peringkat", "Kode", "Alternatif", "Wilayah", "Skor Akhir"]],
                width="stretch",
                hide_index=True,
            )

        st.divider()
        st.markdown(f"### 📋 Tabel Peringkat Lengkap ({len(df_hasil)} Alternatif)")
        f1, f2, f3, f4 = st.columns([1.4, 1, 1, 1])
        with f1:
            sq = st.text_input("🔍 Cari Kode / Nama:", placeholder="Contoh: A496 atau Mekarharja", key="res_search")
        with f2:
            w_opts = ["Semua Wilayah"] + sorted(df_hasil["Wilayah"].astype(str).unique().tolist())
            sw = st.selectbox("📍 Filter Wilayah:", w_opts, key="res_wil")
        with f3:
            if "Kategori Dominan" in df_hasil.columns:
                k_opts = ["Semua Kategori"] + sorted(df_hasil["Kategori Dominan"].unique().tolist())
                sk = st.selectbox("🗂️ Kategori Dominan:", k_opts, key="res_kat")
            else:
                sk = "Semua Kategori"
        with f4:
            if "Status Desa" in df_hasil.columns:
                s_opts = ["Semua Status"] + [s for s in ["Mandiri", "Maju", "Berkembang", "Rintisan"] if s in df_hasil["Status Desa"].values]
                ss = st.selectbox("🏅 Status Desa:", s_opts, key="res_stat")
            else:
                ss = "Semua Status"

        df_show = df_hasil.copy()
        if sq:
            df_show = df_show[
                df_show["Kode"].astype(str).str.contains(sq, case=False, na=False)
                | df_show["Alternatif"].astype(str).str.contains(sq, case=False, na=False)
            ]
        if sw != "Semua Wilayah":
            df_show = df_show[df_show["Wilayah"].astype(str) == sw]
        if sk != "Semua Kategori" and "Kategori Dominan" in df_show.columns:
            df_show = df_show[df_show["Kategori Dominan"] == sk]
        if ss != "Semua Status" and "Status Desa" in df_show.columns:
            df_show = df_show[df_show["Status Desa"] == ss]

        cols_res = ["Peringkat", "Kode", "Alternatif", "Wilayah"]
        if "Kategori Dominan" in df_show.columns:
            cols_res.append("Kategori Dominan")
        if "Status Desa" in df_show.columns:
            cols_res.append("Status Desa")
        cols_res += crit_codes
        if spk_method == "TOPSIS":
            cols_res += ["D+ (Ideal Positif)", "D- (Ideal Negatif)"]
        cols_res += ["Skor Akhir"]

        max_bar = 1.0 if spk_method in ("TOPSIS", "SAW") else float(max(0.01, df_hasil["Skor Akhir"].max() * 1.05))
        st.dataframe(
            df_show[cols_res],
            width="stretch",
            hide_index=True,
            height=460,
            column_config={
                "Peringkat": st.column_config.NumberColumn("🏆 Rank", format="%d"),
                "D+ (Ideal Positif)": st.column_config.NumberColumn("D⁺", format="%.4f"),
                "D- (Ideal Negatif)": st.column_config.NumberColumn("D⁻", format="%.4f"),
                "Skor Akhir": st.column_config.ProgressColumn(
                    f"Skor {spk_method}",
                    format="%.4f",
                    min_value=0.0,
                    max_value=max_bar,
                ),
            },
        )
        st.caption(f"Menampilkan **{len(df_show)}** dari **{len(df_hasil)}** alternatif.")

    with r_tab2:
        st.markdown("### ⚖️ Konsistensi Peringkat: TOPSIS vs SAW vs WP")
        sp_ts = spearman_corr_no_scipy(df_master["Rank TOPSIS"], df_master["Rank SAW"])
        sp_tw = spearman_corr_no_scipy(df_master["Rank TOPSIS"], df_master["Rank WP"])
        sp_sw = spearman_corr_no_scipy(df_master["Rank SAW"], df_master["Rank WP"])

        c_sp1, c_sp2, c_sp3 = st.columns(3)
        c_sp1.metric("Korelasi Spearman TOPSIS ↔ SAW", f"{sp_ts:.4f}")
        c_sp2.metric("Korelasi Spearman TOPSIS ↔ WP", f"{sp_tw:.4f}")
        c_sp3.metric("Korelasi Spearman SAW ↔ WP", f"{sp_sw:.4f}")

        df_cmp = df_hasil[
            ["Kode", "Alternatif", "Wilayah", "Rank TOPSIS", "Skor TOPSIS (Vi)", "Rank SAW", "Skor SAW", "Rank WP", "Skor WP"]
        ].copy()
        df_cmp["Selisih TOPSIS-SAW"] = (df_cmp["Rank TOPSIS"] - df_cmp["Rank SAW"]).abs()
        df_cmp["Selisih TOPSIS-WP"] = (df_cmp["Rank TOPSIS"] - df_cmp["Rank WP"]).abs()
        st.dataframe(df_cmp, width="stretch", hide_index=True, height=450)


# ==============================================================================
# HALAMAN 7: VISUALISASI (PETA JABAR, GRAFIK, RADAR, KUADRAN D+/D-, KATEGORI)
# ==============================================================================
elif selected_page == "Visualisasi":
    st.title("🗺️ Visualisasi Data & Peta Provinsi Jawa Barat")
    st.caption(f"Eksplorasi visual interaktif hasil perhitungan **{spk_method}** ({len(df_hasil)} alternatif).")

    # --- 1. PETA PROVINSI JAWA BARAT ---
    st.markdown("### 🗺️ Peta Sebaran & Skor SPK Provinsi Jawa Barat")
    if not df_peta.empty:
        mc1, mc2 = st.columns([1.2, 2])
        with mc1:
            metrik_peta = st.selectbox(
                "Indikator Warna & Ukuran Titik:",
                ["Rata-rata Skor", "Skor Tertinggi", "Jumlah Desa Wisata"],
            )
        with mc2:
            st.caption("Arahkan kursor ke titik Kabupaten/Kota untuk melihat skor rata-rata, skor tertinggi, jumlah desa, dan desa unggulan.")

        mp1, mp2 = st.columns([1.45, 1])
        with mp1:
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
                    "Rata-rata Skor": ":.4f",
                    "Skor Tertinggi": ":.4f",
                    "Desa Unggulan": True,
                },
                color_continuous_scale="YlGnBu",
                size_max=34,
                zoom=7.2,
                center={"lat": -6.95, "lon": 107.65},
                height=460,
            )
            if hasattr(px, "scatter_map"):
                fig_map = px.scatter_map(**map_kwargs, map_style="open-street-map")
            else:
                fig_map = px.scatter_mapbox(**map_kwargs, mapbox_style="open-street-map")
            fig_map.update_layout(margin=dict(l=0, r=0, t=0, b=0), coloraxis_colorbar=dict(title=metrik_peta))
            st.plotly_chart(fig_map, width="stretch")

        with mp2:
            st.markdown("**Peringkat Kabupaten/Kota**")
            max_wbar = 1.0 if spk_method in ("TOPSIS", "SAW") else float(max(0.01, df_peta["Rata-rata Skor"].max() * 1.05))
            st.dataframe(
                df_peta[["Rank Wilayah", "Kabupaten/Kota", "Jumlah Desa Wisata", "Rata-rata Skor", "Desa Unggulan"]],
                width="stretch",
                hide_index=True,
                height=430,
                column_config={
                    "Rank Wilayah": st.column_config.NumberColumn("Rank", format="%d"),
                    "Jumlah Desa Wisata": st.column_config.NumberColumn("Desa", format="%d"),
                    "Rata-rata Skor": st.column_config.ProgressColumn("Rata-rata", format="%.4f", min_value=0.0, max_value=max_wbar),
                },
            )
    else:
        st.info("Peta Jawa Barat otomatis aktif bila kolom **Kabupaten/Kota** pada halaman Dataset memuat nama Kabupaten/Kota di Provinsi Jawa Barat.")

    st.divider()

    # --- 2. BAR CHART TOP-N & RADAR CHART ---
    vc1, vc2 = st.columns([1.35, 1])
    with vc1:
        st.markdown(f"### 📈 Grafik Peringkat Top-N ({spk_method})")
        max_n_vis = len(df_hasil)
        top_n = st.slider("Jumlah Alternatif Ditampilkan:", 5 if max_n_vis >= 5 else 1, max_n_vis, min(15, max_n_vis)) if max_n_vis > 1 else 1
        df_top_vis = df_hasil.head(top_n).copy()
        df_top_vis["Label"] = df_top_vis["Kode"] + " - " + df_top_vis["Alternatif"]
        fig_bar = px.bar(
            df_top_vis,
            x="Skor Akhir",
            y="Label",
            color="Skor Akhir",
            color_continuous_scale="Tealgrn",
            orientation="h",
            text="Skor Akhir",
            hover_data=["Wilayah", "D+ (Ideal Positif)", "D- (Ideal Negatif)"],
        )
        fig_bar.update_traces(texttemplate="%{text:.4f}", textposition="outside")
        xmax = max(float(df_top_vis["Skor Akhir"].max()) * 1.18, 0.01)
        fig_bar.update_layout(
            yaxis=dict(autorange="reversed", title=""),
            xaxis=dict(title=f"Skor {spk_method}", range=[0, xmax]),
            coloraxis_showscale=False,
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            height=max(420, top_n * 25),
            margin=dict(l=10, r=25, t=20, b=20),
        )
        st.plotly_chart(fig_bar, width="stretch")

    with vc2:
        st.markdown("### 🕸️ Radar Profil Kriteria Alternatif")
        all_labels_radar = [f"#{int(r['Peringkat'])} {r['Kode']} - {r['Alternatif']}" for _, r in df_hasil.iterrows()]
        sel_radar = st.multiselect(
            "Pilih Alternatif (maks. 6):",
            options=all_labels_radar,
            default=all_labels_radar[: min(5, len(all_labels_radar))],
            max_selections=6,
        )
        if sel_radar and len(crit_codes) >= 3:
            fig_radar = go.Figure()
            palette = ["#10b981", "#3b82f6", "#f59e0b", "#ec4899", "#8b5cf6", "#06b6d4"]
            cats = [f"{c}: {n[:14]}" for c, n in zip(crit_codes, crit_names)]
            for idx_r, lbl in enumerate(sel_radar):
                pos = all_labels_radar.index(lbl)
                rr = df_hasil.iloc[pos]
                vals = [float(rr[c]) for c in crit_codes]
                fig_radar.add_trace(
                    go.Scatterpolar(
                        r=vals + [vals[0]],
                        theta=cats + [cats[0]],
                        fill="toself",
                        name=f"{rr['Kode']} {rr['Alternatif']}",
                        line=dict(color=palette[idx_r % len(palette)], width=2),
                        opacity=0.6,
                    )
                )
            fig_radar.update_layout(
                polar=dict(bgcolor="rgba(0,0,0,0)", radialaxis=dict(visible=True, gridcolor="rgba(148,163,184,0.25)")),
                paper_bgcolor="rgba(0,0,0,0)",
                legend=dict(orientation="h", yanchor="bottom", y=-0.30, xanchor="center", x=0.5),
                height=430,
                margin=dict(l=30, r=30, t=25, b=40),
            )
            st.plotly_chart(fig_radar, width="stretch")
        else:
            st.info("Pilih minimal 1 alternatif dan pastikan terdapat minimal 3 kriteria aktif untuk menampilkan Radar Chart.")

    st.divider()

    # --- 3. DISTRIBUSI SKOR & KUADRAN JARAK TOPSIS D+ VS D- ---
    vd1, vd2 = st.columns(2)
    with vd1:
        st.markdown("### 🎯 Peta Jarak Solusi Ideal (D⁺ vs D⁻)")
        st.caption("Alternatif terbaik berada di **kiri-atas** (D⁺ sekecil mungkin, D⁻ sebesar mungkin).")
        fig_sc = px.scatter(
            df_hasil,
            x="D+ (Ideal Positif)",
            y="D- (Ideal Negatif)",
            color="Skor TOPSIS (Vi)",
            color_continuous_scale="Viridis",
            hover_name="Alternatif",
            hover_data=["Kode", "Wilayah", "Rank TOPSIS", "Skor TOPSIS (Vi)"],
        )
        fig_sc.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", height=380)
        st.plotly_chart(fig_sc, width="stretch")

    with vd2:
        st.markdown(f"### 📊 Distribusi Skor Preferensi ({spk_method})")
        fig_hist = px.histogram(
            df_hasil,
            x="Skor Akhir",
            nbins=25,
            color_discrete_sequence=["#10b981"],
            title=f"Sebaran Frekuensi Skor {spk_method}",
        )
        fig_hist.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", height=380, xaxis_title=f"Skor {spk_method}", yaxis_title="Jumlah Alternatif")
        st.plotly_chart(fig_hist, width="stretch")

    # --- 4. KATEGORI WISATA & STATUS DESA (BILA TERSEDIA) ---
    if has_wisata_cats or k_status is not None:
        st.divider()
        st.markdown("### 🗂️ Sebaran Kategori Wisata & Status Desa")
        kc1, kc2 = st.columns([1.2, 1])
        with kc1:
            if has_wisata_cats:
                df_kat_s = pd.DataFrame(
                    {
                        "Kategori": ["Wisata Alam", "Wisata Buatan", "Wisata Budaya & Tradisi"],
                        "Jumlah Desa Memiliki": [int((df_hasil[k_alam] > 0).sum()), int((df_hasil[k_buatan] > 0).sum()), int((df_hasil[k_budaya] > 0).sum())],
                        "Total Ragam Objek": [int(df_hasil[k_alam].sum()), int(df_hasil[k_buatan].sum()), int(df_hasil[k_budaya].sum())],
                    }
                ).melt(id_vars="Kategori", var_name="Metrik", value_name="Jumlah")
                fig_kat = px.bar(
                    df_kat_s, x="Kategori", y="Jumlah", color="Metrik", barmode="group", text="Jumlah",
                    color_discrete_map={"Jumlah Desa Memiliki": "#10b981", "Total Ragam Objek": "#3b82f6"},
                    title="Perbandingan Jumlah Desa & Total Ragam per Kategori",
                )
                fig_kat.update_traces(textposition="outside")
                fig_kat.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", height=360)
                st.plotly_chart(fig_kat, width="stretch")
        with kc2:
            if "Status Desa" in df_hasil.columns:
                order_st = ["Mandiri", "Maju", "Berkembang", "Rintisan"]
                df_st_cnt = df_hasil["Status Desa"].value_counts().reindex(order_st).dropna().reset_index()
                df_st_cnt.columns = ["Status Desa", "Jumlah Desa"]
                fig_st = px.pie(
                    df_st_cnt, names="Status Desa", values="Jumlah Desa", hole=0.5,
                    color="Status Desa",
                    color_discrete_map={"Mandiri": "#10b981", "Maju": "#3b82f6", "Berkembang": "#f59e0b", "Rintisan": "#94a3b8"},
                    title="Proporsi Status Desa Wisata (C4)",
                )
                fig_st.update_traces(textinfo="label+value+percent")
                fig_st.update_layout(paper_bgcolor="rgba(0,0,0,0)", showlegend=False, height=360)
                st.plotly_chart(fig_st, width="stretch")


# ==============================================================================
# HALAMAN 8: EXPORT RESULT
# ==============================================================================
elif selected_page == "Export Result":
    st.title("📥 Export Result — Unduh Laporan & Hasil Perhitungan")
    st.caption("Unduh hasil pemeringkatan lengkap beserta seluruh tahapan matriks TOPSIS, perbandingan metode, dan konfigurasi bobot aktif.")

    # Siapkan dictionary seluruh sheet Excel
    df_ringkasan = pd.DataFrame(
        {
            "Parameter": ["Tanggal Ekspor", "Nama Dataset", "Total Alternatif", "Kriteria Aktif", "Metode SPK Aktif", "Metode Pembobotan", "Peringkat #1", "Skor Tertinggi", "Skor Rata-rata", "Korelasi Spearman TOPSIS-SAW", "Korelasi Spearman TOPSIS-WP"],
            "Nilai": [
                datetime.now().strftime("%Y-%m-%d %H:%M"),
                active_filename,
                len(df_hasil),
                len(crit_active),
                spk_method,
                weight_method,
                f"{df_hasil.iloc[0]['Kode']} - {df_hasil.iloc[0]['Alternatif']}",
                round(float(df_hasil.iloc[0]["Skor Akhir"]), 6),
                round(float(df_hasil["Skor Akhir"].mean()), 6),
                round(spearman_corr_no_scipy(df_master["Rank TOPSIS"], df_master["Rank SAW"]), 4),
                round(spearman_corr_no_scipy(df_master["Rank TOPSIS"], df_master["Rank WP"]), 4),
            ],
        }
    )

    df_div_exp = pd.DataFrame(
        {"Kode": crit_codes, "Nama Kriteria": crit_names, "Atribut": crit_attrs, "Pembagi_Euclidean": np.round(topsis_res["pembagi"], 6), "Bobot_wj": np.round(norm_weights, 6), "A_Positif": np.round(topsis_res["A_pos"], 6), "A_Negatif": np.round(topsis_res["A_neg"], 6)}
    )

    df_R_exp = pd.concat([alt_meta[["Kode", "Alternatif", "Wilayah"]], pd.DataFrame(np.round(topsis_res["R"], 6), columns=[f"R_{c}" for c in crit_codes])], axis=1)
    df_Y_exp = pd.concat([alt_meta[["Kode", "Alternatif", "Wilayah"]], pd.DataFrame(np.round(topsis_res["Y"], 6), columns=[f"Y_{c}" for c in crit_codes])], axis=1)
    df_cmp_exp = df_hasil[["Kode", "Alternatif", "Wilayah", "Rank TOPSIS", "Skor TOPSIS (Vi)", "Rank SAW", "Skor SAW", "Rank WP", "Skor WP"]].copy()

    excel_sheets = {
        "Ringkasan": df_ringkasan,
        "Alternatif_Dataset": df_master[["Kode", "Alternatif", "Wilayah"] + crit_codes],
        "Kriteria_Dan_Bobot": crit_summary_df,
        "Matriks_X": pd.concat([alt_meta[["Kode", "Alternatif"]], X_df], axis=1),
        "Matriks_R": df_R_exp,
        "Matriks_Y": df_Y_exp,
        "Solusi_Ideal_TOPSIS": df_div_exp,
        "Hasil_Pemeringkatan": df_hasil.drop(columns=["Kabupaten/Kota", "Kecamatan"], errors="ignore"),
        "Perbandingan_Metode": df_cmp_exp,
    }
    if not df_peta.empty:
        excel_sheets["Rekap_KabKota_Jabar"] = df_peta.drop(columns=["lat", "lon"], errors="ignore")

    st.markdown("### 📦 Paket File yang Tersedia")
    e1, e2, e3, e4 = st.columns(4)

    with e1:
        st.info("**Excel Multi-Sheet (.xlsx)**\nBerisi 9–10 sheet terformat rapi (Ringkasan, Matriks X/R/Y, Ideal, Hasil, & Peta).")
        xlsx_bytes = build_excel_report(excel_sheets)
        st.download_button(
            "📥 Download Excel (.xlsx)",
            data=xlsx_bytes,
            file_name=f"Laporan_SPK_{spk_method}_Desa_Wisata.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    with e2:
        st.info("**CSV Hasil Peringkat (.csv)**\nRingan untuk diolah ulang di SPSS, R, Python, atau Google Sheets.")
        csv_bytes = df_hasil.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "📄 Download CSV (.csv)",
            data=csv_bytes,
            file_name=f"Hasil_SPK_{spk_method}.csv",
            mime="text/csv",
        )

    with e3:
        st.info("**JSON Audit & Config (.json)**\nKonfigurasi kriteria, bobot, atribut, serta Top 50 hasil.")
        json_payload = {
            "generated_at": datetime.now().isoformat(),
            "dataset": active_filename,
            "total_alternatif": int(len(df_hasil)),
            "spk_method": spk_method,
            "weight_method": weight_method,
            "kriteria": crit_summary_df.to_dict(orient="records"),
            "top_50_hasil": df_hasil.head(50)[["Peringkat", "Kode", "Alternatif", "Wilayah", "Skor Akhir", "D+ (Ideal Positif)", "D- (Ideal Negatif)"]].to_dict(orient="records"),
        }
        st.download_button(
            "🧩 Download JSON (.json)",
            data=json.dumps(json_payload, indent=2, ensure_ascii=False).encode("utf-8"),
            file_name=f"SPK_{spk_method}_Config_Result.json",
            mime="application/json",
        )

    with e4:
        st.info("**Ringkasan Laporan (.md)**\nTeks ringkasan eksekutif siap disalin ke dokumen Word / laporan UAS.")
        md_text = generate_markdown_summary(active_filename, spk_method, weight_method, crit_active, norm_weights, df_hasil, df_cmp_exp)
        st.download_button(
            "📝 Download Ringkasan (.md)",
            data=md_text.encode("utf-8"),
            file_name=f"Ringkasan_SPK_{spk_method}.md",
            mime="text/markdown",
        )

    st.divider()
    st.markdown("### 👀 Preview Ringkasan Laporan Eksekutif")
    st.markdown(md_text)


# ==============================================================================
# HALAMAN 9: USER GUIDE
# ==============================================================================
elif selected_page == "User Guide":
    st.title("📖 User Guide — Panduan Penggunaan Aplikasi")
    st.caption("Langkah demi langkah mengoperasikan seluruh fitur website SPK Desa Wisata Jawa Barat.")

    st.markdown("### 🚀 Alur Penggunaan Cepat (6 Langkah)")
    st.markdown(
        """
        1. **Home:** Pantau ringkasan dataset aktif, jumlah kategori wisata, metode yang sedang dipakai, serta Podium 3 Besar.
        2. **Dataset:** Periksa seluruh **Alternatif Dataset** (`A1–An`). Anda juga bisa mengunggah file `.xlsx` / `.xls` / `.csv` baru, memilih *sheet* Excel, atau mengedit/menambah baris alternatif.
        3. **Kriteria:** Pilih **Metode SPK** (`TOPSIS`, `SAW`, `WP`), pilih **Metode Pembobotan** (`Manual`, `Equal Weight`, `ROC`, `Entropy`), ubah **Atribut** (`Benefit` / `Cost`), atur bobot, lalu klik **Terapkan Perubahan Kriteria**.
        4. **Method:** Amati **setiap tahapan TOPSIS** dari Tahap 0 hingga Tahap 6 (Matriks `X`, Pembagi Euclidean, Matriks `R`, Matriks `Y`, `A⁺/A⁻`, `D⁺/D⁻`, dan `Vᵢ`). Gunakan tab *Simulasi Hitung Manual* untuk audit angka per alternatif.
        5. **Results & Visualisasi:** Lihat Top 5 / Bottom 5, cari/filter desa tertentu, bandingkan korelasi TOPSIS vs SAW vs WP, dan eksplorasi **Peta Provinsi Jawa Barat**, Radar Chart, serta Kuadran `D⁺ vs D⁻`.
        6. **Export Result:** Unduh laporan Excel multi-sheet (`.xlsx`), `.csv`, `.json`, atau ringkasan `.md` untuk lampiran tugas/laporan UAS.
        """
    )

    st.divider()
    ug1, ug2 = st.columns(2)
    with ug1:
        st.markdown("### 📄 Format Dataset Upload yang Disarankan")
        st.markdown(
            """
            - Format file: **`.xlsx`**, **`.xls`**, atau **`.csv`** (delimiter `,` maupun `;`).
            - Sebaiknya memiliki kolom identitas (`Kode`, `Nama Desa`, `Kecamatan`, `Kabupaten/Kota`) dan minimal 1 kolom kriteria numerik.
            - Jika kolom status masih berupa teks (`Rintisan`, `Berkembang`, `Maju`, `Mandiri`), sistem akan **mengonversinya otomatis** menjadi skala `1–4`.
            - Bila terdapat judul laporan di baris atas file Excel, sistem otomatis mendeteksi baris header tabel.
            """
        )
    with ug2:
        st.markdown("### 🛠️ Troubleshooting Umum")
        st.markdown(
            """
            - **Peta Jawa Barat tidak muncul:** Buka *Dataset → Mapping Kolom & Statistik Data*, pastikan *Kolom Kabupaten/Kota* sudah diarahkan ke kolom yang berisi nama Kabupaten/Kota di Jawa Barat.
            - **Total bobot manual bukan 100%:** Tidak masalah — sistem tetap menormalisasi proporsi bobot secara otomatis agar jumlah $\\sum w_j = 1,0000$.
            - **Salah ubah dataset atau kriteria:** Klik tombol **Gunakan Dataset Default Jabar** (halaman Dataset) atau **Reset ke Default Laporan** (halaman Kriteria).
            - **Nilai kosong (`NaN`):** Otomatis diubah menjadi `0` dan dilaporkan di bagian bawah tabel Alternatif Dataset.
            """
        )


# ==============================================================================
# HALAMAN 10: ABOUT
# ==============================================================================
elif selected_page == "About":
    st.title("ℹ️ About — Tentang Aplikasi")

    ab1, ab2 = st.columns([1.4, 1])
    with ab1:
        st.markdown("### 🏞️ Sistem Pendukung Keputusan Desa Wisata Terpadu Jawa Barat")
        st.write(
            "Aplikasi web ini dikembangkan untuk memfasilitasi pemeringkatan objektif dan transparan terhadap "
            "desa/kelurahan wisata terpadu di Provinsi Jawa Barat (mencakup **498** desa/kelurahan wisata dari **27** Kabupaten/Kota pada data resmi Jawa Barat 2024) menggunakan metode **TOPSIS** "
            "*(Technique for Order of Preference by Similarity to Ideal Solution)* serta pembanding **SAW** dan **WP**."
        )
        st.markdown("### 🎯 Fitur Utama")
        st.markdown(
            """
            - **Upload & Manajemen Alternatif Dataset** (`.xlsx`/`.xls`/`.csv`, edit baris dinamis, auto-header).
            - **Konfigurasi Kriteria Dinamis** (ubah metode SPK, metode pembobotan, bobot, serta atribut *Benefit*/*Cost*).
            - **Transparansi Penuh Tahapan TOPSIS** (Tahap 0–6 plus kalkulasi manual per alternatif).
            - **Visualisasi Geospasial Jawa Barat** (koordinat 27 Kabupaten/Kota), Radar Chart, Kuadran `D⁺ vs D⁻`, dan Statistik Kategori.
            - **Ekspor Multi-Format** (`.xlsx` multi-sheet terformat, `.csv`, `.json`, dan `.md`).
            """
        )

    with ab2:
        st.markdown("### 👨‍💻 Identitas Penyusun")
        st.markdown(
            """
            - **Nama:** Akhmad Syahid Nur
            - **NIM:** 242520083
            - **Program Studi:** Teknologi Informasi (Semester 5)
            - **Fakultas:** Fakultas Teknik
            - **Institusi:** Universitas Muhammadiyah Purworejo
            - **Mata Kuliah:** Sistem Pendukung Keputusan (UAS)
            - **Repository:** `akhmadsyahidnur-sudo/SPK-TOPSIS-Desa-Wisata`
            """
        )
        st.markdown("### 🧰 Teknologi")
        st.markdown(
            """
            - **Bahasa:** Python 3.13
            - **Framework Web:** Streamlit
            - **Komputasi & Data:** Pandas, NumPy
            - **Visualisasi & Peta:** Plotly
            - **Ekspor Laporan:** OpenPyXL
            """
        )
