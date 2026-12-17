from __future__ import annotations

import html
import inspect
import io
from pathlib import Path
from typing import Dict, List, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# KONFIGURASI HALAMAN & KONSTANTA
# ==============================================================================
st.set_page_config(
    page_title="SPK TOPSIS | Desa Wisata Jawa Barat",
    page_icon="🗺️",
    layout="wide",
    initial_sidebar_state="expanded",
)

APP_DIR = Path(__file__).resolve().parent
DEFAULT_DATA_FILE = APP_DIR / "Dataset_Desa_Wisata_Jabar_2024.xlsx"
DEFAULT_SHEET_NAME = "Dataset_2024"

COL_KODE = "Kode Alternatif"
COL_KODE_DESA = "Kode Desa (Kemendagri)"
COL_NAMA = "Nama Desa / Kelurahan"
COL_KEC = "Kecamatan"
COL_KAB = "Kabupaten / Kota"

DEFAULT_CRITERIA = [
    {
        "code": "C1",
        "col": "C1: Ragam Wisata Alam (Jenis)",
        "weight": 0.35,
        "type": "Benefit",
        "desc": "Jumlah jenis daya tarik wisata alam yang tersedia di desa atau kelurahan.",
    },
    {
        "code": "C2",
        "col": "C2: Ragam Wisata Buatan (Jenis)",
        "weight": 0.20,
        "type": "Benefit",
        "desc": "Jumlah jenis daya tarik wisata buatan yang tersedia di desa atau kelurahan.",
    },
    {
        "code": "C3",
        "col": "C3: Ragam Wisata Budaya & Tradisi (Jenis)",
        "weight": 0.25,
        "type": "Benefit",
        "desc": "Jumlah jenis daya tarik wisata budaya dan tradisi yang tersedia.",
    },
    {
        "code": "C4",
        "col": "C4: Status Desa Wisata (1=Ada, 0=Belum)",
        "weight": 0.20,
        "type": "Benefit",
        "desc": "Status kelembagaan desa wisata (1 = sudah berstatus desa wisata, 0 = belum).",
    },
]

MENU_ITEMS = [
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


# ==============================================================================
# HELPER KOMPATIBILITAS & KEAMANAN TEKS
# ==============================================================================
def _stretch_kwarg(func) -> Dict[str, object]:
    params = inspect.signature(func).parameters
    if "width" in params:
        return {"width": "stretch"}
    if "use_container_width" in params:
        return {"use_container_width": True}
    return {}


def show_df(df: pd.DataFrame, **kwargs) -> None:
    opts = {**_stretch_kwarg(st.dataframe), **kwargs}
    st.dataframe(df, **opts)


def show_chart(fig: go.Figure, **kwargs) -> None:
    opts = {**_stretch_kwarg(st.plotly_chart), **kwargs}
    st.plotly_chart(fig, **opts)


def safe_text(value: object) -> str:
    return html.escape(str(value)) if value is not None else "-"


# ==============================================================================
# GAYA CSS KUSTOM (AMAN UNTUK LIGHT & DARK MODE)
# ==============================================================================
def inject_css() -> None:
    st.markdown(
        """
        <style>
        .block-container {
            padding-top: 1.4rem;
            padding-bottom: 2.2rem;
            max-width: 1320px;
        }
        .hero-card {
            background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 55%, #0f766e 100%);
            border-radius: 18px;
            padding: 2rem 2.2rem;
            color: #ffffff;
            box-shadow: 0 12px 30px rgba(15, 23, 42, 0.22);
            margin-bottom: 1.4rem;
            border: 1px solid rgba(255, 255, 255, 0.12);
        }
        .hero-badge {
            display: inline-block;
            font-size: 0.72rem;
            font-weight: 700;
            letter-spacing: 0.09em;
            padding: 0.34rem 0.78rem;
            border-radius: 999px;
            background: rgba(255, 255, 255, 0.16);
            color: #e0f2fe;
            border: 1px solid rgba(255, 255, 255, 0.24);
            margin-bottom: 0.85rem;
        }
        .hero-title {
            font-size: 2.05rem;
            font-weight: 800;
            line-height: 1.18;
            margin: 0 0 0.55rem 0;
            color: #ffffff;
        }
        .hero-subtitle {
            font-size: 0.98rem;
            line-height: 1.55;
            color: rgba(241, 245, 249, 0.92);
            max-width: 820px;
            margin: 0;
        }
        .kpi-card, .podium-card {
            border-radius: 14px;
            padding: 1.1rem 1.25rem;
            border: 1px solid rgba(148, 163, 184, 0.28);
            background: var(--secondary-background-color);
            height: 100%;
        }
        .kpi-label {
            font-size: 0.76rem;
            font-weight: 600;
            opacity: 0.72;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            margin-bottom: 0.3rem;
        }
        .kpi-value {
            font-size: 1.6rem;
            font-weight: 800;
            line-height: 1.15;
            margin-bottom: 0.2rem;
        }
        .kpi-note {
            font-size: 0.8rem;
            opacity: 0.76;
        }
        .podium-rank {
            display: inline-block;
            font-size: 0.74rem;
            font-weight: 800;
            letter-spacing: 0.06em;
            padding: 0.25rem 0.65rem;
            border-radius: 999px;
            margin-bottom: 0.65rem;
            color: #0f172a;
        }
        .rank-1 { background: #fde047; }
        .rank-2 { background: #e2e8f0; }
        .rank-3 { background: #fdba74; }
        .podium-name { font-size: 1.12rem; font-weight: 700; margin-bottom: 0.15rem; }
        .podium-loc { font-size: 0.84rem; opacity: 0.78; margin-bottom: 0.75rem; }
        .podium-score { font-size: 1.45rem; font-weight: 800; color: #0d9488; }
        .section-caption { font-size: 0.88rem; opacity: 0.78; margin: -0.4rem 0 0.9rem 0; }
        .footer-bar {
            margin-top: 2rem;
            padding: 0.95rem 1.2rem;
            border-radius: 12px;
            border: 1px solid rgba(148, 163, 184, 0.25);
            background: var(--secondary-background-color);
            font-size: 0.82rem;
            opacity: 0.86;
            display: flex;
            flex-wrap: wrap;
            gap: 0.8rem 1.8rem;
            justify-content: space-between;
        }
        .step-box {
            border-radius: 14px;
            padding: 1rem 1.2rem;
            border-left: 4px solid #0f766e;
            background: var(--secondary-background-color);
            margin-bottom: 0.85rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


# ==============================================================================
# PEMUATAN & VALIDASI DATASET
# ==============================================================================
@st.cache_data(show_spinner=False)
def read_excel_path(path_str: str, preferred_sheet: str = DEFAULT_SHEET_NAME) -> Tuple[pd.DataFrame, str]:
    xl = pd.ExcelFile(path_str, engine="openpyxl")
    sheet = preferred_sheet if preferred_sheet in xl.sheet_names else xl.sheet_names[0]
    df = pd.read_excel(path_str, sheet_name=sheet, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df, sheet


def read_uploaded_file(file_bytes: bytes, file_name: str) -> Tuple[pd.DataFrame, str]:
    buffer = io.BytesIO(file_bytes)
    if file_name.lower().endswith(".csv"):
        df = pd.read_csv(buffer)
        df.columns = [str(c).strip() for c in df.columns]
        return df, "CSV"
    xl = pd.ExcelFile(buffer, engine="openpyxl")
    sheet = DEFAULT_SHEET_NAME if DEFAULT_SHEET_NAME in xl.sheet_names else xl.sheet_names[0]
    buffer.seek(0)
    df = pd.read_excel(buffer, sheet_name=sheet, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df, sheet


def auto_detect_meta(columns: List[str]) -> Dict[str, str]:
    lower_map = {c.lower(): c for c in columns}

    def pick(exact: str, keywords: List[str]) -> str:
        if exact in columns:
            return exact
        for lc, orig in lower_map.items():
            if all(k in lc for k in keywords):
                return orig
        return ""

    return {
        "kode": pick(COL_KODE, ["kode", "alternatif"]),
        "kode_desa": pick(COL_KODE_DESA, ["kode", "desa"]),
        "nama": pick(COL_NAMA, ["nama", "desa"]) or pick(COL_NAMA, ["nama"]),
        "kec": pick(COL_KEC, ["kecamatan"]),
        "kab": pick(COL_KAB, ["kabupaten"]) or pick(COL_KAB, ["kota"]),
    }


def auto_detect_criteria(columns: List[str], df: pd.DataFrame) -> List[str]:
    default_cols = [c["col"] for c in DEFAULT_CRITERIA]
    if all(c in columns for c in default_cols):
        return default_cols

    meta_set = set(auto_detect_meta(columns).values())
    candidates = []
    for c in columns:
        if c in meta_set:
            continue
        converted = pd.to_numeric(df[c], errors="coerce")
        if converted.notna().sum() >= max(1, int(0.6 * len(df))):
            candidates.append(c)
    return candidates


def standardize_dataframe(
    raw_df: pd.DataFrame,
    meta_map: Dict[str, str],
    criteria_cols: List[str],
) -> pd.DataFrame:
    df = raw_df.dropna(how="all").reset_index(drop=True)
    out = pd.DataFrame()
    out[COL_KODE] = (
        df[meta_map["kode"]].astype(str).str.strip()
        if meta_map.get("kode") and meta_map["kode"] in df.columns
        else [f"A{i + 1}" for i in range(len(df))]
    )
    out[COL_KODE_DESA] = (
        df[meta_map["kode_desa"]].astype(str).str.strip()
        if meta_map.get("kode_desa") and meta_map["kode_desa"] in df.columns
        else "-"
    )
    out[COL_NAMA] = (
        df[meta_map["nama"]].astype(str).str.strip()
        if meta_map.get("nama") and meta_map["nama"] in df.columns
        else out[COL_KODE]
    )
    out[COL_KEC] = (
        df[meta_map["kec"]].astype(str).str.strip()
        if meta_map.get("kec") and meta_map["kec"] in df.columns
        else "-"
    )
    out[COL_KAB] = (
        df[meta_map["kab"]].astype(str).str.strip()
        if meta_map.get("kab") and meta_map["kab"] in df.columns
        else "-"
    )
    for col in criteria_cols:
        out[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
    return out.reset_index(drop=True)


# ==============================================================================
# PERHITUNGAN BOBOT & METODE TOPSIS
# ==============================================================================
def normalize_weights(raw_weights: np.ndarray) -> np.ndarray:
    arr = np.clip(np.asarray(raw_weights, dtype=float), 0.0, None)
    total = arr.sum()
    return arr / total if total > 0 else np.full(len(arr), 1.0 / max(len(arr), 1), dtype=float)


def compute_roc_weights(ranks: List[int]) -> np.ndarray:
    n = len(ranks)
    if n == 0:
        return np.array([], dtype=float)
    weights = np.zeros(n, dtype=float)
    for i, r in enumerate(ranks):
        r_clamped = int(min(max(r, 1), n))
        weights[i] = sum(1.0 / k for k in range(r_clamped, n + 1)) / n
    return normalize_weights(weights)


def compute_entropy_weights(matrix: np.ndarray) -> Tuple[np.ndarray, np.ndarray, np.ndarray]:
    m, n = matrix.shape
    if m <= 1 or n == 0:
        return np.full(n, 1.0 / max(n, 1)), np.zeros(n), np.zeros(n)

    x = matrix.astype(float).copy()
    for j in range(n):
        col_min = np.min(x[:, j])
        if col_min < 0:
            x[:, j] = x[:, j] - col_min

    col_sums = x.sum(axis=0)
    p = np.zeros_like(x, dtype=float)
    for j in range(n):
        if col_sums[j] > 0:
            p[:, j] = x[:, j] / col_sums[j]

    k = 1.0 / np.log(m)
    entropy = np.zeros(n, dtype=float)
    for j in range(n):
        pos = p[:, j] > 0
        entropy[j] = -k * np.sum(p[pos, j] * np.log(p[pos, j])) if np.any(pos) else 1.0

    divergence = np.clip(1.0 - entropy, 0.0, None)
    weights = normalize_weights(divergence)
    return weights, entropy, divergence


def compute_topsis(
    df: pd.DataFrame,
    criteria_cols: List[str],
    weights: np.ndarray,
    criteria_types: List[str],
) -> Dict[str, object]:
    work_df = df.reset_index(drop=True).copy()
    w = normalize_weights(weights)
    X = work_df[criteria_cols].to_numpy(dtype=float)

    # 1. Normalisasi vektor (R)
    denominators = np.sqrt(np.sum(X ** 2, axis=0))
    safe_den = np.where(denominators == 0, 1.0, denominators)
    R = X / safe_den
    R[:, denominators == 0] = 0.0

    # 2. Matriks ternormalisasi terbobot (Y)
    Y = R * w

    # 3. Solusi ideal positif (A+) dan negatif (A-)
    ideal_pos = np.zeros(len(criteria_cols), dtype=float)
    ideal_neg = np.zeros(len(criteria_cols), dtype=float)
    for j, c_type in enumerate(criteria_types):
        if c_type == "Benefit":
            ideal_pos[j] = np.max(Y[:, j])
            ideal_neg[j] = np.min(Y[:, j])
        else:
            ideal_pos[j] = np.min(Y[:, j])
            ideal_neg[j] = np.max(Y[:, j])

    # 4. Jarak solusi ideal (D+ dan D-)
    d_pos = np.sqrt(np.sum((Y - ideal_pos) ** 2, axis=1))
    d_neg = np.sqrt(np.sum((Y - ideal_neg) ** 2, axis=1))

    # 5. Nilai preferensi (Vi)
    d_total = d_pos + d_neg
    vi = np.divide(d_neg, d_total, out=np.zeros_like(d_neg), where=d_total > 0)

    meta_cols = [COL_KODE, COL_KODE_DESA, COL_NAMA, COL_KEC, COL_KAB]
    ranking_df = work_df[meta_cols + criteria_cols].copy()
    ranking_df["D+"] = d_pos
    ranking_df["D-"] = d_neg
    ranking_df["Skor Vi"] = vi
    ranking_df = ranking_df.sort_values(
        by=["Skor Vi", "D-", COL_KODE],
        ascending=[False, False, True],
    ).reset_index(drop=True)
    ranking_df.insert(0, "Peringkat", np.arange(1, len(ranking_df) + 1))

    mat_x_df = pd.concat([work_df[[COL_KODE, COL_NAMA]], pd.DataFrame(X, columns=criteria_cols)], axis=1)
    mat_r_df = pd.concat([work_df[[COL_KODE, COL_NAMA]], pd.DataFrame(R, columns=criteria_cols)], axis=1)
    mat_y_df = pd.concat([work_df[[COL_KODE, COL_NAMA]], pd.DataFrame(Y, columns=criteria_cols)], axis=1)

    ideal_summary = pd.DataFrame(
        {
            "Kriteria": criteria_cols,
            "Tipe": criteria_types,
            "Bobot": w,
            "Pembagi (√Σx²)": denominators,
            "A+ (Ideal Positif)": ideal_pos,
            "A- (Ideal Negatif)": ideal_neg,
        }
    )

    distance_df = work_df[[COL_KODE, COL_NAMA, COL_KEC, COL_KAB]].copy()
    distance_df["D+"] = d_pos
    distance_df["D-"] = d_neg
    distance_df["D+ + D-"] = d_total
    distance_df["Skor Vi"] = vi

    return {
        "ranking": ranking_df,
        "matrix_x": mat_x_df,
        "matrix_r": mat_r_df,
        "matrix_y": mat_y_df,
        "ideal_summary": ideal_summary,
        "distances": distance_df,
    }


def build_excel_export(results: Dict[str, object], weight_method: str) -> bytes:
    output = io.BytesIO()
    summary_df: pd.DataFrame = results["ideal_summary"].copy()
    summary_df.insert(1, "Metode Pembobotan", weight_method)
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        results["ranking"].to_excel(writer, sheet_name="Ranking", index=False)
        summary_df.to_excel(writer, sheet_name="Ringkasan_Kriteria", index=False)
        results["matrix_x"].to_excel(writer, sheet_name="Matriks_X", index=False)
        results["matrix_r"].to_excel(writer, sheet_name="Matriks_R", index=False)
        results["matrix_y"].to_excel(writer, sheet_name="Matriks_Y", index=False)
        results["distances"].to_excel(writer, sheet_name="Jarak_Preferensi", index=False)
    output.seek(0)
    return output.getvalue()


# ==============================================================================
# STATE & SUMBER DATA AKTIF
# ==============================================================================
def init_state() -> None:
    st.session_state.setdefault("weight_method", "Manual")
    st.session_state.setdefault("custom_criteria_config", {})


def load_active_data() -> Tuple[pd.DataFrame | None, List[str], str]:
    uploaded = st.session_state.get("uploaded_file_payload")
    if uploaded is not None:
        raw_df, sheet_name = read_uploaded_file(uploaded["bytes"], uploaded["name"])
        source_label = f"{uploaded['name']} ({sheet_name})"
    elif DEFAULT_DATA_FILE.exists():
        raw_df, sheet_name = read_excel_path(str(DEFAULT_DATA_FILE), DEFAULT_SHEET_NAME)
        source_label = f"{DEFAULT_DATA_FILE.name} ({sheet_name})"
    else:
        return None, [], "Belum ada file dataset"

    cols = list(raw_df.columns)
    saved_map = st.session_state.get("manual_mapping")
    if saved_map and saved_map.get("source") == source_label:
        meta_map, criteria_cols = saved_map["meta"], saved_map["criteria"]
    else:
        meta_map = auto_detect_meta(cols)
        criteria_cols = auto_detect_criteria(cols, raw_df)

    if not criteria_cols:
        return raw_df, [], source_label
    return standardize_dataframe(raw_df, meta_map, criteria_cols), criteria_cols, source_label


def get_criteria_settings(
    df: pd.DataFrame,
    criteria_cols: List[str],
) -> Tuple[str, np.ndarray, List[str], pd.DataFrame | None]:
    method = st.session_state.get("weight_method", "Manual")
    config = st.session_state.get("custom_criteria_config", {})
    default_lookup = {c["col"]: c for c in DEFAULT_CRITERIA}

    types, manual_w, roc_ranks = [], [], []
    for idx, col in enumerate(criteria_cols):
        saved = config.get(col, {})
        d_info = default_lookup.get(col, {})
        types.append(saved.get("type", d_info.get("type", "Benefit")))
        manual_w.append(float(saved.get("weight", d_info.get("weight", round(1.0 / len(criteria_cols), 4)))))
        roc_ranks.append(int(saved.get("rank", idx + 1)))

    extra_info = None
    if method == "Manual":
        weights = normalize_weights(np.array(manual_w, dtype=float))
    elif method == "ROC":
        weights = compute_roc_weights(roc_ranks)
        extra_info = pd.DataFrame(
            {"Kriteria": criteria_cols, "Prioritas (Rank)": roc_ranks, "Bobot ROC": weights}
        )
    else:
        weights, ent, div = compute_entropy_weights(df[criteria_cols].to_numpy(dtype=float))
        extra_info = pd.DataFrame(
            {
                "Kriteria": criteria_cols,
                "Entropy (Ej)": ent,
                "Diversifikasi (dj = 1 - Ej)": div,
                "Bobot Entropy": weights,
            }
        )
    return method, weights, types, extra_info


def render_footer(ranking_df: pd.DataFrame) -> None:
    if ranking_df.empty:
        return
    total_kab = ranking_df[COL_KAB].replace("-", np.nan).dropna().nunique()
    top_row = ranking_df.iloc[0]
    st.markdown(
        f"""
        <div class="footer-bar">
            <span><strong>Total Alternatif:</strong> {len(ranking_df):,} desa/kelurahan</span>
            <span><strong>Cakupan Wilayah:</strong> {total_kab} Kab./Kota</span>
            <span><strong>Peringkat #1:</strong> {safe_text(top_row[COL_NAMA])} ({top_row['Skor Vi']:.4f})</span>
            <span><strong>Rata-rata Skor Vi:</strong> {float(ranking_df['Skor Vi'].mean()):.4f}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ==============================================================================
# 10 HALAMAN APLIKASI
# ==============================================================================
def page_home(results: Dict[str, object], weight_method: str, source_label: str) -> None:
    ranking_df: pd.DataFrame = results["ranking"]
    total_kab = ranking_df[COL_KAB].replace("-", np.nan).dropna().nunique()
    top_row = ranking_df.iloc[0]

    st.markdown(
        f"""
        <div class="hero-card">
            <div class="hero-badge">SISTEM PENDUKUNG KEPUTUSAN • TOPSIS • {safe_text(weight_method.upper())}</div>
            <div class="hero-title">Pemeringkatan Desa Wisata Terpadu Jawa Barat</div>
            <p class="hero-subtitle">
                Evaluasi multi-kriteria berbasis jarak solusi ideal positif (D<sup>+</sup>) dan negatif (D<sup>-</sup>)
                terhadap {len(ranking_df):,} desa/kelurahan wisata. Sumber data aktif: <strong>{safe_text(source_label)}</strong>.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    cols_kpi = st.columns(4)
    kpi_items = [
        ("Total Alternatif", f"{len(ranking_df):,}", "Desa / kelurahan dievaluasi"),
        ("Cakupan Wilayah", f"{total_kab}", "Kabupaten / Kota terdata"),
        ("Skor Tertinggi (Vi)", f"{top_row['Skor Vi']:.4f}", str(top_row[COL_NAMA])),
        ("Rata-rata Skor Vi", f"{ranking_df['Skor Vi'].mean():.4f}", f"Median: {ranking_df['Skor Vi'].median():.4f}"),
    ]
    for box, (label, val, note) in zip(cols_kpi, kpi_items):
        with box:
            st.markdown(
                f"""
                <div class="kpi-card">
                    <div class="kpi-label">{safe_text(label)}</div>
                    <div class="kpi-value">{safe_text(val)}</div>
                    <div class="kpi-note">{safe_text(note)}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    st.markdown("")
    st.subheader("Podium Peringkat Terbaik")
    st.markdown(
        '<div class="section-caption">Tiga alternatif dengan nilai preferensi (V<sub>i</sub>) tertinggi berdasarkan konfigurasi bobot aktif.</div>',
        unsafe_allow_html=True,
    )

    kab_opts = ["Semua Wilayah"] + sorted([str(x) for x in ranking_df[COL_KAB].dropna().unique() if str(x) != "-"])
    selected_kab = st.selectbox("Filter wilayah (opsional)", kab_opts, key="home_kab_filter")
    view_df = ranking_df if selected_kab == "Semua Wilayah" else ranking_df[ranking_df[COL_KAB] == selected_kab]

    podium_cols = st.columns(min(3, len(view_df)))
    badge_cls = ["rank-1", "rank-2", "rank-3"]
    for i in range(min(3, len(view_df))):
        row = view_df.iloc[i]
        with podium_cols[i]:
            st.markdown(
                f"""
                <div class="podium-card">
                    <span class="podium-rank {badge_cls[i]}">PERINGKAT #{int(row['Peringkat'])}</span>
                    <div class="podium-name">{safe_text(row[COL_NAMA])}</div>
                    <div class="podium-loc">Kec. {safe_text(row[COL_KEC])}, {safe_text(row[COL_KAB])}</div>
                    <div class="podium-score">{row['Skor Vi']:.4f}</div>
                    <div class="kpi-note">D+: {row['D+']:.4f} &nbsp;|&nbsp; D-: {row['D-']:.4f} &nbsp;|&nbsp; Kode: {safe_text(row[COL_KODE])}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    st.markdown("")
    left, right = st.columns(2)
    preview_cols = ["Peringkat", COL_KODE, COL_NAMA, COL_KAB, "Skor Vi"]
    with left:
        st.subheader("Top 5 Alternatif")
        show_df(view_df[preview_cols].head(5), hide_index=True, column_config={"Skor Vi": st.column_config.NumberColumn(format="%.4f")})
    with right:
        st.subheader("Bottom 5 Alternatif")
        show_df(view_df[preview_cols].tail(5).sort_values("Peringkat"), hide_index=True, column_config={"Skor Vi": st.column_config.NumberColumn(format="%.4f")})

    st.markdown("")
    st.subheader("Ringkasan Bobot Kriteria Aktif")
    ideal_df: pd.DataFrame = results["ideal_summary"].copy()
    ideal_df["Bobot (%)"] = (ideal_df["Bobot"] * 100).round(2)
    show_df(
        ideal_df[["Kriteria", "Tipe", "Bobot", "Bobot (%)", "A+ (Ideal Positif)", "A- (Ideal Negatif)"]],
        hide_index=True,
        column_config={
            "Bobot": st.column_config.NumberColumn(format="%.4f"),
            "Bobot (%)": st.column_config.NumberColumn(format="%.2f%%"),
            "A+ (Ideal Positif)": st.column_config.NumberColumn(format="%.4f"),
            "A- (Ideal Negatif)": st.column_config.NumberColumn(format="%.4f"),
        },
    )


def page_dataset(df: pd.DataFrame | None, criteria_cols: List[str], source_label: str) -> None:
    st.title("Dataset")
    st.caption("Kelola data alternatif desa wisata Jawa Barat, unggah berkas baru (.xlsx/.csv), dan tinjau statistik kriteria.")

    with st.expander("Unggah Dataset Baru (.xlsx / .csv)", expanded=(df is None)):
        uploaded = st.file_uploader("Pilih file Excel atau CSV", type=["xlsx", "csv"], key="dataset_uploader")
        b1, b2 = st.columns([1, 4])
        if uploaded is not None and b1.button("Gunakan File Ini", type="primary"):
            st.session_state["uploaded_file_payload"] = {"name": uploaded.name, "bytes": uploaded.getvalue()}
            st.session_state.pop("manual_mapping", None)
            st.rerun()
        if st.session_state.get("uploaded_file_payload") is not None and b2.button("Kembali ke Dataset Bawaan"):
            st.session_state.pop("uploaded_file_payload", None)
            st.session_state.pop("manual_mapping", None)
            st.rerun()

    if df is None:
        st.warning(f"File bawaan `{DEFAULT_DATA_FILE.name}` tidak ditemukan di folder aplikasi. Silakan unggah dataset melalui panel di atas.")
        return

    if st.session_state.get("uploaded_file_payload") is not None:
        payload = st.session_state["uploaded_file_payload"]
        raw_df, _ = read_uploaded_file(payload["bytes"], payload["name"])
        all_cols = list(raw_df.columns)
        detected = auto_detect_meta(all_cols)
        with st.expander("Pemetaan Kolom Otomatis / Manual"):
            none_opt = ["(Tidak ada)"] + all_cols
            idx_of = lambda val: none_opt.index(val) if val in none_opt else 0
            m_kode = st.selectbox("Kolom Kode Alternatif", none_opt, index=idx_of(detected["kode"]))
            m_kode_desa = st.selectbox("Kolom Kode Desa", none_opt, index=idx_of(detected["kode_desa"]))
            m_nama = st.selectbox("Kolom Nama Desa / Kelurahan", none_opt, index=idx_of(detected["nama"]))
            m_kec = st.selectbox("Kolom Kecamatan", none_opt, index=idx_of(detected["kec"]))
            m_kab = st.selectbox("Kolom Kabupaten / Kota", none_opt, index=idx_of(detected["kab"]))
            m_crit = st.multiselect("Kolom Kriteria (Numerik)", all_cols, default=criteria_cols)
            if st.button("Simpan Pemetaan Kolom"):
                if not m_crit:
                    st.error("Pilih minimal satu kolom kriteria numerik.")
                else:
                    clean_pick = lambda val: "" if val == "(Tidak ada)" else val
                    st.session_state["manual_mapping"] = {
                        "source": source_label,
                        "meta": {
                            "kode": clean_pick(m_kode),
                            "kode_desa": clean_pick(m_kode_desa),
                            "nama": clean_pick(m_nama),
                            "kec": clean_pick(m_kec),
                            "kab": clean_pick(m_kab),
                        },
                        "criteria": m_crit,
                    }
                    st.rerun()

    st.info(f"Sumber data aktif: **{source_label}**")
    if not criteria_cols:
        st.warning("Kolom kriteria numerik belum terdeteksi. Sesuaikan melalui panel Pemetaan Kolom di atas.")
        show_df(df.head(50), hide_index=True)
        return

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Jumlah Baris", f"{len(df):,}")
    m2.metric("Jumlah Kriteria", f"{len(criteria_cols)}")
    m3.metric("Kabupaten / Kota", f"{df[COL_KAB].replace('-', np.nan).dropna().nunique()}")
    m4.metric("Nilai Kosong (NaN)", f"{int(df[criteria_cols].isna().sum().sum())}")

    st.subheader("Pratinjau & Pencarian Data")
    fc1, fc2 = st.columns([2, 1])
    search_q = fc1.text_input("Cari nama desa, kecamatan, atau kode alternatif", key="ds_search")
    kab_list = ["Semua"] + sorted([str(x) for x in df[COL_KAB].dropna().unique() if str(x) != "-"])
    kab_pick = fc2.selectbox("Filter Kabupaten / Kota", kab_list, key="ds_kab")

    filtered = df if kab_pick == "Semua" else df[df[COL_KAB] == kab_pick]
    if search_q.strip():
        mask = (
            filtered[COL_NAMA].astype(str).str.contains(search_q, case=False, na=False)
            | filtered[COL_KEC].astype(str).str.contains(search_q, case=False, na=False)
            | filtered[COL_KODE].astype(str).str.contains(search_q, case=False, na=False)
        )
        filtered = filtered[mask]

    st.caption(f"Menampilkan {len(filtered):,} dari {len(df):,} baris.")
    show_df(filtered, hide_index=True, height=420)

    st.subheader("Statistik Deskriptif Kriteria")
    desc_df = df[criteria_cols].describe().T[["count", "mean", "std", "min", "50%", "max"]]
    desc_df.columns = ["Jumlah", "Rata-rata", "Std Dev", "Minimum", "Median", "Maksimum"]
    show_df(desc_df.round(4))


def page_kriteria(df: pd.DataFrame, criteria_cols: List[str]) -> None:
    st.title("Kriteria & Pembobotan")
    st.caption("Atur metode pembobotan (Manual, ROC, atau Entropy) serta tipe masing-masing kriteria (Benefit / Cost).")

    methods = ["Manual", "ROC", "Entropy"]
    curr = st.session_state.get("weight_method", "Manual")
    selected_method = st.radio("Pilih Metode Pembobotan", methods, index=methods.index(curr) if curr in methods else 0, horizontal=True)
    st.session_state["weight_method"] = selected_method

    default_lookup = {c["col"]: c for c in DEFAULT_CRITERIA}
    config = dict(st.session_state.get("custom_criteria_config", {}))
    st.markdown("---")

    if selected_method == "Manual":
        st.markdown("Masukkan bobot relatif tiap kriteria. Total bobot otomatis dinormalisasi ke **1.00 (100%)**.")
        raw_weights = []
        for idx, col in enumerate(criteria_cols):
            saved = config.get(col, {})
            d_info = default_lookup.get(col, {})
            c1, c2, c3 = st.columns([3.2, 1.5, 1.3])
            c1.markdown(f"**{col}**")
            if d_info.get("desc"):
                c1.caption(d_info["desc"])
            w_val = c2.number_input(
                f"Bobot {idx + 1}", 0.0, 100.0,
                float(saved.get("weight", d_info.get("weight", round(1.0 / len(criteria_cols), 4)))),
                step=0.05, key=f"manual_w_{idx}_{col}", label_visibility="collapsed",
            )
            t_def = saved.get("type", d_info.get("type", "Benefit"))
            t_val = c3.selectbox(
                f"Tipe {idx + 1}", ["Benefit", "Cost"],
                index=0 if t_def == "Benefit" else 1,
                key=f"type_{idx}_{col}", label_visibility="collapsed",
            )
            raw_weights.append(w_val)
            config[col] = {"weight": w_val, "type": t_val, "rank": int(saved.get("rank", idx + 1))}

        raw_sum = sum(raw_weights)
        if abs(raw_sum - 1.0) > 1e-4:
            st.warning(f"Total input bobot = **{raw_sum:.4f}**. Bobot otomatis dinormalisasi ke **1.0000** saat perhitungan.")
        else:
            st.success(f"Total bobot seimbang: **{raw_sum:.4f} (100%)**.")

    elif selected_method == "ROC":
        st.markdown("Urutkan prioritas kriteria (**1** = prioritas tertinggi, angka lebih besar = prioritas lebih rendah).")
        for idx, col in enumerate(criteria_cols):
            saved = config.get(col, {})
            d_info = default_lookup.get(col, {})
            c1, c2, c3 = st.columns([3.2, 1.5, 1.3])
            c1.markdown(f"**{col}**")
            r_val = c2.number_input(
                f"Prioritas {idx + 1}", 1, len(criteria_cols),
                int(min(max(saved.get("rank", idx + 1), 1), len(criteria_cols))),
                step=1, key=f"roc_r_{idx}_{col}", label_visibility="collapsed",
            )
            t_def = saved.get("type", d_info.get("type", "Benefit"))
            t_val = c3.selectbox(
                f"Tipe {idx + 1}", ["Benefit", "Cost"],
                index=0 if t_def == "Benefit" else 1,
                key=f"roc_type_{idx}_{col}", label_visibility="collapsed",
            )
            config[col] = {"weight": float(saved.get("weight", d_info.get("weight", round(1.0 / len(criteria_cols), 4)))), "type": t_val, "rank": int(r_val)}

    else:
        st.markdown("Metode **Entropy** menghitung bobot secara objektif dari variasi data tiap kriteria. Tipe **Benefit** / **Cost** tetap dapat diubah.")
        for idx, col in enumerate(criteria_cols):
            saved = config.get(col, {})
            d_info = default_lookup.get(col, {})
            c1, c2 = st.columns([4.2, 1.5])
            c1.markdown(f"**{col}**")
            t_def = saved.get("type", d_info.get("type", "Benefit"))
            t_val = c2.selectbox(
                f"Tipe {idx + 1}", ["Benefit", "Cost"],
                index=0 if t_def == "Benefit" else 1,
                key=f"ent_type_{idx}_{col}", label_visibility="collapsed",
            )
            config[col] = {"weight": float(saved.get("weight", d_info.get("weight", round(1.0 / len(criteria_cols), 4)))), "type": t_val, "rank": int(saved.get("rank", idx + 1))}

    st.session_state["custom_criteria_config"] = config

    if st.button("Reset ke Konfigurasi Default (35% / 20% / 25% / 20%)"):
        st.session_state["weight_method"] = "Manual"
        st.session_state["custom_criteria_config"] = {}
        for k in list(st.session_state.keys()):
            if k.startswith(("manual_w_", "type_", "roc_r_", "roc_type_", "ent_type_")):
                st.session_state.pop(k, None)
        st.rerun()

    active_method, weights, types, extra_info = get_criteria_settings(df, criteria_cols)
    st.markdown("---")
    st.subheader(f"Ringkasan Bobot Aktif ({active_method})")
    summary_df = pd.DataFrame({"Kriteria": criteria_cols, "Tipe": types, "Bobot": weights, "Persentase (%)": weights * 100})

    col_l, col_r = st.columns([1.1, 1])
    with col_l:
        show_df(
            summary_df, hide_index=True,
            column_config={
                "Bobot": st.column_config.NumberColumn(format="%.4f"),
                "Persentase (%)": st.column_config.NumberColumn(format="%.2f%%"),
            },
        )
        if extra_info is not None:
            st.caption("Detail perhitungan bobot:")
            show_df(extra_info, hide_index=True)
    with col_r:
        fig = px.pie(summary_df, names="Kriteria", values="Bobot", hole=0.45, color_discrete_sequence=px.colors.qualitative.Set2)
        fig.update_layout(margin=dict(t=20, b=20, l=10, r=10), height=320)
        fig.update_traces(textposition="inside", textinfo="percent")
        show_chart(fig)


def page_method(results: Dict[str, object], weight_method: str) -> None:
    st.title("Metodologi TOPSIS")
    st.caption(f"Tahapan perhitungan dari matriks keputusan (X) hingga nilai preferensi akhir (Vi) menggunakan pembobotan {weight_method}.")
    rows_preview = st.slider("Jumlah baris pratinjau per matriks", 10, 100, 20, 10)

    tabs = st.tabs(["1. Matriks Keputusan (X)", "2. Normalisasi (R)", "3. Terbobot (Y)", "4. Solusi Ideal (A+ / A-)", "5. Jarak & Preferensi (Vi)"])
    with tabs[0]:
        st.latex(r"X = \begin{bmatrix} x_{11} & x_{12} & \cdots & x_{1n} \\ \vdots & \vdots & \ddots & \vdots \\ x_{m1} & x_{m2} & \cdots & x_{mn} \end{bmatrix}")
        show_df(results["matrix_x"].head(rows_preview), hide_index=True)
    with tabs[1]:
        st.latex(r"r_{ij} = \frac{x_{ij}}{\sqrt{\sum_{k=1}^{m} x_{kj}^2}}")
        show_df(results["ideal_summary"][["Kriteria", "Pembagi (√Σx²)"]], hide_index=True, column_config={"Pembagi (√Σx²)": st.column_config.NumberColumn(format="%.6f")})
        show_df(results["matrix_r"].head(rows_preview), hide_index=True)
    with tabs[2]:
        st.latex(r"y_{ij} = w_j \cdot r_{ij}")
        show_df(results["ideal_summary"][["Kriteria", "Tipe", "Bobot"]], hide_index=True, column_config={"Bobot": st.column_config.NumberColumn(format="%.4f")})
        show_df(results["matrix_y"].head(rows_preview), hide_index=True)
    with tabs[3]:
        st.markdown("Untuk kriteria **Benefit**, $A^+$ mengambil nilai maksimum dan $A^-$ nilai minimum; untuk **Cost**, berlaku sebaliknya.")
        st.latex(r"A^+ = (y_1^+, y_2^+, \dots, y_n^+), \quad A^- = (y_1^-, y_2^-, \dots, y_n^-)")
        show_df(
            results["ideal_summary"][["Kriteria", "Tipe", "Bobot", "A+ (Ideal Positif)", "A- (Ideal Negatif)"]],
            hide_index=True,
            column_config={
                "Bobot": st.column_config.NumberColumn(format="%.4f"),
                "A+ (Ideal Positif)": st.column_config.NumberColumn(format="%.6f"),
                "A- (Ideal Negatif)": st.column_config.NumberColumn(format="%.6f"),
            },
        )
    with tabs[4]:
        st.latex(r"D_i^+ = \sqrt{\sum_{j=1}^{n}(y_{ij} - y_j^+)^2}, \quad D_i^- = \sqrt{\sum_{j=1}^{n}(y_{ij} - y_j^-)^2}")
        st.latex(r"V_i = \frac{D_i^-}{D_i^+ + D_i^-}, \quad 0 \le V_i \le 1")
        show_df(
            results["ranking"][["Peringkat", COL_KODE, COL_NAMA, COL_KAB, "D+", "D-", "Skor Vi"]].head(rows_preview),
            hide_index=True,
            column_config={
                "D+": st.column_config.NumberColumn(format="%.6f"),
                "D-": st.column_config.NumberColumn(format="%.6f"),
                "Skor Vi": st.column_config.NumberColumn(format="%.6f"),
            },
        )


def page_learning_center() -> None:
    st.title("Learning Center")
    st.caption("Ringkasan konsep Sistem Pendukung Keputusan (SPK), metode TOPSIS, dan metode pembobotan.")

    with st.expander("Apa itu Sistem Pendukung Keputusan (SPK)?", expanded=True):
        st.markdown("SPK adalah sistem berbasis data yang membantu mengevaluasi banyak alternatif berdasarkan sejumlah kriteria terukur secara terstruktur dan konsisten.")
    with st.expander("Prinsip Dasar Metode TOPSIS", expanded=True):
        st.markdown(
            "**TOPSIS** (*Technique for Order of Preference by Similarity to Ideal Solution*) diperkenalkan oleh Hwang dan Yoon (1981). "
            "Alternatif terbaik dipilih berdasarkan **jarak terdekat ke solusi ideal positif ($A^+$)** sekaligus **jarak terjauh dari solusi ideal negatif ($A^-$)**."
        )
    with st.expander("Kriteria Benefit vs Cost"):
        st.markdown(
            "- **Benefit:** semakin tinggi nilainya semakin baik (misalnya ragam wisata alam, buatan, budaya, dan status desa wisata).\n"
            "- **Cost:** semakin rendah nilainya semakin baik (misalnya biaya, jarak tempuh, atau tingkat risiko)."
        )
    with st.expander("Perbandingan Metode Pembobotan (Manual, ROC, Entropy)"):
        comp = pd.DataFrame(
            [
                ["Manual", "Subjektif", "Bobot ditentukan langsung berdasarkan prioritas kebijakan atau kajian pustaka."],
                ["ROC", "Semi-objektif", "Urutan prioritas kriteria diubah menjadi bobot dengan rumus Rank Order Centroid."],
                ["Entropy", "Objektif", "Bobot dihitung otomatis dari variasi sebaran nilai tiap kriteria pada dataset."],
            ],
            columns=["Metode", "Sifat", "Karakteristik"],
        )
        show_df(comp, hide_index=True)
    with st.expander("Cara Membaca Skor Preferensi (Vi)"):
        st.markdown(
            "- **Vi mendekati 1.0:** dekat dengan solusi ideal positif dan jauh dari kondisi terburuk.\n"
            "- **Vi mendekati 0.0:** cenderung dekat dengan solusi ideal negatif.\n"
            "- **Skor identik (tie):** terjadi jika beberapa alternatif memiliki kombinasi nilai kriteria yang sama persis."
        )


def page_results(results: Dict[str, object], criteria_cols: List[str]) -> None:
    st.title("Hasil Pemeringkatan")
    st.caption("Telusuri peringkat lengkap, filter wilayah, pencarian desa/kelurahan, serta ringkasan Top 5 dan Bottom 5.")
    ranking_df: pd.DataFrame = results["ranking"]

    fc1, fc2, fc3 = st.columns([1.4, 1.4, 1.6])
    kab_opts = ["Semua"] + sorted([str(x) for x in ranking_df[COL_KAB].dropna().unique() if str(x) != "-"])
    kab_sel = fc1.selectbox("Kabupaten / Kota", kab_opts, key="res_kab")
    temp_df = ranking_df if kab_sel == "Semua" else ranking_df[ranking_df[COL_KAB] == kab_sel]
    kec_opts = ["Semua"] + sorted([str(x) for x in temp_df[COL_KEC].dropna().unique() if str(x) != "-"])
    kec_sel = fc2.selectbox("Kecamatan", kec_opts, key="res_kec")
    q_text = fc3.text_input("Cari nama desa / kode", key="res_query")

    filtered = temp_df if kec_sel == "Semua" else temp_df[temp_df[COL_KEC] == kec_sel]
    if q_text.strip():
        mask = (
            filtered[COL_NAMA].astype(str).str.contains(q_text, case=False, na=False)
            | filtered[COL_KODE].astype(str).str.contains(q_text, case=False, na=False)
            | filtered[COL_KEC].astype(str).str.contains(q_text, case=False, na=False)
        )
        filtered = filtered[mask]

    show_cols = ["Peringkat", COL_KODE, COL_NAMA, COL_KEC, COL_KAB] + criteria_cols + ["D+", "D-", "Skor Vi"]
    max_vi = float(max(ranking_df["Skor Vi"].max(), 1e-6))

    st.caption(f"Menampilkan {len(filtered):,} dari {len(ranking_df):,} alternatif.")
    show_df(
        filtered[show_cols], hide_index=True, height=460,
        column_config={
            "D+": st.column_config.NumberColumn(format="%.4f"),
            "D-": st.column_config.NumberColumn(format="%.4f"),
            "Skor Vi": st.column_config.ProgressColumn("Skor Vi", min_value=0.0, max_value=max_vi, format="%.4f"),
        },
    )

    t1, t2 = st.tabs(["Top 5", "Bottom 5"])
    with t1:
        show_df(filtered[show_cols].head(5), hide_index=True)
    with t2:
        show_df(filtered[show_cols].tail(5).sort_values("Peringkat"), hide_index=True)


def page_visualisasi(results: Dict[str, object], criteria_cols: List[str]) -> None:
    st.title("Visualisasi Interaktif")
    st.caption("Analisis visual hasil pemeringkatan, perbandingan radar kriteria, dan sebaran wilayah.")
    ranking_df: pd.DataFrame = results["ranking"]

    tab_bar, tab_radar, tab_wilayah, tab_dist = st.tabs(["Top-N Bar Chart", "Radar Perbandingan", "Analisis Kabupaten/Kota", "Sebaran D+ vs D- & Vi"])

    with tab_bar:
        if len(ranking_df) > 5:
            top_n = st.slider("Jumlah alternatif teratas", 5, min(30, len(ranking_df)), min(15, len(ranking_df)))
        else:
            top_n = len(ranking_df)
        top_df = ranking_df.head(top_n).copy().sort_values("Skor Vi", ascending=True)
        top_df["Label"] = top_df[COL_NAMA] + " (" + top_df[COL_KAB] + ")"
        fig = px.bar(
            top_df, x="Skor Vi", y="Label", color="Skor Vi", color_continuous_scale="Tealgrn", orientation="h",
            text=top_df["Skor Vi"].map(lambda v: f"{v:.4f}"),
            hover_data=["Peringkat", COL_KODE, COL_KEC, "D+", "D-"],
            title=f"Top {top_n} Alternatif Berdasarkan Skor Preferensi (Vi)",
        )
        fig.update_layout(height=max(400, top_n * 28), yaxis_title="", xaxis_title="Skor Vi", coloraxis_showscale=False)
        fig.update_traces(textposition="outside")
        show_chart(fig)

    with tab_radar:
        st.markdown("Perbandingan profil nilai kriteria antar alternatif (dinormalisasi ke skala 0–1 terhadap nilai maksimum tiap kriteria).")
        opts_df = ranking_df.head(min(100, len(ranking_df))).copy()
        opts_df["Display"] = "#" + opts_df["Peringkat"].astype(str) + " " + opts_df[COL_NAMA] + " (" + opts_df[COL_KAB] + ")"
        selected = st.multiselect("Pilih hingga 5 alternatif (dari 100 besar)", opts_df["Display"].tolist(), default=opts_df["Display"].head(3).tolist(), max_selections=5)
        if selected:
            col_max = ranking_df[criteria_cols].max().replace(0, 1.0)
            labels = [c.split(":")[0] if ":" in c else c[:18] for c in criteria_cols]
            fig_r = go.Figure()
            for item in selected:
                row = opts_df[opts_df["Display"] == item].iloc[0]
                vals = [float(row[c]) / float(col_max[c]) for c in criteria_cols]
                fig_r.add_trace(go.Scatterpolar(r=vals + [vals[0]], theta=labels + [labels[0]], fill="toself", name=f"{row[COL_NAMA]} (Vi={row['Skor Vi']:.3f})"))
            fig_r.update_layout(polar=dict(radialaxis=dict(visible=True, range=[0, 1])), height=460, legend=dict(orientation="h", yanchor="bottom", y=-0.2))
            show_chart(fig_r)
        else:
            st.info("Pilih minimal satu alternatif untuk menampilkan grafik radar.")

    with tab_wilayah:
        if ranking_df[COL_KAB].replace("-", np.nan).dropna().empty:
            st.info("Kolom Kabupaten / Kota tidak tersedia pada dataset ini.")
        else:
            kab_stats = (
                ranking_df.groupby(COL_KAB, as_index=False)
                .agg(Jumlah_Desa=(COL_KODE, "count"), Rata_Rata_Vi=("Skor Vi", "mean"), Skor_Tertinggi=("Skor Vi", "max"))
                .sort_values("Rata_Rata_Vi", ascending=False)
            )
            fig_kab = px.bar(kab_stats, x=COL_KAB, y="Rata_Rata_Vi", color="Jumlah_Desa", color_continuous_scale="Blues", hover_data=["Jumlah_Desa", "Skor_Tertinggi"], title="Rata-rata Skor Vi per Kabupaten / Kota")
            fig_kab.update_layout(height=440, xaxis_tickangle=-40, xaxis_title="", yaxis_title="Rata-rata Vi")
            show_chart(fig_kab)
            show_df(
                kab_stats.rename(columns={"Jumlah_Desa": "Jumlah Desa", "Rata_Rata_Vi": "Rata-rata Vi", "Skor_Tertinggi": "Skor Vi Tertinggi"}),
                hide_index=True,
                column_config={"Rata-rata Vi": st.column_config.NumberColumn(format="%.4f"), "Skor Vi Tertinggi": st.column_config.NumberColumn(format="%.4f")},
            )

    with tab_dist:
        c1, c2 = st.columns(2)
        with c1:
            fig_sc = px.scatter(ranking_df, x="D+", y="D-", color="Skor Vi", color_continuous_scale="Viridis", hover_data=["Peringkat", COL_NAMA, COL_KAB, "Skor Vi"], title="Sebaran Jarak Ideal (D+ vs D-)")
            fig_sc.update_layout(height=400)
            show_chart(fig_sc)
        with c2:
            fig_hist = px.histogram(ranking_df, x="Skor Vi", nbins=25, color_discrete_sequence=["#0f766e"], title="Distribusi Nilai Preferensi (Vi)")
            fig_hist.update_layout(height=400, yaxis_title="Jumlah Alternatif")
            show_chart(fig_hist)


def page_export(results: Dict[str, object], weight_method: str) -> None:
    st.title("Export Result")
    st.caption("Unduh hasil pemeringkatan dan detail perhitungan TOPSIS dalam format CSV maupun Excel multi-sheet.")
    ranking_df: pd.DataFrame = results["ranking"]

    c1, c2 = st.columns(2)
    with c1:
        st.markdown('<div class="step-box"><strong>Export CSV (UTF-8)</strong><br>Siap diolah ulang di Python, R, SPSS, atau spreadsheet ringan.</div>', unsafe_allow_html=True)
        st.download_button("Unduh Hasil Ranking (.csv)", ranking_df.to_csv(index=False).encode("utf-8-sig"), "Hasil_Ranking_TOPSIS_Jabar.csv", "text/csv", type="primary")
    with c2:
        st.markdown('<div class="step-box"><strong>Export Excel Multi-Sheet (.xlsx)</strong><br>Berisi sheet <code>Ranking</code>, <code>Ringkasan_Kriteria</code>, <code>Matriks_X</code>, <code>Matriks_R</code>, <code>Matriks_Y</code>, dan <code>Jarak_Preferensi</code>.</div>', unsafe_allow_html=True)
        st.download_button("Unduh Laporan Lengkap (.xlsx)", build_excel_export(results, weight_method), "Hasil_Perhitungan_TOPSIS_Jabar.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")

    st.subheader("Pratinjau Data yang Akan Diunduh")
    show_df(ranking_df.head(15), hide_index=True)


def page_user_guide() -> None:
    st.title("User Guide")
    st.caption("Panduan singkat alur penggunaan aplikasi pemeringkatan desa wisata.")
    steps = [
        ("1. Cek atau Unggah Dataset", "Buka menu **Dataset** untuk memastikan dataset bawaan sudah termuat, atau unggah berkas `.xlsx`/`.csv` lain."),
        ("2. Konfigurasi Kriteria & Bobot", "Buka menu **Kriteria** untuk memilih metode pembobotan (**Manual**, **ROC**, atau **Entropy**) serta tipe kriteria (**Benefit** / **Cost**)."),
        ("3. Tinjau Tahapan Perhitungan", "Buka menu **Method** untuk memverifikasi matriks keputusan (X), normalisasi (R), matriks terbobot (Y), solusi ideal (A+/A-), jarak (D+/D-), dan skor Vi."),
        ("4. Eksplorasi Hasil & Visualisasi", "Gunakan menu **Results** untuk filter wilayah atau pencarian nama desa, dan menu **Visualisasi** untuk grafik bar, radar, wilayah, serta distribusi skor."),
        ("5. Unduh Hasil Akhir", "Buka menu **Export Result** untuk menyimpan tabel pemeringkatan dalam format CSV atau Excel multi-sheet."),
    ]
    for title, desc in steps:
        st.markdown(f'<div class="step-box"><strong>{title}</strong><br>{desc}</div>', unsafe_allow_html=True)


def page_about(source_label: str, total_rows: int) -> None:
    st.title("About")
    st.caption("Informasi aplikasi, cakupan data, dan teknologi yang digunakan.")
    c1, c2 = st.columns([1.3, 1])
    with c1:
        st.subheader("Tentang Aplikasi")
        st.markdown(
            "Aplikasi web **Sistem Pendukung Keputusan (SPK) Desa Wisata Jawa Barat** digunakan untuk "
            "memeringkatkan desa dan kelurahan wisata secara terukur menggunakan metode **TOPSIS**."
        )
        st.markdown(
            f"- **Sumber Data Aktif:** `{source_label}`\n"
            f"- **Jumlah Alternatif:** {total_rows:,} desa/kelurahan\n"
            "- **Kriteria Default:** Ragam Wisata Alam (35%), Ragam Wisata Buatan (20%), "
            "Ragam Wisata Budaya & Tradisi (25%), dan Status Desa Wisata (20%)\n"
            "- **Metode Pembobotan:** Manual, ROC (*Rank Order Centroid*), dan Entropy"
        )
    with c2:
        st.subheader("Pengembang & Teknologi")
        st.markdown(
            "- **Nama:** Akhmad Syahid Nur\n"
            "- **NIM:** 242520083\n"
            "- **Program Studi:** Teknologi Informasi, Fakultas Teknik\n"
            "- **Institusi:** Universitas Muhammadiyah Purworejo\n"
            "- **Teknologi:** Python, Streamlit, Pandas, NumPy, Plotly, OpenPyXL"
        )


# ==============================================================================
# FUNGSI UTAMA
# ==============================================================================
def main() -> None:
    init_state()
    inject_css()

    with st.sidebar:
        st.markdown("## SPK TOPSIS")
        st.caption("Desa Wisata Jawa Barat")
        page = st.radio("Navigasi", MENU_ITEMS, label_visibility="collapsed")
        st.markdown("---")

    df, criteria_cols, source_label = load_active_data()

    with st.sidebar:
        if df is not None and criteria_cols:
            st.caption(f"Dataset: **{len(df):,}** baris • **{len(criteria_cols)}** kriteria")
            st.caption(f"Pembobotan: **{st.session_state.get('weight_method', 'Manual')}**")
        else:
            st.caption("Dataset belum siap.")

    if page == "Dataset":
        page_dataset(df, criteria_cols, source_label)
        return
    if page == "Learning Center":
        page_learning_center()
        return
    if page == "User Guide":
        page_user_guide()
        return

    if df is None or df.empty or not criteria_cols:
        st.warning(f"File dataset `{DEFAULT_DATA_FILE.name}` belum tersedia, kosong, atau kolom kriteria numerik belum terdeteksi. Silakan buka menu **Dataset**.")
        return

    if page == "Kriteria":
        page_kriteria(df, criteria_cols)
        return

    weight_method, weights, types, _ = get_criteria_settings(df, criteria_cols)
    results = compute_topsis(df, criteria_cols, weights, types)

    if page == "Home":
        page_home(results, weight_method, source_label)
    elif page == "Method":
        page_method(results, weight_method)
    elif page == "Results":
        page_results(results, criteria_cols)
    elif page == "Visualisasi":
        page_visualisasi(results, criteria_cols)
    elif page == "Export Result":
        page_export(results, weight_method)
    elif page == "About":
        page_about(source_label, len(df))

    render_footer(results["ranking"])


if __name__ == "__main__":
    main()
    