import re
import unicodedata
import hashlib
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from io import BytesIO
from openpyxl import load_workbook

try:
    from st_aggrid import AgGrid, GridOptionsBuilder, JsCode
    AGGRID_AVAILABLE = True
except Exception:
    AGGRID_AVAILABLE = False

    class JsCode(str):
        def __new__(cls, value=""):
            return str.__new__(cls, value)

from openpyxl.utils import get_column_letter

try:
    from streamlit_sortables import sort_items
    SORTABLES_AVAILABLE = True
except Exception:
    SORTABLES_AVAILABLE = False

# =========================================================
# CONFIG
# =========================================================
st.set_page_config(
    page_title="Farma Market Share | V6 Performance",
    page_icon="💊",
    layout="wide",
    initial_sidebar_state="expanded",
)

PROVIDER_OF_INTEREST = "N C DO REGO"
UPLOAD_HELP = "Envie os arquivos Excel do mercado Farma para montar a análise completa."
PRIMARY_COLOR = "#1446A0"
SECONDARY_COLOR = "#2E7DFF"
ACCENT_COLOR = "#00A896"
DANGER_COLOR = "#D7263D"
GOLD_COLOR = "#C99800"

DEFAULT_FILTERS = [
    "SEGMENTO MERCADO",
    "FABRICANTE",
    "ESTADO",
    "PROVEDOR",
    "MOLECULA",
    "PRODUTO",
    "APRESENTAÇÃO",
    "CANAL",
    "CATEGORIA",
    "TIPO DE PRODUTO",
    "FORMA FARMACÊUTICA",
    "CONCENTRAÇÃO",
    "CIDADE",
    " REGIÃO",
    "TRANSAÇÃO",
]

DETAIL_DIMENSIONS = [
    "FABRICANTE",
    "MOLECULA",
    "PRODUTO",
    "APRESENTAÇÃO",
    "ESTADO",
    "CANAL",
    "PROVEDOR",
    "CIDADE",
    "CATEGORIA",
    "TIPO DE PRODUTO",
    "FORMA FARMACÊUTICA",
    "GRUPO_FABRICANTE",
    "SEGMENTO MERCADO",
    "CT_I",
    "CT_II",
    "CT_III",
    "CT_IV",
]

PERIOD_SORT = {f"MES_{i}": i for i in range(1, 14)}
PERIOD_SORT.update({"YTD_1": 101, "YTD_2": 102, "MAT_1": 103, "MAT_2": 104})


# =========================================================
# STYLE
# =========================================================
def inject_css() -> None:
    st.markdown(
        f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
        html, body, [class*="css"], .stApp {{
            font-family: 'Inter', system-ui, -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
        }}
        .stApp {{
            background: linear-gradient(180deg, #F5F7FB 0%, #EEF3FA 100%);
        }}
        .block-container {{
            padding-top: 1.1rem;
            padding-bottom: 2rem;
            max-width: 96rem;
        }}
        .main-title {{
            font-size: 2rem;
            font-weight: 800;
            color: #102A43;
            margin-bottom: 0.15rem;
            letter-spacing: -0.02em;
        }}
        .subtitle {{
            font-size: 0.98rem;
            color: #486581;
            margin-bottom: 1.15rem;
        }}
        .hero-card {{
            background: linear-gradient(135deg, {PRIMARY_COLOR} 0%, {SECONDARY_COLOR} 100%);
            border-radius: 20px;
            padding: 22px 24px;
            color: white;
            box-shadow: 0 10px 25px rgba(20, 70, 160, 0.20);
            margin-bottom: 1rem;
        }}
        .hero-small {{
            font-size: 0.9rem;
            opacity: 0.92;
            font-weight: 500;
        }}
        .hero-big {{
            font-size: 1.95rem;
            font-weight: 800;
            margin-top: 0.2rem;
            letter-spacing: -0.03em;
        }}
        .section-label {{
            font-size: 1.05rem;
            font-weight: 700;
            color: #102A43;
            margin-top: 0.35rem;
            margin-bottom: 0.55rem;
        }}
        div[data-testid="stMetric"] {{
            background: white;
            border: 1px solid #E6ECF5;
            border-radius: 18px;
            padding: 14px 16px;
            box-shadow: 0 8px 22px rgba(16, 42, 67, 0.06);
            min-height: 128px;
        }}
        div[data-testid="stMetricLabel"] p {{
            font-size: 0.88rem !important;
            font-weight: 600 !important;
            color: #486581 !important;
        }}
        div[data-testid="stMetricValue"] {{
            font-size: 1.55rem !important;
            font-weight: 800 !important;
            color: #102A43 !important;
            letter-spacing: -0.03em;
        }}
        div[data-testid="stMetricDelta"] {{
            font-size: 0.88rem !important;
            font-weight: 700 !important;
        }}
        .insight-box {{
            background: white;
            border: 1px solid #E6ECF5;
            border-left: 6px solid {ACCENT_COLOR};
            border-radius: 16px;
            padding: 14px 16px;
            color: #243B53;
            box-shadow: 0 6px 18px rgba(16, 42, 67, 0.05);
        }}
        .note-box {{
            background: #FFF9E8;
            border: 1px solid #F5E3A0;
            border-radius: 14px;
            padding: 12px 14px;
            color: #5F4B00;
        }}
        .mini-help {{
            font-size: 0.85rem;
            color: #486581;
            margin-top: -0.15rem;
            margin-bottom: 0.55rem;
        }}
        section[data-testid="stSidebar"] {{
            background: linear-gradient(180deg, #0F172A 0%, #111827 100%) !important;
            border-right: 1px solid rgba(255,255,255,0.08);
        }}
        section[data-testid="stSidebar"] * {{
            color: #E5E7EB !important;
        }}
        section[data-testid="stSidebar"] .stRadio label,
        section[data-testid="stSidebar"] .stCheckbox label,
        section[data-testid="stSidebar"] .stMultiSelect label,
        section[data-testid="stSidebar"] .stSelectbox label,
        section[data-testid="stSidebar"] .stTextInput label,
        section[data-testid="stSidebar"] .stNumberInput label,
        section[data-testid="stSidebar"] .stDateInput label,
        section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
        section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] li,
        section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] span {{
            color: #E5E7EB !important;
        }}
        section[data-testid="stSidebar"] .stSelectbox div[data-baseweb="select"] > div,
        section[data-testid="stSidebar"] .stMultiSelect div[data-baseweb="select"] > div,
        section[data-testid="stSidebar"] .stTextInput input,
        section[data-testid="stSidebar"] .stNumberInput input,
        section[data-testid="stSidebar"] .stDateInput input {{
            background: rgba(255,255,255,0.08) !important;
            color: #F9FAFB !important;
            border: 1px solid rgba(255,255,255,0.14) !important;
        }}
        section[data-testid="stSidebar"] .stSelectbox svg,
        section[data-testid="stSidebar"] .stMultiSelect svg,
        section[data-testid="stSidebar"] .stRadio svg,
        section[data-testid="stSidebar"] .stCheckbox svg {{
            fill: #E5E7EB !important;
            color: #E5E7EB !important;
        }}
        section[data-testid="stSidebar"] .stButton > button,
        section[data-testid="stSidebar"] .stDownloadButton > button {{
            background: rgba(255,255,255,0.10) !important;
            color: #F9FAFB !important;
            border: 1px solid rgba(255,255,255,0.15) !important;
        }}
        section[data-testid="stSidebar"] .stButton > button:hover,
        section[data-testid="stSidebar"] .stDownloadButton > button:hover {{
            background: rgba(255,255,255,0.16) !important;
            border-color: rgba(255,255,255,0.22) !important;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


# =========================================================
# FORMATTERS
# =========================================================
def normalize_text(value) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return text.upper()


def safe_slug(text: str) -> str:
    text = normalize_text(text)
    text = re.sub(r"[^A-Z0-9]+", "_", text).strip("_")
    return text.lower()


def fmt_int(x) -> str:
    try:
        return f"{float(x):,.0f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(x)


def fmt_money(x) -> str:
    try:
        return "R$ " + f"{float(x):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(x)


def fmt_pct(x) -> str:
    try:
        return f"{float(x):.2%}".replace(".", ",")
    except Exception:
        return str(x)


def fmt_num(x, decimals: int = 1) -> str:
    try:
        val = float(x)
        if np.isnan(val) or np.isinf(val):
            return "-"
        pattern = f"{{:,.{int(decimals)}f}}"
        return pattern.format(val).replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(x)


def fmt_delta_pp(x: float) -> str:
    return f"{x:+.2f} p.p.".replace(".", ",")


def parse_share_value(x):
    try:
        if x is None:
            return np.nan
        if isinstance(x, str):
            raw = x.strip()
            if raw == "":
                return np.nan
            had_percent = "%" in raw
            raw = raw.replace("%", "").strip()
            # heuristic for pt-BR vs en-US decimal/thousands
            if "," in raw and "." in raw:
                if raw.rfind(",") > raw.rfind("."):
                    raw = raw.replace(".", "").replace(",", ".")
                else:
                    raw = raw.replace(",", "")
            elif "," in raw:
                raw = raw.replace(".", "").replace(",", ".")
            else:
                # raw may already be 0.23 or 23.5 or 23
                pass
            val = float(raw)
            if had_percent or abs(val) > 1:
                val = val / 100.0
            return val
        val = float(x)
        if np.isnan(val) or np.isinf(val):
            return np.nan
        if abs(val) > 1:
            val = val / 100.0
        return val
    except Exception:
        return np.nan


def normalize_share_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for col in out.columns:
        col_lower = str(col).strip().lower()
        if "share" in col_lower and "estoque_share_alerta" not in col_lower and "alerta estoque x share" not in col_lower:
            out[col] = out[col].apply(parse_share_value)
    return out



def display_metric_value(value: float, metric: str) -> str:
    return fmt_int(value) if metric == "Unidades" else fmt_money(value)


# =========================================================
# EXTRACT PERIOD LABELS
# =========================================================
def infer_segment_from_filename(path: Path) -> str:
    stem = path.stem.upper()
    if "GENER" in stem:
        return "Genericos"
    if "SIMILAR" in stem:
        return "Similares"
    if "NMED" in stem:
        return "NMed"
    if "REF" in stem:
        return "Referencias"
    return "Outros"


def extract_labels_from_summary_sheet(xlsx_path: Path, sheet_name: str = "Unidades_br") -> Dict[str, str]:
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb[sheet_name]
    header_row = next(ws.iter_rows(min_row=10, max_row=10, min_col=1, max_col=18, values_only=True))
    raw_periods = list(header_row[1:18])
    metric_keys = [
        "MES_1", "MES_2", "MES_3", "MES_4", "MES_5", "MES_6", "MES_7",
        "MES_8", "MES_9", "MES_10", "MES_11", "MES_12", "MES_13",
        "YTD_1", "YTD_2", "MAT_1", "MAT_2",
    ]
    labels = {}
    for key, label in zip(metric_keys, raw_periods):
        labels[key] = str(label) if label is not None else key
    return labels


# =========================================================
# DATA PREP
# =========================================================
def clean_column_names(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c) for c in df.columns]
    if "REGIÃO" in df.columns and " REGIÃO" not in df.columns:
        df[" REGIÃO"] = df["REGIÃO"]
    return df


@st.cache_data(show_spinner=False)
def file_signature(paths: List[str]) -> str:
    parts = []
    for p in paths:
        path_obj = Path(p)
        try:
            stat = path_obj.stat()
            parts.append(f"{path_obj.resolve()}|{int(stat.st_mtime)}|{stat.st_size}")
        except Exception:
            parts.append(str(path_obj))
    return hashlib.md5("||".join(parts).encode("utf-8")).hexdigest()


@st.cache_data(show_spinner=False)
def path_signature(path: str) -> str:
    path_obj = Path(path)
    try:
        stat = path_obj.stat()
        base = f"{path_obj.resolve()}|{int(stat.st_mtime)}|{stat.st_size}"
    except Exception:
        base = str(path_obj)
    return hashlib.md5(base.encode("utf-8")).hexdigest()


def read_single_workbook(xlsx_path: Path) -> pd.DataFrame:
    labels = extract_labels_from_summary_sheet(xlsx_path)
    df = pd.read_excel(xlsx_path, sheet_name="FONTE")
    df = clean_column_names(df)

    df["PROVEDOR"] = df.get("PROVEDOR", "(vazio)").fillna("(vazio)")
    df["SEGMENTO_ARQUIVO"] = infer_segment_from_filename(Path(xlsx_path))
    df["ARQUIVO_ORIGEM"] = Path(xlsx_path).name
    if "SEGMENTO MERCADO" not in df.columns:
        df["SEGMENTO MERCADO"] = df["SEGMENTO_ARQUIVO"]

    df["GRUPO_PROVEDOR"] = np.where(
        df["PROVEDOR"].astype(str).str.upper().eq(PROVIDER_OF_INTEREST),
        PROVIDER_OF_INTEREST,
        "OUTROS",
    )

    month_unit_cols = [f"MES_{i}_UNID" for i in range(1, 14)]
    month_value_cols = [f"MES_{i}_REAIS" for i in range(1, 14)]
    static_acc_cols = [
        "YTD_1_UNID", "YTD_2_UNID", "MAT_1_UNID", "MAT_2_UNID",
        "YTD_1_REAIS", "YTD_2_REAIS", "MAT_1_REAIS", "MAT_2_REAIS",
    ]

    id_vars = [c for c in df.columns if c not in (month_unit_cols + month_value_cols + static_acc_cols)]

    units_long = df.melt(
        id_vars=id_vars,
        value_vars=month_unit_cols,
        var_name="METRICA_UNID",
        value_name="UNIDADES",
    )
    values_long = df.melt(
        id_vars=id_vars,
        value_vars=month_value_cols,
        var_name="METRICA_REAIS",
        value_name="VALOR",
    )

    units_long["IDX"] = units_long["METRICA_UNID"].str.extract(r"MES_(\d+)_UNID").astype(int)
    values_long["IDX"] = values_long["METRICA_REAIS"].str.extract(r"MES_(\d+)_REAIS").astype(int)

    monthly = units_long.merge(
        values_long[id_vars + ["IDX", "VALOR"]],
        on=id_vars + ["IDX"],
        how="left",
    )
    monthly["PERIODO_CHAVE"] = monthly["IDX"].map(lambda i: f"MES_{i}")
    monthly["PERIODO_LABEL"] = monthly["PERIODO_CHAVE"].map(labels)
    monthly["TIPO_PERIODO"] = "MENSAL"

    acc_parts = []
    for unid_col, reais_col, key in [
        ("YTD_1_UNID", "YTD_1_REAIS", "YTD_1"),
        ("YTD_2_UNID", "YTD_2_REAIS", "YTD_2"),
        ("MAT_1_UNID", "MAT_1_REAIS", "MAT_1"),
        ("MAT_2_UNID", "MAT_2_REAIS", "MAT_2"),
    ]:
        temp = df[id_vars].copy()
        temp["UNIDADES"] = pd.to_numeric(df[unid_col], errors="coerce").fillna(0)
        temp["VALOR"] = pd.to_numeric(df[reais_col], errors="coerce").fillna(0)
        temp["PERIODO_CHAVE"] = key
        temp["PERIODO_LABEL"] = labels.get(key, key)
        temp["TIPO_PERIODO"] = "ACUMULADO"
        acc_parts.append(temp)

    acc_df = pd.concat(acc_parts, ignore_index=True)

    final = pd.concat([
        monthly[id_vars + ["UNIDADES", "VALOR", "PERIODO_CHAVE", "PERIODO_LABEL", "TIPO_PERIODO"]],
        acc_df[id_vars + ["UNIDADES", "VALOR", "PERIODO_CHAVE", "PERIODO_LABEL", "TIPO_PERIODO"]],
    ], ignore_index=True)

    final["UNIDADES"] = pd.to_numeric(final["UNIDADES"], errors="coerce").fillna(0)
    final["VALOR"] = pd.to_numeric(final["VALOR"], errors="coerce").fillna(0)
    final["PERIODO_ORDEM"] = final["PERIODO_CHAVE"].map(PERIOD_SORT)
    final["SKU_CHAVE"] = final.apply(
        lambda r: " | ".join([
            str(r.get("PRODUTO", "")),
            str(r.get("APRESENTAÇÃO", "")),
            str(r.get("EAN", "")),
        ]),
        axis=1,
    )
    return final


@st.cache_data(show_spinner=False)
def load_data_from_paths(paths: List[str]) -> pd.DataFrame:
    signature = file_signature(paths)
    cache_dir = Path(".streamlit_cache_v6")
    cache_dir.mkdir(exist_ok=True)
    cache_file = cache_dir / f"farma_base_{signature}.parquet"
    if cache_file.exists():
        try:
            return pd.read_parquet(cache_file)
        except Exception:
            pass

    frames = [read_single_workbook(Path(p)) for p in paths]
    df = pd.concat(frames, ignore_index=True)
    try:
        df.to_parquet(cache_file, index=False)
    except Exception:
        pass
    return df


@st.cache_data(show_spinner=False)
def load_data_from_uploaded(files) -> pd.DataFrame:
    temp_dir = Path(".streamlit_temp_data_v2")
    temp_dir.mkdir(exist_ok=True)
    paths = []
    for up in files:
        save_path = temp_dir / up.name
        save_path.write_bytes(up.getbuffer())
        paths.append(str(save_path))
    return load_data_from_paths(paths)


@st.cache_data(show_spinner=False)
def load_stock_from_path(path: str) -> pd.DataFrame:
    signature = path_signature(path)
    cache_dir = Path(".streamlit_cache_v6")
    cache_dir.mkdir(exist_ok=True)
    cache_file = cache_dir / f"farma_stock_{signature}.parquet"
    if cache_file.exists():
        try:
            return pd.read_parquet(cache_file)
        except Exception:
            pass

    stock = pd.read_csv(path, encoding="utf-8-sig")
    prepared = prepare_stock_dataframe(stock)
    try:
        prepared.to_parquet(cache_file, index=False)
    except Exception:
        pass
    return prepared


@st.cache_data(show_spinner=False)
def load_stock_from_uploaded(uploaded_file) -> pd.DataFrame:
    temp_dir = Path(".streamlit_temp_data_v2")
    temp_dir.mkdir(exist_ok=True)
    save_path = temp_dir / uploaded_file.name
    save_path.write_bytes(uploaded_file.getbuffer())
    return load_stock_from_path(str(save_path))


@st.cache_data(show_spinner=False)
def prepare_stock_dataframe(stock: pd.DataFrame) -> pd.DataFrame:
    stock = stock.copy()
    stock.columns = [str(c).strip() for c in stock.columns]
    rename_candidates = {
        "Descricao": "Descrição",
        "descricao": "Descrição",
        "descricao_produto": "Descrição",
        "EstoqueDisponivel": "estoqueDisponivel",
    }
    stock = stock.rename(columns={k: v for k, v in rename_candidates.items() if k in stock.columns})
    for col in ["EAN", "cdProduto", "Descrição", "Marca", "Fornecedor"]:
        if col not in stock.columns:
            stock[col] = ""
    stock["EAN"] = stock["EAN"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    for col in ["qtdEstoque", "qtdReservada", "qtdBloqueada", "estoqueDisponivel"]:
        if col not in stock.columns:
            stock[col] = 0
        stock[col] = pd.to_numeric(stock[col], errors="coerce").fillna(0)
    stock["Descrição"] = stock["Descrição"].astype(str).str.strip()
    agg = (
        stock.groupby("EAN", dropna=False)[["qtdEstoque", "qtdReservada", "qtdBloqueada", "estoqueDisponivel"]]
        .sum()
        .reset_index()
    )
    return agg


@st.cache_data(show_spinner=False)
def merge_stock_into_grid(grid_df: pd.DataFrame, base_df: pd.DataFrame, stock_df: Optional[pd.DataFrame], row_fields: List[str]) -> pd.DataFrame:
    if stock_df is None or stock_df.empty or grid_df.empty:
        return grid_df

    work = base_df.copy()
    if "EAN" not in work.columns:
        return grid_df

    helper_cols = [c for c in ["EAN", "PRODUTO", "APRESENTAÇÃO"] if c in work.columns]
    merge_keys = [c for c in row_fields if c in work.columns]
    map_cols = list(dict.fromkeys(merge_keys + helper_cols))
    item_map = work[map_cols].drop_duplicates().copy()

    def _normalize_merge_key(series: pd.Series) -> pd.Series:
        return (
            series.astype(str)
            .str.replace(r"\.0$", "", regex=True)
            .str.strip()
            .replace({"nan": "", "None": "", "<NA>": ""})
        )

    item_map["EAN"] = _normalize_merge_key(item_map["EAN"])
    stock_work = stock_df.copy()
    stock_work["EAN"] = _normalize_merge_key(stock_work["EAN"])

    stock_merge = item_map.merge(stock_work, on="EAN", how="left")
    stock_group = (
        stock_merge.groupby(merge_keys, dropna=False)[["qtdEstoque", "qtdReservada", "qtdBloqueada", "estoqueDisponivel"]]
        .sum()
        .reset_index()
    )

    out = grid_df.copy()
    join_keys = [c for c in merge_keys if c in stock_group.columns and c in out.columns]
    for key in join_keys:
        out[key] = _normalize_merge_key(out[key])
        stock_group[key] = _normalize_merge_key(stock_group[key])

    out = out.merge(stock_group, on=join_keys, how="left")
    for c in ["qtdEstoque", "qtdReservada", "qtdBloqueada", "estoqueDisponivel"]:
        if c in out.columns:
            out[c] = pd.to_numeric(out[c], errors="coerce").fillna(0)

    cols = list(out.columns)
    insert_after = "APRESENTAÇÃO" if "APRESENTAÇÃO" in cols else (row_fields[-1] if row_fields else None)
    stock_cols = [c for c in ["estoqueDisponivel", "qtdEstoque", "qtdReservada", "qtdBloqueada"] if c in cols]
    for c in stock_cols:
        cols.remove(c)
    if insert_after and insert_after in cols:
        idx = cols.index(insert_after) + 1
    else:
        idx = min(len(cols), 4)
    for c in reversed(stock_cols):
        cols.insert(idx, c)
    return out[cols]




def classify_stock_share_alert(share: float, days_stock: float, share_high: float, share_medium: float, low_days: float, high_days: float) -> str:
    if share >= share_high and days_stock >= high_days:
        return "Oportunidade: share alto + estoque alto"
    if share >= share_high and 0 < days_stock < low_days:
        return "Risco: share alto + estoque baixo"
    if share < share_medium and days_stock >= high_days:
        return "Risco: share baixo + estoque alto"
    if share < share_medium and 0 < days_stock < low_days:
        return "Atenção: share baixo + estoque curto"
    if share >= share_medium and days_stock >= high_days:
        return "Monitorar: boa cobertura"
    if share >= share_medium and 0 < days_stock < low_days:
        return "Atenção: cobertura apertada"
    if days_stock == 0 and share > 0:
        return "Crítico: sem estoque com venda"
    return "Monitorar"


@st.cache_data(show_spinner=False)
def enrich_grid_with_stock_diagnostics(
    grid_df: pd.DataFrame,
    base_df: pd.DataFrame,
    row_fields: List[str],
    current_period_key: Union[str, List[str], Tuple[str, ...]],
    share_high: float = 0.20,
    share_medium: float = 0.10,
    low_days: float = 30.0,
    high_days: float = 90.0,
) -> pd.DataFrame:
    if grid_df.empty:
        return grid_df

    safe_fields = [c for c in row_fields if c in base_df.columns]
    if not safe_fields:
        safe_fields = [c for c in ["PRODUTO", "APRESENTAÇÃO", "EAN"] if c in base_df.columns]

    def _get_units_table(period_key: Union[str, List[str], Tuple[str, ...]], prefix: str) -> pd.DataFrame:
        if isinstance(period_key, (list, tuple, set)):
            temp = base_df[base_df["PERIODO_CHAVE"].isin(list(period_key))].copy()
        else:
            temp = base_df[base_df["PERIODO_CHAVE"] == period_key].copy()
        if temp.empty:
            return pd.DataFrame(columns=safe_fields + [f"{prefix}_NCDR_UNID", f"{prefix}_MERCADO_UNID"])
        snap = summarize_market(temp, "Unidades", safe_fields)
        return snap.rename(columns={
            PROVIDER_OF_INTEREST: f"{prefix}_NCDR_UNID",
            "MERCADO_TOTAL": f"{prefix}_MERCADO_UNID",
            "OUTROS": f"{prefix}_OUTROS_UNID",
            "MARKET_SHARE": f"{prefix}_SHARE_UNID",
        })

    current_units = _get_units_table(current_period_key, "PERIODO")
    mat_units = _get_units_table("MAT_1", "MAT_ATUAL")
    ytd_units = _get_units_table("YTD_1", "YTD_ATUAL")

    def _coerce_merge_key_series(series: pd.Series) -> pd.Series:
        if pd.api.types.is_numeric_dtype(series):
            series = series.astype("Int64").astype(str)
        else:
            series = series.astype(str)
        return (
            series
            .str.replace(r"\\.0$", "", regex=True)
            .str.strip()
            .replace({"<NA>": "", "nan": "", "None": "", "NaT": ""})
        )

    out = grid_df.copy()
    for aux in [current_units, mat_units, ytd_units]:
        merge_keys = [c for c in safe_fields if c in aux.columns and c in out.columns]
        if merge_keys and len(aux) > 0:
            out = out.copy()
            aux = aux.copy()
            for key in merge_keys:
                out[key] = _coerce_merge_key_series(out[key])
                aux[key] = _coerce_merge_key_series(aux[key])
            out = out.merge(aux, on=merge_keys, how="left")

    for col in [
        "PERIODO_NCDR_UNID", "PERIODO_MERCADO_UNID",
        "MAT_ATUAL_NCDR_UNID", "MAT_ATUAL_MERCADO_UNID",
        "YTD_ATUAL_NCDR_UNID", "YTD_ATUAL_MERCADO_UNID",
        "estoqueDisponivel", "qtdEstoque", "qtdReservada", "qtdBloqueada"
    ]:
        if col in out.columns:
            out[col] = pd.to_numeric(out[col], errors="coerce").fillna(0)

    consumo_base = np.where(out.get("MAT_ATUAL_NCDR_UNID", 0) > 0, out.get("MAT_ATUAL_NCDR_UNID", 0) / 12.0, 0)
    fallback_ytd = np.where((consumo_base == 0) & (out.get("YTD_ATUAL_NCDR_UNID", 0) > 0), out.get("YTD_ATUAL_NCDR_UNID", 0) / 12.0, consumo_base)
    consumo_mensal = np.where(fallback_ytd > 0, fallback_ytd, np.where(out.get("PERIODO_NCDR_UNID", 0) > 0, out.get("PERIODO_NCDR_UNID", 0), 0))
    out["VENDA_MEDIA_MENSAL_NCDR_UNID"] = consumo_mensal
    out["COBERTURA_ESTOQUE_MESES"] = np.where(consumo_mensal > 0, out.get("estoqueDisponivel", 0) / consumo_mensal, np.nan)
    out["DIAS_ESTOQUE_ESTIMADOS"] = out["COBERTURA_ESTOQUE_MESES"] * 30
    share_col = "MARKET_SHARE"
    if "MAT_ATUAL_MARKET_SHARE" in out.columns:
        share_col = "MAT_ATUAL_MARKET_SHARE"
    elif "YTD_ATUAL_MARKET_SHARE" in out.columns:
        share_col = "YTD_ATUAL_MARKET_SHARE"
    out["ESTOQUE_SHARE_ALERTA"] = [
        classify_stock_share_alert(float(share), float(days) if pd.notna(days) else 0.0, share_high, share_medium, low_days, high_days)
        for share, days in zip(out.get(share_col, pd.Series([0]*len(out))), out["DIAS_ESTOQUE_ESTIMADOS"])
    ]
    out["ESTOQUE_SHARE_SCORE"] = (
        np.where(out["ESTOQUE_SHARE_ALERTA"].str.contains("Oportunidade"), 2,
        np.where(out["ESTOQUE_SHARE_ALERTA"].str.contains("Monitorar"), 1,
        np.where(out["ESTOQUE_SHARE_ALERTA"].str.contains("Atenção"), -1, -2)))
    )

    cols = list(out.columns)
    extra_cols = [c for c in ["VENDA_MEDIA_MENSAL_NCDR_UNID", "COBERTURA_ESTOQUE_MESES", "DIAS_ESTOQUE_ESTIMADOS", "ESTOQUE_SHARE_ALERTA"] if c in cols]
    for c in extra_cols:
        cols.remove(c)
    insert_after = "estoqueDisponivel" if "estoqueDisponivel" in cols else ("APRESENTAÇÃO" if "APRESENTAÇÃO" in cols else cols[min(len(cols)-1, 0)])
    idx = cols.index(insert_after) + 1 if insert_after in cols else len(cols)
    for c in reversed(extra_cols):
        cols.insert(idx, c)
    return out[cols]


@st.cache_data(show_spinner=False)
def build_opportunity_risk_table(
    df: pd.DataFrame,
    row_fields: List[str],
    current_period_key: Union[str, List[str], Tuple[str, ...]],
    stock_df: Optional[pd.DataFrame],
    share_high: float,
    share_medium: float,
    low_days: float,
    high_days: float,
    top_n: int = 1000,
) -> pd.DataFrame:
    period_keys = list(current_period_key) if isinstance(current_period_key, (list, tuple, set)) else [current_period_key]
    base_current = build_item_grid_table_for_periods(df, "Unidades", tuple(period_keys), tuple(row_fields), top_n=top_n, sort_by="MERCADO_TOTAL")
    base_current = merge_stock_into_grid(base_current, df[df["PERIODO_CHAVE"].isin(period_keys)], stock_df, row_fields)
    base_current = enrich_grid_with_stock_diagnostics(base_current, df, row_fields, current_period_key, share_high, share_medium, low_days, high_days)
    if "MARKET_SHARE" in base_current.columns:
        base_current["MARKET_SHARE_PP"] = base_current["MARKET_SHARE"] * 100
    return base_current.sort_values(["ESTOQUE_SHARE_SCORE", "MERCADO_TOTAL"], ascending=[True, False]).reset_index(drop=True)


@st.cache_data(show_spinner=False)
def summarize_opportunity_risk(table: pd.DataFrame) -> pd.DataFrame:
    if table.empty or "ESTOQUE_SHARE_ALERTA" not in table.columns:
        return pd.DataFrame(columns=["Diagnóstico", "Itens", "Estoque Disponível", "Mercado Total", "N C do Rego"])
    out = (
        table.groupby("ESTOQUE_SHARE_ALERTA", dropna=False)[["estoqueDisponivel", "MERCADO_TOTAL", PROVIDER_OF_INTEREST]]
        .sum()
        .reset_index()
        .rename(columns={
            "ESTOQUE_SHARE_ALERTA": "Diagnóstico",
            "estoqueDisponivel": "Estoque Disponível",
            "MERCADO_TOTAL": "Mercado Total",
            PROVIDER_OF_INTEREST: "N C do Rego",
        })
    )
    counts = table.groupby("ESTOQUE_SHARE_ALERTA", dropna=False).size().reset_index(name="Itens")
    out = out.merge(counts, left_on="Diagnóstico", right_on="ESTOQUE_SHARE_ALERTA", how="left").drop(columns=["ESTOQUE_SHARE_ALERTA"])
    return out[["Diagnóstico", "Itens", "Estoque Disponível", "Mercado Total", "N C do Rego"]].sort_values("Itens", ascending=False)


def get_alert_style_jscode() -> JsCode:
    return JsCode("""
    function(params) {
        const v = (params.value || '').toString();
        if (v.includes('Oportunidade')) { return {backgroundColor: '#E8F5E9', color: '#1B5E20', fontWeight: '700'}; }
        if (v.includes('Monitorar')) { return {backgroundColor: '#E3F2FD', color: '#0D47A1', fontWeight: '700'}; }
        if (v.includes('Atenção')) { return {backgroundColor: '#FFF8E1', color: '#8D6E00', fontWeight: '700'}; }
        if (v.includes('Risco') || v.includes('Crítico')) { return {backgroundColor: '#FFEBEE', color: '#B71C1C', fontWeight: '700'}; }
        return {};
    }
    """)


@st.cache_data(show_spinner=False)
def build_subtotal_table(df: pd.DataFrame, metric: str, period_key: str, dimension: str, stock_df: Optional[pd.DataFrame] = None) -> pd.DataFrame:
    table = build_item_grid_table(df, metric, period_key, [dimension], top_n=10000, sort_by="MERCADO_TOTAL")
    if stock_df is not None and not stock_df.empty and dimension in ["FABRICANTE", "MOLECULA"]:
        table = merge_stock_into_grid(table, df[df["PERIODO_CHAVE"] == period_key], stock_df, [dimension])
    return table


def dataframes_to_excel_bundle(sheets: Dict[str, pd.DataFrame]) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            safe_name = str(name)[:31]
            frame.to_excel(writer, index=False, sheet_name=safe_name)
            ws = writer.book[safe_name]
            ws.freeze_panes = "A2"
            for col_cells in ws.columns:
                max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
                ws.column_dimensions[col_cells[0].column_letter].width = min(max(max_len + 2, 10), 32)
    output.seek(0)
    return output.getvalue()


def render_bundle_export_button(sheets: Dict[str, pd.DataFrame], file_prefix: str, label: str) -> None:
    st.download_button(
        label,
        data=dataframes_to_excel_bundle(sheets),
        file_name=f"{file_prefix}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# =========================================================
# BUSINESS CALCULATIONS
# =========================================================
@st.cache_data(show_spinner=False)
def apply_filters(df: pd.DataFrame, filters: Dict[str, List[str]]) -> pd.DataFrame:
    out = df.copy()
    for col, selected in filters.items():
        if selected and "__TODOS__" not in selected:
            out = out[out[col].astype(str).isin(selected)]
    return out


@st.cache_data(show_spinner=False)
def summarize_market(df: pd.DataFrame, metric: str, group_fields: List[str]) -> pd.DataFrame:
    metric_col = "UNIDADES" if metric == "Unidades" else "VALOR"
    grouped = (
        df.groupby(group_fields + ["GRUPO_PROVEDOR"], dropna=False)[metric_col]
        .sum()
        .reset_index()
    )
    pivot = grouped.pivot_table(
        index=group_fields,
        columns="GRUPO_PROVEDOR",
        values=metric_col,
        aggfunc="sum",
        fill_value=0,
    ).reset_index()

    for needed in [PROVIDER_OF_INTEREST, "OUTROS"]:
        if needed not in pivot.columns:
            pivot[needed] = 0.0

    pivot["MERCADO_TOTAL"] = pivot[PROVIDER_OF_INTEREST] + pivot["OUTROS"]
    pivot["MARKET_SHARE"] = np.where(
        pivot["MERCADO_TOTAL"] > 0,
        pivot[PROVIDER_OF_INTEREST] / pivot["MERCADO_TOTAL"],
        0.0,
    )
    return pivot


@st.cache_data(show_spinner=False)
def summarize_entity_share(df: pd.DataFrame, metric: str, entity_col: str) -> pd.DataFrame:
    metric_col = "UNIDADES" if metric == "Unidades" else "VALOR"
    if entity_col not in df.columns:
        return pd.DataFrame(columns=["RANK", entity_col, "VENDA_PLAYER", "MERCADO_TOTAL", "SHARE_PLAYER"])
    work = df[[entity_col, metric_col]].copy()
    work[entity_col] = work[entity_col].fillna("(vazio)").astype(str).str.strip()
    grouped = (
        work.groupby(entity_col, dropna=False)[metric_col]
        .sum()
        .reset_index()
        .rename(columns={metric_col: "VENDA_PLAYER"})
    )
    total = float(grouped["VENDA_PLAYER"].sum())
    grouped["MERCADO_TOTAL"] = total
    grouped["SHARE_PLAYER"] = np.where(
        grouped["MERCADO_TOTAL"] > 0,
        grouped["VENDA_PLAYER"] / grouped["MERCADO_TOTAL"],
        0.0,
    )
    grouped = grouped.sort_values(["VENDA_PLAYER", entity_col], ascending=[False, True]).reset_index(drop=True)
    grouped["RANK"] = np.arange(1, len(grouped) + 1)
    return grouped[["RANK", entity_col, "VENDA_PLAYER", "MERCADO_TOTAL", "SHARE_PLAYER"]]


@st.cache_data(show_spinner=False)
def build_mounted_market_for_entity(
    df: pd.DataFrame,
    entity_col: str,
    target_entity: str,
    market_fields: Tuple[str, ...],
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    if entity_col not in df.columns:
        empty = df.iloc[0:0].copy()
        return empty, pd.DataFrame(columns=list(market_fields))
    work = df.copy()
    work[entity_col] = work[entity_col].fillna("(vazio)").astype(str).str.strip()
    target_base = work[work[entity_col] == str(target_entity)].copy()
    safe_fields = [c for c in market_fields if c in work.columns]
    if target_base.empty:
        empty = work.iloc[0:0].copy()
        return empty, pd.DataFrame(columns=safe_fields)
    if not safe_fields:
        return work.copy(), pd.DataFrame()
    combos = target_base[safe_fields].drop_duplicates()
    mounted = work.merge(combos, on=safe_fields, how="inner")
    return mounted, combos


@st.cache_data(show_spinner=False)
def build_entity_breakdown_table(
    df: pd.DataFrame,
    metric: str,
    entity_col: str,
    target_entity: str,
    breakdown_fields: Tuple[str, ...],
    top_n: int = 1000,
) -> pd.DataFrame:
    metric_col = "UNIDADES" if metric == "Unidades" else "VALOR"
    safe_fields = [c for c in breakdown_fields if c in df.columns]
    if entity_col not in df.columns or not safe_fields:
        return pd.DataFrame(columns=["RANK"] + list(safe_fields) + [entity_col, "VENDA_PLAYER", "MERCADO_TOTAL", "SHARE_PLAYER"])
    work = df[safe_fields + [entity_col, metric_col]].copy()
    work[entity_col] = work[entity_col].fillna("(vazio)").astype(str).str.strip()

    grouped = (
        work.groupby(safe_fields + [entity_col], dropna=False)[metric_col]
        .sum()
        .reset_index()
        .rename(columns={metric_col: "VENDA_PLAYER"})
    )
    grouped["RANK"] = grouped.groupby(safe_fields)["VENDA_PLAYER"].rank(method="dense", ascending=False).astype(int)

    totals = (
        grouped.groupby(safe_fields, dropna=False)["VENDA_PLAYER"]
        .sum()
        .reset_index()
        .rename(columns={"VENDA_PLAYER": "MERCADO_TOTAL"})
    )

    target = grouped[grouped[entity_col] == str(target_entity)].copy()
    if target.empty:
        return pd.DataFrame(columns=["RANK"] + safe_fields + [entity_col, "VENDA_PLAYER", "MERCADO_TOTAL", "SHARE_PLAYER"])
    target = target.merge(totals, on=safe_fields, how="left")
    target["SHARE_PLAYER"] = np.where(
        target["MERCADO_TOTAL"] > 0,
        target["VENDA_PLAYER"] / target["MERCADO_TOTAL"],
        0.0,
    )
    target = target.sort_values(["SHARE_PLAYER", "VENDA_PLAYER"], ascending=[False, False]).head(top_n).reset_index(drop=True)
    return target[["RANK"] + safe_fields + [entity_col, "VENDA_PLAYER", "MERCADO_TOTAL", "SHARE_PLAYER"]]


@st.cache_data(show_spinner=False)
def prepare_player_period_base(
    df: pd.DataFrame,
    period_keys: Tuple[str, ...],
    entity_col: str,
    target_entity: str,
    scope_mode: str,
    market_fields: Tuple[str, ...],
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    base = df[df["PERIODO_CHAVE"].isin(list(period_keys))].copy()
    mounted_combos = pd.DataFrame(columns=list(market_fields))
    if scope_mode == "Mercado montado pelo player":
        base, mounted_combos = build_mounted_market_for_entity(
            base,
            entity_col,
            target_entity,
            tuple(market_fields),
        )
    return base, mounted_combos


@st.cache_data(show_spinner=False)
def summarize_entity_share_for_periods(
    df: pd.DataFrame,
    metric: str,
    period_keys: Tuple[str, ...],
    entity_col: str,
    target_entity: str,
    scope_mode: str,
    market_fields: Tuple[str, ...],
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    base, mounted_combos = prepare_player_period_base(
        df,
        period_keys,
        entity_col,
        target_entity,
        scope_mode,
        market_fields,
    )
    ranking = summarize_entity_share(base, metric, entity_col)
    return ranking, mounted_combos


@st.cache_data(show_spinner=False)
def build_entity_breakdown_table_for_periods(
    df: pd.DataFrame,
    metric: str,
    period_keys: Tuple[str, ...],
    entity_col: str,
    target_entity: str,
    scope_mode: str,
    market_fields: Tuple[str, ...],
    breakdown_fields: Tuple[str, ...],
    top_n: int = 1000,
) -> pd.DataFrame:
    base, _ = prepare_player_period_base(
        df,
        period_keys,
        entity_col,
        target_entity,
        scope_mode,
        market_fields,
    )
    return build_entity_breakdown_table(
        base,
        metric,
        entity_col,
        target_entity,
        breakdown_fields,
        top_n=top_n,
    )


@st.cache_data(show_spinner=False)
def get_period_options(df: pd.DataFrame, tipo: Optional[str] = None) -> pd.DataFrame:
    temp = df[["PERIODO_CHAVE", "PERIODO_LABEL", "PERIODO_ORDEM", "TIPO_PERIODO"]].drop_duplicates()
    if tipo:
        temp = temp[temp["TIPO_PERIODO"] == tipo]
    return temp.sort_values("PERIODO_ORDEM")


@st.cache_data(show_spinner=False)
def get_monthly_window_keys(df: pd.DataFrame, end_period_key: str, window_months: int) -> List[str]:
    monthly = get_period_options(df, "MENSAL")
    ordered_keys = monthly["PERIODO_CHAVE"].tolist()
    if end_period_key not in ordered_keys:
        return [end_period_key] if end_period_key else []
    end_idx = ordered_keys.index(end_period_key)
    start_idx = max(0, end_idx - int(window_months) + 1)
    return ordered_keys[start_idx:end_idx + 1]


@st.cache_data(show_spinner=False)
def get_monthly_range_keys(df: pd.DataFrame, start_period_key: str, end_period_key: str) -> List[str]:
    monthly = get_period_options(df, "MENSAL")
    ordered_keys = monthly["PERIODO_CHAVE"].tolist()
    if not ordered_keys:
        return []
    if start_period_key not in ordered_keys and end_period_key not in ordered_keys:
        return []
    if start_period_key not in ordered_keys:
        return [end_period_key] if end_period_key else []
    if end_period_key not in ordered_keys:
        return [start_period_key] if start_period_key else []
    start_idx = ordered_keys.index(start_period_key)
    end_idx = ordered_keys.index(end_period_key)
    if start_idx > end_idx:
        start_idx, end_idx = end_idx, start_idx
    return ordered_keys[start_idx:end_idx + 1]


@st.cache_data(show_spinner=False)
def get_previous_range_keys(df: pd.DataFrame, period_keys: Tuple[str, ...]) -> List[str]:
    monthly = get_period_options(df, "MENSAL")
    ordered_keys = monthly["PERIODO_CHAVE"].tolist()
    if not ordered_keys or not period_keys:
        return []
    first_key = period_keys[0]
    if first_key not in ordered_keys:
        return []
    start_idx = ordered_keys.index(first_key)
    window = len(period_keys)
    prev_start = max(0, start_idx - window)
    prev_end = start_idx
    return ordered_keys[prev_start:prev_end]


@st.cache_data(show_spinner=False)
def get_period_label_map(df: pd.DataFrame) -> Dict[str, str]:
    opts = get_period_options(df)
    return dict(zip(opts["PERIODO_CHAVE"], opts["PERIODO_LABEL"]))


def build_accumulated_period_label(df: pd.DataFrame, period_keys: List[str], window_months: int) -> str:
    if not period_keys:
        return "Período acumulado"
    label_map = get_period_label_map(df)
    start_label = label_map.get(period_keys[0], period_keys[0])
    end_label = label_map.get(period_keys[-1], period_keys[-1])
    if len(period_keys) == 1 or window_months <= 1:
        return end_label
    return f"Acumulado {len(period_keys)} meses | {start_label} até {end_label}"


def build_free_range_period_label(df: pd.DataFrame, period_keys: List[str], prefix: str = "Intervalo livre") -> str:
    if not period_keys:
        return prefix
    label_map = get_period_label_map(df)
    start_label = label_map.get(period_keys[0], period_keys[0])
    end_label = label_map.get(period_keys[-1], period_keys[-1])
    if len(period_keys) == 1:
        return f"{prefix} | {end_label}"
    return f"{prefix} | {start_label} até {end_label}"


def build_selected_months_label(df: pd.DataFrame, period_keys: List[str], prefix: str = "Meses selecionados") -> str:
    if not period_keys:
        return prefix
    monthly = get_period_options(df, "MENSAL")
    ordered_keys = monthly["PERIODO_CHAVE"].tolist()
    label_map = get_period_label_map(df)
    normalized_keys = [k for k in ordered_keys if k in list(period_keys)]
    if not normalized_keys:
        normalized_keys = list(period_keys)
    labels = [label_map.get(k, k) for k in normalized_keys]
    if len(labels) == 1:
        return labels[0]
    if normalized_keys == get_monthly_range_keys(df, normalized_keys[0], normalized_keys[-1]):
        return f"{prefix} | {labels[0]} até {labels[-1]}"
    if len(labels) <= 4:
        return f"{prefix} | " + ", ".join(labels)
    return f"{prefix} | {len(labels)} meses"


@st.cache_data(show_spinner=False)
def get_summary_for_periods(df: pd.DataFrame, metric: str, period_keys: Tuple[str, ...], group_fields: Tuple[str, ...]) -> pd.DataFrame:
    base = df[df["PERIODO_CHAVE"].isin(list(period_keys))].copy()
    if base.empty:
        cols = list(group_fields) + [PROVIDER_OF_INTEREST, "OUTROS", "MERCADO_TOTAL", "MARKET_SHARE"]
        return pd.DataFrame(columns=cols)
    return summarize_market(base, metric, list(group_fields))


@st.cache_data(show_spinner=False)
def calculate_share_for_periods(df: pd.DataFrame, metric: str, period_keys: Tuple[str, ...]) -> Dict[str, float]:
    summary = get_summary_for_periods(df, metric, period_keys, tuple())
    if summary.empty:
        return {"ncdr": 0.0, "outros": 0.0, "total": 0.0, "share": 0.0}
    ncdr = float(summary[PROVIDER_OF_INTEREST].sum())
    outros = float(summary["OUTROS"].sum())
    total = float(summary["MERCADO_TOTAL"].sum())
    share = (ncdr / total) if total else 0.0
    return {"ncdr": ncdr, "outros": outros, "total": total, "share": share}


@st.cache_data(show_spinner=False)
def build_item_grid_table_for_periods(
    df: pd.DataFrame,
    metric: str,
    period_keys: Tuple[str, ...],
    row_fields: Tuple[str, ...],
    top_n: int = 500,
    sort_by: str = "MERCADO_TOTAL",
) -> pd.DataFrame:
    base = df[df["PERIODO_CHAVE"].isin(list(period_keys))].copy()
    safe_fields = [c for c in row_fields if c in base.columns]
    if not safe_fields:
        safe_fields = [c for c in ["PRODUTO", "APRESENTAÇÃO", "EAN"] if c in base.columns]
    grid = summarize_market(base, metric, safe_fields)
    if sort_by not in grid.columns:
        sort_by = "MERCADO_TOTAL"
    grid = grid.sort_values(sort_by, ascending=False).head(top_n).reset_index(drop=True)
    grid["RANK"] = np.arange(1, len(grid) + 1)
    ordered_cols = ["RANK"] + safe_fields + [PROVIDER_OF_INTEREST, "OUTROS", "MERCADO_TOTAL", "MARKET_SHARE"]
    return grid[ordered_cols]


@st.cache_data(show_spinner=False)
def build_period_comparison_for_periods(df: pd.DataFrame, metric: str, period_keys_a: Tuple[str, ...], period_keys_b: Tuple[str, ...], dimension: str, top_n: int) -> pd.DataFrame:
    a = get_summary_for_periods(df, metric, period_keys_a, (dimension,))[[dimension, PROVIDER_OF_INTEREST, "OUTROS", "MERCADO_TOTAL", "MARKET_SHARE"]].copy()
    b = get_summary_for_periods(df, metric, period_keys_b, (dimension,))[[dimension, PROVIDER_OF_INTEREST, "OUTROS", "MERCADO_TOTAL", "MARKET_SHARE"]].copy()
    a = a.rename(columns={
        PROVIDER_OF_INTEREST: "NCDR_A",
        "OUTROS": "OUTROS_A",
        "MERCADO_TOTAL": "MERCADO_A",
        "MARKET_SHARE": "SHARE_A",
    })
    b = b.rename(columns={
        PROVIDER_OF_INTEREST: "NCDR_B",
        "OUTROS": "OUTROS_B",
        "MERCADO_TOTAL": "MERCADO_B",
        "MARKET_SHARE": "SHARE_B",
    })
    comp = a.merge(b, on=dimension, how="outer").fillna(0)
    comp["VAR_NCDR"] = comp["NCDR_A"] - comp["NCDR_B"]
    comp["VAR_MERCADO"] = comp["MERCADO_A"] - comp["MERCADO_B"]
    comp["VAR_SHARE_PP"] = (comp["SHARE_A"] - comp["SHARE_B"]) * 100
    return comp.sort_values("VAR_SHARE_PP", ascending=False).head(top_n)


@st.cache_data(show_spinner=False)
def get_top_dimension_rows_for_periods(df: pd.DataFrame, metric: str, period_keys: Tuple[str, ...], dimension: str, top_n: int = 15) -> pd.DataFrame:
    base = get_summary_for_periods(df, metric, period_keys, (dimension,))
    return base.sort_values("MERCADO_TOTAL", ascending=False).head(top_n)


@st.cache_data(show_spinner=False)
def get_summary_for_period(df: pd.DataFrame, metric: str, period_key: str, group_fields: List[str]) -> pd.DataFrame:
    base = df[df["PERIODO_CHAVE"] == period_key].copy()
    return summarize_market(base, metric, group_fields)


@st.cache_data(show_spinner=False)
def calculate_share_for_period(df: pd.DataFrame, metric: str, period_key: str) -> Dict[str, float]:
    summary = get_summary_for_period(df, metric, period_key, [])
    if summary.empty:
        return {"ncdr": 0.0, "outros": 0.0, "total": 0.0, "share": 0.0}
    ncdr = float(summary[PROVIDER_OF_INTEREST].sum())
    outros = float(summary["OUTROS"].sum())
    total = float(summary["MERCADO_TOTAL"].sum())
    share = (ncdr / total) if total else 0.0
    return {"ncdr": ncdr, "outros": outros, "total": total, "share": share}


@st.cache_data(show_spinner=False)
def build_trend_table(df: pd.DataFrame, metric: str) -> pd.DataFrame:
    monthly = df[df["TIPO_PERIODO"] == "MENSAL"].copy()
    result = summarize_market(monthly, metric, ["PERIODO_LABEL", "PERIODO_CHAVE", "PERIODO_ORDEM"])
    result = result.sort_values("PERIODO_ORDEM")
    result["SHARE_PCT"] = result["MARKET_SHARE"] * 100
    result["MS_VAR_PP"] = result["MARKET_SHARE"].diff() * 100
    return result


@st.cache_data(show_spinner=False)
def build_detailed_table(df: pd.DataFrame, metric: str, period_keys: List[str], detail_fields: List[str]) -> pd.DataFrame:
    base = df[df["PERIODO_CHAVE"].isin(period_keys)].copy()
    table = summarize_market(base, metric, detail_fields + ["PERIODO_LABEL", "PERIODO_CHAVE", "PERIODO_ORDEM"])
    table = table.sort_values(detail_fields + ["PERIODO_ORDEM"] if detail_fields else ["PERIODO_ORDEM"])
    return table


@st.cache_data(show_spinner=False)
def build_item_grid_table(
    df: pd.DataFrame,
    metric: str,
    period_key: str,
    row_fields: List[str],
    top_n: int = 500,
    sort_by: str = "MERCADO_TOTAL",
) -> pd.DataFrame:
    base = df[df["PERIODO_CHAVE"] == period_key].copy()
    safe_fields = [c for c in row_fields if c in base.columns]
    if not safe_fields:
        safe_fields = [c for c in ["PRODUTO", "APRESENTAÇÃO", "EAN"] if c in base.columns]
    grid = summarize_market(base, metric, safe_fields)
    if sort_by not in grid.columns:
        sort_by = "MERCADO_TOTAL"
    grid = grid.sort_values(sort_by, ascending=False).head(top_n).reset_index(drop=True)
    grid["RANK"] = np.arange(1, len(grid) + 1)
    ordered_cols = ["RANK"] + safe_fields + [PROVIDER_OF_INTEREST, "OUTROS", "MERCADO_TOTAL", "MARKET_SHARE"]
    return grid[ordered_cols]




@st.cache_data(show_spinner=False)
def build_snapshot_item_grid_table(
    df: pd.DataFrame,
    metric: str,
    row_fields: List[str],
    top_n: int = 500,
    focus: str = "AMBOS",
) -> pd.DataFrame:
    base = df[df["PERIODO_CHAVE"].isin(["YTD_1", "YTD_2", "MAT_1", "MAT_2"])].copy()
    safe_fields = [c for c in row_fields if c in base.columns]
    if not safe_fields:
        safe_fields = [c for c in ["PRODUTO", "APRESENTAÇÃO", "EAN"] if c in base.columns]

    snapshots = []
    mapping = [
        ("YTD_1", "YTD_ATUAL"),
        ("YTD_2", "YTD_ANTERIOR"),
        ("MAT_1", "MAT_ATUAL"),
        ("MAT_2", "MAT_ANTERIOR"),
    ]
    if focus == "YTD":
        mapping = mapping[:2]
    elif focus == "MAT":
        mapping = mapping[2:]

    for period_key, prefix in mapping:
        temp = base[base["PERIODO_CHAVE"] == period_key].copy()
        if temp.empty:
            continue
        snap = summarize_market(temp, metric, safe_fields)
        snap = snap.rename(columns={
            PROVIDER_OF_INTEREST: f"{prefix}_{safe_fields[0]}_TMP" if False else f"{prefix}_NCDR",
            "OUTROS": f"{prefix}_OUTROS",
            "MERCADO_TOTAL": f"{prefix}_MERCADO_TOTAL",
            "MARKET_SHARE": f"{prefix}_MARKET_SHARE",
        })
        snapshots.append(snap)

    if not snapshots:
        return pd.DataFrame(columns=safe_fields)

    from functools import reduce
    grid = reduce(lambda left, right: pd.merge(left, right, on=safe_fields, how='outer'), snapshots).fillna(0)

    sort_col = "YTD_ATUAL_MERCADO_TOTAL" if "YTD_ATUAL_MERCADO_TOTAL" in grid.columns else (
        "MAT_ATUAL_MERCADO_TOTAL" if "MAT_ATUAL_MERCADO_TOTAL" in grid.columns else [c for c in grid.columns if c.endswith("_MERCADO_TOTAL")][0]
    )
    grid = grid.sort_values(sort_col, ascending=False).head(top_n).reset_index(drop=True)
    grid["RANK"] = np.arange(1, len(grid) + 1)

    ordered = ["RANK"] + safe_fields
    for prefix in ["YTD_ATUAL", "YTD_ANTERIOR", "MAT_ATUAL", "MAT_ANTERIOR"]:
        for suffix in ["NCDR", "OUTROS", "MERCADO_TOTAL", "MARKET_SHARE"]:
            col = f"{prefix}_{suffix}"
            if col in grid.columns:
                ordered.append(col)
    return grid[ordered]

@st.cache_data(show_spinner=False)
def prepare_table_for_display(df: pd.DataFrame, metric: str) -> pd.DataFrame:
    result = df.copy()
    main_cols = [PROVIDER_OF_INTEREST, "OUTROS", "MERCADO_TOTAL", "estoqueDisponivel", "qtdEstoque", "qtdReservada", "qtdBloqueada"] + [c for c in result.columns if any(c.endswith(suf) for suf in ["_NCDR", "_OUTROS", "_MERCADO_TOTAL"])]
    for c in main_cols:
        if c in result.columns:
            if c in ["estoqueDisponivel", "qtdEstoque", "qtdReservada", "qtdBloqueada"]:
                result[c] = result[c].map(fmt_int)
            elif metric == "Unidades":
                result[c] = result[c].map(fmt_int)
            else:
                result[c] = result[c].map(fmt_money)
    if "MARKET_SHARE" in result.columns:
        result["MARKET_SHARE"] = result["MARKET_SHARE"].map(fmt_pct)
    for c in [c for c in result.columns if c.endswith("_MARKET_SHARE")]:
        result[c] = result[c].map(fmt_pct)
    if "MS_VAR_PP" in result.columns:
        result["MS_VAR_PP"] = result["MS_VAR_PP"].fillna(0).map(lambda x: f"{x:+.2f}%".replace(".", ","))
    return result


@st.cache_data(show_spinner=False)
def rename_snapshot_columns_for_executive_view(df: pd.DataFrame) -> pd.DataFrame:
    rename_map = {
        "YTD_ATUAL_NCDR": "YTD Atual - N C do Rego",
        "YTD_ATUAL_OUTROS": "YTD Atual - Outros",
        "YTD_ATUAL_MERCADO_TOTAL": "YTD Atual - Mercado",
        "YTD_ATUAL_MARKET_SHARE": "YTD Atual - Share",
        "YTD_ANTERIOR_NCDR": "YTD Anterior - N C do Rego",
        "YTD_ANTERIOR_OUTROS": "YTD Anterior - Outros",
        "YTD_ANTERIOR_MERCADO_TOTAL": "YTD Anterior - Mercado",
        "YTD_ANTERIOR_MARKET_SHARE": "YTD Anterior - Share",
        "MAT_ATUAL_NCDR": "MAT Atual - N C do Rego",
        "MAT_ATUAL_OUTROS": "MAT Atual - Outros",
        "MAT_ATUAL_MERCADO_TOTAL": "MAT Atual - Mercado",
        "MAT_ATUAL_MARKET_SHARE": "MAT Atual - Share",
        "MAT_ANTERIOR_NCDR": "MAT Anterior - N C do Rego",
        "MAT_ANTERIOR_OUTROS": "MAT Anterior - Outros",
        "MAT_ANTERIOR_MERCADO_TOTAL": "MAT Anterior - Mercado",
        "MAT_ANTERIOR_MARKET_SHARE": "MAT Anterior - Share",
        "MARKET_SHARE": "Share",
        "MERCADO_TOTAL": "Mercado Total",
        "VENDA_MEDIA_MENSAL_NCDR_UNID": "Venda Média Mensal N C do Rego (Unid)",
        "COBERTURA_ESTOQUE_MESES": "Cobertura Estoque (Meses)",
        "DIAS_ESTOQUE_ESTIMADOS": "Dias de Estoque",
        "ESTOQUE_SHARE_ALERTA": "Alerta Estoque x Share",
        "PERIODO_NCDR_UNID": "Venda N C do Rego - Período (Unid)",
        "MAT_ATUAL_NCDR_UNID": "Venda MAT Atual - N C do Rego (Unid)",
        "YTD_ATUAL_NCDR_UNID": "Venda YTD Atual - N C do Rego (Unid)",
        "estoqueDisponivel": "Estoque Disponível",
        "qtdEstoque": "Estoque Bruto",
        "qtdReservada": "Qtd Reservada",
        "qtdBloqueada": "Qtd Bloqueada",
        PROVIDER_OF_INTEREST: "N C do Rego",
        "OUTROS": "Outros",
    }
    return df.rename(columns={k: v for k, v in rename_map.items() if k in df.columns})


def get_pinned_columns(df: pd.DataFrame, freeze_until: str = "APRESENTAÇÃO") -> List[str]:
    cols = list(df.columns)
    if freeze_until in cols:
        end_idx = cols.index(freeze_until)
        return cols[: end_idx + 1]
    fallback = [c for c in ["RANK", "PRODUTO", "APRESENTAÇÃO"] if c in cols]
    return fallback if fallback else cols[:2]


@st.cache_data(show_spinner=False)
def filter_table_by_text(df: pd.DataFrame, query: str) -> pd.DataFrame:
    if not query:
        return df
    q = normalize_text(query)
    mask = df.astype(str).apply(lambda col: col.map(normalize_text).str.contains(q, na=False))
    return df[mask.any(axis=1)].copy()


def dataframe_to_excel_bytes(df: pd.DataFrame, sheet_name: str = "dados") -> bytes:
    output = BytesIO()

    safe_sheet_name = str(sheet_name or "dados").strip()[:31] or "dados"
    export_df = df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame()

    if export_df.empty and len(export_df.columns) == 0:
        export_df = pd.DataFrame({"Mensagem": ["Nenhum dado encontrado para o recorte selecionado."]})

    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = safe_sheet_name
    ws.sheet_state = "visible"

    headers = list(export_df.columns)
    if not headers:
        headers = ["Mensagem"]
        export_df = pd.DataFrame({"Mensagem": ["Nenhum dado encontrado para o recorte selecionado."]})

    # write header
    for c_idx, header in enumerate(headers, start=1):
        ws.cell(row=1, column=c_idx, value=str(header))

    # write data
    if export_df.empty:
        # keep only headers when dataframe is empty but with columns
        pass
    else:
        values = export_df.astype(object).where(pd.notnull(export_df), None).values.tolist()
        for r_idx, row in enumerate(values, start=2):
            for c_idx, value in enumerate(row, start=1):
                ws.cell(row=r_idx, column=c_idx, value=value)

    ws.freeze_panes = "A2"

    max_col = max(ws.max_column, 1)
    for idx in range(1, max_col + 1):
        col_letter = get_column_letter(idx)
        values = [ws.cell(row=r, column=idx).value for r in range(1, ws.max_row + 1)]
        max_len = max((len(str(v)) if v is not None else 0 for v in values), default=0)
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 40)

    wb.active = 0
    wb.save(output)
    output.seek(0)
    return output.getvalue()

def get_share_heatmap_jscode(high_threshold: float = 0.20, medium_threshold: float = 0.10) -> JsCode:
    return JsCode(
        fr"""
        function(params) {{
            if (params.value === undefined || params.value === null || params.value === '') {{
                return {{}};
            }}
            let raw = params.value;
            if (typeof raw === 'string') {{
                raw = raw.replace(/\./g, '').replace(',', '.').replace('%', '');
                raw = parseFloat(raw);
                if (!isNaN(raw)) {{
                    raw = raw / 100;
                }}
            }}
            if (isNaN(raw)) {{
                return {{}};
            }}
            if (raw >= {high_threshold}) {{
                return {{backgroundColor: '#E8F5E9', color: '#166534', fontWeight: '700'}};
            }}
            if (raw >= {medium_threshold}) {{
                return {{backgroundColor: '#FFF8E1', color: '#92400E', fontWeight: '700'}};
            }}
            return {{backgroundColor: '#FDECEC', color: '#B91C1C', fontWeight: '700'}};
        }}
        """
    )


def render_export_buttons(df_csv: pd.DataFrame, file_prefix: str, label_base: str) -> None:
    c1, c2 = st.columns([1, 1])
    with c1:
        st.download_button(
            f"Baixar {label_base} (CSV)",
            data=df_csv.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"{file_prefix}.csv",
            mime="text/csv",
        )
    with c2:
        st.download_button(
            f"Baixar {label_base} (Excel .xlsx)",
            data=dataframe_to_excel_bytes(df_csv, sheet_name="dados"),
            file_name=f"{file_prefix}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )




def get_number_formatter_jscode(decimals: int = 0, suffix: str = "") -> JsCode:
    suffix_js = suffix.replace("'", "\'")
    return JsCode(
        fr"""
        function(params) {{
            if (params.value === undefined || params.value === null || params.value === '') {{
                return '';
            }}
            let raw = params.value;
            if (typeof raw === 'string') {{
                raw = raw.replace(/\./g, '').replace(',', '.').replace('%', '');
            }}
            raw = Number(raw);
            if (isNaN(raw)) {{
                return params.value;
            }}
            return raw.toLocaleString('pt-BR', {{minimumFractionDigits: {decimals}, maximumFractionDigits: {decimals}}}) + '{suffix_js}';
        }}
        """
    )


def get_flexible_number_formatter_jscode() -> JsCode:
    return JsCode(
        r"""
        function(params) {
            if (params.value === undefined || params.value === null || params.value === '') {
                return '';
            }
            let raw = params.value;
            if (typeof raw === 'string') {
                raw = raw.replace(/\./g, '').replace(',', '.').replace('%', '');
            }
            raw = Number(raw);
            if (isNaN(raw)) {
                return params.value;
            }
            const decimals = Math.abs(raw - Math.round(raw)) < 0.000001 ? 0 : 2;
            return raw.toLocaleString('pt-BR', {minimumFractionDigits: decimals, maximumFractionDigits: decimals});
        }
        """
    )


def get_percent_formatter_jscode() -> JsCode:
    return JsCode(
        r"""
        function(params) {
            if (params.value === undefined || params.value === null || params.value === '') {
                return '';
            }
            let raw = params.value;
            let hadPercent = false;
            if (typeof raw === 'string') {
                hadPercent = raw.indexOf('%') !== -1;
                raw = raw.trim().replace(/\./g, '').replace(',', '.').replace('%', '');
            }
            raw = Number(raw);
            if (isNaN(raw)) {
                return params.value;
            }
            if (hadPercent || Math.abs(raw) > 1) {
                raw = raw / 100;
            }
            return (raw * 100).toLocaleString('pt-BR', {minimumFractionDigits: 2, maximumFractionDigits: 2}) + '%';
        }
        """
    )

def render_excel_like_table(df: pd.DataFrame, height: int = 650, freeze_until: str = "APRESENTAÇÃO", key: str = "grid", high_threshold: float = 0.20, medium_threshold: float = 0.10, width_mode: str = "Confortável") -> None:
    df = normalize_share_columns(df)
    if AGGRID_AVAILABLE:
        gb = GridOptionsBuilder.from_dataframe(df)
        width_presets = {
            "Compacta": {
                "default": 68,
                "min": 0,
                "medium": 84,
                "text": 120,
                "text_max": 220,
                "numeric": 72,
                "share": 82,
                "days": 88,
                "rank": 48,
                "header_height": 52,
            },
            "Padrão": {
                "default": 180,
                "min": 140,
                "medium": 220,
                "text": 300,
                "text_max": 520,
                "numeric": 160,
                "share": 165,
                "days": 170,
                "rank": 90,
                "header_height": 68,
            },
            "Confortável": {
                "default": 220,
                "min": 160,
                "medium": 260,
                "text": 360,
                "text_max": 640,
                "numeric": 180,
                "share": 175,
                "days": 180,
                "rank": 95,
                "header_height": 76,
            },
            "Extra larga": {
                "default": 260,
                "min": 180,
                "medium": 320,
                "text": 440,
                "text_max": 760,
                "numeric": 200,
                "share": 190,
                "days": 190,
                "rank": 100,
                "header_height": 84,
            },
        }
        preset = width_presets.get(width_mode, width_presets["Confortável"])

        gb.configure_default_column(
            sortable=True,
            filter=True,
            resizable=True,
            wrapText=False,
            wrapHeaderText=True,
            autoHeaderHeight=True,
            suppressMenu=False,
            width=preset["default"],
            flex=None,
        )

        def estimate_column_width(series: pd.Series, col_name: str) -> int:
            col_str = str(col_name)
            header_words = [w for w in re.split(r"\s+", col_str.strip()) if w]
            longest_header_word = max((len(w) for w in header_words), default=len(col_str))
            header_len = len(col_str)
            sample = series.astype(str).replace("nan", "").replace("None", "").head(300)
            value_len = int(sample.map(len).quantile(0.90)) if len(sample) else 0
            base = max(header_len, value_len, longest_header_word + 4)

            extra_wide_cols = {
                "PRODUTO", "APRESENTAÇÃO", "FABRICANTE", "MOLECULA",
                "CATEGORIA", "FORMA FARMACÊUTICA", "CONCENTRAÇÃO",
                "Descrição", "DESCRIÇÃO", "Alerta Estoque x Share",
                "ESTOQUE_SHARE_ALERTA"
            }
            medium_text_cols = {"EAN", "ESTADO", "CANAL", "PROVEDOR", "TIPO DE PRODUTO"}

            if col_str in extra_wide_cols:
                return int(min(max(base * 10 + 100, preset["text"]), preset["text_max"]))
            if col_str in medium_text_cols:
                return int(min(max(base * 9 + 70, preset["medium"]), max(preset["medium"] + 40, 360 if width_mode != "Compacta" else 220)))
            col_lower = col_str.lower()
            if "share" in col_lower and "alerta" not in col_lower:
                return preset["share"]
            if "Dias de Estoque" in col_str or "Cobertura Estoque" in col_str:
                return preset["days"]
            if any(token in col_str for token in ["Mercado", "Rego", "Outros", "Estoque", "Qtd ", "Venda ", "VAR_", "NCDR", "MERCADO_TOTAL", "OUTROS"]):
                return preset["numeric"]
            if col_str in {"RANK"}:
                return preset["rank"]
            upper_cap = max(preset["default"] + (60 if width_mode == "Compacta" else 120), 180 if width_mode == "Compacta" else 340)
            return int(min(max(base * (7 if width_mode == "Compacta" else 9) + (30 if width_mode == "Compacta" else 50), preset["default"]), upper_cap))

        pinned_cols = get_pinned_columns(df, freeze_until=freeze_until)
        share_style = get_share_heatmap_jscode(high_threshold=high_threshold, medium_threshold=medium_threshold)
        alert_style = get_alert_style_jscode()
        pct_formatter = get_percent_formatter_jscode()
        flexible_formatter = get_flexible_number_formatter_jscode()
        one_decimal_formatter = get_number_formatter_jscode(decimals=1)
        integer_formatter = get_number_formatter_jscode(decimals=0)

        for col in pinned_cols:
            gb.configure_column(col, pinned="left")

        def is_share_column(col_name: str) -> bool:
            col_lower = str(col_name).strip().lower()
            if "estoque_share_alerta" in col_lower or "alerta estoque x share" in col_lower:
                return False
            return "share" in col_lower

        for col in df.columns:
            width = estimate_column_width(df[col], col)
            config = {
                "headerClass": "ag-header-cell-wrap",
                "tooltipField": col,
                "headerTooltip": str(col),
                "suppressSizeToFit": True,
                "width": width,
                "editable": False,
                "resizable": True,
            }

            if col in ["RANK"]:
                config["valueFormatter"] = integer_formatter
            elif is_share_column(str(col)):
                config["cellStyle"] = share_style
                config["valueFormatter"] = pct_formatter
            elif "Dias de Estoque" in str(col) or "Cobertura Estoque" in str(col):
                config["valueFormatter"] = one_decimal_formatter
            elif any(token in str(col) for token in ["Mercado", "Rego", "Outros", "Estoque", "Qtd ", "Venda ", "VAR_", "NCDR", "MERCADO_TOTAL", "OUTROS"]):
                config["valueFormatter"] = flexible_formatter

            if "Alerta Estoque x Share" in str(col) or "ESTOQUE_SHARE_ALERTA" in str(col):
                config["cellStyle"] = alert_style

            gb.configure_column(col, **config)

        gb.configure_grid_options(
            domLayout="normal",
            enableRangeSelection=True,
            ensureDomOrder=True,
            suppressDragLeaveHidesColumns=True,
            rowSelection="multiple",
            animateRows=True,
            tooltipShowDelay=0,
            pagination=False,
            suppressColumnVirtualisation=False,
            headerHeight=preset["header_height"],
            rowHeight=34,
        )
        custom_css = {
            ".ag-theme-balham": {
                "--ag-font-size": "12px",
                "--ag-header-height": f"{preset['header_height']}px",
                "--ag-font-family": "Inter, system-ui, sans-serif",
                "--ag-header-background-color": "#F8FBFF",
                "--ag-header-foreground-color": "#102A43",
                "--ag-row-hover-color": "#F4F8FF",
                "--ag-selected-row-background-color": "#EAF2FF",
                "--ag-odd-row-background-color": "#FFFFFF",
                "border": "1px solid #D9E2EC",
                "border-radius": "14px",
            },
            ".ag-header": {"min-height": f"{preset['header_height']}px !important"},
            ".ag-header-row": {"min-height": f"{preset['header_height']}px !important"},
            ".ag-header-cell": {
                "padding-left": "10px",
                "padding-right": "10px",
            },
            ".ag-header-cell-label": {
                "white-space": "normal !important",
                "line-height": "1.2",
                "justify-content": "flex-start",
                "align-items": "center",
                "writing-mode": "horizontal-tb !important",
                "transform": "none !important",
                "height": "100%",
            },
            ".ag-header-cell-text": {
                "display": "block",
                "white-space": "normal !important",
                "word-break": "keep-all !important",
                "overflow-wrap": "normal !important",
                "writing-mode": "horizontal-tb !important",
                "transform": "none !important",
                "overflow": "visible",
                "text-overflow": "clip",
                "font-weight": "700",
                "font-size": "11px",
                "width": "100%",
                "line-height": "1.2",
            },
            ".ag-cell": {"font-size": "12px", "display": "flex", "align-items": "center"},
        }
        AgGrid(
            df,
            gridOptions=gb.build(),
            height=height,
            fit_columns_on_grid_load=False,
            allow_unsafe_jscode=True,
            theme="balham",
            enable_enterprise_modules=False,
            key=key,
            custom_css=custom_css,
            columns_auto_size_mode=None,
        )
    else:
        st.info("Para congelar colunas e usar cor automática na grade, instale também: pip install streamlit-aggrid")
        st.dataframe(df, use_container_width=True, hide_index=True, height=height)


@st.cache_data(show_spinner=False)
def build_period_comparison(df: pd.DataFrame, metric: str, period_a: str, period_b: str, dimension: str, top_n: int) -> pd.DataFrame:
    a = get_summary_for_period(df, metric, period_a, [dimension])[[dimension, PROVIDER_OF_INTEREST, "OUTROS", "MERCADO_TOTAL", "MARKET_SHARE"]].copy()
    b = get_summary_for_period(df, metric, period_b, [dimension])[[dimension, PROVIDER_OF_INTEREST, "OUTROS", "MERCADO_TOTAL", "MARKET_SHARE"]].copy()
    a = a.rename(columns={
        PROVIDER_OF_INTEREST: "NCDR_A",
        "OUTROS": "OUTROS_A",
        "MERCADO_TOTAL": "MERCADO_A",
        "MARKET_SHARE": "SHARE_A",
    })
    b = b.rename(columns={
        PROVIDER_OF_INTEREST: "NCDR_B",
        "OUTROS": "OUTROS_B",
        "MERCADO_TOTAL": "MERCADO_B",
        "MARKET_SHARE": "SHARE_B",
    })
    comp = a.merge(b, on=dimension, how="outer").fillna(0)
    comp["VAR_NCDR"] = comp["NCDR_A"] - comp["NCDR_B"]
    comp["VAR_MERCADO"] = comp["MERCADO_A"] - comp["MERCADO_B"]
    comp["VAR_SHARE_PP"] = (comp["SHARE_A"] - comp["SHARE_B"]) * 100
    comp = comp.sort_values("VAR_SHARE_PP", ascending=False).head(top_n)
    return comp


@st.cache_data(show_spinner=False)
def get_top_dimension_rows(df: pd.DataFrame, metric: str, period_key: str, dimension: str, top_n: int = 15) -> pd.DataFrame:
    base = get_summary_for_period(df, metric, period_key, [dimension])
    return base.sort_values("MERCADO_TOTAL", ascending=False).head(top_n)


@st.cache_data(show_spinner=False)
def build_share_waterfall_text(current: Dict[str, float], previous: Dict[str, float], cur_label: str, prev_label: str) -> str:
    diff_pp = (current["share"] - previous["share"]) * 100
    direction = "ganhou" if diff_pp >= 0 else "perdeu"
    return (
        f"A N C do Rego {direction} {abs(diff_pp):.2f} p.p. de participação entre {prev_label} e {cur_label}. "
        f"No período atual, a empresa representa {fmt_pct(current['share'])} do mercado filtrado."
    ).replace(".", ",", 1) if False else (
        f"A N C do Rego {direction} {abs(diff_pp):.2f} p.p. de participação entre {prev_label} e {cur_label}. "
        f"No período atual, a empresa representa {fmt_pct(current['share'])} do mercado filtrado."
    )


# =========================================================
# LOAD DATA
# =========================================================
inject_css()

st.markdown('<div class="main-title">Dashboard Farma Premium | Market Share</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="subtitle">Visão executiva, analítica e detalhada para comparar N C do Rego vs restante do mercado, com foco em performance e carregamento sob demanda.</div>',
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("Dados")
    source_mode = st.radio("Origem", ["Upload manual", "Pasta local"], index=0)
    data = None
    stock_data = None
    if source_mode == "Upload manual":
        uploaded_files = st.file_uploader(
            "Arquivos .xlsx",
            type=["xlsx"],
            accept_multiple_files=True,
            help=UPLOAD_HELP,
        )
        uploaded_stock = st.file_uploader(
            "Estoque atual (.csv) | opcional",
            type=["csv"],
            accept_multiple_files=False,
            help="CSV com colunas como EAN, qtdEstoque, qtdReservada, qtdBloqueada e estoqueDisponivel.",
        )
        if uploaded_files:
            data = load_data_from_uploaded(uploaded_files)
        if uploaded_stock is not None:
            stock_data = load_stock_from_uploaded(uploaded_stock)
    else:
        folder = st.text_input("Pasta local dos xlsx", value="./dados_farma")
        stock_path = st.text_input("Caminho do CSV de estoque | opcional", value="./dados_farma/Query Estoque Alianca.csv")
        if folder:
            paths = sorted(str(p) for p in Path(folder).glob("*.xlsx"))
            if paths:
                data = load_data_from_paths(paths)
        if stock_path and Path(stock_path).exists():
            stock_data = load_stock_from_path(stock_path)

if data is None:
    st.markdown(
        '<div class="note-box">Carregue os arquivos para ativar o painel. A versão premium foi preparada para leitura direta da aba FONTE de cada arquivo.</div>',
        unsafe_allow_html=True,
    )
    st.stop()

st.caption(f"Estoque atual carregado: {'sim' if stock_data is not None and not stock_data.empty else 'não'}")

# =========================================================
# SIDEBAR CONTROLS
# =========================================================
with st.sidebar:
    st.header("Configuração da análise")
    metric = st.selectbox("Métrica principal", ["Unidades", "Valor"], index=0)
    grid_width_mode = st.selectbox(
        "Tamanho global das colunas",
        ["Compacta", "Padrão", "Confortável", "Extra larga"],
        index=2,
        help="Aplica um tamanho-base em todas as grades. Depois você ainda pode ajustar colunas manualmente.",
    )
    st.markdown("**Semáforo do share**")
    share_high = st.slider("Share alto a partir de", min_value=0.05, max_value=0.80, value=0.20, step=0.01)
    share_medium = st.slider("Share médio a partir de", min_value=0.01, max_value=float(max(share_high - 0.01, 0.02)), value=min(0.10, float(max(share_high - 0.01, 0.02))), step=0.01)

    monthly_options = get_period_options(data, "MENSAL")
    all_options = get_period_options(data)
    monthly_labels = monthly_options["PERIODO_LABEL"].tolist()
    monthly_label_to_key = dict(zip(monthly_options["PERIODO_LABEL"], monthly_options["PERIODO_CHAVE"]))

    default_cur = monthly_labels[-1] if monthly_labels else None
    default_prev = monthly_labels[-2] if len(monthly_labels) >= 2 else default_cur

    analysis_mode = st.selectbox("Modo de análise do período", ["Mensal", "Acumulado (N meses)", "Intervalo livre"], index=0)
    accumulate_months = 1

    if analysis_mode == "Acumulado (N meses)":
        accumulate_months = st.slider("Acumular últimos N meses", min_value=2, max_value=min(12, len(monthly_labels)) if monthly_labels else 2, value=min(3, len(monthly_labels)) if monthly_labels else 2, step=1)

    current_label = st.selectbox("Período mensal principal", monthly_labels, index=len(monthly_labels) - 1 if monthly_labels else 0)
    previous_label = st.selectbox("Comparar com", monthly_labels, index=max(len(monthly_labels) - 2, 0) if monthly_labels else 0)

    current_key = monthly_label_to_key[current_label]
    previous_key = monthly_label_to_key[previous_label]

    if analysis_mode == "Mensal":
        current_period_keys = [current_key]
        previous_period_keys = [previous_key]
        current_period_title = current_label
        previous_period_title = previous_label

    elif analysis_mode == "Acumulado (N meses)":
        current_period_keys = get_monthly_window_keys(data, current_key, accumulate_months)
        previous_period_keys = get_monthly_window_keys(data, previous_key, accumulate_months)
        current_period_title = build_accumulated_period_label(data, current_period_keys, accumulate_months)
        previous_period_title = build_accumulated_period_label(data, previous_period_keys, accumulate_months)

    else:
        st.markdown("**Intervalo livre do período principal**")
        default_start_idx = max(len(monthly_labels) - 3, 0) if monthly_labels else 0
        free_start_label = st.selectbox(
            "Mês inicial do período principal",
            monthly_labels,
            index=default_start_idx,
            key="free_range_start",
        )
        free_start_idx = monthly_labels.index(free_start_label)
        free_end_options = monthly_labels[free_start_idx:]
        free_end_label = st.selectbox(
            "Mês final do período principal",
            free_end_options,
            index=len(free_end_options) - 1 if free_end_options else 0,
            key="free_range_end",
        )

        free_start_key = monthly_label_to_key[free_start_label]
        free_end_key = monthly_label_to_key[free_end_label]
        current_period_keys = get_monthly_range_keys(data, free_start_key, free_end_key)
        previous_period_keys = get_previous_range_keys(data, tuple(current_period_keys))
        current_period_title = build_free_range_period_label(data, current_period_keys, "Intervalo livre")
        previous_period_title = build_free_range_period_label(data, previous_period_keys, "Intervalo anterior")

        current_label = free_end_label
        if previous_period_keys:
            label_map_sidebar = get_period_label_map(data)
            previous_label = label_map_sidebar.get(previous_period_keys[-1], previous_period_keys[-1])
            st.caption(f"Comparativo automático: {previous_period_title}")
        else:
            previous_label = free_start_label
            st.caption("Comparativo automático: sem meses anteriores suficientes para montar um intervalo equivalente.")

    manual_multi_months = st.checkbox(
        "Selecionar meses manualmente para principal e comparativo",
        value=False,
        help="Quando ativado, você escolhe exatamente os meses que entram no período principal e no comparativo. Isso vale para todas as visões do dashboard.",
    )

    if manual_multi_months:
        default_current_labels = [lbl for lbl in monthly_labels if monthly_label_to_key.get(lbl) in current_period_keys]
        default_previous_labels = [lbl for lbl in monthly_labels if monthly_label_to_key.get(lbl) in previous_period_keys]

        selected_current_labels = st.multiselect(
            "Meses do período principal",
            options=monthly_labels,
            default=default_current_labels,
            key="manual_current_months",
        )
        selected_previous_labels = st.multiselect(
            "Meses do período comparativo",
            options=monthly_labels,
            default=default_previous_labels,
            key="manual_previous_months",
        )

        current_period_keys = [monthly_label_to_key[lbl] for lbl in monthly_labels if lbl in selected_current_labels]
        previous_period_keys = [monthly_label_to_key[lbl] for lbl in monthly_labels if lbl in selected_previous_labels]

        if not current_period_keys and current_key:
            current_period_keys = [current_key]
            selected_current_labels = [current_label]
        if not previous_period_keys and previous_key:
            previous_period_keys = [previous_key]
            selected_previous_labels = [previous_label]

        current_period_title = build_selected_months_label(data, current_period_keys, "Meses principais")
        previous_period_title = build_selected_months_label(data, previous_period_keys, "Meses comparativos")
        current_label = selected_current_labels[-1] if selected_current_labels else current_label
        previous_label = selected_previous_labels[-1] if selected_previous_labels else previous_label
    dimension_options = [c for c in DETAIL_DIMENSIONS if c in data.columns]
    ranking_dimension = st.selectbox("Dimensão de ranking", dimension_options, index=0 if dimension_options else None)
    comparison_dimension = st.selectbox("Dimensão de comparação", dimension_options, index=min(2, len(dimension_options)-1) if dimension_options else None)

    table_dims_default = [c for c in ["FABRICANTE", "MOLECULA", "PRODUTO", "APRESENTAÇÃO"] if c in data.columns]
    detail_fields = st.multiselect(
        "Dimensões da tabela detalhada",
        options=dimension_options,
        default=table_dims_default,
    )

    st.header("Filtros")
    filters: Dict[str, List[str]] = {}
    for col in [c for c in DEFAULT_FILTERS if c in data.columns]:
        options = sorted([str(x) for x in data[col].dropna().unique().tolist() if str(x).strip() != ""])
        selected = st.multiselect(col, options=options, default=[])
        filters[col] = selected

filtered = apply_filters(data, filters)

if filtered.empty:
    st.warning("Nenhum dado encontrado com os filtros aplicados.")
    st.stop()

# =========================================================
# CORE CALCULATIONS
# =========================================================
current = calculate_share_for_periods(filtered, metric, tuple(current_period_keys))
previous = calculate_share_for_periods(filtered, metric, tuple(previous_period_keys))
trend = build_trend_table(filtered, metric)

acc_options = get_period_options(filtered, "ACUMULADO")
acc_map = dict(zip(acc_options["PERIODO_CHAVE"], acc_options["PERIODO_LABEL"]))
ytd_key = "YTD_1" if "YTD_1" in acc_map else None
mat_key = "MAT_1" if "MAT_1" in acc_map else None
ytd = calculate_share_for_period(filtered, metric, ytd_key) if ytd_key else {"share": 0, "ncdr": 0, "outros": 0, "total": 0}
mat = calculate_share_for_period(filtered, metric, mat_key) if mat_key else {"share": 0, "ncdr": 0, "outros": 0, "total": 0}

share_delta_pp = (current["share"] - previous["share"]) * 100
sales_delta = current["ncdr"] - previous["ncdr"]
market_delta = current["total"] - previous["total"]

hero_left, hero_right = st.columns([1.7, 1])
with hero_left:
    st.markdown(
        f'''
        <div class="hero-card">
            <div class="hero-small">Participação atual no mercado filtrado</div>
            <div class="hero-big">{fmt_pct(current['share'])}</div>
            <div class="hero-small">Período: {current_period_title} &nbsp;&nbsp;|&nbsp;&nbsp; Comparativo: {previous_period_title}</div>
        </div>
        ''',
        unsafe_allow_html=True,
    )
with hero_right:
    st.markdown(
        f'''
        <div class="insight-box">
            <strong>Leitura rápida:</strong><br>
            Share atual: {fmt_pct(current['share'])}<br>
            Variação vs período anterior: {fmt_delta_pp(share_delta_pp)}<br>
            Venda própria no período: {display_metric_value(current['ncdr'], metric)}
        </div>
        ''',
        unsafe_allow_html=True,
    )

ytd_prev_key = "YTD_2" if "YTD_2" in acc_map else None
mat_prev_key = "MAT_2" if "MAT_2" in acc_map else None
ytd_prev = calculate_share_for_period(filtered, metric, ytd_prev_key) if ytd_prev_key else {"share": 0, "ncdr": 0, "outros": 0, "total": 0}
mat_prev = calculate_share_for_period(filtered, metric, mat_prev_key) if mat_prev_key else {"share": 0, "ncdr": 0, "outros": 0, "total": 0}

metric_cards = [
    (f"N C do Rego | {current_period_title}", display_metric_value(current["ncdr"], metric), display_metric_value(sales_delta, metric)),
    (f"Outros | {current_period_title}", display_metric_value(current["outros"], metric), None),
    (f"Mercado total | {current_period_title}", display_metric_value(current["total"], metric), display_metric_value(market_delta, metric)),
    ("Share atual", fmt_pct(current["share"]), fmt_delta_pp(share_delta_pp)),
    (f"Share {acc_map.get('YTD_1', 'YTD Atual')}", fmt_pct(ytd["share"]), None),
    (f"Share {acc_map.get('YTD_2', 'YTD 25')}", fmt_pct(ytd_prev["share"]), None),
    (f"Share {acc_map.get('MAT_1', 'MAT Atual')}", fmt_pct(mat["share"]), None),
    (f"Share {acc_map.get('MAT_2', 'MAT 25')}", fmt_pct(mat_prev["share"]), None),
]
metric_cols = st.columns(4)
for idx, (label, value, delta) in enumerate(metric_cards):
    with metric_cols[idx % 4]:
        st.metric(label, value, delta=delta)

st.markdown('<div class="section-label">Painéis de análise</div>', unsafe_allow_html=True)

panel_options = [
    "Resumo executivo",
    "Tendência e ranking",
    "Share por player",
    "Comparação entre períodos",
    "Grade analítica",
    "Tabelas detalhadas",
    "Base e diagnóstico",
    "Estoque e oportunidade",
]
active_panel = st.radio(
    "Painel ativo",
    options=panel_options,
    horizontal=True,
    label_visibility="collapsed",
    key="active_panel_v6",
)

if active_panel == "Resumo executivo":
    executive_blocks = {
        "Tendência": "trend",
        "Composição": "pie",
        "Insight": "insight",
        "Escopo": "scope",
    }
    block_labels = list(executive_blocks.keys())
    st.markdown('<div class="mini-help">Na visão executiva, você pode reorganizar os blocos arrastando com o mouse. A ordem fica preservada durante a sessão atual.</div>', unsafe_allow_html=True)
    if SORTABLES_AVAILABLE:
        ordered_labels = sort_items(
            block_labels,
            direction="horizontal",
            key="exec_cards_sort",
            custom_style="""
                .sortable-item {background: #ffffff; border: 1px solid #E6ECF5; border-radius: 14px; padding: 10px 16px; font-weight: 700; color: #102A43; box-shadow: 0 4px 14px rgba(16,42,67,0.05);}
                .sortable-component {gap: 10px; margin-bottom: 12px;}
            """,
        )
    else:
        ordered_labels = block_labels

    def _exec_figure_style(fig, title: str, height: int = 430):
        fig.update_layout(
            title={"text": title, "x": 0.02, "xanchor": "left", "font": {"size": 18, "family": "Inter, sans-serif", "color": "#102A43"}},
            height=height,
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="#FFFFFF",
            margin=dict(l=18, r=18, t=64, b=18),
            hoverlabel=dict(bgcolor="#102A43", font_color="white", font_size=12),
            font=dict(family="Inter, sans-serif", color="#243B53"),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        )
        fig.update_xaxes(showgrid=False, linecolor="#D9E2EC", tickfont=dict(size=11))
        fig.update_yaxes(gridcolor="#EAF0F6", zeroline=False, tickfont=dict(size=11))
        return fig

    def _render_exec_block(block_key: str):
        if block_key == "trend":
            trend_plot = trend.copy()
            trend_plot["SHARE_LABEL"] = trend_plot["SHARE_PCT"].map(lambda x: f"{x:.1f}%")
            fig_trend = go.Figure()
            fig_trend.add_trace(go.Scatter(
                x=trend_plot["PERIODO_LABEL"],
                y=trend_plot["SHARE_PCT"],
                mode="lines+markers+text",
                name="Share %",
                text=trend_plot["SHARE_LABEL"],
                textposition="top center",
                line=dict(width=4, color=PRIMARY_COLOR, shape="spline", smoothing=0.45),
                marker=dict(size=10, color="#FFFFFF", line=dict(color=PRIMARY_COLOR, width=3)),
                fill="tozeroy",
                fillcolor="rgba(46,125,255,0.10)",
                hovertemplate="<b>%{x}</b><br>Share: %{y:.2f}%<extra></extra>",
            ))
            fig_trend = _exec_figure_style(fig_trend, "Evolução mensal do market share")
            fig_trend.update_yaxes(title="Share (%)", ticksuffix="%")
            st.plotly_chart(fig_trend, use_container_width=True)
        elif block_key == "pie":
            pie_df = pd.DataFrame({"Grupo": [PROVIDER_OF_INTEREST, "OUTROS"], "Valor": [current["ncdr"], current["outros"]]})
            pie_df["Pct"] = pie_df["Valor"] / pie_df["Valor"].sum()
            fig_pie = go.Figure(data=[go.Pie(
                labels=pie_df["Grupo"],
                values=pie_df["Valor"],
                hole=0.64,
                sort=False,
                direction="clockwise",
                marker=dict(colors=[PRIMARY_COLOR, "#DCE6F5"], line=dict(color="#FFFFFF", width=3)),
                textinfo="label+percent",
                textposition="outside",
                hovertemplate="<b>%{label}</b><br>Valor: %{value:,.0f}<br>Participação: %{percent}<extra></extra>",
            )])
            fig_pie = _exec_figure_style(fig_pie, f"Composição do mercado | {current_period_title}")
            fig_pie.update_layout(showlegend=False, annotations=[dict(text=f"{fmt_pct(current['share'])}<br><span style='font-size:11px;color:#486581;'>share N C do Rego</span>", x=0.5, y=0.5, showarrow=False, font=dict(size=22, color="#102A43"))])
            st.plotly_chart(fig_pie, use_container_width=True)
        elif block_key == "insight":
            direction = "ganhou" if share_delta_pp >= 0 else "perdeu"
            icon = "▲" if share_delta_pp >= 0 else "▼"
            tone = ACCENT_COLOR if share_delta_pp >= 0 else DANGER_COLOR
            st.markdown(
                f'<div class="insight-box" style="border-left-color:{tone}; min-height: 430px;"><strong style="font-size:1.05rem;">Insight principal</strong><br><div style="margin-top:12px; font-size:1rem; line-height:1.7;">{icon} A N C do Rego <strong>{direction}</strong> <strong>{abs(share_delta_pp):.2f} p.p.</strong> de share em relação a <strong>{previous_period_title}</strong>.<br><br>No recorte atual, sua participação representa <strong>{fmt_pct(current["share"])}</strong> do mercado filtrado.<br><br>Período atual: <strong>{current_period_title}</strong><br>Período comparativo: <strong>{previous_period_title}</strong></div></div>',
                unsafe_allow_html=True,
            )
        elif block_key == "scope":
            loaded_files = filtered["ARQUIVO_ORIGEM"].dropna().nunique() if "ARQUIVO_ORIGEM" in filtered.columns else 0
            providers = filtered["PROVEDOR"].dropna().nunique() if "PROVEDOR" in filtered.columns else 0
            skus = filtered["SKU_CHAVE"].dropna().nunique() if "SKU_CHAVE" in filtered.columns else 0
            states = filtered["ESTADO"].dropna().nunique() if "ESTADO" in filtered.columns else 0
            st.markdown(
                f'<div class="insight-box" style="min-height: 430px;"><strong style="font-size:1.05rem;">Escopo filtrado</strong><div style="display:grid; grid-template-columns: 1fr 1fr; gap: 14px; margin-top:14px;"><div style="background:#F8FBFF; border-radius:14px; padding:14px;"><div style="font-size:0.82rem; color:#486581;">Arquivos</div><div style="font-size:1.35rem; font-weight:800; color:#102A43;">{loaded_files}</div></div><div style="background:#F8FBFF; border-radius:14px; padding:14px;"><div style="font-size:0.82rem; color:#486581;">Provedores</div><div style="font-size:1.35rem; font-weight:800; color:#102A43;">{fmt_int(providers)}</div></div><div style="background:#F8FBFF; border-radius:14px; padding:14px;"><div style="font-size:0.82rem; color:#486581;">SKUs</div><div style="font-size:1.35rem; font-weight:800; color:#102A43;">{fmt_int(skus)}</div></div><div style="background:#F8FBFF; border-radius:14px; padding:14px;"><div style="font-size:0.82rem; color:#486581;">Estados</div><div style="font-size:1.35rem; font-weight:800; color:#102A43;">{fmt_int(states)}</div></div></div></div>',
                unsafe_allow_html=True,
            )

    row1 = st.columns(2)
    for i, label in enumerate(ordered_labels[:2]):
        with row1[i]:
            _render_exec_block(executive_blocks[label])
    row2 = st.columns(2)
    for i, label in enumerate(ordered_labels[2:4]):
        with row2[i]:
            _render_exec_block(executive_blocks[label])


elif active_panel == "Tendência e ranking":

    left, right = st.columns([1.1, 1])
    with left:
        ranking = get_top_dimension_rows_for_periods(filtered, metric, tuple(current_period_keys), ranking_dimension, top_n=15)
        fig_rank = px.bar(
            ranking,
            x=ranking_dimension,
            y="MARKET_SHARE",
            text="MARKET_SHARE",
            title=f"Top 15 {ranking_dimension} por market share | {current_period_title}",
        )
        fig_rank.update_traces(texttemplate="%{text:.1%}", textposition="outside", marker_color=PRIMARY_COLOR, hovertemplate="<b>%{x}</b><br>Share: %{y:.2%}<extra></extra>")
        fig_rank.update_layout(template="plotly_white", yaxis_tickformat=".1%", height=520, paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="#FFFFFF", margin=dict(l=10,r=10,t=60,b=10), font=dict(family="Inter, sans-serif", color="#243B53"))
        fig_rank.update_xaxes(showgrid=False)
        fig_rank.update_yaxes(gridcolor="#EAF0F6")
        st.plotly_chart(fig_rank, use_container_width=True)

    with right:
        ranking2 = ranking.sort_values("MERCADO_TOTAL", ascending=False).copy()
        ranking2_display = ranking2[[ranking_dimension, PROVIDER_OF_INTEREST, "OUTROS", "MERCADO_TOTAL", "MARKET_SHARE"]].copy()
        st.dataframe(prepare_table_for_display(ranking2_display, metric), use_container_width=True, hide_index=True)


elif active_panel == "Share por player":
    st.markdown('<div class="section-label">Share de qualquer player dentro do mercado filtrado ou mercado montado</div>', unsafe_allow_html=True)
    st.markdown('<div class="mini-help">Use os filtros da lateral para montar o universo. Depois escolha o player para ver share e rank dentro desse mercado. No modo "mercado montado", o app pega as combinações que o player possui e monta o universo total dessas combinações.</div>', unsafe_allow_html=True)
    st.caption(f"Período aplicado nesta análise: {current_period_title}")

    entity_col_options = [c for c in ["FABRICANTE", "GRUPO_FABRICANTE", "PROVEDOR"] if c in filtered.columns]
    if not entity_col_options:
        entity_col_options = [c for c in filtered.columns if filtered[c].dtype == "object"][:5]

    sp1, sp2, sp3 = st.columns([1.2, 1.4, 1.2])
    with sp1:
        entity_col = st.selectbox("Entidade para rankear", options=entity_col_options, index=0, key="player_entity_col")
    entity_values = sorted([v for v in filtered[entity_col].dropna().astype(str).str.strip().unique().tolist() if v])
    if not entity_values:
        st.warning("Não há valores disponíveis para a entidade escolhida dentro do recorte filtrado.")
    else:
        default_idx = 0
        for preferred in ["GEOLAB", "GERMED", "LEGRAND"]:
            matches = [i for i, v in enumerate(entity_values) if preferred in v.upper()]
            if matches:
                default_idx = matches[0]
                break
        with sp2:
            target_entity = st.selectbox("Player alvo", options=entity_values, index=default_idx, key="player_target")
        with sp3:
            scope_mode = st.radio(
                "Universo de análise",
                options=["Mercado filtrado atual", "Mercado montado pelo player"],
                horizontal=False,
                key="player_scope_mode",
            )

        market_build_defaults = [c for c in ["MOLECULA", "FORMA FARMACÊUTICA"] if c in filtered.columns]
        build_fields_options = [c for c in ["MOLECULA", "FORMA FARMACÊUTICA", "APRESENTAÇÃO", "PRODUTO", "EAN"] if c in filtered.columns]
        breakdown_default = [c for c in ["MOLECULA", "FORMA FARMACÊUTICA", "APRESENTAÇÃO"] if c in filtered.columns]

        if scope_mode == "Mercado montado pelo player":
            st.info("No mercado montado, o universo é formado pelas combinações que o player possui dentro dos filtros atuais. O padrão recomendado é comparar por MOLECULA + FORMA FARMACÊUTICA, para medir o posicionamento real do player contra os demais fabricantes no mesmo mercado.")
            market_build_fields = st.multiselect(
                "Campos para montar o mercado do player",
                options=build_fields_options,
                default=market_build_defaults if market_build_defaults else build_fields_options[:1],
                key="player_market_fields",
                help="Exemplo: se você filtrar Genéricos e escolher Legrand, o app pega as combinações de MOLECULA + FORMA FARMACÊUTICA que a Legrand tem nesse recorte e compara com os outros fabricantes nessas mesmas combinações."
            )
            if not market_build_fields:
                market_build_fields = market_build_defaults if market_build_defaults else build_fields_options[:1]
            required_fields = [c for c in ["MOLECULA", "FORMA FARMACÊUTICA"] if c in filtered.columns]
            for req in required_fields:
                if req not in market_build_fields:
                    market_build_fields = list(dict.fromkeys(list(market_build_fields) + [req]))
            st.caption("Mercado montado atual: " + " + ".join(market_build_fields))
        else:
            market_build_fields = []

        ranking_players, mounted_combos = summarize_entity_share_for_periods(
            filtered,
            metric,
            tuple(current_period_keys),
            entity_col,
            target_entity,
            scope_mode,
            tuple(market_build_fields),
        )
        player_base, _ = prepare_player_period_base(
            filtered,
            tuple(current_period_keys),
            entity_col,
            target_entity,
            scope_mode,
            tuple(market_build_fields),
        )

        if scope_mode == "Mercado montado pelo player" and mounted_combos.empty:
            st.warning("Esse player não possui combinações suficientes para montar o mercado com os campos escolhidos.")

        if ranking_players.empty:
            st.info("Sem dados para esse player dentro do recorte selecionado.")
        else:
            target_row = ranking_players[ranking_players[entity_col].astype(str) == str(target_entity)].head(1)
            if target_row.empty:
                target_rank = None
                target_share = 0.0
                target_sales = 0.0
                universe_total = float(ranking_players["MERCADO_TOTAL"].max()) if "MERCADO_TOTAL" in ranking_players.columns else 0.0
            else:
                target_rank = int(target_row["RANK"].iloc[0])
                target_share = float(target_row["SHARE_PLAYER"].iloc[0])
                target_sales = float(target_row["VENDA_PLAYER"].iloc[0])
                universe_total = float(target_row["MERCADO_TOTAL"].iloc[0])

            m1, m2, m3, m4 = st.columns(4)
            with m1:
                st.metric("Share do player", fmt_pct(target_share))
            with m2:
                st.metric("Rank do player", fmt_int(target_rank) if target_rank is not None else "-")
            with m3:
                st.metric(f"Venda {target_entity}", display_metric_value(target_sales, metric))
            with m4:
                extra_label = "Mercado montado" if scope_mode == "Mercado montado pelo player" else "Mercado total"
                st.metric(extra_label, display_metric_value(universe_total, metric))

            if scope_mode == "Mercado montado pelo player" and not mounted_combos.empty:
                st.markdown(
                    f'<div class="note-box">Mercado montado por <strong>{target_entity}</strong> usando {", ".join(market_build_fields)}. Combinações encontradas: <strong>{fmt_int(len(mounted_combos))}</strong>.</div>',
                    unsafe_allow_html=True,
                )

            left_player, right_player = st.columns([1.15, 0.85])
            with left_player:
                rank_top = ranking_players.head(15).copy()
                fig_player = px.bar(
                    rank_top,
                    x=entity_col,
                    y="SHARE_PLAYER",
                    text="SHARE_PLAYER",
                    title=f"Top 15 {entity_col} por share | {current_period_title}",
                )
                fig_player.update_traces(
                    texttemplate="%{text:.1%}",
                    textposition="outside",
                    marker_color=PRIMARY_COLOR,
                    hovertemplate="<b>%{x}</b><br>Share: %{y:.2%}<br>Venda: %{customdata[0]:,.0f}<extra></extra>",
                    customdata=np.stack([rank_top["VENDA_PLAYER"]], axis=-1),
                )
                fig_player.update_layout(
                    template="plotly_white",
                    yaxis_tickformat=".1%",
                    height=460,
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="#FFFFFF",
                    margin=dict(l=10, r=10, t=60, b=10),
                    font=dict(family="Inter, sans-serif", color="#243B53"),
                )
                fig_player.update_xaxes(showgrid=False)
                fig_player.update_yaxes(gridcolor="#EAF0F6")
                st.plotly_chart(fig_player, use_container_width=True)

            with right_player:
                ranking_show = ranking_players.rename(columns={
                    entity_col: "Player",
                    "VENDA_PLAYER": f"Venda {target_entity if False else 'Player'}",
                    "MERCADO_TOTAL": "Mercado Total",
                    "SHARE_PLAYER": "Share Player",
                }).copy()
                ranking_show[f"Venda Player"] = ranking_show.pop(f"Venda {target_entity if False else 'Player'}")
                render_excel_like_table(
                    prepare_table_for_display(ranking_show, metric),
                    height=460,
                    freeze_until="Player",
                    key="player_rank_grid",
                    high_threshold=share_high,
                    medium_threshold=share_medium,
                    width_mode=grid_width_mode,
                )

            st.markdown("#### Share do player por molécula/apresentação/produto")
            breakdown_fields = st.multiselect(
                "Quebrar o player por",
                options=build_fields_options,
                default=breakdown_default if breakdown_default else build_fields_options[:1],
                key="player_breakdown_fields",
            )
            top_break_rows = st.number_input("Máx. linhas da quebra do player", min_value=50, max_value=5000, value=500, step=50, key="player_break_top")
            player_breakdown = build_entity_breakdown_table_for_periods(
                filtered,
                metric,
                tuple(current_period_keys),
                entity_col,
                target_entity,
                scope_mode,
                tuple(market_build_fields),
                tuple(breakdown_fields),
                top_n=int(top_break_rows),
            )
            if player_breakdown.empty:
                st.info("Sem dados para montar a quebra do player com os campos escolhidos.")
            else:
                player_breakdown_show = player_breakdown.rename(columns={
                    entity_col: "Player",
                    "VENDA_PLAYER": "Venda Player",
                    "MERCADO_TOTAL": "Mercado Total",
                    "SHARE_PLAYER": "Share Player",
                })
                render_excel_like_table(
                    prepare_table_for_display(player_breakdown_show, metric),
                    height=620,
                    freeze_until=breakdown_fields[-1] if breakdown_fields else "Player",
                    key="player_breakdown_grid",
                    high_threshold=share_high,
                    medium_threshold=share_medium,
                    width_mode=grid_width_mode,
                )

            export_sheets = {
                "Ranking_Player": ranking_players,
                "Quebra_Player": player_breakdown if 'player_breakdown' in locals() else pd.DataFrame(),
            }
            if not mounted_combos.empty:
                export_sheets["Mercado_Montado"] = mounted_combos
            render_bundle_export_button(
                export_sheets,
                f"dashboard_farma_share_player_{safe_slug(target_entity)}",
                "Baixar análise de share do player em Excel (.xlsx)",
            )

elif active_panel == "Comparação entre períodos":
    comp = build_period_comparison_for_periods(filtered, metric, tuple(current_period_keys), tuple(previous_period_keys), comparison_dimension, top_n=25)

    left, right = st.columns([1.1, 1])
    with left:
        comp_plot = comp.sort_values("VAR_SHARE_PP", ascending=True).copy()
        comp_plot["Cor"] = np.where(comp_plot["VAR_SHARE_PP"] >= 0, "Ganho", "Perda")
        fig_comp = px.bar(
            comp_plot,
            x="VAR_SHARE_PP",
            y=comparison_dimension,
            color="Cor",
            color_discrete_map={"Ganho": ACCENT_COLOR, "Perda": DANGER_COLOR},
            orientation="h",
            title=f"Ganho/perda de share por {comparison_dimension}",
            labels={"VAR_SHARE_PP": "Variação de share (p.p.)"},
        )
        fig_comp.update_layout(template="plotly_white", height=720, paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="#FFFFFF", margin=dict(l=10,r=10,t=60,b=10), font=dict(family="Inter, sans-serif", color="#243B53"), legend=dict(orientation="h", y=1.02, x=1, xanchor="right"))
        fig_comp.update_xaxes(gridcolor="#EAF0F6")
        fig_comp.update_yaxes(showgrid=False)
        st.plotly_chart(fig_comp, use_container_width=True)

    with right:
        comp_show = comp.copy()
        comp_show["SHARE_A"] = comp_show["SHARE_A"].map(fmt_pct)
        comp_show["SHARE_B"] = comp_show["SHARE_B"].map(fmt_pct)
        comp_show["VAR_SHARE_PP"] = comp_show["VAR_SHARE_PP"].map(lambda x: f"{x:+.2f} p.p.".replace(".", ","))
        if metric == "Unidades":
            for c in ["NCDR_A", "NCDR_B", "VAR_NCDR", "MERCADO_A", "MERCADO_B", "VAR_MERCADO"]:
                comp_show[c] = comp_show[c].map(fmt_int)
        else:
            for c in ["NCDR_A", "NCDR_B", "VAR_NCDR", "MERCADO_A", "MERCADO_B", "VAR_MERCADO"]:
                comp_show[c] = comp_show[c].map(fmt_money)
        st.dataframe(comp_show, use_container_width=True, hide_index=True)

elif active_panel == "Grade analítica":
    st.markdown("**Tabela estilo Excel por item filtrado, com estoque atual e exportação completa**")
    item_dimension_options = [c for c in ["PRODUTO", "APRESENTAÇÃO", "FORMA FARMACÊUTICA", "EAN", "FABRICANTE", "MOLECULA", "CATEGORIA", "ESTADO"] if c in filtered.columns]
    default_item_fields = [c for c in ["PRODUTO", "APRESENTAÇÃO", "EAN"] if c in item_dimension_options]

    grid_col1, grid_col2, grid_col3 = st.columns([1.4, 1, 0.8])
    with grid_col1:
        item_fields = st.multiselect(
            "Colunas que identificam cada linha da grade",
            options=item_dimension_options,
            default=default_item_fields if default_item_fields else item_dimension_options[:3],
            key="item_fields_grid",
        )
    with grid_col2:
        grid_sort = st.selectbox(
            "Ordenar por",
            options=["MERCADO_TOTAL", PROVIDER_OF_INTEREST, "OUTROS", "MARKET_SHARE"],
            index=0,
            key="grid_sort",
        )
    with grid_col3:
        top_n_grid = st.number_input("Qtd. máxima de linhas", min_value=50, max_value=5000, value=500, step=50, key="top_n_grid")

    grade_view = st.radio(
        "Visão da grade",
        options=["Grade do período", "Grade YTD/MAT por ano", "Subtotais"],
        horizontal=True,
        label_visibility="collapsed",
        key="grade_view_v6",
    )

    if grade_view == "Grade do período":
        search_period = st.text_input("Busca textual dentro da grade do período", placeholder="Digite produto, fabricante, molécula, EAN...", key="search_grid_period")
        base_period = filtered[filtered["PERIODO_CHAVE"].isin(current_period_keys)].copy()
        item_grid = build_item_grid_table_for_periods(filtered, metric, tuple(current_period_keys), tuple(item_fields), top_n=int(top_n_grid), sort_by=grid_sort)
        item_grid = merge_stock_into_grid(item_grid, base_period, stock_data, item_fields)
        item_grid = enrich_grid_with_stock_diagnostics(item_grid, filtered, item_fields, current_period_keys, share_high=share_high, share_medium=share_medium, low_days=30, high_days=90)
        item_grid = filter_table_by_text(item_grid, search_period)
        item_grid_show = rename_snapshot_columns_for_executive_view(prepare_table_for_display(item_grid, metric))
        render_excel_like_table(item_grid_show, height=650, freeze_until="APRESENTAÇÃO", key="grid_periodo", high_threshold=share_high, medium_threshold=share_medium, width_mode=grid_width_mode)
        render_export_buttons(item_grid, "dashboard_farma_grade_analitica", "grade analítica")
        render_bundle_export_button(
            {"Grade_Periodo": item_grid},
            "dashboard_farma_grade_analitica_bundle",
            "Baixar grade do período em Excel (.xlsx)",
        )

    elif grade_view == "Grade YTD/MAT por ano":
        focus = st.selectbox("Exibir", ["AMBOS", "YTD", "MAT"], index=0, key="snapshot_focus")
        search_snapshot = st.text_input("Busca textual dentro da grade YTD/MAT", placeholder="Digite produto, fabricante, molécula, EAN...", key="search_grid_snapshot")
        snapshot_base_keys = [k for k in ["YTD_1", "YTD_2", "MAT_1", "MAT_2"] if k in filtered["PERIODO_CHAVE"].unique().tolist()]
        base_snapshot = filtered[filtered["PERIODO_CHAVE"].isin(snapshot_base_keys)].copy()
        snapshot_grid = build_snapshot_item_grid_table(filtered, metric, item_fields, top_n=int(top_n_grid), focus=focus)
        snapshot_grid = merge_stock_into_grid(snapshot_grid, base_snapshot, stock_data, item_fields)
        snapshot_grid = enrich_grid_with_stock_diagnostics(snapshot_grid, filtered, item_fields, current_period_keys, share_high=share_high, share_medium=share_medium, low_days=30, high_days=90)
        snapshot_grid = filter_table_by_text(snapshot_grid, search_snapshot)
        snapshot_grid_show = rename_snapshot_columns_for_executive_view(prepare_table_for_display(snapshot_grid, metric))
        render_excel_like_table(snapshot_grid_show, height=650, freeze_until="APRESENTAÇÃO", key="grid_ytd_mat", high_threshold=share_high, medium_threshold=share_medium, width_mode=grid_width_mode)
        render_export_buttons(snapshot_grid, "dashboard_farma_grade_ytd_mat_anos", "grade YTD/MAT por ano")
        render_bundle_export_button(
            {"Grade_YTD_MAT": snapshot_grid},
            "dashboard_farma_grade_ytd_mat_bundle",
            "Baixar grade YTD/MAT em Excel (.xlsx)",
        )

    elif grade_view == "Subtotais":
        subtotal_dim = st.selectbox("Subtotal por", [c for c in ["FABRICANTE", "MOLECULA"] if c in filtered.columns], index=0, key="subtotal_dim")
        subtotal_table = build_item_grid_table_for_periods(filtered, metric, tuple(current_period_keys), (subtotal_dim,), top_n=10000, sort_by="MERCADO_TOTAL")
        if stock_data is not None and not stock_data.empty and subtotal_dim in ["FABRICANTE", "MOLECULA"]:
            subtotal_table = merge_stock_into_grid(subtotal_table, filtered[filtered["PERIODO_CHAVE"].isin(current_period_keys)], stock_data, [subtotal_dim])
        subtotal_table = enrich_grid_with_stock_diagnostics(subtotal_table, filtered, [subtotal_dim], current_period_keys, share_high=share_high, share_medium=share_medium, low_days=30, high_days=90)
        subtotal_show = rename_snapshot_columns_for_executive_view(prepare_table_for_display(subtotal_table, metric))
        render_excel_like_table(subtotal_show, height=560, freeze_until=subtotal_dim, key="subtotal_grid", high_threshold=share_high, medium_threshold=share_medium, width_mode=grid_width_mode)
        render_bundle_export_button(
            {f"Subtotal_{subtotal_dim}": subtotal_table},
            f"dashboard_farma_subtotal_{safe_slug(subtotal_dim)}",
            f"Baixar subtotal por {subtotal_dim} em Excel (.xlsx)",
        )

elif active_panel == "Tabelas detalhadas":
    monthly_keys = monthly_options["PERIODO_CHAVE"].tolist()
    _label_map_filtered = get_period_label_map(filtered)
    default_detail_labels = [_label_map_filtered.get(k, k) for k in current_period_keys]
    if analysis_mode in ["Acumulado (N meses)", "Intervalo livre"]:
        default_detail_labels = list(dict.fromkeys(default_detail_labels + [_label_map_filtered.get(k, k) for k in previous_period_keys]))
    else:
        default_detail_labels = [current_label, previous_label] if current_label != previous_label else [current_label]
    monthly_labels_selected = st.multiselect(
        "Períodos mensais para a tabela detalhada",
        options=monthly_options["PERIODO_LABEL"].tolist(),
        default=default_detail_labels,
        key="table_periods",
    )
    monthly_keys_selected = [monthly_label_to_key[lbl] for lbl in monthly_labels_selected]

    detail_view = st.radio(
        "Visão da tabela detalhada",
        options=["Tabela mensal", "Tabela YTD/MAT"],
        horizontal=True,
        label_visibility="collapsed",
        key="detail_view_v6",
    )

    if detail_view == "Tabela mensal":
        search_monthly_detail = st.text_input("Busca textual dentro da tabela mensal", placeholder="Digite qualquer texto para localizar linhas...", key="search_monthly_detail")
        monthly_table = build_detailed_table(filtered, metric, monthly_keys_selected, detail_fields)
        monthly_table = filter_table_by_text(monthly_table, search_monthly_detail)
        monthly_table_show = rename_snapshot_columns_for_executive_view(prepare_table_for_display(monthly_table, metric))
        render_excel_like_table(monthly_table_show, height=620, freeze_until="APRESENTAÇÃO", key="detalhe_mensal", high_threshold=share_high, medium_threshold=share_medium, width_mode=grid_width_mode)
        render_export_buttons(monthly_table, "dashboard_farma_tabela_mensal_v2", "tabela mensal")
        render_bundle_export_button({"Tabela_Mensal": monthly_table}, "dashboard_farma_tabela_mensal_bundle", "Baixar tabela mensal em Excel (.xlsx)")

    elif detail_view == "Tabela YTD/MAT":
        search_snapshot_detail = st.text_input("Busca textual dentro da tabela YTD/MAT", placeholder="Digite qualquer texto para localizar linhas...", key="search_snapshot_detail")
        snapshot_keys = [k for k in ["YTD_1", "YTD_2", "MAT_1", "MAT_2"] if k in filtered["PERIODO_CHAVE"].unique().tolist()]
        snapshot_table = build_detailed_table(filtered, metric, snapshot_keys, detail_fields)
        snapshot_table = filter_table_by_text(snapshot_table, search_snapshot_detail)
        snapshot_table_show = rename_snapshot_columns_for_executive_view(prepare_table_for_display(snapshot_table, metric))
        render_excel_like_table(snapshot_table_show, height=620, freeze_until="APRESENTAÇÃO", key="detalhe_snapshot", high_threshold=share_high, medium_threshold=share_medium, width_mode=grid_width_mode)
        render_export_buttons(snapshot_table, "dashboard_farma_tabela_ytd_mat_v2", "tabela YTD/MAT")
        render_bundle_export_button({"Tabela_YTD_MAT": snapshot_table}, "dashboard_farma_tabela_ytd_mat_bundle", "Baixar tabela YTD/MAT em Excel (.xlsx)")

elif active_panel == "Base e diagnóstico":
    c1, c2 = st.columns(2)
    with c1:
        st.write("**Campos disponíveis na base**")
        cols_df = pd.DataFrame({"coluna": list(filtered.columns)})
        st.dataframe(cols_df, use_container_width=True, hide_index=True, height=350)
    with c2:
        st.write("**Amostra da base filtrada**")
        st.dataframe(filtered.head(200), use_container_width=True, hide_index=True, height=350)

    render_export_buttons(filtered, "dashboard_farma_base_filtrada_v2", "base filtrada")


elif active_panel == "Estoque e oportunidade":
    item_dimension_options = [c for c in ["PRODUTO", "APRESENTAÇÃO", "FORMA FARMACÊUTICA", "EAN", "FABRICANTE", "MOLECULA", "CATEGORIA", "ESTADO"] if c in filtered.columns]
    default_item_fields = [c for c in ["PRODUTO", "APRESENTAÇÃO", "EAN"] if c in item_dimension_options]
    if not item_dimension_options:
        item_dimension_options = list(filtered.columns[: min(7, len(filtered.columns))])
        default_item_fields = item_dimension_options[: min(3, len(item_dimension_options))]
    st.markdown('<div class="section-label">Painel de oportunidade e risco</div>', unsafe_allow_html=True)
    op1, op2, op3, op4 = st.columns([1.3, 1, 1, 0.9])
    with op1:
        risk_fields = st.multiselect(
            "Linhas do painel",
            options=item_dimension_options,
            default=default_item_fields if default_item_fields else item_dimension_options[:3],
            key="risk_fields",
        )
    with op2:
        low_days = st.number_input("Estoque baixo até (dias)", min_value=1, max_value=180, value=30, step=5, key="low_days")
    with op3:
        high_days = st.number_input("Estoque alto a partir de (dias)", min_value=30, max_value=365, value=90, step=5, key="high_days")
    with op4:
        risk_top_n = st.number_input("Máx. linhas do painel", min_value=100, max_value=5000, value=1000, step=100, key="risk_top_n")

    risk_search = st.text_input("Busca textual no painel de oportunidade e risco", placeholder="Digite produto, molécula, fabricante, EAN...", key="risk_search")
    opportunity_table = build_opportunity_risk_table(
        filtered,
        risk_fields,
        current_period_keys,
        stock_data,
        share_high=share_high,
        share_medium=share_medium,
        low_days=float(low_days),
        high_days=float(high_days),
        top_n=int(risk_top_n),
    )
    opportunity_table = filter_table_by_text(opportunity_table, risk_search)
    opportunity_show = rename_snapshot_columns_for_executive_view(prepare_table_for_display(opportunity_table, metric))

    summary_diag = summarize_opportunity_risk(opportunity_table)
    s1, s2, s3, s4 = st.columns(4)
    total_items = len(opportunity_table)
    risky = int(opportunity_table["ESTOQUE_SHARE_ALERTA"].astype(str).str.contains("Risco|Crítico", regex=True).sum()) if not opportunity_table.empty and "ESTOQUE_SHARE_ALERTA" in opportunity_table.columns else 0
    opps = int(opportunity_table["ESTOQUE_SHARE_ALERTA"].astype(str).str.contains("Oportunidade", regex=True).sum()) if not opportunity_table.empty and "ESTOQUE_SHARE_ALERTA" in opportunity_table.columns else 0
    avg_days = float(pd.to_numeric(opportunity_table.get("DIAS_ESTOQUE_ESTIMADOS", pd.Series(dtype=float)), errors="coerce").replace([np.inf, -np.inf], np.nan).dropna().mean()) if not opportunity_table.empty else 0.0
    with s1:
        st.metric("Itens no painel", fmt_int(total_items))
    with s2:
        st.metric("Itens em risco", fmt_int(risky))
    with s3:
        st.metric("Oportunidades", fmt_int(opps))
    with s4:
        st.metric("Dias médios de estoque", fmt_num(avg_days))

    left_risk, right_risk = st.columns([1.2, 1])
    with left_risk:
        if not summary_diag.empty:
            fig_diag = px.bar(summary_diag, x="Diagnóstico", y="Itens", text="Itens")
            fig_diag.update_layout(height=380, template="plotly_white", title="Quantidade de itens por diagnóstico", xaxis_title="", yaxis_title="Itens")
            st.plotly_chart(fig_diag, use_container_width=True)
        else:
            st.info("Sem dados suficientes para resumir o painel.")
    with right_risk:
        if not opportunity_table.empty and "DIAS_ESTOQUE_ESTIMADOS" in opportunity_table.columns and "MARKET_SHARE" in opportunity_table.columns:
            scatter_df = opportunity_table.copy()
            scatter_df["MARKET_SHARE_PCT"] = pd.to_numeric(scatter_df["MARKET_SHARE"], errors="coerce").fillna(0) * 100
            fig_scatter = px.scatter(
                scatter_df,
                x="DIAS_ESTOQUE_ESTIMADOS",
                y="MARKET_SHARE_PCT",
                size="MERCADO_TOTAL" if "MERCADO_TOTAL" in scatter_df.columns else None,
                hover_name="PRODUTO" if "PRODUTO" in scatter_df.columns else None,
                color="ESTOQUE_SHARE_ALERTA" if "ESTOQUE_SHARE_ALERTA" in scatter_df.columns else None,
                title="Share x dias de estoque",
            )
            fig_scatter.update_layout(height=380, template="plotly_white", xaxis_title="Dias de estoque", yaxis_title="Share (%)")
            st.plotly_chart(fig_scatter, use_container_width=True)

    st.markdown("#### Grade de oportunidade e risco")
    render_excel_like_table(opportunity_show, height=680, freeze_until="APRESENTAÇÃO", key="opportunity_grid", high_threshold=share_high, medium_threshold=share_medium, width_mode=grid_width_mode)
    render_bundle_export_button(
        {
            "Painel_Oportunidade_Risco": opportunity_table,
            "Resumo_Diagnostico": summary_diag,
        },
        "dashboard_farma_oportunidade_risco_bundle",
        "Baixar painel de oportunidade e risco em Excel (.xlsx)",
    )
