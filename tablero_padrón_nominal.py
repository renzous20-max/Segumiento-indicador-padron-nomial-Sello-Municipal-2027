import base64
from datetime import date, datetime
from io import BytesIO
import math
from pathlib import Path
import re
import unicodedata
import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="Cobertura Padrón Nominal",
    layout="wide",
    initial_sidebar_state="expanded",
)

BASE_DIR = Path(__file__).resolve().parent
ASSETS_DIR = BASE_DIR / "assets"
RUTA_EXCEL_FALLBACK = r"C:\Users\HP\Desktop\python\Padrón Nominal\indicador.xlsx"
RUTA_EXCEL_PATH = BASE_DIR / "indicador.xlsx"
RUTA_EXCEL = str(RUTA_EXCEL_PATH if RUTA_EXCEL_PATH.exists() else Path(RUTA_EXCEL_FALLBACK))

MESES = ["AGOSTO", "SETIEMBRE", "OCTUBRE", "NOVIEMBRE"]
ORDEN_MES = {m: i + 1 for i, m in enumerate(MESES)}

# Paleta GovTech Editorial (sobria, bajo ruido visual)
COLOR_META = "#0f6cbd"
COLOR_INDICADOR = "#1f7a4c"
COLOR_NUMERADOR = "#d97706"
COLOR_GRANATE = "#a6192e"
COLOR_ACENTO_UI = "#334155"
COLOR_ACENTO_HOVER = "#1e293b"
COLOR_LINEA = "#0f6cbd"
COLOR_FONDO_APP = "#f4f5f7"
COLOR_NAV_PLOMO = "#e6eaef"
COLOR_NAV_ACTIVO_BG = "#eef2f6"
COLOR_NAV_ACTIVO_FG = "#0f172a"
COLOR_NAV_BORDE = "#64748b"

SIDEBAR_WIDTH = 255
FILTROS_VACIOS = ("Seleccione", "Seleccione", "Seleccione")
FECHA_CIERRE_META_DEFAULT = date(2027, 11, 30)
MODO_META_DEFAULT = "crudo_excel"
MODO_SUPERAVIT_COMO_CERO = False  # Pon True para mostrar 0.00 pp cuando supera la meta

MODULOS_NAV = [
    (
        "Cobertura Padrón",
        """<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
            <path d="M3 10.5 12 3l9 7.5"></path>
            <path d="M5 9.5V20a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V9.5"></path>
        </svg>""",
    ),
    (
        "Resumen general",
        """<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
            <rect x="3" y="3" width="7" height="7" rx="1.5"></rect>
            <rect x="14" y="3" width="7" height="7" rx="1.5"></rect>
            <rect x="3" y="14" width="7" height="7" rx="1.5"></rect>
            <rect x="14" y="14" width="7" height="7" rx="1.5"></rect>
        </svg>""",
    ),
    (
        "Gráficos por Mes",
        """<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
            <path d="M3 20h18"></path>
            <path d="M6 16l4-5 3 3 5-7"></path>
            <path d="M15 7h3v3"></path>
        </svg>""",
    ),
    (
        "Detalle / Tabla",
        """<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
            <path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"></path>
            <path d="M14 3v6h6"></path>
            <path d="M8 13h8"></path>
            <path d="M8 17h6"></path>
        </svg>""",
    ),
    (
        "Guía técnica",
        """<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
            <path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20"></path>
            <path d="M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z"></path>
            <path d="M8 7h8"></path>
            <path d="M8 11h6"></path>
        </svg>""",
    ),
    (
        "Directorio de coordinadores",
        """<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
            <path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"></path>
            <circle cx="9" cy="7" r="4"></circle>
            <path d="M22 21v-2a4 4 0 0 0-3-3.87"></path>
            <path d="M16 3.13a4 4 0 0 1 0 7.75"></path>
        </svg>""",
    ),
]


def _quitar_tildes(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def _normalizar_clave(texto: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", _quitar_tildes(texto).lower()).strip()


def buscar_logo(*candidatos: str) -> Path | None:
    if not ASSETS_DIR.exists():
        return None
    exts = {".png", ".jpg", ".jpeg", ".webp"}
    archivos = [p for p in ASSETS_DIR.iterdir() if p.is_file() and p.suffix.lower() in exts]
    if not archivos:
        return None

    mapa_exacto = {_normalizar_clave(p.stem): p for p in archivos}
    for cand in candidatos:
        clave = _normalizar_clave(Path(cand).stem)
        if clave in mapa_exacto:
            return mapa_exacto[clave]

    for cand in candidatos:
        tokens = [t for t in _normalizar_clave(cand).split() if len(t) >= 3]
        if not tokens:
            continue
        for p in archivos:
            stem_norm = _normalizar_clave(p.stem)
            if any(tok in stem_norm for tok in tokens):
                return p
    return None


def img_to_data_uri(ruta: Path) -> str:
    ext = ruta.suffix.lower().lstrip(".")
    mime = "jpeg" if ext == "jpg" else (ext or "png")
    b64 = base64.b64encode(ruta.read_bytes()).decode("utf-8")
    return f"data:image/{mime};base64,{b64}"


st.markdown(
    f"""
    <style>
        :root {{
            --sidebar-w: {SIDEBAR_WIDTH}px;
            --card-pad-y: 22px;
            --card-pad-x: 26px;
            --card-gap: 18px;
        }}
        .stApp {{
            background-color: {COLOR_FONDO_APP};
            font-family: "Inter", "Segoe UI", -apple-system, BlinkMacSystemFont, sans-serif;
            font-variant-numeric: tabular-nums;
            -webkit-font-smoothing: antialiased;
            text-rendering: optimizeLegibility;
        }}
        [data-testid="stDeployButton"],
        [data-testid="stToolbar"],
        [data-testid="stMainMenu"],
        #MainMenu,
        header[data-testid="stHeader"] {{
            display: none !important;
        }}
        section[data-testid="stSidebar"] {{
            width: var(--sidebar-w) !important;
            min-width: var(--sidebar-w) !important;
            max-width: var(--sidebar-w) !important;
            background-color: {COLOR_FONDO_APP} !important;
            border-right: 1px solid #e2e6ec !important;
            transform: none !important;
            margin-left: 0 !important;
            z-index: 1001 !important;
        }}
        section[data-testid="stSidebar"] > div {{
            background-color: {COLOR_FONDO_APP} !important;
        }}
        [data-testid="stSidebarCollapseButton"],
        [data-testid="stSidebarCollapsedControl"],
        section[data-testid="stSidebar"] button[kind="header"],
        section[data-testid="stSidebar"] [data-testid="baseButton-header"],
        section[data-testid="stSidebar"] [data-testid="baseButton-headerNoPadding"],
        button[aria-label="Close sidebar"],
        button[aria-label="Cerrar barra lateral"],
        button[title="Close sidebar"],
        button[title="Cerrar barra lateral"],
        div[data-testid="stSidebar"] + div[data-testid="stSidebarResizeHandle"],
        section[data-testid="stSidebar"] > div[data-testid="stSidebarResizeHandle"],
        [data-testid="stSidebarResizer"] {{
            display: none !important;
            visibility: hidden !important;
            pointer-events: none !important;
        }}
        .top-logos-bar {{
            position: fixed;
            top: 0;
            left: var(--sidebar-w);
            right: 0;
            height: 74px;
            z-index: 999;
            pointer-events: none;
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
            padding: 6px 28px;
            background: #ffffff;
            border-bottom: 1px solid #e2e6ec;
        }}
        .top-logo-left, .top-logo-right {{
            display: flex;
            align-items: center;
            pointer-events: auto;
            min-width: 0;
        }}
        .top-logo-left img {{ max-height: 56px; max-width: 280px; width: auto; object-fit: contain; display: block; }}
        .top-logo-right img {{ max-height: 52px; max-width: 190px; width: auto; object-fit: contain; display: block; }}
        @media (max-width: 768px) {{
            .top-logos-bar {{ left: 0; padding: 6px 16px; }}
            .top-logo-left img {{ max-height: 44px; max-width: 180px; }}
        }}
        .block-container {{
            max-width: 1580px;
            margin: 0 auto;
            padding-top: 5.1rem;
            padding-left: 30px;
            padding-right: 30px;
            padding-bottom: 2rem;
        }}
        div[data-testid="stSidebarUserContent"] {{
            display: flex;
            flex-direction: column;
            min-height: calc(100vh - 2rem);
            padding-top: 1.25rem;
            padding-left: 0 !important;
            padding-right: 12px !important;
            padding-bottom: 0.85rem;
            background-color: {COLOR_FONDO_APP} !important;
        }}
        .sidebar-nav-title {{
            font-size: 0.78rem;
            font-weight: 700;
            letter-spacing: 0.08em;
            text-transform: uppercase;
            color: #4b5563;
            padding: 0 18px 10px 22px;
            margin: 0;
        }}
        .sidebar-nav-list {{ display: flex; flex-direction: column; gap: 6px; }}
        a.sidebar-nav-item {{
            display: flex;
            align-items: center;
            gap: 12px;
            padding: 11px 18px 11px 22px;
            border-radius: 0 999px 999px 0;
            color: #334155 !important;
            text-decoration: none !important;
            font-size: 0.96rem;
            font-weight: 500;
            transition: background-color 0.16s ease, color 0.16s ease;
        }}
        a.sidebar-nav-item svg {{ width: 19px; height: 19px; flex-shrink: 0; color: #475569; }}
        a.sidebar-nav-item:hover {{ background-color: {COLOR_NAV_PLOMO}; color: #0f172a !important; }}
        a.sidebar-nav-item.is-active {{
            background-color: {COLOR_NAV_ACTIVO_BG};
            color: {COLOR_NAV_ACTIVO_FG} !important;
            font-weight: 600;
            box-shadow: inset 3px 0 0 {COLOR_NAV_BORDE};
        }}
        a.sidebar-nav-item.is-active svg {{ color: {COLOR_NAV_BORDE}; }}
        .sidebar-footer-meta {{
            margin-top: auto;
            margin-left: 14px;
            padding-top: 12px;
            border-top: 1px solid #e2e6ec;
            color: #475569;
            font-size: 0.82rem;
            line-height: 1.45;
            display: flex;
            align-items: flex-start;
            gap: 8px;
        }}
        .sidebar-footer-dot {{
            width: 8px;
            height: 8px;
            border-radius: 999px;
            background: #1f7a4c;
            margin-top: 5px;
            flex-shrink: 0;
        }}
        .main-title-row {{ display: flex; align-items: center; gap: 12px; flex-wrap: wrap; margin-top: -4px; margin-bottom: 14px; }}
        .main-title-text {{ font-size: 1.75rem; font-weight: 750; letter-spacing: -0.02em; color: #0f172a; margin: 0; }}
        .ambito-pill {{
            font-size: 0.85rem;
            font-weight: 600;
            color: #334155;
            background: #e9eef4;
            border: 1px solid #cfd8e3;
            padding: 4px 12px;
            border-radius: 6px;
        }}
        .ref-card {{
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 10px;
            padding: var(--card-pad-y) var(--card-pad-x);
            margin-bottom: var(--card-gap);
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
            box-sizing: border-box;
        }}
        .ref-card-title {{ font-size: 1.2rem; font-weight: 700; letter-spacing: -0.01em; color: #0f172a; margin: 0; }}
        .ref-card-sub {{
            font-size: 0.92rem;
            color: #475569;
            margin-top: 5px;
            padding-bottom: 12px;
            border-bottom: 1px solid #eef0f3;
            margin-bottom: 18px;
        }}
        .integrated-kpi-grid {{
            display: grid;
            grid-template-columns: repeat(3, minmax(0, 1fr));
            gap: 20px;
            padding: 2px 0 18px 0;
            margin-bottom: 16px;
            border-bottom: 1px solid #eef0f3;
        }}
        .integrated-kpi + .integrated-kpi {{ border-left: 1px solid #eef0f3; padding-left: 20px; }}
        @media (max-width: 760px) {{
            .integrated-kpi-grid {{ grid-template-columns: 1fr; gap: 12px; }}
            .integrated-kpi + .integrated-kpi {{ border-left: none; border-top: 1px solid #eef0f3; padding-left: 0; padding-top: 12px; }}
        }}
        .kpi-label {{ color: #475569; font-size: 0.92rem; font-weight: 600; margin-bottom: 8px; }}
        .kpi-value {{ font-size: 2.35rem; line-height: 1.12; font-weight: 750; letter-spacing: -0.03em; }}
        .kpi-note {{ color: #64748b; font-size: 0.85rem; margin-top: 7px; }}
        .compare-track {{ height: 18px; background: #e8edf2; border-radius: 999px; position: relative; overflow: visible; margin-top: 6px; }}
        .compare-fill {{ height: 100%; background: {COLOR_INDICADOR}; border-radius: 999px; }}
        .compare-marker {{
            position: absolute;
            top: -7px;
            height: 32px;
            width: 3.5px;
            background: {COLOR_META};
            border-radius: 3px;
            transform: translateX(-1px);
            box-shadow: 0 0 0 3px #0f6cbd1a;
        }}
        .compare-scale {{ display: flex; justify-content: space-between; color: #64748b; font-size: 0.82rem; font-weight: 500; margin-top: 9px; }}
        .compare-legend {{
            display: flex;
            align-items: center;
            gap: 20px;
            flex-wrap: wrap;
            margin-top: 15px;
            color: #475569;
            font-size: 0.88rem;
        }}
        .compare-legend-items {{ display: flex; align-items: center; gap: 20px; flex-wrap: wrap; }}
        .compare-legend span {{ display: flex; align-items: center; gap: 7px; }}
        .legend-dot {{ width: 10px; height: 10px; border-radius: 50%; display: inline-block; }}
        .legend-line {{ width: 3.5px; height: 15px; border-left: 3.5px solid; display: inline-block; }}
        .estado-inline-pill {{
            margin-left: auto;
            font-size: 0.86rem;
            font-weight: 700;
            padding: 5px 14px;
            border-radius: 999px;
            white-space: nowrap;
        }}
        .section-heading {{ color: #1e293b; font-size: 1.08rem; font-weight: 700; margin: 20px 0 11px; }}
        .data-card {{
            height: 100%;
            min-height: 200px;
            padding: 20px 22px !important;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            margin-bottom: 0 !important;
        }}
        .data-card-label {{ color: #475569; font-size: 0.94rem; font-weight: 500; line-height: 1.4; }}
        .data-card-value {{ font-size: 2.2rem; font-weight: 750; line-height: 1.15; margin-top: 10px; }}
        .data-card-foot {{ color: #64748b; font-size: 0.85rem; margin-top: 6px; }}
        .route-summary-card {{
            height: 100%;
            min-height: 200px;
            padding: 20px 24px !important;
            margin-bottom: 0 !important;
            border-left: 4px solid var(--route-accent, {COLOR_META}) !important;
            background: linear-gradient(180deg, #ffffff 0%, #fafbfd 100%) !important;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06) !important;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
        }}
        .route-number {{ color: #0f172a; font-size: 2rem; font-weight: 800; margin-top: 10px; letter-spacing: -0.03em; }}
        .route-number span {{ color: #475569; font-size: 0.9rem; font-weight: 500; }}
        .route-divider {{ border-top: 1px solid #e2e8f0; margin: 12px 0 8px; }}
        .route-line {{ display: flex; justify-content: space-between; gap: 10px; padding: 6px 0; color: #334155; font-size: 0.92rem; }}
        .route-line b {{ color: #0f172a; font-weight: 700; }}
        .route-explainer {{ color: #64748b; font-size: 0.82rem; line-height: 1.45; margin-top: 8px; }}

        div[data-testid="stHorizontalBlock"]:has(.route-summary-card) {{
            align-items: stretch !important;
            margin-bottom: 14px !important;
        }}
        div[data-testid="stHorizontalBlock"]:has(.route-summary-card) > div[data-testid="column"] {{
            display: flex !important;
            flex-direction: column !important;
        }}
        div[data-testid="stHorizontalBlock"]:has(.route-summary-card) > div[data-testid="column"]:first-child > div,
        div[data-testid="stHorizontalBlock"]:has(.route-summary-card) > div[data-testid="column"]:first-child [data-testid="stHorizontalBlock"] {{
            flex: 1 1 auto !important;
            height: 100% !important;
        }}
        div[data-testid="stHorizontalBlock"]:has(.route-summary-card) [data-testid="column"]:first-child [data-testid="column"] {{
            display: flex !important;
            flex-direction: column !important;
        }}
        div[data-testid="stHorizontalBlock"]:has(.route-summary-card) [data-testid="column"]:first-child [data-testid="column"] > div,
        div[data-testid="stHorizontalBlock"]:has(.route-summary-card) [data-testid="column"]:first-child [data-testid="column"] [data-testid="stElementContainer"] {{
            flex: 1 1 auto !important;
            display: flex !important;
            flex-direction: column !important;
        }}

        .export-row-card {{
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
            flex-wrap: wrap;
        }}
        .status-grid {{ display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 14px; margin-bottom: 16px; }}
        @media (max-width: 900px) {{ .status-grid {{ grid-template-columns: 1fr; }} }}
        .status-card {{ background: #ffffff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 18px 20px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04); }}
        .status-pill {{ font-size: 0.84rem; font-weight: 700; padding: 5px 12px; border-radius: 999px; display: inline-block; margin-bottom: 10px; }}
        .status-num {{ font-size: 2rem; font-weight: 700; color: #111827; line-height: 1.1; }}
        .status-desc {{ font-size: 0.88rem; color: #64748b; margin-top: 6px; }}
        .guide-grid {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 16px; margin-bottom: 16px; }}
        @media (max-width: 900px) {{ .guide-grid {{ grid-template-columns: 1fr; }} }}
        .guide-item {{ margin: 6px 0; color: #334155; font-size: 0.92rem; line-height: 1.5; }}
        .coord-card {{
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-left: 4px solid {COLOR_META};
            border-radius: 10px;
            padding: 18px 20px;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
        }}
        .coord-role {{ font-size: 0.78rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.06em; color: #64748b; }}
        .coord-name {{ font-size: 1.15rem; font-weight: 700; color: #0f172a; margin-top: 4px; }}
        .coord-meta {{ font-size: 0.88rem; color: #475569; margin-top: 8px; line-height: 1.5; }}
        div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .white-card-box) {{
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 10px;
            padding: var(--card-pad-y) var(--card-pad-x);
            margin-bottom: var(--card-gap);
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
        }}
        div[data-testid="stSelectbox"] label {{ font-size: 0.9rem !important; font-weight: 500 !important; color: #334155 !important; margin-bottom: 0.25rem !important; }}
        div[data-testid="stSelectbox"] > div > div {{
            background-color: #ffffff !important;
            border: 1px solid #cbd5e1 !important;
            border-radius: 8px !important;
            min-height: 2.55rem !important;
            height: 2.55rem !important;
            font-size: 0.94rem !important;
        }}
        div[data-testid="stButton"] > button[kind="primary"] {{
            background-color: {COLOR_ACENTO_UI} !important;
            border-color: {COLOR_ACENTO_UI} !important;
            color: #ffffff !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
            font-size: 0.94rem !important;
            min-height: 2.55rem !important;
        }}
        div[data-testid="stButton"] > button[kind="primary"]:hover {{
            background-color: {COLOR_ACENTO_HOVER} !important;
            border-color: {COLOR_ACENTO_HOVER} !important;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)


def normalizar_columnas(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    nuevas = []
    for c in df.columns:
        limpio = _quitar_tildes(str(c)).strip().upper()
        limpio = re.sub(r"[^A-Z0-9]+", "_", limpio).strip("_")
        limpio = limpio.replace("SEPTIEMBRE", "SETIEMBRE")
        nuevas.append(limpio)
    df.columns = nuevas
    return df


def serie_a_numero(serie: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(serie):
        return pd.to_numeric(serie, errors="coerce")
    texto = serie.astype(str).str.replace("\u00a0", "", regex=False).str.strip()
    limpio = texto.str.replace("%", "", regex=False).str.strip()
    tiene_coma = limpio.str.contains(",", regex=False)
    tiene_punto = limpio.str.contains(".", regex=False)
    limpio = np.where(
        tiene_coma & tiene_punto,
        pd.Series(limpio, index=serie.index).str.replace(",", "", regex=False),
        pd.Series(limpio, index=serie.index).str.replace(",", ".", regex=False),
    )
    return pd.to_numeric(pd.Series(limpio, index=serie.index), errors="coerce")


@st.cache_data(show_spinner="Cargando indicador.xlsx...")
def cargar_datos(ruta: str, mtime_ns: int) -> pd.DataFrame:
    df = pd.read_excel(ruta, dtype={"UBIGEO": str})
    df = normalizar_columnas(df)
    if "UBIGEO" in df.columns:
        df["UBIGEO"] = df["UBIGEO"].astype(str).str.strip().str.zfill(6)
    for col in ["DEPARTAMENTO", "PROVINCIA", "DISTRITO"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
            df.loc[df[col].isin(["", "NAN", "NONE", "NAT"]), col] = pd.NA
    return df


@st.cache_data
def listar_hojas_excel(ruta: str, mtime_ns: int) -> list[str]:
    with pd.ExcelFile(ruta) as xl:
        return xl.sheet_names


@st.cache_data
def horizontal_a_vertical_cached(ruta: str, mtime_ns: int) -> pd.DataFrame:
    df = cargar_datos(ruta, mtime_ns)
    frames = []
    for mes in MESES:
        col_tot = f"TOTAL_NINOS_30_DIAS_{mes}"
        col_den = f"D_{mes}"
        col_num = f"N_{mes}"
        if not any(c in df.columns for c in (col_tot, col_den, col_num)):
            continue
        frames.append(
            pd.DataFrame(
                {
                    "UBIGEO": df["UBIGEO"],
                    "DEPARTAMENTO": df["DEPARTAMENTO"],
                    "PROVINCIA": df["PROVINCIA"],
                    "DISTRITO": df["DISTRITO"],
                    "TOTAL_NINOS_30_DIAS": df[col_tot] if col_tot in df.columns else np.nan,
                    "DENOMINADOR": df[col_den] if col_den in df.columns else np.nan,
                    "NUMERADOR": df[col_num] if col_num in df.columns else np.nan,
                    "MES_MEDICION": mes,
                    "ORDEN_MES": ORDEN_MES[mes],
                }
            )
        )
    if not frames:
        return pd.DataFrame(
            columns=[
                "UBIGEO", "DEPARTAMENTO", "PROVINCIA", "DISTRITO",
                "TOTAL_NIÑOS_30_DIAS", "DENOMINADOR", "NUMERADOR",
                "INDICADOR_PORCENTUAL", "MES_MEDICION", "ORDEN_MES",
            ]
        )
    vertical = pd.concat(frames, ignore_index=True)
    for col in ["TOTAL_NINOS_30_DIAS", "DENOMINADOR", "NUMERADOR"]:
        vertical[col] = serie_a_numero(vertical[col])
    vertical["INDICADOR_PORCENTUAL"] = np.where(
        vertical["DENOMINADOR"].fillna(0) == 0,
        np.nan,
        np.round(vertical["NUMERADOR"] * 100.0 / vertical["DENOMINADOR"], 1),
    )
    vertical = vertical.rename(columns={"TOTAL_NINOS_30_DIAS": "TOTAL_NIÑOS_30_DIAS"})
    return vertical.sort_values(["UBIGEO", "ORDEN_MES"]).reset_index(drop=True)


def to_excel_bytes(df: pd.DataFrame, hoja: str = "Datos") -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=hoja)
    return buf.getvalue()


def obtener_calificacion(cumplimiento_pct: float) -> tuple[str, str, str, str]:
    if pd.isna(cumplimiento_pct) or cumplimiento_pct < 0:
        return "Sin datos", "#f1f5f9", "#475569", "#64748b"
    if cumplimiento_pct >= 90.0:
        return "Buen avance", "#dcfce7", "#15803d", "#15803d"
    if cumplimiento_pct >= 70.0:
        return "Regular", "#fef3c7", "#b45309", "#d97706"
    return "En riesgo", "#fee2e2", "#b91c1c", "#b91c1c"


def calcular_meta_desde_excel(
    df_sel: pd.DataFrame,
    col_meta: str | None,
    col_den: str | None,
    modo: str = "crudo_excel",
) -> tuple[float, float, str]:
    if not col_meta or df_sel.empty:
        return 0.0, 0.0, "—"
    meta_raw = serie_a_numero(df_sel[col_meta]).dropna()
    if meta_raw.empty:
        return 0.0, 0.0, "—"
    if modo == "crudo_excel":
        if float(meta_raw.max()) <= 1.0:
            pct = float(meta_raw.mean() * 100.0)
            return float(meta_raw.sum()), pct, f"{pct:.2f}%"
        val = float(meta_raw.mean())
        return float(meta_raw.sum()), val, f"{val:.2f}%"
    meta_full = serie_a_numero(df_sel[col_meta]).fillna(0.0)
    meta_frac = np.clip(np.where(meta_full <= 1.0, meta_full, meta_full / 100.0), 0.0, None)
    den_s = serie_a_numero(df_sel[col_den]).fillna(0.0) if col_den else pd.Series(0.0, index=df_sel.index)
    den_total = float(den_s.sum())
    if den_total <= 0:
        return 0.0, 0.0, "0.00%"
    meta_abs_total = float(sum(int(math.ceil(float(m) * float(d))) if (m > 0 and d > 0) else 0 for m, d in zip(meta_frac, den_s)))
    pct = meta_abs_total / den_total * 100.0
    return meta_abs_total, pct, f"{pct:.2f}%"


def construir_resumen_municipalidades(
    df_sel: pd.DataFrame,
    col_meta: str | None,
    col_den: str | None,
    col_num: str | None,
) -> pd.DataFrame:
    if df_sel.empty:
        return pd.DataFrame(columns=["UBIGEO", "DEPARTAMENTO", "PROVINCIA", "DISTRITO", "NUMERADOR", "DENOMINADOR", "INDICADOR_PCT", "META_PCT", "CUMPLIMIENTO_PCT", "CALIFICACION"])
    out = pd.DataFrame(index=df_sel.index)
    for col in ["UBIGEO", "DEPARTAMENTO", "PROVINCIA", "DISTRITO"]:
        out[col] = df_sel[col] if col in df_sel.columns else ""
    den = serie_a_numero(df_sel[col_den]).fillna(0.0) if col_den and col_den in df_sel.columns else pd.Series(0.0, index=df_sel.index)
    num = serie_a_numero(df_sel[col_num]).fillna(0.0) if col_num and col_num in df_sel.columns else pd.Series(0.0, index=df_sel.index)
    out["NUMERADOR"] = num.round(0).astype(int)
    out["DENOMINADOR"] = den.round(0).astype(int)
    ind_pct = np.where(den > 0, (num / den) * 100.0, np.nan)
    out["INDICADOR_PCT"] = np.round(ind_pct, 2)
    if col_meta and col_meta in df_sel.columns:
        meta_raw = serie_a_numero(df_sel[col_meta])
        meta_pct = np.where(meta_raw.notna() & (meta_raw <= 1.0), meta_raw * 100.0, meta_raw)
    else:
        meta_pct = np.full(len(df_sel), np.nan)
    out["META_PCT"] = np.round(meta_pct, 2)
    cump_pct = np.where((pd.notna(ind_pct)) & (pd.notna(meta_pct)) & (meta_pct > 0), (ind_pct / meta_pct) * 100.0, np.nan)
    out["CUMPLIMIENTO_PCT"] = np.round(cump_pct, 1)
    out["CALIFICACION"] = [obtener_calificacion(v)[0] for v in cump_pct]
    return out


def construir_avance_departamento(
    df_base: pd.DataFrame,
    col_num: str | None,
    col_den: str | None,
    col_meta: str | None,
    modo_meta: str = MODO_META_DEFAULT,
) -> pd.DataFrame:
    if df_base.empty or "DEPARTAMENTO" not in df_base.columns or not col_num or not col_den:
        return pd.DataFrame(columns=["DEPARTAMENTO", "LOGRADOS", "DENOMINADOR", "OBJETIVO", "FALTAN", "INDICADOR_PCT", "CALIFICACION"])
    tmp = df_base.copy()
    tmp["_NUM"] = serie_a_numero(tmp[col_num]).fillna(0.0)
    tmp["_DEN"] = serie_a_numero(tmp[col_den]).fillna(0.0)
    grp = tmp.groupby("DEPARTAMENTO", as_index=False)[["_NUM", "_DEN"]].sum()
    grp["INDICADOR_PCT"] = np.where(grp["_DEN"] > 0, grp["_NUM"] * 100.0 / grp["_DEN"], np.nan)
    if col_meta and col_meta in tmp.columns:
        meta_raw = serie_a_numero(tmp[col_meta]).fillna(0.0)
        meta_frac = np.where(meta_raw <= 1.0, meta_raw, meta_raw / 100.0)
        tmp["_OBJETIVO"] = [int(math.ceil(max(float(m), 0.0) * float(d))) if float(d) > 0 else 0 for m, d in zip(meta_frac, tmp["_DEN"])]
        grp = grp.merge(tmp.groupby("DEPARTAMENTO", as_index=False)["_OBJETIVO"].sum(), on="DEPARTAMENTO", how="left")
        grp["OBJETIVO"] = grp["_OBJETIVO"].fillna(0).astype(int)
    else:
        grp["OBJETIVO"] = grp["_DEN"].round(0).astype(int)
    grp["LOGRADOS"] = grp["_NUM"].round(0).astype(int)
    grp["DENOMINADOR"] = grp["_DEN"].round(0).astype(int)
    grp["FALTAN"] = np.maximum(grp["OBJETIVO"] - grp["LOGRADOS"], 0).astype(int)
    ratio = np.where(grp["DENOMINADOR"] > 0, (grp["LOGRADOS"] / grp["OBJETIVO"].replace(0, np.nan)) * 100.0, np.nan)
    grp["CALIFICACION"] = [obtener_calificacion(r)[0] for r in ratio]
    return grp[["DEPARTAMENTO", "LOGRADOS", "DENOMINADOR", "OBJETIVO", "FALTAN", "INDICADOR_PCT", "CALIFICACION"]].sort_values("INDICADOR_PCT", ascending=False, na_position="last")


def construir_resumen_mensual(df_v: pd.DataFrame) -> pd.DataFrame:
    if df_v.empty:
        return pd.DataFrame(columns=["MES_MEDICION", "ORDEN_MES", "TOTAL_NIÑOS_30_DIAS", "DENOMINADOR", "NUMERADOR", "PENDIENTES", "INDICADOR_PORCENTUAL"])
    resumen = df_v.groupby(["MES_MEDICION", "ORDEN_MES"], as_index=False)[["TOTAL_NIÑOS_30_DIAS", "DENOMINADOR", "NUMERADOR"]].sum().sort_values("ORDEN_MES")
    resumen["PENDIENTES"] = (resumen["DENOMINADOR"] - resumen["NUMERADOR"]).clip(lower=0)
    resumen["INDICADOR_PORCENTUAL"] = np.where(resumen["DENOMINADOR"] == 0, np.nan, np.round(resumen["NUMERADOR"] * 100.0 / resumen["DENOMINADOR"], 1))
    return resumen


def render_grafico_mensual(df_v: pd.DataFrame, altura: int = 360):
    resumen = construir_resumen_mensual(df_v)
    with st.container():
        st.markdown('<span class="white-card-box"></span><div class="ref-card-title">Evolución Mensual del Indicador</div><div class="ref-card-sub">Barra apilada (cumplidos y pendientes) con línea de cobertura en orden cronológico</div>', unsafe_allow_html=True)
        if resumen.empty:
            st.info("No hay datos mensuales disponibles para el ámbito seleccionado.")
            return
        try:
            import altair as alt
            apilado = resumen.melt(id_vars=["MES_MEDICION", "ORDEN_MES", "DENOMINADOR", "INDICADOR_PORCENTUAL"], value_vars=["NUMERADOR", "PENDIENTES"], var_name="COMPONENTE", value_name="CANTIDAD")
            apilado["ETIQUETA"] = apilado["COMPONENTE"].map({"NUMERADOR": "Cumplidos", "PENDIENTES": "Pendientes / Brecha"})
            barras = alt.Chart(apilado).mark_bar(size=32).encode(
                x=alt.X("MES_MEDICION:N", sort=MESES, title=None, axis=alt.Axis(labelAngle=0)),
                y=alt.Y("CANTIDAD:Q", stack="zero", title="Registros"),
                order=alt.Order("COMPONENTE:N", sort="descending"),
                color=alt.Color("ETIQUETA:N", scale=alt.Scale(domain=["Cumplidos", "Pendientes / Brecha"], range=[COLOR_INDICADOR, COLOR_GRANATE]), legend=alt.Legend(title=None, orient="top")),
                tooltip=["MES_MEDICION", "ETIQUETA", alt.Tooltip("CANTIDAD:Q", format=","), alt.Tooltip("DENOMINADOR:Q", title="Denominador", format=",")],
            )
            linea = alt.Chart(resumen).mark_line(point=alt.OverlayMarkDef(filled=True, size=58, color=COLOR_LINEA), color=COLOR_LINEA, strokeWidth=2.4).encode(
                x=alt.X("MES_MEDICION:N", sort=MESES),
                y=alt.Y("INDICADOR_PORCENTUAL:Q", title="Indicador (%)", scale=alt.Scale(domain=[0, 100])),
                tooltip=["MES_MEDICION", alt.Tooltip("INDICADOR_PORCENTUAL:Q", title="Indicador (%)", format=".1f")],
            )
            st.altair_chart(alt.layer(barras, linea).resolve_scale(y="independent").properties(height=altura).configure_view(fill="#ffffff", stroke=None), use_container_width=True)
        except ImportError:
            st.bar_chart(resumen.set_index("MES_MEDICION")[["NUMERADOR", "PENDIENTES"]], height=altura)


def limpiar_todo():
    st.session_state["sel_dep"] = "Seleccione"
    st.session_state["sel_prov"] = "Seleccione"
    st.session_state["sel_dist"] = "Seleccione"
    st.session_state["filtros_activos"] = FILTROS_VACIOS


def render_sidebar_nav() -> str:
    st.markdown('<div class="sidebar-nav-title">Módulos</div>', unsafe_allow_html=True)
    nombres_validos = [nombre for nombre, _ in MODULOS_NAV]
    nav_param = st.query_params.get("nav")
    if nav_param in nombres_validos:
        st.session_state["modulo_activo"] = nav_param
    modulo_actual = st.session_state["modulo_activo"]
    items_html = []
    for nombre, svg in MODULOS_NAV:
        active_cls = " is-active" if nombre == modulo_actual else ""
        slug = re.sub(r"[^a-zA-Z0-9_-]", "", nombre.replace(" ", "_"))
        items_html.append(f'<a class="sidebar-nav-item{active_cls}" href="?nav={slug}" data-nav-name="{nombre}" target="_self">{svg}<span>{nombre}</span></a>')
    st.markdown(f'<div class="sidebar-nav-list">{"".join(items_html)}</div>', unsafe_allow_html=True)
    components.html(
        """
        <script>
        (function() {
            const doc = window.parent.document;
            const sidebar = doc.querySelector('section[data-testid="stSidebar"]');
            if (!sidebar) return;
            sidebar.querySelectorAll('a.sidebar-nav-item').forEach((link) => {
                if (link.dataset.bound === '1') return;
                link.dataset.bound = '1';
                link.addEventListener('click', (e) => {
                    e.preventDefault();
                    const url = new URL(window.parent.location.href);
                    url.searchParams.set('nav', link.dataset.navName);
                    window.parent.location.assign(url.toString());
                });
            });
        })();
        </script>
        """,
        height=0,
    )
    return modulo_actual


def main():
    ruta_obj = Path(RUTA_EXCEL)
    if not ruta_obj.exists():
        st.error(f"No se encontró el archivo Excel en: {RUTA_EXCEL}")
        st.stop()

    mtime_ns = ruta_obj.stat().st_mtime_ns
    pn = cargar_datos(RUTA_EXCEL, mtime_ns)
    pn_vertical = horizontal_a_vertical_cached(RUTA_EXCEL, mtime_ns)

    logo_midis = buscar_logo("Gran Sello del Estado - Midis Manual-01", "midis", "sello")
    logo_ofis = buscar_logo("IMAGOTIPO OFICIAL OFIS FULL COLOR-PNG", "ofis")

    left_html = f'<div class="top-logo-left"><img src="{img_to_data_uri(logo_midis)}" alt="MIDIS"></div>' if logo_midis else '<div class="top-logo-left"></div>'
    right_html = f'<div class="top-logo-right"><img src="{img_to_data_uri(logo_ofis)}" alt="OFIS"></div>' if logo_ofis else '<div class="top-logo-right"></div>'
    st.markdown(f'<div class="top-logos-bar">{left_html}{right_html}</div>', unsafe_allow_html=True)

    actualizado_excel = datetime.fromtimestamp(mtime_ns / 1e9).strftime("%d/%m/%Y %I:%M:%S %p")
    candidatos_meta = [c for c in pn.columns if c == "META" or c.startswith("META_") or c.endswith("_META") or "META" in c]
    col_meta_sel = "META" if "META" in candidatos_meta else (candidatos_meta[0] if candidatos_meta else None)
    modo_meta = MODO_META_DEFAULT
    fecha_cierre = FECHA_CIERRE_META_DEFAULT
    dias_restantes = max((fecha_cierre - datetime.now().date()).days, 0)
    etiqueta_dias = "Falta 1 día" if dias_restantes == 1 else f"Faltan {dias_restantes} días"

    st.session_state.setdefault("modulo_activo", "Cobertura Padrón")
    with st.sidebar:
        modulo = render_sidebar_nav()
        if logo_midis is None:
            st.caption("⚠️ No se encontró el logo de MIDIS en ./assets")
        st.markdown(f'<div class="sidebar-footer-meta"><span class="sidebar-footer-dot"></span><div>Excel actualizado<br>{actualizado_excel}</div></div>', unsafe_allow_html=True)

    st.session_state.setdefault("sel_dep", "Seleccione")
    st.session_state.setdefault("sel_prov", "Seleccione")
    st.session_state.setdefault("sel_dist", "Seleccione")
    st.session_state.setdefault("filtros_activos", FILTROS_VACIOS)

    deps = ["Seleccione"] + sorted(pn["DEPARTAMENTO"].dropna().unique().tolist())
    if st.session_state["sel_dep"] not in deps:
        st.session_state["sel_dep"] = "Seleccione"

    ubigeos_total = pn["UBIGEO"].nunique() if "UBIGEO" in pn.columns else len(pn)
    st.markdown(f'<div style="font-size:0.88rem; color:#475569; margin-top:-4px; margin-bottom:10px;">Cierre de periodo: {fecha_cierre.strftime("%d/%m/%Y")} · {etiqueta_dias}</div>', unsafe_allow_html=True)

    ambito_badge = f"Nacional · {ubigeos_total:,} ubigeos" if st.session_state["filtros_activos"] == FILTROS_VACIOS else "Ámbito filtrado"
    st.markdown(f'<div class="main-title-row"><div class="main-title-text">Padrón Nominal · Seguimiento</div><span class="ambito-pill">{ambito_badge}</span></div>', unsafe_allow_html=True)

    f_dep, f_prov, f_dist, f_btn = st.columns([3.0, 3.0, 3.0, 1.35], gap="medium")
    with f_dep:
        dep_sel = st.selectbox("Departamento", deps, key="sel_dep")
    dep_vacio = dep_sel == "Seleccione"
    if dep_vacio:
        st.session_state["sel_prov"] = "Seleccione"
        st.session_state["sel_dist"] = "Seleccione"
        provs_live = ["Seleccione"]
    else:
        provs_live = ["Seleccione"] + sorted(pn[pn["DEPARTAMENTO"] == dep_sel]["PROVINCIA"].dropna().unique().tolist())
        if st.session_state["sel_prov"] not in provs_live:
            st.session_state["sel_prov"] = "Seleccione"
    with f_prov:
        prov_sel = st.selectbox("Provincia", provs_live, key="sel_prov", disabled=dep_vacio)
    prov_vacio = dep_vacio or (prov_sel == "Seleccione")
    if prov_vacio:
        st.session_state["sel_dist"] = "Seleccione"
        dists_live = ["Seleccione"]
    else:
        dists_live = ["Seleccione"] + sorted(pn[(pn["DEPARTAMENTO"] == dep_sel) & (pn["PROVINCIA"] == prov_sel)]["DISTRITO"].dropna().unique().tolist())
        if st.session_state["sel_dist"] not in dists_live:
            st.session_state["sel_dist"] = "Seleccione"
    with f_dist:
        dist_sel = st.selectbox("Distrito", dists_live, key="sel_dist", disabled=prov_vacio)

    seleccion_actual = (dep_sel, prov_sel, dist_sel)
    filtros_activos = st.session_state["filtros_activos"]
    hay_filtro_aplicado = filtros_activos != FILTROS_VACIOS
    with f_btn:
        st.markdown("<div style='height:29px'></div>", unsafe_allow_html=True)
        if hay_filtro_aplicado and seleccion_actual == filtros_activos:
            if st.button("Limpiar", type="primary", use_container_width=True, on_click=limpiar_todo):
                st.rerun()
        else:
            if st.button("Buscar", type="primary", use_container_width=True):
                st.session_state["filtros_activos"] = seleccion_actual
                st.rerun()

    dep_f, prov_f, dist_f = st.session_state["filtros_activos"]
    df, df_v = pn.copy(), pn_vertical.copy()
    if dep_f != "Seleccione":
        df, df_v = df[df["DEPARTAMENTO"] == dep_f], df_v[df_v["DEPARTAMENTO"] == dep_f]
    if prov_f != "Seleccione":
        df, df_v = df[df["PROVINCIA"] == prov_f], df_v[df_v["PROVINCIA"] == prov_f]
    if dist_f != "Seleccione":
        df, df_v = df[df["DISTRITO"] == dist_f], df_v[df_v["DISTRITO"] == dist_f]

    col_den = "DENOMINADOR_ACUMULADO" if "DENOMINADOR_ACUMULADO" in df.columns else ("TOTAL_NINOS_30_DIAS_AGOSTO" if "TOTAL_NINOS_30_DIAS_AGOSTO" in df.columns else None)
    col_num = "NUMERADOR_ACUMULADO" if "NUMERADOR_ACUMULADO" in df.columns else ("N_AGOSTO" if "N_AGOSTO" in df.columns else None)
    ubigeos_sel = df["UBIGEO"].nunique() if "UBIGEO" in df.columns else len(df)

    if modulo == "Cobertura Padrón":
        denominador_acum = int(serie_a_numero(df[col_den]).fillna(0).sum()) if col_den else 0
        numerador_acum = int(serie_a_numero(df[col_num]).fillna(0).sum()) if col_num else 0
        indicador_pct = (numerador_acum / denominador_acum * 100.0) if denominador_acum else 0.0

        if col_meta_sel and col_meta_sel in df.columns and col_den and col_den in df.columns:
            meta_fila = serie_a_numero(df[col_meta_sel]).fillna(0.0)
            meta_frac = np.where(meta_fila <= 1.0, meta_fila, meta_fila / 100.0)
            den_fila = serie_a_numero(df[col_den]).fillna(0.0)
            ninos_meta = int(sum(int(math.ceil(max(float(m), 0.0) * float(d))) if float(d) > 0 else 0 for m, d in zip(meta_frac, den_fila)))
            meta_pct_valor = (ninos_meta / denominador_acum * 100.0) if denominador_acum else 0.0
        else:
            ninos_meta_f, meta_pct_valor, _ = calcular_meta_desde_excel(df, col_meta_sel, col_den, modo=modo_meta)
            ninos_meta = int(math.ceil(ninos_meta_f))

        brecha_ninos_meta = max(ninos_meta - numerador_acum, 0)
        hay_datos = denominador_acum > 0
        ambito_txt = f"Nacional · {ubigeos_sel:,} ubigeos" if not hay_filtro_aplicado else f"Ámbito seleccionado · {ubigeos_sel:,} ubigeos"

        if not hay_datos:
            brecha_titulo, brecha_texto, brecha_nota, color_brecha = "Brecha respecto a la meta", "Sin datos", "No hay población evaluada en el ámbito seleccionado.", "#64748b"
        elif indicador_pct < meta_pct_valor:
            brecha_titulo, brecha_texto, brecha_nota, color_brecha = "Brecha respecto a la meta", f"-{meta_pct_valor - indicador_pct:.2f} pp", "Diferencia pendiente para alcanzar la meta.", "#b91c1c"
        elif indicador_pct > meta_pct_valor:
            excedente = indicador_pct - meta_pct_valor
            brecha_titulo = "Brecha respecto a la meta" if MODO_SUPERAVIT_COMO_CERO else "Margen sobre la meta"
            brecha_texto = "0.00 pp" if MODO_SUPERAVIT_COMO_CERO else f"+{excedente:.2f} pp"
            brecha_nota = f"Sin brecha pendiente (+{excedente:.2f} pp sobre la meta)." if MODO_SUPERAVIT_COMO_CERO else "Meta superada; sin brecha pendiente."
            color_brecha = "#15803d"
        else:
            brecha_titulo, brecha_texto, brecha_nota, color_brecha = "Brecha respecto a la meta", "0.00 pp", "En el nivel exacto de la meta referencial.", "#64748b"

        cumplimiento_relativo = (indicador_pct / meta_pct_valor * 100.0) if hay_datos and meta_pct_valor > 0 else np.nan
        calificacion, fondo_estado, color_estado, _ = obtener_calificacion(cumplimiento_relativo)

        st.markdown(
            f'<div class="ref-card">'
            f'<div class="ref-card-title">Resultado del indicador frente a la meta</div>'
            f'<div class="ref-card-sub">{ambito_txt}. El resultado y la meta se presentan en una misma escala de 0% a 100%.</div>'
            f'<div class="integrated-kpi-grid">'
            f'<div><div class="kpi-label">Indicador alcanzado</div><div class="kpi-value" style="color:{COLOR_INDICADOR};">{indicador_pct:.2f}%</div><div class="kpi-note">Resultado acumulado</div></div>'
            f'<div class="integrated-kpi"><div class="kpi-label">Meta establecida</div><div class="kpi-value" style="color:{COLOR_META};">{meta_pct_valor:.2f}%</div><div class="kpi-note">Objetivo del ámbito</div></div>'
            f'<div class="integrated-kpi"><div class="kpi-label">{brecha_titulo}</div><div class="kpi-value" style="color:{color_brecha};">{brecha_texto}</div><div class="kpi-note">{brecha_nota}</div></div>'
            f'</div>'
            f'<div class="compare-track">'
            f'<div class="compare-fill" style="width:{min(max(indicador_pct, 0.0), 100.0):.2f}%;"></div>'
            f'<div class="compare-marker" style="left:{min(max(meta_pct_valor, 0.0), 100.0):.2f}%;" title="Meta {meta_pct_valor:.2f}%"></div>'
            f'</div>'
            f'<div class="compare-scale"><span>0%</span><span>50%</span><span>100%</span></div>'
            f'<div class="compare-legend">'
            f'<div class="compare-legend-items">'
            f'<span><i class="legend-dot" style="background:{COLOR_INDICADOR};"></i>Indicador alcanzado</span>'
            f'<span><i class="legend-line" style="border-color:{COLOR_META};"></i>Meta establecida</span>'
            f'</div>'
            f'<span class="estado-inline-pill" style="background:{fondo_estado}; color:{color_estado};">{calificacion}</span>'
            f'</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

        st.markdown('<div class="section-heading">Composición del resultado y ruta operativa</div>', unsafe_allow_html=True)
        col_izq, col_der = st.columns([1.65, 1], gap="medium")
        with col_izq:
            d1, d2 = st.columns(2, gap="medium")
            with d1:
                st.markdown(f'<div class="ref-card data-card"><div class="data-card-label">Niños con información priorizada completa</div><div class="data-card-value" style="color:{COLOR_INDICADOR};">{numerador_acum:,}</div><div class="data-card-foot">Numerador</div></div>', unsafe_allow_html=True)
            with d2:
                st.markdown(f'<div class="ref-card data-card"><div class="data-card-label">Población evaluada</div><div class="data-card-value" style="color:{COLOR_GRANATE};">{denominador_acum:,}</div><div class="data-card-foot">Denominador</div></div>', unsafe_allow_html=True)
        with col_der:
            st.markdown(
                f'<div class="ref-card route-summary-card" style="--route-accent:{color_estado};">'
                f'<div class="ref-card-title">Ruta hacia la meta</div>'
                f'<div class="route-number">{ninos_meta:,} <span>niños como objetivo referencial</span></div>'
                f'<div class="route-divider"></div>'
                f'<div class="route-line"><span>Avance actual (numerador)</span><b>{numerador_acum:,}</b></div>'
                f'<div class="route-line"><span>Niños pendientes referenciales</span><b style="color:{"#b91c1c" if brecha_ninos_meta else "#15803d"};">{brecha_ninos_meta:,}</b></div>'
                f'<div class="route-explainer">Valores referenciales que pueden variar conforme se actualice el denominador.</div>'
                f'</div>',
                unsafe_allow_html=True,
            )

        with st.container():
            st.markdown(f'<span class="white-card-box"></span><div class="export-row-card"><div><div class="ref-card-title">Exportación de información</div><div class="ref-card-sub" style="border-bottom:none; padding-bottom:0; margin-bottom:0;">Descarga los registros correspondientes al ámbito seleccionado · {ubigeos_sel:,} ubigeos</div></div>', unsafe_allow_html=True)
            st.download_button("Descargar selección en Excel", data=to_excel_bytes(df, "Horizontal"), file_name="cobertura_padron_nominal.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            st.markdown("</div>", unsafe_allow_html=True)

    elif modulo == "Resumen general":
        resumen_muni = construir_resumen_municipalidades(df, col_meta_sel, col_den, col_num)
        n_bueno = int((resumen_muni["CALIFICACION"] == "Buen avance").sum())
        n_regular = int((resumen_muni["CALIFICACION"] == "Regular").sum())
        n_riesgo = int((resumen_muni["CALIFICACION"] == "En riesgo").sum())
        total_muni = len(resumen_muni) or 1
        st.markdown(
            f'<div class="status-grid">'
            f'<div class="status-card"><span class="status-pill" style="background:#dcfce7;color:#15803d;">Buen avance</span><div class="status-num">{n_bueno:,}</div><div class="status-desc">{n_bueno*100/total_muni:.1f}% de municipalidades en el ámbito</div></div>'
            f'<div class="status-card"><span class="status-pill" style="background:#fef3c7;color:#b45309;">Regular</span><div class="status-num">{n_regular:,}</div><div class="status-desc">{n_regular*100/total_muni:.1f}% de municipalidades en el ámbito</div></div>'
            f'<div class="status-card"><span class="status-pill" style="background:#fee2e2;color:#b91c1c;">En riesgo</span><div class="status-num">{n_riesgo:,}</div><div class="status-desc">{n_riesgo*100/total_muni:.1f}% de municipalidades en el ámbito</div></div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        df_depto = construir_avance_departamento(df, col_num, col_den, col_meta_sel, modo_meta)
        with st.container():
            st.markdown('<span class="white-card-box"></span><div class="ref-card-title">Avance por departamento</div><div class="ref-card-sub">Indicador ponderado, objetivo referencial y brecha pendiente</div>', unsafe_allow_html=True)
            if not df_depto.empty:
                try:
                    import altair as alt
                    chart = alt.Chart(df_depto.head(15)).mark_bar(color=COLOR_INDICADOR, cornerRadiusEnd=4).encode(
                        x=alt.X("INDICADOR_PCT:Q", title="Indicador (%)", scale=alt.Scale(domain=[0, 100])),
                        y=alt.Y("DEPARTAMENTO:N", sort="-x", title=None),
                        tooltip=["DEPARTAMENTO", "LOGRADOS", "DENOMINADOR", "OBJETIVO", "FALTAN", alt.Tooltip("INDICADOR_PCT:Q", format=".2f"), "CALIFICACION"],
                    )
                    st.altair_chart(chart.properties(height=320).configure_view(fill="#ffffff", stroke=None), use_container_width=True)
                except ImportError:
                    st.bar_chart(df_depto.set_index("DEPARTAMENTO")["INDICADOR_PCT"], height=320)
            st.dataframe(df_depto, use_container_width=True, hide_index=True)
            st.download_button("Exportar resumen departamental (Excel)", data=to_excel_bytes(df_depto, "Departamentos"), file_name="resumen_departamental.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    elif modulo == "Gráficos por Mes":
        resumen_mes = construir_resumen_mensual(df_v)
        render_grafico_mensual(df_v, altura=370)
        with st.container():
            st.markdown('<span class="white-card-box"></span><div class="ref-card-title">Detalle mensual consolidado</div><div class="ref-card-sub">Comparativo de población evaluada, numerador, pendientes y cobertura</div>', unsafe_allow_html=True)
            st.dataframe(resumen_mes.drop(columns=["ORDEN_MES"], errors="ignore"), use_container_width=True, hide_index=True)
            st.download_button("Exportar evolución mensual (Excel)", data=to_excel_bytes(resumen_mes, "Mensual"), file_name="evolucion_mensual_padron.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    elif modulo == "Detalle / Tabla":
        resumen_muni = construir_resumen_municipalidades(df, col_meta_sel, col_den, col_num)
        hojas = listar_hojas_excel(RUTA_EXCEL, mtime_ns)
        with st.container():
            st.markdown(f'<span class="white-card-box"></span><div class="ref-card-title">Detalle por ubigeo / municipalidad</div><div class="ref-card-sub">Hojas detectadas: {", ".join(hojas)} · Registros filtrados: {len(resumen_muni):,}</div>', unsafe_allow_html=True)
            c_txt, c_cal = st.columns([2.5, 1.2], gap="medium")
            with c_txt:
                buscar_txt = st.text_input("Buscar por ubigeo o distrito", placeholder="Ej. 080301 o ANTA")
            with c_cal:
                cal_filtro = st.selectbox("Calificación", ["Todas", "Buen avance", "Regular", "En riesgo", "Sin datos"])
            tabla_view = resumen_muni.copy()
            if buscar_txt.strip():
                q = buscar_txt.strip().lower()
                mask = tabla_view["UBIGEO"].astype(str).str.lower().str.contains(q, na=False) | tabla_view["DISTRITO"].astype(str).str.lower().str.contains(q, na=False)
                tabla_view = tabla_view[mask]
            if cal_filtro != "Todas":
                tabla_view = tabla_view[tabla_view["CALIFICACION"] == cal_filtro]
            st.dataframe(tabla_view, use_container_width=True, hide_index=True)
            st.download_button("Descargar detalle filtrado (Excel)", data=to_excel_bytes(tabla_view, "Detalle"), file_name="detalle_padron_filtrado.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    elif modulo == "Guía técnica":
        st.markdown(
            f'<div class="guide-grid">'
            f'<div class="ref-card"><div class="ref-card-title">Definiciones y fórmulas</div><div class="ref-card-sub">Criterios aplicados en el tablero</div>'
            f'<div class="guide-item"><b>Indicador alcanzado:</b> (Numerador ÷ Denominador) × 100.</div>'
            f'<div class="guide-item"><b>Objetivo referencial:</b> Suma de ⌈Meta × Denominador⌉ por ubigeo.</div>'
            f'<div class="guide-item"><b>Pendientes referenciales:</b> max(Objetivo − Numerador, 0).</div>'
            f'<div class="guide-item"><b>Columna de meta activa:</b> {col_meta_sel or "No detectada"}.</div></div>'
            f'<div class="ref-card"><div class="ref-card-title">Escala de calificación</div><div class="ref-card-sub">Umbrales sobre cumplimiento relativo</div>'
            f'<div class="guide-item"><span class="status-pill" style="background:#dcfce7;color:#15803d;">Buen avance</span> ≥ 90.0%</div>'
            f'<div class="guide-item"><span class="status-pill" style="background:#fef3c7;color:#b45309;">Regular</span> 70.0% a 89.9%</div>'
            f'<div class="guide-item"><span class="status-pill" style="background:#fee2e2;color:#b91c1c;">En riesgo</span> &lt; 70.0%</div></div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        with st.container():
            st.markdown(f'<span class="white-card-box"></span><div class="ref-card-title">Trazabilidad del archivo fuente</div><div class="ref-card-sub">Información de carga y cierre</div><div class="guide-item"><b>Ruta:</b> <code>{RUTA_EXCEL}</code></div><div class="guide-item"><b>Última actualización:</b> {actualizado_excel}</div><div class="guide-item"><b>Cierre de periodo:</b> {fecha_cierre.strftime("%d/%m/%Y")} ({etiqueta_dias})</div>', unsafe_allow_html=True)

    elif modulo == "Directorio de coordinadores":
        coordinadores = [
            {"Ámbito": "Nacional", "Coordinador/a": "Coordinación Padrón Nominal", "Cargo": "Responsable Nacional", "Correo": "padron.nominal@midis.gob.pe", "Teléfono": "—"},
            {"Ámbito": "Regional", "Coordinador/a": dep_f if dep_f != "Seleccione" else "Todos los departamentos", "Cargo": "Enlace Territorial", "Correo": "enlaces.territoriales@midis.gob.pe", "Teléfono": "—"},
            {"Ámbito": "Local", "Coordinador/a": dist_f if dist_f != "Seleccione" else "Municipalidades seleccionadas", "Cargo": "Operador Padrón Nominal", "Correo": "soporte.ofis@midis.gob.pe", "Teléfono": "—"},
        ]
        directorio_df = pd.DataFrame(coordinadores)
        cols_cards = st.columns(3, gap="medium")
        for col_ui, row in zip(cols_cards, coordinadores):
            with col_ui:
                st.markdown(
                    f'<div class="coord-card"><div class="coord-role">{row["Ámbito"]}</div><div class="coord-name">{row["Coordinador/a"]}</div>'
                    f'<div class="coord-meta">{row["Cargo"]}<br>{row["Correo"]}</div></div>',
                    unsafe_allow_html=True,
                )
        st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)
        with st.container():
            st.markdown('<span class="white-card-box"></span><div class="ref-card-title">Directorio de referencia</div><div class="ref-card-sub">Canales de coordinación según el ámbito filtrado</div>', unsafe_allow_html=True)
            st.dataframe(directorio_df, use_container_width=True, hide_index=True)
            st.download_button("Descargar directorio (Excel)", data=to_excel_bytes(directorio_df, "Directorio"), file_name="directorio_coordinadores.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    main()