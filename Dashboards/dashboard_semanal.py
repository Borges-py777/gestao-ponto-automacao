"""
dashboard_semanal.py
────────────────────────────────────────────────────────────────────────────
Dashboard BI — dados reais do banco SQLite (gestao_ponto.db).
Paleta enterprise slate/navy — clean, sem neon, sem gradientes saturados.

Execute:
    python -m streamlit run Dashboards/dashboard_semanal.py --server.port 8502
────────────────────────────────────────────────────────────────────────────
"""

from collections import Counter as _Counter
import base64
import glob as _glob
import json
import os
import sys
from datetime import datetime

import streamlit as st
import streamlit.components.v1 as components
import plotly.graph_objects as go
import pandas as pd

# ── Localiza Utils/ e Scripts/ a partir de Dashboards/ ──────────────────────
_DASH_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR  = os.path.dirname(_DASH_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))
sys.path.insert(0, os.path.join(_ROOT_DIR, "Scripts"))

st.set_page_config(
    page_title="DP — Dashboard BI | Castrillon",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Banco ────────────────────────────────────────────────────────────────────
try:
    from db_manager import DB  # type: ignore[import-untyped]
    _DB_OK = True
except Exception as _e:
    _DB_OK      = False
    _DB_ERR_MSG = str(_e)

# ── Importação de retornos Excel ─────────────────────────────────────────────
try:
    from importar_retornos_excel import ler_retornos_excel, aplicar_retornos  # type: ignore[import-untyped]
    _IMPORT_OK = True
except Exception as _e_imp:
    _IMPORT_OK    = False
    _IMPORT_ERR   = str(_e_imp)

# ── Logo ─────────────────────────────────────────────────────────────────────
LOGO_B64: str = ""
try:
    from utils import carregar_logo_b64  # type: ignore[import-untyped]
    LOGO_B64 = carregar_logo_b64()
except Exception:
    try:
        _pngs = _glob.glob(os.path.join(_ROOT_DIR, "Assets", "*.png"))
        if _pngs:
            with open(_pngs[0], "rb") as _f:
                LOGO_B64 = base64.b64encode(_f.read()).decode()
    except Exception:
        pass

LOGO_HTML = (
    f'<img src="data:image/png;base64,{LOGO_B64}" '
    f'style="height:64px;width:auto;max-width:240px;display:block;object-fit:contain;">'
    if LOGO_B64 else
    '<span style="font-size:1.1rem;font-weight:700;color:#e6e9ef;letter-spacing:.02em;">CASTRILLON</span>'
)

# ═══════════════════════════════════════════════════════════════════════════
# PALETA — enterprise slate/navy (não cansa os olhos)
# ═══════════════════════════════════════════════════════════════════════════
C = {
    "bg_page":  "#0b0d12",
    "bg_dark":  "#0f1218",
    "bg_card":  "#13171f",
    "bg_card2": "#171c26",
    "bg_row":   "#10141b",
    "border":   "#1c222d",
    "border2":  "#242b38",
    "border3":  "#2e3645",
    "txt":      "#e6e9ef",
    "txt2":     "#9ba6b8",
    "txt3":     "#6b7689",
    "txt4":     "#3d4555",
    "blue":     "#3b82f6",
    "blue2":    "#60a5fa",
    "blue3":    "#1d4ed8",
    "green":    "#16a34a",
    "green2":   "#22c55e",
    "amber":    "#d97706",
    "amber2":   "#f59e0b",
    "red":      "#dc2626",
    "red2":     "#ef4444",
    "teal":     "#0d9488",
    "violet":   "#7c3aed",
}

STATUS_CORES = {
    "Concluído":           C["green"],
    "Respondido":          C["blue"],
    "Aguardando Ajuste":   C["amber"],
    "Aguardando Resposta": C["txt3"],
    "Erro":                C["red"],
}

# ═══════════════════════════════════════════════════════════════════════════
# CSS GLOBAL
# ═══════════════════════════════════════════════════════════════════════════
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
@import url('https://fonts.googleapis.com/css2?family=Material+Symbols+Rounded:opsz,wght,FILL,GRAD@20..48,100..700,0..1,-50..200&display=swap');

*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0;}}
header[data-testid="stHeader"]{{background:transparent!important;border-bottom:none!important;height:0!important;}}
[data-testid="stDecoration"]{{display:none!important;}}
#MainMenu{{visibility:hidden!important;}} footer{{visibility:hidden!important;}}

/* Botão de colapso da sidebar — estilizado, ícone Material Symbols */
[data-testid="stSidebarCollapseButton"]{{
    background:{C['bg_card']}!important;
    border:1px solid {C['border2']}!important;
    border-radius:6px!important;
    color:{C['txt3']}!important;
    width:30px!important; height:30px!important;
    display:flex!important; align-items:center!important; justify-content:center!important;
    margin:8px!important; box-shadow:none!important;
}}
[data-testid="stSidebarCollapseButton"]:hover{{
    border-color:{C['border3']}!important;color:{C['txt']}!important;background:{C['bg_card2']}!important;
}}
[data-testid="stSidebarCollapseButton"] span{{
    font-family:'Material Symbols Rounded'!important;
    font-size:18px!important;
    font-variation-settings:'FILL' 0,'wght' 300,'GRAD' 0,'opsz' 24;
}}

html,body,
[data-testid="stAppViewContainer"],
[data-testid="stAppViewContainer"]>.main{{
    background-color:{C['bg_page']}!important;
    font-family:'Inter',-apple-system,BlinkMacSystemFont,sans-serif!important;
    color:{C['txt']}!important;
    -webkit-font-smoothing:antialiased;
}}
.block-container{{padding:1.5rem 2rem 4rem!important;max-width:1640px!important;}}

/* Sidebar */
[data-testid="stSidebar"]{{
    background:{C['bg_dark']}!important;
    border-right:1px solid {C['border']}!important;
    padding-top:0!important;
}}
[data-testid="stSidebarNav"]{{display:none!important;}}
[data-testid="stSidebar"] *{{font-family:'Inter',sans-serif!important;color:{C['txt']}!important;}}
[data-testid="stSidebar"] label{{
    color:{C['txt3']}!important;font-size:0.7rem!important;
    font-weight:600!important;letter-spacing:.04em!important;
}}
[data-testid="stSidebar"] [data-baseweb="select"]>div,
[data-testid="stSidebar"] [data-baseweb="input"]>div{{
    background:{C['bg_card']}!important;border:1px solid {C['border2']}!important;
    border-radius:6px!important;color:{C['txt']}!important;font-size:0.82rem!important;min-height:36px!important;
}}
[data-testid="stSidebar"] hr{{border-color:{C['border']}!important;opacity:1!important;margin:1rem 0!important;}}
[data-testid="stSidebar"] .stButton>button{{
    background:{C['bg_card']}!important;border:1px solid {C['border2']}!important;
    color:{C['txt2']}!important;border-radius:6px!important;font-size:0.8rem!important;
    font-weight:500!important;width:100%!important;padding:0.5rem 1rem!important;
    box-shadow:none!important;transition:all .15s ease!important;
}}
[data-testid="stSidebar"] .stButton>button:hover{{
    border-color:{C['border3']}!important;color:{C['txt']}!important;background:{C['bg_card2']}!important;
}}

/* KPI Métricas */
[data-testid="metric-container"]{{
    background:{C['bg_card']}!important;border-radius:8px!important;
    padding:16px 18px 14px!important;border:1px solid {C['border']}!important;
    box-shadow:none!important;position:relative!important;overflow:hidden!important;
}}
[data-testid="metric-container"]:hover{{border-color:{C['border3']}!important;}}
[data-testid="metric-container"]::before{{
    content:'';position:absolute;left:0;top:0;bottom:0;width:2px;
    background:{C['blue']};opacity:.55;
}}
[data-testid="stMetricLabel"]>div{{
    color:{C['txt3']}!important;font-size:0.72rem!important;
    font-weight:500!important;letter-spacing:.02em!important;font-family:'Inter',sans-serif!important;
}}
[data-testid="stMetricValue"]>div{{
    color:{C['txt']}!important;font-size:1.75rem!important;font-weight:600!important;
    font-family:'IBM Plex Mono','Inter',monospace!important;letter-spacing:-0.01em!important;margin-top:4px!important;
}}
[data-testid="stMetricDelta"]>div{{font-size:0.72rem!important;font-weight:500!important;font-family:'Inter',sans-serif!important;}}

/* Tipografia */
h1,h2,h3,h4{{color:{C['txt']}!important;font-family:'Inter',sans-serif!important;font-weight:600!important;}}
hr{{border:none!important;border-top:1px solid {C['border']}!important;margin:1.75rem 0!important;}}

/* Seção */
.eyebrow{{font-size:0.7rem;font-weight:600;letter-spacing:.02em;color:{C['txt3']};margin-bottom:3px;}}
.sec-title{{font-size:1.0rem;font-weight:600;color:{C['txt']};margin-bottom:14px;letter-spacing:-0.01em;}}

/* Selects/inputs */
[data-baseweb="select"]>div,[data-baseweb="input"]>div{{
    background:{C['bg_card']}!important;border:1px solid {C['border2']}!important;
    border-radius:6px!important;color:{C['txt']}!important;font-size:0.82rem!important;min-height:36px!important;
}}

/* Botões */
.stDownloadButton>button{{
    background:{C['bg_card']}!important;border:1px solid {C['border3']}!important;
    color:{C['txt']}!important;border-radius:6px!important;font-weight:500!important;font-size:0.82rem!important;
}}
.stButton>button[kind="primary"]{{
    background:{C['blue3']}!important;border:1px solid {C['blue3']}!important;
    color:#fff!important;border-radius:6px!important;font-weight:500!important;box-shadow:none!important;
}}

/* Expander */
[data-testid="stExpander"]{{background:{C['bg_card']}!important;border:1px solid {C['border']}!important;border-radius:8px!important;}}
[data-testid="stExpander"] summary{{font-weight:500!important;font-size:0.85rem!important;color:{C['txt']}!important;padding:12px 16px!important;}}

/* Scrollbar */
::-webkit-scrollbar{{width:8px;height:8px;}}
::-webkit-scrollbar-track{{background:transparent;}}
::-webkit-scrollbar-thumb{{background:{C['border3']};border-radius:4px;}}

/* Tabela customizada */
.tw{{overflow:auto;max-height:520px;border:1px solid {C['border']};border-radius:8px;background:{C['bg_card']};}}
.tm{{width:100%;border-collapse:collapse;font-family:Inter,sans-serif;color:{C['txt']};font-size:.82rem;}}
.tm thead tr{{background:{C['bg_card2']};border-bottom:1px solid {C['border2']};position:sticky;top:0;z-index:2;}}
.tm thead th{{padding:11px 16px;text-align:left;color:{C['txt3']};font-weight:600;font-size:.72rem;letter-spacing:.01em;white-space:nowrap;background:{C['bg_card2']};}}
.tm tbody tr:hover td{{background:{C['bg_card2']}!important;}}
</style>
""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════
# HEADER (components.html — sem flicker no rerun)
# ═══════════════════════════════════════════════════════════════════════════
_now_str = datetime.now().strftime("%d/%m/%Y  %H:%M")
components.html(f"""<!DOCTYPE html><html><head>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500&display=swap" rel="stylesheet">
<style>
*{{box-sizing:border-box;margin:0;padding:0;font-family:'Inter',sans-serif;}}
body{{background:{C['bg_page']};overflow:hidden;-webkit-font-smoothing:antialiased;}}
@keyframes pulse{{0%,100%{{opacity:1;}}50%{{opacity:.35;}}}}
.hdr{{height:86px;background:{C['bg_dark']};border-bottom:1px solid {C['border']};
  display:flex;align-items:center;justify-content:space-between;padding:0 2rem;}}
.brand{{display:flex;align-items:center;gap:14px;}}
.div{{width:1px;height:22px;background:{C['border2']};}}
.title .main{{font-size:.93rem;font-weight:600;color:{C['txt']};letter-spacing:-.01em;}}
.title .sub{{font-size:.7rem;color:{C['txt3']};margin-top:2px;}}
.right{{display:flex;align-items:center;gap:10px;}}
.crumb{{font-size:.7rem;color:{C['txt3']};padding:0 12px 0 0;border-right:1px solid {C['border2']};}}
.crumb strong{{color:{C['txt2']};font-weight:500;}}
.badge{{display:inline-flex;align-items:center;gap:8px;background:{C['bg_card']};
  border:1px solid {C['border2']};border-radius:6px;padding:5px 12px;}}
.dot{{width:6px;height:6px;border-radius:50%;background:{C['green2']};animation:pulse 2.4s ease-in-out infinite;}}
.bt{{font-size:.7rem;color:{C['txt3']};}}
.bt strong{{color:{C['txt2']};font-family:'IBM Plex Mono',monospace;font-size:.68rem;font-weight:500;margin-left:4px;}}
</style></head><body>
<div class="hdr">
  <div class="brand">
    {LOGO_HTML}
    <div class="div"></div>
    <div class="title">
      <div class="main">Dashboard BI — Gestão de DP</div>
      <div class="sub">Castrillon Autopeças · Divergências · Faltas · Executivo</div>
    </div>
  </div>
  <div class="right">
    <div class="crumb">Operações <strong>/ Relatórios / BI</strong></div>
    <div class="badge"><div class="dot"></div>
      <span class="bt">Atualizado<strong>{_now_str}</strong></span>
    </div>
  </div>
</div>
</body></html>""", height=86, scrolling=False)

# ═══════════════════════════════════════════════════════════════════════════
# FUNÇÕES DE DADOS
# ═══════════════════════════════════════════════════════════════════════════

@st.cache_data(ttl=60)
def _load_div() -> pd.DataFrame:
    if not _DB_OK:
        return pd.DataFrame()
    try:
        dados = DB.consultar_divergencias()
        if not dados:
            return pd.DataFrame()
        df = pd.DataFrame(dados)
        df["data_envio"] = pd.to_datetime(df["data_envio"], errors="coerce")
        if "data_resposta" in df.columns:
            df["data_resposta"] = pd.to_datetime(df["data_resposta"], errors="coerce")
        df["qtd_divergencias"] = pd.to_numeric(df.get("qtd_divergencias", 0), errors="coerce").fillna(0)
        df["semana"] = df["data_envio"].dt.strftime("%Y-W%V")
        df["mes"]    = df["data_envio"].dt.strftime("%Y-%m")
        if "por_tipo" in df.columns:
            def _pt(v):
                if isinstance(v, dict): return v
                if isinstance(v, str):
                    try: return json.loads(v)
                    except Exception: return {}
                return {}
            df["por_tipo"] = df["por_tipo"].apply(_pt)
        return df
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=60)
def _load_fal() -> pd.DataFrame:
    if not _DB_OK:
        return pd.DataFrame()
    try:
        dados = DB.consultar_faltas()
        if not dados:
            return pd.DataFrame()
        df = pd.DataFrame(dados)
        df["data_envio"] = pd.to_datetime(df["data_envio"], errors="coerce")
        if "data_resposta" in df.columns:
            df["data_resposta"] = pd.to_datetime(df["data_resposta"], errors="coerce")
        df["total_faltas"]      = pd.to_numeric(df.get("total_faltas",      0), errors="coerce").fillna(0).astype(int)
        df["qtd_colaboradores"] = pd.to_numeric(df.get("qtd_colaboradores", 0), errors="coerce").fillna(0).astype(int)
        df["qtd_registros"]     = pd.to_numeric(df.get("qtd_registros",     0), errors="coerce").fillna(0).astype(int)
        df["semana"] = df["data_envio"].dt.strftime("%Y-W%V")
        df["mes"]    = df["data_envio"].dt.strftime("%Y-%m")
        return df
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=60)
def _load_resumo() -> pd.DataFrame:
    if not _DB_OK:
        return pd.DataFrame()
    try:
        dados = DB.consultar_resumo_mensal()
        return pd.DataFrame(dados) if dados else pd.DataFrame()
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=60)
def _load_fechamentos() -> pd.DataFrame:
    if not _DB_OK:
        return pd.DataFrame()
    try:
        dados = DB.consultar_fechamentos()
        return pd.DataFrame(dados) if dados else pd.DataFrame()
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=60)
def _load_historico_ind() -> pd.DataFrame:
    if not _DB_OK:
        return pd.DataFrame()
    try:
        dados = DB.consultar_historico_indicadores()
        return pd.DataFrame(dados) if dados else pd.DataFrame()
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=60)
def _load_hfp() -> pd.DataFrame:
    """Carrega historico_fechamentos_ponto do banco."""
    if not _DB_OK:
        return pd.DataFrame()
    try:
        dados = DB.consultar_historico_fechamentos()
        return pd.DataFrame(dados) if dados else pd.DataFrame()
    except Exception:
        return pd.DataFrame()


def _salvar_status_div(sigla: str, mes: str, respondeu: bool,
                        ajustado: bool = False, data_resp: str | None = None):
    # Status derivado automaticamente dos dois critérios
    if respondeu and ajustado:
        status = "Concluído"
    elif respondeu:
        status = "Respondido"
    else:
        status = "Aguardando Resposta"
    try:
        DB.atualizar_status_divergencia(
            sigla=sigla, mes=mes, status_final=status,
            respondeu=respondeu, ajustado=ajustado, data_resposta=data_resp,
        )
    except Exception as e:
        st.warning(f"Erro ao salvar: {e}")


def _salvar_status_fal(sigla: str, mes: str, status: str, respondeu: bool,
                        data_resp: str | None = None, obs: str = ""):
    try:
        DB.atualizar_status_falta(
            sigla=sigla, mes=mes, status_final=status,
            respondeu=respondeu, data_resposta=data_resp, observacoes=obs,
        )
    except Exception as e:
        st.warning(f"Erro ao salvar: {e}")


# ═══════════════════════════════════════════════════════════════════════════
# HELPERS VISUAIS
# ═══════════════════════════════════════════════════════════════════════════

def _cor_status(s: str) -> str:
    return STATUS_CORES.get(s, C["txt4"])


def _chart(h: int = 320) -> dict:
    return dict(
        height=h, plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, sans-serif", color=C["txt2"], size=11),
        margin=dict(l=4, r=4, t=10, b=10), showlegend=False,
        hoverlabel=dict(bgcolor=C["bg_card2"], bordercolor=C["border3"],
                        font=dict(color=C["txt"], family="Inter, sans-serif", size=12)),
        xaxis=dict(tickfont=dict(size=10, color=C["txt3"]),
                   gridcolor="rgba(0,0,0,0)", linecolor=C["border2"], zeroline=False),
        yaxis=dict(tickfont=dict(size=10, color=C["txt3"]),
                   gridcolor=f"rgba(36,43,56,.55)", linecolor="rgba(0,0,0,0)", zeroline=False),
    )


def _sec(eyebrow: str, title: str):
    st.markdown(
        f'<div class="eyebrow">{eyebrow}</div>'
        f'<div class="sec-title">{title}</div>',
        unsafe_allow_html=True,
    )


def _empty(msg: str = "Sem dados para este período."):
    st.markdown(
        f'<div style="background:{C["bg_card"]};border:1px solid {C["border"]};'
        f'border-radius:10px;padding:48px 24px;text-align:center;margin-top:16px;">'
        f'<div style="font-size:.95rem;font-weight:600;color:{C["txt"]};">Sem dados</div>'
        f'<div style="font-size:.82rem;color:{C["txt2"]};margin-top:6px;">{msg}</div>'
        f'</div>', unsafe_allow_html=True,
    )


def _periodo_badge(label: str):
    st.markdown(
        f'<div style="display:flex;align-items:flex-end;justify-content:space-between;'
        f'margin:20px 0 16px;padding-bottom:14px;border-bottom:1px solid {C["border"]};">'
        f'<div>'
        f'<div class="eyebrow">Visão Geral</div>'
        f'<div style="font-size:1.05rem;font-weight:600;color:{C["txt"]};margin-top:3px;">Indicadores de Performance</div>'
        f'</div>'
        f'<div style="background:{C["bg_card"]};border:1px solid {C["border2"]};border-radius:6px;'
        f'padding:6px 12px;display:inline-flex;align-items:center;gap:10px;">'
        f'<span style="font-size:.7rem;color:{C["txt3"]};font-weight:500;">Período</span>'
        f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.78rem;color:{C["txt"]};'
        f'font-weight:500;">{label}</span></div></div>',
        unsafe_allow_html=True,
    )


def _ranking_row(i: int, nome: str, valor: int, max_val: int):
    pct  = int(valor / max_val * 100) if max_val else 0
    cor  = C["red"] if i == 0 else (C["amber"] if i < 3 else C["blue"])
    st.markdown(
        f'<div style="display:flex;align-items:center;gap:14px;margin-bottom:9px;'
        f'padding:8px 12px;background:{C["bg_card"]};border:1px solid {C["border"]};border-radius:6px;">'
        f'<div style="font-family:\'IBM Plex Mono\',monospace;font-size:.78rem;color:{C["txt3"]};min-width:28px;">#{i+1:02d}</div>'
        f'<div style="font-size:.85rem;font-weight:500;color:{C["txt"]};min-width:80px;">{nome}</div>'
        f'<div style="flex:1;height:6px;background:{C["border"]};border-radius:3px;overflow:hidden;">'
        f'<div style="height:100%;width:{max(4,pct)}%;background:{cor};opacity:.85;border-radius:3px;"></div></div>'
        f'<div style="font-family:\'IBM Plex Mono\',monospace;font-size:.85rem;font-weight:600;color:{C["txt"]};'
        f'min-width:48px;text-align:right;">{valor:,}</div></div>',
        unsafe_allow_html=True,
    )


def _tipo_card(label: str, qtd: int, pct: int, cor: str):
    st.markdown(
        f'<div style="background:{C["bg_card"]};border:1px solid {C["border"]};'
        f'border-radius:8px;padding:12px 14px;margin-bottom:8px;">'
        f'<div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:8px;">'
        f'<div style="display:flex;align-items:center;gap:9px;">'
        f'<div style="width:8px;height:8px;border-radius:2px;background:{cor};flex-shrink:0;"></div>'
        f'<span style="font-size:.82rem;color:{C["txt"]};font-weight:500;">{label}</span></div>'
        f'<div><span style="font-family:\'IBM Plex Mono\',monospace;font-size:.95rem;font-weight:600;color:{C["txt"]};">'
        f'{qtd}</span>'
        f'<span style="font-size:.72rem;color:{C["txt3"]};margin-left:6px;">{pct}%</span></div></div>'
        f'<div style="height:4px;background:{C["border"]};border-radius:2px;overflow:hidden;">'
        f'<div style="height:100%;width:{max(4,pct)}%;background:{cor};opacity:.85;border-radius:2px;"></div>'
        f'</div></div>', unsafe_allow_html=True,
    )


def _sparkline_svg(values: list, color: str, w: int = 80, h: int = 22) -> str:
    """Gera SVG inline de sparkline (polyline) a partir de lista de floats."""
    clean = [float(v) for v in values if v is not None and not (isinstance(v, float) and v != v)]
    if len(clean) < 2:
        return ""
    mn, mx = min(clean), max(clean)
    rng = max(mx - mn, 0.001)
    n = len(clean)
    pts = []
    for i, v in enumerate(clean):
        x = round(i / (n - 1) * w, 1)
        y = round(h - (v - mn) / rng * (h - 4) - 2, 1)
        pts.append(f"{x},{y}")
    last_x, last_y = pts[-1].split(",")
    return (
        f'<svg width="{w}" height="{h}" viewBox="0 0 {w} {h}" '
        f'xmlns="http://www.w3.org/2000/svg" style="display:block;overflow:visible;">'
        f'<polyline points="{" ".join(pts)}" fill="none" stroke="{color}" '
        f'stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" '
        f'stroke-opacity="0.75"/>'
        f'<circle cx="{last_x}" cy="{last_y}" r="2.5" fill="{color}" opacity="0.9"/>'
        f'</svg>'
    )


def _cell_html(val, col_name: str = "") -> str:
    s = str(val)
    if s in ("True", "✓"):
        return f'<span style="color:{C["green2"]};font-weight:600;">✓</span>'
    if s in ("False", "—", "NaT", "nan"):
        return f'<span style="color:{C["txt4"]};">—</span>'
    if col_name == "Status":
        for k, fg in STATUS_CORES.items():
            if k in s:
                return (f'<span style="display:inline-flex;align-items:center;gap:5px;'
                        f'background:{fg}1a;border:1px solid {fg}40;border-radius:4px;'
                        f'padding:2px 8px;font-size:.72rem;color:{fg};font-weight:500;">'
                        f'<span style="width:6px;height:6px;border-radius:50%;background:{fg};"></span>{s}</span>')
    if col_name in ("Divergências", "Faltas", "Colaboradores") and s.replace(".", "").replace(",", "").isdigit():
        return f'<span style="font-family:\'IBM Plex Mono\',monospace;color:{C["txt"]};font-weight:500;">{s}</span>'
    if col_name == "Filial":
        return f'<span style="color:{C["txt"]};font-weight:600;">{s}</span>'
    if "/" in s and ":" in s:
        return f'<span style="font-family:\'IBM Plex Mono\',monospace;color:{C["txt2"]};font-size:.78rem;">{s}</span>'
    return f'<span style="color:{C["txt2"]};">{s}</span>'


def _render_table(df: pd.DataFrame):
    rows = ""
    for i, (_, row) in enumerate(df.iterrows()):
        bg = C["bg_card"] if i % 2 == 0 else C["bg_row"]
        rows += f'<tr style="background:{bg};">'
        for col in df.columns:
            rows += f'<td style="padding:10px 16px;border-bottom:1px solid {C["border"]};">{_cell_html(row[col], col)}</td>'
        rows += "</tr>"
    if not rows:
        rows = f'<tr><td colspan="{len(df.columns)}" style="padding:48px;text-align:center;color:{C["txt3"]};">Nenhum registro.</td></tr>'
    heads = "".join(f"<th>{c}</th>" for c in df.columns)
    st.markdown(
        f'<div class="tw"><table class="tm"><thead><tr>{heads}</tr></thead><tbody>{rows}</tbody></table></div>',
        unsafe_allow_html=True,
    )


def _count_label(exib: int, total: int):
    st.markdown(
        f'<div style="font-size:.74rem;color:{C["txt3"]};margin:10px 0 6px;text-align:right;">'
        f'Exibindo <strong style="color:{C["txt"]};font-family:\'IBM Plex Mono\',monospace;">{exib}</strong> de '
        f'<strong style="color:{C["txt2"]};font-family:\'IBM Plex Mono\',monospace;">{total}</strong> registros</div>',
        unsafe_allow_html=True,
    )


# ═══════════════════════════════════════════════════════════════════════════
# DADOS GLOBAIS
# ═══════════════════════════════════════════════════════════════════════════
df_div_full  = _load_div()
df_fal_full  = _load_fal()
df_fech_full = _load_fechamentos()
df_hist_full = _load_historico_ind()
df_hfp_full  = _load_hfp()


# ═══════════════════════════════════════════════════════════════════════════
# HELPERS DE COMPETÊNCIA (precisam estar antes da sidebar)
# ═══════════════════════════════════════════════════════════════════════════

def _fmt_comp_gov(s: str) -> str:
    """'2026-06' → 'Jun/2026'"""
    _M = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"]
    try:
        y, m = str(s).split("-")
        return f"{_M[int(m)-1]}/{y}"
    except Exception:
        return str(s)

def _fmt_periodo_comp(competencia: str) -> str:
    """'2026-06' → '12/05 – 11/06'  (ciclo de ponto: 12 do mês anterior ao 11 do mês atual)"""
    try:
        ano, mes = int(str(competencia)[:4]), int(str(competencia)[5:7])
        mes_ant = 12 if mes == 1 else mes - 1
        return f"12/{mes_ant:02d} – 11/{mes:02d}"
    except Exception:
        return ""


# ═══════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ═══════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown(
        f'<div style="padding:16px 4px 14px;border-bottom:1px solid {C["border"]};margin-bottom:14px;">'
        f'<div style="font-size:.88rem;font-weight:600;color:{C["txt"]};">Dashboard BI</div>'
        f'<div style="font-size:.72rem;color:{C["txt3"]};margin-top:2px;">Operações · DP Analytics</div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    if not _DB_OK:
        st.error(f"Banco indisponível.\n{_DB_ERR_MSG}")
        st.stop()

    if df_div_full.empty and df_fal_full.empty:
        st.warning("Nenhum dado encontrado.\nFaça um envio primeiro.")

    # ── Seletor global de competência ─────────────────────────────────────
    _comps_div_sb = (
        sorted(df_div_full["mes_referencia"].dropna().unique(), reverse=True)
        if not df_div_full.empty and "mes_referencia" in df_div_full.columns else []
    )
    _comps_fal_sb = (
        sorted(df_fal_full["mes_referencia"].dropna().unique(), reverse=True)
        if not df_fal_full.empty and "mes_referencia" in df_fal_full.columns else []
    )
    _todas_comps_sb = sorted(set(_comps_div_sb) | set(_comps_fal_sb), reverse=True)

    competencia_global: str | None = None
    if _todas_comps_sb:
        st.markdown(
            f'<div style="font-size:.68rem;color:{C["txt3"]};font-weight:600;'
            f'letter-spacing:.04em;text-transform:uppercase;margin:4px 0 6px;">Competência</div>',
            unsafe_allow_html=True,
        )
        competencia_global = st.selectbox(
            "Competência",
            _todas_comps_sb,
            format_func=lambda c: f"{_fmt_comp_gov(c)}  ·  {_fmt_periodo_comp(c)}",
            index=0,
            key="comp_global",
            label_visibility="collapsed",
        )
        st.markdown(
            f'<div style="font-size:.7rem;color:{C["txt3"]};margin:4px 0 14px;padding:6px 10px;'
            f'background:{C["bg_card"]};border:1px solid {C["border"]};border-radius:6px;">'
            f'Ciclo: <strong style="color:{C["txt2"]};">{_fmt_periodo_comp(competencia_global)}</strong>'
            f'</div>',
            unsafe_allow_html=True,
        )
        st.markdown("---")

    # ── Filtros secundários — Divergências ────────────────────────────────
    st.markdown(
        f'<div style="font-size:.68rem;color:{C["txt3"]};font-weight:600;'
        f'letter-spacing:.04em;text-transform:uppercase;margin:4px 0 10px;">Filtros — Divergências</div>',
        unsafe_allow_html=True,
    )

    _df_div_sb = (
        df_div_full[df_div_full["mes_referencia"] == competencia_global].copy()
        if competencia_global and not df_div_full.empty and "mes_referencia" in df_div_full.columns
        else df_div_full.copy()
    )
    if not _df_div_sb.empty:
        periodos_div = sorted(_df_div_sb["semana"].dropna().unique(), reverse=True)
        periodos_sel = st.multiselect("Período (Semana ISO)", periodos_div,
                                      default=[], key="per_div")
        siglas_div   = sorted(_df_div_sb["sigla"].dropna().unique())
        siglas_sel   = st.multiselect("Filial", siglas_div, default=[], key="sig_div")
        status_div   = sorted(_df_div_sb["status_final"].dropna().unique()) if "status_final" in _df_div_sb.columns else []
        status_sel   = st.multiselect("Status", status_div, default=[], key="sta_div")
    else:
        periodos_sel = []; siglas_sel = []; status_sel = []

    st.markdown("---")
    st.markdown(
        f'<div style="font-size:.68rem;color:{C["txt3"]};font-weight:600;'
        f'letter-spacing:.04em;text-transform:uppercase;margin-bottom:10px;">Status</div>',
        unsafe_allow_html=True,
    )
    for s, cor in [("Concluído", C["green"]), ("Respondido", C["blue"]),
                   ("Aguardando Ajuste", C["amber"]), ("Aguardando Resposta", C["txt3"]),
                   ("Erro", C["red"])]:
        st.markdown(
            f'<div style="display:flex;align-items:center;gap:10px;margin-bottom:7px;">'
            f'<div style="width:8px;height:8px;border-radius:2px;background:{cor};flex-shrink:0;"></div>'
            f'<span style="font-size:.78rem;color:{C["txt2"]};">{s}</span></div>',
            unsafe_allow_html=True,
        )

    st.markdown("---")
    if st.button("↻  Recarregar dados", use_container_width=True):
        st.cache_data.clear()
        st.rerun()


# ═══════════════════════════════════════════════════════════════════════════
# PAINEL DE GOVERNANÇA
# ═══════════════════════════════════════════════════════════════════════════

def _fmt_dt_gov(s) -> str:
    if not s or str(s) in ("—", "None", "nan", ""):
        return "—"
    try:
        return datetime.strptime(str(s)[:16], "%Y-%m-%d %H:%M").strftime("%d/%m/%Y  %H:%M")
    except Exception:
        return str(s)[:16]

_gov_tipo_sel = st.radio(
    "Tipo do fechamento",
    ["Divergências", "Faltas"],
    horizontal=True,
    key="gov_tipo",
    label_visibility="collapsed",
)
_gtk = "divergencias" if _gov_tipo_sel == "Divergências" else "faltas"

_df_f_all = (df_fech_full[df_fech_full["tipo"] == _gtk].reset_index(drop=True)
             if not df_fech_full.empty and "tipo" in df_fech_full.columns
             else pd.DataFrame())
_df_f = (
    _df_f_all[_df_f_all["competencia"] == competencia_global].reset_index(drop=True)
    if competencia_global and not _df_f_all.empty and "competencia" in _df_f_all.columns
    else _df_f_all
)

_df_h_all = (df_hist_full[df_hist_full["tipo"] == _gtk].reset_index(drop=True)
             if not df_hist_full.empty and "tipo" in df_hist_full.columns
             else pd.DataFrame())
_df_h = (
    _df_h_all[_df_h_all["competencia"] == competencia_global].reset_index(drop=True)
    if competencia_global and not _df_h_all.empty and "competencia" in _df_h_all.columns
    else _df_h_all
)

_ult = _df_f.iloc[0] if not _df_f.empty else None
_hit = _df_h.iloc[0] if not _df_h.empty else None

_gov_label = "Divergências" if _gtk == "divergencias" else "Faltas"
st.markdown(
    f'<div style="display:flex;align-items:center;justify-content:space-between;'
    f'margin:0 0 14px;padding-bottom:12px;border-bottom:1px solid {C["border"]};">'
    f'<div>'
    f'<div style="font-size:.65rem;font-weight:600;letter-spacing:.06em;color:{C["txt3"]};'
    f'text-transform:uppercase;">Governança &amp; Evidências</div>'
    f'<div style="font-size:.95rem;font-weight:600;color:{C["txt"]};margin-top:3px;">'
    f'Painel de Governança — {_fmt_comp_gov(competencia_global) if competencia_global else "Último Fechamento"} · {_gov_label}</div>'
    f'</div></div>',
    unsafe_allow_html=True,
)

if _ult is None:
    st.markdown(
        f'<div style="background:{C["bg_card"]};border:1px dashed {C["border2"]};'
        f'border-radius:8px;padding:12px 20px;color:{C["txt3"]};font-size:.84rem;margin-bottom:16px;">'
        f'Nenhum log de execução de <strong style="color:{C["txt2"]};">{_gov_label}</strong> registrado '
        f'para esta competência. Os registros são criados automaticamente pelos scripts de envio.</div>',
        unsafe_allow_html=True,
    )

else:
    # ── Preparar valores ────────────────────────────────────────────────────
    _comp      = _fmt_comp_gov(str(_ult.get("competencia", "—")))
    _resp      = str(_ult.get("responsavel") or "—")
    _d_ini     = _fmt_dt_gov(_ult.get("data_inicio"))
    _d_conc    = _fmt_dt_gov(_ult.get("data_conclusao"))
    _dur       = _ult.get("duracao_minutos")
    _prazo_raw = str(_ult.get("prazo_previsto") or "")
    _fil_esp   = int(_ult.get("filiais_esperadas") or 0)
    _fil_proc  = int(_ult.get("filiais_processadas") or 0)
    _tot_oc    = int(_ult.get("total_ocorrencias") or 0)

    _dur_str = "—"
    if _dur and not pd.isna(_dur):
        _h, _mi = divmod(int(_dur), 60)
        _dur_str = f"{_h}h {_mi:02d}min" if _h else f"{int(_mi)} min"

    _cob_str = f"{_fil_proc}/{_fil_esp}" if _fil_esp > 0 else str(_fil_proc)
    _cob_pct = round(_fil_proc / _fil_esp * 100, 1) if _fil_esp > 0 else 0.0
    _tot_oc_fmt = f"{_tot_oc:,}".replace(",", ".")

    # SLA badge
    _sla_cor = C["txt3"]
    _sla_txt = "Sem prazo"
    _sla_sub = "Prazo não informado"
    if _prazo_raw and _ult.get("data_conclusao"):
        try:
            _dp = datetime.strptime(_prazo_raw[:10], "%Y-%m-%d")
            _dc = datetime.strptime(str(_ult.get("data_conclusao", ""))[:10], "%Y-%m-%d")
            _dd = (_dc - _dp).days
            if _dd < 0:
                _sla_txt = "Antecipado"
                _sla_sub = f"{abs(_dd)}d antes do prazo"
                _sla_cor = C["green"]
            elif _dd == 0:
                _sla_txt = "No Prazo"
                _sla_sub = "Concluído no dia limite"
                _sla_cor = C["green"]
            else:
                _sla_txt = "Atrasado"
                _sla_sub = f"{_dd}d após o prazo"
                _sla_cor = C["red"]
        except Exception:
            pass
    elif _prazo_raw:
        _sla_txt = "Aguardando"
        _sla_sub = f"Prazo: {_prazo_raw}"
        _sla_cor = C["amber"]

    # Indicadores de qualidade
    _tx_resp = f"{_hit['taxa_resposta']:.1f}%" if _hit is not None else "—"
    _tx_res  = f"{_hit['taxa_resolucao']:.1f}%" if _hit is not None else "—"
    _retr    = str(int(_hit["filiais_retrabalho"])) if _hit is not None else "—"
    _tot_e   = str(int(_hit["total_envios"])) if _hit is not None else "—"

    # ── Cards ────────────────────────────────────────────────────────────────
    def _gov_card(col, label: str, value: str, sub: str = "", accent: str = ""):
        _ac = accent if accent else C["blue"]
        col.markdown(
            f'<div style="background:{C["bg_card"]};border:1px solid {C["border"]};'
            f'border-radius:8px;padding:14px 16px;position:relative;overflow:hidden;height:90px;">'
            f'<div style="position:absolute;left:0;top:0;bottom:0;width:3px;background:{_ac};'
            f'border-radius:8px 0 0 8px;"></div>'
            f'<div style="font-size:.65rem;color:{C["txt3"]};font-weight:600;letter-spacing:.05em;'
            f'text-transform:uppercase;margin-bottom:6px;">{label}</div>'
            f'<div style="font-size:1.08rem;font-weight:700;color:{C["txt"]};'
            f'font-family:\'IBM Plex Mono\',monospace;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">'
            f'{value}</div>'
            f'<div style="font-size:.7rem;color:{C["txt2"]};margin-top:4px;white-space:nowrap;'
            f'overflow:hidden;text-overflow:ellipsis;">{sub}</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

    _gc1, _gc2, _gc3, _gc4, _gc5 = st.columns(5)
    _gov_card(_gc1, "Competência", _comp, f"{_tot_oc_fmt} ocorrências")
    _gov_card(_gc2, "Responsável", _resp, _d_conc)
    _gov_card(_gc3, "Status do Prazo", _sla_txt, _sla_sub, accent=_sla_cor)
    _gov_card(_gc4, "Cobertura", _cob_str,
              f"{_cob_pct}% das filiais" if _fil_esp > 0 else "Meta não configurada")
    _gov_card(_gc5, "Duração", _dur_str, f"Início: {_d_ini}")

    st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)

    # ── Timeline ─────────────────────────────────────────────────────────────
    _tl_items: list = [("Início", _d_ini, C["blue"])]
    if _d_conc != "—":
        _tl_items.append(("Conclusão", _d_conc, C["green"]))
    if _prazo_raw:
        try:
            _pfmt = datetime.strptime(_prazo_raw[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
        except Exception:
            _pfmt = _prazo_raw
        _tl_items.append(("Prazo Previsto", _pfmt, _sla_cor))

    _tl_html = '<div style="display:flex;align-items:flex-start;gap:0;padding:4px 0;">'
    for _ti, (_tlbl, _tval, _tcor) in enumerate(_tl_items):
        _is_last = _ti == len(_tl_items) - 1
        _tl_html += (
            f'<div style="display:flex;flex-direction:column;align-items:flex-start;'
            f'flex:{"0 0 auto" if _is_last else "1"};min-width:150px;">'
            f'<div style="display:flex;align-items:center;width:100%;">'
            f'<div style="width:10px;height:10px;border-radius:50%;background:{_tcor};'
            f'flex-shrink:0;box-shadow:0 0 0 3px {_tcor}33;"></div>'
            + ('' if _is_last else
               f'<div style="flex:1;height:1px;background:linear-gradient(to right,{_tcor}88,'
               f'{C["border2"]});margin-left:4px;margin-right:0;"></div>')
            + f'</div>'
            f'<div style="margin-top:8px;">'
            f'<div style="font-size:.65rem;font-weight:700;color:{_tcor};letter-spacing:.03em;'
            f'text-transform:uppercase;">{_tlbl}</div>'
            f'<div style="font-family:\'IBM Plex Mono\',monospace;font-size:.76rem;'
            f'color:{C["txt2"]};margin-top:3px;">{_tval}</div>'
            f'</div></div>'
        )
    _tl_html += '</div>'

    st.markdown(
        f'<div style="background:{C["bg_card"]};border:1px solid {C["border"]};'
        f'border-radius:8px;padding:16px 20px;margin-bottom:4px;">'
        f'<div style="font-size:.65rem;color:{C["txt3"]};font-weight:600;letter-spacing:.05em;'
        f'text-transform:uppercase;margin-bottom:12px;">Linha do Tempo</div>'
        + _tl_html +
        f'</div>',
        unsafe_allow_html=True,
    )

    # ── Indicadores de qualidade ──────────────────────────────────────────────
    if _hit is not None:
        with st.expander("Indicadores de Qualidade da Competência", expanded=False):
            _qi1, _qi2, _qi3, _qi4 = st.columns(4)
            with _qi1:
                st.metric("Filiais Enviadas", _tot_e)
            with _qi2:
                st.metric("Taxa de Resposta", _tx_resp)
            with _qi3:
                st.metric("Taxa de Resolução", _tx_res)
            with _qi4:
                st.metric("Filiais em Retrabalho", _retr)

    st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)

    # ── Histórico de execuções ────────────────────────────────────────────────
    _n_exec = len(_df_f)
    with st.expander(f"📋 Histórico de Execuções — {_n_exec} registro(s)", expanded=False):
        _hdr_exec = "".join(
            f'<th style="padding:9px 14px;text-align:left;color:{C["txt3"]};font-size:.72rem;'
            f'font-weight:600;background:{C["bg_card2"]};white-space:nowrap;">{h}</th>'
            for h in ["#", "Início do Envio", "Conclusão", "Duração", "Filiais", "Ocorrências", "Responsável"]
        )
        _rows_exec = ""
        for _ei, (_, _er) in enumerate(_df_f.iterrows()):
            _bg_e = C["bg_card"] if _ei % 2 == 0 else C["bg_row"]
            _er_dur = _er.get("duracao_minutos")
            _er_h, _er_m = divmod(int(_er_dur), 60) if _er_dur and not pd.isna(_er_dur) else (0, 0)
            _er_fil_proc = int(_er.get("filiais_processadas") or 0)
            _er_fil_esp  = int(_er.get("filiais_esperadas")  or 0)
            _er_cob_pct  = f" ({round(_er_fil_proc/_er_fil_esp*100)}%)" if _er_fil_esp > 0 else ""
            _cells_e = [
                f"#{_ei+1:02d}",
                _fmt_dt_gov(_er.get("data_inicio")),
                _fmt_dt_gov(_er.get("data_conclusao")),
                f"{_er_h}h {_er_m:02d}min" if _er_h else (f"{_er_m}min" if _er_m else "—"),
                f"{_er_fil_proc}/{_er_fil_esp}{_er_cob_pct}",
                f"{int(_er.get('total_ocorrencias') or 0):,}".replace(",", "."),
                str(_er.get("responsavel") or "—"),
            ]
            _tds_e = "".join(
                f'<td style="padding:9px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="color:{C["txt2"]};font-size:.8rem;">{v}</span></td>'
                for v in _cells_e
            )
            _rows_exec += f'<tr style="background:{_bg_e};">{_tds_e}</tr>'
        st.markdown(
            f'<div class="tw"><table class="tm" style="font-size:.8rem;">'
            f'<thead><tr>{_hdr_exec}</tr></thead>'
            f'<tbody>{_rows_exec}</tbody></table></div>',
            unsafe_allow_html=True,
        )
        st.markdown(
            f'<div style="font-size:.7rem;color:{C["txt3"]};margin-top:6px;">'
            f'Cada linha = uma execução do script de envio. Registros #1 = mais recente.</div>',
            unsafe_allow_html=True,
        )

st.markdown("---")

# ═══════════════════════════════════════════════════════════════════════════
# BANNERS DE ALERTA GLOBAL
# ═══════════════════════════════════════════════════════════════════════════
_DIAS_SLA_GLOB = int(os.getenv("DIAS_LIMITE_REENVIO", "3"))
_alert_items: list = []

# Alerta 1: filiais pendentes há ≥ _DIAS_SLA_GLOB dias na competência mais recente
if (not df_div_full.empty
        and "respondeu" in df_div_full.columns
        and "data_envio" in df_div_full.columns
        and "mes_referencia" in df_div_full.columns):
    _mes_alrt = competencia_global or df_div_full["mes_referencia"].max()
    _df_alrt  = df_div_full[df_div_full["mes_referencia"] == _mes_alrt].copy()
    _pend_alrt = _df_alrt[_df_alrt["respondeu"] == False].copy()
    if not _pend_alrt.empty:
        _pend_alrt["_te"]   = pd.to_datetime(_pend_alrt["data_envio"], errors="coerce")
        _pend_alrt["_dias"] = (pd.Timestamp.now() - _pend_alrt["_te"]).dt.days
        _n_venc_alrt = int((_pend_alrt["_dias"] >= _DIAS_SLA_GLOB).sum())
        if _n_venc_alrt > 0:
            _alert_items.append({
                "cor": C["red"],
                "titulo": "Pendências Vencidas",
                "msg": (
                    f"{_n_venc_alrt} filial(is) sem resposta há mais de {_DIAS_SLA_GLOB} dias "
                    f"na competência {_mes_alrt}. Ação necessária na aba Divergências."
                ),
                "icon": "⚠",
            })

# Alerta 2: competências com prazo vencido e status aberto/em tratamento
if not df_hfp_full.empty:
    _hoje_str_alrt = datetime.now().strftime("%Y-%m-%d")
    for _, _hrow_alrt in df_hfp_full.iterrows():
        _hst_alrt  = str(_hrow_alrt.get("status") or "Aberto")
        _hprz_alrt = str(_hrow_alrt.get("prazo_previsto") or "")
        if (_hst_alrt != "Concluído"
                and _hprz_alrt
                and _hprz_alrt not in ("nan", "None", "—")
                and _hprz_alrt[:10] < _hoje_str_alrt):
            _hcomp_alrt = str(_hrow_alrt.get("competencia", "?"))
            _alert_items.append({
                "cor": C["amber"],
                "titulo": "Prazo de Fechamento Vencido",
                "msg": (
                    f"Competência {_hcomp_alrt} — prazo previsto {_hprz_alrt[:10]} já expirou. "
                    f"Status atual: {_hst_alrt}. Registre o fechamento na aba Auditoria."
                ),
                "icon": "⏰",
            })
        if len(_alert_items) >= 3:
            break

if _alert_items:
    _al_cols = st.columns(len(_alert_items))
    for _ac_col, _ai in zip(_al_cols, _alert_items):
        _ac_col.markdown(
            f'<div style="background:{_ai["cor"]}14;border:1px solid {_ai["cor"]}50;'
            f'border-left:4px solid {_ai["cor"]};border-radius:8px;padding:12px 16px;'
            f'margin-bottom:6px;">'
            f'<div style="display:flex;align-items:center;gap:8px;">'
            f'<span style="font-size:.95rem;color:{_ai["cor"]};">{_ai["icon"]}</span>'
            f'<span style="font-size:.78rem;font-weight:700;color:{_ai["cor"]};">'
            f'{_ai["titulo"]}</span>'
            f'</div>'
            f'<div style="font-size:.73rem;color:{C["txt2"]};margin-top:5px;line-height:1.45;">'
            f'{_ai["msg"]}</div>'
            f'</div>',
            unsafe_allow_html=True,
        )
    st.markdown("<div style='height:4px'></div>", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════
# TABS
# ═══════════════════════════════════════════════════════════════════════════
tab_div, tab_fal, tab_exec, tab_hist, tab_gov, tab_imp = st.tabs([
    "📅  Divergências Semanais",
    "🔴  Faltas",
    "📈  Visão Executiva",
    "📊  Tendências",
    "📋  Auditoria",
    "📥  Importar Retornos",
])

CORES_TIPOS = [C["blue"], C["teal"], C["amber"], C["violet"], C["red"]]

# ═══════════════════════════════════════════════════════════════════════════
#  TAB 1 — DIVERGÊNCIAS
# ═══════════════════════════════════════════════════════════════════════════
with tab_div:
    if df_div_full.empty:
        _empty("Nenhum envio de divergências registrado. Faça um envio semanal primeiro.")
        st.stop()

    # Aplica filtros (competência global primeiro, depois semana/filial/status)
    df = df_div_full.copy()
    if competencia_global and "mes_referencia" in df.columns:
        df = df[df["mes_referencia"] == competencia_global]
    if periodos_sel: df = df[df["semana"].isin(periodos_sel)]
    if siglas_sel:   df = df[df["sigla"].isin(siglas_sel)]
    if status_sel:   df = df[df["status_final"].isin(status_sel)]

    if df.empty:
        _empty("Nenhum registro com os filtros atuais. Ajuste a seleção na barra lateral.")
    else:
        # ── KPIs ─────────────────────────────────────────────────────────
        tot_filiais  = df["sigla"].nunique()
        tot_enviados = len(df[df["status_envio"] == "Sucesso"]) if "status_envio" in df.columns else len(df)
        tot_resp     = int(df["respondeu"].sum()) if "respondeu" in df.columns else 0
        tot_ajust    = int(df["ajustado"].sum())  if "ajustado"  in df.columns else 0
        tot_pend     = len(df[df["status_final"] == "Aguardando Resposta"]) if "status_final" in df.columns else 0
        taxa_resp    = (tot_resp / tot_enviados * 100) if tot_enviados else 0

        df_rec = (df[df["qtd_divergencias"].notna()]
                  .sort_values("data_envio")
                  .groupby("sigla", as_index=False).last())
        tot_divs   = int(df_rec["qtd_divergencias"].sum()) if not df_rec.empty else 0
        media_divs = df_rec["qtd_divergencias"].mean()     if not df_rec.empty else float("nan")

        hoje = datetime.now()
        df["dias_sem_resp"] = (hoje - df["data_envio"]).dt.days
        vencidos = df[(df["status_final"] == "Aguardando Resposta") & (df["dias_sem_resp"] > 3)]

        _periodo_badge(", ".join(periodos_sel) if periodos_sel else "Todos")

        c1, c2, c3, c4, c5, c6 = st.columns(6)
        with c1: st.metric("Filiais",     tot_filiais)
        with c2: st.metric("Enviados",    tot_enviados)
        with c3: st.metric("Responderam", tot_resp, delta=f"{taxa_resp:.0f}% de resposta")
        with c4: st.metric("Ajustados",   tot_ajust)
        with c5: st.metric("Pendentes",   tot_pend,
                            delta=f"{len(vencidos)} vencidos" if len(vencidos) else None,
                            delta_color="inverse")
        with c6: st.metric("Divergências",
                            f"{tot_divs:,}".replace(",", "."),
                            delta=f"média {media_divs:.1f}/filial" if not pd.isna(media_divs) else None)

        st.markdown("---")

        # ── Divergências por filial + status donut ────────────────────────
        col_a, col_b = st.columns([3, 2], gap="large")

        with col_a:
            _sec("Análise por Filial", "Divergências por Filial")
            df_bar = (df_rec[["sigla", "qtd_divergencias"]]
                      .sort_values("qtd_divergencias", ascending=False))
            if df_bar.empty:
                st.info("Sem dados de divergências.")
            else:
                fig = go.Figure(go.Bar(
                    x=df_bar["sigla"], y=df_bar["qtd_divergencias"].astype(int),
                    marker=dict(color=C["blue"], opacity=0.9, line=dict(width=0), cornerradius=3),
                    text=df_bar["qtd_divergencias"].astype(int),
                    textposition="outside", textfont=dict(color=C["txt2"], size=11),
                    hovertemplate="<b>%{x}</b><br>Divergências: <b>%{y}</b><extra></extra>",
                    cliponaxis=False,
                ))
                lyt = _chart(340); lyt["xaxis"]["tickangle"] = -30
                fig.update_layout(**lyt)
                st.plotly_chart(fig, config={"displayModeBar": False}, width="stretch")

        with col_b:
            _sec("Distribuição", "Status das Filiais")
            if "status_final" in df.columns:
                sc = df["status_final"].value_counts().reset_index()
                sc.columns = ["status", "qtd"]
                fig2 = go.Figure(go.Pie(
                    labels=sc["status"], values=sc["qtd"], hole=0.62,
                    marker=dict(colors=[_cor_status(s) for s in sc["status"]],
                                line=dict(color=C["bg_page"], width=2)),
                    textfont=dict(family="Inter", size=11, color="#fff"),
                    hovertemplate="<b>%{label}</b><br>%{value} filiais (%{percent})<extra></extra>",
                ))
                n = sc["qtd"].sum()
                fig2.add_annotation(text=f"<b>{n}</b>", x=.5, y=.56, showarrow=False,
                                    font=dict(size=26, color=C["txt"], family="IBM Plex Mono"))
                fig2.add_annotation(text="filiais", x=.5, y=.42, showarrow=False,
                                    font=dict(size=10, color=C["txt3"], family="Inter"))
                lyt2 = _chart(340); lyt2.pop("xaxis", None); lyt2.pop("yaxis", None)
                lyt2.update(showlegend=True,
                            legend=dict(orientation="v", x=1.02, y=.5,
                                        font=dict(size=10, color=C["txt2"]), bgcolor="rgba(0,0,0,0)"),
                            margin=dict(l=0, r=90, t=10, b=10))
                fig2.update_layout(**lyt2)
                st.plotly_chart(fig2, config={"displayModeBar": False}, width="stretch")

        # ── Tipos de ocorrência ───────────────────────────────────────────
        st.markdown("---")
        _sec("Classificação", "Tipos de Ocorrência")
        tipos_cnt = _Counter()
        if "por_tipo" in df.columns:
            for _, row in df.iterrows():
                pt = row.get("por_tipo")
                if isinstance(pt, dict):
                    for tipo, qtd in pt.items():
                        tipos_cnt[tipo] += int(qtd or 0)

        if tipos_cnt:
            df_tipos = pd.DataFrame(tipos_cnt.most_common(), columns=["Tipo", "Quantidade"])
            df_tipos["Label"] = df_tipos["Tipo"].str.replace(r"^\*+\s*", "", regex=True)
            tot_tipos = df_tipos["Quantidade"].sum()

            col_tc, col_tk = st.columns([3, 2], gap="large")
            with col_tc:
                fig3 = go.Figure(go.Bar(
                    x=df_tipos["Label"], y=df_tipos["Quantidade"],
                    marker=dict(color=[CORES_TIPOS[i % len(CORES_TIPOS)] for i in range(len(df_tipos))],
                                line=dict(width=0), opacity=0.88, cornerradius=3),
                    text=df_tipos["Quantidade"], textposition="outside",
                    textfont=dict(color=C["txt2"], size=11), cliponaxis=False,
                    hovertemplate="<b>%{x}</b><br>%{y} ocorrências<extra></extra>",
                ))
                lyt3 = _chart(270); lyt3["xaxis"]["tickangle"] = -20
                fig3.update_layout(**lyt3)
                st.plotly_chart(fig3, config={"displayModeBar": False}, width="stretch")

            with col_tk:
                st.markdown("<div style='height:4px'></div>", unsafe_allow_html=True)
                for i, (_, r) in enumerate(df_tipos.iterrows()):
                    pct = int(r["Quantidade"] / tot_tipos * 100) if tot_tipos else 0
                    _tipo_card(r["Label"], int(r["Quantidade"]), pct, CORES_TIPOS[i % len(CORES_TIPOS)])
        else:
            st.info("Dados de tipo de ocorrência disponíveis a partir do próximo envio.")

        # ── Evolução semanal (linha+área + barras eixo duplo) ─────────────
        st.markdown("---")
        _sec("Tendência", "Evolução de Divergências por Semana")
        df_sem = (
            df_div_full[df_div_full["qtd_divergencias"].notna()]
            .groupby("semana", as_index=False)["qtd_divergencias"]
            .agg(total="sum", filiais="count")
            .sort_values("semana")
        )
        if len(df_sem) < 2:
            st.info("Mínimo 2 semanas para exibir a evolução.")
        else:
            fig4 = go.Figure()
            fig4.add_trace(go.Scatter(
                x=df_sem["semana"], y=df_sem["total"],
                mode="none", fill="tozeroy", fillcolor="rgba(59,130,246,.08)",
                showlegend=False, hoverinfo="skip",
            ))
            fig4.add_trace(go.Scatter(
                x=df_sem["semana"], y=df_sem["total"],
                mode="lines+markers+text", name="Total Divergências",
                line=dict(color=C["blue"], width=2, shape="spline"),
                marker=dict(size=8, color=C["blue"], line=dict(color=C["bg_page"], width=2)),
                text=df_sem["total"].astype(int), textposition="top center",
                textfont=dict(color=C["txt2"], size=10),
                hovertemplate="<b>Semana %{x}</b><br>Total: <b>%{y}</b><extra></extra>",
            ))
            fig4.add_trace(go.Bar(
                x=df_sem["semana"], y=df_sem["filiais"], name="Filiais",
                marker_color="rgba(148,163,184,.18)",
                marker_line=dict(color="rgba(148,163,184,.25)", width=1),
                yaxis="y2",
                hovertemplate="<b>Semana %{x}</b><br>Filiais: <b>%{y}</b><extra></extra>",
            ))
            lyt4 = _chart(310)
            lyt4.update(showlegend=True,
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1,
                                    font=dict(size=10, color=C["txt2"]), bgcolor="rgba(0,0,0,0)"),
                        yaxis2=dict(overlaying="y", side="right", showgrid=False, zeroline=False,
                                    linecolor="rgba(0,0,0,0)", tickfont=dict(size=10, color=C["txt3"])),
                        margin=dict(l=4, r=4, t=30, b=10))
            fig4.update_layout(**lyt4)
            st.plotly_chart(fig4, config={"displayModeBar": False}, width="stretch")

        # ── Ranking top 10 ────────────────────────────────────────────────
        st.markdown("---")
        _sec("Ranking", "Top 10 Filiais - Acumulado (todas as competencias)")
        df_rank = (
            df_div_full[df_div_full["qtd_divergencias"].notna()]
            .groupby("sigla")["qtd_divergencias"].sum()
            .sort_values(ascending=False).head(10).reset_index()
        )
        if not df_rank.empty:
            max_r = float(df_rank["qtd_divergencias"].max())
            for i, row in enumerate(df_rank.itertuples(index=False)):
                _ranking_row(i, row.sigla, int(float(row.qtd_divergencias)), int(max_r))
        else:
            st.info("Sem dados de ranking.")

        # ── Alertas prazo vencido ─────────────────────────────────────────
        if not vencidos.empty:
            st.markdown("---")
            st.markdown(
                f'<div style="display:flex;align-items:center;gap:10px;margin-bottom:14px;">'
                f'<div style="background:{C["red"]}1a;border:1px solid {C["red"]}40;'
                f'border-radius:5px;padding:3px 10px;">'
                f'<span style="font-size:.68rem;font-weight:600;color:{C["red2"]};letter-spacing:.02em;">Alerta</span></div>'
                f'<div style="font-size:.95rem;font-weight:600;color:{C["txt"]};">'
                f'Filiais com Prazo Vencido '
                f'<span style="color:{C["txt3"]};font-weight:400;">({len(vencidos)})</span></div></div>',
                unsafe_allow_html=True,
            )
            _rows_al = ""
            for _, row in vencidos.sort_values("dias_sem_resp", ascending=False).iterrows():
                dias   = int(row["dias_sem_resp"])
                divs   = int(row["qtd_divergencias"]) if pd.notna(row.get("qtd_divergencias")) else 0
                cor_al = C["red"] if dias > 7 else C["amber"]
                semana = str(row.get("semana", row.get("mes_referencia", "—")))
                _rows_al += (
                    f'<tr>'
                    f'<td style="padding:8px 14px;border-bottom:1px solid {C["border"]};font-weight:600;color:{C["txt"]};">'
                    f'{row["sigla"]}</td>'
                    f'<td style="padding:8px 14px;border-bottom:1px solid {C["border"]};'
                    f'font-family:\'IBM Plex Mono\',monospace;color:{cor_al};font-weight:600;">'
                    f'{dias}d</td>'
                    f'<td style="padding:8px 14px;border-bottom:1px solid {C["border"]};color:{C["txt2"]};">'
                    f'{divs}</td>'
                    f'<td style="padding:8px 14px;border-bottom:1px solid {C["border"]};color:{C["txt3"]};'
                    f'font-family:\'IBM Plex Mono\',monospace;font-size:.78rem;">'
                    f'{semana}</td>'
                    f'<td style="padding:8px 14px;border-bottom:1px solid {C["border"]};">'
                    f'<span style="background:{cor_al}1a;border:1px solid {cor_al}40;border-radius:4px;'
                    f'padding:2px 8px;font-size:.7rem;color:{cor_al};font-weight:500;">'
                    f'{"Crítico" if dias > 7 else "Vencido"}</span></td>'
                    f'</tr>'
                )
            st.markdown(
                f'<div style="border:1px solid {C["border"]};border-radius:8px;overflow:hidden;'
                f'max-height:240px;overflow-y:auto;">'
                f'<table style="width:100%;border-collapse:collapse;font-family:Inter,sans-serif;font-size:.82rem;">'
                f'<thead><tr style="background:{C["bg_card2"]};position:sticky;top:0;z-index:2;">'
                f'<th style="padding:9px 14px;text-align:left;color:{C["txt3"]};font-size:.7rem;'
                f'font-weight:600;white-space:nowrap;">Filial</th>'
                f'<th style="padding:9px 14px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Dias</th>'
                f'<th style="padding:9px 14px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Diverg.</th>'
                f'<th style="padding:9px 14px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Período</th>'
                f'<th style="padding:9px 14px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Situação</th>'
                f'</tr></thead>'
                f'<tbody style="background:{C["bg_card"]};">{_rows_al}</tbody>'
                f'</table></div>',
                unsafe_allow_html=True,
            )

        # ── Tabela detalhada ──────────────────────────────────────────────
        st.markdown("---")
        _sec("Registros", "Detalhamento por Filial")

        cols_t = ["sigla", "email", "data_envio", "mes_referencia",
                  "qtd_divergencias", "status_final", "respondeu", "ajustado", "data_resposta"]
        df_tab = df[[c for c in cols_t if c in df.columns]].copy()
        if "data_envio" in df_tab.columns:
            df_tab["data_envio"] = df_tab["data_envio"].dt.strftime("%d/%m/%Y %H:%M")
        if "data_resposta" in df_tab.columns:
            df_tab["data_resposta"] = df_tab["data_resposta"].dt.strftime("%d/%m/%Y %H:%M").fillna("—")
        _bool_map = {True: "✓", False: "—", 1: "✓", 0: "—"}
        df_tab["respondeu"] = df_tab.get("respondeu", False).map(_bool_map)
        df_tab["ajustado"]  = df_tab.get("ajustado",  False).map(_bool_map)
        df_tab.rename(columns={
            "sigla": "Filial", "email": "E-mail", "data_envio": "Enviado em",
            "mes_referencia": "Mês Ref.", "qtd_divergencias": "Divergências",
            "status_final": "Status", "respondeu": "Respondeu?",
            "ajustado": "Ajustado?", "data_resposta": "Data Resposta",
        }, inplace=True)

        fc1, fc2, fc3 = st.columns([2, 2, 3])
        with fc1:
            fil_tab = st.multiselect("Filial", sorted(df_tab["Filial"].dropna().unique()),
                                     default=[], key="tab_d_fil", placeholder="Todas")
        with fc2:
            sta_tab = st.multiselect("Status", sorted(df_tab["Status"].dropna().unique()),
                                     default=[], key="tab_d_sta", placeholder="Todos")
        with fc3:
            busca_d = st.text_input("Buscar", value="", key="tab_d_busca",
                                    placeholder="Filial, e-mail, semana...")
        df_tf = df_tab.copy()
        if fil_tab: df_tf = df_tf[df_tf["Filial"].isin(fil_tab)]
        if sta_tab: df_tf = df_tf[df_tf["Status"].isin(sta_tab)]
        if busca_d.strip():
            mask = df_tf.apply(lambda r: r.astype(str).str.lower().str.contains(busca_d.lower()).any(), axis=1)
            df_tf = df_tf[mask]

        _count_label(len(df_tf), len(df_tab))
        _render_table(df_tf)

        # ── Atualizar status ──────────────────────────────────────────────
        st.markdown("---")
        with st.expander("Atualizar status de filial", expanded=False):
            pend_sig = (df[df["status_final"] != "Concluído"]["sigla"]
                        .unique().tolist()) if "status_final" in df.columns else []
            if not pend_sig:
                st.success("Todas as filiais foram concluídas neste período.")
            else:
                cs_fil, cs_sta_info = st.columns([2, 4])
                with cs_fil:
                    fil_up = st.selectbox("Filial", sorted(pend_sig), key="up_d_fil")
                row_up    = df[df["sigla"] == fil_up].iloc[-1] if fil_up else None
                _cur_resp = bool(row_up.get("respondeu", False)) if row_up is not None else False
                _cur_ajst = bool(row_up.get("ajustado",  False)) if row_up is not None else False
                _cur_sta  = str(row_up.get("status_final", "—")) if row_up is not None else "—"
                with cs_sta_info:
                    _sc = STATUS_CORES.get(_cur_sta, C["txt3"])
                    st.markdown(
                        f'<div style="margin-top:28px;display:inline-flex;align-items:center;gap:8px;">'
                        f'<span style="font-size:.72rem;color:{C["txt3"]};">Status atual:</span>'
                        f'<span style="background:{_sc}1a;border:1px solid {_sc}55;border-radius:4px;'
                        f'padding:2px 10px;font-size:.76rem;font-weight:600;color:{_sc};">'
                        f'{_cur_sta}</span></div>',
                        unsafe_allow_html=True,
                    )

                st.markdown("<div style='height:4px'></div>", unsafe_allow_html=True)

                ck1, ck2, ck_obs, ck_btn = st.columns([1, 1, 3, 1])
                with ck1:
                    resp_up = st.checkbox("Respondeu?", value=_cur_resp, key="up_d_resp")
                with ck2:
                    ajst_up = st.checkbox("Ajustado?", value=_cur_ajst,
                                          key="up_d_ajst", disabled=not resp_up)
                with ck_obs:
                    obs_up = st.text_input("Observação (opcional)", key="up_d_obs",
                                           placeholder="Confirmado via e-mail, sistema, etc.")
                with ck_btn:
                    st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                    if st.button("Salvar", type="primary", use_container_width=True, key="up_d_btn"):
                        _row2  = df[df["sigla"] == fil_up].iloc[-1]
                        mes_up = _row2.get("mes_referencia") or ""
                        data_r = datetime.now().strftime("%Y-%m-%d %H:%M") if resp_up else None
                        _salvar_status_div(fil_up, mes_up, resp_up, ajst_up, data_r)
                        _novo = "Concluído" if (resp_up and ajst_up) else ("Respondido" if resp_up else "Aguardando Resposta")
                        st.cache_data.clear()
                        st.success(f"{fil_up} → {_novo}")
                        st.rerun()

        # ── Export CSV ────────────────────────────────────────────────────
        st.markdown("---")
        csv_d = df_tab.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
        st.download_button("↓  Exportar CSV — Divergências", csv_d,
                           f"divergencias_{datetime.now().strftime('%Y%m%d_%H%M')}.csv", "text/csv")


# ═══════════════════════════════════════════════════════════════════════════
#  TAB 2 — FALTAS
# ═══════════════════════════════════════════════════════════════════════════
with tab_fal:
    if df_fal_full.empty:
        _empty("Nenhum envio de faltas registrado. Faça um envio de faltas primeiro.")
    else:
        # Pré-filtra pela competência global para popular os selects corretamente
        _df_fal_comp = (
            df_fal_full[df_fal_full["mes_referencia"] == competencia_global].copy()
            if competencia_global and not df_fal_full.empty and "mes_referencia" in df_fal_full.columns
            else df_fal_full.copy()
        )
        fc1, fc2 = st.columns(2)
        with fc1:
            per_fal = sorted(_df_fal_comp["semana"].dropna().unique(), reverse=True)
            per_sel = st.multiselect("Período", per_fal,
                                     default=[], key="fal_per")
        with fc2:
            sig_fal = sorted(_df_fal_comp["sigla"].dropna().unique())
            sig_sel = st.multiselect("Filial", sig_fal, default=[], key="fal_sig")

        df_fal = _df_fal_comp.copy()
        if per_sel: df_fal = df_fal[df_fal["semana"].isin(per_sel)]
        if sig_sel: df_fal = df_fal[df_fal["sigla"].isin(sig_sel)]

        if df_fal.empty:
            _empty("Nenhum registro com os filtros selecionados.")
        else:
            df_fal_rec = (df_fal.sort_values("data_envio").groupby("sigla", as_index=False).last())
            tot_fil_f  = df_fal["sigla"].nunique()
            tot_falt   = int(df_fal_rec["total_faltas"].sum())
            tot_colab  = int(df_fal_rec["qtd_colaboradores"].sum())
            med_falt   = df_fal_rec["total_faltas"].mean() if not df_fal_rec.empty else float("nan")
            tot_pend_f = len(df_fal[df_fal["status_final"] == "Aguardando Resposta"]) if "status_final" in df_fal.columns else 0
            tot_resp_f = int(df_fal["respondeu"].sum()) if "respondeu" in df_fal.columns else 0

            st.markdown(
                f'<div style="display:flex;align-items:flex-end;justify-content:space-between;'
                f'margin:20px 0 16px;padding-bottom:14px;border-bottom:1px solid {C["border"]};">'
                f'<div><div class="eyebrow">Faltas</div>'
                f'<div style="font-size:1.05rem;font-weight:600;color:{C["txt"]};margin-top:3px;">Indicadores de Faltas por Filial</div></div>'
                f'<div style="background:{C["bg_card"]};border:1px solid {C["border2"]};border-radius:6px;'
                f'padding:6px 12px;display:inline-flex;align-items:center;gap:10px;">'
                f'<span style="font-size:.7rem;color:{C["txt3"]};">Período</span>'
                f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.78rem;color:{C["txt"]};font-weight:500;">'
                f'{", ".join(per_sel) if per_sel else "Todos"}</span></div></div>',
                unsafe_allow_html=True,
            )

            k1, k2, k3, k4, k5 = st.columns(5)
            with k1: st.metric("Filiais c/ Falta",  tot_fil_f)
            with k2: st.metric("Total de Faltas",   f"{tot_falt:,}".replace(",", "."))
            with k3: st.metric("Colaboradores",      tot_colab)
            with k4: st.metric("Média / Filial",     f"{med_falt:.1f}" if not pd.isna(med_falt) else "—")
            with k5: st.metric("Pendentes",          tot_pend_f,
                                delta=f"{tot_resp_f} responderam" if tot_resp_f else None)

            st.markdown("---")

            # ── Gráfico agrupado faltas + colaboradores ───────────────────
            col_fa, col_fb = st.columns([3, 2], gap="large")

            with col_fa:
                _sec("Análise por Filial", "Faltas e Colaboradores por Filial")

                _top_opts = {"Top 10": 10, "Top 15": 15, "Todas": None}
                _top_sel  = st.selectbox(
                    "Exibir filiais", list(_top_opts.keys()), index=0,
                    key="fal_top_n", label_visibility="collapsed",
                )
                _top_lim = _top_opts[_top_sel]

                df_bar_f = (
                    df_fal_rec[["sigla", "total_faltas", "qtd_colaboradores"]]
                    .sort_values("total_faltas", ascending=False)
                )
                if _top_lim:
                    df_bar_f = df_bar_f.head(_top_lim)

                if not df_bar_f.empty:
                    _total_f = df_bar_f["total_faltas"].sum() or 1

                    def _tier_color_f(rank: int) -> str:
                        if rank < 3:  return C["red"]
                        if rank < 7:  return C["amber"]
                        return C["blue"]

                    _colors_f = [_tier_color_f(i) for i in range(len(df_bar_f))]
                    _pct_f    = [f"{v / _total_f * 100:.1f}%" for v in df_bar_f["total_faltas"]]
                    _ann_f    = [f"{int(v)} ({p})" for v, p in zip(df_bar_f["total_faltas"], _pct_f)]
                    _rank_f   = [f"#{i+1:02d}" for i in range(len(df_bar_f))]
                    _colr_f   = df_bar_f["qtd_colaboradores"].values

                    fig_f = go.Figure(go.Bar(
                        x=df_bar_f["sigla"], y=df_bar_f["total_faltas"], name="Faltas",
                        marker=dict(color=_colors_f, opacity=0.88, line=dict(width=0), cornerradius=3),
                        text=_ann_f, textposition="outside",
                        textfont=dict(color=C["txt2"], size=10), cliponaxis=False,
                        customdata=list(zip(_rank_f, _colr_f)),
                        hovertemplate=(
                            "%{customdata[0]}  <b>%{x}</b><br>"
                            "Faltas: <b>%{y}</b><br>"
                            "Colaboradores: <b>%{customdata[1]}</b>"
                            "<extra></extra>"
                        ),
                    ))
                    lf = _chart(380)
                    lf["xaxis"]["tickangle"] = -30
                    lf.update(showlegend=False)
                    fig_f.update_layout(**lf)
                    st.plotly_chart(fig_f, config={"displayModeBar": False}, use_container_width=True)

            with col_fb:
                _sec("Tendência", "Evolução de Faltas por Período")
                df_evol_f = (
                    df_fal_full.groupby("semana", as_index=False)
                    .agg(total_faltas=("total_faltas", "sum"), filiais=("sigla", "nunique"))
                    .sort_values("semana")
                )
                if len(df_evol_f) >= 2:
                    fig_ev = go.Figure()
                    fig_ev.add_trace(go.Scatter(
                        x=df_evol_f["semana"], y=df_evol_f["total_faltas"],
                        mode="none", fill="tozeroy", fillcolor="rgba(220,38,38,.08)",
                        showlegend=False, hoverinfo="skip",
                    ))
                    fig_ev.add_trace(go.Scatter(
                        x=df_evol_f["semana"], y=df_evol_f["total_faltas"],
                        mode="lines+markers+text", name="Total Faltas",
                        line=dict(color=C["red"], width=2, shape="spline"),
                        marker=dict(size=7, color=C["red"], line=dict(color=C["bg_page"], width=2)),
                        text=df_evol_f["total_faltas"].astype(int), textposition="top center",
                        textfont=dict(color=C["txt2"], size=10),
                        hovertemplate="<b>%{x}</b><br>Faltas: <b>%{y}</b><extra></extra>",
                    ))
                    lev = _chart(340); lev["xaxis"]["tickangle"] = -20
                    fig_ev.update_layout(**lev)
                    st.plotly_chart(fig_ev, config={"displayModeBar": False}, width="stretch")
                else:
                    st.info("Mínimo 2 períodos para exibir evolução.")

            # ── Ranking faltas ────────────────────────────────────────────
            st.markdown("---")
            _sec("Ranking", "Top 10 Filiais - Acumulado (todas as competencias)")
            df_rank_f = (
                df_fal_full.groupby("sigla")["total_faltas"].sum()
                .sort_values(ascending=False).head(10).reset_index()
            )
            if not df_rank_f.empty:
                max_rf = float(df_rank_f["total_faltas"].max())
                for i, row in enumerate(df_rank_f.itertuples(index=False)):
                    _ranking_row(i, row.sigla, int(float(row.total_faltas)), int(max_rf))
            else:
                st.info("Sem dados de ranking.")

            # ── Tabela faltas ─────────────────────────────────────────────
            st.markdown("---")
            _sec("Registros", "Detalhamento por Filial — Faltas")
            cols_tf = ["sigla", "email", "data_envio", "mes_referencia",
                       "qtd_colaboradores", "total_faltas", "status_final"]
            df_tab_f = df_fal[[c for c in cols_tf if c in df_fal.columns]].copy()
            if "data_envio" in df_tab_f.columns:
                df_tab_f["data_envio"] = df_tab_f["data_envio"].dt.strftime("%d/%m/%Y %H:%M")
            df_tab_f.rename(columns={
                "sigla": "Filial", "email": "E-mail", "data_envio": "Enviado em",
                "mes_referencia": "Mês Ref.", "qtd_colaboradores": "Colaboradores",
                "total_faltas": "Faltas", "status_final": "Status",
            }, inplace=True)

            busca_f = st.text_input("Buscar", value="", key="fal_busca",
                                    placeholder="Filial, e-mail, período...")
            df_tf2 = df_tab_f.copy()
            if busca_f.strip():
                mask_f = df_tf2.apply(lambda r: r.astype(str).str.lower().str.contains(busca_f.lower()).any(), axis=1)
                df_tf2 = df_tf2[mask_f]

            _count_label(len(df_tf2), len(df_tab_f))
            _render_table(df_tf2.sort_values("Faltas", ascending=False))

            # ── Registrar retorno ─────────────────────────────────────────
            st.markdown("---")
            with st.expander("Registrar retorno de filial — Faltas", expanded=False):
                pend_f = (df_fal[df_fal["status_final"].isin(["Aguardando Resposta", "Aguardando Ajuste"])]["sigla"]
                           .dropna().unique().tolist()) if "status_final" in df_fal.columns else []
                cr1, cr2, cr3 = st.columns([2, 2, 3])
                with cr1:
                    sig_ret = st.selectbox("Filial",
                        sorted(pend_f) if pend_f else sorted(df_fal["sigla"].dropna().unique()), key="fal_ret_sig")
                with cr2:
                    sta_ret = st.selectbox("Novo Status",
                        ["Respondido", "Aguardando Ajuste", "Concluído"], key="fal_ret_sta")
                with cr3:
                    obs_ret = st.text_input("Observação", placeholder="Ex: Gerente confirmou via Hangouts",
                                            key="fal_ret_obs")
                row_ret = df_fal[df_fal["sigla"] == sig_ret] if sig_ret else pd.DataFrame()
                mes_ret = (row_ret["mes_referencia"].iloc[-1]
                           if not row_ret.empty and "mes_referencia" in row_ret.columns
                           else df_fal["mes_referencia"].iloc[0]
                           if not df_fal.empty and "mes_referencia" in df_fal.columns
                           else "")
                resp_ret  = sta_ret in ("Respondido", "Concluído")
                data_rret = datetime.now().strftime("%Y-%m-%d %H:%M") if resp_ret else None
                if st.button("💾 Salvar Retorno", type="primary", key="fal_ret_btn"):
                    if sig_ret and mes_ret:
                        _salvar_status_fal(sig_ret, mes_ret, sta_ret, resp_ret, data_rret, obs_ret)
                        st.cache_data.clear()
                        st.success(f"✅ {sig_ret} — {mes_ret} → {sta_ret}")
                        st.rerun()
                    else:
                        st.error("Selecione filial e verifique o período.")

            st.markdown("---")
            csv_f = df_tab_f.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
            st.download_button("↓  Exportar CSV — Faltas", csv_f,
                               f"faltas_{datetime.now().strftime('%Y%m%d_%H%M')}.csv", "text/csv")


# ═══════════════════════════════════════════════════════════════════════════
#  TAB 3 — VISÃO EXECUTIVA
# ═══════════════════════════════════════════════════════════════════════════
with tab_exec:
    df_res = _load_resumo()

    _exec_comp_label   = _fmt_comp_gov(competencia_global) if competencia_global else datetime.now().strftime("%d/%m/%Y")
    _exec_periodo_html = (
        f'<span style="font-size:.68rem;color:{C["txt3"]};margin-left:4px;">'
        f'{_fmt_periodo_comp(competencia_global)}</span>'
        if competencia_global else ""
    )

    st.markdown(
        f'<div style="display:flex;align-items:flex-end;justify-content:space-between;'
        f'margin:20px 0 16px;padding-bottom:14px;border-bottom:1px solid {C["border"]};">'
        f'<div><div class="eyebrow">Gestão</div>'
        f'<div style="font-size:1.05rem;font-weight:600;color:{C["txt"]};margin-top:3px;">Visão Executiva — Desempenho Operacional</div>'
        f'</div>'
        f'<div style="background:{C["bg_card"]};border:1px solid {C["border2"]};border-radius:6px;'
        f'padding:6px 12px;display:inline-flex;align-items:center;gap:10px;">'
        f'<span style="font-size:.7rem;color:{C["txt3"]};">Competência</span>'
        f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.78rem;color:{C["txt"]};'
        f'font-weight:500;">{_exec_comp_label}</span>'
        f'{_exec_periodo_html}'
        f'</div></div>',
        unsafe_allow_html=True,
    )

    if df_div_full.empty and df_fal_full.empty:
        _empty("Nenhum dado disponível ainda.")
    else:
        _DIAS_SLA = int(os.getenv("DIAS_LIMITE_REENVIO", "3"))

        # ── Competência selecionada (ou mais recente como fallback) ─────────
        _mes_ref = (
            competencia_global
            if competencia_global
            else (df_div_full["mes_referencia"].max()
                  if not df_div_full.empty and "mes_referencia" in df_div_full.columns
                  else None)
        )
        _mes_ref_fal = (
            competencia_global
            if competencia_global
            else (df_fal_full["mes_referencia"].max()
                  if not df_fal_full.empty and "mes_referencia" in df_fal_full.columns
                  else None)
        )
        _df_div = (df_div_full[df_div_full["mes_referencia"] == _mes_ref].copy()
                   if _mes_ref else df_div_full.copy())
        _df_fal = (df_fal_full[df_fal_full["mes_referencia"] == _mes_ref_fal].copy()
                   if _mes_ref_fal else df_fal_full.copy())

        # ── Métricas — Divergências ──────────────────────────────────────────
        _tot_div  = len(_df_div)
        _env_ok   = (int((_df_div["status_envio"].str.lower().str.strip() == "sucesso").sum())
                     if not _df_div.empty and "status_envio" in _df_div.columns
                     else _tot_div)
        _resp_div = (int(_df_div["respondeu"].sum())
                     if not _df_div.empty and "respondeu" in _df_div.columns else 0)
        _ajst_div = (int(_df_div["ajustado"].sum())
                     if not _df_div.empty and "ajustado" in _df_div.columns else 0)
        _tot_oc   = (int(_df_div["qtd_divergencias"].sum())
                     if not _df_div.empty and "qtd_divergencias" in _df_div.columns else 0)
        _retr_n   = (int((_df_div["tentativas"] > 1).sum())
                     if not _df_div.empty and "tentativas" in _df_div.columns else 0)

        # Pendentes — sem resposta há ≥ _DIAS_SLA dias
        _pend_df = pd.DataFrame()
        if (not _df_div.empty
                and "respondeu" in _df_div.columns
                and "data_envio" in _df_div.columns):
            _pend_all = _df_div[_df_div["respondeu"] == False].copy()
            if not _pend_all.empty:
                _pend_all["_te"]   = pd.to_datetime(_pend_all["data_envio"], errors="coerce")
                _pend_all["_dias"] = (pd.Timestamp.now() - _pend_all["_te"]).dt.days
                _pend_df = _pend_all[_pend_all["_dias"] >= _DIAS_SLA]
        _pend_n = len(_pend_df)

        # Tempo de resposta — mediana em DIAS CALENDÁRIO (mesma base do SLA)
        _tempo_medio_d = None
        _n_lt24 = _n_24_72 = _n_gt72 = _n_lt3d = 0
        if (not _df_div.empty
                and "data_envio" in _df_div.columns
                and "data_resposta" in _df_div.columns):
            _div_r = _df_div[_df_div["respondeu"] == True].copy()
            if not _div_r.empty:
                _div_r["_te"] = pd.to_datetime(_div_r["data_envio"],    errors="coerce")
                _div_r["_tr"] = pd.to_datetime(_div_r["data_resposta"], errors="coerce")
                # Dias calendário — ignora horário, consistente com critério de SLA
                _div_r["_d"] = (
                    _div_r["_tr"].dt.normalize() - _div_r["_te"].dt.normalize()
                ).dt.days
                _vald = _div_r["_d"].dropna()
                if not _vald.empty:
                    _tempo_medio_d = _vald.median()
                    _n_lt24  = int((_vald < 1).sum())
                    _n_24_72 = int(((_vald >= 1) & (_vald <= _DIAS_SLA)).sum())
                    _n_gt72  = int((_vald > _DIAS_SLA).sum())
                    _n_lt3d  = int((_vald <= _DIAS_SLA).sum())

        # ── Métricas — Faltas ────────────────────────────────────────────────
        _tot_fal  = len(_df_fal)
        _resp_fal = (int(_df_fal["respondeu"].sum())
                     if not _df_fal.empty and "respondeu" in _df_fal.columns else 0)
        _tot_oc_f = (int(_df_fal["total_faltas"].sum())
                     if not _df_fal.empty and "total_faltas" in _df_fal.columns else 0)
        _pend_fal = _tot_fal - _resp_fal

        # ── Percentuais ──────────────────────────────────────────────────────
        _pct_ajst     = round(_ajst_div / _resp_div * 100, 1) if _resp_div else 0.0
        _pct_prazo    = round(_n_lt3d   / _resp_div * 100, 1) if _resp_div else 0.0
        _pct_resp_fal = round(_resp_fal / _tot_fal  * 100, 1) if _tot_fal  else 0.0
        _fora_sla_total = _n_gt72 + _pend_n

        # Cor do tempo típico — mesma escala dos dias do SLA
        _tempo_d_str = (f"{_tempo_medio_d:.1f}d" if _tempo_medio_d is not None else "—")
        _tempo_cor   = (C["green"] if _tempo_medio_d is not None and _tempo_medio_d <= _DIAS_SLA
                        else C["amber"] if _tempo_medio_d is not None and _tempo_medio_d <= _DIAS_SLA * 2
                        else C["red"] if _tempo_medio_d is not None else C["txt3"])

        _comp_label     = _mes_ref     if _mes_ref     else "–"
        _comp_label_fal = _mes_ref_fal if _mes_ref_fal else "–"
        _tot_oc_fmt     = f"{_tot_oc:,}".replace(",", ".")
        _tot_oc_f_fmt   = f"{_tot_oc_f:,}".replace(",", ".")

        def _sema(pct, limites=(60, 80)):
            return C["green"] if pct >= limites[1] else C["amber"] if pct >= limites[0] else C["red"]

        def _exec_card(col, label, value, sub, cor, pct=None, tooltip="", sparkline=None):
            _bar = (
                f'<div style="height:3px;background:{C["border2"]};border-radius:2px;'
                f'margin-top:10px;overflow:hidden;">'
                f'<div style="height:100%;width:{max(4, min(100, int(pct)))}%;'
                f'background:{cor};"></div></div>'
                if pct is not None else ""
            )
            _spark = ""
            if sparkline is not None:
                _svg = _sparkline_svg(sparkline, cor)
                if _svg:
                    _spark = (
                        f'<div style="margin-top:9px;border-top:1px solid {C["border2"]};'
                        f'padding-top:7px;opacity:.7;">{_svg}</div>'
                    )
            _tt = f' title="{tooltip}"' if tooltip else ""
            col.markdown(
                f'<div style="background:{C["bg_card"]};border:1px solid {C["border"]};'
                f'border-radius:8px;padding:16px 18px;border-top:3px solid {cor};cursor:default;"{_tt}>'
                f'<div style="font-size:.65rem;color:{C["txt3"]};font-weight:600;'
                f'letter-spacing:.05em;text-transform:uppercase;margin-bottom:8px;">{label}</div>'
                f'<div style="font-size:1.55rem;font-weight:700;color:{C["txt"]};'
                f'font-family:\'IBM Plex Mono\',monospace;">{value}</div>'
                f'<div style="font-size:.72rem;color:{C["txt2"]};margin-top:5px;">{sub}</div>'
                f'{_bar}{_spark}</div>',
                unsafe_allow_html=True,
            )

        # ════════════════════════════════════════════════════════════════════
        # SEÇÃO 1 — DIVERGÊNCIAS SEMANAIS
        # ════════════════════════════════════════════════════════════════════
        st.markdown(
            f'<div style="display:flex;align-items:center;justify-content:space-between;'
            f'margin:4px 0 14px;padding-bottom:12px;border-bottom:1px solid {C["border"]};">'
            f'<div>'
            f'<div class="eyebrow">Fluxo 1 — Semanal</div>'
            f'<div style="font-size:1.0rem;font-weight:600;color:{C["txt"]};margin-top:3px;">'
            f'Divergências'
            f'<span style="font-size:.72rem;color:{C["txt3"]};font-weight:400;margin-left:10px;">'
            f'Competência {_comp_label} · {_tot_oc_fmt} ocorrências</span></div>'
            f'</div>'
            f'<div style="background:{C["bg_card"]};border:1px solid {C["border2"]};'
            f'border-radius:5px;padding:4px 12px;">'
            f'<span style="font-size:.68rem;color:{C["txt3"]};">Enviadas: </span>'
            f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.8rem;'
            f'color:{C["txt"]};font-weight:600;">{_env_ok}</span>'
            f'<span style="font-size:.68rem;color:{C["txt3"]};"> filiais</span>'
            f'</div></div>',
            unsafe_allow_html=True,
        )

        _ka1, _ka2, _ka3, _ka4 = st.columns(4)
        _exec_card(
            _ka1, "SLA de Resposta — Divergências",
            f"{_pct_prazo}%",
            f"{_n_lt3d} de {_resp_div} responderam em ≤ {_DIAS_SLA} dias",
            _sema(_pct_prazo, (60, 80)), _pct_prazo,
            tooltip=f"Percentual de filiais que responderam dentro do prazo de {_DIAS_SLA} dias corridos.",
        )
        _exec_card(
            _ka2, "Tempo Típico de Resposta — Divergências",
            _tempo_d_str,
            f"mediana em dias corridos · meta: ≤ {_DIAS_SLA} dias",
            _tempo_cor,
            tooltip="Tempo entre o envio do relatório e o primeiro retorno da filial. Calculado em dias corridos (mediana — P50).",
        )
        _exec_card(
            _ka3, "Filiais Fora do SLA",
            str(_fora_sla_total),
            (f"{_n_gt72} responderam fora do prazo · {_pend_n} ainda pendentes"
             if _fora_sla_total > 0 else "Todas as filiais dentro do prazo"),
            C["red"] if _fora_sla_total > 0 else C["green"],
            tooltip=f"Filiais que responderam após {_DIAS_SLA} dias corridos, ou que ainda não retornaram.",
        )
        _exec_card(
            _ka4, "Taxa de Ajuste — Divergências",
            f"{_pct_ajst}%",
            f"{_ajst_div} de {_resp_div} realizaram os ajustes",
            _sema(_pct_ajst, (50, 75)), _pct_ajst,
            tooltip="Percentual de filiais que, além de responder, confirmaram os ajustes solicitados.",
        )

        # ── Distribuição de prazo ─────────────────────────────────────────
        _total_sla = _n_lt24 + _n_24_72 + _n_gt72
        if _total_sla > 0:
            st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
            _sd1, _sd2, _sd3 = st.columns(3)
            for _scol, _lb, _vl, _cr in zip(
                [_sd1, _sd2, _sd3],
                [f"Mesmo dia  (< 1 dia)", f"1 a {_DIAS_SLA} dias", f"Acima de {_DIAS_SLA} dias"],
                [_n_lt24, _n_24_72, _n_gt72],
                [C["green"], C["blue"], C["red"]],
            ):
                _pc = round(_vl / _total_sla * 100, 1)
                _scol.markdown(
                    f'<div style="background:{C["bg_card"]};border:1px solid {C["border"]};'
                    f'border-radius:6px;padding:10px 14px;display:flex;align-items:center;gap:10px;">'
                    f'<div style="width:10px;height:10px;border-radius:50%;'
                    f'background:{_cr};flex-shrink:0;"></div>'
                    f'<div style="flex:1;font-size:.78rem;color:{C["txt2"]};">{_lb}</div>'
                    f'<div style="font-family:\'IBM Plex Mono\',monospace;font-size:.9rem;'
                    f'font-weight:700;color:{C["txt"]};">{_vl}</div>'
                    f'<div style="font-size:.7rem;color:{C["txt3"]};min-width:38px;'
                    f'text-align:right;">{_pc}%</div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            st.markdown(
                f'<div style="font-size:.68rem;color:{C["txt3"]};margin-top:4px;text-align:right;">'
                f'Distribuição por prazo de resposta · {_total_sla} filiais com retorno registrado</div>',
                unsafe_allow_html=True,
            )

        # ── Filiais que requerem ação (pendentes + fora do SLA) ───────────
        _tmp_crit = pd.DataFrame()
        if not _df_div.empty and "respondeu" in _df_div.columns and "data_envio" in _df_div.columns:
            _tc = _df_div.copy()
            _tc["_te"] = pd.to_datetime(_tc["data_envio"], errors="coerce")
            _tc["_dias_env"] = (pd.Timestamp.now() - _tc["_te"]).dt.days
            _c_pend = _tc[_tc["respondeu"] == False].copy()
            _c_pend["_sit"] = "Pendente"
            _c_fora = pd.DataFrame()
            if "data_resposta" in _tc.columns:
                _tc["_tr"] = pd.to_datetime(_tc["data_resposta"], errors="coerce")
                _tc["_d_resp"] = (
                    _tc["_tr"].dt.normalize() - _tc["_te"].dt.normalize()
                ).dt.days
                _c_fora = _tc[(_tc["respondeu"] == True) & (_tc["_d_resp"] > _DIAS_SLA)].copy()
                _c_fora["_sit"] = "Fora do SLA"
            _tmp_crit = pd.concat([_c_pend, _c_fora], ignore_index=True)

        if not _tmp_crit.empty:
            st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
            _sec("Atenção", f"Filiais que Requerem Ação — Divergências · Competência {_comp_label}")
            _crit_cols4 = st.columns(4)
            for _ci, (_, _cr_row) in enumerate(
                _tmp_crit.sort_values("_dias_env", ascending=False).head(8).iterrows()
            ):
                _cc4 = _crit_cols4[_ci % 4]
                _sit_v   = str(_cr_row.get("_sit", ""))
                _sit_cor = C["red"] if _sit_v == "Pendente" else C["amber"]
                _dias_v  = str(int(_cr_row["_dias_env"])) if not pd.isna(_cr_row.get("_dias_env", float("nan"))) else "?"
                _cc4.markdown(
                    f'<div style="background:{C["bg_card"]};border:1px solid {C["border"]};'
                    f'border-left:3px solid {_sit_cor};border-radius:6px;'
                    f'padding:9px 13px;margin-bottom:7px;">'
                    f'<div style="display:flex;justify-content:space-between;align-items:center;">'
                    f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.86rem;'
                    f'font-weight:700;color:{C["txt"]};">{_cr_row.get("sigla", "—")}</span>'
                    f'<span style="font-size:.65rem;background:{_sit_cor}1a;'
                    f'border:1px solid {_sit_cor}40;border-radius:3px;padding:1px 6px;'
                    f'color:{_sit_cor};font-weight:600;">{_sit_v}</span>'
                    f'</div>'
                    f'<div style="font-size:.7rem;color:{C["txt3"]};margin-top:3px;">'
                    f'{_dias_v}d desde o envio</div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

        # ════════════════════════════════════════════════════════════════════
        # SEÇÃO 2 — FALTAS DE FECHAMENTO
        # ════════════════════════════════════════════════════════════════════
        st.markdown("---")
        st.markdown(
            f'<div style="display:flex;align-items:center;justify-content:space-between;'
            f'margin:4px 0 14px;padding-bottom:12px;border-bottom:1px solid {C["border"]};">'
            f'<div>'
            f'<div class="eyebrow">Fluxo 2 — Fechamento Mensal</div>'
            f'<div style="font-size:1.0rem;font-weight:600;color:{C["txt"]};margin-top:3px;">'
            f'Faltas'
            f'<span style="font-size:.72rem;color:{C["txt3"]};font-weight:400;margin-left:10px;">'
            f'Competência {_comp_label_fal} · {_tot_oc_f_fmt} faltas registradas</span></div>'
            f'</div></div>',
            unsafe_allow_html=True,
        )

        _kb1, _kb2, _kb3 = st.columns(3)
        _exec_card(
            _kb1, "Taxa de Retorno — Faltas",
            f"{_pct_resp_fal}%",
            f"{_resp_fal} de {_tot_fal} filiais retornaram",
            _sema(_pct_resp_fal, (60, 80)), _pct_resp_fal,
            tooltip="Percentual de filiais que retornaram as justificativas ou correções de faltas.",
        )
        _exec_card(
            _kb2, "Faltas Registradas",
            _tot_oc_f_fmt,
            f"total de faltas · {_tot_fal} filiais com ocorrências",
            C["blue"],
            tooltip="Total de registros de faltas nesta competência de fechamento mensal.",
        )
        _exec_card(
            _kb3, "Pendentes — Faltas",
            str(_pend_fal),
            ("filiais que ainda não retornaram" if _pend_fal > 0 else "Todas retornaram"),
            C["red"] if _pend_fal > 0 else C["green"],
            tooltip="Filiais que receberam o relatório de faltas mas ainda não enviaram o retorno.",
        )

        # ════════════════════════════════════════════════════════════════════
        # SEÇÃO 3 — EVOLUÇÃO HISTÓRICA (condicional: ≥ 2 competências)
        # ════════════════════════════════════════════════════════════════════
        if not df_res.empty and "tipo" in df_res.columns:
            div_men = df_res[df_res["tipo"] == "divergencias"].sort_values("mes_referencia")
            fal_men = df_res[df_res["tipo"] == "faltas"].sort_values("mes_referencia")
            _tem_hist_div = len(div_men) >= 2
            _tem_hist_fal = len(fal_men) >= 2

            if _tem_hist_div or _tem_hist_fal:
                st.markdown("---")
                _sec("Tendência", "Evolução Mensal de Ocorrências")
                col_e1, col_e2 = st.columns(2, gap="large")

                with col_e1:
                    if _tem_hist_div:
                        div_men = div_men.copy()
                        div_men["pct_resolucao"] = (
                            div_men["filiais_concluidas"] / div_men["total_filiais"].replace(0, 1) * 100
                        ).round(1)
                        fig_dm = go.Figure()
                        fig_dm.add_trace(go.Bar(
                            x=div_men["mes_referencia"], y=div_men["total_ocorrencias"],
                            name="Divergências", marker=dict(color=C["blue"], opacity=0.85, cornerradius=3),
                            text=div_men["total_ocorrencias"], textposition="outside",
                            textfont=dict(size=10, color=C["txt2"]),
                            hovertemplate="<b>%{x}</b><br>%{y} divergências<extra></extra>",
                        ))
                        fig_dm.add_trace(go.Scatter(
                            x=div_men["mes_referencia"], y=div_men["pct_resolucao"],
                            mode="lines+markers", name="% Resolvido",
                            line=dict(color=C["green"], width=2, dash="dot"),
                            marker=dict(size=6, color=C["green"]),
                            yaxis="y2",
                            hovertemplate="<b>%{x}</b><br>%{y:.1f}% das filiais concluídas<extra></extra>",
                        ))
                        lm1 = _chart(300)
                        lm1.update(showlegend=True,
                                   legend=dict(orientation="h", y=1.1, font=dict(size=10, color=C["txt2"]),
                                               bgcolor="rgba(0,0,0,0)"),
                                   yaxis2=dict(overlaying="y", side="right", range=[0, 110],
                                               showgrid=False, zeroline=False,
                                               linecolor="rgba(0,0,0,0)", ticksuffix="%",
                                               tickfont=dict(size=10, color=C["green"])))
                        fig_dm.update_layout(**lm1)
                        st.markdown(f'<div class="eyebrow">Divergências por Mês</div>', unsafe_allow_html=True)
                        st.plotly_chart(fig_dm, config={"displayModeBar": False}, width="stretch")

                with col_e2:
                    if _tem_hist_fal:
                        fig_fm = go.Figure(go.Bar(
                            x=fal_men["mes_referencia"], y=fal_men["total_ocorrencias"],
                            marker=dict(color=C["red"], opacity=0.8, cornerradius=3),
                            text=fal_men["total_ocorrencias"], textposition="outside",
                            textfont=dict(size=10, color=C["txt2"]),
                            hovertemplate="<b>%{x}</b><br>%{y} faltas<extra></extra>",
                        ))
                        lm2 = _chart(300)
                        fig_fm.update_layout(**lm2)
                        st.markdown(f'<div class="eyebrow">Faltas por Mês</div>', unsafe_allow_html=True)
                        st.plotly_chart(fig_fm, config={"displayModeBar": False}, width="stretch")

                # ── Tabela resumo mensal ──────────────────────────────────
                st.markdown("---")
                _sec("Registros", "Resumo Mensal Detalhado")
                _cols_res = ["mes_referencia", "tipo", "total_filiais", "total_ocorrencias",
                             "filiais_responderam", "filiais_pendentes", "filiais_concluidas"]
                _cols_res = [c for c in _cols_res if c in df_res.columns]
                _df_res_s = df_res[_cols_res].sort_values(
                    ["mes_referencia", "tipo"], ascending=[False, True]
                )
                _col_labels_r = {
                    "mes_referencia": "Mês", "tipo": "Tipo", "total_filiais": "Filiais",
                    "total_ocorrencias": "Ocorrências", "filiais_responderam": "Responderam",
                    "filiais_pendentes": "Pendentes", "filiais_concluidas": "Concluídas",
                }
                _heads_r = "".join(f"<th>{_col_labels_r.get(c, c)}</th>" for c in _cols_res)

                def _tipo_badge_r(tipo: str) -> str:
                    t = str(tipo).lower()
                    if "divers" in t:
                        cor, lbl = C["blue"], "Divergências"
                    elif "falt" in t:
                        cor, lbl = C["red"], "Faltas"
                    else:
                        cor, lbl = C["txt3"], tipo
                    return (
                        f'<span style="display:inline-flex;align-items:center;gap:5px;'
                        f'background:{cor}1a;border:1px solid {cor}40;border-radius:4px;'
                        f'padding:2px 9px;font-size:.72rem;color:{cor};font-weight:500;">'
                        f'<span style="width:6px;height:6px;border-radius:50%;background:{cor};"></span>'
                        f'{lbl}</span>'
                    )

                def _prog_r(val, total, cor_bar: str) -> str:
                    _v  = 0 if (val is None or pd.isna(val)) else int(val)
                    pct = int(_v / total * 100) if total else 0
                    return (
                        f'<div style="display:flex;align-items:center;gap:8px;">'
                        f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.82rem;'
                        f'color:{C["txt"]};font-weight:500;min-width:22px;">{_v}</span>'
                        f'<div style="flex:1;height:4px;background:{C["border"]};border-radius:2px;overflow:hidden;">'
                        f'<div style="height:100%;width:{{}};background:{cor_bar};'
                        f'opacity:.8;border-radius:2px;"></div></div>'
                        f'<span style="font-size:.7rem;color:{C["txt3"]};min-width:32px;">{pct}%</span>'
                        f'</div>'
                    ).format(f"{max(4, pct)}%")

                _rows_r = ""
                for _ri, (_, _rrow) in enumerate(_df_res_s.iterrows()):
                    _rbg      = C["bg_card"] if _ri % 2 == 0 else C["bg_row"]
                    _rtot_raw = _rrow.get("total_filiais", 0)
                    _rtot     = 0 if (_rtot_raw is None or pd.isna(_rtot_raw)) else int(_rtot_raw)
                    _cells_r  = []
                    for _rc in _cols_res:
                        _rv = _rrow[_rc]
                        if _rc == "mes_referencia":
                            _cells_r.append(
                                f'<span style="font-family:\'IBM Plex Mono\',monospace;'
                                f'color:{C["txt2"]};font-size:.82rem;">{_rv}</span>'
                            )
                        elif _rc == "tipo":
                            _cells_r.append(_tipo_badge_r(str(_rv)))
                        elif _rc == "total_filiais":
                            _cells_r.append(
                                f'<span style="font-family:\'IBM Plex Mono\',monospace;'
                                f'color:{C["txt"]};font-weight:500;">{(0 if (_rv is None or pd.isna(_rv)) else int(_rv))}</span>'
                            )
                        elif _rc == "total_ocorrencias":
                            _cells_r.append(
                                f'<span style="font-family:\'IBM Plex Mono\',monospace;'
                                f'font-size:.9rem;font-weight:600;color:{C["txt"]};">{(0 if (_rv is None or pd.isna(_rv)) else int(_rv))}</span>'
                            )
                        elif _rc == "filiais_responderam":
                            _cells_r.append(_prog_r(_rv, _rtot, C["blue"]))
                        elif _rc == "filiais_pendentes":
                            _pv = 0 if (_rv is None or pd.isna(_rv)) else int(_rv)
                            _pvc = C["amber"] if _pv > 0 else C["txt3"]
                            _cells_r.append(
                                f'<span style="font-family:\'IBM Plex Mono\',monospace;'
                                f'color:{_pvc};font-weight:500;">{_pv}</span>'
                            )
                        elif _rc == "filiais_concluidas":
                            _cells_r.append(_prog_r(_rv, _rtot, C["green"]))
                        else:
                            _cells_r.append(f'<span style="color:{C["txt2"]};">{_rv}</span>')

                    _tds_r = "".join(
                        f'<td style="padding:10px 16px;border-bottom:1px solid {C["border"]};">{c}</td>'
                        for c in _cells_r
                    )
                    _rows_r += f'<tr style="background:{_rbg};">{_tds_r}</tr>'

                if not _rows_r:
                    _rows_r = (
                        f'<tr><td colspan="{len(_cols_res)}" style="padding:48px;'
                        f'text-align:center;color:{C["txt3"]};">Nenhum registro.</td></tr>'
                    )

                st.markdown(
                    f'<div class="tw"><table class="tm">'
                    f'<thead><tr>{_heads_r}</tr></thead>'
                    f'<tbody>{_rows_r}</tbody>'
                    f'</table></div>',
                    unsafe_allow_html=True,
                )


# ═══════════════════════════════════════════════════════════════════════════
#  TAB 4 — TENDÊNCIAS
# ═══════════════════════════════════════════════════════════════════════════
with tab_hist:
    st.markdown(
        f'<div style="display:flex;align-items:flex-end;justify-content:space-between;'
        f'margin:20px 0 16px;padding-bottom:14px;border-bottom:1px solid {C["border"]};">'
        f'<div><div class="eyebrow">Análise Histórica</div>'
        f'<div style="font-size:1.05rem;font-weight:600;color:{C["txt"]};margin-top:3px;">'
        f'Tendências — Evolução de Indicadores por Competência</div>'
        f'<div style="font-size:.78rem;color:{C["txt3"]};margin-top:4px;">'
        f'Gráficos de tendência mensal · Para o detalhamento por período, use a aba '
        f'<strong style="color:{C["txt2"]};">Auditoria</strong></div>'
        f'</div></div>',
        unsafe_allow_html=True,
    )

    # Botão de backfill
    _bf_col, _ = st.columns([2, 4])
    with _bf_col:
        if st.button("↺  Recalcular Histórico dos Envios Existentes",
                     key="hist_recalc", use_container_width=True):
            with st.spinner("Recalculando..."):
                try:
                    _res = DB.recalcular_historico_todos()
                    st.cache_data.clear()
                    st.success(
                        f"Histórico gerado: {_res['divergencias']} período(s) de divergências "
                        f"e {_res['faltas']} período(s) de faltas."
                    )
                    st.rerun()
                except Exception as _e:
                    st.error(f"Erro ao recalcular: {_e}")

    st.markdown("<div style='height:6px'></div>", unsafe_allow_html=True)

    if df_hist_full.empty:
        st.markdown(
            f'<div style="background:{C["bg_card"]};border:1px dashed {C["border2"]};'
            f'border-radius:8px;padding:32px 24px;text-align:center;color:{C["txt3"]};">'
            f'<div style="font-size:1rem;font-weight:600;color:{C["txt2"]};margin-bottom:8px;">'
            f'Nenhum histórico disponível ainda.</div>'
            f'<div style="font-size:.82rem;">Clique em <strong style="color:{C["txt"]};">'
            f'Recalcular Histórico</strong> para gerar os dados com base nos envios '
            f'já existentes no banco.</div>'
            f'</div>',
            unsafe_allow_html=True,
        )
    else:
        _dh = df_hist_full.copy()
        _dh = _dh.sort_values("competencia")

        _tipos_disp = sorted(_dh["tipo"].unique().tolist()) if "tipo" in _dh.columns else []
        _tipo_map   = {"divergencias": "Divergências", "faltas": "Faltas"}
        _tipo_opts  = ["Todos"] + [_tipo_map.get(t, t.capitalize()) for t in _tipos_disp]
        _hist_tipo  = st.radio("Exibir", _tipo_opts, horizontal=True,
                                key="hist_tipo", label_visibility="collapsed")

        if _hist_tipo != "Todos":
            _gtk_h = "divergencias" if _hist_tipo == "Divergências" else "faltas"
            _dh = _dh[_dh["tipo"] == _gtk_h]

        if _dh.empty:
            _empty("Nenhum dado para o filtro selecionado.")
        else:
            _periodos_h = _dh["competencia"].nunique()

            if _periodos_h < 2:
                st.markdown(
                    f'<div style="background:{C["bg_card"]};border:1px dashed {C["border2"]};'
                    f'border-radius:8px;padding:32px 24px;text-align:center;">'
                    f'<div style="font-size:.95rem;font-weight:600;color:{C["txt2"]};margin-bottom:6px;">'
                    f'Apenas {_periodos_h} competência registrada</div>'
                    f'<div style="font-size:.82rem;color:{C["txt3"]};">'
                    f'Os gráficos de tendência ficam disponíveis a partir da 2ª competência. '
                    f'Para ver os indicadores desta competência, acesse a aba '
                    f'<strong style="color:{C["txt"]};">Auditoria</strong>.</div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            else:
                # ── KPI resumo mínimo (sem duplicar o que está na Auditoria) ──
                _periodos_lbl = f"{_periodos_h} competências analisadas"
                st.markdown(
                    f'<div style="font-size:.78rem;color:{C["txt3"]};margin-bottom:14px;">'
                    f'{_periodos_lbl}</div>',
                    unsafe_allow_html=True,
                )

                # ── Gráfico 1: Taxa de Resposta e Resolução ───────────────
                _sec("Performance", "Taxa de Resposta e Resolução por Competência")
                _ch1, _ch2 = st.columns(2, gap="large")

                with _ch1:
                    fig_tx = go.Figure()
                    for _tp in _dh["tipo"].unique():
                        _sub = _dh[_dh["tipo"] == _tp].sort_values("competencia")
                        _lbl = "Divergências" if _tp == "divergencias" else "Faltas"
                        _cor_r = C["blue"]  if _tp == "divergencias" else C["violet"]
                        _cor_c = C["green"] if _tp == "divergencias" else C["teal"]
                        _dash  = "solid" if _tp == "divergencias" else "dot"
                        if "taxa_resposta" in _sub.columns:
                            fig_tx.add_trace(go.Scatter(
                                x=_sub["competencia"], y=_sub["taxa_resposta"],
                                mode="lines+markers", name=f"Resposta ({_lbl})",
                                line=dict(color=_cor_r, width=2, dash=_dash),
                                marker=dict(size=7, color=_cor_r),
                                hovertemplate="<b>%{x}</b><br>Resposta: %{y:.1f}%<extra></extra>",
                            ))
                        if "taxa_resolucao" in _sub.columns:
                            fig_tx.add_trace(go.Scatter(
                                x=_sub["competencia"], y=_sub["taxa_resolucao"],
                                mode="lines+markers", name=f"Resolução ({_lbl})",
                                line=dict(color=_cor_c, width=2, dash=_dash),
                                marker=dict(size=7, color=_cor_c, symbol="diamond"),
                                hovertemplate="<b>%{x}</b><br>Resolução: %{y:.1f}%<extra></extra>",
                            ))
                    _lm_tx = _chart(300)
                    _lm_tx.update(
                        showlegend=True,
                        legend=dict(orientation="h", y=1.1, font=dict(size=10, color=C["txt2"]),
                                    bgcolor="rgba(0,0,0,0)"),
                        yaxis=dict(range=[0, 105], ticksuffix="%",
                                   tickfont=dict(size=10, color=C["txt3"]),
                                   gridcolor="rgba(36,43,56,.55)", zeroline=False),
                    )
                    fig_tx.update_layout(**_lm_tx)
                    st.plotly_chart(fig_tx, config={"displayModeBar": False}, width="stretch")

                with _ch2:
                    fig_rt = go.Figure()
                    for _tp in _dh["tipo"].unique():
                        _sub = _dh[_dh["tipo"] == _tp].sort_values("competencia")
                        _lbl = "Divergências" if _tp == "divergencias" else "Faltas"
                        _cor = C["amber"] if _tp == "divergencias" else C["violet"]
                        if "filiais_retrabalho" in _sub.columns:
                            fig_rt.add_trace(go.Bar(
                                x=_sub["competencia"], y=_sub["filiais_retrabalho"],
                                name=f"Retrabalho ({_lbl})",
                                marker=dict(color=_cor, opacity=0.85, cornerradius=3),
                                hovertemplate="<b>%{x}</b><br>Retrabalho: %{y} filiais<extra></extra>",
                            ))
                    _lm_rt = _chart(300)
                    _lm_rt.update(barmode="group", showlegend=True,
                                   legend=dict(orientation="h", y=1.1,
                                               font=dict(size=10, color=C["txt2"]),
                                               bgcolor="rgba(0,0,0,0)"))
                    fig_rt.update_layout(**_lm_rt)
                    st.markdown(
                        f'<div class="eyebrow" style="margin-top:4px;">Filiais em Retrabalho</div>',
                        unsafe_allow_html=True,
                    )
                    st.plotly_chart(fig_rt, config={"displayModeBar": False}, width="stretch")

                # ── Gráfico 2: Volume + SLA ───────────────────────────────
                st.markdown("---")
                _sec("Volume", "Ocorrências e SLA por Competência")
                _ch3, _ch4 = st.columns(2, gap="large")

                with _ch3:
                    fig_oc = go.Figure()
                    for _tp in _dh["tipo"].unique():
                        _sub = _dh[_dh["tipo"] == _tp].sort_values("competencia")
                        _lbl = "Divergências" if _tp == "divergencias" else "Faltas"
                        _cor = C["blue"] if _tp == "divergencias" else C["red"]
                        if "total_ocorrencias" in _sub.columns:
                            fig_oc.add_trace(go.Bar(
                                x=_sub["competencia"], y=_sub["total_ocorrencias"],
                                name=_lbl,
                                marker=dict(color=_cor, opacity=0.85, cornerradius=3),
                                text=_sub["total_ocorrencias"], textposition="outside",
                                textfont=dict(size=10, color=C["txt2"]),
                                hovertemplate="<b>%{x}</b><br>%{y} ocorrências<extra></extra>",
                            ))
                    _lm_oc = _chart(280)
                    _lm_oc.update(barmode="group", showlegend=True,
                                   legend=dict(orientation="h", y=1.1,
                                               font=dict(size=10, color=C["txt2"]),
                                               bgcolor="rgba(0,0,0,0)"))
                    fig_oc.update_layout(**_lm_oc)
                    st.plotly_chart(fig_oc, config={"displayModeBar": False}, width="stretch")

                with _ch4:
                    _dh_sla = (_dh[_dh["dias_atraso"].notna()].copy()
                               if "dias_atraso" in _dh.columns else pd.DataFrame())
                    if not _dh_sla.empty:
                        _dh_sla = _dh_sla.sort_values("competencia")
                        _sla_cors = [C["green"] if v <= 0 else C["red"]
                                     for v in _dh_sla["dias_atraso"]]
                        fig_sla2 = go.Figure(go.Bar(
                            x=_dh_sla["competencia"],
                            y=_dh_sla["dias_atraso"],
                            marker=dict(color=_sla_cors, opacity=0.85, cornerradius=3),
                            text=[f"{int(v):+d}d" for v in _dh_sla["dias_atraso"]],
                            textposition="outside",
                            textfont=dict(size=10, color=C["txt2"]),
                            hovertemplate="<b>%{x}</b><br>SLA: %{y:+d} dias<extra></extra>",
                        ))
                        _lm_sla2 = _chart(280)
                        _lm_sla2.update(
                            showlegend=False,
                            yaxis=dict(zeroline=True, zerolinecolor=C["border3"],
                                       zerolinewidth=1.5,
                                       tickfont=dict(size=10, color=C["txt3"]),
                                       gridcolor="rgba(36,43,56,.55)"),
                        )
                        fig_sla2.update_layout(**_lm_sla2)
                        st.markdown(
                            f'<div class="eyebrow">SLA — Dias em Relação ao Prazo</div>'
                            f'<div style="font-size:.7rem;color:{C["txt3"]};margin-bottom:6px;">'
                            f'Negativo = antecipado &nbsp;|&nbsp; Positivo = atraso</div>',
                            unsafe_allow_html=True,
                        )
                        st.plotly_chart(fig_sla2, config={"displayModeBar": False}, width="stretch")
                    else:
                        st.markdown(
                            f'<div style="background:{C["bg_card"]};border:1px dashed {C["border2"]};'
                            f'border-radius:8px;padding:20px;color:{C["txt3"]};font-size:.82rem;'
                            f'text-align:center;">SLA disponível após informar prazo nos envios.</div>',
                            unsafe_allow_html=True,
                        )
# ═══════════════════════════════════════════════════════════════════════════
#  TAB 5 — AUDITORIA DE FECHAMENTOS
# ═══════════════════════════════════════════════════════════════════════════
with tab_gov:
    # Header + botão de sincronização
    _ghd1, _ghd2 = st.columns([3, 1])
    with _ghd1:
        st.markdown(
            f'<div style="margin:20px 0 16px;padding-bottom:14px;border-bottom:1px solid {C["border"]};">'
            f'<div class="eyebrow">Auditoria Operacional</div>'
            f'<div style="font-size:1.05rem;font-weight:600;color:{C["txt"]};margin-top:3px;">'
            f'Histórico de Fechamentos do Processo de Ponto</div>'
            f'<div style="font-size:.78rem;color:{C["txt3"]};margin-top:4px;">'
            f'Ciclo por competência: início dia 12, prazo dia 21 do mês seguinte · '
            f'Para gráficos de tendência, use a aba '
            f'<strong style="color:{C["txt2"]};">Tendências</strong></div>'
            f'</div>',
            unsafe_allow_html=True,
        )
    with _ghd2:
        st.markdown("<div style='margin-top:28px;'></div>", unsafe_allow_html=True)
        if st.button("↺ Sincronizar Fechamentos", key="gov_sync_btn", use_container_width=True,
                     help="Recalcula totais e pendências a partir dos envios registrados"):
            with st.spinner("Sincronizando..."):
                try:
                    _sync_r = DB.recalcular_todos_fechamentos()
                    st.cache_data.clear()
                    st.success(f"✓ {_sync_r['processados']} competência(s) sincronizada(s).")
                except Exception as _se:
                    st.error(f"Erro ao sincronizar: {_se}")
            st.rerun()

    _hfp = df_hfp_full.copy() if not df_hfp_full.empty else pd.DataFrame()

    if _hfp.empty:
        st.markdown(
            f'<div style="background:{C["bg_card"]};border:1px dashed {C["border2"]};'
            f'border-radius:10px;padding:40px 24px;text-align:center;margin-top:8px;">'
            f'<div style="font-size:.95rem;font-weight:600;color:{C["txt"]};">Nenhum fechamento registrado</div>'
            f'<div style="font-size:.82rem;color:{C["txt2"]};margin-top:6px;">'
            f'Clique em <strong>↺ Sincronizar Fechamentos</strong> para calcular a partir dos envios existentes.</div>'
            f'</div>',
            unsafe_allow_html=True,
        )
    else:
        # ── KPIs ────────────────────────────────────────────────────────────
        _hfp_conc = (
            _hfp[_hfp["status"] == "Concluído"].copy()
            if "status" in _hfp.columns else pd.DataFrame()
        )
        _gn_total = len(_hfp)
        _gn_conc  = len(_hfp_conc)

        if not _hfp_conc.empty and "dias_para_fechamento" in _hfp_conc.columns:
            _gmed_dias = _hfp_conc["dias_para_fechamento"].dropna()
            _gmed_str = f"{_gmed_dias.mean():.1f}d" if not _gmed_dias.empty else "—"
        else:
            _gmed_str = "—"

        _gn_prazo = 0
        if (not _hfp_conc.empty and
                "data_fechamento" in _hfp_conc.columns and
                "prazo_previsto"  in _hfp_conc.columns):
            for _, _prow in _hfp_conc.iterrows():
                try:
                    _df_v = str(_prow.get("data_fechamento") or "")
                    _dp_v = str(_prow.get("prazo_previsto")  or "")
                    if _df_v and _dp_v and _df_v not in ("nan", "None", "—"):
                        if _df_v[:10] <= _dp_v[:10]:
                            _gn_prazo += 1
                except Exception:
                    pass

        _gult_conc = (
            _hfp_conc["competencia"].max()
            if not _hfp_conc.empty and "competencia" in _hfp_conc.columns
            else None
        )
        _gult_str = _fmt_comp_gov(str(_gult_conc)) if _gult_conc else "—"

        _gk1, _gk2, _gk3, _gk4 = st.columns(4)
        with _gk1:
            st.metric("Competências Fechadas", f"{_gn_conc}/{_gn_total}")
        with _gk2:
            st.metric("Tempo Médio de Fechamento", _gmed_str,
                      help="Média de dias do dia 12 até a conclusão (apenas registros Concluídos)")
        with _gk3:
            st.metric("Fechamentos no Prazo", f"{_gn_prazo}/{_gn_conc}",
                      help="Concluídos até o dia 21 do mês seguinte à competência")
        with _gk4:
            st.metric("Última Concluída", _gult_str)

        st.markdown("---")

        # ── Gráfico: Tempo de Fechamento por Competência ─────────────────
        if not _hfp_conc.empty and "dias_para_fechamento" in _hfp_conc.columns:
            _chart_hfp = (
                _hfp_conc[["competencia", "dias_para_fechamento"]]
                .dropna(subset=["dias_para_fechamento"])
                .sort_values("competencia")
                .copy()
            )
            if not _chart_hfp.empty:
                _sec("Desempenho", "Tempo de Fechamento por Competência")
                _bar_cores_hfp = []
                for _dv in _chart_hfp["dias_para_fechamento"]:
                    try:
                        _dv_n = float(_dv)
                        _bar_cores_hfp.append(
                            C["green"] if _dv_n <= 10 else C["amber"] if _dv_n <= 15 else C["red"]
                        )
                    except Exception:
                        _bar_cores_hfp.append(C["txt3"])
                _chart_labels_hfp = [_fmt_comp_gov(str(x)) for x in _chart_hfp["competencia"]]
                _fig_dias = go.Figure()
                _fig_dias.add_trace(go.Bar(
                    x=_chart_labels_hfp,
                    y=_chart_hfp["dias_para_fechamento"].tolist(),
                    marker_color=_bar_cores_hfp,
                    marker_line_width=0,
                    hovertemplate="%{x}: <b>%{y}d</b><extra></extra>",
                    name="Dias",
                ))
                _fig_dias.add_hline(
                    y=10,
                    line_dash="dot",
                    line_color=C["green"],
                    line_width=1.5,
                    annotation_text="Meta 10d",
                    annotation_position="top right",
                    annotation_font_color=C["green"],
                    annotation_font_size=10,
                )
                _fig_dias.update_layout(**_chart(260), yaxis_title="Dias")
                st.plotly_chart(_fig_dias, config={"displayModeBar": False}, width="stretch")

        st.markdown("---")

        # ── Tabela histórica de fechamentos ──────────────────────────────
        _sec("Histórico", "Registros por Competência")
        # ── Tabela histórica de fechamentos ──────────────────────────────
        _ghd_cols = ["Competência", "Início", "Conclusão", "Dias", "Diverg.", "Faltas",
                     "Filiais", "Pendências", "Responsável", "Status"]
        _ghd_html = "".join(
            f'<th style="padding:10px 14px;text-align:left;font-size:.7rem;font-weight:600;'
            f'color:{C["txt3"]};letter-spacing:.04em;text-transform:uppercase;white-space:nowrap;">{_h}</th>'
            for _h in _ghd_cols
        )
        _ghrows = ""
        for _gi, (_, _gr) in enumerate(_hfp.iterrows()):
            _gbbg = C["bg_card"] if _gi % 2 == 0 else C["bg_row"]
            _gcomp   = _fmt_comp_gov(str(_gr.get("competencia", "—")))
            _ginicio = str(_gr.get("data_inicio_tratamento") or "—")[:10]
            _gfech   = str(_gr.get("data_fechamento") or "—")[:10]
            _gdias   = _gr.get("dias_para_fechamento")
            try:
                _gdias_s = str(int(float(_gdias))) + "d" if _gdias not in (None, "", "None", "nan") else "—"
            except Exception:
                _gdias_s = "—"
            _gtdiv = int(float(_gr.get("total_divergencias") or 0))
            _gtfal = int(float(_gr.get("total_faltas") or 0))
            _gtfil = int(float(_gr.get("total_filiais") or 0))
            _gpend = int(float(_gr.get("pendencias_remanescentes") or 0))
            _gresp = str(_gr.get("responsavel") or "—")
            _gst   = str(_gr.get("status") or "Aberto")
            _gst_cor = (C["green"] if _gst == "Concluído"
                        else C["amber"] if _gst == "Em Tratamento"
                        else C["txt3"])
            _gst_html = (
                f'<span style="display:inline-flex;align-items:center;gap:5px;'
                f'background:{_gst_cor}1a;border:1px solid {_gst_cor}40;border-radius:4px;'
                f'padding:2px 8px;font-size:.7rem;color:{_gst_cor};font-weight:500;">'
                f'<span style="width:6px;height:6px;border-radius:50%;background:{_gst_cor};"></span>'
                f'{_gst}</span>'
            )
            _gpend_cor = C["red"] if _gpend > 0 else C["green"]
            _ghrows += (
                f'<tr style="background:{_gbbg};">'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.82rem;color:{C["txt2"]};">{_gcomp}</span></td>'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.78rem;color:{C["txt3"]};">{_ginicio}</span></td>'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.78rem;color:{C["txt3"]};">{_gfech}</span></td>'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.84rem;color:{C["txt"]};font-weight:600;">{_gdias_s}</span></td>'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="font-family:\'IBM Plex Mono\',monospace;color:{C["txt"]};">{_gtdiv:,}</span></td>'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="font-family:\'IBM Plex Mono\',monospace;color:{C["txt"]};">{_gtfal:,}</span></td>'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="font-family:\'IBM Plex Mono\',monospace;color:{C["txt"]};">{_gtfil}</span></td>'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="font-family:\'IBM Plex Mono\',monospace;color:{_gpend_cor};font-weight:600;">{_gpend}</span></td>'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">'
                f'<span style="color:{C["txt"]};font-size:.84rem;">{_gresp}</span></td>'
                f'<td style="padding:10px 14px;border-bottom:1px solid {C["border"]};">{_gst_html}</td>'
                f'</tr>'
            )
        if not _ghrows:
            _ghrows = (
                f'<tr><td colspan="10" style="padding:40px;text-align:center;'
                f'color:{C["txt3"]};">Nenhum registro.</td></tr>'
            )
        st.markdown(
            f'<div class="tw"><table class="tm">'
            f'<thead><tr style="background:{C["bg_card2"]};">{_ghd_html}</tr></thead>'
            f'<tbody>{_ghrows}</tbody></table></div>',
            unsafe_allow_html=True,
        )

        # ── Export CSV ────────────────────────────────────────────────────
        _gexp_map = {
            "competencia":              "Competência",
            "data_inicio_tratamento":   "Início",
            "data_fechamento":          "Conclusão",
            "dias_para_fechamento":     "Dias",
            "prazo_previsto":           "Prazo Previsto",
            "total_divergencias":       "Divergências",
            "total_faltas":             "Faltas",
            "total_filiais":            "Filiais",
            "pendencias_remanescentes": "Pendências",
            "responsavel":              "Responsável",
            "status":                   "Status",
            "observacoes":              "Observações",
        }
        _gexp_df = _hfp[[c for c in _gexp_map if c in _hfp.columns]].copy()
        _gexp_df.rename(columns={k: v for k, v in _gexp_map.items() if k in _gexp_df.columns}, inplace=True)
        _gcsv = _gexp_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
        _ge1, _ge2 = st.columns([3, 1])
        with _ge2:
            st.download_button(
                "↓  Exportar CSV",
                _gcsv,
                f"fechamentos_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                "text/csv",
                use_container_width=True,
            )

        st.markdown("---")

        # ── Formulário: Registrar / Atualizar Fechamento ─────────────────
        _sec("Registro Manual", "Registrar ou Atualizar Fechamento")
        _comps_disp = sorted(_hfp["competencia"].dropna().unique(), reverse=True)
        with st.form("form_fechamento_ponto", clear_on_submit=True):
            _fc1, _fc2 = st.columns(2)
            with _fc1:
                _fcomp = st.selectbox(
                    "Competência *",
                    options=_comps_disp,
                    index=0,
                    key="form_fech_comp",
                )
                _fstatus = st.selectbox(
                    "Status",
                    options=["Aberto", "Em Tratamento", "Concluído"],
                    index=0,
                    key="form_fech_status",
                )
            with _fc2:
                _fresp = st.text_input(
                    "Responsável",
                    placeholder="Nome do responsável pelo fechamento",
                    key="form_fech_resp",
                )
                _fdata = st.date_input(
                    "Data de Conclusão",
                    value=None,
                    key="form_fech_data",
                    help="Deixe vazio se o fechamento ainda não foi concluído",
                )
            _fobs = st.text_area(
                "Observações",
                placeholder="Pendências, intercorrências ou notas relevantes...",
                height=80,
                key="form_fech_obs",
            )
            _fsubmit = st.form_submit_button(
                "Salvar Fechamento", use_container_width=True, type="primary"
            )

        if _fsubmit and _comps_disp:
            try:
                _fdados = DB.calcular_fechamento_competencia(_fcomp)
                _fdados["responsavel"]   = _fresp or None
                _fdados["status"]        = _fstatus
                _fdados["observacoes"]   = _fobs or None
                if _fdata:
                    _fdados["data_fechamento"] = str(_fdata)
                DB.salvar_historico_fechamento(_fdados, apenas_sync=False)
                st.cache_data.clear()
                st.success(f"✓ Fechamento de {_fmt_comp_gov(_fcomp)} registrado com status '{_fstatus}'.")
                st.rerun()
            except Exception as _fe:
                st.error(f"Erro ao salvar: {_fe}")


# ═══════════════════════════════════════════════════════════════════════════
#  TAB 6 — IMPORTAR RETORNOS EXCEL
# ═══════════════════════════════════════════════════════════════════════════
with tab_imp:
    _sec("Automação", "Importar Retornos via Excel")

    if not _IMPORT_OK:
        st.error(
            f"Módulo de importação não disponível: {_IMPORT_ERR}\n\n"
            "Verifique se `Scripts/importar_retornos_excel.py` existe e se "
            "openpyxl está instalado (`pip install openpyxl`)."
        )
    else:
        # ── Guia de uso ───────────────────────────────────────────────────
        st.markdown(
            f'<div style="background:{C["bg_card"]};border:1px solid {C["border"]};'
            f'border-radius:8px;padding:16px 20px;margin-bottom:20px;">'
            f'<div style="font-size:.72rem;font-weight:600;color:{C["txt3"]};'
            f'letter-spacing:.04em;margin-bottom:10px;">COMO FUNCIONA</div>'
            f'<div style="font-size:.84rem;color:{C["txt"]};line-height:1.6;">'
            f'Abra o Relatório de Faltas GERAL no Excel e <strong>pinte de qualquer cor</strong> '
            f'as linhas dos colaboradores cujas filiais já responderam e foram ajustadas. '
            f'Filiais com ao menos uma linha colorida serão marcadas como '
            f'<span style="color:{C["blue"]};font-weight:600;">Respondido</span> no banco. '
            f'Filiais sem nenhuma linha colorida não são alteradas.</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

        # ── Instruções ────────────────────────────────────────────────────
        with st.expander("Como usar — passo a passo", expanded=False):
            st.markdown("""
1. Abra o arquivo Excel (ex: `Relatorio_de_Faltas_GERAL.xltx`).
2. Para cada filial que respondeu, **pinte de qualquer cor** as linhas dos colaboradores dela.
3. Salve o arquivo como **.xlsx** ou **.xltx**.
4. Selecione o arquivo abaixo (upload ou caminho).
5. Informe o **mês de referência** (ex: 2026-06) e clique em **Processar**.
6. Revise o preview e clique em **Aplicar** para atualizar o dashboard.

> **Dica para o Relatório de Faltas GERAL:** use "Linha cabeçalho = 2" (duas linhas de cabeçalho).
""")

        st.markdown("---")

        # ── Opções de leitura ─────────────────────────────────────────────
        col_lh, col_mes_col, col_tipo = st.columns([1, 2, 2])

        with col_lh:
            linha_header_imp = st.number_input(
                "Linha cabeçalho", min_value=1, max_value=5, value=2,
                key="imp_lh",
                help="Use 2 para o Relatório de Faltas GERAL (tem 2 linhas de cabeçalho).",
            )

        with col_mes_col:
            mes_override_imp = st.text_input(
                "Mês de referência (YYYY-MM)",
                key="imp_mes",
                placeholder="Ex: 2026-06",
                help="Obrigatório quando o arquivo não tem coluna de mês.",
            )

        with col_tipo:
            tipo_opcao = st.selectbox(
                "Tipo de registro",
                ["Faltas", "Divergências"],
                key="imp_tipo",
            )
            tipo_map = {"Faltas": "faltas", "Divergências": "divergencias"}

        st.markdown("---")

        # ── Modo de entrada ───────────────────────────────────────────────
        metodo_entrada = st.radio(
            "Como deseja informar o arquivo?",
            ["📤  Upload", "📁  Caminho no computador"],
            horizontal=True,
            key="imp_metodo",
        )

        # ── Fonte do arquivo ──────────────────────────────────────────────
        fonte_bytes: bytes | None = None
        fonte_path:  str   | None = None
        fonte_nome:  str          = ""

        if metodo_entrada == "📤  Upload":
            arquivo_up = st.file_uploader(
                "Arquivo Excel (.xlsx / .xltx)",
                type=["xlsx", "xltx"],
                key="imp_upload",
            )
            if arquivo_up is not None:
                fonte_bytes = arquivo_up.read()
                fonte_nome  = arquivo_up.name

        else:  # Caminho no computador
            col_path, col_btn = st.columns([5, 1])
            with col_path:
                _val_atual = st.session_state.get("imp_caminho_manual", "")
                caminho_digitado = st.text_input(
                    "Caminho completo do arquivo",
                    value=_val_atual,
                    placeholder=r"Ex: C:\DP\Relatórios\Relatorio_de_Faltas_GERAL.xltx",
                    key="imp_caminho_txt",
                )
            with col_btn:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("Procurar...", key="imp_browse", use_container_width=True):
                    try:
                        import tkinter as _tk
                        from tkinter import filedialog as _fd
                        _root = _tk.Tk()
                        _root.withdraw()
                        _root.wm_attributes("-topmost", 1)
                        _p = _fd.askopenfilename(
                            title="Selecionar arquivo Excel",
                            filetypes=[
                                ("Excel", "*.xlsx *.xltx *.xls"),
                                ("Todos os arquivos", "*.*"),
                            ],
                        )
                        _root.destroy()
                        if _p:
                            st.session_state["imp_caminho_manual"] = _p
                            st.rerun()
                    except Exception as _etk:
                        st.warning(
                            f"Seletor de arquivo não disponível neste ambiente: {_etk}\n\n"
                            "Digite o caminho completo manualmente no campo acima."
                        )

            caminho_final = (st.session_state.get("imp_caminho_manual") or caminho_digitado or "").strip().strip('"').strip("'")
            if caminho_final:
                if os.path.isfile(caminho_final):
                    fonte_path = caminho_final
                    fonte_nome = os.path.basename(caminho_final)
                    st.markdown(
                        f'<div style="background:{C["bg_card"]};border:1px solid {C["green"]}40;'
                        f'border-radius:6px;padding:8px 14px;margin-top:8px;display:flex;align-items:center;gap:10px;">'
                        f'<span style="color:{C["green2"]};font-size:.9rem;">✓</span>'
                        f'<span style="font-size:.82rem;color:{C["txt"]};">'
                        f'<strong>{fonte_nome}</strong></span>'
                        f'<span style="font-size:.72rem;color:{C["txt3"]};margin-left:4px;">'
                        f'({round(os.path.getsize(caminho_final)/1024, 1)} KB)</span>'
                        f'</div>',
                        unsafe_allow_html=True,
                    )
                else:
                    st.error(f"Arquivo não encontrado: `{caminho_final}`")

        # ── Processamento ─────────────────────────────────────────────────
        tem_fonte = (fonte_bytes is not None) or (fonte_path is not None)

        if tem_fonte:
            import hashlib as _hl
            if fonte_bytes is not None:
                _hsh = _hl.md5(fonte_bytes[:4096]).hexdigest()[:10]
            else:
                _hsh = _hl.md5((str(os.path.getmtime(fonte_path)) + fonte_path).encode()).hexdigest()[:10]
            cache_key = f"{fonte_nome}_{_hsh}_{tipo_opcao}_{linha_header_imp}_{mes_override_imp}"

            if st.session_state.get("_imp_cache_key") != cache_key:
                with st.spinner("Lendo cores do Excel..."):
                    try:
                        fonte_proc = fonte_bytes if fonte_bytes is not None else fonte_path
                        retornos_lidos = ler_retornos_excel(
                            fonte_proc,
                            tipo_envio=tipo_map[tipo_opcao],
                            linha_header=int(linha_header_imp),
                            mes_override=mes_override_imp.strip() or None,
                        )
                        st.session_state["_imp_retornos"]  = retornos_lidos
                        st.session_state["_imp_cache_key"] = cache_key
                        st.session_state["_imp_aplicado"]  = False
                    except Exception as _ex:
                        st.error(f"Erro ao ler o arquivo: {_ex}")
                        st.session_state["_imp_retornos"]  = []
                        st.session_state["_imp_cache_key"] = cache_key

            retornos_lidos = st.session_state.get("_imp_retornos", [])
            com_retorno = [r for r in retornos_lidos if     r["respondeu"]]
            sem_retorno = [r for r in retornos_lidos if not r["respondeu"]]

            st.markdown("---")
            _sec("Preview", f"Resultado — {fonte_nome}")

            if not retornos_lidos:
                st.warning(
                    "Nenhuma filial encontrada no arquivo.\n\n"
                    "Verifique:\n"
                    "• O arquivo está em formato **.xlsx** ou **.xltx** (não .csv)\n"
                    "• A coluna de filial existe (ex: 'Filial')\n"
                    "• O número de linhas de cabeçalho está correto"
                )
            else:
                # KPIs
                pv1, pv2, pv3 = st.columns(3)
                with pv1: st.metric("Total de filiais", len(retornos_lidos))
                with pv2: st.metric("Com retorno — serão atualizadas", len(com_retorno))
                with pv3: st.metric("Sem retorno — não serão alteradas", len(sem_retorno))

                # Tabela com retorno
                if com_retorno:
                    st.markdown(
                        f'<div style="font-size:.8rem;font-weight:600;color:{C["green2"]};'
                        f'margin:16px 0 8px;">Filiais COM retorno — serão marcadas como Respondido</div>',
                        unsafe_allow_html=True,
                    )
                    rows_com = ""
                    for r in com_retorno:
                        pct = int(r["linhas_coloridas"] / max(r["linhas_total"], 1) * 100)
                        rows_com += (
                            f'<tr>'
                            f'<td style="padding:8px 16px;border-bottom:1px solid {C["border"]};'
                            f'font-weight:600;color:{C["txt"]};">{r["sigla"]}</td>'
                            f'<td style="padding:8px 16px;border-bottom:1px solid {C["border"]};'
                            f'font-family:\'IBM Plex Mono\',monospace;color:{C["txt2"]};">{r["mes"]}</td>'
                            f'<td style="padding:8px 16px;border-bottom:1px solid {C["border"]};'
                            f'font-family:\'IBM Plex Mono\',monospace;color:{C["green2"]};">'
                            f'{r["linhas_coloridas"]}/{r["linhas_total"]} colaboradores</td>'
                            f'<td style="padding:8px 16px;border-bottom:1px solid {C["border"]};">'
                            f'<div style="height:6px;width:100%;background:{C["border"]};border-radius:3px;overflow:hidden;">'
                            f'<div style="height:100%;width:{max(4,pct)}%;background:{C["green"]};border-radius:3px;opacity:.85;"></div>'
                            f'</div></td>'
                            f'<td style="padding:8px 16px;border-bottom:1px solid {C["border"]};'
                            f'color:{C["txt3"]};font-size:.78rem;">{r["tipo"]}</td>'
                            f'</tr>'
                        )
                    st.markdown(
                        f'<div style="border:1px solid {C["green"]}40;border-radius:8px;'
                        f'overflow:hidden;max-height:320px;overflow-y:auto;margin-bottom:12px;">'
                        f'<table style="width:100%;border-collapse:collapse;font-family:Inter,sans-serif;font-size:.82rem;">'
                        f'<thead><tr style="background:{C["bg_card2"]};position:sticky;top:0;z-index:2;">'
                        f'<th style="padding:9px 16px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Filial</th>'
                        f'<th style="padding:9px 16px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Mês</th>'
                        f'<th style="padding:9px 16px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Colaboradores</th>'
                        f'<th style="padding:9px 16px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;min-width:120px;">Cobertura</th>'
                        f'<th style="padding:9px 16px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Tipo</th>'
                        f'</tr></thead>'
                        f'<tbody style="background:{C["bg_card"]};">{rows_com}</tbody>'
                        f'</table></div>',
                        unsafe_allow_html=True,
                    )

                # Tabela sem retorno (colapsada)
                if sem_retorno:
                    with st.expander(f"Filiais SEM retorno — {len(sem_retorno)} filial(is) não serão alteradas", expanded=False):
                        rows_sem = ""
                        for r in sem_retorno:
                            rows_sem += (
                                f'<tr>'
                                f'<td style="padding:7px 14px;border-bottom:1px solid {C["border"]};'
                                f'color:{C["txt3"]};font-weight:600;">{r["sigla"]}</td>'
                                f'<td style="padding:7px 14px;border-bottom:1px solid {C["border"]};'
                                f'font-family:\'IBM Plex Mono\',monospace;color:{C["txt3"]};">{r["mes"]}</td>'
                                f'<td style="padding:7px 14px;border-bottom:1px solid {C["border"]};'
                                f'color:{C["txt4"]};">0/{r["linhas_total"]} coloridos</td>'
                                f'</tr>'
                            )
                        st.markdown(
                            f'<div style="border:1px solid {C["border"]};border-radius:8px;overflow:hidden;">'
                            f'<table style="width:100%;border-collapse:collapse;font-family:Inter,sans-serif;font-size:.8rem;">'
                            f'<thead><tr style="background:{C["bg_card2"]};">'
                            f'<th style="padding:8px 14px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Filial</th>'
                            f'<th style="padding:8px 14px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Mês</th>'
                            f'<th style="padding:8px 14px;text-align:left;color:{C["txt3"]};font-size:.7rem;font-weight:600;">Situação</th>'
                            f'</tr></thead>'
                            f'<tbody style="background:{C["bg_card"]};">{rows_sem}</tbody>'
                            f'</table></div>',
                            unsafe_allow_html=True,
                        )

                # ── Botão de aplicar ──────────────────────────────────────
                st.markdown("---")
                aplicado = st.session_state.get("_imp_aplicado", False)

                if aplicado:
                    res = st.session_state.get("_imp_resultado", {})
                    st.success(
                        f"✓ {res.get('atualizados', 0)} filial(is) marcada(s) como Respondido."
                    )
                    if res.get("ignorados"):
                        st.info(f"{res['ignorados']} filial(is) não encontrada(s) no banco (sem envio prévio para esse mês).")
                    if res.get("erros"):
                        for e in res["erros"]:
                            st.error(f"Erro: {e}")
                    if st.button("Importar outro arquivo", key="imp_reset"):
                        for k in ("_imp_retornos", "_imp_cache_key", "_imp_aplicado", "_imp_resultado"):
                            st.session_state.pop(k, None)
                        st.rerun()
                elif com_retorno:
                    ba1, ba2, _ = st.columns([2, 2, 4])
                    with ba1:
                        if st.button(
                            f"Aplicar — marcar {len(com_retorno)} filial(is) como Respondido",
                            type="primary",
                            use_container_width=True,
                            key="imp_aplicar",
                        ):
                            with st.spinner("Atualizando banco de dados..."):
                                resultado = aplicar_retornos(com_retorno)
                            st.session_state["_imp_resultado"] = resultado
                            st.session_state["_imp_aplicado"]  = True
                            st.cache_data.clear()
                            st.rerun()
                    with ba2:
                        if st.button("Cancelar", use_container_width=True, key="imp_cancelar"):
                            for k in ("_imp_retornos", "_imp_cache_key", "_imp_aplicado", "_imp_resultado"):
                                st.session_state.pop(k, None)
                            st.rerun()
                else:
                    st.info("Nenhuma filial com colaboradores coloridos. Pinte as linhas no Excel e reprocesse.")


# ── Rodapé ────────────────────────────────────────────────────────────────────
st.markdown(
    f'<div style="text-align:center;padding:28px 0 12px;border-top:1px solid {C["border"]};margin-top:24px;">'
    f'<span style="font-size:.72rem;color:{C["txt3"]};">'
    f'Castrillon Autopeças · Dashboard BI · Gestão de DP'
    f'</span></div>', unsafe_allow_html=True,
)
