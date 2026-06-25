"""
dashboard_demo_bi.py
────────────────────────────────────────────────────────────────────────────
Dashboard BI — dados reais do banco SQLite (gestao_ponto.db).
Paleta enterprise slate/navy — clean, sem neon, sem gradientes saturados.

Execute:
    python -m streamlit run Dashboards/dashboard_demo_bi.py --server.port 8503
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

# ── Localiza Utils/ a partir de Dashboards/ ─────────────────────────────────
_DASH_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR  = os.path.dirname(_DASH_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))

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


def _salvar_status_div(sigla: str, mes: str, status: str, respondeu: bool,
                        ajustado: bool = False, data_resp: str | None = None):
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
df_div_full = _load_div()
df_fal_full = _load_fal()

# ═══════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ═══════════════════════════════════════════════════════════════════════════
with st.sidebar:
    # Logo sidebar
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

    st.markdown(
        f'<div style="font-size:.68rem;color:{C["txt3"]};font-weight:600;'
        f'letter-spacing:.04em;text-transform:uppercase;margin:4px 0 10px;">Filtros — Divergências</div>',
        unsafe_allow_html=True,
    )

    if not df_div_full.empty:
        periodos_div = sorted(df_div_full["semana"].dropna().unique(), reverse=True)
        periodos_sel = st.multiselect("Período (Semana ISO)", periodos_div,
                                      default=periodos_div[:1] if periodos_div else [], key="per_div")
        siglas_div   = sorted(df_div_full["sigla"].dropna().unique())
        siglas_sel   = st.multiselect("Filial", siglas_div, default=[], key="sig_div")
        status_div   = sorted(df_div_full["status_final"].dropna().unique()) if "status_final" in df_div_full.columns else []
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
# TABS
# ═══════════════════════════════════════════════════════════════════════════
tab_div, tab_fal, tab_exec = st.tabs([
    "📅  Divergências Semanais",
    "🔴  Faltas",
    "📈  Visão Executiva",
])

CORES_TIPOS = [C["blue"], C["teal"], C["amber"], C["violet"], C["red"]]

# ═══════════════════════════════════════════════════════════════════════════
#  TAB 1 — DIVERGÊNCIAS
# ═══════════════════════════════════════════════════════════════════════════
with tab_div:
    if df_div_full.empty:
        _empty("Nenhum envio de divergências registrado. Faça um envio semanal primeiro.")
        st.stop()

    # Aplica filtros
    df = df_div_full.copy()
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
                st.plotly_chart(fig, config={"displayModeBar": False}, use_container_width=True)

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
                st.plotly_chart(fig2, config={"displayModeBar": False}, use_container_width=True)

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
                st.plotly_chart(fig3, config={"displayModeBar": False}, use_container_width=True)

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
            st.plotly_chart(fig4, config={"displayModeBar": False}, use_container_width=True)

        # ── Ranking top 10 ────────────────────────────────────────────────
        st.markdown("---")
        _sec("Ranking", "Filiais com Mais Divergências (histórico)")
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
            # Tabela compacta com scroll — evita lista longa de cards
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
        df_tab["respondeu"] = df_tab.get("respondeu", False).map({True: "✓", False: "—", 1: "✓", 0: "—"})
        df_tab["ajustado"]  = df_tab.get("ajustado",  False).map({True: "✓", False: "—", 1: "✓", 0: "—"})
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
            pend_sig = (df[df["status_final"].isin(["Aguardando Resposta", "Aguardando Ajuste"])]["sigla"]
                        .unique().tolist()) if "status_final" in df.columns else []
            if not pend_sig:
                st.success("Nenhuma filial pendente.")
            else:
                cs1, cs2, cs3 = st.columns([2, 2, 1])
                with cs1: fil_up = st.selectbox("Filial", sorted(pend_sig), key="up_d_fil")
                with cs2: sta_up = st.selectbox("Novo Status",
                    ["Aguardando Resposta", "Aguardando Ajuste", "Respondido", "Concluído"], key="up_d_sta")
                with cs3:
                    st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                    if st.button("Salvar", type="primary", use_container_width=True, key="up_d_btn"):
                        row_up = df[df["sigla"] == fil_up].iloc[-1]
                        mes_up = row_up.get("mes_referencia") or row_up.get("mes") or ""
                        resp   = sta_up in ("Respondido", "Concluído")
                        ajust  = sta_up == "Concluído"
                        data_r = datetime.now().strftime("%Y-%m-%d %H:%M") if resp else None
                        _salvar_status_div(fil_up, mes_up, sta_up, resp, ajust, data_r)
                        st.cache_data.clear()
                        st.success(f"{fil_up} → {sta_up}")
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
        fc1, fc2 = st.columns(2)
        with fc1:
            per_fal = sorted(df_fal_full["semana"].dropna().unique(), reverse=True)
            per_sel = st.multiselect("Período", per_fal,
                                     default=per_fal[:1] if per_fal else [], key="fal_per")
        with fc2:
            sig_fal = sorted(df_fal_full["sigla"].dropna().unique())
            sig_sel = st.multiselect("Filial", sig_fal, default=[], key="fal_sig")

        df_fal = df_fal_full.copy()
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
                    st.plotly_chart(fig_ev, config={"displayModeBar": False}, use_container_width=True)
                else:
                    st.info("Mínimo 2 períodos para exibir evolução.")

            # ── Ranking faltas ────────────────────────────────────────────
            st.markdown("---")
            _sec("Ranking", "Filiais com Mais Faltas (histórico)")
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
                mes_ret = (per_sel[0] if per_sel else
                           df_fal["mes"].iloc[0] if not df_fal.empty and "mes" in df_fal.columns else "")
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

    st.markdown(
        f'<div style="display:flex;align-items:flex-end;justify-content:space-between;'
        f'margin:20px 0 16px;padding-bottom:14px;border-bottom:1px solid {C["border"]};">'
        f'<div><div class="eyebrow">Gestão</div>'
        f'<div style="font-size:1.05rem;font-weight:600;color:{C["txt"]};margin-top:3px;">Desempenho Operacional — Consolidado Geral</div>'
        f'</div>'
        f'<div style="background:{C["bg_card"]};border:1px solid {C["border2"]};border-radius:6px;'
        f'padding:6px 12px;display:inline-flex;align-items:center;gap:10px;">'
        f'<span style="font-size:.7rem;color:{C["txt3"]};">Referência</span>'
        f'<span style="font-family:\'IBM Plex Mono\',monospace;font-size:.78rem;color:{C["txt"]};'
        f'font-weight:500;">{datetime.now().strftime("%d/%m/%Y")}</span></div></div>',
        unsafe_allow_html=True,
    )

    if df_div_full.empty and df_fal_full.empty:
        _empty("Nenhum dado disponível ainda.")
    else:
        # ── KPIs executivos ───────────────────────────────────────────────
        tot_e_div  = len(df_div_full)
        tot_e_fal  = len(df_fal_full)
        tot_oc_div = int(df_div_full["qtd_divergencias"].sum()) if not df_div_full.empty else 0
        tot_oc_fal = int(df_fal_full["total_faltas"].sum())     if not df_fal_full.empty else 0
        taxa_g     = 0
        if not df_div_full.empty and "respondeu" in df_div_full.columns and tot_e_div:
            taxa_g = round(float(df_div_full["respondeu"].sum()) / tot_e_div * 100, 1)
        concl_g    = 0
        if not df_div_full.empty and "status_final" in df_div_full.columns:
            concl_g = int((df_div_full["status_final"] == "Concluído").sum())

        k1, k2, k3, k4 = st.columns(4)
        with k1: st.metric("Envios de Divergências", tot_e_div,
                            delta=f"{tot_oc_div:,} ocorrências".replace(",", "."))
        with k2: st.metric("Envios de Faltas", tot_e_fal,
                            delta=f"{tot_oc_fal:,} faltas".replace(",", "."))
        with k3: st.metric("Taxa de Resposta", f"{taxa_g}%",
                            delta="divergências — todas as filiais")
        with k4: st.metric("Concluídos", concl_g,
                            delta="ciclo completo de tratativa")

        st.markdown("---")

        # ── Evolução mensal (resumo_mensal) ───────────────────────────────
        if not df_res.empty and "tipo" in df_res.columns:
            _sec("Tendência", "Evolução Mensal de Ocorrências")
            div_men = df_res[df_res["tipo"] == "divergencias"].sort_values("mes_referencia")
            fal_men = df_res[df_res["tipo"] == "faltas"].sort_values("mes_referencia")

            col_e1, col_e2 = st.columns(2, gap="large")

            with col_e1:
                if not div_men.empty:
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
                        marker=dict(size=6, color=C["green"], symbol="circle"),
                        yaxis="y2",
                        hovertemplate="<b>%{x}</b><br>%{y:.1f}% das filiais concluídas<extra></extra>",
                    ))
                    lm1 = _chart(300)
                    lm1.update(showlegend=True,
                               legend=dict(orientation="h", y=1.1, font=dict(size=10, color=C["txt2"]),
                                           bgcolor="rgba(0,0,0,0)"),
                               yaxis2=dict(overlaying="y", side="right", range=[0, 110],
                                           showgrid=False, zeroline=False,
                                           linecolor="rgba(0,0,0,0)",
                                           ticksuffix="%",
                                           tickfont=dict(size=10, color=C["green"])))
                    fig_dm.update_layout(**lm1)
                    st.markdown(f'<div class="eyebrow">Divergências por Mês</div>', unsafe_allow_html=True)
                    st.plotly_chart(fig_dm, config={"displayModeBar": False}, use_container_width=True)

            with col_e2:
                if not fal_men.empty:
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
                    st.plotly_chart(fig_fm, config={"displayModeBar": False}, use_container_width=True)

            # ── Tabela resumo mensal ──────────────────────────────────────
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
                _rbg  = C["bg_card"] if _ri % 2 == 0 else C["bg_row"]
                _rtot_raw = _rrow.get("total_filiais", 0)
                _rtot = 0 if (_rtot_raw is None or pd.isna(_rtot_raw)) else int(_rtot_raw)
                _cells_r = []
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
                        _pc = C["amber"] if _pv > 0 else C["txt3"]
                        _cells_r.append(
                            f'<span style="font-family:\'IBM Plex Mono\',monospace;'
                            f'color:{_pc};font-weight:500;">{_pv}</span>'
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

        # ── Status global + top filiais ───────────────────────────────────
        if not df_div_full.empty and "status_final" in df_div_full.columns:
            st.markdown("---")
            _sec("Distribuição Global", "Status Geral — Divergências (todos os períodos)")
            col_s1, col_s2 = st.columns([1.5, 3], gap="large")

            with col_s1:
                sc_all = df_div_full["status_final"].value_counts().reset_index()
                sc_all.columns = ["status", "qtd"]
                fig_sg = go.Figure(go.Pie(
                    labels=sc_all["status"], values=sc_all["qtd"], hole=0.58,
                    marker=dict(colors=[_cor_status(s) for s in sc_all["status"]],
                                line=dict(color=C["bg_page"], width=2)),
                    textfont=dict(size=11, color="#fff"),
                    hovertemplate="<b>%{label}</b><br>%{value} (%{percent})<extra></extra>",
                ))
                n_all = sc_all["qtd"].sum()
                fig_sg.add_annotation(text=f"<b>{n_all}</b>", x=.5, y=.56, showarrow=False,
                                      font=dict(size=24, color=C["txt"], family="IBM Plex Mono"))
                fig_sg.add_annotation(text="total", x=.5, y=.42, showarrow=False,
                                      font=dict(size=10, color=C["txt3"], family="Inter"))
                lsg = _chart(280); lsg.pop("xaxis", None); lsg.pop("yaxis", None)
                lsg.update(showlegend=True,
                           legend=dict(font=dict(size=10, color=C["txt2"]), bgcolor="rgba(0,0,0,0)"),
                           margin=dict(l=0, r=0, t=10, b=10))
                fig_sg.update_layout(**lsg)
                st.plotly_chart(fig_sg, config={"displayModeBar": False}, use_container_width=True)

            with col_s2:
                _sec("Ranking Acumulado", "Top 15 Filiais — Total de Divergências (histórico)")
                df_top_g = (
                    df_div_full.groupby("sigla", as_index=False)["qtd_divergencias"].sum()
                    .nlargest(15, "qtd_divergencias")
                )
                if not df_top_g.empty:
                    max_g = float(df_top_g["qtd_divergencias"].max())
                    for i, row in enumerate(df_top_g.itertuples(index=False)):
                        _ranking_row(i, row.sigla, int(float(row.qtd_divergencias)), int(max_g))

# ── Rodapé ────────────────────────────────────────────────────────────────────
st.markdown(
    f'<div style="text-align:center;padding:28px 0 12px;border-top:1px solid {C["border"]};margin-top:24px;">'
    f'<span style="font-size:.72rem;color:{C["txt3"]};">'
    f'Castrillon Autopeças · Dashboard BI · Gestão de DP'
    f'</span></div>', unsafe_allow_html=True,
)
