# -*- coding: utf-8 -*-
"""
Frappés POS · sistema de ventas, inventario y contabilidad básica.
Ejecutar:  streamlit run frapes.py
"""
import base64
import calendar
import html as _html
import os
import random
import re
import time
import uuid
from datetime import date, datetime, timedelta
from urllib.parse import quote

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components

import db
from db import (CATEGORIAS, CATEGORIAS_GASTO, T_AUD, T_CAJA, T_DET, T_GAS, T_INS, T_MINS, T_MOV, T_PROD, T_REC, T_SUC, T_TRASP,
                T_VENTAS, NegocioError, ahora)
from reporte_excel import generar_excel

st.set_page_config(page_title="Frappés POS", page_icon="🥤", layout="wide",
                   initial_sidebar_state="expanded")


def secreto(nombre, defecto=None):
    try:
        return st.secrets[nombre]
    except Exception:
        return os.environ.get(nombre, defecto)


NEGOCIO = secreto("NEGOCIO", "Frappés POS")

# =====================================================================
# ESTILO
# =====================================================================
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;700&family=Fraunces:opsz,wght@9..144,600;9..144,800&display=swap');
:root{
  --bg:#17110e; --panel:#241a15; --panel2:#2e2119; --linea:#3d2d23;
  --texto:#f4ebe0; --suave:#b8a898;
  --matcha:#a6d15a; --caramelo:#e0a458; --frutilla:#e0567f; --hielo:#7fd1c7;
}
html, body, [class*="css"], .stApp { font-family:'DM Sans', sans-serif; }
h1, h2, h3, .marca, .k-v { font-family:'Fraunces', serif !important; letter-spacing:-.01em; }
.block-container { padding-top: 2.2rem; max-width: 1500px; }
section[data-testid="stSidebar"] { background: var(--panel); border-right:1px solid var(--linea); }

/* ---- marca y encabezados */
.marca { font-size:1.65rem; font-weight:800; color:var(--texto); margin:.2rem 0 .1rem; }
.marca span { color:var(--matcha); }
.pagehead h1 { font-size:2.3rem; margin:0; line-height:1.1; font-weight:800; }
.pagehead p  { color:var(--suave); margin:.25rem 0 .7rem; }
.hilo { display:block; height:3px; width:96px; border-radius:3px;
  background:linear-gradient(90deg,var(--matcha),var(--caramelo),var(--frutilla),var(--matcha));
  background-size:300% 100%; animation:corre 6s linear infinite; margin-bottom:1.1rem; }
@keyframes corre { to { background-position:300% 0; } }

/* ---- KPIs: la entrada escalonada es el único movimiento "de carga" */
.kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(190px,1fr)); gap:14px; margin:.2rem 0 1.3rem; }
.kpi { background:var(--panel); border:1px solid var(--linea); border-left:4px solid var(--c,var(--matcha));
  border-radius:14px; padding:14px 16px; transition:transform .18s ease, border-color .18s ease, box-shadow .18s ease;
  animation:entra .5s cubic-bezier(.2,.7,.2,1) both; animation-delay:calc(var(--i)*70ms); }
.kpi:hover { transform:translateY(-3px); box-shadow:0 10px 24px rgba(0,0,0,.35); border-color:var(--c,var(--matcha)); }
.k-l { color:var(--suave); font-size:.86rem; }
.k-v { font-size:1.75rem; font-weight:800; color:var(--texto); margin:.1rem 0; white-space:nowrap; }
.k-s { font-size:.8rem; color:var(--suave); }
.k-s.sube { color:var(--matcha); } .k-s.baja { color:var(--frutilla); }
@keyframes entra { from { opacity:0; transform:translateY(14px); } to { opacity:1; transform:none; } }

/* ---- tarjetas de producto y stock */
div[data-testid="stVerticalBlockBorderWrapper"] { border-radius:14px; transition:border-color .18s ease, background .18s ease; }
div[data-testid="stVerticalBlockBorderWrapper"]:hover { border-color:rgba(166,209,90,.55); }
.p-nombre { font-weight:700; font-size:1.02rem; line-height:1.2; min-height:2.4em; }
.p-precio { font-family:'Fraunces',serif; font-size:1.5rem; font-weight:800; color:var(--matcha); }
.p-cat { color:var(--suave); font-size:.78rem; }
.barra { height:7px; background:#3a2b22; border-radius:6px; overflow:hidden; margin:.45rem 0 .15rem; }
.barra > span { display:block; height:100%; width:var(--p); border-radius:6px; background:var(--matcha);
  animation:llena .9s cubic-bezier(.2,.7,.2,1) both; }
.barra > span.bajo { background:var(--caramelo); } .barra > span.cero { background:var(--frutilla); }
@keyframes llena { from { width:0; } to { width:var(--p); } }
.stock-t { color:var(--suave); font-size:.78rem; }

/* ---- carrito */
.total-box { background:linear-gradient(135deg,#2e2119,#241a15); border:1px solid var(--linea); border-radius:14px;
  padding:12px 16px; margin:.6rem 0; display:flex; justify-content:space-between; align-items:baseline; }
.total-box b { font-family:'Fraunces',serif; font-size:2rem; color:var(--matcha); }
.vacio { border:1.5px dashed var(--linea); border-radius:14px; padding:26px 12px; text-align:center; color:var(--suave); }
.linea-item { font-size:.95rem; line-height:1.25; }
.linea-item small { color:var(--suave); }

/* ---- estado de conexión */
.pill { display:inline-flex; align-items:center; gap:8px; padding:6px 12px; border-radius:99px; font-size:.82rem;
  background:var(--panel2); border:1px solid var(--linea); }
.pill i { width:9px; height:9px; border-radius:50%; background:var(--matcha); animation:pulso 2s ease-in-out infinite; }
.pill.off i { background:var(--frutilla); animation-duration:.9s; }
.pill.loc i { background:var(--caramelo); }
@keyframes pulso { 0%,100% { box-shadow:0 0 0 0 rgba(166,209,90,.55);} 50% { box-shadow:0 0 0 7px rgba(166,209,90,0);} }

/* ---- botones */
.stButton > button, .stDownloadButton > button, div[data-testid="stFormSubmitButton"] > button {
  border-radius:10px; font-weight:700; transition:transform .12s ease, box-shadow .12s ease; }
.stButton > button:hover, .stDownloadButton > button:hover { transform:translateY(-1px); }
.stButton > button:active { transform:scale(.97); }
button[kind="primary"], button[data-testid="stBaseButton-primary"] { color:#1b2a05 !important; }
.ticket { font-family:ui-monospace,Menlo,Consolas,monospace; white-space:pre; background:#fffdf7; color:#2b2118;
  padding:14px 16px; border-radius:8px; font-size:.82rem; line-height:1.35; overflow-x:auto; }

.block-container { animation: fadein .35s ease both; }
.sucursal-tag { display:inline-block; padding:6px 12px; border-radius:10px; background:rgba(166,209,90,.14);
  border:1px solid rgba(166,209,90,.35); font-weight:700; font-size:.9rem; margin:.1rem 0 .4rem; }
section[data-testid="stSidebar"] [role="radiogroup"] label { transition: transform .16s ease, background .16s ease, box-shadow .16s ease;
  border-radius:10px; padding:3px 8px; margin:1px 0; }
section[data-testid="stSidebar"] [role="radiogroup"] label:hover { background:rgba(166,209,90,.10); transform:translateX(4px); }
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) { background:rgba(166,209,90,.16);
  box-shadow: inset 3px 0 0 var(--matcha); font-weight:700; }
div[data-testid="stColumn"]:nth-child(1) div[data-testid="stVerticalBlockBorderWrapper"] { animation: entra .45s cubic-bezier(.2,.7,.2,1) both; }
div[data-testid="stColumn"]:nth-child(2) div[data-testid="stVerticalBlockBorderWrapper"] { animation: entra .45s .07s cubic-bezier(.2,.7,.2,1) both; }
div[data-testid="stColumn"]:nth-child(3) div[data-testid="stVerticalBlockBorderWrapper"] { animation: entra .45s .14s cubic-bezier(.2,.7,.2,1) both; }
.linea-item { animation: desliza .32s cubic-bezier(.2,.7,.2,1) both; }
@keyframes desliza { from { opacity:0; transform:translateX(18px); } to { opacity:1; transform:none; } }
.stPlotlyChart { animation: revela .75s cubic-bezier(.2,.7,.2,1) both; }
@keyframes revela { from { opacity:0; transform:translateY(14px) scale(.985); } to { opacity:1; transform:none; } }
.total-box b { display:inline-block; animation: pop .4s cubic-bezier(.2,.7,.2,1) both; }
@keyframes pop { 0% { transform:scale(.9); } 55% { transform:scale(1.07); } 100% { transform:scale(1); } }
.marca { position:relative; overflow:hidden; }
.marca::after { content:""; position:absolute; inset:0; background:linear-gradient(110deg,transparent 35%,rgba(255,255,255,.22) 50%,transparent 65%);
  transform:translateX(-120%); animation: brillo 5.5s ease-in-out infinite; }
@keyframes brillo { 0%,60% { transform:translateX(-120%); } 100% { transform:translateX(120%); } }
.stButton > button[kind="primary"], button[data-testid="stBaseButton-primary"] { box-shadow:0 0 0 0 rgba(166,209,90,.5); }
.stButton > button[kind="primary"]:hover, button[data-testid="stBaseButton-primary"]:hover { box-shadow:0 0 0 6px rgba(166,209,90,.14); }
div[data-testid="stSpinner"] { color: var(--matcha); animation: pulso-suave 1.2s ease-in-out infinite; }
@keyframes pulso-suave { 50% { opacity:.45; } }
div[data-testid="stTabs"] [role="tab"] { transition: color .15s ease, transform .15s ease; }
div[data-testid="stTabs"] [role="tab"]:hover { transform:translateY(-1px); }
@keyframes fadein { from { opacity:0; } to { opacity:1; } }
.k-v, .p-precio, .total-box b { font-variant-numeric: tabular-nums; }
input:focus-visible, button:focus-visible { outline:2px solid var(--matcha) !important; outline-offset:2px; }
@media (prefers-reduced-motion: reduce) { *, *::before, *::after { animation:none !important; transition:none !important; } }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

C_MATCHA, C_CARAMELO, C_FRUTILLA, C_HIELO = "#a6d15a", "#e0a458", "#e0567f", "#7fd1c7"
SECUENCIA = [C_MATCHA, C_CARAMELO, C_FRUTILLA, C_HIELO, "#b79cf0", "#f2d16b", "#7aa6ff"]
DIAS = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
DIAS_LARGO = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]


def bs(x):
    return f"Bs. {x:,.2f}"


def estilo(fig, alto=340, leyenda=True):
    fig.update_layout(
        template="plotly_dark", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="DM Sans, sans-serif", color="#f4ebe0"), height=alto,
        margin=dict(l=8, r=8, t=44, b=8), colorway=SECUENCIA, showlegend=leyenda,
        legend=dict(orientation="h", y=-0.18, x=0), title=dict(font=dict(size=15), x=0.01),
        hoverlabel=dict(bgcolor="#2e2119", font_size=13), transition=dict(duration=450))
    fig.update_xaxes(gridcolor="rgba(255,255,255,.06)", zeroline=False)
    fig.update_yaxes(gridcolor="rgba(255,255,255,.06)", zeroline=False)
    return fig


def grafico(fig, alto=340, leyenda=True):
    st.plotly_chart(estilo(fig, alto, leyenda), width="stretch", config={"displayModeBar": False})


def encabezado(titulo, sub=""):
    st.markdown(f'<div class="pagehead"><h1>{titulo}</h1><p>{sub}</p><span class="hilo"></span></div>',
                unsafe_allow_html=True)


def incrustar(doc, alto):
    """HTML con JavaScript dentro de la página. Usa st.iframe (Streamlit nuevo) o components.html (anterior)."""
    if hasattr(st, "iframe"):
        st.iframe(doc, height="content")
    else:
        components.html(doc, height=int(alto))


_NUM = re.compile(r"^(Bs\. )?(-?[\d,]+(?:\.\d+)?)(%?)$")
_KPI_CSS = """
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;700&family=Fraunces:opsz,wght@9..144,800&display=swap');
:root{--panel:#241a15;--linea:#3d2d23;--texto:#f4ebe0;--suave:#b8a898;--matcha:#a6d15a;--frutilla:#e0567f}
*{box-sizing:border-box} body{margin:0;background:transparent;font-family:'DM Sans',sans-serif;color:var(--texto)}
.kpis{display:grid;gap:14px;padding:2px 2px 10px}
.kpi{background:var(--panel);border:1px solid var(--linea);border-left:4px solid var(--c);border-radius:14px;padding:14px 16px;
 transition:transform .18s ease,box-shadow .18s ease;animation:entra .5s cubic-bezier(.2,.7,.2,1) both;animation-delay:calc(var(--i)*70ms)}
.kpi:hover{transform:translateY(-3px);box-shadow:0 10px 24px rgba(0,0,0,.35)}
.k-l{color:var(--suave);font-size:.86rem}
.k-v{font-family:'Fraunces',serif;font-size:1.75rem;font-weight:800;margin:.1rem 0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-variant-numeric:tabular-nums}
.k-s{font-size:.8rem;color:var(--suave)} .k-s.sube{color:var(--matcha)} .k-s.baja{color:var(--frutilla)}
@keyframes entra{from{opacity:0;transform:translateY(14px)}to{opacity:1;transform:none}}
@media (max-width:720px){.kpis{grid-template-columns:repeat(2,1fr)!important}}
@media (prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
"""
_KPI_JS = """
const fmt=(v,d)=>v.toLocaleString('en-US',{minimumFractionDigits:d,maximumFractionDigits:d});
const reduce=matchMedia('(prefers-reduced-motion: reduce)').matches;
document.querySelectorAll('[data-n]').forEach((el,i)=>{
  const n=parseFloat(el.dataset.n),d=+el.dataset.d,p=el.dataset.p,s=el.dataset.s;
  if(reduce||!isFinite(n))return;
  const t0=performance.now()+i*70,dur=1000;
  el.textContent=p+fmt(0,d)+s;
  const step=t=>{const k=Math.min(Math.max((t-t0)/dur,0),1);el.textContent=p+fmt(n*(1-Math.pow(1-k,3)),d)+s;if(k<1)requestAnimationFrame(step);};
  requestAnimationFrame(step);
});
"""
_KPI_FIT = """
const fit=()=>{try{const h=document.querySelector(".kpis").getBoundingClientRect().height+14;window.frameElement.style.height=h+"px"}catch(e){}};
fit();addEventListener("resize",fit);setTimeout(fit,300);
"""


def tarjetas(items):
    """items: (etiqueta, valor, detalle, color, clase_detalle). Los números cuentan de 0 al valor."""
    cards = ""
    for i, (et, val, det, col, cl) in enumerate(items):
        m = _NUM.match(str(val).strip())
        attrs = ""
        if m:
            num = m.group(2).replace(",", "")
            dec = len(num.split(".")[1]) if "." in num else 0
            attrs = f' data-n="{num}" data-d="{dec}" data-p="{m.group(1) or ""}" data-s="{m.group(3)}"'
        cards += (f'<div class="kpi" style="--i:{i};--c:{col}"><div class="k-l">{_html.escape(str(et))}</div>'
                  f'<div class="k-v"{attrs}>{_html.escape(str(val))}</div>'
                  f'<div class="k-s {cl}">{_html.escape(str(det))}</div></div>')
    n = len(items)
    cols = 3 if n == 6 else max(1, min(n, 4))
    filas = -(-n // cols)
    doc = (f"<style>{_KPI_CSS}</style><div class=\"kpis\" style=\"grid-template-columns:repeat({cols},1fr)\">{cards}</div>"
           f"<script>{_KPI_JS}{'' if hasattr(st, 'iframe') else _KPI_FIT}</script>")
    incrustar(doc, filas * 120 + (filas - 1) * 14 + 16)


def delta(actual, previo):
    if previo in (0, None) or pd.isna(previo):
        return "", ""
    p = (actual - previo) / abs(previo) * 100
    return (f"▲ {p:.1f}% vs. período anterior", "sube") if p >= 0 else (f"▼ {abs(p):.1f}% vs. período anterior", "baja")


# =====================================================================
# ACCESO (PIN de administrador y PIN de cajero, opcionales)
# =====================================================================
@st.cache_resource(show_spinner=False)
def motor():
    return db.crear_motor(secreto("DATABASE_URL"))


eng, MODO = motor()
PIN_ADMIN, PIN_CAJERO = secreto("APP_PIN"), secreto("CAJERO_PIN")
if "rol" not in st.session_state:
    st.session_state.rol = None if (PIN_ADMIN or PIN_CAJERO) else "admin"
if st.session_state.rol is None:
    _, centro, _ = st.columns([1, 1, 1])
    with centro:
        st.markdown(f'<div class="marca" style="margin-top:18vh">🥤 {NEGOCIO}</div>', unsafe_allow_html=True)
        st.caption("Ingresa tu PIN para continuar.")
        with st.form("login"):
            pin = st.text_input("PIN", type="password", label_visibility="collapsed", placeholder="PIN")
            if st.form_submit_button("Entrar", type="primary", width="stretch"):
                t_ = time.time()
                if t_ < st.session_state.get("bloqueo", 0):
                    st.error(f"Demasiados intentos. Espera {int(st.session_state.bloqueo - t_) + 1} s.")
                else:
                    rol_, suc_ = None, None
                    if PIN_ADMIN and pin == str(PIN_ADMIN):
                        rol_ = "admin"
                    else:
                        try:
                            suc_ = db.sucursal_por_pin(eng, pin)
                        except Exception:  # noqa: BLE001  (sin conexión: solo vale el PIN general de cajero)
                            suc_ = None
                        if suc_:
                            rol_ = "cajero"
                        elif PIN_CAJERO and pin == str(PIN_CAJERO):
                            rol_, suc_ = "cajero", db.SUC_DEFECTO
                    if rol_:
                        st.session_state.rol, st.session_state.intentos = rol_, 0
                        st.session_state.suc_fija = suc_
                        st.session_state.login_evento = True
                        st.rerun()
                    st.session_state.intentos = st.session_state.get("intentos", 0) + 1
                    if st.session_state.intentos >= 4:
                        st.session_state.bloqueo, st.session_state.intentos = t_ + 30, 0
                    st.error("PIN incorrecto.")
    st.stop()
ROL = st.session_state.rol

# =====================================================================
# CONEXIÓN Y DATOS (con caché corta: la app responde rápido aunque la base esté lejos)
# =====================================================================


ONLINE = db.hay_conexion(eng)
ERROR_INICIO = ""
if ONLINE and not st.session_state.get("esquema_ok"):
    try:
        db.crear_esquema(eng)
        db.sembrar_si_vacio(eng)
        st.session_state.esquema_ok = True
    except Exception as e:  # noqa: BLE001
        ONLINE, ERROR_INICIO = False, str(e)
st.session_state.online = ONLINE
if ONLINE and st.session_state.pop("login_evento", False):
    db.evento(eng, ROL, "inicio_sesion", "", st.session_state.get("suc_fija") or db.SUC_DEFECTO)

if ONLINE:
    sincronizadas, conflictos = db.sincronizar_pendientes(eng)
    if sincronizadas:
        st.cache_data.clear()
        st.toast(f"✅ {sincronizadas} venta(s) pendientes se sincronizaron.")
PENDIENTES = db.leer_pendientes()

TABLAS = {"ventas": T_VENTAS, "detalle": T_DET, "movimientos": T_MOV, "gastos": T_GAS,
          "caja": T_CAJA, "productos": T_PROD, "insumos": T_INS, "recetas": T_REC,
          "mov_insumos": T_MINS, "auditoria": T_AUD, "traspasos": T_TRASP, "sucursales": T_SUC}


@st.cache_data(ttl=15, show_spinner=False)
def L(nombre):
    """Lee una tabla completa (caché de 15 s; se limpia sola al escribir)."""
    return db.leer(eng, TABLAS[nombre])


@st.cache_data(ttl=15, show_spinner=False)
def _LP(solo_activos, suc):
    return db.leer_productos(eng, solo_activos=solo_activos, suc=suc)


@st.cache_data(ttl=15, show_spinner=False)
def _LI(suc):
    return db.leer_insumos(eng, suc)


@st.cache_data(ttl=15, show_spinner=False)
def _LS(nombre, suc):
    """Tabla filtrada por sucursal (TODAS = sin filtro)."""
    df = L(nombre)
    if suc == db.TODAS or df.empty:
        return df
    if nombre == "detalle":
        return df[df.venta_id.isin(set(_LS("ventas", suc).id))]
    if "sucursal" in df.columns:
        return df[df.sucursal.fillna(db.SUC_DEFECTO) == suc]
    return df


@st.cache_data(ttl=30, show_spinner=False)
def SUCURSALES():
    return db.listar_sucursales(eng).nombre.tolist()


def suc_w():
    """Sucursal concreta para escribir (nunca la vista consolidada)."""
    s_ = st.session_state.get("suc_activa", db.SUC_DEFECTO)
    return db.SUC_DEFECTO if s_ == db.TODAS else s_


def LP(solo_activos=False):
    return _LP(solo_activos, st.session_state.get("suc_activa", db.SUC_DEFECTO))


def LI():
    return _LI(st.session_state.get("suc_activa", db.SUC_DEFECTO))


def LS(nombre):
    return _LS(nombre, st.session_state.get("suc_activa", db.SUC_DEFECTO))


def exigir_sucursal(que="registrar"):
    if st.session_state.get("suc_activa") == db.TODAS:
        st.info(f"🏬 Estás viendo **todas las sucursales** (solo lectura). Elige una sucursal en el menú lateral para {que}.")
        return True
    return False


def factor_meta():
    """La meta diaria/mensual se define por sucursal; en la vista consolidada se multiplica."""
    return len(SUCURSALES()) if st.session_state.get("suc_activa") == db.TODAS else 1


@st.cache_data(ttl=15, show_spinner=False)
def CFG():
    return db.cfg_leer(eng)


@st.cache_data(ttl=10, show_spinner=False)
def _CAJA(suc):
    return db.caja_abierta(eng, suc)


def CAJA_ABIERTA():
    return None if st.session_state.get("suc_activa") == db.TODAS else _CAJA(suc_w())


def escrito():
    """Llamar después de cualquier escritura para que todos vean datos frescos."""
    st.cache_data.clear()


def auditar(accion, detalle=""):
    """Bitácora: quién hizo qué (nunca interrumpe la operación)."""
    db.evento(eng, ROL, accion, str(detalle), suc_w())


def _b(x):
    return False if x is None or (isinstance(x, float) and pd.isna(x)) else bool(x)


def mas_vendidos():
    return _mas_vendidos(st.session_state.get("suc_activa", db.SUC_DEFECTO))


@st.cache_data(ttl=60, show_spinner=False)
def _mas_vendidos(suc):
    v, d = _LS("ventas", suc), _LS("detalle", suc)
    if v.empty or d.empty:
        return []
    corte = (ahora().date() - timedelta(days=30)).strftime("%Y-%m-%d")
    m = d.merge(v[(v.estado == "Completada") & (v.fecha >= corte)][["id"]], left_on="venta_id", right_on="id")
    return m.groupby("producto").cantidad.sum().sort_values(ascending=False).head(3).index.tolist() if len(m) else []


def extra_excel():
    activas = SUCURSALES()
    todas = st.session_state.get("suc_activa") == db.TODAS
    return dict(ins=LI(), rec=L("recetas"), mins=LS("mov_insumos"), sucursales=activas,
                alcance="Todas las sucursales" if todas else (f"Sucursal {suc_w()}" if len(activas) > 1 else ""),
                stock_matriz=matriz_stock(activas)[0] if todas and len(activas) > 1 else None,
                traspasos=L("traspasos") if todas else None)


def aviso_sin_conexion():
    st.warning("Sin conexión a la base de datos. Puedes seguir vendiendo en **Vender**: "
               "las ventas quedan guardadas en este equipo y se envían solas cuando vuelva el internet.")
    if ERROR_INICIO:
        st.caption(f"Detalle técnico: {ERROR_INICIO}")


# =====================================================================
# MENÚ LATERAL
# =====================================================================
PAGINAS_ADMIN = ["🛒 Vender", "🧮 Caja", "📊 Panel", "🏬 Sucursales", "📦 Inventario", "🧾 Ventas", "💸 Gastos",
                 "📤 Reportes Excel", "🗄️ Datos y respaldo"]
PAGINAS = PAGINAS_ADMIN if ROL == "admin" else ["🛒 Vender", "🧮 Caja"]

with st.sidebar:
    st.markdown(f'<div class="marca">🥤 {NEGOCIO.split()[0]} <span>{" ".join(NEGOCIO.split()[1:])}</span></div>',
                unsafe_allow_html=True)
    activas_ = SUCURSALES() if ONLINE else [st.session_state.get("suc_fija") or db.SUC_DEFECTO]
    if ROL == "cajero":
        suc_sel = st.session_state.get("suc_fija") or activas_[0]
        if ONLINE and suc_sel not in activas_:
            suc_sel = activas_[0]
        st.markdown(f'<div class="sucursal-tag">🏬 {_html.escape(suc_sel)}</div>', unsafe_allow_html=True)
    elif len(activas_) > 1:
        opciones_ = ["Todas las sucursales"] + activas_
        elegido = st.selectbox("Sucursal", opciones_, key="suc_sel", label_visibility="collapsed")
        suc_sel = db.TODAS if elegido == opciones_[0] else elegido
    else:
        suc_sel = activas_[0]
    st.session_state.suc_activa = suc_sel
    if ONLINE:
        clase, texto = ("pill", "Conectado · nube") if MODO == "nube" else ("pill loc", "Base local en este equipo")
    else:
        clase, texto = "pill off", "Sin conexión"
    st.markdown(f'<span class="{clase}"><i></i>{texto}</span>', unsafe_allow_html=True)
    if ONLINE and suc_sel != db.TODAS:
        _caja = CAJA_ABIERTA()
        st.markdown(f'<div style="margin-top:8px"><span class="pill {"" if _caja else "loc"}"><i></i>'
                    f'{"Caja abierta" if _caja else "Caja cerrada"}</span></div>', unsafe_allow_html=True)
    if PENDIENTES:
        st.markdown(f"<div style='margin-top:8px;color:{C_CARAMELO};font-size:.85rem'>"
                    f"⏳ {len(PENDIENTES)} venta(s) en cola de envío</div>", unsafe_allow_html=True)
    st.write("")
    pagina = st.radio("Módulo", PAGINAS, label_visibility="collapsed", key="nav")
    st.divider()
    f = ahora()
    st.caption(f"{DIAS_LARGO[f.weekday()]} {f:%d/%m/%Y} · {f:%H:%M} · Bolivia")
    if (PIN_ADMIN or PIN_CAJERO) and st.button("Cerrar sesión", width="stretch"):
        st.session_state.rol = None
        st.rerun()



# =====================================================================
# VENDER
# =====================================================================
def productos_actuales(solo_activos=True):
    if ONLINE:
        return LP(solo_activos)
    df = db.productos_en_cache(suc_w())
    if solo_activos and not df.empty:
        df = df[df.activo.astype(bool)]
    return df


def agregar(nombre, tope):
    c = st.session_state.carrito
    if c.get(nombre, 0) < tope:
        c[nombre] = c.get(nombre, 0) + 1


def quitar(nombre):
    c = st.session_state.carrito
    c[nombre] = c.get(nombre, 0) - 1
    if c[nombre] <= 0:
        c.pop(nombre, None)


def borrar(nombre):
    st.session_state.carrito.pop(nombre, None)


def vaciar():
    st.session_state.carrito = {}
    st.session_state.desc_val = 0.0


def poner_recibido(valor):
    st.session_state.recibido = float(valor)


def calc_descuento(bruto):
    s = st.session_state
    v = max(float(s.get("desc_val") or 0), 0.0)
    d = bruto * min(v, 100.0) / 100.0 if s.get("desc_tipo", "Bs.") == "%" else min(v, bruto)
    return round(d, 2)


def confirmar_venta():
    s = st.session_state
    if not s.carrito:
        return
    prod = productos_actuales(False).set_index("nombre")
    items = [dict(producto=n, categoria=prod.loc[n, "categoria"], cantidad=int(q),
                  precio=float(prod.loc[n, "precio"]), costo=float(prod.loc[n, "costo"]))
             for n, q in s.carrito.items() if n in prod.index]
    bruto = sum(i["cantidad"] * i["precio"] for i in items)
    desc = calc_descuento(bruto)
    total = bruto - desc
    t = ahora()
    cab = dict(fecha=t.strftime("%Y-%m-%d"), hora=t.strftime("%H:%M:%S"),
               cliente=(s.get("cliente") or "").strip() or "Mostrador",
               modalidad=s.get("modalidad", "Para llevar"), pago=s.get("pago", "Efectivo"),
               notas=(s.get("notas") or "").strip(), descuento=desc, sucursal=suc_w())
    uid = uuid.uuid4().hex
    try:
        if not s.get("online", True):
            raise OSError("sin conexión")
        vid = db.registrar_venta(eng, cab, items, uid)
        escrito()
        s.msg = ("ok", f"Venta #{vid} registrada por {bs(total)}.")
        s.ultima = vid
    except NegocioError as e:
        s.msg = ("error", str(e))
        return
    except db.ERRORES_CONEXION:
        db.encolar_venta(cab, items, uid)
        s.msg = ("warn", f"Sin conexión: la venta de {bs(total)} quedó guardada en este equipo "
                         "y se enviará sola cuando vuelva el internet.")
    s.carrito = {}
    s.cliente = ""
    s.notas = ""
    s.recibido = 0.0
    s.desc_val = 0.0


def ticket_texto(v, dets):
    ancho = 34
    total = float(v["total"])
    sub = v.get("subtotal")
    sub = total if sub is None or pd.isna(sub) or float(sub) <= 0 else float(sub)
    desc = float(v.get("descuento") or 0) if not pd.isna(v.get("descuento", 0)) else 0.0
    L_ = [NEGOCIO.center(ancho), "-" * ancho,
          f"Pedido #{v['id']}   {v['fecha']} {str(v['hora'])[:5]}",
          f"Cliente: {v['cliente']}", f"{v['modalidad']} · {v['pago']}"]
    suc_t = v.get("sucursal")
    if suc_t and not pd.isna(suc_t) and len(SUCURSALES()) > 1:
        L_.insert(2, f"Sucursal: {suc_t}")
    L_.append("-" * ancho)
    for d in dets:
        L_.append(f"{d['cantidad']} x {d['producto']}"[:ancho])
        L_.append(f"{'':>6}{d['precio']:>7.2f} c/u{d['subtotal']:>14.2f}"[:ancho + 2])
    L_.append("-" * ancho)
    if desc > 0:
        L_ += [f"{'Subtotal Bs.':<20}{sub:>14.2f}", f"{'Descuento Bs.':<20}{-desc:>14.2f}"]
    L_ += [f"{'TOTAL Bs.':<20}{total:>14.2f}", "", "¡Gracias por tu compra!".center(ancho)]
    return "\n".join(L_)


def ticket_acciones(txt, clave, archivo):
    """Ticket en pantalla con botón de imprimir (formato 80 mm), WhatsApp y descarga."""
    seguro = _html.escape(txt)
    incrustar(
        "<style>body{margin:0;font-family:ui-monospace,Menlo,Consolas,monospace}"
        ".t{background:#fffdf7;color:#2b2118;padding:14px 16px;border-radius:8px;font-size:12.5px;line-height:1.35;white-space:pre;overflow-x:auto}"
        "button{margin-top:10px;padding:9px 14px;border:0;border-radius:9px;background:#a6d15a;color:#1b2a05;font-weight:700;cursor:pointer}"
        "@page{size:80mm auto;margin:3mm}@media print{button{display:none}body{width:72mm}.t{padding:0;font-size:11px}}</style>"
        f"<div class='t'>{seguro}</div><button onclick='window.print()'>🖨️ Imprimir ticket</button>",
        24 + (txt.count("\n") + 1) * 17 + 62)
    c1, c2 = st.columns(2)
    c1.link_button("📲 Enviar por WhatsApp", "https://wa.me/?text=" + quote(txt), width="stretch")
    c2.download_button("Descargar ticket", txt, file_name=archivo, key=f"dl_{clave}", width="stretch")


def check_animado(texto):
    """Mensaje de éxito con una palomita que se dibuja sola."""
    incrustar(
        "<style>body{margin:0;font-family:'DM Sans',system-ui,sans-serif}"
        ".b{display:flex;align-items:center;gap:14px;padding:12px 16px;background:#1d2a12;border:1px solid #3d5a1c;border-radius:14px;"
        "color:#f4ebe0;animation:s .45s cubic-bezier(.2,.7,.2,1) both}"
        "@keyframes s{from{opacity:0;transform:translateY(-10px)}to{opacity:1;transform:none}}"
        "svg{width:34px;height:34px;flex:none}"
        "circle{fill:none;stroke:#a6d15a;stroke-width:3;stroke-dasharray:140;stroke-dashoffset:140;animation:d .6s .1s ease forwards}"
        "path{fill:none;stroke:#a6d15a;stroke-width:4;stroke-linecap:round;stroke-linejoin:round;stroke-dasharray:40;stroke-dashoffset:40;animation:d .4s .55s ease forwards}"
        "@keyframes d{to{stroke-dashoffset:0}}@media (prefers-reduced-motion:reduce){*{animation:none!important;stroke-dashoffset:0!important}}</style>"
        f"<div class='b'><svg viewBox='0 0 52 52'><circle cx='26' cy='26' r='22'/><path d='M15 27l8 8 15-17'/></svg>"
        f"<div>{_html.escape(texto)}</div></div>", 66)


def celebrar(texto):
    """Banner con confeti (solo CSS) para cuando se logra la meta del día."""
    azar = random.Random(texto)
    colores = ["#a6d15a", "#e0a458", "#e0567f", "#7fd1c7", "#f2d16b", "#b79cf0"]
    piezas = "".join(
        f"<i style='left:{azar.randint(2, 98)}%;background:{azar.choice(colores)};width:{azar.randint(6, 11)}px;"
        f"height:{azar.randint(8, 16)}px;animation-delay:{azar.random() * 1.3:.2f}s;animation-duration:{2 + azar.random() * 1.6:.2f}s'></i>"
        for _ in range(54))
    incrustar(
        "<style>body{margin:0;overflow:hidden;background:transparent;font-family:'DM Sans',system-ui,sans-serif}"
        ".w{position:relative;height:104px;border-radius:16px;background:linear-gradient(135deg,#2e2119,#3a2d1d);border:1px solid #5a4630;"
        "display:flex;align-items:center;justify-content:center;color:#f4ebe0;font-size:1.2rem;font-weight:700;text-align:center;padding:0 16px;overflow:hidden}"
        "i{position:absolute;top:-16px;border-radius:2px;opacity:.95;animation:c linear infinite}"
        "@keyframes c{to{transform:translateY(130px) rotate(540deg);opacity:0}}"
        "span{position:relative;animation:p .6s ease both}@keyframes p{from{transform:scale(.8);opacity:0}to{transform:none;opacity:1}}"
        "@media (prefers-reduced-motion:reduce){*{animation:none!important}}</style>"
        f"<div class='w'>{piezas}<span>🎉 {_html.escape(texto)}</span></div>", 112)


def celebrar_si_corresponde():
    """Una sola vez al día y por sucursal: cuando las ventas de hoy llegan a la meta diaria."""
    if not ONLINE:
        return
    meta = float(CFG().get("meta_diaria", 0) or 0)
    if meta <= 0:
        return
    hoy = ahora().strftime("%Y-%m-%d")
    clave = f"celebrado_{hoy}_{suc_w()}"
    if st.session_state.get(clave):
        return
    v = LS("ventas")
    ing = v[(v.estado == "Completada") & (v.fecha == hoy)].total.sum() if len(v) else 0
    if ing >= meta:
        st.session_state[clave] = True
        celebrar(f"¡Meta del día lograda! Llevas {bs(ing)} (meta {bs(meta)})")


def mostrar_mensaje():
    msg = st.session_state.pop("msg", None)
    if msg:
        tipo, texto = msg
        if tipo == "ok":
            check_animado(texto)
        else:
            {"warn": st.warning, "error": st.error}[tipo](texto)


def pagina_vender():
    encabezado("Vender", "Toca un producto para agregarlo al pedido.")
    mostrar_mensaje()
    if exigir_sucursal("vender"):
        return
    celebrar_si_corresponde()
    if not ONLINE:
        aviso_sin_conexion()
    elif not CAJA_ABIERTA():
        st.info("🧮 La caja está cerrada. Ábrela en **Caja** para llevar el arqueo del día "
                "(puedes vender igual; las ventas se registran).")
    prod = productos_actuales()
    if prod.empty:
        st.info("Todavía no hay productos. Crea el primero en **Inventario → Productos**.")
        return
    s = st.session_state
    s.setdefault("carrito", {})
    s.setdefault("modalidad", "Para llevar")
    s.setdefault("pago", "Efectivo")
    s.setdefault("desc_val", 0.0)
    s.setdefault("desc_tipo", "Bs.")

    izq, der = st.columns([1.75, 1], gap="large")

    with izq:
        b1, b2 = st.columns([1.3, 2])
        q = b1.text_input("Buscar", placeholder="Buscar producto…", label_visibility="collapsed")
        cats = ["Todas"] + sorted(prod.categoria.unique())
        cat = b2.radio("Categoría", cats, horizontal=True, label_visibility="collapsed", key="cat_pos")
        vista = prod.copy()
        if q:
            vista = vista[vista.nombre.str.contains(q, case=False, regex=False)]
        if cat != "Todas":
            vista = vista[vista.categoria == cat]
        if vista.empty:
            st.info("No hay productos con ese filtro.")
        ins_df, rec_df = (LI(), L("recetas")) if ONLINE else (pd.DataFrame(), pd.DataFrame())
        porc = db.calcular_porciones(prod, ins_df, rec_df) if ONLINE else {}
        usa_r = [_b(x) for x in (prod.usa_receta if "usa_receta" in prod.columns else [False] * len(prod))]
        topes = {n_: ((porc.get(n_, 0) if ONLINE else 99) if u_ else int(st_))
                 for n_, u_, st_ in zip(prod.nombre, usa_r, prod.stock)}
        top3 = mas_vendidos() if ONLINE else []
        cols = st.columns(3)
        for i, p in enumerate(vista.itertuples(index=False)):
            en = s.carrito.get(p.nombre, 0)
            disp = topes[p.nombre]
            libre = disp - en
            es_r = _b(getattr(p, "usa_receta", False))
            with cols[i % 3]:
                with st.container(border=True):
                    if es_r:
                        pct = min(100, max(3, int(disp / 20 * 100))) if disp > 0 else 0
                        tono = "cero" if disp <= 0 else ("bajo" if disp <= 5 else "")
                        quedan = ("Sin insumos" if disp <= 0 else f"Se prepara al momento · alcanza para {disp}") if ONLINE else "Se prepara al momento"
                    else:
                        pct = min(100, max(3, int(p.stock / max(p.stock_min * 4, 1) * 100))) if p.stock > 0 else 0
                        tono = "cero" if p.stock <= 0 else ("bajo" if p.stock <= p.stock_min else "")
                        quedan = "Agotado" if p.stock <= 0 else f"Quedan {int(p.stock)}"
                    nombre_vis = ("🔥 " if p.nombre in top3 else "") + p.nombre
                    st.markdown(
                        f'<div class="p-cat">{p.categoria}</div><div class="p-nombre">{nombre_vis}</div>'
                        f'<div class="p-precio">{bs(p.precio)}</div>'
                        f'<div class="barra"><span class="{tono}" style="--p:{pct}%"></span></div>'
                        f'<div class="stock-t">{quedan}' + (f' · en pedido: {en}' if en else '') + '</div>',
                        unsafe_allow_html=True)
                    st.button("＋ Agregar", key=f"add_{p.nombre}", on_click=agregar,
                              args=(p.nombre, disp), disabled=libre <= 0,
                              width="stretch", type="primary" if en == 0 else "secondary")

    with der:
        precios = prod.set_index("nombre")
        carrito = {n: q for n, q in s.carrito.items() if n in precios.index}
        s.carrito = carrito
        n_items = sum(carrito.values())
        st.markdown(f"### Pedido ({n_items})" if n_items else "### Pedido")
        if not carrito:
            st.markdown('<div class="vacio">El pedido está vacío.<br>Elige un producto de la izquierda.</div>',
                        unsafe_allow_html=True)
        bruto = 0.0
        for n, q in carrito.items():
            pr = float(precios.loc[n, "precio"])
            bruto += pr * q
            a, b, c, d = st.columns([3.2, 1, 1, 1], vertical_alignment="center")
            a.markdown(f'<div class="linea-item"><b>{n}</b><br><small>{q} × {pr:.2f} = {pr*q:.2f}</small></div>',
                       unsafe_allow_html=True)
            b.button("−", key=f"m_{n}", on_click=quitar, args=(n,), width="stretch")
            tope_n = topes.get(n, int(precios.loc[n, "stock"]))
            c.button("＋", key=f"p_{n}", on_click=agregar, args=(n, tope_n),
                     disabled=q >= tope_n, width="stretch")
            d.button("✕", key=f"x_{n}", on_click=borrar, args=(n,), width="stretch")
        if carrito:
            e1, e2 = st.columns([1, 1])
            e1.number_input("Descuento", min_value=0.0, step=1.0, key="desc_val")
            e2.radio("Tipo", ["Bs.", "%"], horizontal=True, key="desc_tipo")
            desc = calc_descuento(bruto)
            total = bruto - desc
            detalle = f"<small style='color:#b8a898'>Subtotal {bruto:.2f} − descuento {desc:.2f}</small><br>" if desc else ""
            st.markdown(f'<div class="total-box"><span>{detalle}Total a cobrar</span><b>{bs(total)}</b></div>',
                        unsafe_allow_html=True)
            st.text_input("Cliente (opcional)", key="cliente", placeholder="Mostrador")
            m1, m2 = st.columns(2)
            m1.radio("Modalidad", ["Para llevar", "Para comer aquí"], key="modalidad")
            m2.selectbox("Pago", ["Efectivo", "QR / Transferencia", "Tarjeta"], key="pago")
            if s.pago == "QR / Transferencia":
                qr_b64 = CFG().get("qr_cobro") if ONLINE else None
                if qr_b64:
                    st.image(base64.b64decode(qr_b64), caption=f"Muestra este QR · cobrar {bs(total)}", width=210)
                else:
                    st.caption("Tip: sube tu QR en Datos y respaldo → QR de cobro y aparecerá aquí.")
            if s.pago == "Efectivo":
                rec = st.number_input("Recibe del cliente (Bs.)", min_value=0.0, step=5.0, key="recibido")
                bills = st.columns(6)
                bills[0].button("Exacto", key="b_ex", on_click=poner_recibido, args=(total,), width="stretch")
                for k, val in enumerate([10, 20, 50, 100, 200], start=1):
                    bills[k].button(str(val), key=f"b_{val}", on_click=poner_recibido, args=(val,), width="stretch")
                if rec:
                    if rec >= total:
                        st.info(f"Cambio a devolver: **{bs(rec - total)}**")
                    else:
                        st.warning(f"Faltan {bs(total - rec)}")
            st.text_input("Notas de preparación", key="notas", placeholder="Sin azúcar, extra hielo…")
            st.button("Confirmar venta", type="primary", width="stretch", on_click=confirmar_venta)
            st.button("Vaciar pedido", width="stretch", on_click=vaciar)

    if ONLINE:
        st.divider()
        ventas = LS("ventas")
        if "ultima" in s and not ventas.empty:
            v = ventas[ventas.id == s.ultima]
            if not v.empty:
                dets = LS("detalle")
                dets = dets[dets.venta_id == s.ultima].to_dict("records")
                with st.expander(f"🧾 Ticket de la venta #{s.ultima}", expanded=True):
                    txt = ticket_texto(v.iloc[0].to_dict(), dets)
                    ticket_acciones(txt, f"u{s.ultima}", f"ticket_{s.ultima}.txt")
        st.markdown("#### Últimas ventas")
        if ventas.empty:
            st.caption("Aún no hay ventas. La primera aparecerá aquí.")
        else:
            rec_ = ventas.sort_values("id", ascending=False).head(8)
            st.dataframe(rec_[["id", "fecha", "hora", "cliente", "pago", "total", "estado"]].rename(columns={
                "id": "Pedido", "fecha": "Fecha", "hora": "Hora", "cliente": "Cliente", "pago": "Pago",
                "total": "Total (Bs.)", "estado": "Estado"}), hide_index=True, width="stretch")


# =====================================================================
# CAJA (apertura, arqueo con billetes y cierre)
# =====================================================================
DENOMINACIONES = [200, 100, 50, 20, 10, 5, 2, 1, 0.5]


def abrir_caja_cb():
    s = st.session_state
    try:
        db.abrir_caja(eng, float(s.get("fondo_inicial") or 0), (s.get("notas_caja") or "").strip(), suc=suc_w())
        escrito()
        auditar("abrir_caja", repr((float(s.get("fondo_inicial") or 0), (s.get("notas_caja") or "").strip(),)))
        s.msg = ("ok", "Caja abierta. ¡Buenas ventas!")
    except NegocioError as e:
        s.msg = ("error", str(e))


def cerrar_caja_cb(caja_id, contado):
    s = st.session_state
    try:
        r = db.cerrar_caja(eng, caja_id, contado, (s.get("notas_cierre") or "").strip())
        escrito()
        auditar("cerrar_caja", f"contado {contado:.2f}, esperado {r['esperado']:.2f}, diferencia {r['diferencia']:+.2f}")
        s.cierre = r
        s.msg = ("ok", "Caja cerrada.")
        for d in DENOMINACIONES:
            s[f"den_{d}"] = 0
        s.contado_manual = 0.0
    except NegocioError as e:
        s.msg = ("error", str(e))


def texto_cierre(caja, r, contado, dif):
    L_ = [f"CIERRE DE CAJA · {NEGOCIO}", "=" * 36, f"Apertura: {caja['abierta_en']}",
          f"Cierre:   {ahora():%Y-%m-%d %H:%M:%S}", "-" * 36,
          f"Pedidos: {r['pedidos']}", f"Ventas totales: Bs. {r['ventas_total']:.2f}",
          f"  Efectivo:        {r['ventas_efectivo']:.2f}", f"  QR/Transferencia: {r['ventas_qr']:.2f}",
          f"  Tarjeta:         {r['ventas_tarjeta']:.2f}", "-" * 36,
          f"Fondo inicial:     {r['apertura']:.2f}", f"+ Ventas efectivo: {r['ventas_efectivo']:.2f}",
          f"- Gastos efectivo: {r['gastos_efectivo']:.2f}", f"= Esperado:        {r['esperado']:.2f}",
          f"Contado:           {contado:.2f}",
          f"Diferencia:        {dif:+.2f}  ({'cuadra' if abs(dif) < 0.005 else ('sobra' if dif > 0 else 'falta')})"]
    return "\n".join(L_)


def pagina_caja():
    encabezado("Caja", "Abre el día con un fondo, cuenta los billetes al cerrar y mira si cuadra.")
    mostrar_mensaje()
    if exigir_sucursal("abrir o cerrar la caja"):
        return
    if not ONLINE:
        aviso_sin_conexion()
        return
    caja = CAJA_ABIERTA()
    s = st.session_state

    if "cierre" in s and not caja:
        r = s.cierre
        dif = r["diferencia"]
        color, etiqueta = (C_MATCHA, "La caja cuadra") if abs(dif) < 0.005 else (
            (C_CARAMELO, f"Sobran {bs(dif)}") if dif > 0 else (C_FRUTILLA, f"Faltan {bs(-dif)}"))
        tarjetas([("Efectivo esperado", bs(r["esperado"]), "fondo + ventas − gastos", C_HIELO, ""),
                  ("Efectivo contado", bs(r["contado"]), "lo que había en caja", C_CARAMELO, ""),
                  ("Resultado", etiqueta, "", color, "")])
        ultimo = LS("caja").sort_values("id").iloc[-1]
        txt = texto_cierre({"abierta_en": ultimo.abierta_en}, r, r["contado"], dif)
        with st.expander("🧾 Resumen del cierre (descargable)", expanded=True):
            st.markdown(f'<div class="ticket">{txt}</div>', unsafe_allow_html=True)
            st.download_button("Descargar cierre", txt, file_name=f"cierre_caja_{ahora():%Y%m%d_%H%M}.txt",
                               key="dl_cierre")
        if st.button("Entendido"):
            s.pop("cierre", None)
            st.rerun()

    if not caja:
        a, _b = st.columns([1, 1], gap="large")
        with a:
            st.markdown("#### Abrir caja")
            st.number_input("Fondo inicial en efectivo (Bs.)", min_value=0.0, step=10.0, key="fondo_inicial",
                            help="El cambio con el que empiezas el día.")
            st.text_input("Notas (opcional)", key="notas_caja")
            st.button("Abrir caja", type="primary", on_click=abrir_caja_cb, width="stretch")
        hist = LS("caja")
        if not hist.empty:
            st.markdown("#### Cierres anteriores")
            st.dataframe(hist.sort_values("id", ascending=False).head(15)[[
                "abierta_en", "cerrada_en", "apertura", "ventas_total", "esperado", "contado", "diferencia", "estado"]]
                .rename(columns={"abierta_en": "Apertura", "cerrada_en": "Cierre", "apertura": "Fondo",
                                 "ventas_total": "Ventas", "esperado": "Esperado", "contado": "Contado",
                                 "diferencia": "Diferencia", "estado": "Estado"}),
                hide_index=True, width="stretch")
        return

    r = db.resumen_caja(eng, caja)
    tarjetas([("Fondo inicial", bs(r["apertura"]), f"abierta {caja['abierta_en'][11:16]}", C_HIELO, ""),
              ("Ventas desde la apertura", bs(r["ventas_total"]), f"{r['pedidos']} pedido(s)", C_MATCHA, ""),
              ("Gastos en efectivo", bs(r["gastos_efectivo"]), "salieron de caja", C_FRUTILLA, ""),
              ("Efectivo esperado", bs(r["esperado"]), "fondo + efectivo − gastos", C_CARAMELO, "")])
    c1, c2 = st.columns([1, 1.3], gap="large")
    with c1:
        pagos = {"Efectivo": r["ventas_efectivo"], "QR / Transferencia": r["ventas_qr"], "Tarjeta": r["ventas_tarjeta"]}
        fig = go.Figure(go.Pie(labels=list(pagos), values=list(pagos.values()), hole=.55,
                               marker=dict(colors=SECUENCIA, line=dict(color="#17110e", width=2)), textinfo="percent+label"))
        fig.update_layout(title="Cobrado por método de pago")
        grafico(fig, 300, False)
    with c2:
        st.markdown("#### Arqueo de caja")
        modo = st.radio("Cómo contar", ["Por billetes y monedas", "Escribir el total"], horizontal=True,
                        label_visibility="collapsed", key="modo_arqueo")
        if modo == "Escribir el total":
            contado = st.number_input("Efectivo contado (Bs.)", min_value=0.0, step=5.0, key="contado_manual")
        else:
            cols = st.columns(3)
            contado = 0.0
            for i, d in enumerate(DENOMINACIONES):
                n = cols[i % 3].number_input(f"Bs. {d:g}", min_value=0, step=1, key=f"den_{d}")
                contado += n * d
        dif = round(contado - r["esperado"], 2)
        if abs(dif) < 0.005:
            st.success(f"Contado {bs(contado)} · la caja cuadra ✅")
        elif dif > 0:
            st.warning(f"Contado {bs(contado)} · sobran {bs(dif)}")
        else:
            st.error(f"Contado {bs(contado)} · faltan {bs(-dif)}")
        st.text_input("Notas del cierre", key="notas_cierre", placeholder="Ej.: se dio de más en un vuelto")
        ok = st.checkbox("Confirmo que conté el efectivo y quiero cerrar la caja")
        st.button("Cerrar caja", type="primary", disabled=not ok, width="stretch",
                  on_click=cerrar_caja_cb, args=(caja["id"], contado))
    if len(r["ventas"]):
        with st.expander("Ventas de este turno"):
            st.dataframe(r["ventas"][["id", "hora", "cliente", "pago", "total"]].rename(columns={
                "id": "Pedido", "hora": "Hora", "cliente": "Cliente", "pago": "Pago", "total": "Total"}),
                hide_index=True, width="stretch")



# =====================================================================
# PANEL
# =====================================================================
def elegir_periodo(clave, opciones=("Hoy", "7 días", "30 días", "Este mes", "Todo", "Personalizado"),
                   defecto="30 días", primera=None):
    hoy = ahora().date()
    op = st.radio("Período", opciones, horizontal=True, label_visibility="collapsed",
                  key=f"per_{clave}", index=opciones.index(defecto))
    if op == "Hoy":
        return hoy, hoy, op
    if op == "7 días":
        return hoy - timedelta(days=6), hoy, op
    if op == "30 días":
        return hoy - timedelta(days=29), hoy, op
    if op == "Este mes":
        return hoy.replace(day=1), hoy, op
    if op == "Todo":
        return (primera or hoy), hoy, op
    r = st.date_input("Rango", value=(hoy - timedelta(days=29), hoy), key=f"rng_{clave}", format="DD/MM/YYYY")
    if isinstance(r, (list, tuple)) and len(r) == 2:
        return r[0], r[1], op
    return hoy, hoy, op


def resumen(comp, det_ok, gas, d1, d2):
    a, b = d1.strftime("%Y-%m-%d"), d2.strftime("%Y-%m-%d")
    v = comp[(comp.fecha >= a) & (comp.fecha <= b)]
    g = gas[(gas.fecha >= a) & (gas.fecha <= b)]
    d = det_ok[(det_ok.fecha >= a) & (det_ok.fecha <= b)]
    ing, cos, gas_t = v.total.sum(), v.costo.sum(), g.monto.sum()
    return dict(v=v, d=d, g=g, ingresos=ing, costos=cos, bruta=ing - cos, gastos=gas_t,
                neta=ing - cos - gas_t, pedidos=len(v), unidades=int(d.cantidad.sum()),
                ticket=(ing / len(v)) if len(v) else 0.0, descuentos=float(v.descuento.fillna(0).sum()))


def clasificar_abc(ingresos):
    """ingresos: Series ordenada de mayor a menor. Devuelve Series con A/B/C."""
    tot = ingresos.sum()
    if tot <= 0:
        return pd.Series("C", index=ingresos.index)
    antes = ingresos.cumsum() / tot - ingresos / tot
    return antes.map(lambda x: "A" if x < 0.8 else ("B" if x < 0.95 else "C"))


def medidor(valor, meta, titulo, color):
    tope = max(meta, valor) * 1.15 if max(meta, valor) > 0 else 1
    fig = go.Figure(go.Indicator(
        mode="gauge+number", value=valor, number=dict(prefix="Bs. ", valueformat=",.0f", font=dict(size=34)),
        title=dict(text=titulo, font=dict(size=15)),
        gauge=dict(axis=dict(range=[0, tope], tickcolor="#b8a898"), bar=dict(color=color, thickness=.55),
                   bgcolor="rgba(255,255,255,.05)", borderwidth=0,
                   threshold=dict(line=dict(color="#f4ebe0", width=3), thickness=.85, value=meta))))
    return fig


def pagina_panel():
    encabezado("Panel", "Cómo va el negocio, de un vistazo.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    ventas, det, gas, prod = LS("ventas"), LS("detalle"), LS("gastos"), LP(False)
    cfg = CFG()
    comp = ventas[ventas.estado == "Completada"].copy()
    det_ok = det.merge(comp[["id", "fecha", "pago"]], left_on="venta_id", right_on="id", suffixes=("", "_v"))
    primera = datetime.strptime(comp.fecha.min(), "%Y-%m-%d").date() if not comp.empty else None
    d1, d2, op = elegir_periodo("panel", primera=primera)
    if d1 > d2:
        st.error("La fecha inicial no puede ser posterior a la final.")
        return
    R = resumen(comp, det_ok, gas, d1, d2)
    n = (d2 - d1).days + 1
    P = resumen(comp, det_ok, gas, d1 - timedelta(days=n), d1 - timedelta(days=1)) if op != "Todo" else None
    dl = lambda k: delta(R[k], P[k]) if P else ("", "")
    di, ci = dl("ingresos")
    du, cu = dl("neta")
    dp, cp = dl("pedidos")
    margen = (R["neta"] / R["ingresos"] * 100) if R["ingresos"] else 0
    tarjetas([
        ("Ingresos", bs(R["ingresos"]), di or "cobrado en ventas", C_MATCHA, ci),
        ("Utilidad bruta", bs(R["bruta"]), f"Costo de lo vendido: {bs(R['costos'])}", C_HIELO, ""),
        ("Gastos", bs(R["gastos"]), f"{len(R['g'])} registro(s)", C_FRUTILLA, ""),
        ("Utilidad neta", bs(R["neta"]), du or f"Margen neto {margen:.1f}%", C_CARAMELO, cu),
        ("Pedidos", f"{R['pedidos']:,}", dp or f"{R['unidades']} unidades", "#b79cf0", cp),
        ("Ticket promedio", bs(R["ticket"]), f"Descuentos: {bs(R['descuentos'])}", C_HIELO, ""),
    ])
    t1, t2, t3, t4 = st.tabs(["Resumen", "Productos", "Clientes y horarios", "Metas y ritmo"])
    v, d = R["v"].copy(), R["d"].copy()
    if len(v):
        v["f"] = pd.to_datetime(v.fecha)

    with t1:
        if R["pedidos"] == 0:
            st.info("No hay ventas en este período. Prueba con otro rango o registra una venta en **Vender**.")
        else:
            mensual = n > 62
            v["k"] = v.f.dt.to_period("M").dt.to_timestamp() if mensual else v.f
            serie = v.groupby("k").agg(ingresos=("total", "sum"), utilidad=("ganancia", "sum"))
            idx = pd.date_range(d1.replace(day=1), d2, freq="MS") if mensual else pd.date_range(d1, d2, freq="D")
            serie = serie.reindex(idx, fill_value=0)
            fig = go.Figure()
            fig.add_trace(go.Scatter(x=serie.index, y=serie.ingresos, name="Ingresos", mode="lines+markers",
                                     line=dict(color=C_MATCHA, width=3, shape="spline"), fill="tozeroy",
                                     fillcolor="rgba(166,209,90,.12)"))
            fig.add_trace(go.Scatter(x=serie.index, y=serie.utilidad, name="Utilidad", mode="lines+markers",
                                     line=dict(color=C_CARAMELO, width=3, shape="spline")))
            fig.update_layout(title="Ingresos y utilidad por " + ("mes" if mensual else "día"))
            fig.update_yaxes(tickprefix="Bs. ")
            grafico(fig, 360)
            g1, g2 = st.columns(2)
            pago = v.groupby("pago").total.sum()
            f2 = go.Figure(go.Pie(labels=pago.index, values=pago.values, hole=.55,
                                  marker=dict(colors=SECUENCIA, line=dict(color="#17110e", width=2)), textinfo="percent+label"))
            f2.update_layout(title="Cómo pagan tus clientes")
            with g1:
                grafico(f2, 330, False)
            cat = d.groupby("categoria").subtotal.sum()
            f3 = go.Figure(go.Pie(labels=cat.index, values=cat.values, hole=.55,
                                  marker=dict(colors=SECUENCIA[1:], line=dict(color="#17110e", width=2)), textinfo="percent+label"))
            f3.update_layout(title="Ventas brutas por categoría")
            with g2:
                grafico(f3, 330, False)
        _ins = LI()
        _ib = _ins[(_ins.stock <= _ins.stock_min) & _ins.activo] if len(_ins) else _ins
        if len(_ib):
            st.markdown("#### Insumos por reponer")
            st.dataframe(_ib[["nombre", "unidad", "stock", "stock_min"]].rename(columns={
                "nombre": "Insumo", "unidad": "Unidad", "stock": "Stock", "stock_min": "Mínimo"}),
                hide_index=True, width="stretch")
        _rp = pd.Series([_b(x) for x in (prod.usa_receta if "usa_receta" in prod.columns else [False] * len(prod))], index=prod.index)
        alertas = prod[(prod.stock <= prod.stock_min) & prod.activo & ~_rp]
        if len(alertas):
            st.markdown("#### Para reponer")
            a = alertas.assign(Estado=lambda x: x.stock.map(lambda s_: "🔴 Agotado" if s_ <= 0 else "🟠 Stock bajo"))
            st.dataframe(a[["nombre", "categoria", "stock", "stock_min", "Estado"]].rename(columns={
                "nombre": "Producto", "categoria": "Categoría", "stock": "Stock", "stock_min": "Mínimo"}),
                hide_index=True, width="stretch")

    with t2:
        if R["pedidos"] == 0:
            st.info("Sin ventas en este período.")
        else:
            t = d.groupby("producto").agg(Unidades=("cantidad", "sum"), Ingresos=("subtotal", "sum"),
                                          Costos=("costo_total", "sum")).reset_index()
            t["Utilidad"] = t.Ingresos - t.Costos
            t["Margen"] = t.Utilidad / t.Ingresos
            t = t.sort_values("Ingresos", ascending=False).reset_index(drop=True)
            t["Participación"] = t.Ingresos / t.Ingresos.sum()
            t["Acumulado"] = t.Participación.cumsum()
            t["Clase"] = clasificar_abc(t.set_index("producto").Ingresos).values
            estrella, mejor_margen = t.iloc[0], t.sort_values("Margen", ascending=False).iloc[0]
            tarjetas([("Producto estrella", estrella.producto, f"{bs(estrella.Ingresos)} · {estrella.Participación*100:.0f}% de las ventas", C_MATCHA, ""),
                      ("Mayor margen", mejor_margen.producto, f"{mejor_margen.Margen*100:.0f}% de margen", C_CARAMELO, ""),
                      ("Clase A (el 80%)", f"{(t.Clase == 'A').sum()} producto(s)", "sostienen tus ingresos", C_HIELO, "")])
            pareto = go.Figure()
            pareto.add_bar(x=t.producto, y=t.Ingresos, name="Ingresos", marker_color=C_MATCHA)
            pareto.add_trace(go.Scatter(x=t.producto, y=t.Acumulado * 100, name="% acumulado", yaxis="y2",
                                        mode="lines+markers", line=dict(color=C_FRUTILLA, width=3)))
            pareto.update_layout(title="Pareto: qué productos sostienen el negocio",
                                 yaxis2=dict(overlaying="y", side="right", range=[0, 105], ticksuffix="%",
                                             gridcolor="rgba(0,0,0,0)"))
            grafico(pareto, 380)
            g1, g2 = st.columns(2)
            top = t.sort_values("Ingresos")
            f1 = go.Figure(go.Bar(x=top.Ingresos, y=top.producto, orientation="h", marker_color=C_MATCHA,
                                  text=[f"{x:,.0f}" for x in top.Ingresos], textposition="outside"))
            f1.update_layout(title="Ingresos brutos por producto (Bs.)")
            with g1:
                grafico(f1, 340, False)
            f4 = go.Figure(go.Scatter(x=t.Unidades, y=t.Margen * 100, mode="markers+text", text=t.producto,
                                      textposition="top center",
                                      marker=dict(size=(t.Ingresos / t.Ingresos.max() * 40 + 10), color=C_CARAMELO,
                                                  line=dict(color="#17110e", width=1))))
            f4.update_layout(title="Volumen vs. margen (tamaño = ingresos)", xaxis_title="Unidades vendidas",
                             yaxis_title="Margen %")
            with g2:
                grafico(f4, 340, False)
            st.markdown("#### Rentabilidad por producto")
            st.dataframe(t[["producto", "Clase", "Unidades", "Ingresos", "Costos", "Utilidad", "Margen", "Participación"]]
                         .rename(columns={"producto": "Producto"}), hide_index=True, width="stretch",
                         column_config={"Ingresos": st.column_config.NumberColumn(format="Bs. %.2f"),
                                        "Costos": st.column_config.NumberColumn(format="Bs. %.2f"),
                                        "Utilidad": st.column_config.NumberColumn(format="Bs. %.2f"),
                                        "Margen": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
                                        "Participación": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1)})

    with t3:
        if R["pedidos"] == 0:
            st.info("Sin ventas en este período.")
        else:
            v["h"] = v.hora.str[:2].astype(int)
            v["dow"] = v.f.dt.dayofweek
            horas = list(range(6, 24))
            mat = v.pivot_table(index="h", columns="dow", values="id", aggfunc="count", fill_value=0)
            mat = mat.reindex(index=horas, columns=range(7), fill_value=0)
            hm = go.Figure(go.Heatmap(z=mat.values, x=DIAS, y=[f"{h:02d}h" for h in horas],
                                      colorscale=[[0, "#241a15"], [.5, "#6d8f2c"], [1, "#a6d15a"]],
                                      hovertemplate="%{x} %{y}: %{z} pedido(s)<extra></extra>", showscale=False))
            hm.update_layout(title="Mapa de calor: pedidos por hora y día")
            hm.update_yaxes(autorange="reversed")
            hm.update_xaxes(side="top")
            grafico(hm, 430, False)
            pico = mat.stack().idxmax()
            st.caption(f"Tu momento más fuerte: **{DIAS[pico[1]]} a las {pico[0]:02d}h**. "
                       "Refuerza personal y stock ahí; en las franjas oscuras, prueba una promoción.")
            g1, g2 = st.columns(2)
            hs = mat.sum(axis=1)
            f5 = go.Figure(go.Bar(x=[f"{h:02d}h" for h in hs.index], y=hs.values, marker_color=C_HIELO))
            f5.update_layout(title="Pedidos por hora")
            with g1:
                grafico(f5, 300, False)
            ds = mat.sum(axis=0)
            f6 = go.Figure(go.Bar(x=DIAS, y=ds.values, marker_color=C_FRUTILLA, text=ds.values, textposition="outside"))
            f6.update_layout(title="Pedidos por día de la semana")
            with g2:
                grafico(f6, 300, False)
            g3, g4 = st.columns(2)
            cli = v[~v.cliente.str.lower().isin(["mostrador", ""])].groupby("cliente").total.agg(["sum", "count"])
            if len(cli):
                cli = cli.sort_values("sum").tail(8)
                f7 = go.Figure(go.Bar(x=cli["sum"], y=cli.index, orientation="h", marker_color=C_CARAMELO,
                                      text=[f"{int(c)} pedido(s)" for c in cli["count"]], textposition="inside"))
                f7.update_layout(title="Tus mejores clientes (Bs.)")
                with g3:
                    grafico(f7, 320, False)
            else:
                g3.info("Cuando registres el nombre del cliente al vender, aquí verás quiénes compran más.")
            mod = v.groupby("modalidad").total.sum()
            f4 = go.Figure(go.Bar(x=mod.index, y=mod.values, marker_color=[C_HIELO, C_FRUTILLA][:len(mod)],
                                  text=[bs(x) for x in mod.values], textposition="outside"))
            f4.update_layout(title="Para llevar vs. para comer aquí")
            with g4:
                grafico(f4, 320, False)

    with t4:
        hoy = ahora().date()
        meta_d, meta_m = float(cfg.get("meta_diaria", 0) or 0) * factor_meta(), float(cfg.get("meta_mensual", 0) or 0) * factor_meta()
        hoy_s, mes_s = hoy.strftime("%Y-%m-%d"), hoy.strftime("%Y-%m")
        ing_hoy = comp[comp.fecha == hoy_s].total.sum()
        ing_mes = comp[comp.fecha.str[:7] == mes_s].total.sum()
        dias_mes = calendar.monthrange(hoy.year, hoy.month)[1]
        proyeccion = ing_mes / hoy.day * dias_mes
        restantes = dias_mes - hoy.day
        falta = max(meta_m - ing_mes, 0)
        tarjetas([("Hoy", bs(ing_hoy), f"meta diaria {bs(meta_d)}", C_MATCHA, ""),
                  ("Este mes", bs(ing_mes), f"día {hoy.day} de {dias_mes}", C_HIELO, ""),
                  ("Proyección del mes", bs(proyeccion), "si sigues a este ritmo", C_CARAMELO,
                   "sube" if proyeccion >= meta_m else "baja"),
                  ("Para llegar a la meta", bs(falta), f"{bs(falta / restantes)} por día" if restantes and falta else
                   ("¡meta lograda!" if not falta else "último día"), C_FRUTILLA, "")])
        g1, g2 = st.columns(2)
        with g1:
            grafico(medidor(ing_hoy, meta_d, "Meta de hoy", C_MATCHA), 280, False)
        with g2:
            grafico(medidor(ing_mes, meta_m, "Meta del mes", C_CARAMELO), 280, False)
        ant = (hoy.replace(day=1) - timedelta(days=1))
        def acumulado(anio, mes):
            m = comp[comp.fecha.str[:7] == f"{anio}-{mes:02d}"].copy()
            m["dia"] = m.fecha.str[8:10].astype(int)
            s_ = m.groupby("dia").total.sum().reindex(range(1, calendar.monthrange(anio, mes)[1] + 1), fill_value=0)
            return s_.cumsum()
        a_act, a_ant = acumulado(hoy.year, hoy.month), acumulado(ant.year, ant.month)
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=a_ant.index, y=a_ant.values, name=f"Mes anterior ({ant:%m/%Y})",
                                 line=dict(color="#7a6a5c", width=2, dash="dot")))
        fig.add_trace(go.Scatter(x=a_act.index[:hoy.day], y=a_act.values[:hoy.day], name=f"Este mes ({hoy:%m/%Y})",
                                 line=dict(color=C_MATCHA, width=4), fill="tozeroy", fillcolor="rgba(166,209,90,.10)"))
        if meta_m:
            fig.add_hline(y=meta_m, line=dict(color=C_CARAMELO, dash="dash"), annotation_text="Meta del mes")
        fig.update_layout(title="Ventas acumuladas: este mes vs. el anterior", xaxis_title="Día del mes")
        fig.update_yaxes(tickprefix="Bs. ")
        grafico(fig, 360)
        st.caption("Cambia tus metas en **Datos y respaldo → Metas y ajustes**.")



# =====================================================================
# INVENTARIO
# =====================================================================
# =====================================================================
# INSUMOS Y RECETAS
# =====================================================================
def ui_insumos_recetas(prod_todos):
    ins, rec, mins = LI(), L("recetas"), LS("mov_insumos")
    dias = int(CFG().get("dias_cobertura", 14) or 14)
    hoy_s = ahora().strftime("%Y-%m-%d")
    act = ins[ins.activo] if not ins.empty else ins
    en_alerta = int((act.stock <= act.stock_min).sum()) if len(act) else 0
    tarjetas([
        ("Insumos activos", f"{len(act)}", "leche, café, hielo, vasos…", C_HIELO, ""),
        ("Valor de insumos", bs((act.stock * act.costo).sum()) if len(act) else bs(0), "a costo", C_CARAMELO, ""),
        ("Insumos en alerta", f"{en_alerta}", "bajo el mínimo", C_FRUTILLA, "baja" if en_alerta else ""),
        ("Productos con receta", f"{rec.producto.nunique() if len(rec) else 0}", "descuentan insumos al vender", C_MATCHA, ""),
    ])
    s1, s2 = st.tabs(["Insumos", "Recetas y costo real"])

    with s1:
        if ins.empty:
            st.info("Crea tu primer insumo (leche, café, hielo, vasos…). Con recetas, cada venta los descuenta sola "
                    "y el costo de cada frappé se calcula exacto.")
        else:
            cin = db.calcular_cobertura_insumos(ins, mins, hoy_s, 30, dias)
            cin["Estado"] = cin.apply(lambda r: "🔴 Agotado" if r.stock <= 0 else
                                      ("🟠 Stock bajo" if r.stock <= r.stock_min else "🟢 OK"), axis=1)
            cin["Valor"] = cin.stock * cin.costo
            st.dataframe(cin[["insumo", "unidad", "stock", "stock_min", "Estado", "costo", "Valor", "por_dia", "cobertura", "sugerido"]]
                         .rename(columns={"insumo": "Insumo", "unidad": "Unidad", "stock": "Stock", "stock_min": "Mínimo",
                                          "costo": "Costo unit.", "por_dia": "Consumo/día", "cobertura": "Días de stock",
                                          "sugerido": "Comprar"}),
                         hide_index=True, width="stretch", column_config={
                "Stock": st.column_config.NumberColumn(format="%.1f"),
                "Costo unit.": st.column_config.NumberColumn(format="Bs. %.4f"),
                "Valor": st.column_config.NumberColumn(format="Bs. %.2f"),
                "Consumo/día": st.column_config.NumberColumn(format="%.1f"),
                "Días de stock": st.column_config.NumberColumn(format="%.1f"),
                "Comprar": st.column_config.NumberColumn(format="%.0f")})
        a, b = st.columns(2, gap="large")
        with a:
            st.markdown("##### Entrada, merma o conteo")
            if ins.empty:
                st.caption("Primero crea un insumo →")
            else:
                with st.form("form_mov_ins", clear_on_submit=True):
                    nom = st.selectbox("Insumo", ins.nombre.tolist())
                    tipo = st.radio("Qué pasó", ["Entrada", "Merma", "Ajuste"], horizontal=True,
                                    captions=["Compré", "Se perdió", "Conteo real"])
                    c1, c2 = st.columns(2)
                    cant = c1.number_input("Cantidad (en Ajuste: lo que hay realmente)", min_value=0.0, step=100.0)
                    costo_t = c2.number_input("Costo total pagado (Bs.) · solo Entrada", min_value=0.0, step=5.0,
                                              help="Actualiza el costo promedio del insumo y el de todas las recetas que lo usan.")
                    mot = st.text_input("Motivo", placeholder="Compra del sábado, se venció…")
                    if st.form_submit_button("Guardar movimiento", type="primary"):
                        try:
                            db.mover_insumo(eng, nom, tipo, cant, mot, costo_t if tipo == "Entrada" else None, suc=suc_w())
                            escrito()
                            auditar("mover_insumo", f"{nom} {tipo} {cant:g} {mot}")
                            st.session_state.msg = ("ok", f"Movimiento guardado: {tipo.lower()} de {nom}.")
                            st.rerun()
                        except NegocioError as e:
                            st.error(str(e))
        with b:
            st.markdown("##### Nuevo insumo")
            with st.form("form_nuevo_ins", clear_on_submit=True):
                nom = st.text_input("Nombre", placeholder="Leche entera")
                c1, c2 = st.columns(2)
                uni = c1.selectbox("Unidad", db.UNIDADES_INSUMO, help="g = gramos · ml = mililitros · unid = vasos, tapas…")
                mn = c2.number_input("Mínimo (alerta)", min_value=0.0, step=100.0)
                c3, c4 = st.columns(2)
                precio_p = c3.number_input("Precio del paquete (Bs.)", min_value=0.0, step=1.0, help="Ej.: 1 kg de café a Bs. 80")
                cont_p = c4.number_input("Contenido del paquete (en la unidad)", min_value=0.0, step=100.0, help="Ej.: 1000 (gramos)")
                stk = st.number_input("Stock inicial", min_value=0.0, step=100.0)
                if st.form_submit_button("Crear insumo", type="primary"):
                    try:
                        costo_u = (precio_p / cont_p) if cont_p > 0 else 0.0
                        db.crear_insumo(eng, nom, uni, stk, mn, costo_u, suc=suc_w())
                        escrito()
                        auditar("crear_insumo", f"{nom.strip()} ({uni}) costo/unid {costo_u:.4f}")
                        st.session_state.msg = ("ok", f"Insumo «{nom.strip()}» creado. Costo por {uni}: Bs. {costo_u:.4f}")
                        st.rerun()
                    except NegocioError as e:
                        st.error(str(e))
        if not ins.empty:
            with st.expander("Editar un insumo (costo, mínimo, activo)"):
                sel = st.selectbox("Insumo", ins.nombre.tolist(), key="ed_ins_sel")
                p = ins[ins.nombre == sel].iloc[0]
                with st.form(f"form_ed_ins_{sel}"):
                    c1, c2, c3 = st.columns(3)
                    uni = c1.selectbox("Unidad", db.UNIDADES_INSUMO, index=db.UNIDADES_INSUMO.index(p.unidad) if p.unidad in db.UNIDADES_INSUMO else 0)
                    cu = c2.number_input("Costo por unidad (Bs.)", min_value=0.0, value=float(p.costo), step=0.001, format="%.4f")
                    mn = c3.number_input("Mínimo", min_value=0.0, value=float(p.stock_min), step=100.0)
                    ac = st.checkbox("Activo", value=bool(p.activo))
                    if st.form_submit_button("Guardar cambios", type="primary"):
                        db.editar_insumo(eng, sel, uni, mn, cu, ac, suc=suc_w())
                        escrito()
                        auditar("editar_insumo", f"{sel}: costo {cu:.4f}, mínimo {mn:g}, activo {ac}")
                        st.session_state.msg = ("ok", f"«{sel}» actualizado; las recetas que lo usan se recalcularon.")
                        st.rerun()

    with s2:
        if prod_todos.empty or ins.empty:
            st.info("Para armar recetas necesitas al menos un producto y un insumo.")
            return
        sel = st.selectbox("Producto", prod_todos.nombre.tolist(), key="rec_sel")
        p = prod_todos[prod_todos.nombre == sel].iloc[0]
        actual = rec[rec.producto == sel][["insumo", "cantidad"]].rename(columns={"insumo": "Insumo", "cantidad": "Cantidad"})
        if actual.empty:
            actual = pd.DataFrame({"Insumo": pd.Series(dtype="str"), "Cantidad": pd.Series(dtype="float")})
        st.caption("Cuánto de cada insumo lleva **una** porción. Agrega filas con el + de la tabla.")
        ed = st.data_editor(actual.reset_index(drop=True), num_rows="dynamic", hide_index=True, width="stretch",
                            key=f"rec_ed_{sel}",
                            column_config={"Insumo": st.column_config.SelectboxColumn(options=ins.nombre.tolist(), required=True),
                                           "Cantidad": st.column_config.NumberColumn(min_value=0.0, format="%.2f", required=True)})
        ci, ui = ins.set_index("nombre").costo.to_dict(), ins.set_index("nombre").unidad.to_dict()
        filas = [(r.Insumo, float(r.Cantidad)) for r in ed.itertuples() if isinstance(r.Insumo, str) and pd.notna(r.Cantidad) and r.Cantidad > 0]
        costo = sum(q * ci.get(n_, 0) for n_, q in filas)
        precio = float(p.precio)
        margen = precio - costo
        tarjetas([("Costo de la receta", bs(costo), "por porción, con costos actuales", C_CARAMELO, ""),
                  ("Precio de venta", bs(precio), "", C_MATCHA, ""),
                  ("Margen", bs(margen), f"{(margen / precio * 100) if precio else 0:.0f}% del precio", C_HIELO,
                   "sube" if margen >= 0 else "baja")])
        if filas:
            det_ = pd.DataFrame([{"Insumo": n_, "Cantidad": f"{q:g} {ui.get(n_, '')}", "Costo": q * ci.get(n_, 0)} for n_, q in filas])
            fig = go.Figure(go.Pie(labels=det_.Insumo, values=det_.Costo, hole=.55,
                                   marker=dict(colors=SECUENCIA, line=dict(color="#17110e", width=2)), textinfo="percent+label"))
            fig.update_layout(title="¿En qué se va el costo?")
            grafico(fig, 280, False)
        b1, b2 = st.columns(2)
        if b1.button("Guardar receta", type="primary", width="stretch", disabled=not filas):
            try:
                c_ = db.guardar_receta(eng, sel, filas)
                escrito()
                auditar("guardar_receta", f"{sel}: {filas}")
                st.session_state.msg = ("ok", f"Receta de «{sel}» guardada. Costo por porción: {bs(c_)}.")
                st.rerun()
            except NegocioError as e:
                st.error(str(e))
        if bool(p.usa_receta) and b2.button("Quitar receta (volver a stock normal)", width="stretch"):
            db.quitar_receta(eng, sel)
            escrito()
            auditar("quitar_receta", sel)
            st.session_state.msg = ("ok", f"«{sel}» vuelve a controlarse por stock de producto.")
            st.rerun()
        por = db.calcular_porciones(prod_todos, ins, rec)
        if por:
            st.markdown("##### Porciones que puedes preparar hoy")
            st.dataframe(pd.DataFrame({"Producto": list(por), "Porciones disponibles": list(por.values())}),
                         hide_index=True, width="stretch")


def pagina_inventario():
    if st.session_state.get("suc_activa") == db.TODAS:
        return pagina_inventario_consolidado()
    encabezado("Inventario", "Existencias, reposición, mermas y cuánto ha bajado cada producto.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    mostrar_mensaje()
    prod_todos = LP(False)
    prod = prod_todos[[not _b(x) for x in (prod_todos.usa_receta if "usa_receta" in prod_todos.columns else [False] * len(prod_todos))]]
    mov = LS("movimientos")
    t1, t2, t_comp, t_ins, t3, t4, t5 = st.tabs(["Existencias", "Reponer o ajustar", "Compras sugeridas", "Insumos y recetas",
                                                  "Productos", "Kardex", "Reducción de stock"])

    with t1:
        if prod.empty:
            st.info("No hay productos todavía. Crea uno en la pestaña **Productos**.")
        else:
            act = prod[prod.activo]
            agot = int((act.stock <= 0).sum())
            bajo = int(((act.stock > 0) & (act.stock <= act.stock_min)).sum())
            tarjetas([
                ("Valor a costo", bs((act.stock * act.costo).sum()), "lo que invertiste en stock", C_CARAMELO, ""),
                ("Valor a precio de venta", bs((act.stock * act.precio).sum()), "si lo vendes todo", C_MATCHA, ""),
                ("Productos activos", f"{len(act)}", f"{len(prod) - len(act)} inactivo(s)", C_HIELO, ""),
                ("Stock bajo", f"{bajo}", "por debajo del mínimo", C_CARAMELO, "baja" if bajo else ""),
                ("Agotados", f"{agot}", "sin unidades", C_FRUTILLA, "baja" if agot else ""),
            ])
            vista = prod.assign(
                Estado=prod.apply(lambda r: "🔴 Agotado" if r.stock <= 0 else
                                  ("🟠 Stock bajo" if r.stock <= r.stock_min else "🟢 OK"), axis=1),
                Margen=lambda x: (x.precio - x.costo) / x.precio.where(x.precio > 0, 1),
                Valor=lambda x: x.stock * x.costo,
                Activo=lambda x: x.activo.map({True: "Sí", False: "No"}))
            cob_ = db.calcular_cobertura(prod, mov, ahora().strftime("%Y-%m-%d"), 30,
                                         int(CFG().get("dias_cobertura", 14) or 14)).set_index("producto")
            vista["Ventas/día"] = vista.nombre.map(cob_.por_dia).round(2)
            vista["Días de stock"] = vista.nombre.map(cob_.cobertura)
            vista = vista[["nombre", "categoria", "stock", "stock_min", "Estado", "Ventas/día", "Días de stock",
                           "costo", "precio", "Margen", "Valor", "Activo"]]
            st.dataframe(vista.rename(columns={
                "nombre": "Producto", "categoria": "Categoría", "stock": "Stock", "stock_min": "Mínimo",
                "costo": "Costo", "precio": "Precio"}), hide_index=True, width="stretch",
                column_config={
                    "Stock": st.column_config.ProgressColumn(format="%d", min_value=0,
                                                              max_value=int(max(prod.stock.max(), 1))),
                    "Días de stock": st.column_config.NumberColumn(format="%.1f", help="Cuántos días te dura el stock al ritmo de los últimos 30 días"),
                    "Costo": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Precio": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Margen": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
                    "Valor": st.column_config.NumberColumn("Valor a costo", format="Bs. %.2f")})

    with t2:
        if prod.empty:
            st.info("Primero crea un producto.")
        else:
            with st.form("form_mov", clear_on_submit=True):
                c1, c2 = st.columns([2, 1])
                nombre = c1.selectbox("Producto", prod.nombre.tolist())
                tipo = c2.radio("Qué pasó", ["Entrada", "Merma", "Ajuste"],
                                captions=["Compré / repuse", "Se perdió o venció", "Conteo físico"])
                c3, c4 = st.columns([1, 2])
                cant = c3.number_input("Cantidad (en Ajuste: el stock real que contaste)", min_value=0, step=1)
                motivo = c4.text_input("Motivo", placeholder="Compra a proveedor, derrame, conteo del domingo…")
                costo_tot = st.number_input("Costo total pagado en esta compra (Bs.) · opcional, solo para Entrada",
                                            min_value=0.0, step=5.0,
                                            help="Si lo llenas, el costo del producto se actualiza con el promedio ponderado "
                                                 "entre lo que ya tenías y lo que acabas de pagar.")
                if st.form_submit_button("Guardar movimiento", type="primary"):
                    try:
                        db.mover_stock(eng, nombre, tipo, int(cant), motivo, costo_tot if tipo == "Entrada" else None, suc=suc_w())
                        escrito()
                        auditar("mover_stock", repr((nombre, tipo, int(cant), motivo, costo_tot if tipo == "Entrada" else None,)))
                        st.session_state.msg = ("ok", f"Movimiento guardado: {tipo.lower()} de {nombre}.")
                        st.rerun()
                    except NegocioError as e:
                        st.error(str(e))
            st.caption("Las ventas descuentan el stock solas; no hace falta registrarlas aquí. "
                       "Cada movimiento queda en el Kardex y no se puede borrar.")

    with t_comp:
        dias_cob = int(CFG().get("dias_cobertura", 14) or 14)
        if prod.empty:
            st.info("Primero crea productos.")
        else:
            cob = db.calcular_cobertura(prod, mov, ahora().strftime("%Y-%m-%d"), 30, dias_cob)
            cob = cob[cob.producto.isin(set(prod[prod.activo].nombre))]
            pend = cob[(cob.sugerido > 0) | cob.prioridad.isin(["Urgente", "Alta"])].copy()
            tarjetas([("Productos por reponer", f"{(cob.sugerido > 0).sum()}", f"para cubrir {dias_cob} días", C_CARAMELO, ""),
                      ("Inversión sugerida", bs(cob.inversion.sum()), "a precio de costo", C_MATCHA, ""),
                      ("Urgentes o en alerta", f"{cob.prioridad.isin(['Urgente', 'Alta']).sum()}", "agotados o por agotarse", C_FRUTILLA, "")])
            if pend.empty:
                st.success("Todo bien surtido: ningún producto necesita compra por ahora. ✅")
            else:
                emoji = {"Urgente": "🔴 Urgente", "Alta": "🟠 Alta", "Media": "🟡 Media", "OK": "🟢 OK"}
                pend["o"] = pend.prioridad.map({"Urgente": 0, "Alta": 1, "Media": 2, "OK": 3})
                pend = pend.sort_values(["o", "producto"])
                tabla = pend.assign(Prioridad=pend.prioridad.map(emoji))[[
                    "producto", "Prioridad", "stock", "por_dia", "cobertura", "sugerido", "costo", "inversion"]].rename(columns={
                    "producto": "Producto", "stock": "Stock", "por_dia": "Ventas/día", "cobertura": "Días de stock",
                    "sugerido": "Comprar", "costo": "Costo unit.", "inversion": "Inversión"})
                st.dataframe(tabla, hide_index=True, width="stretch", column_config={
                    "Ventas/día": st.column_config.NumberColumn(format="%.2f"),
                    "Días de stock": st.column_config.NumberColumn(format="%.1f"),
                    "Costo unit.": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Inversión": st.column_config.NumberColumn(format="Bs. %.2f")})
                lista = pend[pend.sugerido > 0]
                texto = f"🛒 Lista de compras · {NEGOCIO}\n" + "\n".join(
                    f"- {r.producto}: {r.sugerido} unid." for r in lista.itertuples()) + f"\nInversión estimada: {bs(lista.inversion.sum())}"
                st.markdown("**Lista lista para enviar por WhatsApp**")
                st.code(texto, language=None)
                st.download_button("Descargar lista (CSV)", tabla.to_csv(index=False).encode("utf-8-sig"),
                                   file_name="lista_de_compras.csv", mime="text/csv", key="dl_compras")
            ins_c, mins_c = LI(), LS("mov_insumos")
            if len(ins_c):
                cin = db.calcular_cobertura_insumos(ins_c[ins_c.activo], mins_c, ahora().strftime("%Y-%m-%d"), 30, dias_cob)
                pi = cin[(cin.sugerido > 0) | cin.prioridad.isin(["Urgente", "Alta"])]
                if len(pi):
                    st.markdown("**Insumos por comprar**")
                    st.dataframe(pi[["insumo", "prioridad", "stock", "unidad", "por_dia", "cobertura", "sugerido", "inversion"]].rename(
                        columns={"insumo": "Insumo", "prioridad": "Prioridad", "stock": "Stock", "unidad": "Unidad",
                                 "por_dia": "Consumo/día", "cobertura": "Días de stock", "sugerido": "Comprar",
                                 "inversion": "Inversión"}), hide_index=True, width="stretch",
                        column_config={"Stock": st.column_config.NumberColumn(format="%.1f"),
                                      "Consumo/día": st.column_config.NumberColumn(format="%.1f"),
                                      "Días de stock": st.column_config.NumberColumn(format="%.1f"),
                                      "Comprar": st.column_config.NumberColumn(format="%.0f"),
                                      "Inversión": st.column_config.NumberColumn(format="Bs. %.2f")})
                    st.code("🛒 Insumos · " + NEGOCIO + "\n" + "\n".join(
                        f"- {r.insumo}: {r.sugerido:g} {r.unidad}" for r in pi[pi.sugerido > 0].itertuples()), language=None)
            st.caption(f"Se calcula con tu ritmo de venta de los últimos 30 días, para cubrir {dias_cob} días de stock. "
                       "Cambia ese objetivo en Datos y respaldo → Metas y ajustes.")

    with t_ins:
        ui_insumos_recetas(prod_todos)

    with t3:
        a, b = st.columns(2, gap="large")
        with a:
            st.markdown("##### Nuevo producto")
            with st.form("form_nuevo", clear_on_submit=True):
                nom = st.text_input("Nombre")
                cat = st.selectbox("Categoría", CATEGORIAS)
                c1, c2 = st.columns(2)
                pre = c1.number_input("Precio de venta (Bs.)", min_value=0.0, value=20.0, step=0.5)
                cos = c2.number_input("Costo (Bs.)", min_value=0.0, value=7.0, step=0.5)
                c3, c4 = st.columns(2)
                stk = c3.number_input("Stock inicial", min_value=0, value=20, step=1)
                mn = c4.number_input("Stock mínimo (alerta)", min_value=0, value=5, step=1)
                if st.form_submit_button("Crear producto", type="primary"):
                    try:
                        db.crear_producto(eng, nom, cat, pre, cos, stk, mn, suc=suc_w())
                        escrito()
                        auditar("crear_producto", repr((nom, cat, pre, cos, stk, mn,)))
                        st.session_state.msg = ("ok", f"Producto «{nom.strip()}» creado.")
                        st.rerun()
                    except NegocioError as e:
                        st.error(str(e))
        with b:
            st.markdown("##### Editar producto")
            if prod_todos.empty:
                st.caption("Aún no hay productos para editar.")
            else:
                sel = st.selectbox("Producto", prod_todos.nombre.tolist(), key="ed_sel")
                p = prod_todos[prod_todos.nombre == sel].iloc[0]
                with st.form(f"form_edit_{sel}"):
                    cat = st.selectbox("Categoría", CATEGORIAS,
                                       index=CATEGORIAS.index(p.categoria) if p.categoria in CATEGORIAS else 0)
                    c1, c2 = st.columns(2)
                    pre = c1.number_input("Precio (Bs.)", min_value=0.0, value=float(p.precio), step=0.5)
                    cos = c2.number_input("Costo (Bs.)", min_value=0.0, value=float(p.costo), step=0.01,
                                          disabled=_b(p.usa_receta),
                                          help="Los productos con receta toman su costo de los insumos." if _b(p.usa_receta) else None)
                    mn = st.number_input("Stock mínimo (alerta)", min_value=0, value=int(p.stock_min), step=1)
                    act = st.checkbox("Activo (se muestra en Vender)", value=bool(p.activo))
                    st.caption(f"Stock actual: {int(p.stock)}. Para cambiarlo usa «Reponer o ajustar».")
                    if st.form_submit_button("Guardar cambios", type="primary"):
                        db.editar_producto(eng, sel, cat, pre, cos, mn, act, suc=suc_w())
                        escrito()
                        auditar("editar_producto", repr((sel, cat, pre, cos, mn, act,)))
                        st.session_state.msg = ("ok", f"«{sel}» actualizado. Las ventas pasadas no cambian.")
                        st.rerun()

    with t4:
        if mov.empty:
            st.info("Aún no hay movimientos.")
        else:
            f1, f2, f3 = st.columns(3)
            ps = f1.multiselect("Producto", sorted(mov.producto.unique()))
            ts = f2.multiselect("Tipo", db.TIPOS_MOV)
            rg = f3.date_input("Fechas", value=(), format="DD/MM/YYYY", key="kardex_f")
            m = mov.sort_values("id", ascending=False)
            if ps:
                m = m[m.producto.isin(ps)]
            if ts:
                m = m[m.tipo.isin(ts)]
            if isinstance(rg, (list, tuple)) and len(rg) == 2:
                m = m[(m.fecha >= rg[0].strftime("%Y-%m-%d")) & (m.fecha <= rg[1].strftime("%Y-%m-%d"))]
            st.dataframe(m[["fecha", "hora", "producto", "tipo", "cantidad", "stock_resultante", "motivo", "referencia"]]
                         .rename(columns={"fecha": "Fecha", "hora": "Hora", "producto": "Producto", "tipo": "Tipo",
                                          "cantidad": "Cantidad", "stock_resultante": "Stock resultante",
                                          "motivo": "Motivo", "referencia": "Ref."}),
                         hide_index=True, width="stretch")

    with t5:
        if prod.empty or mov.empty:
            st.info("Cuando haya movimientos de stock verás aquí cuánto bajó cada producto.")
        else:
            d1, d2, _ = elegir_periodo("red", ("7 días", "30 días", "Este mes", "Personalizado"))
            r = db.calcular_reduccion(prod, mov, d1.strftime("%Y-%m-%d"), d2.strftime("%Y-%m-%d"))
            base = (r.stock_inicio + r.entradas).sum()
            tarjetas([
                ("Unidades vendidas (netas)", f"{int(r.ventas.sum()):,}", "ventas menos anulaciones", C_MATCHA, ""),
                ("Mermas y ajustes", f"{int(r.mermas.sum()):,}", "unidades perdidas o corregidas", C_FRUTILLA, ""),
                ("Reducción total", f"{int(r.reduccion.sum()):,}", "unidades que salieron", C_CARAMELO, ""),
                ("Reducción sobre lo disponible", f"{(r.reduccion.sum() / base * 100) if base else 0:.1f}%",
                 "de lo que había al inicio + entradas", C_HIELO, ""),
            ])
            fig = go.Figure()
            fig.add_bar(y=r.producto, x=r.stock_inicio, name="Stock al inicio", orientation="h", marker_color=C_CARAMELO)
            fig.add_bar(y=r.producto, x=r.stock_cierre, name="Stock al cierre", orientation="h", marker_color=C_MATCHA)
            fig.update_layout(title="Stock: inicio vs. cierre del período", barmode="group")
            fig.update_yaxes(autorange="reversed")
            grafico(fig, max(300, 70 * len(r)))
            c1, c2 = st.columns(2)
            f2 = go.Figure()
            f2.add_bar(x=r.producto, y=r.ventas, name="Ventas netas", marker_color=C_MATCHA)
            f2.add_bar(x=r.producto, y=r.mermas, name="Mermas y ajustes", marker_color=C_FRUTILLA)
            f2.update_layout(title="¿Por qué salió el stock?", barmode="stack")
            with c1:
                grafico(f2, 340)
            f3 = go.Figure(go.Bar(x=r.producto, y=r.pct_reduccion * 100, marker_color=C_HIELO,
                                  text=[f"{x*100:.0f}%" for x in r.pct_reduccion], textposition="outside"))
            f3.update_layout(title="% de reducción por producto")
            f3.update_yaxes(ticksuffix="%")
            with c2:
                grafico(f3, 340, False)
            st.dataframe(r[["producto", "categoria", "stock_inicio", "entradas", "ventas", "mermas",
                            "stock_cierre", "reduccion", "pct_reduccion", "stock_actual", "estado"]].rename(columns={
                "producto": "Producto", "categoria": "Categoría", "stock_inicio": "Stock inicio",
                "entradas": "Entradas", "ventas": "Ventas netas", "mermas": "Mermas y ajustes",
                "stock_cierre": "Stock cierre", "reduccion": "Reducción", "pct_reduccion": "% reducción",
                "stock_actual": "Stock actual", "estado": "Estado"}), hide_index=True, width="stretch",
                column_config={"% reducción": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1)})



# =====================================================================
# VENTAS
# =====================================================================
def pagina_ventas():
    encabezado("Ventas", "Historial completo. Las ventas no se borran: se anulan y el stock vuelve.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    mostrar_mensaje()
    ventas = LS("ventas")
    if ventas.empty:
        st.info("Todavía no hay ventas. Registra la primera en **Vender**.")
        return
    primera = datetime.strptime(ventas.fecha.min(), "%Y-%m-%d").date()
    d1, d2, _ = elegir_periodo("ventas", primera=primera, defecto="30 días")
    f1, f2, f3 = st.columns(3)
    est = f1.multiselect("Estado", ["Completada", "Anulada"], default=["Completada", "Anulada"])
    pag = f2.multiselect("Pago", sorted(ventas.pago.dropna().unique()))
    txt = f3.text_input("Cliente", placeholder="Buscar por nombre…")
    v = ventas[(ventas.fecha >= d1.strftime("%Y-%m-%d")) & (ventas.fecha <= d2.strftime("%Y-%m-%d"))
               & ventas.estado.isin(est)]
    if pag:
        v = v[v.pago.isin(pag)]
    if txt:
        v = v[v.cliente.str.contains(txt, case=False, regex=False)]
    v = v.sort_values("id", ascending=False)
    ok = v[v.estado == "Completada"]
    tarjetas([("Pedidos", f"{len(ok):,}", f"{len(v) - len(ok)} anulado(s)", C_HIELO, ""),
              ("Ingresos", bs(ok.total.sum()), "completadas", C_MATCHA, ""),
              ("Utilidad bruta", bs(ok.ganancia.sum()), "ingresos − costo", C_CARAMELO, "")])
    st.dataframe(v[["id", "fecha", "hora", "cliente", "modalidad", "pago", "descuento", "total", "costo", "ganancia", "estado"]]
                 .rename(columns={"id": "Pedido", "fecha": "Fecha", "hora": "Hora", "cliente": "Cliente",
                                  "modalidad": "Modalidad", "pago": "Pago", "descuento": "Descuento", "total": "Total", "costo": "Costo",
                                  "ganancia": "Utilidad", "estado": "Estado"}),
                 hide_index=True, width="stretch",
                 column_config={k: st.column_config.NumberColumn(format="Bs. %.2f") for k in ["Descuento", "Total", "Costo", "Utilidad"]})

    if v.empty:
        return
    st.markdown("#### Detalle de un pedido")
    ids = v.id.tolist()
    sel = st.selectbox("Pedido", ids, format_func=lambda i: f"#{i} · {v[v.id == i].iloc[0].fecha} · "
                       f"{v[v.id == i].iloc[0].cliente} · {bs(v[v.id == i].iloc[0].total)}")
    fila = v[v.id == sel].iloc[0]
    dets = LS("detalle")
    dets = dets[dets.venta_id == sel]
    a, b = st.columns([1, 1], gap="large")
    with a:
        txt = ticket_texto(fila.to_dict(), dets.to_dict("records"))
        ticket_acciones(txt, f"h{sel}", f"ticket_{sel}.txt")
    with b:
        if fila.estado == "Anulada":
            st.warning(f"Anulada el {fila.anulada_en}. Motivo: {fila.motivo_anulacion}")
        else:
            with st.form("form_anular"):
                st.markdown("**Anular este pedido**")
                st.caption("El stock de los productos vuelve al inventario y el pedido deja de sumar en los reportes.")
                mot = st.text_input("Motivo (obligatorio)")
                conf = st.checkbox("Confirmo que quiero anular este pedido")
                if st.form_submit_button("Anular pedido"):
                    if not conf:
                        st.warning("Marca la casilla de confirmación.")
                    else:
                        try:
                            db.anular_venta(eng, int(sel), mot)
                            escrito()
                            auditar("anular_venta", repr((int(sel), mot,)))
                            st.session_state.msg = ("ok", f"Pedido #{sel} anulado y stock devuelto.")
                            st.rerun()
                        except NegocioError as e:
                            st.error(str(e))



# =====================================================================
# GASTOS
# =====================================================================
def pagina_gastos():
    encabezado("Gastos", "Alquiler, insumos, sueldos… para que la utilidad neta sea real.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    mostrar_mensaje()
    if exigir_sucursal("registrar gastos"):
        return
    st.info("💡 No registres aquí la compra de lo que luego vendes (leche, café, frappés ya hechos): "
            "eso ya se cuenta como **costo de lo vendido** cuando vendes. Aquí van alquiler, sueldos, servicios, marketing…")
    gas = LS("gastos")
    with st.form("form_gasto", clear_on_submit=True):
        c1, c2, c3, c4, c5 = st.columns([1, 2, 1.3, 1, 1.2])
        fecha = c1.date_input("Fecha", value=ahora().date(), format="DD/MM/YYYY")
        concepto = c2.text_input("Concepto", placeholder="Compra de leche, alquiler de diciembre…")
        categoria = c3.selectbox("Categoría", CATEGORIAS_GASTO)
        monto = c4.number_input("Monto (Bs.)", min_value=0.0, step=5.0)
        pago_g = c5.selectbox("Pagado en", ["Efectivo", "Transferencia", "Tarjeta"])
        if st.form_submit_button("Registrar gasto", type="primary"):
            try:
                db.registrar_gasto(eng, fecha, concepto, categoria, monto, "", pago_g, suc=suc_w())
                escrito()
                st.session_state.msg = ("ok", "Gasto registrado.")
                st.rerun()
            except NegocioError as e:
                st.error(str(e))
    if gas.empty:
        st.info("Aún no registraste gastos.")
        return
    gas["mes"] = gas.fecha.str[:7]
    mes_act = ahora().strftime("%Y-%m")
    tarjetas([("Gastos de este mes", bs(gas[gas.mes == mes_act].monto.sum()), mes_act, C_FRUTILLA, ""),
              ("Gastos acumulados", bs(gas.monto.sum()), f"{len(gas)} registros", C_CARAMELO, "")])
    c1, c2 = st.columns(2)
    por_cat = gas.groupby("categoria").monto.sum()
    f1 = go.Figure(go.Pie(labels=por_cat.index, values=por_cat.values, hole=.55,
                          marker=dict(colors=SECUENCIA, line=dict(color="#17110e", width=2)), textinfo="percent+label"))
    f1.update_layout(title="Gastos por categoría")
    with c1:
        grafico(f1, 320, False)
    por_mes = gas.groupby("mes").monto.sum()
    f2 = go.Figure(go.Bar(x=por_mes.index, y=por_mes.values, marker_color=C_FRUTILLA,
                          text=[f"{x:,.0f}" for x in por_mes.values], textposition="outside"))
    f2.update_layout(title="Gastos por mes (Bs.)")
    with c2:
        grafico(f2, 320, False)
    st.dataframe(gas.sort_values(["fecha", "id"], ascending=False)[["id", "fecha", "concepto", "categoria", "pago", "monto"]]
                 .rename(columns={"id": "N°", "fecha": "Fecha", "concepto": "Concepto", "categoria": "Categoría",
                                  "pago": "Pagado en", "monto": "Monto"}), hide_index=True, width="stretch",
                 column_config={"Monto": st.column_config.NumberColumn(format="Bs. %.2f")})
    with st.expander("Eliminar un gasto registrado por error"):
        gid = st.selectbox("Gasto", gas.sort_values("id", ascending=False).id.tolist(),
                           format_func=lambda i: f"N° {i} · {gas[gas.id == i].iloc[0].fecha} · "
                           f"{gas[gas.id == i].iloc[0].concepto} · {bs(gas[gas.id == i].iloc[0].monto)}")
        if st.checkbox("Confirmo eliminar este gasto") and st.button("Eliminar gasto"):
            db.eliminar_gasto(eng, gid)
            escrito()
            auditar("eliminar_gasto", repr((gid,)))
            st.session_state.msg = ("ok", "Gasto eliminado.")
            st.rerun()



# =====================================================================
# SUCURSALES: comparativo, stock por sucursal, traspasos y administración
# =====================================================================
def matriz_stock(activas):
    """Productos (sin receta) x sucursales: stock y mínimos."""
    cols, mins = {}, {}
    for s_ in activas:
        p = _LP(False, s_)
        p = p[[(_b(a) and not _b(r)) for a, r in zip(p.activo, p.usa_receta)]]
        cols[s_] = p.set_index("nombre").stock
        mins[s_] = p.set_index("nombre").stock_min
    mat = pd.DataFrame(cols).fillna(0).astype(int)
    mn = pd.DataFrame(mins).reindex(mat.index).fillna(0).astype(int)
    mat.index.name = mn.index.name = "Producto"
    return mat, mn


def estilo_matriz(mat, mn):
    def pinta(col):
        return ["background-color:rgba(224,86,127,.35)" if v <= 0 else
                ("background-color:rgba(224,164,88,.30)" if v <= mn.loc[i, col.name] else "")
                for i, v in col.items()]
    cols = [c for c in mat.columns if c != "Total"]
    return mat.style.apply(pinta, subset=cols)


def sugerir_traspasos(mat, mn):
    """Heurística simple: si una sucursal está en su mínimo y otra tiene más del doble del mínimo, sugiere mover."""
    filas = []
    for prod_ in mat.index:
        falta = [(s_, max(mn.loc[prod_, s_] * 2 - mat.loc[prod_, s_], 1)) for s_ in mat.columns
                 if mat.loc[prod_, s_] <= mn.loc[prod_, s_]]
        sobra = sorted([(s_, mat.loc[prod_, s_] - mn.loc[prod_, s_] * 2) for s_ in mat.columns
                        if mat.loc[prod_, s_] - mn.loc[prod_, s_] * 2 > 0], key=lambda x: -x[1])
        for dest, need in falta:
            for k, (orig, exc) in enumerate(sobra):
                if exc > 0 and orig != dest:
                    q = int(min(need, exc))
                    if q > 0:
                        filas.append(dict(Producto=prod_, Desde=orig, Hacia=dest, Cantidad=q))
                        sobra[k] = (orig, exc - q)
                    break
    return pd.DataFrame(filas)


def pagina_sucursales():
    encabezado("Sucursales", "Un solo sistema, varias tiendas: ventas, stock y caja de cada una, todo conectado.")
    mostrar_mensaje()
    if not ONLINE:
        aviso_sin_conexion()
        return
    todas = db.listar_sucursales(eng, solo_activas=False)
    activas = todas[todas.activa].nombre.tolist()
    t1, t2, t3 = st.tabs(["Comparativo", "Stock y traspasos", "Administrar"])

    with t1:
        if len(activas) < 2:
            st.info("Hoy tienes **1 sucursal**. Cuando crees la segunda (pestaña **Administrar**) verás aquí el comparativo.")
        else:
            ventas, gas = L("ventas"), L("gastos")
            comp = ventas[ventas.estado == "Completada"]
            primera = datetime.strptime(comp.fecha.min(), "%Y-%m-%d").date() if not comp.empty else None
            d1, d2, _ = elegir_periodo("suc", primera=primera)
            a, b = d1.strftime("%Y-%m-%d"), d2.strftime("%Y-%m-%d")
            v = comp[(comp.fecha >= a) & (comp.fecha <= b)]
            g = gas[(gas.fecha >= a) & (gas.fecha <= b)]
            filas = []
            for s_ in activas:
                vs, gs = v[v.sucursal.fillna(db.SUC_DEFECTO) == s_], g[g.sucursal.fillna(db.SUC_DEFECTO) == s_]
                ing, cos, gas_s = vs.total.sum(), vs.costo.sum(), gs.monto.sum()
                filas.append(dict(Sucursal=s_, Pedidos=len(vs), Ingresos=ing, Costos=cos, Gastos=gas_s,
                                  Utilidad=ing - cos - gas_s, Margen=((ing - cos - gas_s) / ing) if ing else 0,
                                  Ticket=(ing / len(vs)) if len(vs) else 0))
            t = pd.DataFrame(filas)
            tot = t.Ingresos.sum()
            t["Participación"] = t.Ingresos / tot if tot else 0
            if tot == 0:
                st.info("Aún no hay ventas en este período.")
            else:
                lider = t.sort_values("Ingresos", ascending=False).iloc[0]
                mejor = t.sort_values("Margen", ascending=False).iloc[0]
                tarjetas([("Ingresos de todas", bs(tot), f"{len(activas)} sucursales", C_MATCHA, ""),
                          ("Utilidad neta total", bs(t.Utilidad.sum()), "después de costos y gastos", C_CARAMELO, ""),
                          ("Vende más", lider.Sucursal, bs(lider.Ingresos), C_HIELO, ""),
                          ("Mejor margen", mejor.Sucursal, f"{mejor.Margen*100:.0f}% neto", "#b79cf0", "")])
                g1, g2 = st.columns(2)
                f1 = go.Figure()
                f1.add_bar(x=t.Sucursal, y=t.Ingresos, name="Ingresos", marker_color=C_MATCHA)
                f1.add_bar(x=t.Sucursal, y=t.Utilidad, name="Utilidad neta", marker_color=C_CARAMELO)
                f1.update_layout(title="Ingresos y utilidad por sucursal", barmode="group")
                f1.update_yaxes(tickprefix="Bs. ")
                with g1:
                    grafico(f1, 340)
                f2 = go.Figure(go.Pie(labels=t.Sucursal, values=t.Ingresos, hole=.55,
                                      marker=dict(colors=SECUENCIA, line=dict(color="#17110e", width=2)), textinfo="percent+label"))
                f2.update_layout(title="¿Cómo se reparte el negocio?")
                with g2:
                    grafico(f2, 340, False)
                v2 = v.copy()
                v2["f"] = pd.to_datetime(v2.fecha)
                f3 = go.Figure()
                for i_, s_ in enumerate(activas):
                    ser = v2[v2.sucursal.fillna(db.SUC_DEFECTO) == s_].groupby("f").total.sum().reindex(
                        pd.date_range(d1, d2, freq="D"), fill_value=0)
                    f3.add_trace(go.Scatter(x=ser.index, y=ser.values, name=s_, mode="lines",
                                            line=dict(color=SECUENCIA[i_ % len(SECUENCIA)], width=3, shape="spline")))
                f3.update_layout(title="Ventas diarias por sucursal")
                f3.update_yaxes(tickprefix="Bs. ")
                grafico(f3, 340)
                st.dataframe(t, hide_index=True, width="stretch", column_config={
                    "Ingresos": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Costos": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Gastos": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Utilidad": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Ticket": st.column_config.NumberColumn(format="Bs. %.2f"),
                    "Margen": st.column_config.ProgressColumn(format="percent", min_value=-0.2, max_value=1),
                    "Participación": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1)})

    with t2:
        mat, mn = matriz_stock(activas)
        if mat.empty:
            st.info("Aún no hay productos con stock para comparar.")
        else:
            mat["Total"] = mat.sum(axis=1)
            costo = LP_global_costos()
            tarjetas([("Valor total a costo", bs(sum(int(mat.loc[p_, "Total"]) * costo.get(p_, 0) for p_ in mat.index)),
                       "sumando todas las sucursales", C_CARAMELO, ""),
                      ("Faltan en alguna sucursal", f"{int(((mat.drop(columns='Total') <= mn).any(axis=1)).sum())}",
                       "productos en su mínimo o agotados", C_FRUTILLA, "")])
            st.caption("Rojo = agotado · naranja = en el mínimo de esa sucursal.")
            st.dataframe(estilo_matriz(mat, mn), width="stretch")
            sug = sugerir_traspasos(mat.drop(columns="Total"), mn)
            if len(sug):
                st.markdown("##### 💡 Traspasos sugeridos")
                st.dataframe(sug, hide_index=True, width="stretch")
        st.markdown("##### Hacer un traspaso")
        if len(activas) < 2:
            st.caption("Necesitas al menos 2 sucursales activas.")
        else:
            with st.form("form_traspaso", clear_on_submit=True):
                p_all = LP_catalogo()
                i_all = L("insumos")
                nombres_ = sorted(set(p_all[[not _b(x) for x in p_all.usa_receta]].nombre.tolist() + i_all.nombre.tolist()))
                item_ = st.selectbox("Producto o insumo", nombres_)
                c3, c4, c5 = st.columns(3)
                ori = c3.selectbox("Sale de", activas)
                des = c4.selectbox("Llega a", activas, index=1 if len(activas) > 1 else 0)
                cant = c5.number_input("Cantidad", min_value=0.0, step=1.0)
                nota = st.text_input("Nota (opcional)", placeholder="Refuerzo para el fin de semana")
                if st.form_submit_button("Traspasar", type="primary"):
                    try:
                        es_ins = item_ in set(i_all.nombre)
                        db.traspasar(eng, "insumo" if es_ins else "producto", item_, cant, ori, des, nota, ROL)
                        escrito()
                        auditar("traspaso", f"{item_} x{cant:g}: {ori} → {des}")
                        st.session_state.msg = ("ok", f"Traspaso hecho: {cant:g} de {item_}, de {ori} a {des}.")
                        st.rerun()
                    except NegocioError as e:
                        st.error(str(e))
        hist = L("traspasos")
        if len(hist):
            st.markdown("##### Últimos traspasos")
            st.dataframe(hist.sort_values("id", ascending=False).head(40)[[
                "momento", "origen", "destino", "tipo", "item", "cantidad", "nota", "usuario"]].rename(columns={
                "momento": "Momento", "origen": "Sale de", "destino": "Llega a", "tipo": "Tipo", "item": "Ítem",
                "cantidad": "Cantidad", "nota": "Nota", "usuario": "Usuario"}), hide_index=True, width="stretch")

    with t3:
        st.dataframe(todas.rename(columns={"nombre": "Sucursal", "direccion": "Dirección", "telefono": "Teléfono",
                                           "activa": "Activa", "creada": "Creada", "tiene_pin": "PIN de cajero"}),
                     hide_index=True, width="stretch")
        a, b = st.columns(2, gap="large")
        with a:
            st.markdown("##### Nueva sucursal")
            with st.form("form_nueva_suc", clear_on_submit=True):
                nom = st.text_input("Nombre", placeholder="Sucursal Norte")
                dire = st.text_input("Dirección")
                tel = st.text_input("Teléfono")
                pin = st.text_input("PIN del cajero (mínimo 4)", type="password",
                                    help="Con este PIN el cajero entra directo a esta sucursal y solo ve Vender y Caja.")
                if st.form_submit_button("Crear sucursal", type="primary"):
                    try:
                        db.crear_sucursal(eng, nom, dire, tel, pin)
                        escrito()
                        auditar("crear_sucursal", nom.strip())
                        st.session_state.msg = ("ok", f"Sucursal «{nom.strip()}» creada. Ahora reparte stock con un traspaso o una entrada.")
                        st.rerun()
                    except NegocioError as e:
                        st.error(str(e))
        with b:
            st.markdown("##### Editar sucursal")
            sel = st.selectbox("Sucursal", todas.nombre.tolist(), key="ed_suc")
            f_ = todas[todas.nombre == sel].iloc[0]
            with st.form(f"form_ed_suc_{sel}"):
                dire = st.text_input("Dirección", value=f_.direccion or "")
                tel = st.text_input("Teléfono", value=f_.telefono or "")
                act = st.checkbox("Activa", value=bool(f_.activa))
                pin = st.text_input("Nuevo PIN del cajero (déjalo vacío para no cambiarlo)", type="password")
                if st.form_submit_button("Guardar cambios", type="primary"):
                    try:
                        db.editar_sucursal(eng, sel, dire, tel, act, pin or None)
                        escrito()
                        auditar("editar_sucursal", f"{sel} activa={act} pin_cambiado={bool(pin)}")
                        st.session_state.msg = ("ok", f"«{sel}» actualizada.")
                        st.rerun()
                    except NegocioError as e:
                        st.error(str(e))
        st.caption("Para que los PIN de cajero funcionen, define también `APP_PIN` (tu PIN de dueño) en Secrets. "
                   "Todas las sucursales comparten el catálogo, los precios y las recetas; cada una tiene su propio stock, caja y ventas.")


def LP_catalogo():
    return _LP(False, db.TODAS)


def LP_global_costos():
    p = _LP(False, db.TODAS)
    return p.set_index("nombre").costo.to_dict()


def pagina_inventario_consolidado():
    encabezado("Inventario", "Vista de todas las sucursales (solo lectura). Elige una sucursal para registrar movimientos.")
    mostrar_mensaje()
    if not ONLINE:
        aviso_sin_conexion()
        return
    activas = db.listar_sucursales(eng).nombre.tolist()
    mat, mn = matriz_stock(activas)
    if mat.empty:
        st.info("Aún no hay productos.")
        return
    mat["Total"] = mat.sum(axis=1)
    costo = LP_global_costos()
    sin = int(((mat.drop(columns="Total") <= 0).any(axis=1)).sum())
    tarjetas([("Valor a costo (todas)", bs(sum(int(mat.loc[p_, "Total"]) * costo.get(p_, 0) for p_ in mat.index)), "stock de productos", C_CARAMELO, ""),
              ("Productos", f"{len(mat)}", f"en {len(activas)} sucursales", C_HIELO, ""),
              ("Agotados en alguna sucursal", f"{sin}", "revisa los traspasos", C_FRUTILLA, "baja" if sin else "")])
    st.caption("Rojo = agotado · naranja = en el mínimo de esa sucursal.")
    st.dataframe(estilo_matriz(mat, mn), width="stretch")
    sug = sugerir_traspasos(mat.drop(columns="Total"), mn)
    if len(sug):
        st.markdown("##### 💡 Traspasos sugeridos")
        st.dataframe(sug, hide_index=True, width="stretch")
        st.caption("Hazlos en 🏬 Sucursales → Stock y traspasos.")
    ins = L("insumos")
    if len(ins):
        cols = {s_: _LI(s_).set_index("nombre").stock for s_ in activas}
        mi = pd.DataFrame(cols).fillna(0)
        mi["Total"] = mi.sum(axis=1)
        st.markdown("##### Insumos por sucursal")
        st.dataframe(mi.round(1), width="stretch")


# =====================================================================
# CONEXIÓN A SUPABASE (asistente)
# =====================================================================
def ui_conexion_nube():
    with st.expander("☁️ Conectar con Supabase (asistente paso a paso)", expanded=(MODO != "nube")):
        if MODO == "nube":
            st.success("Ya estás conectado a una base en la nube. Tus datos sobreviven a reinicios y todas tus sucursales ven lo mismo.")
        else:
            st.warning("Hoy usas la base **local**. En Streamlit Cloud esos archivos se borran al reiniciar y las sucursales "
                       "no se verían entre sí. Conecta Supabase para que todo quede guardado y compartido.")
        st.markdown("""
1. Entra a **supabase.com** → **New project**. Elige un nombre, una región cercana (por ejemplo *South America*) y **guarda la contraseña**.
2. Dentro del proyecto toca **Connect** (arriba) → pestaña **Session pooler** y copia **Host**, **Port** y **User**.
   Usa *Session pooler* y no *Direct connection*: Streamlit Cloud solo funciona con el primero.
3. Pega los datos aquí abajo y toca **Probar conexión**. Si dice ✅, copia el texto de **Secrets** que te muestro.
""")
        c1, c2 = st.columns(2)
        host = c1.text_input("Host", placeholder="aws-0-sa-east-1.pooler.supabase.com", key="nb_host")
        puerto = c2.selectbox("Puerto", [5432, 6543], help="5432 = Session pooler (recomendado)", key="nb_port")
        usuario = c1.text_input("Usuario", placeholder="postgres.abcdefghijklmnop", key="nb_user")
        clave = c2.text_input("Contraseña de la base", type="password", key="nb_pass")
        base = st.text_input("Base de datos", value="postgres", key="nb_db")
        pegada = st.text_input("…o pega aquí la URL completa (opcional)", type="password", key="nb_url",
                               placeholder="postgresql://usuario:clave@host:5432/postgres")
        if st.button("Probar conexión", key="nb_probar"):
            try:
                url = pegada.strip() or db.construir_url(host, puerto, usuario, clave, base)
                if not pegada.strip() and not (host and usuario and clave):
                    st.error("Completa host, usuario y contraseña (o pega la URL completa).")
                else:
                    with st.spinner("Conectando…"):
                        st.session_state.nb_res = db.probar_conexion(url)
                        st.session_state.nb_url_ok = url
            except Exception as e:  # noqa: BLE001
                st.error(f"No se pudo armar la URL: {e}")
        res = st.session_state.get("nb_res")
        if res:
            if not res["ok"]:
                st.error(f"No conecta: {res['error']}")
                st.caption("Revisa la contraseña, que sea *Session pooler* y que el usuario tenga la forma `postgres.xxxxx`.")
            else:
                st.success(f"✅ Conectado. {res['version']}")
                url = st.session_state.get("nb_url_ok", "")
                st.markdown("**Ahora pega esto en Streamlit Cloud → tu app → Settings → Secrets** (no lo compartas):")
                st.code(f'DATABASE_URL = "{url}"', language="toml")
                if res["tiene_tablas"]:
                    st.info("Esa base ya tiene tablas del sistema: al reiniciar la app se conectará y usará esos datos.")
                elif MODO != "nube":
                    st.markdown("Esa base está **vacía**. Puedes llevarte todo lo que tienes hoy (productos, ventas, stock, sucursales, caja…):")
                    if st.button("Copiar mis datos actuales a Supabase", type="primary", key="nb_copiar"):
                        try:
                            with st.spinner("Copiando datos…"):
                                destino, _ = db.crear_motor(url)
                                out = db.copiar_base(eng, destino)
                                destino.dispose()
                            auditar("copiar_a_supabase", str(out))
                            st.success("Listo. Copiado: " + ", ".join(f"{k}: {v}" for k, v in out.items() if v))
                            st.caption("Ahora pega la URL en Secrets y reinicia la app para empezar a usar la nube.")
                        except NegocioError as e:
                            st.error(str(e))
                        except Exception as e:  # noqa: BLE001
                            st.error(f"No se pudo copiar: {e}")
                else:
                    st.caption("Es una base vacía distinta a la que usas ahora.")
        st.caption("La contraseña solo se usa para esta prueba y no se guarda en ningún lado.")


def ui_direccion_web():
    with st.expander("🌐 Tu dirección web y mantener todo activo"):
        st.markdown("""
**Dirección gratis:** en Streamlit Cloud → tu app → **Settings → General → App URL** eliges algo como
`mi-frappes.streamlit.app`. Es gratis, con HTTPS y funciona en celular y computadora.

**Dominio propio (opcional):** un `.com` cuesta ~US$10–15 al año. Streamlit Cloud gratis no conecta dominios propios directo;
se usa una redirección (por ejemplo con Cloudflare) hacia tu `.streamlit.app`.

**Que no se duerma ni se pause:**
- Streamlit Cloud duerme la app tras unas horas sin visitas: la primera persona que entre toca **Wake up** y listo (tus datos no se pierden).
- Supabase gratis **pausa el proyecto si pasa 1 semana sin uso**. En el zip viene `.github/workflows/mantener-activo.yml`:
  una tarea de GitHub que consulta la base cada 3 días (agrega el secreto `DATABASE_URL` en GitHub → Settings → Secrets → Actions).
- Cada sucursal usa **la misma dirección web**: solo cambia el PIN del cajero.
""")


# =====================================================================
# REPORTES EXCEL
# =====================================================================
def cargar_todo():
    return LS("ventas"), LS("detalle"), LP(False), LS("movimientos"), LS("gastos"), LS("caja")


def parametros_excel(d1, d2):
    cfg = CFG()
    meta = float(cfg.get("meta_diaria", 0) or 0) * ((d2 - d1).days + 1) * factor_meta()
    return meta, int(cfg.get("dias_cobertura", 14))


def pagina_reportes():
    encabezado("Reportes Excel", "Un libro con dashboards, gráficos, cuentas detalladas, caja e inventario.")
    if not ONLINE:
        aviso_sin_conexion()
        return
    ventas = LS("ventas")
    primera = datetime.strptime(ventas.fecha.min(), "%Y-%m-%d").date() if not ventas.empty else None
    d1, d2, _ = elegir_periodo("excel", primera=primera, defecto="30 días")
    if d1 > d2:
        st.error("La fecha inicial no puede ser posterior a la final.")
        return
    st.markdown("""
**Qué incluye el archivo (15 hojas; 18 si eliges «Todas las sucursales»)**
- **Portada**: índice con enlaces, KPIs y hallazgos automáticos.
- **Dashboard Ventas**: ingresos, costos, utilidad, gastos, margen, ticket, descuentos, cumplimiento de meta y 6 gráficos.
- **Resultados**: estado de resultados mes a mes (ingresos, costo de ventas, gastos por categoría, utilidad neta, margen).
- **Mapa de calor** (hora × día) y **Pareto ABC** de productos.
- **Cuentas** (un renglón por pedido, con utilidad acumulada) y **Detalle** (un renglón por producto vendido).
- **Dashboard Inventario**: stock al inicio y cierre, cuánto bajó cada producto y el %. Las fechas amarillas son editables.
- **Reposición**: ritmo de venta, días de cobertura, cuánto comprar y cuánto invertir.
- **Insumos** (stock, costo, consumo, compras sugeridas) y **Recetas** (costo real y margen de cada producto).
- **Inventario**, **Kardex**, **Gastos** y **Caja** (cierres y diferencias).
- Con varias sucursales: **Sucursales** (comparativo), **Stock por sucursal** y **Traspasos**.

Los totales son fórmulas: si corriges algo en Excel, todo se recalcula.
""")
    if st.button("Generar Excel", type="primary"):
        with st.spinner("Armando dashboards, gráficos y fórmulas…"):
            meta, dias = parametros_excel(d1, d2)
            st.session_state.xlsx = generar_excel(*cargar_todo(), d1, d2, NEGOCIO, meta, dias, **extra_excel())
            st.session_state.xlsx_nombre = f"{NEGOCIO.replace(' ', '_')}_{d1:%Y%m%d}_{d2:%Y%m%d}.xlsx"
    if "xlsx" in st.session_state:
        st.success("Listo. Descárgalo y ábrelo en Excel.")
        st.download_button("⬇ Descargar Excel", st.session_state.xlsx, file_name=st.session_state.xlsx_nombre,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")


# =====================================================================
# DATOS Y RESPALDO
# =====================================================================
def pagina_datos():
    encabezado("Datos y respaldo", "Dónde viven tus datos, tus metas y cómo no perderlos.")
    mostrar_mensaje()
    if MODO == "nube":
        st.success("Tus datos están en una base de datos en la nube. Sobreviven a reinicios y a cortes de internet.")
    else:
        st.warning("Estás usando la base **local** (SQLite). Funciona sin internet en tu computadora. "
                   "Si publicas la app en Streamlit Cloud, esos archivos se borran al reiniciar: "
                   "configura `DATABASE_URL` (guía abajo).")
    if ONLINE:
        n = [len(L(t)) for t in ("productos", "ventas", "movimientos", "gastos")]
        tarjetas([("Productos", str(n[0]), "", C_MATCHA, ""), ("Ventas", str(n[1]), "", C_HIELO, ""),
                  ("Movimientos de stock", str(n[2]), "", C_CARAMELO, ""), ("Gastos", str(n[3]), "", C_FRUTILLA, "")])
        ui_conexion_nube()
        ui_direccion_web()
        with st.expander("🎯 Metas y ajustes", expanded=False):
            cfg = CFG()
            with st.form("form_cfg"):
                c1, c2, c3 = st.columns(3)
                md_ = c1.number_input("Meta diaria de ventas (Bs.)", min_value=0.0, step=50.0,
                                      value=float(cfg.get("meta_diaria", 0) or 0))
                mm_ = c2.number_input("Meta mensual de ventas (Bs.)", min_value=0.0, step=500.0,
                                      value=float(cfg.get("meta_mensual", 0) or 0))
                dc_ = c3.number_input("Días de stock que quieres cubrir", min_value=1, step=1,
                                      value=int(cfg.get("dias_cobertura", 14) or 14))
                if st.form_submit_button("Guardar metas", type="primary"):
                    db.cfg_guardar(eng, "meta_diaria", md_)
                    db.cfg_guardar(eng, "meta_mensual", mm_)
                    db.cfg_guardar(eng, "dias_cobertura", dc_)
                    escrito()
                    auditar("guardar_metas", f"diaria {md_:g}, mensual {mm_:g}, cobertura {dc_}")
                    st.session_state.msg = ("ok", "Metas guardadas.")
                    st.rerun()
    else:
        aviso_sin_conexion()

    if ONLINE:
        with st.expander("💳 QR de cobro"):
            st.caption("Sube la imagen de tu QR (PNG o JPG, máximo 300 KB). Aparece en Vender cuando el cliente paga por QR.")
            actual_qr = CFG().get("qr_cobro")
            if actual_qr:
                st.image(base64.b64decode(actual_qr), width=180, caption="QR actual")
                if st.button("Quitar QR"):
                    db.cfg_guardar(eng, "qr_cobro", "")
                    escrito()
                    auditar("quitar_qr")
                    st.rerun()
            up_qr = st.file_uploader("Imagen del QR", type=["png", "jpg", "jpeg"], key="up_qr", label_visibility="collapsed")
            if up_qr is not None:
                datos = up_qr.getvalue()
                if len(datos) > 300_000:
                    st.error("La imagen pesa más de 300 KB. Redúcela y vuelve a subirla.")
                elif st.button("Guardar QR", type="primary"):
                    db.cfg_guardar(eng, "qr_cobro", base64.b64encode(datos).decode())
                    escrito()
                    auditar("guardar_qr")
                    st.session_state.msg = ("ok", "QR guardado.")
                    st.rerun()
        with st.expander("🕵️ Bitácora: quién hizo qué"):
            aud = LS("auditoria")
            if aud.empty:
                st.caption("Aún no hay eventos. Aquí quedan anulaciones, ajustes de stock, cierres de caja y cambios importantes.")
            else:
                st.dataframe(aud.sort_values("id", ascending=False).head(300)[["momento", "usuario", "accion", "detalle"]].rename(
                    columns={"momento": "Momento", "usuario": "Usuario", "accion": "Acción", "detalle": "Detalle"}),
                    hide_index=True, width="stretch")

    st.markdown("#### Ventas en cola (sin enviar)")
    pend = db.leer_pendientes()
    if not pend:
        st.caption("No hay ventas pendientes. Todo está sincronizado.")
    else:
        st.dataframe(pd.DataFrame([{"Fecha": p["cab"]["fecha"], "Hora": p["cab"]["hora"], "Cliente": p["cab"]["cliente"],
                                    "Total": sum(i["cantidad"] * i["precio"] for i in p["items"]) - float(p["cab"].get("descuento") or 0),
                                    "Problema": p.get("error") or "Esperando conexión"} for p in pend]),
                     hide_index=True, width="stretch")
        if ONLINE and st.button("Reintentar envío ahora"):
            ok, conf = db.sincronizar_pendientes(eng)
            escrito()
            st.session_state.msg = ("ok", f"{ok} enviada(s), {conf} con conflicto.")
            st.rerun()

    if ONLINE:
        st.markdown("#### Respaldo completo")
        st.caption("Descarga todo tu historial en Excel. Guarda una copia fuera de este equipo cada semana.")
        if st.button("Preparar respaldo"):
            ventas = LS("ventas")
            primera = datetime.strptime(ventas.fecha.min(), "%Y-%m-%d").date() if not ventas.empty else ahora().date()
            meta, dias = parametros_excel(primera, ahora().date())
            st.session_state.respaldo = generar_excel(*cargar_todo(), primera, ahora().date(), NEGOCIO, meta, dias, **extra_excel())
        if "respaldo" in st.session_state:
            st.download_button("⬇ Descargar respaldo", st.session_state.respaldo,
                               file_name=f"respaldo_{ahora():%Y%m%d_%H%M}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        st.markdown("#### Traer datos del sistema anterior")
        st.caption("Sube tu `frappes_database.xlsx` (hojas Inventario y Ventas). Los pedidos ya importados no se duplican.")
        up = st.file_uploader("Archivo Excel", type=["xlsx"], label_visibility="collapsed")
        if up is not None and st.button("Importar"):
            try:
                r = db.importar_excel_antiguo(eng, up, suc=suc_w())
                escrito()
                auditar("importar_excel", str(r))
                st.session_state.msg = ("ok", f"Importado: {r['productos']} producto(s), {r['ventas']} venta(s); "
                                              f"{r['omitidas']} omitida(s).")
                st.rerun()
            except Exception as e:  # noqa: BLE001
                st.error(f"No se pudo leer el archivo: {e}")

    with st.expander("Guía: base de datos en la nube gratis (Supabase), 5 minutos"):
        st.markdown("""
1. Crea una cuenta en **supabase.com** y un proyecto nuevo. Guarda la contraseña de la base de datos.
2. En el proyecto: **Connect → Connection string → Session pooler**. Copia la URL (empieza con `postgresql://`).
3. En Streamlit Cloud: tu app → **Settings → Secrets** y pega:
   ```
   DATABASE_URL = "postgresql://usuario:CLAVE@host:5432/postgres"
   APP_PIN = "1234"
   CAJERO_PIN = "0000"
   ```
   `APP_PIN` entra a todo. `CAJERO_PIN` solo ve **Vender** y **Caja** (ideal para tu empleado).
4. Reinicia la app. Las tablas se crean solas (y las nuevas columnas se agregan sin borrar nada).
5. Entra a esta página e importa tu Excel anterior.
""")
    with st.expander("¿Qué pasa si se corta el internet?"):
        st.markdown("""
- **Lo ya guardado no se pierde**: vive en la base de datos, no en el navegador.
- **Si el corte ocurre mientras vendes**: la venta queda guardada en este equipo y se envía sola al volver la conexión (sin duplicarse).
- **Si se corta el internet de la tienda y la app está en la nube**, la página puede no abrir. Para operar siempre, corre la app en la computadora de la tienda (`streamlit run frapes.py`, sin `DATABASE_URL`): usa SQLite local y no necesita internet.
""")


# =====================================================================
# ENRUTADOR
# =====================================================================
RUTAS = {
    "🛒 Vender": pagina_vender,
    "🧮 Caja": pagina_caja,
    "📊 Panel": pagina_panel,
    "🏬 Sucursales": pagina_sucursales,
    "📦 Inventario": pagina_inventario,
    "🧾 Ventas": pagina_ventas,
    "💸 Gastos": pagina_gastos,
    "📤 Reportes Excel": pagina_reportes,
    "🗄️ Datos y respaldo": pagina_datos,
}
RUTAS[pagina]()
