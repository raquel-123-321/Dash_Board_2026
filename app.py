import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
from utils.gdrive import load_excel_from_drive, load_demo_data

st.set_page_config(page_title="CSP Dashboard", page_icon="🍾", layout="wide",
                   initial_sidebar_state="collapsed")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap');
:root{--bg:#090d12;--s1:#111620;--s2:#182030;--brd:#1e2a3a;--acc:#00c896;--acc2:#3b82f6;--warn:#f59e0b;--danger:#ef4444;--text:#dde3ee;--muted:#5a6a82;--r:10px}
html,body,[class*="css"],.main,.block-container{background:var(--bg)!important;color:var(--text)!important;font-family:"Inter",sans-serif!important}
.block-container{padding:1.25rem 1.75rem 2rem!important;max-width:1500px}
.stApp{background:var(--bg)!important}
#MainMenu,footer,header{visibility:hidden}
.stDeployButton{display:none}
.hdr{display:flex;align-items:center;justify-content:space-between;padding:1rem 1.5rem;
     background:linear-gradient(135deg,var(--s1) 0%,var(--s2) 100%);
     border:1px solid var(--brd);border-radius:var(--r);margin-bottom:1.25rem;
     box-shadow:0 4px 24px rgba(0,0,0,.4)}
.hl{display:flex;align-items:center;gap:1rem}
.ht{font-size:1.2rem;font-weight:700;letter-spacing:-.4px}
.hs{font-size:.75rem;color:var(--muted);margin-top:1px}
.hr{text-align:right}
.htm{font-size:.72rem;color:var(--muted);font-family:"JetBrains Mono",monospace}
.live{display:inline-flex;align-items:center;gap:5px;font-size:.72rem;color:var(--acc);margin-bottom:3px}
.dot{width:6px;height:6px;background:var(--acc);border-radius:50%;animation:p 2s infinite}
@keyframes p{0%,100%{opacity:1}50%{opacity:.2}}
.stTabs [data-baseweb="tab-list"]{gap:2px;background:var(--s1)!important;border:1px solid var(--brd);
  border-radius:var(--r);padding:3px;margin-bottom:1rem}
.stTabs [data-baseweb="tab"]{background:transparent!important;border:none!important;
  border-radius:7px!important;color:var(--muted)!important;font-weight:500!important;
  font-size:.85rem!important;padding:.5rem 1.1rem!important;transition:all .15s!important}
.stTabs [aria-selected="true"]{background:var(--acc2)!important;color:#fff!important}
.stTabs [data-baseweb="tab-panel"]{padding:0!important}
.stTabs [data-baseweb="tab-border"]{display:none!important}
.kg{display:grid;grid-template-columns:repeat(auto-fit,minmax(185px,1fr));gap:.85rem;margin-bottom:1rem}
.kc{background:var(--s1);border:1px solid var(--brd);border-radius:var(--r);
    padding:1.1rem 1.25rem;position:relative;overflow:hidden;transition:border-color .2s,transform .15s}
.kc:hover{border-color:var(--acc2);transform:translateY(-1px)}
.kbar{position:absolute;top:0;left:0;right:0;height:2px}
.kl{font-size:.65rem;font-weight:600;text-transform:uppercase;letter-spacing:1.2px;
    color:var(--muted);margin-bottom:.3rem}
.kv{font-size:1.75rem;font-weight:700;line-height:1;letter-spacing:-.5px}
.kd{font-size:.72rem;margin-top:.3rem;font-family:"JetBrains Mono",monospace}
.kd.g{color:#00c896}.kd.r{color:#ef4444}.kd.y{color:#f59e0b}.kd.m{color:var(--muted)}
.ki{position:absolute;bottom:.75rem;right:1rem;font-size:1.3rem;opacity:.12}
.cc{background:var(--s1);border:1px solid var(--brd);border-radius:var(--r);
    padding:1.1rem 1.25rem;margin-bottom:.85rem}
.ct{font-size:.65rem;font-weight:600;text-transform:uppercase;letter-spacing:1px;
    color:var(--muted);margin-bottom:.75rem;display:flex;align-items:center;gap:.4rem}
.ct::after{content:"";flex:1;height:1px;background:var(--brd)}
.ab{padding:.6rem 1rem;border-radius:8px;margin-bottom:.85rem;font-size:.82rem;
    display:flex;align-items:center;gap:.5rem}
.ai{background:rgba(59,130,246,.1);border:1px solid rgba(59,130,246,.25);color:#93bbfd}
.aw{background:rgba(245,158,11,.1);border:1px solid rgba(245,158,11,.25);color:#fcd47a}
.ad{background:rgba(239,68,68,.1);border:1px solid rgba(239,68,68,.25);color:#fca5a5}
.as{background:rgba(0,200,150,.1);border:1px solid rgba(0,200,150,.25);color:#5eead4}
.stButton>button{background:var(--s2)!important;border:1px solid var(--brd)!important;
  color:var(--text)!important;border-radius:8px!important;font-size:.82rem!important;
  transition:all .15s!important;padding:.35rem .9rem!important}
.stButton>button:hover{border-color:var(--acc2)!important;color:var(--acc2)!important}
</style>
""", unsafe_allow_html=True)

PB = dict(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
          font=dict(family="Inter", color="#5a6a82", size=11),
          margin=dict(l=0,r=0,t=24,b=0),
          legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color="#8899aa"), borderwidth=0),
          xaxis=dict(gridcolor="rgba(30,42,58,.8)", linecolor="rgba(30,42,58,.8)", tickfont=dict(color="#5a6a82")),
          yaxis=dict(gridcolor="rgba(30,42,58,.8)", linecolor="rgba(30,42,58,.8)", tickfont=dict(color="#5a6a82")))
C = {"g":"#00c896","b":"#3b82f6","y":"#f59e0b","r":"#ef4444","p":"#a855f7","c":"#06b6d4"}
MESES = ["jan","fev","mar","abr","mai","jun","jul","ago","set","out","nov","dez"]
MPT   = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"]


def renderfig(f, title=""):
    f.update_layout(**PB)
    if title:
        st.markdown('<div class="ct">' + title + '</div>', unsafe_allow_html=True)
    st.plotly_chart(f, use_container_width=True, config={"displayModeBar": False})


def alert(msg, kind="i"):
    icons = {"i":"ℹ️","w":"⚠️","d":"🚨","s":"✅"}
    cls   = {"i":"ai","w":"aw","d":"ad","s":"as"}
    st.markdown('<div class="ab ' + cls[kind] + '">' + icons[kind] + ' ' + msg + '</div>',
                unsafe_allow_html=True)


def kpi_card(label, value, delta=None, ddir="m", icon="", color="#3b82f6"):
    dh = ('<div class="kd ' + ddir + '">' + str(delta) + '</div>') if delta else ""
    return ('<div class="kc">'
            + '<div class="kbar" style="background:' + color + '"></div>'
            + '<div class="ki">' + icon + '</div>'
            + '<div class="kl">' + label + '</div>'
            + '<div class="kv">' + str(value) + '</div>'
            + dh + '</div>')


def krow(cards):
    st.markdown('<div class="kg">' + "".join(cards) + '</div>', unsafe_allow_html=True)


def cc(title=""):
    st.markdown('<div class="cc"><div class="ct">' + title + '</div>', unsafe_allow_html=True)


def cc_end():
    st.markdown("</div>", unsafe_allow_html=True)


def get_row(df, kpi_name):
    rows = df[df["KPI"].astype(str).str.strip() == kpi_name.strip()]
    return rows.iloc[0] if not rows.empty else None


def pn(v):
    try: return float(str(v).replace(",",".").replace(" ","").replace("€","").replace("!%","").replace("?",""))
    except: return None


def pct(v, scale=True):
    x = pn(v)
    if x is None: return None
    return x * 100 if (scale and x < 2) else x


def mseries(df, kpi_name, transform=None):
    row = get_row(df, kpi_name)
    if row is None: return [None]*12, [None]*12
    raw = [row.get(m) for m in MESES]
    if transform:
        vals = [transform(v) for v in raw]
    else:
        vals = [pn(v) for v in raw]
    meses_disp = [MPT[i] for i,v in enumerate(vals) if v is not None]
    vals_disp  = [v for v in vals if v is not None]
    return vals, meses_disp


@st.cache_data(ttl=300)
def load_data():
    try:
        return load_excel_from_drive(), False
    except Exception:
        try:
            return load_demo_data(), True
        except Exception:
            return {}, True


# HEADER
now = datetime.now().strftime("%d %b %Y  %H:%M")
st.markdown(
    '<div class="hdr">'
    '<div class="hl"><div style="font-size:1.5rem">🍾</div>'
    '<div><div class="ht">Cork Supply Portugal</div>'
    '<div class="hs">Executive Dashboard 2026</div></div></div>'
    '<div class="hr"><div class="live"><span class="dot"></span>Live</div>'
    '<div class="htm">' + now + ' · Auto-refresh 5 min</div></div></div>',
    unsafe_allow_html=True)

cm, cb = st.columns([9,1])
with cb:
    if st.button("↺ Refresh"):
        st.cache_data.clear()
        st.rerun()

with st.spinner("A carregar dados…"):
    sheets, is_demo = load_data()

with cm:
    if is_demo:
        alert("Modo demonstração — configure GDRIVE_FILE_ID em secrets.toml.", "w")
    else:
        alert("Dados atualizados do Google Drive.", "s")

if not sheets:
    alert("Sem dados disponíveis.", "d")
    st.stop()

tab1, tab2, tab3, tab4 = st.tabs([
    "🏭  Produção", "📦  Stock & Logística", "📋  Orders", "✅  Qualidade"
])

# ══ TAB 1 PRODUÇÃO ═══════════════════════════════════════════════════════════
with tab1:
    df = sheets.get("Producao", pd.DataFrame())
    if df.empty:
        alert("Folha 'Producao' não encontrada.", "w")
    else:
        df["KPI"] = df["KPI"].astype(str).str.strip()

        qty_ytd  = pn(get_row(df,"Quantidade")["YTD"]) if get_row(df,"Quantidade") is not None else None
        obj_ytd  = pn(df[df["KPI"]=="Objetivo"].iloc[0]["YTD"]) if not df[df["KPI"]=="Objetivo"].empty else None
        ftt_mai  = pct(get_row(df,"% FTT (qt.)")["mai"]) if get_row(df,"% FTT (qt.)") is not None else None
        oee_mai  = pct(get_row(df,"OEE")["mai"]) if get_row(df,"OEE") is not None else None
        thru_mai = pn(get_row(df,"Throughput")["mai"]) if get_row(df,"Throughput") is not None else None
        suca_ytd = pn(get_row(df,"Sucata (€)")["YTD"]) if get_row(df,"Sucata (€)") is not None else None

        ddir_qty = "g" if qty_ytd and obj_ytd and qty_ytd >= obj_ytd else "r"
        krow([
            kpi_card("Produção YTD (un.)",
                     f"{int(qty_ytd):,}".replace(",",".") if qty_ytd else "—",
                     delta="Obj: " + (f"{int(obj_ytd):,}".replace(",",".") if obj_ytd else "—"),
                     ddir=ddir_qty, icon="🏭", color=C["b"]),
            kpi_card("% FTT (Mai)", f"{ftt_mai:.1f}%" if ftt_mai else "—",
                     delta="Obj: 97%", ddir="g" if ftt_mai and ftt_mai>=97 else "r",
                     icon="🎯", color=C["g"]),
            kpi_card("OEE (Mai)", f"{oee_mai:.0f}%" if oee_mai else "—",
                     icon="⚙️", color=C["p"]),
            kpi_card("Throughput (Mai)", f"{int(thru_mai)} un/h" if thru_mai else "—",
                     delta="Obj: 35 un/h", ddir="g" if thru_mai and thru_mai>=35 else "r",
                     icon="⚡", color=C["c"]),
            kpi_card("Sucata YTD", "€{:,.0f}".format(suca_ytd).replace(",",".") if suca_ytd else "—",
                     delta="Obj: €3.600", ddir="r" if suca_ytd and suca_ytd>3600 else "g",
                     icon="♻️", color=C["r"]),
        ])

        c1, c2 = st.columns(2)
        with c1:
            cc("Produção Mensal vs Objetivo")
            r_qty  = get_row(df,"Quantidade")
            r_obj  = df[df["KPI"]=="Objetivo"].iloc[0] if not df[df["KPI"]=="Objetivo"].empty else None
            if r_qty is not None:
                pv = [pn(r_qty[m]) for m in MESES]
                ov = [pn(r_obj[m]) for m in MESES] if r_obj is not None else [None]*12
                f1 = go.Figure()
                f1.add_trace(go.Bar(x=MPT, y=pv, name="Realizado",
                                    marker_color=C["b"], marker_line_width=0))
                f1.add_trace(go.Scatter(x=MPT, y=ov, name="Objetivo",
                                        line=dict(color=C["y"], width=2, dash="dot"),
                                        mode="lines+markers", marker=dict(size=4)))
                renderfig(f1)
            cc_end()

        with c2:
            cc("OEE & FTT Mensal (%)")
            r_oee = get_row(df,"OEE")
            r_ftt = get_row(df,"% FTT (qt.)")
            if r_oee is not None or r_ftt is not None:
                f2 = go.Figure()
                if r_oee is not None:
                    ov = [pct(r_oee[m]) for m in MESES]
                    f2.add_trace(go.Scatter(x=MPT, y=ov, name="OEE (%)",
                                            line=dict(color=C["p"], width=2),
                                            mode="lines+markers", marker=dict(size=4)))
                    f2.add_hline(y=84, line_color=C["p"], line_dash="dot",
                                 annotation_text="Obj OEE 84%", annotation_font_color=C["p"])
                if r_ftt is not None:
                    fv = [pct(r_ftt[m]) for m in MESES]
                    f2.add_trace(go.Scatter(x=MPT, y=fv, name="FTT (%)",
                                            line=dict(color=C["g"], width=2),
                                            mode="lines+markers", marker=dict(size=4)))
                    f2.add_hline(y=97, line_color=C["g"], line_dash="dot",
                                 annotation_text="Obj FTT 97%", annotation_font_color=C["g"])
                f2.update_layout(yaxis_ticksuffix="%")
                renderfig(f2)
            cc_end()

        c3, c4 = st.columns(2)
        with c3:
            cc("Throughput Mensal (un/h)")
            r_thru = get_row(df,"Throughput")
            if r_thru is not None:
                tv = [pn(r_thru[m]) for m in MESES]
                f3 = go.Figure()
                f3.add_trace(go.Bar(x=MPT, y=tv, name="Throughput",
                                    marker_color=[C["g"] if v and v>=35 else C["r"] for v in tv],
                                    marker_line_width=0))
                f3.add_hline(y=35, line_color=C["y"], line_dash="dot", annotation_text="Obj: 35")
                renderfig(f3)
            cc_end()

        with c4:
            cc("Produtividade HH (un/HH)")
            r_hh = get_row(df,"Prod. HH ")
            if r_hh is not None:
                hv = [pn(r_hh[m]) for m in MESES]
                f4 = go.Figure()
                f4.add_trace(go.Scatter(x=MPT, y=hv, name="Prod. HH",
                                        fill="tozeroy", fillcolor="rgba(59,130,246,.1)",
                                        line=dict(color=C["b"], width=2),
                                        mode="lines+markers", marker=dict(size=4)))
                renderfig(f4)
            cc_end()

        with st.expander("📄 Dados brutos — Produção"):
            cols_show = ["Periodicidade","Tipo","KPI","YTD"] + [m for m in MESES if m in df.columns]
            st.dataframe(df[cols_show].dropna(subset=["KPI"]), use_container_width=True, height=350)


# ══ TAB 2 STOCK & LOGISTICA ══════════════════════════════════════════════════
with tab2:
    df = sheets.get("Stock_Logistica", pd.DataFrame())
    if df.empty:
        alert("Folha 'Stock_Logistica' não encontrada.", "w")
    else:
        df["KPI"] = df["KPI"].astype(str).str.strip()
        ytd_col = "TYD" if "TYD" in df.columns else "YTD"

        def gv(k, col):
            r = get_row(df, k)
            if r is None or col not in r.index: return None
            return pn(r[col])

        stock_abr = gv("STOCK (€)","abr")
        fatur_abr = gv("Faturação","abr")
        otd_abr   = pct(gv("OTD","abr"), scale=False) or (gv("OTD","abr") and gv("OTD","abr")*100)
        otif_abr  = pct(gv("On time in full","abr"), scale=False) or (gv("On time in full","abr") and gv("On time in full","abr")*100)
        dos_abr   = gv("DOS","abr")

        def safe_otd(v):
            if v is None: return None
            return v * 100 if v < 2 else v

        otd_abr  = safe_otd(gv("OTD","abr"))
        otif_abr = safe_otd(gv("On time in full","abr"))

        krow([
            kpi_card("Stock Abr (€)",
                     "€{:,.0f}".format(stock_abr).replace(",",".") if stock_abr else "—",
                     delta="Obj: €7.004.000", ddir="g" if stock_abr and stock_abr<=7004000 else "r",
                     icon="📦", color=C["b"]),
            kpi_card("Faturação Abr",
                     "€{:,.0f}".format(fatur_abr).replace(",",".") if fatur_abr else "—",
                     icon="💶", color=C["g"]),
            kpi_card("OTD (Abr)", f"{otd_abr:.0f}%" if otd_abr else "—",
                     delta="Obj: 78%", ddir="g" if otd_abr and otd_abr>=78 else "r",
                     icon="🚚", color=C["c"]),
            kpi_card("On Time in Full", f"{otif_abr:.0f}%" if otif_abr else "—",
                     delta="Obj: 76%", ddir="g" if otif_abr and otif_abr>=76 else "r",
                     icon="✅", color=C["p"]),
            kpi_card("DOS (Abr)", f"{int(dos_abr)} dias" if dos_abr else "—",
                     icon="📅", color=C["y"]),
        ])

        c1, c2 = st.columns(2)
        with c1:
            cc("Evolução Stock (€) vs Objetivo")
            r_stock = get_row(df,"STOCK (€)")
            r_sobj  = df[df["KPI"]=="Objetivo"].iloc[0] if not df[df["KPI"]=="Objetivo"].empty else None
            if r_stock is not None:
                sv = [pn(r_stock[m]) for m in MESES]
                ov = [pn(r_sobj[m]) for m in MESES] if r_sobj is not None else [None]*12
                f1 = go.Figure()
                f1.add_trace(go.Scatter(x=MPT, y=sv, name="Stock (€)",
                                        fill="tozeroy", fillcolor="rgba(59,130,246,.08)",
                                        line=dict(color=C["b"], width=2),
                                        mode="lines+markers", marker=dict(size=4)))
                f1.add_trace(go.Scatter(x=MPT, y=ov, name="Objetivo",
                                        line=dict(color=C["y"], width=1.5, dash="dot"), mode="lines"))
                f1.update_layout(yaxis_tickformat=",.0f")
                renderfig(f1)
            cc_end()

        with c2:
            cc("Faturação Mensal (€)")
            r_fat = get_row(df,"Faturação")
            if r_fat is not None:
                fv = [pn(r_fat[m]) for m in MESES]
                f2 = go.Figure()
                f2.add_trace(go.Bar(x=MPT, y=fv, name="Faturação",
                                    marker_color=C["g"], marker_line_width=0))
                f2.update_layout(yaxis_tickformat=",.0f")
                renderfig(f2)
            cc_end()

        c3, c4 = st.columns(2)
        with c3:
            cc("OTD & On Time in Full (%)")
            r_otd  = get_row(df,"OTD")
            r_otif = get_row(df,"On time in full")
            if r_otd is not None or r_otif is not None:
                f3 = go.Figure()
                if r_otd is not None:
                    ov = [safe_otd(pn(r_otd[m])) for m in MESES]
                    f3.add_trace(go.Scatter(x=MPT, y=ov, name="OTD",
                                            line=dict(color=C["c"], width=2),
                                            mode="lines+markers", marker=dict(size=4)))
                    f3.add_hline(y=78, line_color=C["c"], line_dash="dot",
                                 annotation_text="Obj OTD 78%", annotation_font_color=C["c"])
                if r_otif is not None:
                    iv = [safe_otd(pn(r_otif[m])) for m in MESES]
                    f3.add_trace(go.Scatter(x=MPT, y=iv, name="OTIF",
                                            line=dict(color=C["p"], width=2),
                                            mode="lines+markers", marker=dict(size=4)))
                    f3.add_hline(y=76, line_color=C["p"], line_dash="dot",
                                 annotation_text="Obj OTIF 76%", annotation_font_color=C["p"])
                f3.update_layout(yaxis_ticksuffix="%")
                renderfig(f3)
            cc_end()

        with c4:
            cc("Days of Stock (DOS)")
            r_dos = get_row(df,"DOS")
            if r_dos is not None:
                dv = [pn(r_dos[m]) for m in MESES]
                f4 = go.Figure()
                f4.add_trace(go.Bar(x=MPT, y=dv, name="DOS",
                                    marker_color=[C["r"] if v and v>87 else C["g"] for v in dv],
                                    marker_line_width=0))
                f4.add_hline(y=87, line_color=C["y"], line_dash="dot", annotation_text="Obj: 87 dias")
                renderfig(f4)
            cc_end()

        with st.expander("📄 Dados brutos — Stock & Logística"):
            cols_show = ["Tipo","KPI",ytd_col] + [m for m in MESES if m in df.columns]
            st.dataframe(df[[c for c in cols_show if c in df.columns]].dropna(subset=["KPI"]),
                         use_container_width=True, height=350)


# ══ TAB 3 ORDERS ═════════════════════════════════════════════════════════════
with tab3:
    df = sheets.get("Orders", pd.DataFrame())
    if df.empty:
        alert("Folha 'Orders' não encontrada.", "w")
    else:
        df["KPI"] = df["KPI"].astype(str).str.strip()

        def gv(k, col):
            r = get_row(df, k)
            if r is None: return None
            return pn(r[col])

        linhas_ytd = gv("Linhas","YTD")
        linhas_ef  = gv("Linhas efetivas","YTD")
        enc24_ytd  = gv("% Encomendas registadas ≤ 24h","YTD")
        conf48_ytd = gv("Envio Conf. 48h","YTD")
        ftt_ytd    = gv("% FTT","YTD")
        enc0_ytd   = gv("% Enc. 0 paragens","YTD")

        krow([
            kpi_card("Linhas YTD", f"{int(linhas_ytd):,}".replace(",",".") if linhas_ytd else "—",
                     icon="📋", color=C["b"]),
            kpi_card("Linhas Efetivas", f"{int(linhas_ef):,}".replace(",",".") if linhas_ef else "—",
                     icon="✔️", color=C["g"]),
            kpi_card("Enc. ≤ 24h YTD", f"{enc24_ytd:.1f}%" if enc24_ytd else "—",
                     delta="Obj: 99%", ddir="g" if enc24_ytd and enc24_ytd>=99 else "r",
                     icon="⚡", color=C["c"]),
            kpi_card("Conf. 48h YTD", f"{conf48_ytd:.1f}%" if conf48_ytd else "—",
                     delta="Obj: 80%", ddir="g" if conf48_ytd and conf48_ytd>=80 else "r",
                     icon="📨", color=C["p"]),
            kpi_card("% FTT Orders YTD", f"{ftt_ytd:.1f}%" if ftt_ytd else "—",
                     delta="Obj: 80%", ddir="g" if ftt_ytd and ftt_ytd>=80 else "r",
                     icon="🎯", color=C["y"]),
        ])

        c1, c2 = st.columns(2)
        with c1:
            cc("Linhas Mensais vs Objetivo vs PY")
            r_lin = get_row(df,"Linhas")
            if r_lin is not None:
                lv = [pn(r_lin[m]) for m in MESES]
                # Objetivo e PY estão nas linhas seguintes
                idx = r_lin.name
                rows_after = df[df.index > idx]
                r_obj = rows_after[rows_after["KPI"]=="Objetivo"].iloc[0] if not rows_after[rows_after["KPI"]=="Objetivo"].empty else None
                r_py  = rows_after[rows_after["KPI"]=="PY"].iloc[0] if not rows_after[rows_after["KPI"]=="PY"].empty else None
                ov = [pn(r_obj[m]) for m in MESES] if r_obj is not None else [None]*12
                py = [pn(r_py[m]) for m in MESES] if r_py is not None else [None]*12
                f1 = go.Figure()
                f1.add_trace(go.Bar(x=MPT, y=lv, name="Linhas 2025",
                                    marker_color=C["b"], marker_line_width=0))
                f1.add_trace(go.Scatter(x=MPT, y=ov, name="Objetivo",
                                        line=dict(color=C["y"], width=2, dash="dot"), mode="lines"))
                f1.add_trace(go.Scatter(x=MPT, y=py, name="Ano Anterior",
                                        line=dict(color="#5a6a82", width=1.5, dash="dash"), mode="lines"))
                renderfig(f1)
            cc_end()

        with c2:
            cc("Enc. Normais vs Urgentes (%)")
            r_norm = get_row(df,"Enc. Normais")
            r_urg  = get_row(df,"Enc. Urgentes")
            if r_norm is not None and r_urg is not None:
                nv = [pn(r_norm[m]) for m in MESES]
                uv = [pn(r_urg[m]) for m in MESES]
                mc = [MPT[i] for i,v in enumerate(nv) if v is not None]
                nvc = [v for v in nv if v is not None]
                uvc = [v for v in uv if v is not None]
                f2 = go.Figure()
                f2.add_trace(go.Bar(x=mc, y=nvc, name="Normais",
                                    marker_color=C["b"], marker_line_width=0))
                f2.add_trace(go.Bar(x=mc, y=uvc, name="Urgentes",
                                    marker_color=C["y"], marker_line_width=0))
                f2.update_layout(barmode="stack", yaxis_ticksuffix="%")
                renderfig(f2)
            cc_end()

        c3, c4 = st.columns(2)
        with c3:
            cc("% FTT Orders Mensal")
            r_ftt = get_row(df,"% FTT")
            if r_ftt is not None:
                fv = [pn(r_ftt[m]) for m in MESES]
                f3 = go.Figure()
                f3.add_trace(go.Scatter(x=MPT, y=fv, name="% FTT",
                                        fill="tozeroy", fillcolor="rgba(0,200,150,.08)",
                                        line=dict(color=C["g"], width=2),
                                        mode="lines+markers", marker=dict(size=4)))
                f3.add_hline(y=80, line_color=C["y"], line_dash="dot", annotation_text="Obj: 80%")
                f3.update_layout(yaxis_ticksuffix="%")
                renderfig(f3)
            cc_end()

        with c4:
            cc("% Confirmações ≤ 48h")
            r_c48 = get_row(df,"Envio Conf. 48h")
            if r_c48 is not None:
                cv = [pn(r_c48[m]) for m in MESES]
                f4 = go.Figure()
                f4.add_trace(go.Bar(x=MPT, y=cv, name="Conf. 48h",
                                    marker_color=[C["g"] if v and v>=80 else C["r"] for v in cv],
                                    marker_line_width=0))
                f4.add_hline(y=80, line_color=C["y"], line_dash="dot", annotation_text="Obj: 80%")
                f4.update_layout(yaxis_ticksuffix="%")
                renderfig(f4)
            cc_end()

        with st.expander("📄 Dados brutos — Orders"):
            cols_show = ["Tipo","KPI","YTD"] + [m for m in MESES if m in df.columns]
            st.dataframe(df[[c for c in cols_show if c in df.columns]].dropna(subset=["KPI"]),
                         use_container_width=True, height=350)


# ══ TAB 4 QUALIDADE ══════════════════════════════════════════════════════════
with tab4:
    df = sheets.get("Qualidade", pd.DataFrame())
    if df.empty:
        alert("Folha 'Qualidade' não encontrada.", "w")
    else:
        df["KPI"] = df["KPI"].astype(str).str.strip()

        def gv(k, col):
            r = get_row(df, k)
            if r is None: return None
            return pn(r.get(col))

        lotes_abr = pct(gv("% lotes Aprovados/controlados_N","abr"))
        ftt_aloc  = pct(gv("% FTT alocação","abr"))
        seg_dia   = pct(gv("% Media de seguimento no dia","abr"))
        linhas_c  = pct(gv("Taxa de Linhas controladas Produção","abr"))
        nc_prod   = pct(gv("Taxa de não conformidades em produção","abr"))
        amostras  = gv("Amostras ","abr")

        krow([
            kpi_card("Lotes Aprovados (Abr)", f"{lotes_abr:.0f}%" if lotes_abr else "—",
                     icon="✅", color=C["g"]),
            kpi_card("FTT Alocação (Abr)", f"{ftt_aloc:.1f}%" if ftt_aloc else "—",
                     icon="🎯", color=C["b"]),
            kpi_card("Seguimento/dia (Abr)", f"{seg_dia:.0f}%" if seg_dia else "—",
                     icon="📊", color=C["c"]),
            kpi_card("Linhas Controladas", f"{linhas_c:.0f}%" if linhas_c else "—",
                     icon="🔍", color=C["p"]),
            kpi_card("Não Conformidades", f"{nc_prod:.1f}%" if nc_prod else "—",
                     ddir="r" if nc_prod and nc_prod > 3 else "g",
                     icon="⚠️", color=C["r"]),
            kpi_card("Amostras (Abr)", f"{int(amostras)}" if amostras else "—",
                     icon="🧪", color=C["y"]),
        ])

        c1, c2 = st.columns(2)
        with c1:
            cc("% Lotes Aprovados/Controlados")
            r_lot = get_row(df,"% lotes Aprovados/controlados_N")
            if r_lot is not None:
                lv = [pct(r_lot.get(m)) for m in MESES]
                mc = [MPT[i] for i,v in enumerate(lv) if v is not None]
                lvc = [v for v in lv if v is not None]
                f1 = go.Figure()
                f1.add_trace(go.Bar(x=mc, y=lvc, name="Lotes OK",
                                    marker_color=[C["g"] if v and v>=60 else C["r"] for v in lvc],
                                    marker_line_width=0,
                                    text=[f"{v:.0f}%" for v in lvc], textposition="outside",
                                    textfont=dict(color="#8899aa", size=10)))
                f1.update_layout(yaxis_ticksuffix="%",
                                 yaxis=dict(**PB["yaxis"], range=[0,115]))
                renderfig(f1)
            cc_end()

        with c2:
            cc("% FTT Alocação Mensal")
            r_ftt = get_row(df,"% FTT alocação")
            if r_ftt is not None:
                fv = [pct(r_ftt.get(m)) for m in MESES]
                mc = [MPT[i] for i,v in enumerate(fv) if v is not None]
                fvc = [v for v in fv if v is not None]
                f2 = go.Figure()
                f2.add_trace(go.Scatter(x=mc, y=fvc, name="FTT Alocação",
                                        fill="tozeroy", fillcolor="rgba(59,130,246,.08)",
                                        line=dict(color=C["b"], width=2),
                                        mode="lines+markers", marker=dict(size=4)))
                f2.update_layout(yaxis_ticksuffix="%")
                renderfig(f2)
            cc_end()

        c3, c4 = st.columns(2)
        with c3:
            cc("% Seguimento no Dia")
            r_seg = get_row(df,"% Media de seguimento no dia")
            if r_seg is not None:
                sv = [pct(r_seg.get(m)) for m in MESES]
                mc = [MPT[i] for i,v in enumerate(sv) if v is not None]
                svc = [v for v in sv if v is not None]
                f3 = go.Figure()
                f3.add_trace(go.Bar(x=mc, y=svc, name="Seguimento",
                                    marker_color=[C["g"] if v and v>=80 else C["y"] for v in svc],
                                    marker_line_width=0))
                f3.update_layout(yaxis_ticksuffix="%")
                renderfig(f3)
            cc_end()

        with c4:
            cc("Taxa de Não Conformidades em Produção")
            r_nc = get_row(df,"Taxa de não conformidades em produção")
            if r_nc is not None:
                nv = [pct(r_nc.get(m)) for m in MESES]
                mc = [MPT[i] for i,v in enumerate(nv) if v is not None]
                nvc = [v for v in nv if v is not None]
                f4 = go.Figure()
                f4.add_trace(go.Scatter(x=mc, y=nvc, name="Não conformidades",
                                        line=dict(color=C["r"], width=2),
                                        mode="lines+markers", marker=dict(size=4),
                                        fill="tozeroy", fillcolor="rgba(239,68,68,.08)"))
                f4.update_layout(yaxis_ticksuffix="%")
                renderfig(f4)
            cc_end()

        with st.expander("📄 Dados brutos — Qualidade"):
            cols_show = ["Tipo","KPI"] + [m for m in MESES if m in df.columns]
            st.dataframe(df[[c for c in cols_show if c in df.columns]].dropna(subset=["KPI"]),
                         use_container_width=True, height=350)

st.markdown(
    '<div style="text-align:center;padding:2rem 0 .5rem;color:#1e2a3a;'
    'font-size:.7rem;font-family:\'JetBrains Mono\',monospace;">'
    'Cork Supply Portugal · Executive Dashboard 2026 · Auto-refresh 5 min</div>',
    unsafe_allow_html=True)
Done



