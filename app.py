"""CLG Payment Options – Streamlit.

Presentador de opciones de pago para los closers de Community Law Group, PLLC.
Ejecutar localmente:  streamlit run app.py
"""
from __future__ import annotations

import base64
import html
import json
import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from clg import mailer, storage
from clg.catalog import load_catalog
from clg.govfees import GOV, GOVK, VERIFIED, default_gov, gov_entries
from clg.i18n import STATES, UI
from clg.notes import notes_for
from clg.pdf import build_pdf
from clg.pricing import build_quote, end_of_month, money, schedule

ROOT = Path(__file__).resolve().parent
st.set_page_config(page_title="CLG Payment Options", page_icon=str(ROOT / "assets" / "logo.png"), layout="wide")

CAT = load_catalog()
LOGO_B64 = base64.b64encode((ROOT / "assets" / "logo.png").read_bytes()).decode()
FIELDS = ["cName", "cName2", "cLast1", "cLast2", "cAtty", "cCloser", "cCons", "cStart", "cValid", "cAddr", "cUnitT", "cUnit",
          "cCity", "cState", "cZip", "cEmail", "cPhone", "cPhone2"]
DATE_FIELDS = {"cCons", "cStart"}
QKEYS = ["case_id", "nd", "gov", "dgov", "tier", "months", "dp", "ret_on", "case_fee", "retainer", "trav", "sel", "manual"]
ss = st.session_state


def _secret(path: list[str], default=None):
    try:
        v = st.secrets
        for p in path:
            v = v[p]
        return v
    except Exception:
        return default


DRAFTS = storage.drafts_dir(_secret(["storage", "drafts_dir"]))


# ------------------------------------------------------------------ estado
def defaults() -> dict:
    return {
        "f_cName": "", "f_cName2": "", "f_cLast1": "", "f_cLast2": "", "f_cAtty": "", "f_cCloser": "",
        "f_cCons": date.today(), "f_cStart": date.today(), "f_cValid": 5, "f_cAddr": "", "f_cUnitT": "apt", "f_cUnit": "",
        "f_cCity": "", "f_cState": "TN", "f_cZip": "", "f_cEmail": "", "f_cPhone": "", "f_cPhone2": "",
        "case_id": None, "nd": 0, "gov": [], "dgov": [], "gov_base": [], "dgov_base": [], "ed_ver": 0,
        "tier": "p5", "months": None, "dp": None, "ret_on": None, "manual": False,
        "case_fee": CAT.admin.get("Case Fee", 40.0), "retainer": CAT.admin.get("Security Deposit", 250.0),
        "trav": {}, "sel": None, "pdf": None, "pdf_name": "",
    }


def apply_draft(d: dict):
    for f in FIELDS:
        v = d.get("fields", {}).get(f)
        if v is None:
            continue
        if f in DATE_FIELDS:
            try:
                v = date.fromisoformat(v)
            except ValueError:
                continue
        ss["f_" + f] = v
    q = d.get("quote", {})
    for k in QKEYS:
        if k in q:
            ss[k] = q[k]
    if ss.case_id not in CAT.by_id:
        ss.case_id = None
    ss.gov_base, ss.dgov_base = list(ss.gov), list(ss.dgov)
    ss.ed_ver += 1


def snapshot() -> dict:
    fields = {f: (ss["f_" + f].isoformat() if f in DATE_FIELDS and isinstance(ss["f_" + f], date) else ss["f_" + f]) for f in FIELDS}
    return {"v": 1, "fields": fields, "quote": {k: ss[k] for k in QKEYS}}


if "init" not in ss:
    for k, v in defaults().items():
        ss.setdefault(k, v)
    ss.lang, ss.mode, ss.present = "es", "dark", False
    did = st.query_params.get("d")
    if storage.valid_id(did) and (saved := storage.load(did, DRAFTS)):
        apply_draft(saved)
        ss.saved_at = saved.get("savedAt")
    else:
        did = storage.new_id()
        st.query_params["d"] = did
        ss.saved_at = None
    ss.draft_id = did
    ss.last_saved = json.dumps(snapshot(), default=str, sort_keys=True)
    ss.init = True

t = UI[ss.lang]


# ------------------------------------------------------------------ estilos
def inject_css(mode: str):
    dark = mode == "dark"
    v = dict(
        bg0="#030a1c" if dark else "#f3f7fe", bg1="#071a3d" if dark else "#e3ecfb", bg2="#0d2c63" if dark else "#cfdcf5",
        ink="#eaf1ff" if dark else "#0b1f3f", mut="#9fb3d9" if dark else "#4e6489", line="rgba(140,180,255,.18)" if dark else "rgba(20,60,140,.16)",
        glass="rgba(255,255,255,.055)" if dark else "rgba(255,255,255,.66)", field="rgba(3,12,32,.55)" if dark else "rgba(255,255,255,.9)",
        acc="#2f7bff" if dark else "#1d5fe0", acc2="#00c6ff" if dark else "#0096d6", ok="#36d39a" if dark else "#0f9e6e",
        warn="#ffb547" if dark else "#b86e00", bad="#ff6b81" if dark else "#d23a56",
        shadow="0 20px 50px -20px rgba(0,0,0,.65), inset 0 1px 0 rgba(255,255,255,.08)" if dark else "0 18px 40px -22px rgba(18,52,120,.45), inset 0 1px 0 rgba(255,255,255,.9)",
    )
    st.markdown(f"""<style>
@import url('https://fonts.googleapis.com/css2?family=Sora:wght@600;700;800&family=Inter:wght@400;500;600;700&display=swap');
:root{{--ink:{v['ink']};--mut:{v['mut']};--line:{v['line']};--glass:{v['glass']};--acc:{v['acc']};--acc2:{v['acc2']};--ok:{v['ok']};--warn:{v['warn']};--bad:{v['bad']};--shadow:{v['shadow']};--field:{v['field']}}}
.stApp{{background:radial-gradient(1100px 600px at 85% -10%,rgba(47,123,255,{'.35' if dark else '.22'}),transparent 60%),radial-gradient(900px 500px at -10% 30%,rgba(0,198,255,.14),transparent 60%),linear-gradient(170deg,{v['bg0']},{v['bg1']} 45%,{v['bg2']});color:var(--ink);font-family:Inter,system-ui,sans-serif}}
.stApp header{{background:transparent}}
.block-container{{padding-top:1.2rem;max-width:1320px}}
h1,h2,h3,h4{{font-family:Sora,Inter,sans-serif!important;color:var(--ink)!important;letter-spacing:-.01em}}
p,label,span,li,.stMarkdown,.stCaption,[data-testid="stWidgetLabel"] p{{color:var(--ink)}}
[data-testid="stCaptionContainer"],small{{color:var(--mut)!important}}
[data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"]) {{border-color:var(--line)!important}}
div[data-testid="stVerticalBlockBorderWrapper"]{{background:var(--glass);border-radius:20px!important;box-shadow:var(--shadow);backdrop-filter:blur(14px)}}
.stButton>button,.stDownloadButton>button,.stLinkButton>a{{border-radius:12px;font-weight:600;border:1px solid var(--line);transition:transform .15s,box-shadow .15s}}
.stButton>button:hover,.stDownloadButton>button:hover,.stLinkButton>a:hover{{transform:translateY(-1px);box-shadow:0 10px 22px -12px rgba(47,123,255,.9)}}
.stButton>button[kind="primary"],.stDownloadButton>button[kind="primary"],.stLinkButton>a[kind="primary"]{{background:linear-gradient(135deg,var(--acc),var(--acc2));border:0;color:#fff;box-shadow:0 12px 28px -12px rgba(0,160,255,.9)}}
.brand{{display:flex;gap:14px;align-items:center}}
.orb{{width:58px;height:58px;border-radius:50%;display:grid;place-items:center;background:radial-gradient(circle at 32% 28%,#fff 0,#dfe9ff 30%,#7fa6ea 70%,#2a4c8c 100%);box-shadow:0 10px 24px -6px rgba(47,123,255,.7),inset -6px -8px 14px rgba(0,0,30,.35);transform:perspective(300px) rotateX(8deg);animation:fl 6s ease-in-out infinite}}
.orb img{{width:48px;height:48px;filter:drop-shadow(0 2px 2px rgba(0,0,40,.35))}}
@keyframes fl{{50%{{transform:perspective(300px) rotateX(8deg) rotateY(14deg) translateY(-2px)}}}}
@media (prefers-reduced-motion:reduce){{.orb{{animation:none}}}}
.brand b{{font-family:Sora;font-size:17px;letter-spacing:.02em;display:block;color:var(--ink)}} .brand small{{color:var(--mut)}}
.stepn{{display:inline-grid;place-items:center;width:34px;height:34px;border-radius:11px;font:700 15px Sora;color:#fff;background:linear-gradient(145deg,var(--acc2),var(--acc));box-shadow:0 8px 18px -6px rgba(0,150,255,.8),inset 0 1px 0 rgba(255,255,255,.4);margin-right:10px;vertical-align:middle}}
.big{{font:800 clamp(34px,4vw,48px)/1 Sora;background:linear-gradient(120deg,{'#fff,#9fd8ff' if dark else '#0b1f3f,#1d5fe0'});-webkit-background-clip:text;background-clip:text;color:transparent;white-space:nowrap}}
.kv{{display:flex;justify-content:space-between;gap:10px;padding:7px 0;border-bottom:1px solid var(--line);font-size:14px}} .kv:last-child{{border:0}} .kv span{{color:var(--mut)}} .kv b{{white-space:nowrap;color:var(--ink)}}
.opt{{position:relative;border-radius:22px;padding:20px 18px 14px;border:1px solid var(--line);background:linear-gradient(160deg,rgba(255,255,255,{'.10' if dark else '.95'}),rgba(255,255,255,{'.02' if dark else '.6'}));box-shadow:var(--shadow);overflow:hidden;min-height:330px}}
.opt::before{{content:"";position:absolute;inset:-40% -20% auto auto;width:240px;height:240px;border-radius:50%;background:radial-gradient(circle,var(--glow),transparent 65%);opacity:.55}}
.opt.sel{{border-color:var(--acc2);box-shadow:0 0 0 2px var(--acc2),0 26px 60px -22px rgba(0,170,255,.85)}} .opt.na{{opacity:.55}}
.opt .tag{{position:absolute;top:14px;right:14px;font:700 11.5px Inter;padding:5px 10px;border-radius:999px;background:linear-gradient(135deg,var(--acc),var(--acc2));color:#fff}}
.opt h3{{font-size:19px!important;margin:8px 0 2px!important}} .opt .sub{{color:var(--mut);font-size:13.5px;min-height:38px}}
.opt .amt{{font:800 clamp(26px,2.6vw,34px)/1.1 Sora;color:var(--ink)}} .opt .was{{color:var(--mut);text-decoration:line-through;font-size:14px;margin-left:6px}}
.opt .save{{display:block;margin:6px 0 8px;font:700 12.5px Inter;color:var(--ok)}}
.ic{{width:58px;height:58px;filter:drop-shadow(0 12px 14px rgba(0,0,0,.35))}}
.bd{{display:inline-block;font:600 12px Inter;padding:4px 9px;border-radius:999px;border:1px solid var(--line);margin:2px 4px 2px 0;color:var(--mut)}}
.bd.y{{color:var(--ok);border-color:color-mix(in srgb,var(--ok) 45%,transparent);background:color-mix(in srgb,var(--ok) 10%,transparent)}}
.disc{{font-size:13px;color:var(--mut);border-left:3px solid var(--warn);padding:10px 14px;background:color-mix(in srgb,var(--warn) 8%,transparent);border-radius:0 12px 12px 0;margin:8px 0}}
.nt{{display:grid;grid-template-columns:52px minmax(0,1fr);gap:14px;padding:14px 16px;border-radius:16px;border:1px solid var(--line);background:var(--glass);margin-top:10px;box-shadow:var(--shadow)}}
.nti{{width:48px;height:48px;border-radius:14px;display:grid;place-items:center;font-size:22px;background:linear-gradient(145deg,rgba(0,198,255,.35),rgba(47,123,255,.15))}}
.nt-pay{{border-left:3px solid var(--acc2)}} .nt-disc{{border-left:3px solid var(--ok)}} .nt-price{{border-left:3px solid var(--warn)}} .nt-scope{{border-left:3px solid #8a9bc2}}
.savest{{font:600 12.5px Inter;color:var(--ok);padding:6px 10px;border-radius:999px;border:1px solid var(--line);background:var(--glass);display:inline-block}}
</style>""", unsafe_allow_html=True)


ss.mode = (getattr(st.context, 'theme', None) and st.context.theme.type) or 'dark'
inject_css(ss.mode)

ICON = {
    "A": '<svg class="ic" viewBox="0 0 64 64"><defs><linearGradient id="ga" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#9ff3ff"/><stop offset="1" stop-color="#1f6bff"/></linearGradient></defs><ellipse cx="32" cy="54" rx="20" ry="5" fill="#000" opacity=".25"/><circle cx="32" cy="29" r="22" fill="#0b3a8f"/><circle cx="32" cy="27" r="22" fill="url(#ga)"/><circle cx="32" cy="27" r="16" fill="none" stroke="#fff" stroke-opacity=".55" stroke-width="2"/><path d="M35 14 24 30h8l-3 13 11-17h-8z" fill="#fff"/></svg>',
    "B": '<svg class="ic" viewBox="0 0 64 64"><defs><linearGradient id="gb" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#b7c8ff"/><stop offset="1" stop-color="#3a5bff"/></linearGradient><linearGradient id="gb2" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#9ff3ff"/><stop offset="1" stop-color="#1f6bff"/></linearGradient></defs><ellipse cx="32" cy="56" rx="22" ry="5" fill="#000" opacity=".25"/><circle cx="24" cy="31" r="16" fill="#132f8a"/><circle cx="24" cy="29" r="16" fill="url(#gb)"/><circle cx="42" cy="37" r="16" fill="#0a4a8a"/><circle cx="42" cy="35" r="16" fill="url(#gb2)"/><text x="42" y="41" font-family="Sora" font-weight="800" font-size="16" fill="#fff" text-anchor="middle">2</text></svg>',
    "C": '<svg class="ic" viewBox="0 0 64 64"><defs><linearGradient id="gc" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#8fe9ff"/><stop offset="1" stop-color="#2563eb"/></linearGradient></defs><ellipse cx="32" cy="57" rx="22" ry="4.5" fill="#000" opacity=".25"/><path d="M8 44 32 52l24-8-24-8z" fill="#1d3f99"/><path d="M8 34 32 42l24-8-24-8z" fill="#2b6cd9" opacity=".9"/><path d="M8 24 32 32l24-8-24-8z" fill="url(#gc)"/><path d="M8 24v4l24 8 24-8v-4L32 32z" fill="#174a9e"/></svg>',
}
E = html.escape


def kv(a, b):
    return f'<div class="kv"><span>{E(a)}</span><b>{E(b)}</b></div>'


def step(n, title, sub=""):
    st.markdown(f'<h2><span class="stepn">{n}</span>{E(title)}</h2>' + (f'<p style="color:var(--mut);margin-top:-6px">{E(sub)}</p>' if sub else ""), unsafe_allow_html=True)


def full_name() -> str:
    return " ".join(s.strip() for s in (ss.f_cName, ss.f_cName2, ss.f_cLast1, ss.f_cLast2) if s and s.strip())


def quote():
    return build_quote({k: ss[k] for k in ("case_id", "nd", "gov", "dgov", "tier", "dp", "ret_on", "case_fee", "retainer", "trav")}
                       | {"months": ss.months if ss.manual else None, "dp": ss.dp if ss.manual else None}, CAT)


def on_case_change():
    cid = ss.case_pick
    ss.case_id = cid
    if cid:
        it = CAT.by_id[cid]
        ss.gov_base = gov_entries(default_gov(it))
        tiers = CAT.ders.get(cid, [])
        ss.dgov_base = gov_entries(default_gov(tiers[0])) if tiers else []
    else:
        ss.gov_base, ss.dgov_base = [], []
    ss.gov, ss.dgov = list(ss.gov_base), list(ss.dgov_base)
    ss.nd, ss.sel, ss.manual, ss.ret_on = 0, None, False, None
    ss.ed_ver += 1


def new_client():
    keep = {k: ss[k] for k in ("lang", "mode", "present", "init", "draft_id")}
    for k, v in defaults().items():
        ss[k] = v
    ss.update(keep)
    ss.ed_ver += 1
    for k in ("case_pick", "cat_pick", "confirm_new"):
        ss.pop(k, None)


# ------------------------------------------------------------------ encabezado
h1, h2, h3, h4 = st.columns([5, 1.3, 1.3, 1.6], vertical_alignment="center")
with h1:
    st.markdown(f'<div class="brand"><div class="orb"><img src="data:image/png;base64,{LOGO_B64}" alt="CLG"></div><div><b>COMMUNITY LAW GROUP</b><small>{E(t["app"])}</small></div></div>', unsafe_allow_html=True)
with h2:
    lg = st.segmented_control(t["lang"], ["ES", "EN"], default=ss.lang.upper(), key="lang_pick", label_visibility="collapsed")
    if lg and lg.lower() != ss.lang:
        ss.lang = lg.lower(); st.rerun()
with h3:
    st.caption(f"🎨 {t['themeHint']}")
with h4:
    ss.present = st.toggle(t["present"], value=ss.present)
PRESENT = ss.present

# ------------------------------------------------------------------ 1 · cliente  |  panel en vivo
left, right = st.columns([1.6, 1], gap="large")
with left:
    with st.container(border=True):
        c1, c2 = st.columns([3, 1.4], vertical_alignment="center")
        with c1:
            step(1, t["clientT"], f'{t["clientP"]}  {t["req"]}')

        @st.fragment(run_every=3)
        def autosave():
            snap = json.dumps(snapshot(), default=str, sort_keys=True)
            if snap != ss.last_saved:
                try:
                    ss.saved_at = storage.save(ss.draft_id, json.loads(snap), DRAFTS)
                    ss.last_saved = snap
                except OSError as e:
                    st.caption(f"⚠ {e}")
            when = datetime.fromtimestamp(ss.saved_at).strftime("%H:%M:%S") if ss.saved_at else "—"
            st.markdown(f'<span class="savest">{E(t["saved"])} · {when}</span>', unsafe_allow_html=True)

        with c2:
            autosave()
        n1, n2, n3, n4 = st.columns(4)
        n1.text_input(t["fFirst"], key="f_cName")
        n2.text_input(t["fMiddle"], key="f_cName2")
        n3.text_input(t["fLast1"], key="f_cLast1")
        n4.text_input(t["fLast2"], key="f_cLast2")
        a1, a2, a3 = st.columns(3)
        a1.text_input(t["fAtty"], key="f_cAtty")
        a2.text_input(t["fCloser"], key="f_cCloser")
        a3.date_input(t["fCons"], key="f_cCons", format="MM/DD/YYYY")
        b1, b2, _ = st.columns(3)
        b1.date_input(t["fStart"], key="f_cStart", format="MM/DD/YYYY")
        b2.number_input(t["fValid"], min_value=1, max_value=60, step=1, key="f_cValid")
        st.markdown(f"**{t['addrT']}**")
        d1, d2 = st.columns([2, 1])
        d1.text_input(t["fAddr"], key="f_cAddr", placeholder="123 Main St")
        d2.selectbox(t["fUnitT"], list(t["units"]), format_func=lambda k: t["units"][k], key="f_cUnitT")
        e1, e2, e3 = st.columns(3)
        e1.text_input(t["fUnit"], key="f_cUnit", placeholder="4B")
        e2.text_input(t["fCity"], key="f_cCity", placeholder="Nashville")
        e3.selectbox(t["fState"], [c for c, _ in STATES], format_func=lambda c: f"{dict(STATES)[c]} ({c})", key="f_cState")
        g1, g2, g3 = st.columns(3)
        g1.text_input(t["fZip"], key="f_cZip", max_chars=10, placeholder="37207")
        g2.text_input(t["fEmail"], key="f_cEmail", placeholder="cliente@correo.com")
        g3.text_input(t["fPhone"], key="f_cPhone", placeholder="(615) 000-0000")
        p1, p2, p3 = st.columns(3)
        p1.text_input(t["fPhone2"], key="f_cPhone2", placeholder="(615) 000-0000")
        with p3:
            if st.button(t["newConfirm"] if ss.get("confirm_new") else t["newClient"], width="stretch", type="primary" if ss.get("confirm_new") else "secondary"):
                if ss.get("confirm_new"):
                    new_client(); st.rerun()
                ss.confirm_new = True; st.rerun()
        if not PRESENT:
            st.caption(f'{t["draftHelp"]} · ID: `{ss.draft_id}`')

    # ---------------------------------------------------------------- 2 · caso
    with st.container(border=True):
        step(2, t["casesT"], t["casesP"])
        cats = [None] + CAT.categories
        k1, k2 = st.columns([1, 2])
        catf = k1.selectbox(t["fCat"], cats, format_func=lambda c: t["all"] if c is None else c.strip(), key="cat_pick")
        opts = [None] + [i.id for i in sorted(CAT.main_items(catf), key=lambda i: (CAT.categories.index(i.cat) if i.cat in CAT.categories else 0))]
        if ss.case_id and ss.case_id not in opts:
            opts.append(ss.case_id)
        ss.case_pick = ss.case_id
        k2.selectbox(t["fCase"], opts, key="case_pick", on_change=on_case_change,
                     format_func=lambda i: t["none"] if i is None else f"{CAT.by_id[i].cat.strip()} › {CAT.by_id[i].label} — {money(CAT.by_id[i].price)}")
        q = quote()
        if q.L:
            x = q.L[0]; it = x.it
            st.markdown(f"<small>{E(it.cat.strip())} · Fee Sheet {t['row']} {it.id}</small><h3 style='margin:2px 0'>{E(it.label)} &nbsp; <span style='font-size:20px'>{money(x.C)}</span></h3>", unsafe_allow_html=True)
            bds = [f'<span class="bd {"y" if x.full else ""}">{E(t["b10"] + f"{x.full:g}%" if x.full else t["noDisc"])}</span>']
            if x.two:
                bds.append(f'<span class="bd y">{E(t["b5"])}{x.two:g}%</span>')
            plan_txt = f"{t['bPlan']} {x.pl.dp:g}% + {x.pl.n}×" if x.pl else t["noPlan"]
            bds.append(f'<span class="bd {"y" if x.pl else ""}">{E(plan_txt)}</span>')
            if CAT.ders.get(it.id):
                bds.append(f'<span class="bd y">{E(t["derOk"])}</span>')
            st.markdown("".join(bds), unsafe_allow_html=True)

            st.markdown(f"**{t['gov']}**")
            gdf = st.data_editor(pd.DataFrame(ss.gov_base or [], columns=["form", "amt"]), key=f"gov_ed_{ss.ed_ver}", num_rows="dynamic", hide_index=True,
                                 width="stretch", column_config={"form": st.column_config.TextColumn("Form"), "amt": st.column_config.NumberColumn("USD", min_value=0, step=1, format="$%.2f")})
            ss.gov = [{"form": str(r["form"]), "amt": float(r["amt"] or 0)} for _, r in gdf.dropna(how="all").iterrows() if str(r.get("form") or "").strip() or r.get("amt")]
            ga, gb = st.columns([3, 1], vertical_alignment="bottom")
            add_k = ga.selectbox(t["addGov"], [None] + [g[0] for g in GOV], format_func=lambda k: "—" if k is None else f"{GOVK[k]['form']} — {GOVK[k]['desc']} — {money(GOVK[k]['amt'])}", key="add_gov")
            if gb.button("＋", width="stretch", key="add_gov_btn") and add_k:
                ss.gov_base = ss.gov + gov_entries([add_k]); ss.ed_ver += 1; st.rerun()
            if it.ff and not PRESENT:
                st.caption(f"Fee Sheet col. N: {money(it.ff)}")

            tiers = CAT.ders.get(it.id, [])
            if tiers:
                with st.container(border=True):
                    st.markdown(f"#### 👥 {t['derT']}")
                    st.caption(t["derP"])
                    st.number_input(t["derN"], min_value=0, max_value=10, step=1, key="nd")
                    st.markdown(f"<small>{E(t['tierH'])}:</small> " + "".join(f'<span class="bd">{E(ti.sub or ti.name)}: {money(ti.price)}</span>' for ti in tiers), unsafe_allow_html=True)
                    q = quote()
                    ders = [y for y in q.L if y.der]
                    if ders:
                        st.dataframe(pd.DataFrame([{"#": y.der, "Fee Sheet": f"{y.it.sub or y.it.name} ({t['row']} {y.it.id})", "USD": money(y.C), "Case fee": money(q.case_fee)} for y in ders]),
                                     hide_index=True, width="stretch")
                        st.markdown(kv(t["derSub"], money(sum(y.C for y in ders))), unsafe_allow_html=True)
                        st.markdown(f"**{t['derGov']}**")
                        ddf = st.data_editor(pd.DataFrame(ss.dgov_base or [], columns=["form", "amt"]), key=f"dgov_ed_{ss.ed_ver}", num_rows="dynamic", hide_index=True, width="stretch",
                                             column_config={"form": st.column_config.TextColumn("Form"), "amt": st.column_config.NumberColumn("USD", min_value=0, step=1, format="$%.2f")})
                        ss.dgov = [{"form": str(r["form"]), "amt": float(r["amt"] or 0)} for _, r in ddf.dropna(how="all").iterrows() if str(r.get("form") or "").strip() or r.get("amt")]
            if it.note or any(d.note for d in tiers):
                st.caption(f"ⓘ {t['notesT']} ↓")
        else:
            st.info(t["liveNone"])

        if not PRESENT:
            with st.expander(t["adminT"], expanded=False):
                m1, m2, m3 = st.columns(3)
                m1.number_input(t["fCaseFee"], min_value=0.0, step=1.0, key="case_fee")
                m2.number_input(t["fRet"], min_value=0.0, step=1.0, key="retainer")
                q0 = quote()
                ro = m3.checkbox(t["retOn"], value=q0.ret_on, key=f"ret_chk_{ss.ed_ver}")
                if ro != q0.ret_on:
                    ss.ret_on = ro; st.rerun()
                st.caption(t["adminNote"])
        with st.container(border=True):
            st.markdown(f"#### ✈ {t['travT']}")
            st.caption(t["travP"])
            for tr in CAT.travel:
                c_a, c_b, c_c = st.columns([3, 1.2, 1], vertical_alignment="center")
                c_a.markdown(f"**{E(tr['name'])}**  \n<small>{money(tr['amt'])} {E(t['perTrip'])} · Fee Sheet</small>", unsafe_allow_html=True)
                n = c_b.number_input(t["trips"], min_value=0, max_value=20, step=1, value=int(ss.trav.get(tr["k"], 0)), key=f"trip_{tr['k']}_{ss.ed_ver}")
                if n != ss.trav.get(tr["k"], 0):
                    ss.trav = {**ss.trav, tr["k"]: n}
                c_c.markdown(f"<div style='text-align:right;font-weight:700'>{money(tr['amt'] * n)}</div>", unsafe_allow_html=True)

q = quote()
with right:
    with st.container(border=True):
        k = ss.sel or ("A" if q.A.avail else None)
        o = q.opt(k) if k and q.L else None
        st.markdown(f"### {t['liveT']}")
        st.caption(t["liveNone"] if not q.L else (f"{t['liveOpt']} {k} · {t['opt' + k]}" if ss.sel else t["liveAuto"]))
        st.markdown(f'<div class="big">{money(o.total if o else 0)}</div>', unsafe_allow_html=True)
        vals = [o.legal, o.admin, o.travel, o.gov] if o else [0, 0, 0, 0]
        fig = go.Figure(go.Pie(values=vals if sum(vals) else [1], labels=[t["lgl"], t["adm"], t["trv"], t["gv"]] if sum(vals) else ["—"], hole=.68, sort=False,
                               marker=dict(colors=["#2f7bff", "#00c6ff", "#7c5cff", "#8a9bc2"] if sum(vals) else ["rgba(140,180,255,.2)"]), textinfo="none",
                               hovertemplate="%{label}: $%{value:,.2f}<extra></extra>"))
        fig.update_layout(height=220, margin=dict(l=0, r=0, t=6, b=6), paper_bgcolor="rgba(0,0,0,0)", showlegend=bool(sum(vals)),
                          legend=dict(font=dict(color="#eaf1ff" if ss.mode == "dark" else "#0b1f3f")),
                          annotations=[dict(text=f"{round(vals[0] / sum(vals) * 100) if sum(vals) else 0}%", showarrow=False, font=dict(size=18, color="#eaf1ff" if ss.mode == "dark" else "#0b1f3f"))])
        st.plotly_chart(fig, width="stretch", config={"displayModeBar": False})
        if o:
            st.markdown(kv(t["legal"], money(o.legal)) + kv(t["caseFee"], money(q.case_fee * q.persons)) + kv(t["retainer"], money(q.retainer if q.ret_on else 0))
                        + (kv(t["travel"], money(q.travel)) if q.travel else "") + kv(t["govFees"], money(q.gov)) + kv(t["dueToday"], money(o.today)), unsafe_allow_html=True)

# ------------------------------------------------------------------ 3 · opciones
with st.container(border=True):
    step(3, t["optsT"], t["optsP"])
    best = "A" if (q.A.avail and q.A.disc) else None
    cols = st.columns(3, gap="medium")
    defs = [("A", t["optA"], t["optAsub"], "rgba(0,198,255,.55)", [(t["dueToday"], money(q.A.today)), (t["govFees"].split("(")[0], money(q.gov)), (t["total"], money(q.A.total))]),
            ("B", t["optB"], t["optBsub"], "rgba(90,120,255,.55)", [(t["dueToday"], money(q.B.today)), (f"{t['p2']} {end_of_month(ss.f_cStart).strftime('%m/%d/%Y')})", money(q.B.p2)), (t["total"], money(q.B.total))]),
            ("C", t["optC"], t["optCsub"], "rgba(47,123,255,.5)", [(t["dueToday"], money(q.C.today)), (f"{t['inst']} ({q.C.N}× {t['monthly']})", money(q.C.monthly)), (t["total"], money(q.C.total))])]
    for col, (kk, title, sub, glow, rows) in zip(cols, defs):
        ob = q.opt(kk); na = not (ob.avail and q.L); sel = ss.sel == kk
        with col:
            tag = f'<span class="tag">{E(t["best"])}</span>' if best == kk else ""
            body = f'<div class="flag" style="color:var(--warn)">{E(t["na"])}</div>' if na else (
                f'<div><span class="amt">{money(ob.legal)}</span>' + (f'<span class="was">{money(q.base)}</span>' if ob.save > 0 else "") + "</div>"
                + (f'<span class="save">{E(t["saveVs"])}: {money(ob.save)}</span>' if ob.save > 0 else f'<span class="save" style="color:var(--mut)">{E(t["legal"])}</span>')
                + "".join(kv(a, b) for a, b in rows))
            st.markdown(f'<div class="opt{" sel" if sel else ""}{" na" if na else ""}" style="--glow:{glow}">{tag}{ICON[kk]}<h3>{kk} · {E(title)}</h3><div class="sub">{E(sub)}</div>{body}</div>', unsafe_allow_html=True)
            if st.button(t["chosen"] if sel else t["choose"], key=f"pick_{kk}", disabled=na, width="stretch", type="primary" if sel else "secondary"):
                ss.sel = kk; st.rerun()
            if kk == "C" and not PRESENT and q.L and not na:
                tier = st.radio(t["tier"], ["p5", "p10"], format_func=lambda v: t["tier5"] if v == "p5" else t["tier10"], index=0 if ss.tier == "p5" else 1, key=f"tier_{ss.ed_ver}")
                if tier != ss.tier:
                    ss.tier = tier; st.rerun()
                if any(x.pl and x.pl.fallback for x in q.L):
                    st.caption(t["fallback"])
                off_dp = sorted({x.pl.dp for x in q.L if x.pl})
                man = st.checkbox(f"{t['months']} / {t['dpPct']} — {t['official']}: {q.C.offN} · {'/'.join(f'{v:g}' for v in off_dp)}%", value=not ss.manual, key=f"off_{ss.ed_ver}")
                if man == ss.manual:
                    ss.manual = not man
                    if ss.manual:
                        ss.months, ss.dp = q.C.offN, off_dp[0] if off_dp else 40
                    st.rerun()
                if ss.manual:
                    ss.months = st.slider(t["months"], 1, 18, int(ss.months or q.C.offN), key="months_sl")
                    ss.dp = st.slider(t["dpPct"], 20, 70, int(ss.dp or 40), step=5, key="dp_sl")
                    st.warning(t["offPolicy"])
    st.markdown(f'<div class="disc">{E(t["govDisc"])}</div>', unsafe_allow_html=True)


# ------------------------------------------------------------------ 4 · resumen y PDF
def validate() -> list[str]:
    errs = []
    req = [("f_cName", "fFirst"), ("f_cLast1", "fLast1"), ("f_cEmail", "fEmail"), ("f_cPhone", "fPhone"), ("f_cCloser", "fCloser")]
    missing = [t[lbl].rstrip(" *") for key, lbl in req if not str(ss[key]).strip()]
    if missing:
        errs.append(f"{t['reqMsg']} {', '.join(missing)}.")
    if ss.f_cEmail.strip() and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", ss.f_cEmail.strip()):
        errs.append(t["badEmail"])
    if ss.f_cPhone.strip() and len(re.sub(r"\D", "", ss.f_cPhone)) < 10:
        errs.append(t["badPhone"])
    if ss.f_cZip.strip() and not re.fullmatch(r"\d{5}(-\d{4})?", ss.f_cZip.strip()):
        errs.append(t["badZip"])
    if not q.L:
        errs.append(t["needCase"])
    return errs


def client_dict() -> dict:
    unit = ss.f_cUnit.strip()
    addr1 = ", ".join(s for s in [ss.f_cAddr.strip(), f"{t['units'][ss.f_cUnitT]} {unit}" if unit else ""] if s)
    addr2 = ", ".join(s for s in [ss.f_cCity.strip(), " ".join(s for s in [ss.f_cState, ss.f_cZip.strip()] if s)] if s)
    has_addr = ss.f_cAddr.strip() or unit or ss.f_cCity.strip() or ss.f_cZip.strip()
    return {"name": full_name(), "atty": ss.f_cAtty.strip(), "closer": ss.f_cCloser.strip(), "cons": ss.f_cCons, "start": ss.f_cStart, "valid": int(ss.f_cValid),
            "phone": ss.f_cPhone.strip(), "phone2": ss.f_cPhone2.strip(), "email": ss.f_cEmail.strip(), "addr": [s for s in (addr1, addr2) if s] if has_addr else []}


def make_pdf() -> tuple[bytes, str]:
    nts = [{**n, "type_label": t["nt"][n["type"]]} for n in notes_for([x.it for x in q.L], ss.lang)]
    pdf = build_pdf(q, {"sel": ss.sel}, client_dict(), nts, ss.lang)
    fname = f"CLG_{'Propuesta' if ss.lang == 'es' else 'Proposal'}_{re.sub(r'[^0-9A-Za-zÁÉÍÓÚÑáéíóúñ]+', '_', full_name())}_{date.today().isoformat()}.pdf"
    return pdf, fname


with st.container(border=True):
    step(4, t["sumT"])
    s1, s2 = st.columns([1.3, 1], gap="large")
    with s1:
        if ss.sel and q.L and q.opt(ss.sel).avail:
            o = q.opt(ss.sel)
            st.caption(f"{full_name() or '—'} · {t['liveOpt']} {ss.sel} – {t['opt' + ss.sel]}")
            labels = {kk: t[kk] for kk in ("sFull", "sP1", "sP2", "sDP", "sInst")}
            rows = [{t["schedH"][0]: lab, t["schedH"][1]: dt.strftime("%m/%d/%Y"), t["schedH"][2]: money(amt), t["schedH"][3]: money(bal)} for lab, dt, amt, bal in schedule(q, ss.sel, ss.f_cStart, labels)]
            if q.gov:
                rows.append({t["schedH"][0]: t["gPay"], t["schedH"][1]: t["atFile"], t["schedH"][2]: money(q.gov), t["schedH"][3]: "—"})
            st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")
        else:
            st.info(t["sumNone"])
    with s2:
        if ss.sel and q.L and q.opt(ss.sel).avail:
            o = q.opt(ss.sel)
            st.markdown(kv(t["base"], money(q.base)) + (kv(t["saveVs"], "−" + money(o.save)) if o.save > 0 else "") + kv(t["legal"], money(o.legal))
                        + kv(t["caseFee"], money(q.case_fee * q.persons)) + kv(t["retainer"], money(q.retainer if q.ret_on else 0)) + (kv(t["travel"], money(q.travel)) if q.travel else "")
                        + kv(t["toCLG"], money(o.clg)) + kv(t["govFees"], money(q.gov)) + kv(t["total"], money(o.total)), unsafe_allow_html=True)
        if st.button(f"⬇ {t['pdf']}", type="primary", width="stretch", key="gen_pdf"):
            errs = validate()
            if errs:
                for e in errs:
                    st.error(e)
                ss.pdf = None
            else:
                ss.pdf, ss.pdf_name = make_pdf()
                st.success(t["pdfOk"])
        if ss.pdf:
            st.download_button(t["pdfDl"], ss.pdf, file_name=ss.pdf_name, mime="application/pdf", width="stretch")

    # ------------------------------------------------------------ correo (Outlook)
    with st.expander(f"✉ {t['mailT']} · Outlook", expanded=False):
        subj, body = mailer.compose(q, ss.sel, ss.f_cName.strip(), full_name(), ss.f_cCloser.strip(), ss.lang, t)
        subj = st.text_input(t["mailSubj"], value=subj, key=f"mail_subj_{ss.lang}")
        body = st.text_area(t["mailBody"], value=body, height=260, key=f"mail_body_{ss.lang}")
        to = ss.f_cEmail.strip()
        st.markdown(kv("To", to or "—"), unsafe_allow_html=True)
        if mailer.smtp_configured(st.secrets if hasattr(st, "secrets") else {}):
            if st.button(t["mailSend"], type="primary", width="stretch", key="send_mail"):
                errs = validate()
                if errs:
                    for e in errs:
                        st.error(e)
                else:
                    pdf, fname = make_pdf()
                    try:
                        mailer.send_outlook(st.secrets, to, subj, body, pdf, fname, cc=_secret(["smtp", "cc"]))
                        st.success(f"{t['mailSent']} {to}")
                    except Exception as ex:  # noqa: BLE001
                        st.error(f"{t['mailErr']} {ex}")
        else:
            st.info(t["mailNoSmtp"])
        links = mailer.outlook_links(to, subj, body)
        l1, l2, l3 = st.columns(3)
        l1.link_button(t["mailOpen"], links["m365"], width="stretch", type="primary")
        l2.link_button(t["mailLive"], links["live"], width="stretch")
        l3.link_button(t["mailDesk"], links["desktop"], width="stretch")

    if not PRESENT and q.L:
        with st.expander(t["traceT"]):
            lines = []
            for x in q.L:
                it, p = x.it, x.pl
                lines.append(f"Row {it.id} · {x.lab}\n  C = {money(x.C)}\n  D (1 pago) = C × (1 − {x.full:g}%) = {money(x.A)}\n  E (2 pagos) = C × (1 − {x.two:g}%) = {money(x.B)}"
                             + (f"\n  {'F' if p.tier == 'p5' else 'J'} (plan) = C × (1 + {p.sur:g}%) = {money(x.P)}\n  {'G' if p.tier == 'p5' else 'K'} (DP) = plan × {x.dp_pct:g}% = {money(x.DP)}"
                                f"{'  [heredado de la fila ' + str(it.parent) + ']' if it.inherit else ''}\n  Saldo = {money(x.rem)} · cuotas oficiales {p.n}" if p else "\n  Plan: N/A → se paga completo al firmar")
                             + f"\n  Gov: {' + '.join(g['form'] + ' ' + money(g['amt']) for g in x.gov_items) or '$0'} = {money(x.gov)}")
            lines.append(f"Admin = case fee {money(q.case_fee)} × {q.persons} + retainer {money(q.retainer if q.ret_on else 0)} = {money(q.admin)}")
            lines.append(f"Travel = {money(q.travel)} · Plan: saldo {money(q.C.rem)} / {q.C.N} = {money(q.C.monthly)}")
            lines.append(f"Government fees verificados {VERIFIED}: USCIS G-1055, EOIR FY2027, H.R.1.")
            st.code("\n\n".join(lines), language=None)
    st.markdown(f'<div class="disc">{E(t["legalShort"])}</div>', unsafe_allow_html=True)

# ------------------------------------------------------------------ 5 · notas
with st.container(border=True):
    step(5, t["notesT"], t["notesP"])
    if not q.L:
        st.info(t["notesEmpty"])
    else:
        rows_ = [q.L[0].it] + CAT.ders.get(q.L[0].it.id, [])
        nts = notes_for(rows_, ss.lang)
        if not nts:
            st.info(t["notesNone"])
        ico = {"pay": "💳", "disc": "🏷️", "price": "💲", "scope": "📋"}
        for n in nts:
            orig = f'<p style="margin:4px 0 0;color:var(--mut);font-size:13px">{E(t["orig"])}: “{E(n["orig"])}”</p>' if ss.lang == "es" and n["text"] != n["orig"] else ""
            st.markdown(f'<div class="nt nt-{n["type"]}"><div class="nti">{ico[n["type"]]}</div><div><span class="bd y">{E(t["nt"][n["type"]])}</span>'
                        f'<span class="bd">{E(t["appliesTo"])}: {E(", ".join(n["applies"]))} · {t["row"]} {", ".join(map(str, n["rows"]))}</span>'
                        f'<p style="margin:6px 0 0;font-weight:600">{E(n["text"])}</p>{orig}</div></div>', unsafe_allow_html=True)
