"""Financial Model Analyzer — веб-интерфейс.
Запуск:  streamlit run app.py   → откроется http://localhost:8501
Пользователь загружает любую Excel-модель и получает: аудит, DCF-оценку, фин. анализ, чувствительность,
сценарии, Монте-Карло и инвестиционное решение + Excel/JSON-отчёт."""
import os, tempfile, hashlib
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import pipeline
from analysis.extract import ITEMS
from analysis import report as REP

st.set_page_config(page_title="Financial Model Analyzer", page_icon="📊", layout="wide")

# палитра (категориальная, проверенная на дальтонизм) и статусы
BLUE, ORANGE, AQUA, YELLOW, VIOLET, RED = "#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#6250d6", "#e34948"
GOOD, WARN, CRIT, GREY = "#0ca30c", "#fab219", "#d03b3b", "#8a8984"
STATUS = {"OK": ("✅", GOOD), "WARNING": ("⚠️", WARN), "ERROR": ("⛔", CRIT), "N/A": ("➖", GREY)}
SAMPLE = os.path.join(pipeline.ROOT, "sample_models", "Investment_Project_Model_Sample.xlsx")

st.markdown("""<style>
.verdict{padding:18px 22px;border-radius:10px;border-left:8px solid var(--c);background:rgba(127,127,127,.07);margin-bottom:10px}
.verdict h2{margin:0 0 4px 0;font-size:1.6rem}
.small{color:#777;font-size:.85rem}
div[data-testid="stMetricValue"]{font-size:1.5rem}
/* шапка */
.hero{position:relative;overflow:hidden;border-radius:16px;padding:26px 30px;margin:0 0 18px 0;color:#fff;
  background:linear-gradient(120deg,#16297a 0%,#1f4fb8 55%,#2a78d6 100%)}
.hero:after{content:"";position:absolute;right:-60px;top:-60px;width:240px;height:240px;border-radius:50%;background:rgba(255,255,255,.08)}
.hero .row{display:flex;justify-content:space-between;align-items:flex-start;gap:16px;position:relative;z-index:1}
.hero h1{color:#fff;font-size:1.9rem;margin:0 0 4px 0;padding:0;line-height:1.2}
.hero p{margin:0;opacity:.88;font-size:.98rem}
.hero .chips{display:flex;flex-wrap:wrap;gap:8px;margin-top:14px}
.hero .chip{background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.25);border-radius:999px;padding:3px 11px;font-size:.8rem}
.hero .who{text-align:right;white-space:nowrap;font-size:.82rem;opacity:.95}
.hero .who .kbtu-mark{background:#fff;color:#1f3a8a;margin-bottom:6px}
.hero .who img{height:44px;background:#fff;border-radius:8px;padding:3px;margin-bottom:6px}
@media (max-width:700px){.hero .row{flex-direction:column}.hero .who{text-align:left}}
/* карточки показателей */
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin:6px 0 16px 0}
.kpi{border-radius:12px;padding:12px 14px;background:rgba(127,127,127,.07);border:1px solid rgba(127,127,127,.16);border-top:4px solid var(--c)}
.kpi .l{font-size:.8rem;opacity:.72;margin-bottom:2px}
.kpi .v{font-size:1.45rem;font-weight:700;line-height:1.25}
.kpi .n{font-size:.76rem;margin-top:3px;color:var(--c);font-weight:600}
/* приветственный экран */
.features{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin:4px 0 90px 0}
@media (max-width:900px){.features{grid-template-columns:1fr 1fr}}
@media (max-width:560px){.features{grid-template-columns:1fr}}
.feature{border-radius:12px;padding:16px;background:rgba(127,127,127,.06);border:1px solid rgba(127,127,127,.16)}
.feature .i{font-size:1.6rem}
.feature b{display:block;margin:6px 0 4px 0;font-size:1rem}
.feature span{font-size:.86rem;opacity:.8;line-height:1.4}
.steps{display:flex;gap:12px;flex-wrap:wrap;margin:4px 0 14px 0}
.step{flex:1 1 200px;display:flex;gap:10px;align-items:flex-start;padding:12px 14px;border-radius:12px;border:1px dashed rgba(127,127,127,.35)}
.step .num{flex:none;width:28px;height:28px;border-radius:50%;background:#2a78d6;color:#fff;display:flex;align-items:center;justify-content:center;font-weight:700}
.step span{font-size:.9rem}
/* вкладки */
.stTabs [data-baseweb="tab-list"]{gap:4px}
.stTabs [data-baseweb="tab"]{padding:8px 14px;border-radius:8px 8px 0 0}
.stTabs [aria-selected="true"]{background:rgba(42,120,214,.10)}
</style>""", unsafe_allow_html=True)

TONE = {"good": (GOOD, "✓"), "warn": (WARN, "!"), "crit": (CRIT, "✕"), "info": (BLUE, "•"), "none": (GREY, "")}


def cards(items):
    """Цветные карточки показателей: (подпись, значение, пояснение, тон good/warn/crit/info/none).
    Цвет дублируется значком и текстом, чтобы смысл не держался только на цвете."""
    html = ""
    for lab, val, note, tone in items:
        c, ic = TONE.get(tone, TONE["none"])
        n = f"<div class='n'>{ic} {note}</div>" if note else ""
        html += f"<div class='kpi' style='--c:{c}'><div class='l'>{lab}</div><div class='v'>{val}</div>{n}</div>"
    st.markdown(f"<div class='kpis'>{html}</div>", unsafe_allow_html=True)


def tone_by(v, good, warn, higher_better=True):
    """Тон показателя по порогам: good — отлично, warn — пограничное, иначе crit."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "none"
    if not higher_better:
        v, good, warn = -v, -good, -warn
    return "good" if v >= good else ("warn" if v >= warn else "crit")


def layout(fig, h=380, **kw):
    kw.setdefault("hovermode", "x unified")
    top = 48
    if isinstance(kw.get("title"), str):        # заголовок сверху, легенда отдельной строкой под ним
        kw["title"] = dict(text=kw["title"], x=0, xanchor="left", y=0.98, yanchor="top")
        top = 86
    fig.update_layout(height=h, margin=dict(l=10, r=10, t=top, b=10), plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
                      legend=dict(orientation="h", y=1.02, yanchor="bottom", x=0, font=dict(size=12)), font=dict(size=13, family="Inter, Segoe UI, sans-serif"),
                      title_font=dict(size=15), barcornerradius=4, hoverlabel=dict(font_size=12), **kw)
    fig.update_xaxes(showgrid=False, showline=True, linecolor="rgba(127,127,127,.35)")
    fig.update_yaxes(gridcolor="rgba(127,127,127,.15)", zerolinecolor="rgba(127,127,127,.55)", griddash="dot")
    return fig


def money(x, cur=""):
    return "—" if x is None else f"{x:,.1f}{(' ' + cur) if cur else ''}"


def pct(x):
    return "—" if x is None or (isinstance(x, float) and np.isnan(x)) else f"{x:.1%}"


# ---------------- кэшируем тяжёлые шаги ----------------
@st.cache_resource(show_spinner=False)
def load_cached(digest, path):
    return pipeline.load(path)


@st.cache_resource(show_spinner=False)
def audit_cached(digest, path, recalc):
    return pipeline.run_audit(path, load_cached(digest, path), recalc)


@st.cache_resource(show_spinner=False)
def recalc_engine():
    """Есть ли чем пересчитать модель (в облаке Streamlit — нет)."""
    try:
        from auditor.scenarios import engine
        return engine()
    except Exception:
        return None


def save_upload(data, name):
    d = os.path.join(tempfile.gettempdir(), "fma_uploads"); os.makedirs(d, exist_ok=True)
    digest = hashlib.md5(data).hexdigest()
    p = os.path.join(d, digest + "_" + os.path.basename(name))
    if not os.path.exists(p):
        open(p, "wb").write(data)
    return digest, p


# ---------------- боковая панель ----------------
def brand_html():
    """Логотип KBTU и имя автора в левом верхнем углу. Если положить assets/kbtu_logo.png, будет настоящий логотип."""
    import base64
    p = os.path.join(pipeline.ROOT, "assets", "kbtu_logo.png")
    if os.path.exists(p):
        logo = f"<img src='data:image/png;base64,{base64.b64encode(open(p, 'rb').read()).decode()}' alt='KBTU'>"
    else:
        logo = "<span class='kbtu-mark'>KBTU</span>"
    return f"<div class='brand'>{logo}<div><b>Meiirlan</b><span>KBTU · Financial Modelling</span></div></div>"


def hero(title, sub, chips=()):
    """Шапка страницы: название, подзаголовок, «чипсы» с фактами о модели и логотип KBTU с именем справа."""
    logo = brand_html().split("<div><b>")[0].replace("<div class='brand'>", "")
    ch = "".join(f"<span class='chip'>{c}</span>" for c in chips)
    st.markdown(f"""<div class="hero"><div class="row"><div><h1>{title}</h1><p>{sub}</p>
<div class="chips">{ch}</div></div><div class="who">{logo}<div><b>Meiirlan</b></div><div>KBTU · Financial Modelling</div></div></div></div>""",
                unsafe_allow_html=True)


st.markdown("""<style>
.brand{display:flex;align-items:center;gap:10px;margin:-8px 0 6px 0}
.brand img{height:42px;width:auto}
.brand .kbtu-mark{display:inline-flex;align-items:center;justify-content:center;height:40px;padding:0 9px;border-radius:8px;
  background:#1f3a8a;color:#fff;font-weight:800;letter-spacing:.06em;font-size:.95rem}
.brand b{display:block;font-size:1rem;line-height:1.2}
.brand span{font-size:.78rem;opacity:.7}
</style>""", unsafe_allow_html=True)

OWL_SVG = """<svg viewBox="0 0 64 64" width="58" height="58" aria-hidden="true">
<ellipse cx="32" cy="38" rx="21" ry="22" fill="#1f3a8a"/><ellipse cx="32" cy="44" rx="13" ry="14" fill="#dbe6ff"/>
<path d="M13 22 L19 10 L25 19 Z M51 22 L45 10 L39 19 Z" fill="#1f3a8a"/>
<circle cx="24" cy="29" r="8.5" fill="#fff"/><circle cx="40" cy="29" r="8.5" fill="#fff"/>
<circle cx="24" cy="29" r="8.5" fill="none" stroke="#eda100" stroke-width="2.2"/><circle cx="40" cy="29" r="8.5" fill="none" stroke="#eda100" stroke-width="2.2"/>
<path d="M32.5 29 h-1" stroke="#eda100" stroke-width="2.2"/>
<circle cx="25" cy="30" r="3.6" fill="#111"/><circle cx="41" cy="30" r="3.6" fill="#111"/>
<circle cx="26.2" cy="28.8" r="1.1" fill="#fff"/><circle cx="42.2" cy="28.8" r="1.1" fill="#fff"/>
<path d="M29 36 L32 41 L35 36 Z" fill="#eda100"/>
<path d="M24 52 v-4 M29 52 v-7 M34 52 v-5 M39 52 v-9" stroke="#1baf7a" stroke-width="2.6" stroke-linecap="round"/>
</svg>"""


def guide(title, tips):
    """Персонаж-помощник в правом нижнем углу: сова-аналитик с короткими подсказками. Клик по сове сворачивает облачко."""
    items = "".join(f"<li>{t}</li>" for t in tips)
    st.markdown(f"""<details class="guide" open><summary title="Помощник: нажмите, чтобы свернуть или открыть">{OWL_SVG}</summary>
<div class="bubble"><div class="gt">{title}</div><ol>{items}</ol><div class="hint">Нажмите на сову, чтобы скрыть подсказку</div></div></details>""",
                unsafe_allow_html=True)


st.markdown("""<style>
.guide{position:fixed;right:18px;bottom:16px;z-index:1000;display:flex;flex-direction:column-reverse;align-items:flex-end;gap:8px}
.guide summary{list-style:none;cursor:pointer;width:64px;height:64px;border-radius:50%;background:#fff;
  box-shadow:0 4px 14px rgba(0,0,0,.18);display:flex;align-items:center;justify-content:center;transition:transform .15s}
.guide summary::-webkit-details-marker{display:none}
.guide summary:hover{transform:scale(1.06)}
.guide .bubble{position:absolute;right:0;bottom:76px;width:290px;background:#fff;color:#1f2937;border-radius:12px;
  padding:12px 14px 10px;box-shadow:0 6px 22px rgba(0,0,0,.2);font-size:.86rem;line-height:1.4}
.guide .bubble:after{content:"";position:absolute;right:26px;bottom:-8px;border:8px solid transparent;border-top-color:#fff;border-bottom:0}
.guide .bubble .gt{font-weight:700;margin-bottom:4px;font-size:.92rem}
.guide .bubble ol{margin:0 0 4px 0;padding-left:18px}
.guide .bubble li{margin:2px 0}
.guide .hint{font-size:.72rem;color:#6b7280}
@media (max-width:640px){.guide summary{width:52px;height:52px}.guide summary svg{width:46px;height:46px}
  .guide .bubble{width:min(260px,calc(100vw - 36px));bottom:62px;font-size:.78rem;max-height:42vh;overflow:auto;padding:10px 12px 8px}}
</style>""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown(brand_html(), unsafe_allow_html=True)
    st.title("📊 Financial Model Analyzer")
    st.caption("Автоматический аудит и анализ инвестиционной модели в Excel")
    up = st.file_uploader("Загрузите финансовую модель (.xlsx / .xlsm)", type=["xlsx", "xlsm"])
    demos = {"Aksai North (нефтяной проект, образец курса)": SAMPLE,
             "Сеть магазинов (другая разметка, RU)": os.path.join(pipeline.ROOT, "sample_models", "Demo_Retail_Chain_RU.xlsx")}
    st.session_state.setdefault("demo", "—")
    demo = st.selectbox("…или демо-модель", ["—"] + list(demos), key="demo", disabled=up is not None)
    use_sample = up is None and demo != "—"
    if use_sample:
        SAMPLE = demos[demo]
    st.divider()
    st.subheader("Параметры оценки")
    wacc_auto = st.checkbox("WACC из модели", value=True)
    wacc = None if wacc_auto else st.number_input("WACC, %", 1.0, 50.0, 12.0, 0.5) / 100
    cit = st.number_input("Ставка налога на прибыль, %", 0.0, 60.0, 20.0, 1.0,
                          help="Используется, если налог в модели не заполнен, и для приращения налога в сценариях") / 100
    with st.expander("Монте-Карло"):
        mc_n = st.select_slider("Число прогонов", [1000, 5000, 10000, 20000, 50000], 10000)
        price_sd = st.slider("Волатильность цены (σ)", 0.0, 0.5, 0.15, 0.01)
        volume_sd = st.slider("Неопределённость объёма (σ)", 0.0, 0.4, 0.10, 0.01)
        capex_max = st.slider("CAPEX: макс. перерасход (×)", 1.0, 2.0, 1.4, 0.05)
        opex_max = st.slider("OPEX: макс. перерасход (×)", 1.0, 2.0, 1.25, 0.05)
        wacc_pp = st.slider("WACC: ± п.п.", 0.0, 0.06, 0.02, 0.005)
    with st.expander("Аудит"):
        run_audit = st.checkbox("Выполнить 52 проверки аудита", True)
        if recalc_engine():
            recalc = st.checkbox("Сценарные тесты самой модели (пересчёт, ~1 мин)", False,
                                 help="Переключает сценарии и стресс-вводные в копии файла и пересчитывает её в LibreOffice или MS Excel (Windows)")
        else:
            recalc = False
            st.caption("Сценарные тесты с пересчётом доступны при локальном запуске с MS Excel или LibreOffice. "
                       "Остальные проверки и весь анализ работают.")

if up is not None:
    digest, path = save_upload(up.getvalue(), up.name)
elif use_sample and os.path.exists(SAMPLE):
    digest, path = "demo_" + os.path.splitext(os.path.basename(SAMPLE))[0], SAMPLE
else:
    hero("📊 Financial Model Analyzer",
         "Загрузите инвестиционную модель в Excel и получите аудит, оценку, анализ рисков и инвестиционное решение за минуту.",
         ["Любая годовая модель .xlsx / .xlsm", "52 проверки аудита", "DCF · риски · Монте-Карло", "Отчёт в Excel"])
    st.markdown("#### С чего начать")
    st.markdown("""<div class="steps">
<div class="step"><div class="num">1</div><span>Загрузите файл модели в панели слева или откройте демо-модель кнопкой ниже.</span></div>
<div class="step"><div class="num">2</div><span>Сайт сам найдёт шкалу лет, выручку, затраты, CAPEX, налоги и WACC.</span></div>
<div class="step"><div class="num">3</div><span>Посмотрите вердикт на вкладке «Решение» и скачайте отчёт.</span></div>
</div>""", unsafe_allow_html=True)
    b1, b2, _ = st.columns([1.3, 1.3, 3])
    b1.button("▶ Открыть демо: нефтяной проект", type="primary", width="stretch",
              on_click=lambda: st.session_state.update(demo=list(demos)[0]))
    b2.button("▶ Открыть демо: сеть магазинов", width="stretch",
              on_click=lambda: st.session_state.update(demo=list(demos)[1]))
    st.markdown("#### Что вы получите")
    feats = [("🏁", "Инвестиционное решение", "Инвестировать, с условиями или нет: с обоснованием и списком рисков."),
             ("💰", "Независимая DCF-оценка", "NPV, IRR, MIRR, PI, окупаемость и пиковое финансирование, пересчитанные из компонентов модели."),
             ("🎯", "Анализ рисков", "Торнадо, запас прочности, таблицы NPV, сценарии и 10 000 прогонов Монте-Карло."),
             ("📈", "Финансовые коэффициенты", "Маржинальность, рентабельность, долговая нагрузка и ликвидность по годам."),
             ("🔍", "Аудит модели", "Ошибки Excel, хардкоды, циклы, разные формулы в строке, проверка DCF и баланса."),
             ("📥", "Отчёт", "Все результаты в одном Excel-файле с графиком и журналом находок.")]
    st.markdown("<div class='features'>" + "".join(f"<div class='feature'><div class='i'>{i}</div><b>{t}</b><span>{s}</span></div>" for i, t, s in feats)
                + "</div>", unsafe_allow_html=True)
    guide("Привет! Я помогу начать 👋", [
        "Слева нажмите <b>Upload</b> и загрузите модель Excel (.xlsx / .xlsm).",
        "Нет своей модели? Нажмите синюю кнопку <b>«Открыть демо»</b>.",
        "Подождите 10–30 секунд: я найду структуру, проведу аудит и посчитаю NPV."])
    st.stop()

settings = dict(wacc=wacc, cit_rate=cit, mc_n=mc_n, price_sd=price_sd, volume_sd=volume_sd, capex_max=capex_max,
                opex_max=opex_max, wacc_pp=wacc_pp, run_audit=run_audit, run_recalc=recalc)
fname = up.name if up is not None else os.path.basename(SAMPLE)

with st.spinner("Читаю модель и выполняю аудит…"):
    try:
        md = load_cached(digest, path)
    except Exception as e:
        st.error(f"Не удалось прочитать файл: {e}. Поддерживаются .xlsx/.xlsm (старый .xls сохраните как .xlsx)."); st.stop()
    audit = audit_cached(digest, path, recalc) if run_audit else None

ov_key = f"overrides_{digest}"
overrides = st.session_state.get(ov_key, {})
with st.spinner("Считаю оценку, риски и Монте-Карло…"):
    o = pipeline.analyze(path, overrides, settings, md=md, audit=audit)
o["file"] = fname
cur = o["currency"]; m = o.get("metrics"); d = o["decision"]

project = md.meta.get("Project name") or md.meta.get(md.sheets[0]) or os.path.splitext(fname)[0]
hero(f"📊 {project}", "Аудит, оценка и анализ рисков инвестиционной модели",
     [f"Файл: {fname}", f"Листов: {len(md.sheets)}", f"Шкала: {md.years[0]}–{md.years[-1]}" if md.years else "Шкала не найдена",
      f"Валюта: {cur or 'не определена'}"])

guide("Модель загружена ✅ Что дальше:", [
    "<b>🏁 Решение</b>: итог — инвестировать или нет, и почему.",
    "<b>💰 DCF и NPV</b>: из чего складывается стоимость проекта.",
    "<b>🎯 Чувствительность</b>, <b>🧭 Сценарии</b>, <b>🎲 Монте-Карло</b>: риски проекта.",
    "<b>🔍 Аудит</b>: ошибки модели со ссылками на ячейки.",
    "<b>🗂 Структура</b>: если строка найдена неверно, выберите правильную.",
    "<b>📥 Отчёт</b>: скачайте всё в Excel. WACC и налог меняются слева."])

# порядок вкладок: сначала ответ, потом обоснование и риски, в конце техническая часть
TABS = {"dec": "🏁 Решение", "dcf": "💰 DCF и NPV", "sens": "🎯 Чувствительность", "scen": "🧭 Сценарии", "mc": "🎲 Монте-Карло",
        "rat": "📈 Коэффициенты", "aud": "🔍 Аудит модели", "str": "🗂 Структура", "rep": "📥 Отчёт"}
tab = dict(zip(TABS, st.tabs(list(TABS.values()))))

# ======================= Решение =======================
with tab["dec"]:
    ic, col = STATUS.get(d["color"], ("", GREY))
    st.markdown(f"<div class='verdict' style='--c:{col}'><h2>{ic} {d['verdict']}</h2>"
                f"<span class='small'>Статус модели по аудиту: <b>{audit['status'] if audit else 'аудит не выполнялся'}</b> · {o.get('fcf_source', '')}</span></div>",
                unsafe_allow_html=True)
    if m:
        spread = None if m["IRR"] is None else m["IRR"] - m["WACC"]
        pl = o["mc"]["prob_loss"] if o.get("mc") else None
        cards([
            (f"NPV, {cur}", money(m["NPV"]), "создаёт стоимость" if m["NPV"] > 0 else "разрушает стоимость", "good" if m["NPV"] > 0 else "crit"),
            ("IRR", pct(m["IRR"]), "—" if spread is None else f"{spread * 100:+.1f} п.п. к WACC {m['WACC']:.1%}", tone_by(spread, 0.03, 0)),
            ("Индекс доходности PI", "—" if m["PI"] is None else f"{m['PI']:.2f}", "выше 1 — проект окупает вложения", tone_by(m["PI"], 1.2, 1.0)),
            ("Дисконт. окупаемость", "—" if m["DPayback"] is None else f"{m['DPayback']:.1f} лет",
             "не окупается" if m["DPayback"] is None else f"в {m['DPayback year']} г.", tone_by(m["DPayback"], 7, 12, higher_better=False) if m["DPayback"] else "crit"),
            (f"Пик финансирования, {cur}", money(m["Peak funding"]), "максимальный накопленный минус", "info"),
            ("Риск убытка P(NPV<0)", pct(pl), "по Монте-Карло", tone_by(pl, 0.2, 0.4, higher_better=False)),
        ])
    a, b = st.columns(2)
    with a:
        st.subheader("✅ Почему")
        for x in d["reasons"]: st.markdown(f"- {x}")
    with b:
        st.subheader("⚠️ Условия и риски")
        for x in d["conditions"] or ["Существенных условий не выявлено."]: st.markdown(f"- {x}")
    notes = (o["inputs"].notes if o.get("inputs") else []) + (audit["notes"] if audit else [])
    if notes:
        with st.expander("Допущения расчёта"):
            for x in notes: st.markdown(f"- {x}")
    if m:
        st.subheader("Путь к окупаемости")
        cpv = np.asarray(m["Cumulative PV"], dtype=float)
        fig = go.Figure()
        fig.add_scatter(x=md.years, y=np.minimum(cpv, 0), mode="lines", line=dict(width=0), fill="tozeroy",
                        fillcolor="rgba(235,104,52,.22)", name="Ещё не окупилось", hoverinfo="skip")
        fig.add_scatter(x=md.years, y=np.maximum(cpv, 0), mode="lines", line=dict(width=0), fill="tozeroy",
                        fillcolor="rgba(27,175,122,.22)", name="Окупилось", hoverinfo="skip")
        fig.add_bar(x=md.years, y=o["fcf"], name="FCF за год", marker_color=[BLUE if v >= 0 else ORANGE for v in o["fcf"]], opacity=.85,
                    hovertemplate="%{y:,.1f}<extra>FCF</extra>")
        fig.add_scatter(x=md.years, y=cpv, name="Накопленный дисконтированный FCF", mode="lines+markers",
                        line=dict(color=AQUA, width=3, shape="spline"), marker=dict(size=7), hovertemplate="%{y:,.1f}<extra>Накопл. PV</extra>")
        if m["DPayback year"]:
            fig.add_vline(x=m["DPayback year"], line_dash="dash", line_color=GOOD,
                          annotation_text=f"окупаемость {m['DPayback year']}", annotation_position="top left")
        st.plotly_chart(layout(fig, 420, yaxis_title=cur, bargap=0.35), width="stretch")

# ======================= 2. Структура =======================
with tab["str"]:
    st.subheader("Листы модели")
    sdf = pd.DataFrame(md.structure(audit["wf"] if audit else None))
    if not audit:
        sdf = sdf.drop(columns=["Формул", "Констант"])
    st.dataframe(sdf, width="stretch", hide_index=True)
    st.subheader("Сопоставление ключевых строк")
    st.caption("Найдено автоматически по подписям (EN/RU), именованным диапазонам и единицам. Если строка определена неверно — выберите правильную и нажмите «Применить».")
    opts = md.options(); labels = {"": "— не использовать —", **{l.key: l.title for l in opts}}
    with st.form("mapping"):
        new = {}
        cols = st.columns(2)
        flow_items = [k for k, v in ITEMS.items() if v[2] != "scalar"]
        for i, k in enumerate(flow_items):
            cur_l = o["mapping"].get(k)
            keys = list(labels)
            if cur_l is not None and cur_l.key not in labels:
                keys.append(cur_l.key); labels[cur_l.key] = cur_l.title
            idx = keys.index(cur_l.key) if cur_l is not None else 0
            new[k] = cols[i % 2].selectbox(ITEMS[k][0], keys, index=idx, format_func=lambda x: labels[x], key=f"map_{digest}_{k}")
        a1, a2 = st.columns([1, 5])
        if a1.form_submit_button("Применить", type="primary"):
            st.session_state[ov_key] = {k: v for k, v in new.items()}; st.rerun()
        if a2.form_submit_button("Сбросить к автоопределению"):
            st.session_state[ov_key] = {}; st.rerun()
    if md.named:
        with st.expander(f"Именованные диапазоны ({len(md.named)})"):
            st.dataframe(pd.DataFrame([{"Имя": n, "Лист": s, "Строка": r} for (s, r), n in md.named.items()]), hide_index=True, width="stretch")

# ======================= 3. Аудит =======================
with tab["aud"]:
    if not audit:
        st.info("Аудит отключён в настройках.")
    else:
        res = audit["results"]
        ic, col = STATUS[audit["status"]]
        cnt = pd.Series([r.status for r in res]).value_counts()
        findings = [f for r in res for f in r.findings]
        sev = pd.Series([f.severity for f in findings]).value_counts() if findings else pd.Series(dtype=int)
        st_tone = {"OK": "good", "WARNING": "warn", "ERROR": "crit"}.get(audit["status"], "none")
        nc, nh, nm = (int(sev.get(k, 0)) for k in ("Critical", "High", "Medium"))
        cards([("Статус модели", f"{ic} {audit['status']}", "итог 52 проверок", st_tone),
               ("Пройдено", int(cnt.get("PASS", 0)), "проверок без замечаний", "good"),
               ("Не пройдено", int(cnt.get("FAIL", 0)), "проверок с находками", "crit" if cnt.get("FAIL", 0) else "good"),
               ("Неприменимо (N/A)", int(cnt.get("N/A", 0)), "нет данных в модели", "none"),
               ("Critical", nc, "искажают результат", "crit" if nc else "good"),
               ("High", nh, "серьёзные ошибки", "warn" if nh else "good"),
               ("Medium", nm, "стоит исправить", "info")])
        if findings:
            sc = pd.Series([f.check for f in findings]).value_counts().head(8)[::-1]
            fig = go.Figure(go.Bar(y=sc.index, x=sc.values, orientation="h", marker_color=VIOLET, text=sc.values, textposition="outside",
                                   hovertemplate="%{y}: %{x} находок<extra></extra>", cliponaxis=False))
            fig.update_xaxes(dtick=1, tickformat="d", range=[0, sc.max() * 1.12])
            st.plotly_chart(layout(fig, 60 + 34 * len(sc), title="Где больше всего находок (по проверкам)", hovermode="closest", showlegend=False),
                            width="stretch")
        if not audit["layout_matches_sample"]:
            st.warning("Разметка модели отличается от образца: структурные проверки (S) выполнены полностью, проверки, завязанные на конкретные листы образца, могут быть N/A. "
                       + " ".join(audit["notes"]))
        na = int(cnt.get("N/A", 0))
        if na:
            st.caption(f"{na} проверок N/A — соответствующие блоки модели пусты или отсутствуют; статус относится к проверенной части.")
        st.subheader("Журнал находок")
        order = {"Critical": 0, "High": 1, "Medium": 2, "Low": 3}
        flt = st.multiselect("Критичность", list(order), ["Critical", "High", "Medium"])
        df = pd.DataFrame([{"Критичность": f.severity, "Проверка": f.check, "Где": f.where, "Что не так": f.issue, "Влияние": f.impact, "Как исправить": f.fix}
                           for f in sorted(findings, key=lambda f: order[f.severity]) if f.severity in flt])
        st.dataframe(df, width="stretch", hide_index=True, height=min(600, 40 + 35 * max(1, len(df))))
        st.subheader("Все проверки")
        grp = st.radio("Группа", ["Все", "Структура", "Арифметика", "Финансы", "Изменения"], horizontal=True)
        dfc = pd.DataFrame([{"ID": r.id, "Группа": r.group, "Проверка": r.name, "Результат": r.status, "Доказательство": r.evidence}
                            for r in res if grp == "Все" or r.group == grp])
        st.dataframe(dfc.style.map(lambda v: f"color:{ {'PASS': GOOD, 'FAIL': CRIT}.get(v, GREY)}; font-weight:600", subset=["Результат"]),
                     width="stretch", hide_index=True, height=500)

# ======================= 4. Оценка DCF =======================
with tab["dcf"]:
    if not m:
        st.warning("Не найдены выручка + CAPEX или FCF. Укажите строки во вкладке «Структура».")
    else:
        st.caption(f"{o['fcf_source']}. Дисконтирование на конец года, год оценки {o['inputs'].val_year}, WACC {m['WACC']:.2%}.")
        cards([(f"NPV, {cur}", money(m["NPV"]), f"при WACC {m['WACC']:.1%}", "good" if m["NPV"] > 0 else "crit"),
               ("IRR", pct(m["IRR"]), "внутренняя норма доходности", tone_by(None if m["IRR"] is None else m["IRR"] - m["WACC"], 0.03, 0)),
               ("MIRR", pct(m["MIRR"]), "с реинвестированием по WACC", tone_by(None if m["MIRR"] is None else m["MIRR"] - m["WACC"], 0.02, 0)),
               ("Простая окупаемость", "—" if m["Payback"] is None else f"{m['Payback']:.1f} лет",
                "" if m["Payback"] is None else f"в {m['Payback year']} г.", "info"),
               (f"CAPEX всего, {cur}", money(m["Total CAPEX"]), "капитальные вложения", "none")])
        if o.get("flows"):
            df_ = np.asarray(m["DF"], dtype=float)
            comp = [(k, float(np.dot(o["flows"][k], df_))) for k in ("Выручка", "OPEX", "Фискальные платежи", "Налог на прибыль", "ΔNWC", "CAPEX")]
            comp = [(k, v) for k, v in comp if abs(v) > 1e-9]
            gap = m["NPV"] - sum(v for _, v in comp)
            if abs(gap) > 1e-6 * max(1, abs(m["NPV"])):
                comp.append(("Разница с FCF модели", gap))
            fig = go.Figure(go.Waterfall(
                x=[k for k, _ in comp] + ["NPV"], y=[v for _, v in comp] + [m["NPV"]], measure=["relative"] * len(comp) + ["total"],
                increasing=dict(marker=dict(color=BLUE)), decreasing=dict(marker=dict(color=ORANGE)), totals=dict(marker=dict(color=AQUA)),
                connector=dict(line=dict(color="rgba(127,127,127,.5)", dash="dot")),
                text=[f"{v:,.0f}" for _, v in comp] + [f"{m['NPV']:,.0f}"], textposition="outside",
                hovertemplate="%{x}: %{y:,.1f}<extra></extra>"))
            st.plotly_chart(layout(fig, 420, title="Как получается NPV: приведённая стоимость каждой статьи", yaxis_title=cur,
                                   hovermode="closest", showlegend=False), width="stretch")
        if o.get("model_npv") is not None:
            diff = m["NPV"] - o["model_npv"]
            st.info(f"NPV в модели: {o['model_npv']:,.2f}; независимый пересчёт: {m['NPV']:,.2f} (разница {diff:,.2f}).")
        if o.get("flows"):
            fl = o["flows"]; fig = go.Figure()
            for k, colr in (("Выручка", BLUE), ("OPEX", ORANGE), ("Фискальные платежи", YELLOW), ("Налог на прибыль", VIOLET), ("ΔNWC", GREY), ("CAPEX", RED)):
                fig.add_bar(x=md.years, y=fl[k], name=k, marker_color=colr, hovertemplate=f"{k}: %{{y:,.1f}}<extra></extra>")
            fig.add_scatter(x=md.years, y=o["fcf"], name="FCF", mode="lines+markers", line=dict(color="#111", width=2), marker=dict(size=8))
            st.plotly_chart(layout(fig, 430, barmode="relative", bargap=0.25, title="Из чего складывается FCF", yaxis_title=cur), width="stretch")
        rows = {}
        if o.get("flows"):
            for k in ("Выручка", "OPEX", "Фискальные платежи", "EBITDA", "Налог на прибыль", "ΔNWC", "CAPEX"): rows[k] = o["flows"][k]
        rows.update({"FCF": o["fcf"], "Коэф. дисконтирования": m["DF"], "PV FCF": m["PV"], "Накопленный FCF": m["Cumulative"], "Накопленный PV": m["Cumulative PV"]})
        st.dataframe(pd.DataFrame(rows, index=md.years).T.style.format("{:,.2f}"), width="stretch")

# ======================= 5. Фин. анализ =======================
with tab["rat"]:
    rat = o.get("ratios") or []
    if not rat:
        st.info("Для коэффициентов нужны выручка, прибыль, баланс или долг — в модели они не найдены.")
    else:
        from analysis.ratios import summary
        sm = pd.DataFrame(summary(rat))
        def fmt_row(r):
            f = (lambda v: "—" if v is None or pd.isna(v) else (f"{v:.1%}" if r["Ед."] == "%" else f"{v:,.2f}"))
            return pd.Series({"Группа": r["Группа"], "Показатель": r["Показатель"], "Формула": r["Формула"], "Среднее": f(r["Среднее"]), "Мин": f(r["Мин"]), "Макс": f(r["Макс"])})
        st.subheader("Сводка коэффициентов (по годам с деятельностью)")
        st.dataframe(sm.apply(fmt_row, axis=1), width="stretch", hide_index=True)
        pct_r = [(n, v) for g, n, f, v, u in rat if u == "%"]
        if pct_r:
            pick = st.multiselect("Показатели на графике", [n for n, _ in pct_r], [n for n, _ in pct_r][:3])
            fig = go.Figure()
            for i, (n, v) in enumerate([x for x in pct_r if x[0] in pick]):
                fig.add_scatter(x=md.years, y=np.where(np.isfinite(v), v, None), name=n, mode="lines+markers",
                                line=dict(width=2, color=[BLUE, ORANGE, AQUA, YELLOW, VIOLET, RED][i % 6]), marker=dict(size=8))
            st.plotly_chart(layout(fig, yaxis_tickformat=".0%"), width="stretch")
        st.subheader("По годам")
        st.dataframe(pd.DataFrame({n: v for g, n, f, v, u in rat}, index=md.years).T.style.format(lambda v: "—" if pd.isna(v) else f"{v:,.3f}"),
                     width="stretch")
        if o.get("inputs") is not None and o["inputs"].production is not None and m:
            prod = o["inputs"].production.sum()
            if prod > 0:
                st.caption(f"Удельно на весь объём ({prod:,.1f} ед.): CAPEX {m['Total CAPEX'] / prod:,.3f}, NPV {m['NPV'] / prod:,.3f} {cur} на единицу.")

# ======================= 6. Чувствительность =======================
with tab["sens"]:
    if not o.get("tornado"):
        st.info("Чувствительность доступна, когда найдены выручка и CAPEX.")
    else:
        base = o["sens_base"]; tor = o["tornado"]
        st.caption(f"Базовый NPV = {base:,.1f} {cur}. Каждый драйвер меняется на ±20% при прочих равных.")
        fig = go.Figure()
        y = [r["Драйвер"] for r in tor][::-1]
        fig.add_bar(y=y, x=[r["-20%"] - base for r in tor][::-1], base=base, orientation="h", name="−20%", marker_color=ORANGE,
                    hovertemplate="%{y} −20%%: NPV %{customdata:,.1f}<extra></extra>", customdata=[r["-20%"] for r in tor][::-1])
        fig.add_bar(y=y, x=[r["+20%"] - base for r in tor][::-1], base=base, orientation="h", name="+20%", marker_color=BLUE,
                    hovertemplate="%{y} +20%%: NPV %{customdata:,.1f}<extra></extra>", customdata=[r["+20%"] for r in tor][::-1])
        fig.add_vline(x=base, line_color=GREY); fig.add_vline(x=0, line_dash="dot", line_color=CRIT)
        st.plotly_chart(layout(fig, 360, barmode="overlay", title="Торнадо: NPV при изменении драйвера на ±20%", hovermode="closest", xaxis_title=f"NPV, {cur}"),
                        width="stretch")
        a, b = st.columns(2)
        with a:
            st.subheader("Запас прочности")
            st.caption("Насколько может ухудшиться драйвер, прежде чем NPV станет нулевым")
            be_rows = []
            for k, (lab, v) in o["breakeven"].items():
                txt = "не обнуляет NPV" if v == float("inf") else ("NPV ≤ 0 уже в базе" if v is None else f"{v:+.1%}")
                be_rows.append({"Драйвер": lab, "Изменение до NPV = 0": txt})
            st.dataframe(pd.DataFrame(be_rows), hide_index=True, width="stretch")
            st.subheader("Задержка запуска")
            st.dataframe(pd.DataFrame(o["delay"]).style.format({"NPV": "{:,.1f}"}), hide_index=True, width="stretch")
        with b:
            st.subheader("Таблица NPV")
            choice = st.radio("Факторы", ["Цена × WACC", "Цена × CAPEX"], horizontal=True)
            g = o["grid_price_wacc"] if choice == "Цена × WACC" else o["grid_price_capex"]
            ticks = ["−20%", "−10%", "0%", "+10%", "+20%"]
            lim = float(np.abs(g).max()) or 1
            fig = go.Figure(go.Heatmap(z=g, x=ticks, y=ticks, zmin=-lim, zmax=lim, colorscale=[[0, ORANGE], [0.5, "#f0efec"], [1, BLUE]],
                                       text=[[f"{v:,.0f}" for v in row] for row in g], texttemplate="%{text}", xgap=2, ygap=2,
                                       hovertemplate="Цена %{y}, " + choice.split("× ")[1] + " %{x}: NPV %{z:,.1f}<extra></extra>"))
            fig.update_xaxes(type="category"); fig.update_yaxes(type="category")
            st.plotly_chart(layout(fig, 360, xaxis_title=choice.split("× ")[1], yaxis_title="Цена", hovermode="closest"), width="stretch")
        st.subheader("Паутинная диаграмма")
        fig = go.Figure(); steps = [-0.2, -0.1, 0, 0.1, 0.2]
        for i, r in enumerate(tor):
            fig.add_scatter(x=[f"{s:+.0%}" for s in steps], y=[r["-20%"], r["-10%"], base, r["+10%"], r["+20%"]], name=r["Драйвер"],
                            mode="lines+markers", line=dict(width=2, color=[BLUE, ORANGE, AQUA, YELLOW, VIOLET][i % 5]), marker=dict(size=8))
        st.plotly_chart(layout(fig, yaxis_title=f"NPV, {cur}"), width="stretch")

# ======================= 7. Сценарии =======================
with tab["scen"]:
    if not o.get("scenarios"):
        st.info("Сценарии доступны, когда найдены выручка и CAPEX.")
    else:
        st.caption("Сценарии задаются множителями к базовым рядам модели. Отредактируйте таблицу и нажмите «Пересчитать».")
        from analysis.risk import SCENARIOS, scenarios as run_scen
        ed = pd.DataFrame([{"Сценарий": k, "Цена": v["price"], "Объём": v["volume"], "OPEX": v["opex_m"], "CAPEX": v["capex_m"],
                            "WACC ×": v["wacc_m"], "Задержка, лет": v["delay"]} for k, v in SCENARIOS.items()])
        ed = st.data_editor(ed, hide_index=True, width="stretch", num_rows="dynamic", key=f"scen_{digest}")
        presets = {r["Сценарий"]: dict(price=r["Цена"], volume=r["Объём"], opex_m=r["OPEX"], capex_m=r["CAPEX"], wacc_m=r["WACC ×"], delay=int(r["Задержка, лет"]))
                   for _, r in ed.dropna().iterrows()}
        sc = run_scen(o["inputs"], presets)
        st.dataframe(pd.DataFrame([{k: v for k, v in s.items() if k != "fcf"} for s in sc]).style.format(
            {"WACC": "{:.1%}", "IRR": lambda v: pct(v), "NPV": "{:,.1f}", "PI": lambda v: "—" if v is None else f"{v:.2f}",
             "Окупаемость": lambda v: "—" if v is None else f"{v:.1f}", "Дисконт. окупаемость": lambda v: "—" if v is None else f"{v:.1f}",
             "Цена": "{:.2f}", "Объём": "{:.2f}", "OPEX": "{:.2f}", "CAPEX": "{:.2f}"}), hide_index=True, width="stretch")
        a, b = st.columns([2, 3])
        with a:
            fig = go.Figure(go.Bar(x=[s["NPV"] for s in sc], y=[s["Сценарий"] for s in sc], orientation="h",
                                   marker_color=[BLUE if s["NPV"] >= 0 else ORANGE for s in sc],
                                   text=[f"{s['NPV']:,.0f}" for s in sc], textposition="outside", cliponaxis=False,
                                   hovertemplate="%{y}: NPV %{x:,.1f}<extra></extra>"))
            lo, hi = min(0, *[s["NPV"] for s in sc]), max(0, *[s["NPV"] for s in sc])
            pad = 0.25 * (hi - lo or 1)
            fig.update_xaxes(range=[lo - (pad if lo < 0 else 0), hi + (pad if hi > 0 else 0)])
            fig.add_vline(x=0, line_color=GREY)
            st.plotly_chart(layout(fig, 380, title="NPV по сценариям", xaxis_title=cur, hovermode="closest", showlegend=False),
                            width="stretch")
        with b:
            fig = go.Figure()
            for i, s in enumerate(sc):
                fig.add_scatter(x=md.years, y=np.cumsum(s["fcf"]), name=s["Сценарий"], mode="lines",
                                line=dict(width=2.5, shape="spline", color=[ORANGE, BLUE, AQUA, YELLOW, VIOLET][i % 5]))
            st.plotly_chart(layout(fig, 380, title="Накопленный FCF по сценариям", yaxis_title=cur), width="stretch")
        if audit and audit.get("extra"):
            st.subheader("Сценарии самой модели (пересчёт LibreOffice)")
            for key, title in (("scenarios", "Переключатель сценария"), ("stress", "Стресс-тесты"), ("sens", "Чувствительность")):
                if key in audit["extra"]:
                    st.markdown(f"**{title}**"); st.dataframe(pd.DataFrame(audit["extra"][key]), hide_index=True, width="stretch")

# ======================= 8. Монте-Карло =======================
with tab["mc"]:
    mc = o.get("mc")
    if not mc:
        st.info("Монте-Карло доступно, когда найдены выручка и CAPEX.")
    else:
        cards([(f"Ожидаемый NPV, {cur}", money(mc["mean"]), "среднее по прогонам", "good" if mc["mean"] > 0 else "crit"),
               ("Медиана (P50)", money(mc["p50"]), "половина исходов выше", "good" if mc["p50"] > 0 else "crit"),
               ("Диапазон P5 … P95", f"{mc['p5']:,.0f} … {mc['p95']:,.0f}", "90% исходов внутри", "info"),
               ("Риск убытка P(NPV<0)", pct(mc["prob_loss"]), "доля прогонов с NPV < 0", tone_by(mc["prob_loss"], 0.2, 0.4, higher_better=False)),
               ("CVaR 5%", money(mc["cvar5"]), "средний NPV в худших 5%", "good" if mc["cvar5"] > 0 else "warn")])
        a, b = st.columns([3, 2])
        with a:
            v = mc["npv"]; fig = go.Figure()
            fig.add_histogram(x=v[v < 0], nbinsx=40, name="NPV < 0", marker_color=ORANGE, marker_line=dict(color="white", width=1))
            fig.add_histogram(x=v[v >= 0], nbinsx=40, name="NPV ≥ 0", marker_color=BLUE, marker_line=dict(color="white", width=1))
            for q, lab in ((mc["p5"], "P5"), (mc["p50"], "P50"), (mc["p95"], "P95")):
                fig.add_vline(x=q, line_dash="dot", line_color=GREY, annotation_text=lab, annotation_position="top")
            st.plotly_chart(layout(fig, 400, barmode="overlay", title=f"Распределение NPV, {mc['n']:,} прогонов", xaxis_title=f"NPV, {cur}", hovermode="closest"),
                            width="stretch")
        with b:
            imp = mc["importance"]; fig = go.Figure()
            fig.add_bar(y=list(imp)[::-1], x=list(imp.values())[::-1], orientation="h",
                        marker_color=[BLUE if x > 0 else ORANGE for x in list(imp.values())[::-1]], hovertemplate="%{y}: %{x:+.2f}<extra></extra>")
            st.plotly_chart(layout(fig, 400, title="Что двигает NPV (ранговая корреляция)", hovermode="closest", xaxis_range=[-1, 1]), width="stretch")
        s = np.sort(mc["npv"]); fig = go.Figure()
        fig.add_scatter(x=s, y=np.arange(1, len(s) + 1) / len(s), mode="lines", line=dict(color=BLUE, width=2), name="P(NPV ≤ x)")
        fig.add_vline(x=0, line_color=CRIT, line_dash="dot")
        st.plotly_chart(layout(fig, 300, title="Кумулятивная вероятность", yaxis_tickformat=".0%", xaxis_title=f"NPV, {cur}"), width="stretch")
        if len(mc["irr"]):
            st.caption(f"IRR по симуляциям: медиана {np.median(mc['irr']):.1%}, P5 {np.percentile(mc['irr'], 5):.1%}, P95 {np.percentile(mc['irr'], 95):.1%}.")
        with st.expander("Допущения симуляции"):
            st.json({k: str(v) for k, v in mc["params"].items()})

# ======================= 9. Отчёт =======================
with tab["rep"]:
    st.subheader("Скачать результаты")
    tmp = os.path.join(tempfile.gettempdir(), f"analysis_{digest}.xlsx")
    REP.write(tmp, o)
    base = os.path.splitext(fname)[0]
    c = st.columns(2)
    c[0].download_button("📥 Полный отчёт (Excel)", open(tmp, "rb").read(), f"analysis_{base}.xlsx",
                         "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", width="stretch")
    c[1].download_button("📥 Результаты (JSON)", REP.to_json(o).encode("utf-8"), f"analysis_{base}.json", "application/json", width="stretch")
    st.markdown("**Листы отчёта:** Решение · Оценка DCF · Фин. анализ · Чувствительность · Сценарии и МК · Аудит — сводка · Checks · Findings · Сопоставление")
