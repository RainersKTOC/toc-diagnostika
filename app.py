"""
app.py — THRUVIA: Finanšu analīzes un vadības lēmumu modelēšanas sistēma (v33.0)
Bez nonlocal kļūdām | Precīza Demo / Standarts / Premium + Stripe sinhronizācija |
Precīzs Par THRUVIA teksts & Lietošanas noteikumi | Peldošais Asistents apakšā pa labi |
Fiksēta Virtuālā eksperta struktūra (max_tokens=4096) | Salabota Simulācijas manuālā rediģēšana
Project ID: amprqueamdcxpjufigvm
"""
from __future__ import annotations
import base64
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import datetime, date, timedelta, timezone
from email.mime.text import MIMEText
import hashlib
import hmac
import io
import json
import os
from pathlib import Path
import re
import smtplib
import urllib.parse
import urllib.request
import zipfile
from zoneinfo import ZoneInfo

import altair as alt
import anthropic
import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from db import SupabaseProfileStore
from toc_engine import (
    GROUPS,
    SUBGROUP_LABELS,
    LABEL_TO_KEY,
    MAIN_GROUP_TO_DEFAULT_SUB,
    FILLS,
    compute_toc,
)
from toc_ingest import (
    Structure,
    analyze,
    evaluate_failsafe,
    extract_lines,
    load_excel_formula_rows,
    load_grids,
    pick_sheet,
    request_structure,
)

APP_VERSION = "v33.0"
MODEL = "claude-sonnet-4-6"
MAX_PZA_PER_MONTH = 3
VAT_RATE = 0.21

st.set_page_config(
    page_title="THRUVIA — Finanšu analīze un vadības lēmumu modelēšana",
    layout="wide",
    initial_sidebar_state="collapsed",
)

LEGAL_PROVIDER_DETAILS = {
    "company": "SIA B4B (THRUVIA pakalpojuma uzturētājs)",
    "reg_no": "[Ievietot uzņēmuma reģistrācijas numuru]",
    "vat_no": "[Ievietot PVN reģistrācijas numuru, ja attiecināms]",
    "address": "[Ievietot juridisko adresi, Rīga, LV-XXXX, Latvija]",
    "email": "info@b4b.lv",
    "website": "https://b4b.lv",
    "effective_date": "30.12.2026.",
}

LEGAL_DISCLAIMER_SHORT = (
    "Atruna: THRUVIA ir informatīvs finanšu datu vizualizācijas un vadības scenāriju modelēšanas instruments. "
    "Sistēma, tās MI funkcijas un pakalpojuma sniedzējs nesniedz licencētas finanšu, investīciju, nodokļu vai grāmatvedības konsultācijas "
    "un neuzņemas atbildību par lēmumiem, kas pieņemti, balstoties uz sistēmas aprēķiniem."
)

# 5 galveno bloku divvalodu nosaukumi galvenajā tabulā un PDF
MAIN_ROW_DISPLAY_LABELS = {
    "S": "S — Ieņēmumi (Sales)",
    "TVC": "TVC — Pilnībā mainīgās izmaksas (Truly Variable Costs)",
    "T": "T — Caurlaidība (Throughput = S − TVC)",
    "OE": "OE — Uzturēšanas izmaksas (Operating Expenses)",
    "NP": "NP — TOC Neto peļņa (Net Profit = T − OE)",
}

# PZA sagatavošanas instrukcija (S apakšgrupas, TVC pēc BOM + tiešā piegāde, Personāla sadalījums, OE un ikmēneša pievienošana)
PZA_PREPARATION_GUIDE_MD = """
### PZA faila sagatavošanas instrukcija (pirms augšupielādes)

Lai THRUVIA automātiski, precīzi un **bez cilvēka iesaistes** nolasītu jūsu uzņēmuma datus, PZA failam (`.xlsx` vai `.csv`) jābūt pa mēnešiem (katrs mēnesis savā kolonnā) ar skaidri nodalītām pamatkategorijām:

#### 1. Ieņēmumi (S — Sales)
Norādiet pamatdarbības realizācijas ieņēmumus (neto apgrozījumu bez PVN). Ja uzņēmumam ir vairāki ieņēmumu virzieni (piem., sērijveida produkcija, individuālie pasūtījumi, pakalpojumi), lieciet tos atsevišķās rindās — sistēma tos apvienos kopējā **S** blokā, bet pārskatā tie **parādīsies kā atsevišķas apakšgrupas**.

#### 2. Pilnībā mainīgās izmaksas (TVC — Truly Variable Costs)
Nodaliet atsevišķās rindās tikai tās izmaksas, **kas konkrēti attiecas uz katru pārdoto produktu vai pakalpojumu**:
* **izejvielas, materiāli un komplektējošās detaļas** *(tieši pēc BOM — Bill of Materials jeb produkta receptes / sastāvdaļu saraksta)*;
* **preces tālākpārdošanai**;
* **produkta tiešais iepakojums un konkrētās preces tiešās piegādes izmaksas klientam** *(tās nav uzņēmuma vispārējās transporta vai autoparka uzturēšanas izmaksas — pie TVC attiecina tikai konkrētās preces piegādi klientam)*.

*Svarīgi:* **TVC neietilpst** ne darbinieku algas, ne telpu noma, ne komunālie maksājumi, ne citas uzņēmuma vispārējās izmaksas — visas šīs izmaksas attiecas uz **OE**.

#### 3. Personāla sadalījums (OE)
Sadaliet personāla izmaksas (algas kopā ar darba devēja sociālajām iemaksām) divās kategorijās:
* **Vērtību radošais personāls** – darbinieki, kuri tieši piedalās klientam realizējamā produkta vai pakalpojuma radīšanā (ražošanas strādnieki, konkrētu pasūtījumu projektētāji u. c.).
* **Atbalsta personāls (visi pārējie darbinieki)** – darbinieki, kuri nodrošina uzņēmuma funkcionēšanu un attīstību (vadība, administrācija, pārdošana, plānošana, remonts, apkope, jaunu produktu izstrāde u. c.).

Sadalījumu veiciet pēc darbinieka **pamatfunkcijas**, nevis amata nosaukuma vai piederības uzņēmuma struktūrvienībai. Piederība ražošanas departamentam automātiski nenozīmē piederību vērtību radošā personāla kategorijai. Piemēram, ražošanas vadītāji, plānotāji, remonta un apkopes personāls, kā arī ražošanas administrācija ir pieskaitāmi atbalsta personālam, ja tā ir viņu pamatfunkcija. Ja darbinieks veic abu kategoriju funkcijas, attieciniet viņu uz kategoriju, kurai viņš velta lielāko darba laika daļu. Detalizēta darba laika un izmaksu sadalīšana nav nepieciešama.

#### 4. Pārējās uzturēšanas izmaksas (OE) — ieteicamās pamatgrupas
Lai pārskats un Ventiļu kontrole sniegtu maksimālu pārskatāmību, ieteicams PZA nodalīt šādas OE pamatgrupas:
* **Mārketings un reklāma**;
* **Pārdošanas platformas, komisijas un pārējās pārdošanas izmaksas** *(pārdošanas komisijas TOC loģikā ir OE)*;
* **Telpu noma, komunālie un energoresursi**;
* **Iekārtu uzturēšana, serviss un uzņēmuma transports**;
* **Biroja, IT, sakaru, grāmatvedības un juridiskie izdevumi**;
* **Procentu maksājumi un nodokļi**;
* **Pārējās administrācijas un saimnieciskās darbības izmaksas**.

#### 5. Neiekļaujamās pozīcijas (automātiska izslēgšana)
Pamatlīdzekļu nolietojums (amortizācija), uzkrājumi un aktīvu pārvērtēšana var palikt PZA failā — ja tie ir skaidri nosaukti, sistēma tos automātiski izslēgs no operatīvā TOC aprēķina.

#### 6. Ikmēneša datu papildināšana
Katru mēnesi sadaļā **+ Jauns PZA** pievienojiet jauno mēnesi ar jauno PZA failu — tas var būt fails **tikai par vienu jauno mēnesi** vai arī **visi iepriekšējie mēneši kopā ar jauno**; sistēma pati atpazīs esošo struktūru un pievienos jauno mēnesi klāt.
"""

EXCLUDED_LABEL = "Neiekļautie konti (ārpus TOC aprēķina)"
_old_excl_lbl = SUBGROUP_LABELS.get("EXCLUDED")
if _old_excl_lbl and _old_excl_lbl != EXCLUDED_LABEL:
    LABEL_TO_KEY.pop(_old_excl_lbl, None)
GROUPS["EXCLUDED"] = (EXCLUDED_LABEL, "EXCL")
SUBGROUP_LABELS["EXCLUDED"] = EXCLUDED_LABEL
LABEL_TO_KEY[EXCLUDED_LABEL] = "EXCLUDED"

INVESTMENT_LABEL = "Investīcijas (I — ārpus OE)"
GROUPS["INV_CAPEX"] = (INVESTMENT_LABEL, "INV")
SUBGROUP_LABELS["INV_CAPEX"] = INVESTMENT_LABEL
LABEL_TO_KEY[INVESTMENT_LABEL] = "INV_CAPEX"
MAIN_GROUP_TO_DEFAULT_SUB["INV"] = "INV_CAPEX"

for _fk, _fval in (
    ("T_CHILD", ("DAEEF3", False, "000000")),
    ("T_SUBTOTAL", ("DAEEF3", False, "000000")),
    ("S_SUBTOTAL", (FILLS["S_CHILD"][0], False, "000000")),
    ("TVC_SUBTOTAL", (FILLS["TVC_CHILD"][0], False, "000000")),
    ("S_DETAIL", (FILLS["S_CHILD"][0], False, "000000")),
    ("TVC_DETAIL", (FILLS["TVC_CHILD"][0], False, "000000")),
    ("S_NEW_PROD", (FILLS["S_CHILD"][0], False, "000000")),
    ("TVC_NEW_PROD", (FILLS["TVC_CHILD"][0], False, "000000")),
    ("T_NEW_PROD", ("DAEEF3", False, "000000")),
):
    if _fk not in FILLS:
        FILLS[_fk] = _fval

EXTRA_OE_SUBGROUPS = {
    "OE_ADMIN_OTHER": ("Pārējās administrācijas izmaksas", "OE"),
    "OE_SALES_OTHER": ("Pārējās pārdošanas izmaksas", "OE"),
}
for k_ext, (lbl_ext, mc_ext) in EXTRA_OE_SUBGROUPS.items():
    if k_ext not in GROUPS:
        GROUPS[k_ext] = (lbl_ext, mc_ext)
    if k_ext not in SUBGROUP_LABELS:
        SUBGROUP_LABELS[k_ext] = lbl_ext
    LABEL_TO_KEY[lbl_ext] = k_ext

if "OE_OPER_OTHER" in GROUPS:
    _dup_lbl = SUBGROUP_LABELS.pop("OE_OPER_OTHER", None)
    GROUPS.pop("OE_OPER_OTHER", None)
    if _dup_lbl:
        LABEL_TO_KEY.pop(_dup_lbl, None)

DEMO_SUBGROUPS = {
    "DEMO_S_SERIAL": ("Sērijveida produkcijas realizācija", "S"),
    "DEMO_S_CUSTOM": ("Individuālie ražošanas pasūtījumi", "S"),
    "DEMO_TVC_RAW": ("Izejvielas un komponentes (pēc BOM)", "TVC"),
    "DEMO_TVC_PACK": ("Iepakojums un tiešā piegāde klientam", "TVC"),
    "DEMO_OE_ADM_W": ("Atbalsta personāla algas (+ sociālās iemaksas)", "OE"),
    "DEMO_OE_WRK_W": ("Vērtību radošā personāla algas (+ sociālās iemaksas)", "OE"),
    "DEMO_OE_PREM": ("Ražošanas telpu noma un energoresursi", "OE"),
    "DEMO_OE_MKT": ("Mārketings un pārdošanas veicināšana", "OE"),
    "DEMO_OE_SALES_C": ("Pārdošanas komisijas un bonusi", "OE"),
    "DEMO_OE_EQUIP": ("Iekārtu uzturēšana un serviss", "OE"),
    "DEMO_OE_OFF": ("Birojs, IT un administrācijas izdevumi", "OE"),
}
for dk, (dlbl, dmc) in DEMO_SUBGROUPS.items():
    GROUPS[dk] = (dlbl, dmc)
    SUBGROUP_LABELS[dk] = dlbl
    if dlbl not in LABEL_TO_KEY:
        LABEL_TO_KEY[dlbl] = dk

WAREHOUSE_CATEGORIES = [
    ("raw", "Izejvielas un materiāli"),
    ("wip", "Nepabeigtie ražojumi (WIP)"),
    ("finished", "Gatavā produkcija / Preces"),
]
WH_LABEL_TO_KEY = {lbl: k for k, lbl in WAREHOUSE_CATEGORIES}


def now_riga() -> datetime:
    try:
        return datetime.now(ZoneInfo("Europe/Riga"))
    except Exception:
        return datetime.now(timezone(timedelta(hours=2)))


def fmt_iso_dt_lv(iso_str: str | None) -> str:
    s = str(iso_str or "").strip()
    if not s:
        return "—"
    for fmt, slen in (("%Y-%m-%dT%H:%M", 16), ("%Y-%m-%d %H:%M", 16), ("%Y-%m-%d", 10)):
        try:
            dt = datetime.strptime(s[:slen], fmt)
            return dt.strftime("%d.%m.%Y. %H:%M") if "H" in fmt else dt.strftime("%d.%m.%Y.")
        except Exception:
            pass
    return s[:16].replace("T", " ")


def fmt_period_span(months: list[str] | None) -> str:
    if not months:
        return "Nav izvēlēts periods"
    if len(months) == 1:
        return f"{months[0]} (1 mēn.)"
    return f"{months[0]} – {months[-1]} ({len(months)} mēn.)"


def fmt_num(x) -> str:
    return "" if pd.isna(x) else f"{x:,.0f}".replace(",", " ")


def fmt_eur_dec(x: float) -> str:
    return f"{x:,.2f}".replace(",", " ").replace(".", ",")


def fmt_pct_int(x) -> str:
    return "" if pd.isna(x) else f"{x * 100:.0f}%"


def parse_spaced_eur(raw_val: str | float | int | None, default: float = 0.0, allow_negative: bool = False) -> float:
    if raw_val is None:
        return default
    if isinstance(raw_val, (int, float)):
        if pd.isna(raw_val):
            return default
        v = float(raw_val)
        return v if allow_negative else max(0.0, v)
    s = str(raw_val).replace("€", "").replace("EUR", "").replace(" ", "").replace("\u00a0", "").replace(",", ".").strip()
    if not s or s.lower() in ("none", "nan", "-", "+"):
        return default
    try:
        v = float(s)
        return v if allow_negative else max(0.0, v)
    except ValueError:
        return default


def parse_pct_input(raw_val: str | float | int | None, default: float = 0.0) -> float:
    if raw_val is None:
        return default
    if isinstance(raw_val, (int, float)):
        return default if pd.isna(raw_val) else float(raw_val)
    s = str(raw_val).replace("%", "").replace(" ", "").replace("\u00a0", "").replace(",", ".").strip()
    if not s or s.lower() in ("none", "nan", "-", "+"):
        return default
    try:
        return float(s)
    except ValueError:
        return default


def eur_space_input(
    label: str,
    default_val: float = 0.0,
    key: str = "",
    allow_negative: bool = False,
    placeholder: str = "piem., 10 000",
    help_text: str | None = None,
) -> float:
    txt_key = f"{key}__eur_txt"
    if txt_key not in st.session_state:
        st.session_state[txt_key] = fmt_num(default_val) if abs(default_val) > 0.001 else "0"

    def _reformat_on_change():
        parsed = parse_spaced_eur(st.session_state.get(txt_key, "0"), default=0.0, allow_negative=allow_negative)
        st.session_state[txt_key] = fmt_num(parsed)

    raw_str = st.text_input(label, key=txt_key, placeholder=placeholder, help=help_text, on_change=_reformat_on_change)
    return parse_spaced_eur(raw_str, default=default_val, allow_negative=allow_negative)


def split_vat_inclusive(gross_eur: float, vat_rate: float = VAT_RATE) -> tuple[float, float]:
    net = round(gross_eur / (1.0 + vat_rate), 2)
    return net, round(gross_eur - net, 2)


def generate_training_slots_lv(days_ahead: int = 8) -> list[str]:
    wd_lv = {0: "Pirmdiena", 1: "Otrdiena", 2: "Trešdiena", 3: "Ceturtdiena", 4: "Piektdiena"}
    slots: list[str] = []
    cur = now_riga().date() + timedelta(days=1)
    added_days = 0
    while added_days < days_ahead and len(slots) < 18:
        if cur.weekday() < 5:
            d_str = cur.strftime("%d.%m.%Y.")
            w_name = wd_lv[cur.weekday()]
            for hr in ("10:00 – 11:00", "13:00 – 14:00", "15:30 – 16:30"):
                slots.append(f"{w_name}, {d_str} plkst. {hr}")
            added_days += 1
        cur += timedelta(days=1)
    return slots


def register_custom_subgroup(key: str, label: str, main_code: str = "OE") -> None:
    old_lbl = SUBGROUP_LABELS.get(key)
    if old_lbl and old_lbl != label:
        LABEL_TO_KEY.pop(old_lbl, None)
    GROUPS[key] = (label, main_code)
    SUBGROUP_LABELS[key] = label
    LABEL_TO_KEY[label] = key


def get_subgroups_for_main_code(main_code: str, include_demo: bool = False) -> list[str]:
    res = []
    for k, (lbl, mc) in GROUPS.items():
        if not include_demo and k.startswith("DEMO_"):
            continue
        if mc == main_code and lbl not in res:
            res.append(lbl)
    return res


def is_wage_row_label(label: str) -> bool:
    k = LABEL_TO_KEY.get(str(label).strip(), "")
    if k in ("OE_ADMIN_WAGES", "OE_WORKER_WAGES", "DEMO_OE_ADM_W", "DEMO_OE_WRK_W"):
        return True
    low = str(label or "").lower()
    return (
        (("alga" in low or "atalgojum" in low) and "sociāl" in low)
        or low.startswith(("administrācijas algas", "strādnieku algas", "ražošanas strādnieku algas", "atbalsta personāla algas", "vērtību radošā personāla algas"))
    )


def fmt_acc_count_lv(n: int) -> str:
    return f"{n} konts" if (n % 10 == 1 and n % 100 != 11) else f"{n} konti"


MAIN_GROUP_OPTIONS = [
    "S (Ieņēmumi)",
    "TVC (Pilnībā mainīgās izmaksas)",
    "Uzturēšanas izmaksas (OE)",
    "Neiekļaut (ārpus TOC aprēķina)",
]
INVESTMENT_MAIN_OPTION = "Investīcijas (I — ārpus OE)"


def get_active_main_group_options(include_investments: bool = False) -> list[str]:
    return (MAIN_GROUP_OPTIONS[:3] + [INVESTMENT_MAIN_OPTION, MAIN_GROUP_OPTIONS[3]]) if include_investments else list(MAIN_GROUP_OPTIONS)


GROUP_SORT_ORDER = {
    "S": 1, "S_REV": 1, "S_OTHER": 2,
    "DEMO_S_SERIAL": 1, "DEMO_S_CUSTOM": 2,
    "TVC_MATERIALS": 3, "TVC_DELIVERY": 4,
    "DEMO_TVC_RAW": 3, "DEMO_TVC_PACK": 4,
    "OE_ADMIN_WAGES": 5, "OE_WORKER_WAGES": 6,
    "DEMO_OE_ADM_W": 5, "DEMO_OE_WRK_W": 6,
    "OE_MARKETING": 7, "OE_PLATFORMS": 8, "OE_PREMISES": 9,
    "OE_OFFICE_IT": 10, "OE_FIN_TAX": 11, "OE_ADMIN_OTHER": 12,
    "OE_SALES_OTHER": 13, "OE_OTHER": 14,
    "DEMO_OE_PREM": 7, "DEMO_OE_MKT": 8, "DEMO_OE_SALES_C": 9, "DEMO_OE_EQUIP": 10, "DEMO_OE_OFF": 11,
    "INV_CAPEX": 90, "EXCLUDED": 99,
}


def normalize_group_key(group_key: str) -> str:
    g = str(group_key or "OE_OTHER").strip()
    if g == "S":
        return "S_REV"
    if g == "OE_OPER_OTHER":
        return "OE_OTHER"
    return g if g in SUBGROUP_LABELS else "OE_OTHER"


def get_main_code(group_key: str) -> str:
    return GROUPS.get(normalize_group_key(group_key), ("", "OE"))[1]


def sort_cls_df(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=["id", "Konts", "Displeja_konts", "Sadaļa", "Grupa", "Ieņēmums", "Jautājums"])
    out = df.copy()
    out["Grupa"] = out["Grupa"].map(normalize_group_key)
    out["_sort"] = out["Grupa"].map(lambda g: GROUP_SORT_ORDER.get(g, 50))
    return out.sort_values(by=["_sort", "Displeja_konts"], kind="mergesort").drop(columns=["_sort"]).reset_index(drop=True)


def build_display_labels(leaves) -> dict[str, str]:
    counts: dict[str, int] = {}
    for lf in leaves:
        lbl = str(lf.label).strip()
        counts[lbl] = counts.get(lbl, 0) + 1
    display_map: dict[str, str] = {}
    for lf in leaves:
        lbl = str(lf.label).strip()
        if counts.get(lbl, 0) > 1:
            path_parts = [p.strip() for p in re.split(r"[›>]", str(getattr(lf, "path", ""))) if p.strip()]
            display_map[lf.id] = f"{lbl} [{path_parts[-1] if path_parts else f'rinda {lf.row}'}]"
        else:
            display_map[lf.id] = lbl
    return display_map


@dataclass
class LoadedReportResult:
    amounts: pd.DataFrame
    main: pd.DataFrame
    kpi: pd.DataFrame
    row_kinds: dict[str, str]
    reconciliation: pd.DataFrame
    by_group: dict


def _clean_api_key_str(raw_val: str) -> str:
    return re.sub(r"\s+", "", str(raw_val or "").strip().strip('"').strip("'"))


def _get_secret_or_env(key_name: str, default: str = "") -> str:
    val = os.environ.get(key_name, "")
    if val:
        return str(val).strip()
    try:
        if key_name in st.secrets:
            return str(st.secrets[key_name]).strip()
    except Exception:
        pass
    return default


def _load_anthropic_key() -> str:
    for k, v in os.environ.items():
        if isinstance(v, str):
            cl = _clean_api_key_str(v)
            if cl.startswith("sk-ant-") or (k.upper() in ("ANTHROPIC_API_KEY", "CLAUDE_API_KEY") and cl):
                return cl

    def _scan_dict(d) -> str:
        try:
            items = d.items()
        except Exception:
            return ""
        for k, v in items:
            if isinstance(v, str):
                clean = _clean_api_key_str(v)
                if clean.startswith("sk-ant-") or (str(k).upper() in ("ANTHROPIC_API_KEY", "CLAUDE_API_KEY", "API_KEY") and not clean.startswith(("eyJ", "http"))):
                    return clean
            elif hasattr(v, "items"):
                found = _scan_dict(v)
                if found:
                    return found
        return ""

    try:
        res = _scan_dict(st.secrets)
        if res:
            return res
    except Exception:
        pass
    return ""


API_KEY = _load_anthropic_key()
if not API_KEY:
    st.error('Nav atrasta ANTHROPIC_API_KEY. Pievienojiet Streamlit Cloud -> Settings -> Secrets: ANTHROPIC_API_KEY = "sk-ant-..."')
    st.stop()


def get_billing_config() -> dict:
    try:
        trial_days = max(1, int(_get_secret_or_env("TRIAL_DAYS", "5")))
    except ValueError:
        trial_days = 5

    def _to_f(s: str, fb: float) -> float:
        try:
            return float(str(s).replace(",", ".").strip())
        except Exception:
            return fb

    std_mo = _to_f(_get_secret_or_env("STANDARD_PRICE_EUR", "19"), 19.0)
    std_yr_tot = _to_f(_get_secret_or_env("STANDARD_ANNUAL_TOTAL_EUR", "194"), 194.0)
    prem_mo = _to_f(_get_secret_or_env("PREMIUM_PRICE_EUR", "29"), 29.0)
    prem_yr_tot = _to_f(_get_secret_or_env("PREMIUM_ANNUAL_TOTAL_EUR", "296"), 296.0)
    train_eur = _to_f(_get_secret_or_env("TRAINING_PRICE_EUR", "149"), 149.0)
    prem_3m_tot = round(prem_mo * 3, 2)

    fmt_p = lambda v: f"{v:.0f}" if float(v).is_integer() else f"{v:.2f}".replace(".", ",")

    return {
        "trial_days": trial_days,
        "std_mo_val": std_mo, "std_mo_eur": fmt_p(std_mo),
        "std_yr_tot_val": std_yr_tot, "std_yr_tot_eur": fmt_p(std_yr_tot),
        "std_yr_eq_mo_eur": fmt_eur_dec(std_yr_tot / 12.0),
        "prem_mo_val": prem_mo, "prem_mo_eur": fmt_p(prem_mo),
        "prem_yr_tot_val": prem_yr_tot, "prem_yr_tot_eur": fmt_p(prem_yr_tot),
        "prem_yr_eq_mo_eur": fmt_eur_dec(prem_yr_tot / 12.0),
        "train_val": train_eur, "train_eur": fmt_p(train_eur),
        "prem_3m_tot_val": prem_3m_tot, "prem_3m_tot_eur": fmt_p(prem_3m_tot),
        "stripe_standard_url": _get_secret_or_env("STRIPE_STANDARD_URL", _get_secret_or_env("STRIPE_CHECKOUT_URL", "")),
        "stripe_standard_annual_url": _get_secret_or_env("STRIPE_STANDARD_ANNUAL_URL", ""),
        "stripe_premium_url": _get_secret_or_env("STRIPE_PREMIUM_URL", ""),
        "stripe_premium_annual_url": _get_secret_or_env("STRIPE_PREMIUM_ANNUAL_URL", _get_secret_or_env("STRIPE_ANNUAL_CHECKOUT_URL", "")),
        "stripe_training_url": _get_secret_or_env("STRIPE_TRAINING_URL", ""),
        "stripe_premium_3m_url": _get_secret_or_env("STRIPE_PREMIUM_3M_URL", ""),
        "stripe_portal_url": _get_secret_or_env("STRIPE_PORTAL_URL", ""),
        "stripe_secret_key": _get_secret_or_env("STRIPE_SECRET_KEY", ""),
        "support_email": _get_secret_or_env("SUPPORT_EMAIL", LEGAL_PROVIDER_DETAILS["email"]),
        "app_url": _get_secret_or_env("APP_PUBLIC_URL", ""),
    }


def verify_stripe_checkout_session(session_id: str, stripe_sk: str) -> tuple[bool, str]:
    if not session_id or not stripe_sk:
        return False, ""
    try:
        url = f"https://api.stripe.com/v1/checkout/sessions/{urllib.parse.quote(session_id)}"
        auth_b64 = base64.b64encode(f"{stripe_sk}:".encode("utf-8")).decode("ascii")
        req = urllib.request.Request(url, headers={"Authorization": f"Basic {auth_b64}"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        if data.get("payment_status") == "paid" or data.get("status") == "complete":
            return True, "Stripe apmaksa veiksmīgi verificēta."
        return False, f"Stripe sesijas statuss: {data.get('payment_status') or data.get('status')}"
    except Exception as e:
        return False, f"Neizdevās pārbaudīt Stripe sesiju: {e}"


def sync_stripe_subscription_for_email(email: str, stripe_sk: str, billing_cfg: dict) -> dict | None:
    """
    Nolasa klienta reālo aktīvo Stripe abonementu (Standarts vs Premium, termiņa beigas,
    ieplānotu atcelšanu vai plāna maiņu perioda beigās). Atgriež None, ja nav atslēgas vai abonementa.
    """
    if not stripe_sk or not email or "@" not in email:
        return None
    try:
        auth_b64 = base64.b64encode(f"{stripe_sk}:".encode("utf-8")).decode("ascii")
        headers = {"Authorization": f"Basic {auth_b64}"}
        c_url = f"https://api.stripe.com/v1/customers?email={urllib.parse.quote(email.strip())}&limit=5"
        with urllib.request.urlopen(urllib.request.Request(c_url, headers=headers), timeout=8) as resp:
            c_data = json.loads(resp.read().decode("utf-8"))
        cust_ids = [c.get("id") for c in (c_data.get("data") or []) if c.get("id")]
        if not cust_ids:
            return None

        best_sub = None
        for cid in cust_ids:
            s_url = f"https://api.stripe.com/v1/subscriptions?customer={urllib.parse.quote(cid)}&status=all&limit=10"
            with urllib.request.urlopen(urllib.request.Request(s_url, headers=headers), timeout=8) as resp:
                s_data = json.loads(resp.read().decode("utf-8"))
            for sub in s_data.get("data") or []:
                st_s = str(sub.get("status") or "")
                if st_s in ("active", "trialing"):
                    best_sub = sub
                    break
            if best_sub:
                break

        if not best_sub:
            return None

        items = (best_sub.get("items") or {}).get("data") or []
        unit_eur = 0.0
        interval = "month"
        if items:
            price = items[0].get("price") or {}
            unit_eur = float(price.get("unit_amount") or 0) / 100.0
            interval = str((price.get("recurring") or {}).get("interval") or "month")

        # Nosakām plāna līmeni pēc cenas: >= 25 €/mēn. vai >= 240 €/gadā -> PREMIUM, citādi STANDARD
        if interval == "year":
            detected_tier = "PREMIUM" if unit_eur >= (billing_cfg["std_yr_tot_val"] + 30.0) else "STANDARD"
        else:
            detected_tier = "PREMIUM" if unit_eur >= (billing_cfg["std_mo_val"] + 5.0) else "STANDARD"

        cpe_ts = int(best_sub.get("current_period_end") or 0)
        period_end_str = datetime.fromtimestamp(cpe_ts, tz=timezone.utc).strftime("%d.%m.%Y.") if cpe_ts else ""
        return {
            "sub_id": str(best_sub.get("id") or ""),
            "status": str(best_sub.get("status") or ""),
            "tier": detected_tier,
            "interval": interval,
            "unit_eur": unit_eur,
            "period_end_str": period_end_str,
            "cancel_at_period_end": bool(best_sub.get("cancel_at_period_end", False)),
            "has_schedule": bool(best_sub.get("schedule")),
        }
    except Exception:
        return None


def fetch_stripe_invoices_for_email(email: str, stripe_sk: str) -> tuple[list[dict], str]:
    if not stripe_sk:
        return [], "NO_KEY"
    clean_mail = str(email or "").strip()
    if not clean_mail or "@" not in clean_mail:
        return [], "Profilā nav norādīta derīga e-pasta adrese."
    try:
        auth_b64 = base64.b64encode(f"{stripe_sk}:".encode("utf-8")).decode("ascii")
        headers = {"Authorization": f"Basic {auth_b64}"}
        c_url = f"https://api.stripe.com/v1/customers?email={urllib.parse.quote(clean_mail)}&limit=10"
        with urllib.request.urlopen(urllib.request.Request(c_url, headers=headers), timeout=10) as resp:
            c_data = json.loads(resp.read().decode("utf-8"))
        cust_ids = [c.get("id") for c in (c_data.get("data") or []) if c.get("id")]
        if not cust_ids:
            return [], ""
        invoices_out: list[dict] = []
        status_lv_map = {"paid": "Apmaksāts", "open": "Gaida apmaksu", "draft": "Melnraksts", "void": "Anulēts", "uncollectible": "Neapmaksāts"}
        for cid in cust_ids:
            i_url = f"https://api.stripe.com/v1/invoices?customer={urllib.parse.quote(cid)}&limit=36"
            with urllib.request.urlopen(urllib.request.Request(i_url, headers=headers), timeout=10) as resp:
                i_data = json.loads(resp.read().decode("utf-8"))
            for inv in i_data.get("data") or []:
                created_ts = int(inv.get("created") or 0)
                dt_str = datetime.fromtimestamp(created_ts, tz=timezone.utc).strftime("%d.%m.%Y.") if created_ts else "—"
                amt_cents = int(inv.get("amount_paid") or inv.get("amount_due") or 0)
                lines_d = (inv.get("lines") or {}).get("data") or []
                desc = str(lines_d[0].get("description") or "THRUVIA abonements") if lines_d else "THRUVIA abonements"
                invoices_out.append({
                    "id": str(inv.get("id") or ""), "number": str(inv.get("number") or inv.get("id") or "—"),
                    "created_ts": created_ts, "date": dt_str, "description": desc,
                    "amount_eur": amt_cents / 100.0, "currency": str(inv.get("currency") or "eur").upper(),
                    "status": status_lv_map.get(str(inv.get("status") or ""), str(inv.get("status") or "—")),
                    "pdf_url": str(inv.get("invoice_pdf") or ""), "hosted_url": str(inv.get("hosted_invoice_url") or ""),
                })
        invoices_out.sort(key=lambda x: x["created_ts"], reverse=True)
        return invoices_out, ""
    except Exception as e:
        return [], f"Neizdevās ielādēt rēķinus no Stripe ({e})."


def extract_note_field(notes: str | None, prefix: str) -> str:
    s = str(notes or "")
    m = re.search(rf"(?:^|\|\s*){re.escape(prefix)}:([^|\n]+)", s)
    return m.group(1).strip() if m else ""


def extract_free_notes(notes: str | None) -> str:
    s = str(notes or "").strip()
    if not s:
        return ""
    if "NOTE:" in s:
        return s.split("NOTE:", 1)[1].strip()
    parts = [
        p.strip() for p in s.split("|")
        if not re.match(
            r"^(PLAN|TIER|ONBOARD|EXPERT_REQ|TRIAL_START|TRIAL_START_DT|EMAIL|PAID_SINCE|LEGAL_OK|CONTACT|WELCOME_SEEN|REG_AT|PZA_SUB_AT|PZA_APP_AT|LAST_LOGIN|LAST_ACT|REJECT_REASON):",
            p.strip(), re.I,
        )
    ]
    return " | ".join(p for p in parts if p)


def build_structured_notes(
    plan_code: str,
    tier_code: str = "DEMO",
    email: str = "",
    trial_start: date | None = None,
    trial_start_dt: str = "",
    free_note: str = "",
    onboard_status: str = "APPROVED",
    contact_name: str = "",
    legal_ok_date: str = "",
    welcome_seen: str = "1",
    reg_at: str = "",
    pza_sub_at: str = "",
    pza_app_at: str = "",
    last_login: str = "",
    last_act: str = "",
    paid_since: str = "",
    expert_req: str = "0",
    reject_reason: str = "",
) -> str:
    parts = [f"PLAN:{plan_code}", f"TIER:{tier_code.upper()}", f"ONBOARD:{onboard_status}"]
    if expert_req == "1":
        parts.append("EXPERT_REQ:1")
    if plan_code == "TRIAL":
        if trial_start_dt:
            parts.extend([f"TRIAL_START_DT:{trial_start_dt}", f"TRIAL_START:{trial_start_dt[:10]}"])
        elif trial_start:
            parts.append(f"TRIAL_START:{trial_start.isoformat()}")
    if plan_code == "ACTIVE":
        parts.append(f"PAID_SINCE:{paid_since or date.today().isoformat()}")
    for k_f, v_f in (
        ("CONTACT", contact_name), ("EMAIL", email), ("LEGAL_OK", legal_ok_date),
        ("REG_AT", reg_at), ("PZA_SUB_AT", pza_sub_at), ("PZA_APP_AT", pza_app_at),
        ("LAST_LOGIN", last_login), ("LAST_ACT", last_act), ("REJECT_REASON", reject_reason),
    ):
        if str(v_f or "").strip():
            parts.append(f"{k_f}:{str(v_f).strip().replace('|', '/')}")
    if welcome_seen in ("0", "1"):
        parts.append(f"WELCOME_SEEN:{welcome_seen}")
    if free_note.strip():
        parts.append(f"NOTE:{free_note.strip()}")
    return " | ".join(parts)


def parse_onboarding_status(notes: str | None) -> str:
    val = extract_note_field(notes, "ONBOARD").upper()
    if val in ("INTRO", "TUTORIAL", "DEMO_FREE", "SUBMIT_PZA", "PENDING_WAIT", "AWAITING_PAYMENT", "REJECTED_PZA", "APPROVED"):
        return val
    return "APPROVED"


ONBOARD_LABELS_LV = {
    "INTRO": "Ievadlapa (Jauns)",
    "TUTORIAL": "5d Demo apmācība",
    "DEMO_FREE": "5d Demo (brīvais skats)",
    "SUBMIT_PZA": "PZA augšupielāde un pārbaude",
    "PENDING_WAIT": "Gaida TOC eksperta pārbaudi",
    "REJECTED_PZA": "PZA noraidīts (jāiesniedz cits)",
    "AWAITING_PAYMENT": "PZA pārbaudīts — gaida apmaksu",
    "APPROVED": "Aktīvs darba režīms",
}


def update_company_onboarding_status(
    admin_store: SupabaseProfileStore,
    company_name: str,
    new_onboard_status: str | None = None,
    new_plan_code: str | None = None,
    new_tier_code: str | None = None,
    reset_trial_now: bool = False,
    welcome_seen: str | None = None,
    mark_pza_submitted: bool = False,
    mark_pza_approved: bool = False,
    mark_login: bool = False,
    mark_activity: bool = False,
    new_email: str | None = None,
    new_contact: str | None = None,
    expert_req: str | None = None,
    reject_reason: str | None = None,
) -> tuple[bool, datetime | None]:
    all_c = admin_store.list_all_companies_admin()
    cur_c = next((c for c in all_c if c["company_name"] == company_name), None)
    if not cur_c:
        return False, None

    old_notes = str(cur_c.get("notes") or "")
    plan_code = (new_plan_code or extract_note_field(old_notes, "PLAN") or "MANAGED").upper()
    default_t = "PREMIUM" if plan_code == "MANAGED" else ("DEMO" if plan_code == "TRIAL" else "STANDARD")
    tier_code = (new_tier_code or extract_note_field(old_notes, "TIER") or default_t).upper()
    final_onb = new_onboard_status if new_onboard_status else parse_onboarding_status(old_notes)
    final_exp = expert_req if expert_req in ("0", "1") else (extract_note_field(old_notes, "EXPERT_REQ") or "0")
    final_rej = reject_reason if reject_reason is not None else extract_note_field(old_notes, "REJECT_REASON")

    email = new_email.strip() if new_email is not None else extract_note_field(old_notes, "EMAIL")
    contact = new_contact.strip() if new_contact is not None else extract_note_field(old_notes, "CONTACT")
    legal_ok = extract_note_field(old_notes, "LEGAL_OK")
    paid_since = extract_note_field(old_notes, "PAID_SINCE")
    reg_at = extract_note_field(old_notes, "REG_AT") or str(cur_c.get("created_at") or "")[:16]
    pza_sub_at = extract_note_field(old_notes, "PZA_SUB_AT")
    pza_app_at = extract_note_field(old_notes, "PZA_APP_AT")
    last_login = extract_note_field(old_notes, "LAST_LOGIN")
    last_act = extract_note_field(old_notes, "LAST_ACT")
    free_n = extract_free_notes(old_notes)
    final_welcome = welcome_seen if welcome_seen in ("0", "1") else (extract_note_field(old_notes, "WELCOME_SEEN") or "1")

    now_dt = now_riga()
    now_iso = now_dt.strftime("%Y-%m-%dT%H:%M")
    if mark_pza_submitted:
        pza_sub_at, last_act = now_iso, now_iso
    if mark_pza_approved:
        pza_app_at = now_iso
    if mark_login:
        last_login, last_act = now_iso, now_iso
    if mark_activity:
        last_act = now_iso

    tr_dt_str = extract_note_field(old_notes, "TRIAL_START_DT")
    tr_d_str = extract_note_field(old_notes, "TRIAL_START")
    tr_date, trial_end_dt = None, None
    if reset_trial_now and plan_code == "TRIAL":
        tr_dt_str, tr_date = now_iso, now_dt.date()
        trial_end_dt = now_dt + timedelta(days=get_billing_config()["trial_days"])
    elif tr_dt_str:
        try:
            dt_parsed = datetime.strptime(tr_dt_str, "%Y-%m-%dT%H:%M")
            tr_date, trial_end_dt = dt_parsed.date(), dt_parsed + timedelta(days=get_billing_config()["trial_days"])
        except ValueError:
            tr_dt_str = ""
    elif tr_d_str:
        try:
            tr_date = date.fromisoformat(tr_d_str)
            trial_end_dt = datetime.combine(tr_date, datetime.min.time()) + timedelta(days=get_billing_config()["trial_days"])
        except ValueError:
            tr_date = date.today()

    new_notes = build_structured_notes(
        plan_code=plan_code, tier_code=tier_code, email=email, trial_start=tr_date, trial_start_dt=tr_dt_str,
        free_note=free_n, onboard_status=final_onb, contact_name=contact, legal_ok_date=legal_ok,
        welcome_seen=final_welcome, reg_at=reg_at, pza_sub_at=pza_sub_at, pza_app_at=pza_app_at,
        last_login=last_login, last_act=last_act, paid_since=paid_since, expert_req=final_exp, reject_reason=final_rej,
    )
    ok_u, _ = admin_store.create_or_update_company_admin(
        company_name=company_name, password="", monthly_limit=int(cur_c.get("monthly_limit", 10000)),
        is_active=bool(cur_c.get("is_active", True)), notes=new_notes, reset_usage=False,
    )
    return ok_u, trial_end_dt


def parse_subscription_status(notes: str | None, trial_days: int = 5) -> dict:
    """
    Skaidri nodala:
      - PLAN:TRIAL -> tier='DEMO', is_premium=False, paid_access=False (nekad nerāda 'Premium'!)
      - PLAN:ACTIVE -> tier='STANDARD' vai 'PREMIUM', paid_access=True
      - PLAN:MANAGED -> VIP B4B profils, tier='PREMIUM', paid_access=True
    """
    s = str(notes or "")
    tier_raw = extract_note_field(s, "TIER").upper()
    expert_req = extract_note_field(s, "EXPERT_REQ") == "1"
    reject_reason = extract_note_field(s, "REJECT_REASON")

    if "PLAN:ACTIVE" in s.upper():
        tier = tier_raw if tier_raw in ("STANDARD", "PREMIUM") else "STANDARD"
        paid_s = extract_note_field(s, "PAID_SINCE")
        t_lbl = "Premium" if tier == "PREMIUM" else "Standarts"
        return {
            "code": "ACTIVE", "tier": tier, "display_tier": t_lbl, "is_premium": (tier == "PREMIUM"),
            "label": f"Aktīvs {t_lbl} abonements" + (f" (kopš {fmt_iso_dt_lv(paid_s)})" if paid_s else ""),
            "days_left": None, "time_left_str": "", "demo_end_str": "",
            "expired": False, "paid_access": True, "expert_req": expert_req, "reject_reason": reject_reason,
        }
    if "PLAN:CANCELLED" in s.upper():
        return {
            "code": "CANCELLED", "tier": "NONE", "display_tier": "Atcelts", "is_premium": False,
            "label": "Abonements atcelts / apturēts", "days_left": 0, "time_left_str": "0 d.", "demo_end_str": "",
            "expired": True, "paid_access": False, "expert_req": expert_req, "reject_reason": reject_reason,
        }

    now_local = now_riga().replace(tzinfo=None)
    tr_dt_str = extract_note_field(s, "TRIAL_START_DT") or extract_note_field(s, "REG_AT")
    start_dt: datetime | None = None
    if tr_dt_str:
        try:
            start_dt = datetime.strptime(tr_dt_str[:16], "%Y-%m-%dT%H:%M")
        except ValueError:
            start_dt = None
    if start_dt is None:
        m = re.search(r"TRIAL_START:(\d{4}-\d{2}-\d{2})", s)
        if m:
            try:
                start_dt = datetime.combine(date.fromisoformat(m.group(1)), datetime.strptime("09:00", "%H:%M").time())
            except ValueError:
                start_dt = None

    if start_dt is not None or "PLAN:TRIAL" in s.upper():
        if start_dt is None:
            start_dt = now_local
        end_dt = start_dt + timedelta(days=trial_days)
        end_str = end_dt.strftime("%d.%m.%Y. plkst. %H:%M")
        rem_sec = (end_dt - now_local).total_seconds()
        if rem_sec > 0:
            rem_days, rem_hours = int(rem_sec // 86400), int((rem_sec % 86400) // 3600)
            d_word = "diena" if (rem_days % 10 == 1 and rem_days % 100 != 11) else "dienas"
            h_word = "stunda" if (rem_hours % 10 == 1 and rem_hours % 100 != 11) else "stundas"
            time_left = f"{rem_days} {d_word} un {rem_hours} {h_word}" if rem_days > 0 else f"{max(rem_hours, 1)} {h_word}"
            return {
                "code": "TRIAL", "tier": "DEMO", "display_tier": "Demo (5 dienas)", "is_premium": False,
                "label": f"Demo piekļuve (atlikušas {time_left}, līdz {end_str})",
                "days_left": rem_days if rem_days > 0 else 1, "time_left_str": time_left, "demo_end_str": end_str,
                "expired": False, "paid_access": False, "expert_req": expert_req, "reject_reason": reject_reason,
            }
        return {
            "code": "TRIAL_EXPIRED", "tier": "NONE", "display_tier": "Demo beidzies", "is_premium": False,
            "label": f"5 dienu Demo piekļuve beigusies ({end_str})", "days_left": 0, "time_left_str": "0 dienas", "demo_end_str": end_str,
            "expired": True, "paid_access": False, "expert_req": expert_req, "reject_reason": reject_reason,
        }

    return {
        "code": "MANAGED", "tier": "PREMIUM", "display_tier": "Premium (B4B)", "is_premium": True,
        "label": "Aktīvs B4B Premium profils", "days_left": None, "time_left_str": "", "demo_end_str": "",
        "expired": False, "paid_access": True, "expert_req": expert_req, "reject_reason": reject_reason,
    }


# ------------------------------------------------------------------ MODUĻU, FINANŠU GADA, REKVIZĪTU UN ATBALSTA GLABĀŠANA
def default_workspace_cfg() -> dict:
    return {
        "modules": {"valves": False, "investments": False, "warehouse": False},
        "overview_layers": {"valves": True, "investments": True, "warehouse": True},
        "fy_start": {"day": 1, "month": 1},
        "valves": {},
        "valves_future_months": [],
        "investments": {"manual": []},
        "warehouse": {
            "mode": "auto_s_tvc_avg",
            "auto_start_balance": 0.0,
            "categories": {"raw": True, "wip": False, "finished": True},
            "values": {},
            "erp_values": {},
            "erp_filename": "",
        },
        "billing_info": {
            "company_legal_name": "", "reg_no": "", "vat_no": "", "address": "",
            "contact_name": "", "email": "", "training_slot": "",
        },
        "audit_log": [],
        "admin_learning_rules": [],
        "pza_uploads_log": [],
        "support_tickets": [],
    }


def _merge_workspace_cfg(raw: dict | None) -> dict:
    base = default_workspace_cfg()
    if not isinstance(raw, dict):
        return base
    for grp_k in ("modules", "overview_layers"):
        if isinstance(raw.get(grp_k), dict):
            for k in ("valves", "investments", "warehouse"):
                base[grp_k][k] = bool(raw[grp_k].get(k, base[grp_k][k]))
    if isinstance(raw.get("fy_start"), dict):
        try:
            base["fy_start"]["day"] = max(1, min(31, int(raw["fy_start"].get("day", 1))))
            base["fy_start"]["month"] = max(1, min(12, int(raw["fy_start"].get("month", 1))))
        except Exception:
            pass
    if isinstance(raw.get("valves"), dict):
        base["valves"] = raw["valves"]
    if isinstance(raw.get("valves_future_months"), list):
        base["valves_future_months"] = [str(m) for m in raw["valves_future_months"] if str(m).strip()]
    if isinstance(raw.get("investments"), dict) and isinstance(raw["investments"].get("manual"), list):
        base["investments"]["manual"] = raw["investments"]["manual"]
    if isinstance(raw.get("warehouse"), dict):
        wh_r = raw["warehouse"]
        raw_mode = "auto_s_tvc_avg" if wh_r.get("mode") in ("auto_s_tvc", "auto_prop") else wh_r.get("mode")
        if raw_mode in ("auto_s_tvc_avg", "manual", "erp_excel"):
            base["warehouse"]["mode"] = raw_mode
        if "auto_start_balance" in wh_r:
            try:
                base["warehouse"]["auto_start_balance"] = float(wh_r["auto_start_balance"] or 0.0)
            except Exception:
                pass
        if isinstance(wh_r.get("categories"), dict):
            for ck, _ in WAREHOUSE_CATEGORIES:
                base["warehouse"]["categories"][ck] = bool(wh_r["categories"].get(ck, base["warehouse"]["categories"][ck]))
        if isinstance(wh_r.get("values"), dict):
            base["warehouse"]["values"] = wh_r["values"]
        if isinstance(wh_r.get("erp_values"), dict):
            base["warehouse"]["erp_values"] = wh_r["erp_values"]
        if wh_r.get("erp_filename"):
            base["warehouse"]["erp_filename"] = str(wh_r["erp_filename"])
    if isinstance(raw.get("billing_info"), dict):
        for bk in ("company_legal_name", "reg_no", "vat_no", "address", "contact_name", "email", "training_slot"):
            if bk in raw["billing_info"]:
                base["billing_info"][bk] = str(raw["billing_info"].get(bk) or "")
    for lk, cap in (("audit_log", 500), ("admin_learning_rules", 250), ("pza_uploads_log", 200), ("support_tickets", 200)):
        if isinstance(raw.get(lk), list):
            base[lk] = raw[lk][:cap]
    return base


def load_workspace_cfg(profile_store: SupabaseProfileStore, all_reports: list[dict]) -> dict:
    S_loc = st.session_state
    prof_key = str(S_loc.get("active_profile", ""))
    if S_loc.get("ws_cfg_loaded_for") == prof_key and isinstance(S_loc.get("ws_cfg"), dict):
        return S_loc["ws_cfg"]

    meta_rows = [r for r in all_reports if str(r.get("file_name", "")) == "META::WORKSPACE_CFG"]
    if meta_rows:
        rep_id = meta_rows[0]["id"]
        loaded = profile_store.load_report(rep_id)
        parsed = None
        if loaded and loaded.get("commentary"):
            try:
                parsed = json.loads(loaded["commentary"])
            except Exception:
                parsed = None
        cfg = _merge_workspace_cfg(parsed)
        S_loc["ws_cfg_rep_id"] = rep_id
    else:
        cfg = default_workspace_cfg()
        S_loc["ws_cfg_rep_id"] = None

    S_loc["ws_cfg"] = cfg
    S_loc["ws_cfg_loaded_for"] = prof_key
    S_loc["fy_start_day"] = int(cfg["fy_start"]["day"])
    S_loc["fy_start_month"] = int(cfg["fy_start"]["month"])
    return cfg


def save_workspace_cfg(profile_store: SupabaseProfileStore, cfg: dict, force_persist: bool = False) -> tuple[bool, str]:
    S_loc = st.session_state
    S_loc["ws_cfg"] = cfg
    if S_loc.get("is_demo_mode", False) and not force_persist:
        return True, ""
    if not profile_store.is_connected:
        return True, ""
    try:
        payload = json.dumps(cfg, ensure_ascii=False)
        rep_id = S_loc.get("ws_cfg_rep_id")
        if rep_id:
            profile_store.update_report_commentary(rep_id, payload)
            return True, ""
        dummy_am = pd.DataFrame({"Cfg": [0.0]}, index=["S"])
        dummy_res = LoadedReportResult(
            amounts=dummy_am, main=pd.DataFrame({"Cfg": [0.0], "%|Cfg": [0.0]}, index=["S"]),
            kpi=pd.DataFrame({"Cfg": [0.0]}, index=["PR = T/OE"]), row_kinds={"S": "S"}, reconciliation=pd.DataFrame(), by_group={},
        )
        ok_s, new_id = profile_store.save_report(
            report_name="[SISTĒMA] Moduļi un izmaiņu vēsture", file_name="META::WORKSPACE_CFG", res_obj=dummy_res, commentary=payload,
        )
        if ok_s and new_id:
            S_loc["ws_cfg_rep_id"] = new_id
            return True, ""
        return False, str(getattr(profile_store, "last_error", "") or "Neizdevās saglabāt datubāzē.")
    except Exception as e:
        return False, str(e)


def count_pza_uploads_this_month(ws_cfg: dict) -> int:
    ym_now = now_riga().strftime("%Y-%m")
    return sum(1 for it in (ws_cfg.get("pza_uploads_log", []) if isinstance(ws_cfg, dict) else []) if str(it.get("ym", "")) == ym_now)


def record_pza_upload_event(profile_store: SupabaseProfileStore, ws_cfg: dict, file_name: str) -> None:
    ws_cfg.setdefault("pza_uploads_log", []).insert(0, {"ym": now_riga().strftime("%Y-%m"), "ts": now_riga().strftime("%d.%m.%Y. %H:%M"), "file": str(file_name or "")})
    ws_cfg["pza_uploads_log"] = ws_cfg["pza_uploads_log"][:200]
    save_workspace_cfg(profile_store, ws_cfg, force_persist=True)


def _send_email_generic(to_emails: list[str], subject: str, body_text: str, billing_cfg: dict) -> tuple[bool, str]:
    clean_to = [e.strip() for e in to_emails if e and "@" in e]
    if not clean_to:
        return False, "Nav norādīta derīga e-pasta adrese."
    to_dev = billing_cfg.get("support_email") or LEGAL_PROVIDER_DETAILS["email"]
    resend_key = _get_secret_or_env("RESEND_API_KEY", "")
    email_from = _get_secret_or_env("EMAIL_FROM", f"THRUVIA <{to_dev}>")

    if resend_key:
        try:
            req = urllib.request.Request(
                "https://api.resend.com/emails",
                data=json.dumps({"from": email_from, "to": clean_to, "subject": subject, "text": body_text}).encode("utf-8"),
                headers={"Authorization": f"Bearer {resend_key}", "Content-Type": "application/json"}, method="POST",
            )
            with urllib.request.urlopen(req, timeout=12) as resp:
                if 200 <= resp.status < 300:
                    return True, f"E-pasts automātiski nosūtīts uz {', '.join(clean_to)}."
        except Exception as e:
            return False, f"Resend e-pasta kļūda ({e})."

    smtp_host, smtp_user, smtp_pass = _get_secret_or_env("SMTP_HOST", ""), _get_secret_or_env("SMTP_USER", ""), _get_secret_or_env("SMTP_PASS", "")
    smtp_port = int(_get_secret_or_env("SMTP_PORT", "587") or "587")
    if smtp_host and smtp_user and smtp_pass:
        try:
            msg = MIMEText(body_text, "plain", "utf-8")
            msg["Subject"], msg["From"], msg["To"] = subject, email_from, ", ".join(clean_to)
            with smtplib.SMTP(smtp_host, smtp_port, timeout=12) as srv:
                srv.starttls()
                srv.login(smtp_user, smtp_pass)
                srv.sendmail(smtp_user, clean_to, msg.as_string())
            return True, f"E-pasts automātiski nosūtīts uz {', '.join(clean_to)}."
        except Exception as e:
            return False, f"SMTP e-pasta kļūda ({e})."

    return False, "E-pasta sūtīšana vēl nav pieslēgta Secrets (`RESEND_API_KEY` vai `SMTP_*`)."


def send_support_ticket_email(
    company_name: str, contact_name: str, client_email: str, category: str, subject: str, message: str, billing_cfg: dict
) -> tuple[bool, str]:
    to_dev = billing_cfg.get("support_email") or LEGAL_PROVIDER_DETAILS["email"]
    body = f"Jauns pieteikums no THRUVIA:\n\nUzņēmums: {company_name}\nKontakts: {contact_name or '—'} ({client_email or '—'})\nKategorija: {category}\nTēma: {subject}\nLaiks: {now_riga().strftime('%d.%m.%Y. %H:%M')}\n\nZiņojums:\n{message}\n"
    ok_m, _ = _send_email_generic([to_dev], f"[THRUVIA Atbalsts · {category}] {company_name}: {subject}", body, billing_cfg)
    return True, (f"Pieteikums nosūtīts izstrādātājam ({to_dev}) un saglabāts sistēmā." if ok_m else "Pieteikums saglabāts sistēmā un redzams THRUVIA komandai administratora panelī.")


def send_approval_email_to_client(
    to_email: str, company_name: str, contact_name: str, billing_cfg: dict, for_payment_gate: bool = True, rejected_reason: str = ""
) -> tuple[bool, str, str, str]:
    greet = f"Labdien, {contact_name}!" if contact_name else "Labdien!"
    app_link = billing_cfg.get("app_url") or "THRUVIA sistēmā"
    if rejected_reason:
        subject = f"THRUVIA: Nepieciešami precizējumi jūsu uzņēmuma ({company_name}) PZA failam"
        body = (
            f"{greet}\n\nTOC eksperts pārskatīja jūsu iesniegto PZA failu, taču šajā formātā to nevar korekti apstrādāt.\n"
            f"Eksperta komentārs: {rejected_reason}\n\n"
            f"Lūdzu, pieslēdzieties THRUVIA ({app_link}), pārskatiet PZA sagatavošanas instrukciju un augšupielādējiet koriģētu failu.\n\n"
            f"THRUVIA / {LEGAL_PROVIDER_DETAILS['company']}\n{billing_cfg['support_email']}"
        )
    elif for_payment_gate:
        subject = f"THRUVIA: Jūsu uzņēmuma ({company_name}) PZA struktūra ir sagatavota — atvērts apmaksai"
        body = (
            f"{greet}\n\nTOC eksperts ir sakārtojis un apstiprinājis jūsu uzņēmuma ({company_name}) PZA struktūru.\n"
            f"Tagad varat pieslēgties ({app_link}), aktivizēt abonementu un uzreiz atvērt savu pārskatu.\n\n"
            f"THRUVIA / {LEGAL_PROVIDER_DETAILS['company']}\n{billing_cfg['support_email']}"
        )
    else:
        subject = f"THRUVIA: Jūsu uzņēmuma ({company_name}) profils ir pilnībā aktivizēts"
        body = (
            f"{greet}\n\nJūsu uzņēmuma ({company_name}) abonements ir aktivizēts ({app_link}).\n"
            f"Tagad varat pilnvērtīgi darboties ar savu PZA pārskatu un scenāriju simulācijām.\n\n"
            f"THRUVIA / {LEGAL_PROVIDER_DETAILS['company']}\n{billing_cfg['support_email']}"
        )

    if not to_email or "@" not in to_email:
        return False, "Klienta profilā nav norādīts e-pasts.", subject, body
    ok_m, m_msg = _send_email_generic([to_email], subject, body, billing_cfg)
    if ok_m:
        return True, m_msg, subject, body
    return False, f"Statuss atjaunināts. {m_msg}", subject, body


# ------------------------------------------------------------------ PYTHON PRECĪZĀ MATEMĀTIKA VIRTUĀLAJAM EKSPERTAM
def build_virtual_expert_precalc_block(amounts_df: pd.DataFrame, kpi_df: pd.DataFrame, row_kinds: dict[str, str], selected_months: list[str]) -> str:
    n_m = max(len(selected_months), 1)
    s_ser = amounts_df.loc["S", selected_months].astype(float) if "S" in amounts_df.index else pd.Series(0.0, index=selected_months)
    tvc_ser = amounts_df.loc["TVC", selected_months].astype(float) if "TVC" in amounts_df.index else pd.Series(0.0, index=selected_months)
    t_ser = amounts_df.loc["T", selected_months].astype(float) if "T" in amounts_df.index else (s_ser - tvc_ser)
    oe_ser = amounts_df.loc["OE", selected_months].astype(float) if "OE" in amounts_df.index else pd.Series(0.0, index=selected_months)
    np_ser = amounts_df.loc["NP", selected_months].astype(float) if "NP" in amounts_df.index else (t_ser - oe_ser)

    s_tot, tvc_tot, t_tot, oe_tot, np_tot = float(s_ser.sum()), float(tvc_ser.sum()), float(t_ser.sum()), float(oe_ser.sum()), float(np_ser.sum())
    s_avg, oe_avg, t_avg, np_avg = s_tot / n_m, oe_tot / n_m, t_tot / n_m, np_tot / n_m

    t_pct = (t_tot / s_tot) if s_tot > 0 else 0.0
    pr_tot = (t_tot / oe_tot) if oe_tot > 0 else 0.0

    s_be_tot = (oe_tot / t_pct) if t_pct > 0 else 0.0
    s_be_mo = s_be_tot / n_m
    s_115_tot = (oe_tot * 1.15 / t_pct) if t_pct > 0 else 0.0
    s_115_mo = s_115_tot / n_m

    oe_be_tot, oe_be_mo = t_tot, t_avg
    oe_115_tot = t_tot / 1.15
    oe_115_mo = oe_115_tot / n_m

    pr_by_m = [(m, (float(t_ser[m]) / float(oe_ser[m])) if float(oe_ser[m]) > 0 else 0.0) for m in selected_months]
    loss_months = [m for m, p in pr_by_m if p < 1.0]
    healthy_months = [m for m, p in pr_by_m if p >= 1.15]
    best_m = max(pr_by_m, key=lambda x: x[1]) if pr_by_m else ("—", 0.0)
    worst_m = min(pr_by_m, key=lambda x: x[1]) if pr_by_m else ("—", 0.0)

    oe_children = [r for r in amounts_df.index if row_kinds.get(r) == "OE_CHILD"]
    oe_ranked = sorted([(r, float(amounts_df.loc[r, selected_months].astype(float).sum())) for r in oe_children], key=lambda x: x[1], reverse=True)
    oe_top_lines = [
        f"  - {rn}: {fmt_num(val)} € periodā ({fmt_num(val / n_m)} €/mēn., {(val / oe_tot * 100.0) if oe_tot else 0.0:.1f}% no OE)"
        for rn, val in oe_ranked[:6]
    ]

    s_disc5 = s_tot * 0.95
    t_disc5 = s_disc5 - tvc_tot
    t_pct_disc5_of_orig = (t_disc5 / s_tot * 100.0) if s_tot > 0 else 0.0
    t_pct_disc5_of_new = (t_disc5 / s_disc5 * 100.0) if s_disc5 > 0 else 0.0
    t_drop_eur_5 = s_tot * 0.05

    return (
        "=== PYTHON PRECĪZI APRĒĶINĀTIE KONTROLSKAITĻI (IZMANTO TIEŠI ŠOS SKAITĻUS UN NEMAINI TOS!) ===\n"
        f"- Periods: {fmt_period_span(selected_months)} ({n_m} mēneši)\n"
        f"- S kopā: {fmt_num(s_tot)} € (vidēji {fmt_num(s_avg)} €/mēn.)\n"
        f"- TVC kopā: {fmt_num(tvc_tot)} € ({(tvc_tot / s_tot * 100.0) if s_tot else 0.0:.1f}% no S)\n"
        f"- T (Caurlaidība) kopā: {fmt_num(t_tot)} € (vidēji {fmt_num(t_avg)} €/mēn.), faktiskais T% = {t_pct * 100.0:.1f}%\n"
        f"- OE (Uzturēšanas izmaksas) kopā: {fmt_num(oe_tot)} € (vidēji {fmt_num(oe_avg)} €/mēn.)\n"
        f"- NP (TOC Neto peļņa) kopā: {fmt_num(np_tot)} € (vidēji {fmt_num(np_avg)} €/mēn.)\n"
        f"- Produktivitāte PR = T / OE: {pr_tot:.2f}\n"
        f"- Zaudējumu mēneši (PR < 1.00): {len(loss_months)} no {n_m} ({', '.join(loss_months) if loss_months else 'nav'})\n"
        f"- Veselīgas peļņas mēneši (PR >= 1.15): {len(healthy_months)} no {n_m}\n"
        f"- Spēcīgākais mēnesis: {best_m[0]} (PR = {best_m[1]:.2f}); vājākais mēnesis: {worst_m[0]} (PR = {worst_m[1]:.2f})\n"
        f"- DROŠĪBAS ORIENTIERI REALIZĀCIJAI (S) PIE FAKTISKĀ T% = {t_pct * 100.0:.1f}%:\n"
        f"  * Lūzuma punkts (PR = 1.00, NP = 0): S = {fmt_num(s_be_tot)} € periodā (vidēji {fmt_num(s_be_mo)} €/mēn.)\n"
        f"  * Veselīgās zonas mērķis (PR = 1.15): S = {fmt_num(s_115_tot)} € periodā (vidēji {fmt_num(s_115_mo)} €/mēn.)\n"
        f"- DROŠĪBAS GRIESTI UZTURĒŠANAS IZMAKSĀM (OE) PIE FAKTISKĀ T = {fmt_num(t_tot)} €:\n"
        f"  * Maksimālie OE bez zaudējumiem (PR = 1.00): {fmt_num(oe_be_tot)} € periodā ({fmt_num(oe_be_mo)} €/mēn.)\n"
        f"  * Drošie OE griesti veselīgai peļņai (PR = 1.15): {fmt_num(oe_115_tot)} € periodā ({fmt_num(oe_115_mo)} €/mēn.)\n"
        f"- PRECĪZA 5% ATLAIDES JUTĪBAS PĀRBAUDE (ja pārdošanas cena krīt par 5%, bet TVC nemainās):\n"
        f"  * Caurlaidība T samazinās par −{fmt_num(t_drop_eur_5)} € (no {fmt_num(t_tot)} € uz {fmt_num(t_disc5)} €).\n"
        f"  * Pret sākotnējo cenu T daļa krīt par precīzi 5 procentpunktiem: no {t_pct * 100.0:.1f}% uz {t_pct_disc5_of_orig:.1f}% (bet attiecībā pret jauno samazināto apgrozījumu {fmt_num(s_disc5)} € tas ir {t_pct_disc5_of_new:.1f}%).\n"
        f"- LIELĀKĀS OE KATEGORIJAS:\n" + "\n".join(oe_top_lines)
    )


# ------------------------------------------------------------------ PDF DZINĒJS (AR LATVIEŠU FONTIEM UN IESLĒGTAJIEM MODUĻIEM)
def _register_latvian_pdf_fonts() -> tuple[str, str]:
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    if "ThruviaUniReg" in pdfmetrics.getRegisteredFontNames():
        return "ThruviaUniReg", "ThruviaUniBold"

    candidates = [
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
        ("/usr/share/fonts/truetype/freefont/FreeSans.ttf", "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf"),
        ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    ]
    reg_found, bold_found = None, None
    for rp, bp in candidates:
        if Path(rp).exists() and Path(bp).exists():
            reg_found, bold_found = rp, bp
            break
    if not reg_found and Path("/usr/share/fonts").exists():
        for p in Path("/usr/share/fonts").rglob("DejaVuSans.ttf"):
            reg_found = str(p)
            b_cand = p.parent / "DejaVuSans-Bold.ttf"
            bold_found = str(b_cand) if b_cand.exists() else reg_found
            break

    if reg_found:
        try:
            pdfmetrics.registerFont(TTFont("ThruviaUniReg", reg_found))
            pdfmetrics.registerFont(TTFont("ThruviaUniBold", bold_found or reg_found))
            return "ThruviaUniReg", "ThruviaUniBold"
        except Exception:
            pass
    return "Helvetica", "Helvetica-Bold"


def _pdf_page_header_table(usable_w: float, company_name: str, report_name: str, period_span: str, font_reg: str, font_bold: str, subtitle: str = "Finanšu analīze un vadības pārskats (TOC)"):
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph, Table, TableStyle

    st_brand = ParagraphStyle("PdfBrand", fontName=font_bold, fontSize=15, textColor=colors.white, leading=18)
    st_meta = ParagraphStyle("PdfMeta", fontName=font_reg, fontSize=8.2, textColor=colors.HexColor("#E2E8F0"), alignment=2, leading=11.5)
    tbl = Table(
        [[
            Paragraph(f"THRUVIA<br/><font size='8.5' color='#CBD5E1'>{subtitle}</font>", st_brand),
            Paragraph(
                f"<b>Klients:</b> {company_name}<br/><b>Atskaite:</b> {report_name}<br/>"
                f"<b>Periods:</b> {period_span} &nbsp;|&nbsp; <b>Datums:</b> {now_riga().strftime('%d.%m.%Y.')}",
                st_meta,
            ),
        ]],
        colWidths=[usable_w * 0.44, usable_w * 0.56],
    )
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#0F172A")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 10), ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 8), ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    return tbl


def _pdf_compact_module_table(usable_w: float, lbl_w: float, col_w: float, disp_cols: list[str], title_str: str, hdr_lbl: str, row_lbl: str, row_vals: dict[str, str], bg_hex: str, font_reg: str, font_bold: str, cell_fs: float, lbl_fs: float):
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph, Table, TableStyle

    st_h = ParagraphStyle("ModH", fontName=font_bold, fontSize=9.0, textColor=colors.HexColor("#0F172A"), spaceBefore=5, spaceAfter=3, leading=11.5)
    st_th_l = ParagraphStyle("MTHL", fontName=font_bold, fontSize=lbl_fs, textColor=colors.white, alignment=0, leading=lbl_fs + 1.8)
    st_th = ParagraphStyle("MTH", fontName=font_bold, fontSize=cell_fs, textColor=colors.white, alignment=2, leading=cell_fs + 1.6)
    st_lb = ParagraphStyle("MLB", fontName=font_bold, fontSize=lbl_fs, textColor=colors.HexColor("#0F172A"), leading=lbl_fs + 1.8)

    data = [
        [Paragraph(hdr_lbl, st_th_l)] + [Paragraph(str(c), st_th) for c in disp_cols],
        [Paragraph(row_lbl, st_lb)] + [str(row_vals.get(c, "")) for c in disp_cols],
    ]
    tbl = Table(data, colWidths=[lbl_w] + [col_w] * len(disp_cols))
    tbl.setStyle(TableStyle([
        ("FONTNAME", (1, 1), (-1, 1), font_bold), ("FONTSIZE", (1, 1), (-1, 1), cell_fs),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")), ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor(bg_hex)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (0, 0), (0, -1), "LEFT"), ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#475569")), ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#0F172A")),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("LEFTPADDING", (0, 0), (-1, -1), 3.2), ("RIGHTPADDING", (0, 0), (-1, -1), 3.2),
    ]))
    return [Paragraph(title_str, st_h), tbl]


def build_professional_pdf_bytes(
    view_res, company_name: str, report_name: str, period_span: str, fy_start_month: int = 1, commentary_text: str = "",
    valves_cfg: dict | None = None, show_valves_overlay: bool = False, valves_period_months: list[str] | None = None,
    inv_pdf_spec: dict | None = None, wh_pdf_spec: dict | None = None,
) -> tuple[bytes | None, str]:
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

        font_reg, font_bold = _register_latvian_pdf_fonts()
        buf = io.BytesIO()
        doc = SimpleDocTemplate(
            buf, pagesize=landscape(A4), leftMargin=10 * mm, rightMargin=10 * mm,
            topMargin=9 * mm, bottomMargin=9 * mm, title=f"THRUVIA — {company_name} ({period_span})",
        )
        usable_w = landscape(A4)[0] - 20 * mm
        disp_cols = list(view_res.amounts.columns)
        n_c = len(disp_cols)
        v_months = valves_period_months if valves_period_months is not None else [c for c in disp_cols if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))]
        cell_fs = 6.7 if n_c >= 13 else (7.3 if n_c >= 10 else 8.0)
        lbl_fs = 7.0 if n_c >= 13 else 7.8

        st_h2 = ParagraphStyle("H2", fontName=font_bold, fontSize=10.2, textColor=colors.HexColor("#0F172A"), spaceBefore=3, spaceAfter=4, leading=12.5)
        st_lbl_reg = ParagraphStyle("LR", fontName=font_reg, fontSize=lbl_fs, textColor=colors.HexColor("#0F172A"), leading=lbl_fs + 1.9)
        st_lbl_bold = ParagraphStyle("LB", fontName=font_bold, fontSize=lbl_fs, textColor=colors.HexColor("#0F172A"), leading=lbl_fs + 1.9)
        st_th = ParagraphStyle("TH", fontName=font_bold, fontSize=cell_fs, textColor=colors.white, alignment=2, leading=cell_fs + 1.7)
        st_th_l = ParagraphStyle("THL", fontName=font_bold, fontSize=lbl_fs, textColor=colors.white, alignment=0, leading=lbl_fs + 1.9)
        st_foot = ParagraphStyle("Foot", fontName=font_reg, fontSize=6.8, textColor=colors.HexColor("#64748B"), leading=9.2)
        st_body = ParagraphStyle("Body", fontName=font_reg, fontSize=8.5, textColor=colors.HexColor("#1E293B"), leading=12.5)

        lbl_w = usable_w * (0.23 if n_c >= 12 else 0.27)
        col_w = (usable_w - lbl_w) / max(n_c, 1)

        story = [
            _pdf_page_header_table(usable_w, company_name, report_name, period_span, font_reg, font_bold),
            Spacer(1, 3 * mm),
            Paragraph(f"1. Finanšu pārskata tabula (EUR) — Periods: {period_span}", st_h2),
        ]

        t_data = [[Paragraph("Rādītājs / Kontugrupa", st_th_l)] + [Paragraph(str(c), st_th) for c in disp_cols]]
        t_styles = [
            ("FONTNAME", (1, 1), (-1, -1), font_reg), ("FONTSIZE", (1, 1), (-1, -1), cell_fs),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (0, -1), "LEFT"), ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#475569")), ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#0F172A")),
            ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
            ("LEFTPADDING", (0, 0), (-1, -1), 3.0), ("RIGHTPADDING", (0, 0), (-1, -1), 3.0),
        ]

        for r_idx, rname in enumerate(view_res.amounts.index, start=1):
            kind = view_res.row_kinds.get(rname, "OE_CHILD")
            fill_hex, is_bold, _ = FILLS.get(kind, FILLS["OE_CHILD"])
            disp_rn = MAIN_ROW_DISPLAY_LABELS.get(str(rname), str(rname))
            t_data.append([Paragraph(disp_rn, st_lbl_bold if is_bold else st_lbl_reg)] + [fmt_num(view_res.amounts.loc[rname, c]) for c in disp_cols])
            bg_c = "#F1C7A8" if (kind == "OE_CHILD" and is_wage_row_label(rname)) else f"#{fill_hex}"
            t_styles.append(("BACKGROUND", (0, r_idx), (-1, r_idx), colors.HexColor(bg_c)))
            if is_bold:
                t_styles.append(("FONTNAME", (1, r_idx), (-1, r_idx), font_bold))
            if show_valves_overlay and kind == "OE_CHILD" and valves_cfg:
                for c_idx, c_name in enumerate(disp_cols, start=1):
                    v_cls, _ = _get_valve_cell_overlay(rname, c_name, view_res.amounts.loc[rname, c_name], valves_cfg, v_months)
                    if v_cls == "valve-ok":
                        t_styles.extend([("TEXTCOLOR", (c_idx, r_idx), (c_idx, r_idx), colors.HexColor("#15803D")), ("FONTNAME", (c_idx, r_idx), (c_idx, r_idx), font_bold)])
                    elif v_cls == "valve-over":
                        t_styles.extend([("TEXTCOLOR", (c_idx, r_idx), (c_idx, r_idx), colors.HexColor("#DC2626")), ("FONTNAME", (c_idx, r_idx), (c_idx, r_idx), font_bold)])

        main_tbl = Table(t_data, colWidths=[lbl_w] + [col_w] * n_c, repeatRows=1)
        main_tbl.setStyle(TableStyle(t_styles))
        story.append(main_tbl)

        if inv_pdf_spec:
            story.append(Spacer(1, 2.5 * mm))
            story.extend(_pdf_compact_module_table(usable_w, lbl_w, col_w, disp_cols, inv_pdf_spec["title"], "Investīcijas (I)", inv_pdf_spec["row_label"], inv_pdf_spec["values"], "#DBEAFE", font_reg, font_bold, cell_fs, lbl_fs))
        if wh_pdf_spec:
            story.append(Spacer(1, 2.5 * mm))
            story.extend(_pdf_compact_module_table(usable_w, lbl_w, col_w, disp_cols, wh_pdf_spec["title"], "Noliktava (I)", wh_pdf_spec["row_label"], wh_pdf_spec["values"], "#FEF3C7", font_reg, font_bold, cell_fs, lbl_fs))

        story.extend([Spacer(1, 3 * mm), Paragraph(f"{LEGAL_DISCLAIMER_SHORT} | © {datetime.now().year} THRUVIA ({APP_VERSION})", st_foot)])

        kpi_cols = [c for c in disp_cols if c in view_res.kpi.columns]
        cum_df, _, _ = compute_cumulative_toc_df(view_res.amounts, fy_start_month=fy_start_month)
        cum_cols_show = [c for c in disp_cols if c in cum_df.columns]

        if kpi_cols or cum_cols_show:
            story.extend([PageBreak(), _pdf_page_header_table(usable_w, company_name, report_name, period_span, font_reg, font_bold), Spacer(1, 4 * mm)])
            if kpi_cols:
                story.append(Paragraph(f"2. Produktivitātes un atdeves rādītāji — Periods: {period_span}", st_h2))
                k_col_w = (usable_w - lbl_w) / max(len(kpi_cols), 1)
                k_data = [[Paragraph("Produktivitātes rādītājs", st_th_l)] + [Paragraph(str(c), st_th) for c in kpi_cols]]
                k_styles = [
                    ("FONTNAME", (1, 1), (-1, -1), font_reg), ("FONTSIZE", (1, 1), (-1, -1), cell_fs),
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")), ("BACKGROUND", (0, 1), (0, -1), colors.HexColor("#F1F5F9")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (0, 0), (0, -1), "LEFT"), ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#475569")), ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#0F172A")),
                    ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
                for r_i, idx_n in enumerate(view_res.kpi.index, start=1):
                    r_cells = [Paragraph(str(idx_n), st_lbl_bold)]
                    row_nums = [view_res.kpi.loc[idx_n, c] for c in kpi_cols]
                    for c_i, c in enumerate(kpi_cols, start=1):
                        v = view_res.kpi.loc[idx_n, c]
                        r_cells.append("" if pd.isna(v) else (f"{v * 100:.0f}%" if str(idx_n).startswith("T%") else f"{v:.2f}"))
                        k_styles.append(("BACKGROUND", (c_i, r_i), (c_i, r_i), colors.HexColor(_kpi_cond_color(str(idx_n), v, row_nums))))
                    k_data.append(r_cells)
                k_tbl = Table(k_data, colWidths=[lbl_w] + [k_col_w] * len(kpi_cols), repeatRows=1)
                k_tbl.setStyle(TableStyle(k_styles))
                story.extend([k_tbl, Spacer(1, 7 * mm)])

            if cum_cols_show:
                story.append(Paragraph(f"3. Uzkrājošie rādītāji (EUR) — Periods: {period_span}", st_h2))
                c_col_w = (usable_w - lbl_w) / max(len(cum_cols_show), 1)
                c_data = [[Paragraph("Uzkrājošais rādītājs", st_th_l)] + [Paragraph(str(c), st_th) for c in cum_cols_show]]
                c_styles = [
                    ("FONTNAME", (1, 1), (-1, -1), font_reg), ("FONTSIZE", (1, 1), (-1, -1), cell_fs),
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (0, 0), (0, -1), "LEFT"), ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#475569")), ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#0F172A")),
                    ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
                c_fills = {"S (uzkrājošais)": FILLS["S"][0], "TVC (uzkrājošais)": FILLS["TVC"][0], "T (uzkrājošais)": FILLS["T"][0], "NP (uzkrājošais)": FILLS["NP"][0]}
                for r_i, cn in enumerate(cum_df.index, start=1):
                    c_data.append([Paragraph(str(cn), st_lbl_bold)] + [fmt_num(cum_df.loc[cn, c]) for c in cum_cols_show])
                    c_styles.append(("BACKGROUND", (0, r_i), (0, r_i), colors.HexColor(f"#{c_fills.get(str(cn), 'F1F5F9')}")))
                c_tbl = Table(c_data, colWidths=[lbl_w] + [c_col_w] * len(cum_cols_show), repeatRows=1)
                c_tbl.setStyle(TableStyle(c_styles))
                story.append(c_tbl)
            story.extend([Spacer(1, 5 * mm), Paragraph(f"{LEGAL_DISCLAIMER_SHORT} | © {datetime.now().year} THRUVIA ({APP_VERSION})", st_foot)])

        if commentary_text.strip():
            story.extend([PageBreak(), _pdf_page_header_table(usable_w, company_name, report_name, period_span, font_reg, font_bold), Spacer(1, 4 * mm), Paragraph(f"4. Virtuālā eksperta ieteikumi — Periods: {period_span}", st_h2)])
            clean_txt = re.sub(r"[#*`]+", "", commentary_text.strip())[:4500].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br/>")
            story.extend([Paragraph(clean_txt, st_body), Spacer(1, 6 * mm), Paragraph(f"{LEGAL_DISCLAIMER_SHORT} | © {datetime.now().year} THRUVIA ({APP_VERSION})", st_foot)])

        doc.build(story)
        return buf.getvalue(), "reportlab"
    except Exception:
        return None, "html_print"


def build_simulation_pdf_bytes(
    summary_amounts: pd.DataFrame, sim_main_df: pd.DataFrame, sim_kpi_df: pd.DataFrame, sim_row_kinds: dict[str, str],
    company_name: str, report_name: str, period_span: str, situation_text: str = "", new_prod_summary: str = "",
) -> bytes | None:
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

        font_reg, font_bold = _register_latvian_pdf_fonts()
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=11 * mm, rightMargin=11 * mm, topMargin=10 * mm, bottomMargin=10 * mm, title=f"THRUVIA Simulācija — {company_name}")
        usable_w = landscape(A4)[0] - 22 * mm

        st_h2 = ParagraphStyle("H2S", fontName=font_bold, fontSize=10.5, textColor=colors.HexColor("#0F172A"), spaceBefore=4, spaceAfter=4, leading=13)
        st_lbl_reg = ParagraphStyle("LRS", fontName=font_reg, fontSize=8.0, textColor=colors.HexColor("#0F172A"), leading=10.0)
        st_lbl_bold = ParagraphStyle("LBS", fontName=font_bold, fontSize=8.0, textColor=colors.HexColor("#0F172A"), leading=10.0)
        st_th = ParagraphStyle("THS", fontName=font_bold, fontSize=8.0, textColor=colors.white, alignment=2, leading=10.0)
        st_th_l = ParagraphStyle("THLS", fontName=font_bold, fontSize=8.0, textColor=colors.white, alignment=0, leading=10.0)
        st_note = ParagraphStyle("NS", fontName=font_reg, fontSize=8.2, textColor=colors.HexColor("#1E293B"), leading=11.5)
        st_foot = ParagraphStyle("FS", fontName=font_reg, fontSize=6.8, textColor=colors.HexColor("#64748B"), leading=9.2)

        story = [_pdf_page_header_table(usable_w, company_name, report_name, period_span, font_reg, font_bold, subtitle="Vadības lēmumu scenāriju simulācija (TOC)"), Spacer(1, 3.5 * mm)]
        if situation_text.strip():
            story.extend([Paragraph(f"<b>Simulētā situācija:</b> {situation_text.strip().replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')}", st_note), Spacer(1, 2 * mm)])
        if new_prod_summary.strip():
            story.extend([Paragraph(f"<b>Jaunais produkts / projekts:</b> {new_prod_summary}", st_note), Spacer(1, 2 * mm)])

        story.append(Paragraph(f"1. Simulācijas salīdzinājums (EUR un %) — Bāzes periods: {period_span}", st_h2))
        cols_sim = list(summary_amounts.columns)
        hdr_row = [Paragraph("Rādītājs / Kontugrupa", st_th_l)] + [p for c in cols_sim for p in (Paragraph(str(c), st_th), Paragraph("%", st_th))]
        lbl_w = usable_w * 0.36
        col_widths = [lbl_w] + [w for _ in cols_sim for w in ((usable_w - lbl_w) * 0.21, (usable_w - lbl_w) * 0.123)]

        t_data = [hdr_row]
        t_styles = [
            ("FONTNAME", (1, 1), (-1, -1), font_reg), ("FONTSIZE", (1, 1), (-1, -1), 7.8),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (0, -1), "LEFT"), ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#475569")), ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#0F172A")),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]
        for r_idx, rname in enumerate(summary_amounts.index, start=1):
            kind = sim_row_kinds.get(rname, "OE_CHILD")
            fill_hex, is_bold, _ = FILLS.get(kind, FILLS["OE_CHILD"])
            disp_rn = MAIN_ROW_DISPLAY_LABELS.get(str(rname), str(rname))
            row_cells = [Paragraph(disp_rn, st_lbl_bold if is_bold else st_lbl_reg)]
            for c in cols_sim:
                row_cells.extend([fmt_num(sim_main_df.loc[rname, c]), fmt_pct_int(sim_main_df.loc[rname, f"%|{c}"])])
            t_data.append(row_cells)
            t_styles.append(("BACKGROUND", (0, r_idx), (-1, r_idx), colors.HexColor("#F1C7A8" if (kind == "OE_CHILD" and is_wage_row_label(rname)) else f"#{fill_hex}")))
            if is_bold:
                t_styles.append(("FONTNAME", (1, r_idx), (-1, r_idx), font_bold))

        s_tbl = Table(t_data, colWidths=col_widths, repeatRows=1)
        s_tbl.setStyle(TableStyle(t_styles))
        story.extend([s_tbl, Spacer(1, 3 * mm), Paragraph(f"{LEGAL_DISCLAIMER_SHORT} | © {datetime.now().year} THRUVIA ({APP_VERSION})", st_foot)])

        story.extend([PageBreak(), _pdf_page_header_table(usable_w, company_name, report_name, period_span, font_reg, font_bold, subtitle="Vadības lēmumu scenāriju simulācija (TOC)"), Spacer(1, 4 * mm), Paragraph(f"2. Simulētie produktivitātes un atdeves rādītāji — Bāzes periods: {period_span}", st_h2)])
        k_cols = list(sim_kpi_df.columns)
        k_data = [[Paragraph("Produktivitātes rādītājs", st_th_l)] + [Paragraph(str(c), st_th) for c in k_cols]]
        k_styles = [
            ("FONTNAME", (1, 1), (-1, -1), font_reg), ("FONTSIZE", (1, 1), (-1, -1), 8.5),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")), ("BACKGROUND", (0, 1), (0, -1), colors.HexColor("#F1F5F9")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (0, 0), (0, -1), "LEFT"), ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#475569")), ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#0F172A")),
            ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]
        for r_i, idx_n in enumerate(sim_kpi_df.index, start=1):
            r_cells = [Paragraph(str(idx_n), st_lbl_bold)]
            row_nums = [sim_kpi_df.loc[idx_n, c] for c in k_cols]
            for c_i, c in enumerate(k_cols, start=1):
                v = sim_kpi_df.loc[idx_n, c]
                r_cells.append("" if pd.isna(v) else (f"{v * 100:.0f}%" if str(idx_n).startswith("T%") else f"{v:.2f}"))
                k_styles.append(("BACKGROUND", (c_i, r_i), (c_i, r_i), colors.HexColor("#E2E8F0" if c == "Bāze KOPĀ" else _kpi_cond_color(str(idx_n), v, row_nums))))
            k_data.append(r_cells)
        k_tbl = Table(k_data, colWidths=[usable_w * 0.44] + [usable_w * 0.28] * len(k_cols))
        k_tbl.setStyle(TableStyle(k_styles))
        story.extend([k_tbl, Spacer(1, 5 * mm), Paragraph(f"{LEGAL_DISCLAIMER_SHORT} | © {datetime.now().year} THRUVIA ({APP_VERSION})", st_foot)])
        doc.build(story)
        return buf.getvalue()
    except Exception:
        return None


def build_printable_pdf_html(view_res, company_name: str, report_name: str, period_span: str, fy_start_month: int = 1, commentary_text: str = "") -> str:
    tables_html = render_unified_toc_tables_html(
        view_res.amounts, view_res.main, view_res.kpi, view_res.row_kinds,
        title_main=f"Finanšu pārskata tabula — {period_span}", title_kpi=f"Produktivitātes rādītāji — {period_span}",
        fy_start_month=fy_start_month, show_cumulative=True, sync_scroll=False,
    )
    return f"<!DOCTYPE html><html lang='lv'><head><meta charset='utf-8'><title>THRUVIA — {company_name}</title><style>@page{{size:A4 landscape;margin:10mm;}}body{{font-family:Inter,sans-serif;padding:12px;}}</style></head><body><h2>THRUVIA — {company_name} ({period_span})</h2>{tables_html}</body></html>"


# ------------------------------------------------------------------ REZULTĀTU, NOLIKTAVAS (APTUVENĀ NOVĒRTĒŠANA) UN KONTU PALĪGFUNKCIJAS
def collect_all_support_tickets_admin(admin_store: SupabaseProfileStore) -> list[dict]:
    all_t: list[dict] = []
    try:
        for c in admin_store.list_all_companies_admin():
            c_name = c["company_name"]
            c_store = SupabaseProfileStore(company_name=c_name)
            meta_r = [x for x in c_store.list_reports() if str(x.get("file_name", "")) == "META::WORKSPACE_CFG"]
            if meta_r:
                loaded_m = c_store.load_report(meta_r[0]["id"])
                if loaded_m and loaded_m.get("commentary"):
                    try:
                        for tk in json.loads(loaded_m["commentary"]).get("support_tickets", []) or []:
                            tk_c = dict(tk)
                            tk_c["company"] = tk_c.get("company") or c_name
                            tk_c["_meta_rep_id"] = meta_r[0]["id"]
                            all_t.append(tk_c)
                    except Exception:
                        pass
    except Exception:
        pass
    all_t.sort(key=lambda x: str(x.get("id", "")), reverse=True)
    return all_t


def collect_global_admin_learning_rules(admin_store: SupabaseProfileStore, max_rules: int = 80) -> list[dict]:
    collected, seen = [], set()
    ws_cur = st.session_state.get("ws_cfg")
    if isinstance(ws_cur, dict):
        for r in ws_cur.get("admin_learning_rules", []) or []:
            sig = (str(r.get("kind", "")), str(r.get("label", "")).lower(), str(r.get("target", "")))
            if sig not in seen and r.get("label"):
                seen.add(sig)
                collected.append(r)
    try:
        for c in admin_store.list_all_companies_admin()[:12]:
            if len(collected) >= max_rules:
                break
            c_store = SupabaseProfileStore(company_name=c["company_name"])
            meta_r = [x for x in c_store.list_reports() if str(x.get("file_name", "")) == "META::WORKSPACE_CFG"]
            if meta_r:
                loaded_m = c_store.load_report(meta_r[0]["id"])
                if loaded_m and loaded_m.get("commentary"):
                    try:
                        for r in json.loads(loaded_m["commentary"]).get("admin_learning_rules", []) or []:
                            sig = (str(r.get("kind", "")), str(r.get("label", "")).lower(), str(r.get("target", "")))
                            if sig not in seen and r.get("label"):
                                seen.add(sig)
                                collected.append(r)
                                if len(collected) >= max_rules:
                                    break
                    except Exception:
                        pass
    except Exception:
        pass
    return collected[:max_rules]


def record_admin_learning_rule(profile_store: SupabaseProfileStore, kind: str, label: str, path: str, ai_suggested: str, verified_target: str) -> None:
    cfg = st.session_state.get("ws_cfg")
    if not isinstance(cfg, dict):
        return
    clean_lbl = str(label or "").strip()
    if not clean_lbl:
        return
    rules = cfg.setdefault("admin_learning_rules", [])
    rules[:] = [r for r in rules if not (r.get("kind") == kind and str(r.get("label", "")).lower() == clean_lbl.lower())]
    rules.insert(0, {"kind": kind, "label": clean_lbl, "path": str(path or "").strip(), "ai_suggested": str(ai_suggested or ""), "target": str(verified_target or ""), "ts": now_riga().strftime("%Y-%m-%d")})
    cfg["admin_learning_rules"] = rules[:250]


def get_current_actor_label() -> str:
    S_loc = st.session_state
    if S_loc.get("is_admin", False):
        return f"Administrators ({S_loc.get('active_profile', '')})"
    cont, prof = str(S_loc.get("company_contact") or "").strip(), str(S_loc.get("active_profile") or "").strip()
    return f"{cont} ({prof})" if cont else prof


def append_audit_event(profile_store: SupabaseProfileStore, section: str, item: str, old_val: str, new_val: str, note: str = "", persist: bool = True) -> None:
    S_loc = st.session_state
    cfg = S_loc.get("ws_cfg")
    if not isinstance(cfg, dict):
        cfg = default_workspace_cfg()
        S_loc["ws_cfg"] = cfg
    cfg.setdefault("audit_log", []).insert(0, {"ts": now_riga().strftime("%d.%m.%Y. %H:%M"), "actor": get_current_actor_label(), "section": section, "item": item, "old": str(old_val), "new": str(new_val), "note": str(note)})
    cfg["audit_log"] = cfg["audit_log"][:500]
    if persist:
        save_workspace_cfg(profile_store, cfg)


def generate_next_month_labels(existing_months: list[str], count: int = 3) -> list[str]:
    last_m, last_y = None, None
    for col in reversed(existing_months):
        m, y = parse_period_month_year(col)
        if m and y:
            last_m, last_y = m, y
            break
    if not last_m or not last_y:
        now_d = now_riga()
        last_m, last_y = now_d.month, now_d.year
    out, cur_m, cur_y = [], last_m, last_y
    existing_my = {parse_period_month_year(c) for c in existing_months}
    for _ in range(count):
        cur_m += 1
        if cur_m > 12:
            cur_m, cur_y = 1, cur_y + 1
        if (cur_m, cur_y) not in existing_my:
            out.append(f"{cur_m:02d}.{cur_y}.")
            existing_my.add((cur_m, cur_y))
    return out


def lookup_valve_limit_for_month(r_map: dict, period_label: str) -> float:
    if not isinstance(r_map, dict):
        return 0.0
    if period_label in r_map and r_map[period_label] is not None:
        return max(float(r_map[period_label]), 0.0)
    t_my = parse_period_month_year(period_label)
    if t_my[0] and t_my[1]:
        for k, v in r_map.items():
            if k != "__default__" and v is not None and parse_period_month_year(k) == t_my:
                return max(float(v), 0.0)
    return max(float(r_map.get("__default__", 0.0) or 0.0), 0.0)


def compute_valves_summary(amounts_df: pd.DataFrame, row_kinds: dict[str, str], selected_months: list[str], valves_cfg: dict) -> dict:
    oe_rows = [r for r in amounts_df.index if row_kinds.get(r) == "OE_CHILD"]
    n_m = max(len(selected_months), 1)
    rows_out, tot_limit, tot_fact, exceeded_cnt, configured_cnt = [], 0.0, 0.0, 0, 0
    for r_lbl in oe_rows:
        r_cfg = valves_cfg.get(r_lbl, {}) if isinstance(valves_cfg, dict) else {}
        row_lim_sum, has_any_lim = 0.0, False
        for m in selected_months:
            m_lim = lookup_valve_limit_for_month(r_cfg, m)
            if m_lim > 0:
                has_any_lim = True
            row_lim_sum += m_lim
        fact_sum = float(amounts_df.loc[r_lbl, selected_months].astype(float).sum()) if selected_months else 0.0
        fact_avg_m, lim_avg_m = fact_sum / n_m, ((row_lim_sum / n_m) if has_any_lim else np.nan)
        if has_any_lim:
            configured_cnt += 1
            tot_limit += row_lim_sum
            tot_fact += fact_sum
            rem = row_lim_sum - fact_sum
            pct_used = (fact_sum / row_lim_sum * 100.0) if row_lim_sum > 0 else 0.0
            if fact_sum > row_lim_sum + 0.5:
                status = "Pārsniegts"
                exceeded_cnt += 1
            elif pct_used >= 90.0:
                status = "Tuvojas limitam"
            else:
                status = "Normā"
        else:
            rem, pct_used, status = np.nan, np.nan, "Nav limita"
        rows_out.append({"OE pozīcija": r_lbl, "Ventilis / mēn. (€)": lim_avg_m, "Fakts AVG / mēn. (€)": fact_avg_m, "Limits (€)": row_lim_sum if has_any_lim else np.nan, "Fakts (€)": fact_sum, "Atlikums / Pārtēriņš (€)": rem, "Izpilde (%)": pct_used, "Statuss": status, "has_limit": has_any_lim})
    return {"rows": rows_out, "total_limit": tot_limit, "total_fact_limited": tot_fact, "total_remaining": tot_limit - tot_fact, "exceeded_count": exceeded_cnt, "configured_count": configured_cnt, "months_count": n_m}


def compute_pza_investments_by_month(acc_details: list[dict], months: list[str]) -> tuple[pd.Series, list[dict]]:
    inv_series, inv_accounts = pd.Series(0.0, index=months, dtype=float), []
    for it in acc_details or []:
        if get_main_code(it.get("group", "")) == "INV":
            inv_accounts.append(it)
            m_map = it.get("months", {}) or {}
            for m in months:
                inv_series[m] += abs(float(m_map.get(m, 0.0) or 0.0))
    return inv_series, inv_accounts


def parse_erp_warehouse_file(file_name: str, file_bytes: bytes, target_months: list[str]) -> tuple[dict[str, float], str]:
    try:
        df_raw = pd.read_csv(io.BytesIO(file_bytes), sep=None, engine="python") if file_name.lower().endswith(".csv") else pd.read_excel(io.BytesIO(file_bytes))
    except Exception as e:
        return {}, f"Neizdevās nolasīt ERP failu: {e}"
    if df_raw is None or df_raw.empty:
        return {}, "Augšupielādētais ERP fails ir tukšs."
    target_by_my = {parse_period_month_year(m): m for m in target_months}
    parsed_vals: dict[str, float] = {}

    def _to_f(x):
        if pd.isna(x):
            return None
        try:
            return float(str(x).replace("€", "").replace("EUR", "").replace(" ", "").replace("\u00a0", "").replace(",", ".").strip())
        except Exception:
            return None

    col_matches = {col: target_by_my[parse_period_month_year(str(col))] for col in df_raw.columns if parse_period_month_year(str(col)) in target_by_my}
    if col_matches:
        total_row_idx = next((idx_r for idx_r, val_r in enumerate(df_raw[df_raw.columns[0]]) if any(w in str(val_r or "").lower() for w in ("kopā", "total", "atlikums", "summa"))), None)
        for col, tgt_m in col_matches.items():
            if total_row_idx is not None:
                v = _to_f(df_raw.iloc[total_row_idx][col])
                parsed_vals[tgt_m] = abs(v) if v is not None else 0.0
            else:
                nums = [v for v in (_to_f(x) for x in df_raw[col]) if v is not None]
                parsed_vals[tgt_m] = abs(sum(nums)) if nums else 0.0
        return parsed_vals, f"No ERP faila veiksmīgi nolasīti {len(parsed_vals)} mēneši."
    if df_raw.shape[1] >= 2:
        for _, row in df_raw.iterrows():
            my = parse_period_month_year(str(row.iloc[0] or ""))
            if my in target_by_my:
                v = next((val for val in (_to_f(row.iloc[ci]) for ci in range(1, df_raw.shape[1])) if val is not None), None)
                if v is not None:
                    parsed_vals[target_by_my[my]] = abs(v)
        if parsed_vals:
            return parsed_vals, f"No ERP faila veiksmīgi nolasīti {len(parsed_vals)} mēneši."
    return {}, "ERP failā netika atpazīti aktīvās atskaites mēneši (piem., `01.2026.` vai `2026-01`)."


def compute_warehouse_summary(amounts_df: pd.DataFrame, selected_months: list[str], wh_cfg: dict, override_values: dict | None = None, all_report_months: list[str] | None = None) -> dict:
    mode = str((wh_cfg or {}).get("mode") or "auto_s_tvc_avg")
    if mode in ("auto_s_tvc", "auto_prop"):
        mode = "auto_s_tvc_avg"
    avg_tvc = float(amounts_df.loc["TVC", selected_months].astype(float).mean()) if ("TVC" in amounts_df.index and selected_months) else 0.0

    if mode == "auto_s_tvc_avg":
        s_ser = amounts_df.loc["S", selected_months].astype(float) if "S" in amounts_df.index else pd.Series(0.0, index=selected_months)
        tvc_ser = amounts_df.loc["TVC", selected_months].astype(float) if "TVC" in amounts_df.index else pd.Series(0.0, index=selected_months)
        s_tot, tvc_tot = float(s_ser.sum()), float(tvc_ser.sum())
        avg_t_ratio = ((s_tot - tvc_tot) / s_tot) if s_tot > 0 else 0.0
        expected_t_ser = s_ser * avg_t_ratio
        monthly_delta = tvc_ser - (s_ser - expected_t_ser)
        start_bal = float((wh_cfg or {}).get("auto_start_balance", 0.0) or 0.0)
        est_balance_ser = start_bal + monthly_delta.cumsum()
        last_val = float(est_balance_ser.iloc[-1]) if len(est_balance_ser) > 0 else start_bal
        prev_val = float(est_balance_ser.iloc[-2]) if len(est_balance_ser) > 1 else start_bal
        avg_val = float(est_balance_ser.mean()) if len(est_balance_ser) > 0 else start_bal
        return {
            "mode": "auto_s_tvc_avg", "active_cats": [], "cat_series": {}, "start_balance": start_bal,
            "monthly_delta": monthly_delta, "totals": est_balance_ser,
            "last_val": last_val, "delta_last": last_val - prev_val, "avg_val": avg_val, "avg_nonzero": avg_val, "inv_days": np.nan,
        }

    if mode == "erp_excel":
        erp_map = (wh_cfg or {}).get("erp_values", {}) or {}
        totals = pd.Series([float(erp_map.get(m, 0.0) or 0.0) for m in selected_months], index=selected_months, dtype=float)
        last_val, prev_val = (float(totals.iloc[-1]) if len(totals) > 0 else 0.0), (float(totals.iloc[-2]) if len(totals) > 1 else 0.0)
        nz = [float(x) for x in totals.values if x > 0]
        return {"mode": "erp_excel", "active_cats": [("erp", "ERP noliktavas atlikums")], "cat_series": {"erp": totals}, "totals": totals, "last_val": last_val, "delta_last": last_val - prev_val, "avg_val": float(totals.mean()) if len(totals) > 0 else 0.0, "avg_nonzero": float(np.mean(nz)) if nz else 0.0, "inv_days": (last_val / avg_tvc * 30.0) if avg_tvc > 0 and last_val > 0 else np.nan}

    cats = wh_cfg.get("categories", {}) if isinstance(wh_cfg, dict) else {}
    vals = override_values if override_values is not None else (wh_cfg.get("values", {}) if isinstance(wh_cfg, dict) else {})
    active_cats = [(k, lbl) for k, lbl in WAREHOUSE_CATEGORIES if cats.get(k, False)]
    totals, cat_series = pd.Series(0.0, index=selected_months, dtype=float), {}
    for ck, _ in active_cats:
        c_map = vals.get(ck, {}) or {}
        s_cat = pd.Series([float(c_map.get(m, 0.0) or 0.0) for m in selected_months], index=selected_months, dtype=float)
        cat_series[ck] = s_cat
        totals = totals + s_cat
    last_val = float(totals.iloc[-1]) if len(totals) > 0 else 0.0
    prev_val = float(totals.iloc[-2]) if len(totals) > 1 else last_val
    nz = [float(x) for x in totals.values if x > 0]
    return {"mode": "manual", "active_cats": active_cats, "cat_series": cat_series, "totals": totals, "last_val": last_val, "delta_last": last_val - prev_val, "avg_val": float(totals.mean()) if len(totals) > 0 else 0.0, "avg_nonzero": float(np.mean(nz)) if nz else 0.0, "inv_days": (last_val / avg_tvc * 30.0) if avg_tvc > 0 and last_val > 0 else np.nan}


def build_inv_and_wh_pdf_specs(
    res_full, chunk_months: list[str], disp_cols: list[str], all_months: list[str],
    acc_details: list[dict], ws_cfg: dict, include_inv: bool, include_wh: bool,
) -> tuple[dict | None, dict | None]:
    inv_spec, wh_spec = None, None
    ch_span = fmt_period_span(chunk_months)

    if include_inv:
        pza_inv_s, _ = compute_pza_investments_by_month(acc_details or [], chunk_months)
        man_inv_s, man_gen_tot = pd.Series(0.0, index=chunk_months, dtype=float), 0.0
        for mi in ws_cfg.get("investments", {}).get("manual", []):
            m_m, amt_v = str(mi.get("month") or ""), float(mi.get("amount", 0.0) or 0.0)
            if not m_m:
                man_gen_tot += amt_v
            elif m_m in man_inv_s.index:
                man_inv_s[m_m] += amt_v
        tot_inv_s = pza_inv_s + man_inv_s
        all_inv_tot = float(pza_inv_s.sum()) + float(man_inv_s.sum()) + man_gen_tot
        inv_vals = {}
        for p_col in disp_cols:
            p_up = str(p_col).upper()
            if p_col in tot_inv_s.index:
                inv_vals[p_col] = fmt_num(tot_inv_s[p_col]) if tot_inv_s[p_col] > 0 else "0"
            elif ("KOPĀ" in p_up or "YTD" in p_up or "TOTAL" in p_up) and "AVG" not in p_up:
                inv_vals[p_col] = fmt_num(all_inv_tot)
            elif "AVG" in p_up:
                inv_vals[p_col] = fmt_num(all_inv_tot / max(len(chunk_months), 1))
        inv_spec = {"title": f"Investīcijas — TOC I (ārpus OE · Periods: {ch_span} · Kopā: {fmt_num(all_inv_tot)} €)", "row_label": "Investīcijas (I — ārpus OE)", "values": inv_vals}

    if include_wh:
        wh_sum = compute_warehouse_summary(res_full.amounts, chunk_months, ws_cfg.get("warehouse", {}), all_report_months=all_months)
        wh_mode = wh_sum.get("mode", "auto_s_tvc_avg")
        if wh_mode == "auto_s_tvc_avg" or wh_sum["active_cats"]:
            wh_vals = {}
            for p_col in disp_cols:
                p_up = str(p_col).upper()
                if p_col in wh_sum["totals"].index:
                    wh_vals[p_col] = fmt_num(float(wh_sum["totals"][p_col]))
                elif ("KOPĀ" in p_up or "YTD" in p_up or "TOTAL" in p_up) and "AVG" not in p_up:
                    wh_vals[p_col] = fmt_num(float(wh_sum["last_val"]))
                elif "AVG" in p_up:
                    wh_vals[p_col] = fmt_num(float(wh_sum["avg_nonzero"] if (wh_mode != "auto_s_tvc_avg" and wh_sum["avg_nonzero"] > 0) else wh_sum["avg_val"]))
            rlbl = "Automātiskā noliktavas aptuvenā novērtēšana" if wh_mode == "auto_s_tvc_avg" else ("Noliktavas atlikums (ERP dati)" if wh_mode == "erp_excel" else "Noliktavas atlikums kopā (TVC vērtībā)")
            wh_spec = {"title": f"Noliktava — TOC I ({ch_span} · pēdējais novērtējums: {fmt_num(wh_sum['last_val'])} €)", "row_label": rlbl, "values": wh_vals}

    return inv_spec, wh_spec


def merge_new_months_into_existing_report(old_res, new_res, old_acc_snap: list[dict], new_acc_snap: list[dict]) -> tuple[LoadedReportResult, list[dict], list[str]]:
    old_months = [c for c in old_res.amounts.columns if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))]
    new_months = [c for c in new_res.amounts.columns if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))]
    old_by_my = {parse_period_month_year(m): m for m in old_months}
    merged_months, added_months, col_rename_new = list(old_months), [], {}
    for nm in new_months:
        my = parse_period_month_year(nm)
        if my in old_by_my and my[0] and my[1]:
            col_rename_new[nm] = old_by_my[my]
        elif nm not in merged_months:
            merged_months.append(nm)
            added_months.append(nm)
            col_rename_new[nm] = nm
        else:
            col_rename_new[nm] = nm
    merged_months.sort(key=lambda lbl: (parse_period_month_year(lbl)[1] or 9999, parse_period_month_year(lbl)[0] or 99, lbl))

    all_rk = dict(old_res.row_kinds)
    for k, v in new_res.row_kinds.items():
        all_rk.setdefault(k, v)
    all_row_names = list(old_res.amounts.index) + [rn for rn in new_res.amounts.index if rn not in old_res.amounts.index]
    merged_am = pd.DataFrame(0.0, index=all_row_names, columns=merged_months, dtype=float)
    for rn in old_res.amounts.index:
        for om in old_months:
            merged_am.loc[rn, om] = float(old_res.amounts.loc[rn, om] or 0.0)
    for rn in new_res.amounts.index:
        for nm in new_months:
            merged_am.loc[rn, col_rename_new[nm]] = float(new_res.amounts.loc[rn, nm] or 0.0)

    s_ch = [r for r in merged_am.index if all_rk.get(r) == "S_CHILD"]
    tvc_ch = [r for r in merged_am.index if all_rk.get(r) == "TVC_CHILD"]
    oe_ch = [r for r in merged_am.index if all_rk.get(r) == "OE_CHILD"]
    if s_ch:
        merged_am.loc["S"] = merged_am.loc[s_ch].sum(axis=0)
    if tvc_ch:
        merged_am.loc["TVC"] = merged_am.loc[tvc_ch].sum(axis=0)
    merged_am.loc["T"] = merged_am.loc["S"] - merged_am.loc["TVC"]
    if oe_ch:
        merged_am.loc["OE"] = merged_am.loc[oe_ch].sum(axis=0)
    merged_am.loc["NP"] = merged_am.loc["T"] - merged_am.loc["OE"]

    merged_am = merged_am.loc[[r for r in (["S"] + s_ch + ["TVC"] + tvc_ch + ["T", "OE"] + oe_ch + ["NP"]) if r in merged_am.index]]
    merged_am["Perioda KOPĀ"] = merged_am[merged_months].sum(axis=1)
    merged_am["Perioda AVG"] = merged_am[merged_months].mean(axis=1)

    main_d = {k: v for c in merged_am.columns for k, v in ((c, merged_am[c]), (f"%|{c}", np.where(merged_am.loc["S", c] != 0, merged_am[c] / merged_am.loc["S", c], np.nan)))}
    acc_by_key: dict[tuple[str, str], dict] = {}
    for it in old_acc_snap or []:
        c_it = dict(it)
        c_it["months"] = dict(it.get("months") or {})
        acc_by_key[(str(it.get("label", "")).strip().lower(), str(it.get("path", "")).strip().lower())] = c_it
    for it in new_acc_snap or []:
        k_a = (str(it.get("label", "")).strip().lower(), str(it.get("path", "")).strip().lower())
        if k_a in acc_by_key:
            acc_by_key[k_a]["group"] = it.get("group", acc_by_key[k_a]["group"])
            for nm, nv in (it.get("months") or {}).items():
                acc_by_key[k_a]["months"][col_rename_new.get(nm, nm)] = nv
        else:
            c_it = dict(it)
            c_it["months"] = {col_rename_new.get(nm, nm): nv for nm, nv in (it.get("months") or {}).items()}
            acc_by_key[k_a] = c_it
    merged_acc = []
    for it in acc_by_key.values():
        it["total"] = round(sum(float(v or 0.0) for v in it["months"].values()), 2)
        merged_acc.append(it)

    merged_res = LoadedReportResult(
        amounts=merged_am, main=pd.DataFrame(main_d, index=merged_am.index),
        kpi=pd.DataFrame({c: _calc_kpi_for_series(merged_am[c]) for c in merged_am.columns}),
        row_kinds=all_rk, reconciliation=getattr(new_res, "reconciliation", pd.DataFrame()), by_group={},
    )
    return apply_custom_row_order_to_result(strip_excluded_rows(merged_res)), merged_acc, added_months


def _make_auth_token(company: str, is_admin: bool) -> str:
    adm_flag = "1" if is_admin else "0"
    sig = hmac.new(API_KEY.encode("utf-8"), f"{company.strip().lower()}|{adm_flag}".encode("utf-8"), hashlib.sha256).hexdigest()[:20]
    return f"{adm_flag}.{sig}"


def _verify_auth_token(company: str, token: str) -> tuple[bool, bool]:
    if not company or not token or "." not in token:
        return False, False
    is_adm = token.split(".", 1)[0] == "1"
    return (True, is_adm) if hmac.compare_digest(token, _make_auth_token(company, is_adm)) else (False, False)


def get_client() -> anthropic.Anthropic:
    return anthropic.Anthropic(api_key=_load_anthropic_key() or API_KEY)


def enforce_obvious_classification_rules(label: str, path: str, grp: str, question: str) -> tuple[str, str]:
    low_lbl, low_path = str(label or "").strip().lower(), str(path or "").strip().lower()
    grp, q = normalize_group_key(grp), str(question or "").strip()

    if ("komisij" in low_lbl or "bonus" in low_lbl) and ("pārdoš" in low_lbl or "aģent" in low_lbl or "pārdoš" in low_path):
        return "OE_SALES_OTHER", ""
    if any(kw in low_lbl for kw in ("reprezentāc", "ilgtspēj", "pasākum", "apmācīb", "kursi", "komandējum", "apdrošināš", "veselīb", "dāvan", "saliedēš", "darba apģērb", "aizsardzīb", "personāla atlas", "rekruit", "ēdināš", "kafij")):
        return ("OE_SALES_OTHER", "") if "pārdoš" in low_path else ("OE_ADMIN_OTHER", "")
    if grp in ("OE_ADMIN_WAGES", "OE_WORKER_WAGES") and not any(wk in low_lbl for wk in ("alga", "atalgoj", "darba samaks", "sociāl", "vsaoi", "prēmij", "atvaļinājum", "personāla izmaksas-atlīdzība", "vērtību radoš", "atbalsta person")):
        return ("OE_SALES_OTHER", "") if "pārdoš" in low_path else ("OE_ADMIN_OTHER", "")
    if "pārējās pārdošanas" in low_lbl or ("citas pārdošanas" in low_lbl and "platform" not in low_lbl):
        return "OE_SALES_OTHER", ""
    if "pārējās administrācijas" in low_lbl or "citas administrācijas" in low_lbl:
        return "OE_ADMIN_OTHER", ""
    if "pārējās saimnieciskās" in low_lbl or "citas saimnieciskās" in low_lbl:
        return "OE_OTHER", ""
    if "transport" in low_lbl and "administrāc" in low_path:
        return "OE_ADMIN_OTHER", ""
    if q and grp.startswith("OE_") and not any(w in q.lower() for w in ("tvc", "mainīg", "nolietoj", "amortiz", "virtuāl", "izslēg", "ieņēmum", "investīc")):
        q = ""
    return grp, q


def smart_classify_accounts(client: anthropic.Anthropic, model: str, leaves: list, learning_rules: list[dict] | None = None) -> list[dict]:
    if not leaves:
        return []
    sub_lines = "\n".join(f"- `{k}` ({mc}): {lbl}" for k, (lbl, mc) in GROUPS.items() if not k.startswith("DEMO_"))
    acc_payload = [{"id": lf.id, "label": str(lf.label).strip(), "path": str(getattr(lf, "path", "") or "").strip(), "total": round(float(np.sum(lf.vals)), 2) if getattr(lf, "vals", None) is not None else 0.0} for lf in leaves]

    learned_block = ""
    if learning_rules:
        cls_rules = [r for r in learning_rules if r.get("kind") == "classification"]
        if cls_rules:
            learned_block = "\n\n=== EKSPERTA APSTIPRINĀTIE LABOJUMI NO IEPRIEKŠĒJIEM PZA ===\n" + "\n".join(f"- Konts '{r['label']}' (sadaļa: '{r.get('path','')}') -> `{r['target']}`" for r in cls_rules[:50]) + "\n"

    sys_msg = (
        "Tu esi precīzs Latvijas grāmatvedības un TOC Caurlaidības grāmatvedības kontu klasifikators.\n"
        f"Pieejamās grupu atslēgas:\n{sub_lines}\n{learned_block}\n"
        "STINGRI NOTEIKUMI:\n"
        "1. PERSONĀLA ALGAS:\n"
        "   - `OE_WORKER_WAGES` (Vērtību radošais personāls): ražošanas strādnieku, pasūtījumu projektētāju tiešās algas + VSAOI.\n"
        "   - `OE_ADMIN_WAGES` (Atbalsta personāls — visi pārējie darbinieki): vadības, administrācijas, pārdošanas, plānošanas, remonta/apkopes personāla algas + VSAOI.\n"
        "2. PĀRDOŠANAS KOMISIJAS: gandrīz vienmēr **OE** (`OE_SALES_OTHER`), NEVIS TVC!\n"
        "3. `OE_ADMIN_OTHER`: reprezentācija, personāla pasākumi/apmācības, komandējumi, administrācijas transports, grāmatvedība/juridiskie.\n"
        "4. `TVC_MATERIALS` / `TVC_DELIVERY`: TIKAI izmaksas, kas konkrēti attiecas uz katru pārdoto produktu (izejvielas pēc BOM, preces pārdošanai, tiešais iepakojums un konkrētās preces piegāde klientam).\n"
        "5. `EXCLUDED`: amortizācija, nolietojums, uzkrājumi, pārvērtēšana.\n"
        "6. `INV_CAPEX`: acīmredzami kapitālieguldījumi / iekārtu iegāde (ārpus OE).\n"
        "7. `question`: Atstāj `\"\"` visiem acīmredzamiem kontiem! Uzdod jautājumu TIKAI patiesi neskaidriem kontiem starp lielajām grupām.\n"
        'Atgriez TIKAI derīgu JSON masīvu: [{"id": "...", "group": "OE_ADMIN_OTHER", "is_income": false, "question": ""}]'
    )
    resp = client.messages.create(model=model, max_tokens=3000, system=sys_msg, messages=[{"role": "user", "content": json.dumps(acc_payload, ensure_ascii=False)}])
    raw = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text").strip()
    m = re.search(r"\[.*\]", raw, re.S)
    by_id_raw = {str(it.get("id")): it for it in (json.loads(m.group(0)) if m else []) if isinstance(it, dict)}

    final_items = []
    for lf in leaves:
        raw_it = by_id_raw.get(lf.id, {"group": "OE_OTHER", "is_income": False, "question": ""})
        g_clean, q_clean = enforce_obvious_classification_rules(lf.label, getattr(lf, "path", ""), raw_it.get("group", "OE_OTHER"), raw_it.get("question", ""))
        final_items.append({"id": lf.id, "group": g_clean, "is_income": g_clean.startswith("S_"), "question": q_clean})
    return final_items


def transcribe_wav_bytes_lv(audio_bytes: bytes) -> tuple[str, str]:
    if not audio_bytes or len(audio_bytes) < 100:
        return "", "Audio ieraksts ir tukšs."
    try:
        import speech_recognition as sr  # type: ignore
    except ImportError:
        return "", "Pievienojiet `SpeechRecognition` savā `requirements.txt`."
    try:
        r = sr.Recognizer()
        with sr.AudioFile(io.BytesIO(audio_bytes)) as src:
            txt = str(r.recognize_google(r.record(src), language="lv-LV")).strip()
        return (txt, "") if txt else ("", "Neizdevās sadzirdēt skaidru tekstu.")
    except Exception as e:
        return "", f"Neizdevās atpazīt balsi ({e})."


ACCOUNT_DETAILS_MARKER = "\n\n<!--TOC_ACC_DETAILS:"


def pack_commentary_with_account_details(commentary_text: str, acc_details: list[dict] | None) -> str:
    clean_comm = str(commentary_text or "").split(ACCOUNT_DETAILS_MARKER)[0].strip()
    if not acc_details:
        return clean_comm
    try:
        return f"{clean_comm}{ACCOUNT_DETAILS_MARKER}{json.dumps(acc_details, ensure_ascii=False)}-->"
    except Exception:
        return clean_comm


def unpack_commentary_and_account_details(raw_commentary: str | None) -> tuple[str, list[dict]]:
    s = str(raw_commentary or "")
    if ACCOUNT_DETAILS_MARKER not in s:
        return s.strip(), []
    comm_part, rest = s.split(ACCOUNT_DETAILS_MARKER, 1)
    try:
        details = json.loads(rest.rsplit("-->", 1)[0].strip())
        if isinstance(details, list):
            return comm_part.strip(), details
    except Exception:
        pass
    return comm_part.strip(), []


def build_account_details_snapshot(leaves, cls_df: pd.DataFrame, period_cols: list[dict]) -> list[dict]:
    leaf_by_id = {lf.id: lf for lf in leaves}
    p_labels = [p["label"] for p in period_cols]
    snapshot = []
    for _, row in cls_df.iterrows():
        lf = leaf_by_id.get(row["id"])
        if lf is None:
            continue
        snapshot.append({
            "id": str(row["id"]), "row": int(lf.row + 1), "label": str(row["Konts"]),
            "display_label": str(row.get("Displeja_konts", row["Konts"])),
            "path": str(row.get("Sadaļa", "") or lf.path or ""),
            "group": normalize_group_key(row["Grupa"]),
            "months": {p_labels[i]: round(float(lf.vals[i]), 2) for i in range(min(len(p_labels), len(lf.vals)))},
            "total": round(float(np.sum(lf.vals)), 2),
        })
    return snapshot


def build_demo_company_data() -> tuple[LoadedReportResult, list[dict]]:
    months = [f"{m:02d}.2026." for m in range(1, 13)]
    s_serial = [62000, 58000, 76000, 92000, 84000, 98000, 66000, 89000, 108000, 114000, 104000, 118000]
    s_custom = [26000, 24000, 38000, 44000, 31000, 46000, 27000, 36000, 47000, 54000, 42000, 48000]
    tvc_raw  = [47500, 45000, 62000, 73000, 63500, 77500, 51500, 68000, 83500, 90500, 79000, 89500]
    tvc_pack = [7500,  6800,  9400,  11200, 9200,  11800, 7600,  10200, 12800, 13600, 12100, 13800]

    oe_adm   = [10500, 10500, 10500, 11000, 11000, 11000, 11200, 11200, 11500, 11500, 11500, 12500]
    oe_wrk   = [13800, 13500, 14600, 15400, 14800, 15800, 13900, 14900, 16200, 16800, 16000, 16900]
    oe_prem  = [6200,  6400,  5600,  4900,  4600,  4500,  4600,  4600,  5100,  5700,  6100,  6500]
    oe_mkt   = [2600,  2900,  4400,  4800,  3600,  4200,  2800,  4900,  5400,  5800,  4700,  5200]
    oe_sal_c = [1800,  1600,  2400,  3100,  2500,  3400,  1900,  2700,  3800,  4100,  3500,  4200]
    oe_equip = [1900,  2400,  1800,  2100,  3400,  2200,  2900,  2100,  2300,  2600,  2200,  2800]
    oe_off   = [2900,  3100,  3000,  3200,  3100,  3300,  3000,  3100,  3400,  3300,  3200,  3900]

    lbl_s1, lbl_s2 = DEMO_SUBGROUPS["DEMO_S_SERIAL"][0], DEMO_SUBGROUPS["DEMO_S_CUSTOM"][0]
    lbl_t1, lbl_t2 = DEMO_SUBGROUPS["DEMO_TVC_RAW"][0], DEMO_SUBGROUPS["DEMO_TVC_PACK"][0]
    lbl_o1, lbl_o2 = DEMO_SUBGROUPS["DEMO_OE_ADM_W"][0], DEMO_SUBGROUPS["DEMO_OE_WRK_W"][0]
    lbl_o3, lbl_o4 = DEMO_SUBGROUPS["DEMO_OE_PREM"][0], DEMO_SUBGROUPS["DEMO_OE_MKT"][0]
    lbl_o5, lbl_o6, lbl_o7 = DEMO_SUBGROUPS["DEMO_OE_SALES_C"][0], DEMO_SUBGROUPS["DEMO_OE_EQUIP"][0], DEMO_SUBGROUPS["DEMO_OE_OFF"][0]

    s_tot = [a + b for a, b in zip(s_serial, s_custom)]
    tvc_tot = [a + b for a, b in zip(tvc_raw, tvc_pack)]
    t_tot = [a - b for a, b in zip(s_tot, tvc_tot)]
    oe_tot = [sum(x) for x in zip(oe_adm, oe_wrk, oe_prem, oe_mkt, oe_sal_c, oe_equip, oe_off)]
    np_tot = [a - b for a, b in zip(t_tot, oe_tot)]

    data_rows = {"S": s_tot, lbl_s1: s_serial, lbl_s2: s_custom, "TVC": tvc_tot, lbl_t1: tvc_raw, lbl_t2: tvc_pack, "T": t_tot, "OE": oe_tot, lbl_o1: oe_adm, lbl_o2: oe_wrk, lbl_o3: oe_prem, lbl_o4: oe_mkt, lbl_o5: oe_sal_c, lbl_o6: oe_equip, lbl_o7: oe_off, "NP": np_tot}
    row_kinds = {"S": "S", lbl_s1: "S_CHILD", lbl_s2: "S_CHILD", "TVC": "TVC", lbl_t1: "TVC_CHILD", lbl_t2: "TVC_CHILD", "T": "T", "OE": "OE", lbl_o1: "OE_CHILD", lbl_o2: "OE_CHILD", lbl_o3: "OE_CHILD", lbl_o4: "OE_CHILD", lbl_o5: "OE_CHILD", lbl_o6: "OE_CHILD", lbl_o7: "OE_CHILD", "NP": "NP"}

    amounts = pd.DataFrame(data_rows, index=months).T.astype(float)
    amounts["2026 KOPĀ"] = amounts[months].sum(axis=1)
    amounts["2026 AVG"] = amounts[months].mean(axis=1)

    main_dict = {k: v for c in amounts.columns for k, v in ((c, amounts[c]), (f"%|{c}", np.where(amounts.loc["S", c] != 0, amounts[c] / amounts.loc["S", c], np.nan)))}
    res_demo = LoadedReportResult(amounts=amounts, main=pd.DataFrame(main_dict, index=amounts.index), kpi=pd.DataFrame({c: _calc_kpi_for_series(amounts[c]) for c in amounts.columns}), row_kinds=row_kinds, reconciliation=pd.DataFrame(), by_group={})

    demo_accounts = [
        ("demo_1", 4, "Standarta sērijveida izstrādājumu realizācija", "Ieņēmumi", "DEMO_S_SERIAL", s_serial),
        ("demo_2", 5, "Individuālo pasūtījumu realizācija", "Ieņēmumi", "DEMO_S_CUSTOM", s_custom),
        ("demo_3", 9, "Metāla, izejvielu un detaļu iepirkumi (BOM)", "TVC", "DEMO_TVC_RAW", [-v for v in tvc_raw]),
        ("demo_4", 10, "Iepakojums un preču tiešā piegāde klientiem", "TVC", "DEMO_TVC_PACK", [-v for v in tvc_pack]),
        ("demo_5", 14, "Vadības, administrācijas un pārdošanas algas + VSAOI", "Atbalsta personāls (OE)", "DEMO_OE_ADM_W", [-v for v in oe_adm]),
        ("demo_6", 15, "Ražošanas ceha un pasūtījumu projektētāju algas + VSAOI", "Vērtību radošais personāls (OE)", "DEMO_OE_WRK_W", [-v for v in oe_wrk]),
        ("demo_7", 18, "Ražošanas telpu noma, elektrība un apkure", "OE", "DEMO_OE_PREM", [-v for v in oe_prem]),
        ("demo_8", 20, "Mārketinga aktivitātes un reklāma", "OE", "DEMO_OE_MKT", [-v for v in oe_mkt]),
        ("demo_9", 21, "Pārdošanas komandas un partneru komisijas", "OE", "DEMO_OE_SALES_C", [-v for v in oe_sal_c]),
        ("demo_10", 23, "Darbagaldu regulārā apkope un serviss", "OE", "DEMO_OE_EQUIP", [-v for v in oe_equip]),
        ("demo_11", 25, "Grāmatvedība, IT sistēmas un biroja izdevumi", "OE", "DEMO_OE_OFF", [-v for v in oe_off]),
        ("demo_12", 29, "Ražošanas iekārtu nolietojums (amortizācija)", "Neiekļautie", "EXCLUDED", [-6500.0] * 12),
    ]
    return res_demo, [{"id": aid, "row": rnum, "label": albl, "display_label": albl, "path": apath, "group": agrp, "months": {months[i]: float(avals[i]) for i in range(12)}, "total": float(sum(avals))} for aid, rnum, albl, apath, agrp, avals in demo_accounts]


def submit_pza_for_admin_review(profile_store: SupabaseProfileStore, filename: str, file_bytes: bytes, mode: str, user_note: str = "") -> tuple[bool, str]:
    if len(file_bytes) > 6 * 1024 * 1024:
        return False, "Fails ir lielāks par 6 MB."
    try:
        payload = json.dumps({"filename": filename, "b64": base64.b64encode(file_bytes).decode("ascii"), "mode": mode, "user_note": user_note.strip(), "submitted_at": now_riga().strftime("%d.%m.%Y %H:%M"), "size_kb": round(len(file_bytes) / 1024.0, 1)}, ensure_ascii=False)
        dummy_am = pd.DataFrame({"Pārbaude": [0.0]}, index=["S"])
        dummy_res = LoadedReportResult(amounts=dummy_am, main=pd.DataFrame({"Pārbaude": [0.0], "%|Pārbaude": [0.0]}, index=["S"]), kpi=pd.DataFrame({"Pārbaude": [0.0]}, index=["PR = T/OE"]), row_kinds={"S": "S"}, reconciliation=pd.DataFrame(), by_group={})
        ok_s, _ = profile_store.save_report(report_name=f"[EKSPERTA PĀRBAUDEI] {filename}", file_name=f"PENDING_PZA::{filename}", res_obj=dummy_res, commentary=payload)
        return (True, "PZA fails nosūtīts TOC ekspertam izskatīšanai.") if ok_s else (False, f"Kļūda: {profile_store.last_error}")
    except Exception as e:
        return False, f"Kļūda faila nosūtīšanā: {e}"


def render_legal_documents_tabs(compact: bool = False) -> None:
    """Pilnie THRUVIA Lietošanas noteikumi (atbilstoši jaunākajai redakcijai ar datu aizsardzības garantijām un aktuālajām cenām)."""
    t_terms, t_priv, t_disc = st.tabs(["Lietošanas noteikumi", "Privātuma politika (VDAR)", "Atbildības ierobežojums"])
    prov, b_cfg = LEGAL_PROVIDER_DETAILS, get_billing_config()
    with t_terms:
        st.markdown(
            f"""
### THRUVIA Lietošanas noteikumi (Terms of Service)
*Spēkā no: {prov['effective_date']}*

#### 1. Vispārīgie noteikumi un definīcijas
1.1. Šie Lietošanas noteikumi (turpmāk — Noteikumi) veido juridiski saistošu līgumu starp **{prov['company']}**, reģistrācijas Nr. {prov['reg_no']}, PVN Nr. {prov['vat_no']}, juridiskā adrese: {prov['address']}, e-pasts: `{prov['email']}` (turpmāk — Pakalpojuma sniedzējs), un juridisko personu vai tās pilnvaroto pārstāvi, kas reģistrējas un lieto tīmekļa platformu **THRUVIA** (turpmāk — Klients vai Lietotājs).  
1.2. Platforma (**THRUVIA**) ir mākoņpakalpojuma (SaaS) programmatūra finanšu pārskatu strukturēšanai, Caurlaidības grāmatvedības (*Throughput Accounting — TOC*) aprēķiniem, OE limitu (Ventiļu), investīciju un noliktavas novērtēšanas/atlikumu uzskaitei un scenāriju modelēšanai.  
1.3. THRUVIA ir uzņēmuma finanšu vadības, analīzes un vadības lēmumu atbalsta instruments. Platforma nav grāmatvedības uzskaites sistēma un neaizstāj normatīvajos aktos noteikto grāmatvedības uzskaiti, finanšu pārskatu sagatavošanu, auditu vai profesionālas nodokļu konsultācijas.  
1.4. Klienta dati ir jebkuri finanšu faili (PZA Excel/CSV), kontu nosaukumi, budžeta limiti, noliktavas atlikumi, investīciju ieraksti, komentāri un simulācijas, ko Klients augšupielādē vai ievada Platformā.  
1.5. Reģistrējot kontu, atzīmējot piekrišanas rūtiņu vai uzsākot Platformas lietošanu, Klients apliecina, ka ir pilnībā iepazinies ar šiem Noteikumiem, Privātuma politiku un Atbildības ierobežojumu, tiem piekrīt un ir tiesīgs pārstāvēt attiecīgo uzņēmumu.

#### 2. Reģistrācija, konta drošība un piekļuve
2.1. Lai lietotu Platformu, Klients izveido kontu, norādot patiesu un aktuālu informāciju (uzņēmuma nosaukumu, kontaktpersonu, darba e-pasta adresi un paroli).  
2.2. Klients ir pilnībā atbildīgs par savas paroles un pieslēgšanās datu konfidencialitāti, kā arī par visām darbībām, kas veiktas tā kontā. Par jebkādām aizdomām par nesankcionētu piekļuvi Klients nekavējoties paziņo uz `{prov['email']}`.  
2.3. Pakalpojuma sniedzējs ir tiesīgs liegt vai apturēt piekļuvi kontam, ja tiek konstatēts būtisks šo Noteikumu pārkāpums, apmaksas kavējums vai ļaunprātīga Platformas resursu izmantošana.

#### 3. Demo režīms un automātiskā PZA pārbaude
3.1. Pēc reģistrācijas Klientam tiek nodrošināta piekļuve ievadlapai un {b_cfg['trial_days']} (piecu) dienu bezmaksas interaktīvajai Demo videi ar parauga uzņēmuma datiem.  
3.2. Augšupielādējot sava uzņēmuma PZA failu, sistēma to apstrādā un pārbauda pret Klienta ievadītajiem kontrolskaitļiem **pilnībā automatizēti bez cilvēka iesaistes**. Pakalpojuma sniedzēja TOC speciālists piekļūst Klienta failam tikai tad, ja Klients pats pieprasa individuālu eksperta palīdzību vai 1h tiešsaistes apmācību.  
3.3. Klients galīgi apstiprina klasifikāciju, pamatojoties uz savu saimniecisko darījumu faktisko saturu, un atbild par sākotnējo finanšu datu pareizību un pilnīgumu.

#### 4. Abonementa plāni, cenas un norēķini (ar PVN 21%)
4.1. Pēc veiksmīgas PZA pārbaudes Klients izvēlas sev piemērotāko plānu (cenas ar PVN 21%):
* **Standarts:** {b_cfg['std_mo_eur']} EUR/mēnesī vai {b_cfg['std_yr_tot_eur']} EUR/gadā (−15% atlaide, apmaksa par visu gadu uzreiz);
* **Premium:** {b_cfg['prem_mo_eur']} EUR/mēnesī vai {b_cfg['prem_yr_tot_eur']} EUR/gadā (−15% atlaide, apmaksa par visu gadu uzreiz);
* **TOC eksperta individuālā apmācība (līdz 1h tiešsaistē):** {b_cfg['train_eur']} EUR (iekļauts 1 mēnesis Premium abonementa bez maksas).  
4.2. Viens abonements paredz līdz {MAX_PZA_PER_MONTH} PZA failu augšupielādēm mēnesī vienam uzņēmumam.  
4.3. Norēķinus ar maksājumu kartēm, plānu pārslēgšanu un automātisko rēķinu sagatavošanu nodrošina sertificēts maksājumu pakalpojumu sniedzējs **Stripe**. Abonements tiek automātiski pagarināts attiecīgā cikla beigās līdz brīdim, kad Klients to atceļ.  
4.4. Par cenu izmaiņām Pakalpojuma sniedzējs informē Klientu rakstiski vismaz 30 dienas iepriekš.

#### 5. Plāna maiņa, abonementa atcelšana un atmaksas politika
5.1. Klients var jebkurā brīdī mainīt plānu vai atcelt abonementu pašapkalpošanās portālā sadaļā **Profils → Uzstādījumi un Abonements → Rediģēt abonementu** (vai rakstot uz `{prov['email']}` vismaz 24 stundas pirms nākamā norēķinu cikla sākuma).  
5.2. Pārejot no *Standarts* uz *Premium*, jaunās funkcijas kļūst pieejamas uzreiz (Stripe aprēķina cenu starpību par atlikušo periodu). Pārejot no *Premium* uz *Standarts* vai atceļot abonementu, esošā piekļuve saglabājas līdz jau apmaksātā perioda beigām, un nākamais maksājums netiek ieturēts (vai tiek piemērots jaunā plāna tarifs).  
5.3. Ņemot vērā B2B raksturu un bezmaksas Demo iespēju, par jau uzsāktu un apmaksātu periodu maksa netiek atmaksāta, izņemot gadījumus, kad pakalpojums nav bijis pieejams Pakalpojuma sniedzēja vainas dēļ ilgāk par 72 stundām pēc kārtas.

#### 6. Klienta pienākumi un pieņemama lietošana
6.1. Klients apņemas izmantot Platformu tikai likumīgiem sava uzņēmuma iekšējās finanšu vadības mērķiem.  
6.2. Aizliegts kopēt, dekompilēt vai iegūt Platformas pirmkodu, nodot kontu komerciālai tālākpārdošanai bez rakstiskas atļaujas vai mēģināt apiet sistēmas drošības mehānismus.

#### 7. Intelektuālais īpašums un Klienta finanšu datu aizsardzība
7.1. Visas autortiesības, preču zīmes (tostarp nosaukums THRUVIA), programmatūras kods, dizains un algoritmi ir Pakalpojuma sniedzēja intelektuālais īpašums (tas neattiecas uz vispārzināmām TOC un *Throughput Accounting* metodoloģijām un licencēto trešo pušu programmatūru).  
7.2. **Visi Klienta dati paliek Klienta ekskluzīvā īpašumā.** Pakalpojuma sniedzējs nepārprotami garantē, ka **Klienta identificējamie finanšu dati netiek pārdoti, nodoti komerciālai izmantošanai un netiek izmantoti mākslīgā intelekta (MI) modeļu apmācībai**.  
7.3. Ārējie tehniskie pakalpojumu sniedzēji: datu glabāšanai — *Supabase*, norēķiniem — *Stripe*, MI analīzei — *Anthropic Claude API* (ar nulles apmācības nosacījumu). SIA B4B darbiniekiem piekļuve Klienta failiem ir tikai tad, ja Klients pats pieprasa TOC eksperta palīdzību, apmācību vai tehnisko atbalstu.  
7.4. Pēc abonementa pārtraukšanas dati tiek glabāti ne ilgāk kā 6 mēnešus; Klients jebkurā brīdī var pieprasīt savu datu eksportu vai pilnīgu dzēšanu 14 dienu laikā, rakstot uz `{prov['email']}`.

#### 8. Mākslīgā intelekta (MI) funkcijas
8.1. Sistēma balstās uz algoritmiskiem aprēķiniem, bet Platformā ir integrētas MI funkcijas (kontu klasifikācija, scenāriju apstrāde, Asistents un Virtuālā eksperta ieteikumi).  
8.2. MI ieteikumi tiek ģenerēti automatizēti un var saturēt neprecizitātes — Klients pats atbild par visu klasifikāciju un secinājumu pārbaudi.

#### 9. Atbildības ierobežojums
9.1. Pakalpojuma sniedzējs pieliek saprātīgas pūles, lai nodrošinātu Platformas darbību (mērķis ≥ 99% laika), taču negarantē nepārtrauktu darbību bez kļūdām.  
9.2. Klients atbild par augšupielādēto datu pareizību, klasifikācijas galīgo apstiprināšanu un biznesa lēmumu sekām. Pakalpojuma sniedzējs neatbild par netiešiem zaudējumiem vai negūtu peļņu.  
9.3. Pakalpojuma sniedzēja kopējā finansiālā atbildība nepārsniedz Klienta faktiski samaksāto abonementa maksu par pēdējiem trim mēnešiem pirms notikuma (bet ne mazāk kā viena mēneša abonementa maksu bez PVN). Šie ierobežojumi neattiecas uz zaudējumiem, kas radušies Pakalpojuma sniedzēja ļauna nolūka vai rupjas neuzmanības rezultātā.

#### 10. Konfidencialitāte, strīdu risināšana un grozījumi
10.1. Konfidencialitātes saistības saglabājas spēkā arī pēc abonementa izbeigšanas.  
10.2. Piemērojami **Latvijas Republikas normatīvie akti**; strīdi risināmi pārrunu ceļā vai Latvijas Republikas tiesā pēc Pakalpojuma sniedzēja juridiskās adreses.  
10.3. Par būtiskiem Noteikumu grozījumiem Pakalpojuma sniedzējs informē Klientu pa e-pastu vismaz 30 dienas iepriekš; nepiekrišanas gadījumā Klients var pārtraukt līgumu bez papildu maksas.
            """
        )
    with t_priv:
        st.markdown(f"### Privātuma politika (VDAR)\n\nDatu pārzinis: **{prov['company']}** (`{prov['email']}`). Dati tiek šifrēti (TLS/HTTPS) un glabāti izolētos profilos (*Supabase*, *Stripe*, *Anthropic Claude API* bez datu izmantošanas modeļu apmācībai). Dati pēc abonementa beigām glabājas līdz 6 mēnešiem; Klientam ir tiesības pieprasīt datu eksportu vai dzēšanu 14 dienu laikā un tiesības vērsties Datu valsts inspekcijā (`pasts@dvi.gov.lv`).")
    with t_disc:
        st.markdown("### Atbildības ierobežojums\n\nTHRUVIA rezultāti, grafiki, simulācijas un MI secinājumi ir paredzēti vienīgi iekšējai informatīvai analīzei un vadības lēmumu modelēšanai. Sistēma nesniedz licencētas finanšu, investīciju vai nodokļu konsultācijas.")


def render_app_footer_disclaimer() -> None:
    st.markdown(
        f'<div style="margin-top:32px; padding-top:10px; border-top:1px solid rgba(148,163,184,0.22); font-size:11px; opacity:0.72; text-align:center; line-height:1.45;">'
        f'{LEGAL_DISCLAIMER_SHORT} &nbsp;|&nbsp; © {datetime.now().year} THRUVIA ({LEGAL_PROVIDER_DETAILS["company"]}) &nbsp;|&nbsp; <b>Versija: {APP_VERSION}</b></div>',
        unsafe_allow_html=True,
    )


def _safe_line_stats(vals) -> tuple[float, float]:
    if vals is None:
        return 0.0, 0.0
    try:
        arr = np.asarray(list(vals.values()) if isinstance(vals, dict) else (vals.values if hasattr(vals, "values") else vals), dtype=float).flatten()
        nums = [float(x) for x in arr if not np.isnan(x)]
        return (nums[0], sum(nums)) if nums else (0.0, 0.0)
    except Exception:
        return 0.0, 0.0


MONTH_NAMES_LV = {1: "Janvāris", 2: "Februāris", 3: "Marts", 4: "Aprīlis", 5: "Maijs", 6: "Jūnijs", 7: "Jūlijs", 8: "Augusts", 9: "Septembris", 10: "Oktobris", 11: "Novembris", 12: "Decembris"}
LV_MONTH_PARSE = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "mai": 5, "may": 5, "jūn": 6, "jun": 6, "jūl": 7, "jul": 7, "aug": 8, "sep": 9, "okt": 10, "oct": 10, "nov": 11, "dec": 12}


def parse_period_month_year(col_name: str) -> tuple[int | None, int | None]:
    s = str(col_name or "").strip().lower()
    if any(w in s for w in ("ytd", "avg", "kopā", "izmaiņa", "total")):
        return None, None
    m1 = re.search(r"(?<!\d)(0?[1-9]|1[0-2])[\./\-](20\d{2})(?!\d)", s)
    if m1:
        return int(m1.group(1)), int(m1.group(2))
    m2 = re.search(r"(?<!\d)(20\d{2})[\./\-](0?[1-9]|1[0-2])(?!\d)", s)
    if m2:
        return int(m2.group(2)), int(m2.group(1))
    yr_m = re.search(r"(20\d{2})", s)
    yr = int(yr_m.group(1)) if yr_m else None
    for k, m_num in LV_MONTH_PARSE.items():
        if k in s:
            return m_num, yr
    return None, None


def strip_excluded_rows(res):
    drop_rows = [r for r in res.amounts.index if res.row_kinds.get(r) in ("EXCL", "EXCLUDED", "INV", "INV_CHILD") or r in (EXCLUDED_LABEL, INVESTMENT_LABEL) or str(r).lower().startswith(("izslēgt", "neiekļaut", "investīcijas (i"))]
    if drop_rows:
        res.amounts = res.amounts.drop(index=drop_rows, errors="ignore")
        res.main = res.main.drop(index=drop_rows, errors="ignore")
        for dr in drop_rows:
            res.row_kinds.pop(dr, None)
    return res


def apply_custom_row_order_to_result(res):
    if res is None or res.amounts is None or res.amounts.empty:
        return res
    custom_ord: dict[str, list[str]] = st.session_state.get("custom_row_order", {})
    idx_list, rk = list(res.amounts.index), res.row_kinds
    s_ch = [r for r in idx_list if rk.get(r) == "S_CHILD"]
    tvc_ch = [r for r in idx_list if rk.get(r) == "TVC_CHILD"]
    oe_ch = [r for r in idx_list if rk.get(r) == "OE_CHILD"]

    def _sort_sub(curr: list[str], pref: list[str], pin_wages_top: bool = False) -> list[str]:
        if pin_wages_top:
            wages = sorted([x for x in curr if is_wage_row_label(x)], key=lambda w: 0 if ("admin" in w.lower() or "atbalst" in w.lower()) else 1)
            nw = [x for x in curr if x not in wages]
            return wages + ([x for x in pref if x in nw] + [x for x in nw if x not in pref] if pref else nw)
        return ([x for x in pref if x in curr] + [x for x in curr if x not in pref]) if pref else curr

    new_idx = [r for r in (["S"] + _sort_sub(s_ch, custom_ord.get("S", [])) + ["TVC"] + _sort_sub(tvc_ch, custom_ord.get("TVC", [])) + ["T", "OE"] + _sort_sub(oe_ch, custom_ord.get("OE", []), True) + ["NP"]) if r in res.amounts.index]
    res.amounts, res.main = res.amounts.loc[new_idx], res.main.loc[new_idx]
    return res


def reorder_table_subgroups(res, main_code: str = "OE", mode: str = "desc", explicit_order: list[str] | None = None, keep_other_last: bool = True) -> list[str]:
    if res is None or res.amounts is None:
        return []
    mc = main_code.upper() if main_code.upper() in ("S", "TVC", "OE") else "OE"
    children = [r for r in res.amounts.index if res.row_kinds.get(r) == f"{mc}_CHILD"]
    if not children:
        return []
    wages = sorted([c for c in children if mc == "OE" and is_wage_row_label(c)], key=lambda w: 0 if ("admin" in w.lower() or "atbalst" in w.lower()) else 1)
    rem_children = [c for c in children if c not in wages]
    month_cols = [c for c in res.amounts.columns if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ"))] or list(res.amounts.columns)
    if mode == "custom" and explicit_order:
        matched = []
        for req in explicit_order:
            for ch in rem_children:
                if ch not in matched and (ch.lower() == req.strip().lower() or req.strip().lower() in ch.lower()):
                    matched.append(ch)
        sorted_ch = wages + matched + [c for c in rem_children if c not in matched]
    else:
        totals_map = {ch: float(res.amounts.loc[ch, month_cols].sum()) for ch in rem_children}
        rev = mode != "asc"
        if keep_other_last:
            reg = sorted([c for c in rem_children if not c.lower().startswith(("citi ", "pārēj"))], key=lambda x: totals_map.get(x, 0.0), reverse=rev)
            oth = sorted([c for c in rem_children if c not in reg], key=lambda x: totals_map.get(x, 0.0), reverse=rev)
            sorted_ch = wages + reg + oth
        else:
            sorted_ch = wages + sorted(rem_children, key=lambda x: totals_map.get(x, 0.0), reverse=rev)
    st.session_state.setdefault("custom_row_order", {})[mc] = sorted_ch
    apply_custom_row_order_to_result(res)
    st.session_state["has_unsaved_changes"] = True
    return sorted_ch


def save_report_as_new_or_update(profile_store: SupabaseProfileStore, res_to_save, new_report_name: str, acc_details: list[dict] | None = None) -> tuple[bool, int | None]:
    if st.session_state.get("is_demo_mode", False):
        return False, None
    rep_meta = st.session_state.get("loaded_report_meta") or {}
    packed_c = pack_commentary_with_account_details(st.session_state.get("commentary", ""), acc_details if acc_details is not None else st.session_state.get("loaded_account_details"))
    ok_r, rep_id = profile_store.save_report(report_name=new_report_name.strip() or rep_meta.get("report_name", "Atskaite"), file_name=rep_meta.get("file_name", "PZA.xlsx"), res_obj=res_to_save, commentary=packed_c)
    if ok_r and rep_id:
        st.session_state["current_report_id"] = rep_id
        st.session_state["loaded_report_meta"] = {"id": rep_id, "report_name": new_report_name.strip(), "file_name": rep_meta.get("file_name", "PZA.xlsx")}
        st.session_state["has_unsaved_changes"] = False
    return ok_r, rep_id


def rename_subgroup_everywhere(old_name: str, new_name: str, profile_store: SupabaseProfileStore) -> tuple[bool, str]:
    old_clean, new_clean = str(old_name or "").strip(), str(new_name or "").strip()
    if not old_clean or not new_clean:
        return False, "Norādiet gan veco, gan jauno apakšgrupas nosaukumu."
    target_key = LABEL_TO_KEY.get(old_clean) or next((k for k, lbl in SUBGROUP_LABELS.items() if lbl.lower() == old_clean.lower() or old_clean.lower() in lbl.lower()), None)
    if target_key:
        old_clean = SUBGROUP_LABELS.get(target_key, old_clean)
        mc = get_main_code(target_key)
        register_custom_subgroup(target_key, new_clean, mc)
        st.session_state.setdefault("custom_subgroups", {})[target_key] = (new_clean, mc)
    res = st.session_state.get("result")
    if res is not None and old_clean in res.amounts.index:
        res.amounts = res.amounts.rename(index={old_clean: new_clean})
        res.main = res.main.rename(index={old_clean: new_clean})
        if old_clean in res.row_kinds:
            res.row_kinds[new_clean] = res.row_kinds.pop(old_clean)
    for mc_k, ord_list in st.session_state.get("custom_row_order", {}).items():
        st.session_state["custom_row_order"][mc_k] = [new_clean if x == old_clean else x for x in ord_list]
    ws_cfg = st.session_state.get("ws_cfg")
    if isinstance(ws_cfg, dict) and old_clean in ws_cfg.get("valves", {}):
        ws_cfg["valves"][new_clean] = ws_cfg["valves"].pop(old_clean)
    append_audit_event(profile_store, "Kontu struktūra", "Apakšgrupas pārdēvēšana", old_clean, new_clean)
    st.session_state["has_unsaved_changes"] = True
    return True, f"Apakšgrupa **'{old_clean}'** pārdēvēta par **'{new_clean}'**."


def merge_subgroups_everywhere(source_sub_label: str, target_sub_label: str, profile_store: SupabaseProfileStore) -> tuple[bool, str]:
    src_lbl, tgt_lbl = str(source_sub_label or "").strip(), str(target_sub_label or "").strip()
    if not src_lbl or not tgt_lbl or src_lbl.lower() == tgt_lbl.lower():
        return False, "Izvēlieties divas dažādas apakšgrupas."
    src_key = LABEL_TO_KEY.get(src_lbl) or next((k for k, v in SUBGROUP_LABELS.items() if src_lbl.lower() in v.lower()), None)
    tgt_key = LABEL_TO_KEY.get(tgt_lbl) or next((k for k, v in SUBGROUP_LABELS.items() if tgt_lbl.lower() in v.lower()), None)
    if not tgt_key:
        return False, f"Mērķa apakšgrupa '{tgt_lbl}' netika atrasta."
    S_loc, moved_cnt = st.session_state, 0
    if "cls_df" in S_loc and S_loc.cls_df is not None and not S_loc.cls_df.empty and src_key:
        mask = S_loc.cls_df["Grupa"] == src_key
        moved_cnt = int(mask.sum())
        S_loc.cls_df.loc[mask, "Grupa"], S_loc.cls_df.loc[mask, "Ieņēmums"] = tgt_key, tgt_key.startswith("S_")
        S_loc.cls_df = sort_cls_df(S_loc.cls_df)
        if "analysis" in S_loc and S_loc.analysis is not None:
            an, stc = S_loc.analysis, S_loc.structure
            mapping_upd = {r_u["id"]: {"group": normalize_group_key(r_u["Grupa"]), "is_income": bool(str(r_u["Grupa"]).startswith("S_"))} for _, r_u in S_loc.cls_df.iterrows()}
            pos = next((l.pos for l in an.ex.lines if l.row == stc.result_row), None)
            S_loc.result = compute_toc_with_dynamic_subgroups(an.leaves, mapping_upd, an.ex.period_cols, an.ex.lines[pos].vals if pos is not None else None)
            S_loc.loaded_account_details = build_account_details_snapshot(an.leaves, S_loc.cls_df, an.ex.period_cols)
            if not S_loc.get("is_demo_mode", False):
                profile_store.save(an.leaves, mapping_upd)
    elif S_loc.get("loaded_account_details") and src_key:
        snap_list = S_loc.get("loaded_account_details") or []
        for it in snap_list:
            if normalize_group_key(it.get("group", "")) == src_key:
                it["group"] = tgt_key
                moved_cnt += 1
        S_loc.loaded_account_details = snap_list
        if S_loc.get("result") is not None:
            S_loc.result = rebuild_report_from_account_snapshot(S_loc.result, snap_list)
    if src_key and not S_loc.get("is_demo_mode", False):
        db_upd = [{"id": int(m["id"]), "toc_group": tgt_key} for m in profile_store.list_saved_mappings() if normalize_group_key(m.get("toc_group", "")) == src_key]
        if db_upd:
            profile_store.update_saved_mappings_direct(db_upd)
            moved_cnt = moved_cnt or len(db_upd)
    append_audit_event(profile_store, "Kontu struktūra", "Apakšgrupu apvienošana", src_lbl, tgt_lbl, fmt_acc_count_lv(moved_cnt))
    S_loc["has_unsaved_changes"] = True
    return True, f"Apakšgrupa **'{src_lbl}'** ({fmt_acc_count_lv(moved_cnt)}) pievienota pie **'{tgt_lbl}'**."


def move_specific_accounts_to_subgroup(account_names_or_ids: list[str], target_sub_label: str, main_code: str, profile_store: SupabaseProfileStore) -> tuple[bool, str]:
    clean_target = str(target_sub_label or "").strip()
    if not clean_target:
        return False, "Norādiet mērķa apakšgrupas nosaukumu."
    mc = str(main_code or "OE").upper()
    mc = mc if mc in ("S", "TVC", "OE", "INV", "EXCL") else "OE"
    if clean_target in LABEL_TO_KEY:
        target_g_key = LABEL_TO_KEY[clean_target]
    else:
        target_g_key = f"{mc}_CUSTOM_{hashlib.md5(clean_target.encode()).hexdigest()[:6].upper()}"
        st.session_state.setdefault("custom_subgroups", {})[target_g_key] = (clean_target, mc)
        register_custom_subgroup(target_g_key, clean_target, mc)
    if not account_names_or_ids:
        append_audit_event(profile_store, "Kontu struktūra", "Jauna apakšgrupa", "—", f"[{mc}] {clean_target}")
        return True, f"Izveidota jauna apakšgrupa **'{clean_target}'**."

    S_loc, targets_low, moved_cnt = st.session_state, {str(x).strip().lower() for x in account_names_or_ids if str(x).strip()}, 0
    if "cls_df" in S_loc and S_loc.cls_df is not None and not S_loc.cls_df.empty:
        mask = S_loc.cls_df["id"].astype(str).str.lower().isin(targets_low) | S_loc.cls_df["Konts"].astype(str).str.lower().isin(targets_low) | S_loc.cls_df["Displeja_konts"].astype(str).str.lower().isin(targets_low)
        if mask.any():
            if S_loc.get("is_admin", False):
                for _, mr in S_loc.cls_df[mask].iterrows():
                    record_admin_learning_rule(profile_store, "classification", mr["Konts"], mr.get("Sadaļa", ""), mr["Grupa"], target_g_key)
            S_loc.cls_df.loc[mask, "Grupa"], S_loc.cls_df.loc[mask, "Ieņēmums"] = target_g_key, target_g_key.startswith("S_")
            moved_cnt += int(mask.sum())
        S_loc.cls_df = sort_cls_df(S_loc.cls_df)
        if "analysis" in S_loc and S_loc.analysis is not None:
            an, stc = S_loc.analysis, S_loc.structure
            mapping_upd = {r_u["id"]: {"group": normalize_group_key(r_u["Grupa"]), "is_income": bool(str(r_u["Grupa"]).startswith("S_"))} for _, r_u in S_loc.cls_df.iterrows()}
            pos = next((l.pos for l in an.ex.lines if l.row == stc.result_row), None)
            S_loc.result = compute_toc_with_dynamic_subgroups(an.leaves, mapping_upd, an.ex.period_cols, an.ex.lines[pos].vals if pos is not None else None)
            S_loc.loaded_account_details = build_account_details_snapshot(an.leaves, S_loc.cls_df, an.ex.period_cols)
            if not S_loc.get("is_demo_mode", False):
                profile_store.save(an.leaves, mapping_upd)
    elif S_loc.get("loaded_account_details"):
        snap_list = S_loc.get("loaded_account_details") or []
        for it in snap_list:
            if any(str(it.get(k, "")).strip().lower() in targets_low for k in ("id", "label", "display_label")):
                if S_loc.get("is_admin", False):
                    record_admin_learning_rule(profile_store, "classification", it.get("label", ""), it.get("path", ""), it.get("group", ""), target_g_key)
                it["group"] = target_g_key
                moved_cnt += 1
        S_loc.loaded_account_details = snap_list
        if S_loc.get("result") is not None:
            S_loc.result = rebuild_report_from_account_snapshot(S_loc.result, snap_list)
    if not S_loc.get("is_demo_mode", False):
        db_updates = [{"id": int(m_row["id"]), "toc_group": target_g_key} for m_row in profile_store.list_saved_mappings() if str(m_row.get("account_label", "")).strip().lower() in targets_low or str(m_row.get("id", "")).strip().lower() in targets_low]
        if db_updates:
            profile_store.update_saved_mappings_direct(db_updates)
            moved_cnt = moved_cnt or len(db_updates)
    append_audit_event(profile_store, "Kontu struktūra", f"Kontu pārvietošana ({', '.join(account_names_or_ids[:2])})", "Iepriekšējā", clean_target)
    S_loc["has_unsaved_changes"] = True
    return True, f"Pārvietoti **{fmt_acc_count_lv(moved_cnt)}** uz apakšgrupu **'{clean_target}'**."


def compute_toc_with_dynamic_subgroups(leaves, mapping: dict[str, dict], period_cols: list[dict], reported=None):
    engine_mapping = {k_m: ({"group": "EXCLUDED", "is_income": False} if get_main_code(normalize_group_key(v_m.get("group", "OE_OTHER"))) == "INV" else {"group": normalize_group_key(v_m.get("group", "OE_OTHER")), "is_income": bool(v_m.get("is_income", False))}) for k_m, v_m in mapping.items()}
    res = strip_excluded_rows(compute_toc(leaves, engine_mapping, period_cols, reported))
    month_labels = [p["label"] for p in period_cols if p.get("kind") == "month"]
    all_cols = list(res.amounts.columns)
    missing_groups = [g for g in {m["group"] for m in mapping.values() if m.get("group") and get_main_code(m["group"]) not in ("EXCL", "INV")} if GROUPS.get(g, ("", ""))[0] not in res.amounts.index]
    if not missing_groups:
        return apply_custom_row_order_to_result(res)
    amounts, row_kinds = res.amounts.copy(), dict(res.row_kinds)
    for g_key in missing_groups:
        lbl, m_code = GROUPS.get(g_key, (g_key, "OE"))
        if m_code in ("EXCL", "INV"):
            continue
        g_leaves = [lf for lf in leaves if mapping.get(lf.id, {}).get("group") == g_key]
        if not g_leaves:
            continue
        row_series = pd.Series(0.0, index=all_cols)
        for j, p in enumerate(period_cols):
            if p["label"] in row_series.index:
                row_series[p["label"]] = sum((float(lf.vals[j]) if m_code == "S" else abs(float(lf.vals[j]))) for lf in g_leaves if j < len(lf.vals))
        for c in all_cols:
            if "YTD" in c.upper() and "AVG" not in c.upper() and month_labels:
                row_series[c] = row_series[month_labels].sum()
            elif "AVG" in c.upper() and month_labels:
                row_series[c] = row_series[month_labels].mean()
        amounts.loc[lbl], row_kinds[lbl] = row_series, f"{m_code}_CHILD"

    s_ch = [r for r in amounts.index if row_kinds.get(r) == "S_CHILD"]
    tvc_ch = [r for r in amounts.index if row_kinds.get(r) == "TVC_CHILD"]
    oe_ch = [r for r in amounts.index if row_kinds.get(r) == "OE_CHILD"]
    if s_ch:
        amounts.loc["S"] = amounts.loc[s_ch].sum(axis=0)
    if tvc_ch:
        amounts.loc["TVC"] = amounts.loc[tvc_ch].sum(axis=0)
    amounts.loc["T"] = amounts.loc["S"] - amounts.loc["TVC"]
    if oe_ch:
        amounts.loc["OE"] = amounts.loc[oe_ch].sum(axis=0)
    amounts.loc["NP"] = amounts.loc["T"] - amounts.loc["OE"]
    amounts = amounts.loc[[r for r in (["S"] + s_ch + ["TVC"] + tvc_ch + ["T", "OE"] + oe_ch + ["NP"]) if r in amounts.index]]
    main_dict = {k: v for c in amounts.columns for k, v in ((c, amounts[c]), (f"%|{c}", np.where(amounts.loc["S", c] != 0, amounts[c] / amounts.loc["S", c], np.nan)))}
    res.amounts, res.main, res.row_kinds = amounts, pd.DataFrame(main_dict, index=amounts.index), row_kinds
    return apply_custom_row_order_to_result(strip_excluded_rows(res))


def _calc_kpi_for_series(col_s: pd.Series) -> dict[str, float]:
    S_, T_, OE_ = col_s.get("S", 0.0), col_s.get("T", 0.0), col_s.get("OE", 0.0)
    aw = col_s.get(GROUPS["OE_ADMIN_WAGES"][0], 0.0) or col_s.get(DEMO_SUBGROUPS["DEMO_OE_ADM_W"][0], 0.0)
    ww = col_s.get(GROUPS["OE_WORKER_WAGES"][0], 0.0) or col_s.get(DEMO_SUBGROUPS["DEMO_OE_WRK_W"][0], 0.0)
    div = lambda a, b: a / b if b else np.nan
    return {"PR = T/OE": div(T_, OE_), "T% = T/S": div(T_, S_), "Eiro Sales / Eiro algas kopā": div(S_, aw + ww), "Eiro Sales / Eiro atbalsta personāla algas": div(S_, aw), "Eiro Sales / Eiro vērtību radošā personāla algas": div(S_, ww)}


def filter_result_by_months(res, selected_months: list[str], all_months: list[str], summary_source_months: list[str] | None = None, summary_label_prefix: str | None = None):
    if not selected_months:
        return res
    sub_amounts = res.amounts[selected_months].copy().astype(float)
    sum_months = summary_source_months if summary_source_months else selected_months
    sum_df = res.amounts[sum_months].copy().astype(float)
    if summary_label_prefix is not None:
        yr_prefix = f"{summary_label_prefix} " if summary_label_prefix else ""
    else:
        years_found = list(dict.fromkeys(yr for m in sum_months for _, yr in [parse_period_month_year(m)] if yr))
        yr_prefix = f"{years_found[-1]} " if len(years_found) == 1 else "Perioda "
    sub_amounts[f"{yr_prefix}KOPĀ".strip()] = sum_df.sum(axis=1)
    sub_amounts[f"{yr_prefix}AVG".strip()] = sum_df.mean(axis=1)
    sub_main_dict = {k: v for c in sub_amounts.columns for k, v in ((c, sub_amounts[c]), (f"%|{c}", np.where((sub_amounts.loc["S", c] if "S" in sub_amounts.index else 0.0) != 0, sub_amounts[c] / (sub_amounts.loc["S", c] if "S" in sub_amounts.index else 1.0), np.nan)))}
    return LoadedReportResult(amounts=sub_amounts, main=pd.DataFrame(sub_main_dict, index=sub_amounts.index), kpi=pd.DataFrame({c: _calc_kpi_for_series(sub_amounts[c]) for c in sub_amounts.columns}), row_kinds=dict(res.row_kinds), reconciliation=getattr(res, "reconciliation", pd.DataFrame()), by_group=getattr(res, "by_group", {}))


def aggregate_result_by_years(res, selected_months: list[str]):
    by_yr: dict[str, list[str]] = {}
    for m_col in selected_months:
        _, yr = parse_period_month_year(m_col)
        by_yr.setdefault(f"{yr}. gads" if yr else "Periods", []).append(m_col)
    agg_amounts = pd.DataFrame({(f"{yr_lbl} ({len(m_list)}m)" if len(m_list) < 12 else yr_lbl): res.amounts[m_list].astype(float).sum(axis=1) for yr_lbl, m_list in by_yr.items()}, index=res.amounts.index)
    full_sel_df = res.amounts[selected_months].astype(float)
    agg_amounts["Visi KOPĀ"], agg_amounts["AVG / mēn."] = full_sel_df.sum(axis=1), full_sel_df.mean(axis=1)
    agg_main_dict = {k: v for c in agg_amounts.columns for k, v in ((c, agg_amounts[c]), (f"%|{c}", np.where((agg_amounts.loc["S", c] if "S" in agg_amounts.index else 0.0) != 0, agg_amounts[c] / (agg_amounts.loc["S", c] if "S" in agg_amounts.index else 1.0), np.nan)))}
    return LoadedReportResult(amounts=agg_amounts, main=pd.DataFrame(agg_main_dict, index=agg_amounts.index), kpi=pd.DataFrame({c: _calc_kpi_for_series(agg_amounts[c]) for c in agg_amounts.columns}), row_kinds=dict(res.row_kinds), reconciliation=getattr(res, "reconciliation", pd.DataFrame()), by_group=getattr(res, "by_group", {}))


def compute_cumulative_toc_df(amounts_df: pd.DataFrame, fy_start_month: int = 1) -> tuple[pd.DataFrame, list[str], set[str]]:
    target_rows = [r for r in ["S", "TVC", "T", "OE", "NP"] if r in amounts_df.index]
    period_cols = [c for c in amounts_df.columns if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ", "IZMAIŅA", "TOTAL"))] or list(amounts_df.columns)
    cum_data, running, fy_boundary_cols = {}, pd.Series(0.0, index=target_rows), set()
    for idx, col in enumerate(period_cols):
        m_num, _ = parse_period_month_year(str(col))
        if idx == 0 or (m_num is not None and m_num == fy_start_month):
            running = amounts_df.loc[target_rows, col].fillna(0.0).astype(float).copy()
            if m_num == fy_start_month:
                fy_boundary_cols.add(col)
        else:
            running = running + amounts_df.loc[target_rows, col].fillna(0.0).astype(float)
        cum_data[col] = running.copy()
    cum_df = pd.DataFrame(cum_data, index=target_rows)
    cum_table_df = cum_df.loc[[r for r in ["S", "TVC", "T", "NP"] if r in cum_df.index]].copy()
    cum_table_df.index = [{"S": "S (uzkrājošais)", "TVC": "TVC (uzkrājošais)", "T": "T (uzkrājošais)", "NP": "NP (uzkrājošais)"}.get(r, r) for r in cum_table_df.index]
    return cum_table_df, period_cols, fy_boundary_cols


def _compute_linear_trend(y_vals: list[float]) -> list[float]:
    if len(y_vals) < 2:
        return y_vals
    x = np.arange(len(y_vals), dtype=float)
    y = np.array([0.0 if pd.isna(v) else float(v) for v in y_vals], dtype=float)
    slope, intercept = np.polyfit(x, y, 1)
    return list(slope * x + intercept)


# === BEIDZAS 1/3 DAĻA (zem šīs rindas līmēsi 2/3 daļu) ===
# === SĀKAS 2/3 DAĻA ===

def inject_sync_table_scroll_js() -> None:
    """
    1) Globāla event-delegation loģika Ventiļu rīkpadomiem (`data-vtip`).
    2) Sinhronizē horizontālo ritināšanu visām `.toc-sync-scroll` tabulām.
    3) Noņem macOS/pārlūka dubulto `title="streamlitApp"` rīkpadomu.
    """
    components.html(
        r"""
        <script>
        (function() {
            const win = window.parent;
            const doc = win.document;
            const NL = String.fromCharCode(10);

            function stripNativeStreamlitTooltip() {
                try {
                    if (win && win.frameElement && win.frameElement.hasAttribute('title')) {
                        win.frameElement.removeAttribute('title');
                    }
                } catch (e) {}
                try {
                    window.top.document.querySelectorAll('iframe[title="streamlitApp"], iframe[title*="streamlit"]').forEach(function(fr) {
                        fr.removeAttribute('title');
                    });
                } catch (e) {}
                try {
                    doc.querySelectorAll('iframe[title]').forEach(function(fr) { fr.removeAttribute('title'); });
                } catch (e) {}
            }

            function bindSyncScroll() {
                const wraps = Array.from(doc.querySelectorAll('.toc-table-wrap.toc-sync-scroll'));
                if (wraps.length < 2) return;
                wraps.forEach(function(el) {
                    if (el.dataset.tocSyncBound === '1') return;
                    el.dataset.tocSyncBound = '1';
                    el.addEventListener('scroll', function() {
                        if (win.__tocSyncLock) return;
                        win.__tocSyncLock = true;
                        const x = el.scrollLeft;
                        doc.querySelectorAll('.toc-table-wrap.toc-sync-scroll').forEach(function(other) {
                            if (other !== el && Math.abs(other.scrollLeft - x) > 0.5) {
                                other.scrollLeft = x;
                            }
                        });
                        win.requestAnimationFrame(function() { win.__tocSyncLock = false; });
                    }, { passive: true });
                });
            }

            function ensureTooltipElement() {
                let tip = doc.getElementById('thruvia-valve-float-tip');
                if (!tip) {
                    tip = doc.createElement('div');
                    tip.id = 'thruvia-valve-float-tip';
                    tip.style.cssText = [
                        'position:fixed', 'z-index:999999', 'pointer-events:none', 'display:none',
                        'background:#0F172A', 'color:#F8FAFC', 'border:1px solid #475569',
                        'border-radius:8px', 'padding:8px 12px', 'font-size:12.5px', 'line-height:1.55',
                        'font-family:Inter,Segoe UI,sans-serif', 'box-shadow:0 12px 28px rgba(0,0,0,0.36)',
                        'max-width:270px', 'white-space:pre-line'
                    ].join(';');
                    doc.body.appendChild(tip);
                }
                return tip;
            }

            function positionTip(tip, ev) {
                const pad = 14;
                let left = ev.clientX + pad;
                let top = ev.clientY + pad;
                const rect = tip.getBoundingClientRect();
                if (left + rect.width > win.innerWidth - 10) left = ev.clientX - rect.width - pad;
                if (top + rect.height > win.innerHeight - 10) top = ev.clientY - rect.height - pad;
                tip.style.left = Math.max(8, left) + 'px';
                tip.style.top = Math.max(8, top) + 'px';
            }

            if (!win.__thruviaVtipDelegated) {
                win.__thruviaVtipDelegated = true;
                doc.addEventListener('mouseover', function(ev) {
                    const cell = ev.target && ev.target.closest ? ev.target.closest('[data-vtip]') : null;
                    const tip = ensureTooltipElement();
                    if (!cell) return;
                    if (cell.hasAttribute('title')) cell.removeAttribute('title');
                    const raw = cell.getAttribute('data-vtip') || '';
                    if (!raw) return;
                    tip.textContent = raw.split(' || ').join(NL);
                    tip.style.display = 'block';
                    positionTip(tip, ev);
                }, true);

                doc.addEventListener('mousemove', function(ev) {
                    const cell = ev.target && ev.target.closest ? ev.target.closest('[data-vtip]') : null;
                    const tip = doc.getElementById('thruvia-valve-float-tip');
                    if (!tip) return;
                    if (cell) {
                        const raw = cell.getAttribute('data-vtip') || '';
                        if (raw) {
                            const formatted = raw.split(' || ').join(NL);
                            if (tip.textContent !== formatted) tip.textContent = formatted;
                            tip.style.display = 'block';
                            positionTip(tip, ev);
                        }
                    } else if (tip.style.display !== 'none') {
                        tip.style.display = 'none';
                    }
                }, true);

                doc.addEventListener('scroll', function() {
                    const tip = doc.getElementById('thruvia-valve-float-tip');
                    if (tip) tip.style.display = 'none';
                }, true);

                try {
                    new MutationObserver(function() {
                        bindSyncScroll();
                        stripNativeStreamlitTooltip();
                    }).observe(doc.body, { childList: true, subtree: true });
                } catch (e) {}
            }

            function initAll() {
                ensureTooltipElement();
                stripNativeStreamlitTooltip();
                bindSyncScroll();
            }
            initAll();
            setTimeout(initAll, 120);
            setTimeout(initAll, 500);
        })();
        </script>
        """,
        height=0,
    )


def render_overview_charts(amounts_df: pd.DataFrame, kpi_df: pd.DataFrame, fy_start_month: int = 1, period_span: str = "") -> None:
    period_cols = [c for c in amounts_df.columns if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ", "IZMAIŅA", "TOTAL"))]
    if not period_cols:
        return

    p_label_txt = period_span or fmt_period_span(period_cols)
    st.subheader(f"Finanšu un produktivitātes dinamika — {p_label_txt}")

    _, ch_wrap_c, _ = st.columns([0.5, 4.0, 0.5])
    with ch_wrap_c:
        with st.container(border=True):
            ch_top1, ch_top2 = st.columns([2.1, 1.1], vertical_alignment="center")
            ch_top1.markdown(f"##### Galveno rādītāju dinamika ({p_label_txt})")
            chart_mode = ch_top2.radio("Grafika skats", options=["Ikmēneša rādītāji", "Uzkrājošie rādītāji"], horizontal=True, label_visibility="collapsed", key="toc_chart_mode_radio")

            series_order = ["S", "TVC", "T", "Uzturēšanas izmaksas (OE)", "NP"]
            color_scale = alt.Scale(domain=series_order, range=["#EAB308", "#C55A11", "#00B0F0", "#F4B183", "#70AD47"])
            raw_rows = [r for r in ["S", "TVC", "T", "OE", "NP"] if r in amounts_df.index]

            if chart_mode == "Ikmēneša rādītāji":
                plot_df = amounts_df.loc[raw_rows, period_cols].copy().astype(float)
            else:
                plot_df = pd.DataFrame(index=raw_rows, columns=period_cols, dtype=float)
                running = pd.Series(0.0, index=raw_rows)
                for idx, col in enumerate(period_cols):
                    m_num, _ = parse_period_month_year(str(col))
                    running = amounts_df.loc[raw_rows, col].fillna(0.0).astype(float).copy() if (idx == 0 or (m_num is not None and m_num == fy_start_month)) else (running + amounts_df.loc[raw_rows, col].fillna(0.0).astype(float))
                    plot_df[col] = running

            plot_df.index = ["Uzturēšanas izmaksas (OE)" if r == "OE" else r for r in plot_df.index]
            long_df = pd.DataFrame([{"Periods": str(p_col), "Secība": idx_p, "Rādītājs": r_name, "Summa (€)": round(float(plot_df.loc[r_name, p_col]), 0)} for r_name in plot_df.index for idx_p, p_col in enumerate(period_cols)])

            y_min, y_max = (float(long_df["Summa (€)"].min()), float(long_df["Summa (€)"].max())) if not long_df.empty else (0.0, 1000.0)
            pad = max((y_max - y_min) * 0.04, 500.0)
            x_angle = -35 if len(period_cols) > 14 else 0

            base = alt.Chart(long_df).encode(
                x=alt.X("Periods:N", sort=period_cols, title=None, axis=alt.Axis(labelAngle=x_angle, labelFontWeight="bold", labelFontSize=11), scale=alt.Scale(padding=0.15)),
                y=alt.Y("Summa (€):Q", title="Summa (€)", scale=alt.Scale(domain=[y_min - pad, y_max + pad], zero=False, nice=True), axis=alt.Axis(format=",.0f", tickCount=14, grid=True)),
                color=alt.Color("Rādītājs:N", scale=color_scale, legend=alt.Legend(title=None, orient="top", labelFontSize=12)),
                tooltip=[alt.Tooltip("Periods:N", title="Periods"), alt.Tooltip("Rādītājs:N", title="Rādītājs"), alt.Tooltip("Summa (€):Q", title="Summa (€)", format=",.0f")],
            )
            zero_rule = alt.Chart(pd.DataFrame({"y": [0]})).mark_rule(strokeDash=[4, 4], color="#64748B", strokeWidth=1.5).encode(y="y:Q")
            st.altair_chart((zero_rule + base.mark_line(strokeWidth=3.4) + base.mark_circle(size=90)).properties(height=540).interactive(), use_container_width=True)

    kpi_m_cols = [c for c in period_cols if c in kpi_df.columns]
    if not kpi_m_cols:
        return

    kpi_angle = -35 if len(kpi_m_cols) > 12 else 0
    g_col1, g_col2 = st.columns(2)
    with g_col1:
        with st.container(border=True):
            st.markdown(f"##### Produktivitāte (`PR = T/OE` un `T% = T/S`) · {p_label_txt}")
            pr_vals = [float(kpi_df.loc["PR = T/OE", c]) if "PR = T/OE" in kpi_df.index and not pd.isna(kpi_df.loc["PR = T/OE", c]) else 0.0 for c in kpi_m_cols]
            tp_vals = [float(kpi_df.loc["T% = T/S", c]) if "T% = T/S" in kpi_df.index and not pd.isna(kpi_df.loc["T% = T/S", c]) else 0.0 for c in kpi_m_cols]
            pr_trend, tp_trend = _compute_linear_trend(pr_vals), _compute_linear_trend(tp_vals)
            prod_rows = []
            for idx_m, m_lbl in enumerate(kpi_m_cols):
                prod_rows.extend([
                    {"Periods": m_lbl, "Rādītājs": "PR = T/OE", "Vērtība": round(pr_vals[idx_m], 2), "Tips": "Fakts"},
                    {"Periods": m_lbl, "Rādītājs": "T% = T/S", "Vērtība": round(tp_vals[idx_m], 2), "Tips": "Fakts"},
                    {"Periods": m_lbl, "Rādītājs": "Linear (PR = T/OE)", "Vērtība": round(pr_trend[idx_m], 2), "Tips": "Trends"},
                    {"Periods": m_lbl, "Rādītājs": "Linear (T% = T/S)", "Vērtība": round(tp_trend[idx_m], 2), "Tips": "Trends"},
                ])
            prod_df = pd.DataFrame(prod_rows)
            p_dom, p_col = ["PR = T/OE", "T% = T/S", "Linear (PR = T/OE)", "Linear (T% = T/S)"], ["#3B68B5", "#F5B000", "#3B68B5", "#F5B000"]
            fact_p = alt.Chart(prod_df[prod_df["Tips"] == "Fakts"]).mark_line(strokeWidth=2.8, point=True).encode(x=alt.X("Periods:N", sort=kpi_m_cols, title=None, axis=alt.Axis(labelAngle=kpi_angle)), y=alt.Y("Vērtība:Q", title="Koeficients", scale=alt.Scale(zero=False)), color=alt.Color("Rādītājs:N", scale=alt.Scale(domain=p_dom, range=p_col), legend=alt.Legend(title=None, orient="bottom")), tooltip=["Periods:N", "Rādītājs:N", alt.Tooltip("Vērtība:Q", format=".2f")])
            trend_p = alt.Chart(prod_df[prod_df["Tips"] == "Trends"]).mark_line(strokeDash=[3, 4], strokeWidth=2).encode(x=alt.X("Periods:N", sort=kpi_m_cols), y=alt.Y("Vērtība:Q"), color=alt.Color("Rādītājs:N", scale=alt.Scale(domain=p_dom, range=p_col)), tooltip=["Periods:N", "Rādītājs:N", alt.Tooltip("Vērtība:Q", format=".2f")])
            ref_one = alt.Chart(pd.DataFrame({"y": [1.0]})).mark_rule(strokeDash=[2, 2], color="#999999").encode(y="y:Q")
            st.altair_chart((ref_one + fact_p + trend_p).properties(height=340).interactive(), use_container_width=True)

    with g_col2:
        with st.container(border=True):
            st.markdown(f"##### Eiro Sales / Eiro algas · {p_label_txt}")
            w_row = next((r for r in kpi_df.index if "vērtību radoš" in r.lower() or "strādniek" in r.lower()), "")
            a_row = next((r for r in kpi_df.index if "atbalsta" in r.lower() or "administrāc" in r.lower()), "")
            w_vals = [float(kpi_df.loc[w_row, c]) if w_row and not pd.isna(kpi_df.loc[w_row, c]) else 0.0 for c in kpi_m_cols]
            a_vals = [float(kpi_df.loc[a_row, c]) if a_row and not pd.isna(kpi_df.loc[a_row, c]) else 0.0 for c in kpi_m_cols]
            w_trend, a_trend = _compute_linear_trend(w_vals), _compute_linear_trend(a_vals)
            w_rows = []
            for idx_m, m_lbl in enumerate(kpi_m_cols):
                w_rows.extend([
                    {"Periods": m_lbl, "Rādītājs": "Vērtību radošais personāls", "Vērtība": round(w_vals[idx_m], 2), "Tips": "Fakts"},
                    {"Periods": m_lbl, "Rādītājs": "Atbalsta personāls", "Vērtība": round(a_vals[idx_m], 2), "Tips": "Fakts"},
                    {"Periods": m_lbl, "Rādītājs": "Trends (Vērtību radošais)", "Vērtība": round(w_trend[idx_m], 2), "Tips": "Trends"},
                    {"Periods": m_lbl, "Rādītājs": "Trends (Atbalsta)", "Vērtība": round(a_trend[idx_m], 2), "Tips": "Trends"},
                ])
            w_df = pd.DataFrame(w_rows)
            w_dom, w_col = ["Vērtību radošais personāls", "Atbalsta personāls", "Trends (Vērtību radošais)", "Trends (Atbalsta)"], ["#7B9CE0", "#1F3864", "#7B9CE0", "#1F3864"]
            fact_w = alt.Chart(w_df[w_df["Tips"] == "Fakts"]).mark_line(strokeWidth=2.8, point=True).encode(x=alt.X("Periods:N", sort=kpi_m_cols, title=None, axis=alt.Axis(labelAngle=kpi_angle)), y=alt.Y("Vērtība:Q", title="Eiro Sales / 1 Eiro alga", scale=alt.Scale(zero=False)), color=alt.Color("Rādītājs:N", scale=alt.Scale(domain=w_dom, range=w_col), legend=alt.Legend(title=None, orient="bottom")), tooltip=["Periods:N", "Rādītājs:N", alt.Tooltip("Vērtība:Q", format=".2f")])
            trend_w = alt.Chart(w_df[w_df["Tips"] == "Trends"]).mark_line(strokeDash=[3, 4], strokeWidth=2).encode(x=alt.X("Periods:N", sort=kpi_m_cols), y=alt.Y("Vērtība:Q"), color=alt.Color("Rādītājs:N", scale=alt.Scale(domain=w_dom, range=w_col)), tooltip=["Periods:N", "Rādītājs:N", alt.Tooltip("Vērtība:Q", format=".2f")])
            st.altair_chart((fact_w + trend_w).properties(height=340).interactive(), use_container_width=True)


def rebuild_report_from_account_snapshot(res, acc_details: list[dict]):
    if not acc_details or res is None:
        return res
    all_cols = list(res.amounts.columns)
    month_cols = [c for c in all_cols if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ"))]
    used_groups = sorted(
        list({normalize_group_key(it.get("group", "OE_OTHER")) for it in acc_details if get_main_code(normalize_group_key(it.get("group", "OE_OTHER"))) not in ("EXCL", "INV")}),
        key=lambda g: GROUP_SORT_ORDER.get(g, 50),
    )
    new_rows, new_kinds = {}, {}
    for m_code in ("S", "TVC", "OE"):
        ch_labels = []
        for gk in [g for g in used_groups if get_main_code(g) == m_code]:
            lbl = SUBGROUP_LABELS.get(gk, gk)
            g_items = [it for it in acc_details if normalize_group_key(it.get("group", "")) == gk]
            if not g_items:
                continue
            s_row = pd.Series(0.0, index=all_cols)
            for mc in month_cols:
                s_row[mc] = sum((float(it.get("months", {}).get(mc, 0.0) or 0.0) if m_code == "S" else abs(float(it.get("months", {}).get(mc, 0.0) or 0.0))) for it in g_items)
            for c in all_cols:
                if ("YTD" in c.upper() or "KOPĀ" in c.upper()) and "AVG" not in c.upper() and month_cols:
                    s_row[c] = s_row[month_cols].sum()
                elif "AVG" in c.upper() and month_cols:
                    s_row[c] = s_row[month_cols].mean()
            new_rows[lbl], new_kinds[lbl] = s_row, f"{m_code}_CHILD"
            ch_labels.append(lbl)
        new_rows[m_code] = pd.DataFrame({k: new_rows[k] for k in ch_labels}).sum(axis=1) if ch_labels else (res.amounts.loc[m_code].copy() if m_code in res.amounts.index else pd.Series(0.0, index=all_cols))
        new_kinds[m_code] = m_code
    new_rows["T"], new_kinds["T"] = new_rows["S"] - new_rows["TVC"], "T"
    new_rows["NP"], new_kinds["NP"] = new_rows["T"] - new_rows["OE"], "NP"
    ordered = ["S"] + [k for k, v in new_kinds.items() if v == "S_CHILD"] + ["TVC"] + [k for k, v in new_kinds.items() if v == "TVC_CHILD"] + ["T", "OE"] + [k for k, v in new_kinds.items() if v == "OE_CHILD"] + ["NP"]
    new_amounts = pd.DataFrame({r: new_rows[r] for r in ordered}).T
    new_main = {k: v for c in new_amounts.columns for k, v in ((c, new_amounts[c]), (f"%|{c}", np.where(new_amounts.loc["S", c] != 0, new_amounts[c] / new_amounts.loc["S", c], np.nan)))}
    res.amounts, res.main, res.row_kinds = new_amounts, pd.DataFrame(new_main, index=new_amounts.index), new_kinds
    return apply_custom_row_order_to_result(res)


def _kpi_cond_color(idx_name: str, val: float, row_vals: list[float]) -> str:
    if pd.isna(val):
        return "#F8F9F9"
    if idx_name.startswith("PR"):
        return "#D4EFDF" if val >= 1.15 else ("#FCF3CF" if val >= 1.00 else "#FADBD8")
    clean = [float(x) for x in row_vals if not pd.isna(x)]
    if len(clean) < 2:
        return "#F8F9F9"
    q_low, q_high = float(np.percentile(clean, 33)), float(np.percentile(clean, 67))
    if q_high - q_low < 1e-6:
        return "#F8F9F9"
    return "#D4EFDF" if val >= q_high else ("#FADBD8" if val <= q_low else "#FCF3CF")


MUTED_DIFF_BG = {
    "S": "#FEF9C3", "S_SUBTOTAL": "#FFFDF0", "S_CHILD": "#FFFDF5", "S_DETAIL": "#FFFDF5", "S_NEW_PROD": "#FFFDF0",
    "TVC": "#F5CBA7", "TVC_SUBTOTAL": "#FDF2E9", "TVC_CHILD": "#FEF9F5", "TVC_DETAIL": "#FEF9F5", "TVC_NEW_PROD": "#FDF2E9",
    "T": "#AED6F1", "T_SUBTOTAL": "#EBF5FB", "T_CHILD": "#F4F9FD", "T_NEW_PROD": "#EBF5FB",
    "OE": "#F8D7BA", "OE_CHILD": "#FEF8F2", "NP": "#CBE8BA",
}


def _html_attr_escape(text: str) -> str:
    return str(text or "").replace("\r\n", " || ").replace("\n", " || ").replace("\r", " ").replace("&", "&amp;").replace('"', "&quot;").replace("'", "&#39;").replace("<", "&lt;").replace(">", "&gt;")


def _get_valve_cell_overlay(rname: str, p_col: str, fact_val: float, valves_cfg: dict, period_months: list[str]) -> tuple[str | None, str]:
    if not isinstance(valves_cfg, dict) or rname not in valves_cfg or pd.isna(fact_val):
        return None, ""
    r_map = valves_cfg.get(rname, {})
    if not isinstance(r_map, dict):
        return None, ""
    p_up = str(p_col).upper()
    if ("KOPĀ" in p_up or "YTD" in p_up or "TOTAL" in p_up) and "AVG" not in p_up:
        lim_val = sum(lookup_valve_limit_for_month(r_map, m) for m in period_months)
    elif "AVG" in p_up:
        lim_val = (sum(lookup_valve_limit_for_month(r_map, m) for m in period_months) / len(period_months)) if period_months else 0.0
    else:
        lim_val = lookup_valve_limit_for_month(r_map, p_col)
    if lim_val <= 0:
        return None, ""
    diff = lim_val - float(fact_val)
    pct_diff = ((float(fact_val) - lim_val) / lim_val) * 100.0
    css_cls = "valve-over" if float(fact_val) > lim_val + 0.5 else "valve-ok"
    vtip = " || ".join([f"Ventilis: {fmt_num(lim_val)} €", f"Fakts: {fmt_num(fact_val)} €", f"Starpība: {diff:+,.0f} €".replace(",", " "), f"Procenti: {pct_diff:+.0f}%"])
    return css_cls, vtip


def render_unified_toc_tables_html(
    amounts_df: pd.DataFrame, main_df: pd.DataFrame, kpi_df: pd.DataFrame, row_kinds: dict[str, str],
    title_main: str = "Finanšu pārskata tabula", title_kpi: str = "Produktivitātes un atdeves rādītāji",
    title_cum: str = "Uzkrājošie rādītāji", grey_cols: set[str] | None = None, muted_cols: set[str] | None = None,
    fy_start_month: int = 1, show_cumulative: bool = True, lbl_width_px: int | None = None,
    freeze_sides: bool = False, sections: tuple[str, ...] = ("main", "kpi", "cum"), sync_scroll: bool = True,
    valves_cfg: dict | None = None, show_valves_overlay: bool = False, valves_period_months: list[str] | None = None,
) -> str:
    valid_rows = [r for r in amounts_df.index if row_kinds.get(r) not in ("EXCL", "EXCLUDED", "INV", "INV_CHILD") and not str(r).lower().startswith(("izslēgt", "neiekļaut", "investīcijas (i"))]
    amounts_df, main_df = amounts_df.loc[valid_rows], main_df.loc[valid_rows]
    periods, row_names = list(amounts_df.columns), list(amounts_df.index)
    n_per = max(len(periods), 1)
    kinds = [row_kinds.get(rn, "OE_CHILD") for rn in row_names]
    grey_cols, muted_cols = grey_cols or set(), muted_cols or set()
    v_months = valves_period_months if valves_period_months is not None else [c for c in periods if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))]

    display_row_name = lambda rn: MAIN_ROW_DISPLAY_LABELS.get(str(rn), str(rn))
    lbl_w_px = lbl_width_px if lbl_width_px is not None else (370 if n_per <= 5 else 305)
    use_freeze_left = bool(freeze_sides or n_per > 5)
    use_freeze_right = bool(freeze_sides and n_per >= 4)
    m_val_w, m_pct_w, sum_val_w, sum_pct_w = 82, 46, 92, 46
    sum_pair_w = sum_val_w + sum_pct_w

    def _build_two_subcol_colgroup(num_periods: int, total_ref: int) -> tuple[str, str]:
        if use_freeze_left:
            cols_html = [f'<col style="width: {lbl_w_px}px;">'] + [f'<col style="width: {sum_val_w if p_i >= num_periods - 2 else m_val_w}px;"><col style="width: {sum_pct_w if p_i >= num_periods - 2 else m_pct_w}px;">' for p_i in range(num_periods)]
            min_px = lbl_w_px + max(num_periods - 2, 0) * (m_val_w + m_pct_w) + min(num_periods, 2) * sum_pair_w
            return "<colgroup>" + "".join(cols_html) + "</colgroup>", f"{f'width: {min_px}px;' if use_freeze_right else f'width: 100%; min-width: {min_px}px;'} table-layout: fixed;"
        ts = "width: 100%; table-layout: fixed;" if num_periods == total_ref else f"width: calc({(num_periods / total_ref) * 100.0:.4f}% + {lbl_w_px * (1.0 - num_periods / total_ref):.1f}px); table-layout: fixed;"
        return "<colgroup>" + f'<col style="width: {lbl_w_px}px;">' + '<col style="width: 64%;"><col style="width: 36%;">' * num_periods + "</colgroup>", ts

    def _build_single_col_kpi_colgroup(num_periods: int, total_ref: int) -> tuple[str, str]:
        if use_freeze_left:
            cols_html = [f'<col style="width: {lbl_w_px}px;">'] + [f'<col style="width: {sum_pair_w if p_i >= num_periods - 2 else (m_val_w + m_pct_w)}px;">' for p_i in range(num_periods)]
            min_px = lbl_w_px + max(num_periods - 2, 0) * (m_val_w + m_pct_w) + min(num_periods, 2) * sum_pair_w
            return "<colgroup>" + "".join(cols_html) + "</colgroup>", f"{f'width: {min_px}px;' if use_freeze_right else f'width: 100%; min-width: {min_px}px;'} table-layout: fixed;"
        ts = "width: 100%; table-layout: fixed;" if num_periods == total_ref else f"width: calc({(num_periods / total_ref) * 100.0:.4f}% + {lbl_w_px * (1.0 - num_periods / total_ref):.1f}px); table-layout: fixed;"
        return "<colgroup>" + f'<col style="width: {lbl_w_px}px;">' + '<col style="width: 100%;">' * num_periods + "</colgroup>", ts

    main_colgroup, main_tbl_style = _build_two_subcol_colgroup(n_per, n_per)
    tbl_cls = "toc-unified toc-freeze" if use_freeze_left else "toc-unified"
    wrap_cls = "toc-table-wrap toc-sync-scroll" if sync_scroll else "toc-table-wrap"

    _sl = lambda bg: (f"position: sticky; left: 0; z-index: 5; background-color: {bg}; box-shadow: 2px 0 4px rgba(0,0,0,0.12);" if use_freeze_left else f"background-color: {bg};")
    def _srp(p_idx: int, total_p: int, is_pct: bool, bg: str) -> str:
        if not use_freeze_right or p_idx < total_p - 2:
            return ""
        if p_idx == total_p - 1:
            return f"position: sticky; right: {0 if is_pct else sum_pct_w}px; z-index: 5; background-color: {bg};"
        return f"position: sticky; right: {sum_pair_w if is_pct else sum_pair_w + sum_pct_w}px; z-index: 5; background-color: {bg};" + ("" if is_pct else " box-shadow: -3px 0 6px rgba(0,0,0,0.15);")
    def _srs(p_idx: int, total_p: int, bg: str) -> str:
        if not use_freeze_right or p_idx < total_p - 2:
            return ""
        return f"position: sticky; right: 0px; z-index: 5; background-color: {bg};" if p_idx == total_p - 1 else f"position: sticky; right: {sum_pair_w}px; z-index: 5; background-color: {bg}; box-shadow: -3px 0 6px rgba(0,0,0,0.15);"

    html = ["""<style>
.toc-table-wrap { width: 100%; overflow-x: auto; margin-bottom: 12px; -webkit-overflow-scrolling: touch; }
.toc-sec-heading { font-family: 'Inter', 'Segoe UI', sans-serif; font-size: 13.5px; font-weight: 600; letter-spacing: 0.2px; margin: 8px 0 7px 0; padding: 5px 12px; background-color: #1E293B; color: #F8FAFC !important; border-radius: 6px; display: inline-block; }
table.toc-unified { border-collapse: collapse !important; font-family: 'Inter', 'Segoe UI', sans-serif; font-size: 12px; border: 2px solid #0F172A !important; }
table.toc-unified.toc-freeze { border-collapse: separate !important; border-spacing: 0 !important; }
table.toc-unified th, table.toc-unified td { box-sizing: border-box !important; }
table.toc-unified th { background-color: #E2E8F0; color: #0F172A !important; font-weight: 700; text-align: center; padding: 6px 5px; border-top: 2px solid #0F172A !important; border-bottom: 2px solid #0F172A !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
table.toc-unified td { padding: 4px 6px; white-space: nowrap; color: #0F172A; overflow: hidden; text-overflow: ellipsis; border-top: 1px solid #334155 !important; border-bottom: 1px solid #334155 !important; }
table.toc-unified td.lbl-main, table.toc-unified td.lbl-sub, table.toc-unified td.lbl-sub-wage, table.toc-unified td.lbl-sub-l1, table.toc-unified td.lbl-sub-l2 { white-space: normal !important; line-height: 1.25; }
table.toc-unified tr.thick-bottom td { border-bottom: 2px solid #0F172A !important; }
table.toc-unified tr.wage-block-bottom td { border-bottom: 1.8px solid #1E293B !important; }
table.toc-unified tr.new-prod-sep td { border-top: 1.5px solid #0F172A !important; }
table.toc-unified td.lbl-main { text-align: left; font-weight: 700; padding-left: 8px; padding-right: 8px; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; color: #0F172A !important; }
table.toc-unified td.lbl-sub { text-align: left; font-weight: 400; padding-left: 14px; padding-right: 8px; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; color: #0F172A !important; }
table.toc-unified td.lbl-sub-wage { text-align: left; font-weight: 500; padding-left: 14px; padding-right: 8px; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; color: #0F172A !important; }
table.toc-unified td.lbl-sub-l1 { text-align: left; font-weight: 600; padding-left: 14px; padding-right: 8px; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; color: #0F172A !important; }
table.toc-unified td.lbl-sub-l2 { text-align: left; font-weight: 400; padding-left: 24px; padding-right: 8px; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; color: #1E293B !important; }
span.sub-tree-bar { display: inline-block; border-left: 2px solid rgba(0, 0, 0, 0.38); padding-left: 7px; line-height: 1.15; }
table.toc-unified td.val-col { text-align: right; border-left: 1px solid #334155 !important; border-right: 1px solid #334155 !important; font-variant-numeric: tabular-nums; color: #0F172A; }
table.toc-unified td.pct-col { text-align: right; font-size: 11px; padding-left: 2px; padding-right: 4px; border-left: 1px solid #334155 !important; border-right: 2px solid #0F172A !important; color: #0F172A; font-variant-numeric: tabular-nums; overflow: visible !important; }
table.toc-unified td.val-col.valve-ok, table.toc-unified td.pct-col.valve-ok { color: #15803D !important; font-weight: 800 !important; cursor: pointer !important; text-decoration: underline dotted #15803D; text-underline-offset: 2px; }
table.toc-unified td.val-col.valve-over, table.toc-unified td.pct-col.valve-over { color: #DC2626 !important; font-weight: 800 !important; cursor: pointer !important; text-decoration: underline dotted #DC2626; text-underline-offset: 2px; }
table.toc-unified td.kpi-col { text-align: right; padding: 4px 8px; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; font-weight: 400; font-variant-numeric: tabular-nums; color: #0F172A !important; }
table.toc-unified th.th-kpi { border: 2px solid #0F172A !important; }
table.toc-unified th.th-val { border-left: 1px solid #334155 !important; border-right: 1px solid #334155 !important; }
table.toc-unified th.th-pct { font-size: 11px; border-left: 1px solid #334155 !important; border-right: 2px solid #0F172A !important; }
table.toc-unified th.th-lbl { text-align: left; padding-left: 8px; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; }
</style>"""]

    if "main" in sections:
        if title_main:
            html.append(f'<div class="toc-sec-heading">{title_main}</div>')
        html.append(f'<div class="{wrap_cls}"><table class="{tbl_cls}" style="{main_tbl_style}">{main_colgroup}<thead><tr><th class="th-lbl" style="{_sl("#E2E8F0")}">Rādītājs / Kontugrupa</th>')
        for p_idx, p in enumerate(periods):
            bg_h, ex_h = ("#CBD5E1", "color: #0F172A;") if p in grey_cols else (("#F1F5F9", "color: #334155; font-weight: 600;") if p in muted_cols else ("#E2E8F0", ""))
            html.append(f'<th class="th-val" style="background-color: {bg_h}; {ex_h} {_srp(p_idx, n_per, False, bg_h)}">{p}</th><th class="th-pct" style="background-color: {bg_h}; {ex_h} {_srp(p_idx, n_per, True, bg_h)}">%</th>')
        html.append("</tr></thead><tbody>")

        s_g, tvc_g, t_g, oe_g = ("S", "S_CHILD", "S_SUBTOTAL", "S_DETAIL", "S_NEW_PROD"), ("TVC", "TVC_CHILD", "TVC_SUBTOTAL", "TVC_DETAIL", "TVC_NEW_PROD"), ("T", "T_CHILD", "T_SUBTOTAL", "T_NEW_PROD"), ("OE", "OE_CHILD")
        for i, rname in enumerate(row_names):
            kind, next_kind = kinds[i], (kinds[i + 1] if i + 1 < len(kinds) else None)
            next_rn = row_names[i + 1] if i + 1 < len(row_names) else ""
            fill_hex, is_bold, _ = FILLS.get(kind, FILLS["OE_CHILD"])
            is_w, next_w = (kind == "OE_CHILD" and is_wage_row_label(rname)), (next_kind == "OE_CHILD" and is_wage_row_label(next_rn))
            thick = kind == "NP" or (kind in t_g and next_kind not in t_g) or (kind in s_g and next_kind not in s_g) or (kind in tvc_g and next_kind not in tvc_g) or (kind in oe_g and next_kind not in oe_g) or i == len(row_names) - 1
            tr_c = (["thick-bottom"] if thick else (["wage-block-bottom"] if is_w and not next_w else [])) + (["new-prod-sep"] if kind in ("S_NEW_PROD", "TVC_NEW_PROD", "T_NEW_PROD") else [])
            disp_rn = display_row_name(rname)
            if kind in ("S_SUBTOTAL", "TVC_SUBTOTAL", "T_SUBTOTAL", "S_NEW_PROD", "TVC_NEW_PROD", "T_NEW_PROD"):
                fw, l_cls, l_in = "600", "lbl-sub-l1", disp_rn
            elif kind in ("S_DETAIL", "TVC_DETAIL"):
                fw, l_cls, l_in = "400", "lbl-sub-l2", f'<span class="sub-tree-bar">{disp_rn}</span>'
            elif is_bold:
                fw, l_cls, l_in = "700", "lbl-main", disp_rn
            elif is_w:
                fw, l_cls, l_in = "500", "lbl-sub-wage", disp_rn
            else:
                fw, l_cls, l_in = "400", "lbl-sub", disp_rn
            r_bg = f"#{'F1C7A8' if is_w else fill_hex}"
            html.append(f'<tr{f" class=\"{chr(32).join(tr_c)}\"" if tr_c else ""} style="background-color: {r_bg}; font-weight: {fw};"><td class="{l_cls}" style="{_sl(r_bg)}">{l_in}</td>')
            for p_idx, p in enumerate(periods):
                raw_v = main_df.loc[rname, p]
                c_bg, b_txt, b_fw = (("#CBD5E1" if is_bold else "#E2E8F0"), "#0F172A", fw) if p in grey_cols else ((MUTED_DIFF_BG.get(kind, "#F8FAFC"), "#334155", ("600" if is_bold else "400")) if p in muted_cols else (r_bg, "#0F172A", fw))
                v_cls, v_tip = _get_valve_cell_overlay(rname, p, raw_v, valves_cfg, v_months) if (show_valves_overlay and kind == "OE_CHILD" and valves_cfg) else (None, "")
                if v_cls:
                    ta, vc, pc, cbs = f' data-vtip="{_html_attr_escape(v_tip)}"', f"val-col {v_cls}", f"pct-col {v_cls}", f"background-color: {c_bg};"
                else:
                    ta, vc, pc, cbs = "", "val-col", "pct-col", f"background-color: {c_bg}; color: {b_txt}; font-weight: {b_fw};"
                html.append(f'<td class="{vc}" style="{cbs} {_srp(p_idx, n_per, False, c_bg)}"{ta}>{fmt_num(raw_v)}</td><td class="{pc}" style="{cbs} {_srp(p_idx, n_per, True, c_bg)}"{ta}>{fmt_pct_int(main_df.loc[rname, f"%|{p}"])}</td>')
            html.append("</tr>")
        html.append("</tbody></table></div>")

    if "kpi" in sections:
        kp = [p for p in periods if p in kpi_df.columns]
        kcg, kts = _build_single_col_kpi_colgroup(len(kp), n_per)
        mo_kp = [p for p in kp if not any(w in str(p).upper() for w in ("YTD", "AVG", "BĀZE", "KOPĀ"))]
        html.append(f'<div class="toc-sec-heading">{title_kpi}</div><div class="{wrap_cls}"><table class="{tbl_cls}" style="{kts}">{kcg}<thead><tr><th class="th-lbl" style="{_sl("#E2E8F0")}">Produktivitātes rādītājs</th>')
        for p_idx, p in enumerate(kp):
            bh = "#CBD5E1" if p in grey_cols else "#E2E8F0"
            html.append(f'<th class="th-kpi" style="background-color: {bh}; {_srs(p_idx, len(kp), bh)}">{p}</th>')
        html.append("</tr></thead><tbody>")
        for i, idx_n in enumerate(kpi_df.index):
            html.append(f'<tr{" class=\"thick-bottom\"" if i == len(kpi_df.index) - 1 else ""} style="background-color: #FFFFFF;"><td class="lbl-main" style="font-weight: 700; {_sl("#F1F5F9")}">{idx_n}</td>')
            rmv = [kpi_df.loc[idx_n, mp] for mp in mo_kp] if mo_kp else list(kpi_df.loc[idx_n].values)
            for p_idx, p in enumerate(kp):
                v = kpi_df.loc[idx_n, p]
                sv = "" if pd.isna(v) else (f"{v * 100:.0f}%" if idx_n.startswith("T%") else f"{v:.2f}")
                bgc = "#E2E8F0" if p in grey_cols else _kpi_cond_color(idx_n, v, rmv)
                html.append(f'<td class="kpi-col" style="background-color: {bgc}; {_srs(p_idx, len(kp), bgc)}">{sv}</td>')
            html.append("</tr>")
        html.append("</tbody></table></div>")

    if "cum" in sections and show_cumulative:
        cum_df, cum_per, _ = compute_cumulative_toc_df(amounts_df, fy_start_month=fy_start_month)
        html.append(f'<div class="toc-sec-heading">{title_cum}</div><div class="{wrap_cls}"><table class="{tbl_cls}" style="{main_tbl_style}">{main_colgroup}<thead><tr><th class="th-lbl" style="{_sl("#E2E8F0")}">Uzkrājošais rādītājs</th>')
        for p_idx, p in enumerate(periods):
            html.append(f'<th class="th-val">{p}</th><th class="th-pct">%</th>' if p in cum_per else f'<th colspan="2" style="background-color: #E2E8F0; border: 2px solid #0F172A !important; {_srs(p_idx, n_per, "#E2E8F0")}">{p}</th>')
        html.append("</tr></thead><tbody>")
        s_rl = cum_df.index[0] if len(cum_df.index) > 0 else None
        cf = {"S (uzkrājošais)": FILLS["S"][0], "TVC (uzkrājošais)": FILLS["TVC"][0], "T (uzkrājošais)": FILLS["T"][0], "NP (uzkrājošais)": FILLS["NP"][0]}
        for idx_c, cn in enumerate(cum_df.index):
            is_np = cn.startswith("NP")
            html.append(f'<tr{" class=\"thick-bottom\"" if idx_c == len(cum_df.index) - 1 else ""} style="background-color: #FFFFFF;"><td class="lbl-main" style="font-weight: 700; {_sl("#" + cf.get(cn, "F1F5F9"))}">{cn}</td>')
            for p_idx, p in enumerate(periods):
                if p in cum_df.columns:
                    vc = cum_df.loc[cn, p]
                    sc = cum_df.loc[s_rl, p] if s_rl else np.nan
                    bg = ("#D4EFDF" if (float(amounts_df.loc["NP", p]) >= 0 and vc >= 0) else "#FADBD8") if (is_np and "NP" in amounts_df.index and p in amounts_df.columns) else "#FFFFFF"
                    html.append(f'<td class="val-col" style="background-color: {bg};">{fmt_num(vc)}</td><td class="pct-col" style="background-color: {bg};">{fmt_pct_int((vc / sc) if (sc and not pd.isna(sc) and sc != 0) else np.nan)}</td>')
                else:
                    lp = cum_per[-1] if cum_per else None
                    if lp and ("YTD" in str(p).upper() or "KOPĀ" in str(p).upper()) and "AVG" not in str(p).upper():
                        v_y = cum_df.loc[cn, lp]
                        bgu = ("#D4EFDF" if v_y >= 0 else "#FADBD8") if is_np else "#F8F9F9"
                        html.append(f'<td colspan="2" style="text-align: right; padding: 4px 6px; background-color: {bgu}; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; {_srs(p_idx, n_per, bgu)}">{fmt_num(v_y)}</td>')
                    elif lp and "AVG" in str(p).upper() and len(cum_per) > 0:
                        v_a = cum_df.loc[cn, lp] / len(cum_per)
                        bgu = ("#D4EFDF" if v_a >= 0 else "#FADBD8") if is_np else "#F8F9F9"
                        html.append(f'<td colspan="2" style="text-align: right; padding: 4px 6px; background-color: {bgu}; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; {_srs(p_idx, n_per, bgu)}">{fmt_num(v_a)}</td>')
                    else:
                        html.append(f'<td colspan="2" style="background-color: #FFFFFF; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; {_srs(p_idx, n_per, "#FFFFFF")}"></td>')
            html.append("</tr>")
        html.append("</tbody></table></div>")
    return "".join(html)


def render_aligned_extra_module_table_html(title: str, header_lbl: str, periods: list[str], rows_spec: list[dict], freeze_sides: bool = False, sync_scroll: bool = True) -> str:
    n_per = max(len(periods), 1)
    lbl_w_px = 370 if n_per <= 5 else 305
    use_fl, use_fr = bool(freeze_sides or n_per > 5), bool(freeze_sides and n_per >= 4)
    m_pw, s_pw = 128, 138
    if use_fl:
        cg = "<colgroup>" + f'<col style="width: {lbl_w_px}px;">' + "".join(f'<col style="width: {s_pw if i >= n_per - 2 else m_pw}px;">' for i in range(n_per)) + "</colgroup>"
        min_px = lbl_w_px + max(n_per - 2, 0) * m_pw + min(n_per, 2) * s_pw
        ts = f"{f'width: {min_px}px;' if use_fr else f'width: 100%; min-width: {min_px}px;'} table-layout: fixed;"
    else:
        cg, ts = "<colgroup>" + f'<col style="width: {lbl_w_px}px;">' + '<col style="width: 100%;">' * n_per + "</colgroup>", "width: 100%; table-layout: fixed;"

    _sl = lambda bg: (f"position: sticky; left: 0; z-index: 5; background-color: {bg}; box-shadow: 2px 0 4px rgba(0,0,0,0.12);" if use_fl else f"background-color: {bg};")
    _sr = lambda idx, bg: ("" if (not use_fr or idx < n_per - 2) else (f"position: sticky; right: 0px; z-index: 5; background-color: {bg};" if idx == n_per - 1 else f"position: sticky; right: {s_pw}px; z-index: 5; background-color: {bg}; box-shadow: -3px 0 6px rgba(0,0,0,0.15);"))

    parts = [f'<div class="toc-sec-heading">{title}</div><div class="{"toc-table-wrap toc-sync-scroll" if sync_scroll else "toc-table-wrap"}"><table class="{"toc-unified toc-freeze" if use_fl else "toc-unified"}" style="{ts}">{cg}<thead><tr><th class="th-lbl" style="{_sl("#E2E8F0")}">{header_lbl}</th>']
    for i, p in enumerate(periods):
        parts.append(f'<th class="th-kpi" style="background-color: #E2E8F0; {_sr(i, "#E2E8F0")}">{p}</th>')
    parts.append("</tr></thead><tbody>")
    for r_idx, r in enumerate(rows_spec):
        bg, fw, l_cls = r.get("bg", "#FFFFFF"), ("700" if r.get("bold") else "400"), ("lbl-main" if r.get("bold") else "lbl-sub")
        parts.append(f'<tr{" class=\"thick-bottom\"" if r_idx == len(rows_spec) - 1 else ""} style="background-color: {bg}; font-weight: {fw};"><td class="{l_cls}" style="font-weight: {fw}; {_sl(bg)}">{r["label"]}</td>')
        for i, p in enumerate(periods):
            parts.append(f'<td class="kpi-col" style="background-color: {bg}; font-weight: {fw}; {_sr(i, bg)}">{r.get("values", {}).get(p, "")}</td>')
        parts.append("</tr>")
    parts.append("</tbody></table></div>")
    return "".join(parts)


# ------------------------------------------------------------------ STANDARTS VS PREMIUM TABULA & PRECĪZAIS "PAR THRUVIA" TEKSTS
def render_standarts_vs_premium_table(show_prices: bool = True) -> None:
    b_cfg = get_billing_config()
    std_hdr = f"Standarts ({b_cfg['std_mo_eur']} €/mēn. · {b_cfg['std_yr_tot_eur']} €/gadā)" if show_prices else "Standarts"
    prem_hdr = f"Premium ({b_cfg['prem_mo_eur']} €/mēn. · {b_cfg['prem_yr_tot_eur']} €/gadā)" if show_prices else "Premium"
    df_cmp = pd.DataFrame(
        [
            {"Funkcija / Iespēja": "Galvenais TOC pārskats (5 bloki: S, TVC, T, OE, NP), KPI, Uzkrājošie rādītāji un Grafiki", std_hdr: "Iekļauts", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "Scenāriju simulācija, Jauns produkts / projekts un simulāciju saglabāšana", std_hdr: "Iekļauts", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "Kontu struktūras pārskatīšana, pārvietošana un apakšgrupu vadība", std_hdr: "Iekļauts", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "Automātiskā noliktavas aptuvenā novērtēšana (1 kompakta rinda pārskatā)", std_hdr: "Iekļauts", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "PDF pārskatu un Simulāciju eksports (t.sk. dalīšana pie >12 mēnešiem)", std_hdr: "Iekļauts", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "Ventiļu sistēma (OE mēneša limiti, plāns uz priekšu, krāsoti cipari tabulā un PDF)", std_hdr: "—", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "Investīciju modulis (I — CAPEX atdalīšana ārpus OE + ROI aprēķins)", std_hdr: "—", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "Paplašinātā Noliktava (manuāla ievade pa kategorijām Izejvielas/WIP/Gatavie + ERP Excel imports + krājumu dienas)", std_hdr: "—", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "MI Asistents (peldošais čats un balss jautājumi par jūsu skaitļiem un TOC)", std_hdr: "—", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "Virtuālā eksperta ieteikumi (lūzuma punkti, drošības griesti S un OE, jutības analīze)", std_hdr: "—", prem_hdr: "Iekļauts"},
            {"Funkcija / Iespēja": "Izmaiņu vēsture (Audit log — kurš, kad un ko mainīja)", std_hdr: "—", prem_hdr: "Iekļauts"},
        ]
    )
    st.dataframe(df_cmp, use_container_width=True, hide_index=True)


def render_full_thruvia_about_content(include_pricing_section: bool = True) -> None:
    """Precīzs lietotāja iesūtītais 'Par THRUVIA' teksts (1.–4. sadaļa), neko jaunu neizdomājot."""
    with st.container(border=True):
        st.markdown("#### 1. Kāpēc ar esošiem grāmatvedības datiem nepietiek labu vadības lēmumu pieņemšanai?")
        st.markdown(
            """
            Grāmatvedībā uzkrāj vēsturiskus datus, kurus tā interpretē un pārveido nodokļu un citu atskaišu vajadzībām. Bet tai nav metodes šo datu interpretācijai tieši šodienas efektīvāko vadības lēmumu pieņemšanai, kā arī rītdienas prognozēm.

            * Tradicionālā pašizmaksas aprēķināšana mākslīgi sadala fiksētās izmaksas (algas, nomu, elektrību) pa atsevišķiem produktiem. Tas bieži noved pie kļūdainiem secinājumiem — piemēram, atteikšanās no pasūtījuma, kas patiesībā uzņēmumam nestu tīru naudu.
            * Desmitiem grāmatvedības rindu sajauc vienā katlā tiešās pārdošanas izmaksas, algas, administrāciju, nolietojumu un vienreizējus pirkumus.
            * PZA parāda tikai pagātni, bet neatbild uz jautājumu: *"Kas notiks ar mūsu peļņu, ja pacelsim cenas par 5%, nolīgsim papildus darbiniekus vai palaidīsim ražošanā jaunu produktu?"*

            Ir saprotams, kāpēc lielai daļai no uzņēmumu vadības komandas nav vēlmes lasīt grāmatvedības atskaites un vēl vairāk sagaidīt no tām racionālas idejas par turpmāko attīstību.

            **THRUVIA** ir izveidots tieši tam, lai dotu vadības komandas speciālistiem iespēju jebkurā brīdi pašiem, bez papildus datiem un aprēķiniem, redzēt viņu biznesa attīstību dinamikā, kādas un kāpēc novirzes no plānotā ir. THRUVIA arī dod iespēju dažu stundu (vai minūšu) laikā modelēt vairākus desmitus attīstības scenāriju un tūlīt redzēt, kādus finansiālus rezultātus tie var dot. Sistēma arī dod iespēju pieprasīt MI Aģenta komentārus un paskaidrojumus katram no risinājumiem.
            """
        )

    with st.container(border=True):
        st.markdown("#### 2. Kas ir TOC (Ierobežojumu teorija) un Caurlaidības grāmatvedība?")
        st.markdown(
            """
            **Ierobežojumu teorija (*Theory of Constraints — TOC*)**, ko radīja Dr. Eli Goldrats, raugās uz uzņēmumu kā uz vienotu ķēdi — tās stiprumu vienmēr nosaka vājākais posms (sistēmas ierobežojums), un uzņēmuma galvenais finanšu mērķis ir pelnīt naudu šodien un nākotnē.

            TOC finanšu metode — **Caurlaidības grāmatvedība (*Throughput Accounting — TA*)** — atsakās no mākslīgas pašizmaksas sadalīšanas un visu uzņēmuma naudas plūsmu sakārto **3 pamatmēros (`T`, `OE`, `I`)**, ko iegūst no 5 vienkāršiem blokiem:
            """
        )
        c1, c2, c3 = st.columns(3)
        c1.info("**S — Ieņēmumi (Sales)**  \nVisa nauda, kas ienāk sistēmā no klientiem par pārdotajām precēm vai pakalpojumiem.")
        c2.warning("**TVC — Pilnībā mainīgās izmaksas (Truly Variable Costs)**  \nTikai tie izdevumi, kas ir saistīti tieši 1:1 ar konkrēto produktu pārdošanu: izejvielas, preces tālākpārdošanai, iepakojums, tiešā piegāde klientam.")
        c3.error("**OE — Uzturēšanas izmaksas**  \nVisa nauda, kas jāmaksā attiecīgā laika periodā, lai uzņēmums darbotos un spētu pārvērst izejvielas pārdošanā: algas, telpu īre un uzturēšana, mārketings, IT, administrācijas izmaksas un cits.")

        st.markdown(
            """
            No šiem trim lielumiem automātiski rodas divi svarīgākie ikmēneša rezultāti:
            * **T = S − TVC — Caurlaidība (*Throughput*):** ātrums, kādā uzņēmums ģenerē jaunu naudu pēc tiešo mainīgo izmaksu apmaksas. Tieši no ģenerētā **T** tiek segtas visas uzturēšanas izmaksas (**OE**) un radīta peļņa.
            * **NP = T − OE — TOC Neto peļņa (*Net Profit*):** uzņēmuma reālais operatīvais darbības rezultāts (bez virtuālām grāmatvedības pozīcijām kā nolietojums vai uzkrājumi).
            * **I — Investīcijas un Noliktava (*Investment*):** nauda, kas ir iesaldēta sistēmā — gan kapitālieguldījumi/iekārtas (**Investīcijas**), gan preces un izejvielas plauktos (**Noliktavas atlikumi TVC vērtībā**).

            ##### Vienkāršs skaitlisks piemērs (kāpēc TOC maina domāšanu)
            Iedomājieties uzņēmumu, kuram mēnesī:
            * **S** (Ieņēmumi) = `100 000 €`
            * **TVC** (Izejvielas un piegāde — 40%) = `40 000 €`
            * **T** (Caurlaidība) = `100 000 − 40 000 = 60 000 €` (`T% = 60%`)
            * **OE** (Algas, telpas, mārketings, IT) = `50 000 €`
            * **NP** (TOC Neto peļņa) = `60 000 − 50 000 = 10 000 €`, Produktivitāte **PR = 60 000 / 50 000 = 1.20**

            Tagad pieņemsim, ka izdodas palielināt pārdošanu par **+10%** (par `+10 000 €`) bez papildu algām vai telpām:
            * Mainīgās izmaksas (**TVC**) pieaug tikai par `+4 000 €`, tātad Caurlaidība **T** pieaug par `+6 000 €`.
            * Tā kā lūzuma punkts (`T = OE`) jau ir sasniegts, visi **`+6 000 €`** nonāk tieši tīrajā peļņā **NP** — peļņa pieaug no `10 000 €` uz **`16 000 €`** (**+60% peļņas lēciens** no tikai +10% apgrozījuma pieauguma!).

            THRUVIA tabulās var redzēt gan katra mēneša (perioda) rezultātus, gan zemāk uzkrājošos rādītājus. Tas ir svarīgi, jo ļauj neaizēnot skatu uz situāciju ar atsevišķo izcilu mēnešu rezultātiem (lielo pasūtījumu realizāciju), kā arī redzēt sezonalitātes iespaidu un kopējo dinamiku visos galvenajos parametros.
            """
        )

    with st.container(border=True):
        st.markdown("#### 3. Galvenie vadības rādītāji (RATIO) un ko tie pasaka vadītājam")
        st.markdown(
            """
            * **PR = T / OE (Produktivitāte):** cik eiro Caurlaidības uzņēmums rada uz katru 1 € uzturēšanas izmaksu.
              * `< 1.00` (sarkans) — zaudējumi, Caurlaidība nesedz izmaksas;
              * `1.00 – 1.14` (dzeltens) — izmaksas tiek segtas, bet drošības rezerve ir maza;
              * `≥ 1.15` (zaļš) — veselīga, stabila peļņas zona.
            * **T% = T / S (Caurlaidības īpatsvars):** cik procentu no apgrozījuma paliek uzņēmumā pēc TVC. Jo augstāks T%, jo mazāk apgrozījuma vajag lūzuma punkta sasniegšanai.
            * **Eiro Sales / Eiro algas** *(kopā, Atbalsta personāls, Vērtību radošais personāls)*: parāda, cik eiro pārdošanas nes katrs algās iztērētais eiro un kā šī atdeve mainās laikā.
            * **ROI = NP / I (Atdeve no investīcijām):** kad ieslēdzat Investīciju un/vai Noliktavas moduļus, redzat, cik procentu atdevi nes sistēmā ieguldītā nauda.
            * **Krājumu dienas:** cik pārdošanas dienām pietiek noliktavā iesaldētās naudas.
            """
        )

    with st.container(border=True):
        st.markdown("#### 4. Trīs ieslēdzamie THRUVIA vadības moduļi (augšējā izvēlnē Moduļi)")
        st.markdown(
            """
            Tos var ieslēgt, ja vadībai ir vēlme rūpīgāk sekot naudas izmantošanai, autorizēto tam nodaļu (atbildīgo personu) praksei, jebkurā brīdī un neprasot ne no viena formālas atskaites.

            1. **Ventiļu sistēma (OE limiti):** Uzņēmuma tēriņiem var uzlikt mēneša griestus (ventiļus) pa katru OE pozīciju (piem., Mārketings max 10 000 €/mēn.). Galvenajā finanšu tabulā skaitļi iekrāsojas zaļi (normā) vai sarkani (pārsniegts), un, uzbraucot ar kursoru, redzat precīzu limitu un atlikumu.
            2. **Investīcijas (I — ārpus OE):** Lieli vienreizēji ieguldījumi (iekārtas, attīstība, CAPEX) pēc TOC nedrīkst kropļot ikmēneša OE. Šādus investīcijas lēmumus vadība pieņem atsevišķi, vadoties no dažādiem stratēģiskiem apsvērumiem. Šis modulis ļauj atdalīt investīciju kontus no PZA un pievienot CAPEX pirkumus atsevišķi, redzot tos uzreiz zem galvenās tabulas.
            3. **Noliktavas atlikumi (I):** PZA nerāda, cik naudas ir iesaldēts noliktavā. Standarta plānā pieejama automātiskā noliktavas aptuvenā novērtēšana, bet Premium plānā varat atķeksēt vajadzīgās kategorijas (Izejvielas, WIP, Gatavā produkcija), ierakstīt mēneša beigu atlikumus (TVC vērtībā) vai ielādēt ERP failu un sekot tiem zem galvenās tabulas.
            """
        )

    if include_pricing_section:
        b_cfg = get_billing_config()
        with st.container(border=True):
            st.markdown("#### 5. Standarts vs Premium un TOC eksperta individuālā apmācība (visas cenas ar PVN 21%)")
            st.markdown(
                f"* **Standarts:** **{b_cfg['std_mo_eur']} €/mēn.** vai **{b_cfg['std_yr_tot_eur']} €/gadā** *(15% atlaide — izvēloties gada plānu, apmaksa tiek veikta uzreiz par visu gadu)*.\n"
                f"* **Premium:** **{b_cfg['prem_mo_eur']} €/mēn.** vai **{b_cfg['prem_yr_tot_eur']} €/gadā** *(15% atlaide — apmaksa uzreiz par visu gadu)*.\n"
                f"* **TOC eksperta individuālā apmācība (līdz 1h tiešsaistē):** **{b_cfg['train_eur']} €** — iekļauj palīdzību PZA sagatavošanā un ievadē, primāro uzņēmuma finanšu analīzi, laika rezervāciju sistēmā un **1 mēnesi Premium abonementa bez maksas**."
            )
            render_standarts_vs_premium_table(show_prices=True)


def render_about_and_help_page(is_public_view: bool = False) -> None:
    b_cfg = get_billing_config()
    if is_public_view:
        top_b1, _ = st.columns([1.2, 4.8], vertical_alignment="center")
        if top_b1.button("← Atpakaļ uz pieslēgšanos", use_container_width=True, key="pub_about_back"):
            st.session_state.public_view = "login"
            st.rerun()

    st.subheader("Par THRUVIA — Metodoloģija, Instrukcija un BUJ")
    st.caption("Pilnvērtīgs ceļvedis uzņēmumu vadītājiem un komandām: TOC Caurlaidības grāmatvedība, PZA sagatavošanas prasības, funkciju instrukcija un BUJ.")

    if is_public_view:
        cta_l, cta_r = st.columns([2.6, 1.4], vertical_alignment="center")
        cta_l.info(
            f"Automātiska PZA pārbaude bez cilvēka iesaistes — jūsu finanšu datus neredz neviens cilvēks. "
            f"Standarts: **{b_cfg['std_mo_eur']} €/mēn.** | Premium: **{b_cfg['prem_mo_eur']} €/mēn.** (ar PVN 21%)."
        )
        if cta_r.button("Reģistrēties", key="pub_about_cta_top", type="primary", use_container_width=True):
            st.session_state.public_view = "register"
            st.rerun()

    tab_about, tab_guide, tab_pza, tab_faq, tab_legal = st.tabs(
        ["Par THRUVIA un Plāni", "Instrukcija", "PZA sagatavošanas prasības", "Biežāk uzdotie jautājumi (15)", "Juridiskie noteikumi"]
    )

    with tab_about:
        render_full_thruvia_about_content(include_pricing_section=True)

    with tab_guide:
        st.markdown("#### THRUVIA lietošanas instrukcija (7 soļi)")
        for st_t, st_b in [
            ("1. solis — Automātiska PZA pārbaude bez cilvēka iesaistes", "Augšupielādējiet sava uzņēmuma PZA failu un ievadiet kontrolskaitļus (mēnešu skaitu, aptuvenos ieņēmumus, aptuvenos izdevumus un finanšu gada sākumu). Sistēma pati pārbauda atbilstību pret kontrolskaitļiem — tikai pēc veiksmīgas pārbaudes izvēlaties Standarta vai Premium abonementu un uzreiz atverat savu pārskatu."),
            ("2. solis — Divu daļu interaktīvā apmācība", "**1. Pamatapmācība (6 soļi)** soli pa solim iepazīstina ar darba periodu, 5 pamatblokiem, produktivitātes koeficientiem, uzkrājošajiem rādītājiem, grafikiem un simulācijām. **2. Papildu apmācība (4 soļi)** izskaidro papildmoduļus, kontu struktūru, peldošo MI Asistentu un plānu atšķirības. Abas jebkurā brīdī pieejamas zem **Profils**."),
            ("3. solis — Galvenais Pārskats, darba periods un PDF eksports", "Izvēlētais darba periods darbojas vienoti Pārskatā un Scenāriju simulācijā. PDF eksports iekļauj arī pārskatā ieslēgtos moduļus (Ventiļus krāsās, Investīcijas un Noliktavu), katru lielo tabulu liek savā A4 lapā, un, ja izvēlēti vairāk par 12 mēnešiem, piedāvā ērti sadalīt tos divos PDF failos, lai visi skaitļi būtu skaidri salasāmi."),
            ("4. solis — Scenāriju simulācija un Simulācijas PDF", "Modelējiet vadības lēmumus tekstā/balsī vai tieši tabulā (`%` un `+/- €`), pievienojiet *Jaunu produktu / projektu*, saglabājiet scenārijus arhīvā un lejupielādējiet rezultātu PDF formātā — tas nekad nemaina jūsu pamatdatus."),
            ("5. solis — Papildmoduļi (Moduļi augšējā joslā)", "Standarta plānā pieejama automātiskā noliktavas aptuvenā novērtēšana. Premium plānā varat ieslēgt **Ventiļu sistēmu** (OE mēneša limiti un plāns uz priekšu), **Investīcijas (I)** un paplašināto **Noliktavu** (manuālā ievade pa kategorijām vai ERP fails)."),
            ("6. solis — Ikmēneša PZA faila pievienošana (+ Jauns PZA)", f"Katru mēnesi sadaļā **+ Jauns PZA** pievienojiet jauno mēnesi — varat augšupielādēt gan failu tikai par **vienu jauno mēnesi**, gan failu ar **visiem iepriekšējiem mēnešiem plus jauno**. Sistēma atceras jūsu kontu struktūru un automātiski pievieno jaunos datus klāt (limits: līdz {MAX_PZA_PER_MONTH} PZA mēnesī vienam abonementam)."),
            ("7. solis — Rēķini, abonementa pārvaldība un Klientu atbalsts", "Visus apmaksātos ikmēneša PDF rēķinus varat apskatīt un lejupielādēt sadaļā **Profils → Rēķini**. Plāna maiņa un abonementa atcelšana atrodas zem **Profils → Uzstādījumi un Abonements → Rediģēt abonementu**, bet tiešai saziņai vai sūdzībām izmantojiet **Profils → Klientu atbalsts**."),
        ]:
            with st.container(border=True):
                st.markdown(f"##### {st_t}")
                st.markdown(st_b)

    with tab_pza:
        with st.container(border=True):
            st.markdown(PZA_PREPARATION_GUIDE_MD)

    with tab_faq:
        for qt, qa in [
            (
                "1. Vai kāds cilvēks redz mana uzņēmuma finanšu datus?",
                "Nē — standarta darba procesā jūsu PZA failu nolasa, pārbauda pret kontrolskaitļiem un sakārto tikai THRUVIA automatizētā sistēma. Cilvēks (TOC eksperts) jūsu failam piekļūst tikai tad, ja jūs pats apzināti izvēlaties nosūtīt nestandarta failu eksperta palīdzībai vai piesakāties individuālajai tiešsaistes apmācībai.",
            ),
            (
                "2. Kāpēc pirms PZA pārbaudes jāieraksta aptuvenie ieņēmumi, izdevumi un finanšu gada sākums?",
                "Tāpēc, ka tas kalpo kā **Fail-Safe** drošības mehānisms. Salīdzinot sistēmas nolasīto ar jūsu ievadītajiem kontrolskaitļiem, THRUVIA pārliecinās, ka nav izlaista neviena PZA sadaļa vai dubultskaitīta starpsumma. Savukārt finanšu gada sākums ir nepieciešams, lai uzkrājošie rādītāji pārskatā sāktos no nulles tieši jūsu uzņēmuma finanšu gada pirmajā mēnesī.",
            ),
            (
                "3. Kā pareizi sadalīt darbinieku algas, lai pārskats un produktivitātes rādītāji būtu precīzi?",
                "Personāla izmaksas (algas kopā ar darba devēja sociālajām iemaksām) jāsadala divās skaidrās kategorijās pēc darbinieka **pamatfunkcijas**, nevis amata nosaukuma vai nodaļas:\n\n"
                "* **Vērtību radošais personāls** — darbinieki, kuri tieši piedalās klientam realizējamā produkta vai pakalpojuma radīšanā (ražošanas strādnieki, konkrētu pasūtījumu projektētāji u. c.).\n"
                "* **Atbalsta personāls (visi pārējie darbinieki)** — darbinieki, kuri nodrošina uzņēmuma funkcionēšanu un attīstību (vadība, administrācija, pārdošana, plānošana, remonts, apkope, jaunu produktu izstrāde u. c.).\n\n"
                "Piederība ražošanas departamentam automātiski nenozīmē piederību vērtību radošajam personālam — piemēram, ražošanas vadītāji, plānotāji un remonta personāls ir pieskaitāmi atbalsta personālam. Ja darbinieks veic abu kategoriju darbus, attieciniet viņu uz to kategoriju, kurai viņš velta lielāko darba laika daļu; detalizēta stundu sadalīšana nav nepieciešama.",
            ),
            (
                "4. Kāpēc darba algas, telpu noma un komunālie maksājumi ir pie OE, nevis pie TVC?",
                "Tāpēc, ka TOC Caurlaidības grāmatvedībā pie **TVC (pilnībā mainīgajām izmaksām)** attiecina tikai tās izmaksas, kas konkrēti attiecas uz katru pārdoto produktu — izejvielas pēc BOM (produkta receptes), preces tālākpārdošanai, tiešo iepakojumu un konkrētās preces tiešo piegādi klientam. Algas, telpu noma, elektrība, uzņēmuma transports un IT ir uzturēšanas izmaksas (**OE**), kuras jāapmaksā par attiecīgo laika periodu neatkarīgi no vienas atsevišķas pārdošanas.",
            ),
            (
                "5. Kāpēc THRUVIA Neto peļņa (NP) var atšķirties no oficiālā grāmatvedības PZA rezultāta?",
                "Tāpēc, ka oficiālajā grāmatvedības PZA tiek iekļauti arī tā sauktie beznaudas jeb virtuālie posteņi — pamatlīdzekļu nolietojums (amortizācija), uzkrājumi un aktīvu pārvērtēšana. THRUVIA šos posteņus automātiski izslēdz, lai vadībai parādītu reālo operatīvo naudas pelnīšanas rezultātu (`NP = T − OE`), vienlaikus saglabājot precīzu salīdzinājumu blokā *Kontrole: Salīdzinājums ar PZA*.",
            ),
            (
                "6. Kāpēc ir svarīgi skatīties Uzkrājošos rādītājus, nevis tikai atsevišķus mēnešus?",
                "Tāpēc, ka reālā biznesā mēneši būtiski svārstās — gan sezonalitātes dēļ, gan lielāku izejvielu iepirkumu vai vienreizēju rēķinu dēļ. Uzkrājošā tabula pieskaita katru mēnesi iepriekšējiem kopš finanšu gada sākuma, izlīdzinot īstermiņa svārstības un parādot patieso gada tendenci.",
            ),
            (
                "7. Kas notiek, ja automātiskā sistēma nevar korekti saprast manu PZA failu?",
                "Ja nolasītie skaitļi nesakrīt ar jūsu kontrolskaitļiem, sistēma skaidri parāda, kur ir novirze, un ļauj pārskatīt PZA sagatavošanas prasības un augšupielādēt koriģētu failu. Ja fails ir nestandarta formātā, varat to nosūtīt izskatīšanai **TOC ekspertam** vai pieteikties **individuālajai tiešsaistes apmācībai (līdz 1h, 149 €)**, kurā iekļauta palīdzība datu sagatavošanā, primārā analīze un 1 mēnesis Premium bez maksas.",
            ),
            (
                "8. Ar ko atšķiras Standarta plāns (19 €/mēn.) no Premium plāna (29 €/mēn.), un kā darbojas gada atlaide?",
                f"**Standarts ({b_cfg['std_mo_eur']} €/mēn.)** dod pilnu piekļuvi Galvenajam pārskatam, Scenāriju simulācijai, Kontu struktūrai, automātiskajai noliktavas aptuvenajai novērtēšanai un PDF eksportam. **Premium ({b_cfg['prem_mo_eur']} €/mēn.)** papildus atver Ventiļu sistēmu (OE limitus), Investīciju moduli (`I`), paplašināto Noliktavu (manuālā ievade / ERP Excel), peldošo MI Asistentu, Virtuālā eksperta ieteikumus un Izmaiņu vēsturi. Izvēloties gada plānu (**{b_cfg['std_yr_tot_eur']} €/gadā** Standartam vai **{b_cfg['prem_yr_tot_eur']} €/gadā** Premium), tiek piemērota **15% atlaide**, un apmaksa tiek veikta vienā maksājumā uzreiz par visu gadu. Visas cenas ietver PVN 21%.",
            ),
            (
                "9. Kā var mainīt plānu vai atcelt abonementu, un kas notiek pēc atcelšanas?",
                "Plānu varat mainīt vai abonementu atcelt **jebkurā brīdī** bez līgumsoda sadaļā **Profils → Uzstādījumi un Abonements → Rediģēt abonementu** (caur Stripe klientu portālu). Pārejot no *Standarts* uz *Premium*, jaunās funkcijas ieslēdzas uzreiz, samaksājot tikai cenu starpību par atlikušo periodu. Pārejot no *Premium* uz *Standarts* vai atceļot abonementu, **jūsu pašreizējais plāns turpina pilnvērtīgi darboties līdz jau samaksātā mēneša (vai gada) beigām**.",
            ),
            (
                "10. Kur varu apskatīt un lejupielādēt ikmēneša rēķinus grāmatvedībai?",
                "Visi apmaksātie ikmēneša PDF rēķini ar PVN atšifrējumu ir pieejami sadaļā **Profils → Rēķini**, kā arī tiek automātiski nosūtīti no Stripe uz jūsu norādīto e-pasta adresi.",
            ),
            (
                "11. Kā notiek jaunu mēnešu pievienošana katru mēnesi?",
                f"Katru mēnesi atveriet sadaļu **+ Jauns PZA** un augšupielādējiet jauno PZA failu — tas var saturēt gan **tikai vienu jauno mēnesi**, gan **visus iepriekšējos mēnešus kopā ar jauno**. Sistēma izmanto jūsu saglabāto kontu struktūru un pievieno jaunos datus klāt (līdz {MAX_PZA_PER_MONTH} PZA augšupielādēm mēnesī vienam abonementam).",
            ),
            (
                "12. Kāpēc PDF eksportā periodi virs 12 mēnešiem tiek dalīti divos failos?",
                "Tāpēc, ka uz vienas A4 ainavas lapas skaidri un bez ciparu saspiešanas ietilpst līdz 12 mēnešiem kopā ar KOPĀ, AVG un pilniem kontu nosaukumiem. Ja izvēlaties vairāk par 12 mēnešiem (piem., 13–24 mēnešus), sistēma pirms lejupielādes piedāvā izvēlēties, kurā mēnesī sadalīt pārskatu, un sagatavo 2 pārskatāmus PDF failus (arī ar ieslēgtajiem moduļiem).",
            ),
            (
                "13. Vai arī Scenāriju simulācijas rezultātus var saglabāt un lejupielādēt PDF formātā?",
                "Jā — simulācijā veikto modelēšanu varat gan saglabāt savā arhīvā (sadaļā *Atskaites un Simulācijas*), gan uzreiz lejupielādēt kā profesionālu PDF pārskatu. Simulācija nekad nemaina jūsu faktiskos PZA datus.",
            ),
            (
                "14. Vai mani finanšu dati tiek izmantoti mākslīgā intelekta apmācībai?",
                "Nē — klientu identificējamie finanšu dati nekad netiek izmantoti MI modeļu apmācībai un glabājas izolētā, šifrētā profilā.",
            ),
            (
                "15. Kur varu sazināties ar izstrādātāju vai iesniegt sūdzību?",
                f"Atveriet **Profils → Klientu atbalsts / Sūdzības** vai rakstiet tieši uz `{b_cfg['support_email']}`.",
            ),
        ]:
            with st.expander(qt):
                st.markdown(qa)

    with tab_legal:
        render_legal_documents_tabs()

    if is_public_view:
        st.markdown("---")
        _, c_mid, _ = st.columns([1.2, 1.6, 1.2])
        if c_mid.button("Reģistrēties THRUVIA", key="pub_about_cta_bottom", type="primary", use_container_width=True):
            st.session_state.public_view = "register"
            st.rerun()


knowledge_file = next((Path(fn).read_text(encoding="utf-8") for fn in ("toc_knowledge.txt", "toc_knowledge.md", "knowledge.txt") if Path(fn).exists()), None)
S = st.session_state
for c_key, (c_lbl, c_mc) in S.get("custom_subgroups", {}).items():
    register_custom_subgroup(c_key, c_lbl, c_mc)


# ------------------------------------------------------------------ MODERNS B2B DIZAINS + PELDOŠAIS ASISTENTS LABAJĀ APAKŠĒJĀ STŪRĪ
is_expanded_asist = bool(S.get("assistant_expanded", False))
asist_pop_w = "680px" if is_expanded_asist else "480px"

st.markdown(
    f"""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {{ font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important; }}
    [data-testid="stSidebar"], [data-testid="collapsedControl"] {{ display: none !important; }}
    .block-container {{ padding-top: 1.8rem !important; padding-bottom: 4.5rem !important; max-width: 97% !important; }}
    div[data-testid="InputInstructions"] {{ display: none !important; }}

    /* MODERNAS B2B POGAS */
    button[kind="primary"], [data-testid="baseButton-primary"], [data-testid="stBaseButton-primary"],
    [data-testid="baseButton-primaryFormSubmit"], [data-testid="stBaseButton-primaryFormSubmit"],
    a[data-testid="stBaseLinkButton-primary"], [data-testid="stLinkButton"] a[kind="primary"] {{
        background-color: #0F172A !important; border: 1px solid #0F172A !important; color: #FFFFFF !important;
        font-weight: 600 !important; font-size: 14px !important; min-height: 42px !important;
        padding: 0.48rem 1.05rem !important; border-radius: 8px !important; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.14) !important;
    }}
    button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover, [data-testid="stBaseButton-primaryFormSubmit"]:hover,
    a[data-testid="stBaseLinkButton-primary"]:hover {{
        background-color: #1E293B !important; border-color: #1E293B !important;
    }}
    button[kind="secondary"], [data-testid="baseButton-secondary"], [data-testid="stBaseButton-secondary"],
    [data-testid="stPopover"] > button, [data-testid="stLinkButton"] a[kind="secondary"] {{
        border-radius: 8px !important; border: 1px solid #CBD5E1 !important; background-color: #FFFFFF !important;
        color: #0F172A !important; font-weight: 600 !important; font-size: 13.5px !important; min-height: 41px !important;
    }}
    div[data-testid="stPopoverBody"] {{
        min-width: 390px !important; max-width: {asist_pop_w} !important;
        font-size: 14px !important; line-height: 1.55 !important;
    }}

    /* PELDOŠĀ AUGŠĒJĀ RĪKJOSLA */
    div.sticky-nav-marker, div.nav-tool-mod, div.float-asist-marker {{ display: none !important; }}
    div[data-testid="stElementContainer"]:has(div.sticky-nav-marker),
    div[data-testid="stElementContainer"]:has(div.nav-tool-mod),
    div[data-testid="stElementContainer"]:has(div.float-asist-marker) {{
        display: none !important; margin: 0 !important; padding: 0 !important; height: 0 !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) {{
        position: sticky !important; top: 1.6rem !important; z-index: 999 !important;
        background: linear-gradient(180deg, #0F172A 0%, #111827 100%) !important;
        border: 1px solid #1E293B !important; border-radius: 12px !important;
        padding: 14px 20px !important; box-shadow: 0 10px 28px rgba(15, 23, 42, 0.22) !important; margin-bottom: 16px !important;
        opacity: 1 !important; filter: none !important; pointer-events: auto !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) button[kind="primary"],
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) [data-testid="stBaseButton-primary"] {{
        background-color: #FFFFFF !important; color: #0F172A !important; border: 1px solid #FFFFFF !important; font-weight: 700 !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) button[kind="secondary"],
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) [data-testid="stBaseButton-secondary"],
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) [data-testid="stPopover"] > button {{
        background-color: rgba(255, 255, 255, 0.06) !important; color: #E2E8F0 !important; border: 1px solid rgba(148, 163, 184, 0.26) !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) div[data-testid="stColumn"]:has(div.nav-tool-mod) [data-testid="stPopover"] > button,
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) div[data-testid="stVerticalBlock"]:has(div.nav-tool-mod) [data-testid="stPopover"] > button {{
        background: linear-gradient(135deg, rgba(16, 185, 129, 0.24), rgba(5, 150, 105, 0.14)) !important;
        border: 1.5px solid #34D399 !important; color: #A7F3D0 !important; border-radius: 999px !important; font-weight: 700 !important;
    }}

    /* PELDOŠAIS MI ASISTENTS LABAJĀ APAKŠĒJĀ STŪRĪ */
    div[data-testid="stVerticalBlock"] > div:has(div.float-asist-marker) {{
        position: fixed !important; bottom: 22px !important; right: 26px !important; z-index: 1200 !important;
        width: auto !important; min-width: 175px !important; opacity: 1 !important; filter: none !important; pointer-events: auto !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.float-asist-marker) [data-testid="stPopover"] > button {{
        background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%) !important; color: #FDE68A !important;
        border: 2px solid #F59E0B !important; border-radius: 999px !important; padding: 0.62rem 1.35rem !important;
        font-size: 14.5px !important; font-weight: 700 !important; min-height: 48px !important;
        box-shadow: 0 12px 30px rgba(15, 23, 42, 0.36) !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.float-asist-marker) [data-testid="stPopover"] > button:hover {{
        background: #1E293B !important; border-color: #FBBF24 !important; color: #FFFFFF !important; transform: translateY(-1px);
    }}

    /* BRANDINGA BLOKS */
    .top-brand-wrap {{ display: flex; flex-direction: column; gap: 3px; }}
    .top-brand-row1 {{ display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }}
    .top-brand-title {{ font-size: 26px; font-weight: 800; letter-spacing: 1px; line-height: 1.1; color: #FFFFFF !important; }}
    .top-brand-row2 {{ display: flex; align-items: center; gap: 10px; flex-wrap: wrap; margin-top: 2px; }}
    .top-client-name {{ font-size: 16px; font-weight: 700; color: #F8FAFC !important; }}
    .top-period-text {{ font-size: 13.5px; color: #94A3B8 !important; font-weight: 500; }}
    .top-period-text b {{ color: #E2E8F0 !important; font-weight: 600; }}
    .nav-divider-line {{ height: 1px; background-color: rgba(148, 163, 184, 0.20); margin: 8px 0 10px 0; }}

    /* VIENOTAIS APMĀCĪBAS RĀMIS */
    div.tut-unified-marker, div.tut-dim-marker {{ display: none !important; }}
    div[data-testid="stElementContainer"]:has(div.tut-unified-marker),
    div[data-testid="stElementContainer"]:has(div.tut-dim-marker) {{ display: none !important; height: 0 !important; margin: 0 !important; padding: 0 !important; }}
    .thruvia-tut-active {{
        border: 3px solid #38BDF8 !important; border-radius: 16px !important; background-color: #FFFFFF !important;
        padding: 18px 20px !important; box-shadow: 0 0 0 6px rgba(56, 189, 248, 0.28), 0 24px 60px rgba(0, 0, 0, 0.55) !important;
        margin: 12px 0 24px 0 !important; position: relative !important; z-index: 60 !important; opacity: 1 !important; filter: none !important; pointer-events: auto !important;
    }}
    .thruvia-tut-dimmed {{ opacity: 0.16 !important; filter: brightness(0.4) grayscale(0.8) !important; transition: opacity 0.2s ease !important; }}
    .thruvia-tut-dimmed:hover {{ opacity: 0.35 !important; }}
    .tut-header-inner {{ padding: 2px 4px 12px 4px; border-bottom: 2px solid #E2E8F0; margin-bottom: 14px; color: #0F172A !important; }}
    .tut-footer-sep {{ border-top: 2px solid #E2E8F0; margin: 14px 0 12px 0; }}
    .tut-inline-step {{ display: inline-block; background-color: #0F172A; color: #FFFFFF !important; font-size: 11px; font-weight: 700; padding: 3px 10px; border-radius: 6px; letter-spacing: 0.45px; margin-bottom: 6px; }}
    .tut-inline-title {{ font-size: 18px; font-weight: 800; color: #0F172A !important; margin: 2px 0 6px 0; }}
    .tut-inline-body {{ font-size: 14px; color: #1E293B !important; line-height: 1.58; }}
    .tut-inline-body ul {{ margin: 6px 0 2px 20px; padding: 0; }}
    .tut-inline-body li {{ margin-bottom: 4px; color: #1E293B !important; }}

    .unsaved-pill {{ background-color: #78350F; color: #FEF3C7; border: 1px solid #D97706; padding: 2px 8px; border-radius: 6px; font-size: 11.5px; font-weight: 600; }}
    .trial-pill {{ background-color: #1E293B; color: #CBD5E1; border: 1px solid #475569; padding: 2px 8px; border-radius: 6px; font-size: 11.5px; font-weight: 600; }}
    .tier-pill-prem {{ background-color: rgba(245, 158, 11, 0.20); color: #FDE68A; border: 1px solid #F59E0B; padding: 2px 8px; border-radius: 6px; font-size: 11px; font-weight: 700; letter-spacing: 0.4px; }}
    .tier-pill-std {{ background-color: rgba(148, 163, 184, 0.16); color: #E2E8F0; border: 1px solid #64748B; padding: 2px 8px; border-radius: 6px; font-size: 11px; font-weight: 700; letter-spacing: 0.4px; }}
    .demo-pill {{ background-color: #334155; color: #E2E8F0; border: 1px solid #64748B; padding: 2px 8px; border-radius: 6px; font-size: 11px; font-weight: 700; letter-spacing: 0.5px; }}
    .status-tray {{ display: flex; align-items: center; gap: 7px; flex-wrap: wrap; margin-top: 4px; }}
    .mod-chip {{ display: inline-flex; align-items: center; gap: 5px; background-color: rgba(255,255,255,0.07); color: #E2E8F0 !important; border: 1px solid rgba(148,163,184,0.25); border-radius: 999px; padding: 2px 10px; font-size: 11.5px; font-weight: 600; }}
    .mod-chip-alert {{ background-color: rgba(220,38,38,0.24); color: #FECACA !important; border: 1px solid #EF4444; }}
    .mod-dot {{ width: 7px; height: 7px; border-radius: 50%; display: inline-block; }}
    .mod-dot-green {{ background-color: #22C55E; }} .mod-dot-red {{ background-color: #EF4444; }} .mod-dot-neutral {{ background-color: #94A3B8; }}
    .period-banner-pill {{ display: inline-block; background-color: #F1F5F9; color: #0F172A !important; border: 1px solid #CBD5E1; border-radius: 8px; padding: 4px 12px; font-size: 13px; font-weight: 600; margin-bottom: 8px; }}
    .sim-col-header-s {{ background-color: #FFF200; color: #0F172A !important; font-weight: 700; padding: 6px 12px; border-radius: 6px; margin-bottom: 6px; border-left: 5px solid #CA8A04; font-size: 13.5px; }}
    .sim-col-header-tvc {{ background-color: #C55A11; color: #FFFFFF !important; font-weight: 700; padding: 6px 12px; border-radius: 6px; margin-bottom: 6px; border-left: 5px solid #7C2D12; font-size: 13.5px; }}
    .sim-col-header-oe {{ background-color: #F4B183; color: #0F172A !important; font-weight: 700; padding: 6px 12px; border-radius: 6px; margin-bottom: 6px; border-left: 5px solid #C2410C; font-size: 13.5px; }}
    .disclaimer-urgent-box {{ background-color: #FEF2F2; border: 1.5px solid #DC2626; border-left: 5px solid #DC2626; border-radius: 8px; padding: 12px 16px; color: #7F1D1D !important; margin-bottom: 14px; font-size: 13.5px; line-height: 1.5; }}
    .toc-caution-box {{ background-color: #FFFBEB; border: 1.5px solid #D97706; border-left: 5px solid #D97706; border-radius: 8px; padding: 10px 14px; color: #78350F !important; margin-bottom: 12px; font-size: 13px; line-height: 1.5; }}
    .welcome-approved-box {{ background-color: #ECFDF5; border: 1.5px solid #059669; border-left: 5px solid #059669; border-radius: 10px; padding: 16px 20px; margin-bottom: 14px; color: #064E3B !important; }}
    .pay-kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 12px; margin: 10px 0 16px 0; }}
    .pay-kpi-card {{ background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 10px; padding: 12px 15px; }}
    .pay-kpi-lbl {{ font-size: 12px; color: #64748B; font-weight: 600; margin-bottom: 4px; }}
    .pay-kpi-val {{ font-size: 18px; color: #0F172A; font-weight: 800; line-height: 1.25; word-break: break-word; }}
    </style>
    """,
    unsafe_allow_html=True,
)


def build_global_diagnostic_context(profile_store: SupabaseProfileStore) -> str:
    parts = [f"Aktīvais uzņēmuma profils: {S.get('active_profile', 'Nav')}"]
    if S.get("is_demo_mode"):
        parts.append("REŽĪMS: Demo piemērs (SIA Baltic Metal — neīsts ražošanas uzņēmums vizualizācijai)")
    parts.append(f"Atvērtā sadaļa: {S.get('nav_page', 'overview')} | Atskaite: {S.get('loaded_report_meta', {}).get('report_name', 'Jauna')}")
    acc_snap = build_account_details_snapshot(S.analysis.leaves, S.cls_df, S.analysis.ex.period_cols) if ("cls_df" in S and S.cls_df is not None and not S.cls_df.empty and "analysis" in S and S.analysis is not None) else (S.get("loaded_account_details") or [])
    if acc_snap:
        by_sub: dict[str, list[str]] = {}
        for it in acc_snap:
            gk = normalize_group_key(it.get("group", "OE_OTHER"))
            by_sub.setdefault(f"[{get_main_code(gk)}] {SUBGROUP_LABELS.get(gk, gk)}", []).append(f"  • '{it.get('label')}' -> {abs(float(it.get('total', 0.0))):,.0f} EUR")
        parts.append("\n--- PZA PAMATKONTI ---\n" + "\n\n".join(f"{sg}:\n" + "\n".join(al) for sg, al in by_sub.items()))
    if "result" in S and S.result is not None:
        res = S.result
        all_m = [c for c in res.amounts.columns if not any(w in c.upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))]
        sel_m = [m for m in all_m if m in S.get("working_months_active", all_m)] or all_m
        parts.append(build_virtual_expert_precalc_block(res.amounts, res.kpi, res.row_kinds, sel_m))
        parts.append(f"Darba periods: {fmt_period_span(sel_m)}\n" + res.amounts.round(0).to_markdown() + "\n\n" + res.kpi.round(3).to_markdown())
    return "\n\n".join(parts)


TOC_CORE_EXPERT_KNOWLEDGE = """
=== THRUVIA / TOC CAURLAIDĪBAS GRĀMATVEDĪBAS ZINĀŠANU BĀZE ===
1. Galvenie 5 bloki: S (Ieņēmumi / Sales), TVC (Pilnībā mainīgās izmaksas — tikai tas, kas konkrēti attiecas uz katru pārdoto produktu: izejvielas pēc BOM, preces, tiešais iepakojums un konkrētās preces piegāde klientam), T = S - TVC (Caurlaidība), OE (Uzturēšanas izmaksas — Vērtību radošais un Atbalsta personāls, telpas, mārketings, IT, administrācija), NP = T - OE (TOC Neto peļņa).
2. PR = T/OE (< 1.00 zaudējumi, 1.00–1.14 maza rezerve, >= 1.15 stabila peļņa); T% = T/S; Eiro Sales / Eiro algas (kopā, Atbalsta, Vērtību radošais).
3. Precīza matemātika: vienmēr izmanto dotos Python aprēķinātos kontrolskaitļus un pārbaudi, vai procenti un starpības savstarpēji sakrīt! Ja dod 5% cenas atlaidi pie nemainīga TVC, T daļa pret sākotnējo cenu samazinās tieši par 5 procentpunktiem.
4. Vadības komandas vienmēr tulko realizācijas (S) lielumos pie faktiskā T% (piem., kāds mēneša realizācijas apjoms S vajadzīgs lūzuma punktam un veselīgai peļņai).
5. AIZLIEGUMI: Nekad nespried par mārketinga kampaņu efektivitāti; nekad neiesaki manipulēt ar rēķinu apmaksas termiņiem (maksāt vēlāk vai ātrāk, lai "uzlabotu" mēneša rādītājus) — TOC vērtē reālo stāvokli.
6. Plāni (ar PVN 21%): Standarts (19 €/mēn. vai 194 €/gadā -15%), Premium (29 €/mēn. vai 296 €/gadā -15%), TOC eksperta apmācība līdz 1h (149 € + 1 mēnesis Premium bez maksas). Rēķini atrodas zem Profils -> Rēķini.

=== DARBĪBAS (<ACTION>...</ACTION>) ===
1) <ACTION>{"type": "rename_subgroup", "summary": "...", "old_name": "...", "new_name": "..."}</ACTION>
2) <ACTION>{"type": "merge_subgroups", "summary": "...", "source_subgroup": "...", "target_subgroup": "..."}</ACTION>
3) <ACTION>{"type": "split_or_move_accounts", "summary": "...", "main_code": "OE", "new_subgroup": "...", "accounts": ["..."]}</ACTION>
4) <ACTION>{"type": "reorder_subgroups", "summary": "...", "main_code": "OE", "mode": "desc", "keep_other_last": true}</ACTION>
5) <ACTION>{"type": "navigate", "summary": "...", "target_page": "invoices"}</ACTION>
"""


def execute_assistant_action(act: dict, profile_store: SupabaseProfileStore) -> tuple[bool, str]:
    t = act.get("type", "")
    if t == "navigate":
        S.nav_page = act.get("target_page", "overview")
        st.query_params["p"] = S.nav_page
        return True, f"Atvērta sadaļa **{S.nav_page}**."
    if t == "rename_subgroup":
        return rename_subgroup_everywhere(str(act.get("old_name") or ""), str(act.get("new_name") or ""), profile_store)
    if t == "merge_subgroups":
        return merge_subgroups_everywhere(str(act.get("source_subgroup") or ""), str(act.get("target_subgroup") or ""), profile_store)
    if t == "reorder_subgroups":
        if S.get("result") is None:
            return False, "Nav aktīvas atskaites."
        new_ord = reorder_table_subgroups(S.result, main_code=str(act.get("main_code") or "OE").upper(), mode=str(act.get("mode") or "desc").lower(), explicit_order=act.get("order") if isinstance(act.get("order"), list) else None, keep_other_last=bool(act.get("keep_other_last", True)))
        return True, f"Apakšgrupas sakārtotas: {', '.join(new_ord)}."
    if t in ("split_or_move_accounts", "create_subgroup"):
        return move_specific_accounts_to_subgroup([str(x).strip() for x in (act.get("accounts") or []) if str(x).strip()], str(act.get("new_subgroup") or act.get("target_subgroup") or "").strip(), str(act.get("main_code") or "OE").upper(), profile_store)
    return False, "Nezināma darbība."


def ask_global_assistant(user_question: str, profile_store: SupabaseProfileStore) -> tuple[str, dict | None, int, float]:
    ctx = build_global_diagnostic_context(profile_store)
    know = f"\nPapildu zināšanu bāze:\n{knowledge_file}\n" if knowledge_file else ""
    sys_prompt = (
        "Tu esi augsti kvalificēts, laipns un precīzs THRUVIA aplikācijas gids un TOC Caurlaidības grāmatvedības eksperts.\n"
        f"{TOC_CORE_EXPERT_KNOWLEDGE}\n{know}\n"
        "STINGRI STILA UN KVALITĀTES NOTEIKUMI:\n"
        "1. Raksti nevainojamā, gramatiski pareizā latviešu valodā bez pareizrakstības kļūdām.\n"
        "2. Atbildi pabeidz pilnībā līdz galam (nekad nenorauj teikumu vai domu pusceļā!). Struktūra: īsa, skaidra atbilde ar aizzīmēm un skaidriem aprēķiniem.\n"
        "3. Izmanto dotos Python kontrolskaitļus un vienmēr dubultpārbaudi procentus un starpības.\n"
        "4. Sniedz informatīvus, konsultatīvus ieteikumus (nevis uzmācīgas pavēles). Nekad neiesaki atlikt vai pārcelt rēķinu apmaksas termiņus."
    )
    clean_history = [{"role": m["role"], "content": m["content"]} for m in S.get("global_chat", [])[-8:]]
    resp = get_client().messages.create(
        model=MODEL, max_tokens=2200, system=sys_prompt,
        messages=[{"role": "user", "content": f"Konteksts:\n{ctx}"}, {"role": "assistant", "content": "Sapratu! Esmu gatavs palīdzēt."}] + clean_history + [{"role": "user", "content": user_question}],
    )
    raw_ans = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text").strip()
    action_obj = None
    m_act = re.search(r"<ACTION>\s*(\{.*?\})\s*</ACTION>", raw_ans, re.S)
    if m_act:
        try:
            action_obj = json.loads(m_act.group(1))
        except Exception:
            action_obj = None
        raw_ans = (raw_ans[: m_act.start()] + raw_ans[m_act.end() :]).strip()
    usage = getattr(resp, "usage", None)
    in_t, out_t = (getattr(usage, "input_tokens", 600), getattr(usage, "output_tokens", 500)) if usage else (600, 500)
    return raw_ans, action_obj, in_t + out_t, (in_t * 0.000003 + out_t * 0.000015) * 0.92


def parse_simulation_dialog_with_claude(user_text: str, s_rows: list[str], tvc_rows: list[str], oe_rows: list[str]) -> dict:
    prompt = f"Pozīcijas:\n- S: {s_rows}\n- TVC: {tvc_rows}\n- OE: {oe_rows}\n\nApraksts: \"{user_text}\"\nAtgriez TIKAI JSON: {{\"pct_changes\": {{}}, \"eur_changes\": {{}}, \"new_product\": {{\"enabled\": false, \"name\": \"\", \"s_eur\": 0, \"tvc_mat_eur\": 0, \"tvc_deliv_eur\": 0}}, \"summary\": \"...\"}}"
    resp = get_client().messages.create(model=MODEL, max_tokens=800, messages=[{"role": "user", "content": prompt}])
    m = re.search(r"\{.*\}", "".join(b.text for b in resp.content if getattr(b, "type", "") == "text").strip(), re.S)
    return json.loads(m.group(0)) if m else {}


def authenticate_case_insensitive_username(store: SupabaseProfileStore, raw_username: str, password: str) -> tuple[bool, str, bool, str]:
    u_clean = str(raw_username or "").strip()
    if not u_clean:
        return False, "Ievadiet lietotājvārdu.", False, ""
    if u_clean.lower() == "admin":
        ok_a, msg_a, is_adm = store.authenticate("admin", password)
        return ok_a, msg_a, is_adm, "admin"
    canonical_name = u_clean
    try:
        for c in store.list_all_companies_admin():
            if str(c.get("company_name") or "").strip().lower() == u_clean.lower():
                canonical_name = str(c["company_name"]).strip()
                break
    except Exception:
        pass
    ok, msg, is_adm = store.authenticate(canonical_name, password)
    return ok, msg, is_adm, ("admin" if is_adm else canonical_name)


# ------------------------------------------------------------------ AUTOMĀTISKA SESIJAS ATJAUNOŠANA
if not S.get("authenticated", False):
    qp_user, qp_tok = st.query_params.get("u", ""), st.query_params.get("t", "")
    if qp_user and qp_tok:
        valid_tok, is_adm_tok = _verify_auth_token(qp_user, qp_tok)
        if valid_tok:
            S.authenticated, S.is_admin = True, is_adm_tok
            S.active_profile = "admin" if is_adm_tok else qp_user.strip()
            S.view_mode = "admin_panel" if is_adm_tok else "workspace"
            S.nav_page = st.query_params.get("p", "overview")
            S.auto_loaded_latest = False


# ------------------------------------------------------------------ 1. PUBLISKĀ IEEJA (LOGIN CENTRĒTS, REĢISTRĀCIJA AR TIER='DEMO')
billing_cfg = get_billing_config()

if not S.get("authenticated", False):
    if "public_view" not in S:
        S.public_view = "login"

    if S.public_view == "about":
        render_about_and_help_page(is_public_view=True)
        render_app_footer_disclaimer()
        st.stop()

    if S.public_view == "login":
        st.markdown("<style>.block-container { min-height: 92vh !important; display: flex !important; flex-direction: column !important; justify-content: safe center !important; padding-top: 2rem !important; padding-bottom: 2rem !important; }</style>", unsafe_allow_html=True)
    else:
        st.markdown("<style>.block-container { padding-top: 2.2rem !important; padding-bottom: 3rem !important; }</style>", unsafe_allow_html=True)

    _, col_l2, _ = st.columns([1.0, 1.75, 1.0])
    with col_l2:
        temp_store = SupabaseProfileStore()
        if S.public_view == "login":
            with st.container(border=True):
                st.markdown('<div style="font-size:28px; font-weight:800; letter-spacing:0.8px; color:#0F172A; margin-bottom:2px;">THRUVIA</div>', unsafe_allow_html=True)
                st.caption("Finanšu analīzes un vadības lēmumu modelēšanas sistēma (TOC)")
                with st.form("login_form"):
                    login_company = st.text_input("Lietotājvārds / Uzņēmums")
                    login_password = st.text_input("Parole", type="password")
                    remember_me = st.checkbox("Atcerēties mani", value=True)
                    if st.form_submit_button("Pieslēgties", type="primary", use_container_width=True):
                        ok, msg, is_adm, prof_name = authenticate_case_insensitive_username(temp_store, login_company, login_password)
                        if ok:
                            if not is_adm:
                                update_company_onboarding_status(temp_store, prof_name, mark_login=True)
                            S.authenticated, S.is_admin, S.active_profile = True, is_adm, prof_name
                            S.view_mode, S.nav_page, S.auto_loaded_latest = ("admin_panel" if is_adm else "workspace"), "overview", False
                            if remember_me:
                                st.query_params["u"] = prof_name
                                st.query_params["t"] = _make_auth_token(prof_name, is_adm)
                            st.rerun()
                        else:
                            st.error(msg)
                st.markdown("---")
                lc1, lc2 = st.columns(2)
                if lc1.button("Par THRUVIA", use_container_width=True, key="login_to_about"):
                    S.public_view = "about"
                    st.rerun()
                if lc2.button("Reģistrēties", type="primary", use_container_width=True, key="login_to_reg"):
                    S.public_view = "register"
                    st.rerun()
        else:
            if st.button("← Atpakaļ uz pieslēgšanos", key="reg_back_login"):
                S.public_view = "login"
                st.rerun()
            with st.container(border=True):
                st.markdown("### Reģistrēties THRUVIA")
                st.caption(
                    "Pilnībā automatizēta PZA apstrāde bez cilvēka iesaistes — jūsu finanšu datus neredz neviens cilvēks. "
                    "1. Pievienojat PZA un kontrolskaitļus → 2. Sistēma automātiski pārbauda atbilstību → 3. Izvēlaties Standarta vai Premium abonementu un uzreiz strādājat."
                )

                with st.expander(f"Plāni un cenas ar PVN 21% (Standarts {billing_cfg['std_mo_eur']} €/mēn. | Premium {billing_cfg['prem_mo_eur']} €/mēn.)", expanded=False):
                    pr1, pr2 = st.columns(2)
                    with pr1:
                        st.markdown(
                            f"**Standarts — {billing_cfg['std_mo_eur']} €/mēn.**  \n"
                            f"*Vai **{billing_cfg['std_yr_tot_eur']} €/gadā** (−15% atlaide, apmaksājot uzreiz par visu gadu)*  \n"
                            "• Galvenais TOC pārskats, KPI, Uzkrājošie, Grafiki  \n"
                            "• Scenāriju simulācija + Jauns produkts  \n"
                            "• Kontu struktūra, automātiskā noliktavas aptuvenā novērtēšana, PDF eksports"
                        )
                    with pr2:
                        st.markdown(
                            f"**Premium — {billing_cfg['prem_mo_eur']} €/mēn.**  \n"
                            f"*Vai **{billing_cfg['prem_yr_tot_eur']} €/gadā** (−15% atlaide, apmaksājot uzreiz par visu gadu)*  \n"
                            "• Viss no Standarta plāna +  \n"
                            "• Ventiļu sistēma (OE limiti), Investīcijas (I), ERP/manuālā Noliktava  \n"
                            "• MI Asistents (čats/balss), Virtuālā eksperta ieteikumi, Izmaiņu vēsture"
                        )
                    st.info(
                        f"**TOC eksperta individuālā apmācība (līdz 1h tiešsaistē) — {billing_cfg['train_eur']} €:** "
                        "palīdzība PZA sagatavošanā, primārā uzņēmuma analīze un **1 mēnesis Premium bez maksas**."
                    )

                with st.form("register_trial_form"):
                    r_col1, r_col2 = st.columns(2)
                    reg_company = r_col1.text_input("Uzņēmuma nosaukums *", placeholder="piem., SIA Mans Uzņēmums")
                    reg_contact = r_col1.text_input("Kontaktpersona (vārds, uzvārds) *", placeholder="piem., Jānis Bērziņš")
                    reg_email = r_col2.text_input("Darba e-pasts *", placeholder="janis@uznemums.lv")
                    reg_pw1 = r_col2.text_input("Izvēlieties paroli (vismaz 6 simboli) *", type="password")
                    reg_pw2 = st.text_input("Atkārtojiet paroli *", type="password")
                    reg_start_mode = st.radio(
                        "Kā vēlaties sākt?",
                        options=[
                            "Augšupielādēt sava uzņēmuma PZA automātiskajai pārbaudei",
                            f"Vispirms izpētīt {billing_cfg['trial_days']} dienu bezmaksas Demo versiju",
                        ],
                        index=0, key="reg_start_mode_radio",
                    )
                    reg_agree_terms = st.checkbox(
                        "Piekrītu THRUVIA Lietošanas noteikumiem un Privātuma politikai (VDAR), kā arī saprotu, ka sistēma ir informatīvs analīzes rīks. *",
                        value=False,
                    )
                    if st.form_submit_button("Izveidot profilu un turpināt →", type="primary", use_container_width=True):
                        rc, rcont, re_mail = reg_company.strip(), reg_contact.strip(), reg_email.strip()
                        if not rc or len(rc) < 2:
                            st.error("Lūdzu ievadiet uzņēmuma nosaukumu.")
                        elif not rcont or len(rcont) < 2:
                            st.error("Lūdzu ievadiet kontaktpersonas vārdu un uzvārdu.")
                        elif "@" not in re_mail or "." not in re_mail:
                            st.error("Lūdzu ievadiet derīgu darba e-pasta adresi.")
                        elif len(reg_pw1) < 6:
                            st.error("Parolei jābūt vismaz 6 simbolus garai.")
                        elif reg_pw1 != reg_pw2:
                            st.error("Ievadītās paroles nesakrīt.")
                        elif not reg_agree_terms:
                            st.error("Lūdzu apstipriniet piekrišanu juridiskajiem noteikumiem.")
                        else:
                            existing_names = {c["company_name"].strip().lower() for c in temp_store.list_all_companies_admin()}
                            if rc.lower() in existing_names or rc.lower() == "admin":
                                st.error("Šāds uzņēmuma profils jau pastāv.")
                            else:
                                now_iso = now_riga().strftime("%Y-%m-%dT%H:%M")
                                wants_pza = reg_start_mode.startswith("Augšupielādēt")
                                # SVARĪGI: jauns klients sākas ar PLAN:TRIAL un TIER:DEMO (nevis Premium vai Standarts!)
                                structured_n = build_structured_notes(
                                    plan_code="TRIAL", tier_code="DEMO", email=re_mail, trial_start_dt=now_iso,
                                    free_note="Jauns klients (pašreģistrācija)", onboard_status="SUBMIT_PZA" if wants_pza else "INTRO",
                                    contact_name=rcont, legal_ok_date=date.today().isoformat(), welcome_seen="0",
                                    reg_at=now_iso, last_login=now_iso, last_act=now_iso,
                                )
                                ok_reg, msg_reg = temp_store.create_or_update_company_admin(
                                    company_name=rc, password=reg_pw1, monthly_limit=10000, is_active=True, notes=structured_n, reset_usage=True
                                )
                                if ok_reg:
                                    S.authenticated, S.is_admin, S.active_profile, S.view_mode = True, False, rc, "workspace"
                                    S.nav_page, S.tutorial_track, S.tutorial_step, S.auto_loaded_latest = ("submit_pza" if wants_pza else "intro"), "basic", 1, False
                                    st.query_params["u"] = rc
                                    st.query_params["t"] = _make_auth_token(rc, False)
                                    st.rerun()
                                else:
                                    st.error(msg_reg)
                with st.expander("Lasīt Lietošanas noteikumus un Privātuma politiku (VDAR)"):
                    render_legal_documents_tabs(compact=True)

    render_app_footer_disclaimer()
    st.stop()


# ------------------------------------------------------------------ 2. ADMINISTRATORA PANELIS
admin_store = SupabaseProfileStore()

if S.get("is_admin", False) and S.get("view_mode") == "admin_panel":
    top_a1, top_a2 = st.columns([5, 1], vertical_alignment="center")
    top_a1.title("THRUVIA — Administratora panelis")
    top_a1.caption("TOC eksperta PZA pieprasījumi, tiešsaistes apmācību rezervācijas, klientu profili un klientu atbalsts.")
    if top_a2.button("Iziet", use_container_width=True):
        st.query_params.clear()
        S.clear()
        st.rerun()

    last_mail_info = S.get("last_approval_email_result")
    if last_mail_info:
        with st.container(border=True):
            (st.success if last_mail_info["sent"] else st.warning)(last_mail_info["msg"])
            if not last_mail_info["sent"] and last_mail_info.get("to_email"):
                mq = urllib.parse.urlencode({"subject": last_mail_info["subject"], "body": last_mail_info["body"]}, quote_via=urllib.parse.quote)
                st.link_button(f"Atvērt gatavu e-pastu ({last_mail_info['to_email']})", f"mailto:{last_mail_info['to_email']}?{mq}", type="primary")
            if st.button("Aizvērt paziņojumu", key="close_mail_notice"):
                S.pop("last_approval_email_result", None)
                st.rerun()

    companies = admin_store.list_all_companies_admin()
    enriched = []
    for c in companies:
        raw_n = c.get("notes")
        sub_st = parse_subscription_status(raw_n, trial_days=billing_cfg["trial_days"])
        onb_st = parse_onboarding_status(raw_n)
        c_copy = dict(c)
        c_copy.update({
            "plan_code": sub_st["code"], "tier": sub_st["display_tier"], "tier_code": sub_st["tier"], "plan_label": sub_st["label"],
            "expert_req": sub_st.get("expert_req", False), "demo_end_str": sub_st.get("demo_end_str", ""),
            "onboard_status": onb_st, "onboard_label": ONBOARD_LABELS_LV.get(onb_st, onb_st),
            "email": extract_note_field(raw_n, "EMAIL"), "contact": extract_note_field(raw_n, "CONTACT"),
            "reg_at": extract_note_field(raw_n, "REG_AT") or str(c.get("created_at") or "")[:16],
            "last_login": extract_note_field(raw_n, "LAST_LOGIN"), "last_act": extract_note_field(raw_n, "LAST_ACT"),
        })
        enriched.append(c_copy)

    pending_review_clients = [c for c in enriched if c["onboard_status"] == "PENDING_WAIT"]
    awaiting_pay_clients = [c for c in enriched if c["onboard_status"] == "AWAITING_PAYMENT"]
    n_paid_std = sum(1 for c in enriched if c["plan_code"] == "ACTIVE" and c["tier_code"] == "STANDARD" and c.get("is_active"))
    n_paid_prem = sum(1 for c in enriched if c["plan_code"] == "ACTIVE" and c["tier_code"] == "PREMIUM" and c.get("is_active"))
    mrr_eur = n_paid_std * billing_cfg["std_mo_val"] + n_paid_prem * billing_cfg["prem_mo_val"]
    all_support_tickets = collect_all_support_tickets_admin(admin_store)
    open_tickets_cnt = sum(1 for t in all_support_tickets if str(t.get("status", "Jauns")) != "Atrisināts")

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Klienti kopā", len(enriched))
    k2.metric("Eksperta PZA pieprasījumi", len(pending_review_clients))
    k3.metric("Gaida apmaksu", len(awaiting_pay_clients))
    k4.metric("Aktīvi (Std / Prem)", f"{n_paid_std} / {n_paid_prem}")
    k5.metric("Atbalsta & Apmācību pieteik.", open_tickets_cnt, delta=f"MRR: {fmt_num(mrr_eur)} €", delta_color="off")

    if pending_review_clients:
        st.markdown("---")
        st.subheader(f"1. TOC eksperta PZA pārbaudes pieprasījumi ({len(pending_review_clients)})")
        for pc in pending_review_clients:
            pc_name = pc["company_name"]
            pc_store = SupabaseProfileStore(company_name=pc_name)
            pending_files = [r for r in pc_store.list_reports() if str(r.get("file_name", "")).startswith("PENDING_PZA::")]
            latest_payload = None
            if pending_files:
                loaded_p = pc_store.load_report(pending_files[0]["id"])
                if loaded_p:
                    try:
                        latest_payload = json.loads(loaded_p.get("commentary") or "{}")
                    except Exception:
                        latest_payload = None

            with st.container(border=True):
                r1, r2, r3, r4 = st.columns([2.3, 1.35, 0.85, 0.85], vertical_alignment="center")
                r1.markdown(f"**{pc_name}** — `{pc['onboard_label']}`")
                r1.caption(f"Kontakts: {pc['contact'] or '—'} ({pc['email'] or 'Nav e-pasta'})")
                if latest_payload:
                    r1.caption(f"Fails: {latest_payload.get('filename')} ({latest_payload.get('size_kb', '?')} KB) | {latest_payload.get('user_note', '')}")
                if r2.button("Sakārtot un apstiprināt PZA", key=f"adm_direct_rev_{pc_name}", type="primary", use_container_width=True):
                    S.active_profile, S.view_mode, S.admin_reviewing_client, S.nav_page, S.auto_loaded_latest = pc_name, "workspace", pc_name, "ingest", False
                    for kc in ("result", "cls_df", "structure", "analysis", "fid", "clarifications_done", "loaded_report_meta", "ws_cfg_loaded_for"):
                        S.pop(kc, None)
                    if latest_payload and latest_payload.get("b64"):
                        S.preloaded_pza_name, S.preloaded_pza_bytes = latest_payload.get("filename", "klienta_PZA.xlsx"), base64.b64decode(latest_payload["b64"])
                    st.rerun()
                if latest_payload and latest_payload.get("b64"):
                    r3.download_button("Fails", data=base64.b64decode(latest_payload["b64"]), file_name=latest_payload.get("filename", "klienta_PZA.xlsx"), key=f"adm_dl_bak_{pc_name}", use_container_width=True)
                if r4.button("Noraidīt", key=f"adm_rej_tog_{pc_name}", use_container_width=True):
                    S[f"adm_rej_open_{pc_name}"] = not S.get(f"adm_rej_open_{pc_name}", False)

                if S.get(f"adm_rej_open_{pc_name}", False):
                    rej_msg = st.text_input("Iemesls klientam", placeholder="piem., Failā nav dalītas izejvielas no algām.", key=f"adm_rej_txt_{pc_name}")
                    if st.button("Nosūtīt noraidījumu", key=f"adm_rej_send_{pc_name}", type="primary"):
                        reason_s = rej_msg.strip() or "Iesniegtajā failā trūkst obligāto mēnešu vai izmaksu grupu."
                        update_company_onboarding_status(admin_store, pc_name, new_onboard_status="REJECTED_PZA", reject_reason=reason_s)
                        for pf in pending_files:
                            pc_store.delete_report(pf["id"])
                        ok_em, em_m, subj, body = send_approval_email_to_client(pc.get("email", ""), pc_name, pc.get("contact", ""), billing_cfg, rejected_reason=reason_s)
                        S.last_approval_email_result = {"sent": ok_em, "msg": em_m, "to_email": pc.get("email", ""), "subject": subj, "body": body}
                        S.pop(f"adm_rej_open_{pc_name}", None)
                        st.rerun()

    st.markdown("---")
    adm_tab_crm, adm_tab_sup, adm_tab_new, adm_tab_learn = st.tabs(["Klientu pārskats", f"Atbalsts & Apmācības ({open_tickets_cnt})", "Izveidot klientu", "MI Aģenta mācīšanās bāze"])

    with adm_tab_crm:
        if not enriched:
            st.info("Nav klientu.")
        else:
            st.dataframe(
                pd.DataFrame([{"Uzņēmums": c["company_name"], "Plāns": c["tier"], "Statuss": c["onboard_label"], "Abonements": c["plan_label"], "Reģistrēts": fmt_iso_dt_lv(c["reg_at"]), "Aktivitāte": fmt_iso_dt_lv(c["last_act"] or c["last_login"]), "API (€)": round(float(c.get("total_cost_eur") or 0.0), 2), "Aktīvs": bool(c.get("is_active", True))} for c in enriched]),
                use_container_width=True, hide_index=True,
            )
            target_client = st.selectbox("Izvēlieties klientu pārvaldībai", options=[c["company_name"] for c in enriched], key="adm_target_client_sel")
            qa1, qa2, qa3, qa4, qa5 = st.columns([1.1, 1.15, 1.15, 0.9, 0.7])
            if qa1.button("Atvērt vidi", type="primary", use_container_width=True, key="crm_open_ws"):
                S.active_profile, S.view_mode, S.nav_page, S.auto_loaded_latest = target_client, "workspace", "overview", False
                for kc in ("result", "cls_df", "loaded_report_meta", "ws_cfg_loaded_for"):
                    S.pop(kc, None)
                st.rerun()
            if qa2.button("Aktivizēt Standarts", use_container_width=True, key="crm_set_std"):
                update_company_onboarding_status(admin_store, target_client, new_onboard_status="APPROVED", new_plan_code="ACTIVE", new_tier_code="STANDARD", welcome_seen="0")
                st.rerun()
            if qa3.button("Aktivizēt Premium", use_container_width=True, key="crm_set_prem"):
                update_company_onboarding_status(admin_store, target_client, new_onboard_status="APPROVED", new_plan_code="ACTIVE", new_tier_code="PREMIUM", welcome_seen="0")
                st.rerun()
            if qa4.button("+5d Demo", use_container_width=True, key="crm_ext_trial"):
                update_company_onboarding_status(admin_store, target_client, new_onboard_status="TUTORIAL", new_plan_code="TRIAL", new_tier_code="DEMO", reset_trial_now=True)
                st.rerun()
            if qa5.button("Dzēst", use_container_width=True, key="crm_del_btn"):
                S.confirm_del_client = target_client
            if S.get("confirm_del_client") == target_client:
                st.warning(f"Dzēst profilu **{target_client}**?")
                dc1, dc2 = st.columns(2)
                if dc1.button("Jā, dzēst", type="primary", use_container_width=True, key="crm_del_yes"):
                    admin_store.delete_company_admin(target_client)
                    S.pop("confirm_del_client", None)
                    st.rerun()
                if dc2.button("Atcelt", use_container_width=True, key="crm_del_no"):
                    S.pop("confirm_del_client", None)
                    st.rerun()

    with adm_tab_sup:
        if not all_support_tickets:
            st.info("Pašlaik nav klientu pieteikumu.")
        else:
            for tk in all_support_tickets:
                tk_id, tk_comp, tk_st = tk.get("id", ""), tk.get("company", ""), tk.get("status", "Jauns")
                with st.container(border=True):
                    sc1, sc2 = st.columns([3.2, 1.0], vertical_alignment="center")
                    sc1.markdown(f"**[{tk.get('category', 'Jautājums')}] {tk.get('subject', '')}** — `{tk_st}`")
                    sc1.caption(f"{tk_comp} | {tk.get('contact') or '—'} ({tk.get('email') or '—'}) | {tk.get('ts', '—')}")
                    sc1.markdown(tk.get("message", ""))
                    if tk_st != "Atrisināts":
                        if sc2.button("Atrisināts", key=f"adm_res_tk_{tk_id}", type="primary", use_container_width=True):
                            c_st = SupabaseProfileStore(company_name=tk_comp)
                            meta_id = tk.get("_meta_rep_id")
                            if meta_id:
                                ld = c_st.load_report(meta_id)
                                if ld and ld.get("commentary"):
                                    cfg_m = _merge_workspace_cfg(json.loads(ld["commentary"]))
                                    for it_t in cfg_m.get("support_tickets", []):
                                        if it_t.get("id") == tk_id:
                                            it_t["status"] = "Atrisināts"
                                    c_st.update_report_commentary(meta_id, json.dumps(cfg_m, ensure_ascii=False))
                                    st.rerun()
                    else:
                        sc2.success("Atrisināts")

    with adm_tab_new:
        _, mid_nc, _ = st.columns([0.8, 1.8, 0.8])
        with mid_nc:
            with st.container(border=True):
                st.caption("Šeit varat izveidot jaunus uzņēmumu profilus (piem., Brabantia, EKJU, Azeron).")
                with st.form("admin_create_new_client_form"):
                    nc_name = st.text_input("Lietotājvārds / Uzņēmums *")
                    nc_contact = st.text_input("Kontaktpersona")
                    nc_email = st.text_input("E-pasts")
                    nc_pw = st.text_input("Parole *", type="password")
                    nc_tier = st.selectbox("Plāns", options=["PREMIUM", "STANDARD", "DEMO"])
                    nc_plan = st.selectbox("Statuss", options=["ACTIVE", "MANAGED", "TRIAL"])
                    nc_onb = st.selectbox("Posms", options=list(ONBOARD_LABELS_LV.keys()), index=list(ONBOARD_LABELS_LV.keys()).index("APPROVED"), format_func=lambda k: ONBOARD_LABELS_LV[k])
                    if st.form_submit_button("Izveidot klienta profilu", type="primary", use_container_width=True):
                        now_iso = now_riga().strftime("%Y-%m-%dT%H:%M")
                        packed_new = build_structured_notes(plan_code=nc_plan, tier_code=nc_tier, email=nc_email, trial_start_dt=now_iso, onboard_status=nc_onb, contact_name=nc_contact, reg_at=now_iso)
                        ok_a, msg_a = admin_store.create_or_update_company_admin(company_name=nc_name, password=nc_pw, monthly_limit=10000, is_active=True, notes=packed_new, reset_usage=True)
                        (st.success if ok_a else st.error)(msg_a)
                        if ok_a:
                            st.rerun()

    with adm_tab_learn:
        learned_rules = collect_global_admin_learning_rules(admin_store, max_rules=100)
        if not learned_rules:
            st.info("Vēl nav uzkrātu ekspertu labojumu.")
        else:
            st.dataframe(pd.DataFrame([{"Datums": r.get("ts", "—"), "Tips": r.get("kind", ""), "Konts": r.get("label", ""), "Sadaļa": r.get("path", ""), "Aģents": r.get("ai_suggested", ""), "Eksperts": r.get("target", "")} for r in learned_rules]), use_container_width=True, hide_index=True)
    st.stop()


# ------------------------------------------------------------------ 3. PROFILA IELĀDE + AUTOMĀTISKĀ STRIPE ABONEMENTA SINHRONIZĀCIJA
profile = SupabaseProfileStore(company_name=S.active_profile)

if "fy_start_month" not in S:
    S.fy_start_month = 1
if "fy_start_day" not in S:
    S.fy_start_day = 1
if "nav_page" not in S:
    S.nav_page = "overview"
if "hide_top_toolbar" not in S:
    S.hide_top_toolbar = False

cur_company_row = next((c for c in admin_store.list_all_companies_admin() if c["company_name"] == S.active_profile), {})
onboard_status = parse_onboarding_status(cur_company_row.get("notes"))
sub_info = parse_subscription_status(cur_company_row.get("notes"), trial_days=billing_cfg["trial_days"])
welcome_seen_flag = extract_note_field(cur_company_row.get("notes"), "WELCOME_SEEN")
S.onboard_status, S.subscription_info = onboard_status, sub_info
S.company_email = extract_note_field(cur_company_row.get("notes"), "EMAIL")
S.company_contact = extract_note_field(cur_company_row.get("notes"), "CONTACT")

# Automātiska aktivizācija pēc atgriešanās no Stripe Checkout
qp_paid, qp_sess, qp_tier, qp_plan = st.query_params.get("paid", ""), st.query_params.get("session_id", ""), st.query_params.get("tier", "").upper(), st.query_params.get("plan", "").lower()
if not S.get("is_admin", False) and qp_paid == "1":
    stripe_verified = False
    if billing_cfg["stripe_secret_key"] and qp_sess:
        stripe_verified, _ = verify_stripe_checkout_session(qp_sess, billing_cfg["stripe_secret_key"])
    elif "buy.stripe.com/test_" in (billing_cfg["stripe_standard_url"] + billing_cfg["stripe_premium_url"] + billing_cfg["stripe_training_url"] + billing_cfg["stripe_premium_annual_url"]):
        stripe_verified = True
    if stripe_verified:
        final_tier = "PREMIUM" if (qp_tier == "PREMIUM" or qp_plan == "training" or sub_info.get("expert_req")) else "STANDARD"
        update_company_onboarding_status(admin_store, S.active_profile, new_onboard_status="APPROVED", new_plan_code="ACTIVE", new_tier_code=final_tier, welcome_seen="0")
        send_approval_email_to_client(S.get("company_email", ""), S.active_profile, S.get("company_contact", ""), billing_cfg, for_payment_gate=False)
        for qp_del in ("paid", "plan", "tier", "session_id"):
            if qp_del in st.query_params:
                del st.query_params[qp_del]
        S.pop("stripe_sub_synced_for", None)
        S.manual_tutorial_active = False
        S.nav_page, S.auto_loaded_latest, S.stripe_just_activated = "overview", False, True
        st.rerun()

# Reāllaika Stripe abonementa sinhronizācija (atpazīst Standarts <-> Premium pārslēgšanu caur Customer Portal!)
live_stripe_sub = S.get("live_stripe_sub")
if not S.get("is_admin", False) and billing_cfg["stripe_secret_key"] and S.get("company_email") and S.get("stripe_sub_synced_for") != S.active_profile:
    live_stripe_sub = sync_stripe_subscription_for_email(S["company_email"], billing_cfg["stripe_secret_key"], billing_cfg)
    S["live_stripe_sub"] = live_stripe_sub
    S["stripe_sub_synced_for"] = S.active_profile
    if live_stripe_sub and sub_info["paid_access"] and live_stripe_sub["tier"] in ("STANDARD", "PREMIUM") and live_stripe_sub["tier"] != sub_info["tier"]:
        update_company_onboarding_status(admin_store, S.active_profile, new_tier_code=live_stripe_sub["tier"])
        cur_company_row = next((c for c in admin_store.list_all_companies_admin() if c["company_name"] == S.active_profile), cur_company_row)
        sub_info = parse_subscription_status(cur_company_row.get("notes"), trial_days=billing_cfg["trial_days"])
        S.subscription_info = sub_info

if not S.get("is_admin", False) and not S.get("session_act_logged", False):
    S.session_act_logged = True
    update_company_onboarding_status(admin_store, S.active_profile, mark_activity=True)

preview_demo_mode = bool(S.get("preview_demo_mode", False))
base_is_demo = (not S.get("is_admin", False)) and (
    (not sub_info["paid_access"])
    or (onboard_status in ("INTRO", "TUTORIAL", "DEMO_FREE", "SUBMIT_PZA", "PENDING_WAIT", "REJECTED_PZA", "AWAITING_PAYMENT"))
)
is_demo_mode = bool(base_is_demo or preview_demo_mode)
S.is_demo_mode = is_demo_mode

# Funkciju piekļuve vs reālais apmaksātais plāns (Demo laikā visi rīki izmēģināmi, bet plāns ir DEMO, nevis Premium!)
is_paid_premium = bool(sub_info["paid_access"] and sub_info["tier"] == "PREMIUM")
is_paid_standard = bool(sub_info["paid_access"] and sub_info["tier"] == "STANDARD")
is_premium_user = bool(S.get("is_admin", False) or is_demo_mode or is_paid_premium)
S.is_premium_user = is_premium_user

all_saved_items = profile.list_reports()
ws_cfg = load_workspace_cfg(profile, all_saved_items)
active_modules = ws_cfg["modules"]
overview_layers = ws_cfg.setdefault("overview_layers", {"valves": True, "investments": True, "warehouse": True})

if not is_premium_user:
    active_modules["valves"] = False
    active_modules["investments"] = False
    ws_cfg.setdefault("warehouse", {})["mode"] = "auto_s_tvc_avg"

fin_reports = [r for r in all_saved_items if not str(r.get("file_name", "")).startswith(("SIM::", "PENDING_PZA::", "META::"))]
sim_reports = [r for r in all_saved_items if str(r.get("file_name", "")).startswith("SIM::")]
saved_acc_count = profile.count_saved()

if is_demo_mode:
    if not S.get("demo_initialized", False) or S.get("loaded_report_meta", {}).get("file_name") != "DEMO::DATA_V3":
        demo_res, demo_acc = build_demo_company_data()
        S.result, S.loaded_account_details = apply_custom_row_order_to_result(demo_res), demo_acc
        S.loaded_report_meta = {"id": None, "report_name": "SIA Baltic Metal — Demo ražošana (2026. gads)", "file_name": "DEMO::DATA_V3"}
        S.current_report_id, S.has_unsaved_changes, S.demo_initialized = None, False, True
        for kc in ("cls_df", "analysis", "working_months_active", "working_period_preset"):
            S.pop(kc, None)
else:
    if S.get("demo_initialized", False):
        S.demo_initialized, S.auto_loaded_latest = False, False
        for kc in ("result", "loaded_report_meta", "working_months_active", "working_period_preset"):
            S.pop(kc, None)
    if not S.get("auto_loaded_latest", False):
        S.auto_loaded_latest = True
        if "result" not in S and fin_reports:
            ld_i = profile.load_report(fin_reports[0]["id"])
            if ld_i:
                S.result = apply_custom_row_order_to_result(strip_excluded_rows(LoadedReportResult(amounts=ld_i["amounts"], main=ld_i["main"], kpi=ld_i["kpi"], row_kinds=ld_i["row_kinds"], reconciliation=ld_i["reconciliation"], by_group={})))
                S.loaded_report_meta, S.current_report_id, S.has_unsaved_changes = ld_i, ld_i["id"], False
                comm_clean, acc_snap = unpack_commentary_and_account_details(ld_i.get("commentary"))
                S.loaded_account_details = acc_snap
                if comm_clean:
                    S.commentary = comm_clean
                else:
                    S.pop("commentary", None)


def ensure_shared_working_period(all_months: list[str], months_by_year: dict[int, list[str]]) -> tuple[list[str], list[str]]:
    preset_opts = [f"Visi mēneši ({len(all_months)} mēn.)"] + [f"{yr}. gads ({len(months_by_year[yr])} mēn.)" for yr in sorted(months_by_year.keys())]
    if len(all_months) > 12:
        preset_opts.append("Pēdējie 12 mēneši")
    if len(all_months) >= 6:
        preset_opts.extend(["Pirmie 6 mēneši", "Pēdējie 6 mēneši"])
    preset_opts.append("Manuāla mēnešu izlase")
    if "working_period_preset" not in S or S.working_period_preset not in preset_opts:
        S.working_period_preset = preset_opts[0]
    if "working_months_active" not in S or not set(S.working_months_active).issubset(set(all_months)) or not S.working_months_active:
        S.working_months_active = list(all_months)
    return preset_opts, S.working_months_active


# ------------------------------------------------------------------ PELDOŠAIS MI ASISTENTS LABAJĀ APAKŠĒJĀ STŪRĪ
def _render_assistant_popover_content(form_key: str) -> None:
    if not is_premium_user:
        st.markdown("#### THRUVIA MI Asistents (Premium)")
        st.info(f"MI Asistents (čats un balss jautājumi par jūsu finanšu datiem un TOC metodoloģiju) ir pieejams **Premium plānā ({billing_cfg['prem_mo_eur']} €/mēn.)**.")
        if st.button("Pārslēgties uz Premium →", key=f"asist_upg_{form_key}", type="primary", use_container_width=True):
            S.nav_page = "settings"
            st.rerun()
        return

    top_c1, top_c2 = st.columns([1.9, 1.1], vertical_alignment="center")
    top_c1.markdown("#### THRUVIA MI Asistents")
    top_c2.toggle("Plašāks logs", key=f"exp_tog_{form_key}", value=bool(S.get("assistant_expanded", False)), on_change=lambda: S.update(assistant_expanded=not S.get("assistant_expanded", False)))

    if "global_chat" not in S:
        S.global_chat = []

    chat_h = 460 if S.get("assistant_expanded", False) else 340
    with st.container(height=chat_h):
        if not S.global_chat:
            st.caption("Uzdodiet jebkuru jautājumu par sava uzņēmuma rādītājiem, TOC klasifikāciju (TVC vs OE), lūzuma punktu vai palūdziet sakārtot apakšgrupas.")
        else:
            if len(S.global_chat) > 2:
                with st.expander(f"Iepriekšējā sarakste ({len(S.global_chat) - 2} ziņas)", expanded=False):
                    for old_m in S.global_chat[:-2]:
                        st.markdown(f"**{'Jūs' if old_m['role'] == 'user' else 'Asistents'}:** {old_m['content']}")
                        st.markdown("---")
            st.markdown('<div id="toc-latest-qa-start"></div>', unsafe_allow_html=True)
            for msg in S.global_chat[-2:]:
                with st.chat_message(msg["role"]):
                    st.markdown(msg["content"])

            components.html(
                r"""
                <script>
                (function() {
                    function scrollChatToStart() {
                        const anchor = window.parent.document.getElementById('toc-latest-qa-start');
                        if (anchor) anchor.scrollIntoView({ behavior: 'smooth', block: 'start' });
                    }
                    setTimeout(scrollChatToStart, 90);
                    setTimeout(scrollChatToStart, 350);
                })();
                </script>
                """,
                height=0,
            )

    pending_act = S.get("pending_assistant_action")
    if pending_act:
        with st.container(border=True):
            st.markdown(f"**Apstipriniet darbību:**  \n{pending_act.get('summary', 'Veikt izmaiņas')}")
            ac_b1, ac_b2 = st.columns(2)
            if ac_b1.button("Apstiprināt", key=f"confirm_act_{form_key}", type="primary", use_container_width=True):
                _, msg_ex = execute_assistant_action(pending_act, profile)
                S.pop("pending_assistant_action", None)
                S.global_chat.append({"role": "assistant", "content": msg_ex})
                st.rerun()
            if ac_b2.button("Atcelt", key=f"cancel_act_{form_key}", use_container_width=True):
                S.pop("pending_assistant_action", None)
                st.rerun()

    with st.form(form_key, clear_on_submit=True):
        q_in = st.text_input("Jautājums", placeholder="Rakstiet savu jautājumu šeit...", label_visibility="collapsed")
        f_c1, f_c2 = st.columns([2.2, 1.0])
        sub_q = f_c1.form_submit_button("Sūtīt jautājumu", type="primary", use_container_width=True)
        clr_q = f_c2.form_submit_button("Notīrīt", use_container_width=True)
        if sub_q and q_in.strip():
            S.global_chat.append({"role": "user", "content": q_in.strip()})
            with st.spinner("Asistents analizē jūsu datus un gatavo atbildi..."):
                try:
                    ans, act_obj, t_tok, t_eur = ask_global_assistant(q_in.strip(), profile)
                    profile.log_api_usage(t_tok, t_eur)
                    if act_obj:
                        S.pending_assistant_action = act_obj
                except Exception as e:
                    ans = f"Kļūda: {e}"
            S.global_chat.append({"role": "assistant", "content": ans})
            st.rerun()
        if clr_q:
            S.global_chat = []
            S.pop("pending_assistant_action", None)
            st.rerun()

    if hasattr(st, "audio_input"):
        v_col1, v_col2 = st.columns([1.8, 1.2], vertical_alignment="bottom")
        asist_audio = v_col1.audio_input("Balss jautājums", key=f"asist_voice_{form_key}_{S.get('asist_audio_ver', 0)}")
        manual_voice_send = v_col2.button("Sūtīt balss ziņu", key=f"send_voice_always_{form_key}", type="primary", use_container_width=True)
        if asist_audio is not None:
            a_bytes = asist_audio.getvalue()
            a_hash = hashlib.md5(a_bytes).hexdigest()
            if S.get("last_asist_audio_hash") != a_hash or manual_voice_send:
                S["last_asist_audio_hash"] = a_hash
                with st.spinner("Atpazīst balsi un gatavo atbildi..."):
                    tq, ev = transcribe_wav_bytes_lv(a_bytes)
                    if tq:
                        S.global_chat.append({"role": "user", "content": tq})
                        try:
                            ans, act_obj, t_tok, t_eur = ask_global_assistant(tq, profile)
                            profile.log_api_usage(t_tok, t_eur)
                            if act_obj:
                                S.pending_assistant_action = act_obj
                        except Exception as e:
                            ans = f"Kļūda: {e}"
                        S.global_chat.append({"role": "assistant", "content": ans})
                        S["asist_audio_ver"] = S.get("asist_audio_ver", 0) + 1
                        st.rerun()
                    elif ev:
                        st.warning(ev)


def render_floating_assistant_widget() -> None:
    if S.nav_page in ("intro", "submit_pza") and not S.get("is_admin", False):
        return
    with st.container():
        st.markdown('<div class="float-asist-marker"></div>', unsafe_allow_html=True)
        with st.popover("✦ MI Asistents"):
            _render_assistant_popover_content("float_asist_form")


# ------------------------------------------------------------------ 4. MODERNA AUGŠĒJĀ RĪKJOSLA
if is_demo_mode and not preview_demo_mode:
    pza_nav_lbl = "Apmaksāt un atvērt PZA" if onboard_status == "AWAITING_PAYMENT" else "Pievienot savu PZA"
    PRIMARY_NAV = {"overview": "Pārskats (Demo)", "simulation": "Scenāriju simulācija (Demo)", "accounts_explorer": "Kontu struktūra (Demo)", "submit_pza": pza_nav_lbl}
elif preview_demo_mode:
    PRIMARY_NAV = {"overview": "Pārskats (Demo)", "simulation": "Scenāriju simulācija (Demo)", "accounts_explorer": "Kontu struktūra (Demo)"}
else:
    PRIMARY_NAV = {"overview": "Pārskats", "simulation": "Scenāriju simulācija", "accounts_explorer": "Kontu struktūra", "archive": "Atskaites un Simulācijas", "ingest": "+ Jauns PZA"}

active_rep_label = S.loaded_report_meta.get("report_name") if S.get("loaded_report_meta") else ("Jauns aprēķins" if "result" in S else "Nav izvēlēta")
_top_period_span = ""
if S.get("result") is not None:
    _am_cols = [c for c in S.result.amounts.columns if not any(w in c.upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))]
    _sel_cols = [m for m in _am_cols if m in S.get("working_months_active", _am_cols)] or _am_cols
    _top_period_span = fmt_period_span(_sel_cols)

unsaved_badge_html = '<span class="unsaved-pill">Nesaglabātas izmaiņas</span>' if (S.get("has_unsaved_changes") and not is_demo_mode) else ""
demo_badge_html = '<span class="demo-pill">DEMO</span>' if is_demo_mode else ""
tier_badge_html = "" if (is_demo_mode or S.get("is_admin", False)) else ('<span class="tier-pill-prem">PREMIUM</span>' if is_paid_premium else '<span class="tier-pill-std">STANDARTS</span>')
trial_badge_html = f'<span class="trial-pill">Demo atlicis: {sub_info["time_left_str"]}</span>' if (sub_info["code"] == "TRIAL" and sub_info.get("time_left_str") and not preview_demo_mode) else ""


def _build_module_status_tray_html() -> str:
    chips = []
    res_now = S.get("result")
    all_m_now = [c for c in res_now.amounts.columns if not any(w in c.upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))] if res_now is not None else []
    sel_m_now = [m for m in all_m_now if m in S.get("working_months_active", all_m_now)] or all_m_now
    if active_modules.get("valves") and is_premium_user:
        if res_now is not None and sel_m_now:
            v_s = compute_valves_summary(res_now.amounts, res_now.row_kinds, sel_m_now, ws_cfg.get("valves", {}))
            chips.append(f'<span class="mod-chip mod-chip-alert"><span class="mod-dot mod-dot-red"></span>Ventiļi · {v_s["exceeded_count"]}</span>' if v_s["exceeded_count"] > 0 else '<span class="mod-chip"><span class="mod-dot mod-dot-green"></span>Ventiļi</span>')
        else:
            chips.append('<span class="mod-chip"><span class="mod-dot mod-dot-green"></span>Ventiļi</span>')
    if active_modules.get("investments") and is_premium_user:
        chips.append('<span class="mod-chip">Investīcijas</span>')
    if active_modules.get("warehouse"):
        chips.append('<span class="mod-chip">Noliktava</span>')
    return f'<div class="status-tray">{"".join(chips)}</div>' if chips else ""


def _render_modules_popover_content(key_sfx: str) -> None:
    st.markdown("**Papildmoduļi (TOC)**")
    changed_mod = False
    if is_premium_user:
        for m_key, m_lbl, m_help in (
            ("valves", "Ventiļu sistēma (OE limiti)", "Uzstādiet OE mēneša limitus un redziet statusu krāsās tabulā un PDF."),
            ("investments", "Investīcijas (I — ārpus OE)", "Atdaliet CAPEX/iekārtu ieguldījumus no OE (1 rinda zem tabulas)."),
            ("warehouse", "Noliktavas novērtēšana un atlikumi (I)", "Automātiskā aptuvenā novērtēšana, manuālā ievade vai ERP fails."),
        ):
            old_v = bool(active_modules.get(m_key, False))
            new_v = st.toggle(m_lbl, value=old_v, help=m_help, key=f"mod_tog_{m_key}_{key_sfx}")
            if new_v != old_v:
                active_modules[m_key] = new_v
                if new_v:
                    overview_layers[m_key] = True
                append_audit_event(profile, "Moduļi", m_lbl, "Ieslēgts" if old_v else "Izslēgts", "Ieslēgts" if new_v else "Izslēgts", persist=False)
                changed_mod = True
    else:
        old_w = bool(active_modules.get("warehouse", False))
        new_w = st.toggle("Automātiskā noliktavas aptuvenā novērtēšana (Standarts)", value=old_w, key=f"mod_tog_wh_std_{key_sfx}")
        if new_w != old_w:
            active_modules["warehouse"] = new_w
            if new_w:
                overview_layers["warehouse"] = True
            changed_mod = True
        st.caption(f"Ventiļu sistēma, Investīcijas (I), ERP/manuālā noliktava un Izmaiņu vēsture ir pieejami **Premium plānā ({billing_cfg['prem_mo_eur']} €/mēn.)**.")
        if st.button("Pārslēgties uz Premium →", key=f"mod_upg_prem_{key_sfx}", type="primary", use_container_width=True):
            S.nav_page = "settings"
            st.rerun()

    if changed_mod:
        save_workspace_cfg(profile, ws_cfg)
        st.rerun()

    if is_premium_user:
        st.markdown("---")
        if st.button(f"Izmaiņu vēsture ({len(ws_cfg.get('audit_log', []))})", key=f"mod_to_audit_{key_sfx}", use_container_width=True):
            S.nav_page = "audit_log"
            st.query_params["p"] = "audit_log"
            st.rerun()


def _render_account_menu_popover(key_sfx: str) -> None:
    st.markdown(f"**{S.active_profile}**")
    st.caption(sub_info["label"])
    st.markdown("---")
    st.caption("Interaktīvā apmācība:")
    if st.button("1. Pamatapmācība (6 soļi)", key=f"acc_menu_tut1_{key_sfx}", use_container_width=True):
        S.manual_tutorial_active, S.tutorial_track, S.tutorial_step, S.nav_page = True, "basic", 1, "overview"
        st.rerun()
    if st.button("2. Papildu apmācība (4 soļi)", key=f"acc_menu_tut2_{key_sfx}", use_container_width=True):
        S.manual_tutorial_active, S.tutorial_track, S.tutorial_step, S.nav_page = True, "advanced", 1, "overview"
        st.rerun()
    if not base_is_demo:
        if not preview_demo_mode:
            if st.button("Apskatīt Demo piemēru", key=f"acc_menu_demo_on_{key_sfx}", use_container_width=True):
                S.preview_demo_mode, S.nav_page = True, "overview"
                st.rerun()
        else:
            if st.button("Atgriezties pie saviem datiem", key=f"acc_menu_demo_off_{key_sfx}", type="primary", use_container_width=True):
                S.preview_demo_mode, S.manual_tutorial_active, S.nav_page = False, False, "overview"
                st.rerun()
    st.markdown("---")
    if st.button("Rēķini", key=f"acc_menu_inv_{key_sfx}", use_container_width=True):
        S.nav_page = "invoices"
        st.query_params["p"] = "invoices"
        st.rerun()
    if st.button("Klientu atbalsts / Sūdzības", key=f"acc_menu_sup_{key_sfx}", use_container_width=True):
        S.nav_page = "support"
        st.query_params["p"] = "support"
        st.rerun()
    if is_premium_user:
        if st.button("Izmaiņu vēsture", key=f"acc_menu_aud_{key_sfx}", use_container_width=True):
            S.nav_page = "audit_log"
            st.query_params["p"] = "audit_log"
            st.rerun()
    if st.button("Uzstādījumi un Abonements", key=f"acc_menu_set_{key_sfx}", use_container_width=True):
        S.nav_page = "settings"
        st.query_params["p"] = "settings"
        st.rerun()
    if S.get("is_admin", False):
        if st.button("Administratora panelis", key=f"acc_menu_adm_{key_sfx}", type="primary", use_container_width=True):
            S.view_mode, S.preview_demo_mode, S.manual_tutorial_active = "admin_panel", False, False
            S.pop("admin_reviewing_client", None)
            st.rerun()
    st.markdown("---")
    if st.button("Iziet no sistēmas", key=f"acc_menu_out_{key_sfx}", use_container_width=True):
        st.query_params.clear()
        S.clear()
        st.rerun()


if (
    not S.get("is_admin", False)
    and (sub_info["expired"] or (onboard_status in ("AWAITING_PAYMENT", "REJECTED_PZA") and not sub_info["paid_access"]))
    and S.nav_page not in ("submit_pza", "settings", "about", "support", "invoices")
):
    S.nav_page = "submit_pza"
elif not S.get("is_admin", False) and onboard_status == "INTRO" and not sub_info["expired"] and S.nav_page not in ("about", "settings", "submit_pza", "support", "invoices"):
    S.nav_page = "intro"

status_tray_html = _build_module_status_tray_html()
active_mod_cnt = sum(1 for k, v in active_modules.items() if v and (is_premium_user or k == "warehouse"))
mod_btn_lbl = f"Moduļi ({active_mod_cnt})" if active_mod_cnt > 0 else "Moduļi"
period_html_seg = f'<span class="top-period-text">· &nbsp;Periods: <b>{_top_period_span}</b></span>' if _top_period_span else ""

with st.container():
    st.markdown('<div class="sticky-nav-marker"></div>', unsafe_allow_html=True)
    if S.nav_page == "intro" or (sub_info["expired"] and not S.get("is_admin", False)):
        ih1, ih2, ih3 = st.columns([4.4, 1.0, 0.95], vertical_alignment="center")
        ih1.markdown(f'<div class="top-brand-wrap"><div class="top-brand-row1"><span class="top-brand-title">THRUVIA</span>{trial_badge_html}</div><div class="top-brand-row2"><span class="top-client-name">{S.active_profile}</span></div></div>', unsafe_allow_html=True)
        if ih2.button("Par THRUVIA", key="top_about_min_btn", use_container_width=True):
            S.nav_page = "about"
            st.rerun()
        with ih3:
            with st.popover("Profils", use_container_width=True):
                _render_account_menu_popover("intro")
    elif S.hide_top_toolbar:
        c_tm, col_mm, col_pm, col_ar = st.columns([4.6, 0.95, 0.9, 0.35], vertical_alignment="center")
        c_tm.markdown(f'<div class="top-brand-row1"><span class="top-brand-title" style="font-size:20px;">THRUVIA</span><span class="top-client-name" style="font-size:14.5px;">{S.active_profile}</span>{status_tray_html}</div>', unsafe_allow_html=True)
        with col_mm:
            st.markdown('<div class="nav-tool-mod"></div>', unsafe_allow_html=True)
            with st.popover(mod_btn_lbl, use_container_width=True):
                _render_modules_popover_content("min")
        with col_pm:
            with st.popover("Profils", use_container_width=True):
                _render_account_menu_popover("min")
        if col_ar.button("▼", help="Rādīt rīkjoslu", use_container_width=True):
            S.hide_top_toolbar = False
            st.rerun()
    else:
        hdr_left, hdr_mod, hdr_sp, hdr_about, hdr_prof, hdr_arr = st.columns([4.15, 1.0, 0.14, 1.0, 0.92, 0.35], vertical_alignment="center")
        hdr_left.markdown(
            f'<div class="top-brand-wrap">'
            f'<div class="top-brand-row1"><span class="top-brand-title">THRUVIA</span>{tier_badge_html}{demo_badge_html}{unsaved_badge_html}{trial_badge_html}</div>'
            f'<div class="top-brand-row2"><span class="top-client-name">{S.active_profile}</span>{period_html_seg}</div>'
            f'{status_tray_html}</div>',
            unsafe_allow_html=True,
        )
        with hdr_mod:
            st.markdown('<div class="nav-tool-mod"></div>', unsafe_allow_html=True)
            with st.popover(mod_btn_lbl, use_container_width=True):
                _render_modules_popover_content("full")
        hdr_sp.markdown('<div style="height:28px; border-left:1px solid rgba(148,163,184,0.28); margin:0 auto; width:1px;"></div>', unsafe_allow_html=True)
        if hdr_about.button("Par THRUVIA", key="top_about_btn", type=("primary" if S.nav_page == "about" else "secondary"), use_container_width=True):
            S.nav_page = "about"
            st.rerun()
        with hdr_prof:
            with st.popover("Profils", use_container_width=True):
                _render_account_menu_popover("full")
        if hdr_arr.button("▲", help="Paslēpt rīkjoslu", use_container_width=True):
            S.hide_top_toolbar = True
            st.rerun()

        st.markdown('<div class="nav-divider-line"></div>', unsafe_allow_html=True)
        nav_widths = [1.05, 1.35, 1.2, 1.35] if (is_demo_mode and not preview_demo_mode) else ([1.2, 1.4, 1.2] if preview_demo_mode else [1.0, 1.25, 1.15, 1.35, 1.05])
        nav_cols = st.columns(nav_widths)
        for idx_n, (n_key, n_label) in enumerate(PRIMARY_NAV.items()):
            if nav_cols[idx_n].button(n_label, key=f"top_nav_{n_key}", type=("primary" if S.nav_page == n_key else "secondary"), use_container_width=True):
                S.nav_page = n_key
                st.query_params["p"] = n_key
                st.rerun()

if preview_demo_mode and not base_is_demo:
    pd_c1, pd_c2 = st.columns([3.4, 1.2], vertical_alignment="center")
    pd_c1.info("**Demo piemēra priekšskatījums (SIA Baltic Metal).** Jūsu īstie dati ir drošībā.")
    if pd_c2.button("← Atgriezties pie saviem datiem", type="primary", use_container_width=True, key="exit_demo_preview_bar"):
        S.preview_demo_mode, S.manual_tutorial_active, S.nav_page = False, False, "overview"
        st.rerun()


# ------------------------------------------------------------------ 5. ADMIN EKSPERTA PĀRBAUDES JOSLA
def finalize_admin_pza_approval(client_name: str, client_store: SupabaseProfileStore, direct_activate: bool = False) -> None:
    if direct_activate:
        update_company_onboarding_status(admin_store, client_name, new_onboard_status="APPROVED", new_plan_code="ACTIVE", new_tier_code="PREMIUM", welcome_seen="0", mark_pza_approved=True, expert_req="1")
    else:
        update_company_onboarding_status(admin_store, client_name, new_onboard_status="AWAITING_PAYMENT", welcome_seen="0", mark_pza_approved=True, expert_req="1", reject_reason="")
    for pf in client_store.list_reports():
        if str(pf.get("file_name", "")).startswith("PENDING_PZA::"):
            client_store.delete_report(pf["id"])
    ok_em, em_m, subj, body = send_approval_email_to_client(S.get("company_email", ""), client_name, S.get("company_contact", ""), billing_cfg, for_payment_gate=(not direct_activate))
    S.last_approval_email_result = {"sent": ok_em, "msg": em_m, "to_email": S.get("company_email", ""), "subject": subj, "body": body}
    S.pop("admin_reviewing_client", None)
    S.view_mode = "admin_panel"
    st.rerun()


if S.get("is_admin", False) and onboard_status == "PENDING_WAIT":
    with st.container(border=True):
        ar1, ar2, ar3 = st.columns([2.5, 1.6, 0.9], vertical_alignment="center")
        ar1.markdown(f"**TOC eksperta PZA pārbaude (`{S.active_profile}`):** Pēc sakārtošanas apstipriniet — klientam atvērsies apmaksas solis.")
        if ar2.button("Apstiprināt struktūru (Atvērt apmaksai)", type="primary", use_container_width=True, key="adm_bar_approve_now"):
            finalize_admin_pza_approval(S.active_profile, profile, direct_activate=False)
        if ar3.button("← Admin panelis", use_container_width=True, key="adm_bar_back"):
            S.pop("admin_reviewing_client", None)
            S.view_mode = "admin_panel"
            st.rerun()


# ------------------------------------------------------------------ 6. SAGAIDĪŠANA PĒC AKTIVIZĒŠANAS
if not S.get("is_admin", False) and onboard_status == "APPROVED" and sub_info["paid_access"] and (welcome_seen_flag == "0" or S.pop("stripe_just_activated", False)) and S.nav_page not in ("about", "support", "invoices"):
    st.markdown(
        f'<div class="welcome-approved-box"><div style="font-size:17px; font-weight:700; color:#065F46; margin-bottom:6px;">Jūsu THRUVIA profils ir aktīvs!</div>'
        f'<div style="font-size:13.5px; color:#064E3B; line-height:1.55;">Jūsu PZA pārskats un visi izvēlētā plāna rīki tagad ir gatavi darbam. Ikmēneša rēķini pieejami sadaļā <i>Profils → Rēķini</i>.<br>• <b>Abonements:</b> {sub_info["label"]} (līdz {MAX_PZA_PER_MONTH} PZA mēnesī).</div></div>',
        unsafe_allow_html=True,
    )
    wc1, wc2, _ = st.columns([1.4, 1.6, 2.0])
    if wc1.button("Sapratu, sākt darbu", type="primary", use_container_width=True, key="btn_welcome_ack"):
        S.manual_tutorial_active = False
        update_company_onboarding_status(admin_store, S.active_profile, "APPROVED", welcome_seen="1")
        st.rerun()
    if wc2.button("Iziet Pamatapmācību uz saviem datiem", use_container_width=True, key="btn_welcome_tut"):
        update_company_onboarding_status(admin_store, S.active_profile, "APPROVED", welcome_seen="1")
        S.manual_tutorial_active, S.tutorial_track, S.tutorial_step, S.nav_page = True, "basic", 1, "overview"
        st.rerun()


# ------------------------------------------------------------------ 7. DIVU DAĻU APMĀCĪBA (GAIŠAS CITAS LAPAS + PRECĪZAS POGAS + SOĻA SĀKUMA RITINĀŠANA)
TUTORIAL_BASIC = [
    {
        "step": 1, "page": "overview", "focus": "period",
        "title": "1. solis — Darba periods, mēnešu izlase un PDF eksports",
        "html": (
            "<i>Pēc jūsu uzņēmuma PZA iesniegšanas šeit redzēsiet tieši šādu darba vidi ar saviem datiem. Vizualizācijas nolūkos apmācībā tiek izmantoti demo cipari neīstam ražošanas uzņēmumam SIA Baltic Metal.</i>"
            "<ul>"
            "<li><b>Ko darīsiet šajā joslā:</b> izvēlēsieties aktīvo darba periodu (piem., visu gadu, 6 mēnešus vai manuālu izlasi) — tas automātiski pārnesīsies arī uz Scenāriju simulāciju.</li>"
            "<li><b>Ko iegūsiet ar PDF eksportu:</b> vienā klikšķī sagatavosiet tīru A4 vadības pārskatu ar katru tabulu savā lapā. Ja periodā būs vairāk par 12 mēnešiem, sistēma pati piedāvās sadalīt to 2 PDF failos, lai uz lapas būtu skaidri redzami visi cipari.</li>"
            "<li><b>Ikmēneša atjaunošana:</b> katru nākamo mēnesi sadaļā <i>+ Jauns PZA</i> varēsiet pievienot jauno mēnesi (gan failu par vienu mēnesi, gan visus mēnešus plus jauno).</li>"
            "</ul>"
        ),
    },
    {
        "step": 2, "page": "overview", "focus": "main",
        "title": "2. solis — Galvenā TOC finanšu tabula: 5 skaidri pamatbloki",
        "html": (
            "<i>Pēc PZA iesniegšanas šajā tabulā redzēsiet sava uzņēmuma datus — 5 galvenie TOC bloki nemainās, bet to apakšgrupas automātiski veidosies saskaņā ar jūsu PZA struktūru (PZA sagatavošanas ieteikumus redzēsiet pirms faila augšupielādes).</i>"
            "<ul>"
            "<li><b>1. S — Ieņēmumi (Sales, dzeltena):</b> visa realizācijas nauda no klientiem (ar jūsu ieņēmumu apakšgrupām).</li>"
            "<li><b>2. TVC — Pilnībā mainīgās izmaksas (Truly Variable Costs, brūna):</b> izmaksas, kas konkrēti attiecas uz katru pārdoto produktu (izejvielas pēc BOM, iepakojums un konkrētās preces tiešā piegāde).</li>"
            "<li><b>3. T — Caurlaidība (Throughput = S − TVC, zila):</b> jaunā nauda, ko uzņēmums nopelna pēc TVC segšanas.</li>"
            "<li><b>4. OE — Uzturēšanas izmaksas (Operating Expenses, persiku):</b> Vērtību radošā un Atbalsta personāla algas, telpas, mārketings, IT un serviss.</li>"
            "<li><b>5. NP — TOC Neto peļņa (Net Profit = T − OE, zaļa):</b> reālais operatīvais rezultāts bez nolietojuma un uzkrājumiem.</li>"
            "</ul>"
        ),
    },
    {
        "step": 3, "page": "overview", "focus": "kpi",
        "title": "3. solis — Produktivitātes un atdeves rādītāji (RATIO)",
        "html": (
            "Šī tabula tulko eiro summas skaidros vadības koeficientos, lai sekundes laikā redzētu uzņēmuma efektivitāti:"
            "<ul>"
            "<li><b>PR = T / OE (Produktivitāte):</b> parāda, <b>cik eiro Caurlaidības uzņēmums saņem pretī par katru 1 €, kas ieguldīts uzturēšanas izmaksās (OE)</b>. &lt; 1.00 = zaudējumi; 1.00–1.14 = neliela drošības rezerve; <b>≥ 1.15</b> = stabila, veselīga peļņa.</li>"
            "<li><b>T% = T / S:</b> cik procentu no katra apgrozījuma eiro paliek uzņēmumā pēc TVC segšanas.</li>"
            "<li><b>Darbinieku produktivitāte (Eiro Sales / Eiro algas):</b> parāda, cik eiro pārdošanas ģenerē katrs darba algās iztērētais eiro — atsevišķi <b>Atbalsta personālam</b> un <b>Vērtību radošajam personālam</b>. Tas ļauj ieraudzīt, kā darbinieku slodze un atdeve tieši iespaido visa uzņēmuma rezultātus un vai algu pieaugums nes līdzi pārdošanas kāpumu.</li>"
            "</ul>"
        ),
    },
    {
        "step": 4, "page": "overview", "focus": "cum",
        "title": "4. solis — Uzkrājošie rādītāji (sezonalitātes izlīdzināšana)",
        "html": (
            "Reālā uzņēmumā <b>mēneši stipri svārstās un ir sezonalitāte</b> (piem., vājāki klusās sezonas mēneši vai lielāki iepirkumi):"
            "<ul>"
            "<li><b>Ko iegūsiet šeit:</b> katrs mēnesis tiek pieskaitīts iepriekšējiem kopš jūsu finanšu gada sākuma, izlīdzinot īstermiņa svārstības.</li>"
            "<li>Uzreiz redzams, kā gada gaitā krājas <b>S</b>, <b>T</b> un <b>NP</b>, neļaujot vienam izcilam vai vājam mēnesim maldināt vadības lēmumus.</li>"
            "</ul>"
        ),
    },
    {
        "step": 5, "page": "overview", "focus": "charts",
        "title": "5. solis — Dinamikas grafiki un Virtuālā eksperta ieteikumi",
        "html": (
            "<ul>"
            "<li><b>Dinamikas grafiki:</b> skatieties uz attālumu starp <b>zilo līniju (T)</b> un <b>persiku līniju (OE)</b> — jo augstāk T virs OE, jo lielāka peļņa. Augšā pa labi pārslēdzams uz <i>Uzkrājošie rādītāji</i>.</li>"
            "<li><b>Virtuālā eksperta ieteikumi (zem grafikiem, Premium):</b> nospiežot pogu (sagatavošana var aizņemt 15–30 sek.), sistēma sniedz pārskatāmu analīzi par lūzuma punktiem, drošības griestiem (<b>S</b> un <b>OE</b>) un galvenajām svārstībām.</li>"
            "</ul>"
        ),
    },
    {
        "step": 6, "page": "simulation", "focus": "sim_all",
        "title": "6. solis — Scenāriju simulācija, Jauns produkts un Simulācijas PDF",
        "html": (
            "Šī ir jūsu vadības lēmumu smilšu kaste — <b>šeit ar saviem cipariem un izvēlēto periodu varat brīvi simulēt lēmumus un tos saglabāt, neuztraucoties par pamatdatu maiņu</b>:"
            "<ul>"
            "<li><b>1. Aprakstiet tekstā vai balsī</b> (piem., 'Paceļam cenas par 5% un mārketingu +10 000 €') — vai <b>2. labojiet manuāli tabulā</b> (pie % var rakstīt gan <code>10</code>, gan <code>10%</code>).</li>"
            "<li><b>3. Pievienojiet Jaunu produktu / projektu</b> atsevišķās rindās un uzreiz redziet ietekmi uz kopējo peļņu <b>NP</b> un <b>PR</b>.</li>"
            "<li><b>4. Saglabājiet simulāciju arhīvā</b> vai lejupielādējiet to kā <b>PDF</b>.</li>"
            "</ul>"
        ),
    },
]

TUTORIAL_ADVANCED = [
    {
        "step": 1, "page": "overview", "focus": "modules",
        "title": "1. solis — Papildmoduļi: kā tos ieslēgt, ko katrs dara un kā mainīt",
        "html": (
            "Augšējā rīkjoslā nospiediet zaļo pogu <b>Moduļi</b> — tur ar vienu slēdzi varat ieslēgt vai izslēgt 3 vadības rīkus (tiklīdz moduli ieslēgsiet, pārskatā parādīsies tā cilne un pārskatāmā rinda/krāsas):"
            "<ul>"
            "<li><b>1. Ventiļu sistēma (OE limiti, Premium):</b> ļauj uzlikt ikmēneša izdevumu griestus katrai OE pozīcijai (arī uz priekšu nākamajiem 3–12 mēnešiem). Atveriet cilni <i>Ventiļi</i>, salīdziniet mēneša vidējo faktu ar limitu un ierakstiet savus limitus — galvenajā tabulā un PDF skaitļi automātiski iekrāsosies zaļi (normā) vai sarkani (pārsniegts).</li>"
            "<li><b>2. Investīcijas (I — ārpus OE, Premium):</b> vienreizēji iekārtu vai attīstības pirkumi nedrīkst kropļot ikmēneša OE. Cilnē <i>Investīcijas</i> varat pievienot CAPEX pirkumus vai pārvietot kontus no PZA, bet galvenajā pārskatā tie parādīsies vienā kompaktā rindā zem tabulas.</li>"
            "<li><b>3. Noliktava (I):</b> Standarta plānā darbojas <b>automātiskā noliktavas aptuvenā novērtēšana</b> (1 kompakta rinda zem tabulas bez papildu ievades). Premium plānā cilnē <i>Noliktava</i> varat pārslēgties uz precīzu manuālo ievadi pa kategorijām (Izejvielas, WIP, Gatavā produkcija) vai augšupielādēt ERP Excel/CSV failu un sekot krājumu dienām.</li>"
            "</ul>"
        ),
    },
    {
        "step": 2, "page": "accounts_explorer", "focus": "accounts_why",
        "title": "2. solis — Kontu struktūra (1/2): kas slēpjas zem tabulas rindām",
        "html": (
            "Šajā sadaļā vienmēr redzat katru konkrēto PZA kontu un tā summas pa mēnešiem, kas veido jūsu 5 pamatblokus:"
            "<ul>"
            "<li><b>Kāpēc šī sadaļa ir svarīga:</b> varat pārliecināties, ka visi konti ir nonākuši pareizajā TOC grupā (piem., materiāli pie TVC, bet algas un telpas pie OE).</li>"
            "<li><b>Svarīgs brīdinājums:</b> pašam pārvietojot kontus starp lielajām TOC grupām (<b>S</b>, <b>TVC</b>, <b>OE</b>), mainās Caurlaidība (<b>T%</b>), produktivitāte (<b>PR</b>) un simulāciju rezultāti — pirms lielās grupas maiņas iesakām pārliecināties pie MI Asistenta.</li>"
            "</ul>"
        ),
    },
    {
        "step": 3, "page": "accounts_explorer", "focus": "accounts_tools",
        "title": "3. solis — Kontu struktūra (2/2): 4 darbību pogas tieši zem rīkjoslas",
        "html": (
            "Tieši zem augšējās rīkjoslas redzat 4 pārskatāmas darbību pogas kontu pielāgošanai jūsu uzņēmuma valodai:"
            "<ul>"
            "<li><b>Pārvietot kontus:</b> pārlieciet vienu vai vairākus kontus uz citu apakšgrupu (vai uz Investīcijām / Neiekļautajiem).</li>"
            "<li><b>Apvienot apakšgrupas / Izveidot jaunu / Pārdēvēt:</b> apvienojiet sīkas rindas, izdaliet sev būtisku izdevumu grupu vai pārdēvējiet rindas nosaukumu. Pēc izmaiņām varat saglabāt skatu kā jaunu versiju.</li>"
            "</ul>"
        ),
    },
    {
        "step": 4, "page": "overview", "focus": "assistant",
        "title": "4. solis — MI Asistents, Rēķini, Ikmēneša PZA un Standarts vs Premium",
        "html": (
            "Noslēdzošais solis — viss svarīgākais ikdienas darbam:"
            "<ul>"
            "<li><b>Peldošais MI Asistents (labajā apakšējā stūrī, Premium):</b> atverams jebkurā darba lapā tekstā vai balsī, lai analizētu jūsu skaitļus vai pārbaudītu TOC loģiku.</li>"
            "<li><b>Ikmēneša PZA (+ Jauns PZA) un Rēķini (Profils → Rēķini):</b> katru mēnesi pievienojiet jauno PZA (1 mēnesis vai visi mēneši + jaunais), bet visus apmaksātos PDF rēķinus atradīsiet sadaļā <i>Profils → Rēķini</i>.</li>"
            "<li>Zemāk redzams pilns <b>Standarts vs Premium</b> salīdzinājums:</li>"
            "</ul>"
        ),
    },
]

tut_active_focus: str | None = None
tut_active_cfg: dict | None = None
tut_track = str(S.get("tutorial_track") or "basic")
if tut_track not in ("basic", "advanced"):
    tut_track = "basic"
active_tut_list = TUTORIAL_BASIC if tut_track == "basic" else TUTORIAL_ADVANCED
tut_track_lbl = "PAMATAPMĀCĪBA" if tut_track == "basic" else "PAPILDU APMĀCĪBA"

is_tutorial_running = (not S.get("is_admin", False) and not sub_info["expired"] and onboard_status == "TUTORIAL") or bool(S.get("manual_tutorial_active", False))
is_on_active_tutorial_page = False

if is_tutorial_running:
    cur_t_step = max(1, min(len(active_tut_list), int(S.get("tutorial_step", 1))))
    cand_cfg = active_tut_list[cur_t_step - 1]

    if S.nav_page == cand_cfg["page"]:
        tut_active_cfg = cand_cfg
        tut_active_focus = cand_cfg["focus"]
        is_on_active_tutorial_page = True
        st.markdown("<style>[data-testid='stAppViewContainer'], .stApp, section.main { background-color: #0B1120 !important; }</style>", unsafe_allow_html=True)
    elif S.nav_page not in ("intro", "submit_pza"):
        with st.container(border=True):
            ub1, ub2, ub3 = st.columns([2.9, 1.3, 0.85], vertical_alignment="center")
            ub1.markdown(f"**Nepabeigta apmācība ({tut_track_lbl.title()} — {cur_t_step}. solis no {len(active_tut_list)}):** `{cand_cfg['title']}`")
            if ub2.button("Atgriezties pie apmācības →", type="primary", use_container_width=True, key="tut_resume_banner_btn"):
                S.nav_page = cand_cfg["page"]
                st.rerun()
            if ub3.button("Beigt apmācību", use_container_width=True, key="tut_dismiss_banner_btn"):
                S.manual_tutorial_active = False
                if onboard_status == "TUTORIAL":
                    update_company_onboarding_status(admin_store, S.active_profile, "DEMO_FREE")
                st.rerun()


def _exit_tutorial(go_to_pza: bool = False) -> None:
    S.manual_tutorial_active = False
    if onboard_status == "TUTORIAL":
        update_company_onboarding_status(admin_store, S.active_profile, "DEMO_FREE")
    if go_to_pza:
        S.nav_page = "submit_pza"
    st.rerun()


def _render_tutorial_top_controls(expected_focus: str) -> None:
    if tut_active_cfg is None:
        return
    step_n = tut_active_cfg["step"]
    if step_n > 1:
        tc1, tc2, _ = st.columns([1.0, 1.15, 2.85], vertical_alignment="center")
        if tc1.button("← Iepriekšējais", use_container_width=True, key=f"tut_top_prev_{expected_focus}"):
            S.tutorial_step, S.nav_page = step_n - 1, active_tut_list[step_n - 2]["page"]
            st.rerun()
        if tc2.button("Iziet no apmācības", use_container_width=True, key=f"tut_top_exit_{expected_focus}"):
            _exit_tutorial(go_to_pza=False)
    else:
        tc1, _ = st.columns([1.2, 3.8], vertical_alignment="center")
        if tc1.button("Iziet no apmācības", use_container_width=True, key=f"tut_top_exit_{expected_focus}"):
            _exit_tutorial(go_to_pza=False)


def _render_tutorial_footer_buttons(expected_focus: str) -> None:
    if tut_active_cfg is None:
        return
    step_n, tot_n = tut_active_cfg["step"], len(active_tut_list)
    st.markdown('<div class="tut-footer-sep"></div>', unsafe_allow_html=True)

    show_prev = step_n > 1
    show_pza = bool(is_demo_mode and not preview_demo_mode and not (step_n == tot_n and tut_track == "advanced"))
    btn_specs = []
    if show_prev:
        btn_specs.append(("prev", 1.0))
    btn_specs.append(("next", 1.55))
    btn_specs.append(("exit", 0.95))
    if show_pza:
        btn_specs.append(("pza", 1.25))

    cols = st.columns([w for _, w in btn_specs], vertical_alignment="center")
    for col_obj, (code, _) in zip(cols, btn_specs):
        if code == "prev":
            if col_obj.button("← Iepriekšējais", use_container_width=True, key=f"tut_prev_{expected_focus}"):
                S.tutorial_step, S.nav_page = step_n - 1, active_tut_list[step_n - 2]["page"]
                st.rerun()
        elif code == "next":
            if step_n < tot_n:
                if col_obj.button("Nākamais solis →", type="primary", use_container_width=True, key=f"tut_next_{expected_focus}"):
                    S.tutorial_step, S.nav_page = step_n + 1, active_tut_list[step_n]["page"]
                    st.rerun()
            elif tut_track == "basic":
                if col_obj.button("Turpināt → 2. Papildu apmācība", type="primary", use_container_width=True, key=f"tut_to_adv_{expected_focus}"):
                    S.tutorial_track, S.tutorial_step, S.nav_page = "advanced", 1, TUTORIAL_ADVANCED[0]["page"]
                    st.rerun()
            else:
                if is_demo_mode and not preview_demo_mode:
                    if col_obj.button("Pievienot sava uzņēmuma PZA →", type="primary", use_container_width=True, key=f"tut_done_{expected_focus}"):
                        _exit_tutorial(go_to_pza=True)
                else:
                    if col_obj.button("Pabeigt apmācību ✓", type="primary", use_container_width=True, key=f"tut_done_paid_{expected_focus}"):
                        _exit_tutorial(go_to_pza=False)
        elif code == "exit":
            if col_obj.button("Iziet", use_container_width=True, key=f"tut_exit_bot_{expected_focus}"):
                _exit_tutorial(go_to_pza=False)
        elif code == "pza":
            if col_obj.button("Pievienot savu PZA →", use_container_width=True, key=f"tut_skip_pza_{expected_focus}"):
                _exit_tutorial(go_to_pza=True)


def _inject_precise_tutorial_focus_and_scroll_js(step_token: str) -> None:
    components.html(
        f"""
        <script>
        (function() {{
            const stepKey = "{step_token}";
            function applyTutorialFocus(doScroll) {{
                const doc = window.parent.document;
                doc.querySelectorAll('.thruvia-tut-active, .thruvia-tut-dimmed').forEach(function(el) {{
                    el.classList.remove('thruvia-tut-active', 'thruvia-tut-dimmed');
                }});
                const anchor = doc.getElementById('tut-focus-anchor');
                let activeBox = null;
                if (anchor) {{
                    activeBox = anchor.closest('[data-testid="stVerticalBlockBorderWrapper"]') || anchor.closest('[data-testid="stVerticalBlock"]');
                    if (activeBox && !activeBox.querySelector('.sticky-nav-marker')) {{
                        activeBox.classList.add('thruvia-tut-active');
                    }}
                }}
                doc.querySelectorAll('.tut-dim-marker').forEach(function(dm) {{
                    const box = dm.closest('[data-testid="stVerticalBlockBorderWrapper"]') || dm.closest('[data-testid="stVerticalBlock"]');
                    if (box && box !== activeBox && !box.querySelector('#tut-focus-anchor') && !box.querySelector('.sticky-nav-marker') && !box.querySelector('.float-asist-marker')) {{
                        box.classList.add('thruvia-tut-dimmed');
                    }}
                }});
                if (doScroll && activeBox) {{
                    const navMarker = doc.querySelector('div.sticky-nav-marker');
                    const navBar = navMarker ? navMarker.closest('div[data-testid="stVerticalBlock"] > div') : null;
                    const navBottom = navBar ? (navBar.getBoundingClientRect().bottom + 14) : 185;
                    const scroller = doc.querySelector('[data-testid="stAppViewContainer"]') || doc.querySelector('section.main') || doc.documentElement;
                    const fRect = activeBox.getBoundingClientRect();
                    if (scroller && scroller.scrollHeight > scroller.clientHeight + 20) {{
                        scroller.scrollTo({{ top: Math.max(0, scroller.scrollTop + fRect.top - navBottom), behavior: 'smooth' }});
                    }} else {{
                        window.parent.scrollTo({{ top: Math.max(0, window.parent.scrollY + fRect.top - navBottom), behavior: 'smooth' }});
                    }}
                }}
            }}
            const shouldScroll = (window.parent.__lastTutStepKey !== stepKey);
            window.parent.__lastTutStepKey = stepKey;
            setTimeout(function() {{ applyTutorialFocus(shouldScroll); }}, 90);
            setTimeout(function() {{ applyTutorialFocus(shouldScroll); }}, 380);
            setTimeout(function() {{ applyTutorialFocus(false); }}, 850);
        }})();
        </script>
        """,
        height=0,
    )


@contextmanager
def tutorial_spotlight_box(expected_focus: str, dim_when_inactive: bool = True):
    is_active = bool(is_on_active_tutorial_page and tut_active_cfg is not None and tut_active_focus == expected_focus)
    is_dimmed = bool(is_on_active_tutorial_page and tut_active_cfg is not None and tut_active_focus != expected_focus and dim_when_inactive)

    if is_active:
        step_n, tot_n = tut_active_cfg["step"], len(active_tut_list)
        with st.container(border=True):
            st.markdown('<div id="tut-focus-anchor" class="tut-unified-marker"></div>', unsafe_allow_html=True)
            st.markdown(
                f'<div class="tut-header-inner">'
                f'<span class="tut-inline-step">{tut_track_lbl} · SOLIS {step_n} NO {tot_n}</span>'
                f'<div class="tut-inline-title">{tut_active_cfg["title"]}</div>'
                f'<div class="tut-inline-body">{tut_active_cfg["html"]}</div>'
                f'</div>',
                unsafe_allow_html=True,
            )
            _render_tutorial_top_controls(expected_focus)
            st.write("")
            yield
            _render_tutorial_footer_buttons(expected_focus)
        _inject_precise_tutorial_focus_and_scroll_js(f"{tut_track}_{step_n}_{S.nav_page}")
    elif is_dimmed:
        with st.container(border=True):
            st.markdown('<div class="tut-dim-marker"></div>', unsafe_allow_html=True)
            yield
    else:
        yield


if not S.get("is_admin", False) and onboard_status == "PENDING_WAIT" and not preview_demo_mode and S.nav_page not in ("intro", "submit_pza", "about", "settings", "audit_log", "support", "invoices"):
    with st.container(border=True):
        pw_c1, pw_c2 = st.columns([2.8, 1.2], vertical_alignment="center")
        pw_c1.markdown("**Jūsu PZA fails ir nosūtīts TOC ekspertam izskatīšanai.** Tiklīdz eksperts pabeigs pārbaudi, saņemsiet e-pastu un atvērsies apmaksas solis.")
        if pw_c2.button("Skatīt statusu →", use_container_width=True, key="pw_goto_sub"):
            S.nav_page = "submit_pza"
            st.rerun()


# === BEIDZAS 2/3 DAĻA (zem šīs rindas līmēsi 3/3 daļu) ===
# === SĀKAS 3/3 DAĻA ===

# ==============================================================================
# POSMS -1: LAIPNI LŪGTI THRUVIA (BEZ IZCENOJUMA, AR PRECĪZO "PAR THRUVIA" TEKSTU)
# ==============================================================================
if S.nav_page == "intro":
    _, mid_intro, _ = st.columns([0.4, 3.6, 0.4])
    with mid_intro:
        st.markdown("## Laipni lūgti THRUVIA")
        st.caption(
            f"Jums ir pieejama {billing_cfg['trial_days']} dienu bezmaksas Demo vide, vai varat uzreiz augšupielādēt "
            "sava uzņēmuma PZA automātiskajai pārbaudei — pilnībā bez cilvēka iesaistes."
        )

        render_full_thruvia_about_content(include_pricing_section=False)

        st.write("")
        ic1, ic2, ic3 = st.columns([1.65, 1.25, 1.45], vertical_alignment="center")
        if ic1.button("Sākt 1. Pamatapmācību (6 soļi) →", type="primary", use_container_width=True, key="intro_start_demo"):
            update_company_onboarding_status(admin_store, S.active_profile, "TUTORIAL", mark_activity=True)
            S.manual_tutorial_active, S.tutorial_track, S.tutorial_step, S.nav_page = False, "basic", 1, "overview"
            st.rerun()
        if ic2.button("Brīvi apskatīt Demo versiju", use_container_width=True, key="intro_free_demo"):
            update_company_onboarding_status(admin_store, S.active_profile, "DEMO_FREE", mark_activity=True)
            S.manual_tutorial_active, S.nav_page = False, "overview"
            st.rerun()
        if ic3.button("Pievienot sava uzņēmuma PZA →", use_container_width=True, key="intro_skip_to_pza"):
            update_company_onboarding_status(admin_store, S.active_profile, "SUBMIT_PZA", mark_activity=True)
            S.manual_tutorial_active, S.nav_page = False, "submit_pza"
            st.rerun()


# ==============================================================================
# POSMS 0: ZERO-HUMAN-TOUCH PZA PĀRBAUDE + APMAKSA (19€/29€ + 15% GADA ATLAIDE + 149€ 1H APMĀCĪBA)
# ==============================================================================
elif S.nav_page == "submit_pza":
    if sub_info["expired"] and not S.get("is_admin", False) and onboard_status != "AWAITING_PAYMENT":
        st.markdown(
            '<div class="disclaimer-urgent-box">'
            f'<b>Jūsu {billing_cfg["trial_days"]} dienu bezmaksas Demo piekļuve ir beigusies ({sub_info.get("demo_end_str", "—")}).</b><br>'
            'Augšupielādējiet sava uzņēmuma PZA automātiskajai pārbaudei — tiklīdz sistēma apstiprinās datu atbilstību, varēsiet aktivizēt Standarta vai Premium abonementu.'
            '</div>',
            unsafe_allow_html=True,
        )

    # --- VARIANTS A: PZA PĀRBAUDĪTS -> REKVIZĪTI -> PLĀNA / APMĀCĪBAS IZVĒLE -> KOPSAVILKUMS UN STRIPE ---
    if onboard_status == "AWAITING_PAYMENT" and not sub_info["paid_access"] and not S.get("is_admin", False):
        is_expert_path = bool(sub_info.get("expert_req", False))
        hdr_ok_title = (
            "TOC eksperts ir sagatavojis un apstiprinājis jūsu PZA struktūru!"
            if is_expert_path
            else "Jūsu PZA fails ir automātiski pārbaudīts un gatavs darbam!"
        )
        hdr_ok_body = (
            "Jūsu nestandarta PZA fails ir sakārtots TOC loģikā. Izvēlieties sev piemērotāko Premium plānu vai individuālo 1h apmācību zemāk, lai uzreiz atvērtu pārskatu."
            if is_expert_path
            else "Sistēma bez cilvēka iesaistes veiksmīgi nolasīja jūsu PZA un pārbaudīja to pret jūsu kontrolskaitļiem. "
            "Izvēlieties Standarta vai Premium abonementu (vai individuālo TOC eksperta 1h apmācību ar 1 mēnesi Premium bez maksas), lai nekavējoties atvērtu savu pārskatu."
        )
        st.markdown(
            f'<div class="welcome-approved-box">'
            f'<div style="font-size:17px; font-weight:700; color:#065F46; margin-bottom:6px;">{hdr_ok_title}</div>'
            f'<div style="font-size:14px; color:#064E3B; line-height:1.55;">{hdr_ok_body}</div></div>',
            unsafe_allow_html=True,
        )

        fs_done = S.get("last_autosetup_summary")
        if not fs_done and fin_reports:
            ld_tmp = profile.load_report(fin_reports[0]["id"])
            if ld_tmp and isinstance(ld_tmp.get("amounts"), pd.DataFrame):
                am_t = ld_tmp["amounts"]
                m_t = [c for c in am_t.columns if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))]
                s_tot_t = float(am_t.loc["S", m_t].astype(float).sum()) if ("S" in am_t.index and m_t) else 0.0
                _, snap_t = unpack_commentary_and_account_details(ld_tmp.get("commentary"))
                fs_done = {"period_span": fmt_period_span(m_t), "parsed_s": s_tot_t, "leaves_cnt": len(snap_t) or saved_acc_count}

        if fs_done:
            st.markdown(
                f'<div class="pay-kpi-grid">'
                f'<div class="pay-kpi-card"><div class="pay-kpi-lbl">Nolasītais periods</div><div class="pay-kpi-val">{fs_done.get("period_span", "—")}</div></div>'
                f'<div class="pay-kpi-card"><div class="pay-kpi-lbl">Nolasītie ieņēmumi (S)</div><div class="pay-kpi-val">{fmt_num(fs_done.get("parsed_s", 0))} €</div></div>'
                f'<div class="pay-kpi-card"><div class="pay-kpi-lbl">Pamatkonti (bez starpsummām)</div><div class="pay-kpi-val">{fs_done.get("leaves_cnt", 0)}</div></div>'
                f'</div>',
                unsafe_allow_html=True,
            )

        b_info = ws_cfg.setdefault("billing_info", default_workspace_cfg()["billing_info"])
        def_co = b_info.get("company_legal_name") or S.active_profile
        def_cont = b_info.get("contact_name") or S.get("company_contact", "")
        def_mail = b_info.get("email") or S.get("company_email", "")

        # 1. REKVIZĪTI
        with st.container(border=True):
            st.markdown("#### 1. Uzņēmuma rekvizīti (rēķiniem un profilam)")
            st.caption("Pārbaudiet vai papildiniet datus pirms apmaksas — ikmēneša rēķini būs pieejami sadaļā **Profils → Rēķini**.")
            rk1, rk2 = st.columns(2)
            ed_co = rk1.text_input("Uzņēmuma juridiskais nosaukums *", value=def_co, key="pay_ed_co")
            ed_reg = rk1.text_input("Reģistrācijas Nr.", value=b_info.get("reg_no") or "", placeholder="piem., 40003123456", key="pay_ed_reg")
            ed_contact = rk1.text_input("Kontaktpersona *", value=def_cont, key="pay_ed_contact")
            ed_vat = rk2.text_input("PVN reģistrācijas Nr. (ja attiecināms)", value=b_info.get("vat_no") or "", placeholder="piem., LV40003123456", key="pay_ed_vat")
            ed_addr = rk2.text_input("Juridiskā adrese", value=b_info.get("address") or "", placeholder="piem., Brīvības iela 1, Rīga, LV-1010", key="pay_ed_addr")
            ed_email = rk2.text_input("E-pasts rēķiniem un paziņojumiem *", value=def_mail, key="pay_ed_email")

            if st.button("Saglabāt rekvizītus", key="pay_save_rekv_btn"):
                b_info.update({"company_legal_name": ed_co.strip(), "reg_no": ed_reg.strip(), "vat_no": ed_vat.strip(), "address": ed_addr.strip(), "contact_name": ed_contact.strip(), "email": ed_email.strip()})
                save_workspace_cfg(profile, ws_cfg, force_persist=True)
                update_company_onboarding_status(admin_store, S.active_profile, new_email=ed_email.strip(), new_contact=ed_contact.strip())
                S.company_email, S.company_contact = ed_email.strip(), ed_contact.strip()
                st.success("Rekvizīti saglabāti.")

        # 2. PLĀNA UN TOC EKSPERTA APMĀCĪBAS IZVĒLE (BEZ NOKLUSĒJUMA — KOPSAVILKUMS PARĀDĀS TIKAI PĒC IZVĒLES!)
        with st.container(border=True):
            st.markdown("#### 2. Izvēlieties abonementa plānu vai TOC eksperta apmācību (visas cenas ar PVN 21%)")
            with st.expander("Salīdzināt: kas iekļauts Standarts vs Premium plānā?", expanded=False):
                render_standarts_vs_premium_table(show_prices=True)

            opt_std_mo = f"Standarts — ikmēneša ({billing_cfg['std_mo_eur']} €/mēn.)"
            opt_std_yr = f"Standarts — gada abonements ({billing_cfg['std_yr_tot_eur']} €/gadā · −15% atlaide, apmaksa uzreiz par visu gadu)"
            opt_prem_mo = f"Premium — ikmēneša ({billing_cfg['prem_mo_eur']} €/mēn.)"
            opt_prem_yr = f"Premium — gada abonements ({billing_cfg['prem_yr_tot_eur']} €/gadā · −15% atlaide, apmaksa uzreiz par visu gadu)"
            opt_prem_3m = f"Premium — 3 mēneši ar eksperta PZA sakārtošanu ({billing_cfg['prem_3m_tot_eur']} € par 3 mēnešiem)"
            opt_train = (
                f"TOC eksperta individuālā apmācība līdz 1h tiešsaistē + 1 mēnesis Premium bez maksas ({billing_cfg['train_eur']} €) — "
                "palīdzība datu ievadē, PZA sagatavošanā un primārā uzņēmuma analīze"
            )

            plan_choices_map = (
                {
                    opt_prem_3m: ("Premium — 3 mēneši (iekļauta TOC eksperta PZA sakārtošana)", float(billing_cfg["prem_3m_tot_val"]), billing_cfg["stripe_premium_3m_url"] or billing_cfg["stripe_premium_url"], "PREMIUM", "3m"),
                    opt_prem_yr: (f"Premium — gada abonements ({billing_cfg['prem_yr_tot_eur']} €/gadā, −15%)", float(billing_cfg["prem_yr_tot_val"]), billing_cfg["stripe_premium_annual_url"], "PREMIUM", "annual"),
                    opt_train: ("TOC eksperta tiešsaistes apmācība (līdz 1h) + 1 mēnesis Premium bez maksas", float(billing_cfg["train_val"]), billing_cfg["stripe_training_url"] or billing_cfg["stripe_premium_url"], "PREMIUM", "training"),
                }
                if is_expert_path
                else {
                    opt_std_mo: (f"Standarts — ikmēneša abonements ({billing_cfg['std_mo_eur']} €/mēn.)", float(billing_cfg["std_mo_val"]), billing_cfg["stripe_standard_url"], "STANDARD", "monthly"),
                    opt_std_yr: (f"Standarts — gada abonements ({billing_cfg['std_yr_tot_eur']} €/gadā, −15%)", float(billing_cfg["std_yr_tot_val"]), billing_cfg["stripe_standard_annual_url"], "STANDARD", "annual"),
                    opt_prem_mo: (f"Premium — ikmēneša abonements ({billing_cfg['prem_mo_eur']} €/mēn.)", float(billing_cfg["prem_mo_val"]), billing_cfg["stripe_premium_url"], "PREMIUM", "monthly"),
                    opt_prem_yr: (f"Premium — gada abonements ({billing_cfg['prem_yr_tot_eur']} €/gadā, −15%)", float(billing_cfg["prem_yr_tot_val"]), billing_cfg["stripe_premium_annual_url"], "PREMIUM", "annual"),
                    opt_train: ("TOC eksperta tiešsaistes apmācība (līdz 1h) + 1 mēnesis Premium bez maksas", float(billing_cfg["train_val"]), billing_cfg["stripe_training_url"] or billing_cfg["stripe_premium_url"], "PREMIUM", "training"),
                }
            )

            sel_plan_opt = st.radio(
                "Izvēlieties sev piemērotāko variantu:",
                options=list(plan_choices_map.keys()),
                index=None,
                key="pay_plan_choice_v33",
            )

            if sel_plan_opt is None:
                st.info("Izvēlieties plānu augstāk, lai redzētu cenas kopsavilkumu ar PVN 21% un pārietu uz karšu apmaksu caur Stripe.")
            else:
                plan_desc, tot_g, stripe_url_sel, tier_code_sel, bill_kind = plan_choices_map[sel_plan_opt]
                tot_n, tot_v = split_vat_inclusive(tot_g)

                chosen_slot_str = ""
                if bill_kind == "training":
                    st.markdown("---")
                    st.markdown("##### Izvēlieties vēlamo tiešsaistes apmācības laiku (līdz 1 stundai)")
                    slots_list = generate_training_slots_lv(days_ahead=10)
                    prev_slot = b_info.get("training_slot") or ""
                    def_sl_i = slots_list.index(prev_slot) if prev_slot in slots_list else 0
                    chosen_slot_str = st.selectbox("Pieejamie tiešsaistes tikšanās laiki (Rīgas laiks)", options=slots_list, index=def_sl_i, key="pay_train_slot_sel")
                    tr_note = st.text_input("Komentārs ekspertam pirms tikšanās (neobligāti)", placeholder="piem., Vēlamies iziet cauri PZA sagatavošanai un pirmajai simulācijai...", key="pay_train_note")
                    if st.button("Rezervēt izvēlēto tikšanās laiku", key="pay_save_slot_btn"):
                        b_info["training_slot"] = chosen_slot_str
                        ws_cfg.setdefault("support_tickets", []).insert(0, {
                            "id": f"tk_{int(now_riga().timestamp() * 1000)}", "ts": now_riga().strftime("%d.%m.%Y. %H:%M"),
                            "company": S.active_profile, "contact": ed_contact.strip(), "email": ed_email.strip(),
                            "category": "TOC eksperta apmācība (149 €)",
                            "subject": f"Rezervēts tiešsaistes laiks: {chosen_slot_str}",
                            "message": f"Klients {ed_co.strip()} ({S.active_profile}) izvēlējās 1h tiešsaistes apmācības laiku: {chosen_slot_str}.\nKomentārs: {tr_note}",
                            "status": "Jauns",
                        })
                        save_workspace_cfg(profile, ws_cfg, force_persist=True)
                        send_support_ticket_email(S.active_profile, ed_contact.strip(), ed_email.strip(), "Apmācības rezervācija", f"Laiks: {chosen_slot_str}", f"Komentārs: {tr_note}", billing_cfg)
                        st.success(f"Tikšanās laiks **{chosen_slot_str}** saglabāts! Tagad pabeidziet apmaksu zemāk.")

                st.markdown("---")
                st.markdown("#### 3. Apmaksas kopsavilkums (PVN 21% iekļauts cenā)")
                st.dataframe(
                    pd.DataFrame([{"Izvēlētais plāns": plan_desc, "Bez PVN": f"{fmt_eur_dec(tot_n)} €", "PVN 21%": f"{fmt_eur_dec(tot_v)} €", "Kopā apmaksai": f"{fmt_eur_dec(tot_g)} €"}]),
                    use_container_width=True, hide_index=True,
                )

                if bill_kind == "annual":
                    st.info(
                        f"**Gada abonementa nosacījums (−15% atlaide):** izvēloties gada plānu, tiek iegādāts viss gads uzreiz un "
                        f"apmaksa **{fmt_eur_dec(tot_g)} €** tiek veikta vienā maksājumā. Abonementu jebkurā brīdī var atcelt, un tas paliks aktīvs līdz samaksātā gada beigām."
                    )
                elif bill_kind == "training":
                    st.info(
                        f"**Individuālā apmācība ({billing_cfg['train_eur']} €):** iekļauj līdz 1 stundas tiešsaistes sesiju ar TOC ekspertu "
                        f"({chosen_slot_str or 'laiks izvēlams augstāk'}) un **1 mēnesi Premium abonementa bez maksas**."
                    )
                else:
                    st.caption(
                        "Apmaksa notiek ar karti caur **Stripe**. Abonementu var atcelt jebkurā brīdī, un tas darbosies līdz samaksātā mēneša beigām. "
                        "Ikmēneša rēķini būs pieejami sadaļā **Profils → Rēķini**."
                    )

                if stripe_url_sel:
                    chk_url = stripe_url_sel
                    mail_s = ed_email.strip() or S.get("company_email", "")
                    if mail_s and "prefilled_email" not in chk_url:
                        chk_url += ("&" if "?" in chk_url else "?") + f"prefilled_email={urllib.parse.quote(mail_s)}"
                    st.link_button(f"Apmaksāt {fmt_eur_dec(tot_g)} € ar karti (Stripe) →", chk_url, type="primary", use_container_width=True)
                else:
                    st.warning(f"Izvēlētā plāna ({tier_code_sel} / {bill_kind}) Stripe saite vēl nav iestatīta Secrets. Jautājumiem: **{billing_cfg['support_email']}**.")

        st.write("")
        if st.button("← Augšupielādēt citu PZA failu", key="pay_reupload_pza"):
            update_company_onboarding_status(admin_store, S.active_profile, new_onboard_status="SUBMIT_PZA", expert_req="0")
            S.pop("auto_pza_state", None)
            st.rerun()

    # --- VARIANTS B: ZERO-HUMAN-TOUCH PZA PĀRBAUDE + KONTROLSKAITĻI + FINANŠU GADA SĀKUMS ---
    else:
        st.subheader("Pievienojiet sava uzņēmuma PZA automātiskajai pārbaudei")
        st.caption(
            "Pilnībā automatizēta apstrāde bez cilvēka iesaistes — jūsu finanšu datus neredz neviens cilvēks. "
            "Sistēma pārbaudīs failu pret jūsu kontrolskaitļiem, un abonements būs jāapmaksā tikai pēc veiksmīgas pārbaudes."
        )

        if onboard_status == "REJECTED_PZA":
            st.error(f"**TOC eksperta atbilde par iepriekšējo PZA:** {sub_info.get('reject_reason') or 'Lūdzu pārskatiet PZA prasības un augšupielādējiet koriģētu failu.'}")
        elif onboard_status == "PENDING_WAIT":
            st.info("Jūsu PZA fails gaida TOC eksperta izskatīšanu. Tiklīdz eksperts apstiprinās struktūru, saņemsiet e-pastu un atvērsies apmaksas solis.")

        with st.expander("PZA sagatavošanas instrukcija (S, TVC/BOM, Personāla sadalījums, OE) — izlasiet pirms augšupielādes", expanded=True):
            st.markdown(PZA_PREPARATION_GUIDE_MD)

        st.markdown("---")
        with st.container(border=True):
            st.markdown("#### 1. Augšupielādējiet PZA un ievadiet kontroljautājumus (Fail-Safe)")
            up_pza = st.file_uploader("PZA fails pa mēnešiem (Excel .xlsx / .xls vai .csv)", type=["xlsx", "xlsm", "xls", "csv"], key="auto_pza_uploader")

            fs_c1, fs_c2, fs_c3 = st.columns(3)
            with fs_c1:
                exp_months_in = st.number_input("Mēnešu skaits PZA failā *", min_value=1, max_value=60, value=12, step=1, key="fs_exp_months")
            with fs_c2:
                exp_rev_in = eur_space_input("Aptuvenie kopējie ieņēmumi (S) šajā periodā (€) *", default_val=0.0, key="fs_exp_rev", placeholder="piem., 1 200 000")
            with fs_c3:
                exp_exp_in = eur_space_input("Aptuvenie kopējie izdevumi šajā periodā (€) *", default_val=0.0, key="fs_exp_exp", placeholder="piem., 1 050 000")

            fy_q1, fy_q2, _ = st.columns([1.0, 1.4, 2.0])
            fy_day_in = fy_q1.selectbox("Finanšu gada sākuma diena *", options=list(range(1, 32)), index=int(S.get("fy_start_day", 1)) - 1, key="fs_fy_day")
            fy_mon_in = fy_q2.selectbox("Finanšu gada sākuma mēnesis *", options=list(MONTH_NAMES_LV.keys()), format_func=lambda m: MONTH_NAMES_LV[m], index=list(MONTH_NAMES_LV.keys()).index(int(S.get("fy_start_month", 1))), key="fs_fy_month")

            if st.button("Pārbaudīt PZA automātiski (bez cilvēka iesaistes) →", type="primary", use_container_width=True, key="btn_run_auto_pza"):
                if up_pza is None:
                    st.error("Lūdzu pievienojiet PZA failu.")
                elif exp_rev_in <= 0 or exp_exp_in <= 0:
                    st.error("Fail-Safe pārbaudei lūdzu norādiet aptuvenos kopējos ieņēmumus un izdevumus (lielākus par 0 €).")
                else:
                    S.fy_start_day, S.fy_start_month = int(fy_day_in), int(fy_mon_in)
                    ws_cfg["fy_start"] = {"day": int(fy_day_in), "month": int(fy_mon_in)}
                    save_workspace_cfg(profile, ws_cfg, force_persist=True)
                    raw_b = up_pza.getvalue()
                    with st.spinner("Sistēma nolasa PZA struktūru, atdala starpsummas, klasificē kontus un veic Fail-Safe salīdzinājumu..."):
                        try:
                            grids_a = load_grids(up_pza.name, raw_b)
                            f_rows_map = load_excel_formula_rows(up_pza.name, raw_b)
                            sheet_a = pick_sheet(get_client(), MODEL, grids_a)
                            f_rows_sh = f_rows_map.get(sheet_a, set())
                            stc_a = request_structure(get_client(), MODEL, sheet_a, grids_a[sheet_a], formula_rows=f_rows_sh)
                            ex_a = extract_lines(grids_a[sheet_a], stc_a)
                            an_a = analyze(ex_a, stc_a, formula_rows=f_rows_sh)
                            cls_items = smart_classify_accounts(get_client(), MODEL, an_a.leaves, learning_rules=collect_global_admin_learning_rules(admin_store, 60))
                            profile.log_api_usage(2800, 0.02)

                            by_id_a, disp_a = {it["id"]: it for it in cls_items}, build_display_labels(an_a.leaves)
                            rows_a, map_a, ambig_cnt = [], {}, 0
                            for lf in an_a.leaves:
                                it = by_id_a.get(lf.id, {"group": "OE_OTHER", "is_income": False, "question": ""})
                                gk, q_str = normalize_group_key(it.get("group", "OE_OTHER")), str(it.get("question") or "").strip()
                                if q_str:
                                    ambig_cnt += 1
                                rows_a.append({"id": lf.id, "Konts": lf.label, "Displeja_konts": disp_a.get(lf.id, lf.label), "Sadaļa": getattr(lf, "path", ""), "Grupa": gk, "Ieņēmums": gk.startswith("S_"), "Jautājums": q_str})
                                map_a[lf.id] = {"group": gk, "is_income": gk.startswith("S_")}

                            cls_df_a = sort_cls_df(pd.DataFrame(rows_a))
                            fs_res = evaluate_failsafe(an_a, map_a, int(exp_months_in), float(exp_rev_in), float(exp_exp_in), ambiguous_count=ambig_cnt)
                            S["auto_pza_state"] = {"filename": up_pza.name, "bytes": raw_b, "stc": stc_a, "an": an_a, "cls_df": cls_df_a, "fs": fs_res, "exp_months": int(exp_months_in), "exp_rev": float(exp_rev_in), "exp_exp": float(exp_exp_in)}
                        except Exception as e:
                            S["auto_pza_state"] = {
                                "filename": up_pza.name, "bytes": raw_b, "error": str(e),
                                "fs": {"status": "RED", "parsed_months": 0, "parsed_s": 0.0, "parsed_exp": 0.0, "reasons": [f"Faila struktūru neizdevās automātiski atpazīt ({e})."]},
                                "exp_months": int(exp_months_in), "exp_rev": float(exp_rev_in), "exp_exp": float(exp_exp_in),
                            }
                    st.rerun()

        ap_state = S.get("auto_pza_state")
        if ap_state:
            fs, fs_status = ap_state["fs"], ap_state["fs"]["status"]

            def _commit_autosetup_and_go_pay(an_ok, stc_ok, cls_df_ok, fname_ok, fs_ok):
                mapping_ok = {r["id"]: {"group": normalize_group_key(r["Grupa"]), "is_income": bool(str(r["Grupa"]).startswith("S_"))} for _, r in cls_df_ok.iterrows()}
                pos_r = next((l.pos for l in an_ok.ex.lines if l.row == stc_ok.result_row), None)
                res_ok = apply_custom_row_order_to_result(compute_toc_with_dynamic_subgroups(an_ok.leaves, mapping_ok, an_ok.ex.period_cols, an_ok.ex.lines[pos_r].vals if pos_r is not None else None))
                acc_snap_ok = build_account_details_snapshot(an_ok.leaves, cls_df_ok, an_ok.ex.period_cols)
                det_ms = [p["label"] for p in an_ok.ex.period_cols if p.get("kind") == "month"] or [p["label"] for p in an_ok.ex.period_cols]
                if profile.is_connected:
                    profile.save(an_ok.leaves, mapping_ok)
                    profile.save_report(report_name=f"{Path(fname_ok).stem} ({now_riga().strftime('%d.%m.%Y')})", file_name=fname_ok, res_obj=res_ok, commentary=pack_commentary_with_account_details("", acc_snap_ok))
                    record_pza_upload_event(profile, ws_cfg, fname_ok)
                update_company_onboarding_status(admin_store, S.active_profile, new_onboard_status="AWAITING_PAYMENT", expert_req="0", reject_reason="", mark_pza_submitted=True, mark_pza_approved=True)
                S["last_autosetup_summary"] = {"period_span": fmt_period_span(det_ms), "parsed_s": fs_ok["parsed_s"], "leaves_cnt": len(an_ok.leaves)}
                S.pop("auto_pza_state", None)
                st.rerun()

            if fs_status == "GREEN":
                with st.container(border=True):
                    st.success("Automātiskā pārbaude veiksmīga! Jūsu PZA dati sakrīt ar norādītajiem kontrolskaitļiem.")
                    gm1, gm2, gm3 = st.columns(3)
                    gm1.metric("Nolasītie mēneši", f"{fs['parsed_months']} (norādīti: {ap_state['exp_months']})")
                    gm2.metric("Nolasītie ieņēmumi (S)", f"{fmt_num(fs['parsed_s'])} €", delta=f"Novirze: {fs['rev_diff_pct']}%", delta_color="off")
                    gm3.metric("Nolasītie izdevumi", f"{fmt_num(fs['parsed_exp'])} €", delta=f"Novirze: {fs['exp_diff_pct']}%", delta_color="off")
                    if st.button("Apstiprināt un pāriet uz abonementa izvēli →", type="primary", use_container_width=True, key="btn_green_to_pay"):
                        _commit_autosetup_and_go_pay(ap_state["an"], ap_state["stc"], ap_state["cls_df"], ap_state["filename"], fs)

            elif fs_status == "YELLOW":
                with st.container(border=True):
                    st.warning("Kopējie skaitļi sakrīt, taču sistēmai nepieciešams jūsu precizējums par dažiem neskaidriem kontiem:")
                    cls_y: pd.DataFrame = ap_state["cls_df"].copy()
                    amb_y = cls_y[cls_y["Jautājums"].astype(str).str.strip() != ""]
                    clar_y: dict[str, tuple[str, bool]] = {}
                    for _, r_y in amb_y.iterrows():
                        rid_y, ag_g = r_y["id"], normalize_group_key(r_y["Grupa"])
                        ag_mc, ag_sub = get_main_code(ag_g), SUBGROUP_LABELS.get(ag_g, ag_g)
                        st.markdown(f"**{r_y['Displeja_konts']}** — *{r_y['Jautājums']}*")
                        yc1, yc2 = st.columns([1.2, 1.8])
                        m_map = {"OE": MAIN_GROUP_OPTIONS[2], "TVC": MAIN_GROUP_OPTIONS[1], "S": MAIN_GROUP_OPTIONS[0], "EXCL": MAIN_GROUP_OPTIONS[3]}
                        rev_m, m_lst = {v: k for k, v in m_map.items()}, list(m_map.values())
                        sel_mc_y = rev_m[yc1.selectbox("Lielā grupa", options=m_lst, index=m_lst.index(m_map.get(ag_mc, MAIN_GROUP_OPTIONS[2])), key=f"fs_ym_{rid_y}")]
                        sub_opts_y = get_subgroups_for_main_code(sel_mc_y, include_demo=False)
                        sel_sub_y = yc2.selectbox("Apakšgrupa", options=sub_opts_y, index=sub_opts_y.index(ag_sub) if ag_sub in sub_opts_y else 0, key=f"fs_ys_{rid_y}")
                        g_chosen = LABEL_TO_KEY.get(sel_sub_y, MAIN_GROUP_TO_DEFAULT_SUB.get(sel_mc_y, "OE_OTHER"))
                        clar_y[rid_y] = (g_chosen, g_chosen.startswith("S_"))
                    if st.button("Apstiprināt precizējumus un turpināt uz abonementu →", type="primary", use_container_width=True, key="btn_yellow_confirm"):
                        for rid_y, (ng_y, is_inc_y) in clar_y.items():
                            cls_y.loc[cls_y["id"] == rid_y, ["Grupa", "Ieņēmums", "Jautājums"]] = [ng_y, is_inc_y, ""]
                        map_y = {r["id"]: {"group": normalize_group_key(r["Grupa"]), "is_income": bool(str(r["Grupa"]).startswith("S_"))} for _, r in cls_y.iterrows()}
                        fs_re = evaluate_failsafe(ap_state["an"], map_y, ap_state["exp_months"], ap_state["exp_rev"], ap_state["exp_exp"], ambiguous_count=0)
                        if fs_re["status"] == "GREEN":
                            _commit_autosetup_and_go_pay(ap_state["an"], ap_state["stc"], cls_y, ap_state["filename"], fs_re)
                        else:
                            ap_state["cls_df"], ap_state["fs"] = cls_y, fs_re
                            st.rerun()

            else:
                with st.container(border=True):
                    st.error("Jūsu PZA netika korekti atpazīts — lūdzu pārlasiet PZA sagatavošanas prasības augstāk un mēģiniet vēlreiz.")
                    for r_txt in fs.get("reasons", []):
                        st.markdown(f"- {r_txt}")
                    st.caption(
                        f"Salīdzinājums: norādījāt {ap_state['exp_months']} mēn. / ieņēmumi {fmt_num(ap_state['exp_rev'])} € / izdevumi {fmt_num(ap_state['exp_exp'])} €  "
                        f"↔  sistēma nolasīja {fs.get('parsed_months', 0)} mēn. / S {fmt_num(fs.get('parsed_s', 0))} € / izdevumi {fmt_num(fs.get('parsed_exp', 0))} €."
                    )
                    st.markdown("---")
                    st.markdown("**Ja fails ir nestandarta formātā un neizdodas to pielāgot:**")
                    st.caption(
                        f"Varat iesniegt šo PZA izskatīšanai **TOC ekspertam** (šajā gadījumā failu apskatīs THRUVIA speciālists). "
                        f"Pēc eksperta apstiprināšanas varēsiet izvēlēties **Premium (3 mēneši — {billing_cfg['prem_3m_tot_eur']} €)** vai **1h tiešsaistes apmācību ar ekspertu ({billing_cfg['train_eur']} €, iekļaujot 1 mēnesi Premium bez maksas)**."
                    )
                    exp_note_in = st.text_input("Īsa piezīme TOC ekspertam (neobligāti)", placeholder="piem., Grāmatvedības sistēma Horizon, 2. darblapa...", key="red_exp_note")
                    rc_b1, rc_b2 = st.columns(2)
                    if rc_b1.button("Mēģināt vēlreiz ar citu failu", use_container_width=True, key="red_retry_btn"):
                        S.pop("auto_pza_state", None)
                        st.rerun()
                    if rc_b2.button("Iesniegt PZA izskatīšanai TOC ekspertam →", type="primary", use_container_width=True, key="red_send_expert_btn"):
                        ok_ex, msg_ex = submit_pza_for_admin_review(
                            profile, ap_state["filename"], ap_state["bytes"], mode="EXPERT_FALLBACK",
                            user_note=f"Kontrolskaitļi: {ap_state['exp_months']}m, S={fmt_num(ap_state['exp_rev'])}€, Izd={fmt_num(ap_state['exp_exp'])}€. {exp_note_in}",
                        )
                        if ok_ex:
                            update_company_onboarding_status(admin_store, S.active_profile, new_onboard_status="PENDING_WAIT", expert_req="1", reject_reason="", mark_pza_submitted=True)
                            send_support_ticket_email(S.active_profile, S.get("company_contact", ""), S.get("company_email", ""), "TOC eksperta PZA pieprasījums", f"Klients {S.active_profile} iesniedza PZA pārbaudei", f"Fails: {ap_state['filename']}\nPiezīme: {exp_note_in}", billing_cfg)
                            S.pop("auto_pza_state", None)
                            st.success("PZA nosūtīts TOC ekspertam!")
                            st.rerun()
                        else:
                            st.error(msg_ex)


# ==============================================================================
# POSMS 1: PĀRSKATS (OVERVIEW) — FIKSĒTA VIRTUĀLĀ EKSPERTA STRUKTŪRA, APTUVENĀ NOLIKTAVA, PDF AR MODUĻIEM
# ==============================================================================
elif S.nav_page == "overview":
    if "result" not in S or S.result is None:
        st.info("Šajā profilā vēl nav saglabātas atskaites. Pārejiet uz sadaļu **+ Jauns PZA**.")
        if st.button("Doties uz PZA faila augšupielādi →", type="primary"):
            S.nav_page = "ingest"
            st.rerun()
        render_floating_assistant_widget()
        render_app_footer_disclaimer()
        st.stop()

    res = apply_custom_row_order_to_result(strip_excluded_rows(S.result))
    all_months = [c for c in res.amounts.columns if not any(w in c.upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))] or list(res.amounts.columns)
    months_by_year: dict[int, list[str]] = {}
    for m_col in all_months:
        _, yr = parse_period_month_year(m_col)
        if yr:
            months_by_year.setdefault(yr, []).append(m_col)

    fin_preset_opts, _ = ensure_shared_working_period(all_months, months_by_year)

    def _on_working_preset_change():
        p = S.working_period_preset
        if p.startswith("Visi mēneši"):
            S.working_months_active = list(all_months)
        elif p == "Pēdējie 12 mēneši":
            S.working_months_active = list(all_months[-12:])
        elif p == "Pirmie 6 mēneši":
            S.working_months_active = list(all_months[:6])
        elif p == "Pēdējie 6 mēneši":
            S.working_months_active = list(all_months[-6:])
        else:
            for yr_k, m_list in months_by_year.items():
                if p.startswith(f"{yr_k}. gads"):
                    S.working_months_active = list(m_list)
                    break

    def _on_working_months_change():
        S.working_period_preset = fin_preset_opts[0] if S.working_months_active == list(all_months) else "Manuāla mēnešu izlase"

    if tut_active_focus == "modules":
        with tutorial_spotlight_box("modules", dim_when_inactive=False):
            m_st1, m_st2, m_st3 = st.columns(3)
            m_st1.info(f"**1. Ventiļu sistēma (Premium)**  \nStatuss: {'Ieslēgta ✓' if active_modules.get('valves') else 'Izslēgta'}  \nOE mēneša griesti, plāns uz priekšu un zaļi/sarkani cipari tabulā un PDF.")
            m_st2.info(f"**2. Investīcijas — TOC I (Premium)**  \nStatuss: {'Ieslēgtas ✓' if active_modules.get('investments') else 'Izslēgtas'}  \nCAPEX/iekārtu pirkumu atdalīšana ārpus OE (1 kompakta rinda zem tabulas).")
            m_st3.info(f"**3. Noliktava — TOC I**  \nStatuss: {'Ieslēgta ✓' if active_modules.get('warehouse') else 'Izslēgta'}  \nStandartā: automātiskā aptuvenā novērtēšana. Premium: manuālā ievade + ERP Excel.")

    if tut_active_focus == "assistant":
        with tutorial_spotlight_box("assistant", dim_when_inactive=False):
            st.markdown("##### Standarts vs Premium — pilns salīdzinājums")
            render_standarts_vs_premium_table(show_prices=True)
            st.caption("Peldošais **✦ MI Asistents** vienmēr atrodas ekrāna labajā apakšējā stūrī.")

    pdf_show_v = bool(active_modules.get("valves") and is_premium_user and overview_layers.get("valves", True))
    pdf_show_inv = bool(active_modules.get("investments") and is_premium_user and overview_layers.get("investments", True))
    pdf_show_wh = bool(active_modules.get("warehouse") and overview_layers.get("warehouse", True))

    with tutorial_spotlight_box("period"):
        bar_c1, bar_c2, bar_c3, bar_c4, _ = st.columns([1.45, 1.2, 1.4, 1.15, 0.8], vertical_alignment="bottom")
        bar_c1.selectbox("Aktīvais darba periods (arī Simulācijai)", options=fin_preset_opts, key="working_period_preset", on_change=_on_working_preset_change)

        cur_fin_months = S.get("working_months_active", all_months)
        with bar_c2:
            with st.popover(f"Mēnešu izlase ({len(cur_fin_months)}/{len(all_months)})", use_container_width=True):
                st.multiselect("Izvēlētie mēneši", options=all_months, key="working_months_active", on_change=_on_working_months_change, label_visibility="collapsed")

        fin_selected_months = [m for m in all_months if m in S.get("working_months_active", all_months)]
        if not fin_selected_months:
            st.warning("Izvēlieties vismaz vienu mēnesi.")
            st.stop()

        period_span_str = fmt_period_span(fin_selected_months)
        view_res = filter_result_by_months(res, fin_selected_months, all_months)

        with bar_c3:
            if is_demo_mode:
                st.button("Demo skats (bez saglabāšanas)", disabled=True, use_container_width=True)
            else:
                with st.popover("Saglabāt izmaiņas / Versiju" if S.get("has_unsaved_changes") else "Saglabāt skatu / Versiju", use_container_width=True):
                    default_ver_name = f"{active_rep_label} ({fin_selected_months[0]}–{fin_selected_months[-1]})" if len(fin_selected_months) < len(all_months) else f"{active_rep_label} (v2)"
                    new_ver_name_in = st.text_input("Nosaukums jaunai versijai", value=default_ver_name, key="ov_save_ver_name")
                    save_scope = st.radio("Ko iekļaut?", options=[f"Tikai izvēlēto periodu ({period_span_str})", f"Visus mēnešus ({fmt_period_span(all_months)})"], key="ov_save_scope_radio")
                    tgt_res = view_res if save_scope.startswith("Tikai") else res
                    if st.button("Saglabāt kā JAUNU atskaiti", type="primary", use_container_width=True):
                        if save_report_as_new_or_update(profile, tgt_res, new_ver_name_in.strip())[0]:
                            st.toast(f"Saglabāta versija '{new_ver_name_in}'.")
                            st.rerun()
                    if S.get("current_report_id") and st.button("Pārrakstīt esošo atskaiti", use_container_width=True):
                        if save_report_as_new_or_update(profile, tgt_res, active_rep_label)[0]:
                            st.toast("Atskaite atjaunināta.")
                            st.rerun()

        with bar_c4:
            with st.popover("Lejupielādēt PDF", use_container_width=True):
                safe_fn_co = re.sub(r"[^A-Za-z0-9_\-]+", "_", str(S.active_profile)).strip("_") or "Klients"
                n_sel_m = len(fin_selected_months)
                st.markdown(f"**PDF pārskats ({S.active_profile})**")
                acc_snap_pdf = S.get("loaded_account_details") or []

                if n_sel_m <= 12:
                    st.caption(f"Periods: **{period_span_str}** (iekļauj pārskatā ieslēgtos moduļus).")
                    inv_sp_1, wh_sp_1 = build_inv_and_wh_pdf_specs(res, fin_selected_months, list(view_res.amounts.columns), all_months, acc_snap_pdf, ws_cfg, pdf_show_inv, pdf_show_wh)
                    pdf_bytes, _ = build_professional_pdf_bytes(
                        view_res=view_res, company_name=S.active_profile, report_name=active_rep_label,
                        period_span=period_span_str, fy_start_month=S.get("fy_start_month", 1),
                        commentary_text=str(S.get("commentary") or ""),
                        valves_cfg=ws_cfg.get("valves", {}), show_valves_overlay=pdf_show_v,
                        valves_period_months=fin_selected_months, inv_pdf_spec=inv_sp_1, wh_pdf_spec=wh_sp_1,
                    )
                    if pdf_bytes:
                        st.download_button("Lejupielādēt PDF pārskatu (.pdf)", data=pdf_bytes, file_name=f"THRUVIA_{safe_fn_co}_{fin_selected_months[0]}_{fin_selected_months[-1]}.pdf", mime="application/pdf", type="primary", use_container_width=True, key="dl_pdf_single_btn")
                    else:
                        st.download_button("Lejupielādēt A4 drukas→PDF (.html)", data=build_printable_pdf_html(view_res, S.active_profile, active_rep_label, period_span_str, S.get("fy_start_month", 1)).encode("utf-8"), file_name=f"THRUVIA_{safe_fn_co}.html", mime="text/html", type="primary", use_container_width=True)
                else:
                    st.warning(f"Izvēlēti **{n_sel_m} mēneši**. Vienā PDF failā iekļaujam līdz **12 mēnešiem** skaidrai lasāmībai:")
                    if n_sel_m <= 24:
                        min_split, max_split = max(1, n_sel_m - 12), min(12, n_sel_m - 1)
                        def_split = min(12, max(min_split, n_sel_m // 2))
                        for idx_m_s in range(min_split, max_split + 1):
                            if parse_period_month_year(fin_selected_months[idx_m_s])[0] == 1:
                                def_split = idx_m_s
                                break
                        split_at = st.slider("Mēnešu skaits 1. PDF failā (pārējie ies 2. PDF failā)", min_value=min_split, max_value=max_split, value=def_split, key="pdf_split_slider")
                        split_chunks = [fin_selected_months[:split_at], fin_selected_months[split_at:]]
                    else:
                        split_chunks = [fin_selected_months[i : i + 12] for i in range(0, n_sel_m, 12)]

                    generated_pdfs: list[tuple[str, bytes, str]] = []
                    for ch_i, ch_m in enumerate(split_chunks, start=1):
                        ch_span = fmt_period_span(ch_m)
                        ch_res = filter_result_by_months(res, ch_m, all_months)
                        inv_sp_c, wh_sp_c = build_inv_and_wh_pdf_specs(res, ch_m, list(ch_res.amounts.columns), all_months, acc_snap_pdf, ws_cfg, pdf_show_inv, pdf_show_wh)
                        ch_bytes, _ = build_professional_pdf_bytes(
                            view_res=ch_res, company_name=S.active_profile, report_name=f"{active_rep_label} ({ch_i}. daļa)",
                            period_span=ch_span, fy_start_month=S.get("fy_start_month", 1),
                            commentary_text=(str(S.get("commentary") or "") if ch_i == len(split_chunks) else ""),
                            valves_cfg=ws_cfg.get("valves", {}), show_valves_overlay=pdf_show_v,
                            valves_period_months=ch_m, inv_pdf_spec=inv_sp_c, wh_pdf_spec=wh_sp_c,
                        )
                        if ch_bytes:
                            generated_pdfs.append((f"THRUVIA_{safe_fn_co}_dala{ch_i}_{ch_m[0]}_{ch_m[-1]}.pdf", ch_bytes, ch_span))

                    for idx_g, (fn_g, b_g, sp_g) in enumerate(generated_pdfs, start=1):
                        st.download_button(f"Lejupielādēt {idx_g}. PDF ({sp_g})", data=b_g, file_name=fn_g, mime="application/pdf", type=("primary" if idx_g == 1 else "secondary"), use_container_width=True, key=f"dl_pdf_part_{idx_g}")
                    if len(generated_pdfs) >= 2:
                        z_buf = io.BytesIO()
                        with zipfile.ZipFile(z_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                            for fn_g, b_g, _ in generated_pdfs:
                                zf.writestr(fn_g, b_g)
                        st.download_button(f"Lejupielādēt visus {len(generated_pdfs)} PDF kopā (.zip)", data=z_buf.getvalue(), file_name=f"THRUVIA_{safe_fn_co}_{date.today().isoformat()}_PDF.zip", mime="application/zip", use_container_width=True, key="dl_pdf_zip_all")

        st.markdown(f'<div class="period-banner-pill">Aktīvais pārskata periods: {period_span_str}</div>', unsafe_allow_html=True)

    def _render_main_overview_body() -> None:
        sel_by_year: dict[int, list[str]] = {}
        for m_col in fin_selected_months:
            _, yr = parse_period_month_year(m_col)
            if yr:
                sel_by_year.setdefault(yr, []).append(m_col)
        sel_years_sorted = sorted(sel_by_year.keys())

        table_res_to_render, table_period_title = view_res, period_span_str
        show_cum_table, use_freeze_sides, is_year_comparison_mode = True, False, False
        summary_source_months_for_valves = fin_selected_months

        if len(fin_selected_months) >= 15:
            has_multi_years = len(sel_years_sorted) > 1
            view_opts = ["Pa gadiem (pāršķirams)", "Visi mēneši (ritināms ar fiksētām malām)", "Gadu salīdzinājums"] if has_multi_years else ["Pa periodiem (12 mēn. lapā)", "Visi mēneši (ritināms ar fiksētām malām)"]
            with st.container(border=True):
                my_c1, my_c2 = st.columns([2.1, 2.2], vertical_alignment="center")
                multi_year_view = my_c1.radio(f"Tabulas attēlošanas veids ({period_span_str})", options=view_opts, horizontal=True, key="ov_multi_year_view")
                with my_c2:
                    if multi_year_view == "Pa gadiem (pāršķirams)" and has_multi_years:
                        if "ov_page_year" not in S or S.ov_page_year not in sel_years_sorted:
                            S.ov_page_year = sel_years_sorted[-1]
                        cur_yr_idx = sel_years_sorted.index(S.ov_page_year)
                        pg1, pg2, pg3, pg4 = st.columns([0.85, 1.1, 0.85, 1.5], vertical_alignment="center")
                        if pg1.button("◀ Iepriekšējais", disabled=(cur_yr_idx == 0), use_container_width=True, key="btn_yr_prev"):
                            S.ov_page_year = sel_years_sorted[cur_yr_idx - 1]
                            st.rerun()
                        chosen_yr = pg2.selectbox("Gads", options=sel_years_sorted, index=cur_yr_idx, format_func=lambda y: f"{y}. gads ({len(sel_by_year[y])} mēn.)", label_visibility="collapsed", key="sel_ov_page_yr_box")
                        if chosen_yr != S.ov_page_year:
                            S.ov_page_year = chosen_yr
                            st.rerun()
                        if pg3.button("Nākamais ▶", disabled=(cur_yr_idx == len(sel_years_sorted) - 1), use_container_width=True, key="btn_yr_next"):
                            S.ov_page_year = sel_years_sorted[cur_yr_idx + 1]
                            st.rerun()
                        keep_all_totals = pg4.checkbox(f"KOPĀ / AVG par visu periodu ({len(fin_selected_months)}m)", value=True, key="ov_keep_all_totals_chk")
                        yr_ms = sel_by_year[S.ov_page_year]
                        summary_source_months_for_valves = fin_selected_months if keep_all_totals else yr_ms
                        table_res_to_render = filter_result_by_months(res, yr_ms, all_months, summary_source_months=summary_source_months_for_valves, summary_label_prefix=f"Visi ({len(fin_selected_months)}m)" if keep_all_totals else str(S.ov_page_year))
                        table_period_title = f"{fmt_period_span(yr_ms)} · kopā {period_span_str}"
                    elif multi_year_view == "Pa periodiem (12 mēn. lapā)":
                        chunks = [fin_selected_months[i : i + 12] for i in range(0, len(fin_selected_months), 12)]
                        if "ov_chunk_idx" not in S or S.ov_chunk_idx >= len(chunks):
                            S.ov_chunk_idx = len(chunks) - 1
                        c_idx = S.ov_chunk_idx
                        pg1, pg2, pg3, pg4 = st.columns([0.85, 1.1, 0.85, 1.5], vertical_alignment="center")
                        if pg1.button("◀ Iepriekšējais", disabled=(c_idx == 0), use_container_width=True, key="btn_chk_prev"):
                            S.ov_chunk_idx = c_idx - 1
                            st.rerun()
                        pg2.markdown(f"<div style='text-align:center;font-weight:600;padding-top:6px;'>Lapa {c_idx + 1} / {len(chunks)}</div>", unsafe_allow_html=True)
                        if pg3.button("Nākamais ▶", disabled=(c_idx == len(chunks) - 1), use_container_width=True, key="btn_chk_next"):
                            S.ov_chunk_idx = c_idx + 1
                            st.rerun()
                        keep_all_totals = pg4.checkbox(f"KOPĀ / AVG par visu periodu ({len(fin_selected_months)}m)", value=True, key="ov_keep_all_chk2")
                        ch_ms = chunks[c_idx]
                        summary_source_months_for_valves = fin_selected_months if keep_all_totals else ch_ms
                        table_res_to_render = filter_result_by_months(res, ch_ms, all_months, summary_source_months=summary_source_months_for_valves, summary_label_prefix=f"Visi ({len(fin_selected_months)}m)" if keep_all_totals else f"Lapa {c_idx + 1}")
                        table_period_title = fmt_period_span(ch_ms)
                    elif multi_year_view == "Gadu salīdzinājums":
                        table_res_to_render = aggregate_result_by_years(res, fin_selected_months)
                        table_period_title = f"Gadu salīdzinājums ({period_span_str})"
                        show_cum_table, is_year_comparison_mode = False, True
                    else:
                        use_freeze_sides = True

        any_mod_on = bool((active_modules.get("valves") and is_premium_user) or (active_modules.get("investments") and is_premium_user) or active_modules.get("warehouse"))
        show_v_in_tbl, show_inv_below, show_wh_below = False, False, False

        if any_mod_on:
            layer_cols = st.columns([1.25, 1.45, 1.45, 2.1], vertical_alignment="center")
            layer_changed, col_cursor = False, 0
            if active_modules.get("valves") and is_premium_user:
                old_lv = bool(overview_layers.get("valves", True))
                new_lv = layer_cols[col_cursor].toggle("Ventiļi tabulā", value=old_lv, key="ov_layer_tog_valves")
                if new_lv != old_lv:
                    overview_layers["valves"], layer_changed = new_lv, True
                show_v_in_tbl = new_lv
                col_cursor += 1
            if active_modules.get("investments") and is_premium_user:
                old_li = bool(overview_layers.get("investments", True))
                new_li = layer_cols[col_cursor].toggle("Investīcijas zem tabulas", value=old_li, key="ov_layer_tog_inv")
                if new_li != old_li:
                    overview_layers["investments"], layer_changed = new_li, True
                show_inv_below = new_li
                col_cursor += 1
            if active_modules.get("warehouse"):
                old_lw = bool(overview_layers.get("warehouse", True))
                new_lw = layer_cols[col_cursor].toggle("Noliktava zem tabulas", value=old_lw, key="ov_layer_tog_wh")
                if new_lw != old_lw:
                    overview_layers["warehouse"], layer_changed = new_lw, True
                show_wh_below = new_lw
                col_cursor += 1
            if layer_changed:
                save_workspace_cfg(profile, ws_cfg)
                st.rerun()

        table_periods_now = list(table_res_to_render.amounts.columns)

        with tutorial_spotlight_box("main"):
            st.markdown(
                render_unified_toc_tables_html(
                    table_res_to_render.amounts, table_res_to_render.main, table_res_to_render.kpi, table_res_to_render.row_kinds,
                    title_main=f"Finanšu pārskata tabula — {active_rep_label} | Periods: {table_period_title}",
                    fy_start_month=S.get("fy_start_month", 1), show_cumulative=False, freeze_sides=use_freeze_sides,
                    sections=("main",), sync_scroll=True, valves_cfg=ws_cfg.get("valves", {}),
                    show_valves_overlay=bool(show_v_in_tbl and not is_year_comparison_mode),
                    valves_period_months=summary_source_months_for_valves,
                ),
                unsafe_allow_html=True,
            )

        inv_spec_ov, wh_spec_ov = build_inv_and_wh_pdf_specs(
            res, fin_selected_months, table_periods_now, all_months,
            S.get("loaded_account_details") or [], ws_cfg,
            bool(show_inv_below and not is_year_comparison_mode),
            bool(show_wh_below and not is_year_comparison_mode),
        )
        if inv_spec_ov:
            with tutorial_spotlight_box("__extra_inv__", dim_when_inactive=True):
                st.markdown(
                    render_aligned_extra_module_table_html(
                        title=inv_spec_ov["title"], header_lbl="Investīcijas (I)", periods=table_periods_now,
                        rows_spec=[{"label": inv_spec_ov["row_label"], "values": inv_spec_ov["values"], "bg": "#DBEAFE", "bold": True}],
                        freeze_sides=use_freeze_sides, sync_scroll=True,
                    ),
                    unsafe_allow_html=True,
                )
        if wh_spec_ov:
            with tutorial_spotlight_box("__extra_wh__", dim_when_inactive=True):
                st.markdown(
                    render_aligned_extra_module_table_html(
                        title=wh_spec_ov["title"], header_lbl="Noliktava (I)", periods=table_periods_now,
                        rows_spec=[{"label": wh_spec_ov["row_label"], "values": wh_spec_ov["values"], "bg": "#FEF3C7", "bold": True}],
                        freeze_sides=use_freeze_sides, sync_scroll=True,
                    ),
                    unsafe_allow_html=True,
                )

        with tutorial_spotlight_box("kpi"):
            st.markdown(
                render_unified_toc_tables_html(
                    table_res_to_render.amounts, table_res_to_render.main, table_res_to_render.kpi, table_res_to_render.row_kinds,
                    title_kpi=f"Produktivitātes un atdeves rādītāji | Periods: {table_period_title}",
                    fy_start_month=S.get("fy_start_month", 1), show_cumulative=False, freeze_sides=use_freeze_sides,
                    sections=("kpi",), sync_scroll=True,
                ),
                unsafe_allow_html=True,
            )

        if show_cum_table:
            with tutorial_spotlight_box("cum"):
                st.markdown(
                    render_unified_toc_tables_html(
                        table_res_to_render.amounts, table_res_to_render.main, table_res_to_render.kpi, table_res_to_render.row_kinds,
                        title_cum=f"Uzkrājošie rādītāji | Periods: {table_period_title}",
                        fy_start_month=S.get("fy_start_month", 1), show_cumulative=True, freeze_sides=use_freeze_sides,
                        sections=("cum",), sync_scroll=True,
                    ),
                    unsafe_allow_html=True,
                )

        inject_sync_table_scroll_js()
        st.markdown("---")

        with tutorial_spotlight_box("charts"):
            render_overview_charts(view_res.amounts, view_res.kpi, fy_start_month=S.get("fy_start_month", 1), period_span=period_span_str)

            if getattr(res, "reconciliation", None) is not None and not res.reconciliation.empty:
                with st.expander("Kontrole: Salīdzinājums ar PZA"):
                    st.dataframe(res.reconciliation.style.format(fmt_num), use_container_width=True)

            st.markdown("---")
            if is_premium_user:
                rec_c1, rec_c2 = st.columns([2.6, 1.4], vertical_alignment="center")
                rec_c1.subheader(f"Virtuālā eksperta ieteikumi ({period_span_str})")
                rec_c1.caption("Analīzes sagatavošana var aizņemt 15–30 sekundes.")
                regen_btn = rec_c2.button("Pieprasīt virtuālā eksperta ieteikumus", type="primary", use_container_width=True)

                if regen_btn:
                    precalc_md = build_virtual_expert_precalc_block(res.amounts, res.kpi, res.row_kinds, fin_selected_months)
                    cum_df_md, _, _ = compute_cumulative_toc_df(view_res.amounts, fy_start_month=S.get("fy_start_month", 1))
                    tables_md = (
                        f"{precalc_md}\n\n"
                        + f"Periods: {period_span_str}\n\n"
                        + view_res.amounts.round(0).to_markdown() + "\n\n"
                        + view_res.kpi.round(3).to_markdown() + "\n\n"
                        + "Uzkrājošie:\n" + cum_df_md.round(0).to_markdown()
                    )
                    COMMENT_SYSTEM = (
                        "Tu esi pieredzējis, objektīvs un nosvērts THRUVIA virtuālais eksperts (TOC Caurlaidības grāmatvedība).\n"
                        f"{TOC_CORE_EXPERT_KNOWLEDGE}\n" + (f"{knowledge_file}\n" if knowledge_file else "")
                        + """
STINGRI NOTEIKUMI (VIENMĒR IEVĒRO ŠO FIKSĒTO STRUKTŪRU UN PRECĪZO MATEMĀTIKU):
1. FIKSĒTĀ STRUKTŪRA — VIENMĒR raksti tieši šīs 5 sadaļas ar šiem virsrakstiem (nemaini secību un nosaukumus!):
   ### 1. Sistēmas stāvokļa pārskats
   (3–4 skaidri teikumi par kopējo NP, PR, zaudējumu vs peļņas mēnešu skaitu un sezonalitāti, izmantojot Python kontrolskaitļus.)
   ### 2. Drošības orientieri un griesti (S un OE)
   (PILNĪBĀ AIZPILDĪTA Markdown tabula bez tukšām šūnām ar 4 kolonnām: `Rādītājs | Lūzuma punkts (PR = 1.00) | Veselīgā zona (PR ≥ 1.15) | Faktiskais rādītājs` — rindas: `Realizācija (S) periodā`, `Realizācija (S) vidēji mēnesī`, `Uzturēšanas izmaksas (OE) periodā`, `Uzturēšanas izmaksas (OE) vidēji mēnesī`. Papildus 1–2 teikumi realizācijas apjoma S lielumos pie faktiskā T%.)
   ### 3. Galvenās uzturēšanas izmaksu (OE) pozīcijas un svārstības
   (Informatīvs pārskats par 3–4 lielākajām OE kategorijām un lielākajām mēnešu svārstībām.)
   ### 4. Darbinieku produktivitāte un cenu jutība
   (Īss komentārs par `Eiro Sales / Eiro algas` tendenci un precīza 5% atlaides ietekme — izmanto TIEŠI Python dotos atlaides skaitļus!)
   ### 5. Informatīvi ieteikumi scenāriju pārbaudei
   (3–4 maigi, neuzbāzīgi un konsultatīvi ieteikumi, ko vadībai varētu būt vērtīgi pārbaudīt sadaļā *Scenāriju simulācija*.)
2. KONSULTATĪVS TONIS: Izvairies no pavēlēm ("Jums nekavējoties jādara X") — lieto informatīvu formu ("Dati norāda, ka būtu vērts pievērst uzmanību...", "Simulācijā var pārbaudīt...").
3. STINGRI AIZLIEGTS:
   - Nekad neiesaki pārcelt vai atlikt rēķinu/izmaksu maksājumus uz citu mēnesi (TOC vērtē reālo stāvokli, nevis mākslīgi "skaistus" rādītājus).
   - Nekad nespried par mārketinga kampaņu efektivitāti.
   - Nekad nerēķini no galvas skaitļus, kas jau ir iedoti Python kontrolskaitļu blokā; pārbaudi, lai visi minētie procenti un eiro sakrīt 100%.
4. VALODA UN GARUMS: Raksti nevainojamā latviešu valodā bez pareizrakstības kļūdām, kodolīgi (~550–750 vārdi), un vienmēr pabeidz pēdējo teikumu pilnībā līdz punktam.
"""
                    )
                    with st.spinner("Virtuālais eksperts analizē datus un pārbauda aprēķinus (15–30 sek.)..."):
                        try:
                            r = get_client().messages.create(
                                model=MODEL, max_tokens=4096, system=COMMENT_SYSTEM,
                                messages=[{"role": "user", "content": f"Dati:\n\n{tables_md}\n\nSagatavo Virtuālā eksperta ieteikumus periodam {period_span_str} stingri pēc 5 sadaļu struktūras."}],
                            )
                            S.commentary = "".join(b.text for b in r.content if getattr(b, "type", "") == "text").strip()
                            profile.log_api_usage(2200, 0.022)
                            if S.get("current_report_id") and not is_demo_mode:
                                profile.update_report_commentary(S.current_report_id, pack_commentary_with_account_details(S.commentary, S.get("loaded_account_details")))
                            st.rerun()
                        except Exception as e:
                            st.error(f"Neizdevās uzģenerēt ieteikumus: {e}")

                if S.get("commentary"):
                    with st.container(border=True):
                        st.markdown(S.commentary)
                        st.caption(LEGAL_DISCLAIMER_SHORT)
                        if not is_demo_mode:
                            with st.expander("Rediģēt un saglabāt ieteikumus"):
                                edited_comm = st.text_area("Ieteikumu teksts", value=S.commentary, height=240)
                                if st.button("Saglabāt ieteikumus", type="primary"):
                                    S.commentary = edited_comm
                                    if S.get("current_report_id"):
                                        profile.update_report_commentary(S.current_report_id, pack_commentary_with_account_details(edited_comm, S.get("loaded_account_details")))
                                    st.rerun()
                else:
                    st.caption(f"Nospiediet pogu augstāk, lai saņemtu Virtuālā eksperta ieteikumus periodam **{period_span_str}** (sagatavošana var aizņemt 15–30 sekundes).")
            else:
                st.info(f"**Virtuālā eksperta ieteikumi** ir pieejami **Premium plānā ({billing_cfg['prem_mo_eur']} €/mēn.)**.")

    def _render_valves_tab() -> None:
        vh1, vh2 = st.columns([3.4, 1.1], vertical_alignment="center")
        vh1.subheader(f"Ventiļu sistēma — OE limiti ({period_span_str})")
        if vh2.button("Skatīt izmaiņu vēsturi →", key="valves_to_audit", use_container_width=True):
            S.nav_page = "audit_log"
            st.rerun()

        valves_cfg = ws_cfg.setdefault("valves", {})
        existing_my_set = {parse_period_month_year(m) for m in all_months}
        future_months_clean = [fm for fm in ws_cfg.setdefault("valves_future_months", []) if parse_period_month_year(fm) not in existing_my_set]
        ws_cfg["valves_future_months"] = future_months_clean

        v_sum = compute_valves_summary(res.amounts, res.row_kinds, fin_selected_months, valves_cfg)
        oe_rows_list = [r for r in res.amounts.index if res.row_kinds.get(r) == "OE_CHILD"]
        n_m_v = max(v_sum.get("months_count", len(fin_selected_months)), 1)

        vk1, vk2, vk3, vk4 = st.columns(4)
        vk1.metric("Kopējais OE limits (periodā)", f"{fmt_num(v_sum['total_limit'])} €" if v_sum["configured_count"] > 0 else "Nav iestatīts", delta=(f"Vidēji: {fmt_num(v_sum['total_limit'] / n_m_v)} €/mēn." if v_sum["configured_count"] > 0 else None), delta_color="off")
        vk2.metric("Faktiskie tēriņi (ar limitu)", f"{fmt_num(v_sum['total_fact_limited'])} €", delta=(f"Vidēji: {fmt_num(v_sum['total_fact_limited'] / n_m_v)} €/mēn." if v_sum["configured_count"] > 0 else None), delta_color="off")
        rem_tot = v_sum["total_remaining"]
        vk3.metric("Starpība", f"{rem_tot:+,.0f} €".replace(",", " ") if v_sum["configured_count"] > 0 else "—", delta="Normā" if rem_tot >= 0 else "Pārtēriņš", delta_color="normal" if rem_tot >= 0 else "inverse")
        vk4.metric("Pārsniegtie ventiļi", f"{v_sum['exceeded_count']} / {v_sum['configured_count']}")

        if v_sum["rows"]:
            v_html = ['<div class="toc-table-wrap"><table class="toc-unified" style="width:100%; table-layout:auto;"><thead><tr><th class="th-lbl">OE pozīcija</th><th class="th-kpi">Ventilis / mēn. (€)</th><th class="th-kpi">Fakts AVG / mēn. (€)</th><th class="th-kpi">Ventilis periodā (€)</th><th class="th-kpi">Fakts periodā (€)</th><th class="th-kpi">Starpība (€)</th><th class="th-kpi">Procenti</th><th class="th-kpi">Statuss</th></tr></thead><tbody>']
            for vr in v_sum["rows"]:
                st_txt = vr["Statuss"]
                rbg, tc = ("#FEF2F2", "#DC2626") if st_txt == "Pārsniegts" else (("#FFFBEB", "#B45309") if st_txt == "Tuvojas limitam" else (("#F0FDF4", "#15803D") if st_txt == "Normā" else ("#F8FAFC", "#475569")))
                rem_val = vr["Atlikums / Pārtēriņš (€)"]
                pct_val = vr["Izpilde (%)"]
                rem_s = f"{rem_val:+,.0f}".replace(",", " ") if vr["has_limit"] else "—"
                pct_s = f"{(pct_val - 100.0):+.0f}%" if vr["has_limit"] else "—"
                oe_pos_lbl = vr["OE pozīcija"]
                lim_m_s = fmt_num(vr["Ventilis / mēn. (€)"]) if vr["has_limit"] else "—"
                fact_m_s = fmt_num(vr["Fakts AVG / mēn. (€)"])
                lim_p_s = fmt_num(vr["Limits (€)"]) if vr["has_limit"] else "—"
                fact_p_s = fmt_num(vr["Fakts (€)"])
                v_html.append(f'<tr style="background:#FFF;"><td class="lbl-main" style="background:#F8FAFC;font-weight:600;">{oe_pos_lbl}</td><td class="kpi-col" style="background:#F8FAFC;">{lim_m_s}</td><td class="kpi-col" style="background:#F8FAFC;font-weight:700;color:{tc} !important;">{fact_m_s}</td><td class="kpi-col">{lim_p_s}</td><td class="kpi-col" style="font-weight:700;color:{tc} !important;">{fact_p_s}</td><td class="kpi-col" style="background:{rbg};font-weight:700;color:{tc} !important;">{rem_s}</td><td class="kpi-col" style="background:{rbg};color:{tc} !important;">{pct_s}</td><td class="kpi-col" style="background:{rbg};text-align:center;font-weight:700;color:{tc} !important;">{st_txt}</td></tr>')
            v_html.append("</tbody></table></div>")
            st.markdown("".join(v_html), unsafe_allow_html=True)

        st.markdown("---")
        with st.expander("Iestatīt OE limitus un plānot nākotnes mēnešus", expanded=(v_sum["configured_count"] == 0 or len(future_months_clean) > 0)):
            fp1, fp2, fp3, fp4 = st.columns([1, 1, 1, 1.1])
            for f_c, cnt_m, kf in ((fp1, 3, "v_add_3m"), (fp2, 6, "v_add_6m"), (fp3, 12, "v_add_12m")):
                if f_c.button(f"+ {cnt_m} mēneši uz priekšu", use_container_width=True, key=kf):
                    added = generate_next_month_labels(all_months + future_months_clean, cnt_m)
                    ws_cfg["valves_future_months"] = future_months_clean + added
                    append_audit_event(profile, "Ventiļi", "Plāna mēneši", "—", ", ".join(added))
                    S["valve_ed_ver"] = S.get("valve_ed_ver", 0) + 1
                    st.rerun()
            if future_months_clean and fp4.button("Noņemt nākotnes mēn.", use_container_width=True, key="v_clr_fut"):
                ws_cfg["valves_future_months"] = []
                save_workspace_cfg(profile, ws_cfg)
                st.rerun()

            st.markdown("---")
            qb1, qb2, qb3, qb4 = st.columns([2.0, 1.15, 1.4, 1.1], vertical_alignment="bottom")
            q_oe_sel = qb1.selectbox("OE pozīcija", options=oe_rows_list, key="valve_quick_oe")
            with qb2:
                q_lim_val = eur_space_input("Mēneša limits (€)", default_val=float(valves_cfg.get(q_oe_sel, {}).get("__default__", 0.0) or 0.0), key=f"valve_quick_eur_{q_oe_sel}_{S.get('valve_ed_ver', 0)}")
            q_scope = qb3.selectbox("Piemērot", options=["Visiem mēnešiem (+ nākotnes plānam)", "Tikai nākotnes plāna mēnešiem", "Tikai izvēlētajam periodam"], key="valve_quick_scope")
            if qb4.button("Piemērot limitu", type="primary", use_container_width=True, key="valve_quick_apply"):
                target_ms = (all_months + future_months_clean) if q_scope.startswith("Visiem") else (list(future_months_clean) if q_scope.startswith("Tikai nākotnes") else list(fin_selected_months))
                r_map = valves_cfg.setdefault(q_oe_sel, {})
                if q_scope.startswith("Visiem"):
                    r_map["__default__"] = float(q_lim_val)
                for m_k in target_ms:
                    r_map[m_k] = float(q_lim_val)
                append_audit_event(profile, "Ventiļi", q_oe_sel, "—", f"{fmt_num(q_lim_val)} €/mēn.")
                S["valve_ed_ver"] = S.get("valve_ed_ver", 0) + 1
                st.rerun()

            st.markdown("---")
            matrix_months = list(fin_selected_months) + [fm for fm in future_months_clean if fm not in fin_selected_months]
            mat_rows = [{"OE pozīcija": r_lbl, **{m_c: (fmt_num(lookup_valve_limit_for_month(valves_cfg.get(r_lbl, {}), m_c)) if lookup_valve_limit_for_month(valves_cfg.get(r_lbl, {}), m_c) > 0 else "0") for m_c in matrix_months}} for r_lbl in oe_rows_list]
            ed_valves = st.data_editor(pd.DataFrame(mat_rows), hide_index=True, use_container_width=True, disabled=["OE pozīcija"], key=f"valves_matrix_ed_{S.get('valve_ed_ver', 0)}_{len(matrix_months)}")
            vc_n1, vc_n2 = st.columns([2.4, 1.1], vertical_alignment="bottom")
            v_note = vc_n1.text_input("Piezīme vēsturei (neobligāti)", key="valve_chg_note")
            if vc_n2.button("Saglabāt mēneša limitus", type="primary", use_container_width=True, key="save_valves_matrix_btn"):
                ch_c = 0
                for _, ed_r in ed_valves.iterrows():
                    r_map = valves_cfg.setdefault(ed_r["OE pozīcija"], {})
                    for m_c in matrix_months:
                        old_v, new_v = lookup_valve_limit_for_month(r_map, m_c), parse_spaced_eur(ed_r[m_c], 0.0, False)
                        if abs(new_v - old_v) > 0.01:
                            r_map[m_c] = new_v
                            append_audit_event(profile, "Ventiļi", f"{ed_r['OE pozīcija']} ({m_c})", f"{fmt_num(old_v)} €", f"{fmt_num(new_v)} €", v_note.strip(), persist=False)
                            ch_c += 1
                if ch_c > 0:
                    save_workspace_cfg(profile, ws_cfg)
                    S["valve_ed_ver"] = S.get("valve_ed_ver", 0) + 1
                    st.rerun()

    def _render_investments_tab() -> None:
        st.subheader(f"Investīcijas — TOC I ({period_span_str})")
        pza_inv_series, pza_inv_accounts = compute_pza_investments_by_month(S.get("loaded_account_details") or [], fin_selected_months)
        manual_invs: list[dict] = ws_cfg.setdefault("investments", {}).setdefault("manual", [])
        man_in_period = [mi for mi in manual_invs if not mi.get("month") or mi.get("month") in fin_selected_months]
        pza_tot, man_tot = float(pza_inv_series.sum()), sum(float(x.get("amount", 0) or 0) for x in man_in_period)
        tot_capex = pza_tot + man_tot
        period_np = float(res.amounts.loc["NP", fin_selected_months].astype(float).sum()) if "NP" in res.amounts.index else 0.0
        ik1, ik2, ik3, ik4 = st.columns(4)
        ik1.metric("No PZA", f"{fmt_num(pza_tot)} €")
        ik2.metric("Manuālās (CAPEX)", f"{fmt_num(man_tot)} €")
        ik3.metric("Kopā periodā", f"{fmt_num(tot_capex)} €")
        ik4.metric("TOC ROI = NP / I", f"{(period_np / tot_capex * 100.0):.1f}%" if tot_capex > 0 else "—")

        ic1, ic2 = st.columns([1.2, 1.3], vertical_alignment="top")
        with ic1:
            with st.container(border=True):
                st.markdown("#### 1. No PZA atdalītie investīciju konti")
                if not pza_inv_accounts:
                    st.info("Pašlaik neviens PZA konts nav pārcelts uz Investīcijām.")
                else:
                    st.dataframe(pd.DataFrame([{"PZA konts": it["label"], "Kopā (€)": fmt_num(sum(abs(float(it.get("months", {}).get(m, 0.0) or 0.0)) for m in fin_selected_months))} for it in pza_inv_accounts]), use_container_width=True, hide_index=True)
                if st.button("Atvērt Kontu struktūru →", key="inv_open_acc_exp", use_container_width=True):
                    S.nav_page = "accounts_explorer"
                    st.rerun()
        with ic2:
            with st.container(border=True):
                st.markdown("#### 2. Manuāli pievienotās investīcijas")
                ivk = S.get("inv_form_ver", 0)
                c_a, c_b = st.columns([1.5, 1.0])
                mi_nm = c_a.text_input("Nosaukums *", placeholder="piem., Jauna ražošanas iekārta", key=f"mi_nm_{ivk}")
                mi_mo = c_b.selectbox("Mēnesis", options=fin_selected_months + ["Vispārējs"], key=f"mi_mo_{ivk}")
                c_c, c_d = st.columns([1.0, 1.5])
                with c_c:
                    mi_eur = eur_space_input("Summa (€) *", 0.0, key=f"mi_eur_{ivk}", placeholder="piem., 25 000")
                mi_nt = c_d.text_input("Piezīme", key=f"mi_nt_{ivk}")
                if st.button("Pievienot investīciju", type="primary", use_container_width=True, key="btn_add_manual_inv"):
                    if mi_nm.strip() and mi_eur > 0:
                        manual_invs.insert(0, {"id": f"inv_{int(now_riga().timestamp() * 1000)}", "name": mi_nm.strip(), "month": "" if mi_mo == "Vispārējs" else mi_mo, "amount": float(mi_eur), "note": mi_nt.strip()})
                        append_audit_event(profile, "Investīcijas", mi_nm.strip(), "—", f"{fmt_num(mi_eur)} €", mi_nt.strip(), persist=False)
                        save_workspace_cfg(profile, ws_cfg)
                        S["inv_form_ver"] = ivk + 1
                        st.rerun()
                for mi in man_in_period:
                    mr1, mr2 = st.columns([3.2, 0.8], vertical_alignment="center")
                    mr1.markdown(f"**{mi['name']}** · `{mi.get('month') or 'Vispārējs'}` · **{fmt_num(mi['amount'])} €**")
                    if mr2.button("Dzēst", key=f"del_inv_{mi['id']}", use_container_width=True):
                        ws_cfg["investments"]["manual"] = [x for x in manual_invs if x.get("id") != mi["id"]]
                        save_workspace_cfg(profile, ws_cfg)
                        st.rerun()

    def _render_warehouse_tab() -> None:
        st.subheader(f"Noliktavas aptuvenā novērtēšana un krājumu uzskaite ({period_span_str})")
        wh_cfg = ws_cfg.setdefault("warehouse", default_workspace_cfg()["warehouse"])
        cur_wh_mode = "auto_s_tvc_avg" if not is_premium_user else str(wh_cfg.get("mode") or "auto_s_tvc_avg")
        if cur_wh_mode in ("auto_s_tvc", "auto_prop"):
            cur_wh_mode = "auto_s_tvc_avg"

        if is_premium_user:
            mode_map = {
                "auto_s_tvc_avg": "Automātiskā noliktavas aptuvenā novērtēšana",
                "manual": "Precīza manuālā ievade pa kategorijām (Premium)",
                "erp_excel": "ERP sistēmas Excel / CSV fails (Premium)",
            }
            rev_m, m_lbls = {v: k for k, v in mode_map.items()}, list(mode_map.values())
            new_wh_mode = rev_m[st.radio("Noliktavas novērtēšanas veids", options=m_lbls, index=m_lbls.index(mode_map.get(cur_wh_mode, m_lbls[0])), horizontal=True, key="wh_mode_selector_radio")]
            if new_wh_mode != cur_wh_mode:
                wh_cfg["mode"] = new_wh_mode
                save_workspace_cfg(profile, ws_cfg)
                st.rerun()
        else:
            new_wh_mode = "auto_s_tvc_avg"
            st.info(
                f"**Standarta plānā** darbojas **Automātiskā noliktavas aptuvenā novērtēšana** bez manuālas datu ievades.  \n"
                f"**Premium plānā ({billing_cfg['prem_mo_eur']} €/mēn.)** papildus pieejams: "
                "precīzu noliktavas atlikumu manuālā ievade pa kategorijām (*Izejvielas*, *Nepabeigtie ražojumi (WIP)*, *Gatavā produkcija*), "
                "automātiska **ERP sistēmas Excel/CSV** noliktavas datu ielāde un **krājumu dienu** aprēķins."
            )

        if new_wh_mode == "auto_s_tvc_avg":
            st.caption("Šis ir **aptuvens automātiskais noliktavas novērtējums**, kas palīdz redzēt krājumu uzkrāšanās vai samazināšanās tendenci pa mēnešiem bez papildu uzskaites failiem.")
            wh_auto = compute_warehouse_summary(res.amounts, fin_selected_months, wh_cfg, all_report_months=all_months)
            sb1, sb2, _ = st.columns([1.6, 1.0, 2.4], vertical_alignment="bottom")
            with sb1:
                start_bal_in = eur_space_input("Sākuma noliktavas atlikums perioda sākumā (€, neobligāti)", default_val=float(wh_cfg.get("auto_start_balance", 0.0) or 0.0), key=f"wh_auto_sb_{S.get('wh_sb_ver', 0)}", placeholder="piem., 50 000")
            if sb2.button("Saglabāt sākuma atlik.", type="primary", use_container_width=True, key="wh_save_sb_btn"):
                wh_cfg["auto_start_balance"] = float(start_bal_in)
                save_workspace_cfg(profile, ws_cfg)
                S["wh_sb_ver"] = S.get("wh_sb_ver", 0) + 1
                st.rerun()

            ak1, ak2, ak3 = st.columns(3)
            ak1.metric(f"Aptuvenais noliktavas novērtējums ({fin_selected_months[-1]})", f"{fmt_num(wh_auto['last_val'])} €", delta=f"{wh_auto['delta_last']:+,.0f} € (pret iepr. mēn.)".replace(",", " "))
            ak2.metric("Pēdējā mēneša izmaiņa", f"{float(wh_auto['monthly_delta'].iloc[-1]):+,.0f} €".replace(",", " "))
            ak3.metric("Perioda vidējais novērtējums", f"{fmt_num(wh_auto['avg_val'])} €")

            st.dataframe(pd.DataFrame([
                {"Rādītājs": "Automātiskā noliktavas aptuvenā novērtēšana (€)", **{m: fmt_num(wh_auto["totals"][m]) for m in fin_selected_months}},
                {"Rādītājs": "Mēneša krājumu izmaiņa (+/- €)", **{m: f"{float(wh_auto['monthly_delta'][m]):+,.0f}".replace(",", " ") for m in fin_selected_months}},
            ]), use_container_width=True, hide_index=True)
            return

        if new_wh_mode == "erp_excel":
            erp_up = st.file_uploader("ERP noliktavas fails (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"], key="wh_erp_uploader")
            if erp_up is not None:
                parsed_erp, erp_msg = parse_erp_warehouse_file(erp_up.name, erp_up.getvalue(), all_months)
                if parsed_erp:
                    st.success(erp_msg)
                    if st.button("Saglabāt ERP datus", type="primary", key="save_erp_wh_btn"):
                        wh_cfg["erp_values"], wh_cfg["erp_filename"] = parsed_erp, erp_up.name
                        save_workspace_cfg(profile, ws_cfg)
                        st.rerun()
                else:
                    st.error(erp_msg)
            wh_erp = compute_warehouse_summary(res.amounts, fin_selected_months, wh_cfg, all_report_months=all_months)
            ek1, ek2, ek3 = st.columns(3)
            ek1.metric(f"Atlikums ({fin_selected_months[-1]})", f"{fmt_num(wh_erp['last_val'])} €")
            ek2.metric("Vidējais atlikums", f"{fmt_num(wh_erp['avg_nonzero'])} €")
            ek3.metric("Krājumu dienas", f"{wh_erp['inv_days']:.0f} d." if not pd.isna(wh_erp["inv_days"]) else "—")
            if float(wh_erp["totals"].sum()) > 0:
                st.dataframe(pd.DataFrame([{"Pozīcija": "ERP atlikums (€)", **{m: fmt_num(wh_erp["totals"][m]) for m in fin_selected_months}}]), use_container_width=True, hide_index=True)
            return

        cats_map, vals_map = wh_cfg.setdefault("categories", {"raw": True, "wip": False, "finished": True}), wh_cfg.setdefault("values", {})
        chk_cols = st.columns(3)
        for idx_c, (ck, clbl) in enumerate(WAREHOUSE_CATEGORIES):
            nv = chk_cols[idx_c].checkbox(clbl, value=bool(cats_map.get(ck, False)), key=f"wh_cat_chk_{ck}")
            if nv != bool(cats_map.get(ck, False)):
                cats_map[ck] = nv
                save_workspace_cfg(profile, ws_cfg)
                st.rerun()
        active_cats = [(k, lbl) for k, lbl in WAREHOUSE_CATEGORIES if cats_map.get(k, False)]
        if active_cats:
            wh_rows = [{"Kategorija": clbl, **{m_c: (fmt_num(float(vals_map.get(ck, {}).get(m_c, 0) or 0)) if float(vals_map.get(ck, {}).get(m_c, 0) or 0) > 0 else "0") for m_c in fin_selected_months}} for ck, clbl in active_cats]
            ed_wh = st.data_editor(pd.DataFrame(wh_rows), hide_index=True, use_container_width=True, disabled=["Kategorija"], key=f"wh_ed_{S.get('wh_ed_ver', 0)}")
            if st.button("Saglabāt noliktavas atlikumus", type="primary", key="save_wh_btn"):
                for _, er in ed_wh.iterrows():
                    ck = WH_LABEL_TO_KEY.get(str(er["Kategorija"]))
                    if ck:
                        c_map = vals_map.setdefault(ck, {})
                        for m_c in fin_selected_months:
                            c_map[m_c] = parse_spaced_eur(er[m_c], 0.0, False)
                save_workspace_cfg(profile, ws_cfg)
                S["wh_ed_ver"] = S.get("wh_ed_ver", 0) + 1
                st.rerun()

    enabled_tabs = [("main", "Galvenais pārskats")]
    if active_modules.get("valves") and is_premium_user:
        v_check = compute_valves_summary(res.amounts, res.row_kinds, fin_selected_months, ws_cfg.get("valves", {}))
        enabled_tabs.append(("valves", f"Ventiļi ({v_check['exceeded_count']} pārsn.)" if v_check["exceeded_count"] > 0 else "Ventiļi (OE limiti)"))
    if active_modules.get("investments") and is_premium_user:
        enabled_tabs.append(("investments", "Investīcijas (I)"))
    if active_modules.get("warehouse"):
        enabled_tabs.append(("warehouse", "Noliktava (I)"))

    if len(enabled_tabs) == 1:
        _render_main_overview_body()
    else:
        for tab_obj, (t_code, _) in zip(st.tabs([lbl for _, lbl in enabled_tabs]), enabled_tabs):
            with tab_obj:
                if t_code == "main":
                    _render_main_overview_body()
                elif t_code == "valves":
                    _render_valves_tab()
                elif t_code == "investments":
                    _render_investments_tab()
                elif t_code == "warehouse":
                    _render_warehouse_tab()


# ==============================================================================
# POSMS 2: SCENĀRIJU SIMULĀCIJA (BEZ NONLOCAL — DROŠS SIM_FLAGS VĀRDNĪCAS RISINĀJUMS!)
# ==============================================================================
elif S.nav_page == "simulation":
    st.subheader("Scenāriju simulācija un Jauns projekts")
    st.caption(
        "Šeit ar saviem cipariem un izvēlēto periodu varat brīvi simulēt dažādus vadības lēmumus, saglabāt scenārijus arhīvā "
        "un lejupielādēt PDF pārskatu — neuztraucoties par pamatdatu maiņu."
    )
    if "result" not in S or S.result is None:
        st.info("Vispirms ielādējiet finanšu atskaiti.")
        render_floating_assistant_widget()
        render_app_footer_disclaimer()
        st.stop()

    res = apply_custom_row_order_to_result(strip_excluded_rows(S.result))
    all_months = [c for c in res.amounts.columns if not any(w in c.upper() for w in ("YTD", "AVG", "KOPĀ", "TOTAL"))] or list(res.amounts.columns)
    months_by_year: dict[int, list[str]] = {}
    for m_col in all_months:
        _, yr = parse_period_month_year(m_col)
        if yr:
            months_by_year.setdefault(yr, []).append(m_col)

    s_children = [r for r in res.amounts.index if res.row_kinds.get(r) == "S_CHILD"]
    tvc_children = [r for r in res.amounts.index if res.row_kinds.get(r) == "TVC_CHILD"]
    oe_children = [r for r in res.amounts.index if res.row_kinds.get(r) == "OE_CHILD"]
    sim_preset_opts, _ = ensure_shared_working_period(all_months, months_by_year)

    if S.pop("clear_sim_text_next", False):
        S["sim_situation_text"] = ""
    if "sim_situation_text" not in S:
        S["sim_situation_text"] = ""

    def _on_sim_preset():
        p = S.working_period_preset
        if p.startswith("Visi mēneši"):
            S.working_months_active = list(all_months)
        elif p == "Pēdējie 12 mēneši":
            S.working_months_active = list(all_months[-12:])
        elif p == "Pirmie 6 mēneši":
            S.working_months_active = list(all_months[:6])
        elif p == "Pēdējie 6 mēneši":
            S.working_months_active = list(all_months[-6:])
        else:
            for yr_k, m_list in months_by_year.items():
                if p.startswith(f"{yr_k}. gads"):
                    S.working_months_active = list(m_list)
                    break
        S["sim_ed_ver"] = S.get("sim_ed_ver", 0) + 1

    def _on_sim_months():
        S.working_period_preset = sim_preset_opts[0] if S.working_months_active == list(all_months) else "Manuāla mēnešu izlase"
        S["sim_ed_ver"] = S.get("sim_ed_ver", 0) + 1

    with tutorial_spotlight_box("sim_all"):
        p_col1, p_col2, p_col3, _ = st.columns([1.4, 1.2, 1.25, 2.15], vertical_alignment="bottom")
        p_col1.selectbox("Aktīvais darba periods", options=sim_preset_opts, key="working_period_preset", on_change=_on_sim_preset)
        with p_col2:
            with st.popover(f"Mēnešu izlase ({len(S.get('working_months_active', all_months))}/{len(all_months)})", use_container_width=True):
                st.multiselect("Mēneši", options=all_months, key="working_months_active", on_change=_on_sim_months, label_visibility="collapsed")
        if p_col3.button("Notīrīt izmaiņas (uz 0)", use_container_width=True):
            for r_nm in s_children + tvc_children + oe_children:
                S[f"sim_pct_{r_nm}"], S[f"sim_eur_{r_nm}"] = 0.0, 0.0
            S["np_enabled"], S["np_s_eur"], S["np_mat_eur"], S["np_deliv_eur"] = False, 0.0, 0.0, 0.0
            S["clear_sim_text_next"] = True
            S["sim_ed_ver"] = S.get("sim_ed_ver", 0) + 1
            st.rerun()

        selected_months = [m for m in all_months if m in S.get("working_months_active", all_months)]
        if not selected_months:
            st.warning("Izvēlieties vismaz vienu mēnesi.")
            st.stop()

        sim_period_span = fmt_period_span(selected_months)
        st.markdown(f'<div class="period-banner-pill">Simulācijas bāzes periods: {sim_period_span}</div>', unsafe_allow_html=True)
        base_sum = res.amounts[selected_months].copy().astype(float).sum(axis=1)

        with st.expander("Aprakstīt vai ierunāt situāciju (automātiski aizpilda tabulu; pēc tam var brīvi labot manuāli)", expanded=True):
            d_c1, d_c2 = st.columns([2.2, 1], vertical_alignment="top")
            audio_val = d_c2.audio_input("Balss ieraksts", key=f"sim_audio_in_{S.get('sim_audio_ver', 0)}") if hasattr(st, "audio_input") else None
            if audio_val is not None:
                ab = audio_val.getvalue()
                ah = hashlib.md5(ab).hexdigest()
                if S.get("last_audio_hash") != ah:
                    S["last_audio_hash"] = ah
                    tr_t, _ = transcribe_wav_bytes_lv(ab)
                    if tr_t:
                        S["sim_situation_text"] = (S.get("sim_situation_text", "").strip() + " " + tr_t).strip()
                        st.rerun()
            d_c1.text_area("Situācijas apraksts", key="sim_situation_text", placeholder="Piemēram: Paceļam pārdošanu par 10%, mārketings +15 000 EUR...", height=82)
            if st.button("Piemērot situāciju simulācijai", type="primary") and str(S.get("sim_situation_text") or "").strip():
                with st.spinner("Analizē situāciju un aizpilda tabulu..."):
                    try:
                        parsed = parse_simulation_dialog_with_claude(str(S["sim_situation_text"]).strip(), s_children, tvc_children, oe_children)
                        for kp, vp in parsed.get("pct_changes", {}).items():
                            if kp in s_children + tvc_children + oe_children:
                                S[f"sim_pct_{kp}"] = float(vp)
                        for ke, ve in parsed.get("eur_changes", {}).items():
                            if ke in s_children + tvc_children + oe_children:
                                S[f"sim_eur_{ke}"] = float(ve)
                        np_d = parsed.get("new_product", {})
                        if np_d.get("enabled"):
                            S["np_enabled"], S["np_name"] = True, str(np_d.get("name") or "Jauns produkts / projekts")
                            S["np_s_eur"], S["np_mat_eur"], S["np_deliv_eur"] = float(np_d.get("s_eur") or 0), float(np_d.get("tvc_mat_eur") or 0), float(np_d.get("tvc_deliv_eur") or 0)
                        S["sim_ed_ver"] = S.get("sim_ed_ver", 0) + 1
                        st.rerun()
                    except Exception as e:
                        st.error(f"Kļūda: {e}")

        st.markdown(f"#### 1. Esošās darbības izmaiņas (% un/vai € kopā periodā: {sim_period_span})")
        st.caption("Pie `%` varat rakstīt gan `10`, gan `10%`; pie `+/- €` varat rakstīt `10 000` vai `-5 000`. Izdzēsta šūna automātiski kļūst par `0`.")

        pct_changes, eur_changes, sim_ver = {}, {}, S.get("sim_ed_ver", 0)
        sim_flags = {"manual_changed_while_text_present": False, "had_none_cleared": False}

        def _fmt_pct_cell(v: float) -> str:
            if abs(v) < 1e-6:
                return "0%"
            return f"{v:.0f}%" if float(v).is_integer() else f"{v:.1f}%"

        def _render_compact_sim_editor(group_rows: list[str], key_prefix: str) -> None:
            for r_nm in group_rows:
                S.setdefault(f"sim_pct_{r_nm}", 0.0)
                S.setdefault(f"sim_eur_{r_nm}", 0.0)

            snap_key = f"sim_init_df_{key_prefix}_{sim_ver}_{len(selected_months)}"
            if snap_key not in S:
                S[snap_key] = pd.DataFrame({
                    "Pozīcija": group_rows,
                    "Bāze (€)": [f"{fmt_num(base_sum.get(r, 0.0))} €" for r in group_rows],
                    "Izmaiņa %": [_fmt_pct_cell(float(S[f"sim_pct_{r}"])) for r in group_rows],
                    "Izmaiņa +/- €": [fmt_num(S[f"sim_eur_{r}"]) if abs(float(S[f"sim_eur_{r}"])) > 0.01 else "0" for r in group_rows],
                })

            ed = st.data_editor(
                S[snap_key], hide_index=True, use_container_width=True, height=(len(group_rows) + 1) * 35 + 10,
                disabled=["Pozīcija", "Bāze (€)"], key=f"compact_sim_{key_prefix}_{sim_ver}_{len(selected_months)}",
                column_config={
                    "Pozīcija": st.column_config.TextColumn("Pozīcija", width="large"),
                    "Bāze (€)": st.column_config.TextColumn("Bāze (€)", width="small"),
                    "Izmaiņa %": st.column_config.TextColumn("Izmaiņa %", width="small"),
                    "Izmaiņa +/- €": st.column_config.TextColumn("Izmaiņa +/- €", width="small"),
                },
            )
            for _, row_ed in ed.iterrows():
                rn = row_ed["Pozīcija"]
                raw_p, raw_e = row_ed["Izmaiņa %"], row_ed["Izmaiņa +/- €"]
                if raw_p is None or str(raw_p).strip() in ("", "None", "nan") or raw_e is None or str(raw_e).strip() in ("", "None", "nan"):
                    sim_flags["had_none_cleared"] = True
                pv = parse_pct_input(raw_p, default=0.0)
                ev = parse_spaced_eur(raw_e, default=0.0, allow_negative=True)

                if abs(pv - float(S[f"sim_pct_{rn}"])) > 1e-5 or abs(ev - float(S[f"sim_eur_{rn}"])) > 1e-5:
                    if str(S.get("sim_situation_text") or "").strip():
                        sim_flags["manual_changed_while_text_present"] = True
                S[f"sim_pct_{rn}"], S[f"sim_eur_{rn}"] = pv, ev
                pct_changes[rn], eur_changes[rn] = pv, ev

        sl_c, sr_c = st.columns([1, 1.15])
        with sl_c:
            st.markdown('<div class="sim-col-header-s">S — Ieņēmumi (Sales)</div>', unsafe_allow_html=True)
            _render_compact_sim_editor(s_children, "S")
            st.markdown('<div class="sim-col-header-tvc" style="margin-top:8px;">TVC — Pilnībā mainīgās izmaksas</div>', unsafe_allow_html=True)
            _render_compact_sim_editor(tvc_children, "TVC")
        with sr_c:
            st.markdown('<div class="sim-col-header-oe">Uzturēšanas izmaksas (OE)</div>', unsafe_allow_html=True)
            _render_compact_sim_editor(oe_children, "OE")

        if sim_flags["manual_changed_while_text_present"]:
            S["clear_sim_text_next"] = True
            S["sim_ed_ver"] = sim_ver + 1
            st.rerun()
        elif sim_flags["had_none_cleared"]:
            S["sim_ed_ver"] = sim_ver + 1
            st.rerun()

        st.markdown("#### 2. Jauns produkts / projekts")
        for knp, dnp in (("np_enabled", False), ("np_name", "Jauns produkts / projekts"), ("np_s_eur", 0.0), ("np_mat_eur", 0.0), ("np_deliv_eur", 0.0)):
            S.setdefault(knp, dnp)
        np_enable = st.checkbox("Iekļaut jaunu produktu / projektu kopējā simulācijā", key="np_enabled")
        np_s_val, np_mat_val, np_deliv_val, new_prod_summary_txt = 0.0, 0.0, 0.0, ""
        np_clean_title = str(S.get("np_name") or "Jauns produkts / projekts").strip()
        if np_enable:
            with st.container(border=True):
                nc1, nc2, nc3, nc4 = st.columns([1.4, 1, 1, 1])
                np_clean_title = nc1.text_input("Nosaukums", key="np_name").strip() or "Jauns produkts / projekts"
                np_mode = nc1.radio("TVC veids", options=["Summas (€)", "% no S"], horizontal=True, key="np_mode_radio")
                with nc2:
                    np_s_val = eur_space_input("Produkta S (€)", float(S.get("np_s_eur", 0.0)), key=f"np_s_in_{sim_ver}")
                    S["np_s_eur"] = np_s_val
                with nc3:
                    if np_mode == "Summas (€)":
                        np_mat_val = eur_space_input("Materiāli (€)", float(S.get("np_mat_eur", 0.0)), key=f"np_mat_in_{sim_ver}")
                        S["np_mat_eur"] = np_mat_val
                    else:
                        np_mat_val = np_s_val * (st.number_input("Materiāli (% no S)", 0.0, 100.0, 55.0, 1.0) / 100.0)
                with nc4:
                    if np_mode == "Summas (€)":
                        np_deliv_val = eur_space_input("Piegāde (€)", float(S.get("np_deliv_eur", 0.0)), key=f"np_del_in_{sim_ver}")
                        S["np_deliv_eur"] = np_deliv_val
                    else:
                        np_deliv_val = np_s_val * (st.number_input("Piegāde (% no S)", 0.0, 100.0, 7.0, 1.0) / 100.0)
                new_prod_summary_txt = f"{np_clean_title} — S: {fmt_num(np_s_val)} €, TVC: {fmt_num(np_mat_val + np_deliv_val)} €, T: {fmt_num(np_s_val - np_mat_val - np_deliv_val)} €"
                st.info(new_prod_summary_txt)

        sim_sum, sim_row_kinds = base_sum.copy(), dict(res.row_kinds)
        for rn in s_children + tvc_children + oe_children:
            if rn in sim_sum.index:
                sim_sum.loc[rn] = base_sum.loc[rn] * (1.0 + pct_changes.get(rn, 0.0) / 100.0) + eur_changes.get(rn, 0.0)

        old_s_b, old_s_s = (float(base_sum.loc[s_children].sum()), float(sim_sum.loc[s_children].sum())) if s_children else (float(base_sum.get("S", 0.0)), float(sim_sum.get("S", 0.0)))
        old_tvc_b, old_tvc_s = (float(base_sum.loc[tvc_children].sum()), float(sim_sum.loc[tvc_children].sum())) if tvc_children else (float(base_sum.get("TVC", 0.0)), float(sim_sum.get("TVC", 0.0)))
        np_tvc_tot, np_t_tot = np_mat_val + np_deliv_val, np_s_val - (np_mat_val + np_deliv_val)
        has_np = bool(np_enable and (np_s_val != 0 or np_tvc_tot != 0))
        old_s_sub, np_s_lbl = "Esošā darbība kopā (S)", f"{np_clean_title} (S)"
        old_tvc_sub, np_tvc_lbl = "Esošā darbība kopā (TVC)", f"{np_clean_title} (TVC)"
        old_t_lbl, np_t_lbl = "Esošā darbība kopā (T)", f"{np_clean_title} (T)"

        s_disp, tvc_disp, t_disp = [], [], []
        if has_np:
            if len(s_children) > 1:
                base_sum.loc[old_s_sub], sim_sum.loc[old_s_sub], sim_row_kinds[old_s_sub] = old_s_b, old_s_s, "S_SUBTOTAL"
                s_disp.append(old_s_sub)
                for sc in s_children:
                    sim_row_kinds[sc] = "S_DETAIL"
                    s_disp.append(sc)
            elif len(s_children) == 1:
                sim_row_kinds[s_children[0]] = "S_SUBTOTAL"
                s_disp.append(s_children[0])
            base_sum.loc[np_s_lbl], sim_sum.loc[np_s_lbl], sim_row_kinds[np_s_lbl] = 0.0, np_s_val, "S_NEW_PROD"
            s_disp.append(np_s_lbl)

            if len(tvc_children) > 1:
                base_sum.loc[old_tvc_sub], sim_sum.loc[old_tvc_sub], sim_row_kinds[old_tvc_sub] = old_tvc_b, old_tvc_s, "TVC_SUBTOTAL"
                tvc_disp.append(old_tvc_sub)
                for tc in tvc_children:
                    sim_row_kinds[tc] = "TVC_DETAIL"
                    tvc_disp.append(tc)
            elif len(tvc_children) == 1:
                sim_row_kinds[tvc_children[0]] = "TVC_SUBTOTAL"
                tvc_disp.append(tvc_children[0])
            base_sum.loc[np_tvc_lbl], sim_sum.loc[np_tvc_lbl], sim_row_kinds[np_tvc_lbl] = 0.0, np_tvc_tot, "TVC_NEW_PROD"
            tvc_disp.append(np_tvc_lbl)

            base_sum.loc[old_t_lbl], sim_sum.loc[old_t_lbl], sim_row_kinds[old_t_lbl] = old_s_b - old_tvc_b, old_s_s - old_tvc_s, "T_SUBTOTAL"
            base_sum.loc[np_t_lbl], sim_sum.loc[np_t_lbl], sim_row_kinds[np_t_lbl] = 0.0, np_t_tot, "T_NEW_PROD"
            t_disp.extend([old_t_lbl, np_t_lbl])
        else:
            s_disp, tvc_disp = list(s_children), list(tvc_children)

        sim_sum.loc["S"] = old_s_s + (np_s_val if has_np else 0.0)
        sim_sum.loc["TVC"] = old_tvc_s + (np_tvc_tot if has_np else 0.0)
        sim_sum.loc["T"] = sim_sum.loc["S"] - sim_sum.loc["TVC"]
        if oe_children:
            sim_sum.loc["OE"] = sim_sum.loc[oe_children].sum()
        sim_sum.loc["NP"] = sim_sum.loc["T"] - sim_sum.loc["OE"]

        ord_sim = [r for r in (["S"] + s_disp + ["TVC"] + tvc_disp + ["T"] + t_disp + ["OE"] + oe_children + ["NP"]) if r in sim_sum.index]
        base_sum, sim_sum = base_sum.loc[ord_sim], sim_sum.loc[ord_sim]
        diff_sum = sim_sum - base_sum
        summary_amounts = pd.DataFrame({"Bāze KOPĀ": base_sum, "Simulācija KOPĀ": sim_sum, "Δ Izmaiņa (€)": diff_sum}, index=ord_sim)

        sim_main = {}
        for c in summary_amounts.columns:
            sim_main[c] = summary_amounts[c]
            ps = pd.Series(np.nan, index=ord_sim, dtype=float)
            if c == "Δ Izmaiņa (€)":
                for rk in ord_sim:
                    bv, dv = base_sum.loc[rk], diff_sum.loc[rk]
                    ps.loc[rk] = (dv / abs(bv)) if bv != 0 else ((dv / np_s_val) if (has_np and rk in (np_tvc_lbl, np_t_lbl) and np_s_val > 0) else (1.0 if (has_np and rk == np_s_lbl and np_s_val > 0) else np.nan))
            else:
                st_c, so_c = summary_amounts.loc["S", c], (old_s_b if c == "Bāze KOPĀ" else old_s_s)
                for rk in ord_sim:
                    vk = summary_amounts.loc[rk, c]
                    ps.loc[rk] = (vk / np_s_val) if (has_np and c == "Simulācija KOPĀ" and rk in (np_tvc_lbl, np_t_lbl) and np_s_val > 0) else ((vk / so_c) if (has_np and rk in (old_tvc_sub, old_t_lbl) and so_c > 0) else ((vk / st_c) if st_c else np.nan))
            sim_main[f"%|{c}"] = ps

        sim_main_df = pd.DataFrame(sim_main, index=summary_amounts.index)
        sim_kpi_df = pd.DataFrame({"Bāze KOPĀ": _calc_kpi_for_series(summary_amounts["Bāze KOPĀ"]), "Simulācija KOPĀ": _calc_kpi_for_series(summary_amounts["Simulācija KOPĀ"])})

        st.markdown("---")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Simulētais S", f"{fmt_num(sim_sum['S'])} €", delta=f"{diff_sum['S']:+,.0f} €".replace(",", " "))
        m2.metric("Simulētais T", f"{fmt_num(sim_sum['T'])} €", delta=f"{diff_sum['T']:+,.0f} €".replace(",", " "))
        m3.metric("Simulētās OE", f"{fmt_num(sim_sum['OE'])} €", delta=f"{diff_sum['OE']:+,.0f} €".replace(",", " "), delta_color="inverse")
        m4.metric("Simulētā Neto Peļņa (NP)", f"{fmt_num(sim_sum['NP'])} €", delta=f"{diff_sum['NP']:+,.0f} €".replace(",", " "))

        st.markdown(
            render_unified_toc_tables_html(
                summary_amounts, sim_main_df, sim_kpi_df, sim_row_kinds,
                title_main=f"Simulētā tabula — {active_rep_label} | Periods: {sim_period_span}",
                title_kpi=f"Simulētie produktivitātes rādītāji | Periods: {sim_period_span}",
                grey_cols={"Bāze KOPĀ"}, muted_cols={"Δ Izmaiņa (€)"}, fy_start_month=S.get("fy_start_month", 1),
                show_cumulative=False, lbl_width_px=370, sections=("main", "kpi"), sync_scroll=False,
            ),
            unsafe_allow_html=True,
        )

        st.markdown("---")
        st.caption("Veikto simulāciju varat saglabāt savā arhīvā (sadaļā *Atskaites un Simulācijas*) vai uzreiz lejupielādēt kā PDF pārskatu.")
        sim_pdf_bytes = build_simulation_pdf_bytes(
            summary_amounts=summary_amounts, sim_main_df=sim_main_df, sim_kpi_df=sim_kpi_df, sim_row_kinds=sim_row_kinds,
            company_name=S.active_profile, report_name=active_rep_label, period_span=sim_period_span,
            situation_text=str(S.get("sim_situation_text") or ""), new_prod_summary=new_prod_summary_txt,
        )
        safe_sim_co = re.sub(r"[^A-Za-z0-9_\-]+", "_", str(S.active_profile)).strip("_") or "Klients"

        if is_demo_mode:
            if sim_pdf_bytes:
                st.download_button("Lejupielādēt simulāciju (PDF)", data=sim_pdf_bytes, file_name=f"THRUVIA_Simulacija_{safe_sim_co}_{date.today().isoformat()}.pdf", mime="application/pdf", type="primary")
        else:
            sv_c1, sv_c2, sv_c3 = st.columns([1.8, 1.1, 1.1], vertical_alignment="bottom")
            sim_save_name = sv_c1.text_input("Simulācijas nosaukums", value=f"Simulācija ({now_riga().strftime('%d.%m.%Y %H:%M')})")
            if sv_c2.button("Saglabāt simulāciju arhīvā", type="primary", use_container_width=True):
                sim_payload = json.dumps({"pct_changes": pct_changes, "eur_changes": eur_changes, "situation_description": str(S.get("sim_situation_text") or "").strip(), "selected_months": selected_months, "new_product": {"enabled": np_enable, "name": S.get("np_name", ""), "s_eur": np_s_val, "tvc_mat_eur": np_mat_val, "tvc_deliv_eur": np_deliv_val}}, ensure_ascii=False)
                if profile.save_report(report_name=sim_save_name.strip() or "Simulācija", file_name="SIM::SCENARIO", res_obj=res, commentary=sim_payload)[0]:
                    st.toast("Simulācija saglabāta arhīvā.")
                    st.rerun()
            if sim_pdf_bytes:
                sv_c3.download_button("Lejupielādēt simulāciju (PDF)", data=sim_pdf_bytes, file_name=f"THRUVIA_Simulacija_{safe_sim_co}_{date.today().isoformat()}.pdf", mime="application/pdf", use_container_width=True, key="dl_sim_pdf_btn")


# ==============================================================================
# POSMS 3: KONTU STRUKTŪRA (4 APAKŠGRUPU POGAS TIEŠI ZEM RĪKJOSLAS + SKAIDRS APRAKSTS)
# ==============================================================================
elif S.nav_page == "accounts_explorer":
    has_live_pza = ("cls_df" in S and S.cls_df is not None and not S.cls_df.empty and "analysis" in S and S.analysis is not None)
    snap_details: list[dict] = S.get("loaded_account_details") or []
    saved_maps = [] if is_demo_mode else profile.list_saved_mappings()
    res_for_exp = S.get("result")
    res_month_cols = [c for c in res_for_exp.amounts.columns if not any(w in str(c).upper() for w in ("YTD", "AVG", "KOPĀ"))] if res_for_exp is not None else []
    exp_period_span = fmt_period_span(res_month_cols) if res_month_cols else "—"

    if not has_live_pza and not snap_details and not saved_maps:
        st.info("Nav saglabātu kontu. Augšupielādējiet PZA sadaļā **+ Jauns PZA**.")
        render_floating_assistant_widget()
        render_app_footer_disclaimer()
        st.stop()

    all_acc_items = build_account_details_snapshot(S.analysis.leaves, S.cls_df, S.analysis.ex.period_cols) if has_live_pza else (snap_details or [{"id": str(m["id"]), "row": "—", "label": m.get("account_label", ""), "display_label": m.get("account_label", ""), "path": m.get("path_label", ""), "group": normalize_group_key(m.get("toc_group", "OE_OTHER")), "months": {}, "total": 0.0} for m in saved_maps])
    show_inv_group = bool((active_modules.get("investments", False) and is_premium_user) or any(get_main_code(it.get("group", "")) == "INV" for it in all_acc_items))
    existing_sub_labels = [lbl for k, lbl in SUBGROUP_LABELS.items() if k not in ("EXCLUDED", "INV_CAPEX") and (k.startswith("DEMO_") == bool(is_demo_mode))] or [lbl for k, lbl in SUBGROUP_LABELS.items() if k not in ("EXCLUDED", "INV_CAPEX")]
    dest_sub_options = list(existing_sub_labels) + ([INVESTMENT_LABEL] if show_inv_group else []) + [EXCLUDED_LABEL]
    mc_badge = {"S": "[S]", "TVC": "[TVC]", "OE": "[OE]", "INV": "[I]", "EXCL": "[Neiekļ.]"}
    _fmt_acc = lambda it: f"{mc_badge.get(get_main_code(normalize_group_key(it.get('group', 'OE_OTHER'))), '')} {SUBGROUP_LABELS.get(normalize_group_key(it.get('group', 'OE_OTHER')), '')} ▸ {it['label']} ({fmt_num(abs(float(it.get('total', 0.0))))} €)"

    if "acc_mgr_tool" not in S:
        S.acc_mgr_tool = "move"

    with tutorial_spotlight_box("accounts_tools"):
        tb1, tb2, tb3, tb4, tb5 = st.columns([1.2, 1.2, 1.2, 1.1, 1.15], vertical_alignment="center")
        if tb1.button("1. Pārvietot kontus", type=("primary" if S.acc_mgr_tool == "move" else "secondary"), use_container_width=True, key="acc_bar_mv"):
            S.acc_mgr_tool = "move"
            st.rerun()
        if tb2.button("2. Apvienot apakšgrupas", type=("primary" if S.acc_mgr_tool == "merge" else "secondary"), use_container_width=True, key="acc_bar_mg"):
            S.acc_mgr_tool = "merge"
            st.rerun()
        if tb3.button("3. Izveidot apakšgrupu", type=("primary" if S.acc_mgr_tool == "new" else "secondary"), use_container_width=True, key="acc_bar_nw"):
            S.acc_mgr_tool = "new"
            st.rerun()
        if tb4.button("4. Pārdēvēt grupu", type=("primary" if S.acc_mgr_tool == "rename" else "secondary"), use_container_width=True, key="acc_bar_rn"):
            S.acc_mgr_tool = "rename"
            st.rerun()
        with tb5:
            if S.get("has_unsaved_changes") and not is_demo_mode:
                with st.popover("Saglabāt izmaiņas", use_container_width=True):
                    ver_nm = st.text_input("Jaunas versijas nosaukums", value=f"{active_rep_label} (rediģēts)", key="exp_save_ver_nm")
                    if st.button("Saglabāt kā JAUNU versiju", type="primary", use_container_width=True):
                        if save_report_as_new_or_update(profile, S.result, ver_nm)[0]:
                            st.rerun()
                    if S.get("current_report_id") and st.button("Pārrakstīt esošo", use_container_width=True):
                        if save_report_as_new_or_update(profile, S.result, active_rep_label)[0]:
                            st.rerun()

        with st.container(border=True):
            if S.acc_mgr_tool == "move":
                f1, f2, f3, f4 = st.columns([1.3, 2.0, 1.4, 0.85], vertical_alignment="bottom")
                used_subs = sorted({SUBGROUP_LABELS.get(normalize_group_key(it["group"]), it["group"]) for it in all_acc_items}, key=lambda x: GROUP_SORT_ORDER.get(LABEL_TO_KEY.get(x, "OE_OTHER"), 50))
                f_src = f1.selectbox("No kuras grupas izņemt", options=["Visas apakšgrupas"] + used_subs, key="mgr_filter_src_sub")
                filt_map = {_fmt_acc(it): it["label"] for it in all_acc_items if f_src == "Visas apakšgrupas" or SUBGROUP_LABELS.get(normalize_group_key(it["group"]), it["group"]) == f_src}
                sel_accs = f2.multiselect(f"Izvēlieties kontus ({len(filt_map)})", options=list(filt_map.keys()), key="mgr_mv_accs")
                dest_sel = f3.selectbox("Uz kuru apakšgrupu pārlikt", options=dest_sub_options, key="mgr_mv_dest")
                if f4.button("Pārvietot", type="primary", use_container_width=True, key="mgr_btn_mv") and sel_accs:
                    if move_specific_accounts_to_subgroup([filt_map[k] for k in sel_accs], dest_sel, get_main_code(LABEL_TO_KEY.get(dest_sel, "OE_OTHER")), profile)[0]:
                        st.rerun()
            elif S.acc_mgr_tool == "merge":
                m1, m2, m3 = st.columns([1.6, 1.6, 1.0], vertical_alignment="bottom")
                ss_m = m1.selectbox("Apakšgrupa, kuru apvienot", options=existing_sub_labels, key="mgr_mrg_src")
                ts_m = m2.selectbox("Pievienot pie apakšgrupas", options=[x for x in existing_sub_labels if x != ss_m] or existing_sub_labels, key="mgr_mrg_tgt")
                if m3.button("Apvienot", type="primary", use_container_width=True, key="mgr_btn_mrg"):
                    if merge_subgroups_everywhere(ss_m, ts_m, profile)[0]:
                        st.rerun()
            elif S.acc_mgr_tool == "new":
                am_all = {_fmt_acc(it): it["label"] for it in all_acc_items}
                n1, n2, n3, n4 = st.columns([1.4, 1.3, 1.5, 0.9], vertical_alignment="bottom")
                ns_nm = n1.text_input("Jaunās apakšgrupas nosaukums", key="mgr_new_lbl")
                ns_mc = n2.selectbox("Lielā TOC grupa", options=["Uzturēšanas izmaksas (OE)", "TVC (Pilnībā mainīgās izmaksas)", "S (Ieņēmumi)"], key="mgr_new_mc")
                ns_ac = n3.multiselect("Konti (neobligāti)", options=list(am_all.keys()), key="mgr_new_accs")
                if n4.button("Izveidot", type="primary", use_container_width=True, key="mgr_btn_new") and ns_nm.strip():
                    if move_specific_accounts_to_subgroup([am_all[k] for k in ns_ac], ns_nm.strip(), "S" if ns_mc.startswith("S") else ("TVC" if ns_mc.startswith("TVC") else "OE"), profile)[0]:
                        st.rerun()
            else:
                r1, r2, r3 = st.columns([1.6, 1.6, 1.0], vertical_alignment="bottom")
                os_r = r1.selectbox("Esošā apakšgrupa", options=existing_sub_labels, key="exp_rn_old")
                ns_r = r2.text_input("Jaunais nosaukums", key="exp_rn_new")
                if r3.button("Pārdēvēt", type="primary", use_container_width=True, key="exp_btn_rn_sub") and ns_r.strip():
                    if rename_subgroup_everywhere(os_r, ns_r.strip(), profile)[0]:
                        st.rerun()

    with tutorial_spotlight_box("accounts_why"):
        st.subheader(f"Kontu struktūra ({exp_period_span})")
        st.markdown(
            f"Šeit redzami visi PZA konti, kas veido pārskata 5 pamatblokus (aktīvā atskaite: **{active_rep_label}**). "
            "Atveriet jebkuru apakšgrupu, lai pārbaudītu katra konta summas pa mēnešiem, vai izmantojiet 4 darbību pogas augstāk kontu pārkārtošanai."
        )
        st.markdown(
            '<div class="toc-caution-box"><b>Brīdinājums:</b> pašam pārvietojot kontus starp lielajām TOC grupām '
            '(<b>S</b>, <b>TVC</b> vai <b>OE</b>), izmainīsies uzņēmuma Caurlaidība (<b>T%</b>), produktivitāte (<b>PR</b>), '
            'Neto peļņa (<b>NP</b>) un scenāriju simulāciju rezultāti. Pirms lielās grupas maiņas iesakām pārliecināties pie MI Asistenta.</div>',
            unsafe_allow_html=True,
        )

        main_secs = [("S", MAIN_ROW_DISPLAY_LABELS["S"], "#FFF200", "#0F172A"), ("TVC", MAIN_ROW_DISPLAY_LABELS["TVC"], "#C55A11", "#FFFFFF"), ("OE", MAIN_ROW_DISPLAY_LABELS["OE"], "#F4B183", "#0F172A")] + ([("INV", INVESTMENT_LABEL, "#DBEAFE", "#1E3A8A")] if show_inv_group else []) + [("EXCL", EXCLUDED_LABEL, "#E2E8F0", "#0F172A")]
        for m_code, m_title, bg_hex, fg_hex in main_secs:
            gks = [k for k, (_, mc) in GROUPS.items() if mc == m_code]
            m_items = [it for it in all_acc_items if normalize_group_key(it.get("group", "")) in gks]
            m_tot = sum((float(it.get("total", 0.0)) if m_code == "S" else abs(float(it.get("total", 0.0)))) for it in m_items)
            st.markdown(f'<div style="background:{bg_hex};color:{fg_hex};padding:8px 14px;border-radius:8px;font-weight:700;font-size:14px;margin:12px 0 6px 0;display:flex;justify-content:space-between;"><span>{m_title} ({fmt_acc_count_lv(len(m_items))})</span><span>Kopā ({exp_period_span}): {fmt_num(m_tot)} €</span></div>', unsafe_allow_html=True)
            for gk in gks:
                gi = [it for it in m_items if normalize_group_key(it.get("group", "")) == gk]
                if not gi:
                    continue
                slbl = SUBGROUP_LABELS.get(gk, gk)
                stot = sum((float(it.get("total", 0.0)) if m_code == "S" else abs(float(it.get("total", 0.0)))) for it in gi)
                with st.expander(f"{slbl} — {fmt_acc_count_lv(len(gi))} | Kopā: {fmt_num(stot)} €", expanded=False):
                    for it in gi:
                        with st.expander(f"{it['label']} (rinda #{it.get('row', '—')} | Kopā: {fmt_num(float(it.get('total', 0.0)))} €)", expanded=False):
                            if it.get("months"):
                                dm = {k: fmt_num(float(v)) for k, v in it["months"].items()}
                                dm["KOPĀ"] = fmt_num(float(it.get("total", 0.0)))
                                st.dataframe(pd.DataFrame([dm]), use_container_width=True, hide_index=True)


# ==============================================================================
# POSMS 4: ATSKAITES UN SIMULĀCIJAS (ARHĪVS)
# ==============================================================================
elif S.nav_page == "archive":
    st.subheader("Saglabātās atskaites un simulācijas")
    ac1, ac2 = st.columns(2)
    with ac1:
        st.markdown("#### Finanšu atskaites")
        if not fin_reports:
            st.info("Nav saglabātu finanšu atskaišu.")
        for rep in fin_reports:
            rid = rep["id"]
            with st.container(border=True):
                c1, c2, c3 = st.columns([2.2, 1, 0.8], vertical_alignment="center")
                c1.markdown(f"**{rep.get('report_name')}**" + (" *(Aktīvā)*" if S.get("current_report_id") == rid else ""))
                c1.caption(f"{rep.get('periods_label') or '—'} | {fmt_iso_dt_lv(rep.get('created_at'))}")
                if c2.button("Atvērt", key=f"arch_open_f_{rid}", type="primary", use_container_width=True):
                    ld = profile.load_report(rid)
                    if ld:
                        S.result = apply_custom_row_order_to_result(strip_excluded_rows(LoadedReportResult(amounts=ld["amounts"], main=ld["main"], kpi=ld["kpi"], row_kinds=ld["row_kinds"], reconciliation=ld["reconciliation"], by_group={})))
                        S.loaded_report_meta, S.current_report_id, S.has_unsaved_changes = ld, ld["id"], False
                        for kc in ("working_months_active", "working_period_preset", "ov_page_year", "ov_chunk_idx"):
                            S.pop(kc, None)
                        cc, asn = unpack_commentary_and_account_details(ld.get("commentary"))
                        S.loaded_account_details = asn
                        S.commentary = cc if cc else ""
                        S.nav_page = "overview"
                        st.rerun()
                if c3.button("Dzēst", key=f"arch_del_f_{rid}", use_container_width=True):
                    if profile.delete_report(rid):
                        if S.get("current_report_id") == rid:
                            S.pop("result", None)
                            S.auto_loaded_latest = False
                        st.rerun()
    with ac2:
        st.markdown("#### Saglabātās simulācijas")
        if not sim_reports:
            st.info("Nav saglabātu simulāciju.")
        for srep in sim_reports:
            sid = srep["id"]
            with st.container(border=True):
                c1, c2, c3 = st.columns([2.2, 1, 0.8], vertical_alignment="center")
                c1.markdown(f"**{srep.get('report_name')}**")
                c1.caption(f"{fmt_iso_dt_lv(srep.get('created_at'))}")
                if c2.button("Atvērt", key=f"arch_open_s_{sid}", type="primary", use_container_width=True):
                    lds = profile.load_report(sid)
                    if lds:
                        lsr = LoadedReportResult(amounts=lds["amounts"], main=lds["main"], kpi=lds["kpi"], row_kinds=lds["row_kinds"], reconciliation=lds["reconciliation"], by_group={})
                        S.result, S.loaded_report_meta, S.has_unsaved_changes = apply_custom_row_order_to_result(strip_excluded_rows(lsr)), lds, False
                        try:
                            ss = json.loads(lds.get("commentary") or "{}")
                            for rk in lsr.amounts.index:
                                S[f"sim_pct_{rk}"], S[f"sim_eur_{rk}"] = 0.0, 0.0
                            for ks, vs in ss.get("pct_changes", {}).items():
                                S[f"sim_pct_{ks}"] = float(vs)
                            for ks, vs in ss.get("eur_changes", {}).items():
                                S[f"sim_eur_{ks}"] = float(vs)
                            S["sim_situation_text"] = str(ss.get("situation_description") or "")
                            if ss.get("selected_months"):
                                S["working_months_active"], S["working_period_preset"] = list(ss["selected_months"]), "Manuāla mēnešu izlase"
                            S["sim_ed_ver"] = S.get("sim_ed_ver", 0) + 1
                        except Exception:
                            pass
                        S.nav_page = "simulation"
                        st.rerun()
                if c3.button("Dzēst", key=f"arch_del_s_{sid}", use_container_width=True):
                    if profile.delete_report(sid):
                        st.rerun()


# ==============================================================================
# POSMS 5: + JAUNS PZA
# ==============================================================================
elif S.nav_page == "ingest":
    st.subheader("Jauna PZA faila ielasīšana vai jaunu mēnešu pievienošana")
    st.caption("Katru mēnesi pievienojiet jauno PZA — varat augšupielādēt gan failu tikai par vienu jauno mēnesi, gan visus mēnešus kopā ar jauno.")

    with st.expander("PZA faila struktūras instrukcija (S, TVC/BOM, Personāla sadalījums, OE)", expanded=False):
        st.markdown(PZA_PREPARATION_GUIDE_MD)

    uploads_this_month = count_pza_uploads_this_month(ws_cfg)
    if not S.get("is_admin", False):
        lc1, lc2 = st.columns([2.6, 1.2], vertical_alignment="center")
        lc1.caption(f"Viens uzņēmuma abonements paredz līdz **{MAX_PZA_PER_MONTH} PZA failu augšupielādēm mēnesī**.")
        lc2.metric("Šomēnes izmantotie PZA", f"{uploads_this_month} / {MAX_PZA_PER_MONTH}")
        if uploads_this_month >= MAX_PZA_PER_MONTH:
            st.error(f"Sasniegts šī mēneša limits (**{MAX_PZA_PER_MONTH} PZA mēnesī**).")
            render_floating_assistant_widget()
            render_app_footer_disclaimer()
            st.stop()

    ignore_memory = st.checkbox("Ignorēt iepriekšējo atmiņu un izvērtēt kontus no jauna", value=S.get("ignore_mem_flag", False), key="ignore_mem_checkbox")
    S.ignore_mem_flag = ignore_memory
    uploaded = st.file_uploader("Augšupielādējiet PZA failu (CSV vai Excel)", type=["csv", "xlsx", "xlsm", "xls"])

    active_fn, active_fb = (uploaded.name, uploaded.getvalue()) if uploaded is not None else ((S["preloaded_pza_name"], S["preloaded_pza_bytes"]) if S.get("preloaded_pza_bytes") else (None, None))
    if active_fb is None or active_fn is None:
        st.info("Augšupielādējiet PZA failu.")
        render_floating_assistant_widget()
        render_app_footer_disclaimer()
        st.stop()

    fid = hashlib.md5(active_fb).hexdigest()
    if S.get("fid") != fid:
        S.fid, S.grids, S.formula_rows_map = fid, load_grids(active_fn, active_fb), load_excel_formula_rows(active_fn, active_fb)
        for kc in ("structure", "analysis", "cls_df", "manual_leaf_overrides", "clarifications_done"):
            S.pop(kc, None)

    grids: dict[str, pd.DataFrame] = S.grids
    if "structure" not in S:
        with st.spinner("Nolasa PZA struktūru un Excel SUM formulas..."):
            try:
                sheet = pick_sheet(get_client(), MODEL, grids)
                f_sh = (S.get("formula_rows_map") or {}).get(sheet, set())
                S.structure = request_structure(get_client(), MODEL, sheet, grids[sheet], formula_rows=f_sh)
                profile.log_api_usage(1800, 0.012)
            except Exception as e:
                st.error(f"Kļūda: {e}")
                st.stop()

    stc: Structure = S.structure
    f_sh = (S.get("formula_rows_map") or {}).get(stc.sheet, set())
    ex = extract_lines(grids[stc.sheet], stc)
    base_an = analyze(ex, stc, formula_rows=f_sh)
    if S.get("manual_leaf_overrides"):
        bl_ids = {lf.id for lf in base_an.leaves}
        base_an.leaves = [ln for ln in base_an.ex.lines if not (stc.result_row is not None and ln.row == stc.result_row) and S["manual_leaf_overrides"].get(getattr(ln, "id", f"r{ln.row}"), getattr(ln, "id", f"r{ln.row}") in bl_ids)]
    S.analysis = base_an
    an = S.analysis
    display_labels = build_display_labels(an.leaves)
    detected_m_labels = [p["label"] for p in an.ex.period_cols if p.get("kind") == "month"] or [p["label"] for p in an.ex.period_cols]
    st.markdown(f'<div class="period-banner-pill">Nolasītais faila periods: {fmt_period_span(detected_m_labels)}</div>', unsafe_allow_html=True)

    with st.expander(f"PZA rindu kontrole ({len(an.leaves)} pamatkonti, izlaistas {len(an.subtotals)} starpsummas)"):
        l_ids = {lf.id for lf in an.leaves}
        d_rows = [{"id": getattr(ln, "id", f"r{ln.row}"), "Rinda": ln.row + 1, "Iekļaut": (getattr(ln, "id", f"r{ln.row}") in l_ids) and ln.row != stc.result_row, "Nosaukums": ln.label, "Kopā": fmt_num(_safe_line_stats(ln.vals)[1])} for ln in an.ex.lines]
        ed_d = st.data_editor(pd.DataFrame(d_rows), hide_index=True, use_container_width=True, disabled=["id", "Rinda", "Nosaukums", "Kopā"], key="pza_diag_ed")
        if st.button("Saglabāt rindu izmaiņas"):
            S.manual_leaf_overrides = {r["id"]: bool(r["Iekļaut"]) for _, r in ed_d.iterrows()}
            S.pop("cls_df", None)
            st.rerun()

    if "cls_df" not in S:
        if st.button("Klasificēt kontus", type="primary"):
            with st.spinner("Klasificē pamatkontus..."):
                known, unknown = ({}, an.leaves) if ignore_memory else profile.lookup(an.leaves)
                items = smart_classify_accounts(get_client(), MODEL, unknown, learning_rules=collect_global_admin_learning_rules(admin_store, 60)) if unknown else []
                by_id = {i["id"]: i for i in items}
                rows = []
                for lf in an.leaves:
                    grp = normalize_group_key(known[lf.id]["group"] if lf.id in known else by_id.get(lf.id, {}).get("group", "OE_OTHER"))
                    q = "" if lf.id in known else str(by_id.get(lf.id, {}).get("question") or "").strip()
                    rows.append(dict(id=lf.id, Konts=lf.label, Displeja_konts=display_labels.get(lf.id, lf.label), Sadaļa=getattr(lf, "path", ""), Grupa=grp, Ieņēmums=grp.startswith("S_"), Jautājums=q))
                S.cls_df, S.editor_v = sort_cls_df(pd.DataFrame(rows)), 0
                st.rerun()
        render_floating_assistant_widget()
        render_app_footer_disclaimer()
        st.stop()

    cls_df: pd.DataFrame = S.cls_df.copy()
    include_inv_cls = bool((active_modules.get("investments", False) and is_premium_user) or (cls_df["Grupa"] == "INV_CAPEX").any())
    active_main_opts = get_active_main_group_options(include_inv_cls)
    cat_sections = [("S", "S (Ieņēmumi)", MAIN_GROUP_OPTIONS[0]), ("TVC", "TVC (Pilnībā mainīgās izmaksas)", MAIN_GROUP_OPTIONS[1]), ("OE", "Uzturēšanas izmaksas (OE)", MAIN_GROUP_OPTIONS[2])] + ([("INV", INVESTMENT_LABEL, INVESTMENT_MAIN_OPTION)] if include_inv_cls else []) + [("EXCL", EXCLUDED_LABEL, MAIN_GROUP_OPTIONS[3])]

    changed_any, new_g_map = False, {}
    for mc_s, st_t, mc_str in cat_sections:
        sdf = cls_df[cls_df["Grupa"].map(get_main_code) == mc_s].copy()
        if sdf.empty:
            continue
        asubs = get_subgroups_for_main_code(mc_s, include_demo=False)
        st.markdown(f"**{st_t}** ({fmt_acc_count_lv(len(sdf))})")
        ed_s = st.data_editor(
            pd.DataFrame({"id": sdf["id"].tolist(), "Konts": sdf["Displeja_konts"].tolist(), "Lielā grupa": [mc_str] * len(sdf), "Apakšgrupa": [SUBGROUP_LABELS.get(normalize_group_key(g), asubs[0]) if SUBGROUP_LABELS.get(normalize_group_key(g)) in asubs else asubs[0] for g in sdf["Grupa"]]}),
            hide_index=True, use_container_width=True, height=(len(sdf) + 1) * 35 + 10, disabled=["id", "Konts"], key=f"sec_cls_{mc_s}_{S.get('editor_v', 0)}",
            column_config={"id": None, "Lielā grupa": st.column_config.SelectboxColumn("Lielā grupa", options=active_main_opts, required=True), "Apakšgrupa": st.column_config.SelectboxColumn("Apakšgrupa", options=asubs, required=True)},
        )
        for i_s in range(len(sdf)):
            rid_s, old_gs = sdf.iloc[i_s]["id"], normalize_group_key(sdf.iloc[i_s]["Grupa"])
            nm_s, nsub_s = ed_s.iloc[i_s]["Lielā grupa"], ed_s.iloc[i_s]["Apakšgrupa"]
            if nm_s != mc_str:
                tmc = "S" if nm_s.startswith("S") else ("TVC" if nm_s.startswith("TVC") else ("INV" if nm_s.startswith("Investīcijas") else ("EXCL" if nm_s.startswith(("Izslēgt", "Neiekļaut")) else "OE")))
                new_g_map[rid_s], changed_any = MAIN_GROUP_TO_DEFAULT_SUB.get(tmc, "OE_OTHER"), True
            elif nsub_s != SUBGROUP_LABELS.get(old_gs, "") and nsub_s in LABEL_TO_KEY:
                new_g_map[rid_s], changed_any = LABEL_TO_KEY[nsub_s], True
            else:
                new_g_map[rid_s] = old_gs
    if changed_any:
        cls_df["Grupa"] = cls_df["id"].map(lambda x: new_g_map.get(x, "OE_OTHER"))
        cls_df["Ieņēmums"] = cls_df["Grupa"].str.startswith("S_")
        S.cls_df, S.editor_v = sort_cls_df(cls_df), S.get("editor_v", 0) + 1
        st.rerun()

    st.markdown("#### 2. Aprēķins un saglabāšana")
    is_admin_pend = bool(S.get("is_admin", False) and onboard_status == "PENDING_WAIT")
    ingest_mode = "append" if (bool(S.get("result") is not None and not is_demo_mode and fin_reports) and not is_admin_pend and st.radio("Kā saglabāt?", options=[f"Pievienot jaunos mēnešus klāt '{active_rep_label}'", "Saglabāt kā jaunu atskaiti"], horizontal=True).startswith("Pievienot")) else "new"
    def_rn = f"{active_rep_label} (+jauni mēn.)" if ingest_mode == "append" else f"{Path(active_fn).stem} ({now_riga().strftime('%d.%m.%Y')})"

    run_app_pay, run_app_dir = False, False
    if is_admin_pend:
        crn, cb1, cb2, cb3 = st.columns([1.4, 1.0, 1.4, 1.0], vertical_alignment="bottom")
        rep_nm_in = crn.text_input("Nosaukums", value=def_rn)
        run_c = cb1.button("Saglabāt", use_container_width=True)
        run_app_pay = cb2.button("Apstiprināt → Atvērt apmaksai", type="primary", use_container_width=True)
        run_app_dir = cb3.button("Aktivizēt (VIP)", use_container_width=True)
        run_calc = run_c or run_app_pay or run_app_dir
    else:
        crn, cb = st.columns([2, 1], vertical_alignment="bottom")
        rep_nm_in = crn.text_input("Nosaukums", value=def_rn)
        run_calc = cb.button("Saglabāt un atvērt Pārskatā", type="primary", use_container_width=True)

    if run_calc:
        cls_sorted = sort_cls_df(cls_df)
        mapping = {r["id"]: {"group": normalize_group_key(r["Grupa"]), "is_income": bool(str(r["Grupa"]).startswith("S_"))} for _, r in cls_sorted.iterrows()}
        pos = next((l.pos for l in an.ex.lines if l.row == stc.result_row), None)
        fresh_res = apply_custom_row_order_to_result(compute_toc_with_dynamic_subgroups(an.leaves, mapping, an.ex.period_cols, an.ex.lines[pos].vals if pos is not None else None))
        fresh_snap = build_account_details_snapshot(an.leaves, cls_sorted, an.ex.period_cols)
        if ingest_mode == "append" and S.get("result") is not None:
            res, acc_snap, _ = merge_new_months_into_existing_report(S.result, fresh_res, S.get("loaded_account_details") or [], fresh_snap)
        else:
            res, acc_snap = fresh_res, fresh_snap
        S.result, S.loaded_account_details, S.has_unsaved_changes = res, acc_snap, False
        for kc in ("working_months_active", "working_period_preset", "preloaded_pza_name", "preloaded_pza_bytes"):
            S.pop(kc, None)
        if profile.is_connected:
            profile.save(an.leaves, mapping)
            _, rep_id = profile.save_report(report_name=rep_nm_in.strip() or def_rn, file_name=active_fn, res_obj=res, commentary=pack_commentary_with_account_details("", acc_snap))
            if not S.get("is_admin", False):
                record_pza_upload_event(profile, ws_cfg, active_fn)
            S.current_report_id, S.loaded_report_meta = rep_id, {"id": rep_id, "report_name": rep_nm_in.strip() or def_rn, "file_name": active_fn}
        S.pop("commentary", None)
        if run_app_pay:
            finalize_admin_pza_approval(S.active_profile, profile, direct_activate=False)
        elif run_app_dir:
            finalize_admin_pza_approval(S.active_profile, profile, direct_activate=True)
        else:
            S.nav_page = "overview"
            st.rerun()


# ==============================================================================
# POSMS 6: PAR THRUVIA
# ==============================================================================
elif S.nav_page == "about":
    render_about_and_help_page(is_public_view=False)


# ==============================================================================
# POSMS 7: UZSTĀDĪJUMI UN ABONEMENTS (PRECĪZA DEMO / STANDARTS / PREMIUM LOĢIKA CAUR STRIPE PORTĀLU)
# ==============================================================================
elif S.nav_page == "settings":
    st.subheader(f"Uzstādījumi un Abonements ({S.active_profile})")

    # 1. PROFILA KOPSAVILKUMS (DEMO RĀDA "Demo (5 dienas)", NEVIS "Premium"!)
    with st.container(border=True):
        pi1, pi2, pi3, pi4 = st.columns(4)
        pi1.metric("Uzņēmums", S.active_profile)
        pi2.metric("Pašreizējais plāns", sub_info["display_tier"])
        pi3.metric("Finanšu atskaites", len(fin_reports))
        pi4.metric("Šomēnes PZA", f"{count_pza_uploads_this_month(ws_cfg)} / {MAX_PZA_PER_MONTH}")

    # 2. ABONEMENTS (3 SKAIDRI STĀVOKĻI: DEMO | AKTĪVS STANDARTS | AKTĪVS PREMIUM)
    with st.container(border=True):
        st.markdown("#### Abonements")

        if not sub_info["paid_access"]:
            # STĀVOKLIS 1: DEMO VAI BEIDZIES DEMO -> VISPIRMS PZA PĀRBAUDE UN PLĀNA IZVĒLE
            st.markdown(f"**Pašreizējais plāns:** `{sub_info['display_tier']} (bezmaksas)`  \n**Statuss:** `{sub_info['label']}`")
            st.info(
                "Pašlaik jūs izmantojat **5 dienu bezmaksas Demo versiju**, kurā varat brīvi izmēģināt visu THRUVIA funkcionalitāti uz parauga datiem. "
                "Lai izvēlētos **Standarts (19 €/mēn.)** vai **Premium (29 €/mēn.)** abonementu un strādātu ar sava uzņēmuma datiem, vispirms pievienojiet sava uzņēmuma PZA."
            )
            dm_b1, dm_b2 = st.columns([1.6, 2.4])
            cta_pza_lbl = "Pāriet uz plāna izvēli un apmaksu →" if onboard_status == "AWAITING_PAYMENT" else "Pievienot sava uzņēmuma PZA →"
            if dm_b1.button(cta_pza_lbl, type="primary", use_container_width=True, key="set_demo_to_pza"):
                S.nav_page = "submit_pza"
                st.rerun()

        else:
            # STĀVOKLIS 2 & 3: AKTĪVS MAKSAS ABONEMENTS (STANDARTS VAI PREMIUM)
            cur_tier_price = billing_cfg["prem_mo_eur"] if is_paid_premium else billing_cfg["std_mo_eur"]
            cur_tier_name = "Premium" if is_paid_premium else "Standarts"
            st.markdown(f"**Pašreizējais plāns:** `{cur_tier_name} ({cur_tier_price} €/mēn. ar PVN)`  \n**Statuss:** `{sub_info['label']}`")

            if live_stripe_sub:
                p_end = live_stripe_sub.get("period_end_str") or "—"
                if live_stripe_sub.get("cancel_at_period_end"):
                    st.warning(f"Abonements ir pieteikts atcelšanai — piekļuve **{cur_tier_name}** plānam saglabājas līdz **{p_end}**.")
                elif p_end != "—":
                    st.caption(f"Nākamais norēķinu datums (Stripe): **{p_end}**.")

            s_b1, s_b2, s_b3, _ = st.columns([1.2, 1.0, 1.15, 1.1])
            if s_b1.button("Rediģēt abonementu", key="set_toggle_edit_sub", use_container_width=True):
                S.set_edit_sub_open = not S.get("set_edit_sub_open", False)
                st.rerun()
            if s_b2.button("Skatīt rēķinus →", key="set_goto_invoices", use_container_width=True):
                S.nav_page = "invoices"
                st.rerun()
            if billing_cfg["stripe_secret_key"] and s_b3.button("Atjaunot statusu", key="set_sync_stripe_btn", use_container_width=True):
                S.pop("stripe_sub_synced_for", None)
                st.toast("Abonementa statuss sinhronizēts ar Stripe.")
                st.rerun()

            if S.get("set_edit_sub_open", False):
                st.markdown("---")
                if is_paid_standard:
                    st.markdown(f"##### Pāreja no Standarts ({billing_cfg['std_mo_eur']} €/mēn.) uz Premium ({billing_cfg['prem_mo_eur']} €/mēn.)")
                    st.info(
                        "**Kā notiek pāreja uz Premium:** atverot Stripe klientu portālu zemāk un nospiežot *Update subscription → Premium*, "
                        "**Premium funkcijas ieslēdzas uzreiz**, un Stripe automātiski ietur tikai **cenu starpību** par atlikušajām šī mēneša dienām (neizveidojot otru dubultu abonementu)."
                    )
                else:
                    st.markdown(f"##### Pāreja no Premium ({billing_cfg['prem_mo_eur']} €/mēn.) uz Standarts ({billing_cfg['std_mo_eur']} €/mēn.) vai atcelšana")
                    st.info(
                        "**Kā notiek pāreja uz Standarts vai atcelšana:** Stripe klientu portālā izvēloties *Standarts* vai *Cancel subscription*, "
                        "jūsu jau samaksātais **Premium plāns turpinās pilnvērtīgi darboties līdz apmaksātā perioda beigām**, un jaunais plāns (vai atcelšana) stāsies spēkā tikai nākamajā norēķinu ciklā — bez dubultiem maksājumiem."
                    )

                st.write("")
                if billing_cfg["stripe_portal_url"]:
                    st.link_button(
                        "Atvērt Stripe pārvaldību (Mainīt plānu / Karti / Atcelt) →",
                        billing_cfg["stripe_portal_url"],
                        type="primary",
                        use_container_width=True,
                    )
                    st.caption("Pēc plāna maiņas Stripe portālā atgriezieties šeit un nospiediet **Atjaunot statusu**, lai jaunais plāns uzreiz sinhronizētos.")
                else:
                    st.warning(f"Stripe klientu portāla saite (`STRIPE_PORTAL_URL`) vēl nav pievienota Secrets. Plāna maiņai vai atcelšanai rakstiet: **{billing_cfg['support_email']}**.")

    # 3. UZŅĒMUMA REKVIZĪTI
    with st.container(border=True):
        st.markdown("#### Uzņēmuma rekvizīti")
        b_info_s = ws_cfg.setdefault("billing_info", default_workspace_cfg()["billing_info"])
        sr1, sr2 = st.columns(2)
        s_co = sr1.text_input("Juridiskais nosaukums", value=b_info_s.get("company_legal_name") or S.active_profile, key="set_co_nm")
        s_reg = sr1.text_input("Reģistrācijas Nr.", value=b_info_s.get("reg_no") or "", key="set_reg_no")
        s_cont = sr1.text_input("Kontaktpersona", value=b_info_s.get("contact_name") or S.get("company_contact", ""), key="set_cont_nm")
        s_vat = sr2.text_input("PVN Nr.", value=b_info_s.get("vat_no") or "", key="set_vat_no")
        s_addr = sr2.text_input("Juridiskā adrese", value=b_info_s.get("address") or "", key="set_addr")
        s_mail = sr2.text_input("E-pasts rēķiniem", value=b_info_s.get("email") or S.get("company_email", ""), key="set_mail")
        if st.button("Saglabāt rekvizītus", type="primary", key="set_save_rekv"):
            b_info_s.update({"company_legal_name": s_co.strip(), "reg_no": s_reg.strip(), "vat_no": s_vat.strip(), "address": s_addr.strip(), "contact_name": s_cont.strip(), "email": s_mail.strip()})
            save_workspace_cfg(profile, ws_cfg, force_persist=True)
            update_company_onboarding_status(admin_store, S.active_profile, new_email=s_mail.strip(), new_contact=s_cont.strip())
            S.company_email, S.company_contact = s_mail.strip(), s_cont.strip()
            st.success("Rekvizīti saglabāti.")

    # 4. FINANŠU GADA SĀKUMS (ATSEVIŠĶA KARTĪTE)
    with st.container(border=True):
        st.markdown("#### Finanšu gada sākums")
        st.caption("Nosaka, kurā datumā uzkrājošie rādītāji pārskatā sāk jaunu finanšu gadu no nulles.")
        f1, f2, f3 = st.columns([1.0, 1.5, 1.2], vertical_alignment="bottom")
        new_fy_d = f1.selectbox("Diena", options=list(range(1, 32)), index=int(S.get("fy_start_day", 1)) - 1, key="set_fy_day")
        new_fy_m = f2.selectbox("Mēnesis", options=list(MONTH_NAMES_LV.keys()), format_func=lambda m: MONTH_NAMES_LV[m], index=list(MONTH_NAMES_LV.keys()).index(int(S.get("fy_start_month", 1))), key="set_fy_month")
        if f3.button("Saglabāt finanšu gadu", type="primary", use_container_width=True, key="set_save_fy_btn"):
            S.fy_start_day, S.fy_start_month = int(new_fy_d), int(new_fy_m)
            ws_cfg["fy_start"] = {"day": int(new_fy_d), "month": int(new_fy_m)}
            save_workspace_cfg(profile, ws_cfg, force_persist=True)
            st.success(f"Finanšu gada sākums saglabāts: {new_fy_d}. {MONTH_NAMES_LV[new_fy_m]}.")

    # 5. PAROLES MAIŅA (ATSEVIŠĶA KARTĪTE)
    with st.container(border=True):
        st.markdown("#### Paroles maiņa")
        pw1, pw2, pw3 = st.columns([1.5, 1.5, 1.1], vertical_alignment="bottom")
        np1 = pw1.text_input("Jaunā parole (vismaz 6 simboli)", type="password", key="set_new_pw1")
        np2 = pw2.text_input("Jaunā parole atkārtoti", type="password", key="set_new_pw2")
        if pw3.button("Mainīt paroli", type="primary", use_container_width=True, key="set_change_pw_btn"):
            if len(np1.strip()) < 6:
                st.error("Parolei jābūt vismaz 6 simbolus garai.")
            elif np1 != np2:
                st.error("Ievadītās paroles nesakrīt.")
            else:
                cur_c = next((c for c in admin_store.list_all_companies_admin() if c["company_name"] == S.active_profile), {})
                admin_store.create_or_update_company_admin(company_name=S.active_profile, password=np1.strip(), monthly_limit=10000, is_active=bool(cur_c.get("is_active", True)), notes=str(cur_c.get("notes", "")), reset_usage=False)
                st.success("Parole veiksmīgi nomainīta.")

    with st.expander("Juridiskie noteikumi un Privātuma politika (VDAR)"):
        render_legal_documents_tabs()


# ==============================================================================
# POSMS 8: RĒĶINI (ZEM PROFILA — IKMĒNEŠA STRIPE RĒĶINU APSKATE UN LEJUPIELĀDE)
# ==============================================================================
elif S.nav_page == "invoices":
    ih1, ih2 = st.columns([3.8, 1.0], vertical_alignment="center")
    ih1.subheader(f"Rēķini ({S.active_profile})")
    ih1.caption("Šeit redzami visi jūsu apmaksātie ikmēneša THRUVIA rēķini ar iespēju tos lejupielādēt PDF formātā grāmatvedībai.")
    if ih2.button("← Atpakaļ uz Pārskatu", use_container_width=True, key="inv_page_back_ov"):
        S.nav_page = "overview"
        st.rerun()

    b_info_i = ws_cfg.get("billing_info", {}) or {}
    inv_lookup_email = str(b_info_i.get("email") or S.get("company_email") or "").strip()

    top_ic1, top_ic2 = st.columns([2.6, 1.2], vertical_alignment="center")
    top_ic1.markdown(f"**Rēķinu e-pasts:** `{inv_lookup_email or 'Nav norādīts'}`")
    if billing_cfg["stripe_portal_url"]:
        top_ic2.link_button("Atvērt Stripe rēķinu portālu →", billing_cfg["stripe_portal_url"], use_container_width=True)

    invoices_list, inv_err = fetch_stripe_invoices_for_email(inv_lookup_email, billing_cfg["stripe_secret_key"])
    if inv_err == "NO_KEY":
        st.info("Automātiska mēnešu rēķinu ielāde šajā lapā kļūs aktīva, tiklīdz Secrets būs pievienota `STRIPE_SECRET_KEY`. Rēķinus varat lejupielādēt arī Stripe portālā augstāk.")
    elif inv_err:
        st.warning(inv_err)
    elif not invoices_list:
        st.info(f"Ar e-pastu **{inv_lookup_email}** pašlaik vēl nav atrasts neviens Stripe rēķins.")
    else:
        for inv in invoices_list:
            with st.container(border=True):
                ic1, ic2, ic3, ic4 = st.columns([2.2, 1.0, 0.95, 0.95], vertical_alignment="center")
                ic1.markdown(f"**Rēķins Nr. {inv['number']}** · `{inv['status']}`")
                ic1.caption(f"Datums: {inv['date']} | {inv['description']}")
                ic2.markdown(f"**{fmt_eur_dec(inv['amount_eur'])} {inv['currency']}**")
                if inv["hosted_url"]:
                    ic3.link_button("Skatīt", inv["hosted_url"], use_container_width=True)
                if inv["pdf_url"]:
                    ic4.link_button("Lejupielādēt PDF", inv["pdf_url"], type="primary", use_container_width=True)


# ==============================================================================
# POSMS 9: IZMAIŅU VĒSTURE (PREMIUM)
# ==============================================================================
elif S.nav_page == "audit_log":
    if not is_premium_user:
        st.info(f"**Izmaiņu vēsture** ir pieejama **Premium plānā ({billing_cfg['prem_mo_eur']} €/mēn.)**.")
        if st.button("Pārslēgties uz Premium →", type="primary"):
            S.nav_page = "settings"
            st.rerun()
        render_floating_assistant_widget()
        render_app_footer_disclaimer()
        st.stop()

    ah1, ah2 = st.columns([3.8, 1.0], vertical_alignment="center")
    ah1.subheader(f"Izmaiņu vēsture ({S.active_profile})")
    if ah2.button("← Atpakaļ uz Pārskatu", use_container_width=True, key="audit_back_ov"):
        S.nav_page = "overview"
        st.rerun()
    audit_entries = ws_cfg.get("audit_log", []) or []
    if not audit_entries:
        st.info("Izmaiņu vēsture pašlaik ir tukša.")
    else:
        aud_df = pd.DataFrame([{"Laiks": e.get("ts", "—"), "Kas": e.get("actor", "—"), "Sadaļa": e.get("section", "—"), "Pozīcija": e.get("item", "—"), "Vecā": e.get("old", "—"), "Jaunā": e.get("new", "—"), "Piezīme": e.get("note", "")} for e in audit_entries])
        st.download_button("CSV eksports", aud_df.to_csv(index=False).encode("utf-8-sig"), file_name=f"THRUVIA_vesture_{date.today().isoformat()}.csv", mime="text/csv")
        st.dataframe(aud_df, use_container_width=True, hide_index=True)


# ==============================================================================
# POSMS 10: KLIENTU ATBALSTS
# ==============================================================================
elif S.nav_page == "support":
    sh1, sh2 = st.columns([3.8, 1.0], vertical_alignment="center")
    sh1.subheader("Klientu atbalsts un saziņa ar izstrādātāju")
    if sh2.button("← Atpakaļ uz Pārskatu", use_container_width=True, key="sup_back_ov"):
        S.nav_page = "overview"
        st.rerun()
    sl, sr = st.columns([1.6, 1.4], vertical_alignment="top")
    with sl:
        with st.container(border=True):
            with st.form("client_support_form", clear_on_submit=True):
                sup_cat = st.selectbox("Veids", options=["Tehniska problēma / kļūda", "Sūdzība", "Jautājums par PZA vai TOC", "Ieteikums uzlabojumam", "Abonements un rēķini"])
                sup_mail = st.text_input("Jūsu e-pasts atbildei *", value=S.get("company_email", ""))
                sup_subj = st.text_input("Tēma *")
                sup_msg = st.text_area("Apraksts *", height=140)
                if st.form_submit_button("Nosūtīt pieteikumu →", type="primary", use_container_width=True):
                    if sup_subj.strip() and sup_msg.strip() and "@" in sup_mail:
                        ws_cfg.setdefault("support_tickets", []).insert(0, {"id": f"tk_{int(now_riga().timestamp() * 1000)}", "ts": now_riga().strftime("%d.%m.%Y. %H:%M"), "company": S.active_profile, "contact": S.get("company_contact", ""), "email": sup_mail.strip(), "category": sup_cat, "subject": sup_subj.strip(), "message": sup_msg.strip(), "status": "Jauns"})
                        save_workspace_cfg(profile, ws_cfg, force_persist=True)
                        _, mi = send_support_ticket_email(S.active_profile, S.get("company_contact", ""), sup_mail.strip(), sup_cat, sup_subj.strip(), sup_msg.strip(), billing_cfg)
                        st.success(mi)
                        st.rerun()
                    else:
                        st.error("Aizpildiet visus obligātos laukus.")
    with sr:
        with st.container(border=True):
            st.markdown("#### Jūsu pieteikumi")
            for tk in (ws_cfg.get("support_tickets", []) or [])[:15]:
                st.markdown(f"**[{tk.get('category')}] {tk.get('subject')}** — `{tk.get('status', 'Jauns')}`")
                st.caption(f"{tk.get('ts', '—')} | {tk.get('message', '')[:160]}")
                st.markdown("---")


# Peldošais MI Asistents labajā apakšējā stūrī + Kājene ar versiju (v33.0)
render_floating_assistant_widget()
render_app_footer_disclaimer()

# === BEIDZAS 3/3 DAĻA (FAILA BEIGAS) ===
