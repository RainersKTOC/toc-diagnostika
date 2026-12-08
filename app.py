"""
app.py — THRUVIA: Finanšu analīzes un vadības lēmumu modelēšanas sistēma (v28.0)
PDF eksports (bez Excel) | Klientu atbalsts | Max 3 PZA/mēn. | Apstiprināšana pirms apmaksas | 2 daļu vienotā rāmja apmācība | Ventiļu krāsas bez dubultā tooltip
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
    extract_lines,
    load_grids,
    pick_sheet,
    request_structure,
)

MODEL = "claude-sonnet-4-6"
MAX_PZA_PER_MONTH = 3

st.set_page_config(
    page_title="THRUVIA — Finanšu analīze un vadības lēmumu modelēšana",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# Pakalpojuma sniedzēja juridiskie rekvizīti (aizpildāmi ar precīziem SIA datiem pirms publiskas palaišanas)
LEGAL_PROVIDER_DETAILS = {
    "company": "SIA B4B (THRUVIA pakalpojuma uzturētājs)",
    "reg_no": "[Ievietot uzņēmuma reģistrācijas numuru]",
    "vat_no": "[Ievietot PVN reģistrācijas numuru, ja attiecināms]",
    "address": "[Ievietot juridisko adresi, Rīga, LV-XXXX, Latvija]",
    "email": "info@b4b.lv",
    "website": "https://b4b.lv",
    "effective_date": "01.12.2026.",
}

LEGAL_DISCLAIMER_SHORT = (
    "Atruna: THRUVIA ir informatīvs finanšu datu vizualizācijas un vadības scenāriju modelēšanas instruments. "
    "Sistēma, tās MI funkcijas un pakalpojuma sniedzējs nesniedz licencētas finanšu, investīciju, nodokļu vai grāmatvedības konsultācijas "
    "un neuzņemas atbildību par lēmumiem, kas pieņemti, balstoties uz sistēmas aprēķiniem."
)

# Pārsaucam EXCLUDED grupu un reģistrējam atsevišķo Investīciju (I) grupu ārpus OE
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

if "T_CHILD" not in FILLS:
    FILLS["T_CHILD"] = ("DAEEF3", False, "000000")
if "T_SUBTOTAL" not in FILLS:
    FILLS["T_SUBTOTAL"] = ("DAEEF3", False, "000000")
if "S_SUBTOTAL" not in FILLS:
    FILLS["S_SUBTOTAL"] = (FILLS["S_CHILD"][0], False, "000000")
if "TVC_SUBTOTAL" not in FILLS:
    FILLS["TVC_SUBTOTAL"] = (FILLS["TVC_CHILD"][0], False, "000000")
if "S_DETAIL" not in FILLS:
    FILLS["S_DETAIL"] = (FILLS["S_CHILD"][0], False, "000000")
if "TVC_DETAIL" not in FILLS:
    FILLS["TVC_DETAIL"] = (FILLS["TVC_CHILD"][0], False, "000000")
if "S_NEW_PROD" not in FILLS:
    FILLS["S_NEW_PROD"] = (FILLS["S_CHILD"][0], False, "000000")
if "TVC_NEW_PROD" not in FILLS:
    FILLS["TVC_NEW_PROD"] = (FILLS["TVC_CHILD"][0], False, "000000")
if "T_NEW_PROD" not in FILLS:
    FILLS["T_NEW_PROD"] = ("DAEEF3", False, "000000")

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

# Anonīmās, pamācošās Demo ražošanas uzņēmuma TOC grupas (bez pārdošanas komisijām iekš TVC — tās ir pie OE!)
DEMO_SUBGROUPS = {
    "DEMO_S_SERIAL": ("Sērijveida produkcijas realizācija", "S"),
    "DEMO_S_CUSTOM": ("Individuālie ražošanas pasūtījumi", "S"),
    "DEMO_TVC_RAW": ("Izejvielas un komponentes", "TVC"),
    "DEMO_TVC_PACK": ("Iepakojums un tiešā piegāde klientam", "TVC"),
    "DEMO_OE_ADM_W": ("Administrācijas algas (+ sociālās iemaksas)", "OE"),
    "DEMO_OE_WRK_W": ("Ražošanas strādnieku algas (+ sociālās iemaksas)", "OE"),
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
    """Atgriež skaidru, vienotu konkrētā perioda apzīmējumu, piem., '10.2025. – 09.2026. (12 mēn.)'."""
    if not months:
        return "Nav izvēlēts periods"
    if len(months) == 1:
        return f"{months[0]} (1 mēn.)"
    return f"{months[0]} – {months[-1]} ({len(months)} mēn.)"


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
        or low.startswith("administrācijas algas")
        or low.startswith("strādnieku algas")
        or low.startswith("ražošanas strādnieku algas")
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
    if include_investments:
        return MAIN_GROUP_OPTIONS[:3] + [INVESTMENT_MAIN_OPTION, MAIN_GROUP_OPTIONS[3]]
    return list(MAIN_GROUP_OPTIONS)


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
    "INV_CAPEX": 90,
    "EXCLUDED": 99,
}


def normalize_group_key(group_key: str) -> str:
    g = str(group_key or "OE_OTHER").strip()
    if g == "S":
        return "S_REV"
    if g == "OE_OPER_OTHER":
        return "OE_OTHER"
    if g not in SUBGROUP_LABELS:
        return "OE_OTHER"
    return g


def get_main_code(group_key: str) -> str:
    g = normalize_group_key(group_key)
    return GROUPS.get(g, ("", "OE"))[1]


def get_main_cat(group_key: str) -> str:
    code = get_main_code(group_key)
    if code == "S":
        return MAIN_GROUP_OPTIONS[0]
    if code == "TVC":
        return MAIN_GROUP_OPTIONS[1]
    if code == "INV":
        return INVESTMENT_MAIN_OPTION
    if code == "EXCL":
        return MAIN_GROUP_OPTIONS[3]
    return MAIN_GROUP_OPTIONS[2]


def sort_cls_df(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=["id", "Konts", "Displeja_konts", "Sadaļa", "Grupa", "Ieņēmums", "Jautājums"])
    out = df.copy()
    out["Grupa"] = out["Grupa"].map(normalize_group_key)
    out["_sort"] = out["Grupa"].map(lambda g: GROUP_SORT_ORDER.get(g, 50))
    out = out.sort_values(by=["_sort", "Displeja_konts"], kind="mergesort").drop(columns=["_sort"]).reset_index(drop=True)
    return out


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
            parent = path_parts[-1] if path_parts else f"rinda {lf.row}"
            display_map[lf.id] = f"{lbl} [{parent}]"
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
    s = str(raw_val or "").strip().strip('"').strip("'")
    return re.sub(r"\s+", "", s)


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
            if cl.startswith("sk-ant-"):
                return cl
            if k.upper() in ("ANTHROPIC_API_KEY", "CLAUDE_API_KEY") and cl:
                return cl

    def _scan_dict(d) -> str:
        try:
            items = d.items()
        except Exception:
            return ""
        for k, v in items:
            if isinstance(v, str):
                clean = _clean_api_key_str(v)
                if clean.startswith("sk-ant-"):
                    return clean
                if (
                    str(k).upper() in ("ANTHROPIC_API_KEY", "CLAUDE_API_KEY", "API_KEY")
                    and not clean.startswith("eyJ")
                    and not clean.startswith("http")
                ):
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
    st.error(
        "Nav atrasta ANTHROPIC_API_KEY. Pārbaudiet Streamlit Cloud -> Manage app -> Settings -> Secrets un pievienojiet:\n\n"
        'ANTHROPIC_API_KEY = "sk-ant-..."'
    )
    st.stop()


def get_billing_config() -> dict:
    trial_days_str = _get_secret_or_env("TRIAL_DAYS", "5")
    try:
        trial_days = max(1, int(trial_days_str))
    except ValueError:
        trial_days = 5
    return {
        "trial_days": trial_days,
        "monthly_price_eur": _get_secret_or_env("SUBSCRIPTION_PRICE_EUR", "49"),
        "setup_fee_eur": _get_secret_or_env("SETUP_FEE_EUR", "149"),
        "stripe_checkout_url": _get_secret_or_env("STRIPE_CHECKOUT_URL", ""),
        "stripe_setup_url": _get_secret_or_env("STRIPE_SETUP_URL", ""),
        "stripe_portal_url": _get_secret_or_env("STRIPE_PORTAL_URL", ""),
        "support_email": _get_secret_or_env("SUPPORT_EMAIL", LEGAL_PROVIDER_DETAILS["email"]),
        "app_url": _get_secret_or_env("APP_PUBLIC_URL", ""),
    }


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
        p.strip()
        for p in s.split("|")
        if not re.match(
            r"^(PLAN|ONBOARD|TRIAL_START|TRIAL_START_DT|EMAIL|PAID_SINCE|SETUP_PAID|LEGAL_OK|CONTACT|WELCOME_SEEN|REG_AT|PZA_SUB_AT|PZA_APP_AT|LAST_LOGIN|LAST_ACT):",
            p.strip(),
            re.I,
        )
    ]
    return " | ".join(p for p in parts if p)


def build_structured_notes(
    plan_code: str,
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
    setup_paid: str = "",
) -> str:
    parts = [f"PLAN:{plan_code}", f"ONBOARD:{onboard_status}"]
    if plan_code == "TRIAL":
        if trial_start_dt:
            parts.append(f"TRIAL_START_DT:{trial_start_dt}")
            parts.append(f"TRIAL_START:{trial_start_dt[:10]}")
        elif trial_start:
            parts.append(f"TRIAL_START:{trial_start.isoformat()}")
    if plan_code == "ACTIVE":
        parts.append(f"PAID_SINCE:{paid_since or date.today().isoformat()}")
    if setup_paid in ("0", "1"):
        parts.append(f"SETUP_PAID:{setup_paid}")
    if contact_name.strip():
        parts.append(f"CONTACT:{contact_name.strip()}")
    if email.strip():
        parts.append(f"EMAIL:{email.strip()}")
    if legal_ok_date.strip():
        parts.append(f"LEGAL_OK:{legal_ok_date.strip()}")
    if reg_at.strip():
        parts.append(f"REG_AT:{reg_at.strip()}")
    if pza_sub_at.strip():
        parts.append(f"PZA_SUB_AT:{pza_sub_at.strip()}")
    if pza_app_at.strip():
        parts.append(f"PZA_APP_AT:{pza_app_at.strip()}")
    if last_login.strip():
        parts.append(f"LAST_LOGIN:{last_login.strip()}")
    if last_act.strip():
        parts.append(f"LAST_ACT:{last_act.strip()}")
    if welcome_seen in ("0", "1"):
        parts.append(f"WELCOME_SEEN:{welcome_seen}")
    if free_note.strip():
        parts.append(f"NOTE:{free_note.strip()}")
    return " | ".join(parts)


def parse_onboarding_status(notes: str | None) -> str:
    val = extract_note_field(notes, "ONBOARD").upper()
    if val in ("INTRO", "TUTORIAL", "DEMO_FREE", "SUBMIT_PZA", "PENDING_WAIT", "AWAITING_PAYMENT", "APPROVED"):
        return val
    if val == "PENDING_IMMEDIATE":
        return "PENDING_WAIT"
    return "APPROVED"


ONBOARD_LABELS_LV = {
    "INTRO": "Ievadlapa (Jauns)",
    "TUTORIAL": "5d Demo apmācība",
    "DEMO_FREE": "5d Demo (brīvais skats)",
    "SUBMIT_PZA": "Gaida PZA iesūtīšanu",
    "PENDING_WAIT": "Gaida Admin PZA pārbaudi",
    "AWAITING_PAYMENT": "Struktūra apstiprināta — gaida apmaksu",
    "APPROVED": "Apmaksāts un aktīvs (Darba režīms)",
}


def update_company_onboarding_status(
    admin_store: SupabaseProfileStore,
    company_name: str,
    new_onboard_status: str | None = None,
    new_plan_code: str | None = None,
    reset_trial_now: bool = False,
    welcome_seen: str | None = None,
    mark_pza_submitted: bool = False,
    mark_pza_approved: bool = False,
    mark_login: bool = False,
    mark_activity: bool = False,
    setup_paid: str | None = None,
) -> tuple[bool, datetime | None]:
    all_c = admin_store.list_all_companies_admin()
    cur_c = next((c for c in all_c if c["company_name"] == company_name), None)
    if not cur_c:
        return False, None

    old_notes = str(cur_c.get("notes") or "")
    plan_code = (new_plan_code or extract_note_field(old_notes, "PLAN") or "MANAGED").upper()
    cur_onb = parse_onboarding_status(old_notes)
    final_onb = new_onboard_status if new_onboard_status else cur_onb

    email = extract_note_field(old_notes, "EMAIL")
    contact = extract_note_field(old_notes, "CONTACT")
    legal_ok = extract_note_field(old_notes, "LEGAL_OK")
    paid_since = extract_note_field(old_notes, "PAID_SINCE")
    cur_setup = extract_note_field(old_notes, "SETUP_PAID")
    final_setup = setup_paid if setup_paid in ("0", "1") else cur_setup
    reg_at = extract_note_field(old_notes, "REG_AT") or str(cur_c.get("created_at") or "")[:16]
    pza_sub_at = extract_note_field(old_notes, "PZA_SUB_AT")
    pza_app_at = extract_note_field(old_notes, "PZA_APP_AT")
    last_login = extract_note_field(old_notes, "LAST_LOGIN")
    last_act = extract_note_field(old_notes, "LAST_ACT")
    free_n = extract_free_notes(old_notes)
    cur_welcome = extract_note_field(old_notes, "WELCOME_SEEN") or "1"
    final_welcome = welcome_seen if welcome_seen in ("0", "1") else cur_welcome

    now_dt = now_riga()
    now_iso = now_dt.strftime("%Y-%m-%dT%H:%M")

    if mark_pza_submitted:
        pza_sub_at = now_iso
        last_act = now_iso
    if mark_pza_approved:
        pza_app_at = now_iso
    if mark_login:
        last_login = now_iso
        last_act = now_iso
    if mark_activity:
        last_act = now_iso

    tr_dt_str = extract_note_field(old_notes, "TRIAL_START_DT")
    tr_d_str = extract_note_field(old_notes, "TRIAL_START")
    tr_date = None
    trial_end_dt = None

    if reset_trial_now and plan_code == "TRIAL":
        tr_dt_str = now_iso
        tr_date = now_dt.date()
        trial_end_dt = now_dt + timedelta(days=get_billing_config()["trial_days"])
    elif tr_dt_str:
        try:
            dt_parsed = datetime.strptime(tr_dt_str, "%Y-%m-%dT%H:%M")
            tr_date = dt_parsed.date()
            trial_end_dt = dt_parsed + timedelta(days=get_billing_config()["trial_days"])
        except ValueError:
            tr_dt_str = ""
    elif tr_d_str:
        try:
            tr_date = date.fromisoformat(tr_d_str)
            trial_end_dt = datetime.combine(tr_date, datetime.min.time()) + timedelta(days=get_billing_config()["trial_days"])
        except ValueError:
            tr_date = date.today()

    new_notes = build_structured_notes(
        plan_code=plan_code,
        email=email,
        trial_start=tr_date,
        trial_start_dt=tr_dt_str,
        free_note=free_n,
        onboard_status=final_onb,
        contact_name=contact,
        legal_ok_date=legal_ok,
        welcome_seen=final_welcome,
        reg_at=reg_at,
        pza_sub_at=pza_sub_at,
        pza_app_at=pza_app_at,
        last_login=last_login,
        last_act=last_act,
        paid_since=paid_since,
        setup_paid=final_setup,
    )
    ok_u, _ = admin_store.create_or_update_company_admin(
        company_name=company_name,
        password="",
        monthly_limit=int(cur_c.get("monthly_limit", 10000)),
        is_active=bool(cur_c.get("is_active", True)),
        notes=new_notes,
        reset_usage=False,
    )
    return ok_u, trial_end_dt


def parse_subscription_status(notes: str | None, trial_days: int = 5) -> dict:
    s = str(notes or "")
    setup_paid = extract_note_field(s, "SETUP_PAID") == "1"
    if "PLAN:ACTIVE" in s.upper():
        paid_s = extract_note_field(s, "PAID_SINCE")
        return {
            "code": "ACTIVE",
            "label": "Aktīvs maksas abonements" + (f" (kopš {fmt_iso_dt_lv(paid_s)})" if paid_s else ""),
            "days_left": None,
            "time_left_str": "",
            "demo_end_str": "",
            "first_charge_str": "",
            "expired": False,
            "paid_access": True,
            "setup_paid": setup_paid,
        }
    if "PLAN:CANCELLED" in s.upper():
        return {
            "code": "CANCELLED",
            "label": "Abonements atcelts / apturēts",
            "days_left": 0,
            "time_left_str": "0 d.",
            "demo_end_str": "",
            "first_charge_str": "",
            "expired": True,
            "paid_access": False,
            "setup_paid": setup_paid,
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
            rem_days = int(rem_sec // 86400)
            rem_hours = int((rem_sec % 86400) // 3600)
            d_word = "diena" if (rem_days % 10 == 1 and rem_days % 100 != 11) else "dienas"
            h_word = "stunda" if (rem_hours % 10 == 1 and rem_hours % 100 != 11) else "stundas"
            time_left = f"{rem_days} {d_word} un {rem_hours} {h_word}" if rem_days > 0 else f"{max(rem_hours, 1)} {h_word}"
            return {
                "code": "TRIAL",
                "label": f"Demo piekļuve (atlikušas {time_left}, līdz {end_str})",
                "days_left": rem_days if rem_days > 0 else 1,
                "time_left_str": time_left,
                "demo_end_str": end_str,
                "first_charge_str": end_str,
                "expired": False,
                "paid_access": False,
                "setup_paid": setup_paid,
            }
        return {
            "code": "TRIAL_EXPIRED",
            "label": f"5 dienu Demo piekļuve beigusies ({end_str})",
            "days_left": 0,
            "time_left_str": "0 dienas",
            "demo_end_str": end_str,
            "first_charge_str": end_str,
            "expired": True,
            "paid_access": False,
            "setup_paid": setup_paid,
        }

    return {
        "code": "MANAGED",
        "label": "Aktīvs B4B klienta profils",
        "days_left": None,
        "time_left_str": "",
        "demo_end_str": "",
        "first_charge_str": "",
        "expired": False,
        "paid_access": True,
        "setup_paid": True,
    }


# ------------------------------------------------------------------ MODUĻU, VĒSTURES, 3 PZA/MĒN. LIMITA UN ATBALSTA GLABĀŠANA
def default_workspace_cfg() -> dict:
    return {
        "modules": {"valves": False, "investments": False, "warehouse": False},
        "overview_layers": {"valves": True, "investments": True, "warehouse": True},
        "valves": {},
        "valves_future_months": [],
        "investments": {"manual": []},
        "warehouse": {
            "mode": "auto_s_tvc_avg",  # "auto_s_tvc_avg" (S-TVC + izlīdzinošais no perioda sākuma) | "manual" | "erp_excel"
            "auto_start_balance": 0.0,
            "categories": {"raw": True, "wip": False, "finished": True},
            "values": {},
            "erp_values": {},
            "erp_filename": "",
        },
        "audit_log": [],
        "admin_learning_rules": [],
        "pza_uploads_log": [],  # [{"ym": "2026-12", "ts": "...", "file": "..."}]
        "support_tickets": [],  # [{"id": ..., "ts": ..., "company": ..., "email": ..., "category": ..., "subject": ..., "message": ..., "status": "Jauns"}]
    }


def _merge_workspace_cfg(raw: dict | None) -> dict:
    base = default_workspace_cfg()
    if not isinstance(raw, dict):
        return base
    if isinstance(raw.get("modules"), dict):
        for k in ("valves", "investments", "warehouse"):
            base["modules"][k] = bool(raw["modules"].get(k, False))
    if isinstance(raw.get("overview_layers"), dict):
        for k in ("valves", "investments", "warehouse"):
            base["overview_layers"][k] = bool(raw["overview_layers"].get(k, True))
    if isinstance(raw.get("valves"), dict):
        base["valves"] = raw["valves"]
    if isinstance(raw.get("valves_future_months"), list):
        base["valves_future_months"] = [str(m) for m in raw["valves_future_months"] if str(m).strip()]
    if isinstance(raw.get("investments"), dict) and isinstance(raw["investments"].get("manual"), list):
        base["investments"]["manual"] = raw["investments"]["manual"]
    if isinstance(raw.get("warehouse"), dict):
        wh_r = raw["warehouse"]
        raw_mode = wh_r.get("mode")
        if raw_mode in ("auto_s_tvc", "auto_prop"):
            raw_mode = "auto_s_tvc_avg"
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
    if isinstance(raw.get("audit_log"), list):
        base["audit_log"] = raw["audit_log"][:500]
    if isinstance(raw.get("admin_learning_rules"), list):
        base["admin_learning_rules"] = raw["admin_learning_rules"][:250]
    if isinstance(raw.get("pza_uploads_log"), list):
        base["pza_uploads_log"] = raw["pza_uploads_log"][:200]
    if isinstance(raw.get("support_tickets"), list):
        base["support_tickets"] = raw["support_tickets"][:200]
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
    return cfg


def save_workspace_cfg(profile_store: SupabaseProfileStore, cfg: dict) -> tuple[bool, str]:
    S_loc = st.session_state
    S_loc["ws_cfg"] = cfg
    if S_loc.get("is_demo_mode", False) and not S_loc.get("force_save_support_in_demo", False):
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
        dummy_main = pd.DataFrame({"Cfg": [0.0], "%|Cfg": [0.0]}, index=["S"])
        dummy_kpi = pd.DataFrame({"Cfg": [0.0]}, index=["PR = T/OE"])
        dummy_res = LoadedReportResult(
            amounts=dummy_am, main=dummy_main, kpi=dummy_kpi,
            row_kinds={"S": "S"}, reconciliation=pd.DataFrame(), by_group={},
        )
        ok_s, new_id = profile_store.save_report(
            report_name="[SISTĒMA] Moduļi un izmaiņu vēsture",
            file_name="META::WORKSPACE_CFG",
            res_obj=dummy_res,
            commentary=payload,
        )
        if ok_s and new_id:
            S_loc["ws_cfg_rep_id"] = new_id
            return True, ""
        return False, str(getattr(profile_store, "last_error", "") or "Neizdevās saglabāt datubāzē.")
    except Exception as e:
        return False, str(e)


def count_pza_uploads_this_month(ws_cfg: dict) -> int:
    ym_now = now_riga().strftime("%Y-%m")
    logs = ws_cfg.get("pza_uploads_log", []) if isinstance(ws_cfg, dict) else []
    return sum(1 for it in logs if str(it.get("ym", "")) == ym_now)


def record_pza_upload_event(profile_store: SupabaseProfileStore, ws_cfg: dict, file_name: str) -> None:
    ym_now = now_riga().strftime("%Y-%m")
    ws_cfg.setdefault("pza_uploads_log", []).insert(
        0, {"ym": ym_now, "ts": now_riga().strftime("%d.%m.%Y. %H:%M"), "file": str(file_name or "")}
    )
    ws_cfg["pza_uploads_log"] = ws_cfg["pza_uploads_log"][:200]
    save_workspace_cfg(profile_store, ws_cfg)


def send_support_ticket_email(
    company_name: str,
    contact_name: str,
    client_email: str,
    category: str,
    subject: str,
    message: str,
    billing_cfg: dict,
) -> tuple[bool, str]:
    to_dev = billing_cfg.get("support_email") or LEGAL_PROVIDER_DETAILS["email"]
    full_subj = f"[THRUVIA Atbalsts · {category}] {company_name}: {subject}"
    body = (
        f"Jauns klientu atbalsta pieteikums no THRUVIA:\n\n"
        f"Uzņēmums: {company_name}\n"
        f"Kontaktpersona: {contact_name or '—'}\n"
        f"Klienta e-pasts: {client_email or '—'}\n"
        f"Kategorija: {category}\n"
        f"Tēma: {subject}\n"
        f"Laiks: {now_riga().strftime('%d.%m.%Y. %H:%M')}\n\n"
        f"Ziņojums:\n{message}\n"
    )
    resend_key = _get_secret_or_env("RESEND_API_KEY", "")
    email_from = _get_secret_or_env("EMAIL_FROM", f"THRUVIA <{to_dev}>")
    if resend_key:
        try:
            req_data = json.dumps({"from": email_from, "to": [to_dev], "subject": full_subj, "text": body}).encode("utf-8")
            req = urllib.request.Request(
                "https://api.resend.com/emails",
                data=req_data,
                headers={"Authorization": f"Bearer {resend_key}", "Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=10) as resp:
                if 200 <= resp.status < 300:
                    return True, f"Pieteikums nosūtīts izstrādātājam ({to_dev}) un saglabāts sistēmā."
        except Exception:
            pass

    smtp_host = _get_secret_or_env("SMTP_HOST", "")
    smtp_user = _get_secret_or_env("SMTP_USER", "")
    smtp_pass = _get_secret_or_env("SMTP_PASS", "")
    smtp_port = int(_get_secret_or_env("SMTP_PORT", "587") or "587")
    if smtp_host and smtp_user and smtp_pass:
        try:
            msg = MIMEText(body, "plain", "utf-8")
            msg["Subject"] = full_subj
            msg["From"] = email_from
            msg["To"] = to_dev
            with smtplib.SMTP(smtp_host, smtp_port, timeout=10) as srv:
                srv.starttls()
                srv.login(smtp_user, smtp_pass)
                srv.sendmail(smtp_user, [to_dev], msg.as_string())
            return True, f"Pieteikums nosūtīts izstrādātājam ({to_dev}) un saglabāts sistēmā."
        except Exception:
            pass

    return True, "Pieteikums saglabāts sistēmā un uzreiz redzams THRUVIA komandai administratora panelī."


def collect_all_support_tickets_admin(admin_store: SupabaseProfileStore) -> list[dict]:
    all_t: list[dict] = []
    try:
        comps = admin_store.list_all_companies_admin()
        for c in comps:
            c_name = c["company_name"]
            c_store = SupabaseProfileStore(company_name=c_name)
            c_reps = c_store.list_reports()
            meta_r = [x for x in c_reps if str(x.get("file_name", "")) == "META::WORKSPACE_CFG"]
            if meta_r:
                loaded_m = c_store.load_report(meta_r[0]["id"])
                if loaded_m and loaded_m.get("commentary"):
                    try:
                        parsed_m = json.loads(loaded_m["commentary"])
                        for tk in parsed_m.get("support_tickets", []) or []:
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
    collected: list[dict] = []
    seen = set()

    ws_cur = st.session_state.get("ws_cfg")
    if isinstance(ws_cur, dict):
        for r in ws_cur.get("admin_learning_rules", []) or []:
            sig = (str(r.get("kind", "")), str(r.get("label", "")).lower(), str(r.get("target", "")))
            if sig not in seen and r.get("label"):
                seen.add(sig)
                collected.append(r)

    try:
        comps = admin_store.list_all_companies_admin()[:12]
        for c in comps:
            if len(collected) >= max_rules:
                break
            c_store = SupabaseProfileStore(company_name=c["company_name"])
            c_reps = c_store.list_reports()
            meta_r = [x for x in c_reps if str(x.get("file_name", "")) == "META::WORKSPACE_CFG"]
            if meta_r:
                loaded_m = c_store.load_report(meta_r[0]["id"])
                if loaded_m and loaded_m.get("commentary"):
                    try:
                        parsed_m = json.loads(loaded_m["commentary"])
                        for r in parsed_m.get("admin_learning_rules", []) or []:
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


def record_admin_learning_rule(
    profile_store: SupabaseProfileStore,
    kind: str,
    label: str,
    path: str,
    ai_suggested: str,
    verified_target: str,
) -> None:
    S_loc = st.session_state
    cfg = S_loc.get("ws_cfg")
    if not isinstance(cfg, dict):
        return
    rules = cfg.setdefault("admin_learning_rules", [])
    clean_lbl = str(label or "").strip()
    if not clean_lbl:
        return
    rules[:] = [r for r in rules if not (r.get("kind") == kind and str(r.get("label", "")).lower() == clean_lbl.lower())]
    rules.insert(
        0,
        {
            "kind": kind,
            "label": clean_lbl,
            "path": str(path or "").strip(),
            "ai_suggested": str(ai_suggested or ""),
            "target": str(verified_target or ""),
            "ts": now_riga().strftime("%Y-%m-%d"),
        },
    )
    cfg["admin_learning_rules"] = rules[:250]


def get_current_actor_label() -> str:
    S_loc = st.session_state
    if S_loc.get("is_admin", False):
        return f"Administrators ({S_loc.get('active_profile', '')})"
    cont = str(S_loc.get("company_contact") or "").strip()
    prof = str(S_loc.get("active_profile") or "").strip()
    return f"{cont} ({prof})" if cont else prof


def append_audit_event(
    profile_store: SupabaseProfileStore,
    section: str,
    item: str,
    old_val: str,
    new_val: str,
    note: str = "",
    persist: bool = True,
) -> None:
    S_loc = st.session_state
    cfg = S_loc.get("ws_cfg")
    if not isinstance(cfg, dict):
        cfg = default_workspace_cfg()
        S_loc["ws_cfg"] = cfg
    entry = {
        "ts": now_riga().strftime("%d.%m.%Y. %H:%M"),
        "actor": get_current_actor_label(),
        "section": section,
        "item": item,
        "old": str(old_val),
        "new": str(new_val),
        "note": str(note),
    }
    cfg.setdefault("audit_log", []).insert(0, entry)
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

    out = []
    cur_m, cur_y = last_m, last_y
    existing_my = {parse_period_month_year(c) for c in existing_months}
    for _ in range(count):
        cur_m += 1
        if cur_m > 12:
            cur_m = 1
            cur_y += 1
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
            if k == "__default__" or v is None:
                continue
            if parse_period_month_year(k) == t_my:
                return max(float(v), 0.0)
    return max(float(r_map.get("__default__", 0.0) or 0.0), 0.0)


def compute_valves_summary(
    amounts_df: pd.DataFrame,
    row_kinds: dict[str, str],
    selected_months: list[str],
    valves_cfg: dict,
) -> dict:
    oe_rows = [r for r in amounts_df.index if row_kinds.get(r) == "OE_CHILD"]
    rows_out = []
    tot_limit = 0.0
    tot_fact = 0.0
    exceeded_cnt = 0
    configured_cnt = 0

    for r_lbl in oe_rows:
        r_cfg = valves_cfg.get(r_lbl, {}) if isinstance(valves_cfg, dict) else {}
        row_lim_sum = 0.0
        has_any_lim = False
        for m in selected_months:
            m_lim = lookup_valve_limit_for_month(r_cfg, m)
            if m_lim > 0:
                has_any_lim = True
            row_lim_sum += m_lim

        fact_sum = float(amounts_df.loc[r_lbl, selected_months].astype(float).sum()) if selected_months else 0.0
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
            rem = np.nan
            pct_used = np.nan
            status = "Nav limita"

        rows_out.append(
            {
                "OE pozīcija": r_lbl,
                "Limits (€)": row_lim_sum if has_any_lim else np.nan,
                "Fakts (€)": fact_sum,
                "Atlikums / Pārtēriņš (€)": rem,
                "Izpilde (%)": pct_used,
                "Statuss": status,
                "has_limit": has_any_lim,
            }
        )

    return {
        "rows": rows_out,
        "total_limit": tot_limit,
        "total_fact_limited": tot_fact,
        "total_remaining": tot_limit - tot_fact,
        "exceeded_count": exceeded_cnt,
        "configured_count": configured_cnt,
    }


def compute_pza_investments_by_month(acc_details: list[dict], months: list[str]) -> tuple[pd.Series, list[dict]]:
    inv_series = pd.Series(0.0, index=months, dtype=float)
    inv_accounts = []
    for it in acc_details or []:
        if get_main_code(it.get("group", "")) == "INV":
            inv_accounts.append(it)
            m_map = it.get("months", {}) or {}
            for m in months:
                inv_series[m] += abs(float(m_map.get(m, 0.0) or 0.0))
    return inv_series, inv_accounts


def parse_erp_warehouse_file(file_name: str, file_bytes: bytes, target_months: list[str]) -> tuple[dict[str, float], str]:
    try:
        low_fn = file_name.lower()
        if low_fn.endswith(".csv"):
            df_raw = pd.read_csv(io.BytesIO(file_bytes), sep=None, engine="python")
        else:
            df_raw = pd.read_excel(io.BytesIO(file_bytes))
    except Exception as e:
        return {}, f"Neizdevās nolasīt ERP failu: {e}"

    if df_raw is None or df_raw.empty:
        return {}, "Augšupielādētais ERP fails ir tukšs."

    target_by_my = {parse_period_month_year(m): m for m in target_months}
    parsed_vals: dict[str, float] = {}

    def _to_float_safe(x) -> float | None:
        if pd.isna(x):
            return None
        s = str(x).replace("€", "").replace("EUR", "").replace(" ", "").replace("\u00a0", "").replace(",", ".").strip()
        try:
            return float(s)
        except Exception:
            return None

    col_matches = {}
    for col in df_raw.columns:
        my = parse_period_month_year(str(col))
        if my in target_by_my:
            col_matches[col] = target_by_my[my]

    if col_matches:
        total_row_idx = None
        first_col = df_raw.columns[0]
        for idx_r, val_r in enumerate(df_raw[first_col]):
            low_r = str(val_r or "").strip().lower()
            if any(w in low_r for w in ("kopā", "total", "atlikums", "summa")):
                total_row_idx = idx_r
                break

        for col, tgt_m in col_matches.items():
            if total_row_idx is not None:
                v = _to_float_safe(df_raw.iloc[total_row_idx][col])
                parsed_vals[tgt_m] = abs(v) if v is not None else 0.0
            else:
                nums = [v for v in (_to_float_safe(x) for x in df_raw[col]) if v is not None]
                parsed_vals[tgt_m] = abs(sum(nums)) if nums else 0.0
        return parsed_vals, f"No ERP faila veiksmīgi nolasīti {len(parsed_vals)} mēneši."

    if df_raw.shape[1] >= 2:
        for _, row in df_raw.iterrows():
            c0 = str(row.iloc[0] or "")
            my = parse_period_month_year(c0)
            if my in target_by_my:
                v = None
                for ci in range(1, df_raw.shape[1]):
                    v = _to_float_safe(row.iloc[ci])
                    if v is not None:
                        break
                if v is not None:
                    parsed_vals[target_by_my[my]] = abs(v)
        if parsed_vals:
            return parsed_vals, f"No ERP faila veiksmīgi nolasīti {len(parsed_vals)} mēneši."

    return {}, (
        "ERP failā netika atpazīti aktīvās atskaites mēneši. "
        "Pārliecinieties, ka failā ir mēnešu nosaukumi (piem., `01.2026.` vai `2026-01`) un summas EUR."
    )


def compute_warehouse_summary(
    amounts_df: pd.DataFrame,
    selected_months: list[str],
    wh_cfg: dict,
    override_values: dict | None = None,
    all_report_months: list[str] | None = None,
) -> dict:
    """
    Aprēķina noliktavas atlikumu:
    - 'auto_s_tvc_avg' (DEFAULT): ikmēneša `S − TVC` un **izlīdzinošais vidējais no perioda sākuma** (`expanding().mean()` + sākuma atlikums).
    - 'manual': manuāli ievadītie atlikumi pa atķeksētajām kategorijām.
    - 'erp_excel': no ERP Excel/CSV faila ielasītie mēnešu atlikumi.
    """
    mode = str((wh_cfg or {}).get("mode") or "auto_s_tvc_avg")
    if mode in ("auto_s_tvc", "auto_prop"):
        mode = "auto_s_tvc_avg"
    avg_tvc = float(amounts_df.loc["TVC", selected_months].astype(float).mean()) if ("TVC" in amounts_df.index and selected_months) else 0.0

    if mode == "auto_s_tvc_avg":
        s_ser = amounts_df.loc["S", selected_months].astype(float) if "S" in amounts_df.index else pd.Series(0.0, index=selected_months)
        tvc_ser = amounts_df.loc["TVC", selected_months].astype(float) if "TVC" in amounts_df.index else pd.Series(0.0, index=selected_months)
        monthly_s_minus_tvc = s_ser - tvc_ser
        start_bal = float((wh_cfg or {}).get("auto_start_balance", 0.0) or 0.0)
        # Izlīdzinošais no perioda sākuma: katrā mēnesī i rēķina vidējo (S - TVC) no 1. līdz i-tajam mēnesim (+ sākuma atlikums)
        smoothed_ser = monthly_s_minus_tvc.expanding(min_periods=1).mean() + start_bal

        last_val = float(smoothed_ser.iloc[-1]) if len(smoothed_ser) > 0 else start_bal
        prev_val = float(smoothed_ser.iloc[-2]) if len(smoothed_ser) > 1 else start_bal
        avg_val = float(smoothed_ser.mean()) if len(smoothed_ser) > 0 else start_bal
        return {
            "mode": "auto_s_tvc_avg",
            "active_cats": [],
            "cat_series": {},
            "start_balance": start_bal,
            "s_series": s_ser,
            "tvc_series": tvc_ser,
            "monthly_s_minus_tvc": monthly_s_minus_tvc,
            "totals": smoothed_ser,
            "last_val": last_val,
            "delta_last": last_val - prev_val,
            "avg_val": avg_val,
            "avg_nonzero": avg_val,
            "inv_days": np.nan,
        }

    if mode == "erp_excel":
        erp_map = (wh_cfg or {}).get("erp_values", {}) or {}
        totals = pd.Series([float(erp_map.get(m, 0.0) or 0.0) for m in selected_months], index=selected_months, dtype=float)
        last_val = float(totals.iloc[-1]) if len(totals) > 0 else 0.0
        prev_val = float(totals.iloc[-2]) if len(totals) > 1 else last_val
        non_zero = [float(x) for x in totals.values if x > 0]
        avg_val = float(totals.mean()) if len(totals) > 0 else 0.0
        avg_nz = float(np.mean(non_zero)) if non_zero else 0.0
        inv_days = (last_val / avg_tvc * 30.0) if avg_tvc > 0 and last_val > 0 else np.nan
        return {
            "mode": "erp_excel",
            "active_cats": [("erp", "ERP noliktavas atlikums")],
            "cat_series": {"erp": totals},
            "totals": totals,
            "last_val": last_val,
            "delta_last": last_val - prev_val,
            "avg_val": avg_val,
            "avg_nonzero": avg_nz,
            "inv_days": inv_days,
        }

    cats = wh_cfg.get("categories", {}) if isinstance(wh_cfg, dict) else {}
    vals = override_values if override_values is not None else (wh_cfg.get("values", {}) if isinstance(wh_cfg, dict) else {})
    active_cats = [(k, lbl) for k, lbl in WAREHOUSE_CATEGORIES if cats.get(k, False)]

    totals = pd.Series(0.0, index=selected_months, dtype=float)
    cat_series = {}
    for ck, clbl in active_cats:
        c_map = vals.get(ck, {}) or {}
        s_cat = pd.Series([float(c_map.get(m, 0.0) or 0.0) for m in selected_months], index=selected_months, dtype=float)
        cat_series[ck] = s_cat
        totals = totals + s_cat

    last_val = float(totals.iloc[-1]) if len(totals) > 0 else 0.0
    prev_val = float(totals.iloc[-2]) if len(totals) > 1 else last_val
    non_zero_vals = [float(x) for x in totals.values if x > 0]
    avg_val = float(totals.mean()) if len(totals) > 0 else 0.0
    avg_nonzero = float(np.mean(non_zero_vals)) if non_zero_vals else 0.0
    inv_days = (last_val / avg_tvc * 30.0) if avg_tvc > 0 and last_val > 0 else np.nan

    return {
        "mode": "manual",
        "active_cats": active_cats,
        "cat_series": cat_series,
        "totals": totals,
        "last_val": last_val,
        "delta_last": last_val - prev_val,
        "avg_val": avg_val,
        "avg_nonzero": avg_nonzero,
        "inv_days": inv_days,
    }


def merge_new_months_into_existing_report(
    old_res,
    new_res,
    old_acc_snap: list[dict],
    new_acc_snap: list[dict],
) -> tuple[LoadedReportResult, list[dict], list[str]]:
    old_months = [c for c in old_res.amounts.columns if not ("YTD" in str(c).upper() or "AVG" in str(c).upper() or "KOPĀ" in str(c).upper() or "TOTAL" in str(c).upper())]
    new_months = [c for c in new_res.amounts.columns if not ("YTD" in str(c).upper() or "AVG" in str(c).upper() or "KOPĀ" in str(c).upper() or "TOTAL" in str(c).upper())]

    old_by_my = {parse_period_month_year(m): m for m in old_months}
    merged_months = list(old_months)
    added_months = []
    col_rename_new = {}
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

    def _sort_key_m(lbl: str):
        m_n, y_n = parse_period_month_year(lbl)
        return (y_n or 9999, m_n or 99, lbl)

    merged_months.sort(key=_sort_key_m)

    all_rk = dict(old_res.row_kinds)
    for k, v in new_res.row_kinds.items():
        if k not in all_rk:
            all_rk[k] = v

    all_row_names = list(old_res.amounts.index)
    for rn in new_res.amounts.index:
        if rn not in all_row_names:
            all_row_names.append(rn)

    merged_am = pd.DataFrame(0.0, index=all_row_names, columns=merged_months, dtype=float)
    for rn in old_res.amounts.index:
        for om in old_months:
            merged_am.loc[rn, om] = float(old_res.amounts.loc[rn, om] or 0.0)
    for rn in new_res.amounts.index:
        for nm in new_months:
            tgt_c = col_rename_new[nm]
            merged_am.loc[rn, tgt_c] = float(new_res.amounts.loc[rn, nm] or 0.0)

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

    ordered_idx = ["S"] + s_ch + ["TVC"] + tvc_ch + ["T", "OE"] + oe_ch + ["NP"]
    ordered_idx = [r for r in ordered_idx if r in merged_am.index]
    merged_am = merged_am.loc[ordered_idx]

    merged_am["Perioda KOPĀ"] = merged_am[merged_months].sum(axis=1)
    merged_am["Perioda AVG"] = merged_am[merged_months].mean(axis=1)

    main_d = {}
    for c in merged_am.columns:
        main_d[c] = merged_am[c]
        sv = merged_am.loc["S", c]
        main_d[f"%|{c}"] = np.where(sv != 0, merged_am[c] / sv, np.nan)
    merged_main = pd.DataFrame(main_d, index=merged_am.index)
    merged_kpi = pd.DataFrame({c: _calc_kpi_for_series(merged_am[c]) for c in merged_am.columns})

    acc_by_key: dict[tuple[str, str], dict] = {}
    for it in old_acc_snap or []:
        k_a = (str(it.get("label", "")).strip().lower(), str(it.get("path", "")).strip().lower())
        c_it = dict(it)
        c_it["months"] = dict(it.get("months") or {})
        acc_by_key[k_a] = c_it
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
        amounts=merged_am,
        main=merged_main,
        kpi=merged_kpi,
        row_kinds=all_rk,
        reconciliation=getattr(new_res, "reconciliation", pd.DataFrame()),
        by_group={},
    )
    return apply_custom_row_order_to_result(strip_excluded_rows(merged_res)), merged_acc, added_months


# ------------------------------------------------------------------ PROFESIONĀLA PDF PĀRSKATA ĢENERĒŠANA (AIZSTĀJ EXCEL!)
def build_professional_pdf_bytes(
    view_res,
    company_name: str,
    report_name: str,
    period_span: str,
    fy_start_month: int = 1,
    commentary_text: str = "",
) -> tuple[bytes | None, str]:
    """
    Ģenerē profesionālu A4 Landscape PDF ar THRUVIA un klienta uzņēmuma nosaukumu,
    konkrēto periodu, krāsaino TOC tabulu, Produktivitātes un Uzkrājošo tabulu.
    Izmanto ReportLab (ar sistēmas Unicode fontu latviešu burtiem) vai WeasyPrint, ja instalēts.
    """
    # 1. Mēģinājums: ReportLab (uzticami strādā Streamlit Cloud bez sistēmas libpango)
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

        font_reg, font_bold = "Helvetica", "Helvetica-Bold"
        for reg_p, bold_p in (
            ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
            ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
        ):
            if Path(reg_p).exists() and Path(bold_p).exists():
                try:
                    pdfmetrics.registerFont(TTFont("ThruviaReg", reg_p))
                    pdfmetrics.registerFont(TTFont("ThruviaBold", bold_p))
                    font_reg, font_bold = "ThruviaReg", "ThruviaBold"
                    break
                except Exception:
                    pass

        buf = io.BytesIO()
        doc = SimpleDocTemplate(
            buf,
            pagesize=landscape(A4),
            leftMargin=12 * mm,
            rightMargin=12 * mm,
            topMargin=12 * mm,
            bottomMargin=12 * mm,
            title=f"THRUVIA — {company_name} ({period_span})",
        )
        usable_w = landscape(A4)[0] - 24 * mm

        styles = getSampleStyleSheet()
        st_brand = ParagraphStyle("Brand", parent=styles["Normal"], fontName=font_bold, fontSize=16, textColor=colors.HexColor("#FFFFFF"), leading=20)
        st_sub = ParagraphStyle("Sub", parent=styles["Normal"], fontName=font_reg, fontSize=9.5, textColor=colors.HexColor("#CBD5E1"), leading=13)
        st_meta = ParagraphStyle("Meta", parent=styles["Normal"], fontName=font_reg, fontSize=8.5, textColor=colors.HexColor("#E2E8F0"), alignment=2, leading=12)
        st_h2 = ParagraphStyle("H2", parent=styles["Normal"], fontName=font_bold, fontSize=10.5, textColor=colors.HexColor("#0F172A"), spaceBefore=8, spaceAfter=4)
        st_foot = ParagraphStyle("Foot", parent=styles["Normal"], fontName=font_reg, fontSize=7, textColor=colors.HexColor("#64748B"), leading=9.5)
        st_body = ParagraphStyle("Body", parent=styles["Normal"], fontName=font_reg, fontSize=8.2, textColor=colors.HexColor("#1E293B"), leading=11.5)

        story = []

        # Profesionāla tumšā galvene ar mūsu (THRUVIA) un klienta nosaukumu + periodu
        hdr_tbl = Table(
            [[
                Paragraph(f"THRUVIA<br/><font size='9' color='#CBD5E1'>Finanšu analīze un vadības pārskats (TOC)</font>", st_brand),
                Paragraph(
                    f"<b>Klients:</b> {company_name}<br/>"
                    f"<b>Atskaite:</b> {report_name}<br/>"
                    f"<b>Periods:</b> {period_span} &nbsp;|&nbsp; <b>Datums:</b> {now_riga().strftime('%d.%m.%Y.')}",
                    st_meta,
                ),
            ]],
            colWidths=[usable_w * 0.45, usable_w * 0.55],
        )
        hdr_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#111827")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 12),
            ("RIGHTPADDING", (0, 0), (-1, -1), 12),
            ("TOPPADDING", (0, 0), (-1, -1), 10),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
        ]))
        story.append(hdr_tbl)
        story.append(Spacer(1, 5 * mm))

        # 1. Galvenā TOC tabula (ierobežojam uz līdz 14 kolonnām lai būtu salasāms A4 ainavā)
        all_cols = list(view_res.amounts.columns)
        if len(all_cols) > 14:
            disp_cols = all_cols[-14:]
        else:
            disp_cols = all_cols

        story.append(Paragraph(f"1. Finanšu pārskata tabula (EUR) — Periods: {period_span}", st_h2))
        lbl_w = usable_w * 0.24
        col_w = (usable_w - lbl_w) / max(len(disp_cols), 1)
        t_data = [["Rādītājs / Kontugrupa"] + [str(c) for c in disp_cols]]
        t_styles = [
            ("FONTNAME", (0, 0), (-1, 0), font_bold),
            ("FONTSIZE", (0, 0), (-1, -1), 7.0 if len(disp_cols) > 10 else 7.8),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("ALIGN", (0, 0), (0, -1), "LEFT"),
            ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#334155")),
            ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#0F172A")),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]

        for r_idx, rname in enumerate(view_res.amounts.index, start=1):
            kind = view_res.row_kinds.get(rname, "OE_CHILD")
            fill_hex, is_bold, _ = FILLS.get(kind, FILLS["OE_CHILD"])
            disp_rn = "Uzturēšanas izmaksas (OE)" if rname == "OE" else str(rname)
            if len(disp_rn) > 36:
                disp_rn = disp_rn[:34] + "…"
            row_vals = [disp_rn] + [fmt_num(view_res.amounts.loc[rname, c]) for c in disp_cols]
            t_data.append(row_vals)
            bg_c = "#F1C7A8" if (kind == "OE_CHILD" and is_wage_row_label(rname)) else f"#{fill_hex}"
            t_styles.append(("BACKGROUND", (0, r_idx), (-1, r_idx), colors.HexColor(bg_c)))
            t_styles.append(("FONTNAME", (0, r_idx), (-1, r_idx), font_bold if is_bold else font_reg))

        main_tbl = Table(t_data, colWidths=[lbl_w] + [col_w] * len(disp_cols), repeatRows=1)
        main_tbl.setStyle(TableStyle(t_styles))
        story.append(main_tbl)
        story.append(Spacer(1, 4 * mm))

        # 2. Produktivitātes rādītāji (KPI)
        kpi_cols = [c for c in disp_cols if c in view_res.kpi.columns]
        if kpi_cols:
            story.append(Paragraph(f"2. Produktivitātes un atdeves rādītāji — Periods: {period_span}", st_h2))
            k_data = [["Produktivitātes rādītājs"] + [str(c) for c in kpi_cols]]
            k_styles = [
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTNAME", (0, 1), (0, -1), font_bold),
                ("FONTNAME", (1, 1), (-1, -1), font_reg),
                ("FONTSIZE", (0, 0), (-1, -1), 7.0 if len(kpi_cols) > 10 else 7.8),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("BACKGROUND", (0, 1), (0, -1), colors.HexColor("#F1F5F9")),
                ("ALIGN", (0, 0), (0, -1), "LEFT"),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#334155")),
                ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#0F172A")),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]
            for r_i, idx_n in enumerate(view_res.kpi.index, start=1):
                r_cells = [str(idx_n)]
                row_nums = [view_res.kpi.loc[idx_n, c] for c in kpi_cols]
                for c_i, c in enumerate(kpi_cols, start=1):
                    v = view_res.kpi.loc[idx_n, c]
                    s_v = "" if pd.isna(v) else (f"{v * 100:.0f}%" if str(idx_n).startswith("T%") else f"{v:.2f}")
                    r_cells.append(s_v)
                    bg_k = _kpi_cond_color(str(idx_n), v, row_nums)
                    k_styles.append(("BACKGROUND", (c_i, r_i), (c_i, r_i), colors.HexColor(bg_k)))
                k_data.append(r_cells)
            k_tbl = Table(k_data, colWidths=[lbl_w] + [(usable_w - lbl_w) / max(len(kpi_cols), 1)] * len(kpi_cols), repeatRows=1)
            k_tbl.setStyle(TableStyle(k_styles))
            story.append(k_tbl)
            story.append(Spacer(1, 4 * mm))

        # 3. Uzkrājošie rādītāji
        cum_df, cum_per, _ = compute_cumulative_toc_df(view_res.amounts, fy_start_month=fy_start_month)
        cum_cols_show = [c for c in disp_cols if c in cum_df.columns]
        if cum_cols_show:
            story.append(Paragraph(f"3. Uzkrājošie rādītāji (EUR) — Periods: {period_span}", st_h2))
            c_data = [["Uzkrājošais rādītājs"] + [str(c) for c in cum_cols_show]]
            c_styles = [
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTNAME", (0, 1), (0, -1), font_bold),
                ("FONTNAME", (1, 1), (-1, -1), font_reg),
                ("FONTSIZE", (0, 0), (-1, -1), 7.0 if len(cum_cols_show) > 10 else 7.8),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("ALIGN", (0, 0), (0, -1), "LEFT"),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#334155")),
                ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#0F172A")),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]
            c_fills = {"S (uzkrājošais)": FILLS["S"][0], "TVC (uzkrājošais)": FILLS["TVC"][0], "T (uzkrājošais)": FILLS["T"][0], "NP (uzkrājošais)": FILLS["NP"][0]}
            for r_i, cn in enumerate(cum_df.index, start=1):
                c_data.append([str(cn)] + [fmt_num(cum_df.loc[cn, c]) for c in cum_cols_show])
                c_styles.append(("BACKGROUND", (0, r_i), (0, r_i), colors.HexColor(f"#{c_fills.get(str(cn), 'F1F5F9')}")))
            c_tbl = Table(c_data, colWidths=[lbl_w] + [(usable_w - lbl_w) / max(len(cum_cols_show), 1)] * len(cum_cols_show), repeatRows=1)
            c_tbl.setStyle(TableStyle(c_styles))
            story.append(c_tbl)

        if commentary_text.strip():
            story.append(Spacer(1, 5 * mm))
            story.append(Paragraph("4. Virtuālā eksperta ieteikumi", st_h2))
            clean_txt = re.sub(r"[#*`]+", "", commentary_text.strip())[:2400].replace("\n", "<br/>")
            story.append(Paragraph(clean_txt, st_body))

        story.append(Spacer(1, 6 * mm))
        story.append(Paragraph(f"{LEGAL_DISCLAIMER_SHORT} | © {datetime.now().year} THRUVIA ({LEGAL_PROVIDER_DETAILS['company']})", st_foot))
        doc.build(story)
        return buf.getvalue(), "reportlab"
    except Exception:
        return None, "html_print"


def build_printable_pdf_html(
    view_res,
    company_name: str,
    report_name: str,
    period_span: str,
    fy_start_month: int = 1,
    commentary_text: str = "",
) -> str:
    """Profesionāls A4 ainavas drukas→PDF HTML dokuments (strādā uzreiz jebkurā pārlūkā arī bez ārējām PDF bibliotēkām)."""
    tables_html = render_unified_toc_tables_html(
        view_res.amounts,
        view_res.main,
        view_res.kpi,
        view_res.row_kinds,
        title_main=f"Finanšu pārskata tabula — {period_span}",
        title_kpi=f"Produktivitātes un atdeves rādītāji — {period_span}",
        fy_start_month=fy_start_month,
        show_cumulative=True,
        sync_scroll=False,
    )
    comm_block = ""
    if commentary_text.strip():
        safe_c = (
            commentary_text.strip()
            .replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace("\n", "<br/>")
        )
        comm_block = f'<div style="margin-top:16px; padding:12px 14px; border:1px solid #CBD5E1; border-radius:8px; font-size:11px; line-height:1.5;"><b>Virtuālā eksperta ieteikumi ({period_span}):</b><br/><br/>{safe_c}</div>'

    return f"""<!DOCTYPE html>
<html lang="lv"><head><meta charset="utf-8"><title>THRUVIA — {company_name} ({period_span})</title>
<style>
@page {{ size: A4 landscape; margin: 10mm; }}
body {{ font-family: Inter, -apple-system, Segoe UI, sans-serif; color: #0F172A; margin: 0; padding: 14px; background: #FFFFFF; }}
.pdf-hdr {{ background: #111827; color: #FFFFFF; padding: 14px 18px; border-radius: 10px; display: flex; justify-content: space-between; align-items: center; margin-bottom: 14px; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
.pdf-brand {{ font-size: 20px; font-weight: 800; letter-spacing: 0.5px; }}
.pdf-sub {{ font-size: 11px; color: #CBD5E1; margin-top: 2px; }}
.pdf-meta {{ text-align: right; font-size: 11.5px; line-height: 1.5; color: #E2E8F0; }}
.pdf-foot {{ margin-top: 18px; padding-top: 8px; border-top: 1px solid #CBD5E1; font-size: 9.5px; color: #64748B; text-align: center; }}
* {{ -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }}
</style></head>
<body>
<div class="pdf-hdr">
  <div><div class="pdf-brand">THRUVIA</div><div class="pdf-sub">Finanšu analīzes un vadības pārskats (TOC) · {LEGAL_PROVIDER_DETAILS['company']}</div></div>
  <div class="pdf-meta"><b>Klients:</b> {company_name}<br/><b>Atskaite:</b> {report_name}<br/><b>Periods:</b> {period_span} &nbsp;|&nbsp; <b>Datums:</b> {now_riga().strftime('%d.%m.%Y.')}</div>
</div>
{tables_html}
{comm_block}
<div class="pdf-foot">{LEGAL_DISCLAIMER_SHORT} &nbsp;|&nbsp; © {datetime.now().year} THRUVIA ({LEGAL_PROVIDER_DETAILS['company']})</div>
</body></html>"""


def send_approval_email_to_client(
    to_email: str,
    company_name: str,
    contact_name: str,
    billing_cfg: dict,
    for_payment_gate: bool = True,
) -> tuple[bool, str, str, str]:
    greet = f"Labdien, {contact_name}!" if contact_name else "Labdien!"
    app_link = billing_cfg.get("app_url") or "THRUVIA sistēmā"
    if for_payment_gate:
        subject = f"THRUVIA: Jūsu uzņēmuma ({company_name}) PZA struktūra ir apstiprināta — atvērts apmaksai"
        body = (
            f"{greet}\n\n"
            f"Jūsu uzņēmuma ({company_name}) iesūtītais PZA fails ir pārbaudīts, sakārtots TOC loģikā un apstiprināts.\n"
            f"Tagad varat pieslēgties savam profilam ({app_link}), veikt pirmreizējās uzstādīšanas ({billing_cfg['setup_fee_eur']} €) un "
            f"abonementa ({billing_cfg['monthly_price_eur']} €/mēn.) apmaksu, un uzreiz atvērt savu PZA pārskatu un visu THRUVIA funkcionalitāti.\n\n"
            f"Veiksmīgu darbu!\n"
            f"THRUVIA / {LEGAL_PROVIDER_DETAILS['company']}\n"
            f"{billing_cfg['support_email']}"
        )
    else:
        subject = f"THRUVIA: Jūsu uzņēmuma ({company_name}) profils ir pilnībā aktivizēts"
        body = (
            f"{greet}\n\n"
            f"Jūsu uzņēmuma ({company_name}) apmaksa ir apstiprināta un profils ir pilnībā atvērts ({app_link}).\n"
            f"Tagad varat strādāt ar saviem PZA datiem, Ventiļu sistēmu, scenāriju simulācijām un pievienot līdz {MAX_PZA_PER_MONTH} jauniem PZA mēnesī.\n\n"
            f"Veiksmīgu darbu!\n"
            f"THRUVIA / {LEGAL_PROVIDER_DETAILS['company']}\n"
            f"{billing_cfg['support_email']}"
        )

    if not to_email or "@" not in to_email:
        return False, "Klienta profilā nav norādīts e-pasts — e-pasts netika nosūtīts.", subject, body

    resend_key = _get_secret_or_env("RESEND_API_KEY", "")
    email_from = _get_secret_or_env("EMAIL_FROM", f"THRUVIA <{billing_cfg['support_email']}>")
    if resend_key:
        try:
            req_data = json.dumps({"from": email_from, "to": [to_email], "subject": subject, "text": body}).encode("utf-8")
            req = urllib.request.Request(
                "https://api.resend.com/emails",
                data=req_data,
                headers={"Authorization": f"Bearer {resend_key}", "Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=10) as resp:
                if 200 <= resp.status < 300:
                    return True, f"Paziņojuma e-pasts automātiski nosūtīts uz {to_email}.", subject, body
        except Exception as e:
            return False, f"Resend e-pasta kļūda ({e}).", subject, body

    smtp_host = _get_secret_or_env("SMTP_HOST", "")
    smtp_user = _get_secret_or_env("SMTP_USER", "")
    smtp_pass = _get_secret_or_env("SMTP_PASS", "")
    smtp_port = int(_get_secret_or_env("SMTP_PORT", "587") or "587")
    if smtp_host and smtp_user and smtp_pass:
        try:
            msg = MIMEText(body, "plain", "utf-8")
            msg["Subject"] = subject
            msg["From"] = email_from
            msg["To"] = to_email
            with smtplib.SMTP(smtp_host, smtp_port, timeout=10) as srv:
                srv.starttls()
                srv.login(smtp_user, smtp_pass)
                srv.sendmail(smtp_user, [to_email], msg.as_string())
            return True, f"Paziņojuma e-pasts automātiski nosūtīts uz {to_email}.", subject, body
        except Exception as e:
            return False, f"SMTP e-pasta kļūda ({e}).", subject, body

    return (
        False,
        f"Statuss atjaunināts. Lai e-pasti sūtītos automātiski, pievienojiet `RESEND_API_KEY` vai `SMTP_*` Secrets. "
        f"Tikmēr varat nospiest pogu zemāk, lai atvērtu gatavu e-pastu uz {to_email}.",
        subject,
        body,
    )


def _make_auth_token(company: str, is_admin: bool) -> str:
    adm_flag = "1" if is_admin else "0"
    payload = f"{company.strip().lower()}|{adm_flag}"
    sig = hmac.new(API_KEY.encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()[:20]
    return f"{adm_flag}.{sig}"


def _verify_auth_token(company: str, token: str) -> tuple[bool, bool]:
    if not company or not token or "." not in token:
        return False, False
    adm_flag, _ = token.split(".", 1)
    is_adm = adm_flag == "1"
    expected = _make_auth_token(company, is_adm)
    if hmac.compare_digest(token, expected):
        return True, is_adm
    return False, False


def get_client() -> anthropic.Anthropic:
    active_key = _load_anthropic_key() or API_KEY
    return anthropic.Anthropic(api_key=active_key)


def enforce_obvious_classification_rules(label: str, path: str, grp: str, question: str) -> tuple[str, str]:
    low_lbl = str(label or "").strip().lower()
    low_path = str(path or "").strip().lower()
    grp = normalize_group_key(grp)
    q = str(question or "").strip()

    # Pārdošanas komisijas gandrīz vienmēr ir OE (pārdošanas izmaksas), nevis TVC!
    if ("komisij" in low_lbl or "bonus" in low_lbl) and ("pārdoš" in low_lbl or "aģent" in low_lbl or "pārdoš" in low_path):
        return "OE_SALES_OTHER", ""

    non_wage_person_kw = (
        "reprezentāc", "ilgtspēj", "pasākum", "apmācīb", "kursi", "komandējum",
        "apdrošināš", "veselīb", "dāvan", "saliedēš", "darba apģērb", "aizsardzīb",
        "personāla atlas", "rekruit", "ēdināš", "kafij",
    )
    if any(kw in low_lbl for kw in non_wage_person_kw):
        return ("OE_SALES_OTHER", "") if "pārdoš" in low_path else ("OE_ADMIN_OTHER", "")

    wage_kw = ("alga", "atalgoj", "darba samaks", "sociāl", "vsaoi", "prēmij", "atvaļinājum", "personāla izmaksas-atlīdzība")
    if grp in ("OE_ADMIN_WAGES", "OE_WORKER_WAGES") and not any(wk in low_lbl for wk in wage_kw):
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


def smart_classify_accounts(
    client: anthropic.Anthropic,
    model: str,
    leaves: list,
    learning_rules: list[dict] | None = None,
) -> list[dict]:
    if not leaves:
        return []

    sub_lines = "\n".join(f"- `{k}` ({mc}): {lbl}" for k, (lbl, mc) in GROUPS.items() if not k.startswith("DEMO_"))
    acc_payload = [
        {
            "id": lf.id,
            "label": str(lf.label).strip(),
            "path": str(getattr(lf, "path", "") or "").strip(),
            "total": round(float(np.sum(lf.vals)), 2) if getattr(lf, "vals", None) is not None else 0.0,
        }
        for lf in leaves
    ]

    learned_block = ""
    if learning_rules:
        cls_rules = [r for r in learning_rules if r.get("kind") == "classification"]
        if cls_rules:
            r_lines = [
                f"- Konts '{r['label']}' (sadaļa: '{r.get('path','')}') -> eksperts apstiprināja grupu `{r['target']}`"
                for r in cls_rules[:50]
            ]
            learned_block = (
                "\n\n=== EKSPERTA (ADMIN) APSTIPRINĀTIE LABOJUMI NO IEPRIEKŠĒJIEM PZA (PIEMĒRO ŠOS PRINCIPUS!) ===\n"
                + "\n".join(r_lines)
                + "\n"
            )

    sys_msg = (
        "Tu esi precīzs Latvijas grāmatvedības un TOC Caurlaidības grāmatvedības (Throughput Accounting) kontu klasifikators.\n"
        f"Pieejamās grupu atslēgas:\n{sub_lines}\n"
        f"{learned_block}\n"
        "STINGRI NOTEIKUMI:\n"
        "1. ALGAS (`OE_ADMIN_WAGES`, `OE_WORKER_WAGES`): TIKAI tiešās darba algas, atalgojums, prēmijas, atvaļinājuma naudas un darba devēja VSAOI.\n"
        "   NEKAD neliec pie algām: personāla ilgtspējas pasākumus, reprezentācijas izdevumus, komandējumus, veselības apdrošināšanu, apmācības — tos liec pie `OE_ADMIN_OTHER`!\n"
        "2. PĀRDOŠANAS KOMISIJAS: pārdošanas aģentu vai pārdevēju komisijas gandrīz vienmēr ir **OE** (`OE_SALES_OTHER`), NEVIS TVC!\n"
        "3. `OE_ADMIN_OTHER`: reprezentācija, personāla pasākumi/apmācības, komandējumi, administrācijas transports, grāmatvedības/juridiskie pakalpojumi, 'Pārējās administrācijas izmaksas'.\n"
        "4. `OE_SALES_OTHER`: pārdošanas komisijas, 'Pārējās pārdošanas izmaksas' un citi pārdošanas izdevumi, kas nav reklāma (`OE_MARKETING`), platformas (`OE_PLATFORMS`) vai piegāde (`TVC_DELIVERY`).\n"
        "5. `OE_OTHER`: 'Pārējās saimnieciskās darbības izmaksas' un citi vispārējie OE konti.\n"
        "6. `TVC_MATERIALS` / `TVC_DELIVERY`: TIKAI pilnībā mainīgās 1:1 izmaksas (izejvielas, preces pārdošanai, iepakojums, tiešā piegāde klientam).\n"
        "7. `EXCLUDED`: pamatlīdzekļu amortizācija, nolietojums, uzkrājumi, pārvērtēšana.\n"
        "8. `INV_CAPEX`: acīmredzami kapitālieguldījumi / pamatlīdzekļu iegāde vai investīciju projekti (ārpus ikdienas OE).\n"
        "9. `question`: Atstāj `\"\"` visiem acīmredzamiem kontiem! Uzdod īsu jautājumu TIKAI tad, ja konts ir patiesi neskaidrs starp lielajām grupām.\n\n"
        'Atgriez TIKAI derīgu JSON masīvu: [{"id": "...", "group": "OE_ADMIN_OTHER", "is_income": false, "question": ""}]'
    )

    resp = client.messages.create(
        model=model,
        max_tokens=3000,
        system=sys_msg,
        messages=[{"role": "user", "content": json.dumps(acc_payload, ensure_ascii=False)}],
    )
    raw = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text").strip()
    m = re.search(r"\[.*\]", raw, re.S)
    parsed_list = json.loads(m.group(0)) if m else []
    by_id_raw = {str(it.get("id")): it for it in parsed_list if isinstance(it, dict)}

    final_items = []
    for lf in leaves:
        raw_it = by_id_raw.get(lf.id, {"group": "OE_OTHER", "is_income": False, "question": ""})
        g_clean, q_clean = enforce_obvious_classification_rules(
            lf.label,
            getattr(lf, "path", ""),
            raw_it.get("group", "OE_OTHER"),
            raw_it.get("question", ""),
        )
        final_items.append(
            {
                "id": lf.id,
                "group": g_clean,
                "is_income": g_clean.startswith("S_"),
                "question": q_clean,
            }
        )
    return final_items


def transcribe_wav_bytes_lv(audio_bytes: bytes) -> tuple[str, str]:
    if not audio_bytes or len(audio_bytes) < 100:
        return "", "Audio ieraksts ir tukšs (ja šobrīd runājat MS Teams vai Zoom zvanā, pārlūka mikrofons var būt aizņemts)."
    try:
        import speech_recognition as sr  # type: ignore
    except ImportError:
        return "", "Lai balss atpazīšana strādātu uz servera, pievienojiet rindiņu `SpeechRecognition` savā GitHub failā `requirements.txt`."

    try:
        recognizer = sr.Recognizer()
        with sr.AudioFile(io.BytesIO(audio_bytes)) as source:
            audio_data = recognizer.record(source)
        txt = str(recognizer.recognize_google(audio_data, language="lv-LV")).strip()
        if txt:
            return txt, ""
        return "", "Neizdevās sadzirdēt skaidru tekstu (pārliecinieties, ka mikrofonu neaizņem MS Teams vai cita programma)."
    except sr.UnknownValueError:
        return "", "Ierakstā netika sadzirdēta runa (ja vienlaikus izmantojat MS Teams, mikrofona skaņa var tikt bloķēta pārlūkā)."
    except Exception as e:
        return "", f"Neizdevās atpazīt balsi ({e})."


ACCOUNT_DETAILS_MARKER = "\n\n<!--TOC_ACC_DETAILS:"


def pack_commentary_with_account_details(commentary_text: str, acc_details: list[dict] | None) -> str:
    clean_comm = str(commentary_text or "").split(ACCOUNT_DETAILS_MARKER)[0].strip()
    if not acc_details:
        return clean_comm
    try:
        payload = json.dumps(acc_details, ensure_ascii=False)
        return f"{clean_comm}{ACCOUNT_DETAILS_MARKER}{payload}-->"
    except Exception:
        return clean_comm


def unpack_commentary_and_account_details(raw_commentary: str | None) -> tuple[str, list[dict]]:
    s = str(raw_commentary or "")
    if ACCOUNT_DETAILS_MARKER not in s:
        return s.strip(), []
    comm_part, rest = s.split(ACCOUNT_DETAILS_MARKER, 1)
    json_part = rest.rsplit("-->", 1)[0].strip()
    try:
        details = json.loads(json_part)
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
        grp = normalize_group_key(row["Grupa"])
        m_vals = {p_labels[i]: round(float(lf.vals[i]), 2) for i in range(min(len(p_labels), len(lf.vals)))}
        snapshot.append(
            {
                "id": str(row["id"]),
                "row": int(lf.row + 1),
                "label": str(row["Konts"]),
                "display_label": str(row.get("Displeja_konts", row["Konts"])),
                "path": str(row.get("Sadaļa", "") or lf.path or ""),
                "group": grp,
                "months": m_vals,
                "total": round(float(np.sum(lf.vals)), 2),
            }
        )
    return snapshot


def build_demo_company_data() -> tuple[LoadedReportResult, list[dict]]:
    """
    Reālistisks, svārstīgs un sezonāls anonīma ražošanas uzņēmuma Demo paraugs (SIA Baltic Metal):
    - Caurlaidība T% svārstās 36%–40% robežās (bez pārdošanas komisijām TVC — tās ir pie OE!)
    - Izteikta sezonalitāte: vājāki ziemas un jūlija mēneši (ar zaudējumiem, lai uzkrājošie rādītāji un PR krāsas ir dzīvi!),
      spēcīgs pavasara un rudens pieaugums.
    """
    months = [f"{m:02d}.2026." for m in range(1, 13)]

    # S: Svārstīgs reālistisks ražošanas apgrozījums (88k – 168k €)
    s_serial = [62000, 58000, 76000, 92000, 84000, 98000, 66000, 89000, 108000, 114000, 104000, 118000]
    s_custom = [26000, 24000, 38000, 44000, 31000, 46000, 27000, 36000, 47000,  54000,  42000,  48000]

    # TVC: TIKAI pilnībā mainīgās izmaksas (izejvielas + iepakojums/piegāde, ~61-63% no S -> T% ~37-39%)
    tvc_raw  = [47500, 45000, 62000, 73000, 63500, 77500, 51500, 68000, 83500, 90500, 79000, 89500]
    tvc_pack = [7500,  6800,  9400,  11200, 9200,  11800, 7600,  10200, 12800, 13600, 12100, 13800]

    # OE: Darbības izmaksas (ieskaitot pārdošanas komisijas kā OE!) ar reālistiskām mēnešu svārstībām
    oe_adm   = [10500, 10500, 10500, 11000, 11000, 11000, 11200, 11200, 11500, 11500, 11500, 12500]
    oe_wrk   = [13800, 13500, 14600, 15400, 14800, 15800, 13900, 14900, 16200, 16800, 16000, 16900]
    oe_prem  = [6200,  6400,  5600,  4900,  4600,  4500,  4600,  4600,  5100,  5700,  6100,  6500]
    oe_mkt   = [2600,  2900,  4400,  4800,  3600,  4200,  2800,  4900,  5400,  5800,  4700,  5200]
    oe_sal_c = [1800,  1600,  2400,  3100,  2500,  3400,  1900,  2700,  3800,  4100,  3500,  4200]
    oe_equip = [1900,  2400,  1800,  2100,  3400,  2200,  2900,  2100,  2300,  2600,  2200,  2800]
    oe_off   = [2900,  3100,  3000,  3200,  3100,  3300,  3000,  3100,  3400,  3300,  3200,  3900]

    lbl_s1 = DEMO_SUBGROUPS["DEMO_S_SERIAL"][0]
    lbl_s2 = DEMO_SUBGROUPS["DEMO_S_CUSTOM"][0]
    lbl_t1 = DEMO_SUBGROUPS["DEMO_TVC_RAW"][0]
    lbl_t2 = DEMO_SUBGROUPS["DEMO_TVC_PACK"][0]
    lbl_o1 = DEMO_SUBGROUPS["DEMO_OE_ADM_W"][0]
    lbl_o2 = DEMO_SUBGROUPS["DEMO_OE_WRK_W"][0]
    lbl_o3 = DEMO_SUBGROUPS["DEMO_OE_PREM"][0]
    lbl_o4 = DEMO_SUBGROUPS["DEMO_OE_MKT"][0]
    lbl_o5 = DEMO_SUBGROUPS["DEMO_OE_SALES_C"][0]
    lbl_o6 = DEMO_SUBGROUPS["DEMO_OE_EQUIP"][0]
    lbl_o7 = DEMO_SUBGROUPS["DEMO_OE_OFF"][0]

    s_tot = [a + b for a, b in zip(s_serial, s_custom)]
    tvc_tot = [a + b for a, b in zip(tvc_raw, tvc_pack)]
    t_tot = [a - b for a, b in zip(s_tot, tvc_tot)]
    oe_tot = [sum(x) for x in zip(oe_adm, oe_wrk, oe_prem, oe_mkt, oe_sal_c, oe_equip, oe_off)]
    np_tot = [a - b for a, b in zip(t_tot, oe_tot)]

    data_rows = {
        "S": s_tot, lbl_s1: s_serial, lbl_s2: s_custom,
        "TVC": tvc_tot, lbl_t1: tvc_raw, lbl_t2: tvc_pack,
        "T": t_tot,
        "OE": oe_tot,
        lbl_o1: oe_adm, lbl_o2: oe_wrk, lbl_o3: oe_prem, lbl_o4: oe_mkt,
        lbl_o5: oe_sal_c, lbl_o6: oe_equip, lbl_o7: oe_off,
        "NP": np_tot,
    }
    row_kinds = {
        "S": "S", lbl_s1: "S_CHILD", lbl_s2: "S_CHILD",
        "TVC": "TVC", lbl_t1: "TVC_CHILD", lbl_t2: "TVC_CHILD",
        "T": "T",
        "OE": "OE",
        lbl_o1: "OE_CHILD", lbl_o2: "OE_CHILD", lbl_o3: "OE_CHILD", lbl_o4: "OE_CHILD",
        lbl_o5: "OE_CHILD", lbl_o6: "OE_CHILD", lbl_o7: "OE_CHILD",
        "NP": "NP",
    }

    amounts = pd.DataFrame(data_rows, index=months).T.astype(float)
    amounts["2026 KOPĀ"] = amounts[months].sum(axis=1)
    amounts["2026 AVG"] = amounts[months].mean(axis=1)

    main_dict = {}
    for c in amounts.columns:
        main_dict[c] = amounts[c]
        sv = amounts.loc["S", c]
        main_dict[f"%|{c}"] = np.where(sv != 0, amounts[c] / sv, np.nan)
    main_df = pd.DataFrame(main_dict, index=amounts.index)
    kpi_df = pd.DataFrame({c: _calc_kpi_for_series(amounts[c]) for c in amounts.columns})

    res_demo = LoadedReportResult(
        amounts=amounts, main=main_df, kpi=kpi_df, row_kinds=row_kinds, reconciliation=pd.DataFrame(), by_group={},
    )

    demo_accounts = [
        ("demo_1", 4, "Standarta sērijveida izstrādājumu realizācija (ES un LV)", "Ieņēmumi no pamatdarbības", "DEMO_S_SERIAL", s_serial),
        ("demo_2", 5, "Projektu un individuālo pasūtījumu realizācija", "Ieņēmumi no pamatdarbības", "DEMO_S_CUSTOM", s_custom),
        ("demo_3", 9, "Metāla, izejvielu un komplektējošo detaļu iepirkumi", "Pilnībā mainīgās izmaksas (TVC)", "DEMO_TVC_RAW", [-v for v in tvc_raw]),
        ("demo_4", 10, "Transporta iepakojums un preču piegāde klientiem", "Pilnībā mainīgās izmaksas (TVC)", "DEMO_TVC_PACK", [-v for v in tvc_pack]),
        ("demo_5", 14, "Vadības un administrācijas darba algas + VSAOI", "Personāla izmaksas (OE)", "DEMO_OE_ADM_W", [-v for v in oe_adm]),
        ("demo_6", 15, "Ražošanas ceha darbinieku algas + VSAOI", "Personāla izmaksas (OE)", "DEMO_OE_WRK_W", [-v for v in oe_wrk]),
        ("demo_7", 18, "Ražošanas telpu noma, elektrība un apkure", "Telpu un infrastruktūras izmaksas (OE)", "DEMO_OE_PREM", [-v for v in oe_prem]),
        ("demo_8", 20, "Mārketinga aktivitātes, izstādes un reklāma", "Pārdošanas izmaksas (OE)", "DEMO_OE_MKT", [-v for v in oe_mkt]),
        ("demo_9", 21, "Pārdošanas komandas un partneru komisijas", "Pārdošanas izmaksas (OE)", "DEMO_OE_SALES_C", [-v for v in oe_sal_c]),
        ("demo_10", 23, "Darbagaldu regulārā apkope un rezerves daļas", "Ražošanas uzturēšana (OE)", "DEMO_OE_EQUIP", [-v for v in oe_equip]),
        ("demo_11", 25, "Grāmatvedība, IT sistēmas, birojs un pārējie admin. izdevumi", "Administrācijas izmaksas (OE)", "DEMO_OE_OFF", [-v for v in oe_off]),
        ("demo_12", 29, "Ražošanas iekārtu nolietojums (grāmatvedības amortizācija)", "Neiekļautie posteņi (ārpus TOC)", "EXCLUDED", [-6500.0] * 12),
    ]
    acc_snap = []
    for aid, rnum, albl, apath, agrp, avals in demo_accounts:
        acc_snap.append(
            {
                "id": aid, "row": rnum, "label": albl, "display_label": albl, "path": apath,
                "group": agrp, "months": {months[i]: float(avals[i]) for i in range(12)}, "total": float(sum(avals)),
            }
        )

    return res_demo, acc_snap


def submit_pza_for_admin_review(
    profile_store: SupabaseProfileStore,
    filename: str,
    file_bytes: bytes,
    mode: str,
    user_note: str = "",
) -> tuple[bool, str]:
    if len(file_bytes) > 6 * 1024 * 1024:
        return False, "Fails ir lielāks par 6 MB. Lūdzu saglabājiet PZA bez liekām darblapām un mēģiniet vēlreiz."
    try:
        b64_str = base64.b64encode(file_bytes).decode("ascii")
        payload = json.dumps(
            {
                "filename": filename,
                "b64": b64_str,
                "mode": mode,
                "user_note": user_note.strip(),
                "submitted_at": now_riga().strftime("%d.%m.%Y %H:%M"),
                "size_kb": round(len(file_bytes) / 1024.0, 1),
            },
            ensure_ascii=False,
        )
        dummy_am = pd.DataFrame({"Pārbaude": [0.0]}, index=["S"])
        dummy_main = pd.DataFrame({"Pārbaude": [0.0], "%|Pārbaude": [0.0]}, index=["S"])
        dummy_kpi = pd.DataFrame({"Pārbaude": [0.0]}, index=["PR = T/OE"])
        dummy_res = LoadedReportResult(
            amounts=dummy_am, main=dummy_main, kpi=dummy_kpi,
            row_kinds={"S": "S"}, reconciliation=pd.DataFrame(), by_group={},
        )
        ok_s, _ = profile_store.save_report(
            report_name=f"[PZA PĀRBAUDEI] {filename}",
            file_name=f"PENDING_PZA::{filename}",
            res_obj=dummy_res,
            commentary=payload,
        )
        if not ok_s:
            return False, f"Neizdevās saglabāt failu pārbaudei: {profile_store.last_error}"
        return True, "PZA fails veiksmīgi nosūtīts struktūras pārbaudei."
    except Exception as e:
        return False, f"Kļūda faila nosūtīšanā: {e}"


# ------------------------------------------------------------------ PILNI JURIDISKIE DOKUMENTI
def render_legal_documents_tabs(compact: bool = False) -> None:
    t_terms, t_priv, t_disc = st.tabs(
        [
            "Lietošanas noteikumi",
            "Privātuma un sīkdatņu politika (VDAR)",
            "Atbildības ierobežojums un Atruna",
        ]
    )
    prov = LEGAL_PROVIDER_DETAILS
    b_cfg = get_billing_config()

    with t_terms:
        st.markdown(
            f"""
            ### THRUVIA Lietošanas noteikumi (Terms of Service)
            *Spēkā no: {prov['effective_date']}*

            #### 1. Vispārīgie noteikumi un definīcijas
            1.1. Šie Lietošanas noteikumi (turpmāk — **Noteikumi**) veido juridiski saistošu līgumu starp **{prov['company']}**, reģistrācijas Nr. **{prov['reg_no']}**, PVN Nr. **{prov['vat_no']}**, juridiskā adrese: **{prov['address']}**, e-pasts: `{prov['email']}` (turpmāk — **Pakalpojuma sniedzējs**), un juridisko personu vai tās pilnvaroto pārstāvi, kas reģistrējas un lieto tīmekļa platformu **THRUVIA** (turpmāk — **Klients** vai **Lietotājs**).  
            1.2. **Platforma (THRUVIA)** ir mākoņpakalpojuma (SaaS) programmatūra finanšu pārskatu strukturēšanai, Caurlaidības grāmatvedības (*Throughput Accounting — TOC*) aprēķiniem, OE limitu (*Ventiļu*), investīciju un noliktavas atlikumu uzskaitei un scenāriju modelēšanai.  
            1.3. **THRUVIA** ir uzņēmuma finanšu vadības, analīzes un vadības lēmumu atbalsta instruments. Platforma nav grāmatvedības uzskaites sistēma un neaizstāj normatīvajos aktos noteikto grāmatvedības uzskaiti, finanšu pārskatu sagatavošanu, auditu vai profesionālas nodokļu konsultācijas.  
            1.4. **Klienta dati** ir jebkuri finanšu faili (PZA Excel/CSV), kontu nosaukumi, budžeta limiti, noliktavas atlikumi, investīciju ieraksti, komentāri un simulācijas, ko Klients augšupielādē vai ievada Platformā.  
            1.5. Reģistrējot kontu, atzīmējot piekrišanas rūtiņu vai uzsākot Platformas lietošanu, Klients apliecina, ka ir pilnībā iepazinies ar šiem Noteikumiem, Privātuma politiku un Atbildības ierobežojumu, tiem piekrīt un ir tiesīgs pārstāvēt attiecīgo uzņēmumu.

            #### 2. Reģistrācija, konta drošība un piekļuve
            2.1. Lai lietotu Platformu, Klients izveido kontu, norādot patiesu un aktuālu informāciju (uzņēmuma nosaukumu, kontaktpersonu, darba e-pasta adresi un paroli).  
            2.2. Viens abonements ir paredzēts **vienam uzņēmumam** (ar limitu līdz **{MAX_PZA_PER_MONTH} PZA failu pievienošanas reizēm kalendārajā mēnesī**).  
            2.3. Klients ir pilnībā atbildīgs par savas paroles un pieslēgšanās datu konfidencialitāti, kā arī par visām darbībām, kas veiktas tā kontā. Par jebkādām aizdomām par nesankcionētu piekļuvi Klients nekavējoties paziņo Pakalpojuma sniedzējam uz `{prov['email']}`.  
            2.4. Pakalpojuma sniedzējs ir tiesīgs liegt vai apturēt piekļuvi kontam, ja tiek konstatēts būtisks šo Noteikumu pārkāpums, apmaksas kavējums vai ļaunprātīga Platformas resursu izmantošana.

            #### 3. Pakalpojuma apjoms, Demo režīms un pirmreizējā PZA uzstādīšana
            3.1. Pēc reģistrācijas Klientam tiek nodrošināta iespēja {b_cfg['trial_days']} dienas bez maksas iepazīties ar interaktīvo **Demo vidi**, kā arī iesniegt sava uzņēmuma pirmo PZA failu struktūras pārbaudei.  
            3.2. Pirmreizējā uzstādīšana un piekļuves atvēršana notiek šādā secībā:  
            * Klients iesniedz sava uzņēmuma PZA failu;  
            * THRUVIA speciālists pārbauda datu struktūru, atdala starpsummas/nolietojumu un apstiprina sākotnējo klasifikāciju atbilstoši TOC metodoloģijai;  
            * Tikai pēc struktūras apstiprināšanas Klientam tiek atvērts apmaksas solis (pirmreizējā uzstādīšanas maksa un mēneša abonements), un pēc apmaksas apstiprināšanas Klients iegūst pilnu piekļuvi savam PZA un visai Platformai;  
            * Turpmākajos mēnešos Klients pats pievieno jaunos PZA failus (līdz {MAX_PZA_PER_MONTH} failiem mēnesī), un sistēma izmanto pārbaudīto struktūru.  
            3.3. Jebkurā gadījumā Klients atbild par savu sākotnējo finanšu datu pareizību un pilnīgumu.

            #### 4. Izmēģinājuma periods, uzstādīšanas maksa, abonements un norēķini
            4.1. Jauniem Klientiem ir pieejams **{b_cfg['trial_days']} (piecu) dienu bezmaksas Demo izmēģinājums** (tikai ar Demo datiem).  
            4.2. Darbs ar Klienta uzņēmuma datiem ietver **vienreizēju pirmreizējās uzstādīšanas maksu ({b_cfg['setup_fee_eur']} EUR)** un **ikmēneša abonementa maksu ({b_cfg['monthly_price_eur']} EUR/mēnesī)**; PVN piemērojams atbilstoši spēkā esošajiem nodokļu normatīvajiem aktiem.  
            4.3. Norēķinus ar maksājumu kartēm un automātisko rēķinu sagatavošanu nodrošina sertificēts maksājumu pakalpojumu sniedzējs **Stripe**. Abonements tiek automātiski pagarināts katru mēnesi līdz brīdim, kad Klients to atceļ.  
            4.4. Pakalpojuma sniedzējs ir tiesīgs mainīt abonementa maksu, par to rakstiski informējot Klientu vismaz **30 (trīsdesmit) dienas iepriekš**.

            #### 5. Abonementa atcelšana un atmaksas politika
            5.1. Klients var jebkurā brīdī atcelt abonementu sadaļā **Profils → Uzstādījumi un Abonements** vai rakstot uz `{prov['email']}` vismaz 24 stundas pirms nākamā norēķinu cikla sākuma.  
            5.2. Atcelšanas gadījumā Klients saglabā pilnu piekļuvi Platformai līdz jau apmaksātā perioda beigām, un nākamais maksājums netiek ieturēts.  
            5.3. Par jau veiktu pirmreizējo uzstādīšanu un uzsāktu apmaksātu norēķinu mēnesi maksa netiek atmaksāta, izņemot gadījumus, kad pakalpojums nav bijis pieejams Pakalpojuma sniedzēja vainas dēļ ilgāk par 72 stundām pēc kārtas.

            #### 6. Klienta pienākumi un pieņemama lietošana
            6.1. Klients apņemas izmantot Platformu tikai likumīgiem sava uzņēmuma iekšējās finanšu vadības mērķiem.  
            6.2. Klientam ir aizliegts: (a) kopēt, dekompilēt, pārveidot vai mēģināt iegūt Platformas pirmkodu; (b) nodot savu kontu trešajām personām vai apkalpot citus uzņēmumus zem viena abonementa bez rakstiskas atļaujas; (c) augšupielādēt failus, kas satur ļaunprogrammatūru; (d) mēģināt apiet sistēmas drošības mehānismus.

            #### 7. Intelektuālais īpašums un Klienta datu piederība
            7.1. Visas autortiesības, preču zīmes (tostarp nosaukums **THRUVIA**), programmatūras kods, dizains, metodoloģiskās veidnes un algoritmi ir Pakalpojuma sniedzēja ekskluzīvs intelektuālais īpašums. Tas neattiecas uz vispārzināmām TOC un *Throughput Accounting* metodoloģijām, kā arī licencēto trešo pušu programmatūru un MI modeļiem. Klientam tiek piešķirta ierobežota, neekskluzīva, nenododama licence Platformas lietošanai abonementa darbības laikā.  
            7.2. **Visi Klienta dati paliek Klienta ekskluzīvā īpašumā.** Klients piešķir Pakalpojuma sniedzējam ierobežotu tehnisku atļauju apstrādāt Klienta datus tikai tādā apjomā, kāds nepieciešams Platformas darbības, pirmreizējās PZA pārbaudes, datu glabāšanas un MI analīzes nodrošināšanai.

            #### 8. Mākslīgā intelekta (MI) funkciju izmantošana
            8.1. Sistēma ir balstīta uz algoritmiskiem aprēķiniem, bet Platformā ir integrētas MI funkcijas (kontu klasifikācija, teksta/balss scenāriju apstrāde, Asistents un Virtuālā eksperta komentāri).  
            8.2. MI sniegtie skaidrojumi un ieteikumi tiek ģenerēti automatizēti, balstoties uz Klienta ievadītajiem datiem, un var saturēt kļūdas vai nepilnības. Klients pats ir atbildīgs par visu MI ģenerēto klasifikāciju un secinājumu pārbaudi.

            #### 9. Pakalpojuma pieejamība, uzturēšana un izmaiņas
            9.1. Pakalpojuma sniedzējs pieliek saprātīgas pūles, lai nodrošinātu nepārtrauktu Platformas darbību (mērķis ≥ 99% laika), izņemot plānotos tehniskās uzturēšanas darbus un trešo pušu infrastruktūras traucējumus.  
            9.2. Pakalpojuma sniedzējs ir tiesīgs regulāri atjaunināt un uzlabot Platformas funkcionalitāti.

            #### 10. Atbildības ierobežojums
            10.1. Pakalpojuma sniedzējs pieliek saprātīgas pūles, lai nodrošinātu Platformas darbību atbilstoši deklarētajai funkcionalitātei un metodoloģijai, taču negarantē tās nepārtrauktu darbību bez kļūdām vai pilnīgu atbilstību visām Klienta individuālajām vajadzībām.  
            10.2. Klients ir atbildīgs par Platformā ievadīto un augšupielādēto datu pareizību un pilnīgumu, datu klasifikācijas galīgo apstiprināšanu, iegūto rezultātu izvērtēšanu un uz to pamata pieņemtajiem vadības, finanšu, investīciju un citiem biznesa lēmumiem. Pakalpojuma sniedzējs neatbild par šo lēmumu sekām.  
            10.3. Ciktāl to pieļauj piemērojamie normatīvie akti, Pakalpojuma sniedzējs neatbild par netiešiem zaudējumiem, negūtu peļņu, zaudētām biznesa iespējām, saimnieciskās darbības pārtraukumiem vai datu zudumu, ko izraisījusi Klienta rīcība.  
            10.4. Pakalpojuma sniedzēja kopējā finansiālā atbildība pret Klientu par visiem prasījumiem, kas izriet no Platformas lietošanas, nepārsniedz Klienta faktiski samaksāto abonementa maksu par pēdējiem trim mēnešiem pirms prasījuma pamatā esošā notikuma, bet ne mazāk kā viena mēneša abonementa maksu bez PVN. Bezmaksas izmēģinājuma periodā limits ir viena mēneša abonementa maksa bez PVN.  
            10.5. Šajā sadaļā noteiktie atbildības ierobežojumi nav piemērojami zaudējumiem, kas radušies Pakalpojuma sniedzēja ļauna nolūka vai rupjas neuzmanības rezultātā, kā arī citos gadījumos, kad to nepieļauj piemērojamie normatīvie akti.

            #### 11. Konfidencialitāte, piemērojamie tiesību akti un strīdu risināšana
            11.1. Abas puses apņemas nodrošināt otras puses konfidenciālās informācijas aizsardzību un neizpaust to trešajām personām bez rakstiskas piekrišanas, izņemot šajos Noteikumos vai normatīvajos aktos paredzētos gadījumus.  
            11.2. Pakalpojuma sniedzējs ir tiesīgs izmantot ārējos pakalpojumu sniedzējus (mākoņpakalpojumi, MI, datu glabāšana, maksājumu apstrāde), nodrošinot atbilstošas drošības un konfidencialitātes prasības.  
            11.3. Klienta konfidenciālā informācija un finanšu dati netiek pārdoti, nodoti trešajām personām komerciālai izmantošanai vai izmantoti mākslīgā intelekta modeļu apmācībai bez Klienta iepriekšējas rakstiskas piekrišanas.  
            11.4. Konfidencialitātes saistības saglabājas spēkā arī pēc abonementa vai līgumisko attiecību izbeigšanas.  
            11.5. Šiem Noteikumiem piemērojami **Latvijas Republikas normatīvie akti**. Visi strīdi risināmi pārrunu ceļā vai Latvijas Republikas tiesā pēc Pakalpojuma sniedzēja juridiskās adreses.

            #### 12. Noteikumu grozījumi
            12.1. Pakalpojuma sniedzējs ir tiesīgs aktualizēt šos Noteikumus, publicējot jauno redakciju Platformā.  
            12.2. Par būtiskiem grozījumiem Klients tiek informēts vismaz **30 dienas** iepriekš pa e-pastu; nepiekrišanas gadījumā Klients var pārtraukt līgumu bez papildu maksas.  
            12.3. Drošības vai normatīvo aktu prasību dēļ Pakalpojuma sniedzējs var noteikt īsāku grozījumu spēkā stāšanās termiņu, nekavējoties informējot Klientu.

            #### 13. Klienta finanšu datu aizsardzība un apstrādes garantijas
            13.1. **Aizliegums izmantot MI modeļu apmācībai:** Klienta identificējamie finanšu dati, PZA faili un scenāriji netiek izmantoti MI modeļu apmācībai.  
            13.2. **Ārējie apakšapstrādātāji:** *Supabase* (datubāze), *Anthropic Claude API* (MI analīze bez apmācības), *Stripe* (maksājumi), mākoņhostings un e-pasta piegāde.  
            13.3. **Darbinieku piekļuve:** tikai Klienta pieprasītajai PZA struktūras pārbaudei, tehniskajam atbalstam vai normatīvo aktu izpildei.  
            13.4. **Glabāšana, eksports un dzēšana:** pēc abonementa beigām dati tiek glabāti ne ilgāk kā 6 mēnešus; Klients jebkurā brīdī var eksportēt PDF pārskatus vai pieprasīt datu pilnīgu dzēšanu (`{prov['email']}`, izpilde 14 dienās).  
            13.5. **Anonimizēta pilnveide:** Pakalpojuma sniedzējs drīkst izmantot tikai pilnībā anonimizētus, no Klienta un summām nodalītus vispārīgos kontu nosaukumu paraugus klasifikācijas precizitātes uzlabošanai.
            """
        )

    with t_priv:
        st.markdown(
            f"""
            ### Privātuma un sīkdatņu politika (VDAR / GDPR)
            *Spēkā no: {prov['effective_date']}*

            Šī Privātuma politika izskaidro, kā **{prov['company']}** apstrādā personas un uzņēmuma datus saskaņā ar Regulu (ES) 2016/679 (**VDAR / GDPR**) un Latvijas Republikas Fizisko personu datu apstrādes likumu.

            * **Datu pārzinis:** {prov['company']}, reģ. Nr. {prov['reg_no']}, {prov['address']}, e-pasts: `{prov['email']}`.
            * **Apstrādātie dati:** konta un kontaktpersonas dati, Klienta PZA un vadības dati, norēķinu statuss (karšu datus apstrādā tikai **Stripe**), izmaiņu vēsture un klientu atbalsta pieteikumi.
            * **Drošība un apakšapstrādātāji:** TLS/HTTPS šifrēšana, jauktas paroles, izolēti profili (*Supabase*, *Stripe*, *Anthropic Claude API* bez datu izmantošanas apmācībai).
            * **Tiesības:** piekļuve, labošana, dzēšana 14 dienu laikā, pārnesamība un tiesības vērsties **Datu valsts inspekcijā** (`pasts@dvi.gov.lv`).
            * **Sīkdatnes:** tikai tehniski nepieciešamās sesijas sīkdatnes; reklāmas izsekošanas sīkdatnes netiek izmantotas.
            """
        )

    with t_disc:
        st.markdown(
            f"""
            ### Atbildības ierobežojums un Finanšu padomu atruna (Disclaimer)
            *Spēkā no: {prov['effective_date']}*

            1. **Tikai informatīvs un lēmumu modelēšanas nolūks:** Sistēma **THRUVIA**, tabulas, produktivitātes koeficienti, Ventiļu statusi, grafiki, simulācijas un Virtuālā eksperta komentāri ir paredzēti **vienīgi iekšējai informatīvai analīzei un vadības lēmumu modelēšanai**.
            2. **Nav licencēta finanšu, nodokļu vai grāmatvedības konsultācija:** Ne **THRUVIA**, ne **{prov['company']}** nesniedz licencētas finanšu, investīciju, nodokļu vai zvērinātu revidentu konsultācijas un neaizstāj oficiālo grāmatvedību.
            3. **Klienta atbildība:** Klients pilnībā atbild par datu pareizību, izmaiņām `S`, `TVC` vai `OE` grupās un pieņemtajiem biznesa lēmumiem.
            4. **Scenāriju simulācijas un MI ierobežojumi:** Modelētie rezultāti ir teorētiskas projekcijas; MI ieteikumi vienmēr ir jāpārbauda vadībai.
            """
        )


def render_app_footer_disclaimer() -> None:
    st.markdown(
        f'<div style="margin-top:32px; padding-top:10px; border-top:1px solid rgba(148,163,184,0.22); '
        f'font-size:11px; opacity:0.68; text-align:center; line-height:1.45;">'
        f'{LEGAL_DISCLAIMER_SHORT} &nbsp;|&nbsp; © {datetime.now().year} THRUVIA ({LEGAL_PROVIDER_DETAILS["company"]})'
        f'</div>',
        unsafe_allow_html=True,
    )


def fmt_num(x) -> str:
    return "" if pd.isna(x) else f"{x:,.0f}".replace(",", " ")


def fmt_pct_int(x) -> str:
    return "" if pd.isna(x) else f"{x * 100:.0f}%"


def _safe_line_stats(vals) -> tuple[float, float]:
    if vals is None:
        return 0.0, 0.0
    try:
        if isinstance(vals, dict):
            nums = [float(v) for v in vals.values() if v is not None and not pd.isna(v)]
        elif hasattr(vals, "values") and not isinstance(vals, (list, tuple, np.ndarray)):
            arr = np.asarray(vals.values, dtype=float)
            nums = [float(x) for x in arr if not np.isnan(x)]
        else:
            arr = np.asarray(vals, dtype=float).flatten()
            nums = [float(x) for x in arr if not np.isnan(x)]
        if not nums:
            return 0.0, 0.0
        return float(nums[0]), float(sum(nums))
    except Exception:
        return 0.0, 0.0


MONTH_NAMES_LV = {
    1: "Janvāris", 2: "Februāris", 3: "Marts", 4: "Aprīlis",
    5: "Maijs", 6: "Jūnijs", 7: "Jūlijs", 8: "Augusts",
    9: "Septembris", 10: "Oktobris", 11: "Novembris", 12: "Decembris",
}

LV_MONTH_PARSE = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "mai": 5, "may": 5,
    "jūn": 6, "jun": 6, "jūl": 7, "jul": 7, "aug": 8, "sep": 9,
    "okt": 10, "oct": 10, "nov": 11, "dec": 12,
}


def parse_period_month_year(col_name: str) -> tuple[int | None, int | None]:
    s = str(col_name or "").strip().lower()
    if "ytd" in s or "avg" in s or "kopā" in s or "izmaiņa" in s or "total" in s:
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
    drop_rows = [
        r for r in res.amounts.index
        if res.row_kinds.get(r) in ("EXCL", "EXCLUDED", "INV", "INV_CHILD")
        or r in (EXCLUDED_LABEL, INVESTMENT_LABEL)
        or str(r).lower().startswith("izslēgt")
        or str(r).lower().startswith("neiekļaut")
        or str(r).lower().startswith("investīcijas (i")
    ]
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

    idx_list = list(res.amounts.index)
    rk = res.row_kinds

    s_ch = [r for r in idx_list if rk.get(r) == "S_CHILD"]
    tvc_ch = [r for r in idx_list if rk.get(r) == "TVC_CHILD"]
    oe_ch = [r for r in idx_list if rk.get(r) == "OE_CHILD"]

    def _sort_sub(curr: list[str], pref: list[str], pin_wages_top: bool = False) -> list[str]:
        if pin_wages_top:
            wages = [x for x in curr if is_wage_row_label(x)]
            non_wages = [x for x in curr if x not in wages]
            wages.sort(key=lambda w: 0 if "admin" in w.lower() else 1)
            if pref:
                ordered_nw = [x for x in pref if x in non_wages]
                rest_nw = [x for x in non_wages if x not in ordered_nw]
                return wages + ordered_nw + rest_nw
            return wages + non_wages
        else:
            if not pref:
                return curr
            ordered = [x for x in pref if x in curr]
            rest = [x for x in curr if x not in ordered]
            return ordered + rest

    s_ch = _sort_sub(s_ch, custom_ord.get("S", []), pin_wages_top=False)
    tvc_ch = _sort_sub(tvc_ch, custom_ord.get("TVC", []), pin_wages_top=False)
    oe_ch = _sort_sub(oe_ch, custom_ord.get("OE", []), pin_wages_top=True)

    new_idx = ["S"] + s_ch + ["TVC"] + tvc_ch + ["T", "OE"] + oe_ch + ["NP"]
    new_idx = [r for r in new_idx if r in res.amounts.index]
    res.amounts = res.amounts.loc[new_idx]
    res.main = res.main.loc[new_idx]
    return res


def reorder_table_subgroups(
    res,
    main_code: str = "OE",
    mode: str = "desc",
    explicit_order: list[str] | None = None,
    keep_other_last: bool = True,
) -> list[str]:
    if res is None or res.amounts is None:
        return []
    mc = main_code.upper()
    if mc not in ("S", "TVC", "OE"):
        mc = "OE"

    kind_tag = f"{mc}_CHILD"
    children = [r for r in res.amounts.index if res.row_kinds.get(r) == kind_tag]
    if not children:
        return []

    wages = [c for c in children if mc == "OE" and is_wage_row_label(c)]
    wages.sort(key=lambda w: 0 if "admin" in w.lower() else 1)
    rem_children = [c for c in children if c not in wages]

    month_cols = [c for c in res.amounts.columns if not ("YTD" in str(c).upper() or "AVG" in str(c).upper() or "KOPĀ" in str(c).upper())]
    if not month_cols:
        month_cols = list(res.amounts.columns)

    if mode == "custom" and explicit_order:
        matched = []
        for req in explicit_order:
            req_l = req.strip().lower()
            for ch in rem_children:
                if ch not in matched and (ch.lower() == req_l or req_l in ch.lower() or ch.lower() in req_l):
                    matched.append(ch)
        rest = [c for c in rem_children if c not in matched]
        sorted_ch = wages + matched + rest
    else:
        totals_map = {ch: float(res.amounts.loc[ch, month_cols].sum()) for ch in rem_children}
        rev = mode != "asc"
        if keep_other_last:
            regular = [c for c in rem_children if not (c.lower().startswith("citi ") or c.lower().startswith("pārēj"))]
            others = [c for c in rem_children if c not in regular]
            regular.sort(key=lambda x: totals_map.get(x, 0.0), reverse=rev)
            others.sort(key=lambda x: totals_map.get(x, 0.0), reverse=rev)
            sorted_ch = wages + regular + others
        else:
            sorted_ch = wages + sorted(rem_children, key=lambda x: totals_map.get(x, 0.0), reverse=rev)

    st.session_state.setdefault("custom_row_order", {})[mc] = sorted_ch
    apply_custom_row_order_to_result(res)
    st.session_state["has_unsaved_changes"] = True
    return sorted_ch


def save_report_as_new_or_update(
    profile_store: SupabaseProfileStore,
    res_to_save,
    new_report_name: str,
    acc_details: list[dict] | None = None,
) -> tuple[bool, int | None]:
    if st.session_state.get("is_demo_mode", False):
        return False, None
    rep_meta = st.session_state.get("loaded_report_meta") or {}
    packed_c = pack_commentary_with_account_details(
        st.session_state.get("commentary", ""),
        acc_details if acc_details is not None else st.session_state.get("loaded_account_details"),
    )
    ok_r, rep_id = profile_store.save_report(
        report_name=new_report_name.strip() or rep_meta.get("report_name", "Atskaite"),
        file_name=rep_meta.get("file_name", "PZA.xlsx"),
        res_obj=res_to_save,
        commentary=packed_c,
    )
    if ok_r and rep_id:
        st.session_state["current_report_id"] = rep_id
        st.session_state["loaded_report_meta"] = {
            "id": rep_id,
            "report_name": new_report_name.strip(),
            "file_name": rep_meta.get("file_name", "PZA.xlsx"),
        }
        st.session_state["has_unsaved_changes"] = False
    return ok_r, rep_id


def rename_subgroup_everywhere(old_name: str, new_name: str, profile_store: SupabaseProfileStore) -> tuple[bool, str]:
    old_clean = str(old_name or "").strip()
    new_clean = str(new_name or "").strip()
    if not old_clean or not new_clean:
        return False, "Norādiet gan veco, gan jauno apakšgrupas nosaukumu."

    target_key = LABEL_TO_KEY.get(old_clean)
    if not target_key:
        for k, lbl in SUBGROUP_LABELS.items():
            if lbl.lower() == old_clean.lower():
                target_key = k
                old_clean = lbl
                break
    if not target_key:
        for k, lbl in SUBGROUP_LABELS.items():
            if old_clean.lower() in lbl.lower() or lbl.lower() in old_clean.lower():
                target_key = k
                old_clean = lbl
                break

    res = st.session_state.get("result")
    if not target_key and res is not None:
        for r_idx in res.amounts.index:
            if r_idx.lower() == old_clean.lower() or old_clean.lower() in r_idx.lower():
                old_clean = r_idx
                target_key = LABEL_TO_KEY.get(r_idx)
                break

    if target_key:
        mc = get_main_code(target_key)
        register_custom_subgroup(target_key, new_clean, mc)
        st.session_state.setdefault("custom_subgroups", {})[target_key] = (new_clean, mc)

    if res is not None and old_clean in res.amounts.index:
        res.amounts = res.amounts.rename(index={old_clean: new_clean})
        res.main = res.main.rename(index={old_clean: new_clean})
        if old_clean in res.row_kinds:
            kind_val = res.row_kinds.pop(old_clean)
            res.row_kinds[new_clean] = kind_val

    for mc_k, ord_list in st.session_state.get("custom_row_order", {}).items():
        st.session_state["custom_row_order"][mc_k] = [new_clean if x == old_clean else x for x in ord_list]

    ws_cfg = st.session_state.get("ws_cfg")
    if isinstance(ws_cfg, dict) and old_clean in ws_cfg.get("valves", {}):
        ws_cfg["valves"][new_clean] = ws_cfg["valves"].pop(old_clean)

    append_audit_event(profile_store, "Kontu struktūra", "Apakšgrupas pārdēvēšana", old_clean, new_clean)
    st.session_state["has_unsaved_changes"] = True
    return True, f"Apakšgrupa **'{old_clean}'** pārdēvēta par **'{new_clean}'**."


def merge_subgroups_everywhere(source_sub_label: str, target_sub_label: str, profile_store: SupabaseProfileStore) -> tuple[bool, str]:
    src_lbl = str(source_sub_label or "").strip()
    tgt_lbl = str(target_sub_label or "").strip()
    if not src_lbl or not tgt_lbl or src_lbl.lower() == tgt_lbl.lower():
        return False, "Izvēlieties divas dažādas apakšgrupas, ko apvienot."

    src_key = LABEL_TO_KEY.get(src_lbl)
    tgt_key = LABEL_TO_KEY.get(tgt_lbl)
    if not src_key:
        for k, v in SUBGROUP_LABELS.items():
            if src_lbl.lower() in v.lower():
                src_key, src_lbl = k, v
                break
    if not tgt_key:
        for k, v in SUBGROUP_LABELS.items():
            if tgt_lbl.lower() in v.lower():
                tgt_key, tgt_lbl = k, v
                break

    if not tgt_key:
        return False, f"Mērķa apakšgrupa '{tgt_lbl}' netika atrasta."

    S_loc = st.session_state
    moved_cnt = 0

    if "cls_df" in S_loc and S_loc.cls_df is not None and not S_loc.cls_df.empty and src_key:
        mask = S_loc.cls_df["Grupa"] == src_key
        moved_cnt = int(mask.sum())
        S_loc.cls_df.loc[mask, "Grupa"] = tgt_key
        S_loc.cls_df.loc[mask, "Ieņēmums"] = tgt_key.startswith("S_")
        S_loc.cls_df = sort_cls_df(S_loc.cls_df)
        if "analysis" in S_loc and S_loc.analysis is not None:
            an = S_loc.analysis
            stc = S_loc.structure
            mapping_upd = {
                r_u["id"]: {
                    "group": normalize_group_key(r_u["Grupa"]),
                    "is_income": bool(str(r_u["Grupa"]).startswith("S_")),
                }
                for _, r_u in S_loc.cls_df.iterrows()
            }
            pos = next((l.pos for l in an.ex.lines if l.row == stc.result_row), None)
            reported = an.ex.lines[pos].vals if pos is not None else None
            S_loc.result = compute_toc_with_dynamic_subgroups(an.leaves, mapping_upd, an.ex.period_cols, reported)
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

    elif S_loc.get("result") is not None:
        res = S_loc.result
        if src_lbl in res.amounts.index and tgt_lbl in res.amounts.index:
            res.amounts.loc[tgt_lbl] = res.amounts.loc[tgt_lbl] + res.amounts.loc[src_lbl]
            res.amounts = res.amounts.drop(index=[src_lbl])
            res.row_kinds.pop(src_lbl, None)
            new_main_d = {}
            for c in res.amounts.columns:
                new_main_d[c] = res.amounts[c]
                sv = res.amounts.loc["S", c]
                new_main_d[f"%|{c}"] = np.where(sv != 0, res.amounts[c] / sv, np.nan)
            res.main = pd.DataFrame(new_main_d, index=res.amounts.index)

    if src_key and not S_loc.get("is_demo_mode", False):
        saved_m = profile_store.list_saved_mappings()
        db_upd = [
            {"id": int(m["id"]), "toc_group": tgt_key}
            for m in saved_m
            if normalize_group_key(m.get("toc_group", "")) == src_key
        ]
        if db_upd:
            profile_store.update_saved_mappings_direct(db_upd)
            if moved_cnt == 0:
                moved_cnt = len(db_upd)

    append_audit_event(profile_store, "Kontu struktūra", "Apakšgrupu apvienošana", src_lbl, tgt_lbl, f"{fmt_acc_count_lv(moved_cnt)}")
    S_loc["has_unsaved_changes"] = True
    return True, f"Apakšgrupa **'{src_lbl}'** ({fmt_acc_count_lv(moved_cnt)}) ir pievienota pie **'{tgt_lbl}'**."


def move_specific_accounts_to_subgroup(
    account_names_or_ids: list[str],
    target_sub_label: str,
    main_code: str,
    profile_store: SupabaseProfileStore,
) -> tuple[bool, str]:
    clean_target = str(target_sub_label or "").strip()
    if not clean_target:
        return False, "Norādiet mērķa apakšgrupas nosaukumu."
    mc = str(main_code or "OE").upper()
    if mc not in ("S", "TVC", "OE", "INV", "EXCL"):
        mc = "OE"

    if clean_target in LABEL_TO_KEY:
        target_g_key = LABEL_TO_KEY[clean_target]
    else:
        target_g_key = f"{mc}_CUSTOM_{hashlib.md5(clean_target.encode()).hexdigest()[:6].upper()}"
        st.session_state.setdefault("custom_subgroups", {})[target_g_key] = (clean_target, mc)
        register_custom_subgroup(target_g_key, clean_target, mc)

    if not account_names_or_ids:
        append_audit_event(profile_store, "Kontu struktūra", "Jauna apakšgrupa", "—", f"[{mc}] {clean_target}")
        return True, f"Izveidota jauna apakšgrupa **'{clean_target}'**."

    S_loc = st.session_state
    targets_low = {str(x).strip().lower() for x in account_names_or_ids if str(x).strip()}
    moved_cnt = 0

    if "cls_df" in S_loc and S_loc.cls_df is not None and not S_loc.cls_df.empty:
        mask = (
            S_loc.cls_df["id"].astype(str).str.lower().isin(targets_low)
            | S_loc.cls_df["Konts"].astype(str).str.lower().isin(targets_low)
            | S_loc.cls_df["Displeja_konts"].astype(str).str.lower().isin(targets_low)
        )
        if mask.any():
            if S_loc.get("is_admin", False):
                for _, mr in S_loc.cls_df[mask].iterrows():
                    record_admin_learning_rule(
                        profile_store, "classification", mr["Konts"], mr.get("Sadaļa", ""), mr["Grupa"], target_g_key
                    )
            S_loc.cls_df.loc[mask, "Grupa"] = target_g_key
            S_loc.cls_df.loc[mask, "Ieņēmums"] = target_g_key.startswith("S_")
            moved_cnt += int(mask.sum())
        S_loc.cls_df = sort_cls_df(S_loc.cls_df)
        if "analysis" in S_loc and S_loc.analysis is not None:
            an = S_loc.analysis
            stc = S_loc.structure
            mapping_upd = {
                r_u["id"]: {
                    "group": normalize_group_key(r_u["Grupa"]),
                    "is_income": bool(str(r_u["Grupa"]).startswith("S_")),
                }
                for _, r_u in S_loc.cls_df.iterrows()
            }
            pos = next((l.pos for l in an.ex.lines if l.row == stc.result_row), None)
            reported = an.ex.lines[pos].vals if pos is not None else None
            S_loc.result = compute_toc_with_dynamic_subgroups(an.leaves, mapping_upd, an.ex.period_cols, reported)
            S_loc.loaded_account_details = build_account_details_snapshot(an.leaves, S_loc.cls_df, an.ex.period_cols)
            if not S_loc.get("is_demo_mode", False):
                profile_store.save(an.leaves, mapping_upd)

    elif S_loc.get("loaded_account_details"):
        snap_list = S_loc.get("loaded_account_details") or []
        for it in snap_list:
            if (
                str(it.get("id", "")).strip().lower() in targets_low
                or str(it.get("label", "")).strip().lower() in targets_low
                or str(it.get("display_label", "")).strip().lower() in targets_low
            ):
                if S_loc.get("is_admin", False):
                    record_admin_learning_rule(
                        profile_store, "classification", it.get("label", ""), it.get("path", ""), it.get("group", ""), target_g_key
                    )
                it["group"] = target_g_key
                moved_cnt += 1
        S_loc.loaded_account_details = snap_list
        if S_loc.get("result") is not None:
            S_loc.result = rebuild_report_from_account_snapshot(S_loc.result, snap_list)

    if not S_loc.get("is_demo_mode", False):
        saved_m = profile_store.list_saved_mappings()
        db_updates = []
        for m_row in saved_m:
            if (
                str(m_row.get("account_label", "")).strip().lower() in targets_low
                or str(m_row.get("id", "")).strip().lower() in targets_low
            ):
                db_updates.append({"id": int(m_row["id"]), "toc_group": target_g_key})
        if db_updates:
            profile_store.update_saved_mappings_direct(db_updates)
            if moved_cnt == 0:
                moved_cnt = len(db_updates)

    acc_preview = ", ".join(account_names_or_ids[:3]) + (" u.c." if len(account_names_or_ids) > 3 else "")
    append_audit_event(profile_store, "Kontu struktūra", f"Kontu pārvietošana ({acc_preview})", "Iepriekšējā grupa", clean_target)
    S_loc["has_unsaved_changes"] = True
    return True, f"Pārvietoti **{fmt_acc_count_lv(moved_cnt)}** uz apakšgrupu **'{clean_target}'**."


def compute_toc_with_dynamic_subgroups(leaves, mapping: dict[str, dict], period_cols: list[dict], reported=None):
    engine_mapping = {}
    for k_m, v_m in mapping.items():
        gk = normalize_group_key(v_m.get("group", "OE_OTHER"))
        if get_main_code(gk) == "INV":
            engine_mapping[k_m] = {"group": "EXCLUDED", "is_income": False}
        else:
            engine_mapping[k_m] = {"group": gk, "is_income": bool(v_m.get("is_income", False))}

    res = compute_toc(leaves, engine_mapping, period_cols, reported)
    res = strip_excluded_rows(res)

    month_labels = [p["label"] for p in period_cols if p.get("kind") == "month"]
    all_cols = list(res.amounts.columns)

    used_groups = {
        m["group"]
        for m in mapping.values()
        if m.get("group") and get_main_code(m["group"]) not in ("EXCL", "INV")
    }
    missing_groups = [g for g in used_groups if GROUPS.get(g, ("", ""))[0] not in res.amounts.index]

    if not missing_groups:
        return apply_custom_row_order_to_result(res)

    amounts = res.amounts.copy()
    row_kinds = dict(res.row_kinds)

    for g_key in missing_groups:
        lbl, m_code = GROUPS.get(g_key, (g_key, "OE"))
        if m_code in ("EXCL", "INV"):
            continue
        kind_tag = f"{m_code}_CHILD"
        g_leaves = [lf for lf in leaves if mapping.get(lf.id, {}).get("group") == g_key]
        if not g_leaves:
            continue

        row_series = pd.Series(0.0, index=all_cols)
        for j, p in enumerate(period_cols):
            p_lbl = p["label"]
            if p_lbl in row_series.index:
                tot_j = 0.0
                for lf in g_leaves:
                    v = float(lf.vals[j]) if j < len(lf.vals) else 0.0
                    tot_j += v if m_code == "S" else abs(v)
                row_series[p_lbl] = tot_j

        for c in all_cols:
            if "YTD" in c.upper() and "AVG" not in c.upper() and month_labels:
                row_series[c] = row_series[month_labels].sum()
            elif "AVG" in c.upper() and month_labels:
                row_series[c] = row_series[month_labels].mean()

        amounts.loc[lbl] = row_series
        row_kinds[lbl] = kind_tag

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

    ordered_idx = ["S"] + s_ch + ["TVC"] + tvc_ch + ["T", "OE"] + oe_ch + ["NP"]
    ordered_idx = [r for r in ordered_idx if r in amounts.index]
    amounts = amounts.loc[ordered_idx]

    main_dict = {}
    for c in amounts.columns:
        main_dict[c] = amounts[c]
        s_val = amounts.loc["S", c]
        main_dict[f"%|{c}"] = np.where(s_val != 0, amounts[c] / s_val, np.nan)
    res.amounts = amounts
    res.main = pd.DataFrame(main_dict, index=amounts.index)
    res.row_kinds = row_kinds
    return apply_custom_row_order_to_result(strip_excluded_rows(res))


def _calc_kpi_for_series(col_s: pd.Series) -> dict[str, float]:
    S_ = col_s.get("S", 0.0)
    T_ = col_s.get("T", 0.0)
    OE_ = col_s.get("OE", 0.0)
    aw = col_s.get(GROUPS["OE_ADMIN_WAGES"][0], 0.0)
    if not aw:
        aw = col_s.get(DEMO_SUBGROUPS["DEMO_OE_ADM_W"][0], 0.0)
    ww = col_s.get(GROUPS["OE_WORKER_WAGES"][0], 0.0)
    if not ww:
        ww = col_s.get(DEMO_SUBGROUPS["DEMO_OE_WRK_W"][0], 0.0)
    div = lambda a, b: a / b if b else np.nan
    return {
        "PR = T/OE": div(T_, OE_),
        "T% = T/S": div(T_, S_),
        "Eiro Sales / Eiro algas kopā": div(S_, aw + ww),
        "Eiro Sales / Eiro administrācijas algas": div(S_, aw),
        "Eiro Sales / Eiro strādnieku algas": div(S_, ww),
    }


def filter_result_by_months(
    res,
    selected_months: list[str],
    all_months: list[str],
    summary_source_months: list[str] | None = None,
    summary_label_prefix: str | None = None,
):
    if not selected_months:
        return res

    sub_amounts = res.amounts[selected_months].copy().astype(float)
    sum_months = summary_source_months if summary_source_months else selected_months
    sum_df = res.amounts[sum_months].copy().astype(float)

    if summary_label_prefix is not None:
        yr_prefix = f"{summary_label_prefix} " if summary_label_prefix else ""
    else:
        years_found = []
        for m_col in sum_months:
            _, yr = parse_period_month_year(m_col)
            if yr and yr not in years_found:
                years_found.append(yr)
        yr_prefix = f"{years_found[-1]} " if len(years_found) == 1 else "Perioda "

    ytd_col = f"{yr_prefix}KOPĀ".strip()
    avg_col = f"{yr_prefix}AVG".strip()

    sub_amounts[ytd_col] = sum_df.sum(axis=1)
    sub_amounts[avg_col] = sum_df.mean(axis=1)

    sub_main_dict = {}
    for c in sub_amounts.columns:
        sub_main_dict[c] = sub_amounts[c]
        s_val = sub_amounts.loc["S", c] if "S" in sub_amounts.index else 0.0
        sub_main_dict[f"%|{c}"] = np.where(s_val != 0, sub_amounts[c] / s_val, np.nan)
    sub_main = pd.DataFrame(sub_main_dict, index=sub_amounts.index)

    kpi_cols_dict = {c: _calc_kpi_for_series(sub_amounts[c]) for c in sub_amounts.columns}
    sub_kpi = pd.DataFrame(kpi_cols_dict)

    return LoadedReportResult(
        amounts=sub_amounts,
        main=sub_main,
        kpi=sub_kpi,
        row_kinds=dict(res.row_kinds),
        reconciliation=getattr(res, "reconciliation", pd.DataFrame()),
        by_group=getattr(res, "by_group", {}),
    )


def aggregate_result_by_years(res, selected_months: list[str]):
    by_yr: dict[str, list[str]] = {}
    for m_col in selected_months:
        _, yr = parse_period_month_year(m_col)
        yr_lbl = f"{yr}. gads" if yr else "Periods"
        by_yr.setdefault(yr_lbl, []).append(m_col)

    yr_cols_data = {}
    for yr_lbl, m_list in by_yr.items():
        col_title = f"{yr_lbl} ({len(m_list)}m)" if len(m_list) < 12 else yr_lbl
        yr_cols_data[col_title] = res.amounts[m_list].astype(float).sum(axis=1)

    agg_amounts = pd.DataFrame(yr_cols_data, index=res.amounts.index)
    full_sel_df = res.amounts[selected_months].astype(float)
    agg_amounts["Visi KOPĀ"] = full_sel_df.sum(axis=1)
    agg_amounts["AVG / mēn."] = full_sel_df.mean(axis=1)

    agg_main_dict = {}
    for c in agg_amounts.columns:
        agg_main_dict[c] = agg_amounts[c]
        s_val = agg_amounts.loc["S", c] if "S" in agg_amounts.index else 0.0
        agg_main_dict[f"%|{c}"] = np.where(s_val != 0, agg_amounts[c] / s_val, np.nan)
    agg_main = pd.DataFrame(agg_main_dict, index=agg_amounts.index)
    agg_kpi = pd.DataFrame({c: _calc_kpi_for_series(agg_amounts[c]) for c in agg_amounts.columns})

    return LoadedReportResult(
        amounts=agg_amounts,
        main=agg_main,
        kpi=agg_kpi,
        row_kinds=dict(res.row_kinds),
        reconciliation=getattr(res, "reconciliation", pd.DataFrame()),
        by_group=getattr(res, "by_group", {}),
    )


def compute_cumulative_toc_df(amounts_df: pd.DataFrame, fy_start_month: int = 1) -> tuple[pd.DataFrame, list[str], set[str]]:
    target_rows = [r for r in ["S", "TVC", "T", "OE", "NP"] if r in amounts_df.index]
    period_cols = [
        c for c in amounts_df.columns
        if not ("YTD" in str(c).upper() or "AVG" in str(c).upper() or "KOPĀ" in str(c).upper() or "IZMAIŅA" in str(c).upper() or "TOTAL" in str(c).upper())
    ]
    if not period_cols:
        period_cols = list(amounts_df.columns)

    cum_data: dict[str, pd.Series] = {}
    running = pd.Series(0.0, index=target_rows)
    fy_boundary_cols: set[str] = set()

    for idx, col in enumerate(period_cols):
        m_num, _ = parse_period_month_year(str(col))
        if idx == 0:
            running = amounts_df.loc[target_rows, col].fillna(0.0).astype(float).copy()
            if m_num == fy_start_month:
                fy_boundary_cols.add(col)
        else:
            if m_num is not None and m_num == fy_start_month:
                running = amounts_df.loc[target_rows, col].fillna(0.0).astype(float).copy()
                fy_boundary_cols.add(col)
            else:
                running = running + amounts_df.loc[target_rows, col].fillna(0.0).astype(float)
        cum_data[col] = running.copy()

    cum_df = pd.DataFrame(cum_data, index=target_rows)
    table_rows = [r for r in ["S", "TVC", "T", "NP"] if r in cum_df.index]
    cum_table_df = cum_df.loc[table_rows].copy()
    row_labels = {
        "S": "S (uzkrājošais)",
        "TVC": "TVC (uzkrājošais)",
        "T": "T (uzkrājošais)",
        "NP": "NP (uzkrājošais)",
    }
    cum_table_df.index = [row_labels.get(r, r) for r in cum_table_df.index]
    return cum_table_df, period_cols, fy_boundary_cols


def _compute_linear_trend(y_vals: list[float]) -> list[float]:
    n = len(y_vals)
    if n < 2:
        return y_vals
    x = np.arange(n, dtype=float)
    y = np.array([0.0 if pd.isna(v) else float(v) for v in y_vals], dtype=float)
    slope, intercept = np.polyfit(x, y, 1)
    return list(slope * x + intercept)


# === BEIDZAS 1/3 DAĻA (zem šīs rindas līmēsi 2/3 daļu) ===
# === SĀKAS 2/3 DAĻA ===

def inject_sync_table_scroll_js() -> None:
    """
    1) Sinhronizē horizontālo ritināšanu visām tabulām ar klasi `.toc-sync-scroll`.
    2) Nodrošina vienu tīru peldošu rīkpadomu Ventiļu šūnām (`data-vtip`) un noņem
       pārlūka / macOS dubulto `streamlitApp` rīkpadomu no vecākelementa iframe.
    """
    components.html(
        r"""
        <script>
        (function() {
            const doc = window.parent.document;
            const NL = String.fromCharCode(10);

            // Noņemam macOS/pārlūka dubulto "streamlitApp" pelēko rīkpadomu
            function stripNativeStreamlitTooltip() {
                try {
                    if (window.parent && window.parent.frameElement && window.parent.frameElement.hasAttribute('title')) {
                        window.parent.frameElement.removeAttribute('title');
                    }
                } catch (e) {}
                try {
                    const topDoc = window.top.document;
                    const iframes = topDoc.querySelectorAll('iframe[title="streamlitApp"], iframe[title*="streamlit"]');
                    iframes.forEach(function(fr) { fr.removeAttribute('title'); });
                } catch (e) {}
                try {
                    const localIframes = doc.querySelectorAll('iframe[title]');
                    localIframes.forEach(function(fr) { fr.removeAttribute('title'); });
                } catch (e) {}
            }

            function bindSyncScroll() {
                const wraps = Array.from(doc.querySelectorAll('.toc-table-wrap.toc-sync-scroll'));
                if (wraps.length < 2) return;
                wraps.forEach(function(el) {
                    if (el.dataset.tocSyncBound === '1') return;
                    el.dataset.tocSyncBound = '1';
                    el.addEventListener('scroll', function() {
                        if (window.parent.__tocSyncLock) return;
                        window.parent.__tocSyncLock = true;
                        const x = el.scrollLeft;
                        const liveWraps = doc.querySelectorAll('.toc-table-wrap.toc-sync-scroll');
                        liveWraps.forEach(function(other) {
                            if (other !== el && Math.abs(other.scrollLeft - x) > 0.5) {
                                other.scrollLeft = x;
                            }
                        });
                        window.parent.requestAnimationFrame(function() {
                            window.parent.__tocSyncLock = false;
                        });
                    }, { passive: true });
                });
            }

            function bindValveTooltips() {
                let tip = doc.getElementById('thruvia-valve-float-tip');
                if (!tip) {
                    tip = doc.createElement('div');
                    tip.id = 'thruvia-valve-float-tip';
                    tip.style.cssText = [
                        'position:fixed', 'z-index:999999', 'pointer-events:none', 'display:none',
                        'background:#0F172A', 'color:#F8FAFC', 'border:1px solid #475569',
                        'border-radius:8px', 'padding:8px 12px', 'font-size:12.5px', 'line-height:1.55',
                        'font-family:Inter,Segoe UI,sans-serif', 'box-shadow:0 12px 28px rgba(0,0,0,0.36)',
                        'max-width:260px', 'white-space:pre-line'
                    ].join(';');
                    doc.body.appendChild(tip);
                }

                function positionTip(ev) {
                    const pad = 14;
                    let left = ev.clientX + pad;
                    let top = ev.clientY + pad;
                    const rect = tip.getBoundingClientRect();
                    if (left + rect.width > window.parent.innerWidth - 10) {
                        left = ev.clientX - rect.width - pad;
                    }
                    if (top + rect.height > window.parent.innerHeight - 10) {
                        top = ev.clientY - rect.height - pad;
                    }
                    tip.style.left = Math.max(8, left) + 'px';
                    tip.style.top = Math.max(8, top) + 'px';
                }

                function showTip(cell, ev) {
                    const raw = cell.getAttribute('data-vtip') || '';
                    if (!raw) return;
                    tip.textContent = raw.split(' || ').join(NL);
                    tip.style.display = 'block';
                    positionTip(ev);
                }

                const cells = doc.querySelectorAll('[data-vtip]');
                cells.forEach(function(cell) {
                    if (cell.hasAttribute('title')) cell.removeAttribute('title');
                    if (cell.dataset.vtipBound === '1') return;
                    cell.dataset.vtipBound = '1';
                    cell.addEventListener('mouseenter', function(ev) { showTip(cell, ev); });
                    cell.addEventListener('mousemove', positionTip);
                    cell.addEventListener('click', function(ev) { showTip(cell, ev); });
                    cell.addEventListener('mouseleave', function() { tip.style.display = 'none'; });
                });
            }

            function initAll() {
                stripNativeStreamlitTooltip();
                bindSyncScroll();
                bindValveTooltips();
            }
            setTimeout(initAll, 80);
            setTimeout(initAll, 320);
            setTimeout(initAll, 850);
            setTimeout(initAll, 1600);
        })();
        </script>
        """,
        height=0,
    )


def render_overview_charts(
    amounts_df: pd.DataFrame,
    kpi_df: pd.DataFrame,
    fy_start_month: int = 1,
    period_span: str = "",
) -> None:
    period_cols = [
        c for c in amounts_df.columns
        if not ("YTD" in str(c).upper() or "AVG" in str(c).upper() or "KOPĀ" in str(c).upper() or "IZMAIŅA" in str(c).upper() or "TOTAL" in str(c).upper())
    ]
    if not period_cols:
        return

    p_label_txt = period_span or fmt_period_span(period_cols)
    st.subheader(f"Finanšu un produktivitātes dinamika — {p_label_txt}")

    _, ch_wrap_c, _ = st.columns([0.5, 4.0, 0.5])
    with ch_wrap_c:
        with st.container(border=True):
            ch_top1, ch_top2 = st.columns([2.1, 1.1], vertical_alignment="center")
            with ch_top1:
                st.markdown(f"##### Galveno rādītāju dinamika ({p_label_txt})")
            with ch_top2:
                chart_mode = st.radio(
                    "Grafika skats",
                    options=["Ikmēneša rādītāji", "Uzkrājošie rādītāji"],
                    horizontal=True,
                    label_visibility="collapsed",
                    key="toc_chart_mode_radio",
                )

            series_order = ["S", "TVC", "T", "Uzturēšanas izmaksas (OE)", "NP"]
            color_scale = alt.Scale(
                domain=series_order,
                range=["#EAB308", "#C55A11", "#00B0F0", "#F4B183", "#70AD47"],
            )

            raw_rows = [r for r in ["S", "TVC", "T", "OE", "NP"] if r in amounts_df.index]
            if chart_mode == "Ikmēneša rādītāji":
                plot_df = amounts_df.loc[raw_rows, period_cols].copy().astype(float)
            else:
                plot_df = pd.DataFrame(index=raw_rows, columns=period_cols, dtype=float)
                running = pd.Series(0.0, index=raw_rows)
                for idx, col in enumerate(period_cols):
                    m_num, _ = parse_period_month_year(str(col))
                    if idx == 0 or (m_num is not None and m_num == fy_start_month):
                        running = amounts_df.loc[raw_rows, col].fillna(0.0).astype(float).copy()
                    else:
                        running = running + amounts_df.loc[raw_rows, col].fillna(0.0).astype(float)
                    plot_df[col] = running

            rename_map = {"OE": "Uzturēšanas izmaksas (OE)"}
            plot_df.index = [rename_map.get(r, r) for r in plot_df.index]

            records = []
            for r_name in plot_df.index:
                for idx_p, p_col in enumerate(period_cols):
                    val = float(plot_df.loc[r_name, p_col])
                    records.append(
                        {
                            "Periods": str(p_col),
                            "Secība": idx_p,
                            "Rādītājs": r_name,
                            "Summa (€)": round(val, 0),
                        }
                    )
            long_df = pd.DataFrame(records)

            y_min = float(long_df["Summa (€)"].min()) if not long_df.empty else 0.0
            y_max = float(long_df["Summa (€)"].max()) if not long_df.empty else 1000.0
            pad = max((y_max - y_min) * 0.04, 500.0)
            x_angle = -35 if len(period_cols) > 14 else 0

            base = alt.Chart(long_df).encode(
                x=alt.X(
                    "Periods:N",
                    sort=period_cols,
                    title=None,
                    axis=alt.Axis(labelAngle=x_angle, labelFontWeight="bold", labelFontSize=11),
                    scale=alt.Scale(padding=0.15),
                ),
                y=alt.Y(
                    "Summa (€):Q",
                    title="Summa (€)",
                    scale=alt.Scale(domain=[y_min - pad, y_max + pad], zero=False, nice=True),
                    axis=alt.Axis(format=",.0f", tickCount=14, grid=True),
                ),
                color=alt.Color(
                    "Rādītājs:N",
                    scale=color_scale,
                    legend=alt.Legend(title=None, orient="top", labelFontSize=12),
                ),
                tooltip=[
                    alt.Tooltip("Periods:N", title="Periods"),
                    alt.Tooltip("Rādītājs:N", title="Rādītājs"),
                    alt.Tooltip("Summa (€):Q", title="Summa (€)", format=",.0f"),
                ],
            )

            lines = base.mark_line(strokeWidth=3.4)
            points = base.mark_circle(size=90)
            zero_rule = alt.Chart(pd.DataFrame({"y": [0]})).mark_rule(strokeDash=[4, 4], color="#64748B", strokeWidth=1.5).encode(y="y:Q")
            st.altair_chart((zero_rule + lines + points).properties(height=540).interactive(), use_container_width=True)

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
            pr_trend = _compute_linear_trend(pr_vals)
            tp_trend = _compute_linear_trend(tp_vals)

            prod_rows = []
            for idx_m, m_lbl in enumerate(kpi_m_cols):
                prod_rows.append({"Periods": m_lbl, "Rādītājs": "PR = T/OE", "Vērtība": round(pr_vals[idx_m], 2), "Tips": "Fakts"})
                prod_rows.append({"Periods": m_lbl, "Rādītājs": "T% = T/S", "Vērtība": round(tp_vals[idx_m], 2), "Tips": "Fakts"})
                prod_rows.append({"Periods": m_lbl, "Rādītājs": "Linear (PR = T/OE)", "Vērtība": round(pr_trend[idx_m], 2), "Tips": "Trends"})
                prod_rows.append({"Periods": m_lbl, "Rādītājs": "Linear (T% = T/S)", "Vērtība": round(tp_trend[idx_m], 2), "Tips": "Trends"})

            prod_df = pd.DataFrame(prod_rows)
            prod_domain = ["PR = T/OE", "T% = T/S", "Linear (PR = T/OE)", "Linear (T% = T/S)"]
            prod_colors = ["#3B68B5", "#F5B000", "#3B68B5", "#F5B000"]

            fact_prod = alt.Chart(prod_df[prod_df["Tips"] == "Fakts"]).mark_line(strokeWidth=2.8, point=True).encode(
                x=alt.X("Periods:N", sort=kpi_m_cols, title=None, axis=alt.Axis(labelAngle=kpi_angle)),
                y=alt.Y("Vērtība:Q", title="Koeficients", scale=alt.Scale(zero=False)),
                color=alt.Color("Rādītājs:N", scale=alt.Scale(domain=prod_domain, range=prod_colors), legend=alt.Legend(title=None, orient="bottom")),
                tooltip=["Periods:N", "Rādītājs:N", alt.Tooltip("Vērtība:Q", format=".2f")],
            )
            trend_prod = alt.Chart(prod_df[prod_df["Tips"] == "Trends"]).mark_line(strokeDash=[3, 4], strokeWidth=2).encode(
                x=alt.X("Periods:N", sort=kpi_m_cols),
                y=alt.Y("Vērtība:Q"),
                color=alt.Color("Rādītājs:N", scale=alt.Scale(domain=prod_domain, range=prod_colors)),
                tooltip=["Periods:N", "Rādītājs:N", alt.Tooltip("Vērtība:Q", format=".2f")],
            )
            ref_one = alt.Chart(pd.DataFrame({"y": [1.0]})).mark_rule(strokeDash=[2, 2], color="#999999").encode(y="y:Q")
            st.altair_chart((ref_one + fact_prod + trend_prod).properties(height=340).interactive(), use_container_width=True)

    with g_col2:
        with st.container(border=True):
            st.markdown(f"##### Eiro Sales / Eiro algas · {p_label_txt}")
            w_row = "Eiro Sales / Eiro strādnieku algas"
            a_row = "Eiro Sales / Eiro administrācijas algas"
            w_vals = [float(kpi_df.loc[w_row, c]) if w_row in kpi_df.index and not pd.isna(kpi_df.loc[w_row, c]) else 0.0 for c in kpi_m_cols]
            a_vals = [float(kpi_df.loc[a_row, c]) if a_row in kpi_df.index and not pd.isna(kpi_df.loc[a_row, c]) else 0.0 for c in kpi_m_cols]
            w_trend = _compute_linear_trend(w_vals)
            a_trend = _compute_linear_trend(a_vals)

            w_rows = []
            for idx_m, m_lbl in enumerate(kpi_m_cols):
                w_rows.append({"Periods": m_lbl, "Rādītājs": "Eiro Sales / Eiro Algas strādnieki", "Vērtība": round(w_vals[idx_m], 2), "Tips": "Fakts"})
                w_rows.append({"Periods": m_lbl, "Rādītājs": "Eiro Sales / Eiro Algas Admin", "Vērtība": round(a_vals[idx_m], 2), "Tips": "Fakts"})
                w_rows.append({"Periods": m_lbl, "Rādītājs": "Linear (Algas strādnieki)", "Vērtība": round(w_trend[idx_m], 2), "Tips": "Trends"})
                w_rows.append({"Periods": m_lbl, "Rādītājs": "Linear (Algas Admin)", "Vērtība": round(a_trend[idx_m], 2), "Tips": "Trends"})

            w_df = pd.DataFrame(w_rows)
            w_domain = [
                "Eiro Sales / Eiro Algas strādnieki",
                "Eiro Sales / Eiro Algas Admin",
                "Linear (Algas strādnieki)",
                "Linear (Algas Admin)",
            ]
            w_colors = ["#7B9CE0", "#1F3864", "#7B9CE0", "#1F3864"]

            fact_w = alt.Chart(w_df[w_df["Tips"] == "Fakts"]).mark_line(strokeWidth=2.8, point=True).encode(
                x=alt.X("Periods:N", sort=kpi_m_cols, title=None, axis=alt.Axis(labelAngle=kpi_angle)),
                y=alt.Y("Vērtība:Q", title="Eiro Sales / 1 Eiro alga", scale=alt.Scale(zero=False)),
                color=alt.Color("Rādītājs:N", scale=alt.Scale(domain=w_domain, range=w_colors), legend=alt.Legend(title=None, orient="bottom")),
                tooltip=["Periods:N", "Rādītājs:N", alt.Tooltip("Vērtība:Q", format=".2f")],
            )
            trend_w = alt.Chart(w_df[w_df["Tips"] == "Trends"]).mark_line(strokeDash=[3, 4], strokeWidth=2).encode(
                x=alt.X("Periods:N", sort=kpi_m_cols),
                y=alt.Y("Vērtība:Q"),
                color=alt.Color("Rādītājs:N", scale=alt.Scale(domain=w_domain, range=w_colors)),
                tooltip=["Periods:N", "Rādītājs:N", alt.Tooltip("Vērtība:Q", format=".2f")],
            )
            st.altair_chart((fact_w + trend_w).properties(height=340).interactive(), use_container_width=True)


def rebuild_report_from_account_snapshot(res, acc_details: list[dict]):
    if not acc_details or res is None:
        return res

    all_cols = list(res.amounts.columns)
    month_cols = [c for c in all_cols if not ("YTD" in str(c).upper() or "AVG" in str(c).upper() or "KOPĀ" in str(c).upper())]

    used_groups = []
    for it in acc_details:
        gk = normalize_group_key(it.get("group", "OE_OTHER"))
        if get_main_code(gk) not in ("EXCL", "INV") and gk not in used_groups:
            used_groups.append(gk)
    used_groups.sort(key=lambda g: GROUP_SORT_ORDER.get(g, 50))

    new_rows = {}
    new_kinds = {}

    for m_code in ("S", "TVC", "OE"):
        m_groups = [g for g in used_groups if get_main_code(g) == m_code]
        ch_labels = []
        for gk in m_groups:
            lbl = SUBGROUP_LABELS.get(gk, gk)
            g_items = [it for it in acc_details if normalize_group_key(it.get("group", "")) == gk]
            if not g_items:
                continue
            s_row = pd.Series(0.0, index=all_cols)
            for mc in month_cols:
                tot_m = 0.0
                for it in g_items:
                    v = float(it.get("months", {}).get(mc, 0.0) or 0.0)
                    tot_m += v if m_code == "S" else abs(v)
                s_row[mc] = tot_m
            for c in all_cols:
                if ("YTD" in c.upper() or "KOPĀ" in c.upper()) and "AVG" not in c.upper() and month_cols:
                    s_row[c] = s_row[month_cols].sum()
                elif "AVG" in c.upper() and month_cols:
                    s_row[c] = s_row[month_cols].mean()
            new_rows[lbl] = s_row
            new_kinds[lbl] = f"{m_code}_CHILD"
            ch_labels.append(lbl)

        if ch_labels:
            new_rows[m_code] = pd.DataFrame({k: new_rows[k] for k in ch_labels}).sum(axis=1)
        else:
            new_rows[m_code] = res.amounts.loc[m_code].copy() if m_code in res.amounts.index else pd.Series(0.0, index=all_cols)
        new_kinds[m_code] = m_code

    new_rows["T"] = new_rows["S"] - new_rows["TVC"]
    new_kinds["T"] = "T"
    new_rows["NP"] = new_rows["T"] - new_rows["OE"]
    new_kinds["NP"] = "NP"

    s_ch = [k for k, v in new_kinds.items() if v == "S_CHILD"]
    tvc_ch = [k for k, v in new_kinds.items() if v == "TVC_CHILD"]
    oe_ch = [k for k, v in new_kinds.items() if v == "OE_CHILD"]
    ordered = ["S"] + s_ch + ["TVC"] + tvc_ch + ["T", "OE"] + oe_ch + ["NP"]

    new_amounts = pd.DataFrame({r: new_rows[r] for r in ordered}).T
    new_main_dict = {}
    for c in new_amounts.columns:
        new_main_dict[c] = new_amounts[c]
        sv = new_amounts.loc["S", c]
        new_main_dict[f"%|{c}"] = np.where(sv != 0, new_amounts[c] / sv, np.nan)
    res.amounts = new_amounts
    res.main = pd.DataFrame(new_main_dict, index=new_amounts.index)
    res.row_kinds = new_kinds
    return apply_custom_row_order_to_result(res)


def _kpi_cond_color(idx_name: str, val: float, row_vals: list[float]) -> str:
    if pd.isna(val):
        return "#F8F9F9"
    if idx_name.startswith("PR"):
        if val >= 1.15:
            return "#D4EFDF"
        elif val >= 1.00:
            return "#FCF3CF"
        else:
            return "#FADBD8"

    clean = [float(x) for x in row_vals if not pd.isna(x)]
    if len(clean) < 2:
        return "#F8F9F9"
    q_low = float(np.percentile(clean, 33))
    q_high = float(np.percentile(clean, 67))
    if q_high - q_low < 1e-6:
        return "#F8F9F9"
    if val >= q_high:
        return "#D4EFDF"
    elif val <= q_low:
        return "#FADBD8"
    return "#FCF3CF"


MUTED_DIFF_BG = {
    "S": "#FEF9C3",
    "S_SUBTOTAL": "#FFFDF0",
    "S_CHILD": "#FFFDF5",
    "S_DETAIL": "#FFFDF5",
    "S_NEW_PROD": "#FFFDF0",
    "TVC": "#F5CBA7",
    "TVC_SUBTOTAL": "#FDF2E9",
    "TVC_CHILD": "#FEF9F5",
    "TVC_DETAIL": "#FEF9F5",
    "TVC_NEW_PROD": "#FDF2E9",
    "T": "#AED6F1",
    "T_SUBTOTAL": "#EBF5FB",
    "T_CHILD": "#F4F9FD",
    "T_NEW_PROD": "#EBF5FB",
    "OE": "#F8D7BA",
    "OE_CHILD": "#FEF8F2",
    "NP": "#CBE8BA",
}


def _html_attr_escape(text: str) -> str:
    return (
        str(text or "")
        .replace("\r\n", " || ")
        .replace("\n", " || ")
        .replace("\r", " ")
        .replace("&", "&amp;")
        .replace('"', "&quot;")
        .replace("'", "&#39;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def _get_valve_cell_overlay(
    rname: str,
    p_col: str,
    fact_val: float,
    valves_cfg: dict,
    period_months: list[str],
) -> tuple[str | None, str]:
    """
    Atgriež (css_class, data_vtip_str) OE šūnai ar iestatītu ventili.
    CSS klase ir 'valve-over' (sarkani cipari) vai 'valve-ok' (tumši zaļi cipari).
    Rīkpadomā ir TIKAI 4 īsas rindas: Ventilis, Fakts, Starpība, Procenti.
    """
    if not isinstance(valves_cfg, dict) or rname not in valves_cfg or pd.isna(fact_val):
        return None, ""
    r_map = valves_cfg.get(rname, {})
    if not isinstance(r_map, dict):
        return None, ""

    p_up = str(p_col).upper()
    lim_val = 0.0
    if ("KOPĀ" in p_up or "YTD" in p_up or "TOTAL" in p_up) and "AVG" not in p_up:
        for m in period_months:
            lim_val += lookup_valve_limit_for_month(r_map, m)
    elif "AVG" in p_up:
        if period_months:
            tot_l = sum(lookup_valve_limit_for_month(r_map, m) for m in period_months)
            lim_val = tot_l / len(period_months)
    else:
        lim_val = lookup_valve_limit_for_month(r_map, p_col)

    if lim_val <= 0:
        return None, ""

    diff = lim_val - float(fact_val)  # pozitīvs = rezerve (atlikums), negatīvs = pārtēriņš
    pct_diff = ((float(fact_val) - lim_val) / lim_val) * 100.0  # -39% = zem limita, +12% = pārsniegts
    is_over = float(fact_val) > lim_val + 0.5

    css_cls = "valve-over" if is_over else "valve-ok"
    diff_str = f"{diff:+,.0f} €".replace(",", " ")
    pct_str = f"{pct_diff:+.0f}%"

    vtip_str = " || ".join(
        [
            f"Ventilis: {fmt_num(lim_val)} €",
            f"Fakts: {fmt_num(fact_val)} €",
            f"Starpība: {diff_str}",
            f"Procenti: {pct_str}",
        ]
    )
    return css_cls, vtip_str


def render_unified_toc_tables_html(
    amounts_df: pd.DataFrame,
    main_df: pd.DataFrame,
    kpi_df: pd.DataFrame,
    row_kinds: dict[str, str],
    title_main: str = "Finanšu pārskata tabula",
    title_kpi: str = "Produktivitātes un atdeves rādītāji",
    title_cum: str = "Uzkrājošie rādītāji",
    grey_cols: set[str] | None = None,
    muted_cols: set[str] | None = None,
    fy_start_month: int = 1,
    show_cumulative: bool = True,
    lbl_width_px: int | None = None,
    freeze_sides: bool = False,
    sections: tuple[str, ...] = ("main", "kpi", "cum"),
    sync_scroll: bool = True,
    valves_cfg: dict | None = None,
    show_valves_overlay: bool = False,
    valves_period_months: list[str] | None = None,
) -> str:
    valid_rows = [
        r for r in amounts_df.index
        if row_kinds.get(r) not in ("EXCL", "EXCLUDED", "INV", "INV_CHILD")
        and not str(r).lower().startswith("izslēgt")
        and not str(r).lower().startswith("neiekļaut")
        and not str(r).lower().startswith("investīcijas (i")
    ]
    amounts_df = amounts_df.loc[valid_rows]
    main_df = main_df.loc[valid_rows]

    periods = list(amounts_df.columns)
    n_per = max(len(periods), 1)
    row_names = list(amounts_df.index)
    kinds = [row_kinds.get(rn, "OE_CHILD") for rn in row_names]
    grey_cols = grey_cols or set()
    muted_cols = muted_cols or set()
    v_months = valves_period_months if valves_period_months is not None else [
        c for c in periods
        if not ("YTD" in str(c).upper() or "AVG" in str(c).upper() or "KOPĀ" in str(c).upper() or "TOTAL" in str(c).upper())
    ]

    display_row_name = lambda rn: "Uzturēšanas izmaksas (OE)" if rn == "OE" else rn

    if lbl_width_px is not None:
        lbl_w_px = lbl_width_px
    elif n_per <= 5:
        lbl_w_px = 360
    else:
        lbl_w_px = 230

    use_responsive_scroll = bool(n_per > 5)
    use_freeze_left = bool(freeze_sides or use_responsive_scroll)
    use_freeze_right = bool(freeze_sides and n_per >= 4)

    m_val_w, m_pct_w = 78, 38
    sum_val_w, sum_pct_w = 88, 38
    sum_pair_w = sum_val_w + sum_pct_w

    def _build_two_subcol_colgroup(num_periods: int, total_ref_periods: int) -> tuple[str, str]:
        if use_freeze_left:
            cols_html = [f'<col style="width: {lbl_w_px}px;">']
            for p_i in range(num_periods):
                if p_i >= num_periods - 2:
                    cols_html.append(f'<col style="width: {sum_val_w}px;">')
                    cols_html.append(f'<col style="width: {sum_pct_w}px;">')
                else:
                    cols_html.append(f'<col style="width: {m_val_w}px;">')
                    cols_html.append(f'<col style="width: {m_pct_w}px;">')
            min_total_px = lbl_w_px + max(num_periods - 2, 0) * (m_val_w + m_pct_w) + min(num_periods, 2) * sum_pair_w
            w_rule = f"width: {min_total_px}px;" if use_freeze_right else f"width: 100%; min-width: {min_total_px}px;"
            return "<colgroup>" + "".join(cols_html) + "</colgroup>", f"{w_rule} table-layout: fixed;"

        if num_periods == total_ref_periods:
            table_style = "width: 100%; table-layout: fixed;"
        else:
            ratio_pct = (num_periods / total_ref_periods) * 100.0
            extra_px = lbl_w_px * (1.0 - num_periods / total_ref_periods)
            table_style = f"width: calc({ratio_pct:.4f}% + {extra_px:.1f}px); table-layout: fixed;"

        cols_html = [f'<col style="width: {lbl_w_px}px;">']
        for _ in range(num_periods):
            cols_html.append('<col style="width: 66%;">')
            cols_html.append('<col style="width: 34%;">')
        return "<colgroup>" + "".join(cols_html) + "</colgroup>", table_style

    def _build_single_col_kpi_colgroup(num_periods: int, total_ref_periods: int) -> tuple[str, str]:
        if use_freeze_left:
            cols_html = [f'<col style="width: {lbl_w_px}px;">']
            for p_i in range(num_periods):
                w_c = sum_pair_w if p_i >= num_periods - 2 else (m_val_w + m_pct_w)
                cols_html.append(f'<col style="width: {w_c}px;">')
            min_total_px = lbl_w_px + max(num_periods - 2, 0) * (m_val_w + m_pct_w) + min(num_periods, 2) * sum_pair_w
            w_rule = f"width: {min_total_px}px;" if use_freeze_right else f"width: 100%; min-width: {min_total_px}px;"
            return "<colgroup>" + "".join(cols_html) + "</colgroup>", f"{w_rule} table-layout: fixed;"

        if num_periods == total_ref_periods:
            table_style = "width: 100%; table-layout: fixed;"
        else:
            ratio_pct = (num_periods / total_ref_periods) * 100.0
            extra_px = lbl_w_px * (1.0 - num_periods / total_ref_periods)
            table_style = f"width: calc({ratio_pct:.4f}% + {extra_px:.1f}px); table-layout: fixed;"

        cols_html = [f'<col style="width: {lbl_w_px}px;">']
        for _ in range(num_periods):
            cols_html.append('<col style="width: 100%;">')
        return "<colgroup>" + "".join(cols_html) + "</colgroup>", table_style

    main_colgroup, main_tbl_style = _build_two_subcol_colgroup(n_per, n_per)
    tbl_cls = "toc-unified toc-freeze" if use_freeze_left else "toc-unified"
    wrap_cls = "toc-table-wrap toc-sync-scroll" if sync_scroll else "toc-table-wrap"

    def _sticky_left_style(bg: str) -> str:
        if not use_freeze_left:
            return f"background-color: {bg};"
        return f"position: sticky; left: 0; z-index: 5; background-color: {bg}; box-shadow: 2px 0 4px rgba(0,0,0,0.12);"

    def _sticky_right_pair(p_idx: int, total_p: int, is_pct: bool, bg: str) -> str:
        if not use_freeze_right or p_idx < total_p - 2:
            return ""
        if p_idx == total_p - 1:
            r_px = 0 if is_pct else sum_pct_w
            return f"position: sticky; right: {r_px}px; z-index: 5; background-color: {bg};"
        if is_pct:
            return f"position: sticky; right: {sum_pair_w}px; z-index: 5; background-color: {bg};"
        return f"position: sticky; right: {sum_pair_w + sum_pct_w}px; z-index: 5; background-color: {bg}; box-shadow: -3px 0 6px rgba(0,0,0,0.15);"

    def _sticky_right_single(p_idx: int, total_p: int, bg: str) -> str:
        if not use_freeze_right or p_idx < total_p - 2:
            return ""
        if p_idx == total_p - 1:
            return f"position: sticky; right: 0px; z-index: 5; background-color: {bg};"
        return f"position: sticky; right: {sum_pair_w}px; z-index: 5; background-color: {bg}; box-shadow: -3px 0 6px rgba(0,0,0,0.15);"

    html = ["""<style>
.toc-table-wrap { width: 100%; overflow-x: auto; margin-bottom: 12px; -webkit-overflow-scrolling: touch; }
.toc-sec-heading { font-family: 'Inter', 'Segoe UI', 'Calibri', sans-serif; font-size: 13.5px; font-weight: 600; letter-spacing: 0.2px; margin: 8px 0 7px 0; padding: 5px 12px; background-color: #1E293B; color: #F8FAFC !important; border-radius: 6px; display: inline-block; }
table.toc-unified { border-collapse: collapse !important; font-family: 'Inter', 'Calibri', 'Segoe UI', sans-serif; font-size: 12px; border: 2px solid #0F172A !important; }
table.toc-unified.toc-freeze { border-collapse: separate !important; border-spacing: 0 !important; }
table.toc-unified th, table.toc-unified td { box-sizing: border-box !important; }
table.toc-unified th { background-color: #E2E8F0; color: #0F172A !important; font-weight: 700; text-align: center; padding: 6px 5px; border-top: 2px solid #0F172A !important; border-bottom: 2px solid #0F172A !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
table.toc-unified td { padding: 4px 6px; white-space: nowrap; color: #0F172A; overflow: hidden; text-overflow: ellipsis; border-top: 1px solid #334155 !important; border-bottom: 1px solid #334155 !important; }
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
table.toc-unified td.pct-col { text-align: right; font-size: 11px; padding-left: 2px; padding-right: 4px; border-left: 1px solid #334155 !important; border-right: 2px solid #0F172A !important; color: #0F172A; font-variant-numeric: tabular-nums; }
table.toc-unified td.val-col.valve-ok, table.toc-unified td.pct-col.valve-ok { color: #15803D !important; font-weight: 800 !important; cursor: pointer !important; text-decoration: underline dotted #15803D; text-underline-offset: 2px; }
table.toc-unified td.val-col.valve-over, table.toc-unified td.pct-col.valve-over { color: #DC2626 !important; font-weight: 800 !important; cursor: pointer !important; text-decoration: underline dotted #DC2626; text-underline-offset: 2px; }
table.toc-unified td.kpi-col { text-align: right; padding: 4px 8px; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; font-weight: 400; font-variant-numeric: tabular-nums; color: #0F172A !important; }
table.toc-unified th.th-kpi { border-top: 2px solid #0F172A !important; border-bottom: 2px solid #0F172A !important; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; }
table.toc-unified th.th-val { border-left: 1px solid #334155 !important; border-right: 1px solid #334155 !important; }
table.toc-unified th.th-pct { font-size: 11px; border-left: 1px solid #334155 !important; border-right: 2px solid #0F172A !important; }
table.toc-unified th.th-lbl { text-align: left; padding-left: 8px; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; }
</style>"""]

    # 1. GALVENĀ TABULA
    if "main" in sections:
        if title_main:
            html.append(f'<div class="toc-sec-heading">{title_main}</div>')
        html.append(f'<div class="{wrap_cls}"><table class="{tbl_cls}" style="{main_tbl_style}">{main_colgroup}<thead><tr>')
        html.append(f'<th class="th-lbl" style="{_sticky_left_style("#E2E8F0")}">Rādītājs / Kontugrupa</th>')
        for p_idx, p in enumerate(periods):
            if p in grey_cols:
                base_th_bg, extra_th = "#CBD5E1", "color: #0F172A;"
            elif p in muted_cols:
                base_th_bg, extra_th = "#F1F5F9", "color: #334155; font-weight: 600;"
            else:
                base_th_bg, extra_th = "#E2E8F0", ""
            st_v = _sticky_right_pair(p_idx, n_per, False, base_th_bg)
            st_p = _sticky_right_pair(p_idx, n_per, True, base_th_bg)
            html.append(
                f'<th class="th-val" style="background-color: {base_th_bg}; {extra_th} {st_v}">{p}</th>'
                f'<th class="th-pct" style="background-color: {base_th_bg}; {extra_th} {st_p}">%</th>'
            )
        html.append("</tr></thead><tbody>")

        s_grp_kinds = ("S", "S_CHILD", "S_SUBTOTAL", "S_DETAIL", "S_NEW_PROD")
        tvc_grp_kinds = ("TVC", "TVC_CHILD", "TVC_SUBTOTAL", "TVC_DETAIL", "TVC_NEW_PROD")
        t_grp_kinds = ("T", "T_CHILD", "T_SUBTOTAL", "T_NEW_PROD")
        oe_grp_kinds = ("OE", "OE_CHILD")

        l1_medium_kinds = ("S_SUBTOTAL", "TVC_SUBTOTAL", "T_SUBTOTAL", "S_NEW_PROD", "TVC_NEW_PROD", "T_NEW_PROD")
        l2_detail_kinds = ("S_DETAIL", "TVC_DETAIL")
        new_prod_kinds = ("S_NEW_PROD", "TVC_NEW_PROD", "T_NEW_PROD")

        for i, rname in enumerate(row_names):
            kind = kinds[i]
            next_kind = kinds[i + 1] if i + 1 < len(kinds) else None
            next_rname = row_names[i + 1] if i + 1 < len(row_names) else ""
            fill_hex, is_bold, _ = FILLS.get(kind, FILLS["OE_CHILD"])

            is_wage_row = kind == "OE_CHILD" and is_wage_row_label(rname)
            next_is_wage_row = next_kind == "OE_CHILD" and is_wage_row_label(next_rname)

            thick_bottom = (
                kind == "NP"
                or (kind in t_grp_kinds and next_kind not in t_grp_kinds)
                or (kind in s_grp_kinds and next_kind not in s_grp_kinds)
                or (kind in tvc_grp_kinds and next_kind not in tvc_grp_kinds)
                or (kind in oe_grp_kinds and next_kind not in oe_grp_kinds)
                or i == len(row_names) - 1
            )
            tr_classes = []
            if thick_bottom:
                tr_classes.append("thick-bottom")
            elif is_wage_row and not next_is_wage_row:
                tr_classes.append("wage-block-bottom")
            if kind in new_prod_kinds:
                tr_classes.append("new-prod-sep")
            tr_cls = f' class="{" ".join(tr_classes)}"' if tr_classes else ""

            disp_rn = display_row_name(rname)
            if kind in l1_medium_kinds:
                font_w, lbl_cls, lbl_inner = "600", "lbl-sub-l1", disp_rn
            elif kind in l2_detail_kinds:
                font_w, lbl_cls, lbl_inner = "400", "lbl-sub-l2", f'<span class="sub-tree-bar">{disp_rn}</span>'
            elif is_bold:
                font_w, lbl_cls, lbl_inner = "700", "lbl-main", disp_rn
            elif is_wage_row:
                font_w, lbl_cls, lbl_inner = "500", "lbl-sub-wage", disp_rn
            else:
                font_w, lbl_cls, lbl_inner = "400", "lbl-sub", disp_rn

            row_bg_css = f"#{'F1C7A8' if is_wage_row else fill_hex}"
            row_style = f"background-color: {row_bg_css}; font-weight: {font_w};"
            html.append(
                f'<tr{tr_cls} style="{row_style}">'
                f'<td class="{lbl_cls}" style="{_sticky_left_style(row_bg_css)}">{lbl_inner}</td>'
            )

            for p_idx, p in enumerate(periods):
                raw_val = main_df.loc[rname, p]
                val_str = fmt_num(raw_val)
                pct_str = fmt_pct_int(main_df.loc[rname, f"%|{p}"])

                if p in grey_cols:
                    c_bg, base_txt, base_fw = ("#CBD5E1" if is_bold else "#E2E8F0"), "#0F172A", font_w
                elif p in muted_cols:
                    c_bg, base_txt, base_fw = MUTED_DIFF_BG.get(kind, "#F8FAFC"), "#334155", ("600" if is_bold else "400")
                else:
                    c_bg, base_txt, base_fw = row_bg_css, "#0F172A", font_w

                v_cls, v_tip = (None, "")
                if show_valves_overlay and kind == "OE_CHILD" and valves_cfg:
                    v_cls, v_tip = _get_valve_cell_overlay(rname, p, raw_val, valves_cfg, v_months)

                if v_cls:
                    # Nav title atribūta — tikai mūsu tīrais peldošais `data-vtip`!
                    tip_esc = _html_attr_escape(v_tip)
                    tip_attrs = f' data-vtip="{tip_esc}"'
                    v_td_cls = f"val-col {v_cls}"
                    p_td_cls = f"pct-col {v_cls}"
                    cell_bg_style = f"background-color: {c_bg};"
                else:
                    tip_attrs = ""
                    v_td_cls = "val-col"
                    p_td_cls = "pct-col"
                    cell_bg_style = f"background-color: {c_bg}; color: {base_txt}; font-weight: {base_fw};"

                st_v = _sticky_right_pair(p_idx, n_per, False, c_bg)
                st_p = _sticky_right_pair(p_idx, n_per, True, c_bg)
                html.append(
                    f'<td class="{v_td_cls}" style="{cell_bg_style} {st_v}"{tip_attrs}>{val_str}</td>'
                    f'<td class="{p_td_cls}" style="{cell_bg_style} {st_p}"{tip_attrs}>{pct_str}</td>'
                )
            html.append("</tr>")

        html.append("</tbody></table></div>")

    # 2. PRODUKTIVITĀTES (KPI) TABULA
    if "kpi" in sections:
        kpi_periods = [p for p in periods if p in kpi_df.columns]
        n_kpi_p = len(kpi_periods)
        kpi_colgroup, kpi_tbl_style = _build_single_col_kpi_colgroup(n_kpi_p, n_per)
        month_only_kpi_cols = [
            p for p in kpi_periods
            if not ("YTD" in str(p).upper() or "AVG" in str(p).upper() or "BĀZE" in str(p).upper() or "KOPĀ" in str(p).upper())
        ]

        html.append(f'<div class="toc-sec-heading">{title_kpi}</div>')
        html.append(f'<div class="{wrap_cls}"><table class="{tbl_cls}" style="{kpi_tbl_style}">{kpi_colgroup}<thead><tr>')
        html.append(f'<th class="th-lbl" style="{_sticky_left_style("#E2E8F0")}">Produktivitātes rādītājs</th>')
        for p_idx, p in enumerate(kpi_periods):
            th_bg_c = "#CBD5E1" if p in grey_cols else "#E2E8F0"
            st_r = _sticky_right_single(p_idx, n_kpi_p, th_bg_c)
            html.append(f'<th class="th-kpi" style="background-color: {th_bg_c}; {st_r}">{p}</th>')
        html.append("</tr></thead><tbody>")

        for i, idx_name in enumerate(kpi_df.index):
            tr_cls = ' class="thick-bottom"' if i == len(kpi_df.index) - 1 else ""
            html.append(f'<tr{tr_cls} style="background-color: #FFFFFF; color: #0F172A;">')
            html.append(
                f'<td class="lbl-main" style="font-weight: 700; color: #0F172A; {_sticky_left_style("#F1F5F9")}">{idx_name}</td>'
            )
            row_month_vals = [kpi_df.loc[idx_name, mp] for mp in month_only_kpi_cols] if month_only_kpi_cols else list(kpi_df.loc[idx_name].values)

            for p_idx, p in enumerate(kpi_periods):
                v = kpi_df.loc[idx_name, p]
                if pd.isna(v):
                    s = ""
                elif idx_name.startswith("T%"):
                    s = f"{v * 100:.0f}%"
                else:
                    s = f"{v:.2f}"
                bg_cell = "#E2E8F0" if p in grey_cols else _kpi_cond_color(idx_name, v, row_month_vals)
                st_r = _sticky_right_single(p_idx, n_kpi_p, bg_cell)
                html.append(f'<td class="kpi-col" style="background-color: {bg_cell}; {st_r}">{s}</td>')
            html.append("</tr>")

        html.append("</tbody></table></div>")

    # 3. UZKRĀJOŠO RĀDĪTĀJU TABULA
    if "cum" in sections and show_cumulative:
        cum_df, cum_periods, _ = compute_cumulative_toc_df(amounts_df, fy_start_month=fy_start_month)
        html.append(f'<div class="toc-sec-heading">{title_cum}</div>')
        html.append(f'<div class="{wrap_cls}"><table class="{tbl_cls}" style="{main_tbl_style}">{main_colgroup}<thead><tr>')
        html.append(f'<th class="th-lbl" style="{_sticky_left_style("#E2E8F0")}">Uzkrājošais rādītājs</th>')
        for p_idx, p in enumerate(periods):
            if p in cum_periods:
                html.append(f'<th class="th-val">{p}</th><th class="th-pct">%</th>')
            else:
                st_r = _sticky_right_single(p_idx, n_per, "#E2E8F0")
                html.append(
                    f'<th colspan="2" style="background-color: #E2E8F0; color: #0F172A; border-top: 2px solid #0F172A !important; '
                    f'border-bottom: 2px solid #0F172A !important; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; {st_r}">{p}</th>'
                )
        html.append("</tr></thead><tbody>")

        s_row_label = cum_df.index[0] if len(cum_df.index) > 0 else None
        cum_label_fills = {
            "S (uzkrājošais)": FILLS["S"][0],
            "TVC (uzkrājošais)": FILLS["TVC"][0],
            "T (uzkrājošais)": FILLS["T"][0],
            "NP (uzkrājošais)": FILLS["NP"][0],
        }

        for idx_c, c_name in enumerate(cum_df.index):
            tr_cls = ' class="thick-bottom"' if idx_c == len(cum_df.index) - 1 else ""
            lbl_bg_css = f"#{cum_label_fills.get(c_name, 'F1F5F9')}"
            is_np_cum = c_name.startswith("NP")

            html.append(f'<tr{tr_cls} style="background-color: #FFFFFF; color: #0F172A; font-weight: 400;">')
            html.append(
                f'<td class="lbl-main" style="font-weight: 700; color: #0F172A; {_sticky_left_style(lbl_bg_css)}">{c_name}</td>'
            )

            for p_idx, p in enumerate(periods):
                if p in cum_df.columns:
                    val_c = cum_df.loc[c_name, p]
                    s_c = cum_df.loc[s_row_label, p] if s_row_label else np.nan
                    pct_c = (val_c / s_c) if (s_c and not pd.isna(s_c) and s_c != 0) else np.nan
                    val_s = fmt_num(val_c)
                    pct_s = fmt_pct_int(pct_c)

                    if is_np_cum:
                        month_np_val = float(amounts_df.loc["NP", p]) if "NP" in amounts_df.index and p in amounts_df.columns else val_c
                        np_bg = "#D4EFDF" if (month_np_val >= 0 and val_c >= 0) else "#FADBD8"
                    else:
                        np_bg = "#FFFFFF"

                    html.append(
                        f'<td class="val-col" style="background-color: {np_bg}; color: #0F172A; font-weight: 400;">{val_s}</td>'
                        f'<td class="pct-col" style="background-color: {np_bg}; color: #0F172A; font-weight: 400;">{pct_s}</td>'
                    )
                else:
                    last_p = cum_periods[-1] if cum_periods else None
                    if last_p and ("YTD" in str(p).upper() or "KOPĀ" in str(p).upper()) and "AVG" not in str(p).upper():
                        v_ytd = cum_df.loc[c_name, last_p]
                        ytd_bg = ("#D4EFDF" if v_ytd >= 0 else "#FADBD8") if is_np_cum else "#F8F9F9"
                        st_r = _sticky_right_single(p_idx, n_per, ytd_bg)
                        html.append(
                            f'<td colspan="2" style="text-align: right; padding: 4px 6px; background-color: {ytd_bg}; color: #0F172A; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; font-weight: 400; {st_r}">{fmt_num(v_ytd)}</td>'
                        )
                    elif last_p and "AVG" in str(p).upper() and len(cum_periods) > 0:
                        v_avg = cum_df.loc[c_name, last_p] / len(cum_periods)
                        avg_bg = ("#D4EFDF" if v_avg >= 0 else "#FADBD8") if is_np_cum else "#F8F9F9"
                        st_r = _sticky_right_single(p_idx, n_per, avg_bg)
                        html.append(
                            f'<td colspan="2" style="text-align: right; padding: 4px 6px; background-color: {avg_bg}; color: #0F172A; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; font-weight: 400; {st_r}">{fmt_num(v_avg)}</td>'
                        )
                    else:
                        st_r = _sticky_right_single(p_idx, n_per, "#FFFFFF")
                        html.append(f'<td colspan="2" style="background-color: #FFFFFF; border-left: 2px solid #0F172A !important; border-right: 2px solid #0F172A !important; {st_r}"></td>')
            html.append("</tr>")

        html.append("</tbody></table></div>")

    return "".join(html)


def render_aligned_extra_module_table_html(
    title: str,
    header_lbl: str,
    periods: list[str],
    rows_spec: list[dict],
    freeze_sides: bool = False,
    sync_scroll: bool = True,
) -> str:
    n_per = max(len(periods), 1)
    lbl_w_px = 360 if n_per <= 5 else 230
    use_freeze_left = bool(freeze_sides or n_per > 5)
    use_freeze_right = bool(freeze_sides and n_per >= 4)
    m_pair_w = 116
    sum_pair_w = 126

    if use_freeze_left:
        cols_html = [f'<col style="width: {lbl_w_px}px;">']
        for p_i in range(n_per):
            w_c = sum_pair_w if p_i >= n_per - 2 else m_pair_w
            cols_html.append(f'<col style="width: {w_c}px;">')
        min_total_px = lbl_w_px + max(n_per - 2, 0) * m_pair_w + min(n_per, 2) * sum_pair_w
        w_rule = f"width: {min_total_px}px;" if use_freeze_right else f"width: 100%; min-width: {min_total_px}px;"
        tbl_style = f"{w_rule} table-layout: fixed;"
    else:
        cols_html = [f'<col style="width: {lbl_w_px}px;">'] + ['<col style="width: 100%;">'] * n_per
        tbl_style = "width: 100%; table-layout: fixed;"

    colgroup = "<colgroup>" + "".join(cols_html) + "</colgroup>"
    tbl_cls = "toc-unified toc-freeze" if use_freeze_left else "toc-unified"
    wrap_cls = "toc-table-wrap toc-sync-scroll" if sync_scroll else "toc-table-wrap"

    def _st_left(bg: str) -> str:
        if not use_freeze_left:
            return f"background-color: {bg};"
        return f"position: sticky; left: 0; z-index: 5; background-color: {bg}; box-shadow: 2px 0 4px rgba(0,0,0,0.12);"

    def _st_right(p_idx: int, bg: str) -> str:
        if not use_freeze_right or p_idx < n_per - 2:
            return ""
        if p_idx == n_per - 1:
            return f"position: sticky; right: 0px; z-index: 5; background-color: {bg};"
        return f"position: sticky; right: {sum_pair_w}px; z-index: 5; background-color: {bg}; box-shadow: -3px 0 6px rgba(0,0,0,0.15);"

    parts = [
        f'<div class="toc-sec-heading">{title}</div>',
        f'<div class="{wrap_cls}"><table class="{tbl_cls}" style="{tbl_style}">{colgroup}<thead><tr>',
        f'<th class="th-lbl" style="{_st_left("#E2E8F0")}">{header_lbl}</th>',
    ]
    for p_idx, p in enumerate(periods):
        parts.append(f'<th class="th-kpi" style="background-color: #E2E8F0; {_st_right(p_idx, "#E2E8F0")}">{p}</th>')
    parts.append("</tr></thead><tbody>")

    for r_idx, r in enumerate(rows_spec):
        is_last = r_idx == len(rows_spec) - 1
        tr_cls = ' class="thick-bottom"' if is_last else ""
        bg = r.get("bg", "#FFFFFF")
        fw = "700" if r.get("bold") else "400"
        lbl_cls = "lbl-main" if r.get("bold") else "lbl-sub"
        parts.append(f'<tr{tr_cls} style="background-color: {bg}; color: #0F172A; font-weight: {fw};">')
        parts.append(f'<td class="{lbl_cls}" style="font-weight: {fw}; {_st_left(bg)}">{r["label"]}</td>')
        vals = r.get("values", {})
        for p_idx, p in enumerate(periods):
            v_str = vals.get(p, "")
            parts.append(f'<td class="kpi-col" style="background-color: {bg}; font-weight: {fw}; {_st_right(p_idx, bg)}">{v_str}</td>')
        parts.append("</tr>")

    parts.append("</tbody></table></div>")
    return "".join(parts)


# ------------------------------------------------------------------ PLAŠA SADAĻA: PAR THRUVIA, INSTRUKCIJA UN 17 BUJ
def render_about_and_help_page(is_public_view: bool = False) -> None:
    if is_public_view:
        top_b1, _ = st.columns([1.2, 4.8], vertical_alignment="center")
        with top_b1:
            if st.button("← Atpakaļ uz pieslēgšanos", use_container_width=True, key="pub_about_back"):
                st.session_state.public_view = "login"
                st.rerun()

    st.subheader("Par THRUVIA — Metodoloģija, Instrukcija un BUJ")
    st.caption(
        "Pilnvērtīgs ceļvedis uzņēmumu vadītājiem un komandām: kā darbojas TOC Caurlaidības grāmatvedība, "
        "kā lietot THRUVIA, Ventiļu sistēmu, Investīciju un Noliktavas atlikumu uzskaiti."
    )

    if is_public_view:
        cta_l, cta_r = st.columns([2.6, 1.4], vertical_alignment="center")
        with cta_l:
            st.info(
                "Iesniedziet sava uzņēmuma PZA struktūras pārbaudei (maksājat tikai pēc mūsu apstiprinājuma) "
                "vai izmēģiniet THRUVIA interaktīvajā Demo versijā 5 dienas bez maksas."
            )
        with cta_r:
            if st.button("Reģistrēties", key="pub_about_cta_top", type="primary", use_container_width=True):
                st.session_state.public_view = "register"
                st.rerun()

    tab_about, tab_guide, tab_faq, tab_legal = st.tabs(
        [
            "Par THRUVIA un TOC",
            "Detalizēta instrukcija (8 soļi)",
            "Biežāk uzdotie jautājumi (17)",
            "Juridiskie noteikumi & Privātums",
        ]
    )

    with tab_about:
        with st.container(border=True):
            st.markdown("#### 1. Kāpēc ar esošiem grāmatvedības datiem nepietiek labu vadības lēmumu pieņemšanai?")
            st.markdown(
                """
                Grāmatvedībā uzkrāj vēsturiskus datus, kurus tā interpretē un pārveido nodokļu un citu atskaišu vajadzībām. Bet tai nav metodes šo datu interpretācijai tieši šodienas efektīvāko vadības lēmumu pieņemšanai, kā arī rītdienas prognozēm.

                * **Tradicionālā pašizmaksas aprēķināšana** mākslīgi sadala fiksētās izmaksas (algas, nomu, elektrību) pa atsevišķiem produktiem. Tas bieži noved pie kļūdainiem secinājumiem — piemēram, atteikšanās no pasūtījuma, kas patiesībā uzņēmumam nestu tīru naudu.
                * **Desmitiem grāmatvedības rindu** sajauc vienā katlā tiešās pārdošanas izmaksas, algas, administrāciju, nolietojumu un vienreizējus pirkumus.
                * **PZA parāda tikai pagātni**, bet neatbild uz jautājumu: *"Kas notiks ar mūsu peļņu, ja pacelsim cenas par 5%, nolīgsim papildus darbiniekus vai palaidīsim ražošanā jaunu produktu?"*

                Ir saprotams, kāpēc lielai daļai no uzņēmumu vadības komandas nav vēlmes lasīt grāmatvedības atskaites un vēl vairāk sagaidīt no tām racionālas idejas par turpmāko attīstību.

                **THRUVIA** ir izveidots tieši tam, lai dotu vadības komandas speciālistiem iespēju jebkurā brīdi pašiem, bez papildus datiem un aprēķiniem, redzēt viņu biznesa attīstību dinamikā, kādas un kāpēc novirzes no plānotā ir. THRUVIA arī dod iespēju dažu stundu (vai minūšu) laikā modelēt vairākus desmitus attīstības scenāriju un tūlīt redzēt, kādus finansiālus rezultātus tie var dot. Sistēma arī dod iespēju pieprasīt Virtuālā eksperta komentārus un paskaidrojumus katram no risinājumiem.
                """
            )

        with st.container(border=True):
            st.markdown("#### 2. Kas ir TOC (Ierobežojumu teorija) un Caurlaidības grāmatvedība?")
            st.markdown(
                """
                **Ierobežojumu teorija (*Theory of Constraints — TOC*)**, ko radīja Dr. Eli Goldrats, raugās uz uzņēmumu kā uz **vienotu ķēdi** — tās stiprumu vienmēr nosaka vājākais posms (sistēmas ierobežojums), un uzņēmuma galvenais finanšu mērķis ir **pelnīt naudu šodien un nākotnē**.

                TOC finanšu metode — **Caurlaidības grāmatvedība (*Throughput Accounting — TA*)** — atsakās no mākslīgas pašizmaksas sadalīšanas un visu uzņēmuma naudas plūsmu sakārto **3 pamatmēros (`T`, `OE`, `I`)**, ko iegūst no 5 vienkāršām rindām:
                """
            )
            c1, c2, c3 = st.columns(3)
            with c1:
                st.info(
                    "**S — Ieņēmumi (Sales)**  \n"
                    "Visa nauda, kas ienāk sistēmā no klientiem par pārdotajām precēm vai pakalpojumiem."
                )
            with c2:
                st.warning(
                    "**TVC — Pilnībā mainīgās izmaksas (*Truly Variable Costs*)**  \n"
                    "Tikai tie izdevumi, kas ir saistīti tieši **1:1 ar konkrēto produktu pārdošanu**: izejvielas, preces tālākpārdošanai, iepakojums un tiešā piegāde klientam."
                )
            with c3:
                st.error(
                    "**OE — Uzturēšanas izmaksas**  \n"
                    "Visa nauda, kas jāmaksā attiecīgā laika periodā, lai uzņēmums darbotos un spētu pārvērst izejvielas pārdošanā: **algas**, pārdošanas komisijas, telpu īre un uzturēšana, mārketings, IT un administrācija."
                )

            st.markdown(
                """
                No šiem trim lielumiem automātiski rodas divi svarīgākie ikmēneša rezultāti:
                * **T = S − TVC — Caurlaidība (*Throughput*):** ātrums, kādā uzņēmums ģenerē jaunu naudu pēc pilnībā mainīgo izmaksu apmaksas. Tieši no ģenerētā **T** tiek segtas visas uzturēšanas izmaksas (**OE**) un radīta peļņa.
                * **NP = T − OE — TOC Neto peļņa (*Net Profit*):** uzņēmuma reālais operatīvais darbības rezultāts (bez virtuālām grāmatvedības pozīcijām kā nolietojums vai uzkrājumi).
                * **I — Investīcijas un Noliktava (*Investment*):** nauda, kas ir iesaldēta sistēmā — gan kapitālieguldījumi/iekārtas (**Investīcijas**), gan preces un izejvielas plauktos (**Noliktavas atlikumi** TVC vērtībā).
                """
            )

            st.markdown("##### Vienkāršs skaitlisks piemērs (kāpēc TOC maina domāšanu)")
            st.markdown(
                """
                Iedomājieties uzņēmumu, kuram mēnesī:
                * **S (Ieņēmumi)** = `100 000 €`
                * **TVC (Pilnībā mainīgās izmaksas — 40%)** = `40 000 €`
                * **T (Caurlaidība)** = `100 000 − 40 000` = **`60 000 €`** (`T% = 60%`)
                * **OE (Algas, telpas, mārketings, IT)** = `50 000 €`
                * **NP (TOC Neto peļņa)** = `60 000 − 50 000` = **`10 000 €`**, Produktivitāte **`PR = 60 000 / 50 000 = 1.20`**

                Tagad pieņemsim, ka izdodas **palielināt pārdošanu par +10%** (par `+10 000 €`) bez papildu algām vai telpām:
                * Pilnībā mainīgās izmaksas (TVC) pieaug tikai par `+4 000 €`, tātad Caurlaidība **T** pieaug par `+6 000 €`.
                * Tā kā lūzuma punkts (`T = OE`) jau ir sasniegts, **visi +6 000 € nonāk tieši tīrajā peļņā NP** — peļņa pieaug no `10 000 €` uz **`16 000 €`** (**+60% peļņas lēciens** no tikai +10% apgrozījuma pieauguma!).

                THRUVIA tabulās var redzēt gan katra mēneša (perioda) rezultātus, gan zemāk uzkrājošos rādītājus. Tas ir svarīgi, jo **mēneši reālos uzņēmumos svārstās un daudziem ir izteikta sezonalitāte** — uzkrājošie rādītāji ļauj neaizmiglot skatu ar viena izcila vai vāja mēneša rezultātu un redzēt patieso gada dinamiku.
                """
            )

        with st.container(border=True):
            st.markdown("#### 3. Galvenie vadības rādītāji (RATIO) un ko tie pasaka vadītājam")
            r1, r2 = st.columns(2)
            with r1:
                st.markdown(
                    """
                    * **PR = T / OE (Produktivitāte):** cik eiro Caurlaidības uzņēmums rada uz katru 1 € uzturēšanas izmaksu.
                      * `< 1.00` *(sarkans)* — zaudējumi, Caurlaidība nesedz izmaksas;
                      * `1.00 – 1.14` *(dzeltens)* — izmaksas tiek segtas, bet drošības rezerve ir maza;
                      * `≥ 1.15` *(zaļš)* — veselīga, stabila peļņas zona.
                    * **T% = T / S (Caurlaidības īpatsvars):** cik procentu no apgrozījuma paliek uzņēmumā pēc TVC.
                    """
                )
            with r2:
                st.markdown(
                    """
                    * **Eiro Sales / Eiro algas** *(kopā, administrācija, strādnieki)*: parāda, cik eiro pārdošanas nes katrs algās iztērētais eiro.
                    * **ROI = NP / I (Atdeve no investīcijām):** kad ieslēdzat Investīciju un/vai Noliktavas moduļus, redzat atdevi no sistēmā ieguldītās naudas.
                    * **Krājumu dienas:** cik pārdošanas dienām pietiek noliktavā iesaldētās naudas.
                    """
                )

        with st.container(border=True):
            st.markdown("#### 4. Trīs ieslēdzamie THRUVIA vadības moduļi (augšējā izvēlnē `Moduļi`)")
            m1, m2, m3 = st.columns(3)
            with m1:
                st.markdown(
                    "**1. Ventiļu sistēma (OE limiti)**  \n"
                    "Uzņēmuma tēriņiem var uzlikt mēneša griestus (*ventiļus*) pa katru OE pozīciju (arī uz priekšu nākamajiem mēnešiem). "
                    "Galvenajā tabulā skaitļi iekrāsojas **tumši zaļi** (normā) vai **sarkani** (pārsniegts), un, uzbraucot ar kursoru, redzat limitu, faktu, starpību un procentus."
                )
            with m2:
                st.markdown(
                    "**2. Investīcijas (I — ārpus OE)**  \n"
                    "Lieli vienreizēji ieguldījumi (iekārtas, attīstība, CAPEX) pēc TOC nedrīkst kropļot ikmēneša OE. "
                    "Atdaliet investīciju kontus no PZA un pievienojiet CAPEX pirkumus atsevišķi, redzot tos uzreiz zem galvenās tabulas."
                )
            with m3:
                st.markdown(
                    "**3. Noliktavas atlikumi (I)**  \n"
                    "Pēc noklusējuma rēķina **S − TVC un izlīdzinošo rādītāju no perioda sākuma**, vienlaikus dodot iespēju ievadīt precīzus atlikumus manuāli vai no ERP Excel/CSV faila."
                )

    with tab_guide:
        st.markdown("#### Pilna THRUVIA lietošanas instrukcija (8 soļi)")
        steps_guide = [
            (
                "1. solis — Reģistrācija, PZA pārbaude un apmaksa tikai pēc apstiprināšanas",
                f"""
                * Reģistrējoties varat uzreiz iesniegt sava uzņēmuma PZA failu struktūras pārbaudei (kamēr pārbaudām, variet izpētīt Demo versiju) vai sākt ar 5 dienu Demo.
                * **Mūsu TOC speciālists pārbauda un apstiprina jūsu PZA struktūru** — tikai pēc apstiprināšanas jums atveras apmaksas solis (pirmreizējā uzstādīšana `{billing_cfg['setup_fee_eur']} €` + abonements `{billing_cfg['monthly_price_eur']} €/mēn.`), pēc kura iegūstat pilnu piekļuvi savam PZA un visai aplikācijai.
                """,
            ),
            (
                "2. solis — Divu daļu interaktīvā apmācība (pieejama arī maksas versijā)",
                """
                * **1. Pamatapmācība (6 soļi):** darba periods, Galvenā TOC tabula, Produktivitāte, Uzkrājošie rādītāji (sezonalitātes analīze), Grafiki & Virtuālais eksperts, Scenāriju simulācija.
                * **2. Papildu apmācība (4 soļi):** Moduļi (Ventiļi, Investīcijas, Noliktava), Kontu struktūra (1/2 un 2/2), MI Asistents un Klientu atbalsts.
                * Abas apmācības jebkurā brīdī var atkārtot uz saviem datiem caur **`Profils`**.
                """,
            ),
            (
                "3. solis — Galvenais Pārskats, sinhronā ritināšana un PDF eksports",
                """
                * **Aktīvais darba periods** darbojas vienoti Pārskatā un Scenāriju simulācijā, un visās tabulās un grafikos ir skaidri norādīts konkrētais periods.
                * Bīdot pa labi vai pa kreisi jebkuru tabulu, visas pārējās tabulas sinhroni bīdās līdzi.
                * Poga **Lejupielādēt PDF** sagatavo profesionālu A4 pārskatu ar THRUVIA un jūsu uzņēmuma nosaukumu.
                """,
            ),
            (
                "4. solis — Kontu struktūra un TOC atbilstības kontrole",
                """
                * Sadaļā **Kontu struktūra** redzat katru PZA kontu ar tā mēnešu summām un varat pārvietot kontus, apvienot, izveidot vai pārdēvēt apakšgrupas.
                * Mainot lielo TOC grupu (`S`, `TVC`, `OE`), sistēma brīdina par atbildību un iesaka pārliecināties pie **Asistenta**.
                """,
            ),
            (
                "5. solis — Scenāriju simulācija un Jauns produkts / projekts",
                """
                * Modelējiet izmaiņas tekstā/balsī vai tabulā (`%` un `+/- €`), pievienojiet **Jaunu produktu / projektu** atsevišķās rindās un saglabājiet scenāriju arhīvā.
                """,
            ),
            (
                "6. solis — Moduļi (`Moduļi` augšējā rīkjoslā): Ventiļi, Investīcijas, Noliktava",
                """
                * **Ventiļi:** saplānojiet OE limitus esošajiem un nākotnes mēnešiem; ieslēdzot **Ventiļi tabulā**, OE cipari iekrāsojas tumši zaļi (normā) vai sarkani (pārsniegts).
                * **Investīcijas (I):** atdaliet CAPEX no OE un skatiet uzreiz zem galvenās tabulas.
                * **Noliktava (I):** 1 kompakta rinda zem galvenās tabulas (S − TVC izlīdzinošais no perioda sākuma, vai manuāli/ERP).
                """,
            ),
            (
                "7. solis — Jaunu mēnešu pievienošana (līdz 3 PZA mēnesī)",
                f"""
                * Turpmāk katru mēnesi sadaļā **`+ Jauns PZA`** augšupielādējiet jauno PZA un izvēlieties pievienot jaunos mēnešus klāt pārbaudītajai struktūrai (limits: līdz **{MAX_PZA_PER_MONTH} PZA mēnesī** vienam uzņēmuma abonementam).
                """,
            ),
            (
                "8. solis — Virtuālā eksperta ieteikumi, Izmaiņu vēsture un Klientu atbalsts",
                """
                * Pārskata apakšā spiediet **Pieprasīt virtuālā eksperta ieteikumus**, lai saņemtu realizācijas (`S`) mērķus pie jūsu faktiskā `T%`.
                * Zem **`Profils`** pieejama **Izmaiņu vēsture** un **Klientu atbalsts** (tieša saziņa ar izstrādātāju vai sūdzības iesniegšana).
                """,
            ),
        ]
        for st_title, st_body in steps_guide:
            with st.container(border=True):
                st.markdown(f"##### {st_title}")
                st.markdown(st_body)

    with tab_faq:
        st.markdown("#### A. TOC metodoloģija un rādītāji")
        with st.expander("1. Kāpēc darba algas, pārdošanas komisijas un komunālie maksājumi ir pie OE, nevis pie TVC?"):
            st.markdown(
                "TOC Caurlaidības grāmatvedībā pie **TVC (pilnībā mainīgajām izmaksām)** liek tikai tās izmaksas, kas rodas tieši 1:1 par katru pārdoto vienību "
                "(izejvielas, preces pārdošanai, iepakojums un tiešā piegāde klientam). Darba algas, pārdošanas komisijas, telpu noma, elektrība un IT gandrīz vienmēr ir **OE**."
            )
        with st.expander("2. Kāpēc THRUVIA Neto peļņa (NP) var atšķirties no PZA peļņas grāmatvedībā?"):
            st.markdown(
                "Oficiālajā PZA iekļauj nolietojumu (amortizāciju), uzkrājumus vai vienreizējus investīciju pirkumus. "
                "THRUVIA parāda reālo operatīvo darbības rezultātu (**NP = T − OE**), bet *Kontrole: Salīdzinājums ar PZA* uzrāda precīzu starpību."
            )
        with st.expander("3. Kāpēc ir svarīgi skatīties Uzkrājošos rādītājus?"):
            st.markdown(
                "Reālā biznesā mēneši stipri svārstās un daudziem uzņēmumiem ir izteikta sezonalitāte (piem., klusāki ziemas vai vasaras mēneši un lieli iepirkumi pirms sezonas). "
                "Uzkrājošā tabula summē rezultātus no finanšu gada sākuma un parāda uzņēmuma patieso kopējo tendenci."
            )
        with st.expander("4. Kā pareizi lasīt produktivitātes koeficientu PR = T / OE?"):
            st.markdown(
                "**PR < 1.00** *(sarkans)* — zaudējumi; **1.00–1.14** *(dzeltens)* — peļņa ar nelielu rezervi; **≥ 1.15** *(zaļš)* — veselīga, noturīga produktivitāte."
            )
        with st.expander("5. Vai drīkstu pats pārvietot kontus starp S, TVC un OE?"):
            st.markdown(
                "Jā, taču nepareiza pozīcijas pārvietošana izkropļos Caurlaidību (`T%`) un simulācijas. Pirms lielās grupas maiņas vienmēr pajautājiet **Asistentam**."
            )

        st.markdown("#### B. Ventiļu sistēma, Investīcijas un Noliktava")
        with st.expander("6. Kā Ventiļi izskatās Galvenajā finanšu tabulā?"):
            st.markdown(
                "Ieslēdzot slēdzi **Ventiļi tabulā**, OE cipari iekrāsojas **tumši zaļi** (limits ievērots) vai **sarkani** (pārsniegts). "
                "Uzbraucot ar kursoru uz cipara, parādās īss kopsavilkums: Ventilis, Fakts, Starpība un Procenti."
            )
        with st.expander("7. Vai Ventiļu limitus var salikt uz priekšu nākamajiem mēnešiem?"):
            st.markdown(
                "**Jā.** Cilnē **Ventiļi (OE limiti)** pievienojiet `+3`, `+6` vai `+12` mēnešus uz priekšu un saplānojiet limitus."
            )
        with st.expander("8. Kāpēc Investīcijas (I) ir atdalītas no OE tabulas?"):
            st.markdown(
                "Liels vienreizējs pirkums (iekārta, IT projekts) OE tabulā radītu mākslīgus zaudējumus. Pēc TOC investīcijas tiek atdalītas rādītājā **I** un izmantotas **ROI = NP / I** aprēķinam."
            )
        with st.expander("9. Kā darbojas Noliktavas atlikumi (S − TVC izlīdzinošais, manuālā ievade un ERP)?"):
            st.markdown(
                "Pēc noklusējuma noliktava aprēķina **S − TVC un izlīdzinošo vidējo no perioda sākuma**, rādot 1 tīru rindu zem galvenās tabulas. "
                "Vajadzības gadījumā var pārslēgties uz **Manuālo ievadi** (Izejvielas, WIP, Gatavā produkcija) vai **ERP Excel/CSV failu**."
            )
        with st.expander("10. Kur var redzēt, kurš un kad mainīja limitus, noliktavu vai kontu grupas?"):
            st.markdown("Sadaļā **`Profils → Izmaiņu vēsture`** ar datumu, laiku, lietotāju, veco/jauno vērtību un CSV eksportu.")

        st.markdown("#### C. Darbs ar PZA, PDF eksports un limiti")
        with st.expander("11. Kāpēc pārskatu var lejupielādēt tikai PDF formātā (bez Excel)?"):
            st.markdown(
                "Profesionāls PDF pārskats nodrošina tīru, nemaināmu vadības prezentācijas formātu ar THRUVIA un klienta uzņēmuma rekvizītiem, vienlaikus aizsargājot platformas aprēķinu metodoloģiju."
            )
        with st.expander("12. Cik PZA failus drīkst pievienot mēnesī?"):
            st.markdown(
                f"Viens uzņēmuma abonements paredz līdz **{MAX_PZA_PER_MONTH} PZA failu augšupielādēm kalendārajā mēnesī** (pietiekami ikmēneša datu pievienošanai un labojumiem)."
            )
        with st.expander("13. Vai varu atkārtot apmācību vai apskatīt Demo arī maksas versijā?"):
            st.markdown("**Jā.** Zem **`Profils`** jebkurā brīdī pieejama gan **1. Pamatapmācība**, gan **2. Papildu apmācība** (uz saviem datiem) un **Demo piemērs**.")
        with st.expander("14. Kur varu iesniegt sūdzību vai sazināties ar izstrādātāju?"):
            st.markdown("Atveriet **`Profils → Klientu atbalsts`** (vai pogu *Atbalsts* augšējā joslā) un nosūtiet pieteikumu tieši THRUVIA komandai.")

        st.markdown("#### D. Drošība, PZA apstiprināšana un Abonements")
        with st.expander("15. Kad man jāveic apmaksa?"):
            st.markdown(
                "Jūs vispirms iesniedzat sava uzņēmuma PZA failu struktūras pārbaudei (vai izmēģināt 5 dienu Demo). "
                "Tiklīdz mūsu speciālists pārbauda un **apstiprina jūsu PZA struktūru**, atveras apmaksas logs — pēc apmaksas uzreiz saņemat piekļuvi savam PZA un visai sistēmai."
            )
        with st.expander("16. Vai mani finanšu dati ir drošībā un vai tie tiek izmantoti MI apmācībai?"):
            st.markdown("Dati glabājas šifrētā, izolētā profilā. Klientu identificējamie finanšu dati nekad netiek izmantoti MI modeļu apmācībai.")
        with st.expander("17. Kā var atcelt abonementu?"):
            st.markdown("Jebkurā brīdī sadaļā **Profils → Uzstādījumi un Abonements** vai rakstot uz `info@b4b.lv`.")

    with tab_legal:
        render_legal_documents_tabs()

    if is_public_view:
        st.markdown("---")
        _, c_mid, _ = st.columns([1.2, 1.6, 1.2])
        with c_mid:
            if st.button("Reģistrēties THRUVIA", key="pub_about_cta_bottom", type="primary", use_container_width=True):
                st.session_state.public_view = "register"
                st.rerun()


knowledge_file = None
for fname in ["toc_knowledge.txt", "toc_knowledge.md", "knowledge.txt"]:
    if Path(fname).exists():
        knowledge_file = Path(fname).read_text(encoding="utf-8")
        break

S = st.session_state

for c_key, (c_lbl, c_mc) in S.get("custom_subgroups", {}).items():
    register_custom_subgroup(c_key, c_lbl, c_mc)


# ------------------------------------------------------------------ MODERNS BIZNESA UI DIZAINS (LIELĀKS FONTS, IZTEIKTĀKAS POGAS, VIENOTAIS APMĀCĪBAS RĀMIS)
is_expanded_asist = bool(S.get("assistant_expanded", False))
pop_min_w = "600px" if is_expanded_asist else "390px"
pop_max_w = "660px" if is_expanded_asist else "430px"

st.markdown(
    f"""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {{
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
    }}
    [data-testid="stSidebar"], [data-testid="collapsedControl"] {{
        display: none !important;
    }}
    .block-container {{
        padding-top: 2.1rem !important;
        padding-bottom: 2.5rem !important;
        max-width: 97% !important;
    }}
    div[data-testid="InputInstructions"] {{
        display: none !important;
    }}
    /* Lielāks fonts un izteiktākas pogas visur, kur klientam jāspiež */
    button[kind="primary"], [data-testid="baseButton-primary"] {{
        background-color: #2563EB !important;
        border-color: #2563EB !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        font-size: 14.5px !important;
        min-height: 42px !important;
        padding: 0.48rem 1rem !important;
        border-radius: 9px !important;
        box-shadow: 0 2px 6px rgba(37, 99, 235, 0.25) !important;
    }}
    button[kind="primary"]:hover, [data-testid="baseButton-primary"]:hover {{
        background-color: #1D4ED8 !important;
        border-color: #1D4ED8 !important;
    }}
    button[kind="secondary"], [data-testid="baseButton-secondary"], [data-testid="stPopover"] > button {{
        border-radius: 9px !important;
        font-weight: 600 !important;
        font-size: 14px !important;
        min-height: 41px !important;
        padding: 0.45rem 0.9rem !important;
    }}
    div[data-testid="stPopoverBody"] {{
        min-width: {pop_min_w} !important;
        max-width: {pop_max_w} !important;
        font-size: 13.5px !important;
        line-height: 1.48 !important;
    }}
    div.sticky-nav-marker {{ display: none !important; }}
    div[data-testid="stElementContainer"]:has(div.sticky-nav-marker),
    div.element-container:has(div.sticky-nav-marker) {{
        display: none !important; margin: 0 !important; padding: 0 !important; height: 0 !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) {{
        position: sticky !important;
        top: 1.9rem !important;
        z-index: 999 !important;
        background-color: #111827 !important;
        border: 1px solid #334155 !important;
        border-radius: 13px !important;
        padding: 13px 18px 14px 18px !important;
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.24) !important;
        margin-bottom: 18px !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) button {{
        font-size: 14.5px !important;
        font-weight: 600 !important;
        min-height: 43px !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) button[kind="secondary"],
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) [data-testid="stPopover"] > button {{
        background-color: #1F2937 !important;
        color: #F8FAFC !important;
        border: 1px solid #475569 !important;
    }}
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) button[kind="secondary"]:hover,
    div[data-testid="stVerticalBlock"] > div:has(div.sticky-nav-marker) [data-testid="stPopover"] > button:hover {{
        background-color: #374151 !important;
        border-color: #64748B !important;
    }}
    /* VIENOTAIS APMĀCĪBAS RĀMIS (APVIENO TEKSTU + TABULU/GRAFIKU + POGAS APAKŠĀ VIENĀ ZILĀ RĀMĪ) */
    div.tut-unified-marker, div.tut-dim-marker {{ display: none !important; }}
    div[data-testid="stElementContainer"]:has(div.tut-unified-marker),
    div.element-container:has(div.tut-unified-marker),
    div[data-testid="stElementContainer"]:has(div.tut-dim-marker),
    div.element-container:has(div.tut-dim-marker) {{
        display: none !important; margin: 0 !important; padding: 0 !important; height: 0 !important;
    }}
    div[data-testid="stVerticalBlockBorderWrapper"]:has(div.tut-unified-marker),
    div[data-testid="stVerticalBlock"]:has(> div div.tut-unified-marker) {{
        border: 3px solid #2563EB !important;
        border-radius: 14px !important;
        background-color: #FFFFFF !important;
        padding: 16px 18px 16px 18px !important;
        box-shadow: 0 0 0 6px rgba(37, 99, 235, 0.16), 0 16px 38px rgba(15, 23, 42, 0.18) !important;
        margin: 10px 0 22px 0 !important;
        position: relative !important;
        z-index: 40 !important;
        opacity: 1 !important;
        filter: none !important;
    }}
    div[data-testid="stVerticalBlockBorderWrapper"]:has(div.tut-dim-marker),
    div[data-testid="stVerticalBlock"]:has(> div div.tut-dim-marker) {{
        opacity: 0.25 !important;
        filter: grayscale(0.45) brightness(0.92) !important;
        transition: opacity 0.25s ease !important;
    }}
    div[data-testid="stVerticalBlockBorderWrapper"]:has(div.tut-dim-marker):hover,
    div[data-testid="stVerticalBlock"]:has(> div div.tut-dim-marker):hover {{
        opacity: 0.65 !important;
    }}
    .tut-header-inner {{
        padding: 2px 4px 10px 4px;
        border-bottom: 1.5px solid #DBEAFE;
        margin-bottom: 12px;
        color: #0F172A !important;
    }}
    .tut-footer-sep {{
        border-top: 1.5px solid #DBEAFE;
        margin: 12px 0 10px 0;
    }}
    .tut-inline-step {{
        display: inline-block; background-color: #2563EB; color: #FFFFFF !important;
        font-size: 11.5px; font-weight: 700; padding: 3px 11px; border-radius: 6px;
        letter-spacing: 0.35px; margin-bottom: 6px;
    }}
    .tut-inline-title {{ font-size: 17px; font-weight: 800; color: #0F172A !important; margin: 2px 0 6px 0; }}
    .tut-inline-body {{ font-size: 14px; color: #1E293B !important; line-height: 1.58; }}
    .tut-inline-body ul {{ margin: 6px 0 2px 20px; padding: 0; }}
    .tut-inline-body li {{ margin-bottom: 4px; color: #1E293B !important; }}
    .top-brand-wrap {{
        display: flex; flex-direction: column; gap: 6px; padding-bottom: 4px;
    }}
    .top-brand-bar {{
        display: flex; align-items: center; gap: 10px; flex-wrap: wrap;
    }}
    .top-brand-title {{
        font-size: 20px; font-weight: 800; letter-spacing: 0.4px; margin: 0; color: #FFFFFF !important;
    }}
    .top-brand-sub {{
        font-size: 13px; color: #CBD5E1 !important;
    }}
    .top-brand-sub b {{ color: #F8FAFC !important; font-weight: 600; }}
    .nav-divider-line {{
        height: 1px; background-color: rgba(148, 163, 184, 0.22); margin: 5px 0 9px 0;
    }}
    .unsaved-pill {{
        background-color: #78350F; color: #FEF3C7; border: 1px solid #D97706;
        padding: 2px 8px; border-radius: 6px; font-size: 11.5px; font-weight: 600;
    }}
    .trial-pill {{
        background-color: #1E3A8A; color: #DBEAFE; border: 1px solid #3B82F6;
        padding: 2px 8px; border-radius: 6px; font-size: 11.5px; font-weight: 600;
    }}
    .demo-pill {{
        background-color: #334155; color: #E2E8F0; border: 1px solid #64748B;
        padding: 2px 8px; border-radius: 6px; font-size: 11.5px; font-weight: 600; letter-spacing: 0.4px;
    }}
    .status-tray {{
        display: flex; align-items: center; gap: 7px; flex-wrap: wrap; margin-top: 2px;
    }}
    .mod-chip {{
        display: inline-flex; align-items: center; gap: 5px;
        background-color: #1E293B; color: #E2E8F0 !important;
        border: 1px solid #334155; border-radius: 999px;
        padding: 2px 10px; font-size: 11.5px; font-weight: 600; line-height: 1.45;
    }}
    .mod-chip-alert {{
        background-color: rgba(220, 38, 38, 0.24); color: #FECACA !important;
        border: 1px solid #EF4444;
    }}
    .mod-dot {{
        width: 7px; height: 7px; border-radius: 50%; display: inline-block; flex-shrink: 0;
    }}
    .mod-dot-green {{ background-color: #22C55E; }}
    .mod-dot-red {{ background-color: #EF4444; }}
    .mod-dot-neutral {{ background-color: #94A3B8; }}
    .period-banner-pill {{
        display: inline-block; background-color: #EFF6FF; color: #1E3A8A !important;
        border: 1px solid #BFDBFE; border-radius: 8px; padding: 4px 12px;
        font-size: 13px; font-weight: 600; margin-bottom: 8px;
    }}
    h1, h2, h3, h4 {{
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
        letter-spacing: -0.3px;
    }}
    div[data-testid="stPopoverBody"] p,
    div[data-testid="stPopoverBody"] li,
    div[data-testid="stPopoverBody"] span {{
        font-size: 13.5px !important; line-height: 1.48 !important;
    }}
    .sim-col-header-s {{
        background-color: #FFF200; color: #0F172A !important; font-weight: 700;
        padding: 6px 12px; border-radius: 6px; margin-bottom: 6px; border-left: 5px solid #CA8A04; font-size: 13.5px;
    }}
    .sim-col-header-tvc {{
        background-color: #C55A11; color: #FFFFFF !important; font-weight: 700;
        padding: 6px 12px; border-radius: 6px; margin-bottom: 6px; border-left: 5px solid #7C2D12; font-size: 13.5px;
    }}
    .sim-col-header-oe {{
        background-color: #F4B183; color: #0F172A !important; font-weight: 700;
        padding: 6px 12px; border-radius: 6px; margin-bottom: 6px; border-left: 5px solid #C2410C; font-size: 13.5px;
    }}
    .disclaimer-urgent-box {{
        background-color: #FEF2F2; border: 1.5px solid #DC2626; border-left: 5px solid #DC2626;
        border-radius: 8px; padding: 12px 16px; color: #7F1D1D !important; margin-bottom: 14px; font-size: 13.5px; line-height: 1.5;
    }}
    .toc-caution-box {{
        background-color: #FFFBEB; border: 1.5px solid #D97706; border-left: 5px solid #D97706;
        border-radius: 8px; padding: 10px 14px; color: #78350F !important; margin-bottom: 12px; font-size: 13px; line-height: 1.5;
    }}
    .welcome-approved-box {{
        background-color: #ECFDF5; border: 1.5px solid #059669; border-left: 5px solid #059669;
        border-radius: 10px; padding: 16px 20px; margin-bottom: 14px; color: #064E3B !important;
    }}
    .crm-timeline-grid {{
        display: grid; grid-template-columns: repeat(auto-fit, minmax(175px, 1fr)); gap: 10px; margin: 10px 0 14px 0;
    }}
    .crm-meta-box {{
        background-color: rgba(148, 163, 184, 0.10); border: 1px solid rgba(148, 163, 184, 0.28);
        border-radius: 8px; padding: 9px 12px;
    }}
    .crm-meta-lbl {{ font-size: 11px; opacity: 0.72; text-transform: uppercase; letter-spacing: 0.4px; margin-bottom: 2px; }}
    .crm-meta-val {{ font-size: 13.5px; font-weight: 600; }}
    </style>
    """,
    unsafe_allow_html=True,
)


def build_global_diagnostic_context(profile_store: SupabaseProfileStore) -> str:
    parts = [f"Aktīvais uzņēmuma profils: {S.get('active_profile', 'Nav')}"]
    if S.get("is_demo_mode"):
        parts.append("REŽĪMS: Demo piemērs (SIA Baltic Metal — anonīms ražošanas uzņēmums ar sezonālām svārstībām un T% ~37–39%)")
    parts.append(f"Pašreizējā atvērtā sadaļa aplikācijā: {S.get('nav_page', 'overview')}")
    parts.append(f"Aktīvā atskaite: {S.get('loaded_report_meta', {}).get('report_name', 'Jauna atskaite')}")
    parts.append(
        f"Finanšu gada sākums: {S.get('fy_start_day', 1)}. {MONTH_NAMES_LV.get(S.get('fy_start_month', 1), 'Janvāris')}"
    )

    acc_snap: list[dict] = []
    if "cls_df" in S and S.cls_df is not None and not S.cls_df.empty and "analysis" in S and S.analysis is not None:
        acc_snap = build_account_details_snapshot(S.analysis.leaves, S.cls_df, S.analysis.ex.period_cols)
    elif S.get("loaded_account_details"):
        acc_snap = S.get("loaded_account_details") or []

    if acc_snap:
        by_sub: dict[str, list[str]] = {}
        for it in acc_snap:
            gk = normalize_group_key(it.get("group", "OE_OTHER"))
            sub_lbl = SUBGROUP_LABELS.get(gk, gk)
            m_code = get_main_code(gk)
            tot_v = float(it.get("total", 0.0))
            disp_v = tot_v if m_code == "S" else abs(tot_v)
            by_sub.setdefault(f"[{m_code}] {sub_lbl}", []).append(
                f"  • '{it.get('label')}' (PZA rinda #{it.get('row')}, ceļš: '{it.get('path') or 'Pamatlīmenis'}') -> Kopā periodā: {disp_v:,.0f} EUR"
            )
        sub_lines = [f"Apakšgrupa {sg} ({len(al)} konti):\n" + "\n".join(al) for sg, al in by_sub.items()]
        parts.append("\n--- KAS SLĒPJAS ZEM KATRAS APAKŠGRUPAS (PZA PAMATKONTI UN TO SUMMAS) ---\n" + "\n\n".join(sub_lines))
    elif not S.get("is_demo_mode"):
        saved_m = profile_store.list_saved_mappings()
        if saved_m:
            by_sub_db: dict[str, list[str]] = {}
            for m_row in saved_m:
                gk = normalize_group_key(m_row.get("toc_group", "OE_OTHER"))
                sub_lbl = SUBGROUP_LABELS.get(gk, gk)
                m_code = get_main_code(gk)
                by_sub_db.setdefault(f"[{m_code}] {sub_lbl}", []).append(
                    f"  • '{m_row.get('account_label')}' (PZA sadaļa: '{m_row.get('path_label') or 'Pamatlīmenis'}')"
                )
            sub_lines_db = [f"Apakšgrupa {k} ({len(v)} konti):\n" + "\n".join(v) for k, v in by_sub_db.items()]
            parts.append("\n--- KAS SLĒPJAS ZEM KATRAS APAKŠGRUPAS (NO PROFILA DATUBĀZES) ---\n" + "\n\n".join(sub_lines_db))

    if "result" in S and S.result is not None:
        res = S.result
        all_m = [c for c in res.amounts.columns if not ("YTD" in c or "AVG" in c or "KOPĀ" in c or "TOTAL" in c)]
        sel_m = [m for m in all_m if m in S.get("working_months_active", all_m)] or all_m
        parts.append(f"Konkrētais izvēlētais darba periods: {fmt_period_span(sel_m)}")
        parts.append("\n--- AKTĪVĀ THRUVIA (TA) TABULA (EUR) ---\n" + res.amounts.round(0).to_markdown())
        parts.append("\n--- PRODUKTIVITĀTES UN ATDEVES RĀDĪTĀJI (RATIO / KPI) ---\n" + res.kpi.round(3).to_markdown())

        ws_cfg = S.get("ws_cfg") or default_workspace_cfg()
        mods = ws_cfg.get("modules", {})
        active_mod_names = [k for k, v in mods.items() if v]
        parts.append(f"\nIeslēgtie papildmoduļi: {', '.join(active_mod_names) if active_mod_names else 'Nav ieslēgts neviens'}")

        if mods.get("valves") and sel_m:
            v_sum = compute_valves_summary(res.amounts, res.row_kinds, sel_m, ws_cfg.get("valves", {}))
            v_lines = [
                f"  • {r['OE pozīcija']}: Limits {fmt_num(r['Limits (€)'])} €, Fakts {fmt_num(r['Fakts (€)'])} €, Statuss: {r['Statuss']}"
                for r in v_sum["rows"] if r["has_limit"]
            ]
            if v_lines:
                parts.append(
                    f"--- VENTIĻU SISTĒMA (OE LIMITI, {fmt_period_span(sel_m)}) ---\n"
                    f"Kopējais limits: {fmt_num(v_sum['total_limit'])} €, Fakts: {fmt_num(v_sum['total_fact_limited'])} €, Pārsniegti: {v_sum['exceeded_count']}\n"
                    + "\n".join(v_lines)
                )

        if mods.get("investments") and sel_m:
            inv_pza_s, _ = compute_pza_investments_by_month(acc_snap, sel_m)
            man_invs = ws_cfg.get("investments", {}).get("manual", [])
            man_tot = sum(float(x.get("amount", 0) or 0) for x in man_invs if not x.get("month") or x.get("month") in sel_m)
            parts.append(
                f"--- INVESTĪCIJAS (I — ĀRPUS OE, {fmt_period_span(sel_m)}) ---\n"
                f"No PZA atdalītās investīcijas: {fmt_num(inv_pza_s.sum())} €, Manuāli pievienotās: {fmt_num(man_tot)} €, Kopā: {fmt_num(inv_pza_s.sum() + man_tot)} €"
            )

        if mods.get("warehouse") and sel_m:
            wh_s = compute_warehouse_summary(res.amounts, sel_m, ws_cfg.get("warehouse", {}), all_report_months=all_m)
            parts.append(
                f"--- NOLIKTAVAS ATLIKUMI (Režīms: {wh_s.get('mode')}, {fmt_period_span(sel_m)}) ---\n"
                f"Pēdējā mēneša rādītājs: {fmt_num(wh_s['last_val'])} € (izmaiņa: {wh_s['delta_last']:+,.0f} €)"
            )

    return "\n\n".join(parts)


TOC_CORE_EXPERT_KNOWLEDGE = """
=== THRUVIA / TOC CAURLAIDĪBAS GRĀMATVEDĪBAS (THROUGHPUT ACCOUNTING) ZINĀŠANU BĀZE ===
1. Sistēmas loģika: THRUVIA balstās uz TOC Throughput Accounting (TA), vērtējot uzņēmumu kā vienotu sistēmu un atbildot: kā mūsu lēmums ietekmē kopējo NP un ROI?
2. Galvenie rādītāji:
   - S (Sales) — realizācijas ieņēmumi.
   - TVC (Truly Variable Costs) — pilnībā mainīgās izmaksas (1:1 ar pārdošanu: izejvielas, materiāli, iepakojums, tiešā piegāde klientam).
   - SVARĪGI: Darba algas, elektrība, noma, administrācija un **pārdošanas komisijas** gandrīz vienmēr ir **OE**, NEVIS TVC!
   - OE (Operating Expenses) — darbības nodrošināšanas izmaksas. Zem algām ir TIKAI tiešās algas un algu nodokļi; reprezentācija un personāla pasākumi ir Pārējās administrācijas izmaksās.
   - I (Investīcijas un Noliktavas krājumi TVC vērtībā) — nauda, kas iesaldēta sistēmā. Investīcijas NEIET pie OE, lai neizkropļotu NP un PR!
   - T = S - TVC — Caurlaidība (Throughput).
   - NP = T - OE — TOC Neto peļņa; ROI = NP / I.
3. Attiecību rādītāji (RATIO): PR = T/OE (< 1.00 zaudējumi, 1.00–1.15 maza rezerve, >= 1.15 veselīga atdeve); T% = T/S; Eiro Sales / Eiro algas.
4. VADĪBAS KOMANDU FORMULĒŠANA REALIZĀCIJAS (S) LIELUMOS (KRITISKI SVARĪGI):
   - Vadībai OBLIGĀTI jādod konkrēta rekomendācija **realizācijas (`S`) lielumos** pie uzņēmuma faktiskā `T%` (`S_kritiskais = OE / T%`, drošai zonai `PR ≥ 1.15`: `S_drošais = (OE * 1.15) / T%`).
5. Lēmumu prioritāte: T ↑ -> I ↓ -> OE ↓; operatīvā formula ΔT - ΔOE > 0.
6. SVARĪGS AIZLIEGUMS: Nekad nespried par "mārketinga kampaņu efektivitāti" vai reklāmas atdevi (no PZA to nomērīt nevar). Sniedz informatīvu TOC analīzi, nevis licencētus finanšu/nodokļu padomus.

=== KUR KAS ATRODAS THRUVIA APLIKĀCIJĀ (GIDS LIETOTĀJIEM) ===
- **Moduļi (augšējā rīkjoslā)**: Ieslēdz/izslēdz **Ventiļu sistēmu**, **Investīcijas (I)** un **Noliktavas atlikumus (I)**.
- **Pārskats (`overview`)**: Galvenā TOC tabula (ar Ventiļu ciparu krāsām), Investīcijas un Noliktava (1 rinda), Produktivitāte, Uzkrājošie rādītāji, Grafiki, **PDF eksports** (Excel apzināti nav) un Virtuālā eksperta ieteikumi.
- **Scenāriju simulācija (`simulation`)**: Izmaiņas tekstā/balsī vai tabulā, sadaļa *Jauns produkts / projekts* un saglabāšana.
- **Kontu struktūra (`accounts_explorer`)**: Kuri PZA konti slēpjas zem katras apakšgrupas; pārvietošana, apvienošana, izveide, pārdēvēšana.
- **Atskaites un Simulācijas (`archive`)**: Saglabātās atskaites un simulācijas.
- **+ Jauns PZA (`ingest`)**: Jauna mēneša pievienošana pārbaudītajai struktūrai (līdz 3 PZA mēnesī vienam abonementam).
- **Profils (`settings` / `audit_log` / `support` / Apmācība / Demo)**: Abonements, Izmaiņu vēsture, **Klientu atbalsts** (saziņa ar izstrādātāju/sūdzības), 1. Pamatapmācība, 2. Papildu apmācība un Demo piemērs.

=== DARBĪBAS (ACTIONS), KO TU KĀ THRUVIA ASISTENTS VARI AUTOMĀTISKI IZPILDĪT ===
Pievieno JSON bloku tagos `<ACTION>...</ACTION>` pašās atbildes beigās, kad lietotājs vēlas veikt darbību vai nokļūt kādā sadaļā:
1) PĀRDĒVĒT APAKŠGRUPU: <ACTION>{"type": "rename_subgroup", "summary": "...", "old_name": "...", "new_name": "..."}</ACTION>
2) APVIENOT APAKŠGRUPAS: <ACTION>{"type": "merge_subgroups", "summary": "...", "source_subgroup": "...", "target_subgroup": "..."}</ACTION>
3) PĀRVIETOT KONTUS / IZVEIDOT APAKŠGRUPU: <ACTION>{"type": "split_or_move_accounts", "summary": "...", "main_code": "OE", "new_subgroup": "...", "accounts": ["..."]}</ACTION>
4) SAKĀRTOT TABULAS RINDAS: <ACTION>{"type": "reorder_subgroups", "summary": "...", "main_code": "OE", "mode": "desc", "keep_other_last": true}</ACTION>
5) NAVIGĒT ('overview', 'simulation', 'accounts_explorer', 'archive', 'ingest', 'about', 'settings', 'audit_log', 'support'): <ACTION>{"type": "navigate", "summary": "...", "target_page": "support"}</ACTION>
"""


def execute_assistant_action(act: dict, profile_store: SupabaseProfileStore) -> tuple[bool, str]:
    act_type = act.get("type", "")

    if act_type == "navigate":
        target = act.get("target_page", "accounts_explorer")
        S.nav_page = target
        st.query_params["p"] = target
        return True, f"Atvērta sadaļa **{target}**."

    if act_type == "rename_subgroup":
        return rename_subgroup_everywhere(str(act.get("old_name") or ""), str(act.get("new_name") or ""), profile_store)

    if act_type == "merge_subgroups":
        return merge_subgroups_everywhere(str(act.get("source_subgroup") or ""), str(act.get("target_subgroup") or ""), profile_store)

    if act_type == "reorder_subgroups":
        res = S.get("result")
        if res is None:
            return False, "Nav aktīvas atskaites, ko sakārtot."
        mc = str(act.get("main_code") or "OE").upper()
        mode = str(act.get("mode") or "desc").lower()
        explicit_ord = act.get("order") if isinstance(act.get("order"), list) else None
        keep_oth = bool(act.get("keep_other_last", True))
        new_ord = reorder_table_subgroups(res, main_code=mc, mode=mode, explicit_order=explicit_ord, keep_other_last=keep_oth)
        return True, f"Apakšgrupas grupā **{mc}** ir sakārtotas jaunajā secībā: {', '.join(new_ord)}."

    if act_type in ("split_or_move_accounts", "create_subgroup"):
        main_code = str(act.get("main_code") or "OE").upper()
        new_sub_lbl = str(act.get("new_subgroup") or act.get("target_subgroup") or "").strip()
        acc_names: list[str] = [str(x).strip() for x in (act.get("accounts") or []) if str(x).strip()]
        return move_specific_accounts_to_subgroup(acc_names, new_sub_lbl, main_code, profile_store)

    return False, "Nezināma darbība."


def ask_global_assistant(user_question: str, profile_store: SupabaseProfileStore) -> tuple[str, dict | None, int, float]:
    ctx = build_global_diagnostic_context(profile_store)
    know = f"\nPapildu lietotāja faila zināšanu bāze:\n{knowledge_file}\n" if knowledge_file else ""
    sys_prompt = (
        "Tu esi atsaucīgs, cilvēcīgs un augsti profesionāls THRUVIA aplikācijas gids un TOC Caurlaidības grāmatvedības eksperts.\n\n"
        f"{TOC_CORE_EXPERT_KNOWLEDGE}\n"
        f"{know}\n"
        "SVARĪGI NOTEIKUMI:\n"
        "1. Raksti skaidrā, īsā ČATA FORMĀTĀ (1–2 teikumi rindkopā + aizzīmes).\n"
        "2. Ja lietotājs jautā par konta pārvietošanu starp S, TVC un OE — dod precīzu TOC skaidrojumu (atceries: pārdošanas komisijas gandrīz vienmēr ir OE; TVC = pilnībā mainīgās izmaksas).\n"
        "3. Sniedzot rekomendācijas par lūzuma punktu vai peļņu, VIENMĒR izsaki tās konkrētos **realizācijas apjoma (`S`) lielumos**, izmantojot uzņēmuma faktisko `T%`.\n"
        "4. Ja lietotājs jautā, kur aplikācijā kaut kas atrodas (piem., klientu atbalsts vai PDF) — dod precīzu norādi un piedāvā `<ACTION>` pogu atvērt to sadaļu (`navigate`).\n"
        "5. Nekad nespried par mārketinga kampaņu efektivitāti."
    )
    history = S.get("global_chat", [])
    clean_history = [{"role": m["role"], "content": m["content"]} for m in history[-8:]]
    messages = [
        {"role": "user", "content": f"Sistēmas un uzņēmuma finanšu konteksts:\n{ctx}"},
        {"role": "assistant", "content": "Sapratu! Esmu gatavs palīdzēt ar THRUVIA navigāciju, TOC teoriju, realizācijas (S) mērķiem, Ventiļiem, Investīcijām, Noliktavu un kontu pārvaldību."},
    ] + clean_history + [{"role": "user", "content": user_question}]

    resp = get_client().messages.create(
        model=MODEL,
        max_tokens=850,
        system=sys_prompt,
        messages=messages,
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
    in_tok = getattr(usage, "input_tokens", 500) if usage else 500
    out_tok = getattr(usage, "output_tokens", 250) if usage else 250
    cost_eur = (in_tok * 0.000003 + out_tok * 0.000015) * 0.92
    return raw_ans, action_obj, in_tok + out_tok, cost_eur


def parse_simulation_dialog_with_claude(user_text: str, s_rows: list[str], tvc_rows: list[str], oe_rows: list[str]) -> dict:
    prompt = (
        f"Pieejamās pozīcijas:\n"
        f"- Ieņēmumi (S): {s_rows}\n"
        f"- Pilnībā mainīgās izmaksas (TVC): {tvc_rows}\n"
        f"- Uzturēšanas izmaksas (OE): {oe_rows}\n\n"
        f"Lietotāja situācijas apraksts: \"{user_text}\"\n\n"
        "Atgriez TIKAI tīru JSON objektu šādā formātā:\n"
        "{\n"
        '  "pct_changes": {"pozīcijas_nosaukums": procents_skaitlis},\n'
        '  "eur_changes": {"pozīcijas_nosaukums": eiro_izmaiņa_kopā_skaitlis},\n'
        '  "new_product": {"enabled": true/false, "name": "nosaukums", "s_eur": 0, "tvc_mat_eur": 0, "tvc_deliv_eur": 0},\n'
        '  "summary": "1 laipns un skaidrs teikums latviski par to, kādas izmaiņas tika piemērotas simulācijā."\n'
        "}"
    )
    resp = get_client().messages.create(
        model=MODEL,
        max_tokens=600,
        messages=[{"role": "user", "content": prompt}],
    )
    raw_txt = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text").strip()
    m = re.search(r"\{.*\}", raw_txt, re.S)
    if m:
        return json.loads(m.group(0))
    return {}


# ------------------------------------------------------------------ AUTOMĀTISKA SESIJAS ATJAUNOŠANA NO URL MARĶIERA
if not S.get("authenticated", False):
    qp_user = st.query_params.get("u", "")
    qp_tok = st.query_params.get("t", "")
    if qp_user and qp_tok:
        valid_tok, is_adm_tok = _verify_auth_token(qp_user, qp_tok)
        if valid_tok:
            S.authenticated = True
            S.is_admin = is_adm_tok
            S.active_profile = "admin" if is_adm_tok else qp_user.strip()
            S.view_mode = "admin_panel" if is_adm_tok else "workspace"
            S.nav_page = st.query_params.get("p", "overview")
            S.auto_loaded_latest = False


# ------------------------------------------------------------------ 1. TĪRA PUBLISKĀ IEEJA (PZA PĀRBAUDE -> APSTIPRINĀŠANA -> APMAKSA)
billing_cfg = get_billing_config()

if not S.get("authenticated", False):
    if "public_view" not in S:
        S.public_view = "login"

    if S.public_view == "about":
        render_about_and_help_page(is_public_view=True)
        render_app_footer_disclaimer()
        st.stop()

    _, col_l2, _ = st.columns([0.9, 1.8, 0.9])
    with col_l2:
        temp_store = SupabaseProfileStore()
        st.write("")
        if S.public_view == "login":
            with st.container(border=True):
                st.markdown("## THRUVIA")
                st.caption("Finanšu analīzes un vadības lēmumu modelēšanas sistēma (TOC)")
                with st.form("login_form"):
                    login_company = st.text_input("Lietotājvārds / Uzņēmums")
                    login_password = st.text_input("Parole", type="password")
                    remember_me = st.checkbox("Atcerēties mani", value=True)
                    login_submitted = st.form_submit_button("Pieslēgties", type="primary", use_container_width=True)

                    if login_submitted:
                        ok, msg, is_adm = temp_store.authenticate(login_company, login_password)
                        if ok:
                            prof_name = "admin" if is_adm else login_company.strip()
                            if not is_adm:
                                update_company_onboarding_status(temp_store, prof_name, mark_login=True)
                            S.authenticated = True
                            S.is_admin = is_adm
                            S.active_profile = prof_name
                            S.view_mode = "admin_panel" if is_adm else "workspace"
                            S.nav_page = "overview"
                            S.auto_loaded_latest = False
                            if remember_me:
                                st.query_params["u"] = prof_name
                                st.query_params["t"] = _make_auth_token(prof_name, is_adm)
                            st.rerun()
                        else:
                            st.error(msg)

                st.markdown("---")
                lc1, lc2 = st.columns(2)
                with lc1:
                    if st.button("Par THRUVIA", use_container_width=True, key="login_to_about"):
                        S.public_view = "about"
                        st.rerun()
                with lc2:
                    if st.button("Reģistrēties", type="primary", use_container_width=True, key="login_to_reg"):
                        S.public_view = "register"
                        st.rerun()

        else:
            if st.button("← Atpakaļ uz pieslēgšanos", key="reg_back_login"):
                S.public_view = "login"
                st.rerun()
            with st.container(border=True):
                st.markdown("### Reģistrēties THRUVIA")
                st.caption(
                    "1. Iesniedziet sava uzņēmuma PZA struktūras pārbaudei (tikmēr variet izmēģināt 5 dienu Demo) → "
                    "2. Mūsu eksperts apstiprina jūsu PZA struktūru → "
                    "3. Tikai tad veicat apmaksu un atverat savu darba profilu."
                )

                with st.expander(
                    f"Izcenojumi un kas ir iekļauts (Uzstādīšana {billing_cfg['setup_fee_eur']} € + Abonements {billing_cfg['monthly_price_eur']} €/mēn.)",
                    expanded=True,
                ):
                    pr1, pr2 = st.columns(2)
                    with pr1:
                        st.markdown(
                            f"**1. Pirmreizējā uzstādīšana — {billing_cfg['setup_fee_eur']} €** *(vienreizēji, pēc struktūras apstiprināšanas)*  \n"
                            "• TOC eksperts pārbauda jūsu PZA faila struktūru  \n"
                            "• Atdala starpsummas, nolietojumu un sakārto kontus (`S`, `TVC`, `OE`)  \n"
                            "• Izveido gatavu, pārbaudītu bāzi jūsu profilā"
                        )
                    with pr2:
                        st.markdown(
                            f"**2. Ikmēneša abonements — {billing_cfg['monthly_price_eur']} €/mēn.** *(atceļams jebkurā brīdī)*  \n"
                            f"• Turpmāk paši pievienojat jaunos mēnešus (līdz {MAX_PZA_PER_MONTH} PZA mēnesī vienam uzņēmumam)  \n"
                            "• Galvenais pārskats, Ventiļi, Investīcijas, Noliktava, Scenāriju simulācijas, PDF eksports  \n"
                            "• Virtuālais eksperts, MI Asistents un tiešais Klientu atbalsts"
                        )

                with st.form("register_trial_form"):
                    r_col1, r_col2 = st.columns(2)
                    with r_col1:
                        reg_company = st.text_input("Uzņēmuma nosaukums *", placeholder="piem., SIA Mans Uzņēmums")
                        reg_contact = st.text_input("Kontaktpersona (vārds, uzvārds) *", placeholder="piem., Jānis Bērziņš")
                    with r_col2:
                        reg_email = st.text_input("Darba e-pasts *", placeholder="janis@uznemums.lv")
                        reg_pw1 = st.text_input("Izvēlieties paroli (vismaz 6 simboli) *", type="password")
                    reg_pw2 = st.text_input("Atkārtojiet paroli *", type="password")

                    reg_start_mode = st.radio(
                        "Kā vēlaties sākt?",
                        options=[
                            "Vēlos uzreiz iesniegt sava uzņēmuma PZA pārbaudei (apmaksāšu pēc apstiprināšanas)",
                            f"Vispirms izpētīt {billing_cfg['trial_days']} dienu bezmaksas Demo versiju",
                        ],
                        index=0,
                        key="reg_start_mode_radio",
                    )

                    reg_agree_terms = st.checkbox(
                        "Piekrītu THRUVIA Lietošanas noteikumiem un Privātuma politikai (VDAR), kā arī apliecinu, "
                        "ka saprotu — sistēma ir informatīvs analīzes rīks un nesniedz licencētas finanšu, nodokļu vai investīciju konsultācijas. *",
                        value=False,
                    )
                    reg_submit = st.form_submit_button(
                        "Izveidot profilu un turpināt →",
                        type="primary",
                        use_container_width=True,
                    )

                    if reg_submit:
                        rc = reg_company.strip()
                        rcont = reg_contact.strip()
                        re_mail = reg_email.strip()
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
                            st.error("Lai reģistrētos, lūdzu apstipriniet piekrišanu juridiskajiem noteikumiem.")
                        else:
                            existing_names = {c["company_name"].strip().lower() for c in temp_store.list_all_companies_admin()}
                            if rc.lower() in existing_names or rc.lower() == "admin":
                                st.error("Šāds uzņēmuma profils jau pastāv. Lūdzu pieslēdzieties vai izvēlieties citu nosaukumu.")
                            else:
                                now_iso = now_riga().strftime("%Y-%m-%dT%H:%M")
                                wants_pza_now = reg_start_mode.startswith("Vēlos uzreiz")
                                init_onb = "SUBMIT_PZA" if wants_pza_now else "INTRO"
                                structured_n = build_structured_notes(
                                    plan_code="TRIAL",
                                    email=re_mail,
                                    trial_start_dt=now_iso,
                                    free_note="Jauns klients (pašreģistrācija)",
                                    onboard_status=init_onb,
                                    contact_name=rcont,
                                    legal_ok_date=date.today().isoformat(),
                                    welcome_seen="0",
                                    reg_at=now_iso,
                                    last_login=now_iso,
                                    last_act=now_iso,
                                    setup_paid="0",
                                )
                                ok_reg, msg_reg = temp_store.create_or_update_company_admin(
                                    company_name=rc,
                                    password=reg_pw1,
                                    monthly_limit=10000,
                                    is_active=True,
                                    notes=structured_n,
                                    reset_usage=True,
                                )
                                if ok_reg:
                                    S.authenticated = True
                                    S.is_admin = False
                                    S.active_profile = rc
                                    S.view_mode = "workspace"
                                    S.nav_page = "submit_pza" if wants_pza_now else "intro"
                                    S.tutorial_track = "basic"
                                    S.tutorial_step = 1
                                    S.auto_loaded_latest = False
                                    st.query_params["u"] = rc
                                    st.query_params["t"] = _make_auth_token(rc, False)
                                    st.rerun()
                                else:
                                    st.error(msg_reg)

                with st.expander("Lasīt Lietošanas noteikumus, Privātuma politiku (VDAR) un Atbildības ierobežojumu"):
                    render_legal_documents_tabs(compact=True)

    render_app_footer_disclaimer()
    st.stop()


# ------------------------------------------------------------------ 2. ADMINISTRATORA CRM PANELIS (PZA PĀRBAUDE, APMAKSAS APSTIPRINĀŠANA, ATBALSTA PIETEIKUMI, MĀCĪŠANĀS BĀZE)
admin_store = SupabaseProfileStore()

if S.get("is_admin", False) and S.get("view_mode") == "admin_panel":
    top_a1, top_a2 = st.columns([5, 1], vertical_alignment="center")
    with top_a1:
        st.title("THRUVIA — Administratora panelis")
        st.caption("PZA struktūras pārbaude, apmaksas apstiprināšana, klientu atbalsta pieteikumi un MI aģenta mācīšanās bāze.")
    with top_a2:
        if st.button("Iziet", use_container_width=True):
            st.query_params.clear()
            S.clear()
            st.rerun()

    last_mail_info = S.get("last_approval_email_result")
    if last_mail_info:
        with st.container(border=True):
            if last_mail_info["sent"]:
                st.success(last_mail_info["msg"])
            else:
                st.warning(last_mail_info["msg"])
                if last_mail_info.get("to_email"):
                    mailto_q = urllib.parse.urlencode(
                        {"subject": last_mail_info["subject"], "body": last_mail_info["body"]},
                        quote_via=urllib.parse.quote,
                    )
                    st.link_button(
                        f"Atvērt gatavu e-pastu klientam ({last_mail_info['to_email']})",
                        f"mailto:{last_mail_info['to_email']}?{mailto_q}",
                        type="primary",
                    )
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
        c_copy["plan_code"] = sub_st["code"]
        c_copy["plan_label"] = sub_st["label"]
        c_copy["setup_paid"] = bool(sub_st.get("setup_paid", False))
        c_copy["demo_end_str"] = sub_st.get("demo_end_str", "")
        c_copy["time_left_str"] = sub_st.get("time_left_str", "")
        c_copy["onboard_status"] = onb_st
        c_copy["onboard_label"] = ONBOARD_LABELS_LV.get(onb_st, onb_st)
        c_copy["email"] = extract_note_field(raw_n, "EMAIL")
        c_copy["contact"] = extract_note_field(raw_n, "CONTACT")
        c_copy["reg_at"] = extract_note_field(raw_n, "REG_AT") or str(c.get("created_at") or "")[:16]
        c_copy["pza_sub_at"] = extract_note_field(raw_n, "PZA_SUB_AT")
        c_copy["pza_app_at"] = extract_note_field(raw_n, "PZA_APP_AT")
        c_copy["last_login"] = extract_note_field(raw_n, "LAST_LOGIN")
        c_copy["last_act"] = extract_note_field(raw_n, "LAST_ACT")
        c_copy["legal_ok"] = extract_note_field(raw_n, "LEGAL_OK")
        c_copy["free_note"] = extract_free_notes(raw_n)
        enriched.append(c_copy)

    pending_review_clients = [c for c in enriched if c["onboard_status"] == "PENDING_WAIT"]
    awaiting_pay_clients = [c for c in enriched if c["onboard_status"] == "AWAITING_PAYMENT"]
    n_total = len(enriched)
    n_paid = sum(1 for c in enriched if c["plan_code"] == "ACTIVE" and c.get("is_active"))
    tot_api_eur = sum(float(c.get("total_cost_eur") or 0.0) for c in enriched)
    try:
        mrr_eur = n_paid * float(billing_cfg["monthly_price_eur"])
    except ValueError:
        mrr_eur = 0.0

    all_support_tickets = collect_all_support_tickets_admin(admin_store)
    open_tickets_cnt = sum(1 for t in all_support_tickets if str(t.get("status", "Jauns")) != "Atrisināts")

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Klienti kopā", n_total)
    k2.metric("Gaida PZA pārbaudi", len(pending_review_clients))
    k3.metric("Apstiprināti → Gaida apmaksu", len(awaiting_pay_clients))
    k4.metric("Aktīvi abonementi", n_paid)
    k5.metric("Atbalsta pieteikumi (jauni)", open_tickets_cnt, delta=f"MRR: {mrr_eur:,.0f} €", delta_color="off")

    if pending_review_clients:
        st.markdown("---")
        st.subheader(f"1. PZA struktūras pārbaudes rinda ({len(pending_review_clients)})")
        st.caption(
            "Pārbaudiet un sakārtojiet klienta PZA struktūru. Pēc apstiprināšanas klientam atvērsies apmaksas logs (pirmreizējā uzstādīšana + abonements)."
        )
        for pc in pending_review_clients:
            pc_name = pc["company_name"]
            pc_store = SupabaseProfileStore(company_name=pc_name)
            pc_reps = pc_store.list_reports()
            pending_files = [r for r in pc_reps if str(r.get("file_name", "")).startswith("PENDING_PZA::")]

            latest_payload = None
            if pending_files:
                loaded_p = pc_store.load_report(pending_files[0]["id"])
                if loaded_p:
                    try:
                        latest_payload = json.loads(loaded_p.get("commentary") or "{}")
                    except Exception:
                        latest_payload = None

            with st.container(border=True):
                r1, r2, r3 = st.columns([2.6, 1.5, 0.9], vertical_alignment="center")
                with r1:
                    st.markdown(f"**{pc_name}** — `{pc['onboard_label']}`")
                    contact_line = f"{pc['contact']} ({pc['email']})" if pc["contact"] else (pc["email"] or "Nav e-pasta")
                    st.caption(f"Kontakts: {contact_line}")
                    if latest_payload:
                        st.caption(
                            f"Fails: {latest_payload.get('filename')} ({latest_payload.get('size_kb', '?')} KB) | "
                            f"Iesūtīts: {latest_payload.get('submitted_at', '—')}"
                            + (f" | Piezīme: {latest_payload.get('user_note')}" if latest_payload.get("user_note") else "")
                        )
                with r2:
                    if st.button("Pārbaudīt un sakārtot PZA", key=f"adm_direct_rev_{pc_name}", type="primary", use_container_width=True):
                        S.active_profile = pc_name
                        S.view_mode = "workspace"
                        S.admin_reviewing_client = pc_name
                        S.nav_page = "ingest"
                        S.auto_loaded_latest = False
                        for k_clr in ("result", "cls_df", "structure", "analysis", "fid", "clarifications_done", "loaded_report_meta", "ws_cfg_loaded_for"):
                            S.pop(k_clr, None)
                        if latest_payload and latest_payload.get("b64"):
                            S.preloaded_pza_name = latest_payload.get("filename", "klienta_PZA.xlsx")
                            S.preloaded_pza_bytes = base64.b64decode(latest_payload["b64"])
                        st.rerun()
                with r3:
                    if latest_payload and latest_payload.get("b64"):
                        st.download_button(
                            "Lejupielādēt",
                            data=base64.b64decode(latest_payload["b64"]),
                            file_name=latest_payload.get("filename", "klienta_PZA.xlsx"),
                            key=f"adm_dl_bak_{pc_name}",
                            use_container_width=True,
                        )

    if awaiting_pay_clients:
        st.markdown("---")
        st.subheader(f"2. Struktūra apstiprināta — gaida apmaksu ({len(awaiting_pay_clients)})")
        st.caption("Tiklīdz saņemat Stripe vai rēķina apmaksu, spiediet Apstiprināt apmaksu, lai atvērtu klientam PZA un visu aplikāciju.")
        for ac in awaiting_pay_clients:
            ac_name = ac["company_name"]
            with st.container(border=True):
                a1, a2 = st.columns([2.8, 1.4], vertical_alignment="center")
                with a1:
                    st.markdown(f"**{ac_name}** — `{ac['onboard_label']}`")
                    st.caption(f"Kontakts: {ac['contact'] or '—'} ({ac['email'] or 'Nav e-pasta'}) | Apstiprināts: {fmt_iso_dt_lv(ac['pza_app_at'])}")
                with a2:
                    if st.button("Apstiprināt apmaksu un atvērt profilu", key=f"adm_confirm_pay_{ac_name}", type="primary", use_container_width=True):
                        update_company_onboarding_status(
                            admin_store, ac_name, new_onboard_status="APPROVED", new_plan_code="ACTIVE", welcome_seen="0", setup_paid="1"
                        )
                        sent_ok, mail_msg, subj, body = send_approval_email_to_client(
                            ac.get("email", ""), ac_name, ac.get("contact", ""), billing_cfg, for_payment_gate=False
                        )
                        S.last_approval_email_result = {"sent": sent_ok, "msg": mail_msg, "to_email": ac.get("email", ""), "subject": subj, "body": body}
                        st.rerun()

    st.markdown("---")
    adm_tab_crm, adm_tab_sup, adm_tab_new, adm_tab_learn = st.tabs(
        [
            "Klientu pārskats un Profilu kartītes",
            f"Klientu atbalsts ({open_tickets_cnt})",
            "Izveidot jaunu klientu",
            "MI Aģenta mācīšanās bāze",
        ]
    )

    with adm_tab_crm:
        flt_c1, flt_c2, flt_c3 = st.columns([1.3, 1.6, 0.8], vertical_alignment="bottom")
        with flt_c1:
            adm_filter = st.selectbox(
                "Filtrs pēc statusa",
                options=["Visi klienti", "Gaida PZA pārbaudi", "Gaida apmaksu", "Aktīvi maksas", "5d Demo režīmā", "Beidzies / Neaktīvi"],
                key="adm_plan_filter",
            )
        with flt_c2:
            adm_search = st.text_input("Meklēt klientu", placeholder="Uzņēmums, kontaktpersona, e-pasts...", key="adm_search_q")

        filtered_comps = []
        for c in enriched:
            if adm_filter == "Gaida PZA pārbaudi" and c["onboard_status"] != "PENDING_WAIT":
                continue
            if adm_filter == "Gaida apmaksu" and c["onboard_status"] != "AWAITING_PAYMENT":
                continue
            if adm_filter == "Aktīvi maksas" and not (c["plan_code"] == "ACTIVE" and c.get("is_active")):
                continue
            if adm_filter == "5d Demo režīmā" and not (c["plan_code"] == "TRIAL" and c.get("is_active")):
                continue
            if adm_filter == "Beidzies / Neaktīvi" and not (c["plan_code"] in ("TRIAL_EXPIRED", "CANCELLED") or not c.get("is_active")):
                continue
            if adm_search.strip():
                q_low = adm_search.strip().lower()
                hay = f"{c['company_name']} {c['contact']} {c['email']} {c['free_note']} {c['plan_label']} {c['onboard_label']}".lower()
                if q_low not in hay:
                    continue
            filtered_comps.append(c)

        if not filtered_comps:
            st.info("Nav klientu, kas atbilst izvēlētajam filtram.")
        else:
            comp_rows_tbl = [
                {
                    "Uzņēmums": c["company_name"],
                    "Statuss": c["onboard_label"],
                    "Abonements": c["plan_label"],
                    "Uzstād. maksa": "Jā" if c["setup_paid"] else "Nē",
                    "Reģistrēts": fmt_iso_dt_lv(c["reg_at"]),
                    "PZA apstiprināts": fmt_iso_dt_lv(c["pza_app_at"]),
                    "Pēdējā aktivitāte": fmt_iso_dt_lv(c["last_act"] or c["last_login"]),
                    "API (€)": round(float(c.get("total_cost_eur") or 0.0), 2),
                    "Aktīvs": bool(c.get("is_active", True)),
                }
                for c in filtered_comps
            ]
            comp_df = pd.DataFrame(comp_rows_tbl)
            with flt_c3:
                st.download_button(
                    "CSV eksports",
                    comp_df.to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"THRUVIA_klienti_{date.today().isoformat()}.csv",
                    mime="text/csv",
                    use_container_width=True,
                )
            st.dataframe(comp_df, use_container_width=True, hide_index=True)

            st.markdown("---")
            c_names = [c["company_name"] for c in filtered_comps]
            sel_hdr1, sel_hdr2 = st.columns([1.4, 2.6], vertical_alignment="bottom")
            with sel_hdr1:
                st.subheader("Klienta profila kartīte")
            with sel_hdr2:
                target_client = st.selectbox("Izvēlieties klientu detalizētai apskatei", options=c_names, key="adm_target_client_sel")

            sel_obj = next((c for c in enriched if c["company_name"] == target_client), {})
            client_store_view = SupabaseProfileStore(company_name=target_client)
            c_all_reps = client_store_view.list_reports()
            c_fin_reps = [r for r in c_all_reps if not str(r.get("file_name", "")).startswith(("SIM::", "PENDING_PZA::", "META::"))]
            c_sim_reps = [r for r in c_all_reps if str(r.get("file_name", "")).startswith("SIM::")]
            c_pend_reps = [r for r in c_all_reps if str(r.get("file_name", "")).startswith("PENDING_PZA::")]

            with st.container(border=True):
                ch1, ch2 = st.columns([2.2, 1.8], vertical_alignment="center")
                with ch1:
                    st.markdown(f"### {target_client}")
                    st.caption(
                        f"Kontaktpersona: {sel_obj.get('contact') or '—'}  |  E-pasts: {sel_obj.get('email') or '—'}  |  Noteikumi: {fmt_iso_dt_lv(sel_obj.get('legal_ok'))}"
                    )
                with ch2:
                    st.markdown(f"**Statuss:** `{sel_obj.get('onboard_label')}`")
                    st.markdown(f"**Abonements:** `{sel_obj.get('plan_label')}` | **Uzstādīšana:** `{'Jā' if sel_obj.get('setup_paid') else 'Nē'}`")

                st.markdown(
                    f'<div class="crm-timeline-grid">'
                    f'<div class="crm-meta-box"><div class="crm-meta-lbl">Reģistrēts</div><div class="crm-meta-val">{fmt_iso_dt_lv(sel_obj.get("reg_at"))}</div></div>'
                    f'<div class="crm-meta-box"><div class="crm-meta-lbl">PZA iesūtīts</div><div class="crm-meta-val">{fmt_iso_dt_lv(sel_obj.get("pza_sub_at"))}</div></div>'
                    f'<div class="crm-meta-box"><div class="crm-meta-lbl">PZA apstiprināts</div><div class="crm-meta-val">{fmt_iso_dt_lv(sel_obj.get("pza_app_at"))}</div></div>'
                    f'<div class="crm-meta-box"><div class="crm-meta-lbl">Pēdējā pieslēgšanās</div><div class="crm-meta-val">{fmt_iso_dt_lv(sel_obj.get("last_login"))}</div></div>'
                    f'<div class="crm-meta-box"><div class="crm-meta-lbl">Pēdējā aktivitāte</div><div class="crm-meta-val">{fmt_iso_dt_lv(sel_obj.get("last_act"))}</div></div>'
                    f'<div class="crm-meta-box"><div class="crm-meta-lbl">Demo termiņš</div><div class="crm-meta-val">{sel_obj.get("demo_end_str") or "—"}</div></div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

                cm1, cm2, cm3, cm4, cm5 = st.columns(5)
                cm1.metric("Saglabātie konti", sel_obj.get("accounts_count", 0))
                cm2.metric("Finanšu atskaites", len(c_fin_reps))
                cm3.metric("Simulācijas", len(c_sim_reps))
                cm4.metric("Kopējās darbības", sel_obj.get("usage_count", 0))
                cm5.metric("API izmaksas", f"{float(sel_obj.get('total_cost_eur') or 0.0):.2f} €")

                qa1, qa2, qa3, qa4, qa5 = st.columns([1.05, 1.5, 1.2, 1.05, 0.75])
                with qa1:
                    if st.button("Atvērt vidi", type="primary", use_container_width=True, key="crm_open_ws"):
                        S.active_profile = target_client
                        S.view_mode = "workspace"
                        S.nav_page = "overview"
                        S.pop("admin_reviewing_client", None)
                        S.auto_loaded_latest = False
                        for k_clr in ("result", "cls_df", "loaded_report_meta", "ws_cfg_loaded_for"):
                            S.pop(k_clr, None)
                        st.rerun()
                with qa2:
                    if st.button("Apstiprināt apmaksu (Atvērt app)", use_container_width=True, key="crm_act_paid"):
                        update_company_onboarding_status(
                            admin_store, target_client, new_onboard_status="APPROVED", new_plan_code="ACTIVE", welcome_seen="0", setup_paid="1"
                        )
                        st.toast(f"Klientam '{target_client}' apmaksa apstiprināta — atvērta pilna piekļuve.")
                        st.rerun()
                with qa3:
                    if st.button("+5d Demo", use_container_width=True, key="crm_ext_trial"):
                        update_company_onboarding_status(
                            admin_store, target_client, new_onboard_status="TUTORIAL", new_plan_code="TRIAL", reset_trial_now=True
                        )
                        st.toast(f"Klientam '{target_client}' piešķirtas +5 Demo dienas.")
                        st.rerun()
                with qa4:
                    if st.button("Apturēt piekļuvi", use_container_width=True, key="crm_suspend"):
                        new_n = build_structured_notes(
                            "CANCELLED",
                            email=sel_obj.get("email", ""),
                            free_note=sel_obj.get("free_note", ""),
                            onboard_status=sel_obj.get("onboard_status", "APPROVED"),
                            contact_name=sel_obj.get("contact", ""),
                            legal_ok_date=sel_obj.get("legal_ok", ""),
                            reg_at=sel_obj.get("reg_at", ""),
                            pza_sub_at=sel_obj.get("pza_sub_at", ""),
                            pza_app_at=sel_obj.get("pza_app_at", ""),
                            last_login=sel_obj.get("last_login", ""),
                            last_act=sel_obj.get("last_act", ""),
                            setup_paid="1" if sel_obj.get("setup_paid") else "0",
                        )
                        admin_store.create_or_update_company_admin(
                            company_name=target_client, password="", monthly_limit=10000,
                            is_active=False, notes=new_n, reset_usage=False,
                        )
                        st.toast(f"Klientam '{target_client}' piekļuve apturēta.")
                        st.rerun()
                with qa5:
                    if st.button("Dzēst", use_container_width=True, key="crm_del_btn"):
                        S.confirm_del_client = target_client

                if S.get("confirm_del_client") == target_client:
                    st.warning(f"Vai tiešām neatgriezeniski dzēst profilu **{target_client}** un visas tā atskaites?")
                    dc1, dc2 = st.columns(2)
                    with dc1:
                        if st.button("Jā, dzēst", type="primary", use_container_width=True, key="crm_del_yes"):
                            admin_store.delete_company_admin(target_client)
                            S.pop("confirm_del_client", None)
                            st.rerun()
                    with dc2:
                        if st.button("Atcelt", use_container_width=True, key="crm_del_no"):
                            S.pop("confirm_del_client", None)
                            st.rerun()

                crm_sub1, crm_sub2 = st.columns([1.2, 1.1])
                with crm_sub1:
                    with st.expander(f"Klienta atskaites un simulācijas ({len(c_fin_reps) + len(c_sim_reps)})", expanded=False):
                        if not c_fin_reps and not c_sim_reps and not c_pend_reps:
                            st.caption("Klientam vēl nav saglabātu atskaišu vai simulāciju.")
                        else:
                            for r_i in c_fin_reps:
                                st.markdown(f"- **Atskaite:** {r_i.get('report_name')} *({r_i.get('periods_label') or '—'} | {fmt_iso_dt_lv(r_i.get('created_at'))})*")
                            for s_i in c_sim_reps:
                                st.markdown(f"- **Simulācija:** {s_i.get('report_name')} *({fmt_iso_dt_lv(s_i.get('created_at'))})*")
                            for p_i in c_pend_reps:
                                st.markdown(f"- **Gaida pārbaudi:** {p_i.get('report_name')} *({fmt_iso_dt_lv(p_i.get('created_at'))})*")

                with crm_sub2:
                    with st.expander("Rediģēt klienta datus, paroli un statusu", expanded=False):
                        plan_opts_map = {
                            "TRIAL": f"5 dienu Demo piekļuve ({billing_cfg['trial_days']} d.)",
                            "ACTIVE": "Aktīvs maksas abonements",
                            "MANAGED": "B4B pārvaldīts / VIP profils",
                            "CANCELLED": "Atcelts / Apturēts",
                        }
                        rev_plan_map = {v: k for k, v in plan_opts_map.items()}
                        plan_list = list(plan_opts_map.values())
                        cur_p_code = sel_obj.get("plan_code", "TRIAL")
                        if cur_p_code == "TRIAL_EXPIRED":
                            cur_p_code = "TRIAL"
                        def_p_idx = plan_list.index(plan_opts_map.get(cur_p_code, plan_list[0]))
                        onb_keys = list(ONBOARD_LABELS_LV.keys())
                        cur_onb_k = sel_obj.get("onboard_status", "APPROVED")
                        def_onb_idx = onb_keys.index(cur_onb_k) if cur_onb_k in onb_keys else onb_keys.index("APPROVED")

                        with st.form("crm_edit_client_form"):
                            ef_contact = st.text_input("Kontaktpersona", value=sel_obj.get("contact", ""))
                            ef_email = st.text_input("E-pasts", value=sel_obj.get("email", ""))
                            ef_pw = st.text_input("Jauna parole (tukšs = nemainīt)", type="password")
                            ef_plan_lbl = st.selectbox("Abonementa plāns", options=plan_list, index=def_p_idx)
                            ef_onb_key = st.selectbox("PZA / Ievadposma statuss", options=onb_keys, index=def_onb_idx, format_func=lambda k: ONBOARD_LABELS_LV[k])
                            ef_setup_paid = st.checkbox("Uzstādīšanas maksa apmaksāta", value=bool(sel_obj.get("setup_paid", False)))
                            ef_active = st.checkbox("Profils ir aktīvs", value=bool(sel_obj.get("is_active", True)))
                            ef_reset = st.checkbox("Nullēt API statistikas skaitītāju (0)", value=False)
                            ef_notes = st.text_input("Piezīmes", value=sel_obj.get("free_note", ""))
                            if st.form_submit_button("Saglabāt izmaiņas", type="primary", use_container_width=True):
                                sel_p_code = rev_plan_map[ef_plan_lbl]
                                packed_n = build_structured_notes(
                                    plan_code=sel_p_code,
                                    email=ef_email,
                                    trial_start_dt=extract_note_field(sel_obj.get("notes"), "TRIAL_START_DT") or now_riga().strftime("%Y-%m-%dT%H:%M"),
                                    free_note=ef_notes,
                                    onboard_status=ef_onb_key,
                                    contact_name=ef_contact,
                                    legal_ok_date=sel_obj.get("legal_ok", ""),
                                    reg_at=sel_obj.get("reg_at", ""),
                                    pza_sub_at=sel_obj.get("pza_sub_at", ""),
                                    pza_app_at=sel_obj.get("pza_app_at", ""),
                                    last_login=sel_obj.get("last_login", ""),
                                    last_act=sel_obj.get("last_act", ""),
                                    setup_paid="1" if ef_setup_paid else "0",
                                )
                                ok_e, msg_e = admin_store.create_or_update_company_admin(
                                    company_name=target_client, password=ef_pw, monthly_limit=10000,
                                    is_active=ef_active if sel_p_code != "CANCELLED" else False,
                                    notes=packed_n, reset_usage=ef_reset,
                                )
                                if ok_e:
                                    st.success(msg_e)
                                    st.rerun()
                                else:
                                    st.error(msg_e)

    with adm_tab_sup:
        st.subheader(f"Klientu atbalsta pieteikumi un sūdzības ({len(all_support_tickets)})")
        if not all_support_tickets:
            st.info("Pašlaik nav neviena klientu atbalsta pieteikuma.")
        else:
            for tk in all_support_tickets:
                tk_id = tk.get("id", "")
                tk_comp = tk.get("company", "")
                tk_st = tk.get("status", "Jauns")
                with st.container(border=True):
                    sc1, sc2 = st.columns([3.2, 1.0], vertical_alignment="center")
                    with sc1:
                        st.markdown(f"**[{tk.get('category', 'Jautājums')}] {tk.get('subject', 'Bez tēmas')}** — `{tk_st}`")
                        st.caption(f"Uzņēmums: {tk_comp} | Kontakts: {tk.get('contact') or '—'} ({tk.get('email') or '—'}) | Laiks: {tk.get('ts', '—')}")
                        st.markdown(tk.get("message", ""))
                    with sc2:
                        if tk_st != "Atrisināts":
                            if st.button("Atzīmēt kā atrisinātu", key=f"adm_res_tk_{tk_id}", type="primary", use_container_width=True):
                                c_st = SupabaseProfileStore(company_name=tk_comp)
                                meta_id = tk.get("_meta_rep_id")
                                if meta_id:
                                    loaded_m = c_st.load_report(meta_id)
                                    if loaded_m and loaded_m.get("commentary"):
                                        cfg_m = _merge_workspace_cfg(json.loads(loaded_m["commentary"]))
                                        for item_t in cfg_m.get("support_tickets", []):
                                            if item_t.get("id") == tk_id:
                                                item_t["status"] = "Atrisināts"
                                        c_st.update_report_commentary(meta_id, json.dumps(cfg_m, ensure_ascii=False))
                                        st.toast("Pieteikums atzīmēts kā atrisināts.")
                                        st.rerun()
                        else:
                            st.success("Atrisināts")

    with adm_tab_new:
        _, new_c_mid, _ = st.columns([0.8, 1.8, 0.8])
        with new_c_mid:
            with st.container(border=True):
                st.subheader("Izveidot jaunu klienta profilu")
                plan_opts_new = {
                    "TRIAL": f"5 dienu Demo piekļuve ({billing_cfg['trial_days']} d.)",
                    "ACTIVE": "Aktīvs maksas abonements",
                    "MANAGED": "B4B pārvaldīts / VIP profils",
                }
                rev_plan_new = {v: k for k, v in plan_opts_new.items()}
                onb_keys_new = list(ONBOARD_LABELS_LV.keys())
                with st.form("admin_create_new_client_form"):
                    nc_name = st.text_input("Lietotājvārds / Uzņēmums *", placeholder="piem., SIA Jauns Klients")
                    nc_contact = st.text_input("Kontaktpersona", placeholder="piem., Anna Kalniņa")
                    nc_email = st.text_input("Klienta e-pasts", placeholder="anna@klients.lv")
                    nc_pw = st.text_input("Parole *", type="password")
                    nc_plan = st.selectbox("Abonementa plāns", options=list(plan_opts_new.values()))
                    nc_onb = st.selectbox(
                        "Sākotnējais posms",
                        options=onb_keys_new,
                        index=onb_keys_new.index("APPROVED"),
                        format_func=lambda k: ONBOARD_LABELS_LV[k],
                    )
                    nc_setup_paid = st.checkbox("Uzstādīšanas maksa apmaksāta", value=True)
                    nc_notes = st.text_input("Piezīmes")
                    if st.form_submit_button("Izveidot klienta profilu", type="primary", use_container_width=True):
                        now_iso = now_riga().strftime("%Y-%m-%dT%H:%M")
                        sel_p = rev_plan_new[nc_plan]
                        packed_new = build_structured_notes(
                            plan_code=sel_p, email=nc_email, trial_start_dt=now_iso, free_note=nc_notes,
                            onboard_status=nc_onb, contact_name=nc_contact, reg_at=now_iso,
                            pza_app_at=now_iso if nc_onb == "APPROVED" else "",
                            setup_paid="1" if nc_setup_paid else "0",
                        )
                        ok_a, msg_a = admin_store.create_or_update_company_admin(
                            company_name=nc_name, password=nc_pw, monthly_limit=10000,
                            is_active=True, notes=packed_new, reset_usage=True,
                        )
                        if ok_a:
                            st.success(msg_a)
                            st.rerun()
                        else:
                            st.error(msg_a)

    with adm_tab_learn:
        st.subheader("MI Aģenta mācīšanās bāze (no Admina labojumiem)")
        st.caption(
            "Katrs jūsu veiktais kontu klasifikācijas vai PZA rindu labojums tiek anonimizēti saglabāts šeit "
            "un automātiski padots aģentam nākamo klientu PZA klasifikācijā."
        )
        learned_rules = collect_global_admin_learning_rules(admin_store, max_rules=100)
        if not learned_rules:
            st.info("Vēl nav uzkrātu ekspertu labojumu.")
        else:
            l_df = pd.DataFrame(
                [
                    {
                        "Datums": r.get("ts", "—"),
                        "Tips": r.get("kind", "classification"),
                        "Konta / rindas nosaukums": r.get("label", ""),
                        "PZA sadaļa": r.get("path", ""),
                        "Aģenta sākotnējais": r.get("ai_suggested", ""),
                        "Eksperta apstiprinātais": r.get("target", ""),
                    }
                    for r in learned_rules
                ]
            )
            st.dataframe(l_df, use_container_width=True, hide_index=True)
    st.stop()


# ------------------------------------------------------------------ 3. PROFILA IELĀDE, DEMO PRIEKŠSKATĪJUMS UN MODUĻU KONFIGURĀCIJA
profile = SupabaseProfileStore(company_name=S.active_profile)

if "fy_start_month" not in S:
    S.fy_start_month = 1
if "fy_start_day" not in S:
    S.fy_start_day = 1
if "nav_page" not in S:
    S.nav_page = "overview"
if "hide_top_toolbar" not in S:
    S.hide_top_toolbar = False

cur_company_row = next(
    (c for c in admin_store.list_all_companies_admin() if c["company_name"] == S.active_profile),
    {},
)
onboard_status = parse_onboarding_status(cur_company_row.get("notes"))
sub_info = parse_subscription_status(cur_company_row.get("notes"), trial_days=billing_cfg["trial_days"])
welcome_seen_flag = extract_note_field(cur_company_row.get("notes"), "WELCOME_SEEN")
S.onboard_status = onboard_status
S.subscription_info = sub_info
S.company_email = extract_note_field(cur_company_row.get("notes"), "EMAIL")
S.company_contact = extract_note_field(cur_company_row.get("notes"), "CONTACT")

if not S.get("is_admin", False) and not S.get("session_act_logged", False):
    S.session_act_logged = True
    update_company_onboarding_status(admin_store, S.active_profile, mark_activity=True)

preview_demo_mode = bool(S.get("preview_demo_mode", False))
base_is_demo = (not S.get("is_admin", False)) and (
    (not sub_info["paid_access"])
    or (onboard_status in ("INTRO", "TUTORIAL", "DEMO_FREE", "SUBMIT_PZA", "PENDING_WAIT", "AWAITING_PAYMENT"))
)
is_demo_mode = bool(base_is_demo or preview_demo_mode)
S.is_demo_mode = is_demo_mode

all_saved_items = profile.list_reports()
ws_cfg = load_workspace_cfg(profile, all_saved_items)
active_modules = ws_cfg["modules"]
overview_layers = ws_cfg.setdefault("overview_layers", {"valves": True, "investments": True, "warehouse": True})

fin_reports = [r for r in all_saved_items if not str(r.get("file_name", "")).startswith(("SIM::", "PENDING_PZA::", "META::"))]
sim_reports = [r for r in all_saved_items if str(r.get("file_name", "")).startswith("SIM::")]
saved_acc_count = profile.count_saved()

if is_demo_mode:
    if not S.get("demo_initialized", False) or S.get("loaded_report_meta", {}).get("file_name") != "DEMO::DATA_V3":
        demo_res, demo_acc = build_demo_company_data()
        S.result = apply_custom_row_order_to_result(demo_res)
        S.loaded_account_details = demo_acc
        S.loaded_report_meta = {
            "id": None,
            "report_name": "SIA Baltic Metal — Demo ražošana (2026. gads)",
            "file_name": "DEMO::DATA_V3",
        }
        S.current_report_id = None
        S.has_unsaved_changes = False
        S.demo_initialized = True
        S.pop("cls_df", None)
        S.pop("analysis", None)
        S.pop("working_months_active", None)
        S.pop("working_period_preset", None)
else:
    if S.get("demo_initialized", False):
        S.demo_initialized = False
        S.pop("result", None)
        S.pop("loaded_report_meta", None)
        S.pop("working_months_active", None)
        S.pop("working_period_preset", None)
        S.auto_loaded_latest = False

    if not S.get("auto_loaded_latest", False):
        S.auto_loaded_latest = True
        if "result" not in S and fin_reports:
            latest_rep_id = fin_reports[0]["id"]
            loaded_init = profile.load_report(latest_rep_id)
            if loaded_init:
                init_res = LoadedReportResult(
                    amounts=loaded_init["amounts"],
                    main=loaded_init["main"],
                    kpi=loaded_init["kpi"],
                    row_kinds=loaded_init["row_kinds"],
                    reconciliation=loaded_init["reconciliation"],
                    by_group={},
                )
                S.result = apply_custom_row_order_to_result(strip_excluded_rows(init_res))
                S.loaded_report_meta = loaded_init
                S.current_report_id = loaded_init["id"]
                S.has_unsaved_changes = False
                comm_clean, acc_snap = unpack_commentary_and_account_details(loaded_init.get("commentary"))
                S.loaded_account_details = acc_snap
                if comm_clean:
                    S.commentary = comm_clean
                else:
                    S.pop("commentary", None)


# ------------------------------------------------------------------ VIENOTS DARBA PERIODA SINHRONIZATORS
def ensure_shared_working_period(all_months: list[str], months_by_year: dict[int, list[str]]) -> tuple[list[str], list[str]]:
    preset_opts = [f"Visi mēneši ({len(all_months)} mēn.)"]
    for yr in sorted(months_by_year.keys()):
        preset_opts.append(f"{yr}. gads ({len(months_by_year[yr])} mēn.)")
    if len(all_months) > 12:
        preset_opts.append("Pēdējie 12 mēneši")
    if len(all_months) >= 6:
        preset_opts.append("Pirmie 6 mēneši")
        preset_opts.append("Pēdējie 6 mēneši")
    preset_opts.append("Manuāla mēnešu izlase")

    if "working_period_preset" not in S or S.working_period_preset not in preset_opts:
        S.working_period_preset = preset_opts[0]
    if "working_months_active" not in S or not set(S.working_months_active).issubset(set(all_months)) or not S.working_months_active:
        S.working_months_active = list(all_months)

    return preset_opts, S.working_months_active


# ------------------------------------------------------------------ ASISTENTA IEKŠĒJAIS LOGS
def _render_assistant_popover_content(form_key: str) -> None:
    top_c1, top_c2 = st.columns([1.8, 1.2], vertical_alignment="center")
    with top_c1:
        st.markdown("**THRUVIA Asistents**")
    with top_c2:
        st.toggle(
            "Paplašināt logu",
            key=f"exp_tog_{form_key}",
            value=bool(S.get("assistant_expanded", False)),
            on_change=lambda: S.update(assistant_expanded=not S.get("assistant_expanded", False)),
        )

    if "global_chat" not in S:
        S.global_chat = []

    box_h = 430 if S.get("assistant_expanded", False) else 255
    chat_box = st.container(height=box_h)
    with chat_box:
        if not S.global_chat:
            st.caption(
                "Jautājiet par skaitļiem, TOC klasifikācijas atbilstību (vai konts pieder TVC vai OE), "
                "kur aplikācijā kas atrodas, vai palūdziet pārdēvēt un sakārtot apakšgrupas."
            )
        else:
            if len(S.global_chat) > 2:
                with st.expander(f"Iepriekšējā sarakste ({len(S.global_chat) - 2} ziņas)", expanded=False):
                    for old_m in S.global_chat[:-2]:
                        role_lbl = "Jūs" if old_m["role"] == "user" else "Eksperts"
                        st.markdown(f"**{role_lbl}:** {old_m['content']}")
                        st.markdown("---")

            recent_msgs = S.global_chat[-2:] if len(S.global_chat) >= 2 else S.global_chat
            for idx_m, msg in enumerate(recent_msgs):
                if msg["role"] == "assistant" and idx_m == len(recent_msgs) - 1:
                    st.markdown('<div id="toc-latest-answer-top"></div>', unsafe_allow_html=True)
                with st.chat_message(msg["role"]):
                    st.markdown(msg["content"])

            components.html(
                r"""
                <script>
                setTimeout(function() {
                    const anchor = window.parent.document.getElementById('toc-latest-answer-top');
                    if (anchor) { anchor.scrollIntoView({ behavior: 'smooth', block: 'start' }); }
                }, 80);
                </script>
                """,
                height=0,
            )

    pending_act = S.get("pending_assistant_action")
    if pending_act:
        with st.container(border=True):
            st.markdown(f"**Apstipriniet darbību:**  \n{pending_act.get('summary', 'Veikt izmaiņas')}")
            if pending_act.get("accounts"):
                st.caption("Konti: " + ", ".join(pending_act["accounts"]))
            ac_b1, ac_b2 = st.columns(2)
            with ac_b1:
                if st.button("Apstiprināt un izpildīt", key=f"confirm_act_{form_key}", type="primary", use_container_width=True):
                    ok_ex, msg_ex = execute_assistant_action(pending_act, profile)
                    S.pop("pending_assistant_action", None)
                    S.global_chat.append({"role": "assistant", "content": msg_ex})
                    st.rerun()
            with ac_b2:
                if st.button("Atcelt", key=f"cancel_act_{form_key}", use_container_width=True):
                    S.pop("pending_assistant_action", None)
                    st.rerun()

    with st.form(form_key, clear_on_submit=True):
        q_in = st.text_input("Jautājums", placeholder="Rakstiet savu jautājumu šeit...", label_visibility="collapsed")
        f_c1, f_c2 = st.columns([2.2, 1.2])
        sub_q = f_c1.form_submit_button("Sūtīt tekstu", type="primary", use_container_width=True)
        clr_q = f_c2.form_submit_button("Notīrīt", use_container_width=True)
        if sub_q and q_in.strip():
            S.global_chat.append({"role": "user", "content": q_in.strip()})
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
            S["asist_audio_ver"] = S.get("asist_audio_ver", 0) + 1
            st.rerun()

    if hasattr(st, "audio_input"):
        v_col1, v_col2 = st.columns([1.8, 1.2], vertical_alignment="bottom")
        with v_col1:
            asist_audio = st.audio_input(
                "Balss jautājums (spiediet mikrofonu)",
                key=f"asist_voice_{form_key}_{S.get('asist_audio_ver', 0)}",
            )
        with v_col2:
            manual_voice_send = st.button(
                "Sūtīt balss ziņu",
                key=f"send_voice_always_{form_key}",
                type="primary",
                use_container_width=True,
            )

        if asist_audio is not None:
            a_bytes = asist_audio.getvalue()
            a_hash = hashlib.md5(a_bytes).hexdigest()
            if S.get("last_asist_audio_hash") != a_hash or manual_voice_send:
                S["last_asist_audio_hash"] = a_hash
                with st.spinner("Atpazīst balss jautājumu un gatavo atbildi..."):
                    transcribed_q, err_v = transcribe_wav_bytes_lv(a_bytes)
                    if transcribed_q:
                        S.global_chat.append({"role": "user", "content": transcribed_q})
                        try:
                            ans, act_obj, t_tok, t_eur = ask_global_assistant(transcribed_q, profile)
                            profile.log_api_usage(t_tok, t_eur)
                            if act_obj:
                                S.pending_assistant_action = act_obj
                        except Exception as e:
                            ans = f"Kļūda: {e}"
                        S.global_chat.append({"role": "assistant", "content": ans})
                        S["asist_audio_ver"] = S.get("asist_audio_ver", 0) + 1
                        st.rerun()
                    elif err_v:
                        st.warning(err_v)
        elif manual_voice_send:
            st.caption("Vispirms nospiediet apturēšanas pogu (Stop) pie mikrofona, lai pabeigtu balss ierakstu.")


# ------------------------------------------------------------------ 4. PELDOŠĀ AUGŠĒJĀ RĪKJOSLA AR LIELĀKĀM POGĀM UN TĪRĀM BIRKĀM
if is_demo_mode and not preview_demo_mode:
    pza_nav_lbl = "Apmaksāt un atvērt PZA" if onboard_status == "AWAITING_PAYMENT" else "Iesniegt savu PZA"
    PRIMARY_NAV = {
        "overview": "Pārskats (Demo)",
        "simulation": "Scenāriju simulācija (Demo)",
        "accounts_explorer": "Kontu struktūra (Demo)",
        "submit_pza": pza_nav_lbl,
    }
elif preview_demo_mode:
    PRIMARY_NAV = {
        "overview": "Pārskats (Demo)",
        "simulation": "Scenāriju simulācija (Demo)",
        "accounts_explorer": "Kontu struktūra (Demo)",
    }
else:
    PRIMARY_NAV = {
        "overview": "Pārskats",
        "simulation": "Scenāriju simulācija",
        "accounts_explorer": "Kontu struktūra",
        "archive": "Atskaites un Simulācijas",
        "ingest": "+ Jauns PZA",
    }

active_rep_label = (
    S.loaded_report_meta.get("report_name")
    if S.get("loaded_report_meta")
    else ("Jauns aprēķins" if "result" in S else "Nav izvēlēta")
)

# Aprēķinām konkrēto redzamo periodu augšējai joslai
_top_period_txt = ""
if S.get("result") is not None:
    _am_cols = [c for c in S.result.amounts.columns if not ("YTD" in c or "AVG" in c or "KOPĀ" in c or "TOTAL" in c)]
    _sel_cols = [m for m in _am_cols if m in S.get("working_months_active", _am_cols)] or _am_cols
    _top_period_txt = f" &nbsp;|&nbsp; Periods: <b>{fmt_period_span(_sel_cols)}</b>"

unsaved_badge_html = (
    '&nbsp; <span class="unsaved-pill">Nesaglabātas izmaiņas</span>'
    if (S.get("has_unsaved_changes") and not is_demo_mode)
    else ""
)
demo_badge_html = '&nbsp; <span class="demo-pill">DEMO</span>' if is_demo_mode else ""
trial_badge_html = (
    f'&nbsp; <span class="trial-pill">Demo atlicis: {sub_info["time_left_str"]}</span>'
    if (sub_info["code"] == "TRIAL" and sub_info.get("time_left_str") and not preview_demo_mode)
    else ""
)


def _build_module_status_tray_html() -> str:
    chips = []
    res_now = S.get("result")
    all_m_now = (
        [c for c in res_now.amounts.columns if not ("YTD" in c or "AVG" in c or "KOPĀ" in c or "TOTAL" in c)]
        if res_now is not None
        else []
    )
    sel_m_now = [m for m in all_m_now if m in S.get("working_months_active", all_m_now)] or all_m_now

    if active_modules.get("valves"):
        if res_now is not None and sel_m_now:
            v_s = compute_valves_summary(res_now.amounts, res_now.row_kinds, sel_m_now, ws_cfg.get("valves", {}))
            if v_s["exceeded_count"] > 0:
                chips.append(
                    f'<span class="mod-chip mod-chip-alert"><span class="mod-dot mod-dot-red"></span>Ventiļi · {v_s["exceeded_count"]}</span>'
                )
            elif v_s["configured_count"] > 0:
                chips.append('<span class="mod-chip"><span class="mod-dot mod-dot-green"></span>Ventiļi</span>')
            else:
                chips.append('<span class="mod-chip"><span class="mod-dot mod-dot-neutral"></span>Ventiļi</span>')
        else:
            chips.append('<span class="mod-chip"><span class="mod-dot mod-dot-green"></span>Ventiļi</span>')

    if active_modules.get("investments"):
        inv_txt = "Investīcijas"
        if res_now is not None and sel_m_now:
            acc_s = S.get("loaded_account_details") or []
            pza_i, _ = compute_pza_investments_by_month(acc_s, sel_m_now)
            man_i = sum(
                float(x.get("amount", 0) or 0)
                for x in ws_cfg.get("investments", {}).get("manual", [])
                if not x.get("month") or x.get("month") in sel_m_now
            )
            tot_i = float(pza_i.sum()) + man_i
            if tot_i > 0:
                inv_txt = f"Investīcijas · {fmt_num(tot_i)} €"
        chips.append(f'<span class="mod-chip">{inv_txt}</span>')

    if active_modules.get("warehouse"):
        wh_txt = "Noliktava"
        if res_now is not None and sel_m_now:
            wh_s = compute_warehouse_summary(res_now.amounts, sel_m_now, ws_cfg.get("warehouse", {}), all_report_months=all_m_now)
            if abs(wh_s["last_val"]) > 0.5:
                wh_txt = f"Noliktava · {fmt_num(wh_s['last_val'])} €"
        chips.append(f'<span class="mod-chip">{wh_txt}</span>')

    if not chips:
        return ""
    return f'<div class="status-tray">{"".join(chips)}</div>'


def _render_modules_popover_content(key_sfx: str) -> None:
    st.markdown("**Papildmoduļi (TOC)**")
    st.caption("Ieslēdziet nepieciešamās funkcijas — tās automātiski parādīsies statusa joslā un sadaļā Pārskats.")

    mod_meta = [
        ("valves", "Ventiļu sistēma (OE limiti)", "Uzstādiet mēneša limitus (arī uz priekšu) un redziet statusu tieši finanšu tabulā."),
        ("investments", "Investīcijas (I — ārpus OE)", "Atdaliet CAPEX / attīstības ieguldījumus no OE un redziet tos zem galvenās tabulas."),
        ("warehouse", "Noliktavas atlikumi (I)", "Automātiskais S − TVC izlīdzinošais rādītājs, manuālā ievade vai ERP fails."),
    ]
    changed_mod = False
    for m_key, m_lbl, m_help in mod_meta:
        old_v = bool(active_modules.get(m_key, False))
        new_v = st.toggle(m_lbl, value=old_v, help=m_help, key=f"mod_tog_{m_key}_{key_sfx}")
        if new_v != old_v:
            active_modules[m_key] = new_v
            if new_v:
                overview_layers[m_key] = True
            append_audit_event(
                profile, "Moduļi", m_lbl, "Ieslēgts" if old_v else "Izslēgts", "Ieslēgts" if new_v else "Izslēgts", persist=False
            )
            changed_mod = True

    if changed_mod:
        save_workspace_cfg(profile, ws_cfg)
        st.rerun()

    st.markdown("---")
    log_cnt = len(ws_cfg.get("audit_log", []))
    if st.button(f"Izmaiņu vēsture ({log_cnt})", key=f"mod_to_audit_{key_sfx}", use_container_width=True):
        S.nav_page = "audit_log"
        st.query_params["p"] = "audit_log"
        st.rerun()


def _render_account_menu_popover(key_sfx: str) -> None:
    st.markdown(f"**{S.active_profile}**")
    st.caption(sub_info["label"])
    st.markdown("---")

    st.caption("Interaktīvā apmācība:")
    if st.button("1. Pamatapmācība (6 soļi)", key=f"acc_menu_tut1_{key_sfx}", use_container_width=True):
        S.manual_tutorial_active = True
        S.tutorial_track = "basic"
        S.tutorial_step = 1
        S.nav_page = "overview"
        st.rerun()
    if st.button("2. Papildu apmācība (4 soļi)", key=f"acc_menu_tut2_{key_sfx}", use_container_width=True):
        S.manual_tutorial_active = True
        S.tutorial_track = "advanced"
        S.tutorial_step = 1
        S.nav_page = "overview"
        st.rerun()

    if not base_is_demo:
        if not preview_demo_mode:
            if st.button("Apskatīt Demo piemēru", key=f"acc_menu_demo_on_{key_sfx}", use_container_width=True):
                S.preview_demo_mode = True
                S.nav_page = "overview"
                st.rerun()
        else:
            if st.button("Atgriezties pie saviem datiem", key=f"acc_menu_demo_off_{key_sfx}", type="primary", use_container_width=True):
                S.preview_demo_mode = False
                S.manual_tutorial_active = False
                S.nav_page = "overview"
                st.rerun()

    st.markdown("---")
    if st.button("Klientu atbalsts / Sūdzības", key=f"acc_menu_sup_{key_sfx}", use_container_width=True):
        S.nav_page = "support"
        st.query_params["p"] = "support"
        st.rerun()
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
            S.view_mode = "admin_panel"
            S.preview_demo_mode = False
            S.manual_tutorial_active = False
            S.pop("admin_reviewing_client", None)
            st.rerun()
    st.markdown("---")
    if st.button("Iziet no sistēmas", key=f"acc_menu_out_{key_sfx}", use_container_width=True):
        st.query_params.clear()
        S.clear()
        st.rerun()


if (
    not S.get("is_admin", False)
    and (sub_info["expired"] or (onboard_status == "AWAITING_PAYMENT" and not sub_info["paid_access"]))
    and S.nav_page not in ("submit_pza", "settings", "about", "support")
):
    if sub_info["expired"] or onboard_status == "AWAITING_PAYMENT":
        S.nav_page = "submit_pza"
elif not S.get("is_admin", False) and onboard_status == "INTRO" and not sub_info["expired"] and S.nav_page not in ("about", "settings", "submit_pza", "support"):
    S.nav_page = "intro"

status_tray_html = _build_module_status_tray_html()
active_mod_cnt = sum(1 for v in active_modules.values() if v)
mod_btn_lbl = f"Moduļi ({active_mod_cnt})" if active_mod_cnt > 0 else "Moduļi"

with st.container():
    st.markdown('<div class="sticky-nav-marker"></div>', unsafe_allow_html=True)

    if S.nav_page == "intro" or (sub_info["expired"] and not S.get("is_admin", False)):
        ih1, ih2, ih3, ih4 = st.columns([3.8, 0.95, 0.95, 0.9], vertical_alignment="center")
        with ih1:
            st.markdown(
                f'<div class="top-brand-bar">'
                f'<span class="top-brand-title">THRUVIA</span>'
                f'<span class="top-brand-sub"><b>{S.active_profile}</b>{trial_badge_html}</span>'
                f'</div>',
                unsafe_allow_html=True,
            )
        with ih2:
            if st.button("Atbalsts", key="top_sup_min_btn", use_container_width=True):
                S.nav_page = "support"
                st.rerun()
        with ih3:
            if st.button("Par THRUVIA", key="top_about_min_btn", use_container_width=True):
                S.nav_page = "about"
                st.rerun()
        with ih4:
            with st.popover("Profils", use_container_width=True):
                _render_account_menu_popover("intro")
    elif S.hide_top_toolbar:
        c_tray_min, col_mod_m, col_asist, col_prof, col_arr = st.columns([4.1, 0.9, 0.95, 0.85, 0.35], vertical_alignment="center")
        with c_tray_min:
            st.markdown(f'<div class="top-brand-bar"><span class="top-brand-title" style="font-size:17px;">THRUVIA</span>{status_tray_html}</div>', unsafe_allow_html=True)
        with col_mod_m:
            with st.popover(mod_btn_lbl, use_container_width=True):
                _render_modules_popover_content("min")
        with col_asist:
            with st.popover("Asistents", use_container_width=True):
                _render_assistant_popover_content("side_agent_form_min")
        with col_prof:
            with st.popover("Profils", use_container_width=True):
                _render_account_menu_popover("min")
        with col_arr:
            if st.button("▼", help="Rādīt rīkjoslu", use_container_width=True):
                S.hide_top_toolbar = False
                st.rerun()
    else:
        hdr_left, hdr_mod, hdr_asist, hdr_about, hdr_sup, hdr_prof, hdr_arr = st.columns([3.5, 0.88, 0.92, 0.95, 0.82, 0.82, 0.35], vertical_alignment="center")
        with hdr_left:
            st.markdown(
                f'<div class="top-brand-wrap">'
                f'<div class="top-brand-bar">'
                f'<span class="top-brand-title">THRUVIA</span>'
                f'<span class="top-brand-sub"><b>{S.active_profile}</b>{_top_period_txt}{demo_badge_html}{unsaved_badge_html}{trial_badge_html}</span>'
                f'</div>'
                f'{status_tray_html}'
                f'</div>',
                unsafe_allow_html=True,
            )
        with hdr_mod:
            with st.popover(mod_btn_lbl, use_container_width=True):
                _render_modules_popover_content("full")
        with hdr_asist:
            with st.popover("Asistents", use_container_width=True):
                _render_assistant_popover_content("side_agent_form")
        with hdr_about:
            about_type = "primary" if S.nav_page == "about" else "secondary"
            if st.button("Par THRUVIA", key="top_about_btn", type=about_type, use_container_width=True):
                S.nav_page = "about"
                st.query_params["p"] = "about"
                st.rerun()
        with hdr_sup:
            sup_type = "primary" if S.nav_page == "support" else "secondary"
            if st.button("Atbalsts", key="top_sup_btn", type=sup_type, use_container_width=True):
                S.nav_page = "support"
                st.query_params["p"] = "support"
                st.rerun()
        with hdr_prof:
            with st.popover("Profils", use_container_width=True):
                _render_account_menu_popover("full")
        with hdr_arr:
            if st.button("▲", help="Paslēpt rīkjoslu", use_container_width=True):
                S.hide_top_toolbar = True
                st.rerun()

        st.markdown('<div class="nav-divider-line"></div>', unsafe_allow_html=True)

        nav_widths = (
            [1.05, 1.35, 1.2, 1.35] if (is_demo_mode and not preview_demo_mode)
            else ([1.2, 1.4, 1.2] if preview_demo_mode else [1.0, 1.25, 1.15, 1.35, 1.05])
        )
        nav_cols = st.columns(nav_widths)
        for idx_n, (n_key, n_label) in enumerate(PRIMARY_NAV.items()):
            btn_type = "primary" if S.nav_page == n_key else "secondary"
            if nav_cols[idx_n].button(n_label, key=f"top_nav_{n_key}", type=btn_type, use_container_width=True):
                S.nav_page = n_key
                st.query_params["p"] = n_key
                st.rerun()

if preview_demo_mode and not base_is_demo:
    pd_c1, pd_c2 = st.columns([3.4, 1.2], vertical_alignment="center")
    with pd_c1:
        st.info("**Demo piemēra priekšskatījums (SIA Baltic Metal).** Jūsu uzņēmuma īstie dati ir drošībā un netiek mainīti.")
    with pd_c2:
        if st.button("← Atgriezties pie saviem datiem", type="primary", use_container_width=True, key="exit_demo_preview_bar"):
            S.preview_demo_mode = False
            S.manual_tutorial_active = False
            S.nav_page = "overview"
            st.rerun()


# ------------------------------------------------------------------ 5. ADMIN PĀRBAUDES JOSLA (APSTIPRINĀT STRUKTŪRU -> ATVĒRT APMAKSAI)
def finalize_admin_pza_approval(client_name: str, client_store: SupabaseProfileStore, direct_activate: bool = False) -> None:
    if direct_activate:
        update_company_onboarding_status(
            admin_store, client_name, new_onboard_status="APPROVED", new_plan_code="ACTIVE",
            welcome_seen="0", mark_pza_approved=True, setup_paid="1"
        )
    else:
        # Pēc struktūras apstiprināšanas atveras apmaksas solis (AWAITING_PAYMENT)!
        update_company_onboarding_status(
            admin_store, client_name, new_onboard_status="AWAITING_PAYMENT",
            welcome_seen="0", mark_pza_approved=True
        )
    for pf in client_store.list_reports():
        if str(pf.get("file_name", "")).startswith("PENDING_PZA::"):
            client_store.delete_report(pf["id"])

    sent_ok, mail_msg, subj, body = send_approval_email_to_client(
        to_email=S.get("company_email", ""),
        company_name=client_name,
        contact_name=S.get("company_contact", ""),
        billing_cfg=billing_cfg,
        for_payment_gate=(not direct_activate),
    )
    S.last_approval_email_result = {
        "sent": sent_ok,
        "msg": mail_msg,
        "to_email": S.get("company_email", ""),
        "subject": subj,
        "body": body,
    }
    S.pop("admin_reviewing_client", None)
    S.view_mode = "admin_panel"
    st.rerun()


if S.get("is_admin", False) and onboard_status == "PENDING_WAIT":
    with st.container(border=True):
        ar1, ar2, ar3 = st.columns([2.5, 1.6, 0.9], vertical_alignment="center")
        with ar1:
            st.markdown(
                f"**Admin PZA pārbaudes režīms (`{S.active_profile}`):** "
                "Kad struktūra un konti ir sakārtoti, apstipriniet — tad klientam atvērsies apmaksas logs un aizies e-pasts."
            )
        with ar2:
            if st.button("Apstiprināt struktūru (Atvērt apmaksai)", type="primary", use_container_width=True, key="adm_bar_approve_now"):
                finalize_admin_pza_approval(S.active_profile, profile, direct_activate=False)
        with ar3:
            if st.button("← Admin panelis", use_container_width=True, key="adm_bar_back"):
                S.pop("admin_reviewing_client", None)
                S.view_mode = "admin_panel"
                st.rerun()


# ------------------------------------------------------------------ 6. KLIENTA SAGAIDĪŠANA PĒC APMAKSAS UN AKTIVIZĒŠANAS
if (
    not S.get("is_admin", False)
    and onboard_status == "APPROVED"
    and sub_info["paid_access"]
    and welcome_seen_flag == "0"
    and S.nav_page not in ("about", "support")
):
    st.markdown(
        f'<div class="welcome-approved-box">'
        f'<div style="font-size:17px; font-weight:700; color:#065F46; margin-bottom:6px;">Jūsu THRUVIA profils ir pilnībā aktivizēts</div>'
        f'<div style="font-size:13.5px; color:#064E3B; line-height:1.55;">'
        f'Jūsu apstiprinātais PZA pārskats un visi rīki tagad ir gatavi darbam.<br>'
        f'• <b>Abonements:</b> {sub_info["label"]} (līdz {MAX_PZA_PER_MONTH} jauniem PZA mēnesī).<br>'
        f'• Jebkurā brīdī varat iziet <b>1. Pamatapmācību</b> vai <b>2. Papildu apmācību</b> uz saviem datiem caur <i>Profils</i>.'
        f'</div></div>',
        unsafe_allow_html=True,
    )
    wc1, wc2, _ = st.columns([1.4, 1.6, 2.0])
    with wc1:
        if st.button("Sapratu, sākt darbu", type="primary", use_container_width=True, key="btn_welcome_ack"):
            update_company_onboarding_status(admin_store, S.active_profile, "APPROVED", welcome_seen="1")
            st.rerun()
    with wc2:
        if st.button("Iziet Pamatapmācību uz saviem datiem", use_container_width=True, key="btn_welcome_tut"):
            update_company_onboarding_status(admin_store, S.active_profile, "APPROVED", welcome_seen="1")
            S.manual_tutorial_active = True
            S.tutorial_track = "basic"
            S.tutorial_step = 1
            S.nav_page = "overview"
            st.rerun()


# ------------------------------------------------------------------ 7. DIVU DAĻU APMĀCĪBA VIENĀ LĪELĀ RĀMĪ AR POGĀM APAKŠĀ UN PRECĪZU RITINĀŠANU
TUTORIAL_BASIC = [
    {
        "step": 1, "page": "overview", "focus": "period",
        "title": "Darba periods, mēnešu izlase un PDF pārskats",
        "html": (
            "Šī rīkjosla nosaka, par kuru konkrēto laika posmu skatāties finanšu datus:"
            "<ul>"
            "<li><b>Aktīvais darba periods & Mēnešu izlase:</b> izvēlieties visus mēnešus, gadu, pēdējos 6/12 mēnešus vai manuālu izlasi. <b>Izvēlētais periods uzreiz darbojas arī Scenāriju simulācijā</b> un tiek skaidri parādīts katrā tabulā un grafikā.</li>"
            "<li><b>Saglabāt skatu / Versiju:</b> maksas versijā jebkuru griezumu var saglabāt kā atsevišķu versiju, nesabojājot oriģinālo atskaiti.</li>"
            "<li><b>Lejupielādēt PDF:</b> sagatavo profesionālu A4 prezentācijas pārskatu ar THRUVIA un jūsu uzņēmuma nosaukumu.</li>"
            "</ul>"
        ),
    },
    {
        "step": 2, "page": "overview", "focus": "main",
        "title": "Galvenā TOC finanšu tabula — uzņēmums 5 skaidrās rindās",
        "html": (
            "TOC Caurlaidības grāmatvedība sakārto visu uzņēmuma PZA 5 saprotamās rindās (un visas tabulas ritinās uz sāniem <b>sinhroni kopā</b>):"
            "<ul>"
            "<li><b>S (Ieņēmumi, dzeltena):</b> visa realizācijas nauda, kas ienāk no klientiem.</li>"
            "<li><b>TVC (Pilnībā mainīgās izmaksas, brūna):</b> tikai izmaksas, kas mainās 1:1 ar pārdošanu (izejvielas, materiāli, iepakojums un tiešā piegāde klientam).</li>"
            "<li><b>T (Caurlaidība, zila):</b> <code>S − TVC</code> — jaunā nauda, ko uzņēmums nopelna pēc pilnībā mainīgo izmaksu segšanas.</li>"
            "<li><b>OE (Uzturēšanas izmaksas, persiku):</b> algas (vienmēr augšā), pārdošanas komisijas, telpas, mārketings, iekārtu serviss un birojs.</li>"
            "<li><b>NP (TOC Neto peļņa, zaļa):</b> <code>T − OE</code> — reālais operatīvais rezultāts bez nolietojuma un uzkrājumiem.</li>"
            "</ul>"
        ),
    },
    {
        "step": 3, "page": "overview", "focus": "kpi",
        "title": "Produktivitātes un atdeves rādītāji (RATIO)",
        "html": (
            "Šī tabula tulko eiro summas skaidros koeficientos ar luksofora krāsām:"
            "<ul>"
            "<li><b>PR = T / OE (Produktivitāte):</b> cik eiro Caurlaidības rodas uz katru 1 € uzturēšanas izmaksu. &lt; 1.00 = zaudējumi; 1.00–1.14 = maza rezerve; <b>≥ 1.15</b> = stabila peļņa.</li>"
            "<li><b>T% = T / S:</b> cik procentu no katra apgrozījuma eiro paliek uzņēmumā pēc TVC. Zinot T% un OE, uzreiz redzams nepieciešamais realizācijas apjoms (<b>S</b>).</li>"
            "<li><b>Eiro Sales / Eiro algas:</b> cik eiro pārdošanas ģenerē katrs darba algās iztērētais eiro.</li>"
            "</ul>"
        ),
    },
    {
        "step": 4, "page": "overview", "focus": "cum",
        "title": "Uzkrājošie rādītāji — sezonalitātes un mēnešu svārstību izlīdzināšana",
        "html": (
            "Reālā uzņēmumā <b>mēneši stipri svārstās un daudziem biznesiem ir izteikta sezonalitāte</b> (piem., vājāki ziemas vai vasaras mēneši, lielāki izejvielu iepirkumi pirms sezonas):"
            "<ul>"
            "<li><b>Kāpēc uzkrājošie ir izcils analīzes instruments:</b> katrs mēnesis tiek pieskaitīts iepriekšējiem no finanšu gada sākuma, izlīdzinot īstermiņa svārstības.</li>"
            "<li><b>Skaidra kopaina:</b> uzreiz redzams, kā gada gaitā krājas <b>S</b>, <b>T</b> un <b>NP</b>, neļaujot vienam vājam vai izcilam mēnesim maldināt vadības lēmumus.</li>"
            "</ul>"
        ),
    },
    {
        "step": 5, "page": "overview", "focus": "charts",
        "title": "Dinamikas grafiki un Virtuālā eksperta ieteikumi",
        "html": (
            "Grafiki sekundes laikā atklāj tendences, kuras tabulā var nepamanīt:"
            "<ul>"
            "<li><b>Galveno rādītāju dinamika:</b> skatieties uz attālumu starp <b>zilo līniju (T)</b> un <b>persiku līniju (OE)</b> — jo augstāk T virs OE, jo lielāka peļņa. Augšā pa labi pārslēdzams uz <i>Uzkrājošie rādītāji</i>.</li>"
            "<li><b>Apakšējie grafiki:</b> punktētās līnijas rāda ilgtermiņa trendu produktivitātei un algu atdevei.</li>"
            "<li><b>Virtuālā eksperta ieteikumi (zem grafikiem):</b> poga 'Pieprasīt virtuālā eksperta ieteikumus' aprēķina nepieciešamo realizācijas apjomu (<b>S</b>) lūzuma punktam un dod praktiskus ieteikumus.</li>"
            "</ul>"
        ),
    },
    {
        "step": 6, "page": "simulation", "focus": "sim_all",
        "title": "Scenāriju simulācija, Jauns produkts un saglabāšana",
        "html": (
            "Šī ir jūsu vadības lēmumu smilšu kaste — pārbaudiet ideju ietekmi uz peļņu, nemainot faktiskos datus:"
            "<ul>"
            "<li><b>Aprakstiet tekstā vai balsī:</b> ierakstiet parastā valodā (piem., 'Paceļam cenas par 6% un palielinām mārketingu par +2 000 €') — MI pats aizpildīs skaitļus.</li>"
            "<li><b>Manuālā ievade & Jauns produkts:</b> dubultklikšķis uz <i>Izmaiņa %</i> / <i>+/- €</i> vai pievienojiet jaunu produktu 2. sadaļā.</li>"
            "<li><b>Rezultāts un saglabāšana:</b> apakšā uzreiz salīdzināt Bāzi pret Simulāciju (Δ € un PR) un varat saglabāt scenāriju arhīvā.</li>"
            "</ul>"
        ),
    },
]

TUTORIAL_ADVANCED = [
    {
        "step": 1, "page": "overview", "focus": "modules",
        "title": "Papildmoduļi (Moduļi): Ventiļi, Investīcijas un Noliktava",
        "html": (
            "Augšējā joslā spiediet <b>Moduļi</b> — tur varat ieslēgt vai izslēgt 3 papildrīkus, kas uzreiz parādās arī Pārskatā virs tabulas:"
            "<ul>"
            "<li><b>Ventiļu sistēma (OE limiti):</b> uzlieciet OE tēriņu griestus (arī uz priekšu nākamajiem mēnešiem). Ieslēdzot <i>Ventiļi tabulā</i>, OE cipari iekrāsojas <b>tumši zaļi</b> (normā) vai <b>sarkani</b> (pārsniegts), un, uzbraucot ar kursoru, redzat Ventili, Faktu, Starpību un Procentus.</li>"
            "<li><b>Investīcijas (I — ārpus OE):</b> atdaliet CAPEX/iekārtu pirkumus no OE un parādiet tos zem galvenās tabulas.</li>"
            "<li><b>Noliktavas atlikumi (I):</b> 1 kompakta rinda zem galvenās tabulas (S − TVC izlīdzinošais no perioda sākuma, vai manuālā ievade / ERP fails).</li>"
            "</ul>"
        ),
    },
    {
        "step": 2, "page": "accounts_explorer", "focus": "accounts_why",
        "title": "Kontu struktūra (1/2) — TOC iedalījums un jaunu mēnešu pievienošana",
        "html": (
            "Šeit vienmēr redzat, kuri konkrētie PZA konti veido katru finanšu tabulas rindu:"
            "<ul>"
            "<li><b>TOC loģika:</b> pie <b>TVC (pilnībā mainīgajām izmaksām)</b> liek tikai izejvielas, materiālus, iepakojumu un tiešo piegādi. Algas, pārdošanas komisijas, telpas un serviss ir pie <b>OE</b>, bet nolietojums tiek izslēgts.</li>"
            "<li><b>Nākamā mēneša PZA:</b> pēc sākotnējās pārbaudes sistēma atceras jūsu struktūru — nākamajā mēnesī sadaļā <i>+ Jauns PZA</i> aģents automātiski pievieno jaunos mēnešus klāt (līdz 3 PZA mēnesī).</li>"
            "</ul>"
        ),
    },
    {
        "step": 3, "page": "accounts_explorer", "focus": "accounts_tools",
        "title": "Kontu struktūra (2/2) — 4 vadības cilnes kontu pārkārtošanai",
        "html": (
            "Vadības panelī ir 4 praktiski rīki struktūras pielāgošanai (pirms lielās grupas S/TVC/OE maiņas vienmēr iesakām pajautāt Asistentam):"
            "<ul>"
            "<li><b>1. Pārvietot kontus:</b> pārlieciet vienu vai vairākus kontus uz citu apakšgrupu (t.sk. uz Investīcijām).</li>"
            "<li><b>2. Apvienot / 3. Izveidot jaunu / 4. Pārdēvēt apakšgrupu:</b> pielāgojiet tabulas rindas sava uzņēmuma valodai.</li>"
            "</ul>"
        ),
    },
    {
        "step": 4, "page": "overview", "focus": "assistant",
        "title": "MI Asistents, Izmaiņu vēsture un Klientu atbalsts",
        "html": (
            "Noslēdzošais papildu apmācības solis — trīs svarīgi palīgi augšējā joslā:"
            "<ul>"
            "<li><b>Asistents:</b> darbojas tekstā un balsī — skaidro skaitļus, pārbauda TOC teorijas atbilstību un pēc apstiprinājuma var pārdēvēt vai sakārtot tabulas rindas.</li>"
            "<li><b>Atbalsts (vai Profils → Klientu atbalsts):</b> tieša vieta jautājumiem, ieteikumiem vai sūdzībām izstrādātājam.</li>"
            "<li><b>Profils → Izmaiņu vēsture:</b> pilns žurnāls par to, kas, kad un ko mainīja.</li>"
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

is_tutorial_running = (
    (not S.get("is_admin", False) and not sub_info["expired"] and onboard_status == "TUTORIAL")
    or bool(S.get("manual_tutorial_active", False))
)

if is_tutorial_running and S.nav_page not in ("intro", "submit_pza", "about", "settings", "audit_log", "support"):
    cur_t_step = max(1, min(len(active_tut_list), int(S.get("tutorial_step", 1))))
    tut_active_cfg = active_tut_list[cur_t_step - 1]
    tut_active_focus = tut_active_cfg["focus"]

    if S.nav_page != tut_active_cfg["page"]:
        rb1, rb2 = st.columns([3.5, 1.3], vertical_alignment="center")
        with rb1:
            st.info(f"{tut_track_lbl.title()} — {cur_t_step}. solis ({tut_active_cfg['title']}) atrodas citā sadaļā.")
        with rb2:
            if st.button("Atgriezties pie apmācības soļa →", type="primary", use_container_width=True, key="tut_jump_back"):
                S.nav_page = tut_active_cfg["page"]
                st.rerun()


def _render_tutorial_footer_buttons(expected_focus: str) -> None:
    if tut_active_cfg is None:
        return
    step_n = tut_active_cfg["step"]
    tot_n = len(active_tut_list)
    st.markdown('<div class="tut-footer-sep"></div>', unsafe_allow_html=True)

    if is_demo_mode and not preview_demo_mode:
        b1, b2, b3, b4 = st.columns([0.85, 1.25, 1.15, 1.25], vertical_alignment="center")
        with b1:
            if step_n > 1 and st.button("← Iepriekšējais", use_container_width=True, key=f"tut_prev_{expected_focus}"):
                new_s = step_n - 1
                S.tutorial_step = new_s
                S.nav_page = active_tut_list[new_s - 1]["page"]
                st.rerun()
        with b2:
            if step_n < tot_n:
                if st.button("Nākamais solis →", type="primary", use_container_width=True, key=f"tut_next_{expected_focus}"):
                    new_s = step_n + 1
                    S.tutorial_step = new_s
                    S.nav_page = active_tut_list[new_s - 1]["page"]
                    st.rerun()
            elif tut_track == "basic":
                if st.button("Turpināt → 2. Papildu apmācība", type="primary", use_container_width=True, key=f"tut_to_adv_{expected_focus}"):
                    S.tutorial_track = "advanced"
                    S.tutorial_step = 1
                    S.nav_page = TUTORIAL_ADVANCED[0]["page"]
                    st.rerun()
            else:
                if st.button("Iesniegt sava uzņēmuma PZA →", type="primary", use_container_width=True, key=f"tut_done_{expected_focus}"):
                    S.manual_tutorial_active = False
                    if onboard_status == "TUTORIAL":
                        update_company_onboarding_status(admin_store, S.active_profile, "DEMO_FREE")
                    S.nav_page = "submit_pza"
                    st.rerun()
        with b3:
            if st.button("Izlaist → Brīvi Demo", use_container_width=True, key=f"tut_free_demo_{expected_focus}"):
                S.manual_tutorial_active = False
                if onboard_status == "TUTORIAL":
                    update_company_onboarding_status(admin_store, S.active_profile, "DEMO_FREE")
                st.rerun()
        with b4:
            if st.button("Izlaist → Iesniegt PZA", use_container_width=True, key=f"tut_skip_pza_{expected_focus}"):
                S.manual_tutorial_active = False
                if onboard_status == "TUTORIAL":
                    update_company_onboarding_status(admin_store, S.active_profile, "DEMO_FREE")
                S.nav_page = "submit_pza"
                st.rerun()
    else:
        b1, b2, b3, _ = st.columns([0.9, 1.35, 1.15, 1.4], vertical_alignment="center")
        with b1:
            if step_n > 1 and st.button("← Iepriekšējais", use_container_width=True, key=f"tut_prev_{expected_focus}"):
                new_s = step_n - 1
                S.tutorial_step = new_s
                S.nav_page = active_tut_list[new_s - 1]["page"]
                st.rerun()
        with b2:
            if step_n < tot_n:
                if st.button("Nākamais solis →", type="primary", use_container_width=True, key=f"tut_next_{expected_focus}"):
                    new_s = step_n + 1
                    S.tutorial_step = new_s
                    S.nav_page = active_tut_list[new_s - 1]["page"]
                    st.rerun()
            elif tut_track == "basic":
                if st.button("Turpināt → 2. Papildu apmācība", type="primary", use_container_width=True, key=f"tut_to_adv_p_{expected_focus}"):
                    S.tutorial_track = "advanced"
                    S.tutorial_step = 1
                    S.nav_page = TUTORIAL_ADVANCED[0]["page"]
                    st.rerun()
            else:
                if st.button("Pabeigt apmācību ✓", type="primary", use_container_width=True, key=f"tut_done_paid_{expected_focus}"):
                    S.manual_tutorial_active = False
                    st.rerun()
        with b3:
            if st.button("Aizvērt apmācību", use_container_width=True, key=f"tut_close_paid_{expected_focus}"):
                S.manual_tutorial_active = False
                st.rerun()


def _inject_precise_tutorial_scroll_js() -> None:
    """Precīzi norullē ekrānu tā, lai vienotā zilā apmācības rāmja augšmala nostājas tieši zem tumšās rīkjoslas."""
    components.html(
        r"""
        <script>
        (function() {
            function scrollToUnifiedFrame() {
                const doc = window.parent.document;
                const marker = doc.getElementById('tut-focus-anchor');
                if (!marker) return;
                const frame = marker.closest('[data-testid="stVerticalBlockBorderWrapper"]') || marker.parentElement || marker;
                const navMarker = doc.querySelector('div.sticky-nav-marker');
                const navBar = navMarker ? navMarker.closest('div[data-testid="stVerticalBlock"] > div') : null;
                const navBottom = navBar ? (navBar.getBoundingClientRect().bottom + 14) : 178;

                const scroller = doc.querySelector('[data-testid="stAppViewContainer"]') || doc.querySelector('section.main') || doc.documentElement;
                const fRect = frame.getBoundingClientRect();
                if (scroller && scroller.scrollHeight > scroller.clientHeight + 20) {
                    const targetTop = scroller.scrollTop + fRect.top - navBottom;
                    scroller.scrollTo({ top: Math.max(0, targetTop), behavior: 'smooth' });
                } else {
                    const targetTop = window.parent.scrollY + fRect.top - navBottom;
                    window.parent.scrollTo({ top: Math.max(0, targetTop), behavior: 'smooth' });
                }
            }
            setTimeout(scrollToUnifiedFrame, 120);
            setTimeout(scrollToUnifiedFrame, 420);
            setTimeout(scrollToUnifiedFrame, 850);
        })();
        </script>
        """,
        height=0,
    )


@contextmanager
def tutorial_spotlight_box(expected_focus: str, dim_when_inactive: bool = True):
    """
    VIENOTAIS APMĀCĪBAS RĀMIS:
    - Ja šī zona ir aktīvais apmācības solis: apvieno paskaidrojumu + saturu (yield) + navigācijas pogas apakšā VIENĀ zilā rāmī!
    - Ja aktīvs ir cits solis: pieklusina šo zonu (dim), lai acīs būtu tikai aktīvais apmācības bloks.
    - Ja apmācība nav aktīva: parāda saturu parasti, bez liekiem rāmjiem.
    """
    is_active = bool(tut_active_cfg is not None and tut_active_focus == expected_focus)
    is_dimmed = bool(tut_active_cfg is not None and tut_active_focus != expected_focus and dim_when_inactive)

    if is_active:
        step_n = tut_active_cfg["step"]
        tot_n = len(active_tut_list)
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
            yield
            _render_tutorial_footer_buttons(expected_focus)
        _inject_precise_tutorial_scroll_js()
    elif is_dimmed:
        with st.container():
            st.markdown('<div class="tut-dim-marker"></div>', unsafe_allow_html=True)
            yield
    else:
        yield


if not S.get("is_admin", False) and onboard_status == "PENDING_WAIT" and not preview_demo_mode and S.nav_page not in ("intro", "submit_pza", "about", "settings", "audit_log", "support"):
    with st.container(border=True):
        pw_c1, pw_c2 = st.columns([2.8, 1.2], vertical_alignment="center")
        with pw_c1:
            st.markdown(
                "**Jūsu PZA fails ir saņemts struktūras pārbaudei.**  \n"
                "Tiklīdz speciālists pārbaudīs un apstiprinās struktūru, nosūtīsim jums e-pastu un atvērsies apmaksas solis darba profila atbloķēšanai. "
                "Tikmēr brīvi izmēģiniet Demo versiju."
            )
        with pw_c2:
            if st.button("Iesniegt atjaunotu PZA", use_container_width=True, key="pw_goto_sub"):
                S.nav_page = "submit_pza"
                st.rerun()


# === BEIDZAS 2/3 DAĻA (zem šīs rindas līmēsi 3/3 daļu) ===
# === SĀKAS 3/3 DAĻA ===

# ==============================================================================
# POSMS -1: IEVADLAPA PĒC REĢISTRĀCIJAS (PAR THRUVIA UN TOC PAMATIEM PIRMS DEMO)
# ==============================================================================
if S.nav_page == "intro":
    _, mid_intro, _ = st.columns([0.5, 3.4, 0.5])
    with mid_intro:
        st.markdown("## Laipni lūgti THRUVIA")
        st.caption(
            f"Jums ir pieejama {billing_cfg['trial_days']} dienu bezmaksas Demo vide, kā arī iespēja uzreiz iesniegt "
            "sava uzņēmuma PZA struktūras pārbaudei (apmaksājat tikai pēc mūsu speciālista apstiprinājuma)."
        )

        with st.container(border=True):
            st.markdown("#### Kas ir THRUVIA un kādu problēmu tas atrisina?")
            st.markdown(
                """
                Grāmatvedībā uzkrāj vēsturiskus datus nodokļu un normatīvajām atskaitēm, taču tai nav metodes šo datu interpretācijai ikdienas vadības lēmumiem un nākotnes prognozēm.
                Tradicionālā pašizmaksas aprēķināšana mākslīgi sadala fiksētās izmaksas (algas, nomu, elektrību) pa produktiem un bieži rada maldīgus secinājumus.

                **THRUVIA** pārveido jūsu esošo PZA pārskatu vienkāršā vadības sistēmā, kas ļauj:
                * jebkurā brīdī bez papildu aprēķiniem redzēt biznesa attīstību dinamikā un novirzes no plānotā;
                * dažu minūšu laikā modelēt desmitiem attīstības scenāriju (cenu maiņa, jauns produkts, algu vai mārketinga izmaiņas) un uzreiz redzēt ietekmi uz kopējo peļņu;
                * strādāt ar **esošajiem grāmatvedības failiem** (Excel/CSV) — nemainot grāmatvedības programmu vai procesus.
                """
            )

        with st.container(border=True):
            st.markdown("#### Kas ir TOC (Ierobežojumu teorija) un Caurlaidības grāmatvedība?")
            st.markdown(
                """
                **Ierobežojumu teorija (*Theory of Constraints — TOC*)** raugās uz uzņēmumu kā vienotu sistēmu, kuras galvenais mērķis ir pelnīt naudu šodien un nākotnē.
                Tās finanšu metode — **Caurlaidības grāmatvedība (*Throughput Accounting*)** — sakārto finanšu datus skaidros vadības rādītājos:
                """
            )

            tc1, tc2, tc3 = st.columns(3)
            with tc1:
                st.info(
                    "**1. S — Ieņēmumi (Sales)**  \n"
                    "Visa nauda, kas ienāk uzņēmumā no klientiem par pārdotajām precēm vai pakalpojumiem."
                )
            with tc2:
                st.warning(
                    "**2. TVC — Pilnībā mainīgās izmaksas**  \n"
                    "Tikai tie izdevumi, kas ir saistīti tieši 1:1 ar pārdošanu (izejvielas, materiāli, iepakojums un tiešā piegāde klientam)."
                )
            with tc3:
                st.error(
                    "**3. OE — Uzturēšanas izmaksas**  \n"
                    "Visa nauda, kas jāmaksā attiecīgā periodā, lai uzņēmums darbotos — algas, pārdošanas komisijas, telpas, mārketings, iekārtu serviss, IT un administrācija."
                )

            st.markdown(
                """
                No šiem trim rādītājiem automātiski rodas galvenie vadības rezultāti:
                * **T = S − TVC (Caurlaidība / *Throughput*)** — jaunā nauda, ko uzņēmums patiesībā nopelna, lai segtu darbības izmaksas un gūtu peļņu.
                * **NP = T − OE (TOC Neto peļņa)** — reālais operatīvais darbības rezultāts (bez virtuālām grāmatvedības pozīcijām kā nolietojums).
                * **PR = T / OE (Produktivitāte)** — cik eiro Caurlaidības rodas uz katru 1 € uzturēšanas izmaksu (mērķis: **virs 1.15**).
                """
            )

        with st.container(border=True):
            st.markdown("#### Kā notiks darba uzsākšana?")
            st.markdown(
                f"""
                1. **2 daļu interaktīvā apmācība Demo vidē ({billing_cfg['trial_days']} dienas bez maksas):** Pamatapmācība (6 soļi) un Papildu apmācība (4 soļi) uz reālistiska, sezonāla ražošanas uzņēmuma parauga (*SIA Baltic Metal*).
                2. **PZA iesniegšana struktūras pārbaudei:** Jūs iesniedzat sava uzņēmuma PZA — mūsu speciālists pārbauda un apstiprina struktūru.
                3. **Apmaksa tikai pēc apstiprināšanas:** Tikai pēc struktūras apstiprināšanas atveras apmaksa (uzstādīšana **{billing_cfg['setup_fee_eur']} €** + abonements **{billing_cfg['monthly_price_eur']} €/mēn.**), un pēc apmaksas iegūstat piekļuvi savam PZA un visai aplikācijai.
                """
            )

        st.write("")
        ic1, ic2, ic3 = st.columns([1.65, 1.25, 1.45], vertical_alignment="center")
        with ic1:
            if st.button("Sākt 1. Pamatapmācību (6 soļi) →", type="primary", use_container_width=True, key="intro_start_demo"):
                update_company_onboarding_status(admin_store, S.active_profile, "TUTORIAL", mark_activity=True)
                S.tutorial_track = "basic"
                S.tutorial_step = 1
                S.nav_page = "overview"
                st.rerun()
        with ic2:
            if st.button("Brīvi apskatīt Demo versiju", use_container_width=True, key="intro_free_demo"):
                update_company_onboarding_status(admin_store, S.active_profile, "DEMO_FREE", mark_activity=True)
                S.manual_tutorial_active = False
                S.nav_page = "overview"
                st.rerun()
        with ic3:
            if st.button("Iesniegt sava uzņēmuma PZA pārbaudei", use_container_width=True, key="intro_skip_to_pza"):
                update_company_onboarding_status(admin_store, S.active_profile, "SUBMIT_PZA", mark_activity=True)
                S.nav_page = "submit_pza"
                st.rerun()


# ==============================================================================
# POSMS 0: PZA PĀRBAUDE -> ADMINA APSTIPRINĀJUMS -> APMAKSA UN PIEKĻUVE
# ==============================================================================
elif S.nav_page == "submit_pza":
    if sub_info["expired"] and not S.get("is_admin", False) and onboard_status != "AWAITING_PAYMENT":
        st.markdown(
            '<div class="disclaimer-urgent-box">'
            f'<b>Jūsu {billing_cfg["trial_days"]} dienu bezmaksas Demo piekļuve ir beigusies ({sub_info.get("demo_end_str", "—")}).</b><br>'
            'Iesniedziet sava uzņēmuma PZA failu struktūras pārbaudei — tiklīdz mūsu speciālists apstiprinās struktūru, atvērsies apmaksas solis darba profila atbloķēšanai.'
            '</div>',
            unsafe_allow_html=True,
        )

    # --- VARIANTS A: ADMIN JAU APSTIPRINĀJIS STRUKTŪRU -> TAGAD ATVERAS APMAKSAS SOLIS! ---
    if onboard_status == "AWAITING_PAYMENT" and not sub_info["paid_access"] and not S.get("is_admin", False):
        st.markdown(
            '<div class="welcome-approved-box">'
            '<div style="font-size:17px; font-weight:700; color:#065F46; margin-bottom:6px;">Jūsu uzņēmuma PZA struktūra ir pārbaudīta un apstiprināta!</div>'
            '<div style="font-size:14px; color:#064E3B; line-height:1.55;">'
            'Mūsu TOC speciālists ir pārbaudījis jūsu PZA failu, sakārtojis kontus un sagatavojis jūsu darba profilu. '
            'Veiciet apmaksu zemāk, lai uzreiz atbloķētu piekļuvi savam PZA pārskatam un visai THRUVIA funkcionalitātei.'
            '</div></div>',
            unsafe_allow_html=True,
        )

        pay_l, pay_r = st.columns([1.65, 1.35], vertical_alignment="top")
        with pay_l:
            with st.container(border=True):
                st.markdown("#### Apmaksa par uzstādīšanu un abonementu")
                p_c1, p_c2 = st.columns(2)
                with p_c1:
                    st.metric("Pirmreizējā PZA uzstādīšana", f"{billing_cfg['setup_fee_eur']} €", delta="Vienreizējs maksājums", delta_color="off")
                    st.caption("Pārbaudīta PZA struktūra, starpsummu atdalīšana un gatava kontu bāze.")
                with p_c2:
                    st.metric("Ikmēneša abonements", f"{billing_cfg['monthly_price_eur']} € / mēn.", delta="Atceļams jebkurā brīdī", delta_color="off")
                    st.caption(f"Pilna piekļuve PZA pārskatam, Ventiļiem, Investīcijām, Noliktavai, Simulācijām, PDF eksportam (līdz {MAX_PZA_PER_MONTH} PZA/mēn.).")

                st.write("")
                pb_c1, pb_c2 = st.columns(2)
                with pb_c1:
                    if billing_cfg["stripe_setup_url"]:
                        s_url = billing_cfg["stripe_setup_url"]
                        if S.get("company_email") and "prefilled_email" not in s_url:
                            sep = "&" if "?" in s_url else "?"
                            s_url = f"{s_url}{sep}prefilled_email={S['company_email']}"
                        st.link_button(f"Apmaksāt uzstādīšanu ({billing_cfg['setup_fee_eur']} €)", s_url, type="primary", use_container_width=True)
                    else:
                        st.info(f"Uzstādīšanas rēķins ({billing_cfg['setup_fee_eur']} €) tiks nosūtīts uz {S.get('company_email') or 'jūsu e-pastu'}.")
                with pb_c2:
                    if billing_cfg["stripe_checkout_url"]:
                        chk_url = billing_cfg["stripe_checkout_url"]
                        if S.get("company_email") and "prefilled_email" not in chk_url:
                            sep = "&" if "?" in chk_url else "?"
                            chk_url = f"{chk_url}{sep}prefilled_email={S['company_email']}"
                        st.link_button(f"Aktivizēt abonementu ({billing_cfg['monthly_price_eur']} €/mēn.)", chk_url, type="primary", use_container_width=True)
                    else:
                        st.info(f"Stripe abonementa saite tiek pieslēgta — jautājumiem: **{billing_cfg['support_email']}**")

                st.markdown("---")
                if st.button("Esmu veicis apmaksu — paziņot administratoram aktivizēšanai", type="primary", use_container_width=True, key="notify_paid_btn"):
                    tk_item = {
                        "id": f"tk_{int(now_riga().timestamp() * 1000)}",
                        "ts": now_riga().strftime("%d.%m.%Y. %H:%M"),
                        "company": S.active_profile,
                        "contact": S.get("company_contact", ""),
                        "email": S.get("company_email", ""),
                        "category": "Abonements un apmaksa",
                        "subject": "Klients apstiprina veiktu apmaksu",
                        "message": f"Klients {S.active_profile} apstiprina, ka ir veikta uzstādīšanas/abonementa apmaksa un lūdz atbloķēt piekļuvi PZA profilam.",
                        "status": "Jauns",
                    }
                    ws_cfg.setdefault("support_tickets", []).insert(0, tk_item)
                    S.force_save_support_in_demo = True
                    save_workspace_cfg(profile, ws_cfg)
                    S.force_save_support_in_demo = False
                    send_support_ticket_email(
                        S.active_profile, S.get("company_contact", ""), S.get("company_email", ""),
                        "Apmaksa", tk_item["subject"], tk_item["message"], billing_cfg
                    )
                    st.success("Paldies! Ziņa nosūtīta — tiklīdz apmaksa tiks pārbaudīta, jūsu darba profils tiks atvērts un saņemsiet e-pastu.")

        with pay_r:
            with st.container(border=True):
                st.markdown("#### Kas jau ir gatavs jūsu profilā?")
                st.markdown(
                    """
                    * Jūsu PZA fails ir nolasīts bez dublētām starpsummām.
                    * Visi konti ir precīzi sagrupēti TOC grupās (`S`, `TVC`, `OE`, nolietojums izslēgts).
                    * Uzreiz pēc apmaksas apstiprināšanas varēsiet skatīt pārskatu, ieslēgt Ventiļus, Investīcijas un Noliktavu, eksportēt PDF un modelēt scenārijus.
                    """
                )
                if st.button("Sazināties ar Klientu atbalstu", use_container_width=True, key="pay_goto_sup"):
                    S.nav_page = "support"
                    st.rerun()

    # --- VARIANTS B: PZA IESNIEGŠANA STRUKTŪRAS PĀRBAUDEI (PIRMS APMAKSAS!) ---
    else:
        st.subheader("Iesniedziet sava uzņēmuma PZA struktūras pārbaudei")
        st.caption(
            "Vispirms mēs pārbaudām un sakārtojam jūsu PZA struktūru TOC loģikā. "
            "Tikai tad, kad mūsu speciālists ir apstiprinājis struktūru, atveras apmaksas solis un pilna piekļuve jūsu PZA un visai aplikācijai."
        )

        if onboard_status == "PENDING_WAIT":
            st.success(
                "Jūsu PZA fails jau ir saņemts pārbaudei. Tiklīdz mūsu speciālists apstiprinās struktūru, "
                "saņemsiet paziņojumu uz e-pastu un šeit atvērsies apmaksas solis. Zemāk varat iesniegt arī atjaunotu failu."
            )

        sub_left, sub_right = st.columns([1.65, 1.35], vertical_alignment="top")
        with sub_left:
            with st.container(border=True):
                st.markdown("#### 1. Pievienojiet sava uzņēmuma PZA failu")
                first_pza_file = st.file_uploader(
                    "Peļņas vai zaudējumu aprēķins pa mēnešiem (Excel vai CSV)",
                    type=["xlsx", "xlsm", "xls", "csv"],
                    key="onboarding_pza_uploader",
                )
                first_pza_note = st.text_area(
                    "Komentārs vai norādes speciālistam (neobligāti)",
                    placeholder="Piemēram: uzņēmuma nozare, kurā darblapā ir aktuālais PZA vai specifiski konti...",
                    height=82,
                    key="onboarding_pza_note",
                )

                if st.button("Nosūtīt PZA struktūras pārbaudei →", type="primary", use_container_width=True, key="onboarding_submit_btn"):
                    if first_pza_file is None:
                        st.error("Lūdzu vispirms augšupielādējiet sava uzņēmuma PZA failu (Excel vai CSV).")
                    else:
                        raw_bytes = first_pza_file.getvalue()
                        with st.spinner("Nosūta PZA failu mūsu speciālistam pārbaudei..."):
                            ok_sub, msg_sub = submit_pza_for_admin_review(
                                profile,
                                first_pza_file.name,
                                raw_bytes,
                                mode="VERIFY_BEFORE_PAY",
                                user_note=first_pza_note,
                            )
                        if ok_sub:
                            update_company_onboarding_status(
                                admin_store,
                                S.active_profile,
                                new_onboard_status="PENDING_WAIT",
                                welcome_seen="0",
                                mark_pza_submitted=True,
                            )
                            S.pza_just_submitted = True
                            if not sub_info["expired"]:
                                S.nav_page = "overview"
                            st.toast(msg_sub)
                            st.rerun()
                        else:
                            st.error(msg_sub)

            if not sub_info["expired"] and not S.get("is_admin", False):
                nav_b1, nav_b2 = st.columns(2)
                with nav_b1:
                    if st.button("← Iziet 1. Pamatapmācību (Demo)", use_container_width=True, key="back_to_demo_from_sub"):
                        update_company_onboarding_status(admin_store, S.active_profile, "TUTORIAL")
                        S.tutorial_track = "basic"
                        S.tutorial_step = 1
                        S.nav_page = "overview"
                        st.rerun()
                with nav_b2:
                    if st.button("← Brīvi izpētīt Demo versiju", use_container_width=True, key="back_to_free_demo_from_sub"):
                        update_company_onboarding_status(admin_store, S.active_profile, "DEMO_FREE")
                        S.manual_tutorial_active = False
                        S.nav_page = "overview"
                        st.rerun()

        with sub_right:
            with st.container(border=True):
                st.markdown("#### Kā notiek uzstādīšana un apmaksa?")
                st.markdown(
                    f"""
                    1. **PZA iesniegšana (bez priekšapmaksas):** Augšupielādējiet savu Excel vai CSV failu.
                    2. **TOC speciālista pārbaude:** Mēs pārbaudām jūsu PZA struktūru, atdalām starpsummas/nolietojumu un sakārtojam kontus (`S`, `TVC`, `OE`).
                    3. **Apstiprināšana un apmaksa:** Tiklīdz struktūra ir gatava, saņemat e-pastu un atveras apmaksa: vienreizēja uzstādīšana **{billing_cfg['setup_fee_eur']} €** + abonements **{billing_cfg['monthly_price_eur']} €/mēn.**
                    4. **Pilna piekļuve un turpmākie mēneši:** Pēc apmaksas strādājat ar saviem datiem un katru mēnesi pats pievienojat jauno PZA (līdz **{MAX_PZA_PER_MONTH} PZA mēnesī**).
                    """
                )
                if not sub_info["expired"] and sub_info["code"] == "TRIAL":
                    st.info(f"Tikmēr jūsu Demo piekļuvē vēl atlikušas: **{sub_info['time_left_str']}** (līdz {sub_info['demo_end_str']}).")


# ==============================================================================
# POSMS 1: PĀRSKATS (OVERVIEW) — VIENOTAIS APMĀCĪBAS RĀMIS, PDF EKSPORTS, 1 RINDAS NOLIKTAVA
# ==============================================================================
elif S.nav_page == "overview":
    if S.pop("pza_just_submitted", False):
        st.success(
            "Paldies! Jūsu PZA fails ir nosūtīts struktūras pārbaudei. Tiklīdz speciālists pārbaudīs un apstiprinās struktūru, "
            "nosūtīsim jums e-pastu un atvērsies apmaksas solis profila atbloķēšanai."
        )

    if "result" not in S or S.result is None:
        st.info("Šajā profilā vēl nav nevienas saglabātas atskaites. Pārejiet uz sadaļu **+ Jauns PZA**, lai augšupielādētu PZA failu.")
        if st.button("Doties uz PZA faila augšupielādi →", type="primary"):
            S.nav_page = "ingest"
            st.rerun()
        render_app_footer_disclaimer()
        st.stop()

    res = apply_custom_row_order_to_result(strip_excluded_rows(S.result))
    all_months = [c for c in res.amounts.columns if not ("YTD" in c or "AVG" in c or "KOPĀ" in c or "TOTAL" in c)]
    if not all_months:
        all_months = list(res.amounts.columns)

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
        cur = S.working_months_active
        if cur == list(all_months):
            S.working_period_preset = fin_preset_opts[0]
        else:
            S.working_period_preset = "Manuāla mēnešu izlase"

    # Apmācības solis: Moduļi (Papildu apmācība 1/4)
    if tut_active_focus == "modules":
        with tutorial_spotlight_box("modules", dim_when_inactive=False):
            m_st1, m_st2, m_st3 = st.columns(3)
            m_st1.info(f"**Ventiļu sistēma:** {'Ieslēgta ✓' if active_modules.get('valves') else 'Izslēgta (ieslēdziet augšā pie Moduļi)'}")
            m_st2.info(f"**Investīcijas (I):** {'Ieslēgtas ✓' if active_modules.get('investments') else 'Izslēgtas (ieslēdziet augšā pie Moduļi)'}")
            m_st3.info(f"**Noliktava (I):** {'Ieslēgta ✓' if active_modules.get('warehouse') else 'Izslēgta (ieslēdziet augšā pie Moduļi)'}")

    # Apmācības solis: Asistents & Atbalsts (Papildu apmācība 4/4)
    if tut_active_focus == "assistant":
        with tutorial_spotlight_box("assistant", dim_when_inactive=False):
            st.info(
                "Augšējā labajā stūrī atrodas pogas **Asistents** (jautājumiem par skaitļiem un TOC teoriju), "
                "**Atbalsts** (saziņa ar izstrādātāju un sūdzības) un **Profils** (Izmaiņu vēsture, Uzstādījumi un abas apmācības)."
            )

    # Apmācības 1. solis (Pamatapmācība): Darba periods, mēnešu izlase un PDF eksports — VIENĀ RĀMĪ!
    with tutorial_spotlight_box("period"):
        bar_c1, bar_c2, bar_c3, bar_c4, _ = st.columns([1.45, 1.2, 1.4, 1.15, 0.8], vertical_alignment="bottom")
        with bar_c1:
            st.selectbox(
                "Aktīvais darba periods (arī Simulācijai)",
                options=fin_preset_opts,
                key="working_period_preset",
                on_change=_on_working_preset_change,
            )

        cur_fin_months = S.get("working_months_active", all_months)
        with bar_c2:
            with st.popover(f"Mēnešu izlase ({len(cur_fin_months)}/{len(all_months)})", use_container_width=True):
                st.caption("Atzīmējiet mēnešus, ar kuriem vēlaties strādāt Pārskatā un Simulācijā:")
                st.multiselect(
                    "Izvēlētie mēneši",
                    options=all_months,
                    key="working_months_active",
                    on_change=_on_working_months_change,
                    label_visibility="collapsed",
                )

        fin_selected_months = [m for m in all_months if m in S.get("working_months_active", all_months)]
        if not fin_selected_months:
            st.warning("Izvēlieties vismaz vienu mēnesi finanšu pārskata tabulai.")
            st.stop()

        period_span_str = fmt_period_span(fin_selected_months)
        view_res = filter_result_by_months(res, fin_selected_months, all_months)

        with bar_c3:
            if is_demo_mode:
                st.button("Demo skats (bez saglabāšanas)", disabled=True, use_container_width=True)
            else:
                save_btn_lbl = "Saglabāt izmaiņas / Versiju" if S.get("has_unsaved_changes") else "Saglabāt skatu / Versiju"
                with st.popover(save_btn_lbl, use_container_width=True):
                    st.markdown("**Saglabāt pašreizējo pārskatu**")
                    st.caption(
                        "Oriģinālā atskaite arhīvā vienmēr paliek drošībā. Varat saglabāt izmaiņas vai izvēlēto mēnešu periodu kā jaunu versiju vai pārrakstīt esošo."
                    )
                    default_ver_name = (
                        f"{active_rep_label} ({fin_selected_months[0]}–{fin_selected_months[-1]})"
                        if len(fin_selected_months) < len(all_months)
                        else f"{active_rep_label} (v2)"
                    )
                    new_ver_name_in = st.text_input("Nosaukums jaunai versijai", value=default_ver_name, key="ov_save_ver_name")
                    save_scope = st.radio(
                        "Ko iekļaut saglabātajā atskaitē?",
                        options=[
                            f"Tikai izvēlēto darba periodu ({period_span_str})",
                            f"Visus faila mēnešus ({fmt_period_span(all_months)})",
                        ],
                        key="ov_save_scope_radio",
                    )
                    target_res_obj = view_res if save_scope.startswith("Tikai") else res

                    if st.button("Saglabāt kā JAUNU atskaiti (vecā paliek arhīvā)", type="primary", use_container_width=True):
                        ok_sv, _ = save_report_as_new_or_update(profile, target_res_obj, new_ver_name_in.strip())
                        if ok_sv:
                            if save_scope.startswith("Tikai"):
                                S.result = view_res
                                S.pop("working_months_active", None)
                                S.pop("working_period_preset", None)
                            st.toast(f"Jauna atskaites versija '{new_ver_name_in}' saglabāta.")
                            st.rerun()

                    if S.get("current_report_id") and st.button("Pārrakstīt pašreizējo atskaiti", use_container_width=True):
                        ok_up, _ = save_report_as_new_or_update(profile, target_res_obj, active_rep_label)
                        if ok_up:
                            st.toast(f"Atskaite '{active_rep_label}' atjaunināta.")
                            st.rerun()

        # TIKAI PROFESIONĀLS PDF EKSPORTS (EXCEL NOŅEMTS!)
        with bar_c4:
            with st.popover("Lejupielādēt PDF", use_container_width=True):
                st.markdown(f"**PDF pārskats**")
                st.caption(f"Klients: **{S.active_profile}**  \nPeriods: **{period_span_str}**")
                pdf_bytes, pdf_engine = build_professional_pdf_bytes(
                    view_res=view_res,
                    company_name=S.active_profile,
                    report_name=active_rep_label,
                    period_span=period_span_str,
                    fy_start_month=S.get("fy_start_month", 1),
                    commentary_text=str(S.get("commentary") or ""),
                )
                safe_fn_co = re.sub(r"[^A-Za-z0-9_\-]+", "_", str(S.active_profile)).strip("_") or "Klients"
                if pdf_bytes:
                    st.download_button(
                        "Lejupielādēt PDF pārskatu (.pdf)",
                        data=pdf_bytes,
                        file_name=f"THRUVIA_{safe_fn_co}_{date.today().isoformat()}.pdf",
                        mime="application/pdf",
                        type="primary",
                        use_container_width=True,
                        key="dl_pdf_direct_btn",
                    )
                else:
                    st.caption(
                        "Lai PDF fails ģenerētos uzreiz vienā klikšķī uz servera, pievienojiet `reportlab` savam `requirements.txt`. "
                        "Zemāk pieejama gatava A4 drukas versija saglabāšanai kā PDF (Cmd+P / Ctrl+P → Save as PDF):"
                    )
                    html_pdf_doc = build_printable_pdf_html(
                        view_res=view_res,
                        company_name=S.active_profile,
                        report_name=active_rep_label,
                        period_span=period_span_str,
                        fy_start_month=S.get("fy_start_month", 1),
                        commentary_text=str(S.get("commentary") or ""),
                    )
                    st.download_button(
                        "Lejupielādēt A4 drukas→PDF skatu (.html)",
                        data=html_pdf_doc.encode("utf-8"),
                        file_name=f"THRUVIA_PDF_druka_{safe_fn_co}_{date.today().isoformat()}.html",
                        mime="text/html",
                        type="primary",
                        use_container_width=True,
                        key="dl_pdf_print_html_btn",
                    )

        st.markdown(
            f'<div class="period-banner-pill">Aktīvais pārskata periods: {period_span_str}</div>',
            unsafe_allow_html=True,
        )

    # ---- PALĪGFUNKCIJA: GALVENĀ PĀRSKATA SATURS ----
    def _render_main_overview_body() -> None:
        sel_by_year: dict[int, list[str]] = {}
        for m_col in fin_selected_months:
            _, yr = parse_period_month_year(m_col)
            if yr:
                sel_by_year.setdefault(yr, []).append(m_col)
        sel_years_sorted = sorted(sel_by_year.keys())

        table_res_to_render = view_res
        table_period_title = period_span_str
        show_cum_table = True
        use_freeze_sides = False
        is_year_comparison_mode = False
        summary_source_months_for_valves = fin_selected_months

        if len(fin_selected_months) >= 15:
            has_multi_years = len(sel_years_sorted) > 1
            view_opts = (
                ["Pa gadiem (pāršķirams)", "Visi mēneši (ritināms ar fiksētām malām)", "Gadu salīdzinājums"]
                if has_multi_years
                else ["Pa periodiem (12 mēn. lapā)", "Visi mēneši (ritināms ar fiksētām malām)"]
            )

            with st.container(border=True):
                my_c1, my_c2 = st.columns([2.1, 2.2], vertical_alignment="center")
                with my_c1:
                    multi_year_view = st.radio(
                        f"Tabulas attēlošanas veids ({period_span_str})",
                        options=view_opts,
                        horizontal=True,
                        key="ov_multi_year_view",
                    )
                with my_c2:
                    if multi_year_view == "Pa gadiem (pāršķirams)" and has_multi_years:
                        if "ov_page_year" not in S or S.ov_page_year not in sel_years_sorted:
                            S.ov_page_year = sel_years_sorted[-1]
                        cur_yr_idx = sel_years_sorted.index(S.ov_page_year)

                        pg1, pg2, pg3, pg4 = st.columns([0.85, 1.1, 0.85, 1.5], vertical_alignment="center")
                        with pg1:
                            if st.button("◀ Iepriekšējais", disabled=(cur_yr_idx == 0), use_container_width=True, key="btn_yr_prev"):
                                S.ov_page_year = sel_years_sorted[cur_yr_idx - 1]
                                st.rerun()
                        with pg2:
                            chosen_yr = st.selectbox(
                                "Gads",
                                options=sel_years_sorted,
                                index=cur_yr_idx,
                                format_func=lambda y: f"{y}. gads ({len(sel_by_year[y])} mēn.)",
                                label_visibility="collapsed",
                                key="sel_ov_page_yr_box",
                            )
                            if chosen_yr != S.ov_page_year:
                                S.ov_page_year = chosen_yr
                                st.rerun()
                        with pg3:
                            if st.button("Nākamais ▶", disabled=(cur_yr_idx == len(sel_years_sorted) - 1), use_container_width=True, key="btn_yr_next"):
                                S.ov_page_year = sel_years_sorted[cur_yr_idx + 1]
                                st.rerun()
                        with pg4:
                            keep_all_totals = st.checkbox(
                                f"KOPĀ / AVG par visu periodu ({len(fin_selected_months)}m)",
                                value=True,
                                key="ov_keep_all_totals_chk",
                            )

                        yr_months_show = sel_by_year[S.ov_page_year]
                        if keep_all_totals:
                            summary_source_months_for_valves = fin_selected_months
                            table_res_to_render = filter_result_by_months(
                                res, yr_months_show, all_months,
                                summary_source_months=fin_selected_months,
                                summary_label_prefix=f"Visi ({len(fin_selected_months)}m)",
                            )
                        else:
                            summary_source_months_for_valves = yr_months_show
                            table_res_to_render = filter_result_by_months(
                                res, yr_months_show, all_months,
                                summary_source_months=yr_months_show,
                                summary_label_prefix=str(S.ov_page_year),
                            )
                        table_period_title = f"{fmt_period_span(yr_months_show)} · kopā izvēlēti {period_span_str}"

                    elif multi_year_view == "Pa periodiem (12 mēn. lapā)":
                        chunks = [fin_selected_months[i : i + 12] for i in range(0, len(fin_selected_months), 12)]
                        if "ov_chunk_idx" not in S or S.ov_chunk_idx >= len(chunks):
                            S.ov_chunk_idx = len(chunks) - 1
                        c_idx = S.ov_chunk_idx

                        pg1, pg2, pg3, pg4 = st.columns([0.85, 1.1, 0.85, 1.5], vertical_alignment="center")
                        with pg1:
                            if st.button("◀ Iepriekšējais", disabled=(c_idx == 0), use_container_width=True, key="btn_chk_prev"):
                                S.ov_chunk_idx = c_idx - 1
                                st.rerun()
                        with pg2:
                            st.markdown(f"<div style='text-align:center;font-weight:600;padding-top:6px;'>Lapa {c_idx + 1} / {len(chunks)}</div>", unsafe_allow_html=True)
                        with pg3:
                            if st.button("Nākamais ▶", disabled=(c_idx == len(chunks) - 1), use_container_width=True, key="btn_chk_next"):
                                S.ov_chunk_idx = c_idx + 1
                                st.rerun()
                        with pg4:
                            keep_all_totals = st.checkbox(
                                f"KOPĀ / AVG par visu periodu ({len(fin_selected_months)}m)",
                                value=True,
                                key="ov_keep_all_chk2",
                            )

                        ch_months = chunks[c_idx]
                        summary_source_months_for_valves = fin_selected_months if keep_all_totals else ch_months
                        table_res_to_render = filter_result_by_months(
                            res, ch_months, all_months,
                            summary_source_months=summary_source_months_for_valves,
                            summary_label_prefix=f"Visi ({len(fin_selected_months)}m)" if keep_all_totals else f"Lapa {c_idx + 1}",
                        )
                        table_period_title = fmt_period_span(ch_months)

                    elif multi_year_view == "Gadu salīdzinājums":
                        st.caption("Katra kolonna parāda attiecīgā gada kopsummu.")
                        table_res_to_render = aggregate_result_by_years(res, fin_selected_months)
                        table_period_title = f"Gadu salīdzinājums ({period_span_str})"
                        show_cum_table = False
                        is_year_comparison_mode = True

                    else:
                        st.caption("Ritiniet mēnešus horizontāli — Rādītāju nosaukumi un KOPĀ/AVG paliek fiksēti.")
                        use_freeze_sides = True

        # --- ĀTRIE SKATA SLĒDŽI GALVENAJAM PĀRSKATAM ---
        any_mod_on = any(active_modules.get(k) for k in ("valves", "investments", "warehouse"))
        show_v_in_tbl = False
        show_inv_below = False
        show_wh_below = False

        if any_mod_on:
            layer_cols = st.columns([1.25, 1.4, 1.4, 2.2], vertical_alignment="center")
            layer_changed = False
            col_cursor = 0

            if active_modules.get("valves"):
                old_lv = bool(overview_layers.get("valves", True))
                new_lv = layer_cols[col_cursor].toggle(
                    "Ventiļi tabulā",
                    value=old_lv,
                    key="ov_layer_tog_valves",
                    help="Iekrāso OE ciparus tumši zaļus (normā) vai sarkanus (pārsniegts). Uzbrauciet ar kursoru uz cipara, lai redzētu Ventili, Faktu, Starpību un Procentus.",
                )
                if new_lv != old_lv:
                    overview_layers["valves"] = new_lv
                    layer_changed = True
                show_v_in_tbl = new_lv
                col_cursor += 1

            if active_modules.get("investments"):
                old_li = bool(overview_layers.get("investments", True))
                new_li = layer_cols[col_cursor].toggle(
                    "Investīcijas zem tabulas",
                    value=old_li,
                    key="ov_layer_tog_inv",
                    help="Parāda atdalītās Investīcijas (I) uzreiz zem galvenās finanšu tabulas ar sinhronizētu ritināšanu.",
                )
                if new_li != old_li:
                    overview_layers["investments"] = new_li
                    layer_changed = True
                show_inv_below = new_li
                col_cursor += 1

            if active_modules.get("warehouse"):
                old_lw = bool(overview_layers.get("warehouse", True))
                new_lw = layer_cols[col_cursor].toggle(
                    "Noliktava zem tabulas",
                    value=old_lw,
                    key="ov_layer_tog_wh",
                    help="Parāda Noliktavas atlikumu (1 kompakta rinda) uzreiz zem galvenās finanšu tabulas ar sinhronizētu ritināšanu.",
                )
                if new_lw != old_lw:
                    overview_layers["warehouse"] = new_lw
                    layer_changed = True
                show_wh_below = new_lw
                col_cursor += 1

            if show_v_in_tbl:
                layer_cols[-1].caption("Ventiļi: tumši zaļš cipars = normā, sarkans = pārsniegts (uzbrauciet uz cipara).")

            if layer_changed:
                save_workspace_cfg(profile, ws_cfg)
                st.rerun()

        table_periods_now = list(table_res_to_render.amounts.columns)

        # 1. GALVENĀ TOC TABULA (VIENOTAJĀ APMĀCĪBAS RĀMĪ)
        with tutorial_spotlight_box("main"):
            st.markdown(
                render_unified_toc_tables_html(
                    table_res_to_render.amounts,
                    table_res_to_render.main,
                    table_res_to_render.kpi,
                    table_res_to_render.row_kinds,
                    title_main=f"Finanšu pārskata tabula — {active_rep_label} | Periods: {table_period_title}",
                    fy_start_month=S.get("fy_start_month", 1),
                    show_cumulative=False,
                    freeze_sides=use_freeze_sides,
                    sections=("main",),
                    sync_scroll=True,
                    valves_cfg=ws_cfg.get("valves", {}),
                    show_valves_overlay=bool(show_v_in_tbl and not is_year_comparison_mode),
                    valves_period_months=summary_source_months_for_valves,
                ),
                unsafe_allow_html=True,
            )

        # 1B. INVESTĪCIJAS (I) UZREIZ ZEM GALVENĀS FINANŠU TABULAS
        if show_inv_below and not is_year_comparison_mode:
            acc_snap_ov = S.get("loaded_account_details") or []
            pza_inv_s, _ = compute_pza_investments_by_month(acc_snap_ov, fin_selected_months)
            man_invs_ov = ws_cfg.get("investments", {}).get("manual", [])
            man_inv_s = pd.Series(0.0, index=fin_selected_months, dtype=float)
            man_gen_tot = 0.0
            for mi in man_invs_ov:
                m_m = str(mi.get("month") or "")
                amt_v = float(mi.get("amount", 0.0) or 0.0)
                if not m_m:
                    man_gen_tot += amt_v
                elif m_m in man_inv_s.index:
                    man_inv_s[m_m] += amt_v

            tot_inv_s = pza_inv_s + man_inv_s
            pza_tot_v = float(pza_inv_s.sum())
            man_tot_v = float(man_inv_s.sum()) + man_gen_tot
            all_inv_tot = pza_tot_v + man_tot_v

            inv_vals_pza, inv_vals_man, inv_vals_tot = {}, {}, {}
            for p_col in table_periods_now:
                p_up = str(p_col).upper()
                if p_col in tot_inv_s.index:
                    inv_vals_pza[p_col] = fmt_num(pza_inv_s[p_col]) if pza_inv_s[p_col] > 0 else "0"
                    inv_vals_man[p_col] = fmt_num(man_inv_s[p_col]) if man_inv_s[p_col] > 0 else "0"
                    inv_vals_tot[p_col] = fmt_num(tot_inv_s[p_col]) if tot_inv_s[p_col] > 0 else "0"
                elif ("KOPĀ" in p_up or "YTD" in p_up or "TOTAL" in p_up) and "AVG" not in p_up:
                    inv_vals_pza[p_col] = fmt_num(pza_tot_v)
                    inv_vals_man[p_col] = fmt_num(man_tot_v)
                    inv_vals_tot[p_col] = fmt_num(all_inv_tot)
                elif "AVG" in p_up:
                    n_m_inv = max(len(fin_selected_months), 1)
                    inv_vals_pza[p_col] = fmt_num(pza_tot_v / n_m_inv)
                    inv_vals_man[p_col] = fmt_num(man_tot_v / n_m_inv)
                    inv_vals_tot[p_col] = fmt_num(all_inv_tot / n_m_inv)

            inv_rows_spec = [
                {"label": "Investīcijas kopā (I — ārpus OE)", "values": inv_vals_tot, "bg": "#DBEAFE", "bold": True},
                {"label": "No PZA nodalītās investīcijas", "values": inv_vals_pza, "bg": "#EFF6FF", "bold": False},
                {"label": "Manuālie ieguldījumi (CAPEX)", "values": inv_vals_man, "bg": "#FFFFFF", "bold": False},
            ]
            with tutorial_spotlight_box("__extra_inv__", dim_when_inactive=True):
                st.markdown(
                    render_aligned_extra_module_table_html(
                        title=f"Investīcijas — TOC I (ārpus OE · Periods: {period_span_str} · Kopā: {fmt_num(all_inv_tot)} €)",
                        header_lbl="Investīciju pozīcija (I)",
                        periods=table_periods_now,
                        rows_spec=inv_rows_spec,
                        freeze_sides=use_freeze_sides,
                        sync_scroll=True,
                    ),
                    unsafe_allow_html=True,
                )

        # 1C. NOLIKTAVA (I) — VIENA TĪRA RINDA ZEM GALVENĀS TABULAS (S−TVC IZLĪDZINOŠAIS / MANUĀLI / ERP)
        if show_wh_below and not is_year_comparison_mode:
            wh_cfg_ov = ws_cfg.get("warehouse", {})
            wh_sum_ov = compute_warehouse_summary(res.amounts, fin_selected_months, wh_cfg_ov, all_report_months=all_months)
            wh_mode_ov = wh_sum_ov.get("mode", "auto_s_tvc_avg")

            if wh_mode_ov == "auto_s_tvc_avg" or wh_sum_ov["active_cats"]:
                tot_vals_wh = {}
                for p_col in table_periods_now:
                    p_up = str(p_col).upper()
                    if p_col in wh_sum_ov["totals"].index:
                        tot_vals_wh[p_col] = fmt_num(float(wh_sum_ov["totals"][p_col]))
                    elif ("KOPĀ" in p_up or "YTD" in p_up or "TOTAL" in p_up) and "AVG" not in p_up:
                        tot_vals_wh[p_col] = fmt_num(float(wh_sum_ov["last_val"]))
                    elif "AVG" in p_up:
                        v_av = float(wh_sum_ov["avg_nonzero"] if (wh_mode_ov != "auto_s_tvc_avg" and wh_sum_ov["avg_nonzero"] > 0) else wh_sum_ov["avg_val"])
                        tot_vals_wh[p_col] = fmt_num(v_av)

                if wh_mode_ov == "auto_s_tvc_avg":
                    row_lbl_wh = "Noliktava — izlīdzinošais (S − TVC)"
                    title_wh = f"Noliktavas dinamika — S − TVC izlīdzinošais no perioda sākuma ({period_span_str} · pēdējais: {fmt_num(wh_sum_ov['last_val'])} €)"
                elif wh_mode_ov == "erp_excel":
                    inv_d_s = f" · Krājumu dienas: {wh_sum_ov['inv_days']:.0f} d." if not pd.isna(wh_sum_ov["inv_days"]) else ""
                    row_lbl_wh = "Noliktavas atlikums (ERP dati)"
                    title_wh = f"Noliktavas atlikums — TOC I ({period_span_str} · beigu atlikums: {fmt_num(wh_sum_ov['last_val'])} €{inv_d_s})"
                else:
                    inv_d_s = f" · Krājumu dienas: {wh_sum_ov['inv_days']:.0f} d." if not pd.isna(wh_sum_ov["inv_days"]) else ""
                    row_lbl_wh = "Noliktavas atlikums kopā (TVC vērtībā)"
                    title_wh = f"Noliktavas atlikums — TOC I ({period_span_str} · beigu atlikums: {fmt_num(wh_sum_ov['last_val'])} €{inv_d_s})"

                wh_rows_spec = [{"label": row_lbl_wh, "values": tot_vals_wh, "bg": "#FEF3C7", "bold": True}]
                with tutorial_spotlight_box("__extra_wh__", dim_when_inactive=True):
                    st.markdown(
                        render_aligned_extra_module_table_html(
                            title=title_wh,
                            header_lbl="Noliktava (I)",
                            periods=table_periods_now,
                            rows_spec=wh_rows_spec,
                            freeze_sides=use_freeze_sides,
                            sync_scroll=True,
                        ),
                        unsafe_allow_html=True,
                    )

        # 2. PRODUKTIVITĀTES TABULA (VIENOTAJĀ APMĀCĪBAS RĀMĪ)
        with tutorial_spotlight_box("kpi"):
            st.markdown(
                render_unified_toc_tables_html(
                    table_res_to_render.amounts,
                    table_res_to_render.main,
                    table_res_to_render.kpi,
                    table_res_to_render.row_kinds,
                    title_kpi=f"Produktivitātes un atdeves rādītāji | Periods: {table_period_title}",
                    fy_start_month=S.get("fy_start_month", 1),
                    show_cumulative=False,
                    freeze_sides=use_freeze_sides,
                    sections=("kpi",),
                    sync_scroll=True,
                ),
                unsafe_allow_html=True,
            )

        # 3. UZKRĀJOŠO RĀDĪTĀJU TABULA (VIENOTAJĀ APMĀCĪBAS RĀMĪ)
        if show_cum_table:
            with tutorial_spotlight_box("cum"):
                st.markdown(
                    render_unified_toc_tables_html(
                        table_res_to_render.amounts,
                        table_res_to_render.main,
                        table_res_to_render.kpi,
                        table_res_to_render.row_kinds,
                        title_cum=f"Uzkrājošie rādītāji | Periods: {table_period_title}",
                        fy_start_month=S.get("fy_start_month", 1),
                        show_cumulative=True,
                        freeze_sides=use_freeze_sides,
                        sections=("cum",),
                        sync_scroll=True,
                    ),
                    unsafe_allow_html=True,
                )

        # Sinhronā ritināšana + 1 tīrs Ventiļu rīkpadoms (bez macOS dublikāta!)
        inject_sync_table_scroll_js()

        st.markdown("---")
        # 4. GRAFIKI + VIRTUĀLĀ EKSPERTA IETEIKUMI (VIENOTAJĀ APMĀCĪBAS RĀMĪ)
        with tutorial_spotlight_box("charts"):
            render_overview_charts(
                view_res.amounts,
                view_res.kpi,
                fy_start_month=S.get("fy_start_month", 1),
                period_span=period_span_str,
            )

            if getattr(res, "reconciliation", None) is not None and not res.reconciliation.empty:
                with st.expander("Kontrole: Salīdzinājums ar PZA"):
                    st.dataframe(res.reconciliation.style.format(fmt_num), use_container_width=True)

            st.markdown("---")
            rec_c1, rec_c2 = st.columns([2.8, 1.2], vertical_alignment="center")
            with rec_c1:
                st.subheader(f"Virtuālā eksperta ieteikumi ({period_span_str})")
            with rec_c2:
                regen_btn = st.button("Pieprasīt virtuālā eksperta ieteikumus", type="primary", use_container_width=True)

            cum_df_md, _, _ = compute_cumulative_toc_df(view_res.amounts, fy_start_month=S.get("fy_start_month", 1))
            tables_md = (
                f"Izvēlētais periods: {period_span_str} ({', '.join(fin_selected_months)})\n\n"
                + view_res.amounts.round(0).to_markdown()
                + "\n\n"
                + view_res.kpi.round(3).to_markdown()
                + "\n\nUzkrājošie rādītāji:\n"
                + cum_df_md.round(0).to_markdown()
            )

            knowledge_context = f"Papildu THRUVIA / TOC zināšanu bāze:\n{knowledge_file}\n\n" if knowledge_file else ""
            COMMENT_SYSTEM = (
                "Tu esi laipns, tiešs un pieredzējis THRUVIA virtuālais eksperts (TOC Caurlaidības grāmatvedība / Throughput Accounting).\n"
                f"{TOC_CORE_EXPERT_KNOWLEDGE}\n"
                f"{knowledge_context}"
                "SVARĪGI NOTEIKUMI:\n"
                "1) Nesauc tekstu par 'Vadības kopsavilkumu'. Raksti kā praktisks virtuālais eksperts, kurš vadības komandai dod skaidras rekomendācijas.\n"
                "2) NEKAD neraksti par 'mārketinga efektivitāti' vai reklāmas atdevi, jo to no PZA nomērīt nevar.\n"
                "3) OBLIGĀTI TULKO LŪZUMA PUNKTU REALIZĀCIJAS (S) APJOMOS: balstoties uz uzņēmuma faktisko T%, aprēķini un pasaki, "
                "kāds mēneša realizācijas apjoms **S** (eiro) ir nepieciešams lūzuma punktam (`S = OE / T%`) un veselīgai peļņai (`PR ≥ 1.15`).\n"
                "4) Fokusējies uz trim lietām:\n"
                "   • **Ko rāda Caurlaidība (T un T%), OE un NP** — ieskaitot nepieciešamās realizācijas **S** diapazonu mēnesī un sezonalitātes ietekmi.\n"
                "   • **Ko nozīmē produktivitātes rādītāji (RATIO: `PR = T/OE`, `T% = T/S`, `Eiro Sales / Eiro algas`)** un to tendence.\n"
                "   • **Konkrētas darbības vadībai un ko modelēt tālāk** sadaļā Scenāriju simulācija (pēc ΔT - ΔOE > 0 loģikas)."
            )

            if regen_btn:
                with st.spinner("Virtuālais eksperts analizē perioda rādītājus un aprēķina realizācijas (S) mērķus..."):
                    try:
                        r = get_client().messages.create(
                            model=MODEL,
                            max_tokens=2500,
                            system=COMMENT_SYSTEM,
                            messages=[{"role": "user", "content": f"Tabulas:\n\n{tables_md}\n\nUzraksti Virtuālā eksperta ieteikumus periodam {period_span_str}."}],
                        )
                        S.commentary = "".join(b.text for b in r.content if getattr(b, "type", "") == "text")
                        u_c = getattr(r, "usage", None)
                        tok_c = (getattr(u_c, "input_tokens", 800) + getattr(u_c, "output_tokens", 800)) if u_c else 1600
                        profile.log_api_usage(tok_c, tok_c * 0.000009)
                        if S.get("current_report_id") and not is_demo_mode:
                            packed_c = pack_commentary_with_account_details(S.commentary, S.get("loaded_account_details"))
                            profile.update_report_commentary(S.current_report_id, packed_c)
                            st.toast("Virtuālā eksperta ieteikumi saglabāti pie atskaites.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Neizdevās uzģenerēt ieteikumus: {e}")

            if S.get("commentary"):
                with st.container(border=True):
                    st.markdown(S.commentary)
                    st.caption(LEGAL_DISCLAIMER_SHORT)
                    if not is_demo_mode:
                        with st.expander("Rediģēt vai papildināt Virtuālā eksperta ieteikumus un saglabāt", expanded=False):
                            edited_comm = st.text_area("Ieteikumu teksts", value=S.commentary, height=240)
                            if st.button("Saglabāt ieteikumus atskaitē", type="primary"):
                                S.commentary = edited_comm
                                if S.get("current_report_id"):
                                    packed_c = pack_commentary_with_account_details(edited_comm, S.get("loaded_account_details"))
                                    profile.update_report_commentary(S.current_report_id, packed_c)
                                    if S.get("loaded_report_meta"):
                                        S.loaded_report_meta["commentary"] = packed_c
                                    st.success("Ieteikumi saglabāti datubāzē.")
                                else:
                                    st.toast("Ieteikumi atjaunināti sesijā.")
                                st.rerun()
            else:
                st.caption(f"Nospiediet pogu **Pieprasīt virtuālā eksperta ieteikumus**, lai saņemtu diagnostiku periodam **{period_span_str}**.")

    # ---- PALĪGFUNKCIJA: MODULIS 1 — VENTIĻU SISTĒMA ----
    def _render_valves_tab() -> None:
        vh1, vh2 = st.columns([3.4, 1.1], vertical_alignment="center")
        with vh1:
            st.subheader(f"Ventiļu sistēma — OE limiti un plāns uz priekšu ({period_span_str})")
            st.caption(
                "Nosakiet OE limitus (ventiļus) esošajiem un nākotnes mēnešiem uz priekšu. "
                "Galvenajā tabulā OE cipari iekrāsojas tumši zaļi (normā) vai sarkani (pārsniegts)."
            )
        with vh2:
            if st.button("Skatīt izmaiņu vēsturi →", key="valves_to_audit", use_container_width=True):
                S.nav_page = "audit_log"
                st.rerun()

        valves_cfg = ws_cfg.setdefault("valves", {})
        existing_my_set = {parse_period_month_year(m) for m in all_months}
        raw_future = ws_cfg.setdefault("valves_future_months", [])
        future_months_clean = [fm for fm in raw_future if parse_period_month_year(fm) not in existing_my_set]
        if len(future_months_clean) != len(raw_future):
            ws_cfg["valves_future_months"] = future_months_clean

        v_sum = compute_valves_summary(res.amounts, res.row_kinds, fin_selected_months, valves_cfg)
        oe_rows_list = [r for r in res.amounts.index if res.row_kinds.get(r) == "OE_CHILD"]

        vk1, vk2, vk3, vk4 = st.columns(4)
        vk1.metric("Kopējais OE limits", f"{fmt_num(v_sum['total_limit'])} €" if v_sum["configured_count"] > 0 else "Nav iestatīts")
        vk2.metric("Faktiskie tēriņi (ar limitu)", f"{fmt_num(v_sum['total_fact_limited'])} €")
        rem_tot = v_sum["total_remaining"]
        vk3.metric(
            "Starpība (Atlikums / Pārtēriņš)",
            f"{rem_tot:+,.0f} €".replace(",", " ") if v_sum["configured_count"] > 0 else "—",
            delta="Normā" if rem_tot >= 0 else "Pārtēriņš",
            delta_color="normal" if rem_tot >= 0 else "inverse",
        )
        vk4.metric("Pārsniegtie ventiļi", f"{v_sum['exceeded_count']} / {v_sum['configured_count']}")

        if v_sum["rows"]:
            v_html = [
                '<div class="toc-table-wrap"><table class="toc-unified" style="width:100%; table-layout:auto;"><thead><tr>'
                '<th class="th-lbl">OE izdevumu pozīcija</th>'
                '<th class="th-kpi">Ventilis periodā (€)</th>'
                '<th class="th-kpi">Fakts (€)</th>'
                '<th class="th-kpi">Starpība (€)</th>'
                '<th class="th-kpi">Procenti</th>'
                '<th class="th-kpi">Statuss</th>'
                '</tr></thead><tbody>'
            ]
            for vr in v_sum["rows"]:
                st_txt = vr["Statuss"]
                if st_txt == "Pārsniegts":
                    row_st_bg, txt_c = "#FEF2F2", "#DC2626"
                elif st_txt == "Tuvojas limitam":
                    row_st_bg, txt_c = "#FFFBEB", "#B45309"
                elif st_txt == "Normā":
                    row_st_bg, txt_c = "#F0FDF4", "#15803D"
                else:
                    row_st_bg, txt_c = "#F8FAFC", "#475569"

                lim_s = fmt_num(vr["Limits (€)"]) if vr["has_limit"] else "—"
                fact_s = fmt_num(vr["Fakts (€)"])
                rem_s = (f"{vr['Atlikums / Pārtēriņš (€)']:+,.0f}".replace(",", " ")) if vr["has_limit"] else "—"
                pct_s = f"{(vr['Izpilde (%)'] - 100.0):+.0f}%" if vr["has_limit"] else "—"

                v_html.append(
                    f'<tr style="background-color:#FFFFFF;">'
                    f'<td class="lbl-main" style="background-color:#F8FAFC; font-weight:600;">{vr["OE pozīcija"]}</td>'
                    f'<td class="kpi-col" style="background-color:#FFFFFF;">{lim_s}</td>'
                    f'<td class="kpi-col" style="background-color:#FFFFFF; font-weight:700; color:{txt_c} !important;">{fact_s}</td>'
                    f'<td class="kpi-col" style="background-color:{row_st_bg}; font-weight:700; color:{txt_c} !important;">{rem_s}</td>'
                    f'<td class="kpi-col" style="background-color:{row_st_bg}; color:{txt_c} !important;">{pct_s}</td>'
                    f'<td class="kpi-col" style="background-color:{row_st_bg}; text-align:center; font-weight:700; color:{txt_c} !important;">{st_txt}</td>'
                    f'</tr>'
                )
            v_html.append("</tbody></table></div>")
            st.markdown("".join(v_html), unsafe_allow_html=True)

        st.markdown("---")
        with st.expander("Iestatīt OE limitus un plānot nākotnes mēnešus uz priekšu", expanded=(v_sum["configured_count"] == 0 or len(future_months_clean) > 0)):
            st.markdown("**1. Plānot ventiļus nākotnes mēnešiem uz priekšu**")
            fp1, fp2, fp3, fp4 = st.columns([1.0, 1.0, 1.0, 1.1], vertical_alignment="center")
            all_known_for_next = all_months + future_months_clean
            with fp1:
                if st.button("+ 3 mēneši uz priekšu", use_container_width=True, key="v_add_3m"):
                    added = generate_next_month_labels(all_known_for_next, 3)
                    ws_cfg["valves_future_months"] = future_months_clean + added
                    append_audit_event(profile, "Ventiļi", "Pievienoti plāna mēneši", "—", ", ".join(added))
                    S["valve_ed_ver"] = S.get("valve_ed_ver", 0) + 1
                    st.rerun()
            with fp2:
                if st.button("+ 6 mēneši uz priekšu", use_container_width=True, key="v_add_6m"):
                    added = generate_next_month_labels(all_known_for_next, 6)
                    ws_cfg["valves_future_months"] = future_months_clean + added
                    append_audit_event(profile, "Ventiļi", "Pievienoti plāna mēneši", "—", ", ".join(added))
                    S["valve_ed_ver"] = S.get("valve_ed_ver", 0) + 1
                    st.rerun()
            with fp3:
                if st.button("+ 12 mēneši uz priekšu", use_container_width=True, key="v_add_12m"):
                    added = generate_next_month_labels(all_known_for_next, 12)
                    ws_cfg["valves_future_months"] = future_months_clean + added
                    append_audit_event(profile, "Ventiļi", "Pievienoti plāna mēneši", "—", ", ".join(added))
                    S["valve_ed_ver"] = S.get("valve_ed_ver", 0) + 1
                    st.rerun()
            with fp4:
                if future_months_clean and st.button("Noņemt nākotnes mēn.", use_container_width=True, key="v_clr_fut"):
                    ws_cfg["valves_future_months"] = []
                    save_workspace_cfg(profile, ws_cfg)
                    S["valve_ed_ver"] = S.get("valve_ed_ver", 0) + 1
                    st.rerun()

            if future_months_clean:
                st.info(
                    f"**Pievienotie nākotnes plāna mēneši ({len(future_months_clean)}):** {', '.join(future_months_clean)} — "
                    "tiklīdz vēlāk pievienosiet jaunu PZA ar šiem mēnešiem, sistēma automātiski salīdzinās faktu ar šiem ventiļiem."
                )

            st.markdown("---")
            st.markdown("**2. Ātrā iestatīšana — uzlikt vienādu mēneša limitu izvēlētajam OE postenim**")
            qb1, qb2, qb3, qb4 = st.columns([2.0, 1.1, 1.4, 1.1], vertical_alignment="bottom")
            with qb1:
                q_oe_sel = st.selectbox("OE pozīcija", options=oe_rows_list, key="valve_quick_oe")
            with qb2:
                cur_def_v = float(valves_cfg.get(q_oe_sel, {}).get("__default__", 0.0) or 0.0)
                q_lim_val = st.number_input("Mēneša limits (€)", min_value=0.0, value=cur_def_v, step=500.0, format="%.0f", key="valve_quick_eur")
            with qb3:
                q_scope = st.selectbox(
                    "Piemērot",
                    options=["Visiem mēnešiem (+ nākotnes plānam)", "Tikai nākotnes plāna mēnešiem", "Tikai izvēlētajam periodam"],
                    key="valve_quick_scope",
                )
            with qb4:
                if st.button("Piemērot limitu", type="primary", use_container_width=True, key="valve_quick_apply"):
                    if q_scope.startswith("Visiem"):
                        target_ms = all_months + future_months_clean
                    elif q_scope.startswith("Tikai nākotnes"):
                        target_ms = list(future_months_clean)
                    else:
                        target_ms = list(fin_selected_months)
                    r_map = valves_cfg.setdefault(q_oe_sel, {})
                    old_def = float(r_map.get("__default__", 0.0) or 0.0)
                    if q_scope.startswith("Visiem"):
                        r_map["__default__"] = float(q_lim_val)
                    for m_k in target_ms:
                        r_map[m_k] = float(q_lim_val)
                    append_audit_event(
                        profile, "Ventiļi", f"{q_oe_sel} ({q_scope})",
                        f"{fmt_num(old_def)} €/mēn.", f"{fmt_num(q_lim_val)} €/mēn.", f"Piemērots {len(target_ms)} mēnešiem",
                    )
                    S["valve_ed_ver"] = S.get("valve_ed_ver", 0) + 1
                    st.toast(f"Limits '{q_oe_sel}' atjaunināts uz {fmt_num(q_lim_val)} €/mēn.")
                    st.rerun()

            st.markdown("---")
            st.markdown("**3. Precīzie limiti pa mēnešiem (€) — esošie un nākotnes plāna mēneši**")
            matrix_months = list(fin_selected_months) + [fm for fm in future_months_clean if fm not in fin_selected_months]
            mat_rows = []
            for r_lbl in oe_rows_list:
                r_map = valves_cfg.get(r_lbl, {})
                row_d = {"OE pozīcija": r_lbl}
                for m_c in matrix_months:
                    row_d[m_c] = lookup_valve_limit_for_month(r_map, m_c)
                mat_rows.append(row_d)

            mat_df = pd.DataFrame(mat_rows)
            col_cfg_v = {"OE pozīcija": st.column_config.TextColumn("OE pozīcija", width="medium")}
            fut_set = set(future_months_clean)
            for m_c in matrix_months:
                col_lbl_v = f"{m_c} (plāns)" if m_c in fut_set else m_c
                col_cfg_v[m_c] = st.column_config.NumberColumn(col_lbl_v, min_value=0.0, step=500.0, format="%.0f €", width="small")

            ed_valves = st.data_editor(
                mat_df, hide_index=True, use_container_width=True, disabled=["OE pozīcija"],
                column_config=col_cfg_v, key=f"valves_matrix_ed_{S.get('valve_ed_ver', 0)}_{len(matrix_months)}",
            )

            vc_n1, vc_n2 = st.columns([2.4, 1.1], vertical_alignment="bottom")
            with vc_n1:
                valve_change_note = st.text_input("Izmaiņas iemesls / piezīme vēsturei (neobligāti)", placeholder="piem., Q1 2027 budžeta plāns", key="valve_chg_note")
            with vc_n2:
                if st.button("Saglabāt mēneša limitus", type="primary", use_container_width=True, key="save_valves_matrix_btn"):
                    changes_cnt = 0
                    for _, ed_r in ed_valves.iterrows():
                        r_lbl = ed_r["OE pozīcija"]
                        r_map = valves_cfg.setdefault(r_lbl, {})
                        for m_c in matrix_months:
                            old_v = lookup_valve_limit_for_month(r_map, m_c)
                            new_v = 0.0 if pd.isna(ed_r[m_c]) else float(ed_r[m_c])
                            if abs(new_v - old_v) > 0.01:
                                r_map[m_c] = new_v
                                append_audit_event(
                                    profile, "Ventiļi", f"{r_lbl} ({m_c})",
                                    f"{fmt_num(old_v)} €", f"{fmt_num(new_v)} €", valve_change_note.strip(), persist=False,
                                )
                                changes_cnt += 1
                    if changes_cnt > 0:
                        ok_sv, err_sv = save_workspace_cfg(profile, ws_cfg)
                        if not ok_sv:
                            st.error(f"Kļūda saglabājot datubāzē: {err_sv}")
                        else:
                            S["valve_ed_ver"] = S.get("valve_ed_ver", 0) + 1
                            st.toast(f"Saglabātas {changes_cnt} limitu izmaiņas.")
                            st.rerun()
                    else:
                        st.info("Izmaiņas limitos netika konstatētas.")

    # ---- PALĪGFUNKCIJA: MODULIS 2 — INVESTĪCIJAS (I — ĀRPUS OE) ----
    def _render_investments_tab() -> None:
        ih1, ih2 = st.columns([3.4, 1.1], vertical_alignment="center")
        with ih1:
            st.subheader(f"Investīcijas — TOC I ({period_span_str})")
            st.caption(
                "Pēc TOC Caurlaidības grāmatvedības investīcijas (iekārtas, attīstības projekti, CAPEX) tiek nodalītas atsevišķi no OE, "
                "lai neizkropļotu ikmēneša peļņu (NP) un produktivitāti (PR = T/OE)."
            )
        with ih2:
            if st.button("Skatīt izmaiņu vēsturi →", key="inv_to_audit", use_container_width=True):
                S.nav_page = "audit_log"
                st.rerun()

        acc_snap_inv = S.get("loaded_account_details") or []
        pza_inv_series, pza_inv_accounts = compute_pza_investments_by_month(acc_snap_inv, fin_selected_months)
        manual_invs: list[dict] = ws_cfg.setdefault("investments", {}).setdefault("manual", [])

        man_inv_series = pd.Series(0.0, index=fin_selected_months, dtype=float)
        man_in_period = []
        for mi in manual_invs:
            m_m = str(mi.get("month") or "")
            if not m_m or m_m in fin_selected_months:
                man_in_period.append(mi)
                if m_m in man_inv_series.index:
                    man_inv_series[m_m] += float(mi.get("amount", 0.0) or 0.0)

        pza_inv_tot = float(pza_inv_series.sum())
        man_inv_tot = sum(float(x.get("amount", 0.0) or 0.0) for x in man_in_period)
        tot_capex = pza_inv_tot + man_inv_tot

        wh_avg_for_roi = 0.0
        if active_modules.get("warehouse"):
            wh_tmp = compute_warehouse_summary(res.amounts, fin_selected_months, ws_cfg.get("warehouse", {}), all_report_months=all_months)
            if wh_tmp.get("mode") != "auto_s_tvc_avg":
                wh_avg_for_roi = max(0.0, wh_tmp["avg_nonzero"] if wh_tmp["avg_nonzero"] > 0 else wh_tmp["avg_val"])
        total_i_val = tot_capex + wh_avg_for_roi
        period_np = float(res.amounts.loc["NP", fin_selected_months].astype(float).sum()) if "NP" in res.amounts.index else 0.0
        toc_roi_pct = (period_np / total_i_val * 100.0) if total_i_val > 0 else np.nan

        ik1, ik2, ik3, ik4 = st.columns(4)
        ik1.metric("No PZA nodalītās investīcijas", f"{fmt_num(pza_inv_tot)} €")
        ik2.metric("Manuālie ieguldījumi (CAPEX)", f"{fmt_num(man_inv_tot)} €")
        ik3.metric("Kopējās investīcijas periodā", f"{fmt_num(tot_capex)} €")
        roi_lbl = "TOC ROI = NP / (Inv. + Nolikt.)" if wh_avg_for_roi > 0 else "TOC ROI = NP / Investīcijas"
        ik4.metric(roi_lbl, f"{toc_roi_pct:.1f}%" if not pd.isna(toc_roi_pct) else "—")

        inv_c1, inv_c2 = st.columns([1.2, 1.3], vertical_alignment="top")
        with inv_c1:
            with st.container(border=True):
                st.markdown("#### 1. No PZA atdalītie investīciju konti")
                st.caption("Pārvietojiet iekārtu vai attīstības kontus sadaļā **Kontu struktūra** uz grupu **Investīcijas (I — ārpus OE)**.")
                if not pza_inv_accounts:
                    st.info("Pašlaik neviens PZA konts nav pārcelts uz Investīcijām.")
                else:
                    pza_inv_rows = [
                        {
                            "PZA konts": it["label"],
                            "Kopā periodā (€)": round(sum(abs(float(it.get("months", {}).get(m, 0.0) or 0.0)) for m in fin_selected_months), 0),
                        }
                        for it in pza_inv_accounts
                    ]
                    st.dataframe(pd.DataFrame(pza_inv_rows), use_container_width=True, hide_index=True)

                if st.button("Atvērt Kontu struktūru →", key="inv_open_acc_exp", use_container_width=True):
                    S.nav_page = "accounts_explorer"
                    st.rerun()

        with inv_c2:
            with st.container(border=True):
                st.markdown("#### 2. Manuāli pievienotās investīcijas (ārpus PZA)")
                with st.form("add_manual_inv_form", clear_on_submit=True):
                    mi_c1, mi_c2 = st.columns([1.5, 1.0])
                    with mi_c1:
                        mi_name = st.text_input("Investīcijas nosaukums *", placeholder="piem., Jauna ražošanas iekārta")
                    with mi_c2:
                        mi_month = st.selectbox("Periods / Mēnesis", options=fin_selected_months + ["Vispārējs (bez mēneša)"])
                    mi_c3, mi_c4 = st.columns([1.0, 1.5])
                    with mi_c3:
                        mi_eur = st.number_input("Summa (€) *", min_value=0.0, step=1000.0, format="%.0f")
                    with mi_c4:
                        mi_note = st.text_input("Piezīme (neobligāti)", placeholder="piem., Līzinga pirmā iemaksa / CAPEX")
                    if st.form_submit_button("Pievienot investīciju", type="primary", use_container_width=True):
                        if not mi_name.strip() or mi_eur <= 0:
                            st.error("Ievadiet nosaukumu un summu lielāku par 0 €.")
                        else:
                            m_save = "" if mi_month.startswith("Vispārējs") else mi_month
                            new_item = {
                                "id": f"inv_{int(now_riga().timestamp() * 1000)}",
                                "name": mi_name.strip(),
                                "month": m_save,
                                "amount": float(mi_eur),
                                "note": mi_note.strip(),
                                "added_at": now_riga().strftime("%d.%m.%Y. %H:%M"),
                            }
                            manual_invs.insert(0, new_item)
                            append_audit_event(
                                profile, "Investīcijas", mi_name.strip(), "—",
                                f"{fmt_num(mi_eur)} € ({m_save or 'vispārējs'})", mi_note.strip(), persist=False,
                            )
                            ok_sv, err_sv = save_workspace_cfg(profile, ws_cfg)
                            if not ok_sv:
                                st.error(f"Kļūda saglabājot datubāzē: {err_sv}")
                            else:
                                st.toast(f"Investīcija '{mi_name.strip()}' pievienota.")
                                st.rerun()

                if man_in_period:
                    st.markdown("**Pievienotie ieraksti:**")
                    for mi in man_in_period:
                        mr1, mr2 = st.columns([3.2, 0.8], vertical_alignment="center")
                        with mr1:
                            m_tag = mi.get("month") or "Vispārējs"
                            note_t = f" — {mi['note']}" if mi.get("note") else ""
                            st.markdown(f"**{mi['name']}** · `{m_tag}` · **{fmt_num(mi['amount'])} €**{note_t}")
                        with mr2:
                            if st.button("Dzēst", key=f"del_inv_{mi['id']}", use_container_width=True):
                                ws_cfg["investments"]["manual"] = [x for x in manual_invs if x.get("id") != mi["id"]]
                                append_audit_event(profile, "Investīcijas", mi["name"], f"{fmt_num(mi['amount'])} €", "Dzēsts", persist=False)
                                save_workspace_cfg(profile, ws_cfg)
                                st.rerun()

        tot_inv_series = pza_inv_series + man_inv_series
        if float(tot_inv_series.sum()) > 0:
            st.markdown("---")
            st.markdown(f"#### Investīciju sadalījums pa mēnešiem (€) · {period_span_str}")
            inv_chart_df = pd.DataFrame(
                {
                    "Periods": fin_selected_months,
                    "No PZA (€)": [round(float(pza_inv_series[m]), 0) for m in fin_selected_months],
                    "Manuālās (€)": [round(float(man_inv_series[m]), 0) for m in fin_selected_months],
                }
            ).melt(id_vars=["Periods"], var_name="Avots", value_name="Summa (€)")
            ch_inv = alt.Chart(inv_chart_df).mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4).encode(
                x=alt.X("Periods:N", sort=fin_selected_months, title=None),
                y=alt.Y("Summa (€):Q", title="Summa (€)"),
                color=alt.Color("Avots:N", scale=alt.Scale(domain=["No PZA (€)", "Manuālās (€)"], range=["#3B82F6", "#0F172A"])),
                tooltip=["Periods:N", "Avots:N", alt.Tooltip("Summa (€):Q", format=",.0f")],
            ).properties(height=280)
            st.altair_chart(ch_inv, use_container_width=True)

    # ---- PALĪGFUNKCIJA: MODULIS 3 — NOLIKTAVA (S − TVC + IZLĪDZINOŠAIS NO PERIODA SĀKUMA | MANUĀLI | ERP) ----
    def _render_warehouse_tab() -> None:
        wh1, wh2 = st.columns([3.4, 1.1], vertical_alignment="center")
        with wh1:
            st.subheader(f"Noliktavas atlikumi — TOC I ({period_span_str})")
            st.caption(
                "Pēc noklusējuma sistēma aprēķina S − TVC un izlīdzinošo rādītāju no perioda sākuma (1 rinda zem galvenās tabulas). "
                "Pēc izvēles var pārslēgties uz manuālu ievadi pa kategorijām vai ERP Excel/CSV failu."
            )
        with wh2:
            if st.button("Skatīt izmaiņu vēsturi →", key="wh_to_audit", use_container_width=True):
                S.nav_page = "audit_log"
                st.rerun()

        wh_cfg = ws_cfg.setdefault("warehouse", default_workspace_cfg()["warehouse"])
        cur_wh_mode = str(wh_cfg.get("mode") or "auto_s_tvc_avg")
        if cur_wh_mode in ("auto_s_tvc", "auto_prop"):
            cur_wh_mode = "auto_s_tvc_avg"

        mode_map = {
            "auto_s_tvc_avg": "Automātiskais (S − TVC + izlīdzinošais no perioda sākuma · noklusējums)",
            "manual": "Manuāla ievade pa kategorijām (Izejvielas, WIP, Gatavā produkcija)",
            "erp_excel": "ERP sistēmas Excel / CSV fails",
        }
        rev_mode_map = {v: k for k, v in mode_map.items()}
        mode_labels = list(mode_map.values())
        sel_mode_lbl = st.radio(
            "Noliktavas datu avots",
            options=mode_labels,
            index=mode_labels.index(mode_map.get(cur_wh_mode, mode_labels[0])),
            horizontal=True,
            key="wh_mode_selector_radio",
        )
        new_wh_mode = rev_mode_map[sel_mode_lbl]
        if new_wh_mode != cur_wh_mode:
            wh_cfg["mode"] = new_wh_mode
            append_audit_event(profile, "Noliktava", "Datu režīma maiņa", cur_wh_mode, new_wh_mode, persist=False)
            save_workspace_cfg(profile, ws_cfg)
            st.rerun()

        # --- REŽĪMS 1 (DEFAULT): S − TVC + IZLĪDZINOŠAIS NO PERIODA SĀKUMA ---
        if new_wh_mode == "auto_s_tvc_avg":
            wh_auto = compute_warehouse_summary(res.amounts, fin_selected_months, wh_cfg, all_report_months=all_months)

            sb1, sb2, _ = st.columns([1.5, 0.95, 2.55], vertical_alignment="bottom")
            with sb1:
                start_bal_in = st.number_input(
                    "Sākuma atlikuma korekcija perioda sākumā (€, neobligāti)",
                    value=float(wh_cfg.get("auto_start_balance", 0.0) or 0.0),
                    step=5000.0,
                    format="%.0f",
                    key="wh_auto_start_bal_in",
                )
            with sb2:
                if st.button("Saglabāt sākuma atlik.", type="primary", use_container_width=True, key="wh_save_start_bal"):
                    old_sb = float(wh_cfg.get("auto_start_balance", 0.0) or 0.0)
                    wh_cfg["auto_start_balance"] = float(start_bal_in)
                    append_audit_event(profile, "Noliktava", "Sākuma atlikums", f"{fmt_num(old_sb)} €", f"{fmt_num(start_bal_in)} €", persist=False)
                    save_workspace_cfg(profile, ws_cfg)
                    st.toast("Sākuma atlikums saglabāts.")
                    st.rerun()

            ak1, ak2, ak3 = st.columns(3)
            ak1.metric(
                f"Izlīdzinošais S − TVC ({fin_selected_months[-1]})",
                f"{fmt_num(wh_auto['last_val'])} €",
                delta=f"{wh_auto['delta_last']:+,.0f} € (pret iepr. mēn.)".replace(",", " "),
            )
            ak2.metric("Pēdējā mēneša S − TVC", f"{fmt_num(float(wh_auto['monthly_s_minus_tvc'].iloc[-1]))} €")
            ak3.metric("Perioda vidējais S − TVC", f"{fmt_num(float(wh_auto['monthly_s_minus_tvc'].mean()))} €")

            # Izlīdzinošā rinda + mēneša S−TVC salīdzinājumam
            wh_tbl_rows = [
                {"Rādītājs": "Izlīdzinošais no perioda sākuma (S − TVC)", **{m: fmt_num(wh_auto["totals"][m]) for m in fin_selected_months}},
                {"Rādītājs": "Mēneša S − TVC", **{m: fmt_num(wh_auto["monthly_s_minus_tvc"][m]) for m in fin_selected_months}},
            ]
            st.dataframe(pd.DataFrame(wh_tbl_rows), use_container_width=True, hide_index=True)

            auto_ch_df = pd.DataFrame(
                {
                    "Periods": fin_selected_months,
                    "Izlīdzinošais S − TVC (€)": [round(float(wh_auto["totals"][m]), 0) for m in fin_selected_months],
                    "Mēneša S − TVC (€)": [round(float(wh_auto["monthly_s_minus_tvc"][m]), 0) for m in fin_selected_months],
                }
            ).melt(id_vars=["Periods"], var_name="Rādītājs", value_name="Summa (€)")
            ch_auto = alt.Chart(auto_ch_df).mark_line(strokeWidth=2.8, point=True).encode(
                x=alt.X("Periods:N", sort=fin_selected_months, title=None),
                y=alt.Y("Summa (€):Q", title="Summa (€)"),
                color=alt.Color("Rādītājs:N", scale=alt.Scale(range=["#D97706", "#94A3B8"]), legend=alt.Legend(title=None, orient="bottom")),
                tooltip=["Periods:N", "Rādītājs:N", alt.Tooltip("Summa (€):Q", format=",.0f")],
            ).properties(height=280)
            st.altair_chart(ch_auto, use_container_width=True)
            return

        # --- REŽĪMS 2: ERP EXCEL / CSV ---
        if new_wh_mode == "erp_excel":
            with st.container(border=True):
                st.markdown("**Ielādējiet noliktavas atlikumus no ERP sistēmas (Excel vai CSV)**")
                erp_up = st.file_uploader("ERP noliktavas fails (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"], key="wh_erp_uploader")
                if erp_up is not None:
                    parsed_erp, erp_msg = parse_erp_warehouse_file(erp_up.name, erp_up.getvalue(), all_months)
                    if parsed_erp:
                        st.success(erp_msg)
                        st.dataframe(pd.DataFrame([{"Mēnesis": k, "Atlikums (€)": round(v, 0)} for k, v in parsed_erp.items()]), use_container_width=True, hide_index=True)
                        if st.button("Saglabāt ERP noliktavas datus", type="primary", key="save_erp_wh_btn"):
                            old_fn = wh_cfg.get("erp_filename") or "—"
                            wh_cfg["erp_values"] = parsed_erp
                            wh_cfg["erp_filename"] = erp_up.name
                            append_audit_event(profile, "Noliktava (ERP)", "ERP faila ielāde", old_fn, f"{erp_up.name} ({len(parsed_erp)} mēn.)", persist=False)
                            save_workspace_cfg(profile, ws_cfg)
                            st.toast("ERP noliktavas dati saglabāti.")
                            st.rerun()
                    else:
                        st.error(erp_msg)

            wh_erp_sum = compute_warehouse_summary(res.amounts, fin_selected_months, wh_cfg, all_report_months=all_months)
            if wh_cfg.get("erp_filename"):
                st.caption(f"Aktīvais ERP fails: **{wh_cfg['erp_filename']}**")
            ek1, ek2, ek3 = st.columns(3)
            ek1.metric(f"Atlikums ({fin_selected_months[-1]})", f"{fmt_num(wh_erp_sum['last_val'])} €", delta=f"{wh_erp_sum['delta_last']:+,.0f} €".replace(",", " "), delta_color="inverse")
            ek2.metric("Vidējais atlikums", f"{fmt_num(wh_erp_sum['avg_nonzero'])} €")
            ek3.metric("Krājumu dienas (pret TVC)", f"{wh_erp_sum['inv_days']:.0f} d." if not pd.isna(wh_erp_sum["inv_days"]) else "—")

            if float(wh_erp_sum["totals"].sum()) > 0:
                erp_row_d = {"Pozīcija": "ERP noliktavas atlikums (€)", **{m: fmt_num(wh_erp_sum["totals"][m]) for m in fin_selected_months}}
                st.dataframe(pd.DataFrame([erp_row_d]), use_container_width=True, hide_index=True)
                erp_ch_df = pd.DataFrame({"Periods": fin_selected_months, "Atlikums (€)": [round(float(wh_erp_sum["totals"][m]), 0) for m in fin_selected_months]})
                st.altair_chart(
                    alt.Chart(erp_ch_df).mark_line(strokeWidth=2.8, point=True, color="#D97706").encode(
                        x=alt.X("Periods:N", sort=fin_selected_months, title=None),
                        y=alt.Y("Atlikums (€):Q", title="Atlikums (€)"),
                        tooltip=["Periods:N", alt.Tooltip("Atlikums (€):Q", format=",.0f")],
                    ).properties(height=280),
                    use_container_width=True,
                )
            return

        # --- REŽĪMS 3: MANUĀLA IEVADE PA KATEGORIJĀM ---
        cats_map = wh_cfg.setdefault("categories", {"raw": True, "wip": False, "finished": True})
        vals_map = wh_cfg.setdefault("values", {})

        with st.container(border=True):
            st.markdown("**1. Izvēlieties noliktavas kategorijas, kurām sekot līdzi:**")
            chk_cols = st.columns([1.25, 1.35, 1.35, 0.8, 0.8], vertical_alignment="center")
            cat_changed = False
            for idx_c, (ck, clbl) in enumerate(WAREHOUSE_CATEGORIES):
                old_c = bool(cats_map.get(ck, False))
                new_c = chk_cols[idx_c].checkbox(clbl, value=old_c, key=f"wh_cat_chk_{ck}")
                if new_c != old_c:
                    cats_map[ck] = new_c
                    append_audit_event(profile, "Noliktava", f"Kategorija: {clbl}", "Ieslēgta" if old_c else "Izslēgta", "Ieslēgta" if new_c else "Izslēgta", persist=False)
                    cat_changed = True
            with chk_cols[3]:
                if st.button("Atzīmēt visus", use_container_width=True, key="wh_sel_all"):
                    for ck, _ in WAREHOUSE_CATEGORIES:
                        cats_map[ck] = True
                    save_workspace_cfg(profile, ws_cfg)
                    st.rerun()
            with chk_cols[4]:
                if st.button("Noņemt visus", use_container_width=True, key="wh_clr_all"):
                    for ck, _ in WAREHOUSE_CATEGORIES:
                        cats_map[ck] = False
                    save_workspace_cfg(profile, ws_cfg)
                    st.rerun()
            if cat_changed:
                save_workspace_cfg(profile, ws_cfg)
                st.rerun()

        active_cats = [(k, lbl) for k, lbl in WAREHOUSE_CATEGORIES if cats_map.get(k, False)]
        if not active_cats:
            st.info("Atzīmējiet vismaz vienu noliktavas kategoriju augstāk, lai parādītos ievades tabula.")
            return

        metrics_placeholder = st.container()
        st.markdown("#### 2. Noliktavas atlikumu ievade pa mēnešiem (€, TVC vērtībā)")

        wh_rows = []
        for ck, clbl in active_cats:
            c_vals = vals_map.get(ck, {}) or {}
            row_d = {"Kategorija": clbl}
            for m_c in fin_selected_months:
                row_d[m_c] = float(c_vals.get(m_c, 0.0) or 0.0)
            wh_rows.append(row_d)

        col_cfg_w = {"Kategorija": st.column_config.TextColumn("Noliktavas kategorija", width="medium")}
        for m_c in fin_selected_months:
            col_cfg_w[m_c] = st.column_config.NumberColumn(m_c, min_value=0.0, step=500.0, format="%.0f €", width="small")

        ed_wh = st.data_editor(
            pd.DataFrame(wh_rows), hide_index=True, use_container_width=True, disabled=["Kategorija"],
            column_config=col_cfg_w, key=f"wh_matrix_ed_{S.get('wh_ed_ver', 0)}_{len(active_cats)}_{len(fin_selected_months)}",
        )

        live_vals_map: dict[str, dict[str, float]] = {k: dict(v or {}) for k, v in vals_map.items()}
        unsaved_wh_diffs = 0
        for _, ed_r in ed_wh.iterrows():
            clbl = str(ed_r["Kategorija"])
            ck = WH_LABEL_TO_KEY.get(clbl)
            if not ck:
                continue
            saved_c = vals_map.get(ck, {}) or {}
            live_c = live_vals_map.setdefault(ck, {})
            for m_c in fin_selected_months:
                new_v = 0.0 if pd.isna(ed_r[m_c]) else float(ed_r[m_c])
                old_v = float(saved_c.get(m_c, 0.0) or 0.0)
                live_c[m_c] = new_v
                if abs(new_v - old_v) > 0.01:
                    unsaved_wh_diffs += 1

        wh_sum_live = compute_warehouse_summary(res.amounts, fin_selected_months, wh_cfg, override_values=live_vals_map, all_report_months=all_months)
        with metrics_placeholder:
            wk1, wk2, wk3, wk4 = st.columns(4)
            wk1.metric(f"Atlikums ({fin_selected_months[-1]})", f"{fmt_num(wh_sum_live['last_val'])} €", delta=f"{wh_sum_live['delta_last']:+,.0f} €".replace(",", " "), delta_color="inverse")
            wk2.metric("Vidējais atlikums", f"{fmt_num(wh_sum_live['avg_nonzero'])} €")
            wk3.metric("Krājumu dienas (pret TVC)", f"{wh_sum_live['inv_days']:.0f} d." if not pd.isna(wh_sum_live["inv_days"]) else "—")
            wk4.metric("Aktīvās kategorijas", f"{len(active_cats)} / {len(WAREHOUSE_CATEGORIES)}")

        if unsaved_wh_diffs > 0:
            st.warning(f"Ir **{unsaved_wh_diffs}** nesaglabātas izmaiņas. Nospiediet **Saglabāt noliktavas atlikumus** zemāk.")

        wn1, wn2 = st.columns([2.4, 1.1], vertical_alignment="bottom")
        with wn1:
            wh_note = st.text_input("Piezīme vēsturei (neobligāti)", placeholder="piem., Inventarizācijas dati", key="wh_chg_note")
        with wn2:
            if st.button("Saglabāt noliktavas atlikumus", type="primary", use_container_width=True, key="save_wh_btn"):
                wh_changes = 0
                for _, ed_r in ed_wh.iterrows():
                    clbl = str(ed_r["Kategorija"])
                    ck = WH_LABEL_TO_KEY.get(clbl)
                    if not ck:
                        continue
                    c_map = vals_map.setdefault(ck, {})
                    for m_c in fin_selected_months:
                        old_v = float(c_map.get(m_c, 0.0) or 0.0)
                        new_v = 0.0 if pd.isna(ed_r[m_c]) else float(ed_r[m_c])
                        if abs(new_v - old_v) > 0.01:
                            c_map[m_c] = new_v
                            append_audit_event(profile, "Noliktava", f"{clbl} ({m_c})", f"{fmt_num(old_v)} €", f"{fmt_num(new_v)} €", wh_note.strip(), persist=False)
                            wh_changes += 1
                if wh_changes > 0:
                    ok_sv, err_sv = save_workspace_cfg(profile, ws_cfg)
                    if not ok_sv:
                        st.error(f"Kļūda saglabājot datubāzē: {err_sv}")
                    else:
                        S["wh_ed_ver"] = S.get("wh_ed_ver", 0) + 1
                        st.toast(f"Saglabātas {wh_changes} noliktavas atlikumu izmaiņas.")
                        st.rerun()
                else:
                    st.info("Izmaiņas atlikumos netika konstatētas.")

        if float(wh_sum_live["totals"].sum()) > 0:
            st.markdown("---")
            tot_row_disp = {"Pozīcija": "KOPĀ noliktava (€)", **{m_c: fmt_num(wh_sum_live["totals"][m_c]) for m_c in fin_selected_months}, "Vidēji (€)": fmt_num(wh_sum_live["avg_nonzero"])}
            st.dataframe(pd.DataFrame([tot_row_disp]), use_container_width=True, hide_index=True)

    enabled_tabs = [("main", "Galvenais pārskats")]
    if active_modules.get("valves"):
        v_check = compute_valves_summary(res.amounts, res.row_kinds, fin_selected_months, ws_cfg.get("valves", {}))
        v_tab_lbl = f"Ventiļi (OE limiti · {v_check['exceeded_count']} pārsn.)" if v_check["exceeded_count"] > 0 else "Ventiļi (OE limiti)"
        enabled_tabs.append(("valves", v_tab_lbl))
    if active_modules.get("investments"):
        enabled_tabs.append(("investments", "Investīcijas (I)"))
    if active_modules.get("warehouse"):
        enabled_tabs.append(("warehouse", "Noliktavas atlikumi (I)"))

    if len(enabled_tabs) == 1:
        _render_main_overview_body()
    else:
        tab_objs = st.tabs([lbl for _, lbl in enabled_tabs])
        for tab_obj, (t_code, _) in zip(tab_objs, enabled_tabs):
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
# POSMS 2: SCENĀRIJU SIMULĀCIJA (VIENOTAJĀ APMĀCĪBAS RĀMĪ)
# ==============================================================================
elif S.nav_page == "simulation":
    st.subheader("Scenāriju simulācija un Jauns projekts")
    if "result" not in S or S.result is None:
        st.info("Vispirms ielādējiet vai izveidojiet finanšu atskaiti, lai veiktu simulāciju.")
        render_app_footer_disclaimer()
        st.stop()

    res = apply_custom_row_order_to_result(strip_excluded_rows(S.result))
    all_months = [c for c in res.amounts.columns if not ("YTD" in c or "AVG" in c or "KOPĀ" in c or "TOTAL" in c)]
    if not all_months:
        all_months = list(res.amounts.columns)

    months_by_year: dict[int, list[str]] = {}
    for m_col in all_months:
        _, yr = parse_period_month_year(m_col)
        if yr:
            months_by_year.setdefault(yr, []).append(m_col)

    s_children = [r for r in res.amounts.index if res.row_kinds.get(r) == "S_CHILD"]
    tvc_children = [r for r in res.amounts.index if res.row_kinds.get(r) == "TVC_CHILD"]
    oe_children = [r for r in res.amounts.index if res.row_kinds.get(r) == "OE_CHILD"]

    sim_preset_opts, _ = ensure_shared_working_period(all_months, months_by_year)
    if "sim_situation_text" not in S:
        S.sim_situation_text = ""

    def _on_sim_working_preset_change():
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

    def _on_sim_working_months_change():
        cur = S.working_months_active
        if cur == list(all_months):
            S.working_period_preset = sim_preset_opts[0]
        else:
            S.working_period_preset = "Manuāla mēnešu izlase"

    with tutorial_spotlight_box("sim_all"):
        p_col1, p_col2, p_col3, _ = st.columns([1.4, 1.2, 1.25, 2.15], vertical_alignment="bottom")
        with p_col1:
            st.selectbox(
                "Aktīvais darba periods (vienots ar Pārskatu)",
                options=sim_preset_opts,
                key="working_period_preset",
                on_change=_on_sim_working_preset_change,
            )

        cur_sim_months = S.get("working_months_active", all_months)
        with p_col2:
            with st.popover(f"Mēnešu izlase ({len(cur_sim_months)}/{len(all_months)})", use_container_width=True):
                st.multiselect(
                    "Mēneši simulācijā",
                    options=all_months,
                    key="working_months_active",
                    on_change=_on_sim_working_months_change,
                    label_visibility="collapsed",
                )
        with p_col3:
            if st.button("Notīrīt visas izmaiņas (uz 0)", use_container_width=True):
                for r_nm in s_children + tvc_children + oe_children:
                    S[f"sim_pct_{r_nm}"] = 0.0
                    S[f"sim_eur_{r_nm}"] = 0.0
                S["np_enabled"] = False
                S["np_s_eur"] = 0.0
                S["np_mat_eur"] = 0.0
                S["np_deliv_eur"] = 0.0
                S["sim_situation_text"] = ""
                S["last_audio_hash"] = ""
                S["sim_ed_ver"] = S.get("sim_ed_ver", 0) + 1
                S["sim_audio_ver"] = S.get("sim_audio_ver", 0) + 1
                st.rerun()

        selected_months = [m for m in all_months if m in S.get("working_months_active", all_months)]
        if not selected_months:
            st.warning("Izvēlieties vismaz vienu mēnesi.")
            st.stop()

        sim_period_span = fmt_period_span(selected_months)
        st.markdown(f'<div class="period-banner-pill">Simulācijas bāzes periods: {sim_period_span}</div>', unsafe_allow_html=True)

        base_sub = res.amounts[selected_months].copy().astype(float)
        base_sum = base_sub.sum(axis=1)

        with st.expander("Aprakstīt vai ierunāt situāciju (automātiski aizpilda simulācijas tabulu)", expanded=True):
            d_col1, d_col2 = st.columns([2.2, 1], vertical_alignment="top")
            with d_col2:
                audio_val = None
                if hasattr(st, "audio_input"):
                    audio_val = st.audio_input("Balss ieraksts (pārlūka mikrofons)", key=f"sim_audio_in_{S.get('sim_audio_ver', 0)}")
                else:
                    st.text_input("Balss ieraksts (pārlūka mikrofons)", value="Izmantojiet diktofonu", disabled=True)

                if audio_val is not None:
                    a_bytes = audio_val.getvalue()
                    a_hash = hashlib.md5(a_bytes).hexdigest()
                    if S.get("last_audio_hash") != a_hash:
                        S["last_audio_hash"] = a_hash
                        with st.spinner("Atpazīst balss ierakstu un piemēro simulācijai..."):
                            transcribed, err_msg = transcribe_wav_bytes_lv(a_bytes)
                            if transcribed:
                                cur_t = S.get("sim_situation_text", "").strip()
                                full_t = (cur_t + " " + transcribed).strip()
                                S["sim_situation_text"] = full_t
                                try:
                                    parsed = parse_simulation_dialog_with_claude(full_t, s_children, tvc_children, oe_children)
                                    for k_p, v_p in parsed.get("pct_changes", {}).items():
                                        if k_p in s_children + tvc_children + oe_children:
                                            S[f"sim_pct_{k_p}"] = float(v_p)
                                    for k_e, v_e in parsed.get("eur_changes", {}).items():
                                        if k_e in s_children + tvc_children + oe_children:
                                            S[f"sim_eur_{k_e}"] = float(v_e)
                                    np_d = parsed.get("new_product", {})
                                    if np_d.get("enabled"):
                                        S["np_enabled"] = True
                                        S["np_name"] = str(np_d.get("name") or "Jauns produkts / projekts")
                                        S["np_s_eur"] = float(np_d.get("s_eur") or 0.0)
                                        S["np_mat_eur"] = float(np_d.get("tvc_mat_eur") or 0.0)
                                        S["np_deliv_eur"] = float(np_d.get("tvc_deliv_eur") or 0.0)
                                    S["sim_ed_ver"] = S.get("sim_ed_ver", 0) + 1
                                except Exception:
                                    pass
                                st.rerun()
                            elif err_msg:
                                st.caption(err_msg)

            with d_col1:
                st.text_area(
                    "Situācijas apraksts",
                    key="sim_situation_text",
                    placeholder="Piemēram: Paceļam pārdošanu par 10%, mārketings +15 000 EUR, un palaižam jaunu produktu ar 50 000 EUR ieņēmumiem un 20 000 EUR materiālu izmaksām...",
                    height=88,
                )

            if st.button("Piemērot situāciju simulācijai", type="primary"):
                active_prompt = str(S.get("sim_situation_text") or "").strip()
                if not active_prompt and audio_val is not None:
                    with st.spinner("Atpazīst balss ierakstu..."):
                        transcribed, err_msg = transcribe_wav_bytes_lv(audio_val.getvalue())
                        if transcribed:
                            active_prompt = transcribed
                            S["sim_situation_text"] = transcribed
                        elif err_msg:
                            st.warning(err_msg)

                if active_prompt:
                    with st.spinner("Analizē situāciju un aizpilda simulācijas tabulu..."):
                        try:
                            parsed = parse_simulation_dialog_with_claude(active_prompt, s_children, tvc_children, oe_children)
                            for k_p, v_p in parsed.get("pct_changes", {}).items():
                                if k_p in s_children + tvc_children + oe_children:
                                    S[f"sim_pct_{k_p}"] = float(v_p)
                            for k_e, v_e in parsed.get("eur_changes", {}).items():
                                if k_e in s_children + tvc_children + oe_children:
                                    S[f"sim_eur_{k_e}"] = float(v_e)
                            np_d = parsed.get("new_product", {})
                            if np_d.get("enabled"):
                                S["np_enabled"] = True
                                S["np_name"] = str(np_d.get("name") or "Jauns produkts / projekts")
                                S["np_s_eur"] = float(np_d.get("s_eur") or 0.0)
                                S["np_mat_eur"] = float(np_d.get("tvc_mat_eur") or 0.0)
                                S["np_deliv_eur"] = float(np_d.get("tvc_deliv_eur") or 0.0)
                            S["sim_ed_ver"] = S.get("sim_ed_ver", 0) + 1
                            if parsed.get("summary"):
                                st.success(parsed["summary"])
                            st.rerun()
                        except Exception as e:
                            st.error(f"Neizdevās apstrādāt aprakstu: {e}")

        st.markdown("---")
        st.markdown(f"#### 1. Esošās darbības izmaiņas (% un/vai € kopā periodā: {sim_period_span})")
        st.caption("Dubultklikšķis uz šūnas kolonnā Izmaiņa % vai Izmaiņa +/- €, lai ievadītu izmaiņu.")

        pct_changes: dict[str, float] = {}
        eur_changes: dict[str, float] = {}
        sim_ver = S.get("sim_ed_ver", 0)

        def _render_compact_sim_editor(group_rows: list[str], key_prefix: str) -> None:
            for r_nm in group_rows:
                if f"sim_pct_{r_nm}" not in S:
                    S[f"sim_pct_{r_nm}"] = 0.0
                if f"sim_eur_{r_nm}" not in S:
                    S[f"sim_eur_{r_nm}"] = 0.0

            df_in = pd.DataFrame(
                {
                    "Pozīcija": group_rows,
                    "Bāze (€)": [round(float(base_sum.get(r, 0.0)), 0) for r in group_rows],
                    "Izmaiņa %": [float(S.get(f"sim_pct_{r}", 0.0)) for r in group_rows],
                    "Izmaiņa +/- €": [float(S.get(f"sim_eur_{r}", 0.0)) for r in group_rows],
                }
            )
            tbl_h = (len(df_in) + 1) * 35 + 10
            edited_df = st.data_editor(
                df_in, hide_index=True, use_container_width=True, height=tbl_h,
                disabled=["Pozīcija", "Bāze (€)"], key=f"compact_sim_{key_prefix}_{sim_ver}",
                column_config={
                    "Pozīcija": st.column_config.TextColumn("Pozīcija", width="large"),
                    "Bāze (€)": st.column_config.NumberColumn("Bāze (€)", format="%.0f €", width="small"),
                    "Izmaiņa %": st.column_config.NumberColumn("Izmaiņa %", format="%.1f %%", step=1.0, width="small"),
                    "Izmaiņa +/- €": st.column_config.NumberColumn("Izmaiņa +/- €", format="%.0f €", step=500.0, width="small"),
                },
            )
            for _, row_ed in edited_df.iterrows():
                r_nm = row_ed["Pozīcija"]
                p_v = 0.0 if pd.isna(row_ed["Izmaiņa %"]) else float(row_ed["Izmaiņa %"])
                e_v = 0.0 if pd.isna(row_ed["Izmaiņa +/- €"]) else float(row_ed["Izmaiņa +/- €"])
                S[f"sim_pct_{r_nm}"] = p_v
                S[f"sim_eur_{r_nm}"] = e_v
                pct_changes[r_nm] = p_v
                eur_changes[r_nm] = e_v

        sim_left_col, sim_right_col = st.columns([1, 1.15])
        with sim_left_col:
            st.markdown('<div class="sim-col-header-s">S — Ieņēmumi (Sales)</div>', unsafe_allow_html=True)
            _render_compact_sim_editor(s_children, "S")
            st.write("")
            st.markdown('<div class="sim-col-header-tvc">TVC — Pilnībā mainīgās izmaksas</div>', unsafe_allow_html=True)
            _render_compact_sim_editor(tvc_children, "TVC")
        with sim_right_col:
            st.markdown('<div class="sim-col-header-oe">Uzturēšanas izmaksas (OE)</div>', unsafe_allow_html=True)
            _render_compact_sim_editor(oe_children, "OE")

        st.markdown("---")
        st.markdown("#### 2. Jauns produkts / projekts (tiek pieskaitīts kopējai simulācijai kā atsevišķas apakšrindas)")
        for k_np, def_np in (("np_enabled", False), ("np_name", "Jauns produkts / projekts"), ("np_s_eur", 0.0), ("np_mat_eur", 0.0), ("np_deliv_eur", 0.0)):
            if k_np not in S:
                S[k_np] = def_np

        np_enable = st.checkbox("Iekļaut jaunu produktu / projektu kopējā simulācijā", key="np_enabled")
        np_s_val, np_mat_val, np_deliv_val = 0.0, 0.0, 0.0
        np_clean_title = str(S.get("np_name") or "Jauns produkts / projekts").strip()

        if np_enable:
            with st.container(border=True):
                np_c1, np_c2, np_c3, np_c4 = st.columns([1.4, 1, 1, 1])
                with np_c1:
                    np_title = st.text_input("Produkta / projekta nosaukums", key="np_name")
                    np_clean_title = np_title.strip() or "Jauns produkts / projekts"
                    np_input_mode = st.radio("TVC ievades veids", options=["Summas (€)", "% no produkta S"], horizontal=True, key="np_mode_radio")
                with np_c2:
                    np_s_val = st.number_input("Produkta S (Ieņēmumi, €)", min_value=0.0, step=1000.0, format="%.0f", key="np_s_eur")
                with np_c3:
                    if np_input_mode == "Summas (€)":
                        np_mat_val = st.number_input("Izejvielas un materiāli (€)", min_value=0.0, step=500.0, format="%.0f", key="np_mat_eur")
                    else:
                        mat_pct = st.number_input("Izejvielas un materiāli (% no S)", min_value=0.0, max_value=100.0, value=55.0, step=1.0)
                        np_mat_val = np_s_val * (mat_pct / 100.0)
                with np_c4:
                    if np_input_mode == "Summas (€)":
                        np_deliv_val = st.number_input("Preču piegādes izdevumi (€)", min_value=0.0, step=500.0, format="%.0f", key="np_deliv_eur")
                    else:
                        deliv_pct = st.number_input("Preču piegādes izdevumi (% no S)", min_value=0.0, max_value=100.0, value=7.0, step=1.0)
                        np_deliv_val = np_s_val * (deliv_pct / 100.0)

                np_tvc_tot = np_mat_val + np_deliv_val
                np_t_tot = np_s_val - np_tvc_tot
                np_t_pct = (np_t_tot / np_s_val * 100.0) if np_s_val > 0 else 0.0
                st.info(
                    f"**{np_clean_title} struktūra:** S = **{fmt_num(np_s_val)} €** | "
                    f"TVC kopā = **{fmt_num(np_tvc_tot)} €** (Materiāli: {fmt_num(np_mat_val)} €, Piegāde: {fmt_num(np_deliv_val)} €) | "
                    f"Produkta Caurlaidība **T = {fmt_num(np_t_tot)} € ({np_t_pct:.0f}%)**"
                )

        sim_sum = base_sum.copy()
        sim_row_kinds = dict(res.row_kinds)

        for rname in s_children + tvc_children + oe_children:
            if rname in sim_sum.index:
                pct_v = pct_changes.get(rname, 0.0)
                eur_v = eur_changes.get(rname, 0.0)
                sim_sum.loc[rname] = base_sum.loc[rname] * (1.0 + pct_v / 100.0) + eur_v

        old_s_base = float(base_sum.loc[s_children].sum()) if s_children else float(base_sum.get("S", 0.0))
        old_s_sim = float(sim_sum.loc[s_children].sum()) if s_children else float(sim_sum.get("S", 0.0))
        old_tvc_base = float(base_sum.loc[tvc_children].sum()) if tvc_children else float(base_sum.get("TVC", 0.0))
        old_tvc_sim = float(sim_sum.loc[tvc_children].sum()) if tvc_children else float(sim_sum.get("TVC", 0.0))
        old_t_base = old_s_base - old_tvc_base
        old_t_sim = old_s_sim - old_tvc_sim

        np_tvc_total = np_mat_val + np_deliv_val
        np_t_total = np_s_val - np_tvc_total
        has_active_new_product = bool(np_enable and (np_s_val != 0 or np_tvc_total != 0))

        old_s_subtotal_lbl = "Esošā darbība kopā (S)"
        np_s_row_lbl = f"{np_clean_title} (S)"
        old_tvc_subtotal_lbl = "Esošā darbība kopā (TVC)"
        np_tvc_row_lbl = f"{np_clean_title} (TVC)"
        old_t_row_lbl = "Esošā darbība kopā (T)"
        np_t_row_lbl = f"{np_clean_title} (T)"

        s_display_rows: list[str] = []
        tvc_display_rows: list[str] = []
        t_display_rows: list[str] = []

        if has_active_new_product:
            if len(s_children) > 1:
                base_sum.loc[old_s_subtotal_lbl] = old_s_base
                sim_sum.loc[old_s_subtotal_lbl] = old_s_sim
                sim_row_kinds[old_s_subtotal_lbl] = "S_SUBTOTAL"
                s_display_rows.append(old_s_subtotal_lbl)
                for sc in s_children:
                    sim_row_kinds[sc] = "S_DETAIL"
                    s_display_rows.append(sc)
            elif len(s_children) == 1:
                sim_row_kinds[s_children[0]] = "S_SUBTOTAL"
                s_display_rows.append(s_children[0])

            base_sum.loc[np_s_row_lbl] = 0.0
            sim_sum.loc[np_s_row_lbl] = np_s_val
            sim_row_kinds[np_s_row_lbl] = "S_NEW_PROD"
            s_display_rows.append(np_s_row_lbl)

            if len(tvc_children) > 1:
                base_sum.loc[old_tvc_subtotal_lbl] = old_tvc_base
                sim_sum.loc[old_tvc_subtotal_lbl] = old_tvc_sim
                sim_row_kinds[old_tvc_subtotal_lbl] = "TVC_SUBTOTAL"
                tvc_display_rows.append(old_tvc_subtotal_lbl)
                for tc in tvc_children:
                    sim_row_kinds[tc] = "TVC_DETAIL"
                    tvc_display_rows.append(tc)
            elif len(tvc_children) == 1:
                sim_row_kinds[tvc_children[0]] = "TVC_SUBTOTAL"
                tvc_display_rows.append(tvc_children[0])

            base_sum.loc[np_tvc_row_lbl] = 0.0
            sim_sum.loc[np_tvc_row_lbl] = np_tvc_total
            sim_row_kinds[np_tvc_row_lbl] = "TVC_NEW_PROD"
            tvc_display_rows.append(np_tvc_row_lbl)

            base_sum.loc[old_t_row_lbl] = old_t_base
            sim_sum.loc[old_t_row_lbl] = old_t_sim
            sim_row_kinds[old_t_row_lbl] = "T_SUBTOTAL"
            t_display_rows.append(old_t_row_lbl)

            base_sum.loc[np_t_row_lbl] = 0.0
            sim_sum.loc[np_t_row_lbl] = np_t_total
            sim_row_kinds[np_t_row_lbl] = "T_NEW_PROD"
            t_display_rows.append(np_t_row_lbl)
        else:
            s_display_rows = list(s_children)
            tvc_display_rows = list(tvc_children)

        sim_sum.loc["S"] = old_s_sim + (np_s_val if has_active_new_product else 0.0)
        sim_sum.loc["TVC"] = old_tvc_sim + (np_tvc_total if has_active_new_product else 0.0)
        sim_sum.loc["T"] = sim_sum.loc["S"] - sim_sum.loc["TVC"]
        if oe_children:
            sim_sum.loc["OE"] = sim_sum.loc[oe_children].sum()
        sim_sum.loc["NP"] = sim_sum.loc["T"] - sim_sum.loc["OE"]

        ordered_sim_rows = ["S"] + s_display_rows + ["TVC"] + tvc_display_rows + ["T"] + t_display_rows + ["OE"] + oe_children + ["NP"]
        ordered_sim_rows = [r for r in ordered_sim_rows if r in sim_sum.index]
        base_sum = base_sum.loc[ordered_sim_rows]
        sim_sum = sim_sum.loc[ordered_sim_rows]
        diff_sum = sim_sum - base_sum

        summary_amounts = pd.DataFrame(
            {"Bāze KOPĀ": base_sum, "Simulācija KOPĀ": sim_sum, "Δ Izmaiņa (€)": diff_sum},
            index=ordered_sim_rows,
        )

        sim_main = {}
        for c in summary_amounts.columns:
            sim_main[c] = summary_amounts[c]
            pct_col_series = pd.Series(np.nan, index=ordered_sim_rows, dtype=float)
            if c == "Δ Izmaiņa (€)":
                for r_k in ordered_sim_rows:
                    b_v, d_v = base_sum.loc[r_k], diff_sum.loc[r_k]
                    if b_v != 0:
                        pct_col_series.loc[r_k] = d_v / abs(b_v)
                    elif has_active_new_product and r_k in (np_tvc_row_lbl, np_t_row_lbl) and np_s_val > 0:
                        pct_col_series.loc[r_k] = d_v / np_s_val
                    elif has_active_new_product and r_k == np_s_row_lbl and np_s_val > 0:
                        pct_col_series.loc[r_k] = 1.0
            else:
                s_col_total = summary_amounts.loc["S", c]
                s_col_old = old_s_base if c == "Bāze KOPĀ" else old_s_sim
                for r_k in ordered_sim_rows:
                    val_k = summary_amounts.loc[r_k, c]
                    if has_active_new_product and c == "Simulācija KOPĀ" and r_k in (np_tvc_row_lbl, np_t_row_lbl) and np_s_val > 0:
                        pct_col_series.loc[r_k] = val_k / np_s_val
                    elif has_active_new_product and r_k in (old_tvc_subtotal_lbl, old_t_row_lbl) and s_col_old > 0:
                        pct_col_series.loc[r_k] = val_k / s_col_old
                    elif s_col_total:
                        pct_col_series.loc[r_k] = val_k / s_col_total
            sim_main[f"%|{c}"] = pct_col_series

        sim_main_df = pd.DataFrame(sim_main, index=summary_amounts.index)
        sim_kpi_df = pd.DataFrame(
            {
                "Bāze KOPĀ": _calc_kpi_for_series(summary_amounts["Bāze KOPĀ"]),
                "Simulācija KOPĀ": _calc_kpi_for_series(summary_amounts["Simulācija KOPĀ"]),
            }
        )

        st.markdown("---")
        m1, m2, m3, m4 = st.columns(4)
        ds_val, dt_val, doe_val, dnp_val = diff_sum["S"], diff_sum["T"], diff_sum["OE"], diff_sum["NP"]
        m1.metric("Simulētais S", f"{fmt_num(sim_sum['S'])} €", delta=f"{ds_val:+,.0f} €".replace(",", " "))
        m2.metric("Simulētais T", f"{fmt_num(sim_sum['T'])} €", delta=f"{dt_val:+,.0f} €".replace(",", " "))
        m3.metric("Simulētās Uzturēšanas izmaksas", f"{fmt_num(sim_sum['OE'])} €", delta=f"{doe_val:+,.0f} €".replace(",", " "), delta_color="inverse")
        m4.metric("Simulētā Neto Peļņa (NP)", f"{fmt_num(sim_sum['NP'])} €", delta=f"{dnp_val:+,.0f} €".replace(",", " "))

        st.markdown(
            render_unified_toc_tables_html(
                summary_amounts,
                sim_main_df,
                sim_kpi_df,
                sim_row_kinds,
                title_main=f"Simulētā tabula — {active_rep_label} | Periods: {sim_period_span}",
                title_kpi=f"Simulētie produktivitātes rādītāji | Periods: {sim_period_span}",
                grey_cols={"Bāze KOPĀ"},
                muted_cols={"Δ Izmaiņa (€)"},
                fy_start_month=S.get("fy_start_month", 1),
                show_cumulative=False,
                lbl_width_px=360,
                sections=("main", "kpi"),
                sync_scroll=False,
            ),
            unsafe_allow_html=True,
        )

        st.markdown("---")
        if is_demo_mode:
            st.caption("Demo režīmā simulāciju var brīvi testēt; simulāciju saglabāšana arhīvā ir pieejama darba versijā ar jūsu uzņēmuma PZA.")
        else:
            sv_c1, sv_c2 = st.columns([2, 1], vertical_alignment="bottom")
            with sv_c1:
                sim_save_name = st.text_input("Simulācijas nosaukums saglabāšanai", value=f"Simulācija ({now_riga().strftime('%d.%m.%Y %H:%M')})")
            with sv_c2:
                if st.button("Saglabāt simulāciju arhīvā", type="primary", use_container_width=True):
                    sim_payload_json = json.dumps(
                        {
                            "pct_changes": pct_changes,
                            "eur_changes": eur_changes,
                            "situation_description": str(S.get("sim_situation_text") or "").strip(),
                            "selected_months": selected_months,
                            "new_product": {
                                "enabled": np_enable, "name": S.get("np_name", ""),
                                "s_eur": np_s_val, "tvc_mat_eur": np_mat_val, "tvc_deliv_eur": np_deliv_val,
                            },
                        },
                        ensure_ascii=False,
                    )
                    ok_s, _ = profile.save_report(
                        report_name=sim_save_name.strip() or "Simulācija",
                        file_name="SIM::SCENARIO",
                        res_obj=res,
                        commentary=sim_payload_json,
                    )
                    if ok_s:
                        if not S.get("is_admin", False):
                            update_company_onboarding_status(admin_store, S.active_profile, mark_activity=True)
                        st.toast("Simulācija saglabāta arhīvā.")
                        st.rerun()
                    else:
                        st.error(f"Neizdevās saglabāt simulāciju: {profile.last_error}")


# ==============================================================================
# POSMS 3: KONTU STRUKTŪRA (VIENOTAIS APMĀCĪBAS RĀMIS — PAPILDU APMĀCĪBA 2/4 UN 3/4)
# ==============================================================================
elif S.nav_page == "accounts_explorer":
    has_live_pza = ("cls_df" in S and S.cls_df is not None and not S.cls_df.empty and "analysis" in S and S.analysis is not None)
    snap_details: list[dict] = S.get("loaded_account_details") or []
    saved_maps = [] if is_demo_mode else profile.list_saved_mappings()
    res_for_exp = S.get("result")
    res_month_cols = (
        [c for c in res_for_exp.amounts.columns if not ("YTD" in str(c).upper() or "AVG" in str(c).upper() or "KOPĀ" in str(c).upper())]
        if res_for_exp is not None
        else []
    )
    exp_period_span = fmt_period_span(res_month_cols) if res_month_cols else "—"

    with tutorial_spotlight_box("accounts_why"):
        top_exp_c1, top_exp_c2 = st.columns([2.8, 1.2], vertical_alignment="center")
        with top_exp_c1:
            st.subheader(f"Kontu struktūra un Apakšgrupu vadība ({exp_period_span})")
            st.caption(
                f"Aktīvā atskaite: **{active_rep_label}**"
                + (" (Demo parauga dati)" if is_demo_mode else " — visas izmaiņas varat saglabāt kā jaunu versiju vai atjaunināt esošo.")
            )
        with top_exp_c2:
            if S.get("has_unsaved_changes") and not is_demo_mode:
                with st.popover("Saglabāt veiktās izmaiņas", use_container_width=True):
                    st.markdown("**Saglabāt kontu un apakšgrupu izmaiņas**")
                    ver_nm_exp = st.text_input("Nosaukums jaunai versijai", value=f"{active_rep_label} (rediģēts)", key="exp_save_ver_nm")
                    if st.button("Saglabāt kā JAUNU versiju (vecā paliek)", type="primary", use_container_width=True):
                        ok_sv, _ = save_report_as_new_or_update(profile, S.result, ver_nm_exp)
                        if ok_sv:
                            st.toast(f"Saglabāta jauna versija '{ver_nm_exp}'.")
                            st.rerun()
                    if S.get("current_report_id") and st.button("Pārrakstīt esošo atskaiti", use_container_width=True):
                        ok_up, _ = save_report_as_new_or_update(profile, S.result, active_rep_label)
                        if ok_up:
                            st.toast("Esošā atskaite atjaunināta.")
                            st.rerun()

        st.markdown(
            '<div class="toc-caution-box">'
            '<b>Uzmanību par TOC klasifikācijas izmaiņām (S, TVC, OE):</b> '
            'Ja pats pārvietojat kontus starp lielajām grupām (<b>S</b>, <b>TVC</b> vai <b>OE</b>), izmaiņas tiek veiktas uz jūsu pašu atbildību. '
            'Pirms maiņas <b>ieteicams pajautāt THRUVIA Asistentam</b> (augšā labajā stūrī), vai šī izmaiņa atbilst TOC teorijai.'
            '</div>',
            unsafe_allow_html=True,
        )

    if not has_live_pza and not snap_details and not saved_maps:
        st.info("Šajā profilā vēl nav saglabātu kontu. Augšupielādējiet PZA failu sadaļā **+ Jauns PZA**.")
        render_app_footer_disclaimer()
        st.stop()

    if has_live_pza:
        an = S.analysis
        all_acc_items = build_account_details_snapshot(an.leaves, S.cls_df, an.ex.period_cols)
    elif snap_details:
        all_acc_items = snap_details
    else:
        all_acc_items = [
            {
                "id": str(m["id"]), "row": "—", "label": m.get("account_label", ""),
                "display_label": m.get("account_label", ""), "path": m.get("path_label", ""),
                "group": normalize_group_key(m.get("toc_group", "OE_OTHER")), "months": {}, "total": 0.0,
            }
            for m in saved_maps
        ]

    has_any_inv_acc = any(get_main_code(it.get("group", "")) == "INV" for it in all_acc_items)
    show_inv_group = bool(active_modules.get("investments", False) or has_any_inv_acc)

    existing_sub_labels = [
        lbl for k, lbl in SUBGROUP_LABELS.items()
        if k not in ("EXCLUDED", "INV_CAPEX") and (k.startswith("DEMO_") == bool(is_demo_mode))
    ]
    if not existing_sub_labels:
        existing_sub_labels = [lbl for k, lbl in SUBGROUP_LABELS.items() if k not in ("EXCLUDED", "INV_CAPEX")]

    dest_sub_options = list(existing_sub_labels) + ([INVESTMENT_LABEL] if show_inv_group else []) + [EXCLUDED_LABEL]
    mc_badge_lbl = {"S": "[S]", "TVC": "[TVC]", "OE": "[OE]", "INV": "[I]", "EXCL": "[Neiekļ.]"}

    def _format_account_option_clean(it: dict) -> str:
        gk = normalize_group_key(it.get("group", "OE_OTHER"))
        mc = get_main_code(gk)
        sub_l = SUBGROUP_LABELS.get(gk, gk)
        badge = mc_badge_lbl.get(mc, f"[{mc}]")
        tot_s = fmt_num(abs(float(it.get("total", 0.0))))
        return f"{badge} {sub_l}  ▸  {it['label']}  ({tot_s} €)"

    with tutorial_spotlight_box("accounts_tools"):
        with st.container(border=True):
            st.markdown("##### Ātrā apakšgrupu un kontu vadība")
            tab_move, tab_merge, tab_new, tab_rename = st.tabs(
                ["1. Pārvietot kontus", "2. Apvienot apakšgrupas", "3. Izveidot jaunu apakšgrupu", "4. Pārdēvēt apakšgrupu"]
            )

            with tab_move:
                mv_f1, mv_f2, mv_f3, mv_f4 = st.columns([1.3, 2.0, 1.4, 0.85], vertical_alignment="bottom")
                with mv_f1:
                    used_sub_names = sorted(
                        {SUBGROUP_LABELS.get(normalize_group_key(it["group"]), it["group"]) for it in all_acc_items},
                        key=lambda x: GROUP_SORT_ORDER.get(LABEL_TO_KEY.get(x, "OE_OTHER"), 50),
                    )
                    filter_src_sub = st.selectbox("1. No kuras grupas izņemt", options=["Visas apakšgrupas"] + used_sub_names, key="mgr_filter_src_sub")

                filtered_items_for_move = [
                    it for it in all_acc_items
                    if filter_src_sub == "Visas apakšgrupas" or SUBGROUP_LABELS.get(normalize_group_key(it["group"]), it["group"]) == filter_src_sub
                ]
                filtered_acc_map = {_format_account_option_clean(it): it["label"] for it in filtered_items_for_move}

                with mv_f2:
                    sel_acc_nice = st.multiselect(
                        f"2. Konti ({len(filtered_acc_map)} pieejami)",
                        options=list(filtered_acc_map.keys()),
                        placeholder="Izvēlieties vienu vai vairākus kontus...",
                        key="mgr_mv_accs",
                    )
                with mv_f3:
                    dest_sub_sel = st.selectbox("3. Uz kuru apakšgrupu pārlikt", options=dest_sub_options, key="mgr_mv_dest")
                with mv_f4:
                    if st.button("Pārvietot", type="primary", use_container_width=True, key="mgr_btn_mv"):
                        if not sel_acc_nice:
                            st.warning("Izvēlieties vismaz vienu kontu.")
                        else:
                            raw_names = [filtered_acc_map[k] for k in sel_acc_nice]
                            dest_key = LABEL_TO_KEY.get(dest_sub_sel, "OE_OTHER")
                            dest_mc = get_main_code(dest_key)
                            src_mcs = {get_main_code(it["group"]) for it in filtered_items_for_move if it["label"] in raw_names}
                            ok_m, msg_m = move_specific_accounts_to_subgroup(raw_names, dest_sub_sel, dest_mc, profile)
                            if ok_m:
                                if any(sm != dest_mc for sm in src_mcs):
                                    st.toast("Lielā TOC grupa (S/TVC/OE) mainīta uz jūsu atbildību — iesakām pārliecināties pie Asistenta.")
                                else:
                                    st.toast(msg_m)
                                st.rerun()

            with tab_merge:
                mg1, mg2, mg3 = st.columns([1.6, 1.6, 1.0], vertical_alignment="bottom")
                with mg1:
                    src_sub_merge = st.selectbox("Apakšgrupa, kuru izņemt / pievienot", options=existing_sub_labels, key="mgr_mrg_src")
                with mg2:
                    tgt_opts_merge = [x for x in existing_sub_labels if x != src_sub_merge] or existing_sub_labels
                    tgt_sub_merge = st.selectbox("Apakšgrupa, kurai pievienot klāt", options=tgt_opts_merge, key="mgr_mrg_tgt")
                with mg3:
                    if st.button("Apvienot grupas", type="primary", use_container_width=True, key="mgr_btn_mrg"):
                        ok_mg, msg_mg = merge_subgroups_everywhere(src_sub_merge, tgt_sub_merge, profile)
                        if ok_mg:
                            st.toast(msg_mg)
                            st.rerun()
                        else:
                            st.error(msg_mg)

            with tab_new:
                all_acc_map_clean = {_format_account_option_clean(it): it["label"] for it in all_acc_items}
                nw1, nw2, nw3, nw4 = st.columns([1.4, 1.3, 1.5, 0.9], vertical_alignment="bottom")
                with nw1:
                    new_sub_name = st.text_input("Jaunās apakšgrupas nosaukums", placeholder="piem., Personāla pasākumi", key="mgr_new_lbl")
                with nw2:
                    new_sub_mc_lbl = st.selectbox("Lielā grupa", options=["Uzturēšanas izmaksas (OE)", "TVC (Pilnībā mainīgās izmaksas)", "S (Ieņēmumi)"], key="mgr_new_mc")
                with nw3:
                    new_sub_accs = st.multiselect("Konti, ko uzreiz ielikt (neobligāti)", options=list(all_acc_map_clean.keys()), placeholder="Var izvēlēties arī vēlāk...", key="mgr_new_accs")
                with nw4:
                    if st.button("Izveidot grupu", type="primary", use_container_width=True, key="mgr_btn_new"):
                        if not new_sub_name.strip():
                            st.warning("Ievadiet jaunās apakšgrupas nosaukumu.")
                        else:
                            mc_code = "S" if new_sub_mc_lbl.startswith("S") else ("TVC" if new_sub_mc_lbl.startswith("TVC") else "OE")
                            raw_accs_for_new = [all_acc_map_clean[k] for k in new_sub_accs]
                            ok_nw, msg_nw = move_specific_accounts_to_subgroup(raw_accs_for_new, new_sub_name.strip(), mc_code, profile)
                            if ok_nw:
                                st.toast(msg_nw)
                                st.rerun()

            with tab_rename:
                rn1, rn2, rn3 = st.columns([1.6, 1.6, 1.0], vertical_alignment="bottom")
                with rn1:
                    old_sub_sel = st.selectbox("Esošā apakšgrupa", options=existing_sub_labels, key="exp_rn_old")
                with rn2:
                    new_sub_inp = st.text_input("Jaunais nosaukums", placeholder="piem., Reklāmas izdevumi", key="exp_rn_new")
                with rn3:
                    if st.button("Pārdēvēt grupu", type="primary", use_container_width=True, key="exp_btn_rn_sub"):
                        if new_sub_inp.strip():
                            ok_rn, msg_rn = rename_subgroup_everywhere(old_sub_sel, new_sub_inp.strip(), profile)
                            if ok_rn:
                                st.toast(msg_rn)
                                st.rerun()
                            else:
                                st.error(msg_rn)

    main_sections = [
        ("S", "S — Ieņēmumi (Sales)", "#FFF200", "#0F172A"),
        ("TVC", "TVC — Pilnībā mainīgās izmaksas", "#C55A11", "#FFFFFF"),
        ("OE", "Uzturēšanas izmaksas (OE)", "#F4B183", "#0F172A"),
    ]
    if show_inv_group:
        main_sections.append(("INV", INVESTMENT_LABEL, "#DBEAFE", "#1E3A8A"))
    main_sections.append(("EXCL", EXCLUDED_LABEL, "#E2E8F0", "#0F172A"))

    for m_code, m_title, bg_hex, fg_hex in main_sections:
        grp_keys_for_main = [k for k, (_, mc) in GROUPS.items() if mc == m_code]
        main_items = [it for it in all_acc_items if normalize_group_key(it.get("group", "")) in grp_keys_for_main]
        main_tot = sum((float(it.get("total", 0.0)) if m_code == "S" else abs(float(it.get("total", 0.0)))) for it in main_items)

        st.markdown(
            f'<div style="background-color:{bg_hex}; color:{fg_hex}; padding:8px 14px; border-radius:8px; '
            f'font-weight:700; font-size:14.5px; margin-top:16px; margin-bottom:8px; border:1px solid rgba(15,23,42,0.25); '
            f'display:flex; justify-content:space-between;">'
            f'<span>{m_title} ({fmt_acc_count_lv(len(main_items))})</span>'
            f'<span>Kopā ({exp_period_span}): {fmt_num(main_tot)} €</span></div>',
            unsafe_allow_html=True,
        )

        if not main_items:
            st.caption("Šajā grupā nav neviena konta.")
            continue

        if m_code == "OE":
            grp_keys_for_main.sort(key=lambda gk: (0 if gk in ("OE_ADMIN_WAGES", "OE_WORKER_WAGES", "DEMO_OE_ADM_W", "DEMO_OE_WRK_W") else 1, GROUP_SORT_ORDER.get(gk, 50)))

        for g_key in grp_keys_for_main:
            g_items = [it for it in main_items if normalize_group_key(it.get("group", "")) == g_key]
            if not g_items:
                continue
            sub_lbl = SUBGROUP_LABELS.get(g_key, g_key)
            sub_tot = sum((float(it.get("total", 0.0)) if m_code == "S" else abs(float(it.get("total", 0.0)))) for it in g_items)

            with st.expander(f"{sub_lbl}  —  {fmt_acc_count_lv(len(g_items))}  |  Kopā: {fmt_num(sub_tot)} €", expanded=False):
                if res_for_exp is not None and sub_lbl in res_for_exp.amounts.index and res_month_cols:
                    sub_m_row = {mc: fmt_num(res_for_exp.amounts.loc[sub_lbl, mc]) for mc in res_month_cols}
                    sub_m_row["KOPĀ"] = fmt_num(res_for_exp.amounts.loc[sub_lbl, res_month_cols].sum())
                    st.caption(f"Apakšgrupas kopsumma pa mēnešiem ({exp_period_span}, €):")
                    st.dataframe(pd.DataFrame([sub_m_row]), use_container_width=True, hide_index=True)

                for it in g_items:
                    acc_id = it["id"]
                    orig_name = it["label"]
                    orig_path = it.get("path") or "Pamatlīmenis"
                    orig_row_num = it.get("row", "—")
                    acc_tot = float(it.get("total", 0.0))
                    m_dict_raw: dict = it.get("months", {})
                    non_zero_cnt = sum(1 for v in m_dict_raw.values() if abs(float(v or 0)) > 1e-4)

                    with st.expander(
                        f"{orig_name}   (PZA rinda #{orig_row_num}  |  Kopā: {fmt_num(acc_tot)} €  |  Aktīvi mēneši: {non_zero_cnt}/{len(m_dict_raw)})",
                        expanded=False,
                    ):
                        inf_c1, inf_c2 = st.columns([2.0, 1.5], vertical_alignment="bottom")
                        with inf_c1:
                            st.markdown(
                                f"**Oriģinālais nosaukums PZA:** `{orig_name}`  \n"
                                f"**Oriģinālā vieta / sadaļa PZA:** `{orig_path}` (rinda **#{orig_row_num}**)  \n"
                                f"**Pašreizējā apakšgrupa:** **{sub_lbl}**"
                            )
                        with inf_c2:
                            all_sub_opts = list(dest_sub_options)
                            if sub_lbl not in all_sub_opts:
                                all_sub_opts.append(sub_lbl)

                            new_sub_choice = st.selectbox(
                                "Pārlikt šo kontu uz citu apakšgrupu",
                                options=all_sub_opts,
                                index=all_sub_opts.index(sub_lbl) if sub_lbl in all_sub_opts else 0,
                                key=f"move_live_{acc_id}",
                            )
                            if new_sub_choice != sub_lbl and new_sub_choice in LABEL_TO_KEY:
                                dest_mc_chk = get_main_code(LABEL_TO_KEY[new_sub_choice])
                                if dest_mc_chk != m_code:
                                    st.caption("Mainīsies lielā TOC grupa (S/TVC/OE) — pārliecinieties pie Asistenta.")
                                if st.button("Pārvietot un pārrēķināt", key=f"btn_mv_{acc_id}", type="primary", use_container_width=True):
                                    ok_mv1, msg_mv1 = move_specific_accounts_to_subgroup([orig_name], new_sub_choice, dest_mc_chk, profile)
                                    if ok_mv1:
                                        st.toast(msg_mv1)
                                        st.rerun()

                        if m_dict_raw:
                            disp_m = {k: fmt_num(float(v)) for k, v in m_dict_raw.items()}
                            disp_m["KOPĀ"] = fmt_num(acc_tot)
                            st.markdown("**Konta nolasītie skaitļi pa mēnešiem PZA failā (€):**")
                            st.dataframe(pd.DataFrame([disp_m]), use_container_width=True, hide_index=True)


# ==============================================================================
# POSMS 4: ATSKAITES UN SIMULĀCIJAS (ARHĪVS)
# ==============================================================================
elif S.nav_page == "archive":
    st.subheader("Saglabātās atskaites un simulācijas")
    st.caption("Pārskatiet, atveriet vai dzēsiet iepriekš saglabātās finanšu atskaites un scenāriju simulācijas.")

    arch_col1, arch_col2 = st.columns(2)
    with arch_col1:
        st.markdown("#### Finanšu atskaites un saglabātās versijas")
        if not fin_reports:
            st.info("Nav saglabātu finanšu atskaišu.")
        else:
            for rep in fin_reports:
                rid = rep["id"]
                is_current = S.get("current_report_id") == rid
                with st.container(border=True):
                    rc1, rc2, rc3 = st.columns([2.2, 1, 0.8], vertical_alignment="center")
                    with rc1:
                        badge = " *(Aktīvā)*" if is_current else ""
                        st.markdown(f"**{rep.get('report_name')}**{badge}")
                        st.caption(f"Periods: {rep.get('periods_label') or '—'} | Saglabāts: {fmt_iso_dt_lv(rep.get('created_at'))}")
                    with rc2:
                        if st.button("Atvērt Pārskatā", key=f"arch_open_f_{rid}", type="primary", use_container_width=True):
                            loaded = profile.load_report(rid)
                            if loaded:
                                loaded_res = LoadedReportResult(
                                    amounts=loaded["amounts"], main=loaded["main"], kpi=loaded["kpi"],
                                    row_kinds=loaded["row_kinds"], reconciliation=loaded["reconciliation"], by_group={},
                                )
                                S.result = apply_custom_row_order_to_result(strip_excluded_rows(loaded_res))
                                S.loaded_report_meta = loaded
                                S.current_report_id = loaded["id"]
                                S.has_unsaved_changes = False
                                for k_clr in ("working_months_active", "working_period_preset", "ov_page_year", "ov_chunk_idx"):
                                    S.pop(k_clr, None)
                                comm_clean, acc_snap = unpack_commentary_and_account_details(loaded.get("commentary"))
                                S.loaded_account_details = acc_snap
                                if comm_clean:
                                    S.commentary = comm_clean
                                else:
                                    S.pop("commentary", None)
                                S.nav_page = "overview"
                                st.rerun()
                    with rc3:
                        if st.button("Dzēst", key=f"arch_del_f_{rid}", use_container_width=True):
                            S.confirm_delete_rep_id = rid

                    if S.get("confirm_delete_rep_id") == rid:
                        st.warning(f"Dzēst atskaiti **{rep.get('report_name')}**?")
                        cd1, cd2 = st.columns(2)
                        with cd1:
                            if st.button("Jā, dzēst", key=f"yes_f_{rid}", type="primary", use_container_width=True):
                                if profile.delete_report(rid):
                                    S.pop("confirm_delete_rep_id", None)
                                    if S.get("current_report_id") == rid:
                                        S.pop("result", None)
                                        S.pop("loaded_report_meta", None)
                                        S.auto_loaded_latest = False
                                    st.rerun()
                        with cd2:
                            if st.button("Atcelt", key=f"no_f_{rid}", use_container_width=True):
                                S.pop("confirm_delete_rep_id", None)
                                st.rerun()

    with arch_col2:
        st.markdown("#### Saglabātās simulācijas")
        if not sim_reports:
            st.info("Nav saglabātu simulāciju.")
        else:
            for srep in sim_reports:
                sid = srep["id"]
                with st.container(border=True):
                    sc1, sc2, sc3 = st.columns([2.2, 1, 0.8], vertical_alignment="center")
                    with sc1:
                        st.markdown(f"**{srep.get('report_name')}**")
                        st.caption(f"Bāzes periods: {srep.get('periods_label') or '—'} | Saglabāts: {fmt_iso_dt_lv(srep.get('created_at'))}")
                    with sc2:
                        if st.button("Atvērt Simulācijā", key=f"arch_open_s_{sid}", type="primary", use_container_width=True):
                            loaded_s = profile.load_report(sid)
                            if loaded_s:
                                loaded_sim_res = LoadedReportResult(
                                    amounts=loaded_s["amounts"], main=loaded_s["main"], kpi=loaded_s["kpi"],
                                    row_kinds=loaded_s["row_kinds"], reconciliation=loaded_s["reconciliation"], by_group={},
                                )
                                S.result = apply_custom_row_order_to_result(strip_excluded_rows(loaded_sim_res))
                                S.loaded_report_meta = loaded_s
                                S.has_unsaved_changes = False
                                try:
                                    sim_state = json.loads(loaded_s.get("commentary") or "{}")
                                    for r_k in loaded_sim_res.amounts.index:
                                        S[f"sim_pct_{r_k}"] = 0.0
                                        S[f"sim_eur_{r_k}"] = 0.0
                                    for k_s, v_s in sim_state.get("pct_changes", {}).items():
                                        S[f"sim_pct_{k_s}"] = float(v_s)
                                    for k_s, v_s in sim_state.get("eur_changes", {}).items():
                                        S[f"sim_eur_{k_s}"] = float(v_s)
                                    S["sim_situation_text"] = str(sim_state.get("situation_description") or "")
                                    if sim_state.get("selected_months"):
                                        S["working_months_active"] = list(sim_state["selected_months"])
                                        S["working_period_preset"] = "Manuāla mēnešu izlase"
                                    np_cfg = sim_state.get("new_product", {})
                                    S["np_enabled"] = bool(np_cfg.get("enabled", False))
                                    S["np_name"] = str(np_cfg.get("name", "Jauns produkts / projekts"))
                                    S["np_s_eur"] = float(np_cfg.get("s_eur", 0.0))
                                    S["np_mat_eur"] = float(np_cfg.get("tvc_mat_eur", 0.0))
                                    S["np_deliv_eur"] = float(np_cfg.get("tvc_deliv_eur", 0.0))
                                    S["sim_ed_ver"] = S.get("sim_ed_ver", 0) + 1
                                except Exception:
                                    pass
                                S.nav_page = "simulation"
                                st.rerun()
                    with sc3:
                        if st.button("Dzēst", key=f"arch_del_s_{sid}", use_container_width=True):
                            S.confirm_delete_sim_id = sid

                    if S.get("confirm_delete_sim_id") == sid:
                        st.warning(f"Dzēst simulāciju **{srep.get('report_name')}**?")
                        cs1, cs2 = st.columns(2)
                        with cs1:
                            if st.button("Jā, dzēst", key=f"yes_s_{sid}", type="primary", use_container_width=True):
                                if profile.delete_report(sid):
                                    S.pop("confirm_delete_sim_id", None)
                                    st.rerun()
                        with cs2:
                            if st.button("Atcelt", key=f"no_s_{sid}", use_container_width=True):
                                S.pop("confirm_delete_sim_id", None)
                                st.rerun()


# ==============================================================================
# POSMS 5: JAUNS PZA / JAUNU MĒNEŠU PIEVIENOŠANA (MAX 3 PZA MĒNESĪ VIENAM ABONEMENTAM)
# ==============================================================================
elif S.nav_page == "ingest":
    st.subheader("Jauna PZA faila ielasīšana vai jaunu mēnešu pievienošana")

    uploads_this_month = count_pza_uploads_this_month(ws_cfg)
    if not S.get("is_admin", False):
        lim_c1, lim_c2 = st.columns([2.6, 1.2], vertical_alignment="center")
        with lim_c1:
            st.caption(
                f"Viens uzņēmuma abonements paredz līdz **{MAX_PZA_PER_MONTH} PZA failu augšupielādēm kalendārajā mēnesī**. "
                + (f"Saglabātā pārbaudītā struktūra: {fmt_acc_count_lv(saved_acc_count)}." if saved_acc_count > 0 else "")
            )
        with lim_c2:
            st.metric("Šomēnes izmantotie PZA", f"{uploads_this_month} / {MAX_PZA_PER_MONTH}")

        if uploads_this_month >= MAX_PZA_PER_MONTH:
            st.error(
                f"Ir sasniegts šī kalendārā mēneša limits (**{MAX_PZA_PER_MONTH} PZA faili mēnesī**). "
                "Ja jums ir nepieciešama papildu ielāde vai vēlaties pievienot vēl vienu uzņēmumu, lūdzu sazinieties ar Klientu atbalstu."
            )
            if st.button("Sazināties ar Klientu atbalstu →", type="primary"):
                S.nav_page = "support"
                st.rerun()
            render_app_footer_disclaimer()
            st.stop()
    elif saved_acc_count > 0:
        st.caption(f"Administratora režīms (bez mēneša limita). Profila pārbaudītā struktūra: {fmt_acc_count_lv(saved_acc_count)}.")

    ignore_memory = st.checkbox(
        "Ignorēt iepriekšējo profilu atmiņu un izvērtēt visus kontus pilnīgi no jauna",
        value=S.get("ignore_mem_flag", False),
        key="ignore_mem_checkbox",
    )
    S.ignore_mem_flag = ignore_memory

    uploaded = st.file_uploader("Augšupielādējiet PZA failu (CSV vai Excel)", type=["csv", "xlsx", "xlsm", "xls"])

    active_file_name = None
    active_file_bytes = None
    if uploaded is not None:
        active_file_name = uploaded.name
        active_file_bytes = uploaded.getvalue()
        S.pop("preloaded_pza_name", None)
        S.pop("preloaded_pza_bytes", None)
    elif S.get("preloaded_pza_bytes") and S.get("preloaded_pza_name"):
        active_file_name = S["preloaded_pza_name"]
        active_file_bytes = S["preloaded_pza_bytes"]
        st.info(f"Ielādēts iesūtītais klienta PZA fails pārbaudei un uzstādīšanai: **{active_file_name}**")

    if active_file_bytes is None or active_file_name is None:
        st.info("Augšupielādējiet PZA failu, lai sāktu strukturēšanu un kontu klasifikāciju.")
        render_app_footer_disclaimer()
        st.stop()

    fid = hashlib.md5(active_file_bytes).hexdigest()
    if S.get("fid") != fid:
        S.fid = fid
        S.grids = load_grids(active_file_name, active_file_bytes)
        for k_clr in ("structure", "analysis", "cls_df", "manual_leaf_overrides", "clarifications_done"):
            S.pop(k_clr, None)

    grids: dict[str, pd.DataFrame] = S.grids

    if "structure" not in S:
        with st.spinner("Nolasa PZA struktūru un atdala pamatkontus no starpsummām..."):
            try:
                sheet = pick_sheet(get_client(), MODEL, grids)
                S.structure = request_structure(get_client(), MODEL, sheet, grids[sheet])
                profile.log_api_usage(1800, 0.012)
            except Exception as e:
                st.error(f"Kļūda: {e}")
                st.stop()

    stc: Structure = S.structure
    try:
        ex = extract_lines(grids[stc.sheet], stc)
        base_analysis = analyze(ex, stc)
        overrides: dict[str, bool] = S.get("manual_leaf_overrides", {})
        if overrides:
            base_leaf_ids = {lf.id for lf in base_analysis.leaves}
            new_leaves = []
            for idx_l, ln in enumerate(base_analysis.ex.lines):
                ln_id = getattr(ln, "id", f"r{ln.row}")
                if stc.result_row is not None and ln.row == stc.result_row:
                    continue
                is_leaf = overrides.get(ln_id, ln_id in base_leaf_ids)
                if is_leaf:
                    new_leaves.append(ln)
            base_analysis.leaves = new_leaves
        S.analysis = base_analysis
    except Exception as e:
        st.error(f"Kļūda datu ielasīšanā: {e}")
        st.stop()

    an = S.analysis
    display_labels = build_display_labels(an.leaves)
    detected_m_labels = [p["label"] for p in an.ex.period_cols if p.get("kind") == "month"] or [p["label"] for p in an.ex.period_cols]
    st.markdown(f'<div class="period-banner-pill">Nolasītais faila periods: {fmt_period_span(detected_m_labels)}</div>', unsafe_allow_html=True)

    with st.expander(f"PZA rindu kontrole (Atrasti {len(an.leaves)} pamatkonti, izlaistas {len(getattr(an, 'subtotals', []))} starpsummas un {len(getattr(an, 'empty_rows', []))} tukšas rindas)"):
        leaf_id_set = {lf.id for lf in an.leaves}
        sub_row_set = set(getattr(an, "subtotals", []))
        empty_row_set = set(getattr(an, "empty_rows", []))
        diag_rows = []
        for idx_l, ln in enumerate(an.ex.lines):
            ln_id = getattr(ln, "id", f"r{getattr(ln, 'row', idx_l)}")
            ln_row = getattr(ln, "row", idx_l)
            is_res = stc.result_row is not None and ln_row == stc.result_row
            first_v, tot_v = _safe_line_stats(getattr(ln, "vals", None))
            if is_res:
                st_txt = "Rezultāta rinda (NP)"
            elif ln_id in leaf_id_set:
                st_txt = "Pamatkonts (iekļauts)"
            elif ln_row in empty_row_set:
                st_txt = "Tukša rinda / virsraksts (izlaists)"
            elif ln_row in sub_row_set:
                st_txt = "Starpsumma / Kopā (izlaists)"
            else:
                st_txt = "Izlaists"
            diag_rows.append(
                {
                    "id": ln_id, "Rinda": ln_row + 1, "Iekļaut kā pamatkontu": (ln_id in leaf_id_set) and not is_res,
                    "Nosaukums": getattr(ln, "label", ""), "Sadaļa": getattr(ln, "path", ""),
                    "1. periods": round(first_v, 2), "Kopā": round(tot_v, 2), "Noteiktais tips": st_txt,
                }
            )
        edited_diag = st.data_editor(
            pd.DataFrame(diag_rows), hide_index=True, use_container_width=True,
            disabled=["id", "Rinda", "Nosaukums", "Sadaļa", "1. periods", "Kopā", "Noteiktais tips"], key="pza_diag_editor",
        )
        if st.button("Saglabāt rindu izmaiņas"):
            new_overrides = {}
            for _, r_d in edited_diag.iterrows():
                inc_now = bool(r_d["Iekļaut kā pamatkontu"])
                was_inc = r_d["id"] in leaf_id_set
                new_overrides[r_d["id"]] = inc_now
                if S.get("is_admin", False) and inc_now != was_inc:
                    record_admin_learning_rule(
                        profile, "row_include" if inc_now else "row_exclude",
                        r_d["Nosaukums"], r_d["Sadaļa"],
                        "iekļauts" if was_inc else "izlaists", "iekļauts" if inc_now else "izlaists",
                    )
            if S.get("is_admin", False):
                save_workspace_cfg(profile, ws_cfg)
            S.manual_leaf_overrides = new_overrides
            S.pop("cls_df", None)
            st.rerun()

    st.markdown("#### 1. Kontu klasifikācija")
    if "cls_df" in S:
        if st.button("Pārlasīt un izvērtēt kontus no jauna"):
            S.pop("cls_df", None)
            S.pop("clarifications_done", None)
            st.rerun()

    if "cls_df" not in S:
        if st.button("Klasificēt kontus", type="primary"):
            if not an.leaves:
                st.warning("Netika atrasts neviens pamatkonts.")
                st.stop()
            with st.spinner("Klasificē pamatkontus (izmantojot profila atmiņu un eksperta mācīšanās bāzi)..."):
                try:
                    known, unknown = ({}, an.leaves) if ignore_memory else profile.lookup(an.leaves)
                    learned_rules = collect_global_admin_learning_rules(admin_store, max_rules=60) if unknown else []
                    items = smart_classify_accounts(get_client(), MODEL, unknown, learning_rules=learned_rules) if unknown else []
                    if unknown:
                        profile.log_api_usage(1500, 0.01)
                    by_id = {i["id"]: i for i in items}
                    rows = []
                    for lf in an.leaves:
                        disp_lbl = display_labels.get(lf.id, lf.label)
                        if lf.id in known:
                            grp = normalize_group_key(known[lf.id]["group"])
                            rows.append(dict(id=lf.id, Konts=lf.label, Displeja_konts=disp_lbl, Sadaļa=getattr(lf, "path", ""), Grupa=grp, Ieņēmums=bool(grp.startswith("S_")), Jautājums=""))
                        else:
                            i = by_id.get(lf.id, {"group": "OE_OTHER", "is_income": False, "question": ""})
                            grp = normalize_group_key(i.get("group", "OE_OTHER"))
                            rows.append(dict(id=lf.id, Konts=lf.label, Displeja_konts=disp_lbl, Sadaļa=getattr(lf, "path", ""), Grupa=grp, Ieņēmums=bool(grp.startswith("S_")), Jautājums=str(i.get("question") or "").strip()))
                    S.cls_df = sort_cls_df(pd.DataFrame(rows))
                    S.editor_v = 0
                    st.rerun()
                except Exception as e:
                    st.error(f"Kļūda klasifikācijā: {e}")
        render_app_footer_disclaimer()
        st.stop()

    cls_df: pd.DataFrame = S.cls_df.copy()
    cls_df["Grupa"] = cls_df["Grupa"].map(normalize_group_key)
    if "Displeja_konts" not in cls_df.columns:
        cls_df["Displeja_konts"] = cls_df["id"].map(lambda x: display_labels.get(x, ""))

    include_inv_cls = bool(active_modules.get("investments", False) or (cls_df["Grupa"] == "INV_CAPEX").any())
    active_main_opts = get_active_main_group_options(include_inv_cls)
    ambiguous_rows = cls_df[cls_df["Jautājums"].astype(str).str.strip() != ""]

    if len(ambiguous_rows) > 0 and not S.get("clarifications_done", False):
        st.subheader("Pozīciju precizēšana (Apakšgrupas izvēle)")
        clarifications: dict[str, tuple[str, bool, str, str, str]] = {}
        for _, r in ambiguous_rows.iterrows():
            row_id = r["id"]
            disp_name = r["Displeja_konts"]
            agent_grp = normalize_group_key(r["Grupa"])
            agent_main_code = get_main_code(agent_grp)
            agent_sub_label = SUBGROUP_LABELS.get(agent_grp, agent_grp)

            with st.container(border=True):
                st.markdown(f"**{disp_name}** *(Ieteikums: `{agent_sub_label}`)*")
                st.caption(r["Jautājums"])
                c_m, c_s = st.columns([1.2, 1.8])
                with c_m:
                    main_opts_map = {"OE": MAIN_GROUP_OPTIONS[2], "TVC": MAIN_GROUP_OPTIONS[1], "S": MAIN_GROUP_OPTIONS[0], "EXCL": MAIN_GROUP_OPTIONS[3]}
                    if include_inv_cls:
                        main_opts_map["INV"] = INVESTMENT_MAIN_OPTION
                    rev_main_map = {v: k for k, v in main_opts_map.items()}
                    m_list = list(main_opts_map.values())
                    sel_m_lbl = st.selectbox("1. Lielā grupa", options=m_list, index=m_list.index(main_opts_map.get(agent_main_code, MAIN_GROUP_OPTIONS[2])), key=f"clar_m_{row_id}")
                    sel_m_code = rev_main_map[sel_m_lbl]
                with c_s:
                    sub_opts = get_subgroups_for_main_code(sel_m_code, include_demo=False)
                    def_sub_idx = sub_opts.index(agent_sub_label) if agent_sub_label in sub_opts else 0
                    sel_sub_lbl = st.selectbox("2. Apakšgrupa", options=sub_opts, index=def_sub_idx, key=f"clar_s_{row_id}")
                    chosen_g_key = LABEL_TO_KEY.get(sel_sub_lbl, MAIN_GROUP_TO_DEFAULT_SUB.get(sel_m_code, "OE_OTHER"))
                    clarifications[row_id] = (chosen_g_key, chosen_g_key.startswith("S_"), r["Konts"], r.get("Sadaļa", ""), agent_grp)

        if st.button("Apstiprināt izvēlētās apakšgrupas", type="primary"):
            for row_id, (new_group, is_inc, raw_lbl, raw_path, ai_old_g) in clarifications.items():
                mask = cls_df["id"] == row_id
                cls_df.loc[mask, "Grupa"] = new_group
                cls_df.loc[mask, "Ieņēmums"] = is_inc
                cls_df.loc[mask, "Jautājums"] = ""
                if S.get("is_admin", False):
                    record_admin_learning_rule(profile, "classification", raw_lbl, raw_path, ai_old_g, new_group)
            if S.get("is_admin", False):
                save_workspace_cfg(profile, ws_cfg)
            S.cls_df = sort_cls_df(cls_df)
            S.clarifications_done = True
            S.editor_v = S.get("editor_v", 0) + 1
            st.rerun()
        render_app_footer_disclaimer()
        st.stop()

    st.markdown("#### Kontu sadalījums pa Lielajām grupām un Apakšgrupām")
    st.markdown(
        '<div class="toc-caution-box">'
        '<b>Uzmanību:</b> Mainot kontu piederību starp lielajām TOC grupām (<b>S</b>, <b>TVC</b>, <b>OE</b>), izmaiņas tiek veiktas uz jūsu pašu atbildību. '
        'Pirms apstiprināšanas pajautājiet <b>THRUVIA Asistentam</b>, vai pozīcija atbilst TOC teorijai.'
        '</div>',
        unsafe_allow_html=True,
    )

    with st.expander("Pievienot jaunu apakšgrupu", expanded=False):
        ac1, ac2, ac3 = st.columns([2, 1.5, 1], vertical_alignment="bottom")
        with ac1:
            new_sub_title = st.text_input("Jaunās apakšgrupas nosaukums", placeholder="piem., Personāla pasākumi")
        with ac2:
            new_sub_parent = st.selectbox("Lielā grupa", options=["Uzturēšanas izmaksas (OE)", "TVC (Pilnībā mainīgās izmaksas)", "S (Ieņēmumi)"])
        with ac3:
            if st.button("Pievienot", use_container_width=True):
                if new_sub_title.strip():
                    clean_lbl = new_sub_title.strip()
                    m_code = "S" if new_sub_parent.startswith("S") else ("TVC" if new_sub_parent.startswith("TVC") else "OE")
                    new_k = f"{m_code}_CUSTOM_{hashlib.md5(clean_lbl.encode()).hexdigest()[:6].upper()}"
                    S.setdefault("custom_subgroups", {})[new_k] = (clean_lbl, m_code)
                    register_custom_subgroup(new_k, clean_lbl, m_code)
                    st.toast(f"Apakšgrupa '{clean_lbl}' pievienota.")
                    st.rerun()

    if include_inv_cls:
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("S (Ieņēmumi)", fmt_acc_count_lv(int(cls_df["Grupa"].str.startswith("S_").sum())))
        c2.metric("TVC (Pilnībā mainīgās)", fmt_acc_count_lv(int(cls_df["Grupa"].str.startswith("TVC").sum())))
        c3.metric("Uzturēšanas izmaksas", fmt_acc_count_lv(int(cls_df["Grupa"].str.startswith("OE_").sum())))
        c4.metric("Investīcijas (I)", fmt_acc_count_lv(int((cls_df["Grupa"] == "INV_CAPEX").sum())))
        c5.metric("Neiekļautie", fmt_acc_count_lv(int((cls_df["Grupa"] == "EXCLUDED").sum())))
    else:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("S (Ieņēmumi)", fmt_acc_count_lv(int(cls_df["Grupa"].str.startswith("S_").sum())))
        c2.metric("TVC (Pilnībā mainīgās)", fmt_acc_count_lv(int(cls_df["Grupa"].str.startswith("TVC").sum())))
        c3.metric("Uzturēšanas izmaksas", fmt_acc_count_lv(int(cls_df["Grupa"].str.startswith("OE_").sum())))
        c4.metric("Neiekļautie", fmt_acc_count_lv(int((cls_df["Grupa"] == "EXCLUDED").sum())))

    cat_sections = [
        ("S", "S (Ieņēmumi)", MAIN_GROUP_OPTIONS[0]),
        ("TVC", "TVC (Pilnībā mainīgās izmaksas)", MAIN_GROUP_OPTIONS[1]),
        ("OE", "Uzturēšanas izmaksas (OE)", MAIN_GROUP_OPTIONS[2]),
    ]
    if include_inv_cls:
        cat_sections.append(("INV", INVESTMENT_LABEL, INVESTMENT_MAIN_OPTION))
    cat_sections.append(("EXCL", EXCLUDED_LABEL, MAIN_GROUP_OPTIONS[3]))

    changed_any = False
    changed_main_group = False
    new_groups_map: dict[str, str] = {}

    for m_code_sec, sec_title, m_cat_str in cat_sections:
        sec_mask = cls_df["Grupa"].map(get_main_code) == m_code_sec
        sec_df = cls_df[sec_mask].copy()
        if sec_df.empty:
            continue

        allowed_subs_sec = get_subgroups_for_main_code(m_code_sec, include_demo=False)
        st.markdown(f"**{sec_title}** ({fmt_acc_count_lv(len(sec_df))})")

        sec_view = pd.DataFrame(
            {
                "id": sec_df["id"].tolist(),
                "Konts": sec_df["Displeja_konts"].tolist(),
                "Lielā grupa": [m_cat_str] * len(sec_df),
                "Apakšgrupa": [
                    SUBGROUP_LABELS.get(normalize_group_key(g), allowed_subs_sec[0])
                    if SUBGROUP_LABELS.get(normalize_group_key(g)) in allowed_subs_sec
                    else allowed_subs_sec[0]
                    for g in sec_df["Grupa"]
                ],
            }
        )
        sec_h = (len(sec_view) + 1) * 35 + 10
        ed_sec = st.data_editor(
            sec_view, hide_index=True, use_container_width=True, height=sec_h, disabled=["id", "Konts"],
            key=f"sec_cls_ed_{m_code_sec}_{S.get('editor_v', 0)}",
            column_config={
                "id": None,
                "Konts": st.column_config.TextColumn("Konta nosaukums", width="large"),
                "Lielā grupa": st.column_config.SelectboxColumn("Lielā grupa", options=active_main_opts, required=True, width="medium"),
                "Apakšgrupa": st.column_config.SelectboxColumn(f"Apakšgrupa ({sec_title})", options=allowed_subs_sec, required=True, width="large"),
            },
        )

        for idx_s in range(len(sec_df)):
            rid_s = sec_df.iloc[idx_s]["id"]
            old_g_s = normalize_group_key(sec_df.iloc[idx_s]["Grupa"])
            old_sub_s = SUBGROUP_LABELS.get(old_g_s, "")
            raw_k_s = sec_df.iloc[idx_s]["Konts"]
            raw_p_s = sec_df.iloc[idx_s].get("Sadaļa", "")

            new_m_s = ed_sec.iloc[idx_s]["Lielā grupa"]
            new_sub_s = ed_sec.iloc[idx_s]["Apakšgrupa"]

            if new_m_s != m_cat_str:
                target_mc = "S" if new_m_s.startswith("S") else ("TVC" if new_m_s.startswith("TVC") else ("INV" if new_m_s.startswith("Investīcijas") else ("EXCL" if new_m_s.startswith(("Izslēgt", "Neiekļaut")) else "OE")))
                new_g_key = MAIN_GROUP_TO_DEFAULT_SUB.get(target_mc, "OE_OTHER")
                new_groups_map[rid_s] = new_g_key
                changed_any = True
                changed_main_group = True
                if S.get("is_admin", False):
                    record_admin_learning_rule(profile, "classification", raw_k_s, raw_p_s, old_g_s, new_g_key)
            elif new_sub_s != old_sub_s and new_sub_s in LABEL_TO_KEY:
                new_g_key = LABEL_TO_KEY[new_sub_s]
                new_groups_map[rid_s] = new_g_key
                changed_any = True
                if S.get("is_admin", False):
                    record_admin_learning_rule(profile, "classification", raw_k_s, raw_p_s, old_g_s, new_g_key)
            else:
                new_groups_map[rid_s] = old_g_s

    if changed_any:
        cls_df["Grupa"] = cls_df["id"].map(lambda x: new_groups_map.get(x, "OE_OTHER"))
        cls_df["Ieņēmums"] = cls_df["Grupa"].str.startswith("S_")
        if S.get("is_admin", False):
            save_workspace_cfg(profile, ws_cfg)
        S.cls_df = sort_cls_df(cls_df)
        S.editor_v = S.get("editor_v", 0) + 1
        if changed_main_group:
            st.toast("Lielā TOC grupa (S/TVC/OE) mainīta uz jūsu atbildību — iesakām pārliecināties pie Asistenta.")
        st.rerun()

    st.markdown("#### 2. Aprēķins un saglabāšana")

    has_existing_to_append = bool(S.get("result") is not None and not is_demo_mode and fin_reports)
    is_admin_pending_review = bool(S.get("is_admin", False) and onboard_status == "PENDING_WAIT")
    ingest_save_mode = "new"

    if has_existing_to_append and not is_admin_pending_review:
        ingest_save_mode_lbl = st.radio(
            "Kā saglabāt šo PZA failu?",
            options=[
                f"Pievienot jaunos mēnešus klāt aktīvajai atskaitei ('{active_rep_label}')",
                "Saglabāt kā pilnīgi jaunu atsevišķu atskaiti",
            ],
            index=0,
            horizontal=True,
            key="ingest_append_or_new_radio",
        )
        ingest_save_mode = "append" if ingest_save_mode_lbl.startswith("Pievienot jaunos") else "new"

    default_rep_name = (
        f"{active_rep_label} (+jauni mēn.)"
        if ingest_save_mode == "append"
        else f"{Path(active_file_name).stem} ({now_riga().strftime('%d.%m.%Y')})"
    )

    run_calc_approve_pay = False
    run_calc_approve_direct = False
    if is_admin_pending_review:
        col_rn, col_btn1, col_btn2, col_btn3 = st.columns([1.4, 1.0, 1.4, 1.0], vertical_alignment="bottom")
        with col_rn:
            report_custom_name = st.text_input("Atskaites nosaukums", value=default_rep_name)
        with col_btn1:
            run_calc_draft = st.button("Saglabāt un pārbaudīt", use_container_width=True)
        with col_btn2:
            run_calc_approve_pay = st.button("Apstiprināt struktūru (Atvērt apmaksai)", type="primary", use_container_width=True)
        with col_btn3:
            run_calc_approve_direct = st.button("Aktivizēt (VIP/apmaksāts)", use_container_width=True)
        run_calc = run_calc_draft or run_calc_approve_pay or run_calc_approve_direct
    else:
        col_rn, col_btn = st.columns([2, 1], vertical_alignment="bottom")
        with col_rn:
            report_custom_name = st.text_input("Atskaites nosaukums", value=default_rep_name)
        with col_btn:
            btn_txt_ing = "Pievienot mēnešus un atvērt Pārskatā" if ingest_save_mode == "append" else "Apstiprināt, saglabāt un atvērt Pārskatā"
            run_calc = st.button(btn_txt_ing, type="primary", use_container_width=True)

    if run_calc:
        cls_sorted = sort_cls_df(cls_df)
        S.cls_df = cls_sorted
        S.editor_v = S.get("editor_v", 0) + 1

        mapping = {
            r["id"]: {"group": normalize_group_key(r["Grupa"]), "is_income": bool(str(r["Grupa"]).startswith("S_"))}
            for _, r in cls_sorted.iterrows()
        }
        pos = next((l.pos for l in an.ex.lines if l.row == stc.result_row), None)
        reported = an.ex.lines[pos].vals if pos is not None else None

        fresh_res = apply_custom_row_order_to_result(compute_toc_with_dynamic_subgroups(an.leaves, mapping, an.ex.period_cols, reported))
        fresh_acc_snapshot = build_account_details_snapshot(an.leaves, cls_sorted, an.ex.period_cols)

        if ingest_save_mode == "append" and S.get("result") is not None:
            res, acc_snapshot, added_m_list = merge_new_months_into_existing_report(
                S.result, fresh_res, S.get("loaded_account_details") or [], fresh_acc_snapshot
            )
            audit_detail = f"Pievienoti jauni mēneši: {', '.join(added_m_list) if added_m_list else 'atjaunināti esošie'}"
        else:
            res = fresh_res
            acc_snapshot = fresh_acc_snapshot
            audit_detail = f"Ielasīts ({len(an.leaves)} konti, {fmt_period_span(detected_m_labels)})"

        S.result = res
        S.has_unsaved_changes = False
        for k_clr in ("working_months_active", "working_period_preset", "ov_page_year", "ov_chunk_idx", "preloaded_pza_name", "preloaded_pza_bytes"):
            S.pop(k_clr, None)

        S.loaded_account_details = acc_snapshot

        if profile.is_connected:
            ok_map, _ = profile.save(an.leaves, mapping)
            packed_init_comm = pack_commentary_with_account_details("", acc_snapshot)
            res_m_cols_save = [c for c in res.amounts.columns if not ("KOPĀ" in str(c).upper() or "AVG" in str(c).upper() or "YTD" in str(c).upper())]
            ok_rep, rep_id = profile.save_report(
                report_name=report_custom_name.strip() or default_rep_name,
                file_name=active_file_name,
                res_obj=res,
                commentary=packed_init_comm,
            )
            profile.log_api_usage(0, 0.0)
            append_audit_event(profile, "PZA atskaite", report_custom_name.strip() or default_rep_name, "—", audit_detail)
            if not S.get("is_admin", False):
                record_pza_upload_event(profile, ws_cfg, active_file_name)
                update_company_onboarding_status(admin_store, S.active_profile, mark_activity=True)
            S.current_report_id = rep_id
            S.loaded_report_meta = {
                "id": rep_id,
                "report_name": report_custom_name.strip() or default_rep_name,
                "file_name": active_file_name,
                "periods_label": fmt_period_span(res_m_cols_save),
            }
            if ok_map and ok_rep:
                st.toast("Atskaite un kontu struktūra saglabāta.")

        S.pop("commentary", None)
        if run_calc_approve_pay:
            finalize_admin_pza_approval(S.active_profile, profile, direct_activate=False)
        elif run_calc_approve_direct:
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
# POSMS 7: UZSTĀDĪJUMI UN ABONEMENTS
# ==============================================================================
elif S.nav_page == "settings":
    st.subheader(f"Uzstādījumi un Abonements ({S.active_profile})")

    with st.container(border=True):
        st.markdown("#### 1. Profila informācija")
        pi1, pi2, pi3, pi4 = st.columns(4)
        pi1.metric("Uzņēmums / Profils", S.active_profile)
        pi2.metric("Saglabātie konti", saved_acc_count)
        pi3.metric("Finanšu atskaites", len(fin_reports))
        pi4.metric("Šomēnes pievienotie PZA", f"{count_pza_uploads_this_month(ws_cfg)} / {MAX_PZA_PER_MONTH}")

    with st.container(border=True):
        st.markdown("#### 2. Abonements un apmaksa")
        st.markdown(f"**Pašreizējais statuss:** `{sub_info['label']}`")
        st.markdown(f"**PZA uzstādīšanas statuss:** `{ONBOARD_LABELS_LV.get(onboard_status, onboard_status)}`")
        if sub_info["code"] == "TRIAL" and sub_info.get("demo_end_str"):
            st.info(
                f"5 dienu bezmaksas Demo piekļuvē atlikušas: **{sub_info['time_left_str']}** (līdz **{sub_info['demo_end_str']}**).  \n"
                f"Pēc jūsu PZA struktūras apstiprināšanas: uzstādīšana **{billing_cfg['setup_fee_eur']} €** + mēneša abonements **{billing_cfg['monthly_price_eur']} €/mēn.**"
            )
        else:
            st.caption(
                f"THRUVIA mēneša abonements: **{billing_cfg['monthly_price_eur']} €/mēn.** (automātiska karšu apmaksa caur Stripe, atceļams jebkurā brīdī)."
            )

        ab_c1, ab_c2, _ = st.columns([1.4, 1.4, 1.2])
        with ab_c1:
            if billing_cfg["stripe_checkout_url"]:
                chk_url = billing_cfg["stripe_checkout_url"]
                if S.get("company_email") and "prefilled_email" not in chk_url:
                    sep = "&" if "?" in chk_url else "?"
                    chk_url = f"{chk_url}{sep}prefilled_email={S['company_email']}"
                st.link_button("Aktivizēt mēneša abonementu", chk_url, type="primary", use_container_width=True)
            else:
                st.button(f"Aktivizēt abonementu ({billing_cfg['monthly_price_eur']} €/mēn.)", disabled=True, use_container_width=True)
        with ab_c2:
            if billing_cfg["stripe_portal_url"]:
                st.link_button("Pārvaldīt vai atcelt abonementu", billing_cfg["stripe_portal_url"], use_container_width=True)
            else:
                st.caption(f"Abonementa izmaiņām vai rēķiniem rakstiet: **{billing_cfg['support_email']}**")

    with st.container(border=True):
        st.markdown("#### 3. Finanšu gada sākums")
        st.caption("Nosaka, kurā datumā uzkrājošie rādītāji sāk jaunu finanšu gadu.")
        fy_c1, fy_c2, _ = st.columns([1, 1.5, 2.5])
        with fy_c1:
            selected_fy_day = st.selectbox("Diena", options=list(range(1, 32)), index=int(S.get("fy_start_day", 1)) - 1)
        with fy_c2:
            selected_fy_month = st.selectbox(
                "Mēnesis", options=list(MONTH_NAMES_LV.keys()), format_func=lambda m: MONTH_NAMES_LV[m],
                index=list(MONTH_NAMES_LV.keys()).index(S.get("fy_start_month", 1)),
            )
        S.fy_start_day = selected_fy_day
        S.fy_start_month = selected_fy_month

    with st.container(border=True):
        st.markdown("#### 4. Paroles maiņa")
        pw_c1, pw_c2, pw_c3 = st.columns([1.5, 1.5, 1], vertical_alignment="bottom")
        with pw_c1:
            new_pw1 = st.text_input("Jaunā parole", type="password", key="set_new_pw1")
        with pw_c2:
            new_pw2 = st.text_input("Jaunā parole atkārtoti", type="password", key="set_new_pw2")
        with pw_c3:
            if st.button("Saglabāt jaunu paroli", use_container_width=True):
                if not new_pw1.strip():
                    st.warning("Ievadiet jauno paroli.")
                elif new_pw1 != new_pw2:
                    st.error("Paroles nesakrīt.")
                else:
                    all_c = admin_store.list_all_companies_admin()
                    cur_c = next((c for c in all_c if c["company_name"] == S.active_profile), {})
                    ok_pw, msg_pw = admin_store.create_or_update_company_admin(
                        company_name=S.active_profile, password=new_pw1.strip(), monthly_limit=10000,
                        is_active=bool(cur_c.get("is_active", True)), notes=str(cur_c.get("notes", "")), reset_usage=False,
                    )
                    if ok_pw:
                        st.success("Parole veiksmīgi nomainīta.")
                    else:
                        st.error(msg_pw)

    with st.expander("Juridiskie noteikumi, Privātuma politika (VDAR) un Atbildības ierobežojums"):
        render_legal_documents_tabs()


# ==============================================================================
# POSMS 8: IZMAIŅU VĒSTURE
# ==============================================================================
elif S.nav_page == "audit_log":
    ah1, ah2 = st.columns([3.8, 1.0], vertical_alignment="center")
    with ah1:
        st.subheader(f"Izmaiņu vēsture ({S.active_profile})")
        st.caption("Pārskatāms žurnāls par visām veiktajām izmaiņām Ventiļu limitos, Noliktavas atlikumos, Investīcijās, Kontu struktūrā un Moduļu iestatījumos.")
    with ah2:
        if st.button("← Atpakaļ uz Pārskatu", use_container_width=True, key="audit_back_ov"):
            S.nav_page = "overview"
            st.rerun()

    audit_entries: list[dict] = ws_cfg.get("audit_log", []) or []

    if not audit_entries:
        st.info("Izmaiņu vēsture pašlaik ir tukša.")
    else:
        all_secs = sorted({str(e.get("section") or "Cits") for e in audit_entries})
        af1, af2, af3 = st.columns([1.3, 1.8, 0.9], vertical_alignment="bottom")
        with af1:
            sel_sec_f = st.selectbox("Filtrs pēc sadaļas", options=["Visas sadaļas"] + all_secs, key="aud_sec_filter")
        with af2:
            aud_search = st.text_input("Meklēt vēsturē", placeholder="Pozīcija, lietotājs, mēnesis vai piezīme...", key="aud_search_in")

        filtered_aud = []
        for e in audit_entries:
            if sel_sec_f != "Visas sadaļas" and str(e.get("section") or "") != sel_sec_f:
                continue
            if aud_search.strip():
                q_l = aud_search.strip().lower()
                hay = f"{e.get('ts','')} {e.get('actor','')} {e.get('section','')} {e.get('item','')} {e.get('old','')} {e.get('new','')} {e.get('note','')}".lower()
                if q_l not in hay:
                    continue
            filtered_aud.append(e)

        if not filtered_aud:
            st.info("Nav ierakstu, kas atbilst izvēlētajam filtram.")
        else:
            aud_df = pd.DataFrame(
                [
                    {
                        "Datums un laiks": e.get("ts", "—"), "Kas mainīja": e.get("actor", "—"),
                        "Sadaļa": e.get("section", "—"), "Pozīcija / Objekts": e.get("item", "—"),
                        "Iepriekšējā vērtība": e.get("old", "—"), "Jaunā vērtība": e.get("new", "—"),
                        "Piezīme": e.get("note", ""),
                    }
                    for e in filtered_aud
                ]
            )
            with af3:
                st.download_button(
                    "CSV eksports",
                    aud_df.to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"THRUVIA_izmainu_vesture_{date.today().isoformat()}.csv",
                    mime="text/csv",
                    use_container_width=True,
                )
            st.dataframe(aud_df, use_container_width=True, hide_index=True)


# ==============================================================================
# POSMS 9: KLIENTU ATBALSTS (SŪDZĪBAS UN SAZIŅA AR IZSTRĀDĀTĀJU)
# ==============================================================================
elif S.nav_page == "support":
    sh1, sh2 = st.columns([3.8, 1.0], vertical_alignment="center")
    with sh1:
        st.subheader("Klientu atbalsts un saziņa ar izstrādātāju")
        st.caption(
            f"Iesniedziet sūdzību, tehnisku jautājumu vai ieteikumu uzlabojumam tieši THRUVIA komandai (e-pasts: **{billing_cfg['support_email']}**)."
        )
    with sh2:
        if st.button("← Atpakaļ uz Pārskatu", use_container_width=True, key="sup_back_ov"):
            S.nav_page = "overview"
            st.rerun()

    sup_l, sup_r = st.columns([1.6, 1.4], vertical_alignment="top")
    with sup_l:
        with st.container(border=True):
            st.markdown("#### Nosūtīt ziņojumu vai sūdzību")
            with st.form("client_support_form", clear_on_submit=True):
                sup_cat = st.selectbox(
                    "Pieteikuma veids",
                    options=[
                        "Tehniska problēma / kļūda",
                        "Sūdzība",
                        "Jautājums par PZA vai TOC klasifikāciju",
                        "Ieteikums aplikācijas uzlabojumam",
                        "Abonements, rēķini vai PZA limits",
                    ],
                )
                sup_email = st.text_input("Jūsu e-pasts atbildei *", value=S.get("company_email", ""), placeholder="vards@uznemums.lv")
                sup_subj = st.text_input("Tēma *", placeholder="Īss problēmas vai jautājuma apraksts")
                sup_msg = st.text_area(
                    "Apraksts *",
                    placeholder="Aprakstiet situāciju, sadaļu vai sūdzību pēc iespējas precīzāk...",
                    height=140,
                )
                sup_submit = st.form_submit_button("Nosūtīt pieteikumu →", type="primary", use_container_width=True)

                if sup_submit:
                    if not sup_subj.strip() or not sup_msg.strip():
                        st.error("Lūdzu aizpildiet tēmu un aprakstu.")
                    elif "@" not in sup_email:
                        st.error("Lūdzu norādiet derīgu e-pasta adresi atbildei.")
                    else:
                        tk_new = {
                            "id": f"tk_{int(now_riga().timestamp() * 1000)}",
                            "ts": now_riga().strftime("%d.%m.%Y. %H:%M"),
                            "company": S.active_profile,
                            "contact": S.get("company_contact", ""),
                            "email": sup_email.strip(),
                            "category": sup_cat,
                            "subject": sup_subj.strip(),
                            "message": sup_msg.strip(),
                            "status": "Jauns",
                        }
                        ws_cfg.setdefault("support_tickets", []).insert(0, tk_new)
                        S.force_save_support_in_demo = True
                        save_workspace_cfg(profile, ws_cfg)
                        S.force_save_support_in_demo = False
                        _, mail_info = send_support_ticket_email(
                            S.active_profile, S.get("company_contact", ""), sup_email.strip(),
                            sup_cat, sup_subj.strip(), sup_msg.strip(), billing_cfg,
                        )
                        st.success(mail_info)
                        st.rerun()

    with sup_r:
        with st.container(border=True):
            st.markdown("#### Jūsu iesniegtie pieteikumi")
            my_tickets = ws_cfg.get("support_tickets", []) or []
            if not my_tickets:
                st.caption("Jums vēl nav iesniegtu atbalsta pieteikumu.")
            else:
                for tk in my_tickets[:15]:
                    st.markdown(f"**[{tk.get('category')}] {tk.get('subject')}** — `{tk.get('status', 'Jauns')}`")
                    st.caption(f"{tk.get('ts', '—')} | {tk.get('message', '')[:180]}")
                    st.markdown("---")

        with st.container(border=True):
            st.markdown("#### Tiešā saziņa")
            st.markdown(
                f"**{LEGAL_PROVIDER_DETAILS['company']}**  \n"
                f"E-pasts atbalstam un sūdzībām: `{billing_cfg['support_email']}`  \n"
                "Atbildes laiks darba dienās parasti ir 1 darba dienas laikā."
            )


# ------------------------------------------------------------------ JURIDISKĀ KĀJENE VISĀS LAPĀS
render_app_footer_disclaimer()

# === BEIDZAS 3/3 DAĻA (FAILA BEIGAS) ===
