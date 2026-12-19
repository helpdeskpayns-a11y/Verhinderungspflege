import base64
import calendar
import ctypes
import hashlib
import hmac
import io
import json
import math
import os
import re
import secrets
import sys
import tempfile
import unicodedata
import urllib.error
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from concurrent.futures import Future
from copy import deepcopy
from csv import writer
from datetime import datetime, timedelta
from html import escape
from pathlib import Path
from threading import Thread
from ctypes import wintypes
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image as PILImage
from PIL import ImageTk
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.graphics.charts.piecharts import Pie
from reportlab.graphics.shapes import Drawing, String
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image as PlatypusImage, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import billing_2027
from diagnostics import Diagnostics
from project_storage import ProjectChangedError, UNCHECKED, project_revision, replace_project
from insurer_directory import GKV_DIRECTORY_DATE, OFFICIAL_INSURER_HOMEPAGES

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
MONTHS = {
    "Jan.": "Januar",
    "Feb.": "Februar",
    "März": "März",
    "Apr.": "April",
    "Mai": "Mai",
    "Jun.": "Juni",
    "Jul.": "Juli",
    "Aug.": "August",
    "Sep.": "September",
    "Okt.": "Oktober",
    "Nov.": "November",
    "Dez.": "Dezember",
}
REASON_OPTIONS = ["Sonstige Gründe", "Krankheit", "Urlaub"]
RELATIONSHIP_OPTIONS = ["verwandt / verschwägert bis 2. Grad", "Nicht verwandt / verschwägert"]
RESIDENCE_OPTIONS = ["lebt nicht im selben Haushalt", "lebt im selben Haushalt"]
YES_NO_OPTIONS = ["Ja", "Nein"]
ENTRY_STATUS_BILLABLE = "Abrechnung"
ENTRY_STATUS_HOSPITAL = "Krankenhaus"
ENTRY_STATUS_CONFLICT = "Konflikt"
ENTRY_STATUS_OPTIONS = [ENTRY_STATUS_BILLABLE, ENTRY_STATUS_HOSPITAL]
SUPPORTED_HEALTH_INSURANCES = sorted(OFFICIAL_INSURER_HOMEPAGES, key=str.casefold)
THEME_MODES = {"light": "Hell", "dark": "Dunkel", "win11_beta": "Hell"}
UI_FONT = "{Segoe UI} 10"
UI_FONT_BOLD = "{Segoe UI} 10 bold"
UI_FONT_SMALL = "{Segoe UI} 8"
UI_FONT_SMALL_BOLD = "{Segoe UI} 7 bold"
UI_FONT_MEDIUM_BOLD = "{Segoe UI} 9 bold"
UI_FONT_LARGE_BOLD = "{Segoe UI} 12 bold"
UI_FONT_SECTION = "{Segoe UI Semibold} 11"
UI_FONT_PAGE = "{Segoe UI Semibold} 13"
UI_FONT_TITLE = "{Segoe UI Semibold} 18"
CARE_DEPENDENT_FIELDS = [
    ("name", "Name"),
    ("insurance_number", "Versichertennummer"),
    ("health_insurance", "Krankenkasse"),
    ("birth_date", "Geburtsdatum (TT.MM.JJJJ)"),
    ("care_level", "Pflegegrad (Pflichtfeld)"),
    ("street", "Straße"),
    ("house_number", "Hausnummer"),
    ("postal_code", "PLZ"),
    ("city", "Ort"),
    ("bank", "Bank"),
    ("bic", "BIC"),
    ("iban", "IBAN"),
]
MONTH_NUMBER_BY_NAME = {unicodedata.normalize("NFC", name): index for index, name in enumerate(MONTHS.values(), start=1)}
GERMAN_WEEKDAYS = ["Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag", "Sonntag"]
GERMAN_MONTH_NAMES = {
    1: "Januar",
    2: "Februar",
    3: "März",
    4: "April",
    5: "Mai",
    6: "Juni",
    7: "Juli",
    8: "August",
    9: "September",
    10: "Oktober",
    11: "November",
    12: "Dezember",
}
APP_VERSION = "2.0.12"
SUPPORT_EMAIL = "helpdesk@payns.info"
APP_PUBLISHER = "Christian Payns"
APP_SLUG = "VerhinderungspflegeDesktop"
PROTECTED_PROJECT_FORMAT = "vhp-dpapi-v1"
GITHUB_REPOSITORY = "helpdeskpayns-a11y/Verhinderungspflege"
GITHUB_RELEASES_URL = f"https://github.com/{GITHUB_REPOSITORY}/releases"
GITHUB_LATEST_RELEASE_API = f"https://api.github.com/repos/{GITHUB_REPOSITORY}/releases/latest"
BARMER_APPLICATION_URL = "https://www.barmer.de/unsere-leistungen/pflege/verhinderungspflege-1003716"
VIVIDA_APPLICATION_PDF_URL = "https://www.vividabkk.de/fileadmin/user_upload/Privatkunden/Service/PDF/Antrag_auf_Verhinderungspflege_2026_bf.pdf"
NOVITAS_APPLICATION_PDF_URL = "https://www.novitas-bkk.de/_daten/dokumente/online_geschaeftstelle/nov_verhinderungspflege.pdf"


def num(value):
    try:
        return float(str(value).replace(",", "."))
    except Exception:
        return 0.0


def excel_date(value):
    return (datetime(1899, 12, 30) + timedelta(days=num(value))).strftime("%d.%m.%Y")


def split_street_house(text):
    value = (text or "").strip()
    if not value:
        return "", ""
    parts = value.rsplit(" ", 1)
    if len(parts) == 2 and any(ch.isdigit() for ch in parts[1]):
        return parts[0], parts[1]
    return value, ""


def split_postal_city(text):
    value = (text or "").strip()
    if not value:
        return "", ""
    parts = value.split(" ", 1)
    if len(parts) == 2 and parts[0].isdigit():
        return parts[0], parts[1]
    return "", value


def version_tuple(value):
    text = str(value or "").strip()
    if text.lower().startswith("v"):
        text = text[1:]
    parts = []
    for piece in text.split("."):
        match = re.search(r"\d+", piece)
        parts.append(int(match.group(0)) if match else 0)
    while len(parts) < 3:
        parts.append(0)
    return tuple(parts[:3])


def version_label(value):
    text = str(value or "").strip()
    if text.lower().startswith("v"):
        text = text[1:]
    return text or APP_VERSION


def build_insurer_registry():
    registry = {}
    for insurer in SUPPORTED_HEALTH_INSURANCES:
        homepage = OFFICIAL_INSURER_HOMEPAGES.get(insurer, "")
        registry[insurer.casefold()] = {
            "label": insurer,
            "mode": "homepage_external_with_draft",
            "summary": "Offizielle Kassen-Homepage plus interner Entwurf",
            "detail": (
                "Für diese Krankenkasse ist die offizielle Homepage aus der aktuellen GKV-Liste hinterlegt. "
                "Wenn dort kein direktes Formular genutzt werden soll, kann die App zusätzlich einen internen Entwurf mit den bereits gepflegten Daten erstellen."
            ),
            "source_name": "Offizielle Krankenkassen-Homepage laut GKV-Spitzenverband",
            "source_url": homepage,
        }

    registry["barmer"].update(
        {
            "summary": "BARMER-Formulare und interner Antragsentwurf",
            "detail": "Die BARMER stellt den offiziellen Antrag und die Musterrechnung bereit.",
            "source_name": "BARMER – Verhinderungspflege",
            "source_url": BARMER_APPLICATION_URL,
        }
    )
    registry["vivida bkk"] = {
        "label": "vivida bkk",
        "mode": "app_special_pdf",
        "summary": "Kassenspezifischer App-Antrag verfügbar",
        "detail": "Für vivida bkk erzeugt die App bereits einen eigenen PDF-Antrag auf Basis der recherchierten Vorlage.",
        "source_name": "vivida BKK Antrag auf Verhinderungspflege",
        "source_url": VIVIDA_APPLICATION_PDF_URL,
    }
    registry["novitas bkk"] = {
        "label": "novitas bkk",
        "mode": "app_special_pdf",
        "summary": "Kassenspezifischer App-Antrag verfügbar",
        "detail": "Für novitas bkk erzeugt die App bereits einen eigenen PDF-Antrag auf Basis der recherchierten Vorlage.",
        "source_name": "novitas bkk Antrag auf Verhinderungspflege",
        "source_url": NOVITAS_APPLICATION_PDF_URL,
    }
    return registry


INSURER_REGISTRY = build_insurer_registry()
SPECIAL_APPLICATION_CONFIGS = {}
for _key, _config in SPECIAL_APPLICATION_CONFIGS.items():
    if _key in INSURER_REGISTRY:
        INSURER_REGISTRY[_key] = {
            "label": INSURER_REGISTRY[_key]["label"],
            "mode": "app_special_pdf",
            "summary": "Kassenspezifischer App-Antrag verfügbar",
            "detail": "Für diese Krankenkasse erzeugt die App einen spezialisierten PDF-Antrag auf Basis der recherchierten Vorlage.",
            "source_name": _config["source_name"],
            "source_url": _config["source_url"],
        }


def base_template():
    return {
        "year": datetime.now().year,
        "insured_person": "",
        "insurance_number": "",
        "care_person": "",
        "replacement_person": "",
        "reason": "",
        "relationship": "",
        "residence": "",
        "home_care_last_6_months": "",
        "short_term_care_transfer": 0.0,
        "annual_budget": 3539.0,
        "annual_days_limit": 56.0,
        "hourly_limit": 8.0,
        "hourly_wage": 0.0,
        "retention_until": "",
        "retention_note": "",
        "privacy_notice_date": "",
        "consent_data_processing": False,
        "consent_data_transfer": False,
        "consent_pdf_documentation": False,
        "consent_signature_date": "",
        "consent_representative": "",
        "privacy_review_note": "",
        "privacy_review_at": "",
    }


def months_template():
    return {name: [] for name in MONTHS.values()}


def month_entry_template():
    return {
        "date": "",
        "budget_hours": 0.0,
        "budget_cost": 0.0,
        "extra_hours": 0.0,
        "extra_cost": 0.0,
        "absence_hours": 0.0,
        "status": ENTRY_STATUS_BILLABLE,
    }


def normalize_month_entry(entry):
    normalized = month_entry_template()
    normalized.update(entry or {})
    status = (normalized.get("status", ENTRY_STATUS_BILLABLE) or ENTRY_STATUS_BILLABLE).strip()
    if status not in ENTRY_STATUS_OPTIONS:
        status = ENTRY_STATUS_BILLABLE
    normalized["status"] = status
    normalized["date"] = str(normalized.get("date", "")).strip()
    for key in ("budget_hours", "budget_cost", "extra_hours", "extra_cost", "absence_hours"):
        normalized[key] = num(normalized.get(key, 0))
    if status == ENTRY_STATUS_HOSPITAL:
        normalized["budget_hours"] = 0.0
        normalized["budget_cost"] = 0.0
        normalized["extra_hours"] = 0.0
        normalized["extra_cost"] = 0.0
        normalized["absence_hours"] = 0.0
    return normalized


def normalize_months(months):
    normalized_months = months_template()
    for month_name in MONTHS.values():
        normalized_months[month_name] = [normalize_month_entry(row) for row in months.get(month_name, [])]
    return normalized_months


def customer_record_template(name="", insurance_number=""):
    base = base_template()
    base["insured_person"] = name
    base["insurance_number"] = insurance_number
    return {"base": base, "months": months_template()}


def customer_key(name, insurance_number=""):
    return (insurance_number or name or "kunde").strip()


def customer_year_key(name, insurance_number="", year=None):
    person_key = customer_key(name, insurance_number)
    resolved_year = int(num(year) or datetime.now().year)
    return f"{person_key}|{resolved_year}"


def bool_value(value):
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        return value.strip().lower() in ("1", "true", "ja", "yes", "on")
    return bool(value)


def safe_filename_part(value):
    normalized = unicodedata.normalize("NFC", (value or "").strip())
    cleaned = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in normalized)
    cleaned = cleaned.strip("_")
    return cleaned or "kunde"


def resource_path(relative_path):
    base_path = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_path / relative_path


class DATA_BLOB(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_byte)),
    ]


def _blob_from_bytes(value):
    raw = bytes(value or b"")
    if raw:
        buffer = ctypes.create_string_buffer(raw)
        blob = DATA_BLOB(len(raw), ctypes.cast(buffer, ctypes.POINTER(ctypes.c_byte)))
    else:
        buffer = None
        blob = DATA_BLOB(0, None)
    return blob, buffer


def _bytes_from_blob(blob):
    if not blob.cbData or not blob.pbData:
        return b""
    return ctypes.string_at(blob.pbData, blob.cbData)


def windows_protect_bytes(value):
    if os.name != "nt":
        raise OSError("Geschützte Projektdateien werden nur unter Windows unterstützt.")
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    in_blob, _buffer = _blob_from_bytes(value)
    out_blob = DATA_BLOB()
    flags = 0x01
    ok = crypt32.CryptProtectData(
        ctypes.byref(in_blob),
        None,
        None,
        None,
        None,
        flags,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise ctypes.WinError()
    try:
        return _bytes_from_blob(out_blob)
    finally:
        kernel32.LocalFree(out_blob.pbData)


def windows_unprotect_bytes(value):
    if os.name != "nt":
        raise OSError("Geschützte Projektdateien werden nur unter Windows unterstützt.")
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    in_blob, _buffer = _blob_from_bytes(value)
    out_blob = DATA_BLOB()
    flags = 0x01
    ok = crypt32.CryptUnprotectData(
        ctypes.byref(in_blob),
        None,
        None,
        None,
        None,
        flags,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise ctypes.WinError()
    try:
        return _bytes_from_blob(out_blob)
    finally:
        kernel32.LocalFree(out_blob.pbData)


def new_data():
    return {
        "meta": {"source": ""},
        "base": base_template(),
        "replacement_people": [],
        "insured_people": [],
        "care_dependent_people": [],
        "months": months_template(),
        "customers": {},
        "current_customer_id": "",
    }


def option_values(current_value, defaults):
    values = list(defaults)
    current = (current_value or "").strip()
    if current and current not in values:
        values.append(current)
    return values


def normalize_data(data):
    result = new_data()
    result["meta"].update(data.get("meta", {}))

    for person in data.get("replacement_people", []):
        street = person.get("street", "")
        city = person.get("city", "")
        street_name, house_number = split_street_house(street)
        postal_code, city_name = split_postal_city(city)
        result["replacement_people"].append(
            {
                "name": person.get("name", ""),
                "street": person.get("street", "") if person.get("house_number") else street_name,
                "house_number": person.get("house_number", house_number),
                "postal_code": person.get("postal_code", postal_code),
                "city": person.get("city", "") if person.get("postal_code") else city_name,
                "signature_name": person.get("signature_name", ""),
                "signature_data": person.get("signature_data", ""),
            }
        )

    for person in data.get("insured_people", []):
        result["insured_people"].append(
            {
                "name": person.get("name", ""),
                "street": person.get("street", ""),
                "house_number": person.get("house_number", ""),
                "postal_code": person.get("postal_code", ""),
                "city": person.get("city", ""),
            }
        )

    insured_by_name = {person.get("name", "").strip(): person for person in result["insured_people"] if person.get("name", "").strip()}
    for person in data.get("care_dependent_people", []):
        ref_person = insured_by_name.get(person.get("name", "").strip(), {})
        result["care_dependent_people"].append(
            {
                "name": person.get("name", ""),
                "insurance_number": person.get("insurance_number", ""),
                "health_insurance": person.get("health_insurance", ""),
                "birth_date": person.get("birth_date", ""),
                "care_level": person.get("care_level", ""),
                "street": person.get("street", "") or ref_person.get("street", ""),
                "house_number": person.get("house_number", "") or ref_person.get("house_number", ""),
                "postal_code": person.get("postal_code", "") or ref_person.get("postal_code", ""),
                "city": person.get("city", "") or ref_person.get("city", ""),
                "bank": person.get("bank", ""),
                "bic": person.get("bic", ""),
                "iban": person.get("iban", ""),
                "account_owner_is_different": bool_value(person.get("account_owner_is_different", False)) or bool((person.get("account_owner", "") or "").strip()),
                "account_owner": person.get("account_owner", "") or "",
            }
        )

    if not result["care_dependent_people"]:
        for person in data.get("insured_people", []):
            if person.get("insurance_number") or person.get("care_level"):
                result["care_dependent_people"].append(
                    {
                        "name": person.get("name", ""),
                        "insurance_number": person.get("insurance_number", ""),
                        "health_insurance": person.get("health_insurance", ""),
                        "birth_date": person.get("birth_date", ""),
                        "care_level": person.get("care_level", ""),
                        "street": person.get("street", ""),
                        "house_number": person.get("house_number", ""),
                        "postal_code": person.get("postal_code", ""),
                        "city": person.get("city", ""),
                        "bank": person.get("bank", ""),
                        "bic": person.get("bic", ""),
                        "iban": person.get("iban", ""),
                        "account_owner_is_different": bool_value(person.get("account_owner_is_different", False)) or bool((person.get("account_owner", "") or "").strip()),
                        "account_owner": person.get("account_owner", "") or "",
                    }
                )

    raw_customers = data.get("customers", {})
    if raw_customers:
        for raw_customer_id, raw_customer in raw_customers.items():
            base = base_template()
            base.update(raw_customer.get("base", {}))
            months = normalize_months(raw_customer.get("months", {}))
            cid = customer_year_key(base.get("insured_person", ""), base.get("insurance_number", ""), base.get("year", datetime.now().year))
            result["customers"][cid] = {"base": base, "months": months}
    else:
        legacy_base = base_template()
        legacy_base.update(data.get("base", {}))
        legacy_months = normalize_months(data.get("months", {}))
        legacy_id = customer_year_key(legacy_base.get("insured_person", ""), legacy_base.get("insurance_number", ""), legacy_base.get("year", datetime.now().year))
        result["customers"][legacy_id] = {"base": legacy_base, "months": legacy_months}

    for person in result["care_dependent_people"]:
        cid = customer_year_key(person.get("name", ""), person.get("insurance_number", ""), datetime.now().year)
        if cid not in result["customers"]:
            result["customers"][cid] = customer_record_template(person.get("name", ""), person.get("insurance_number", ""))
            result["customers"][cid]["base"]["year"] = datetime.now().year
        else:
            result["customers"][cid]["base"]["insured_person"] = person.get("name", "")
            if person.get("insurance_number", ""):
                result["customers"][cid]["base"]["insurance_number"] = person.get("insurance_number", "")

    if not result["customers"]:
        fallback_id = customer_year_key("", "", datetime.now().year)
        result["customers"][fallback_id] = customer_record_template()
        result["customers"][fallback_id]["base"]["year"] = datetime.now().year

    requested_current = data.get("current_customer_id", "")
    result["current_customer_id"] = requested_current if requested_current in result["customers"] else next(iter(result["customers"]))
    current = result["customers"][result["current_customer_id"]]
    result["base"] = deepcopy(current["base"])
    result["months"] = deepcopy(current["months"])

    return result


def read_xlsm(path):
    with zipfile.ZipFile(path) as zf:
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iterfind(".//m:t", NS)))

        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        relmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
        sheets = {}
        for sheet in wb.find("m:sheets", NS):
            name = sheet.attrib["name"]
            rid = sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = relmap[rid]
            spath = target if target.startswith("xl/") else f"xl/{target}"
            root = ET.fromstring(zf.read(spath))
            cells = {}
            for c in root.findall(".//m:c", NS):
                ref = c.attrib.get("r", "")
                t = c.attrib.get("t")
                v = c.find("m:v", NS)
                if t == "s" and v is not None and v.text is not None:
                    cells[ref] = shared[int(v.text)]
                elif t == "inlineStr":
                    cells[ref] = "".join(n.text or "" for n in c.iterfind(".//m:t", NS))
                elif v is not None and v.text is not None:
                    cells[ref] = v.text
            sheets[name] = cells
    return sheets


def import_workbook(path):
    sheets = read_xlsm(path)
    data = new_data()
    data["meta"]["source"] = str(path)
    base = sheets.get("Basiseingaben", {})
    lst = sheets.get("Listen", {})
    data["base"].update(
        {
            "year": int(num(base.get("E3", datetime.now().year))),
            "insured_person": base.get("E6", ""),
            "insurance_number": base.get("G6", ""),
            "care_person": base.get("G8", ""),
            "replacement_person": base.get("E8", "") or base.get("G8", ""),
            "reason": base.get("G12", ""),
            "relationship": base.get("E14", ""),
            "residence": base.get("E15", ""),
            "home_care_last_6_months": "",
            "short_term_care_transfer": 0.0,
            "annual_budget": 3539.0,
            "annual_days_limit": 56.0,
            "hourly_limit": 8.0,
            "hourly_wage": num(base.get("E17", 0)),
        }
    )
    for r in range(15, 25):
        if lst.get(f"A{r}", ""):
            street, house_number = split_street_house(lst.get(f"B{r}", ""))
            postal_code, city = split_postal_city(lst.get(f"C{r}", ""))
            data["replacement_people"].append(
                {
                    "name": lst.get(f"A{r}", ""),
                    "street": street,
                    "house_number": house_number,
                    "postal_code": postal_code,
                    "city": city,
                }
            )
    for r in range(26, 36):
        if lst.get(f"A{r}", ""):
            data["care_dependent_people"].append(
                {
                    "name": lst.get(f"A{r}", ""),
                    "insurance_number": lst.get(f"B{r}", ""),
                    "health_insurance": "",
                    "birth_date": "",
                    "care_level": lst.get(f"C{r}", ""),
                    "street": "",
                    "house_number": "",
                    "postal_code": "",
                    "city": "",
                    "bank": "",
                    "bic": "",
                    "iban": "",
                    "account_owner_is_different": False,
                    "account_owner": "",
                }
            )
    for sheet_name, month_name in MONTHS.items():
        cells = sheets.get(sheet_name, {})
        for r in range(13, 45):
            if not cells.get(f"D{r}"):
                continue
            row = {
                "date": excel_date(cells[f"D{r}"]),
                "budget_hours": num(cells.get(f"E{r}", 0)),
                "budget_cost": num(cells.get(f"F{r}", 0)),
                "extra_hours": num(cells.get(f"G{r}", 0)),
                "extra_cost": num(cells.get(f"H{r}", 0)),
                "absence_hours": num(cells.get(f"I{r}", 0)),
                "status": ENTRY_STATUS_BILLABLE,
            }
            if any(row[k] for k in ("budget_hours", "budget_cost", "extra_hours", "extra_cost", "absence_hours")):
                data["months"][month_name].append(normalize_month_entry(row))
    return data


def prepare_modal_window(window, parent, focus_widget=None, use_grab=False):
    window.transient(parent)
    window.update_idletasks()
    width = max(window.winfo_reqwidth(), 420)
    height = max(window.winfo_reqheight(), 220)

    try:
        parent.update_idletasks()
        parent_width = max(parent.winfo_width(), parent.winfo_reqwidth())
        parent_height = max(parent.winfo_height(), parent.winfo_reqheight())
        parent_x = parent.winfo_rootx()
        parent_y = parent.winfo_rooty()
        x = parent_x + max((parent_width - width) // 2, 0)
        y = parent_y + max((parent_height - height) // 2, 0)
    except Exception:
        screen_width = window.winfo_screenwidth()
        screen_height = window.winfo_screenheight()
        x = max((screen_width - width) // 2, 0)
        y = max((screen_height - height) // 2, 0)

    window.geometry(f"{width}x{height}+{x}+{y}")
    window.minsize(320, 180)
    window.lift(parent)
    window.after_idle(lambda: window.winfo_exists() and window.lift())
    if use_grab:
        window.grab_set()
    target = focus_widget or window
    window.after_idle(lambda: target.winfo_exists() and target.focus_set())


def build_dialog_shell(window, title_text, subtitle="", wraplength=560):
    host = ttk.Frame(window, style="DialogHost.TFrame", padding=18)
    host.pack(fill="both", expand=True)

    card = ttk.Frame(host, style="Card.TFrame", padding=(18, 16))
    card.pack(fill="both", expand=True)

    ttk.Label(card, text=title_text, style="DialogTitle.TLabel").pack(anchor="w")
    if subtitle:
        ttk.Label(
            card,
            text=subtitle,
            style="MutedWrap.TLabel",
            wraplength=wraplength,
            justify="left",
        ).pack(anchor="w", pady=(6, 12))

    body = ttk.Frame(card, style="Card.TFrame")
    body.pack(fill="both", expand=True)
    return card, body


def dialog_grid_position(index):
    row = index // 2
    column_offset = 0 if index % 2 == 0 else 2
    return row, column_offset


def configure_two_column_form(frame):
    frame.columnconfigure(1, weight=1)
    frame.columnconfigure(3, weight=1)


class Dialog(tk.Toplevel):
    def __init__(self, parent, title, fields, initial=None):
        super().__init__(parent)
        self.title(title)
        self.resizable(True, True)
        self.result = None
        self.vars = {}
        initial = initial or {}
        _, frame = build_dialog_shell(self, title, "Bitte die gewünschten Werte prüfen und anschließend speichern.")
        for i, (key, label) in enumerate(fields):
            row, column_offset = dialog_grid_position(i)
            ttk.Label(frame, text=label).grid(row=row, column=column_offset, sticky="w", padx=(0, 8), pady=4)
            self.vars[key] = tk.StringVar(value=initial.get(key, ""))
            ttk.Entry(frame, textvariable=self.vars[key], width=36).grid(row=row, column=column_offset + 1, sticky="ew", pady=4, padx=(0, 12 if column_offset == 0 else 0))
        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=math.ceil(len(fields) / 2), column=0, columnspan=4, sticky="e", pady=(10, 0))
        ttk.Button(bar, text="Speichern", command=self.save, style="Primary.TButton").pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Abbrechen", command=self.destroy, style="Soft.TButton").pack(side="left")
        configure_two_column_form(frame)
        prepare_modal_window(self, parent)

    def save(self):
        self.result = {k: v.get().strip() for k, v in self.vars.items()}
        self.destroy()


class EntryDialog(Dialog):
    def __init__(self, parent, hourly_wage, initial=None):
        fields = [
            ("date", "Datum (TT.MM.JJJJ)"),
            ("budget_hours", "Jahresbudget Stunden"),
            ("extra_hours", "Zusatzbudget Stunden"),
            ("absence_hours", "Abwesenheit Stunden"),
            ("budget_cost", "Jahresbudget Kosten"),
            ("extra_cost", "Zusatzbudget Kosten"),
        ]
        super().__init__(parent, "Monatseintrag", fields, initial or {})
        self.hourly_wage = hourly_wage
        for key in ("budget_hours", "extra_hours"):
            for child in self.winfo_children():
                pass

    def save(self):
        try:
            datetime.strptime(self.vars["date"].get().strip(), "%d.%m.%Y")
        except ValueError:
            messagebox.showerror("Ungültiges Datum", "Bitte das Datum im Format TT.MM.JJJJ eingeben.", parent=self)
            return
        budget_hours = num(self.vars["budget_hours"].get())
        extra_hours = num(self.vars["extra_hours"].get())
        budget_cost = num(self.vars["budget_cost"].get()) or (budget_hours * self.hourly_wage)
        extra_cost = num(self.vars["extra_cost"].get()) or (extra_hours * self.hourly_wage)
        self.result = {
            "date": self.vars["date"].get().strip(),
            "budget_hours": budget_hours,
            "budget_cost": budget_cost,
            "extra_hours": extra_hours,
            "extra_cost": extra_cost,
            "absence_hours": num(self.vars["absence_hours"].get()),
        }
        self.destroy()


class SettingsDialog(Dialog):
    def __init__(self, parent, initial=None, automatic_budget=False):
        rows = [("hourly_wage", "Stundenlohn in EUR")]
        if not automatic_budget:
            rows.append(("annual_budget", "Jahresbudget Verhinderungspflege in EUR"))
        rows.extend([("annual_days_limit", "Maximale Tage pro Kalenderjahr"), ("hourly_limit", "Stunden-Grenze pro Tag")])
        super().__init__(
            parent,
            "Einstellungen",
            rows,
            initial or {},
        )

    def save(self):
        self.result = {
            "hourly_wage": num(self.vars["hourly_wage"].get()),
            "annual_days_limit": num(self.vars["annual_days_limit"].get()),
            "hourly_limit": num(self.vars["hourly_limit"].get()),
        }
        if "annual_budget" in self.vars:
            self.result["annual_budget"] = num(self.vars["annual_budget"].get())
        self.destroy()


class CareDependentDialog(tk.Toplevel):
    def __init__(self, parent, initial=None):
        super().__init__(parent)
        self.title("Pflegebedürftige Person")
        self.result = None
        self.resizable(True, True)
        initial = initial or {}
        self.vars = {}

        _, frame = build_dialog_shell(
            self,
            "Pflegebedürftige Person",
            "Hier werden die Stammdaten für die pflegebedürftige Person gepflegt. Diese Angaben werden auch für Anträge und PDF-Ausgaben verwendet.",
            wraplength=620,
        )
        for index, (key, label) in enumerate(CARE_DEPENDENT_FIELDS):
            row, column_offset = dialog_grid_position(index)
            ttk.Label(frame, text=label).grid(row=row, column=column_offset, sticky="w", padx=(0, 8), pady=4)
            value = initial.get(key, "")
            if key == "care_level":
                value = str(billing_2027.care_grade(value) or "")
            self.vars[key] = tk.StringVar(value=value)
            if key == "health_insurance":
                widget = ttk.Combobox(
                    frame,
                    textvariable=self.vars[key],
                    values=SUPPORTED_HEALTH_INSURANCES,
                    state="normal",
                    width=34,
                )
            elif key == "care_level":
                widget = ttk.Combobox(frame, textvariable=self.vars[key], values=("1", "2", "3", "4", "5"), state="readonly", width=12)
            else:
                widget = ttk.Entry(frame, textvariable=self.vars[key], width=36)
            widget.grid(row=row, column=column_offset + 1, sticky="ew", pady=4, padx=(0, 12 if column_offset == 0 else 0))

        account_row = math.ceil(len(CARE_DEPENDENT_FIELDS) / 2)
        account_owner = str(initial.get("account_owner", "") or "")
        account_owner_is_different = bool_value(initial.get("account_owner_is_different", False)) or bool(account_owner.strip())
        self.account_owner_different_var = tk.BooleanVar(value=account_owner_is_different)
        self.account_owner_var = tk.StringVar(value=account_owner)
        self.account_owner_records = {}
        self.account_owner_check = ttk.Checkbutton(
            frame,
            text="Abweichender Kontoinhaber",
            variable=self.account_owner_different_var,
            command=self.update_account_owner_state,
            style="Card.TCheckbutton",
        )
        self.account_owner_check.grid(row=account_row, column=0, columnspan=2, sticky="w", pady=(8, 4))
        ttk.Label(frame, text="Kontoinhaber").grid(row=account_row, column=2, sticky="w", padx=(0, 8), pady=(8, 4))
        self.account_owner_combo = ttk.Combobox(
            frame,
            textvariable=self.account_owner_var,
            values=self.account_owner_options(parent, initial.get("name", "")),
            width=34,
        )
        self.account_owner_combo.grid(row=account_row, column=3, sticky="ew", pady=(8, 4))
        self.account_owner_combo.bind("<<ComboboxSelected>>", lambda _event: self.apply_account_owner_bank_defaults())
        self.update_account_owner_state()

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=account_row + 1, column=0, columnspan=4, sticky="e", pady=(10, 0))
        ttk.Button(bar, text="Speichern", command=self.save, style="Primary.TButton").pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Abbrechen", command=self.destroy, style="Soft.TButton").pack(side="left")
        configure_two_column_form(frame)
        prepare_modal_window(self, parent)

    def account_owner_options(self, parent, current_name):
        current_name = (current_name or "").strip()
        names = []
        seen = set()
        data = getattr(parent, "data", {})
        for people_key in ("insured_people", "replacement_people", "care_dependent_people"):
            for person in data.get(people_key, []):
                name = person.get("name", "").strip()
                if not name or name == current_name or name in seen:
                    continue
                names.append(name)
                seen.add(name)
                self.account_owner_records[name] = person
        return option_values(self.account_owner_var.get(), names)

    def update_account_owner_state(self):
        state = "normal" if self.account_owner_different_var.get() else "disabled"
        self.account_owner_combo.configure(state=state)

    def apply_account_owner_bank_defaults(self):
        selected = self.account_owner_var.get().strip()
        person = self.account_owner_records.get(selected, {})
        for key in ("bank", "bic", "iban"):
            value = (person.get(key, "") or "").strip()
            if not self.vars[key].get().strip() and value:
                self.vars[key].set(value)

    def save(self):
        if billing_2027.care_grade(self.vars["care_level"].get()) is None:
            messagebox.showwarning("Pflegegrad fehlt", "Bitte wähle den Pflegegrad der pflegebedürftigen Person aus.", parent=self)
            return
        birth_date = self.vars["birth_date"].get().strip()
        if birth_date:
            try:
                datetime.strptime(birth_date, "%d.%m.%Y")
            except ValueError:
                messagebox.showerror("Pflegebedürftige Person", "Bitte das Geburtsdatum im Format TT.MM.JJJJ eingeben.", parent=self)
                return
        account_owner_is_different = self.account_owner_different_var.get()
        account_owner = self.account_owner_var.get().strip()
        if account_owner_is_different and not account_owner:
            messagebox.showerror("Pflegebedürftige Person", "Bitte einen abweichenden Kontoinhaber auswählen oder eintragen.", parent=self)
            return
        if account_owner_is_different:
            self.apply_account_owner_bank_defaults()
        self.result = {key: var.get().strip() for key, var in self.vars.items()}
        self.result["account_owner_is_different"] = bool(account_owner_is_different)
        self.result["account_owner"] = account_owner if account_owner_is_different else ""
        self.destroy()


class ApplicationFormDialog(tk.Toplevel):
    def __init__(self, parent, insurer_label, specs, initial=None):
        super().__init__(parent)
        self.title(f"Antrag ausfüllen - {insurer_label}")
        self.result = None
        self.resizable(True, True)
        self.specs = specs
        self.vars = {}

        _, frame = build_dialog_shell(
            self,
            f"Antrag ausfüllen - {insurer_label}",
            f"Die bekannten Daten für {insurer_label} sind bereits eingetragen. Bitte den Rest ergänzen und anschließend die PDF erstellen.",
            wraplength=620,
        )

        initial = initial or {}
        for index, spec in enumerate(specs):
            row, column_offset = dialog_grid_position(index)
            key = spec["key"]
            ttk.Label(frame, text=spec["label"]).grid(row=row, column=column_offset, sticky="w", padx=(0, 8), pady=4)
            self.vars[key] = tk.StringVar(value=initial.get(key, spec.get("default", "")))
            if spec.get("type") == "combo":
                widget = ttk.Combobox(frame, textvariable=self.vars[key], values=spec.get("options", []), state="readonly", width=34)
            else:
                widget = ttk.Entry(frame, textvariable=self.vars[key], width=36)
                if spec.get("readonly"):
                    widget.configure(state="readonly")
            widget.grid(row=row, column=column_offset + 1, sticky="ew", pady=4, padx=(0, 12 if column_offset == 0 else 0))

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=math.ceil(len(specs) / 2), column=0, columnspan=4, sticky="e", pady=(12, 0))
        ttk.Button(bar, text="PDF erstellen", command=self.save, style="Primary.TButton").pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Abbrechen", command=self.destroy, style="Soft.TButton").pack(side="left")
        configure_two_column_form(frame)
        prepare_modal_window(self, parent)

    def save(self):
        result = {}
        missing = []
        for spec in self.specs:
            key = spec["key"]
            value = self.vars[key].get().strip()
            if spec.get("required") and not value:
                missing.append(spec["label"])
            if value and spec.get("date"):
                try:
                    datetime.strptime(value, "%d.%m.%Y")
                except ValueError:
                    messagebox.showerror("Antrag", f"Bitte {spec['label']} im Format TT.MM.JJJJ eingeben.", parent=self)
                    return
            result[key] = value
        if missing:
            messagebox.showwarning("Antrag", "Bitte fülle noch diese Felder aus:\n- " + "\n- ".join(missing), parent=self)
            return
        self.result = result
        self.destroy()


class SecuritySettingsDialog(tk.Toplevel):
    def __init__(self, parent, initial=None):
        super().__init__(parent)
        self.title("Zugangsschutz")
        self.resizable(True, True)
        self.result = None
        initial = initial or {}

        _, frame = build_dialog_shell(
            self,
            "Zugangsschutz",
            "Hier legst du PIN-Schutz und automatische Sperre für die App fest.",
        )

        self.enabled_var = tk.BooleanVar(value=bool(initial.get("startup_protection", False)))
        self.timeout_var = tk.StringVar(value=str(int(num(initial.get("idle_timeout_minutes", 15)) or 15)))
        self.pin_var = tk.StringVar()
        self.pin_repeat_var = tk.StringVar()

        ttk.Checkbutton(frame, text="PIN-Schutz beim Start aktivieren", variable=self.enabled_var, style="Card.TCheckbutton").grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 8))
        ttk.Label(frame, text="Neue PIN").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(frame, textvariable=self.pin_var, width=24, show="*").grid(row=1, column=1, sticky="ew", pady=4, padx=(0, 12))
        ttk.Label(frame, text="PIN wiederholen").grid(row=1, column=2, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(frame, textvariable=self.pin_repeat_var, width=24, show="*").grid(row=1, column=3, sticky="ew", pady=4)
        ttk.Label(frame, text="Automatische Sperre nach Minuten").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(frame, textvariable=self.timeout_var, width=12).grid(row=2, column=1, sticky="w", pady=4)
        ttk.Label(
            frame,
            text="Leer gelassene PIN-Felder behalten die bisherige PIN bei. Zum Abschalten den Haken entfernen.",
            wraplength=360,
            justify="left",
        ).grid(row=3, column=0, columnspan=4, sticky="w", pady=(8, 0))

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=4, column=0, columnspan=4, sticky="e", pady=(12, 0))
        ttk.Button(bar, text="Speichern", command=self.save, style="Primary.TButton").pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Abbrechen", command=self.destroy, style="Soft.TButton").pack(side="left")
        configure_two_column_form(frame)
        prepare_modal_window(self, parent)

    def save(self):
        pin = self.pin_var.get().strip()
        pin_repeat = self.pin_repeat_var.get().strip()
        timeout_minutes = int(num(self.timeout_var.get()) or 0)
        if timeout_minutes < 1:
            messagebox.showerror("Zugangsschutz", "Bitte mindestens 1 Minute für die automatische Sperre angeben.", parent=self)
            return
        if pin or pin_repeat:
            if len(pin) < 4:
                messagebox.showerror("Zugangsschutz", "Die PIN muss mindestens 4 Zeichen lang sein.", parent=self)
                return
            if pin != pin_repeat:
                messagebox.showerror("Zugangsschutz", "Die beiden PIN-Eingaben stimmen nicht überein.", parent=self)
                return
        self.result = {
            "startup_protection": self.enabled_var.get(),
            "idle_timeout_minutes": timeout_minutes,
            "new_pin": pin,
        }
        self.destroy()


class LockDialog(tk.Toplevel):
    def __init__(self, parent, title, message, allow_cancel=False):
        super().__init__(parent)
        self.title(title)
        self.resizable(True, True)
        self.result = None
        self.allow_cancel = allow_cancel
        self.pin_var = tk.StringVar()

        _, frame = build_dialog_shell(self, title, message, wraplength=420)
        ttk.Label(frame, text="PIN").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=(10, 4))
        entry = ttk.Entry(frame, textvariable=self.pin_var, width=24, show="*")
        entry.grid(row=0, column=1, sticky="ew", pady=(10, 4))
        entry.focus_set()

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=1, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(bar, text="Entsperren", command=self.confirm, style="Primary.TButton").pack(side="left", padx=(0, 8))
        if allow_cancel:
            ttk.Button(bar, text="Abbrechen", command=self.destroy, style="Soft.TButton").pack(side="left")
        frame.columnconfigure(1, weight=1)
        self.bind("<Return>", lambda _event: self.confirm())
        self.protocol("WM_DELETE_WINDOW", self.destroy if allow_cancel else self.block_close)
        prepare_modal_window(self, parent, entry, use_grab=True)

    def block_close(self):
        pass

    def confirm(self):
        self.result = self.pin_var.get()
        self.destroy()


class UpdateDialog(tk.Toplevel):
    def __init__(self, parent, summary, release_notes):
        super().__init__(parent)
        self.title("Update verfügbar")
        self.result = False

        _, frame = build_dialog_shell(self, "Update verfügbar", summary, wraplength=480)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)
        ttk.Label(frame, text="Änderungen in dieser Version").grid(row=0, column=0, sticky="w")
        notes = tk.Text(frame, width=64, height=12, wrap="word", font=UI_FONT)
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=notes.yview)
        notes.configure(yscrollcommand=scrollbar.set)
        notes.grid(row=1, column=0, sticky="nsew", pady=(4, 8))
        scrollbar.grid(row=1, column=1, sticky="ns", pady=(4, 8))
        notes.insert("1.0", release_notes)
        notes.configure(state="disabled")
        ttk.Label(
            frame,
            text="Zur Installation die App schließen und das heruntergeladene Setup ausführen.",
            wraplength=480,
        ).grid(row=2, column=0, columnspan=2, sticky="w")

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=3, column=0, columnspan=2, sticky="e", pady=(12, 0))
        later = ttk.Button(bar, text="Später", command=self.destroy, style="Soft.TButton")
        later.pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Update herunterladen", command=self.accept, style="Primary.TButton").pack(side="left")
        self.bind("<Escape>", lambda _event: self.destroy())
        prepare_modal_window(self, parent, later, use_grab=True)

    def accept(self):
        self.result = True
        self.destroy()


class RetentionDialog(Dialog):
    def __init__(self, parent, initial=None):
        super().__init__(
            parent,
            "Löschfrist pro Kunde",
            [
                ("retention_until", "Löschdatum (TT.MM.JJJJ)"),
                ("retention_note", "Hinweis / Zweck"),
            ],
            initial or {},
        )

    def save(self):
        retention_until = self.vars["retention_until"].get().strip()
        if retention_until:
            try:
                datetime.strptime(retention_until, "%d.%m.%Y")
            except ValueError:
                messagebox.showerror("Löschfrist", "Bitte das Löschdatum im Format TT.MM.JJJJ eingeben.", parent=self)
                return
        self.result = {
            "retention_until": retention_until,
            "retention_note": self.vars["retention_note"].get().strip(),
        }
        self.destroy()


class PrivacyConsentDialog(tk.Toplevel):
    def __init__(self, parent, initial=None):
        super().__init__(parent)
        self.title("Einwilligungen & Datenschutzprüfung")
        self.result = None
        self.resizable(True, True)
        initial = initial or {}
        self.notice_date_var = tk.StringVar(value=initial.get("privacy_notice_date", ""))
        self.signature_date_var = tk.StringVar(value=initial.get("consent_signature_date", ""))
        self.representative_var = tk.StringVar(value=initial.get("consent_representative", ""))
        self.review_note_var = tk.StringVar(value=initial.get("privacy_review_note", ""))
        self.processing_var = tk.BooleanVar(value=bool_value(initial.get("consent_data_processing", False)))
        self.transfer_var = tk.BooleanVar(value=bool_value(initial.get("consent_data_transfer", False)))
        self.pdf_var = tk.BooleanVar(value=bool_value(initial.get("consent_pdf_documentation", False)))

        _, frame = build_dialog_shell(
            self,
            "Einwilligungen & Datenschutzprüfung",
            "Hier wird pro Kunde dokumentiert, ob Hinweise, Einwilligungen, Datenweitergabe und PDF-Dokumentation geprüft wurden.",
            wraplength=640,
        )
        fields = [
            ("Datenschutzhinweise erhalten am", self.notice_date_var),
            ("Unterschrift / Bestätigung am", self.signature_date_var),
            ("Bevollmächtigte Person", self.representative_var),
            ("Interner Prüfvermerk", self.review_note_var),
        ]
        for row, (label, variable) in enumerate(fields):
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
            ttk.Entry(frame, textvariable=variable, width=44).grid(row=row, column=1, sticky="ew", pady=4)

        check_row = len(fields)
        checks = [
            ("Einwilligung zur Datenverarbeitung liegt vor", self.processing_var),
            ("Einwilligung zur Datenweitergabe an Pflegekasse/Bevollmächtigte liegt vor", self.transfer_var),
            ("PDF-Dokumentation und Ablagehinweise wurden erklärt", self.pdf_var),
        ]
        for offset, (label, variable) in enumerate(checks):
            ttk.Checkbutton(frame, text=label, variable=variable, style="Card.TCheckbutton").grid(
                row=check_row + offset,
                column=0,
                columnspan=2,
                sticky="w",
                pady=(6 if offset == 0 else 2, 2),
            )

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=check_row + len(checks), column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(bar, text="Speichern", command=self.save, style="Primary.TButton").pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Abbrechen", command=self.destroy, style="Soft.TButton").pack(side="left")
        frame.columnconfigure(1, weight=1)
        prepare_modal_window(self, parent)

    def validate_date(self, value, label):
        if not value:
            return True
        try:
            datetime.strptime(value, "%d.%m.%Y")
            return True
        except ValueError:
            messagebox.showerror("Datenschutzprüfung", f"Bitte '{label}' im Format TT.MM.JJJJ eingeben.", parent=self)
            return False

    def save(self):
        notice_date = self.notice_date_var.get().strip()
        signature_date = self.signature_date_var.get().strip()
        if not self.validate_date(notice_date, "Datenschutzhinweise erhalten am"):
            return
        if not self.validate_date(signature_date, "Unterschrift / Bestätigung am"):
            return
        self.result = {
            "privacy_notice_date": notice_date,
            "consent_data_processing": bool(self.processing_var.get()),
            "consent_data_transfer": bool(self.transfer_var.get()),
            "consent_pdf_documentation": bool(self.pdf_var.get()),
            "consent_signature_date": signature_date,
            "consent_representative": self.representative_var.get().strip(),
            "privacy_review_note": self.review_note_var.get().strip(),
            "privacy_review_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
        }
        self.destroy()


class DatePickerDialog(tk.Toplevel):
    def __init__(self, parent, initial_date=None):
        super().__init__(parent)
        self.title("Datum wählen")
        self.resizable(True, True)
        self.result = None

        if initial_date:
            try:
                current = datetime.strptime(initial_date, "%d.%m.%Y")
            except ValueError:
                current = datetime.now()
        else:
            current = datetime.now()

        self.year = current.year
        self.month = current.month

        _, frame = build_dialog_shell(self, "Datum wählen", "Bitte den gewünschten Kalendertag auswählen.")

        header = ttk.Frame(frame, style="Card.TFrame")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Button(header, text="<", width=3, command=self.prev_month, style="Soft.TButton").pack(side="left")
        self.title_var = tk.StringVar()
        ttk.Label(header, textvariable=self.title_var, width=18, anchor="center", style="SectionTitle.TLabel").pack(side="left", padx=8)
        ttk.Button(header, text=">", width=3, command=self.next_month, style="Soft.TButton").pack(side="left")

        self.calendar_frame = ttk.Frame(frame, style="Card.TFrame")
        self.calendar_frame.grid(row=1, column=0)
        self.render_calendar()

        prepare_modal_window(self, parent)

    def render_calendar(self):
        for child in self.calendar_frame.winfo_children():
            child.destroy()

        month_names = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember"]
        self.title_var.set(f"{month_names[self.month - 1]} {self.year}")

        for col, name in enumerate(["Mo", "Di", "Mi", "Do", "Fr", "Sa", "So"]):
            ttk.Label(self.calendar_frame, text=name, width=4, anchor="center").grid(row=0, column=col, pady=(0, 4))

        for row_index, week in enumerate(calendar.monthcalendar(self.year, self.month), start=1):
            for col_index, day in enumerate(week):
                if day == 0:
                    ttk.Label(self.calendar_frame, text="", width=4).grid(row=row_index, column=col_index, padx=1, pady=1)
                else:
                    ttk.Button(self.calendar_frame, text=str(day), width=4, command=lambda d=day: self.select_day(d), style="Calendar.TButton").grid(row=row_index, column=col_index, padx=1, pady=1)

    def prev_month(self):
        if self.month == 1:
            self.month = 12
            self.year -= 1
        else:
            self.month -= 1
        self.render_calendar()

    def next_month(self):
        if self.month == 12:
            self.month = 1
            self.year += 1
        else:
            self.month += 1
        self.render_calendar()

    def select_day(self, day):
        self.result = f"{day:02d}.{self.month:02d}.{self.year}"
        self.destroy()


class CompactEntryDialog(tk.Toplevel):
    def __init__(self, parent, hourly_wage, initial=None):
        super().__init__(parent)
        self.title("Monatseintrag")
        self.resizable(True, True)
        self.result = None
        self.hourly_wage = hourly_wage
        initial = normalize_month_entry(initial or {})

        inferred_hours = num(initial.get("absence_hours", 0)) or num(initial.get("budget_hours", 0)) or num(initial.get("extra_hours", 0))
        self.date_var = tk.StringVar(value=initial.get("date", ""))
        self.hours_var = tk.StringVar(value=f"{inferred_hours:.2f}".rstrip("0").rstrip("."))
        self.status_var = tk.StringVar(value=initial.get("status", ENTRY_STATUS_BILLABLE))
        self.info_var = tk.StringVar()

        _, frame = build_dialog_shell(
            self,
            "Monatseintrag",
            "Es bleiben nur die wirklich wichtigen Angaben sichtbar. Krankenhaus-Tage sperren die Abrechnung automatisch.",
            wraplength=500,
        )

        ttk.Label(frame, text="Datum").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        date_row = ttk.Frame(frame, style="Card.TFrame")
        date_row.grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Entry(date_row, textvariable=self.date_var, width=18).pack(side="left")
        ttk.Button(date_row, text="Kalender", command=self.pick_date, style="Soft.TButton").pack(side="left", padx=(8, 0))

        ttk.Label(frame, text="Tagesstatus").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        status_box = ttk.Combobox(frame, textvariable=self.status_var, values=ENTRY_STATUS_OPTIONS, state="readonly", width=18)
        status_box.grid(row=1, column=1, sticky="w", pady=4)
        status_box.bind("<<ComboboxSelected>>", lambda _event: self.on_status_change())

        ttk.Label(frame, text="Abwesenheit Stunden").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=4)
        self.hours_entry = ttk.Entry(frame, textvariable=self.hours_var, width=18)
        self.hours_entry.grid(row=2, column=1, sticky="w", pady=4)

        ttk.Label(frame, textvariable=self.info_var, style="MutedWrap.TLabel", wraplength=420, justify="left").grid(row=3, column=0, columnspan=2, sticky="w", pady=(8, 0))

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=4, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(bar, text="Speichern", command=self.save, style="Primary.TButton").pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Abbrechen", command=self.destroy, style="Soft.TButton").pack(side="left")

        frame.columnconfigure(1, weight=1)
        self.on_status_change()
        prepare_modal_window(self, parent)

    def pick_date(self):
        dialog = DatePickerDialog(self, self.date_var.get().strip())
        self.wait_window(dialog)
        if dialog.result:
            self.date_var.set(dialog.result)

    def on_status_change(self):
        is_hospital = self.status_var.get() == ENTRY_STATUS_HOSPITAL
        if is_hospital:
            self.hours_var.set("0")
            self.hours_entry.state(["disabled"])
            self.info_var.set("Krankenhaus-Tage werden mit 0 Stunden und 0 EUR gespeichert und blockieren an diesem Datum jede Abrechnung.")
        else:
            self.hours_entry.state(["!disabled"])
            self.info_var.set("Kosten werden automatisch auf Basis des hinterlegten Stundenlohns berechnet.")

    def save(self):
        try:
            datetime.strptime(self.date_var.get().strip(), "%d.%m.%Y")
        except ValueError:
            messagebox.showerror("Ungültiges Datum", "Bitte ein gültiges Datum wählen.", parent=self)
            return
        status = self.status_var.get() or ENTRY_STATUS_BILLABLE
        if status == ENTRY_STATUS_HOSPITAL:
            self.result = normalize_month_entry({"date": self.date_var.get().strip(), "status": ENTRY_STATUS_HOSPITAL})
            self.destroy()
            return
        hours = num(self.hours_var.get())
        cost = hours * self.hourly_wage
        self.result = normalize_month_entry(
            {
                "date": self.date_var.get().strip(),
                "budget_hours": hours,
                "budget_cost": cost,
                "extra_hours": 0.0,
                "extra_cost": 0.0,
                "absence_hours": hours,
                "status": ENTRY_STATUS_BILLABLE,
            }
        )
        self.destroy()


class HospitalRangeDialog(tk.Toplevel):
    def __init__(self, parent, initial_from="", initial_to=""):
        super().__init__(parent)
        self.title("Krankenhauszeitraum")
        self.resizable(True, True)
        self.result = None
        self.from_var = tk.StringVar(value=initial_from)
        self.to_var = tk.StringVar(value=initial_to)

        _, frame = build_dialog_shell(
            self,
            "Krankenhauszeitraum",
            "Bitte den Zeitraum eingeben. Für alle Tage im Zeitraum wird die Abrechnung automatisch gesperrt.",
            wraplength=500,
        )

        ttk.Label(frame, text="Von").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        from_row = ttk.Frame(frame, style="Card.TFrame")
        from_row.grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Entry(from_row, textvariable=self.from_var, width=18).pack(side="left")
        ttk.Button(from_row, text="Kalender", command=lambda: self.pick_date(self.from_var), style="Soft.TButton").pack(side="left", padx=(8, 0))

        ttk.Label(frame, text="Bis").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        to_row = ttk.Frame(frame, style="Card.TFrame")
        to_row.grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Entry(to_row, textvariable=self.to_var, width=18).pack(side="left")
        ttk.Button(to_row, text="Kalender", command=lambda: self.pick_date(self.to_var), style="Soft.TButton").pack(side="left", padx=(8, 0))

        ttk.Label(
            frame,
            text="Alle Tage im Zeitraum werden als Krankenhaus mit 0 Stunden und 0 EUR eingetragen.",
            style="MutedWrap.TLabel",
            wraplength=420,
            justify="left",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=3, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(bar, text="Speichern", command=self.save, style="Primary.TButton").pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Abbrechen", command=self.destroy, style="Soft.TButton").pack(side="left")

        frame.columnconfigure(1, weight=1)
        prepare_modal_window(self, parent)

    def pick_date(self, target_var):
        dialog = DatePickerDialog(self, target_var.get().strip())
        self.wait_window(dialog)
        if dialog.result:
            target_var.set(dialog.result)

    def save(self):
        try:
            start_date = datetime.strptime(self.from_var.get().strip(), "%d.%m.%Y")
            end_date = datetime.strptime(self.to_var.get().strip(), "%d.%m.%Y")
        except ValueError:
            messagebox.showerror("Krankenhauszeitraum", "Bitte beide Daten im Format TT.MM.JJJJ eingeben.", parent=self)
            return
        if end_date < start_date:
            messagebox.showerror("Krankenhauszeitraum", "Das Enddatum darf nicht vor dem Startdatum liegen.", parent=self)
            return
        self.result = {"date_from": start_date.strftime("%d.%m.%Y"), "date_to": end_date.strftime("%d.%m.%Y")}
        self.destroy()


class StartupDialog(tk.Toplevel):
    def __init__(self, parent, discovered_customers):
        super().__init__(parent)
        self.title("Programmstart")
        self.resizable(True, True)
        self.result = None
        self.discovered_customers = discovered_customers

        _, frame = build_dialog_shell(
            self,
            "Kunden aus dem Ordner laden",
            "Beim Start kannst du direkt eine vorhandene geschützte Einzelabrechnung öffnen oder mit einer leeren Datei beginnen.",
            wraplength=560,
        )
        if discovered_customers:
            self.tree = ttk.Treeview(frame, columns=("file", "name", "insurance_number", "year"), show="headings", height=min(10, max(4, len(discovered_customers))), style="App.Treeview")
            for col, text, width in [
                ("file", "Datei", 140),
                ("name", "Pflegebedürftige Person", 210),
                ("insurance_number", "Versichertennummer", 150),
                ("year", "Jahr", 70),
            ]:
                self.tree.heading(col, text=text)
                self.tree.column(col, width=width, anchor="w" if col != "year" else "center")
            self.tree.pack(fill="both", expand=True)
            for idx, customer in enumerate(discovered_customers):
                item_id = f"customer_{idx}"
                self.tree.insert("", "end", iid=item_id, values=(customer["file_name"], customer["name"], customer["insurance_number"], customer["year"]))
            first_id = "customer_0"
            self.tree.selection_set(first_id)
            self.tree.focus(first_id)
            self.tree.bind("<Double-1>", lambda _event: self.choose_detected_customer())
        else:
            ttk.Label(
                frame,
                text="Im Programmordner wurden keine passenden Kundendateien gefunden. Du kannst trotzdem manuell eine Datei laden oder leer starten.",
                style="MutedWrap.TLabel",
                wraplength=520,
                justify="left",
            ).pack(anchor="w", pady=(6, 12))

        button_col = ttk.Frame(frame, style="Card.TFrame")
        button_col.pack(fill="x", pady=(12, 0))
        if discovered_customers:
            ttk.Button(button_col, text="Ausgewählten Kunden öffnen", command=self.choose_detected_customer, style="Primary.TButton").pack(fill="x", pady=(0, 6))
            ttk.Button(button_col, text="Ausgewählten Datensatz löschen", command=self.delete_detected_customer, style="Soft.TButton").pack(fill="x", pady=(0, 6))
        ttk.Button(button_col, text="Geschützte Projektdatei öffnen", command=lambda: self.choose("project"), style="Soft.TButton").pack(fill="x", pady=(0, 6))
        ttk.Button(button_col, text="Excel importieren", command=lambda: self.choose("excel"), style="Soft.TButton").pack(fill="x", pady=(0, 6))
        ttk.Button(button_col, text="Leere Datei starten", command=lambda: self.choose("empty"), style="Soft.TButton").pack(fill="x")

        self.protocol("WM_DELETE_WINDOW", lambda: self.choose("empty"))
        focus_target = getattr(self, "tree", None)
        prepare_modal_window(self, parent, focus_target)

    def choose(self, value):
        self.result = value
        self.destroy()

    def choose_detected_customer(self):
        selection = self.tree.selection() if hasattr(self, "tree") else ()
        if not selection:
            return
        index = int(selection[0].split("_")[-1])
        customer = self.discovered_customers[index]
        self.result = {
            "action": "detected_customer",
            "file_path": customer["file_path"],
            "customer_id": customer["customer_id"],
        }
        self.destroy()

    def delete_detected_customer(self):
        selection = self.tree.selection() if hasattr(self, "tree") else ()
        if not selection:
            return
        index = int(selection[0].split("_")[-1])
        customer = self.discovered_customers[index]
        self.result = {
            "action": "delete_detected_customer",
            "file_path": customer["file_path"],
            "customer_id": customer["customer_id"],
        }
        self.destroy()


class CustomerSelectionDialog(tk.Toplevel):
    def __init__(self, parent, customers):
        super().__init__(parent)
        self.title("Kunde wählen")
        self.resizable(True, True)
        self.result = None
        self.customers = customers

        _, frame = build_dialog_shell(
            self,
            "Vorhandene Kunden wählen",
            "Bitte wähle die Pflegebedürftige Person aus, deren Einzelabrechnung geöffnet werden soll.",
            wraplength=460,
        )

        self.tree = ttk.Treeview(frame, columns=("name", "insurance_number", "year"), show="headings", height=min(10, max(3, len(customers))), style="App.Treeview")
        for col, text, width in [
            ("name", "Pflegebedürftige Person", 220),
            ("insurance_number", "Versichertennummer", 160),
            ("year", "Jahr", 70),
        ]:
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, anchor="w" if col != "year" else "center")
        self.tree.pack(fill="both", expand=True)

        for customer in customers:
            self.tree.insert(
                "",
                "end",
                iid=customer["id"],
                values=(customer["name"], customer["insurance_number"], customer["year"]),
            )

        if customers:
            first_id = customers[0]["id"]
            self.tree.selection_set(first_id)
            self.tree.focus(first_id)

        self.tree.bind("<Double-1>", lambda _event: self.confirm())

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.pack(fill="x", pady=(10, 0))
        ttk.Button(bar, text="Datensatz löschen", command=self.delete_selected, style="Soft.TButton").pack(side="left")
        ttk.Button(bar, text="Öffnen", command=self.confirm, style="Primary.TButton").pack(side="right")
        ttk.Button(bar, text="Abbrechen", command=self.destroy, style="Soft.TButton").pack(side="right", padx=(0, 8))

        self.protocol("WM_DELETE_WINDOW", self.destroy)
        prepare_modal_window(self, parent, self.tree)

    def confirm(self):
        selection = self.tree.selection()
        if not selection:
            return
        self.result = selection[0]
        self.destroy()

    def delete_selected(self):
        selection = self.tree.selection()
        if not selection:
            return
        self.result = {"action": "delete_customer", "customer_id": selection[0]}
        self.destroy()


def build_budget_preview_2027(window, grade="", project_cost=None, demo=False):
    window.title(f"Verhinderungspflege Desktop {APP_VERSION} | Budgetvorschau 2027")
    _, form = build_dialog_shell(
        window, "Budgetvorschau 2027 für Verhinderungspflege",
        "Beispiel mit fiktiven Daten. " if demo else "Berechnung für das gesamte Leistungsjahr. ",
    )
    form.columnconfigure(1, weight=1)
    grade_var = tk.StringVar(window, value="3" if demo else grade)
    ttk.Label(form, text="Pflegegrad").grid(row=0, column=0, sticky="w", pady=5)
    ttk.Combobox(form, textvariable=grade_var, values=("1", "2", "3", "4", "5"), state="readonly", width=12).grid(row=0, column=1, sticky="ew")

    fields = (
        ("Bereits verbraucht für Kurzzeitpflege und Akutversorgung (€)", "2000"),
        ("Kosten für sonstige oder erwerbsmäßige Ersatzpflege (€)", "0"),
        ("Vergütung für nahe Angehörige oder Haushaltsmitglieder (€)", "1300"),
        ("Deren nachgewiesene Zusatzkosten (€)", "100"),
    )
    inputs = []
    for row, (label, sample) in enumerate(fields, 1):
        ttk.Label(form, text=label, wraplength=430).grid(row=row, column=0, sticky="w", padx=(0, 14), pady=5)
        value = tk.StringVar(window, value=sample if demo else "")
        ttk.Entry(form, textvariable=value, width=14).grid(row=row, column=1, sticky="ew")
        inputs.append(value)

    def euro(cents):
        return f"{cents / 100:,.2f}".replace(",", " ").replace(".", ",").replace(" ", ".") + " €"

    hint = "Bei nicht erwerbsmäßiger Ersatzpflege durch nahe Angehörige (bis zum 2. Grad verwandt oder verschwägert) oder Haushaltsmitglieder gilt die Sondergrenze. Zusatzkosten wie Fahrten und Verdienstausfall bitte getrennt erfassen."
    if project_cost is not None:
        hint += f" Erfasste Einsatzkosten im geöffneten Fall: {euro(project_cost)}. Bitte ordne sie den passenden Feldern zu."
    ttk.Label(form, text=hint, wraplength=570, justify="left").grid(row=5, columnspan=2, sticky="w", pady=(8, 4))
    result = tk.StringVar(window)

    def calculate(*_args):
        result.set("")
        grade_number = billing_2027.care_grade(grade_var.get())
        if grade_number is None:
            result.set("Pflegegrad auswählen, damit der Höchstbetrag angezeigt wird.")
            return
        ceiling = f"Höchstbetrag für Pflegegrad {grade_number}: {euro(billing_2027.CARE_LIMITS[grade_number])}"
        if grade_number == 1:
            result.set(f"{ceiling}\nVerhinderungspflege setzt mindestens Pflegegrad 2 voraus.")
            return
        if not inputs[0].get().strip():
            result.set(f"{ceiling}\nFür das Restbudget den Verbrauch angeben. Falls nichts verbraucht wurde, 0 eintragen.")
            return
        try:
            amounts = [billing_2027.parse_euros(value.get()) for value in inputs]
        except ValueError as error:
            result.set(str(error))
            return
        available, eligible, remaining = billing_2027.estimate(grade_number, *amounts)
        result.set(
            f"{ceiling}\n"
            f"Regelgrenze für die Vergütung naher Angehöriger: {euro(billing_2027.FAMILY_COMPENSATION_LIMITS[grade_number])}\n"
            f"Für Verhinderungspflege verfügbar: {euro(available)}\n"
            f"Voraussichtlich erstattungsfähig: {euro(eligible)}\n"
            f"Voraussichtliches Restbudget: {euro(remaining)}"
        )

    ttk.Label(form, textvariable=result, justify="left", style="DialogTitle.TLabel", wraplength=580).grid(row=6, columnspan=2, sticky="w", pady=8)
    ttk.Label(
        form,
        text=f"Beschlussstand 18.12.2026. Verkündung zu bestätigen. Einreichungsfrist laut Beschluss: {billing_2027.CLAIM_DEADLINE}. Die Vorschau berechnet Geldbeträge. Bezugsdauer und Pflegegradwechsel prüft sie nicht.",
        wraplength=570, justify="left",
    ).grid(row=7, columnspan=2, sticky="w")
    ttk.Button(form, text="Schließen", command=window.destroy).grid(row=8, column=1, sticky="e", pady=(12, 0))
    for value in (grade_var, *inputs):
        value.trace_add("write", calculate)
    calculate()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Verhinderungspflege Desktop v{APP_VERSION} | {APP_PUBLISHER}")
        self.geometry("1180x760")
        self.icon_image = None
        self.data = normalize_data(new_data())
        self.current_file = ""
        self.current_file_revision = None
        self.diagnostics = Diagnostics(self.app_root_directory() / "Protokolle", APP_VERSION)
        self.startup_dialog_shown = False
        self.update_check = None
        self.update_check_manual = False
        self.locked = False
        self.last_activity_at = datetime.now()
        self.month_var = tk.StringVar(value="Januar")
        self.quarter_var = tk.IntVar(value=1)
        self.status_var = tk.StringVar(value="Bereit")
        self.application_approved_var = tk.BooleanVar(value=False)
        self.base_vars = {k: tk.StringVar() for k in self.data["base"]}
        self.security_settings = self.load_security_settings()
        self.style = ttk.Style(self)
        self.current_theme_mode = self.normalize_theme_mode(self.security_settings.get("theme_mode", "light"))
        self.theme_palette_values = self.theme_palette(self.current_theme_mode)
        self.theme_slider_var = tk.DoubleVar(value=1.0 if self.current_theme_mode == "dark" else 0.0)
        self.theme_mode_label_var = tk.StringVar()
        self.build()
        self.set_app_icon()
        self.apply_theme(self.current_theme_mode, save=False)
        self.load(self.data)
        self.bind_activity_tracking()
        self.after(1000, self.check_idle_lock)
        self.after(150, self.open_startup_dialog_once)
        self.after(500, lambda: self.check_for_updates(automatic=True))

    def report_callback_exception(self, exception_type, error, trace):
        self.diagnostics.report("Benutzeroberfläche", error, trace)
        self.status_var.set("Ein Programmfehler wurde protokolliert.")
        messagebox.showerror("Programmfehler", "Die Aktion ist fehlgeschlagen. Ein technischer Bericht wurde protokolliert.", parent=self)

    def build(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self.build_ribbon()

        self.customer_status_var = tk.StringVar(value="Keine Einzelabrechnung aktiv")
        header = ttk.Frame(self, style="Hero.TFrame", padding=(18, 16, 18, 14))
        header.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 8))
        header.columnconfigure(0, weight=1)
        header.columnconfigure(1, weight=0)

        intro_frame = ttk.Frame(header, style="Hero.TFrame")
        intro_frame.grid(row=0, column=0, rowspan=2, sticky="w")
        intro_frame.columnconfigure(1, weight=1)

        header_logo = self.load_header_logo((72, 72))
        if header_logo is not None:
            self.header_logo_label = tk.Label(intro_frame, image=header_logo, bd=0, highlightthickness=0)
            self.header_logo_label.grid(row=0, column=0, rowspan=3, sticky="w", padx=(0, 16))

        ttk.Label(intro_frame, text=f"Verhinderungspflege Desktop v{APP_VERSION}", style="AppTitle.TLabel").grid(row=0, column=1, sticky="w")
        ttk.Label(
            intro_frame,
            text="Windows-Desktop-App für geschützte Einzelabrechnungen, Druckausgaben und Antragsunterlagen.",
            style="Muted.TLabel",
        ).grid(row=1, column=1, sticky="w", pady=(4, 0))

        theme_row = ttk.Frame(intro_frame, style="Hero.TFrame")
        theme_row.grid(row=2, column=1, sticky="w", pady=(12, 0))
        ttk.Label(theme_row, text="Hell", style="Muted.TLabel").pack(side="left")
        self.theme_scale = tk.Scale(
            theme_row,
            from_=0,
            to=1,
            orient="horizontal",
            resolution=1,
            showvalue=False,
            length=74,
            sliderlength=26,
            command=self.on_theme_slider_change,
            variable=self.theme_slider_var,
            bd=0,
            highlightthickness=0,
            relief="flat",
        )
        self.theme_scale.pack(side="left", padx=(10, 10))
        ttk.Label(theme_row, text="Dunkel", style="Muted.TLabel").pack(side="left")
        ttk.Label(theme_row, textvariable=self.theme_mode_label_var, style="Muted.TLabel").pack(side="left", padx=(12, 0))

        status_card = ttk.Frame(header, style="Toolbar.TFrame", padding=(14, 10))
        status_card.grid(row=0, column=1, rowspan=2, sticky="e", padx=(18, 0))
        status_card.columnconfigure(0, weight=1)
        ttk.Label(status_card, text="Aktiver Kunde", style="SectionTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(status_card, textvariable=self.customer_status_var, style="StatusValue.TLabel", wraplength=360, justify="left").grid(
            row=1,
            column=0,
            sticky="w",
            pady=(4, 6),
        )
        ttk.Label(status_card, textvariable=self.status_var, style="Muted.TLabel", wraplength=360, justify="left").grid(row=2, column=0, sticky="w")

        self.main_tabs = ttk.Notebook(self)
        self.main_tabs.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))
        self.tab_base = ttk.Frame(self.main_tabs, style="App.TFrame", padding=12)
        self.tab_people = ttk.Frame(self.main_tabs, style="App.TFrame", padding=12)
        self.tab_months = ttk.Frame(self.main_tabs, style="App.TFrame", padding=12)
        self.tab_quarters = ttk.Frame(self.main_tabs, style="App.TFrame", padding=12)
        self.tab_summary = ttk.Frame(self.main_tabs, style="App.TFrame", padding=12)
        self.tab_kpi = ttk.Frame(self.main_tabs, style="App.TFrame", padding=12)
        self.main_tabs.add(self.tab_base, text="Stammdaten")
        self.main_tabs.add(self.tab_people, text="Personen")
        self.main_tabs.add(self.tab_months, text="Monate")
        self.main_tabs.add(self.tab_quarters, text="Quartalsabrechnungen")
        self.main_tabs.add(self.tab_summary, text="Jahresübersicht")
        self.main_tabs.add(self.tab_kpi, text="KPI-Dashboard")
        self.build_base_tab()
        self.build_people_tab()
        self.build_month_tab()
        self.build_quarter_tab()
        self.build_summary_tab()
        self.build_kpi_tab()

    def build_ribbon(self):
        menubar = tk.Menu(self)
        groups = [
            (
                "Datei",
                [
                    ("Neu", self.new_file),
                    ("Geschützte Projektdatei öffnen", self.open_json),
                    ("Excel importieren", self.import_excel),
                    ("Geschützte Projektdatei speichern", self.save_json),
                ],
            ),
            (
                "Kunde",
                [
                    ("Kunde wählen", self.open_project_customer_selection_dialog),
                    ("Stammdaten", lambda: self.show_main_tab(self.tab_base)),
                    ("Personen", lambda: self.show_main_tab(self.tab_people)),
                ],
            ),
            (
                "Erfassung",
                [
                    ("Monate", lambda: self.show_main_tab(self.tab_months)),
                    ("Eintrag hinzufügen", self.add_month_row),
                    ("Eintrag bearbeiten", self.edit_month_row),
                    ("Eintrag löschen", self.del_month_row),
                ],
            ),
            (
                "Ausgabe",
                [
                    ("Monatsabrechnung PDF", self.print_month),
                    ("Quartalsabrechnung PDF", self.print_quarter_claim),
                    ("Budgetvorschau 2027", self.open_budget_preview_2027),
                    ("Antrag ausfüllen", self.open_application_form),
                    ("Kundenaufnahme & Datenschutz PDF", self.print_customer_intake_packet),
                    ("Quartalsübersicht PDF", self.print_quarter_summary),
                    ("Jahresansicht PDF", self.print_year),
                    ("CSV exportieren", self.export_csv),
                ],
            ),
            (
                "Datenschutz",
                [
                    ("DSGVO-Hinweise", self.show_privacy_help),
                    ("Datenschutz-Cockpit", self.show_privacy_dashboard),
                    ("Einwilligungen verwalten", self.open_privacy_consent_dialog),
                    ("Datenschutz-Nachweis PDF", self.print_privacy_evidence_pdf),
                    ("Zugangsschutz konfigurieren", self.configure_security),
                    ("App jetzt sperren", self.lock_now),
                    ("Geschützte Projektdatei speichern", self.save_secure_project),
                    ("Löschfrist pro Kunde", self.open_retention_dialog),
                    ("Löschreife Kunden prüfen", self.show_due_deletion_report),
                    ("Datenordner öffnen", self.open_data_folder),
                    ("Aktuellen Kunden exportieren", self.export_current_customer),
                    ("Aktuellen Kunden löschen", self.delete_current_customer),
                ],
            ),
            (
                "Stammdaten",
                [
                    ("Jahresübersicht", lambda: self.show_main_tab(self.tab_summary)),
                    ("KPI-Dashboard", lambda: self.show_main_tab(self.tab_kpi)),
                    ("Einstellungen", self.open_settings),
                ],
            ),
            (
                "Hilfe",
                [
                    ("Dokumentation", self.open_documentation),
                    (f"Support: {SUPPORT_EMAIL}", self.open_support_email),
                    ("Druckhinweise", self.show_print_help),
                    ("Programmprotokolle öffnen", self.open_log_directory),
                    ("Auf Updates prüfen", self.check_for_updates),
                    ("Versionsinfo", self.show_version_info),
                ],
            ),
        ]
        for title, buttons in groups:
            submenu = tk.Menu(menubar, tearoff=False)
            for text, cmd in buttons:
                submenu.add_command(label=text, command=cmd)
            menubar.add_cascade(label=title, menu=submenu)
        self.config(menu=menubar)
        self.menubar = menubar

    def show_main_tab(self, tab):
        if hasattr(self, "main_tabs"):
            self.main_tabs.select(tab)

    def open_budget_preview_2027(self):
        self.apply_base()
        base = self.current_base()
        grade = ""
        project_cost = None
        if base.get("year") == 2027:
            grade = str(self.current_care_grade() or "")
            project_cost = sum(
                billing_2027.parse_euros(f"{self.entry_total_cost(entry):.2f}")
                for entries in self.current_months().values() for entry in entries
                if (day := self.parse_entry_date(entry.get("date"))) and day.year == 2027
            )
        dialog = tk.Toplevel(self)
        dialog.transient(self)
        build_budget_preview_2027(dialog, grade, project_cost)
        dialog.grab_set()

    def open_support_email(self):
        self.open_web_target(f"mailto:{SUPPORT_EMAIL}", "Support")

    def open_log_directory(self):
        self.diagnostics.directory.mkdir(parents=True, exist_ok=True)
        os.startfile(self.diagnostics.directory)

    def open_documentation(self):
        readme_path = Path(__file__).resolve().parent / "README.md"
        if readme_path.exists():
            try:
                os.startfile(str(readme_path))
                self.status_var.set(f"Dokumentation geöffnet: {readme_path.name}")
                return
            except OSError as exc:
                messagebox.showerror("Dokumentation", f"Die Dokumentation konnte nicht geöffnet werden:\n{exc}", parent=self)
                return
        messagebox.showinfo("Dokumentation", "Es wurde keine README.md gefunden.", parent=self)

    def show_print_help(self):
        messagebox.showinfo(
            "Druckhinweise",
            (
                "Verfügbare Ausgaben:\n"
                "- Monatsabrechnung als PDF\n"
                "- Kundenaufnahme & Datenschutz als PDF\n"
                "- Quartalsübersicht als PDF\n"
                "- Jahresansicht als PDF\n\n"
                "Hinweise:\n"
                "- Die Abrechnungen sind für DIN A4 Hochformat ausgelegt.\n"
                "- Die Monatsabrechnung nutzt 20 mm Seitenrand.\n"
                "- Unterschriften der Ersatzpflegekraft werden automatisch mitgedruckt, wenn sie hinterlegt sind."
            ),
            parent=self,
        )

    def show_privacy_help(self):
        messagebox.showinfo(
            "DSGVO-Hinweise",
            (
                "Diese App verarbeitet Gesundheitsdaten und Bankdaten lokal auf diesem Windows-PC.\n\n"
                f"DSGVO-Paket in v{APP_VERSION}:\n"
                "- geschützte Projektdateien im Format .vhp (Windows-Benutzerkonto-gebunden)\n"
                "- separater lokaler Datenordner unter LOCALAPPDATA\n"
                "- PDF-Ausgabe nicht mehr im Temp-Ordner\n"
                "- Export und Löschung pro Kunde\n"
                "- optionaler PIN-Schutz und automatische App-Sperre\n"
                "- Löschfrist pro Kunde mit Prüfhinweis\n"
                "- Datenschutz-Cockpit mit Ampel pro Kunde\n"
                "- dokumentierte Einwilligungen für Verarbeitung, Weitergabe und PDF-Ablage\n"
                "- Datenschutz-Nachweis PDF mit technischen und organisatorischen Maßnahmen\n"
                "- Warnung vor sensiblen Ausgaben, wenn Datenschutzpunkte offen sind\n"
                "- Projektbetrieb nur noch mit geschützten .vhp-Dateien\n\n"
                "Wichtig:\n"
                "- Für vollständige DSGVO-Konformität sind zusätzlich organisatorische Maßnahmen nötig,\n"
                "  z. B. Rechtsgrundlage, Informationspflichten, Löschkonzept und Zugriffsregelungen.\n"
                f"- Empfohlener Datenordner: {self.secure_projects_directory()}"
            ),
            parent=self,
        )

    def show_version_info(self):
        messagebox.showinfo(
            "Versionsinfo",
            (
                f"Verhinderungspflege Desktop\n"
                f"Version: {APP_VERSION}\n"
                f"Herausgeber: {APP_PUBLISHER}\n\n"
                "Versionsschema: MAJOR.MINOR.PATCH\n\n"
                "Module:\n"
                "- Kundenverwaltung pro Pflegebedürftiger Person\n"
                "- Monats-, Quartals- und Jahresauswertungen\n"
                "- PDF-Ausgabe und Windows-Installation\n"
                "- DSGVO-Basispaket mit geschützten Projektdateien\n"
                "- Datenschutz-Cockpit, Einwilligungen, Nachweis-PDF, PIN-Schutz und Löschfristen\n"
                "- Automatische Updateprüfung beim Start über GitHub Releases\n"
                f"- {len(SUPPORTED_HEALTH_INSURANCES)} gesetzliche Krankenkassen, Stand {GKV_DIRECTORY_DATE}\n"
                "- Erweiterte Spezialanträge für die hinterlegten Krankenkassen"
            ),
            parent=self,
        )

    def fetch_latest_release_info(self):
        request = urllib.request.Request(
            GITHUB_LATEST_RELEASE_API,
            headers={
                "Accept": "application/vnd.github+json",
                "User-Agent": f"{APP_SLUG}/{APP_VERSION}",
            },
        )
        with urllib.request.urlopen(request, timeout=10) as response:
            return json.loads(response.read().decode("utf-8"))

    def latest_release_download_url(self, release_info):
        assets = release_info.get("assets") or []
        preferred_names = [
            "VerhinderungspflegeDesktopSetup.exe",
            "VerhinderungspflegeDesktop.exe",
        ]
        for preferred in preferred_names:
            for asset in assets:
                if (asset.get("name") or "").strip().lower() == preferred.lower():
                    return asset.get("browser_download_url") or release_info.get("html_url") or GITHUB_RELEASES_URL
        return release_info.get("html_url") or GITHUB_RELEASES_URL

    def open_web_target(self, target_url, title):
        try:
            os.startfile(target_url)
            return True
        except OSError as exc:
            messagebox.showerror(title, f"Der Link konnte nicht geöffnet werden:\n{exc}", parent=self)
            return False

    def check_for_updates(self, automatic=False):
        if not automatic:
            self.update_check_manual = True
            self.status_var.set("Suche nach Updates …")
        if self.update_check is not None:
            return

        result = Future()
        self.update_check = result

        def fetch():
            try:
                result.set_result(self.fetch_latest_release_info())
            except Exception as exc:
                result.set_exception(exc)

        Thread(target=fetch, daemon=True).start()
        self.after(150, self.finish_update_check)

    def finish_update_check(self):
        if not self.update_check.done() or self.grab_current() is not None:
            self.after(150, self.finish_update_check)
            return

        result = self.update_check
        manual = self.update_check_manual
        self.update_check = None
        self.update_check_manual = False

        try:
            release_info = result.result()
        except urllib.error.HTTPError as exc:
            if not manual:
                return
            details = f"HTTP-Fehler: {exc.code}"
            if exc.code == 404:
                details += (
                    "\n\nDie GitHub-Releases sind derzeit nicht öffentlich erreichbar."
                    "\nFalls das Repository privat ist, muss es für die Updateprüfung öffentlich gestellt werden."
                )
            messagebox.showerror(
                "Updateprüfung",
                f"Die Release-Informationen konnten nicht geladen werden.\n{details}",
                parent=self,
            )
            self.status_var.set("Updateprüfung fehlgeschlagen")
            return
        except urllib.error.URLError as exc:
            if not manual:
                return
            messagebox.showerror(
                "Updateprüfung",
                f"Die Updateprüfung konnte nicht durchgeführt werden:\n{exc.reason}",
                parent=self,
            )
            self.status_var.set("Updateprüfung fehlgeschlagen")
            return
        except Exception as exc:
            if not manual:
                return
            messagebox.showerror("Updateprüfung", f"Die Updateprüfung ist fehlgeschlagen:\n{exc}", parent=self)
            self.status_var.set("Updateprüfung fehlgeschlagen")
            return

        latest_tag = release_info.get("tag_name") or release_info.get("name") or APP_VERSION
        latest_version = version_label(latest_tag)
        current_version = version_label(APP_VERSION)
        latest_published = release_info.get("published_at") or ""
        published_text = ""
        if latest_published:
            try:
                published_dt = datetime.fromisoformat(latest_published.replace("Z", "+00:00"))
                published_text = published_dt.strftime("%d.%m.%Y")
            except ValueError:
                published_text = latest_published
        download_url = self.latest_release_download_url(release_info)
        release_page = release_info.get("html_url") or GITHUB_RELEASES_URL

        if version_tuple(latest_version) > version_tuple(current_version):
            lines = [
                "Es ist eine neuere Version verfügbar.",
                "",
                f"Installierte Version: {current_version}",
                f"Neueste Version: {latest_version}",
            ]
            if published_text:
                lines.append(f"Veröffentlicht am: {published_text}")
            release_notes = (release_info.get("body") or "").strip() or "Auf GitHub sind keine Versionshinweise hinterlegt."
            dialog = UpdateDialog(self, "\n".join(lines), release_notes)
            self.wait_window(dialog)
            if dialog.result:
                if self.open_web_target(download_url, "Updateprüfung"):
                    self.status_var.set(f"Update {latest_version} geöffnet")
            else:
                self.status_var.set(f"Update {latest_version} verfügbar")
            return

        if not manual:
            return

        if version_tuple(latest_version) == version_tuple(current_version):
            lines = [
                "Die installierte Version ist aktuell.",
                "",
                f"Installierte Version: {current_version}",
                f"GitHub-Release: {latest_version}",
            ]
            if published_text:
                lines.append(f"Veröffentlicht am: {published_text}")
            if messagebox.askyesno("Updateprüfung", "\n".join(lines + ["", "Release-Seite öffnen?"]), parent=self):
                if self.open_web_target(release_page, "Updateprüfung"):
                    self.status_var.set("GitHub-Release geöffnet")
            else:
                self.status_var.set("App ist aktuell")
            return

        messagebox.showinfo(
            "Updateprüfung",
            (
                "Die installierte Version ist neuer als das aktuell veröffentlichte GitHub-Release.\n\n"
                f"Installierte Version: {current_version}\n"
                f"GitHub-Release: {latest_version}"
            ),
            parent=self,
        )
        self.status_var.set("Installierte Version ist neuer als GitHub-Release")

    def open_data_folder(self):
        target = self.secure_projects_directory()
        try:
            os.startfile(str(target))
            self.status_var.set("Datenordner geöffnet")
        except OSError as exc:
            messagebox.showerror("Datenordner", f"Der Datenordner konnte nicht geöffnet werden:\n{exc}", parent=self)

    def configure_security(self):
        dialog = SecuritySettingsDialog(self, self.security_settings)
        self.wait_window(dialog)
        if not dialog.result:
            return
        self.security_settings["startup_protection"] = bool(dialog.result["startup_protection"])
        self.security_settings["idle_timeout_minutes"] = int(dialog.result["idle_timeout_minutes"])
        new_pin = dialog.result.get("new_pin", "")
        if new_pin:
            salt, digest = self.hash_pin(new_pin)
            self.security_settings["pin_salt"] = salt
            self.security_settings["pin_hash"] = digest
        elif not self.security_settings["startup_protection"]:
            self.security_settings["pin_salt"] = ""
            self.security_settings["pin_hash"] = ""
        if self.security_settings["startup_protection"] and not self.security_settings.get("pin_hash"):
            messagebox.showerror("Zugangsschutz", "Zum Aktivieren des Startschutzes muss zuerst eine PIN vergeben werden.", parent=self)
            self.security_settings["startup_protection"] = False
            return
        self.save_security_settings()
        self.status_var.set("Zugangsschutz aktualisiert")

    def lock_now(self):
        if not self.security_enabled():
            messagebox.showinfo("App sperren", "Es ist noch kein Zugangsschutz aktiv. Bitte zuerst eine PIN konfigurieren.", parent=self)
            return
        self.lock_application("Die App wurde manuell gesperrt.")

    def set_app_icon(self):
        ico_path = resource_path("assets/app_icon.ico")
        png_path = resource_path("assets/app_icon.png")
        try:
            if ico_path.exists():
                self.iconbitmap(default=str(ico_path))
        except Exception:
            pass

    def normalize_theme_mode(self, mode):
        if mode == "win11_beta":
            return "light"
        if mode in ("light", "dark"):
            return mode
        return "light"

    def load_header_logo(self, size=(72, 72)):
        png_path = resource_path("assets/app_icon.png")
        if not png_path.exists():
            self.header_logo_image = None
            return None
        try:
            with PILImage.open(png_path) as source_image:
                logo_image = source_image.convert("RGBA")
                resampling = getattr(getattr(PILImage, "Resampling", PILImage), "LANCZOS", PILImage.LANCZOS)
                logo_image.thumbnail(size, resampling)
                self.header_logo_image = ImageTk.PhotoImage(logo_image)
        except Exception:
            self.header_logo_image = None
        return self.header_logo_image

    def theme_palette(self, mode):
        mode = self.normalize_theme_mode(mode)
        if mode == "dark":
            return {
                "mode": "dark",
                "bg": "#0f172a",
                "surface": "#111827",
                "surface_alt": "#172033",
                "input_bg": "#1e293b",
                "fg": "#f8fafc",
                "muted": "#cbd5e1",
                "accent": "#2563eb",
                "accent_text": "#ffffff",
                "border": "#334155",
                "tree_bg": "#111827",
                "tree_field_bg": "#111827",
                "selected_bg": "#1d4ed8",
                "selected_fg": "#ffffff",
                "success_bg": "#14532d",
                "warning_bg": "#78350f",
                "danger_bg": "#7f1d1d",
                "signal_fg": "#f8fafc",
                "scale_trough": "#334155",
            }
        return {
            "mode": "light",
            "bg": "#eef3f9",
            "surface": "#ffffff",
            "surface_alt": "#e7eef7",
            "input_bg": "#ffffff",
            "fg": "#0f172a",
            "muted": "#5b6472",
            "accent": "#2563eb",
            "accent_text": "#ffffff",
            "border": "#cfd8e3",
            "tree_bg": "#ffffff",
            "tree_field_bg": "#ffffff",
            "selected_bg": "#dbeafe",
            "selected_fg": "#0f172a",
            "success_bg": "#dcfce7",
            "warning_bg": "#fef3c7",
            "danger_bg": "#fee2e2",
            "signal_fg": "#111827",
            "scale_trough": "#bfdbfe",
        }

    def apply_theme(self, mode, save=True):
        mode = self.normalize_theme_mode(mode)
        self.current_theme_mode = mode
        self.theme_palette_values = self.theme_palette(mode)
        p = self.theme_palette_values
        try:
            self.style.theme_use("clam")
        except Exception:
            pass
        self.option_add("*Font", UI_FONT)
        self.option_add("*Menu.font", UI_FONT)
        self.configure(bg=p["bg"])
        self.style.configure(".", font=UI_FONT)
        self.style.configure("TFrame", background=p["bg"])
        self.style.configure("TLabel", background=p["bg"], foreground=p["fg"])
        self.style.configure("App.TFrame", background=p["bg"])
        self.style.configure("Hero.TFrame", background=p["surface_alt"], relief="flat", borderwidth=0)
        self.style.configure("Toolbar.TFrame", background=p["surface"], relief="flat", borderwidth=0)
        self.style.configure("Card.TFrame", background=p["surface"], relief="flat", borderwidth=0)
        self.style.configure("DialogHost.TFrame", background=p["bg"])
        self.style.configure("AppTitle.TLabel", background=p["surface_alt"], foreground=p["fg"], font=UI_FONT_TITLE)
        self.style.configure("PageTitle.TLabel", background=p["surface"], foreground=p["fg"], font=UI_FONT_PAGE)
        self.style.configure("SectionTitle.TLabel", background=p["surface"], foreground=p["fg"], font=UI_FONT_SECTION)
        self.style.configure("DialogTitle.TLabel", background=p["surface"], foreground=p["fg"], font=UI_FONT_PAGE)
        self.style.configure("Muted.TLabel", background=p["surface_alt"], foreground=p["muted"])
        self.style.configure("MutedWrap.TLabel", background=p["surface"], foreground=p["muted"])
        self.style.configure("StatusValue.TLabel", background=p["surface"], foreground=p["fg"], font=UI_FONT_BOLD)
        self.style.configure("CardValue.TLabel", background=p["surface"], foreground=p["fg"], font=UI_FONT_BOLD)
        self.style.configure(
            "TButton",
            padding=(14, 8),
            background=p["accent"],
            foreground=p["accent_text"],
            borderwidth=0,
            relief="flat",
            focusthickness=0,
        )
        self.style.configure(
            "Primary.TButton",
            padding=(14, 8),
            background=p["accent"],
            foreground=p["accent_text"],
            borderwidth=0,
            relief="flat",
            focusthickness=0,
        )
        self.style.map(
            "Primary.TButton",
            background=[
                ("disabled", p["border"]),
                ("pressed", self.shade_color(p["accent"], 0.85)),
                ("active", self.shade_color(p["accent"], 1.08)),
                ("!disabled", p["accent"]),
            ],
            foreground=[
                ("disabled", p["muted"]),
                ("pressed", p["accent_text"]),
                ("active", p["accent_text"]),
                ("!disabled", p["accent_text"]),
            ],
        )
        self.style.configure(
            "Soft.TButton",
            padding=(14, 8),
            background=p["accent"],
            foreground=p["accent_text"],
            borderwidth=0,
            relief="flat",
            focusthickness=0,
        )
        self.style.map(
            "Soft.TButton",
            background=[("disabled", p["border"]), ("pressed", self.shade_color(p["accent"], 0.85)), ("active", self.shade_color(p["accent"], 1.08)), ("!disabled", p["accent"])],
            foreground=[("disabled", p["muted"]), ("!disabled", p["accent_text"])],
        )
        self.style.configure(
            "Calendar.TButton",
            padding=(8, 4),
            background=p["accent"],
            foreground=p["accent_text"],
            borderwidth=0,
            relief="flat",
            focusthickness=0,
        )
        self.style.map(
            "Calendar.TButton",
            background=[("disabled", p["border"]), ("pressed", self.shade_color(p["accent"], 0.85)), ("active", self.shade_color(p["accent"], 1.08)), ("!disabled", p["accent"])],
            foreground=[("disabled", p["muted"]), ("!disabled", p["accent_text"])],
        )
        self.style.map(
            "TButton",
            background=[("disabled", p["border"]), ("pressed", self.shade_color(p["accent"], 0.85)), ("active", self.shade_color(p["accent"], 1.08)), ("!disabled", p["accent"])],
            foreground=[("disabled", p["muted"]), ("!disabled", p["accent_text"])],
        )
        self.style.configure("TCheckbutton", background=p["bg"], foreground=p["fg"])
        self.style.configure("Card.TCheckbutton", background=p["surface"], foreground=p["fg"], padding=(0, 8))
        self.style.map("TCheckbutton", foreground=[("disabled", p["muted"]), ("!disabled", p["fg"])])
        self.style.map("Card.TCheckbutton", foreground=[("disabled", p["muted"]), ("!disabled", p["fg"])])
        self.style.configure("TLabelframe", background=p["bg"], foreground=p["fg"])
        self.style.configure("TLabelframe.Label", background=p["bg"], foreground=p["fg"])
        self.style.configure("TNotebook", background=p["bg"], borderwidth=0)
        self.style.configure("TNotebook.Tab", padding=(18, 10), background=p["surface_alt"], foreground=p["muted"])
        self.style.map("TNotebook.Tab", background=[("selected", p["surface"]), ("active", p["surface_alt"])], foreground=[("selected", p["fg"])])
        self.style.configure("TEntry", fieldbackground=p["input_bg"], background=p["input_bg"], foreground=p["fg"], borderwidth=0, relief="flat", padding=6)
        self.style.configure("TCombobox", fieldbackground=p["input_bg"], background=p["input_bg"], foreground=p["fg"], borderwidth=0, relief="flat", padding=6, arrowsize=16)
        self.style.map("TCombobox", fieldbackground=[("readonly", p["input_bg"])], background=[("readonly", p["input_bg"])], foreground=[("readonly", p["fg"])], arrowcolor=[("readonly", p["fg"])])
        self.style.configure(
            "App.Treeview",
            rowheight=30,
            background=p["tree_bg"],
            fieldbackground=p["tree_field_bg"],
            foreground=p["fg"],
            borderwidth=1,
        )
        self.style.configure("App.Treeview.Heading", background=p["surface_alt"], foreground=p["fg"], relief="flat", padding=(8, 8))
        self.style.map("App.Treeview", background=[("selected", p["selected_bg"])], foreground=[("selected", p["selected_fg"])])
        self.style.configure("Treeview", rowheight=30, background=p["tree_bg"], fieldbackground=p["tree_field_bg"], foreground=p["fg"])
        self.style.configure("Treeview.Heading", background=p["surface_alt"], foreground=p["fg"], relief="flat")
        self.style.map("Treeview", background=[("selected", p["selected_bg"])], foreground=[("selected", p["selected_fg"])])
        if hasattr(self, "theme_scale"):
            self.theme_scale.configure(
                bg=p["surface_alt"],
                activebackground=p["accent"],
                troughcolor=p["scale_trough"],
                highlightbackground=p["surface_alt"],
            )
            self.theme_slider_var.set(1.0 if mode == "dark" else 0.0)
        if hasattr(self, "theme_mode_label_var"):
            self.theme_mode_label_var.set("Dunkel" if mode == "dark" else "Hell")
        if hasattr(self, "header_logo_label"):
            self.header_logo_label.configure(bg=p["surface_alt"], activebackground=p["surface_alt"])
        if hasattr(self, "quarter_alert_label"):
            self.quarter_alert_label.configure(borderwidth=0, relief="flat")
        if save:
            self.security_settings["theme_mode"] = mode
            self.save_security_settings()
        if hasattr(self, "kpi_tree"):
            self.update_kpi_dashboard()
        if hasattr(self, "quarter_chart_canvas"):
            self.update_quarter_budget_chart()

    def set_theme_mode(self, mode):
        normalized = self.normalize_theme_mode(mode)
        self.apply_theme(normalized)
        self.status_var.set(f"{'Dunkel' if normalized == 'dark' else 'Hell'}-Modus aktiv")

    def on_theme_slider_change(self, value):
        target_mode = "dark" if float(value) >= 0.5 else "light"
        if target_mode != self.current_theme_mode:
            self.set_theme_mode(target_mode)

    def apply_theme_to_widget_tree(self, widget):
        return
        try:
            if png_path.exists():
                self.icon_image = tk.PhotoImage(file=str(png_path))
                self.iconphoto(True, self.icon_image)
        except Exception:
            pass

    def build_people_tab(self):
        self.tab_people.columnconfigure(0, weight=1)
        self.tab_people.rowconfigure(1, weight=1)

        people_header = ttk.Frame(self.tab_people, style="Card.TFrame", padding=(18, 16))
        people_header.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        ttk.Label(people_header, text="Personenverwaltung", style="PageTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            people_header,
            text="Hier pflegst du Ersatzpflegekräfte, Pflegepersonen und pflegebedürftige Personen für den aktuell gewählten Kunden.",
            style="MutedWrap.TLabel",
            wraplength=980,
            justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(6, 0))

        people_tabs = ttk.Notebook(self.tab_people)
        people_tabs.grid(row=1, column=0, sticky="nsew")

        rep_tab = ttk.Frame(people_tabs, style="Card.TFrame", padding=12)
        ins_tab = ttk.Frame(people_tabs, style="Card.TFrame", padding=12)
        dep_tab = ttk.Frame(people_tabs, style="Card.TFrame", padding=12)
        people_tabs.add(rep_tab, text="Ersatzpflegeperson")
        people_tabs.add(ins_tab, text="Pflegeperson")
        people_tabs.add(dep_tab, text="Pflegebedürftige Person")

        for tab in (rep_tab, ins_tab, dep_tab):
            tab.columnconfigure(0, weight=1)
            tab.rowconfigure(0, weight=1)

        self.rep_tree = ttk.Treeview(rep_tab, columns=("name", "street", "house_number", "postal_code", "city", "signature"), show="headings", style="App.Treeview")
        for col, text, width in [("name", "Name", 160), ("street", "Strasse", 170), ("house_number", "Hausnummer", 100), ("postal_code", "PLZ", 90), ("city", "Ort", 150), ("signature", "Unterschrift", 110)]:
            self.rep_tree.heading(col, text=text)
            self.rep_tree.column(col, width=width, anchor="w")
        self.rep_tree.grid(row=0, column=0, sticky="nsew")
        self.rep_tree.bind("<<TreeviewSelect>>", lambda _event: self.update_rep_signature_status())

        rep_buttons = ttk.Frame(rep_tab, style="Card.TFrame")
        rep_buttons.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        ttk.Button(rep_buttons, text="Hinzufügen", command=self.add_rep, style="Primary.TButton").pack(side="left")
        ttk.Button(rep_buttons, text="Bearbeiten", command=self.edit_rep, style="Soft.TButton").pack(side="left", padx=(8, 0))
        ttk.Button(rep_buttons, text="Löschen", command=self.del_rep, style="Soft.TButton").pack(side="left", padx=(8, 0))
        ttk.Button(rep_buttons, text="Unterschrift hinterlegen", command=self.set_rep_signature, style="Soft.TButton").pack(side="left", padx=(8, 0))
        ttk.Button(rep_buttons, text="Unterschrift löschen", command=self.clear_rep_signature, style="Soft.TButton").pack(side="left", padx=(8, 0))
        self.rep_signature_var = tk.StringVar(value="Keine Ersatzpflegekraft ausgewählt")
        ttk.Label(rep_tab, textvariable=self.rep_signature_var, style="MutedWrap.TLabel", wraplength=980, justify="left").grid(row=2, column=0, sticky="w", pady=(8, 0))

        self.ins_tree = ttk.Treeview(ins_tab, columns=("name", "street", "house_number", "postal_code", "city"), show="headings", style="App.Treeview")
        for col, text, width in [("name", "Name", 180), ("street", "Strasse", 180), ("house_number", "Hausnummer", 100), ("postal_code", "PLZ", 90), ("city", "Ort", 180)]:
            self.ins_tree.heading(col, text=text)
            self.ins_tree.column(col, width=width, anchor="w")
        self.ins_tree.grid(row=0, column=0, sticky="nsew")

        ins_buttons = ttk.Frame(ins_tab, style="Card.TFrame")
        ins_buttons.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        ttk.Button(ins_buttons, text="Hinzufügen", command=self.add_ins, style="Primary.TButton").pack(side="left")
        ttk.Button(ins_buttons, text="Bearbeiten", command=self.edit_ins, style="Soft.TButton").pack(side="left", padx=(8, 0))
        ttk.Button(ins_buttons, text="Löschen", command=self.del_ins, style="Soft.TButton").pack(side="left", padx=(8, 0))

        self.dep_tree = ttk.Treeview(
            dep_tab,
            columns=("name", "insurance_number", "health_insurance", "birth_date", "care_level", "street", "house_number", "postal_code", "city", "account_owner", "bank", "bic", "iban"),
            show="headings",
            style="App.Treeview",
        )
        for col, text, width in [
            ("name", "Name", 130),
            ("insurance_number", "Versichertennummer", 130),
            ("health_insurance", "Krankenkasse", 120),
            ("birth_date", "Geburtsdatum", 105),
            ("care_level", "Pflegegrad", 75),
            ("street", "Straße", 120),
            ("house_number", "Hausnummer", 80),
            ("postal_code", "PLZ", 70),
            ("city", "Ort", 100),
            ("account_owner", "Kontoinhaber", 130),
            ("bank", "Bank", 100),
            ("bic", "BIC", 90),
            ("iban", "IBAN", 150),
        ]:
            self.dep_tree.heading(col, text=text)
            self.dep_tree.column(col, width=width, anchor="w")
        self.dep_tree.grid(row=0, column=0, sticky="nsew")

        dep_buttons = ttk.Frame(dep_tab, style="Card.TFrame")
        dep_buttons.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        ttk.Button(dep_buttons, text="Hinzufügen", command=self.add_dep, style="Primary.TButton").pack(side="left")
        ttk.Button(dep_buttons, text="Bearbeiten", command=self.edit_dep, style="Soft.TButton").pack(side="left", padx=(8, 0))
        ttk.Button(dep_buttons, text="Löschen", command=self.del_dep, style="Soft.TButton").pack(side="left", padx=(8, 0))
        ttk.Button(dep_buttons, text="Als Abrechnung öffnen", command=self.open_selected_customer, style="Soft.TButton").pack(side="left", padx=(8, 0))
        self.dep_tree.bind("<Double-1>", lambda _event: self.open_selected_customer())

    def build_month_tab(self):
        self.tab_months.columnconfigure(0, weight=1)
        self.tab_months.rowconfigure(1, weight=1)
        top = ttk.Frame(self.tab_months, style="Card.TFrame", padding=(18, 16))
        top.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        top.columnconfigure(7, weight=1)
        ttk.Label(top, text="Monatserfassung", style="PageTitle.TLabel").grid(row=0, column=0, columnspan=8, sticky="w")
        ttk.Label(
            top,
            text="Monatseinträge, automatische Kostenberechnung und PDF-Abrechnung für den aktuell ausgewählten Kunden.",
            style="MutedWrap.TLabel",
            wraplength=980,
            justify="left",
        ).grid(row=1, column=0, columnspan=8, sticky="w", pady=(6, 12))
        self.month_customer_label = ttk.Label(top, text="")
        self.month_customer_label.grid(row=2, column=0, sticky="w", padx=(0, 16))
        ttk.Label(top, text="Monat").grid(row=2, column=1, sticky="w")
        box = ttk.Combobox(top, textvariable=self.month_var, values=list(MONTHS.values()), state="readonly", width=18)
        box.grid(row=2, column=2, sticky="w", padx=(8, 0))
        box.bind("<<ComboboxSelected>>", lambda _e: self.refresh_month())
        ttk.Button(top, text="Hinzufügen", command=self.add_month_row, style="Primary.TButton").grid(row=2, column=3, sticky="w", padx=(12, 0))
        ttk.Button(top, text="Bearbeiten", command=self.edit_month_row, style="Soft.TButton").grid(row=2, column=4, sticky="w", padx=(8, 0))
        ttk.Button(top, text="Löschen", command=self.del_month_row, style="Soft.TButton").grid(row=2, column=5, sticky="w", padx=(8, 0))
        ttk.Button(top, text="Krankenhauszeitraum", command=self.add_hospital_range, style="Soft.TButton").grid(row=2, column=6, sticky="w", padx=(8, 0))
        ttk.Button(top, text="Abrechnung drucken", command=self.print_month, style="Soft.TButton").grid(row=2, column=7, sticky="e", padx=(8, 0))

        month_table_card = ttk.Frame(self.tab_months, style="Card.TFrame", padding=12)
        month_table_card.grid(row=1, column=0, sticky="nsew")
        month_table_card.columnconfigure(0, weight=1)
        month_table_card.rowconfigure(0, weight=1)

        self.month_tree = ttk.Treeview(month_table_card, columns=("date", "status", "hours", "cost", "remaining_budget", "remaining_days"), show="headings", style="App.Treeview")
        for col, text, width in [
            ("date", "Datum", 110),
            ("status", "Status", 140),
            ("hours", "Stunden", 110),
            ("cost", "Kosten EUR", 120),
            ("remaining_budget", "Rest Monatsbudget EUR", 160),
            ("remaining_days", "Rest Tage", 110),
        ]:
            self.month_tree.heading(col, text=text)
            self.month_tree.column(col, width=width, anchor="center")
        self.month_tree.grid(row=0, column=0, sticky="nsew")

    def build_quarter_tab(self):
        tab = self.tab_quarters
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(1, weight=1)
        header = ttk.Frame(tab, style="Card.TFrame", padding=16)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        header.columnconfigure(2, weight=1)
        ttk.Label(header, text="Quartalsabrechnungen", style="PageTitle.TLabel").grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(header, text="Quartal").grid(row=1, column=0, sticky="w", pady=(8, 0))
        selector = ttk.Combobox(header, textvariable=self.quarter_var, values=(1, 2, 3, 4), state="readonly", width=6)
        selector.grid(row=1, column=1, sticky="w", padx=8, pady=(8, 0))
        selector.bind("<<ComboboxSelected>>", lambda _event: self.refresh_quarter())
        self.quarter_period_label = ttk.Label(header)
        self.quarter_period_label.grid(row=1, column=2, sticky="w", pady=(8, 0))
        ttk.Button(header, text="Quartalsabrechnung als PDF", command=self.export_selected_quarter, style="Primary.TButton").grid(row=1, column=3, sticky="e", pady=(8, 0))
        self.quarter_tree = ttk.Treeview(tab, columns=("date", "hours", "cost"), show="headings", style="App.Treeview")
        for column, title in (("date", "Einsatzdatum"), ("hours", "Stunden"), ("cost", "Erfasste Kosten")):
            self.quarter_tree.heading(column, text=title)
            self.quarter_tree.column(column, width=145, anchor="center")
        self.quarter_tree.grid(row=1, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(tab, orient="vertical", command=self.quarter_tree.yview)
        scrollbar.grid(row=1, column=1, sticky="ns")
        self.quarter_tree.configure(yscrollcommand=scrollbar.set)
        self.quarter_total_label = ttk.Label(tab)
        self.quarter_total_label.grid(row=2, column=0, sticky="w", pady=(8, 0))

    def refresh_quarter(self):
        quarter = self.quarter_var.get()
        months = billing_2027.quarter_months(quarter)
        year = self.current_base()["year"]
        self.quarter_period_label.configure(text=f"{GERMAN_MONTH_NAMES[months.start]} bis {GERMAN_MONTH_NAMES[months.stop - 1]} {year}")
        self.quarter_tree.delete(*self.quarter_tree.get_children())
        rows = self.quarter_claim_entries(quarter)
        for date, hours, cost in rows:
            self.quarter_tree.insert("", "end", values=(date.strftime("%d.%m.%Y"), self.fmt(hours), self.money_fmt(cost)))
        self.quarter_total_label.configure(text=f"{len(rows)} Einsätze · {self.fmt(sum(row[1] for row in rows))} Stunden · {self.money_fmt(sum(row[2] for row in rows))}")

    def build_summary_tab(self):
        self.tab_summary.columnconfigure(0, weight=1)
        self.tab_summary.rowconfigure(1, weight=1)
        summary_header = ttk.Frame(self.tab_summary, style="Card.TFrame", padding=(18, 16))
        summary_header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Label(summary_header, text="Jahresübersicht", style="PageTitle.TLabel").grid(row=0, column=0, sticky="w")
        self.summary_customer_label = ttk.Label(summary_header, text="", style="MutedWrap.TLabel", wraplength=980, justify="left")
        self.summary_customer_label.grid(row=1, column=0, sticky="w", pady=(6, 0))

        summary_card = ttk.Frame(self.tab_summary, style="Card.TFrame", padding=12)
        summary_card.grid(row=1, column=0, sticky="nsew")
        summary_card.columnconfigure(0, weight=1)
        summary_card.rowconfigure(0, weight=1)
        self.summary_tree = ttk.Treeview(summary_card, columns=("month", "hours", "cost", "remaining_budget", "remaining_days"), show="headings", style="App.Treeview")
        for col, text, width in [
            ("month", "Monat", 120),
            ("hours", "Stunden", 120),
            ("cost", "Kosten EUR", 130),
            ("remaining_budget", "Rest Monatsbudget EUR", 160),
            ("remaining_days", "Rest Tage", 110),
        ]:
            self.summary_tree.heading(col, text=text)
            self.summary_tree.column(col, width=width, anchor="center")
        self.summary_tree.grid(row=0, column=0, sticky="nsew")
        ttk.Button(self.tab_summary, text="Jahresansicht drucken", command=self.print_year, style="Primary.TButton").grid(row=2, column=0, sticky="e", pady=(8, 0))

    def build_kpi_tab(self):
        self.tab_kpi.columnconfigure(0, weight=1)
        self.tab_kpi.rowconfigure(2, weight=1)
        kpi_header = ttk.Frame(self.tab_kpi, style="Card.TFrame", padding=(18, 16))
        kpi_header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Label(kpi_header, text="KPI-Dashboard", style="PageTitle.TLabel").grid(row=0, column=0, sticky="w")
        self.kpi_customer_label = ttk.Label(kpi_header, text="", style="MutedWrap.TLabel", wraplength=980, justify="left")
        self.kpi_customer_label.grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Label(
            kpi_header,
            text="Hier werden die KPI-Werte des aktuell geöffneten Kunden zentral angezeigt.",
            style="MutedWrap.TLabel",
            justify="left",
        ).grid(row=2, column=0, sticky="w", pady=(8, 0))

        kpi_card = ttk.Frame(self.tab_kpi, style="Card.TFrame", padding=12)
        kpi_card.grid(row=2, column=0, sticky="nsew")
        kpi_card.columnconfigure(0, weight=1)
        kpi_card.rowconfigure(0, weight=1)
        self.kpi_tree = ttk.Treeview(kpi_card, columns=("kpi", "actual", "target", "status", "detail"), show="headings", height=10, style="App.Treeview")
        for col, text, width in [
            ("kpi", "KPI", 260),
            ("actual", "Ist", 180),
            ("target", "Ziel", 170),
            ("status", "Status", 120),
            ("detail", "Hinweis / Korrektur", 520),
        ]:
            self.kpi_tree.heading(col, text=text)
            self.kpi_tree.column(col, width=width, anchor="w" if col != "status" else "center")
        self.kpi_tree.grid(row=0, column=0, sticky="nsew")

    def current_customer_id(self):
        if not self.data.get("customers"):
            self.data = normalize_data(self.data)
        current_id = self.data.get("current_customer_id", "")
        if current_id and current_id in self.data["customers"]:
            return current_id
        current_id = next(iter(self.data["customers"]))
        self.data["current_customer_id"] = current_id
        return current_id

    def current_customer_record(self):
        return self.data["customers"][self.current_customer_id()]

    def current_base(self):
        return self.current_customer_record()["base"]

    def current_care_grade(self):
        base = self.current_base()
        record = self.lookup_care_dependent_record(base.get("insured_person"), base.get("insurance_number"))
        return billing_2027.care_grade(record.get("care_level"))

    def billing_annual_limit(self):
        base = self.current_base()
        if base.get("year") == 2027:
            grade = self.current_care_grade()
            return billing_2027.CARE_LIMITS[grade] / 100 if grade else None
        return max(0.0, num(base.get("annual_budget", 3539.0)))

    def require_billing_care_grade(self):
        if self.current_care_grade() is not None:
            return True
        messagebox.showwarning("Pflegegrad fehlt", "Bitte hinterlege zuerst den Pflegegrad der pflegebedürftigen Person unter Personen.", parent=self)
        return False

    def current_months(self):
        return self.current_customer_record()["months"]

    def current_customer_label(self):
        base = self.current_base()
        name = (base.get("insured_person", "") or "Unbenannte Person").strip()
        insurance_number = (base.get("insurance_number", "") or "").strip()
        if insurance_number:
            return f"{name} ({insurance_number})"
        return name

    def app_root_directory(self):
        local_appdata = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
        path = local_appdata / APP_SLUG
        path.mkdir(parents=True, exist_ok=True)
        return path

    def secure_projects_directory(self):
        path = self.app_root_directory() / "Daten"
        path.mkdir(parents=True, exist_ok=True)
        return path

    def secure_output_directory(self):
        path = self.app_root_directory() / "Ausgabe"
        path.mkdir(parents=True, exist_ok=True)
        return path

    def security_config_path(self):
        return self.app_root_directory() / "security.json"

    def default_security_settings(self):
        return {
            "startup_protection": False,
            "idle_timeout_minutes": 15,
            "pin_hash": "",
            "pin_salt": "",
            "theme_mode": "light",
        }

    def load_security_settings(self):
        path = self.security_config_path()
        settings = self.default_security_settings()
        if not path.exists():
            return settings
        try:
            with open(path, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, dict) and raw.get("format") == "vhp-security-v1":
                payload = base64.b64decode(raw.get("payload", ""))
                loaded = json.loads(windows_unprotect_bytes(payload).decode("utf-8"))
            elif isinstance(raw, dict):
                loaded = raw
            else:
                loaded = {}
        except Exception:
            return settings
        settings.update({k: loaded.get(k, settings[k]) for k in settings})
        return settings

    def save_security_settings(self):
        path = self.security_config_path()
        payload = json.dumps(self.security_settings, ensure_ascii=False, indent=2).encode("utf-8")
        wrapped = {
            "format": "vhp-security-v1",
            "saved_at": datetime.now().isoformat(timespec="seconds"),
            "payload": base64.b64encode(windows_protect_bytes(payload)).decode("ascii"),
        }
        with open(path, "w", encoding="utf-8") as f:
            json.dump(wrapped, f, ensure_ascii=False, indent=2)

    def hash_pin(self, pin, salt=None):
        use_salt = salt or secrets.token_hex(16)
        digest = hashlib.pbkdf2_hmac("sha256", pin.encode("utf-8"), use_salt.encode("utf-8"), 200000)
        return use_salt, base64.b64encode(digest).decode("ascii")

    def security_enabled(self):
        return bool(self.security_settings.get("startup_protection") and self.security_settings.get("pin_hash"))

    def verify_pin(self, pin):
        salt = self.security_settings.get("pin_salt", "")
        stored = self.security_settings.get("pin_hash", "")
        if not salt or not stored:
            return False
        _, current = self.hash_pin(pin, salt=salt)
        return hmac.compare_digest(current, stored)

    def bind_activity_tracking(self):
        for sequence in ("<Any-KeyPress>", "<Any-ButtonPress>", "<Motion>"):
            self.bind_all(sequence, self.record_user_activity, add="+")

    def record_user_activity(self, _event=None):
        if not self.locked:
            self.last_activity_at = datetime.now()

    def check_idle_lock(self):
        try:
            if self.security_enabled() and not self.locked:
                idle_seconds = (datetime.now() - self.last_activity_at).total_seconds()
                idle_limit_seconds = max(60, int(num(self.security_settings.get("idle_timeout_minutes", 15)) * 60))
                if idle_seconds >= idle_limit_seconds:
                    self.lock_application("Die App wurde wegen Inaktivität automatisch gesperrt.")
        finally:
            self.after(1000, self.check_idle_lock)

    def ensure_unlocked(self, reason_text, allow_cancel=False):
        if not self.security_enabled():
            return True
        while True:
            dialog = LockDialog(self, "Zugangsschutz", reason_text, allow_cancel=allow_cancel)
            self.wait_window(dialog)
            if dialog.result is None:
                return False
            if self.verify_pin(dialog.result):
                self.locked = False
                self.last_activity_at = datetime.now()
                self.status_var.set("App entsperrt")
                return True
            messagebox.showerror("Zugangsschutz", "Die eingegebene PIN ist nicht korrekt.", parent=self)

    def lock_application(self, reason_text="Die App ist gesperrt."):
        if self.locked or not self.security_enabled():
            return True
        self.locked = True
        self.status_var.set("App gesperrt")
        unlocked = self.ensure_unlocked(reason_text, allow_cancel=False)
        self.locked = False
        return unlocked

    def project_file_is_protected(self, path):
        return Path(path).suffix.lower() == ".vhp"

    def protected_project_suggestion(self, customer_base=None):
        base = customer_base or self.current_base()
        year = int(num(base.get("year", datetime.now().year)) or datetime.now().year)
        name = safe_filename_part(base.get("insured_person", ""))
        return self.secure_projects_directory() / f"{name}_{year}.vhp"

    def project_file_type_label(self, path):
        if not path:
            return "Noch nicht gespeichert"
        return "Geschützte Projektdatei (.vhp)" if self.project_file_is_protected(path) else "Nicht unterstütztes Format"

    def read_project_file(self, path):
        if not self.project_file_is_protected(path):
            raise ValueError("Es können nur geschützte Projektdateien im Format .vhp geöffnet werden.")
        with open(path, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if isinstance(raw, dict) and raw.get("format") == PROTECTED_PROJECT_FORMAT:
            payload = base64.b64decode(raw.get("payload", ""))
            expected_hash = raw.get("payload_sha256", "")
            if expected_hash and hashlib.sha256(payload).hexdigest() != expected_hash:
                raise ValueError("Die geschützte Projektdatei ist beschädigt oder wurde verändert.")
            decrypted = windows_unprotect_bytes(payload)
            return json.loads(decrypted.decode("utf-8"))
        raise ValueError("Die Projektdatei ist nicht im erwarteten geschützten Format gespeichert.")

    def write_project_file(self, path, data):
        target = Path(path).resolve()
        if not self.project_file_is_protected(target):
            raise ValueError("Es können nur geschützte Projektdateien im Format .vhp gespeichert werden.")
        payload = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        encrypted = windows_protect_bytes(payload)
        wrapper = {
            "format": PROTECTED_PROJECT_FORMAT,
            "encrypted": True,
            "scope": "current_user_windows",
            "app": "Verhinderungspflege Desktop",
            "app_version": APP_VERSION,
            "saved_at": datetime.now().isoformat(timespec="seconds"),
            "payload_sha256": hashlib.sha256(encrypted).hexdigest(),
            "payload": base64.b64encode(encrypted).decode("ascii"),
        }
        active = bool(self.current_file) and target == Path(self.current_file).resolve()
        expected = self.current_file_revision if active else UNCHECKED
        revision = replace_project(target, json.dumps(wrapper, ensure_ascii=False, indent=2).encode("utf-8"), expected)
        if active:
            self.current_file_revision = revision
        return revision

    def data_protection_export(self):
        self.apply_base()
        current_base = deepcopy(self.current_base())
        customer_id = self.current_customer_id()
        export_data = new_data()
        export_data["meta"]["source"] = f"DSGVO-Export am {datetime.now().strftime('%d.%m.%Y %H:%M')}"
        export_data["base"] = deepcopy(current_base)
        export_data["months"] = deepcopy(self.current_months())
        export_data["customers"] = {customer_id: deepcopy(self.current_customer_record())}
        export_data["current_customer_id"] = customer_id
        export_data["replacement_people"] = []
        export_data["insured_people"] = []
        export_data["care_dependent_people"] = []

        replacement_name = current_base.get("replacement_person", "").strip()
        if replacement_name:
            for person in self.data.get("replacement_people", []):
                if person.get("name", "").strip() == replacement_name:
                    export_data["replacement_people"].append(deepcopy(person))
                    break

        care_person_name = current_base.get("care_person", "").strip()
        if care_person_name:
            for person in self.data.get("insured_people", []):
                if person.get("name", "").strip() == care_person_name:
                    export_data["insured_people"].append(deepcopy(person))
                    break

        insured_name = current_base.get("insured_person", "").strip()
        insurance_number = current_base.get("insurance_number", "").strip()
        for person in self.data.get("care_dependent_people", []):
            if customer_key(person.get("name", ""), person.get("insurance_number", "")) == customer_key(insured_name, insurance_number):
                export_data["care_dependent_people"].append(deepcopy(person))
                break

        return export_data

    def update_privacy_status_label(self):
        if not hasattr(self, "privacy_status_label"):
            return
        if self.current_file:
            target = Path(self.current_file)
            text = f"Datenschutzstatus: {self.project_file_type_label(target)} | Speicherort: {target}"
        else:
            suggested = self.protected_project_suggestion()
            text = f"Datenschutzstatus: Noch nicht gespeichert | Empfohlener Speicherort: {suggested}"
        self.privacy_status_label.configure(text=text)
        self.update_privacy_level_label()

    def retention_info_for_base(self, base=None):
        current_base = base or self.current_base()
        retention_until = (current_base.get("retention_until", "") or "").strip()
        note = (current_base.get("retention_note", "") or "").strip()
        if not retention_until:
            return {"status": "Keine Löschfrist gesetzt", "detail": "Für diesen Kunden ist noch kein Löschdatum hinterlegt."}
        try:
            due_date = datetime.strptime(retention_until, "%d.%m.%Y").date()
        except ValueError:
            return {"status": "Ungültige Löschfrist", "detail": f"Hinterlegter Wert: {retention_until}"}
        today = datetime.now().date()
        delta = (due_date - today).days
        if delta < 0:
            prefix = "Löschfrist abgelaufen"
            detail = f"Seit {-delta} Tagen löschreif"
        elif delta == 0:
            prefix = "Heute löschreif"
            detail = "Der Kunde sollte heute geprüft oder gelöscht werden."
        else:
            prefix = "Löschfrist aktiv"
            detail = f"Noch {delta} Tage bis zum Löschdatum"
        if note:
            detail = f"{detail} | Hinweis: {note}"
        return {"status": prefix, "detail": detail, "date": retention_until, "days_remaining": delta}

    def update_retention_status_label(self):
        if not hasattr(self, "retention_status_label"):
            return
        info = self.retention_info_for_base()
        date_part = f" ({info['date']})" if info.get("date") else ""
        self.retention_status_label.configure(text=f"Löschfrist: {info['status']}{date_part} | {info['detail']}")

    def privacy_assessment(self, base=None):
        current_base = base or self.current_base()
        checks = []

        def add(label, ok, detail, priority="warn"):
            checks.append({"label": label, "ok": bool(ok), "detail": detail, "priority": priority})

        protected = bool(self.current_file and self.project_file_is_protected(self.current_file))
        add(
            "Geschützte Projektdatei",
            protected,
            "Aktuelle Datei ist als .vhp mit Windows-DPAPI gespeichert." if protected else "Projekt bitte als geschützte .vhp-Datei im Datenordner speichern.",
            "critical",
        )
        add(
            "PIN-Schutz und automatische Sperre",
            self.security_enabled(),
            (
                f"Aktiv, automatische Sperre nach {self.security_settings.get('idle_timeout_minutes', 15)} Minuten."
                if self.security_enabled()
                else "Startschutz und automatische Sperre sollten aktiviert sein."
            ),
            "critical",
        )
        retention = self.retention_info_for_base(current_base)
        add(
            "Löschfrist",
            bool(retention.get("date")) and "Ungültige" not in retention.get("status", ""),
            f"{retention['status']}: {retention['detail']}",
            "critical",
        )
        add(
            "Einwilligung Datenverarbeitung",
            bool_value(current_base.get("consent_data_processing", False)),
            "Liegt vor." if bool_value(current_base.get("consent_data_processing", False)) else "Einwilligung zur Verarbeitung dokumentieren.",
            "critical",
        )
        add(
            "Einwilligung Datenweitergabe",
            bool_value(current_base.get("consent_data_transfer", False)),
            "Liegt vor." if bool_value(current_base.get("consent_data_transfer", False)) else "Einwilligung zur Weitergabe an Pflegekasse/Bevollmächtigte dokumentieren.",
            "critical",
        )
        add(
            "PDF-Dokumentation erklärt",
            bool_value(current_base.get("consent_pdf_documentation", False)),
            "Dokumentiert." if bool_value(current_base.get("consent_pdf_documentation", False)) else "PDF-Ausgaben und Ablagehinweise dokumentieren.",
            "warn",
        )
        add(
            "Datenschutzhinweis-Datum",
            bool((current_base.get("privacy_notice_date", "") or "").strip()),
            current_base.get("privacy_notice_date", "") or "Datum der ausgehändigten Datenschutzhinweise eintragen.",
            "warn",
        )
        add(
            "Unterschriftsdatum",
            bool((current_base.get("consent_signature_date", "") or "").strip()),
            current_base.get("consent_signature_date", "") or "Datum der unterschriebenen Einwilligung eintragen.",
            "warn",
        )
        add(
            "Geschützter Ausgabeordner",
            True,
            f"PDF-Ausgaben liegen lokal unter {self.secure_output_directory()}.",
            "info",
        )

        critical_missing = [item for item in checks if not item["ok"] and item["priority"] == "critical"]
        warning_missing = [item for item in checks if not item["ok"] and item["priority"] == "warn"]
        if not critical_missing and not warning_missing:
            level = "Sehr hoch"
            detail = "Alle Kernpunkte sind dokumentiert."
        elif not critical_missing:
            level = "Hoch"
            detail = f"{len(warning_missing)} Hinweis(e) offen."
        else:
            level = "Ausbau nötig"
            detail = f"{len(critical_missing)} wichtige Punkt(e) offen."
        return {"level": level, "detail": detail, "checks": checks, "critical_missing": critical_missing, "warning_missing": warning_missing}

    def update_privacy_level_label(self):
        if not hasattr(self, "privacy_level_label"):
            return
        assessment = self.privacy_assessment()
        self.privacy_level_label.configure(text=f"Datenschutz-Ampel: {assessment['level']} | {assessment['detail']}")

    def privacy_missing_text(self):
        assessment = self.privacy_assessment()
        missing = assessment["critical_missing"] + assessment["warning_missing"]
        if not missing:
            return ""
        return "\n".join(f"- {item['label']}: {item['detail']}" for item in missing)

    def confirm_privacy_ready(self, action_label):
        missing_text = self.privacy_missing_text()
        if not missing_text:
            return True
        return messagebox.askyesno(
            "Datenschutzprüfung",
            (
                f"Vor '{action_label}' sind noch Datenschutzpunkte offen:\n\n"
                f"{missing_text}\n\n"
                "Trotzdem fortfahren?"
            ),
            parent=self,
        )

    def show_privacy_dashboard(self):
        self.apply_base()
        assessment = self.privacy_assessment()
        lines = [f"Datenschutz-Ampel: {assessment['level']}", assessment["detail"], ""]
        for item in assessment["checks"]:
            mark = "[OK]" if item["ok"] else "[OFFEN]"
            lines.append(f"{mark} {item['label']}: {item['detail']}")
        messagebox.showinfo("Datenschutz-Cockpit", "\n".join(lines), parent=self)

    def open_privacy_consent_dialog(self):
        self.apply_base()
        current_base = self.current_base()
        dialog = PrivacyConsentDialog(self, current_base)
        self.wait_window(dialog)
        if not dialog.result:
            return
        current_base.update(dialog.result)
        self.sync_root_snapshots()
        self.update_privacy_level_label()
        if self.current_file:
            self.save_current_file_silently()
        self.status_var.set("Einwilligungen und Datenschutzprüfung aktualisiert")

    def due_customers(self):
        due = []
        for customer_id, record in self.data.get("customers", {}).items():
            info = self.retention_info_for_base(record.get("base", {}))
            if info.get("days_remaining") is not None and info["days_remaining"] <= 0:
                due.append((customer_id, record.get("base", {}), info))
        return due

    def show_due_deletion_report(self):
        due = self.due_customers()
        if not due:
            messagebox.showinfo("Löschreife Kunden", "Aktuell ist kein Kunde löschreif.", parent=self)
            return
        lines = []
        for _customer_id, base, info in due:
            name = base.get("insured_person", "Unbenannte Person")
            insurance_number = base.get("insurance_number", "")
            label = f"{name} ({insurance_number})" if insurance_number else name
            lines.append(f"- {label}: {info['status']} am {info.get('date', '')}")
        messagebox.showwarning(
            "Löschreife Kunden",
            "Diese Kunden haben das Löschdatum erreicht oder überschritten:\n\n" + "\n".join(lines),
            parent=self,
        )

    def open_retention_dialog(self):
        current_base = self.current_base()
        dialog = RetentionDialog(
            self,
            {
                "retention_until": current_base.get("retention_until", ""),
                "retention_note": current_base.get("retention_note", ""),
            },
        )
        self.wait_window(dialog)
        if not dialog.result:
            return
        current_base["retention_until"] = dialog.result["retention_until"]
        current_base["retention_note"] = dialog.result["retention_note"]
        self.sync_root_snapshots()
        self.update_retention_status_label()
        self.update_privacy_level_label()
        if self.current_file:
            self.save_current_file_silently()
        self.status_var.set("Löschfrist aktualisiert")

    def app_data_directories(self):
        candidates = []
        if getattr(sys, "frozen", False):
            app_dir = Path(sys.executable).resolve().parent
        else:
            app_dir = Path(__file__).resolve().parent

        candidates.append(self.secure_projects_directory())
        candidates.append(Path.cwd().resolve())
        candidates.append(app_dir)
        candidates.append(app_dir.parent)

        unique = []
        seen = set()
        for path in candidates:
            try:
                resolved = path.resolve()
            except Exception:
                continue
            if resolved in seen or not resolved.exists() or not resolved.is_dir():
                continue
            seen.add(resolved)
            unique.append(resolved)
        return unique

    def customer_choices_from_data(self, normalized_data):
        choices = []
        for customer_id, record in normalized_data.get("customers", {}).items():
            base = record.get("base", {})
            name = (base.get("insured_person", "") or "Unbenannte Person").strip()
            insurance_number = (base.get("insurance_number", "") or "").strip()
            year = int(num(base.get("year", datetime.now().year)) or datetime.now().year)
            is_placeholder = customer_key(name, insurance_number) == "kunde" and not insurance_number and name == "Unbenannte Person"
            if (not name and not insurance_number) or is_placeholder:
                continue
            choices.append(
                {
                    "id": customer_id,
                    "name": name,
                    "insurance_number": insurance_number,
                    "year": year,
                }
            )
        choices.sort(key=lambda item: (item["name"].lower(), item["insurance_number"], -item["year"]))
        return choices

    def discover_project_customers(self):
        discovered = []
        seen_files = set()
        for folder in self.app_data_directories():
            project_files = sorted(folder.glob("*.vhp"))
            for path in project_files:
                resolved = path.resolve()
                if resolved in seen_files:
                    continue
                seen_files.add(resolved)
                try:
                    normalized = normalize_data(self.read_project_file(path))
                except Exception:
                    continue
                for customer in self.customer_choices_from_data(normalized):
                    discovered.append(
                        {
                            "file_path": str(path),
                            "file_name": path.name,
                            "customer_id": customer["id"],
                            "name": customer["name"],
                            "insurance_number": customer["insurance_number"],
                            "year": customer["year"],
                        }
                    )
        return discovered

    def customer_choices(self):
        return self.customer_choices_from_data(self.data)

    def delete_customer_record_from_data(self, normalized_data, customer_id):
        customers = normalized_data.get("customers", {})
        if customer_id not in customers:
            return None
        record = customers[customer_id]
        base = record.get("base", {})
        label = f"{(base.get('insured_person', '') or 'Unbenannte Person').strip()} ({int(num(base.get('year', datetime.now().year)) or datetime.now().year)})"
        dependent_person_key = customer_key(base.get("insured_person", ""), base.get("insurance_number", ""))
        del customers[customer_id]

        remaining_same_person = [
            cid
            for cid, customer_record in customers.items()
            if customer_key(customer_record.get("base", {}).get("insured_person", ""), customer_record.get("base", {}).get("insurance_number", "")) == dependent_person_key
        ]
        if not remaining_same_person:
            normalized_data["care_dependent_people"] = [
                person
                for person in normalized_data.get("care_dependent_people", [])
                if customer_key(person.get("name", ""), person.get("insurance_number", "")) != dependent_person_key
            ]

        next_customer_id = ""
        if customers:
            current_customer_id = normalized_data.get("current_customer_id", "")
            if current_customer_id not in customers:
                current_customer_id = next(iter(customers))
            normalized_data["current_customer_id"] = current_customer_id
            current = customers[current_customer_id]
            normalized_data["base"] = deepcopy(current.get("base", {}))
            normalized_data["months"] = deepcopy(current.get("months", {}))
            next_customer_id = current_customer_id
        else:
            normalized_data["current_customer_id"] = ""
            normalized_data["base"] = deepcopy(new_data()["base"])
            normalized_data["months"] = deepcopy(new_data()["months"])

        return {
            "label": label,
            "remaining_customers": len(customers),
            "next_customer_id": next_customer_id,
        }

    def delete_customer_record_from_file(self, file_path, customer_id):
        target = Path(file_path)
        if self.current_file:
            try:
                if Path(self.current_file).resolve() == target.resolve():
                    self.save_current_file_silently()
            except OSError:
                pass

        normalized = normalize_data(self.read_project_file(target))
        deleted = self.delete_customer_record_from_data(normalized, customer_id)
        if not deleted:
            messagebox.showinfo("Datensatz löschen", "Der gewählte Datensatz wurde nicht mehr gefunden.", parent=self)
            return False

        if deleted["remaining_customers"] > 0:
            self.write_project_file(target, normalized)
            if self.current_file:
                try:
                    if Path(self.current_file).resolve() == target.resolve():
                        self.load_json_path(target, selected_customer_id=deleted["next_customer_id"])
                        self.status_var.set(f"Datensatz gelöscht: {deleted['label']}")
                except OSError:
                    pass
            return True

        try:
            if target.exists():
                target.unlink()
        except OSError as exc:
            messagebox.showerror("Datensatz löschen", f"Die Projektdatei konnte nicht gelöscht werden:\n{exc}", parent=self)
            return False

        if self.current_file:
            try:
                if Path(self.current_file).resolve() == target.resolve():
                    self.current_file = ""
                    self.load(new_data())
                    self.update_privacy_status_label()
                    self.status_var.set(f"Letzter Datensatz gelöscht: {deleted['label']}")
            except OSError:
                pass
        return True

    def open_customer_selection_dialog(self, force=False):
        while True:
            choices = self.customer_choices()
            if not choices:
                if force:
                    messagebox.showinfo("Kundenauswahl", "Es sind noch keine vorhandenen Kunden zum Auswählen vorhanden.", parent=self)
                return False
            if len(choices) == 1 and not force:
                self.switch_customer(choices[0]["id"])
                return True
            dialog = CustomerSelectionDialog(self, choices)
            self.wait_window(dialog)
            if isinstance(dialog.result, dict) and dialog.result.get("action") == "delete_customer":
                customer_id = dialog.result.get("customer_id", "")
                selected = next((item for item in choices if item["id"] == customer_id), None)
                if not selected:
                    continue
                label = f"{selected['name']} ({selected['year']})"
                if not messagebox.askyesno(
                    "Datensatz löschen",
                    f"Soll der Datensatz '{label}' wirklich gelöscht werden?",
                    parent=self,
                ):
                    continue
                deleted = self.delete_customer_record_from_data(self.data, customer_id)
                if not deleted:
                    continue
                if deleted["remaining_customers"] > 0:
                    if self.current_file:
                        self.save_current_file_silently()
                    self.switch_customer(deleted["next_customer_id"])
                    self.status_var.set(f"Datensatz gelöscht: {deleted['label']}")
                    continue
                file_to_delete = Path(self.current_file) if self.current_file else None
                self.current_file = ""
                self.load(new_data())
                if file_to_delete and file_to_delete.exists():
                    try:
                        file_to_delete.unlink()
                    except OSError:
                        pass
                self.status_var.set(f"Letzter Datensatz gelöscht: {deleted['label']}")
                return False
            if dialog.result:
                self.switch_customer(dialog.result)
                self.status_var.set(f"Einzelabrechnung geöffnet: {self.current_customer_label()}")
                return True
            return False
        return False

    def save_current_file_silently(self):
        if not self.current_file:
            return False
        self.apply_base()
        self.write_project_file(self.current_file, self.data)
        self.update_privacy_status_label()
        return True

    def open_project_customer_selection_dialog(self):
        while True:
            discovered = self.discover_project_customers()
            if not discovered:
                messagebox.showinfo("Kundenauswahl", "Im Ordner wurden keine passenden Kundendateien gefunden.", parent=self)
                return False
            dialog = StartupDialog(self, discovered)
            self.wait_window(dialog)
            if isinstance(dialog.result, dict) and dialog.result.get("action") == "delete_detected_customer":
                selected = next(
                    (
                        item
                        for item in discovered
                        if item["file_path"] == dialog.result.get("file_path") and item["customer_id"] == dialog.result.get("customer_id")
                    ),
                    None,
                )
                if not selected:
                    continue
                label = f"{selected['name']} ({selected['year']})"
                if not messagebox.askyesno(
                    "Datensatz löschen",
                    (
                        f"Soll der Datensatz '{label}' wirklich gelöscht werden?\n\n"
                        "Wenn dies der letzte Datensatz in der Datei ist, wird auch die geschützte Projektdatei entfernt."
                    ),
                    parent=self,
                ):
                    continue
                if self.delete_customer_record_from_file(dialog.result["file_path"], dialog.result["customer_id"]):
                    self.status_var.set(f"Datensatz gelöscht: {label}")
                continue
            if not isinstance(dialog.result, dict) or dialog.result.get("action") != "detected_customer":
                return False
            autosaved = self.save_current_file_silently()
            self.load_json_path(dialog.result["file_path"], selected_customer_id=dialog.result["customer_id"])
            if autosaved:
                self.status_var.set(f"Gespeichert und geöffnet: {self.current_customer_label()}")
            return True

    def load_json_path(self, path, prompt_customer=False, selected_customer_id=None):
        revision = project_revision(path)
        data = self.read_project_file(path)
        if project_revision(path) != revision:
            raise ProjectChangedError("Die Projektdatei wurde beim Öffnen geändert. Bitte erneut öffnen.")
        self.load(data, prompt_customer=prompt_customer)
        self.current_file = str(Path(path).resolve())
        self.current_file_revision = revision
        if selected_customer_id and selected_customer_id in self.data.get("customers", {}):
            self.switch_customer(selected_customer_id)
        protection = self.project_file_type_label(path)
        self.status_var.set("Geschützte Projektdatei geöffnet")
        self.update_privacy_status_label()
        return True

    def open_startup_dialog_once(self):
        if self.startup_dialog_shown:
            return
        self.startup_dialog_shown = True
        if not self.ensure_unlocked("Bitte PIN eingeben, um die App zu starten.", allow_cancel=True):
            self.destroy()
            return
        while True:
            dialog = StartupDialog(self, self.discover_project_customers())
            self.wait_window(dialog)
            if isinstance(dialog.result, dict) and dialog.result.get("action") == "delete_detected_customer":
                discovered = self.discover_project_customers()
                selected = next(
                    (
                        item
                        for item in discovered
                        if item["file_path"] == dialog.result.get("file_path") and item["customer_id"] == dialog.result.get("customer_id")
                    ),
                    None,
                )
                if not selected:
                    continue
                label = f"{selected['name']} ({selected['year']})"
                if not messagebox.askyesno(
                    "Datensatz löschen",
                    (
                        f"Soll der Datensatz '{label}' wirklich gelöscht werden?\n\n"
                        "Wenn dies der letzte Datensatz in der Datei ist, wird auch die geschützte Projektdatei entfernt."
                    ),
                    parent=self,
                ):
                    continue
                self.delete_customer_record_from_file(dialog.result["file_path"], dialog.result["customer_id"])
                continue
            if isinstance(dialog.result, dict) and dialog.result.get("action") == "detected_customer":
                self.load_json_path(dialog.result["file_path"], selected_customer_id=dialog.result["customer_id"])
            elif dialog.result == "project":
                self.open_json(prompt_customer=True)
            elif dialog.result == "excel":
                self.import_excel(prompt_customer=True)
            else:
                self.status_var.set("Leere Datei gestartet")
            break

    def update_customer_labels(self):
        year = self.current_base().get("year", datetime.now().year)
        label = f"Aktive Einzelabrechnung: {self.current_customer_label()} | Abrechnungsjahr: {year}"
        self.customer_status_var.set(label)
        if hasattr(self, "month_customer_label"):
            self.month_customer_label.configure(text=label)
        if hasattr(self, "summary_customer_label"):
            self.summary_customer_label.configure(text=label)
        if hasattr(self, "kpi_customer_label"):
            self.kpi_customer_label.configure(text=label)
        self.update_privacy_status_label()
        self.update_retention_status_label()

    def sync_root_snapshots(self):
        self.data["base"] = deepcopy(self.current_base())
        self.data["months"] = deepcopy(self.current_months())

    def billing_year_value(self):
        raw_value = self.base_vars.get("year").get() if hasattr(self, "base_vars") and "year" in self.base_vars else ""
        return int(num(raw_value) or self.current_base().get("year", datetime.now().year) or datetime.now().year)

    def customer_record_id(self, insured_person, insurance_number="", year=None):
        resolved_year = int(num(year) or datetime.now().year)
        return customer_year_key(insured_person, insurance_number, resolved_year)

    def matching_customer_ids(self, insured_person, insurance_number=""):
        person_id = customer_key(insured_person, insurance_number)
        matches = []
        for customer_id, record in self.data.get("customers", {}).items():
            base = record.get("base", {})
            if customer_key(base.get("insured_person", ""), base.get("insurance_number", "")) == person_id:
                matches.append(customer_id)
        return matches

    def ensure_customer_record(self, insured_person, insurance_number="", year=None):
        resolved_year = int(num(year) or datetime.now().year)
        cid = self.customer_record_id(insured_person, insurance_number, resolved_year)
        if cid not in self.data["customers"]:
            self.data["customers"][cid] = customer_record_template(insured_person, insurance_number)
            self.data["customers"][cid]["base"]["year"] = resolved_year
        else:
            if insured_person:
                self.data["customers"][cid]["base"]["insured_person"] = insured_person
            if insurance_number:
                self.data["customers"][cid]["base"]["insurance_number"] = insurance_number
            self.data["customers"][cid]["base"]["year"] = resolved_year
        return cid

    def switch_customer(self, customer_id):
        if customer_id not in self.data["customers"]:
            return
        self.data["current_customer_id"] = customer_id
        self.sync_root_snapshots()
        self.load_customer_into_form()
        self.refresh_month()
        self.refresh_summary()

    def load_customer_into_form(self):
        current_base = self.current_base()
        for key, var in self.base_vars.items():
            value = current_base.get(key, "")
            if key == "year":
                var.set(str(int(value or datetime.now().year)))
            elif isinstance(value, float):
                var.set(self.fmt(value))
            else:
                var.set(str(value))
        self.application_approved_var.set(bool(current_base.get("application_approved", False)))
        self.update_base_lists()
        self.update_hourly_wage_label()
        self.update_insurer_status_label()
        self.update_customer_labels()

    def load(self, data):
        self.data = normalize_data(data)
        for key, var in self.base_vars.items():
            value = self.data["base"].get(key, "")
            var.set(str(int(value)) if key == "year" else (f"{value:.2f}".rstrip("0").rstrip(".") if isinstance(value, float) else str(value)))
        self.refresh_people()
        self.refresh_month()
        self.refresh_summary()
        self.status_var.set(self.data["meta"].get("source", "Bereit") or "Bereit")

    def apply_base(self):
        self.data["base"] = {
            "year": int(num(self.base_vars["year"].get()) or datetime.now().year),
            "insured_person": self.base_vars["insured_person"].get().strip(),
            "insurance_number": self.base_vars["insurance_number"].get().strip(),
            "replacement_person": self.base_vars["replacement_person"].get().strip(),
            "reason": self.base_vars["reason"].get().strip(),
            "relationship": self.base_vars["relationship"].get().strip(),
            "residence": self.base_vars["residence"].get().strip(),
            "hourly_wage": num(self.base_vars["hourly_wage"].get()),
        }
        self.refresh_summary()
        self.status_var.set("Stammdaten aktualisiert")

    def fmt(self, value):
        return f"{num(value):.2f}".rstrip("0").rstrip(".")

    def decimal_fmt(self, value):
        return self.fmt(value).replace(".", ",")

    def percent_fmt(self, value):
        return f"{num(value):.1f}".replace(".", ",") + " %"

    def pdf_path(self, filename):
        return self.secure_output_directory() / filename

    def open_pdf_file(self, path):
        try:
            os.startfile(str(path))
            self.status_var.set("PDF geöffnet")
        except OSError as exc:
            messagebox.showerror("PDF-Ausgabe", f"Die PDF-Datei konnte nicht geöffnet werden:\n{exc}", parent=self)

    def pdf_font_names(self):
        regular_name = "Helvetica"
        bold_name = "Helvetica-Bold"
        if getattr(self, "_pdf_fonts_ready", False):
            return self._pdf_font_regular, self._pdf_font_bold

        font_candidates = [
            ("Arial", "arial.ttf", "arialbd.ttf"),
            ("SegoeUI", "segoeui.ttf", "segoeuib.ttf"),
        ]
        fonts_dir = Path(os.environ.get("WINDIR", "C:\\Windows")) / "Fonts"
        for font_prefix, regular_file, bold_file in font_candidates:
            regular_path = fonts_dir / regular_file
            bold_path = fonts_dir / bold_file
            if regular_path.exists() and bold_path.exists():
                regular_name = f"{font_prefix}Regular"
                bold_name = f"{font_prefix}Bold"
                if regular_name not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(TTFont(regular_name, str(regular_path)))
                if bold_name not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(TTFont(bold_name, str(bold_path)))
                break

        self._pdf_font_regular = regular_name
        self._pdf_font_bold = bold_name
        self._pdf_fonts_ready = True
        return regular_name, bold_name

    def build_pdf_styles(self):
        styles = getSampleStyleSheet()
        regular_font, bold_font = self.pdf_font_names()
        return {
            "title": ParagraphStyle(
                "pdf_title",
                parent=styles["Heading1"],
                fontName=bold_font,
                fontSize=14,
                leading=15,
                alignment=1,
                spaceAfter=2,
            ),
            "subtitle": ParagraphStyle(
                "pdf_subtitle",
                parent=styles["Normal"],
                fontName=bold_font,
                fontSize=9,
                leading=10,
                alignment=1,
                spaceAfter=4,
            ),
            "meta": ParagraphStyle(
                "pdf_meta",
                parent=styles["Normal"],
                fontName=bold_font,
                fontSize=7,
                leading=8,
                spaceAfter=0,
            ),
            "cell": ParagraphStyle(
                "pdf_cell",
                parent=styles["Normal"],
                fontName=regular_font,
                fontSize=6,
                leading=7,
                spaceAfter=0,
            ),
            "cell_bold": ParagraphStyle(
                "pdf_cell_bold",
                parent=styles["Normal"],
                fontName=bold_font,
                fontSize=6,
                leading=7,
                spaceAfter=0,
            ),
            "cell_center": ParagraphStyle(
                "pdf_cell_center",
                parent=styles["Normal"],
                fontName=regular_font,
                fontSize=6,
                leading=7,
                alignment=1,
                spaceAfter=0,
            ),
            "section": ParagraphStyle(
                "pdf_section",
                parent=styles["Normal"],
                fontName=bold_font,
                fontSize=6,
                leading=7,
                alignment=1,
                spaceAfter=0,
            ),
            "body": ParagraphStyle(
                "pdf_body",
                parent=styles["Normal"],
                fontName=regular_font,
                fontSize=7,
                leading=9,
                spaceAfter=2,
            ),
            "body_bold": ParagraphStyle(
                "pdf_body_bold",
                parent=styles["Normal"],
                fontName=bold_font,
                fontSize=7,
                leading=9,
                spaceAfter=2,
            ),
            "small": ParagraphStyle(
                "pdf_small",
                parent=styles["Normal"],
                fontName=regular_font,
                fontSize=5.5,
                leading=7,
                spaceAfter=0,
            ),
        }

    def pdf_paragraph(self, text, style):
        value = escape(unicodedata.normalize("NFC", text or "")).replace("\n", "<br/>")
        return Paragraph(value, style)

    def build_signature_flowables(self, replacement_person, signature_date, styles):
        name = replacement_person.get("name", "") or self.current_base().get("replacement_person", "")
        flowables = [self.pdf_paragraph(f"Datum: {signature_date}", styles["cell"]), Spacer(1, 1.5 * mm)]
        raw_data = replacement_person.get("signature_data", "")
        if raw_data:
            try:
                image_bytes = base64.b64decode(raw_data)
                with PILImage.open(io.BytesIO(image_bytes)) as signature_image:
                    width_px, height_px = signature_image.size
                if width_px > 0 and height_px > 0:
                    max_width = 42 * mm
                    max_height = 10 * mm
                    scale = min(max_width / width_px, max_height / height_px)
                    image_buffer = io.BytesIO(image_bytes)
                    signature = PlatypusImage(image_buffer, width=width_px * scale, height=height_px * scale)
                    signature.hAlign = "CENTER"
                    flowables.extend([signature, Spacer(1, 1 * mm)])
            except Exception:
                pass
        flowables.append(self.pdf_paragraph(f"Unterschrift der Ersatzpflegeperson\n{name}", styles["cell"]))
        return flowables

    def save_pdf_document(self, path, story):
        doc = SimpleDocTemplate(
            str(path),
            pagesize=A4,
            leftMargin=20 * mm,
            rightMargin=20 * mm,
            topMargin=20 * mm,
            bottomMargin=20 * mm,
        )
        doc.build(story)
        return path

    def quarter_pdf_chart(self, breakdown):
        chart_items = []
        colors_by_label = {
            "Q1": colors.HexColor("#3b82f6"),
            "Q2": colors.HexColor("#14b8a6"),
            "Q3": colors.HexColor("#f59e0b"),
            "Q4": colors.HexColor("#ef4444"),
            "Restbudget": colors.HexColor("#cbd5e1"),
            "Über Budget": colors.HexColor("#7c3aed"),
        }
        for quarter in breakdown["quarters"]:
            if quarter["cost"] > 0:
                chart_items.append((quarter["label"], quarter["cost"], quarter["percent"]))
        if breakdown["over_budget"] > 0:
            if breakdown["remaining_budget"] > 0:
                chart_items.append(("Restbudget", breakdown["remaining_budget"], breakdown["remaining_percent"]))
            chart_items.append(("Über Budget", breakdown["over_budget"], breakdown["over_budget_percent"]))
        else:
            chart_items.append(("Restbudget", max(breakdown["remaining_budget"], 0.01), breakdown["remaining_percent"]))

        drawing = Drawing(160 * mm, 78 * mm)
        pie = Pie()
        pie.x = 8 * mm
        pie.y = 2 * mm
        pie.width = 70 * mm
        pie.height = 55 * mm
        pie.data = [max(item[1], 0.01) for item in chart_items]
        pie.labels = [f"{item[0]} {item[2]:.1f} %".replace(".", ",", 1) for item in chart_items]
        pie.sideLabels = True
        pie.simpleLabels = False
        pie.slices.strokeWidth = 0.5
        pie.slices.strokeColor = colors.white
        for index, item in enumerate(chart_items):
            pie.slices[index].fillColor = colors_by_label[item[0]]
            pie.slices[index].popout = 2 if item[0] == "Über Budget" else 0
        drawing.add(pie)
        drawing.add(String(100 * mm, 48 * mm, "Quartalsübersicht", fontName=self.pdf_font_names()[1], fontSize=11, fillColor=colors.HexColor("#111827")))
        drawing.add(
            String(
                100 * mm,
                40 * mm,
                f"Verbraucht: {breakdown['spent_percent']:.1f} %".replace(".", ",", 1),
                fontName=self.pdf_font_names()[1],
                fontSize=10,
                fillColor=colors.HexColor("#111827"),
            )
        )
        drawing.add(
            String(
                100 * mm,
                33 * mm,
                self.money_fmt(breakdown["total_spent"]),
                fontName=self.pdf_font_names()[0],
                fontSize=9,
                fillColor=colors.HexColor("#374151"),
            )
        )
        return drawing

    def money_fmt(self, value):
        amount = f"{num(value):,.2f}"
        amount = amount.replace(",", "X").replace(".", ",").replace("X", ".")
        return f"{amount} EUR"

    def money_cell_fmt(self, value):
        return "- EUR" if abs(num(value)) < 0.005 else self.money_fmt(value)

    def hours_fmt(self, value):
        total_minutes = max(0, round(num(value) * 60))
        return f"{total_minutes // 60}:{total_minutes % 60:02d}"

    def month_number(self, month_name):
        normalized_name = unicodedata.normalize("NFC", month_name or "")
        if normalized_name in MONTH_NUMBER_BY_NAME:
            return MONTH_NUMBER_BY_NAME[normalized_name]
        folded_name = unicodedata.normalize("NFKD", normalized_name).encode("ascii", "ignore").decode("ascii").lower()
        fallback_map = {
            "januar": 1,
            "februar": 2,
            "marz": 3,
            "maerz": 3,
            "april": 4,
            "mai": 5,
            "juni": 6,
            "juli": 7,
            "august": 8,
            "september": 9,
            "oktober": 10,
            "november": 11,
            "dezember": 12,
        }
        return fallback_map.get(folded_name, datetime.now().month)

    def format_full_date(self, date_obj):
        return f"{GERMAN_WEEKDAYS[date_obj.weekday()]}, {date_obj.day}. {GERMAN_MONTH_NAMES[date_obj.month]} {date_obj.year}"

    def parse_entry_date(self, value):
        try:
            return datetime.strptime((value or "").strip(), "%d.%m.%Y")
        except (TypeError, ValueError, AttributeError):
            return None

    def month_name_from_date(self, date_obj):
        return GERMAN_MONTH_NAMES.get(date_obj.month, self.month_var.get())

    def entry_status(self, entry):
        return normalize_month_entry(entry).get("status", ENTRY_STATUS_BILLABLE)

    def entry_status_label(self, entry):
        status = self.entry_status(entry)
        return "" if status == ENTRY_STATUS_BILLABLE else status

    def lookup_person_record(self, people_key, selected_name):
        name = (selected_name or "").strip()
        if not name:
            return {}
        for person in self.data.get(people_key, []):
            if person.get("name", "").strip() == name:
                return person
        return {}

    def lookup_care_dependent_record(self, selected_name, insurance_number=""):
        name = (selected_name or "").strip()
        insurance = (insurance_number or "").strip()
        for person in self.data.get("care_dependent_people", []):
            if insurance and person.get("insurance_number", "").strip() == insurance:
                return person
            if name and person.get("name", "").strip() == name:
                return person
        return {}

    def dependent_account_owner(self, dependent, fallback_name=""):
        account_owner = (dependent.get("account_owner", "") or "").strip()
        if bool_value(dependent.get("account_owner_is_different", False)) and account_owner:
            return account_owner
        return (fallback_name or dependent.get("name", "") or "").strip()

    def join_address_line(self, person):
        return " ".join(part for part in [person.get("street", "").strip(), person.get("house_number", "").strip()] if part).strip()

    def join_postal_city(self, person):
        return " ".join(part for part in [person.get("postal_code", "").strip(), person.get("city", "").strip()] if part).strip()

    def parse_date_value(self, value):
        try:
            return datetime.strptime((value or "").strip(), "%d.%m.%Y")
        except (TypeError, ValueError):
            return None

    def validate_month_entry(self, entry, month, editing_index=None, show_message=True):
        normalized_entry = normalize_month_entry(entry)
        date_text = normalized_entry.get("date", "").strip()
        date_obj = self.parse_entry_date(date_text)
        if not date_obj:
            if show_message:
                messagebox.showerror("Monatseintrag", "Bitte ein gültiges Datum im Format TT.MM.JJJJ eingeben.", parent=self)
            return False
        current_year = int(num(self.current_base().get("year", datetime.now().year)) or datetime.now().year)
        expected_month = self.month_number(month)
        if date_obj.year != current_year or date_obj.month != expected_month:
            if show_message:
                messagebox.showerror(
                    "Monatseintrag",
                    f"Das Datum {date_text} gehört nicht zum ausgewählten Monat {month} im Abrechnungsjahr {current_year}.",
                    parent=self,
                )
            return False
        entry_status = normalized_entry.get("status", ENTRY_STATUS_BILLABLE)
        rows = self.current_months().get(month, [])
        for index, existing_row in enumerate(rows):
            if editing_index is not None and index == editing_index:
                continue
            existing = normalize_month_entry(existing_row)
            if existing.get("date", "").strip() != date_text:
                continue
            existing_status = existing.get("status", ENTRY_STATUS_BILLABLE)
            if entry_status == ENTRY_STATUS_HOSPITAL and existing_status == ENTRY_STATUS_HOSPITAL:
                if show_message:
                    messagebox.showwarning("Krankenhaus", f"Für den {date_text} ist bereits ein Krankenhaus-Tag eingetragen.", parent=self)
                return False
            if entry_status == ENTRY_STATUS_HOSPITAL and existing_status != ENTRY_STATUS_HOSPITAL:
                if show_message:
                    messagebox.showwarning("Krankenhaus", f"Für den {date_text} gibt es bereits abrechenbare Leistungen. Bitte diese zuerst löschen oder bearbeiten.", parent=self)
                return False
            if entry_status != ENTRY_STATUS_HOSPITAL and existing_status == ENTRY_STATUS_HOSPITAL:
                if show_message:
                    messagebox.showwarning("Krankenhaus", f"Der {date_text} ist als Krankenhaus-Tag gesperrt und kann nicht abgerechnet werden.", parent=self)
                return False
        return True

    def create_hospital_entry(self, date_text):
        return normalize_month_entry({"date": date_text, "status": ENTRY_STATUS_HOSPITAL})

    def add_hospital_range(self):
        self.apply_base()
        current_year = int(num(self.current_base().get("year", datetime.now().year)) or datetime.now().year)
        month_number = self.month_number(self.month_var.get())
        default_date = datetime(current_year, month_number, 1).strftime("%d.%m.%Y")
        dialog = HospitalRangeDialog(self, default_date, default_date)
        self.wait_window(dialog)
        if not dialog.result:
            return

        start_date = self.parse_entry_date(dialog.result.get("date_from", ""))
        end_date = self.parse_entry_date(dialog.result.get("date_to", ""))
        if not start_date or not end_date:
            return
        if start_date.year != current_year or end_date.year != current_year:
            messagebox.showerror(
                "Krankenhauszeitraum",
                f"Der Zeitraum muss vollständig im Abrechnungsjahr {current_year} liegen.",
                parent=self,
            )
            return

        previous_months = deepcopy(self.current_months())
        inserted = 0
        duplicates = 0
        conflicts = []
        current_date = start_date
        while current_date <= end_date:
            month_name = self.month_name_from_date(current_date)
            date_text = current_date.strftime("%d.%m.%Y")
            entry = self.create_hospital_entry(date_text)
            if self.validate_month_entry(entry, month_name, show_message=False):
                self.current_months()[month_name].append(entry)
                inserted += 1
            else:
                has_hospital = any(
                    normalize_month_entry(existing).get("date", "").strip() == date_text
                    and normalize_month_entry(existing).get("status", ENTRY_STATUS_BILLABLE) == ENTRY_STATUS_HOSPITAL
                    for existing in self.current_months().get(month_name, [])
                )
                if has_hospital:
                    duplicates += 1
                else:
                    conflicts.append(date_text)
            current_date += timedelta(days=1)

        if inserted and not self.persist_month_changes(previous_months):
            return
        message = f"Krankenhauszeitraum verarbeitet: {inserted} Tag(e) gesperrt."
        if duplicates:
            message += f" {duplicates} Tag(e) waren bereits als Krankenhaus hinterlegt."
        if conflicts:
            preview = ", ".join(conflicts[:5])
            suffix = " ..." if len(conflicts) > 5 else ""
            message += f" Für {len(conflicts)} Tag(e) bestanden bereits abrechenbare Einträge: {preview}{suffix}"
        self.status_var.set(message)
        if conflicts:
            messagebox.showwarning("Krankenhauszeitraum", message, parent=self)

    def current_month_application_entries(self):
        entries = []
        for item in self.aggregate_month_entries(self.month_var.get()).values():
            total_hours = num(item.get("absence_hours", 0))
            total_cost = num(item.get("budget_cost", 0)) + num(item.get("extra_cost", 0))
            if total_hours <= 0:
                continue
            entries.append(
                {
                    "date": item["date"],
                    "hours": total_hours,
                    "cost": total_cost or (total_hours * num(self.current_base().get("hourly_wage", 0))),
                }
            )
        return sorted(entries, key=lambda item: item["date"])

    def current_month_application_mode(self, entries):
        if not entries:
            return ""
        limit = self.hours_per_day_limit()
        modes = {"ganztägig" if item["hours"] >= limit else "stundenweise" for item in entries}
        if len(modes) > 1:
            return "gemischt"
        return next(iter(modes))

    def bool_text(self, value):
        return "Ja" if value else "Nein"

    def relationship_is_relative(self):
        return self.current_base().get("relationship", "").strip() == "verwandt / verschwägert bis 2. Grad"

    def residence_is_shared(self):
        return self.current_base().get("residence", "").strip() == "lebt im selben Haushalt"

    def application_context(self, insurer_label):
        self.apply_base()
        current_base = self.current_base()
        dependent = self.lookup_care_dependent_record(current_base.get("insured_person", ""), current_base.get("insurance_number", ""))
        care_person = self.lookup_person_record("insured_people", current_base.get("care_person", ""))
        replacement = self.lookup_person_record("replacement_people", current_base.get("replacement_person", ""))
        entries = self.current_month_application_entries()
        month = self.month_var.get()
        mode = self.current_month_application_mode(entries)
        missing = []

        if not current_base.get("insured_person", "").strip():
            missing.append("Pflegebedürftige Person")
        if not current_base.get("insurance_number", "").strip():
            missing.append("Versichertennummer")
        if not current_base.get("care_person", "").strip():
            missing.append("Pflegeperson")
        if not current_base.get("replacement_person", "").strip():
            missing.append("Ersatzpflegekraft")
        if not current_base.get("reason", "").strip():
            missing.append("Grund der Abwesenheit")
        if not current_base.get("relationship", "").strip():
            missing.append("Beziehung zum Versicherten")
        if not current_base.get("residence", "").strip():
            missing.append("Wohnort / häusliche Gemeinschaft")
        if not care_person.get("street", "").strip():
            missing.append("Straße der Pflegeperson")
        if not care_person.get("house_number", "").strip():
            missing.append("Hausnummer der Pflegeperson")
        if not care_person.get("postal_code", "").strip():
            missing.append("PLZ der Pflegeperson")
        if not care_person.get("city", "").strip():
            missing.append("Ort der Pflegeperson")
        if not replacement.get("street", "").strip():
            missing.append("Straße der Ersatzpflegekraft")
        if not replacement.get("house_number", "").strip():
            missing.append("Hausnummer der Ersatzpflegekraft")
        if not replacement.get("postal_code", "").strip():
            missing.append("PLZ der Ersatzpflegekraft")
        if not replacement.get("city", "").strip():
            missing.append("Ort der Ersatzpflegekraft")
        if not entries:
            missing.append(f"Im Monat {month} liegen keine abrechenbaren Einträge vor")
        elif mode == "gemischt":
            missing.append(
                f"Im Monat {month} sind stundenweise und ganztägige Einträge gemischt. Bitte für den Antrag trennen."
            )

        if insurer_label == "vivida BKK":
            if not dependent.get("birth_date", "").strip():
                missing.append("Geburtsdatum der pflegebedürftigen Person")
            elif not self.parse_date_value(dependent.get("birth_date", "")):
                missing.append("Geburtsdatum der pflegebedürftigen Person im Format TT.MM.JJJJ")
            if not dependent.get("street", "").strip():
                missing.append("Straße der pflegebedürftigen Person")
            if not dependent.get("house_number", "").strip():
                missing.append("Hausnummer der pflegebedürftigen Person")
            if not dependent.get("postal_code", "").strip():
                missing.append("PLZ der pflegebedürftigen Person")
            if not dependent.get("city", "").strip():
                missing.append("Ort der pflegebedürftigen Person")
            if not current_base.get("home_care_last_6_months", "").strip():
                missing.append("Pflege in häuslicher Umgebung in den letzten 6 Monaten")

        special_config = self.special_application_config(insurer_label)
        if special_config:
            for field in special_config.get("extra_fields", []):
                key = field["key"]
                if key == "birth_date":
                    if not dependent.get("birth_date", "").strip():
                        missing.append("Geburtsdatum der pflegebedürftigen Person")
                    elif not self.parse_date_value(dependent.get("birth_date", "")):
                        missing.append("Geburtsdatum der pflegebedürftigen Person im Format TT.MM.JJJJ")
                elif key == "dependent_address":
                    if not dependent.get("street", "").strip():
                        missing.append("Straße der pflegebedürftigen Person")
                    if not dependent.get("house_number", "").strip():
                        missing.append("Hausnummer der pflegebedürftigen Person")
                    if not dependent.get("postal_code", "").strip():
                        missing.append("PLZ der pflegebedürftigen Person")
                    if not dependent.get("city", "").strip():
                        missing.append("Ort der pflegebedürftigen Person")

        if missing:
            return {"missing": missing}

        period_from = entries[0]["date"].strftime("%d.%m.%Y")
        period_to = entries[-1]["date"].strftime("%d.%m.%Y")
        total_hours = sum(item["hours"] for item in entries)
        total_cost = sum(item["cost"] for item in entries)
        return {
            "missing": [],
            "base": current_base,
            "dependent": dependent,
            "care_person": care_person,
            "replacement": replacement,
            "entries": entries,
            "period_from": period_from,
            "period_to": period_to,
            "mode": mode,
            "total_hours": total_hours,
            "total_cost": total_cost,
            "month": month,
            "year": int(num(current_base.get("year", datetime.now().year)) or datetime.now().year),
        }

    def show_application_missing(self, insurer_label, missing):
        messagebox.showwarning(
            f"Antrag {insurer_label}",
            "Der Antrag kann noch nicht erzeugt werden.\n\nEs fehlen noch diese Angaben:\n- " + "\n- ".join(missing),
            parent=self,
        )

    def current_health_insurance(self):
        current_base = self.current_base()
        dependent = self.lookup_care_dependent_record(current_base.get("insured_person", ""), current_base.get("insurance_number", ""))
        return (dependent.get("health_insurance", "") or "").strip()

    def insurer_key(self, insurer_label):
        return (insurer_label or "").strip().casefold()

    def insurer_registry_entry(self, insurer_label):
        key = self.insurer_key(insurer_label)
        entry = INSURER_REGISTRY.get(key)
        if entry:
            return entry
        if insurer_label:
            return {
                "label": insurer_label,
                "mode": "internal_draft",
                "summary": "Interner Antragsentwurf in der App",
                "detail": (
                    "Für diese Krankenkasse ist noch kein einzeln recherchierter offizieller Verfahrensweg hinterlegt. "
                    "Die App kann einen allgemeinen Entwurf mit den bereits gepflegten Daten erstellen."
                ),
                "source_name": "",
                "source_url": "",
            }
        return {
            "label": "",
            "mode": "missing",
            "summary": "Keine Krankenkasse ausgewählt",
            "detail": "Bitte zuerst bei der pflegebedürftigen Person eine Krankenkasse auswählen.",
            "source_name": "",
            "source_url": "",
        }

    def special_application_config(self, insurer_label):
        return SPECIAL_APPLICATION_CONFIGS.get(self.insurer_key(insurer_label))

    def update_insurer_status_label(self):
        if not hasattr(self, "insurer_status_label"):
            return
        insurer_label = self.current_health_insurance()
        entry = self.insurer_registry_entry(insurer_label)
        if not insurer_label:
            self.insurer_status_label.configure(text="Krankenkassenweg: Bitte zuerst bei der pflegebedürftigen Person eine Krankenkasse auswählen.")
            return
        source = f" | Quelle: {entry['source_name']}" if entry.get("source_name") else ""
        self.insurer_status_label.configure(
            text=f"Krankenkassenweg für {insurer_label}: {entry['summary']} | {entry['detail']}{source}"
        )

    def open_current_insurer_source(self):
        insurer_label = self.current_health_insurance()
        entry = self.insurer_registry_entry(insurer_label)
        source_url = entry.get("source_url", "")
        if not source_url:
            messagebox.showinfo(
                "Krankenkassenweg",
                (
                    f"Für {insurer_label or 'die ausgewählte Krankenkasse'} ist aktuell keine direkte offizielle "
                    "Quelle im Register hinterlegt."
                ),
                parent=self,
            )
            return
        if self.open_web_target(source_url, "Krankenkassenweg"):
            self.status_var.set(f"Offizieller Krankenkassenweg geöffnet: {entry.get('label', insurer_label)}")

    def application_form_specs(self, insurer_label):
        common = [
            {"key": "insured_person", "label": "Pflegebedürftige Person", "readonly": True, "required": True},
            {"key": "insurance_number", "label": "Versichertennummer", "readonly": True, "required": True},
            {"key": "care_person", "label": "Pflegeperson", "readonly": True, "required": True},
            {"key": "care_person_address", "label": "Anschrift Pflegeperson", "required": True},
            {"key": "replacement_person", "label": "Ersatzpflegekraft", "readonly": True, "required": True},
            {"key": "replacement_person_address", "label": "Anschrift Ersatzpflegekraft", "required": True},
            {"key": "reason_text", "label": "Grund der Verhinderung", "required": True},
            {
                "key": "care_type",
                "label": "Art der Verhinderungspflege",
                "type": "combo",
                "options": ["Stundenweise Verhinderungspflege", "Ganztägige Verhinderungspflege"],
                "required": True,
            },
            {"key": "period_from", "label": "Zeitraum von", "required": True, "date": True},
            {"key": "period_to", "label": "Zeitraum bis", "required": True, "date": True},
            {"key": "relationship_relative", "label": "Bis zum 2. Grad verwandt / verschwägert", "type": "combo", "options": YES_NO_OPTIONS, "required": True},
            {"key": "shared_household", "label": "Gemeinsamer Haushalt", "type": "combo", "options": YES_NO_OPTIONS, "required": True},
            {"key": "total_hours", "label": "Stunden gesamt", "required": True},
            {"key": "total_cost", "label": "Kosten gesamt in EUR", "required": True},
        ]
        special_config = self.special_application_config(insurer_label)
        if self.insurer_key(insurer_label) == "vivida bkk":
            common[7]["options"] = ["Stundenweise Verhinderungspflege", "Tageweise Verhinderungspflege"]
            common[2:2] = [
                {"key": "birth_date", "label": "Geburtsdatum", "required": True, "date": True},
                {"key": "dependent_address", "label": "Anschrift pflegebedürftige Person", "required": True},
            ]
            common.extend(
                [
                    {"key": "home_care_last_6_months", "label": "Pflege in häuslicher Umgebung in den letzten 6 Monaten", "type": "combo", "options": YES_NO_OPTIONS, "required": True},
                    {"key": "short_term_care_transfer", "label": "Übertrag aus Kurzzeitpflege in EUR", "required": True},
                ]
            )
        elif special_config:
            common[2:2] = special_config.get("extra_fields", [])
        return common

    def build_application_form_defaults(self, insurer_label, context):
        current_base = context["base"]
        dependent = context["dependent"]
        care_person = context["care_person"]
        replacement = context["replacement"]
        defaults = {
            "insured_person": current_base.get("insured_person", ""),
            "insurance_number": current_base.get("insurance_number", ""),
            "care_person": current_base.get("care_person", ""),
            "care_person_address": f"{self.join_address_line(care_person)}, {self.join_postal_city(care_person)}".strip(", "),
            "replacement_person": current_base.get("replacement_person", ""),
            "replacement_person_address": f"{self.join_address_line(replacement)}, {self.join_postal_city(replacement)}".strip(", "),
            "reason_text": current_base.get("reason", ""),
            "care_type": "Stundenweise Verhinderungspflege" if context["mode"] == "stundenweise" else "Ganztägige Verhinderungspflege",
            "period_from": context["period_from"],
            "period_to": context["period_to"],
            "relationship_relative": self.bool_text(self.relationship_is_relative()),
            "shared_household": self.bool_text(self.residence_is_shared()),
            "total_hours": self.fmt(context["total_hours"]),
            "total_cost": self.money_fmt(context["total_cost"]).replace(" EUR", ""),
            "birth_date": dependent.get("birth_date", ""),
            "dependent_address": f"{self.join_address_line(dependent)}, {self.join_postal_city(dependent)}".strip(", "),
            "dependent_phone": "",
        }
        if self.insurer_key(insurer_label) == "vivida bkk":
            defaults.update(
                {
                    "care_type": "Stundenweise Verhinderungspflege" if context["mode"] == "stundenweise" else "Tageweise Verhinderungspflege",
                    "birth_date": dependent.get("birth_date", ""),
                    "dependent_address": f"{self.join_address_line(dependent)}, {self.join_postal_city(dependent)}".strip(", "),
                    "home_care_last_6_months": current_base.get("home_care_last_6_months", ""),
                    "short_term_care_transfer": self.fmt(current_base.get("short_term_care_transfer", 0)),
                }
            )
        return defaults

    def open_application_form(self):
        if not self.require_billing_care_grade():
            return
        insurer_label = self.current_health_insurance()
        if not insurer_label:
            messagebox.showinfo("Antrag", "Bitte zuerst bei der pflegebedürftigen Person eine Krankenkasse auswählen.", parent=self)
            return
        if not self.confirm_privacy_ready("Antrag ausfüllen"):
            return
        entry = self.insurer_registry_entry(insurer_label)
        mode = entry.get("mode")
        if mode == "official_pdf_external":
            if messagebox.askyesno(
                "Antrag",
                (
                    f"Für {insurer_label} ist im Register ein offizielles externes Formular hinterlegt.\n\n"
                    "Offizielle Quelle jetzt öffnen?"
                ),
                parent=self,
            ):
                self.open_current_insurer_source()
            return
        if mode == "homepage_external_with_draft":
            open_official = messagebox.askyesno(
                "Antrag",
                (
                    f"Für {insurer_label} ist eine offizielle Informationsseite hinterlegt.\n\n"
                    "Ja = offiziellen Kassenweg öffnen\n"
                    "Nein = internen Entwurf in der App ausfüllen"
                ),
                parent=self,
            )
            if open_official:
                self.open_current_insurer_source()
                return
        context = self.application_context(insurer_label)
        if context.get("missing"):
            self.show_application_missing(insurer_label, context["missing"])
            return
        dialog = ApplicationFormDialog(
            self,
            insurer_label,
            self.application_form_specs(insurer_label),
            self.build_application_form_defaults(insurer_label, context),
        )
        self.wait_window(dialog)
        if not dialog.result:
            return
        insurer_key = self.insurer_key(insurer_label)
        if insurer_key == "vivida bkk":
            pdf_path = self.save_vivida_application_pdf(dialog.result)
        elif insurer_key == "novitas bkk":
            pdf_path = self.save_novitas_application_pdf(dialog.result)
        elif self.special_application_config(insurer_label):
            pdf_path = self.save_special_application_pdf(insurer_label, dialog.result)
        else:
            pdf_path = self.save_generic_application_pdf(insurer_label, dialog.result)
        self.open_pdf_file(pdf_path)
        self.offer_print_pdf(pdf_path)

    def offer_print_pdf(self, path):
        try:
            should_print = messagebox.askyesno("Antrag", "PDF gespeichert. Jetzt drucken?", parent=self)
        except Exception:
            should_print = False
        if not should_print:
            return
        try:
            os.startfile(str(path), "print")
            self.status_var.set("PDF an Drucker übergeben")
        except OSError as exc:
            messagebox.showerror("Drucken", f"Die PDF-Datei konnte nicht gedruckt werden:\n{exc}", parent=self)

    def form_table(self, rows, content_width, styles, first_col_width=58 * mm):
        table = Table(
            [[self.pdf_paragraph(label, styles["cell_bold"]), self.pdf_paragraph(value, styles["cell"])] for label, value in rows],
            colWidths=[first_col_width, content_width - first_col_width],
        )
        table.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#666666")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("TOPPADDING", (0, 0), (-1, -1), 2),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ]
            )
        )
        return table

    def aggregate_month_entries(self, month):
        current_base = self.current_base()
        hourly_wage = num(current_base.get("hourly_wage", 0))
        aggregated = {}
        for row in self.current_months().get(month, []):
            normalized_row = normalize_month_entry(row)
            try:
                date_obj = datetime.strptime(normalized_row["date"], "%d.%m.%Y")
            except (KeyError, ValueError, TypeError):
                continue
            key = date_obj.strftime("%Y-%m-%d")
            item = aggregated.setdefault(
                key,
                {
                    "date": date_obj,
                    "status": ENTRY_STATUS_BILLABLE,
                    "budget_hours": 0.0,
                    "budget_cost": 0.0,
                    "extra_hours": 0.0,
                    "extra_cost": 0.0,
                    "absence_hours": 0.0,
                    "has_hospital": False,
                    "has_billable": False,
                },
            )
            if normalized_row.get("status") == ENTRY_STATUS_HOSPITAL:
                item["has_hospital"] = True
            else:
                budget_hours = num(normalized_row.get("budget_hours", 0))
                extra_hours = num(normalized_row.get("extra_hours", 0))
                absence_hours = num(normalized_row.get("absence_hours", 0)) or self.entry_total_hours(normalized_row)
                item["has_billable"] = True
                item["budget_hours"] += budget_hours
                item["budget_cost"] += num(normalized_row.get("budget_cost", 0)) or (budget_hours * hourly_wage)
                item["extra_hours"] += extra_hours
                item["extra_cost"] += num(normalized_row.get("extra_cost", 0)) or (extra_hours * hourly_wage)
                item["absence_hours"] += absence_hours
        for item in aggregated.values():
            if item["has_hospital"] and not item["has_billable"]:
                item["status"] = ENTRY_STATUS_HOSPITAL
            elif item["has_hospital"] and item["has_billable"]:
                item["status"] = ENTRY_STATUS_CONFLICT
            else:
                item["status"] = ENTRY_STATUS_BILLABLE
        return aggregated

    def entry_total_hours(self, entry):
        normalized_entry = normalize_month_entry(entry)
        if normalized_entry.get("status") == ENTRY_STATUS_HOSPITAL:
            return 0.0
        hours = num(normalized_entry.get("budget_hours", 0)) + num(normalized_entry.get("extra_hours", 0))
        return hours if hours else num(normalized_entry.get("absence_hours", 0))

    def entry_total_cost(self, entry):
        normalized_entry = normalize_month_entry(entry)
        if normalized_entry.get("status") == ENTRY_STATUS_HOSPITAL:
            return 0.0
        cost = num(normalized_entry.get("budget_cost", 0)) + num(normalized_entry.get("extra_cost", 0))
        if cost:
            return cost
        return self.entry_total_hours(normalized_entry) * num(self.current_base().get("hourly_wage", 0))

    def monthly_budget_limit(self):
        return (self.billing_annual_limit() or 0) / 12

    def monthly_days_limit(self):
        return num(self.current_base().get("annual_days_limit", 56.0)) / 12

    def hours_per_day_limit(self):
        limit = num(self.current_base().get("hourly_limit", 8.0))
        return limit if limit else 8.0

    def quarter_budget_breakdown(self):
        annual_budget = self.billing_annual_limit() or 0.0
        quarter_map = {
            "Q1": ["Januar", "Februar", "März"],
            "Q2": ["April", "Mai", "Juni"],
            "Q3": ["Juli", "August", "September"],
            "Q4": ["Oktober", "November", "Dezember"],
        }
        quarters = []
        total_spent = 0.0
        for quarter, months in quarter_map.items():
            cost = sum(self.totals(month)["cost"] for month in months)
            total_spent += cost
            percent = (cost / annual_budget * 100.0) if annual_budget else 0.0
            quarters.append({"label": quarter, "cost": cost, "percent": percent})

        remaining_budget = max(annual_budget - total_spent, 0.0)
        remaining_percent = (remaining_budget / annual_budget * 100.0) if annual_budget else 0.0
        over_budget = max(total_spent - annual_budget, 0.0)
        over_budget_percent = (over_budget / annual_budget * 100.0) if annual_budget else 0.0
        return {
            "annual_budget": annual_budget,
            "quarters": quarters,
            "total_spent": total_spent,
            "spent_percent": (total_spent / annual_budget * 100.0) if annual_budget else 0.0,
            "remaining_budget": remaining_budget,
            "remaining_percent": remaining_percent,
            "over_budget": over_budget,
            "over_budget_percent": over_budget_percent,
        }

    def budget_alert_config(self, breakdown):
        spent_percent = breakdown.get("spent_percent", 0.0)
        p = self.theme_palette_values or self.theme_palette("light")
        if self.billing_annual_limit() is None:
            return {"text": "Pflegegrad fehlt", "detail": "Bitte Pflegegrad der abrechnenden Person ergänzen.", "bg": p["warning_bg"], "fg": p["signal_fg"]}
        if breakdown.get("over_budget", 0.0) > 0:
            return {
                "text": "Budget überschritten",
                "detail": "Das Jahresbudget ist bereits überschritten. Bitte weitere Einträge prüfen.",
                "bg": p["danger_bg"],
                "fg": p["signal_fg"],
            }
        if spent_percent >= 85.0:
            return {
                "text": "Budget kritisch",
                "detail": "Das Jahresbudget ist fast ausgeschöpft.",
                "bg": p["warning_bg"],
                "fg": p["signal_fg"],
            }
        if spent_percent >= 60.0:
            return {
                "text": "Budget im Blick behalten",
                "detail": "Ein großer Teil des Jahresbudgets ist bereits verbraucht.",
                "bg": p["warning_bg"],
                "fg": p["signal_fg"],
            }
        return {
            "text": "Budget im grünen Bereich",
            "detail": "Das Jahresbudget hat aktuell noch ausreichend Reserve.",
            "bg": p["success_bg"],
            "fg": p["signal_fg"],
        }

    def year_entries(self):
        entries = []
        for month in MONTHS.values():
            entries.extend(self.current_months().get(month, []))
        return entries

    def annual_days_used(self):
        daily_hour_limit = self.hours_per_day_limit()
        if not daily_hour_limit:
            return 0.0
        return sum(self.entry_total_hours(entry) / daily_hour_limit for entry in self.year_entries())

    def daily_limit_violations(self):
        daily_hour_limit = self.hours_per_day_limit()
        if not daily_hour_limit:
            return 0
        return sum(1 for entry in self.year_entries() if self.entry_total_hours(entry) > daily_hour_limit + 1e-9)

    def data_completeness(self):
        current_base = self.current_base()
        dependent = self.lookup_care_dependent_record(current_base.get("insured_person", ""), current_base.get("insurance_number", ""))
        care_person = self.lookup_person_record("insured_people", current_base.get("care_person", ""))
        replacement = self.lookup_person_record("replacement_people", current_base.get("replacement_person", ""))
        checks = [
            ("Pflegebedürftige Person", bool(current_base.get("insured_person", "").strip())),
            ("Versichertennummer", bool(current_base.get("insurance_number", "").strip())),
            ("Pflegeperson", bool(current_base.get("care_person", "").strip())),
            ("Ersatzpflegekraft", bool(current_base.get("replacement_person", "").strip())),
            ("Grund der Abwesenheit", bool(current_base.get("reason", "").strip())),
            ("Beziehung zum Versicherten", bool(current_base.get("relationship", "").strip())),
            ("Wohnort", bool(current_base.get("residence", "").strip())),
            ("Pflegegrad", billing_2027.care_grade(dependent.get("care_level")) is not None),
            ("Geburtsdatum", bool(dependent.get("birth_date", "").strip())),
            ("Straße der pflegebedürftigen Person", bool(dependent.get("street", "").strip())),
            ("PLZ der pflegebedürftigen Person", bool(dependent.get("postal_code", "").strip())),
            ("Straße der Pflegeperson", bool(care_person.get("street", "").strip())),
            ("PLZ der Pflegeperson", bool(care_person.get("postal_code", "").strip())),
            ("Straße der Ersatzpflegekraft", bool(replacement.get("street", "").strip())),
            ("PLZ der Ersatzpflegekraft", bool(replacement.get("postal_code", "").strip())),
            ("Unterschrift der Ersatzpflegekraft", bool(replacement.get("signature_data", "").strip())),
            ("Bank", bool(dependent.get("bank", "").strip())),
            ("IBAN", bool(dependent.get("iban", "").strip())),
            ("BIC", bool(dependent.get("bic", "").strip())),
        ]
        total = len(checks)
        completed = sum(1 for _label, item in checks if item)
        percent = (completed / total * 100.0) if total else 0.0
        missing = [label for label, item in checks if not item]
        return completed, total, percent, missing

    def kpi_rows(self):
        breakdown = self.quarter_budget_breakdown()
        annual_budget = breakdown["annual_budget"]
        worst_quarter = max(breakdown["quarters"], key=lambda quarter: quarter["percent"], default={"label": "Q1", "percent": 0.0, "cost": 0.0})
        max_quarter = worst_quarter["percent"]
        annual_days_limit = max(num(self.current_base().get("annual_days_limit", 56.0)), 0.0)
        used_days = self.annual_days_used()
        used_days_percent = (used_days / annual_days_limit * 100.0) if annual_days_limit else 0.0
        violations = self.daily_limit_violations()
        completed, total, completeness_percent, missing_fields = self.data_completeness()
        remaining_budget = breakdown["annual_budget"] - breakdown["total_spent"]
        remaining_days = annual_days_limit - used_days
        daily_hour_limit = self.hours_per_day_limit()
        violation_dates = []
        for entry in self.year_entries():
            total_hours = self.entry_total_hours(entry)
            if total_hours > daily_hour_limit + 1e-9:
                violation_dates.append(f"{entry.get('date', '')} ({self.fmt(total_hours)} Std.)")

        rows = []
        rows.append(
            {
                "kpi": "Quartal max. 25 %",
                "actual": self.percent_fmt(max_quarter),
                "target": "<= 25,0 %",
                "status": "OK" if max_quarter <= 25.0 else ("Warnung" if max_quarter <= 30.0 else "Kritisch"),
                "detail": (
                    "Kein Quartal überschreitet derzeit das Ziel."
                    if max_quarter <= 25.0
                    else f"{worst_quarter['label']} liegt bei {self.percent_fmt(max_quarter)} und überschreitet das Quartalsziel."
                ),
            }
        )
        rows.append(
            {
                "kpi": "Jahresbudget",
                "actual": f"{self.money_fmt(breakdown['total_spent'])} ({self.percent_fmt(breakdown['spent_percent'])})",
                "target": f"<= {self.money_fmt(annual_budget)}",
                "status": "OK" if breakdown["spent_percent"] < 85.0 else ("Warnung" if breakdown["spent_percent"] < 100.0 else "Kritisch"),
                "detail": (
                    f"Restbudget: {self.money_fmt(max(remaining_budget, 0.0))}."
                    if breakdown["spent_percent"] < 100.0
                    else f"Budget überschritten um {self.money_fmt(abs(remaining_budget))}."
                ),
            }
        )
        rows.append(
            {
                "kpi": "Verbrauchstage",
                "actual": f"{self.decimal_fmt(used_days)} / {self.decimal_fmt(annual_days_limit)} ({self.percent_fmt(used_days_percent)})",
                "target": f"<= {self.decimal_fmt(annual_days_limit)} Tage",
                "status": "OK" if used_days_percent < 80.0 else ("Warnung" if used_days_percent < 100.0 else "Kritisch"),
                "detail": (
                    f"Resttage: {self.decimal_fmt(max(remaining_days, 0.0))}."
                    if used_days_percent < 100.0
                    else f"Tage überschritten um {self.decimal_fmt(abs(remaining_days))}."
                ),
            }
        )
        rows.append(
            {
                "kpi": "Tagesgrenze",
                "actual": f"{violations} Überschreitungen",
                "target": f"0 über {self.fmt(self.hours_per_day_limit())} Std./Tag",
                "status": "OK" if violations == 0 else ("Warnung" if violations <= 2 else "Kritisch"),
                "detail": (
                    "Keine Überschreitung der Tagesgrenze gefunden."
                    if violations == 0
                    else "Überschritten an: " + ", ".join(violation_dates[:3]) + (" ..." if len(violation_dates) > 3 else "")
                ),
            }
        )
        rows.append(
            {
                "kpi": "Stammdaten vollständig",
                "actual": f"{completed}/{total} ({self.percent_fmt(completeness_percent)})",
                "target": "100,0 %",
                "status": "OK" if completeness_percent >= 100.0 else ("Warnung" if completeness_percent >= 80.0 else "Kritisch"),
                "detail": (
                    "Alle geprüften Stammdaten sind vorhanden."
                    if not missing_fields
                    else "Fehlt: " + ", ".join(missing_fields)
                ),
            }
        )
        return rows

    def update_kpi_dashboard(self):
        if not hasattr(self, "kpi_tree"):
            return
        p = self.theme_palette_values or self.theme_palette("light")
        for item in self.kpi_tree.get_children():
            self.kpi_tree.delete(item)
        tag_by_status = {"OK": "ok", "Warnung": "warn", "Kritisch": "crit"}
        for row in self.kpi_rows():
            self.kpi_tree.insert(
                "",
                "end",
                values=(row["kpi"], row["actual"], row["target"], row["status"], row.get("detail", "")),
                tags=(tag_by_status[row["status"]],),
            )
        self.kpi_tree.tag_configure("ok", background=p["success_bg"], foreground=p["fg"])
        self.kpi_tree.tag_configure("warn", background=p["warning_bg"], foreground=p["fg"])
        self.kpi_tree.tag_configure("crit", background=p["danger_bg"], foreground=p["fg"])

    def shade_color(self, color, factor):
        value = color.lstrip("#")
        rgb = [int(value[index:index + 2], 16) for index in (0, 2, 4)]
        shaded = [max(0, min(255, round(channel * factor))) for channel in rgb]
        return f"#{shaded[0]:02x}{shaded[1]:02x}{shaded[2]:02x}"

    def update_quarter_budget_chart(self):
        if not hasattr(self, "quarter_chart_canvas"):
            return

        breakdown = self.quarter_budget_breakdown()
        canvas = self.quarter_chart_canvas
        canvas.delete("all")
        p = self.theme_palette_values or self.theme_palette("light")
        canvas.configure(bg=p["surface"])

        chart_items = []
        colors_by_label = {
            "Q1": "#3b82f6",
            "Q2": "#14b8a6",
            "Q3": "#f59e0b",
            "Q4": "#ef4444",
            "Restbudget": "#cbd5e1",
            "Über Budget": "#7c3aed",
        }
        for quarter in breakdown["quarters"]:
            if quarter["cost"] > 0:
                chart_items.append((quarter["label"], quarter["cost"], colors_by_label[quarter["label"]], quarter["percent"]))
        if breakdown["over_budget"] > 0:
            if breakdown["remaining_budget"] > 0:
                chart_items.append(("Restbudget", breakdown["remaining_budget"], colors_by_label["Restbudget"], breakdown["remaining_percent"]))
            chart_items.append(("Über Budget", breakdown["over_budget"], colors_by_label["Über Budget"], breakdown["over_budget_percent"]))
        else:
            chart_items.append(("Restbudget", breakdown["remaining_budget"], colors_by_label["Restbudget"], breakdown["remaining_percent"]))

        total_value = sum(item[1] for item in chart_items)
        if total_value <= 0:
            chart_items = [("Restbudget", 1.0, colors_by_label["Restbudget"], 100.0)]
            total_value = 1.0

        canvas_width = max(int(canvas.cget("width")), 220)
        canvas_height = max(int(canvas.cget("height")), 180)
        left = 18
        top = 14
        right = canvas_width - 18
        bottom = canvas_height - 30
        depth = 14
        start = 90.0
        for label, value, color, percent in chart_items:
            extent = (value / total_value) * 360.0
            canvas.create_arc(
                left,
                top + depth,
                right,
                bottom + depth,
                start=start,
                extent=-extent,
                fill=self.shade_color(color, 0.72),
                outline=self.shade_color(color, 0.62),
            )
            start -= extent

        start = 90.0
        for label, value, color, percent in chart_items:
            extent = (value / total_value) * 360.0
            canvas.create_arc(
                left,
                top,
                right,
                bottom,
                start=start,
                extent=-extent,
                fill=color,
                outline="#ffffff",
                width=1,
            )
            if percent >= 4.0:
                mid = start - (extent / 2.0)
                radius_x = (right - left) * 0.34
                radius_y = (bottom - top) * 0.28
                x = ((left + right) / 2.0) + (math.cos(math.radians(mid)) * radius_x)
                y = ((top + bottom) / 2.0) - (math.sin(math.radians(mid)) * radius_y)
                canvas.create_text(
                    x,
                    y,
                    text=f"{label}\n{self.percent_fmt(percent)}",
                    font=UI_FONT_SMALL_BOLD,
                    fill=p["fg"],
                    justify="center",
                )
            start -= extent

        canvas.create_oval(left + 56, top + 42, right - 56, bottom - 12, fill=p["surface"], outline="")
        canvas.create_text((left + right) / 2, top + 60, text="Verbraucht", font=UI_FONT_MEDIUM_BOLD, fill=p["fg"])
        center_text = f"{min(breakdown['spent_percent'], 999.9):.1f} %"
        canvas.create_text((left + right) / 2, top + 88, text=center_text.replace(".", ","), font=UI_FONT_LARGE_BOLD, fill=p["fg"])
        canvas.create_text((left + right) / 2, top + 108, text=self.money_fmt(breakdown["total_spent"]), font=UI_FONT_SMALL, fill=p["muted"])

        legend_lines = ["Quartalsverbrauch vom Jahresbudget"]
        for quarter in breakdown["quarters"]:
            legend_lines.append(f"{quarter['label']}: {self.percent_fmt(quarter['percent'])} ({self.money_fmt(quarter['cost'])})")
        legend_lines.append(f"Restbudget: {self.percent_fmt(breakdown['remaining_percent'])} ({self.money_fmt(breakdown['remaining_budget'])})")
        if breakdown["over_budget"] > 0:
            legend_lines.append(f"Über Budget: {self.percent_fmt(breakdown['over_budget_percent'])} ({self.money_fmt(breakdown['over_budget'])})")
        self.quarter_chart_legend.configure(text="\n".join(legend_lines))
        self.quarter_rest_label.configure(text=f"Restbudget aktuell: {self.money_fmt(breakdown['remaining_budget'])} ({self.percent_fmt(breakdown['remaining_percent'])})")
        self.quarter_spent_label.configure(text=f"Verbraucht bisher: {self.money_fmt(breakdown['total_spent'])} ({self.percent_fmt(breakdown['spent_percent'])})")
        alert = self.budget_alert_config(breakdown)
        self.quarter_alert_label.configure(text=f"{alert['text']}: {alert['detail']}", bg=alert["bg"], fg=alert["fg"])
        self.update_kpi_dashboard()

    def selected_index(self, tree):
        sel = tree.selection()
        return None if not sel else tree.index(sel[0])

    def refresh_people(self):
        for tree in (self.rep_tree, self.ins_tree, self.dep_tree):
            for item in tree.get_children():
                tree.delete(item)
        for p in self.data["replacement_people"]:
            self.rep_tree.insert(
                "",
                "end",
                values=(
                    p.get("name", ""),
                    p.get("street", ""),
                    p.get("house_number", ""),
                    p.get("postal_code", ""),
                    p.get("city", ""),
                    "Ja" if p.get("signature_data", "") else "Nein",
                ),
            )
        for p in self.data["insured_people"]:
            self.ins_tree.insert("", "end", values=(p.get("name", ""), p.get("street", ""), p.get("house_number", ""), p.get("postal_code", ""), p.get("city", "")))
        for p in self.data["care_dependent_people"]:
            self.dep_tree.insert(
                "",
                "end",
                values=(
                    p.get("name", ""),
                    p.get("insurance_number", ""),
                    p.get("health_insurance", ""),
                    p.get("birth_date", ""),
                    p.get("care_level", ""),
                    p.get("street", ""),
                    p.get("house_number", ""),
                    p.get("postal_code", ""),
                    p.get("city", ""),
                    self.dependent_account_owner(p, p.get("name", "")),
                    p.get("bank", ""),
                    p.get("bic", ""),
                    p.get("iban", ""),
                ),
            )
        self.update_base_dropdowns()
        self.update_rep_signature_status()
        self.update_hourly_wage_label()
        self.refresh_summary()

    def open_selected_customer(self):
        i = self.selected_index(self.dep_tree)
        if i is None:
            return
        person = self.data["care_dependent_people"][i]
        customer_id = self.ensure_customer_record(person.get("name", ""), person.get("insurance_number", ""), self.billing_year_value())
        self.switch_customer(customer_id)
        self.status_var.set(f"Einzelabrechnung geöffnet: {self.current_customer_label()}")

    def refresh_month(self):
        for item in self.month_tree.get_children():
            self.month_tree.delete(item)
        palette = self.theme_palette_values or self.theme_palette("light")
        self.month_tree.tag_configure("hospital", background=palette["danger_bg"], foreground=palette["signal_fg"])
        month = self.month_var.get()
        rows = self.current_months().get(month, [])
        rows.sort(key=lambda x: self.parse_entry_date(normalize_month_entry(x).get("date", "")) or datetime.max)
        used_cost = 0.0
        used_day_fraction = 0.0
        monthly_budget = self.monthly_budget_limit()
        monthly_days = self.monthly_days_limit()
        daily_hour_limit = self.hours_per_day_limit()
        for r in rows:
            normalized_row = normalize_month_entry(r)
            status = normalized_row.get("status", ENTRY_STATUS_BILLABLE)
            total_hours = self.entry_total_hours(normalized_row)
            total_cost = self.entry_total_cost(normalized_row)
            used_cost += total_cost
            used_day_fraction += total_hours / daily_hour_limit if daily_hour_limit else 0.0
            remaining_budget = monthly_budget - used_cost
            remaining_days = monthly_days - used_day_fraction
            self.month_tree.insert(
                "",
                "end",
                values=(
                    normalized_row["date"],
                    "" if status == ENTRY_STATUS_BILLABLE else status,
                    self.fmt(total_hours),
                    self.fmt(total_cost),
                    self.fmt(remaining_budget),
                    self.fmt(remaining_days),
                ),
                tags=("hospital",) if status == ENTRY_STATUS_HOSPITAL else (),
            )
        self.refresh_summary()

    def totals(self, month):
        total = {"hours": 0.0, "cost": 0.0}
        for row in self.current_months().get(month, []):
            total["hours"] += self.entry_total_hours(row)
            total["cost"] += self.entry_total_cost(row)
        return total

    def refresh_summary(self):
        for item in self.summary_tree.get_children():
            self.summary_tree.delete(item)
        grand = {"hours": 0.0, "cost": 0.0}
        monthly_budget = self.monthly_budget_limit()
        monthly_days = self.monthly_days_limit()
        daily_hour_limit = self.hours_per_day_limit()
        for month in MONTHS.values():
            t = self.totals(month)
            for key in grand:
                grand[key] += t[key]
            remaining_budget = monthly_budget - t["cost"]
            remaining_days = monthly_days - (t["hours"] / daily_hour_limit if daily_hour_limit else 0.0)
            self.summary_tree.insert("", "end", values=(month, self.fmt(t["hours"]), self.fmt(t["cost"]), self.fmt(remaining_budget), self.fmt(remaining_days)))
        self.summary_tree.insert("", "end", values=("Gesamt", self.fmt(grand["hours"]), self.fmt(grand["cost"]), self.fmt((monthly_budget * 12) - grand["cost"]), self.fmt(num(self.current_base().get("annual_days_limit", 56.0)) - (grand["hours"] / daily_hour_limit if daily_hour_limit else 0.0))), tags=("sum",))
        self.summary_tree.tag_configure("sum", background="#eaf3ff")
        self.update_quarter_budget_chart()
        self.refresh_quarter()

    def add_rep(self):
        d = Dialog(self, "Ersatzpflegeperson", [("name", "Name"), ("street", "Strasse"), ("house_number", "Hausnummer"), ("postal_code", "PLZ"), ("city", "Ort")])
        self.wait_window(d)
        if d.result:
            d.result.setdefault("signature_name", "")
            d.result.setdefault("signature_data", "")
            self.data["replacement_people"].append(d.result)
            self.refresh_people()

    def edit_rep(self):
        i = self.selected_index(self.rep_tree)
        if i is None:
            return
        d = Dialog(self, "Ersatzpflegeperson", [("name", "Name"), ("street", "Strasse"), ("house_number", "Hausnummer"), ("postal_code", "PLZ"), ("city", "Ort")], self.data["replacement_people"][i])
        self.wait_window(d)
        if d.result:
            d.result["signature_name"] = self.data["replacement_people"][i].get("signature_name", "")
            d.result["signature_data"] = self.data["replacement_people"][i].get("signature_data", "")
            self.data["replacement_people"][i] = d.result
            self.refresh_people()

    def del_rep(self):
        i = self.selected_index(self.rep_tree)
        if i is not None:
            del self.data["replacement_people"][i]
            self.refresh_people()

    def update_rep_signature_status(self):
        if not hasattr(self, "rep_signature_var"):
            return
        i = self.selected_index(self.rep_tree)
        if i is None or i >= len(self.data.get("replacement_people", [])):
            self.rep_signature_var.set("Keine Ersatzpflegekraft ausgewählt")
            return
        person = self.data["replacement_people"][i]
        if person.get("signature_data", ""):
            source_name = person.get("signature_name", "") or "Bild hinterlegt"
            self.rep_signature_var.set(f"Unterschrift hinterlegt: {source_name}")
        else:
            self.rep_signature_var.set("Noch keine Unterschrift hinterlegt")

    def set_rep_signature(self):
        i = self.selected_index(self.rep_tree)
        if i is None:
            messagebox.showinfo("Unterschrift", "Bitte zuerst eine Ersatzpflegekraft auswählen.", parent=self)
            return
        path = filedialog.askopenfilename(
            title="Unterschrift auswählen",
            filetypes=[("Bilddateien", "*.png *.jpg *.jpeg"), ("PNG", "*.png"), ("JPEG", "*.jpg *.jpeg")],
        )
        if not path:
            return
        try:
            with open(path, "rb") as image_file:
                encoded = base64.b64encode(image_file.read()).decode("ascii")
        except OSError as exc:
            messagebox.showerror("Unterschrift", f"Die Bilddatei konnte nicht gelesen werden:\n{exc}", parent=self)
            return
        self.data["replacement_people"][i]["signature_name"] = Path(path).name
        self.data["replacement_people"][i]["signature_data"] = encoded
        self.refresh_people()
        if self.current_file:
            self.save_current_file_silently()
        self.status_var.set(f"Unterschrift hinterlegt für {self.data['replacement_people'][i].get('name', '')}")

    def clear_rep_signature(self):
        i = self.selected_index(self.rep_tree)
        if i is None:
            messagebox.showinfo("Unterschrift", "Bitte zuerst eine Ersatzpflegekraft auswählen.", parent=self)
            return
        self.data["replacement_people"][i]["signature_name"] = ""
        self.data["replacement_people"][i]["signature_data"] = ""
        self.refresh_people()
        if self.current_file:
            self.save_current_file_silently()
        self.status_var.set(f"Unterschrift entfernt für {self.data['replacement_people'][i].get('name', '')}")

    def add_ins(self):
        d = Dialog(self, "Pflegeperson", [("name", "Name"), ("street", "Strasse"), ("house_number", "Hausnummer"), ("postal_code", "PLZ"), ("city", "Ort")])
        self.wait_window(d)
        if d.result:
            self.data["insured_people"].append(d.result)
            self.refresh_people()

    def edit_ins(self):
        i = self.selected_index(self.ins_tree)
        if i is None:
            return
        d = Dialog(self, "Pflegeperson", [("name", "Name"), ("street", "Strasse"), ("house_number", "Hausnummer"), ("postal_code", "PLZ"), ("city", "Ort")], self.data["insured_people"][i])
        self.wait_window(d)
        if d.result:
            self.data["insured_people"][i] = d.result
            self.refresh_people()

    def del_ins(self):
        i = self.selected_index(self.ins_tree)
        if i is not None:
            del self.data["insured_people"][i]
            self.refresh_people()

    def add_dep(self):
        d = CareDependentDialog(self)
        self.wait_window(d)
        if d.result:
            self.data["care_dependent_people"].append(d.result)
            cid = self.ensure_customer_record(d.result.get("name", ""), d.result.get("insurance_number", ""), self.billing_year_value())
            self.data["current_customer_id"] = cid
            self.sync_root_snapshots()
            self.refresh_people()
            self.load_customer_into_form()
            self.refresh_month()
            self.refresh_summary()

    def edit_dep(self):
        i = self.selected_index(self.dep_tree)
        if i is None:
            return
        old_person = deepcopy(self.data["care_dependent_people"][i])
        d = CareDependentDialog(self, self.data["care_dependent_people"][i])
        self.wait_window(d)
        if d.result:
            self.data["care_dependent_people"][i] = d.result
            current_selection = self.data.get("current_customer_id", "")
            old_ids = self.matching_customer_ids(old_person.get("name", ""), old_person.get("insurance_number", ""))
            for old_id in old_ids:
                record = self.data["customers"].pop(old_id)
                record["base"]["insured_person"] = d.result.get("name", "")
                record["base"]["insurance_number"] = d.result.get("insurance_number", "")
                record_year = int(num(record["base"].get("year", datetime.now().year)) or datetime.now().year)
                new_id = self.customer_record_id(d.result.get("name", ""), d.result.get("insurance_number", ""), record_year)
                if new_id in self.data["customers"]:
                    target_record = self.data["customers"][new_id]
                    for month_name in MONTHS.values():
                        target_record["months"][month_name].extend(record["months"].get(month_name, []))
                    target_record["base"].update(record["base"])
                else:
                    self.data["customers"][new_id] = record
                if current_selection == old_id:
                    current_selection = new_id
            if not old_ids:
                current_selection = self.ensure_customer_record(d.result.get("name", ""), d.result.get("insurance_number", ""), self.billing_year_value())
            self.data["current_customer_id"] = current_selection
            self.sync_root_snapshots()
            self.refresh_people()
            self.load_customer_into_form()
            self.refresh_month()
            self.refresh_summary()

    def del_dep(self):
        i = self.selected_index(self.dep_tree)
        if i is not None:
            person = self.data["care_dependent_people"][i]
            customer_ids = self.matching_customer_ids(person.get("name", ""), person.get("insurance_number", ""))
            del self.data["care_dependent_people"][i]
            for cid in customer_ids:
                if cid in self.data["customers"]:
                    del self.data["customers"][cid]
            if not self.data["customers"]:
                fallback_id = self.ensure_customer_record("", "", datetime.now().year)
                self.data["current_customer_id"] = fallback_id
            elif self.data.get("current_customer_id") in customer_ids:
                self.data["current_customer_id"] = next(iter(self.data["customers"]))
            self.sync_root_snapshots()
            self.refresh_people()
            self.load_customer_into_form()
            self.refresh_month()
            self.refresh_summary()

    def build_base_tab(self):
        labels = {
            "year": "Abrechnungsjahr",
            "insured_person": "Pflegebedürftige Person",
            "insurance_number": "Versichertennummer",
            "care_person": "Pflegeperson",
            "replacement_person": "Ersatzpflegekraft",
            "reason": "Grund der Abwesenheit",
            "relationship": "Beziehung zum Versicherten",
            "residence": "Wohnort",
            "home_care_last_6_months": "Pflege in häuslicher Umgebung in den letzten 6 Monaten",
            "short_term_care_transfer": "Übertrag aus Kurzzeitpflege in EUR (vivida BKK)",
        }
        self.tab_base.columnconfigure(0, weight=1)
        self.tab_base.rowconfigure(0, weight=1)

        base_canvas = tk.Canvas(self.tab_base, highlightthickness=0, bd=0)
        base_canvas.grid(row=0, column=0, sticky="nsew")
        base_scrollbar = ttk.Scrollbar(self.tab_base, orient="vertical", command=base_canvas.yview)
        base_scrollbar.grid(row=0, column=1, sticky="ns")
        base_canvas.configure(yscrollcommand=base_scrollbar.set)

        content = ttk.Frame(base_canvas, style="App.TFrame")
        canvas_window = base_canvas.create_window((0, 0), window=content, anchor="nw")

        def on_content_configure(_event):
            base_canvas.configure(scrollregion=base_canvas.bbox("all"))

        def on_canvas_configure(event):
            base_canvas.itemconfigure(canvas_window, width=event.width)

        def on_mousewheel(event):
            delta = event.delta
            if delta == 0:
                return
            base_canvas.yview_scroll(int(-delta / 120), "units")

        content.bind("<Configure>", on_content_configure)
        base_canvas.bind("<Configure>", on_canvas_configure)
        base_canvas.bind("<Enter>", lambda _event: base_canvas.bind_all("<MouseWheel>", on_mousewheel))
        base_canvas.bind("<Leave>", lambda _event: base_canvas.unbind_all("<MouseWheel>"))

        content.columnconfigure(0, weight=1)
        main_card = ttk.Frame(content, style="Card.TFrame", padding=(18, 16))
        main_card.grid(row=0, column=0, sticky="ew")
        main_card.columnconfigure(0, weight=1)

        ttk.Label(main_card, text="Stammdaten und Abrechnungsbasis", style="PageTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            main_card,
            text="Alle Stammdaten werden kundenbezogen gespeichert und direkt für Monatsabrechnungen, Jahresübersichten, KPI-Auswertung und Anträge verwendet.",
            style="MutedWrap.TLabel",
            wraplength=980,
            justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(6, 12))

        self.base_fields = {}
        form_area = ttk.Frame(main_card, style="Card.TFrame")
        form_area.grid(row=2, column=0, sticky="ew")
        form_area.columnconfigure(0, weight=1)
        form_area.columnconfigure(1, weight=1)

        left_form = ttk.Frame(form_area, style="Card.TFrame")
        left_form.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        left_form.columnconfigure(1, weight=1)

        right_form = ttk.Frame(form_area, style="Card.TFrame")
        right_form.grid(row=0, column=1, sticky="nsew")
        right_form.columnconfigure(1, weight=1)

        keys = list(labels.keys())
        split_index = math.ceil(len(keys) / 2)
        left_keys = keys[:split_index]
        right_keys = keys[split_index:]

        for row, key in enumerate(left_keys):
            ttk.Label(left_form, text=labels[key]).grid(row=row, column=0, sticky="w", pady=6, padx=(0, 10))
            if key in {"insured_person", "care_person", "replacement_person"}:
                field = ttk.Combobox(left_form, textvariable=self.base_vars[key], state="readonly", width=26)
                field.bind("<<ComboboxSelected>>", lambda _event, selected_key=key: self.on_person_selection(selected_key))
            elif key == "reason":
                field = ttk.Combobox(left_form, textvariable=self.base_vars[key], state="readonly", width=26)
            elif key == "relationship":
                field = ttk.Combobox(left_form, textvariable=self.base_vars[key], state="readonly", width=26)
            elif key == "residence":
                field = ttk.Combobox(left_form, textvariable=self.base_vars[key], state="readonly", width=26)
            elif key == "home_care_last_6_months":
                field = ttk.Combobox(left_form, textvariable=self.base_vars[key], state="readonly", width=26)
            elif key == "insurance_number":
                field = ttk.Entry(left_form, textvariable=self.base_vars[key], width=28, state="readonly")
            else:
                field = ttk.Entry(left_form, textvariable=self.base_vars[key], width=28)
            field.grid(row=row, column=1, sticky="ew", pady=6)
            self.base_fields[key] = field

        for row, key in enumerate(right_keys):
            ttk.Label(right_form, text=labels[key]).grid(row=row, column=0, sticky="w", pady=6, padx=(0, 10))
            if key in {"insured_person", "care_person", "replacement_person"}:
                field = ttk.Combobox(right_form, textvariable=self.base_vars[key], state="readonly", width=26)
                field.bind("<<ComboboxSelected>>", lambda _event, selected_key=key: self.on_person_selection(selected_key))
            elif key == "reason":
                field = ttk.Combobox(right_form, textvariable=self.base_vars[key], state="readonly", width=26)
            elif key == "relationship":
                field = ttk.Combobox(right_form, textvariable=self.base_vars[key], state="readonly", width=26)
            elif key == "residence":
                field = ttk.Combobox(right_form, textvariable=self.base_vars[key], state="readonly", width=26)
            elif key == "home_care_last_6_months":
                field = ttk.Combobox(right_form, textvariable=self.base_vars[key], state="readonly", width=26)
            elif key == "insurance_number":
                field = ttk.Entry(right_form, textvariable=self.base_vars[key], width=28, state="readonly")
            else:
                field = ttk.Entry(right_form, textvariable=self.base_vars[key], width=28)
            field.grid(row=row, column=1, sticky="ew", pady=6)
            self.base_fields[key] = field

        quarter_card = ttk.Frame(content, style="Card.TFrame", padding=(18, 16))
        quarter_card.grid(row=1, column=0, sticky="ew", pady=(14, 0))
        quarter_card.columnconfigure(0, weight=1)
        self.quarter_chart_title = ttk.Label(quarter_card, text="Budgetverbrauch pro Quartal", style="PageTitle.TLabel")
        self.quarter_chart_title.grid(row=0, column=0, sticky="w", pady=(0, 6))
        quarter_frame = ttk.Frame(quarter_card, style="Card.TFrame")
        quarter_frame.grid(row=1, column=0, sticky="ew")
        quarter_frame.columnconfigure(1, weight=1)
        self.quarter_chart_canvas = tk.Canvas(quarter_frame, width=320, height=220, bg="#f8fafc", highlightthickness=0)
        self.quarter_chart_canvas.grid(row=0, column=0, sticky="nw")
        quarter_info = ttk.Frame(quarter_frame, style="Card.TFrame")
        quarter_info.grid(row=0, column=1, sticky="nsew", padx=(14, 0))
        quarter_info.columnconfigure(0, weight=1)
        self.quarter_rest_label = ttk.Label(quarter_info, text="", style="CardValue.TLabel")
        self.quarter_rest_label.grid(row=0, column=0, sticky="w")
        self.quarter_spent_label = ttk.Label(quarter_info, text="", style="CardValue.TLabel")
        self.quarter_spent_label.grid(row=1, column=0, sticky="w", pady=(4, 0))
        self.quarter_alert_label = tk.Label(quarter_info, text="", anchor="w", justify="left", padx=10, pady=8)
        self.quarter_alert_label.grid(row=2, column=0, sticky="ew", pady=(10, 10))
        self.quarter_chart_legend = ttk.Label(quarter_info, text="", style="MutedWrap.TLabel", justify="left", wraplength=560)
        self.quarter_chart_legend.grid(row=3, column=0, sticky="nw")

        base_row = 2
        self.hourly_wage_label = ttk.Label(main_card, text="", style="CardValue.TLabel")
        self.hourly_wage_label.grid(row=base_row, column=0, sticky="w", pady=(10, 0))
        self.annual_budget_label = ttk.Label(main_card, text="", style="CardValue.TLabel")
        self.annual_budget_label.grid(row=base_row + 1, column=0, sticky="w", pady=(4, 0))
        self.limits_label = ttk.Label(main_card, text="", style="MutedWrap.TLabel", justify="left", wraplength=980)
        self.limits_label.grid(row=base_row + 2, column=0, sticky="w", pady=(4, 0))
        self.monthly_breakdown_label = ttk.Label(main_card, text="", style="MutedWrap.TLabel", justify="left", wraplength=980)
        self.monthly_breakdown_label.grid(row=base_row + 3, column=0, sticky="w", pady=(4, 0))
        self.customer_hint_label = ttk.Label(
            main_card,
            text="Jede Pflegebedürftige Person wird als eigener Kunde mit eigener Einzelabrechnung geführt.",
            style="MutedWrap.TLabel",
            justify="left",
            wraplength=980,
        )
        self.customer_hint_label.grid(row=base_row + 4, column=0, sticky="w", pady=(8, 0))
        self.retention_status_label = ttk.Label(main_card, text="", style="MutedWrap.TLabel", justify="left", wraplength=980)
        self.retention_status_label.grid(row=base_row + 5, column=0, sticky="w", pady=(4, 0))
        self.insurer_status_label = ttk.Label(main_card, text="", style="MutedWrap.TLabel", justify="left", wraplength=980)
        self.insurer_status_label.grid(row=base_row + 6, column=0, sticky="w", pady=(4, 0))
        self.privacy_level_label = ttk.Label(main_card, text="", style="MutedWrap.TLabel", justify="left", wraplength=980)
        self.privacy_level_label.grid(row=base_row + 7, column=0, sticky="w", pady=(4, 0))
        action_bar = ttk.Frame(main_card, style="Card.TFrame")
        action_bar.grid(row=base_row + 8, column=0, sticky="ew", pady=(12, 0))
        action_bar.columnconfigure(0, weight=1)
        action_bar.columnconfigure(1, weight=1)

        left_actions = ttk.Frame(action_bar, style="Card.TFrame")
        left_actions.grid(row=0, column=0, sticky="w")
        ttk.Button(left_actions, text="Antrag ausfüllen", command=self.open_application_form, style="Primary.TButton").pack(side="left")
        ttk.Button(left_actions, text="Kassenweg öffnen", command=self.open_current_insurer_source, style="Soft.TButton").pack(side="left", padx=(12, 0))
        ttk.Checkbutton(
            left_actions,
            text="Antrag genehmigt",
            variable=self.application_approved_var,
            command=self.toggle_application_approved,
            style="Card.TCheckbutton",
        ).pack(side="left", padx=(16, 0))

        right_actions = ttk.Frame(action_bar, style="Card.TFrame")
        right_actions.grid(row=0, column=1, sticky="e")
        ttk.Button(right_actions, text="Löschfrist festlegen", command=self.open_retention_dialog, style="Soft.TButton").pack(side="left")
        ttk.Button(right_actions, text="Einwilligungen", command=self.open_privacy_consent_dialog, style="Soft.TButton").pack(side="left", padx=(12, 0))
        ttk.Button(right_actions, text="Stundenlohn ändern", command=self.open_settings, style="Soft.TButton").pack(side="left", padx=(12, 0))
        ttk.Button(right_actions, text="Änderungen übernehmen", command=self.apply_base, style="Primary.TButton").pack(side="left", padx=(12, 0))

    def update_base_dropdowns(self):
        self.base_fields["insured_person"]["values"] = option_values(
            self.base_vars["insured_person"].get(),
            [person.get("name", "") for person in self.data["care_dependent_people"] if person.get("name", "")],
        )
        self.base_fields["care_person"]["values"] = option_values(
            self.base_vars["care_person"].get(),
            [person.get("name", "") for person in self.data["insured_people"] if person.get("name", "")],
        )
        self.base_fields["replacement_person"]["values"] = option_values(
            self.base_vars["replacement_person"].get(),
            [person.get("name", "") for person in self.data["replacement_people"] if person.get("name", "")],
        )

    def update_base_lists(self):
        self.update_base_dropdowns()
        self.base_fields["reason"]["values"] = option_values(self.base_vars["reason"].get(), REASON_OPTIONS)
        self.base_fields["relationship"]["values"] = option_values(self.base_vars["relationship"].get(), RELATIONSHIP_OPTIONS)
        self.base_fields["residence"]["values"] = option_values(self.base_vars["residence"].get(), RESIDENCE_OPTIONS)
        self.base_fields["home_care_last_6_months"]["values"] = option_values(self.base_vars["home_care_last_6_months"].get(), YES_NO_OPTIONS)

    def lookup_insurance_number(self, name):
        selected_name = (name or "").strip()
        if not selected_name:
            return ""
        for person in self.data["care_dependent_people"]:
            if person.get("name", "").strip() == selected_name:
                return person.get("insurance_number", "")
        return ""

    def on_person_selection(self, selected_key):
        if selected_key == "insured_person":
            selected_name = self.base_vars["insured_person"].get()
            insurance_number = self.lookup_insurance_number(selected_name)
            self.base_vars["insurance_number"].set(insurance_number)
            self.switch_customer(self.ensure_customer_record(selected_name, insurance_number, self.billing_year_value()))
            self.update_insurer_status_label()
        elif selected_key == "care_person":
            insurance_number = self.lookup_insurance_number(self.base_vars["care_person"].get())
            if insurance_number:
                self.base_vars["insurance_number"].set(insurance_number)

    def update_hourly_wage_label(self):
        current_base = self.current_base()
        hourly_wage = current_base.get("hourly_wage", 0)
        billing_limit = self.billing_annual_limit()
        annual_budget = billing_limit or 0.0
        annual_days_limit = current_base.get("annual_days_limit", 56.0)
        hourly_limit = current_base.get("hourly_limit", 8.0)

        monthly_budget = annual_budget / 12 if annual_budget else 0
        monthly_hours = monthly_budget / hourly_wage if hourly_wage else 0
        monthly_days_from_limit = annual_days_limit / 12 if annual_days_limit else 0
        monthly_days_from_budget = monthly_hours / hourly_limit if hourly_limit else 0

        self.hourly_wage_label.configure(text=f"Stundenlohn: {self.fmt(hourly_wage)} EUR")
        budget_label = f"Jahresbudget Verhinderungspflege: {self.money_fmt(annual_budget)}"
        if current_base.get("year") == 2027:
            grade = self.current_care_grade()
            budget_label = (
                f"Jahreshöchstbetrag 2027 laut Beschluss · Pflegegrad {grade}: {self.money_fmt(billing_limit)}"
                if grade else "Jahreshöchstbetrag 2027: Bitte Pflegegrad hinterlegen."
            )
        self.annual_budget_label.configure(text=budget_label)
        self.limits_label.configure(
            text=f"Zeitliche Grenzen: {self.fmt(annual_days_limit)} Tage pro Kalenderjahr, {self.fmt(hourly_limit)} Stunden pro Tag für stundenweise Pflege"
        )
        self.monthly_breakdown_label.configure(
            text=(
                f"Monatliche Aufteilung: {self.fmt(monthly_budget)} EUR pro Monat, "
                f"{self.fmt(monthly_hours)} Stunden pro Monat, "
                f"{self.fmt(monthly_days_from_limit)} Tage pro Monat nach Zeitlimit, "
                f"{self.fmt(monthly_days_from_budget)} Tage pro Monat nach Budget"
            )
        )
        if current_base.get("year") == 2027:
            self.monthly_breakdown_label.configure(text="Jahresbetrag. Bereits genutzte Kurzzeitpflege und Akutversorgung bitte in der Budgetvorschau berücksichtigen.")
        self.update_insurer_status_label()
        self.update_quarter_budget_chart()

    def load(self, data, prompt_customer=False):
        self.data = normalize_data(data)
        self.load_customer_into_form()
        self.refresh_people()
        self.refresh_month()
        self.refresh_summary()
        self.status_var.set(self.data["meta"].get("source", "Bereit") or "Bereit")
        due = self.due_customers()
        if due:
            self.status_var.set(f"Achtung: {len(due)} Kunde(n) sind löschreif")
        if prompt_customer:
            self.open_customer_selection_dialog(force=True)

    def apply_base(self):
        current_base = self.current_base()
        previous_customer_id = self.current_customer_id()
        previous_year = int(num(current_base.get("year", datetime.now().year)) or datetime.now().year)
        current_wage = current_base.get("hourly_wage", num(self.base_vars["hourly_wage"].get()))
        current_budget = current_base.get("annual_budget", 3539.0)
        current_days_limit = current_base.get("annual_days_limit", 56.0)
        current_hourly_limit = current_base.get("hourly_limit", 8.0)
        insurance_number = self.base_vars["insurance_number"].get().strip() or self.lookup_insurance_number(self.base_vars["insured_person"].get())
        updated_base = {
            "year": int(num(self.base_vars["year"].get()) or datetime.now().year),
            "insured_person": self.base_vars["insured_person"].get().strip(),
            "insurance_number": insurance_number,
            "care_person": self.base_vars["care_person"].get().strip(),
            "replacement_person": self.base_vars["replacement_person"].get().strip(),
            "reason": self.base_vars["reason"].get().strip(),
            "relationship": self.base_vars["relationship"].get().strip(),
            "residence": self.base_vars["residence"].get().strip(),
            "home_care_last_6_months": self.base_vars["home_care_last_6_months"].get().strip(),
            "short_term_care_transfer": num(self.base_vars["short_term_care_transfer"].get()),
            "annual_budget": current_budget,
            "annual_days_limit": current_days_limit,
            "hourly_limit": current_hourly_limit,
            "hourly_wage": current_wage,
            "application_approved": self.application_approved_var.get(),
            "retention_until": current_base.get("retention_until", ""),
            "retention_note": current_base.get("retention_note", ""),
            "privacy_notice_date": current_base.get("privacy_notice_date", ""),
            "consent_data_processing": bool_value(current_base.get("consent_data_processing", False)),
            "consent_data_transfer": bool_value(current_base.get("consent_data_transfer", False)),
            "consent_pdf_documentation": bool_value(current_base.get("consent_pdf_documentation", False)),
            "consent_signature_date": current_base.get("consent_signature_date", ""),
            "consent_representative": current_base.get("consent_representative", ""),
            "privacy_review_note": current_base.get("privacy_review_note", ""),
            "privacy_review_at": current_base.get("privacy_review_at", ""),
        }
        target_year = updated_base["year"]
        customer_id = self.ensure_customer_record(updated_base["insured_person"], updated_base["insurance_number"], target_year)
        target_months = self.data["customers"][customer_id]["months"]
        self.data["customers"][customer_id]["base"] = updated_base
        self.data["customers"][customer_id]["months"] = target_months
        self.data["current_customer_id"] = customer_id
        self.sync_root_snapshots()
        self.base_vars["insurance_number"].set(updated_base["insurance_number"])
        self.base_vars["hourly_wage"].set(self.fmt(current_wage))
        self.update_base_lists()
        self.update_hourly_wage_label()
        self.update_customer_labels()
        self.refresh_summary()
        if customer_id != previous_customer_id or target_year != previous_year:
            self.status_var.set(f"Abrechnungsjahr gewechselt auf {target_year}. Vorjahresdaten bleiben abrufbar.")
        else:
            self.status_var.set("Stammdaten aktualisiert")

    def toggle_application_approved(self):
        self.current_base()["application_approved"] = self.application_approved_var.get()
        self.sync_root_snapshots()
        if self.current_file:
            self.save_current_file_silently()
        self.status_var.set("Antragsstatus aktualisiert")

    def open_settings(self):
        current_base = self.current_base()
        dialog = SettingsDialog(
            self,
            {
                "hourly_wage": self.base_vars["hourly_wage"].get() or self.fmt(current_base.get("hourly_wage", 0)),
                "annual_budget": self.fmt(current_base.get("annual_budget", 3539.0)),
                "annual_days_limit": self.fmt(current_base.get("annual_days_limit", 56.0)),
                "hourly_limit": self.fmt(current_base.get("hourly_limit", 8.0)),
            },
            automatic_budget=current_base.get("year") == 2027,
        )
        self.wait_window(dialog)
        if dialog.result:
            wage = dialog.result["hourly_wage"]
            days_limit = dialog.result["annual_days_limit"] or 56.0
            hourly_limit = dialog.result["hourly_limit"] or 8.0
            current_base["hourly_wage"] = wage
            if "annual_budget" in dialog.result:
                current_base["annual_budget"] = dialog.result["annual_budget"] or 3539.0
            current_base["annual_days_limit"] = days_limit
            current_base["hourly_limit"] = hourly_limit
            self.sync_root_snapshots()
            self.base_vars["hourly_wage"].set(self.fmt(wage))
            self.update_hourly_wage_label()
            self.status_var.set("Einstellungen aktualisiert")

    def add_month_row(self):
        self.apply_base()
        d = CompactEntryDialog(self, self.current_base()["hourly_wage"], {})
        self.wait_window(d)
        if d.result:
            month = self.month_var.get()
            if not self.validate_month_entry(d.result, month):
                return
            previous_months = deepcopy(self.current_months())
            self.current_months()[month].append(normalize_month_entry(d.result))
            if not self.persist_month_changes(previous_months):
                return
            status_text = "Krankenhaus-Tag" if self.entry_status(d.result) == ENTRY_STATUS_HOSPITAL else "Monatseintrag"
            self.status_var.set(f"{status_text} gespeichert")

    def edit_month_row(self):
        i = self.selected_index(self.month_tree)
        if i is None:
            return
        self.apply_base()
        rows = self.current_months()[self.month_var.get()]
        d = CompactEntryDialog(self, self.current_base()["hourly_wage"], rows[i])
        self.wait_window(d)
        if d.result:
            month = self.month_var.get()
            if not self.validate_month_entry(d.result, month, editing_index=i):
                return
            previous_months = deepcopy(self.current_months())
            rows[i] = normalize_month_entry(d.result)
            if self.persist_month_changes(previous_months):
                self.status_var.set("Monatseintrag aktualisiert und gespeichert")

    def del_month_row(self):
        i = self.selected_index(self.month_tree)
        if i is not None:
            previous_months = deepcopy(self.current_months())
            del self.current_months()[self.month_var.get()][i]
            if self.persist_month_changes(previous_months):
                self.status_var.set("Monatseintrag entfernt und gespeichert")

    def persist_month_changes(self, previous_months):
        self.sync_root_snapshots()
        while True:
            try:
                if self.current_file:
                    self.write_project_file(self.current_file, self.data)
                    saved = True
                else:
                    saved = self.save_json()
                if saved:
                    self.refresh_month()
                    return True
                break
            except ProjectChangedError as error:
                self.diagnostics.report("Automatisches Speichern – Projektkonflikt", error)
                messagebox.showwarning("Projektdatei geändert", "Die Datei wurde außerhalb dieses Fensters geändert. Die Eingabe wird verworfen. Bitte öffne den aktuellen Stand erneut und wiederhole die Änderung.", parent=self)
                break
            except Exception as error:
                self.diagnostics.report("Automatisches Speichern", error)
                if not messagebox.askretrycancel("Speichern fehlgeschlagen", "Die Projektdatei blieb beim letzten gespeicherten Stand. Wähle Wiederholen, um die Eingabe erneut zu speichern, oder Abbrechen, um die Eingabe zu verwerfen.", parent=self):
                    break
        self.current_customer_record()["months"] = previous_months
        self.sync_root_snapshots()
        self.refresh_month()
        self.status_var.set("Änderung nicht gespeichert")
        return False

    def new_file(self):
        self.current_file = ""
        self.load(new_data())
        self.update_privacy_status_label()

    def import_excel(self, prompt_customer=False):
        path = filedialog.askopenfilename(title="Excel-Datei wählen", filetypes=[("Excel", "*.xlsm *.xlsx"), ("Alle Dateien", "*.*")])
        if not path:
            return
        try:
            self.load(import_workbook(path), prompt_customer=prompt_customer)
            self.current_file = ""
            self.status_var.set(f"Importiert: {path}")
        except Exception as exc:
            messagebox.showerror("Importfehler", str(exc))

    def open_json(self, prompt_customer=False):
        path = filedialog.askopenfilename(
            title="Geschützte Projektdatei öffnen",
            initialdir=str(self.secure_projects_directory()),
            filetypes=[("Geschützte Projektdateien", "*.vhp")],
        )
        if not path:
            return
        try:
            self.load_json_path(path, prompt_customer=prompt_customer)
        except Exception as exc:
            messagebox.showerror("Projekt öffnen", str(exc), parent=self)

    def save_json(self):
        self.apply_base()
        current_target = Path(self.current_file) if self.current_file else None
        if current_target and current_target.suffix.lower() == ".vhp":
            path = current_target
        else:
            path = filedialog.asksaveasfilename(
                title="Geschützte Projektdatei speichern",
                initialdir=str(self.secure_projects_directory()),
                initialfile=self.protected_project_suggestion().name,
                defaultextension=".vhp",
                filetypes=[("Geschützte Projektdateien", "*.vhp")],
            )
        if not path:
            return False
        target = Path(path)
        if target.suffix.lower() != ".vhp":
            target = target.with_suffix(".vhp")
        self.current_file_revision = self.write_project_file(target, self.data)
        self.current_file = str(target.resolve())
        self.update_privacy_status_label()
        self.status_var.set("Geschützte Projektdatei gespeichert")
        return True

    def save_secure_project(self):
        self.apply_base()
        path = filedialog.asksaveasfilename(
            title="Geschützte Projektdatei speichern",
            initialdir=str(self.secure_projects_directory()),
            initialfile=self.protected_project_suggestion().name,
            defaultextension=".vhp",
            filetypes=[("Geschützte Projektdateien", "*.vhp")],
        )
        if not path:
            return
        target = Path(path)
        if target.suffix.lower() != ".vhp":
            target = target.with_suffix(".vhp")
        self.current_file_revision = self.write_project_file(target, self.data)
        self.current_file = str(target.resolve())
        self.update_privacy_status_label()
        self.status_var.set("Geschützte Projektdatei gespeichert")

    def export_current_customer(self):
        self.apply_base()
        if not self.confirm_privacy_ready("Aktuellen Kunden exportieren"):
            return
        current_base = self.current_base()
        suggested_name = self.protected_project_suggestion(current_base).name
        path = filedialog.asksaveasfilename(
            title="Aktuellen Kunden exportieren",
            initialdir=str(self.secure_projects_directory()),
            initialfile=suggested_name,
            defaultextension=".vhp",
            filetypes=[("Geschützte Projektdateien", "*.vhp")],
        )
        if not path:
            return
        export_data = self.data_protection_export()
        target = Path(path)
        if target.suffix.lower() != ".vhp":
            target = target.with_suffix(".vhp")
        self.write_project_file(target, export_data)
        self.status_var.set("Kunde exportiert")

    def delete_current_customer(self):
        self.apply_base()
        current_base = self.current_base()
        customer_id = self.current_customer_id()
        label = self.current_customer_label()
        if not messagebox.askyesno(
            "Kunde löschen",
            (
                f"Soll der Kunde '{label}' wirklich gelöscht werden?\n\n"
                "Es werden Monatsdaten und die zugehörige pflegebedürftige Person entfernt."
            ),
            parent=self,
        ):
            return

        dependent_key = customer_key(current_base.get("insured_person", ""), current_base.get("insurance_number", ""))
        self.data["care_dependent_people"] = [
            person
            for person in self.data.get("care_dependent_people", [])
            if customer_key(person.get("name", ""), person.get("insurance_number", "")) != dependent_key
        ]
        for yearly_customer_id in self.matching_customer_ids(current_base.get("insured_person", ""), current_base.get("insurance_number", "")):
            if yearly_customer_id in self.data.get("customers", {}):
                del self.data["customers"][yearly_customer_id]

        if self.data["customers"]:
            self.data["current_customer_id"] = next(iter(self.data["customers"]))
            current = self.current_customer_record()
            self.data["base"] = deepcopy(current["base"])
            self.data["months"] = deepcopy(current["months"])
            if self.current_file:
                self.save_current_file_silently()
            self.load(self.data)
            self.status_var.set(f"Kunde gelöscht: {label}")
            return

        file_to_delete = Path(self.current_file) if self.current_file else None
        self.current_file = ""
        self.load(new_data())
        if file_to_delete and file_to_delete.exists() and messagebox.askyesno(
            "Projektdatei löschen",
            "Die Projektdatei enthält keine Kunden mehr. Soll die Datei jetzt ebenfalls gelöscht werden?",
            parent=self,
        ):
            try:
                file_to_delete.unlink()
                self.status_var.set(f"Kunde und Datei gelöscht: {file_to_delete.name}")
            except OSError as exc:
                messagebox.showerror("Projektdatei löschen", f"Die Datei konnte nicht gelöscht werden:\n{exc}", parent=self)
                self.status_var.set(f"Kunde gelöscht, Datei blieb erhalten: {file_to_delete.name}")
        else:
            self.status_var.set(f"Kunde gelöscht: {label}")

    def export_csv(self):
        self.apply_base()
        if not self.confirm_privacy_ready("CSV exportieren"):
            return
        current_base = self.current_base()
        suggested_name = f"abrechnung_{safe_filename_part(current_base.get('insured_person', ''))}_{int(num(current_base.get('year', datetime.now().year)))}.csv"
        path = filedialog.asksaveasfilename(title="CSV exportieren", defaultextension=".csv", initialfile=suggested_name, filetypes=[("CSV", "*.csv")])
        if not path:
            return
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = writer(f, delimiter=";")
            w.writerow(["Pflegebedürftige Person", current_base.get("insured_person", "")])
            w.writerow(["Versichertennummer", current_base.get("insurance_number", "")])
            w.writerow(["Abrechnungsjahr", current_base.get("year", "")])
            w.writerow([])
            w.writerow(["Monat", "Stunden", "Kosten EUR", "Rest Monatsbudget EUR", "Rest Tage"])
            monthly_budget = self.monthly_budget_limit()
            monthly_days = self.monthly_days_limit()
            daily_hour_limit = self.hours_per_day_limit()
            for month in MONTHS.values():
                t = self.totals(month)
                remaining_budget = monthly_budget - t["cost"]
                remaining_days = monthly_days - (t["hours"] / daily_hour_limit if daily_hour_limit else 0.0)
                w.writerow([month, self.fmt(t["hours"]), self.fmt(t["cost"]), self.fmt(remaining_budget), self.fmt(remaining_days)])
        self.status_var.set("CSV exportiert")

    def save_vivida_application_pdf(self, form_data):
        styles = self.build_pdf_styles()
        content_width = A4[0] - (40 * mm)

        story = [
            self.pdf_paragraph("vivida BKK", styles["meta"]),
            self.pdf_paragraph("78044 Villingen-Schwenningen", styles["meta"]),
            Spacer(1, 2 * mm),
            self.pdf_paragraph("Antrag auf Verhinderungspflege", styles["title"]),
            self.pdf_paragraph(f"Pflegebedürftige Person: {form_data['insured_person']}", styles["subtitle"]),
            Spacer(1, 2 * mm),
            self.form_table(
                [
                    ("Name, Vorname", form_data["insured_person"]),
                    ("Versichertennummer", form_data["insurance_number"]),
                    ("Geburtsdatum", form_data["birth_date"]),
                    ("Anschrift", form_data["dependent_address"]),
                ],
                content_width,
                styles,
            ),
            Spacer(1, 2 * mm),
            self.form_table(
                [
                    ("Grund der Verhinderung", form_data["reason_text"]),
                    ("Art der Verhinderungspflege", form_data["care_type"]),
                    ("Zeitraum", f"{form_data['period_from']} bis {form_data['period_to']}"),
                    ("Pflege in häuslicher Umgebung in den letzten 6 Monaten", form_data["home_care_last_6_months"]),
                    ("Übertrag aus Kurzzeitpflege", self.money_fmt(form_data["short_term_care_transfer"])),
                ],
                content_width,
                styles,
            ),
            Spacer(1, 2 * mm),
            self.form_table(
                [
                    ("Bisherige Pflegeperson", form_data["care_person"]),
                    ("Anschrift Pflegeperson", form_data["care_person_address"]),
                    ("Ersatzpflegeperson", form_data["replacement_person"]),
                    ("Anschrift Ersatzpflegeperson", form_data["replacement_person_address"]),
                    ("Bis zum 2. Grad verwandt / verschwägert", form_data["relationship_relative"]),
                    ("Häusliche Gemeinschaft", form_data["shared_household"]),
                ],
                content_width,
                styles,
            ),
            Spacer(1, 2 * mm),
            self.form_table(
                [
                    ("Form der Leistung", "Die Pflege wird durch eine Privatperson erbracht."),
                    ("Stunden gesamt", form_data["total_hours"]),
                    ("Voraussichtliche Kosten laut aktuellem Stundenlohn", self.money_fmt(form_data["total_cost"])),
                ],
                content_width,
                styles,
            ),
            Spacer(1, 4 * mm),
            self.pdf_paragraph(
                "Datum / Unterschrift der pflegebedürftigen Person oder des Bevollmächtigten: _________________________________",
                styles["cell_bold"],
            ),
            Spacer(1, 2 * mm),
            self.pdf_paragraph(
                "Die PDF wurde auf Basis des offiziellen vivida-BKK-Formulars vorbereitet und enthält die im Programm gepflegten Daten.",
                styles["cell"],
            ),
        ]

        filename = f"antrag_verhinderungspflege_vivida_bkk_{safe_filename_part(form_data['insured_person'])}_{safe_filename_part(self.month_var.get())}.pdf"
        return self.save_pdf_document(self.pdf_path(filename), story)

    def save_novitas_application_pdf(self, form_data):
        styles = self.build_pdf_styles()
        content_width = A4[0] - (40 * mm)

        story = [
            self.pdf_paragraph("novitas bkk", styles["meta"]),
            self.pdf_paragraph("47050 Duisburg", styles["meta"]),
            Spacer(1, 2 * mm),
            self.pdf_paragraph("Antrag auf Leistungen der Verhinderungspflege", styles["title"]),
            self.pdf_paragraph(f"Pflegebedürftige Person: {form_data['insured_person']}", styles["subtitle"]),
            Spacer(1, 2 * mm),
            self.form_table(
                [
                    ("Name, Vorname", form_data["insured_person"]),
                    ("Versichertennummer", form_data["insurance_number"]),
                    ("Beantragte Form", form_data["care_type"]),
                    ("Zeitraum", f"{form_data['period_from']} bis {form_data['period_to']}"),
                    ("Grund", form_data["reason_text"]),
                ],
                content_width,
                styles,
            ),
            Spacer(1, 2 * mm),
            self.form_table(
                [
                    ("Verhinderte Pflegeperson", form_data["care_person"]),
                    ("Anschrift Pflegeperson", form_data["care_person_address"]),
                    ("Ersatzpflegeperson", form_data["replacement_person"]),
                    ("Anschrift Ersatzpflegeperson", form_data["replacement_person_address"]),
                    ("Bis zum 2. Grad verwandt / verschwägert", form_data["relationship_relative"]),
                    ("Gemeinsamer Haushalt", form_data["shared_household"]),
                ],
                content_width,
                styles,
            ),
            Spacer(1, 2 * mm),
            self.form_table(
                [
                    ("Stunden gesamt", form_data["total_hours"]),
                    ("Voraussichtliche Kosten laut aktuellem Stundenlohn", self.money_fmt(form_data["total_cost"])),
                ],
                content_width,
                styles,
            ),
            Spacer(1, 4 * mm),
            self.pdf_paragraph(
                "Ort, Datum / Unterschrift des Pflegebedürftigen: _________________________________________________",
                styles["cell_bold"],
            ),
            Spacer(1, 2 * mm),
            self.pdf_paragraph(
                "Die PDF wurde auf Basis des offiziellen Novitas-BKK-Antrags vorbereitet und enthält die im Programm gepflegten Daten.",
                styles["cell"],
            ),
        ]

        filename = f"antrag_verhinderungspflege_novitas_bkk_{safe_filename_part(form_data['insured_person'])}_{safe_filename_part(self.month_var.get())}.pdf"
        return self.save_pdf_document(self.pdf_path(filename), story)

    def save_special_application_pdf(self, insurer_label, form_data):
        config = self.special_application_config(insurer_label)
        styles = self.build_pdf_styles()
        content_width = A4[0] - (40 * mm)

        header_lines = [self.pdf_paragraph(line, styles["meta"]) for line in config.get("header_lines", [])]
        top_rows = [
            ("Name, Vorname", form_data["insured_person"]),
            ("Versichertennummer", form_data["insurance_number"]),
        ]
        if form_data.get("birth_date"):
            top_rows.append(("Geburtsdatum", form_data["birth_date"]))
        if form_data.get("dependent_address"):
            top_rows.append(("Anschrift pflegebedürftige Person", form_data["dependent_address"]))
        if form_data.get("dependent_phone"):
            top_rows.append(("Telefon", form_data["dependent_phone"]))

        period_label = f"{form_data['period_from']} bis {form_data['period_to']}"
        story = []
        story.extend(header_lines)
        if header_lines:
            story.append(Spacer(1, 2 * mm))
        story.extend(
            [
                self.pdf_paragraph(config["title"], styles["title"]),
                self.pdf_paragraph(f"Pflegebedürftige Person: {form_data['insured_person']}", styles["subtitle"]),
                Spacer(1, 2 * mm),
                self.form_table(top_rows, content_width, styles),
                Spacer(1, 2 * mm),
                self.form_table(
                    [
                        ("Pflegeperson", form_data["care_person"]),
                        ("Anschrift Pflegeperson", form_data["care_person_address"]),
                        ("Ersatzpflegekraft", form_data["replacement_person"]),
                        ("Anschrift Ersatzpflegekraft", form_data["replacement_person_address"]),
                    ],
                    content_width,
                    styles,
                ),
                Spacer(1, 2 * mm),
                self.form_table(
                    [
                        ("Grund", form_data["reason_text"]),
                        ("Art der Verhinderungspflege", form_data["care_type"]),
                        ("Zeitraum", period_label),
                        ("Bis zum 2. Grad verwandt / verschwägert", form_data["relationship_relative"]),
                        ("Gemeinsamer Haushalt", form_data["shared_household"]),
                        ("Stunden gesamt", form_data["total_hours"]),
                        ("Kosten gesamt in EUR", self.money_fmt(form_data["total_cost"])),
                    ],
                    content_width,
                    styles,
                ),
                Spacer(1, 4 * mm),
                self.pdf_paragraph(
                    "Ort, Datum / Unterschrift der pflegebedürftigen Person oder des Bevollmächtigten: _________________________________",
                    styles["cell_bold"],
                ),
                Spacer(1, 2 * mm),
                self.pdf_paragraph(config["note"], styles["cell"]),
            ]
        )

        filename = f"antrag_verhinderungspflege_{safe_filename_part(insurer_label)}_{safe_filename_part(form_data['insured_person'])}_{safe_filename_part(self.month_var.get())}.pdf"
        return self.save_pdf_document(self.pdf_path(filename), story)

    def save_generic_application_pdf(self, insurer_label, form_data):
        styles = self.build_pdf_styles()
        content_width = A4[0] - (40 * mm)

        story = [
            self.pdf_paragraph(insurer_label, styles["meta"]),
            Spacer(1, 2 * mm),
            self.pdf_paragraph("Antrag auf Verhinderungspflege", styles["title"]),
            self.pdf_paragraph(f"Pflegebedürftige Person: {form_data['insured_person']}", styles["subtitle"]),
            Spacer(1, 2 * mm),
            self.form_table(
                [
                    ("Name, Vorname", form_data["insured_person"]),
                    ("Versichertennummer", form_data["insurance_number"]),
                    ("Pflegeperson", form_data["care_person"]),
                    ("Anschrift Pflegeperson", form_data["care_person_address"]),
                    ("Ersatzpflegeperson", form_data["replacement_person"]),
                    ("Anschrift Ersatzpflegeperson", form_data["replacement_person_address"]),
                ],
                content_width,
                styles,
            ),
            Spacer(1, 2 * mm),
            self.form_table(
                [
                    ("Grund der Verhinderung", form_data["reason_text"]),
                    ("Art der Verhinderungspflege", form_data["care_type"]),
                    ("Zeitraum", f"{form_data['period_from']} bis {form_data['period_to']}"),
                    ("Bis zum 2. Grad verwandt / verschwägert", form_data["relationship_relative"]),
                    ("Gemeinsamer Haushalt", form_data["shared_household"]),
                    ("Stunden gesamt", form_data["total_hours"]),
                    ("Kosten gesamt in EUR", self.money_fmt(form_data["total_cost"])),
                ],
                content_width,
                styles,
            ),
            Spacer(1, 4 * mm),
            self.pdf_paragraph(
                "Ort, Datum / Unterschrift des Pflegebedürftigen oder Bevollmächtigten: _________________________________",
                styles["cell_bold"],
            ),
            Spacer(1, 2 * mm),
            self.pdf_paragraph(
                "Die PDF wurde als interner Antragsentwurf für die gewählte Krankenkasse auf Basis der im Programm gepflegten Daten erstellt. "
                "Es handelt sich nicht um ein individuell recherchiertes offizielles Kassenformular.",
                styles["cell"],
            ),
        ]
        filename = f"antrag_verhinderungspflege_{safe_filename_part(insurer_label)}_{safe_filename_part(form_data['insured_person'])}_{safe_filename_part(self.month_var.get())}.pdf"
        return self.save_pdf_document(self.pdf_path(filename), story)

    def print_vivida_application(self):
        context = self.application_context("vivida BKK")
        if context.get("missing"):
            self.show_application_missing("vivida BKK", context["missing"])
            return
        pdf_path = self.save_vivida_application_pdf(self.build_application_form_defaults("vivida BKK", context))
        self.open_pdf_file(pdf_path)

    def print_novitas_application(self):
        context = self.application_context("Novitas BKK")
        if context.get("missing"):
            self.show_application_missing("Novitas BKK", context["missing"])
            return
        pdf_path = self.save_novitas_application_pdf(self.build_application_form_defaults("Novitas BKK", context))
        self.open_pdf_file(pdf_path)

    def form_field_value(self, value):
        text = str(value or "").strip()
        return text if text else " "

    def yes_no_boxes(self, yes=False, no=False):
        return f"{'[x]' if yes else '[ ]'} Ja    {'[x]' if no else '[ ]'} Nein"

    def build_customer_form_table(self, title, rows, styles, content_width):
        label_width = 37 * mm
        value_width = (content_width - (2 * label_width)) / 2
        data = [[self.pdf_paragraph(title, styles["cell_bold"]), "", "", ""]]
        spans = [("SPAN", (0, 0), (-1, 0))]
        for row in rows:
            row_index = len(data)
            if len(row) == 2:
                data.append([
                    self.pdf_paragraph(row[0], styles["cell_bold"]),
                    self.pdf_paragraph(self.form_field_value(row[1]), styles["cell"]),
                    "",
                    "",
                ])
                spans.append(("SPAN", (1, row_index), (-1, row_index)))
            else:
                data.append([
                    self.pdf_paragraph(row[0], styles["cell_bold"]),
                    self.pdf_paragraph(self.form_field_value(row[1]), styles["cell"]),
                    self.pdf_paragraph(row[2], styles["cell_bold"]),
                    self.pdf_paragraph(self.form_field_value(row[3]), styles["cell"]),
                ])
        table = Table(data, colWidths=[label_width, value_width, label_width, value_width], repeatRows=1)
        table.setStyle(
            TableStyle(
                [
                    *spans,
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e5e7eb")),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#6b7280")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 3),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        return table

    def build_customer_checklist_table(self, styles, content_width):
        rows = [
            ("[ ] Pflegegradbescheid / Nachweis Pflegegrad", "[ ] Vollmacht / Betreuerausweis falls vorhanden"),
            ("[ ] Versichertennummer und Krankenkasse geprüft", "[ ] Bankverbindung / abweichender Kontoinhaber geprüft"),
            ("[ ] Pflegeperson aufgenommen", "[ ] Ersatzpflegeperson aufgenommen"),
            ("[ ] Datenschutzvereinbarung unterschrieben", "[ ] Einwilligung zur Datenweitergabe geprüft"),
            ("[ ] Aufbewahrungs- und Löschfrist festgelegt", "[ ] PIN-Schutz / Zugriffsschutz geprüft"),
            ("[ ] Geschützte .vhp-Datei verwendet", "[ ] Datenschutz-Nachweis PDF abgelegt"),
            ("[ ] Antrag bei Pflegekasse erforderlich", "[ ] Sonstige Unterlagen: ______________________________"),
        ]
        data = [[self.pdf_paragraph("Unterlagen und interne Prüfung", styles["cell_bold"]), ""]]
        data.extend([[self.pdf_paragraph(left, styles["cell"]), self.pdf_paragraph(right, styles["cell"])] for left, right in rows])
        table = Table(data, colWidths=[content_width / 2, content_width / 2])
        table.setStyle(
            TableStyle(
                [
                    ("SPAN", (0, 0), (-1, 0)),
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e5e7eb")),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#6b7280")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 3),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        return table

    def build_customer_signature_table(self, title, labels, styles, content_width):
        data = [[self.pdf_paragraph(title, styles["cell_bold"]), ""]]
        for left, right in labels:
            data.append([
                self.pdf_paragraph(f"Ort, Datum / Unterschrift {left}\n\n________________________________________", styles["cell"]),
                self.pdf_paragraph(f"Ort, Datum / Unterschrift {right}\n\n________________________________________", styles["cell"]),
            ])
        table = Table(data, colWidths=[content_width / 2, content_width / 2])
        table.setStyle(
            TableStyle(
                [
                    ("SPAN", (0, 0), (-1, 0)),
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e5e7eb")),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#6b7280")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        return table

    def print_privacy_evidence_pdf(self):
        self.apply_base()
        current_base = self.current_base()
        assessment = self.privacy_assessment(current_base)
        styles = self.build_pdf_styles()
        content_width = A4[0] - (40 * mm)
        created_at = datetime.now().strftime("%d.%m.%Y %H:%M")
        dependent_name = current_base.get("insured_person", "") or "Unbenannter Kunde"

        check_rows = []
        for item in assessment["checks"]:
            check_rows.append(
                (
                    item["label"],
                    "Erfüllt" if item["ok"] else "Offen",
                    "Priorität",
                    {"critical": "hoch", "warn": "mittel", "info": "Info"}.get(item["priority"], item["priority"]),
                )
            )
            check_rows.append(("Hinweis", item["detail"]))

        story = [
            self.pdf_paragraph("Datenschutz-Nachweis", styles["title"]),
            self.pdf_paragraph(f"Interne Prüfung für {dependent_name} | Stand: {created_at}", styles["subtitle"]),
            self.pdf_paragraph(
                "Dieses Dokument fasst den in der App dokumentierten Datenschutzstand zusammen. Es ersetzt keine externe Rechtsberatung, macht aber die wichtigsten Prüf- und Nachweispunkte nachvollziehbar.",
                styles["body"],
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table(
                "1. Datenschutz-Ampel",
                [
                    ("Gesamtstatus", assessment["level"], "Bewertung", assessment["detail"]),
                    ("Pflegebedürftige Person", dependent_name, "Abrechnungsjahr", current_base.get("year", "")),
                    ("Versichertennummer", current_base.get("insurance_number", ""), "Krankenkasse", self.current_health_insurance()),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table(
                "2. Einwilligungen und Information",
                [
                    ("Datenschutzhinweise erhalten am", current_base.get("privacy_notice_date", ""), "Unterschrift am", current_base.get("consent_signature_date", "")),
                    ("Datenverarbeitung", "Ja" if bool_value(current_base.get("consent_data_processing", False)) else "Nein", "Datenweitergabe", "Ja" if bool_value(current_base.get("consent_data_transfer", False)) else "Nein"),
                    ("PDF-Dokumentation erklärt", "Ja" if bool_value(current_base.get("consent_pdf_documentation", False)) else "Nein", "Bevollmächtigte Person", current_base.get("consent_representative", "")),
                    ("Interner Prüfvermerk", current_base.get("privacy_review_note", "")),
                    ("Letzte Prüfung in der App", current_base.get("privacy_review_at", "")),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table(
                "3. Löschfrist und Speicherorte",
                [
                    ("Löschdatum", current_base.get("retention_until", ""), "Hinweis / Zweck", current_base.get("retention_note", "")),
                    ("Projektdatei", self.current_file or "Noch nicht gespeichert"),
                    ("Datenordner", str(self.secure_projects_directory())),
                    ("Ausgabeordner", str(self.secure_output_directory())),
                ],
                styles,
                content_width,
            ),
            PageBreak(),
            self.pdf_paragraph("Datenschutz-Nachweis", styles["title"]),
            self.pdf_paragraph("Technische und organisatorische Schutzmaßnahmen", styles["subtitle"]),
            self.build_customer_form_table(
                "4. Schutzmaßnahmen im Programm",
                [
                    ("Geschützte .vhp-Dateien", "Nutzdaten werden per Windows-DPAPI an das aktuelle Windows-Benutzerkonto gebunden."),
                    ("Integrität und Speichersicherheit", "Projektdateien werden atomar ersetzt und enthalten eine SHA-256-Prüfsumme des verschlüsselten Inhalts."),
                    ("Zugangsschutz", "Optionaler Startschutz mit PIN; PIN wird nicht im Klartext gespeichert, sondern mit PBKDF2 und Salt gehasht."),
                    ("Automatische Sperre", f"Aktiv nach {self.security_settings.get('idle_timeout_minutes', 15)} Minuten, sofern PIN-Schutz aktiviert ist."),
                    ("Datenminimierung Export", "Kundenexport enthält nur den aktuellen Kunden und zugehörige Personen."),
                    ("Löschkonzept", "Löschfristen werden pro Kunde gespeichert; löschreife Kunden können zentral geprüft werden."),
                    ("Ausgabeablage", "PDF-Ausgaben liegen nicht im Temp-Ordner, sondern im lokalen App-Ausgabeordner."),
                    ("Krankenkassen", f"{len(SUPPORTED_HEALTH_INSURANCES)} gesetzliche Krankenkassen nach der GKV-Liste vom {GKV_DIRECTORY_DATE}. Weitere Versicherer können eingetragen werden."),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table("5. Prüfpunkte", check_rows, styles, content_width),
            Spacer(1, 3 * mm),
            self.build_customer_signature_table(
                "Interne Freigabe / Prüfung",
                [("Sachbearbeitung", "Verantwortliche Stelle")],
                styles,
                content_width,
            ),
        ]

        filename = f"datenschutz_nachweis_{safe_filename_part(dependent_name)}_{datetime.now().strftime('%Y%m%d')}.pdf"
        pdf_path = self.save_pdf_document(self.pdf_path(filename), story)
        self.open_pdf_file(pdf_path)

    def print_customer_intake_packet(self):
        self.apply_base()
        current_base = self.current_base()
        dependent = self.lookup_care_dependent_record(current_base.get("insured_person", ""), current_base.get("insurance_number", ""))
        care_person = self.lookup_person_record("insured_people", current_base.get("care_person", ""))
        replacement = self.lookup_person_record("replacement_people", current_base.get("replacement_person", ""))
        styles = self.build_pdf_styles()
        content_width = A4[0] - (40 * mm)
        created_at = datetime.now().strftime("%d.%m.%Y")
        dependent_name = current_base.get("insured_person", "") or dependent.get("name", "")
        account_owner = self.dependent_account_owner(dependent, dependent_name)
        account_owner_is_different = bool_value(dependent.get("account_owner_is_different", False))

        story = [
            self.pdf_paragraph("Kundenaufnahme Verhinderungspflege", styles["title"]),
            self.pdf_paragraph(f"Aufnahmeformular für neue Kunden | Stand: {created_at}", styles["subtitle"]),
            self.pdf_paragraph("Dieses Formular dient der strukturierten Aufnahme aller Stammdaten, Bankdaten und Datenschutzangaben für die Abrechnung der Verhinderungspflege.", styles["body"]),
            Spacer(1, 2 * mm),
            self.build_customer_form_table(
                "1. Pflegebedürftige Person",
                [
                    ("Name", dependent_name, "Geburtsdatum", dependent.get("birth_date", "")),
                    ("Versichertennummer", current_base.get("insurance_number", "") or dependent.get("insurance_number", ""), "Pflegegrad", dependent.get("care_level", "")),
                    ("Krankenkasse", dependent.get("health_insurance", ""), "Telefon", ""),
                    ("Straße / Hausnummer", self.join_address_line(dependent), "PLZ / Ort", self.join_postal_city(dependent)),
                    ("E-Mail", "", "Aktenzeichen", ""),
                    ("Besonderheiten / Hinweise", ""),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table(
                "2. Vertreter / Bevollmächtigte Person",
                [
                    ("Name", "", "Verhältnis", ""),
                    ("Telefon", "", "E-Mail", ""),
                    ("Straße / Hausnummer", "", "PLZ / Ort", ""),
                    ("Vollmacht liegt vor", self.yes_no_boxes(), "Post an Vertreter", self.yes_no_boxes()),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table(
                "3. Abrechnung und Leistungsdaten",
                [
                    ("Abrechnungsjahr", current_base.get("year", ""), "Stundenlohn", self.money_cell_fmt(current_base.get("hourly_wage", 0))),
                    ("Grund der Verhinderung", current_base.get("reason", ""), "Beziehung", current_base.get("relationship", "")),
                    ("Wohnsituation Ersatzpflege", current_base.get("residence", ""), "Häusliche Pflege 6 Monate", current_base.get("home_care_last_6_months", "")),
                    ("Übertrag Kurzzeitpflege", self.money_cell_fmt(current_base.get("short_term_care_transfer", 0)), "Tageslimit Stunden", self.fmt(current_base.get("hourly_limit", 8.0))),
                ],
                styles,
                content_width,
            ),
            PageBreak(),
            self.pdf_paragraph("Kundenaufnahme Verhinderungspflege", styles["title"]),
            self.pdf_paragraph("Personen, Bankverbindung und Unterlagen", styles["subtitle"]),
            self.build_customer_form_table(
                "4. Pflegeperson",
                [
                    ("Name", current_base.get("care_person", "") or care_person.get("name", ""), "Telefon", ""),
                    ("Straße / Hausnummer", self.join_address_line(care_person), "PLZ / Ort", self.join_postal_city(care_person)),
                    ("E-Mail", "", "Verhältnis zur pflegebedürftigen Person", ""),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table(
                "5. Ersatzpflegeperson",
                [
                    ("Name", current_base.get("replacement_person", "") or replacement.get("name", ""), "Telefon", ""),
                    ("Straße / Hausnummer", self.join_address_line(replacement), "PLZ / Ort", self.join_postal_city(replacement)),
                    ("E-Mail", "", "Unterschrift hinterlegt", self.yes_no_boxes(bool(replacement.get("signature_data", "")), not bool(replacement.get("signature_data", "")))),
                    ("Beziehung", current_base.get("relationship", ""), "Wohnsituation", current_base.get("residence", "")),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table(
                "6. Bankverbindung für Erstattung",
                [
                    ("Kontoinhaber", account_owner, "Abweichender Kontoinhaber", self.yes_no_boxes(account_owner_is_different, not account_owner_is_different)),
                    ("Bank", dependent.get("bank", ""), "BIC", dependent.get("bic", "")),
                    ("IBAN", dependent.get("iban", ""), "Gemeinschaftskonto", self.yes_no_boxes()),
                    ("Hinweis zum Konto", "Bei Eheleuten oder Gemeinschaftskonto Namen exakt wie gewünscht eintragen.", "Geprüft am", ""),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_checklist_table(styles, content_width),
            Spacer(1, 4 * mm),
            self.build_customer_signature_table(
                "Bestätigung Aufnahmeformular",
                [("Kunde / Bevollmächtigte Person", "Sachbearbeitung")],
                styles,
                content_width,
            ),
            PageBreak(),
            self.pdf_paragraph("Datenschutzvereinbarung und Datenschutzhinweise", styles["title"]),
            self.pdf_paragraph("für die Bearbeitung und Abrechnung der Verhinderungspflege", styles["subtitle"]),
            self.pdf_paragraph(
                "Die folgenden Hinweise dienen als Vorlage für die Information bei der Datenerhebung. Verantwortliche Stelle, Kontaktdaten und interne Fristen bitte vor Übergabe ergänzen.",
                styles["body"],
            ),
            Spacer(1, 2 * mm),
            self.build_customer_form_table(
                "1. Verantwortliche Stelle",
                [
                    ("Name / Firma", APP_PUBLISHER, "Ansprechperson", ""),
                    ("Straße / Hausnummer", "", "PLZ / Ort", ""),
                    ("Telefon", "", "E-Mail", ""),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table(
                "2. Verarbeitung personenbezogener Daten",
                [
                    ("Zweck", "Kundenaufnahme, Antragstellung, Abrechnung, Dokumentation und Nachweis der Verhinderungspflege"),
                    ("Datenarten", "Stammdaten, Kontaktdaten, Versicherungsdaten, Pflegegrad, Abrechnungsdaten, Bankdaten, Vollmachten und Unterschriften"),
                    ("Empfänger", "Pflegekasse / Krankenkasse, bevollmächtigte Personen und weitere Stellen nur soweit für Antrag, Abrechnung oder Nachweis erforderlich"),
                    ("Speicherung", "Lokal im geschützten Projektbestand und nur so lange, wie es für Bearbeitung, Nachweis- und Aufbewahrungspflichten erforderlich ist"),
                    ("Rechte der betroffenen Person", "Auskunft, Berichtigung, Löschung, Einschränkung der Verarbeitung, Datenübertragbarkeit, Widerspruch und Beschwerde bei einer Datenschutzaufsicht"),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 3 * mm),
            self.build_customer_form_table(
                "3. Einwilligung und Kenntnisnahme",
                [
                    ("[x]" if current_base.get("privacy_notice_date") else "[ ]", f"Ich habe die Datenschutzhinweise erhalten und verstanden. Datum: {current_base.get('privacy_notice_date', '')}"),
                    ("[x]" if bool_value(current_base.get("consent_data_processing", False)) else "[ ]", "Ich willige ein, dass die erforderlichen Daten für Aufnahme, Antragstellung, Abrechnung und Nachweis der Verhinderungspflege verarbeitet werden."),
                    ("[x]" if bool_value(current_base.get("consent_data_transfer", False)) else "[ ]", "Ich bin damit einverstanden, dass erforderliche Daten an Pflegekasse / Krankenkasse und bevollmächtigte Personen übermittelt werden."),
                    ("[x]" if bool_value(current_base.get("consent_pdf_documentation", False)) else "[ ]", "Ich habe Hinweise zu PDF-Ausgaben, lokaler Ablage und sicherer Aufbewahrung erhalten."),
                    ("[ ]", "Ich weiß, dass ich eine freiwillige Einwilligung jederzeit mit Wirkung für die Zukunft widerrufen kann."),
                    ("[ ]", f"Ich bestätige, dass die angegebenen Daten richtig und vollständig sind. Unterschrift am: {current_base.get('consent_signature_date', '')}"),
                    ("Bevollmächtigte Person", current_base.get("consent_representative", "")),
                    ("Interner Prüfvermerk", current_base.get("privacy_review_note", "")),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 4 * mm),
            self.build_customer_signature_table(
                "Unterschriften Datenschutz",
                [
                    ("pflegebedürftige Person", "Bevollmächtigte Person, falls abweichend"),
                    ("Sachbearbeitung", "weitere Person / Zeuge, falls erforderlich"),
                ],
                styles,
                content_width,
            ),
            Spacer(1, 2 * mm),
            self.pdf_paragraph(
                "Hinweis: Diese Vorlage ersetzt keine rechtliche Prüfung. Sie sollte an die tatsächlichen Abläufe, Verantwortlichkeiten und Aufbewahrungsfristen angepasst werden.",
                styles["small"],
            ),
        ]

        filename = f"kundenaufnahme_datenschutz_{safe_filename_part(dependent_name)}_{datetime.now().strftime('%Y%m%d')}.pdf"
        pdf_path = self.save_pdf_document(self.pdf_path(filename), story)
        self.open_pdf_file(pdf_path)

    def print_month(self):
        self.apply_base()
        if not self.require_billing_care_grade() or not self.confirm_privacy_ready("Monatsabrechnung PDF"):
            return
        month = self.month_var.get()
        current_base = self.current_base()
        month_number = self.month_number(month)
        year = int(num(current_base.get("year", datetime.now().year)) or datetime.now().year)
        days_in_month = calendar.monthrange(year, month_number)[1]
        aggregated = self.aggregate_month_entries(month)
        replacement = self.lookup_person_record("replacement_people", current_base.get("replacement_person", ""))
        care_person = self.lookup_person_record("insured_people", current_base.get("care_person", ""))
        dependent = self.lookup_care_dependent_record(current_base.get("insured_person", ""), current_base.get("insurance_number", ""))

        totals = {
            "budget_hours": 0.0,
            "budget_cost": 0.0,
            "extra_hours": 0.0,
            "extra_cost": 0.0,
            "absence_hours": 0.0,
        }
        styles = self.build_pdf_styles()
        rows = []
        hospital_row_indexes = []
        for day in range(1, days_in_month + 1):
            date_obj = datetime(year, month_number, day)
            key = date_obj.strftime("%Y-%m-%d")
            item = aggregated.get(
                key,
                {
                    "status": ENTRY_STATUS_BILLABLE,
                    "budget_hours": 0.0,
                    "budget_cost": 0.0,
                    "extra_hours": 0.0,
                    "extra_cost": 0.0,
                    "absence_hours": 0.0,
                },
            )
            for total_key in totals:
                totals[total_key] += num(item.get(total_key, 0))
            rows.append(
                [
                    self.pdf_paragraph(date_obj.strftime("%d.%m.%Y"), styles["cell"]),
                    self.pdf_paragraph("" if item.get("status") == ENTRY_STATUS_BILLABLE else item.get("status", ""), styles["cell"]),
                    self.pdf_paragraph(self.hours_fmt(item.get("budget_hours", 0)), styles["cell"]),
                    self.pdf_paragraph(self.money_cell_fmt(item.get("budget_cost", 0)), styles["cell"]),
                ]
            )
            if item.get("status") == ENTRY_STATUS_HOSPITAL:
                hospital_row_indexes.append(len(rows))

        paid_wage = totals["budget_cost"] + totals["extra_cost"]
        account_owner = self.dependent_account_owner(dependent, current_base.get("insured_person", ""))
        signature_date = datetime.now().strftime("%d.%m.%Y")
        content_width = A4[0] - (40 * mm)
        story = [
            self.pdf_paragraph("Verhinderungspflege", styles["title"]),
            self.pdf_paragraph(f"Abrechnung für den Monat {month} {year}", styles["subtitle"]),
            self.pdf_paragraph(f"Pflegeperson: {current_base.get('insured_person', '')}", styles["meta"]),
            self.pdf_paragraph(f"Versichertennummer: {current_base.get('insurance_number', '')}", styles["meta"]),
            Spacer(1, 2 * mm),
        ]

        main_table_data = [
            [
                self.pdf_paragraph("Datum", styles["cell_bold"]),
                self.pdf_paragraph("Status", styles["cell_bold"]),
                self.pdf_paragraph("Stunden", styles["cell_bold"]),
                self.pdf_paragraph("Kosten", styles["cell_bold"]),
            ]
        ]
        main_table_data.extend(rows)
        main_table_data.append(
            [
                self.pdf_paragraph("Geleistete Stunden", styles["cell_bold"]),
                self.pdf_paragraph("", styles["cell_bold"]),
                self.pdf_paragraph(self.hours_fmt(totals["budget_hours"]), styles["cell_bold"]),
                self.pdf_paragraph(self.money_cell_fmt(totals["budget_cost"]), styles["cell_bold"]),
            ]
        )
        main_table = Table(main_table_data, colWidths=[48 * mm, 42 * mm, 28 * mm, content_width - (118 * mm)])
        main_table.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#666666")),
                    ("LINEABOVE", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                    ("LINEBELOW", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                    ("LINEABOVE", (0, -1), (-1, -1), 0.8, colors.HexColor("#555555")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (0, 0), (0, -1), "LEFT"),
                    ("ALIGN", (1, 0), (2, -1), "CENTER"),
                    ("ALIGN", (3, 1), (3, -1), "RIGHT"),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 1),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ]
            )
        )
        for row_index in hospital_row_indexes:
            main_table.setStyle(TableStyle([("BACKGROUND", (0, row_index), (-1, row_index), colors.HexColor("#fbe4e6"))]))
        story.extend([main_table, Spacer(1, 2 * mm)])

        left_table_data = [
            [self.pdf_paragraph("Ersatzpflegeperson", styles["section"]), ""],
            [self.pdf_paragraph("Name", styles["cell_bold"]), self.pdf_paragraph(current_base.get("replacement_person", ""), styles["cell"])],
            [self.pdf_paragraph("Strasse & Hausnr.", styles["cell_bold"]), self.pdf_paragraph(self.join_address_line(replacement), styles["cell"])],
            [self.pdf_paragraph("PLZ & Ort", styles["cell_bold"]), self.pdf_paragraph(self.join_postal_city(replacement), styles["cell"])],
            [self.pdf_paragraph("Beziehung", styles["cell_bold"]), self.pdf_paragraph(current_base.get("relationship", ""), styles["cell"])],
            [self.pdf_paragraph("Wohnort", styles["cell_bold"]), self.pdf_paragraph(current_base.get("residence", ""), styles["cell"])],
            [self.pdf_paragraph("Stundenlohn", styles["cell_bold"]), self.pdf_paragraph(self.money_fmt(current_base.get("hourly_wage", 0)), styles["cell"])],
            [self.pdf_paragraph("Ausbezahlter Lohn", styles["cell_bold"]), self.pdf_paragraph(self.money_fmt(paid_wage), styles["cell"])],
            [self.pdf_paragraph("Gesamtlohn", styles["cell_bold"]), self.pdf_paragraph(self.money_fmt(paid_wage), styles["cell"])],
        ]
        right_table_data = [
            [self.pdf_paragraph("Pflegeperson", styles["section"]), ""],
            [self.pdf_paragraph("Name", styles["cell_bold"]), self.pdf_paragraph(current_base.get("care_person", ""), styles["cell"])],
            [self.pdf_paragraph("Strasse & Hausnr.", styles["cell_bold"]), self.pdf_paragraph(self.join_address_line(care_person), styles["cell"])],
            [self.pdf_paragraph("PLZ & Ort", styles["cell_bold"]), self.pdf_paragraph(self.join_postal_city(care_person), styles["cell"])],
            [self.pdf_paragraph("Grund für Abwesenheit", styles["cell_bold"]), self.pdf_paragraph(current_base.get("reason", ""), styles["cell"])],
        ]

        detail_width = (content_width - (4 * mm)) / 2
        left_table = Table(left_table_data, colWidths=[detail_width * 0.39, detail_width * 0.61])
        right_table = Table(right_table_data, colWidths=[detail_width * 0.39, detail_width * 0.61])
        for table in (left_table, right_table):
            table.setStyle(
                TableStyle(
                    [
                        ("SPAN", (0, 0), (-1, 0)),
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#666666")),
                        ("LINEABOVE", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                        ("LINEBELOW", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("FONTSIZE", (0, 0), (-1, -1), 6),
                        ("TOPPADDING", (0, 0), (-1, -1), 1),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
                        ("LEFTPADDING", (0, 0), (-1, -1), 3),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                    ]
                )
            )
        story.extend(
            [
                Table([[left_table, right_table]], colWidths=[detail_width, detail_width], style=TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)])),
                Spacer(1, 2 * mm),
            ]
        )

        signature_table = Table(
            [[
                self.build_signature_flowables(replacement, signature_date, styles),
                self.pdf_paragraph("Ich bestätige die Arbeitszeiten und den Empfang der VHP-Entlohnung.\n\nBestätigung", styles["cell"]),
            ]],
            colWidths=[detail_width, detail_width],
        )
        signature_table.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.8, colors.HexColor("#666666")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("FONTSIZE", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 3),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.extend([signature_table, Spacer(1, 2 * mm)])

        bank_table = Table(
            [
                [self.pdf_paragraph("Bitte überweisen Sie den Betrag auf folgendes Konto:", styles["cell_bold"]), ""],
                [self.pdf_paragraph("Kontoinhaber", styles["cell_bold"]), self.pdf_paragraph(account_owner, styles["cell"])],
                [self.pdf_paragraph("Bankname", styles["cell_bold"]), self.pdf_paragraph(dependent.get("bank", ""), styles["cell"])],
                [self.pdf_paragraph("IBAN", styles["cell_bold"]), self.pdf_paragraph(dependent.get("iban", ""), styles["cell"])],
                [self.pdf_paragraph("BIC", styles["cell_bold"]), self.pdf_paragraph(dependent.get("bic", ""), styles["cell"])],
            ],
            colWidths=[45 * mm, content_width - (45 * mm)],
        )
        bank_table.setStyle(
            TableStyle(
                [
                    ("SPAN", (0, 0), (-1, 0)),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#666666")),
                    ("LINEABOVE", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                    ("LINEBELOW", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("FONTSIZE", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 1),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ]
            )
        )
        story.append(bank_table)

        filename = f"verhinderungspflege_monat_{safe_filename_part(current_base['insured_person'])}_{safe_filename_part(month)}.pdf"
        pdf_path = self.save_pdf_document(self.pdf_path(filename), story)
        self.open_pdf_file(pdf_path)

    def print_quarter_claim(self):
        self.show_main_tab(self.tab_quarters)
        self.refresh_quarter()

    def export_selected_quarter(self):
        self.apply_base()
        if self.require_billing_care_grade() and self.confirm_privacy_ready("Quartalsabrechnung PDF"):
            self.export_quarter_claim(self.quarter_var.get())

    def quarter_claim_entries(self, quarter):
        year = int(self.current_base()["year"])
        months = billing_2027.quarter_months(quarter)
        entries = []
        for group in self.current_months().values():
            for entry in group:
                date = self.parse_entry_date(entry.get("date"))
                if date and date.year == year and date.month in months and self.entry_status(entry) == ENTRY_STATUS_BILLABLE:
                    entries.append((date, self.entry_total_hours(entry), self.entry_total_cost(entry)))
        return sorted(entries)

    def export_quarter_claim(self, quarter):
        base = self.current_base()
        year = int(base["year"])
        months = billing_2027.quarter_months(quarter)
        entries = self.quarter_claim_entries(quarter)
        if not entries:
            messagebox.showinfo("Quartalsabrechnung PDF", "In diesem Quartal sind keine abrechenbaren Einsätze erfasst.", parent=self)
            return

        styles = self.build_pdf_styles()
        rows = [[self.pdf_paragraph(label, styles["cell_bold"]) for label in ("Einsatzdatum", "Stunden", "Erfasste Kosten")]]
        for date, hours, cost in entries:
            rows.append([date.strftime("%d.%m.%Y"), self.fmt(hours), self.money_fmt(cost)])
        rows.append(["Summe", self.fmt(sum(row[1] for row in entries)), self.money_fmt(sum(row[2] for row in entries))])
        width = A4[0] - 40 * mm
        table = Table(rows, colWidths=[width * 0.4, width * 0.25, width * 0.35], repeatRows=1)
        table.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#a4a4a4")),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#eaf3ff")),
            ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        date_from = datetime(year, months.start, 1)
        last_month = months.stop - 1
        date_to = datetime(year, last_month, calendar.monthrange(year, last_month)[1])
        story = [
            self.pdf_paragraph(f"Verhinderungspflege · Quartalsabrechnung {quarter}/{year}", styles["title"]),
            self.pdf_paragraph(f"Leistungszeitraum {date_from:%d.%m.%Y} bis {date_to:%d.%m.%Y}", styles["subtitle"]),
        ]
        for label, value in (
            ("Pflegebedürftige Person", base.get("insured_person")),
            ("Versichertennummer", base.get("insurance_number")),
            ("Krankenkasse", self.current_health_insurance()),
            ("Reguläre Pflegeperson", base.get("care_person")),
            ("Ersatzpflegeperson", base.get("replacement_person")),
            ("Grund der Verhinderung", base.get("reason")),
        ):
            if value:
                story.append(self.pdf_paragraph(f"{label}: {value}", styles["meta"]))
        story.extend([Spacer(1, 4 * mm), table, Spacer(1, 5 * mm)])
        note = "Die Tabelle enthält die erfassten Kosten. Bitte Antrag und Kostennachweise bei der Pflegekasse einreichen. Bereits monatlich eingereichte Einsätze nicht erneut abrechnen."
        if year in (2026, 2027):
            note += " Einreichungsfrist: 31.12.2027." if year == 2026 else f" Einreichungsfrist laut Beschluss: {billing_2027.CLAIM_DEADLINE}. Die Höchstbeträge gelten für das gesamte Leistungsjahr."
        story.append(self.pdf_paragraph(note, styles["meta"]))
        story.extend([
            Spacer(1, 10 * mm),
            self.pdf_paragraph("Datum und Unterschrift der pflegebedürftigen Person oder ihrer Vertretung", styles["meta"]),
        ])
        name = safe_filename_part(base.get("insured_person", ""))
        filename = f"verhinderungspflege_abrechnung_Q{quarter}_{year}_{name}.pdf"
        self.open_pdf_file(self.save_pdf_document(self.pdf_path(filename), story))

    def print_quarter_summary(self):
        self.apply_base()
        if not self.confirm_privacy_ready("Quartalsübersicht PDF"):
            return
        current_base = self.current_base()
        breakdown = self.quarter_budget_breakdown()
        styles = self.build_pdf_styles()
        alert = self.budget_alert_config(breakdown)
        chart = self.quarter_pdf_chart(breakdown)
        content_width = A4[0] - (40 * mm)

        rows = [[
            self.pdf_paragraph("Bereich", styles["cell_bold"]),
            self.pdf_paragraph("Kosten", styles["cell_bold"]),
            self.pdf_paragraph("Anteil am Jahresbudget", styles["cell_bold"]),
        ]]
        for quarter in breakdown["quarters"]:
            rows.append(
                [
                    self.pdf_paragraph(quarter["label"], styles["cell"]),
                    self.pdf_paragraph(self.money_fmt(quarter["cost"]), styles["cell"]),
                    self.pdf_paragraph(f"{quarter['percent']:.1f} %".replace(".", ",", 1), styles["cell"]),
                ]
            )
        rows.append(
            [
                self.pdf_paragraph("Restbudget", styles["cell_bold"]),
                self.pdf_paragraph(self.money_fmt(breakdown["remaining_budget"]), styles["cell_bold"]),
                self.pdf_paragraph(f"{breakdown['remaining_percent']:.1f} %".replace(".", ",", 1), styles["cell_bold"]),
            ]
        )
        if breakdown["over_budget"] > 0:
            rows.append(
                [
                    self.pdf_paragraph("Über Budget", styles["cell_bold"]),
                    self.pdf_paragraph(self.money_fmt(breakdown["over_budget"]), styles["cell_bold"]),
                    self.pdf_paragraph(f"{breakdown['over_budget_percent']:.1f} %".replace(".", ",", 1), styles["cell_bold"]),
                ]
            )

        summary_table = Table(rows, colWidths=[42 * mm, 46 * mm, content_width - (88 * mm)])
        summary_table.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#666666")),
                    ("LINEABOVE", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                    ("LINEBELOW", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (1, 1), (-1, -1), "CENTER"),
                    ("FONTSIZE", (0, 0), (-1, -1), 7),
                    ("TOPPADDING", (0, 0), (-1, -1), 2),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ]
            )
        )

        alert_table = Table(
            [[self.pdf_paragraph(f"{alert['text']}: {alert['detail']}", styles["cell_bold"])]],
            colWidths=[content_width],
        )
        alert_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(alert["bg"])),
                    ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor(alert["fg"])),
                    ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor(alert["bg"])),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ]
            )
        )

        story = [
            self.pdf_paragraph("Quartalsübersicht Verhinderungspflege", styles["title"]),
            self.pdf_paragraph(f"Pflegebedürftige Person: {current_base['insured_person']}", styles["meta"]),
            self.pdf_paragraph(f"Versichertennummer: {current_base['insurance_number']}", styles["meta"]),
            self.pdf_paragraph(f"Abrechnungsjahr: {current_base['year']}", styles["meta"]),
            Spacer(1, 3 * mm),
            alert_table,
            Spacer(1, 3 * mm),
            chart,
            Spacer(1, 3 * mm),
            self.pdf_paragraph(
                f"Verbraucht bisher: {self.money_fmt(breakdown['total_spent'])} ({breakdown['spent_percent']:.1f} %)".replace(".", ",", 1),
                styles["cell_bold"],
            ),
            self.pdf_paragraph(
                f"Restbudget aktuell: {self.money_fmt(breakdown['remaining_budget'])} ({breakdown['remaining_percent']:.1f} %)".replace(".", ",", 1),
                styles["cell_bold"],
            ),
            Spacer(1, 3 * mm),
            summary_table,
        ]
        filename = f"verhinderungspflege_quartal_{safe_filename_part(current_base['insured_person'])}_{current_base['year']}.pdf"
        pdf_path = self.save_pdf_document(self.pdf_path(filename), story)
        self.open_pdf_file(pdf_path)

    def print_year(self):
        self.apply_base()
        if not self.confirm_privacy_ready("Jahresansicht PDF"):
            return
        current_base = self.current_base()
        styles = self.build_pdf_styles()
        rows = [
            [
                self.pdf_paragraph("Monat", styles["cell_bold"]),
                self.pdf_paragraph("Stunden", styles["cell_bold"]),
                self.pdf_paragraph("Kosten EUR", styles["cell_bold"]),
                self.pdf_paragraph("Rest Monatsbudget EUR", styles["cell_bold"]),
                self.pdf_paragraph("Rest Tage", styles["cell_bold"]),
            ]
        ]
        monthly_budget = self.monthly_budget_limit()
        monthly_days = self.monthly_days_limit()
        daily_hour_limit = self.hours_per_day_limit()
        grand_hours = 0.0
        grand_cost = 0.0
        for month in MONTHS.values():
            total = self.totals(month)
            grand_hours += total["hours"]
            grand_cost += total["cost"]
            remaining_budget = monthly_budget - total["cost"]
            remaining_days = monthly_days - (total["hours"] / daily_hour_limit if daily_hour_limit else 0.0)
            rows.append(
                [
                    self.pdf_paragraph(month, styles["cell"]),
                    self.pdf_paragraph(self.fmt(total["hours"]), styles["cell"]),
                    self.pdf_paragraph(self.fmt(total["cost"]), styles["cell"]),
                    self.pdf_paragraph(self.fmt(remaining_budget), styles["cell"]),
                    self.pdf_paragraph(self.fmt(remaining_days), styles["cell"]),
                ]
            )
        rows.append(
            [
                self.pdf_paragraph("Gesamt", styles["cell_bold"]),
                self.pdf_paragraph(self.fmt(grand_hours), styles["cell_bold"]),
                self.pdf_paragraph(self.fmt(grand_cost), styles["cell_bold"]),
                self.pdf_paragraph(self.fmt((monthly_budget * 12) - grand_cost), styles["cell_bold"]),
                self.pdf_paragraph(self.fmt(num(self.current_base().get("annual_days_limit", 56.0)) - (grand_hours / daily_hour_limit if daily_hour_limit else 0.0)), styles["cell_bold"]),
            ]
        )
        content_width = A4[0] - (40 * mm)
        table = Table(rows, colWidths=[40 * mm, 28 * mm, 34 * mm, 46 * mm, content_width - (148 * mm)])
        table.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#666666")),
                    ("LINEABOVE", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                    ("LINEBELOW", (0, 0), (-1, 0), 0.8, colors.HexColor("#555555")),
                    ("LINEABOVE", (0, -1), (-1, -1), 0.8, colors.HexColor("#555555")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (1, 0), (-1, -1), "CENTER"),
                    ("FONTSIZE", (0, 0), (-1, -1), 7),
                    ("TOPPADDING", (0, 0), (-1, -1), 2),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ]
            )
        )
        story = [
            self.pdf_paragraph(f"Jahresansicht {current_base['year']}", styles["title"]),
            self.pdf_paragraph(f"Pflegebedürftige Person: {current_base['insured_person']}", styles["meta"]),
            self.pdf_paragraph(f"Versichertennummer: {current_base['insurance_number']}", styles["meta"]),
            Spacer(1, 3 * mm),
            table,
        ]
        filename = f"verhinderungspflege_jahr_{safe_filename_part(current_base['insured_person'])}_{current_base['year']}.pdf"
        pdf_path = self.save_pdf_document(self.pdf_path(filename), story)
        self.open_pdf_file(pdf_path)


if __name__ == "__main__":
    if sys.argv[1:] == ["--beispiel-2027"]:
        demo_window = tk.Tk()
        build_budget_preview_2027(demo_window, demo=True)
        demo_window.mainloop()
    else:
        App().mainloop()

