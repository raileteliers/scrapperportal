# -*- coding: utf-8 -*-
"""Portal Inmobiliario (Portalinmobiliario.com) scraper

- Playwright browser automation
- Parses Nordic JSON from __NORDIC_RENDERING_CTX__ / _n.ctx.r
- Paginates using pagination.next_page.url (pattern _Desde_49_ ...)
- Exports formatted Excel (no #######)
- Avoids PermissionError by saving to a unique filename when locked
- Checkpointing every N rows

Usage:
  pip install -r requirements.txt
  python searchdatahouse.py

Set MAX_LISTINGS to control how many listings to collect.
"""

import json
import math
import os
import re
import sys
import time
import unicodedata
from datetime import datetime
from decimal import Decimal
from html.parser import HTMLParser
from http.client import HTTPException
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import parse_qs, unquote_plus, urlparse
from urllib.request import urlopen
from zoneinfo import ZoneInfo

import pandas as pd

from playwright.sync_api import sync_playwright

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIG
# ============================================================
DEFAULT_LISTING_URL = (
    "https://www.portalinmobiliario.com/venta/casa/propiedades-usadas/"
    "las-condes-metropolitana/_OrderId_PRICE_PriceRange_0CLP-400000000CLP_NoIndex_True"
)
LISTING_URL = os.environ.get("LISTING_URL", DEFAULT_LISTING_URL)

PROPERTY_TYPE = os.environ.get("PROPERTY_TYPE", "auto").lower()
MAX_LISTINGS = int(os.environ.get("MAX_LISTINGS", "300"))
# Headless por defecto: Chrome corre sin ventana visible.
HEADLESS = os.environ.get("HEADLESS", "true").lower() == "true"
BROWSER_CHANNEL = os.environ.get("BROWSER_CHANNEL")
CHECKPOINT_EVERY_N = int(os.environ.get("CHECKPOINT_EVERY_N", "50"))
PRICE_PER_M2_THRESHOLD_UF = 60
CHILE_TZ = ZoneInfo("America/Santiago")
UF_API_URL = "https://mindicador.cl/api/uf"
UF_CACHE_FILE = os.environ.get("UF_CACHE_FILE", ".uf_cache.json")
BLOCK_HEAVY_RESOURCES = os.environ.get("BLOCK_HEAVY_RESOURCES", "true").lower() == "true"
INITIAL_PAGE_DELAY_SECONDS = float(os.environ.get("INITIAL_PAGE_DELAY_SECONDS", "0.2"))
AFTER_NORDIC_DELAY_SECONDS = float(os.environ.get("AFTER_NORDIC_DELAY_SECONDS", "0.1"))
NEXT_PAGE_DELAY_SECONDS = float(os.environ.get("NEXT_PAGE_DELAY_SECONDS", "0.5"))
ROW_DELAY_SECONDS = float(os.environ.get("ROW_DELAY_SECONDS", "0"))
OVERLAY_DISMISS_TRIES = int(os.environ.get("OVERLAY_DISMISS_TRIES", "2"))
SAVE_DEBUG_HTML = os.environ.get("SAVE_DEBUG_HTML", "false").lower() == "true"

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/135.0 Safari/537.36"
)

DEBUG_HTML_FILE = os.environ.get("DEBUG_HTML_FILE", "debug_playwright.html")
CHECKPOINT_FILE = os.environ.get("CHECKPOINT_FILE")
OUTPUT_XLSX = os.environ.get("OUTPUT_XLSX")


# ============================================================
# UTILS
# ============================================================
def iso_now():
    return datetime.now(CHILE_TZ).isoformat(timespec="seconds")


def report_progress(event, **values):
    """Mensajes para la ventana, independientes de los textos del terminal."""
    if os.environ.get("SCRAPER_GUI") == "1":
        print("GUI:" + json.dumps({"event": event, **values}), flush=True)


def fixed_sleep(seconds):
    if seconds > 0:
        time.sleep(seconds)


def clean_number(text):
    if not text:
        return None
    digits = re.sub(r"[^\d]", "", str(text))
    return int(digits) if digits else None


def useful_area_m2(attributes):
    fallback = None
    for text in attributes:
        label = text.lower()
        match = re.search(r"([\d.,]+)\s*m[²2]\b", label)
        if not match:
            continue
        number = match.group(1)
        if re.fullmatch(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?", number):
            number = number.replace(".", "")
        if not re.fullmatch(r"\d+(?:[.,]\d+)?", number):
            continue
        area = float(number.replace(",", "."))
        if "útil" in label or "util" in label:
            return area
        if "total" not in label and "terreno" not in label:
            fallback = area
    return fallback


def positive_number(value):
    if type(value) in (int, float) and value > 0 and math.isfinite(value):
        return value
    return None


def normalize_url(u):
    if not u:
        return ""
    if u.startswith("http"):
        return u
    return "https://www." + u.lstrip("/")


def slugify_text(text, default="busqueda", max_length=90):
    normalized = unicodedata.normalize("NFKD", str(text or ""))
    ascii_text = normalized.encode("ascii", "ignore").decode("ascii")
    slug = re.sub(r"[^a-zA-Z0-9]+", "_", ascii_text.lower()).strip("_")
    slug = re.sub(r"_+", "_", slug)
    return (slug[:max_length].strip("_") or default)


def search_location(url):
    parts = [unquote_plus(p) for p in urlparse(url).path.split("/") if p]
    for part in parts:
        if part.startswith("_"):
            break
        if part in {"venta", "arriendo", "casa", "departamento", "propiedades-usadas",
                    "propiedades-nuevas", "proyectos"}:
            continue
        return part.removesuffix("-metropolitana")
    return ""


def search_city(nordic_data, url):
    state = nordic_data["appProps"]["pageProps"]["initialState"]
    for component in (state.get("sidebar") or {}).get("components", []):
        if component.get("type") != "APPLIED_FILTERS":
            continue
        for field in component.get("filters", []):
            if field.get("id") == "city":
                cities = [v["name"] for v in field.get("values", []) if v.get("name")]
                if len(cities) == 1:
                    return cities[0]
                return None
    location = search_location(url)
    if location and f"/{location}-metropolitana" in unquote_plus(urlparse(url).path):
        return location.replace("-", " ").title()
    return None


def get_applied_filter_parts(url):
    fragment = unquote_plus(urlparse(url).fragment or "")
    params = parse_qs(fragment)
    filter_name = (params.get("applied_filter_name") or [""])[0]
    value_name = (params.get("applied_value_name") or [""])[0]

    parts = []
    if filter_name:
        parts.append(filter_name)
    if value_name:
        parts.append(value_name)
    return parts


def build_search_slug(url):
    property_type = detect_property_type(url)
    if property_type == "auto":
        property_type = "propiedades"

    parts = ["properties", property_type, search_location(url)]
    parts.extend(get_applied_filter_parts(url))
    return slugify_text("_".join(parts))


def configure_run_filenames(url, day=None):
    global CHECKPOINT_FILE, OUTPUT_XLSX

    search_slug = build_search_slug(url)
    today = (day or datetime.now(CHILE_TZ).date()).isoformat()
    CHECKPOINT_FILE = os.environ.get("CHECKPOINT_FILE") or f"checkpoint_{search_slug}_{today}.json"
    OUTPUT_XLSX = os.environ.get("OUTPUT_XLSX") or f"{search_slug}_{today}.xlsx"


def parse_listing_url(text):
    url = text.strip()
    markdown = re.fullmatch(r"\[[^\]]*\]\((.+)\)", url)
    if markdown:
        url = markdown.group(1).strip()
    if any(char.isspace() for char in url):
        return None
    try:
        parsed = urlparse(url)
    except ValueError:
        return None
    if parsed.scheme not in ("http", "https"):
        return None
    if parsed.netloc.lower() not in ("www.portalinmobiliario.com", "portalinmobiliario.com"):
        return None
    if not parsed.path.strip("/"):
        return None
    return url


def choose_listing_url(default_url):
    if "LISTING_URL" in os.environ:
        url = parse_listing_url(os.environ["LISTING_URL"])
        if not url:
            raise SystemExit("LISTING_URL debe ser un enlace de búsqueda de Portal Inmobiliario.")
        return url
    if not sys.stdin.isatty():
        return default_url

    print("\n=== Portal Inmobiliario Scraper ===")
    print("1) Casas usadas en Las Condes hasta $400.000.000")
    print("2) Ingresar otro enlace de Portal Inmobiliario")
    while True:
        try:
            option = input("Pega el enlace aquí o elige 1 o 2 [1]: ").strip()
            if option in ("", "1"):
                return default_url
            if option == "2":
                option = input("Pega el enlace de la búsqueda: ")
        except EOFError:
            raise SystemExit("Búsqueda cancelada.") from None

        url = parse_listing_url(option)
        if url:
            return url
        print("Opción o enlace inválido. Pega una URL de Portal Inmobiliario o elige 1 o 2.")


def detect_block_or_captcha(html: str) -> bool:
    if not html:
        return False
    s = html.lower()
    keywords = [
        "captcha", "verifica que eres", "verify you are", "robot",
        "soy humano", "challenge", "security check"
    ]
    return any(k in s for k in keywords)


def detect_property_type(url):
    low = (url or "").lower()
    if "/departamento/" in low:
        return "departamento"
    if "/casa/" in low:
        return "casa"
    return "auto"


def matches_property_type(headline, title, url, property_type):
    if property_type == "auto":
        return True

    haystack = " ".join([headline or "", title or "", url or ""]).lower()
    if property_type == "departamento":
        return "departamento" in haystack or "/departamento/" in haystack
    if property_type == "casa":
        return "casa" in haystack or "/casa/" in haystack
    return True


def empty_checkpoint_state():
    return {
        "listing_url": LISTING_URL,
        "property_type": PROPERTY_TYPE,
        "page_number": 1,
        "current_url": LISTING_URL,
        "page_offset": 0,
        "page_prefix": [],
        "city": None,
        "completed_rows": 0,
        "scraped_urls": [],
        "rows": [],
        "errors": []
    }


def load_checkpoint():
    p = Path(CHECKPOINT_FILE)
    if not p.exists():
        return empty_checkpoint_state()
    try:
        state = json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        print("Checkpoint ilegible. Se reinicia desde la primera pagina.")
        return empty_checkpoint_state()
    if not isinstance(state, dict):
        return empty_checkpoint_state()

    checkpoint_url = state.get("listing_url")
    if checkpoint_url and checkpoint_url != LISTING_URL:
        print("Checkpoint ignorado: pertenece a otro link de busqueda.")
        return empty_checkpoint_state()
    if not checkpoint_url or not empty_checkpoint_state().keys() <= state.keys():
        print("Checkpoint antiguo sin posicion fiable. Se reinicia desde la primera pagina.")
        return empty_checkpoint_state()
    if state.get("property_type") != PROPERTY_TYPE:
        print("Checkpoint ignorado: pertenece a otro tipo de propiedad.")
        return empty_checkpoint_state()

    return state


def write_json_atomic(path, data):
    path = Path(path)
    tmp = NamedTemporaryFile("w", dir=path.parent, encoding="utf-8", delete=False)
    try:
        with tmp:
            json.dump(data, tmp, ensure_ascii=False, indent=2, allow_nan=False)
        Path(tmp.name).replace(path)
    finally:
        Path(tmp.name).unlink(missing_ok=True)


def save_checkpoint(state):
    write_json_atomic(CHECKPOINT_FILE, state)


# ============================================================
# UF
# ============================================================
def valid_rate(value):
    return positive_number(value) is not None


def fetch_current_uf_clp(day=None):
    day = day or datetime.now(CHILE_TZ).date()
    with urlopen(UF_API_URL, timeout=5) as response:
        data = json.load(response)
    if not isinstance(data, dict) or data.get("codigo") != "uf" or not isinstance(data.get("serie"), list):
        raise ValueError("Respuesta de UF invalida")
    for entry in data["serie"]:
        if not isinstance(entry, dict) or str(entry.get("fecha")).split("T")[0] != day.isoformat():
            continue
        if valid_rate(entry.get("valor")):
            return float(entry["valor"])
    raise ValueError(f"Sin UF valida para {day}")


class SiiUFParser(HTMLParser):
    """Las tablas mensuales del SII agrupan pares <th>dia</th><td>UF</td>."""
    MONTHS = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
              "agosto", "septiembre", "octubre", "noviembre", "diciembre")

    def __init__(self, day):
        super().__init__()
        self.month_id = "mes_" + self.MONTHS[day.month - 1]
        self.day = str(day.day)
        self.depth = 0
        self.cell = None
        self.match_day = False
        self.value = None

    def handle_starttag(self, tag, attrs):
        if tag == "div" and (self.depth or dict(attrs).get("id") == self.month_id):
            self.depth += 1
        if self.depth and tag in ("th", "td"):
            self.cell = ""

    def handle_data(self, data):
        if self.cell is not None:
            self.cell += data

    def handle_endtag(self, tag):
        if tag == "div" and self.depth:
            self.depth -= 1
        if tag not in ("th", "td") or self.cell is None:
            return
        text = self.cell.strip()
        self.cell = None
        if tag == "td" and self.match_day and re.fullmatch(r"(?:\d{1,3}(?:\.\d{3})+|\d+),\d{2}", text):
            self.value = float(text.replace(".", "").replace(",", "."))
        self.match_day = tag == "th" and text == self.day


def fetch_sii_uf(day):
    parser = SiiUFParser(day)
    url = f"https://www.sii.cl/valores_y_fechas/uf/uf{day.year}.htm"
    with urlopen(url, timeout=8) as response:
        parser.feed(response.read().decode("latin-1"))
    parser.close()
    if not valid_rate(parser.value):
        raise ValueError(f"Sin UF valida para {day}")
    return parser.value


def daily_uf(day):
    cache = Path(UF_CACHE_FILE)
    try:
        entry = json.loads(cache.read_text(encoding="utf-8"))
        if (isinstance(entry, dict) and entry.get("date") == day.isoformat()
                and entry.get("source") in ("MiIndicador", "SII") and valid_rate(entry.get("value"))):
            return entry["value"], entry["source"], True
    except (OSError, ValueError):
        pass

    attempts = [
        ("MiIndicador", fetch_current_uf_clp),
        ("MiIndicador", fetch_current_uf_clp),
        ("SII", fetch_sii_uf),
    ]
    for source, fetch in attempts:
        try:
            value = fetch(day)
        except (OSError, HTTPException, ValueError) as exc:
            print(f"Advertencia: {source} no entrego la UF del {day}: {exc}")
            continue
        try:
            write_json_atomic(cache, {"date": day.isoformat(), "source": source, "value": value})
        except OSError as exc:
            print(f"Advertencia: no se pudo guardar el cache UF: {exc}")
        return value, source, False
    return None, "Not available", False


def calculate_price_metrics(price_clp, price_uf, useful_area, uf_value_clp):
    normalized_clp = positive_number(price_clp)
    normalized_uf = positive_number(price_uf)
    # Compare the actual quotient, including when a decimal area gives exactly 60.
    uf_amount = Decimal(str(normalized_uf)) if normalized_uf is not None else None

    if valid_rate(uf_value_clp):
        if normalized_clp is None and normalized_uf is not None:
            normalized_clp = round(normalized_uf * uf_value_clp)
        if normalized_uf is None and normalized_clp is not None:
            uf_amount = Decimal(str(normalized_clp)) / Decimal(str(uf_value_clp))
            normalized_uf = float(uf_amount)

    area = positive_number(useful_area)
    if area is None:
        return normalized_clp, normalized_uf, None, None

    price_clp_per_m2 = round(normalized_clp / area) if normalized_clp is not None else None
    price_uf_per_m2 = float(uf_amount / Decimal(str(area))) if uf_amount is not None else None
    return normalized_clp, normalized_uf, price_clp_per_m2, price_uf_per_m2


def add_price_metrics(row, uf_value_clp):
    price_normalized_clp, price_normalized_uf, price_clp_per_m2, price_uf_per_m2 = calculate_price_metrics(
        row.get("Price_CLP"),
        row.get("Price_UF"),
        row.get("Useful_Area_m2"),
        uf_value_clp,
    )
    row["UF_Value_CLP"] = uf_value_clp if uf_value_clp is not None else "Not listed"
    row["Price_Normalized_CLP"] = (
        price_normalized_clp if price_normalized_clp is not None else "Not listed"
    )
    row["Price_Normalized_UF"] = (
        price_normalized_uf if price_normalized_uf is not None else "Not listed"
    )
    row["Price_CLP_per_m2"] = (
        price_clp_per_m2 if price_clp_per_m2 is not None else "Not listed"
    )
    row["Price_UF_per_m2"] = (
        price_uf_per_m2 if price_uf_per_m2 is not None else "Not listed"
    )
    return row


# ============================================================
# FILE LOCK SAFE OUTPUT (fix PermissionError)
# ============================================================
def unique_name(path: str) -> str:
    p = Path(path)
    stamp = datetime.now(CHILE_TZ).strftime("%H%M%S-%f")
    return str(p.with_name(f"{p.stem}_{stamp}{p.suffix}"))


def safe_excel_path(path: str) -> str:
    p = Path(path)
    if not p.exists():
        return str(p)

    return unique_name(path)


# ============================================================
# OVERLAY DISMISS
# ============================================================
def dismiss_overlays(page, tries=OVERLAY_DISMISS_TRIES):
    xpaths = [
        "//button[contains(., 'Entendido')]",
        "//button[contains(., 'Aceptar')]",
        "//button[contains(., 'Acepto')]",
        "//button[contains(., 'Aceptar todo')]",
        "//button[contains(., 'Aceptar todas')]",
        "//button[contains(., 'Accept')]",
        "//button[contains(., 'Accept all')]",
        "//button[contains(., 'OK')]",
    ]
    for _ in range(tries):
        clicked = False
        for xp in xpaths:
            try:
                btns = page.locator(f"xpath={xp}")
                for idx in range(btns.count()):
                    b = btns.nth(idx)
                    try:
                        if b.is_visible() and b.is_enabled():
                            b.click(timeout=1000)
                            clicked = True
                            fixed_sleep(0.1)
                    except Exception:
                        pass
            except Exception:
                pass
        if not clicked:
            break


# ============================================================
# NORDIC JSON
# ============================================================
def wait_for_nordic_ctx(page, timeout=90):
    timeout_ms = timeout * 1000
    page.wait_for_selector("#__NORDIC_RENDERING_CTX__", state="attached", timeout=timeout_ms)
    page.wait_for_function(
        """() => {
            const el = document.querySelector("#__NORDIC_RENDERING_CTX__");
            return Boolean(el && el.textContent && el.textContent.includes("_n.ctx.r="));
        }""",
        timeout=timeout_ms,
    )


def extract_nordic_json_from_dom(page):
    txt = page.locator("#__NORDIC_RENDERING_CTX__").text_content(timeout=5000) or ""

    marker = "_n.ctx.r="
    idx = txt.find(marker)
    if idx == -1:
        return None

    payload = txt[idx + len(marker):].lstrip()
    decoder = json.JSONDecoder()
    obj, end = decoder.raw_decode(payload)
    return obj


def block_heavy_resource(route):
    resource_type = route.request.resource_type
    if resource_type in {"image", "media", "font"}:
        route.abort()
        return
    route.continue_()


def parse_polycards(nordic_data):
    results = (
        nordic_data.get("appProps", {})
                  .get("pageProps", {})
                  .get("initialState", {})
                  .get("results", [])
    )
    return [x for x in results if x.get("id") == "POLYCARD"]


def components_to_dict(components):
    out = {}
    for c in components or []:
        t = c.get("type")
        if t:
            out[t] = c.get(t, {})
    return out


def get_next_page_url(nordic_data):
    state = nordic_data["appProps"]["pageProps"]["initialState"]
    pagination = state.get("pagination") or {}
    return (pagination.get("next_page") or {}).get("url")


# ============================================================
# EXCEL FORMATTING
# ============================================================
def export_excel(out_path, df, err_df, session):
    with open(out_path, "xb") as output:
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Listings")
            err_df.to_excel(writer, index=False, sheet_name="Errors")
            pd.DataFrame([session]).to_excel(writer, index=False, sheet_name="Session Info")
    format_excel(out_path)


def format_excel(file_path: str, sheet_name="Listings"):
    wb = openpyxl.load_workbook(file_path)
    if sheet_name not in wb.sheetnames:
        wb.save(file_path)
        return

    ws = wb[sheet_name]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    header_font = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="D9E1F2")

    for c in range(1, ws.max_column + 1):
        cell = ws.cell(1, c)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center", wrap_text=True)

    headers = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}

    wrap_cols = {"Title", "Address", "Seller", "Description", "Source_URL"}
    for name in wrap_cols:
        if name in headers:
            col = headers[name]
            for r in range(2, ws.max_row + 1):
                ws.cell(r, col).alignment = Alignment(wrap_text=True, vertical="top")

    clp_columns = {"Price_CLP", "UF_Value_CLP", "Price_Normalized_CLP", "Price_CLP_per_m2"}
    for name in clp_columns:
        if name in headers:
            col = headers[name]
            for r in range(2, ws.max_row + 1):
                cell = ws.cell(r, col)
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '"$"#,##0.00' if name == "UF_Value_CLP" else '"$"#,##0'

    if "Price_UF" in headers:
        col = headers["Price_UF"]
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(r, col)
            if isinstance(cell.value, (int, float)):
                cell.number_format = '"UF"#,##0'

    if "Price_Normalized_UF" in headers:
        col = headers["Price_Normalized_UF"]
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(r, col)
            if isinstance(cell.value, (int, float)):
                cell.number_format = '"UF"#,##0.00'

    if "Price_USD" in headers:
        col = headers["Price_USD"]
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(r, col)
            if isinstance(cell.value, (int, float)):
                cell.number_format = '"US$"#,##0.00'

    alt_fill = PatternFill("solid", fgColor="F7F7F7")
    for r in range(2, ws.max_row + 1, 2):
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).fill = alt_fill

    if "Price_UF_per_m2" in headers:
        col = headers["Price_UF_per_m2"]
        alert_fill = PatternFill("solid", fgColor="FFC7CE")
        alert_font = Font(color="9C0006")
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(r, col)
            value = positive_number(cell.value)
            if value is None:
                continue
            cell.number_format = '#,##0.00" UF/m²"'
            if round(value, 2) == PRICE_PER_M2_THRESHOLD_UF:
                cell.number_format = '#,##0.00########" UF/m²"'
            if value < PRICE_PER_M2_THRESHOLD_UF:
                cell.fill = alert_fill
                cell.font = alert_font

    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            v = ws.cell(row_idx, col_idx).value
            if v is None:
                continue
            max_len = max(max_len, len(str(v)))
        width = 24 if col_idx == headers.get("Price_UF_per_m2") else min(max_len + 2, 60)
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    wb.save(file_path)


# ============================================================
# MAIN
# ============================================================
def parse_listing(item, city):
    poly = item.get("polycard", {})
    meta = poly.get("metadata", {})
    comps = components_to_dict(poly.get("components", []))

    url = normalize_url(meta.get("url", ""))

    headline = (comps.get("headline", {}).get("text") or "Not listed").strip()
    title = (comps.get("title", {}).get("text") or "Not listed").strip()
    address = (comps.get("location", {}).get("text") or "Not listed").strip()
    seller = (comps.get("seller", {}).get("text") or "Not listed").strip()

    title = re.sub(r"\s+", " ", title).strip()
    seller = re.sub(r"\s+", " ", seller).strip()

    if not matches_property_type(headline, title, url, PROPERTY_TYPE):
        return None

    price_block = comps.get("price", {}).get("current_price", {}) or {}
    price_value = price_block.get("value")
    price_currency = price_block.get("currency")

    price_clp = price_value if price_currency == "CLP" else None
    price_uf = price_value if price_currency in ("CLF", "UF") else None
    price_usd = price_value if price_currency == "USD" else None

    attrs = comps.get("attributes_list", {}).get("texts", []) or []
    bedrooms = bathrooms = None
    useful_area = useful_area_m2(attrs)
    for t in attrs:
        low = t.lower()
        if "dorm" in low:
            bedrooms = clean_number(low)
        elif "bañ" in low:
            bathrooms = clean_number(low)

    return {
        "Headline": headline,
        "Title": title,
        "Address": address,
        "Comuna": city or "Not listed",
        "Price_CLP": price_clp,
        "Price_UF": price_uf,
        "Price_USD": price_usd,
        "Bedrooms": bedrooms if bedrooms is not None else "Not listed",
        "Bathrooms": bathrooms if bathrooms is not None else "Not listed",
        "Useful_Area_m2": useful_area if useful_area is not None else "Not listed",
        "Seller": seller,
        "Description": "Not listed",
        "Source_URL": url or "Not listed",
        "Scraped_At": iso_now(),
    }


def card_key(item):
    meta = item["polycard"].get("metadata", {})
    return meta.get("id") or meta.get("url")


def collect_page(state, nordic_data, scraped_urls, uf_value_clp):
    cards = parse_polycards(nordic_data)
    keys = [card_key(item) for item in cards]
    offset = state["page_offset"]
    # Los avisos destacados pueden reordenarse entre dos ejecuciones.
    if offset and (offset > len(cards) or keys[:offset] != state["page_prefix"]):
        print("Cambio el orden de los avisos. Revisando la pagina completa.")
        offset = 0

    state["city"] = search_city(nordic_data, LISTING_URL) or state["city"]
    rows = state["rows"]
    duplicates = 0
    for index in range(offset, len(cards)):
        if len(rows) >= MAX_LISTINGS:
            break
        state["page_offset"] = index + 1
        row = parse_listing(cards[index], state["city"])
        if row is None:
            continue
        url = row["Source_URL"]
        if url in scraped_urls:
            duplicates += 1
            continue
        if url != "Not listed":
            scraped_urls.add(url)
            state["scraped_urls"].append(url)
        rows.append(add_price_metrics(row, uf_value_clp))
        state["completed_rows"] = len(rows)
        if len(rows) % CHECKPOINT_EVERY_N == 0 and len(rows) < MAX_LISTINGS:
            state["page_prefix"] = keys[:index + 1]
            save_checkpoint(state)
        fixed_sleep(ROW_DELAY_SECONDS)

    state["last_page_number"] = state["page_number"]
    if state["page_offset"] >= len(cards):
        state["current_url"] = get_next_page_url(nordic_data) or ""
        if state["current_url"]:
            state["page_number"] += 1
        state["page_offset"] = 0
    state["page_prefix"] = keys[:state["page_offset"]]
    save_checkpoint(state)
    return duplicates


def browser_channel():
    if BROWSER_CHANNEL:
        return BROWSER_CHANNEL
    if sys.platform != "win32":
        return "chrome"
    roots = [os.environ.get(key) for key in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA")]
    for channel, relative in (("chrome", "Google/Chrome/Application/chrome.exe"),
                              ("msedge", "Microsoft/Edge/Application/msedge.exe")):
        if any((Path(root) / relative).is_file() for root in roots if root):
            return channel
    report_progress("no_browser")
    raise SystemExit("Instala Google Chrome o Microsoft Edge para buscar propiedades.")


def collect_listings(state, uf_value_clp):
    scraped_urls = set(state["scraped_urls"])
    duplicates_skipped = 0
    debug_html_written = False
    channel = browser_channel()
    playwright = sync_playwright().start()
    browser = playwright.chromium.launch(
        channel=channel,
        headless=HEADLESS,
        args=[
            "--disable-blink-features=AutomationControlled",
            "--disable-dev-shm-usage",
            "--no-sandbox",
        ],
    )
    context = browser.new_context(
        user_agent=USER_AGENT,
        locale="es-CL",
        timezone_id="America/Santiago",
        viewport={"width": 1920, "height": 1080},
    )
    context.add_init_script(
        "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
    )
    if BLOCK_HEAVY_RESOURCES:
        context.route("**/*", block_heavy_resource)
    page = context.new_page()
    page.set_default_timeout(30000)
    page.set_default_navigation_timeout(90000)

    try:
        while len(state["rows"]) < MAX_LISTINGS and state["current_url"]:
            page.goto(state["current_url"], wait_until="domcontentloaded", timeout=90000)
            fixed_sleep(INITIAL_PAGE_DELAY_SECONDS)
            dismiss_overlays(page)

            wait_for_nordic_ctx(page, timeout=90)
            fixed_sleep(AFTER_NORDIC_DELAY_SECONDS)
            dismiss_overlays(page)

            html = page.content()
            if SAVE_DEBUG_HTML:
                Path(DEBUG_HTML_FILE).write_text(html, encoding="utf-8")
                debug_html_written = True

            if detect_block_or_captcha(html):
                Path(DEBUG_HTML_FILE).write_text(html, encoding="utf-8")
                debug_html_written = True
                page.screenshot(path="captcha_or_block.png", full_page=True)
                raise SystemExit("Bloqueo/CAPTCHA detectado. Screenshot: captcha_or_block.png")

            nordic_data = extract_nordic_json_from_dom(page)
            if not nordic_data:
                raise SystemExit(f"Nordic JSON no encontrado. Revisa {DEBUG_HTML_FILE}")

            duplicates_skipped += collect_page(state, nordic_data, scraped_urls, uf_value_clp)
            report_progress("search", count=len(state["rows"]))
            if state["current_url"] and len(state["rows"]) < MAX_LISTINGS:
                fixed_sleep(NEXT_PAGE_DELAY_SECONDS)
    finally:
        context.close()
        browser.close()
        playwright.stop()

    return duplicates_skipped, debug_html_written


def main():
    global LISTING_URL, PROPERTY_TYPE
    LISTING_URL = choose_listing_url(LISTING_URL)
    print(f"Búsqueda seleccionada: {LISTING_URL.split('#', 1)[0]}")
    day = datetime.now(CHILE_TZ).date()
    configure_run_filenames(LISTING_URL, day)
    if PROPERTY_TYPE not in {"casa", "departamento"}:
        PROPERTY_TYPE = detect_property_type(LISTING_URL)
    if MAX_LISTINGS <= 0 or CHECKPOINT_EVERY_N <= 0:
        raise SystemExit("MAX_LISTINGS y CHECKPOINT_EVERY_N deben ser positivos.")

    state = load_checkpoint()
    report_progress("uf")
    uf_value_clp, uf_source, cached = daily_uf(day)
    if uf_value_clp is None:
        print("Sin UF del dia. Se conservan los precios originales y se calculan UF/m2 solo para avisos en UF.")
    else:
        origin = f"{uf_source}, cache" if cached else uf_source
        print(f"UF del {day} ({origin}): ${uf_value_clp:,.2f} CLP")

    # Recalcular tambien los avisos guardados cuando vuelve a estar disponible la UF.
    for row in state["rows"]:
        add_price_metrics(row, uf_value_clp)
    duplicates_skipped = 0
    debug_html_written = False
    if state["current_url"] and len(state["rows"]) < MAX_LISTINGS:
        report_progress("search", count=len(state["rows"]))
        duplicates_skipped, debug_html_written = collect_listings(state, uf_value_clp)
    else:
        print("Se exportan los avisos ya guardados en el checkpoint.")

    rows = state["rows"][:MAX_LISTINGS]
    if not rows and os.environ.get("SCRAPER_GUI") == "1":
        report_progress("empty")
        return
    report_progress("export", count=len(rows))
    errors = state["errors"]
    df = pd.DataFrame(rows)
    err_df = pd.DataFrame(errors)

    columns = [
        "Headline", "Title", "Address", "Comuna",
        "Price_CLP", "Price_UF", "Price_USD",
        "UF_Value_CLP", "Price_Normalized_UF",
        "Price_UF_per_m2",
        "Bedrooms", "Bathrooms", "Useful_Area_m2",
        "Seller", "Source_URL", "Scraped_At"
    ]

    for c in columns:
        if c not in df.columns:
            df[c] = "Not listed"
    df = df[columns]

    if err_df.empty:
        err_df = pd.DataFrame(columns=[
            "Timestamp", "Listing URL", "Error Type", "Error Message", "Retry Count"
        ])

    session = {
        "Listing URL": LISTING_URL,
        "City": state["city"] or "Not listed",
        "Property Type": PROPERTY_TYPE,
        "Max Listings": MAX_LISTINGS,
        "Headless": HEADLESS,
        "Scraped At": iso_now(),
        "Debug HTML": DEBUG_HTML_FILE if debug_html_written else "",
        "Checkpoint": CHECKPOINT_FILE,
        "UF Refresh Mode": "daily",
        "UF Source": uf_source,
        "UF Date": day.isoformat() if uf_value_clp is not None else "Not listed",
        "UF Cached": cached,
        "UF Value CLP": uf_value_clp if uf_value_clp is not None else "Not listed",
        "Price per m2 Threshold UF": PRICE_PER_M2_THRESHOLD_UF,
        "Checkpoint Every N": CHECKPOINT_EVERY_N,
        "Block Heavy Resources": BLOCK_HEAVY_RESOURCES,
        "Row Delay Seconds": ROW_DELAY_SECONDS,
        "Next Page Delay Seconds": NEXT_PAGE_DELAY_SECONDS,
        "Save Debug HTML": SAVE_DEBUG_HTML,
        "Last Page Number": state.get("last_page_number", state["page_number"]),
        "Collected Rows": len(df),
        "Duplicates Skipped": duplicates_skipped
    }

    out_path = safe_excel_path(OUTPUT_XLSX)
    try:
        export_excel(out_path, df, err_df, session)
    except (FileExistsError, PermissionError):
        out_path = unique_name(OUTPUT_XLSX)
        export_excel(out_path, df, err_df, session)

    report_progress("done", path=str(Path(out_path).resolve()), count=len(rows),
                    uf_available=uf_value_clp is not None)
    print(f"✓ {len(df)} properties collected (unique)")
    print(f"✗ {len(errors)} errors (see Errors tab)")
    print(f"⏭ {duplicates_skipped} duplicates skipped")
    print(f"File ready: {out_path}")
    print(f"Checkpoint saved: {CHECKPOINT_FILE}")
    if debug_html_written:
        print(f"Debug HTML saved: {DEBUG_HTML_FILE}")
    else:
        print(f"Debug HTML disabled: set SAVE_DEBUG_HTML=true to write {DEBUG_HTML_FILE}")


if __name__ == "__main__":
    main()
