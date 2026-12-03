import argparse, os, re, sys, time, threading
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests
from requests.adapters import HTTPAdapter
from bs4 import BeautifulSoup

# ---------------- CONFIG ----------------
EXCEL_FILE = r"C:\Users\Dan\Downloads\Firme research\04.11.2026\firme_timis_filtrat_caen.xlsx"  # <-- change me
EXCEL_SHEET = 0            # sheet index or name
CUI_COLUMN = "cui"         # header name (case-insensitive)
WORKERS = 8                # parallel threads (firms processed at the same time)
DELAY = 0                  # seconds to wait after each request (0 = none)
RETRIES = 2                # retries on network errors / 429 / 5xx
# ----------------------------------------

BASE = "https://mfinante.gov.ro/apps/infocodfiscal.html"
CAPTCHA = "https://mfinante.gov.ro/apps/kaptcha.jpg"
ROOT_FOLDER = "Date financiare firma"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:159.0) Gecko/20100101 Firefox/159.0",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Origin": "https://mfinante.gov.ro",
    "Referer": BASE,
}

PRINT_LOCK = threading.Lock()
CAPTCHA_LOCK = threading.Lock()   # only one thread at a time may ask for the captcha
DEBUG_LOCK = threading.Lock()
_debug_saved = False

SKIP_MODE = "folder"   # "file"   = check each year file individually (looks up every firm, skips existing files)
                     # "folder" = skip the whole firm if its folder already exists (no request at all)

class LookupError_(Exception):
    """Raised when a single firm cannot be processed (so the batch can continue)."""


def log(msg):
    with PRINT_LOCK:
        print(msg, flush=True)


def pause():
    if DELAY > 0:
        time.sleep(DELAY)


def new_session(cookie_str=None, workers=WORKERS):
    s = requests.Session()
    s.headers.update(HEADERS)
    adapter = HTTPAdapter(pool_connections=workers, pool_maxsize=workers)
    s.mount("https://", adapter)
    if cookie_str:
        for part in cookie_str.split(";"):
            if "=" in part:
                k, v = part.strip().split("=", 1)
                s.cookies.set(k, v, domain="mfinante.gov.ro", path="/")
    s.get(BASE, timeout=20)
    return s


def post_with_retry(s, data):
    for attempt in range(RETRIES + 1):
        try:
            r = s.post(BASE, data=data, timeout=30)
            if r.status_code in (429, 502, 503, 504):
                raise requests.HTTPError(f"HTTP {r.status_code}", response=r)
            r.raise_for_status()
            return r
        except requests.RequestException:
            if attempt == RETRIES:
                raise
            time.sleep(1 + attempt * 2)


def ask_captcha(s):
    # called only while holding CAPTCHA_LOCK
    r = s.get(CAPTCHA, timeout=20)
    r.raise_for_status()
    with open("captcha.jpg", "wb") as f:
        f.write(r.content)
    try:
        os.startfile("captcha.jpg")
    except AttributeError:
        log("Open captcha.jpg manually.")
    return input("Captcha text: ").strip()


def lookup(s, cui, captcha=None):
    data = {"pagina": "domenii", "cod": cui, "B1": "VIZUALIZARE"}
    if captcha:
        data["captcha"] = captcha
    return post_with_retry(s, data)


def find_year_form(html):
    soup = BeautifulSoup(html, "html.parser")
    sel = soup.find("select", {"name": "an"})
    if sel is None:
        return None, None
    return sel.find_parent("form"), sel


def captcha_required(html):
    soup = BeautifulSoup(html, "html.parser")
    if soup.find("img", src=re.compile("kaptcha", re.I)):
        return True
    inp = soup.find("input", {"name": "captcha"})
    return inp is not None and inp.get("type", "text").lower() != "hidden"


def save_debug_once(html):
    global _debug_saved
    with DEBUG_LOCK:
        if not _debug_saved:
            with open("debug_last_response.html", "w", encoding="utf-8") as f:
                f.write(html)
            _debug_saved = True


def get_year_options(s, cui):
    """Returns (base_data, options). options == [] means no reported years."""
    r = lookup(s, cui)
    form, sel = find_year_form(r.text)

    attempts = 0
    while not sel and captcha_required(r.text) and attempts < 3:
        with CAPTCHA_LOCK:
            # another thread may have solved the captcha while we were waiting
            r = lookup(s, cui)
            form, sel = find_year_form(r.text)
            if sel or not captcha_required(r.text):
                break
            attempts += 1
            log(f"CUI {cui}: captcha required.")
            r = lookup(s, cui, ask_captcha(s))
            form, sel = find_year_form(r.text)

    if sel:
        options = [(o["value"], o.get_text(strip=True) or o["value"])
                   for o in sel.find_all("option") if o.get("value")]
        base_data = {i["name"]: i.get("value", "") for i in form.find_all("input")
                     if i.get("name") and i.get("type") != "submit"}
        base_data["method.bilant"] = "VIZUALIZARE"
        return base_data, options

    if captcha_required(r.text):
        raise LookupError_("Captcha not accepted after 3 attempts.")

    save_debug_once(r.text)
    return None, []


def fetch_year(s, base_data, year_value):
    return post_with_retry(s, dict(base_data, an=year_value))


BUCKET_MODE = "first"   # "last" = last 2 digits, "first" = first 2 digits, "none" = no bucketing

def get_cui_folder_path(cui):
    script_dir = os.path.dirname(os.path.abspath(__file__))
    root = script_dir if os.path.basename(script_dir) == ROOT_FOLDER \
        else os.path.join(script_dir, ROOT_FOLDER)

    cui = str(cui)
    if BUCKET_MODE == "last":
        root = os.path.join(root, cui[-2:].zfill(2))
    elif BUCKET_MODE == "first":
        root = os.path.join(root, cui[:2].zfill(2))
    return os.path.join(root, cui)


def get_cui_folder(cui):
    folder = get_cui_folder_path(cui)
    os.makedirs(folder, exist_ok=True)
    return folder


def firm_already_done(cui):
    """Folder mode: the firm counts as done if its folder exists and is not empty."""
    folder = get_cui_folder_path(cui)
    return os.path.isdir(folder) and any(os.scandir(folder))

def save_html(path, text):
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)


def fetch_company(s, cui, year=None):
    """Returns saved files, or None if the firm has no reported years (skipped)."""
    if year is None and SKIP_MODE == "folder" and firm_already_done(cui):
        log(f"CUI {cui}: folder already exists, skipped.")
        return []          # counted as OK in the summary
    
    base_data, options = get_year_options(s, cui)
    if not options:
        log(f"CUI {cui}: no reported years, skipped (no folder created).")
        return None
    log(f"CUI {cui}: years available: {[label for _, label in options]}")

    if year:
        targets = [o for o in options if o[1] == str(year) or o[0].endswith(str(year))]
        if not targets:
            log(f"CUI {cui}: year {year} not available, skipped.")
            return None
    else:
        targets = options

    folder = None
    saved = []
    for value, label in targets:
        if folder is None:
            folder = "." if year else get_cui_folder(cui)
        path = os.path.join(folder, f"{cui}_{label}.html")
        if year is None and os.path.isfile(path) and os.path.getsize(path) > 0:
            log(f"  [{cui}] skip {label} (already exists)")
            continue
        resp = fetch_year(s, base_data, value)
        save_html(path, resp.text)
        log(f"  [{cui}] saved {label} ({resp.status_code}, {len(resp.text)} chars)")
        saved.append(path)
        pause()
    return saved


def clean_cui(value):
    if value is None:
        return None
    t = str(value).strip()
    if t.lower() in ("", "nan", "none"):
        return None
    t = re.sub(r"\.0$", "", t)
    t = re.sub(r"^(RO)", "", t, flags=re.I)
    t = re.sub(r"\D", "", t)
    return t or None


def read_cuis_from_excel(path, sheet=0, column="cui"):
    import pandas as pd
    if not os.path.isfile(path):
        sys.exit(f"Excel file not found: {path}")
    df = pd.read_excel(path, sheet_name=sheet, dtype=str)
    cols = {str(c).strip().lower(): c for c in df.columns}
    if column.lower() not in cols:
        sys.exit(f"Column '{column}' not found. Columns in file: {list(df.columns)}")
    seen, cuis = set(), []
    for v in df[cols[column.lower()]]:
        c = clean_cui(v)
        if c and c not in seen:
            seen.add(c)
            cuis.append(c)
    return cuis


def run_batch(s, cuis, year=None, workers=WORKERS):
    failed, no_years = [], []
    done = 0
    total = len(cuis)

    def task(cui):
        return cui, fetch_company(s, cui, year)

    ex = ThreadPoolExecutor(max_workers=workers)
    futures = {ex.submit(task, c): c for c in cuis}
    try:
        for fut in as_completed(futures):
            cui = futures[fut]
            done += 1
            try:
                _, result = fut.result()
                if result is None:
                    no_years.append(cui)
            except LookupError_ as e:
                log(f"CUI {cui}: FAILED: {e}")
                failed.append(cui)
            except requests.RequestException as e:
                log(f"CUI {cui}: NETWORK ERROR: {e}")
                failed.append(cui)
            except Exception as e:
                log(f"CUI {cui}: UNEXPECTED ERROR: {e!r}")
                failed.append(cui)
            log(f"--- progress {done}/{total}")
    except KeyboardInterrupt:
        log("Interrupted, cancelling pending tasks...")
        ex.shutdown(wait=False, cancel_futures=True)
        raise
    ex.shutdown(wait=True)

    ok = total - len(failed) - len(no_years)
    log(f"\nDone. {ok} ok, {len(no_years)} without reported years, {len(failed)} failed.")
    if no_years:
        log("No reported years: " + ", ".join(no_years))
    if failed:
        log("Failed CUIs: " + ", ".join(failed))


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("cui", nargs="*", help="one or more CUI codes")
    ap.add_argument("-readexcel", "--readexcel", action="store_true",
                    help="read all CUIs from the Excel file set in EXCEL_FILE")
    ap.add_argument("--excel", help="override the EXCEL_FILE path")
    ap.add_argument("--year", help="only this year (default: all available years)")
    ap.add_argument("--cookie", help="optional raw cookie string to reuse a session")
    ap.add_argument("--workers", type=int, default=WORKERS, help="parallel threads")
    a = ap.parse_args()

    if a.readexcel:
        cuis = read_cuis_from_excel(a.excel or EXCEL_FILE, EXCEL_SHEET, CUI_COLUMN)
        print(f"{len(cuis)} unique CUIs read from Excel.")
    elif a.cui:
        cuis = [clean_cui(c) or c for c in a.cui]
    else:
        ap.error("give at least one CUI or use -readexcel")

    s = new_session(a.cookie, a.workers)
    run_batch(s, cuis, a.year, a.workers)