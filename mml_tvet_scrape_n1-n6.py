from playwright.sync_api import sync_playwright
import csv
import re
import time
from urllib.parse import urlparse, parse_qs, urlencode, urlunparse

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment


BASE_URL = "https://www.mml.co.za/shop"

# ✅ Only N1–N6 (correct codes)
N_GRADE_CODES = {
    "N1": "ReportN1",
    "N2": "ReportN2",
    "N3": "ReportN3",
    "N4": "ReportN4",
    "N5": "ReportN5",
    "N6": "ReportN6",
}

NO_PRODUCTS_RE = re.compile(r"did not match any products|no products", re.IGNORECASE)

# ✅ Only the columns you want
HEADERS = ["grade_label", "grade_code", "isbn", "url"]

CSV_FILE  = "mml_tvet_N1-N6_min.csv"
XLSX_FILE = "mml_tvet_N1-N6_min.xlsx"


# ── Save helpers ─────────────────────────────────────────────────────────────

def init_csv(filename: str):
    with open(filename, "w", newline="", encoding="utf-8") as f:
        csv.DictWriter(f, fieldnames=HEADERS).writeheader()
    print(f"  [CSV]  Created {filename}")

def append_csv(rows, filename: str):
    if not rows:
        return
    with open(filename, "a", newline="", encoding="utf-8") as f:
        csv.DictWriter(f, fieldnames=HEADERS).writerows(rows)
    print(f"  [CSV]  +{len(rows)} rows saved")

def init_xlsx(filename: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "N1-N6 eTextbooks"

    hdr_font  = Font(name="Arial", bold=True, color="FFFFFF")
    hdr_fill  = PatternFill("solid", start_color="1F4E79")
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[1].height = 20
    for col, h in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = hdr_align
        ws.column_dimensions[get_column_letter(col)].width = 26

    ws.freeze_panes = "A2"
    wb.save(filename)
    print(f"  [XLSX] Created {filename}")

def append_xlsx(rows, filename: str):
    if not rows:
        return
    wb = load_workbook(filename)
    ws = wb.active

    alt_fill   = PatternFill("solid", start_color="EAF4FB")
    body_font  = Font(name="Arial", size=10)
    body_align = Alignment(vertical="center", wrap_text=True)

    for row_data in rows:
        row_num = ws.max_row + 1
        for col, h in enumerate(HEADERS, start=1):
            cell = ws.cell(row=row_num, column=col, value=row_data.get(h, ""))
            cell.font = body_font
            cell.alignment = body_align
            if row_num % 2 == 0:
                cell.fill = alt_fill

    # autosize a bit
    for col_idx, col_vals in enumerate(ws.iter_cols(values_only=True), start=1):
        max_len = max((len(str(v)) for v in col_vals if v is not None), default=10)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 70)

    wb.save(filename)
    print(f"  [XLSX] +{len(rows)} rows saved")


# ── URL helpers ──────────────────────────────────────────────────────────────

def set_query_param(url: str, key: str, value: str) -> str:
    u = urlparse(url)
    q = parse_qs(u.query)
    q[key] = [str(value)]
    new_query = urlencode(q, doseq=True)
    return urlunparse((u.scheme, u.netloc, u.path, u.params, new_query, u.fragment))

def build_url(grade_code: str, page: int, limit: int = 200) -> str:
    url = BASE_URL
    url = set_query_param(url, "grades", grade_code)
    url = set_query_param(url, "page", str(page))
    url = set_query_param(url, "limit", str(limit))
    return url

def canonical_product_url(u: str) -> str:
    """
    Canonical product URL: https://www.mml.co.za/product?product=<digits>
    """
    if not u:
        return ""
    u = u.strip()

    if u.startswith("/"):
        u = "https://www.mml.co.za" + u

    try:
        pu = urlparse(u)
        if pu.netloc and pu.netloc.lower() != "www.mml.co.za":
            return ""
        if pu.path != "/product":
            return ""
        q = parse_qs(pu.query)
        product = (q.get("product") or [""])[0]
        if not product.isdigit():
            return ""
        return f"https://www.mml.co.za/product?product={product}"
    except Exception:
        return ""


# ── Page helpers ─────────────────────────────────────────────────────────────

def page_has_no_products(page) -> bool:
    try:
        body_text = page.locator("body").inner_text(timeout=5000) or ""
    except Exception:
        body_text = ""
    return bool(NO_PRODUCTS_RE.search(body_text))

def accept_cookies_if_present(page):
    candidates = [
        ("role", ("button", re.compile(r"allow all cookies", re.I))),
        ("text", "Allow all cookies"),
        ("text", "Accept all cookies"),
        ("text", "Accept cookies"),
    ]
    for kind, val in candidates:
        try:
            if kind == "role":
                role, name_re = val
                page.get_by_role(role, name=name_re).click(timeout=2500)
                return
            if kind == "text":
                page.get_by_text(val, exact=False).click(timeout=2500)
                return
        except Exception:
            pass


# ── Listing extraction JS (pull product URLs from the list page) ─────────────

JS = r"""
() => {
  const out = [];
  const seen = new Set();

  const buttons = Array.from(document.querySelectorAll('button'))
    .filter(b => /add to cart/i.test((b.textContent || '').trim()));

  const normalize = (s) => (s || '').replace(/\s+/g,' ').trim();

  const pushFromContainer = (el) => {
    const a   = el.querySelector('a[href]');
    const img = el.querySelector('img');
    if (!a || !img) return false;
    const url = a.href;
    if (seen.has(url)) return true;
    seen.add(url);
    const h     = el.querySelector('h2,h3');
    const title = normalize((h && h.textContent) || a.textContent || a.getAttribute('aria-label') || '');
    out.push({ title, url });
    return true;
  };

  for (const b of buttons) {
    let el = b;
    while (el && el !== document.body) {
      if (pushFromContainer(el)) break;
      el = el.parentElement;
    }
  }

  if (out.length === 0) {
    const links = Array.from(document.querySelectorAll('a[href]'))
      .filter(a => a.querySelector('img'));
    for (const a of links) {
      const url = a.href;
      if (seen.has(url)) continue;
      seen.add(url);
      out.push({ title: normalize(a.textContent), url });
    }
  }

  return out;
}
"""

def extract_items(page):
    return page.evaluate(JS)


# ── Scrape a single grade (minimal output) ───────────────────────────────────

def scrape_grade(page, grade_label: str, grade_code: str, limit: int = 200, max_pages: int = 200):
    rows = []
    seen_urls = set()
    empty_streak = 0

    for page_num in range(1, max_pages + 1):
        url = build_url(grade_code, page_num, limit=limit)

        loaded = False
        for attempt in range(3):
            try:
                page.goto(url, wait_until="networkidle", timeout=120000)
                loaded = True
                break
            except Exception as e:
                if attempt == 2:
                    print(f"WARNING: Timeout on {grade_code} page={page_num}. Skipping. Error: {e}")
                time.sleep(2)

        if not loaded:
            continue

        if page_has_no_products(page):
            break

        items = extract_items(page)

        if not items:
            empty_streak += 1
            if empty_streak >= 2:
                break
            continue

        empty_streak = 0
        new_found = 0

        for it in items:
            raw = (it.get("url") or "").strip()
            u = canonical_product_url(raw)
            if not u or u in seen_urls:
                continue

            seen_urls.add(u)
            new_found += 1

            isbn = ""
            try:
                isbn = parse_qs(urlparse(u).query).get("product", [""])[0]
            except Exception:
                pass

            rows.append({
                "grade_label": grade_label,
                "grade_code": grade_code,
                "isbn": isbn,
                "url": u,
            })

        if new_found == 0:
            empty_streak += 1
            if empty_streak >= 2:
                break

    return rows


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    init_csv(CSV_FILE)
    init_xlsx(XLSX_FILE)

    all_seen_urls = set()
    total_saved = 0

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)  # set False if you want to watch
        context = browser.new_context()
        page = context.new_page()

        page.goto(BASE_URL, wait_until="domcontentloaded", timeout=120000)
        accept_cookies_if_present(page)

        # ✅ N1–N6 only (NO NCV)
        for label, code in N_GRADE_CODES.items():
            print(f"\nScraping {label} (grades={code}) ...")
            rows = scrape_grade(page, label, code, limit=200)
            print(f"  -> {len(rows)} rows (raw)")

            new_rows = [r for r in rows if r["url"] not in all_seen_urls]
            for r in new_rows:
                all_seen_urls.add(r["url"])

            if new_rows:
                append_csv(new_rows, CSV_FILE)
                append_xlsx(new_rows, XLSX_FILE)
                total_saved += len(new_rows)
                print(f"  💾 Running total: {total_saved}")
            else:
                print("  -> No new unique rows on this grade.")

        context.close()
        browser.close()

    print(f"\nDONE ✅ Saved {total_saved} unique rows")
    print(f" - {CSV_FILE}")
    print(f" - {XLSX_FILE}")


if __name__ == "__main__":
    main()