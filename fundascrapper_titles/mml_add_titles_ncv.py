from playwright.sync_api import sync_playwright
import csv
import re
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# =========================
# CONFIG
# =========================

CSV_IN = "mml_tvet_NCV1-5_min.csv"
XLSX_IN = "mml_tvet_NCV1-5_min.xlsx"

CSV_OUT = "mml_tvet_NCV1-5_with_titles.csv"
XLSX_OUT = "mml_tvet_NCV1-5_with_titles.xlsx"

HEADLESS = False
DEBUG_FAIL_DUMPS = 5
TIMEOUT_MS = 60000

BAD_TITLES = {
    "maskew miller learning",
    "maskew miller",
    "shop",
    "home",
}

BLOCK_RESOURCE_TYPES = {"media", "font"}


# =========================
# HELPERS
# =========================

def clean_text(s: str):
    return re.sub(r"\s+", " ", (s or "")).strip()


def read_csv_rows(path):
    rows = []
    with open(path, "r", encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        for r in reader:
            rows.append(r)
    return rows


def write_csv_rows(path, fieldnames, rows):
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)


def ensure_excel_title_column_and_fill(xlsx_in, xlsx_out, url_to_title):

    wb = load_workbook(xlsx_in)
    ws = wb.active

    headers = {}

    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val:
            headers[str(val).strip().lower()] = col

    if "url" not in headers:
        raise RuntimeError("Excel file missing 'url' column")

    if "title" not in headers:
        new_col = ws.max_column + 1
        ws.cell(row=1, column=new_col).value = "title"
        headers["title"] = new_col

    url_col = headers["url"]
    title_col = headers["title"]

    filled = 0

    for row in range(2, ws.max_row + 1):
        u = ws.cell(row=row, column=url_col).value
        if not u:
            continue

        u = str(u).strip()

        title = url_to_title.get(u, "")

        if title:
            ws.cell(row=row, column=title_col).value = title
            filled += 1

    max_len = 10

    for row in range(1, ws.max_row + 1):
        v = ws.cell(row=row, column=title_col).value
        if v:
            max_len = max(max_len, len(str(v)))

    ws.column_dimensions[get_column_letter(title_col)].width = min(max_len + 2, 80)

    wb.save(xlsx_out)

    print(f"[XLSX] Saved: {xlsx_out} (filled {filled} titles)")


def accept_cookies_if_present(page):

    for txt in [
        "Allow all cookies",
        "Accept all cookies",
        "Accept cookies",
        "I agree",
        "Agree",
    ]:

        try:
            page.get_by_text(txt, exact=False).click(timeout=1500)
            return True
        except:
            pass

    return False


def looks_like_block_page(text):

    t = (text or "").lower()

    needles = [
        "checking your browser",
        "access denied",
        "service unavailable",
        "unusual traffic",
        "verify you are human",
        "captcha",
        "cloudflare",
        "akamai",
        "incapsula",
        "attention required",
    ]

    return any(n in t for n in needles)


# =========================
# TITLE EXTRACTION
# =========================

def extract_title_from_dom(page):

    js = """
    () => {

        const norm = s => (s || "").replace(/\\s+/g," ").trim();

        const og = document.querySelector('meta[property="og:title"]')?.content;
        if (og) return og;

        const h1 = document.querySelector("h1");
        if (h1) return norm(h1.innerText);

        let t = document.title || "";

        t = t.replace(/\\s*[|\\-]\\s*Maskew Miller Learning/i,"").trim();

        return t;
    }
    """

    try:
        title = page.evaluate(js)
        return clean_text(title)
    except:
        return ""


def extract_title_from_json_payloads(payloads):

    patterns = [
        r'"title"\s*:\s*"([^"]+)"',
        r'"name"\s*:\s*"([^"]+)"',
        r'"productName"\s*:\s*"([^"]+)"',
        r'"displayName"\s*:\s*"([^"]+)"',
        r'"publicationTitle"\s*:\s*"([^"]+)"',
    ]

    candidates = []

    for text in payloads:

        if not text:
            continue

        for p in patterns:

            for m in re.finditer(p, text):

                cand = clean_text(m.group(1))

                if len(cand) < 8:
                    continue

                if cand.lower() in BAD_TITLES:
                    continue

                candidates.append(cand)

    if candidates:
        candidates.sort(key=len, reverse=True)
        return candidates[0]

    return ""


def dump_failure(page, idx):

    png = f"debug_fail_{idx}.png"
    html = f"debug_fail_{idx}.html"

    try:
        page.screenshot(path=png, full_page=True)
    except:
        pass

    try:
        Path(html).write_text(page.content(), encoding="utf-8")
    except:
        pass


# =========================
# MAIN
# =========================

def main():

    if not Path(CSV_IN).exists():
        raise FileNotFoundError(CSV_IN)

    if not Path(XLSX_IN).exists():
        raise FileNotFoundError(XLSX_IN)

    rows = read_csv_rows(CSV_IN)

    fieldnames = list(rows[0].keys())

    if "title" not in fieldnames:
        fieldnames.append("title")

    urls = list(dict.fromkeys(r["url"] for r in rows if r.get("url")))

    print(f"[INFO] Loaded {len(rows)} rows ({len(urls)} unique URLs)")

    url_to_title = {}
    fail_dumps_done = 0

    with sync_playwright() as p:

        browser = p.chromium.launch(headless=HEADLESS)

        context = browser.new_context(
            viewport={"width": 1365, "height": 900},
            locale="en-ZA",
        )

        def route_block(route):

            if route.request.resource_type in BLOCK_RESOURCE_TYPES:
                route.abort()
            else:
                route.continue_()

        context.route("**/*", route_block)

        page = context.new_page()

        captured_payloads = []

        def on_response(resp):

            try:

                ct = (resp.headers.get("content-type") or "").lower()

                if "application/json" in ct:
                    captured_payloads.append(resp.text())

            except:
                pass

        page.on("response", on_response)

        for i, url in enumerate(urls, 1):

            print(f"\n[{i}/{len(urls)}] {url}")

            try:

                captured_payloads.clear()

                resp = page.goto(url, wait_until="domcontentloaded", timeout=TIMEOUT_MS)

                status = resp.status if resp else None

                accept_cookies_if_present(page)

                try:
                    page.wait_for_load_state("networkidle", timeout=20000)
                except:
                    pass

                page.wait_for_timeout(2500)

                body_text = ""

                try:
                    body_text = page.locator("body").inner_text(timeout=5000)
                except:
                    pass

                print(f"  status={status}")

                if looks_like_block_page(body_text):

                    if fail_dumps_done < DEBUG_FAIL_DUMPS:
                        dump_failure(page, i)
                        fail_dumps_done += 1

                    url_to_title[url] = ""
                    continue

                title = extract_title_from_dom(page)

                if not title or title.lower() in BAD_TITLES:
                    title = extract_title_from_json_payloads(captured_payloads)

                print("  ->", title)

                url_to_title[url] = title

            except Exception as e:

                print("  navigation failed:", e)

                url_to_title[url] = ""

        context.close()
        browser.close()

    filled = 0

    for r in rows:

        u = r.get("url", "").strip()

        title = url_to_title.get(u, "")

        r["title"] = title

        if title:
            filled += 1

    write_csv_rows(CSV_OUT, fieldnames, rows)

    print(f"\n[CSV] Saved {CSV_OUT} ({filled} titles)")

    ensure_excel_title_column_and_fill(XLSX_IN, XLSX_OUT, url_to_title)


if __name__ == "__main__":
    main()