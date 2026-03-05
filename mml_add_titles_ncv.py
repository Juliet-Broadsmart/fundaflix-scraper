from playwright.sync_api import sync_playwright
import csv
import re
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# =========================
# CONFIG (NCV 1–5)
# =========================
CSV_IN   = "mml_tvet_NCV1-5_min.csv"
XLSX_IN  = "mml_tvet_NCV1-5_min.xlsx"

CSV_OUT  = "mml_tvet_NCV1-5_with_titles.csv"
XLSX_OUT = "mml_tvet_NCV1-5_with_titles.xlsx"

HEADLESS = False          # set False for debugging
DEBUG_FAIL_DUMPS = 5      # dump screenshot/html for first N failures
TIMEOUT_MS = 60000
WAIT_AFTER_GOTO_MS = 800  # kept, but we also add better waits

BAD_TITLES = {
    "maskew miller learning",
    "maskew miller",
    "shop",
    "home",
}

# do NOT block images while extracting titles (sometimes useful for DOM / layout)
BLOCK_RESOURCE_TYPES = {"media", "font"}


# =========================
# HELPERS
# =========================
def clean_text(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "")).strip()


def read_csv_rows(path: str):
    rows = []
    with open(path, "r", encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        for r in reader:
            rows.append(r)
    return rows


def write_csv_rows(path: str, fieldnames, rows):
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)


def ensure_excel_title_column_and_fill(xlsx_in: str, xlsx_out: str, url_to_title: dict):
    wb = load_workbook(xlsx_in)
    ws = wb.active

    # header map
    headers = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val:
            headers[str(val).strip().lower()] = col

    if "url" not in headers:
        raise RuntimeError("Excel file has no 'url' column in row 1.")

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
        t = url_to_title.get(u, "")
        if t:
            ws.cell(row=row, column=title_col).value = t
            filled += 1

    # autosize title column
    max_len = 10
    for row in range(1, ws.max_row + 1):
        v = ws.cell(row=row, column=title_col).value
        if v:
            max_len = max(max_len, len(str(v)))
    ws.column_dimensions[get_column_letter(title_col)].width = min(max_len + 2, 80)

    wb.save(xlsx_out)
    print(f"[XLSX] Saved: {xlsx_out} (filled {filled} titles)")


def accept_cookies_if_present(page):
    for txt in ["Allow all cookies", "Accept all cookies", "Accept cookies", "I agree", "Agree"]:
        try:
            page.get_by_text(txt, exact=False).click(timeout=1500)
            return True
        except Exception:
            pass
    return False


def looks_like_block_page(text: str) -> bool:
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


def extract_title_from_dom(page, debug=False) -> str:
    js = r"""
    () => {
      const norm = (s) => (s || "").replace(/\s+/g, " ").trim();
      const lower = (s) => norm(s).toLowerCase();
      const bad = new Set(["maskew miller learning","maskew miller","shop","home"]);
      const ok = (t) => t && t.length > 8 && !bad.has(lower(t));

      const og = document.querySelector('meta[property="og:title"]')?.getAttribute("content");
      if (ok(norm(og))) return { title: norm(og), source: "og:title" };

      const h1 = document.querySelector("h1");
      if (ok(norm(h1?.innerText))) return { title: norm(h1.innerText), source: "h1" };

      // JSON-LD
      for (const s of Array.from(document.querySelectorAll('script[type="application/ld+json"]'))) {
        try {
          const data = JSON.parse(s.textContent || "");
          const arr = Array.isArray(data) ? data : [data];
          for (const obj of arr) {
            if (obj && typeof obj === "object" && ok(obj.name)) {
              return { title: norm(obj.name), source: "jsonld" };
            }
          }
        } catch (e) {}
      }

      let t = norm(document.title || "");
      t = t.replace(/\s*[\|\-]\s*Maskew\s*Miller\s*Learning\s*$/i, "").trim();
      if (ok(t)) return { title: t, source: "document.title" };

      return { title: "", source: "none" };
    }
    """
    out = page.evaluate(js)
    title = clean_text(out.get("title", ""))
    if debug:
        print("  [debug] title source:", out.get("source"))
        print("  [debug] title value :", title)
    return title


def dump_failure(page, idx: int):
    png = f"debug_fail_{idx:03d}.png"
    html = f"debug_fail_{idx:03d}.html"

    try:
        page.screenshot(path=png, full_page=True)
        print(f"  [debug] saved screenshot -> {png}")
    except Exception as e:
        print("  [debug] screenshot failed:", e)

    try:
        content = page.content()
        Path(html).write_text(content, encoding="utf-8")
        print(f"  [debug] saved html -> {html}")
    except Exception as e:
        print("  [debug] html dump failed:", e)


def extract_title_from_json_payloads(payloads) -> str:
    """
    Flutter pages often load the real product title via XHR/fetch JSON.
    This tries to pull a plausible title from captured JSON/text responses.
    """
    bad = {x.lower() for x in BAD_TITLES}

    key_patterns = [
        r'"title"\s*:\s*"([^"]+)"',
        r'"name"\s*:\s*"([^"]+)"',
        r'"productName"\s*:\s*"([^"]+)"',
        r'"displayName"\s*:\s*"([^"]+)"',
        r'"publicationTitle"\s*:\s*"([^"]+)"',
        r'"bookTitle"\s*:\s*"([^"]+)"',
    ]

    candidates = []
    for text in payloads:
        if not text:
            continue

        low = text.lower()
        if "product" not in low and "isbn" not in low and "title" not in low and "name" not in low:
            continue

        for pat in key_patterns:
            for m in re.finditer(pat, text):
                cand = clean_text(m.group(1))
                if not cand:
                    continue
                cl = cand.lower()
                if cl in bad:
                    continue
                if len(cand) < 8:
                    continue
                candidates.append(cand)

    if candidates:
        candidates.sort(key=len, reverse=True)
        return candidates[0]

    return ""


# =========================
# MAIN
# =========================
def main():
    if not Path(CSV_IN).exists():
        raise FileNotFoundError(f"CSV not found: {CSV_IN}")
    if not Path(XLSX_IN).exists():
        raise FileNotFoundError(f"XLSX not found: {XLSX_IN}")

    rows = read_csv_rows(CSV_IN)
    if not rows:
        print("[CSV] No rows found in input CSV.")
        return

    fieldnames = list(rows[0].keys())
    if "title" not in fieldnames:
        fieldnames.append("title")

    urls = []
    for r in rows:
        u = (r.get("url") or "").strip()
        if u:
            urls.append(u)
    urls = list(dict.fromkeys(urls))

    print(f"[INFO] Loaded {len(rows)} CSV rows, {len(urls)} unique URLs")

    url_to_title = {}
    fail_dumps_done = 0

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        context = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/122.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1365, "height": 900},
            locale="en-ZA",
        )

        # block only heavy stuff
        def route_block(route):
            rt = route.request.resource_type
            if rt in BLOCK_RESOURCE_TYPES:
                return route.abort()
            return route.continue_()

        context.route("**/*", route_block)

        page = context.new_page()

        # ---- capture JSON/text responses while each product page loads ----
        captured_payloads = []  # reused per URL

        def on_response(resp):
            try:
                ct = (resp.headers.get("content-type") or "").lower()

                # capture JSON responses
                if "application/json" in ct:
                    # IMPORTANT: keep this mirroring the working N1-N6 script
                    captured_payloads.append(resp.text())
                    return

                # OPTIONAL: capture small-ish text/html responses that mention product/isbn
                if ("text" in ct or "html" in ct) and resp.ok:
                    txt = resp.text()
                    low = txt.lower()
                    if ("product" in low or "isbn" in low or '"title"' in low) and len(txt) < 300000:
                        captured_payloads.append(txt)
            except Exception:
                pass

        page.on("response", on_response)

        for idx, url in enumerate(urls, start=1):
            print(f"\n[{idx}/{len(urls)}] {url}")

            try:
                captured_payloads.clear()

                resp = page.goto(url, wait_until="domcontentloaded", timeout=TIMEOUT_MS)
                status = resp.status if resp else None

                # small delay + cookie click
                page.wait_for_timeout(WAIT_AFTER_GOTO_MS)
                accept_cookies_if_present(page)

                # let Flutter boot + fetch product data
                try:
                    page.wait_for_load_state("networkidle", timeout=20000)
                except Exception:
                    pass
                page.wait_for_timeout(2500)

                final_url = page.url
                title_txt = page.title()

                body_text = ""
                try:
                    body_text = page.locator("body").inner_text(timeout=5000)
                except Exception:
                    pass
                body_preview = clean_text(body_text)[:250]

                print(f"  [info] status={status} final_url={final_url}")
                print(f"  [info] page.title={title_txt!r}")
                print(f"  [info] body_preview={body_preview!r}")
                print(f"  [info] captured_payloads={len(captured_payloads)}")

                if looks_like_block_page(body_text) or looks_like_block_page(title_txt):
                    print("  [warn] Looks like a BLOCK / BOT / CHALLENGE page.")
                    if fail_dumps_done < DEBUG_FAIL_DUMPS:
                        dump_failure(page, idx)
                        fail_dumps_done += 1
                    url_to_title[url] = ""
                    continue

                extracted = extract_title_from_dom(page, debug=(idx <= 3))

                # DOM fallback: headings
                if not extracted or extracted.lower() in BAD_TITLES:
                    try:
                        h = clean_text(page.locator("h1, h2").first.inner_text(timeout=5000))
                        if h and h.lower() not in BAD_TITLES and len(h) > 8:
                            extracted = h
                    except Exception:
                        pass

                # JSON/XHR fallback: usually where Flutter holds real product title
                if not extracted or extracted.lower() in BAD_TITLES:
                    extracted = extract_title_from_json_payloads(captured_payloads)

                if not extracted or extracted.lower() in BAD_TITLES:
                    print("  [warn] Still no good title (dumping page for inspection).")
                    if fail_dumps_done < DEBUG_FAIL_DUMPS:
                        dump_failure(page, idx)
                        fail_dumps_done += 1
                    extracted = ""

                print("  ->", extracted if extracted else "(blank)")
                url_to_title[url] = extracted

            except Exception as e:
                print("  [warn] navigation failed:", e)
                if fail_dumps_done < DEBUG_FAIL_DUMPS:
                    dump_failure(page, idx)
                    fail_dumps_done += 1
                url_to_title[url] = ""
                continue

        context.close()
        browser.close()

    # fill CSV
    filled = 0
    for r in rows:
        u = (r.get("url") or "").strip()
        t = url_to_title.get(u, "")
        r["title"] = t
        if t:
            filled += 1

    write_csv_rows(CSV_OUT, fieldnames, rows)
    print(f"\n[CSV]  Saved: {CSV_OUT} (filled {filled} titles)")

    ensure_excel_title_column_and_fill(XLSX_IN, XLSX_OUT, url_to_title)


if __name__ == "__main__":
    main()