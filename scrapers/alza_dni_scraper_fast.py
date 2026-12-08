# alza_dni_scraper_fast.py
# Rychla verzia: stranky sa tahaju paralelne cez fetch() vnutri prehliadaca
# a parsuju sa priamo v DOM-e, takze sa nerenderuje ani neprenasa cely HTML.
import argparse, glob, math, os, re, subprocess, time, urllib.parse
from datetime import datetime
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from site_export import export_shop

HYPERLINK_LIMIT = 65000   # Excel: max 65 530 hyperlinkov na harok

BASE = "https://www.alza.sk/alza-dni/"
START_URL = BASE + "e39.htm"
PAGE_URL = BASE + "e39-p{}.htm"
MAX_PAGES = 3000          # poistka proti nekonecnemu prechadzaniu (24 produktov/strana)
CONCURRENCY = 10          # kolko strán sa tahá naraz
BATCH_PAGES = 100         # kolko strán na jedno kolo (kvoli priebeznemu vypisu)
BLOCK_RESOURCES = {"image", "media", "font", "stylesheet"}
# profil prehliadaca s prihlasenim na Alza (ISIC/ITIC ceny) - NIKDY necommitovat
PROFILE_DIR = os.environ.get("ALZA_PROFILE", os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "alza_profil"))
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36"

# Stiahne stranku a rovno z nej vytiahne len potrebne polia.
# Vracia pole {page, status, rows|error} pre kazdu URL.
JS_SCRAPE = r"""
async ({urls, conc}) => {
    function textOf(el){ return el ? (el.textContent || '').trim() : ''; }

    function prevAnchor(doc, node){
        const w = doc.createTreeWalker(doc.body, NodeFilter.SHOW_ELEMENT);
        let last = null;
        while (w.nextNode()) {
            const n = w.currentNode;
            if (n === node || n.contains(node)) break;
            if (n.tagName === 'A' && n.hasAttribute('href')) last = n;
        }
        return last;
    }

    function nextPriceText(doc, node){
        const w = doc.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT);
        let seen = false;
        const re = /\d+[,.]\d+\s*€/;
        while (w.nextNode()) {
            const t = w.currentNode;
            if (!seen) { if (node.contains(t)) seen = true; continue; }
            if (re.test(t.nodeValue)) return t.nodeValue.trim();
        }
        return '';
    }

    function parse(html){
        const doc = new DOMParser().parseFromString(html, 'text/html');
        const out = [];
        for (const span of doc.querySelectorAll('span.coupon-block__label--code')) {
            const code = textOf(span).toUpperCase();

            // kontajner produktu - rovnaka postupnost ako v povodnom skripte
            const box = span.closest('[class*="browsingitem"]')
                     || span.closest('[data-id]')
                     || span.closest('div.box')
                     || span.parentElement;

            let a = null;
            if (box) {
                a = box.querySelector('a.name.browsinglink.js-box-link')
                 || box.querySelector('a.name')
                 || box.querySelector('a.browsinglink.js-box-link')
                 || box.querySelector('a[href]');
            }
            if (!a) a = prevAnchor(doc, span);

            const href = a && a.hasAttribute('href') ? a.getAttribute('href') : null;
            const title = a ? ((a.getAttribute('title') || '').trim() || textOf(a)) : '';

            let price = '';
            if (box) {
                const p = box.querySelector('.coupon-block__price')
                       || box.querySelector('.price-box__primary-price__value')
                       || box.querySelector('.price-box__primary-price');
                if (p) price = textOf(p);
            }
            if (!price) price = nextPriceText(doc, span);

            let desc = '';
            const scope = box || doc;
            let d = scope.querySelector('div.Description') || scope.querySelector('div[class*="Description"]');
            if (!d && box) {
                const top = box.querySelector('div.top');
                if (top) d = top.querySelector('div.Description');
            }
            if (d) desc = (d.textContent || '').replace(/\s+/g, ' ').trim();

            // obrazok, cena bez kodu, dostupnost, stitok (overene na HTML Alza dni)
            let img = '', orig = '', avail = '', label = '';
            if (box) {
                const im = box.querySelector('img.js-box-image') || box.querySelector('a.pc img');
                if (im) img = im.getAttribute('src') || '';
                orig = textOf(box.querySelector('.js-price-box__primary-price__value'));
                avail = textOf(box.querySelector('.avlVal'));
                label = textOf(box.querySelector('.box-recommendation__label'));
            }

            // ISIC/ITIC (overene na vypise Alza dni, prihlaseny ISIC ucet): price box 'ads-pb--isic',
            // hlavicka "ISIC Zľava -4 %" (bez % ak je zlava pod 1 %), hlavna cena = ISIC cena.
            let isic = '', compare = '';
            if (box) {
                const ib = box.querySelector('.ads-pb--isic, [class*="isic" i]');
                if (ib) {
                    const h = ib.querySelector('[data-slot="pb-title"], .ads-pb__header');
                    isic = (textOf(h) || 'ISIC').replace(/\s+/g, ' ');
                }
                // len preskrtnuta cena (nie "Ušetríte X €"); pri ISIC karte = cena bez ISIC
                compare = textOf(box.querySelector('.js-compare-price, .ads-pb__original-price--strike'));
            }

            out.push({code, href, title, price, desc, img, orig, avail, label, isic, compare});
        }
        return out;
    }

    const results = [];
    let i = 0;
    async function worker(){
        while (i < urls.length) {
            const idx = i++;
            const {page, url} = urls[idx];
            try {
                const r = await fetch(url, {credentials: 'include'});
                if (r.status !== 200) { results.push({page, status: r.status, rows: []}); continue; }
                const html = await r.text();
                results.push({page, status: 200, rows: parse(html)});
            } catch (e) {
                results.push({page, status: 0, error: String(e).slice(0, 120), rows: []});
            }
        }
    }
    await Promise.all(Array.from({length: conc}, worker));
    return results;
}
"""


def total_pages(page):
    """Pocet stran odvodeny z poctu poloziek na uvodnej stranke (24 na stranu)."""
    raw = page.evaluate("""() => {
        const el = document.querySelector('.numberitem, #lblNumberItem, .numberItem');
        return el ? el.textContent : null;
    }""")
    if raw:
        digits = re.sub(r"\D", "", raw)
        if digits:
            return min(math.ceil(int(digits) / 24), MAX_PAGES)
    return None


def to_row(page_no, item):
    page_url = START_URL if page_no == 1 else PAGE_URL.format(page_no)
    href = item.get("href")
    if href:
        full_url = urllib.parse.urljoin(page_url, href)
        if not full_url.startswith("http"):
            full_url = urllib.parse.urljoin("https://www.alza.sk", href)
    else:
        full_url = page_url

    code = item.get("code", "")
    m = re.search(r"ALZADNI(\d{1,2})", code)
    desc = item.get("desc", "")
    category = ""
    if desc:
        parts = re.split(r"\s*[-–—]\s*", desc, maxsplit=1)
        category = parts[0].strip() if parts else ""

    return {
        "product_title": item.get("title", ""),
        "product_url": full_url,
        "page_url": page_url,
        "code": code,
        "discount_pct": int(m.group(1)) if m else 0,
        "price": item.get("price", ""),
        "description": desc,
        "category": category,
        "img": item.get("img", ""),
        "orig_price": item.get("orig", ""),
        "avail": item.get("avail", ""),
        "label": item.get("label", ""),
        "isic": item.get("isic", ""),
        "compare_price": item.get("compare", ""),
    }


def scrape_batch(page, page_numbers, conc):
    urls = [{"page": n, "url": START_URL if n == 1 else PAGE_URL.format(n)} for n in page_numbers]
    return page.evaluate(JS_SCRAPE, {"urls": urls, "conc": conc})


def write_xlsx(fname, columns, rows):
    """columns: [(hlavicka, funkcia(row)->hodnota, typ, sirka)]
    typ: 'text' | 'int' | 'money' | 'pct' | 'link' (hodnota = (text, url))
    Excel zvladne max 65 530 hyperlinkov na harok - nad limitom prestanu fungovat
    VSETKY. Link stlpce preto dostanu nativny hyperlink v poradi, ako su v columns,
    kym sa zmestia do rozpoctu; ostatne idu cez =HYPERLINK() (ten sa do limitu neratá)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Produkty"

    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="305496")
    link_font = Font(color="0563C1", underline="single")

    budget = HYPERLINK_LIMIT
    native_cols = set()
    for c, (_, _, kind, _) in enumerate(columns, 1):
        if kind == "link" and len(rows) <= budget:
            native_cols.add(c)
            budget -= len(rows)

    for c, (h, _, _, w) in enumerate(columns, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font, cell.fill = head_font, head_fill
        cell.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = w

    for r_i, r in enumerate(rows, 2):
        for c, (_, get, kind, _) in enumerate(columns, 1):
            val = get(r)
            cell = ws.cell(row=r_i, column=c)
            if kind == "link":
                text, url = val
                text = text or url
                if url and c in native_cols:
                    cell.value = text
                    cell.hyperlink = url          # klikatelne hned
                    cell.font = link_font
                elif url and len(url) <= 255:
                    # retazec vo vzorci max 255 znakov, uvodzovky sa zdvojuju
                    t = text[:250].replace('"', '""')
                    u = url.replace('"', '""')
                    cell.value = f'=HYPERLINK("{u}","{t}")'
                    cell.font = link_font
                else:
                    cell.value = text
            else:
                cell.value = val
                if kind == "money" and val is not None:
                    cell.number_format = '#,##0.00 "€"'
                elif kind == "pct":
                    cell.number_format = '0" %"'

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{max(1, len(rows) + 1)}"
    wb.save(fname)


def money(s):
    """'1 267,99 €' -> 1267.99 ; nic -> None"""
    m = re.search(r"\d[\d\s\u00a0.]*(?:,\d+)?", s or "")
    if not m:
        return None
    try:
        return float(re.sub(r"[\s\u00a0.]", "", m.group(0)).replace(",", "."))
    except ValueError:
        return None


def alza_before(r):
    """Cena bez kodu: priamo z karty (price box), inak dopocet z ceny po kode."""
    o = money(r.get("orig_price"))
    if o is not None:
        return o
    p, pct = money(r.get("price")), r.get("discount_pct", 0)
    if p is None or not 0 < pct < 100:
        return p
    return round(p / (1 - pct / 100), 2)


def alza_savings(r):
    p, b = money(r.get("price")), alza_before(r)
    return round(b - p, 2) if p is not None and b is not None else None


def web_prices(r):
    """Ceny pre web: bezny zakaznik + ISIC zakaznik (ak ma produkt ISIC cenu).
    Z ISIC behu: 'price' = cena s kodom pre ISIC ucet (z karty), 'orig_price' = ISIC cena,
    'compare_price' = preskrtnuta = bezna cena bez ISIC.
    Bezny zakaznik: kod z beznej ceny (overene na MacBooku: 1699 × 0,9 = 1529,10)."""
    pct = r.get("discount_pct", 0)
    out = {"price": money(r.get("price")), "orig": alza_before(r), "pct": pct,
           "savings": alza_savings(r)}
    regular = money(r.get("compare_price"))
    if not r.get("isic") or regular is None or out["price"] is None:
        return out
    isic_pay = out["price"]
    normal_pay = round(regular * (1 - pct / 100), 2) if 0 < pct < 100 else regular
    out.update({
        "price": normal_pay, "orig": regular, "pct": pct, "savings": round(regular - normal_pay, 2),
        "isic": r["isic"], "price_isic": isic_pay, "orig_isic": regular,
        "pct_isic": int(round((regular - isic_pay) / regular * 100)) if regular else 0,
        "savings_isic": round(regular - isic_pay, 2),
    })
    return out


def isic_badge(r):
    """'ISIC Zľava -4 % (bez ISIC 1 019 €)' - len ak karta ma ISIC cenu."""
    if not r.get("isic"):
        return ""
    c = money(r.get("compare_price"))
    return r["isic"] + (f" (bez ISIC {c:.2f} €)".replace(".", ",") if c else "")


def save(rows):
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    fname = f"alza_dni_playwright_{timestamp}.xlsx"
    columns = [
        ("Product Name", lambda r: (r.get("product_title", ""), r.get("product_url", "")), "link", 60),
        ("Code",         lambda r: r.get("code", ""),                                      "text", 12),
        ("Discount %",   lambda r: r.get("discount_pct", 0),                               "pct",  11),
        ("Price (after code)", lambda r: money(r.get("price")),                            "money", 15),
        ("Price before code",  lambda r: alza_before(r),                                   "money", 15),
        ("Savings €",          lambda r: alza_savings(r),                                  "money", 12),
        ("Category",     lambda r: r.get("category", ""),                                  "text", 25),
        ("ISIC",         lambda r: r.get("isic", ""),                                      "text", 16),
        ("Availability", lambda r: r.get("avail", ""),                                     "text", 18),
        ("Description",  lambda r: r.get("description", ""),                               "text", 60),
        ("Product Link", lambda r: (r.get("product_url", ""), r.get("product_url", "")),   "link", 50),
        ("Page URL",     lambda r: (r.get("page_url", ""), r.get("page_url", "")),         "link", 40),
    ]
    write_xlsx(fname, columns, rows)
    print("Saved", len(rows), "rows to", fname)


def diagnose_and_exit(page, resp):
    """Stranka nema zlavove kody - vypise co sa nacitalo a ulozi HTML + screenshot."""
    status = resp.status if resp else None
    try:
        title = page.title()
        text = page.evaluate("() => (document.body ? document.body.innerText : '').slice(0, 600)")
    except Exception as e:
        title, text = "?", f"(nepodarilo sa precitat stranku: {e})"
    print("CHYBA: na stranke Alza dni sa nenasli zlavove kody.")
    print(f"  URL:    {page.url}")
    print(f"  HTTP:   {status}")
    print(f"  Titul:  {title}")
    if resp:
        hdr = resp.headers
        print(f"  Server: {hdr.get('server', '')}  cf-ray: {hdr.get('cf-ray', '')}  "
              f"cf-mitigated: {hdr.get('cf-mitigated', '')}")
    print("  Text stranky (zaciatok):")
    for line in text.splitlines():
        if line.strip():
            print("    " + line.strip()[:160])
    try:
        with open("alza_debug.html", "w", encoding="utf-8") as f:
            f.write(page.content())
        page.screenshot(path="alza_debug.png", full_page=False)
        print("  Ulozene: alza_debug.html, alza_debug.png")
    except Exception as e:
        print(f"  Debug subory sa nepodarilo ulozit: {e}")
    raise SystemExit(2)


CHROME_PATHS = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
]


def find_chrome():
    for c in CHROME_PATHS + glob.glob("/usr/bin/google-chrome*"):
        if os.path.isfile(c):
            return c
    raise SystemExit("Nenasiel sa chrome.exe - uprav CHROME_PATHS")


def login_profile():
    """Jednorazovo: spusti BEZNY Chrome (bez automatizacie - Google prihlasenie
    v automatizovanom prehliadaci blokuje) s vlastnym profilom alza_profil.
    Prihlasis sa, zatvoris Chrome; scraper potom pouzije ten isty profil."""
    os.makedirs(PROFILE_DIR, exist_ok=True)
    chrome = find_chrome()
    print("Spustam", chrome)
    print("Prihlas sa na Alza (ucet s ISIC/ITIC), potom CELE okno Chrome zatvor.")
    # chrome.exe na Windows casto hned skonci (okno bezi dalej) - preto cakame na Enter
    subprocess.Popen([chrome, f"--user-data-dir={os.path.abspath(PROFILE_DIR)}",
                      "--no-first-run", "--no-default-browser-check", "https://www.alza.sk/"])
    input("Az budes prihlaseny a Chrome s Alzou ZATVORENY, stlac tu Enter... ")
    print("Profil ulozeny v", os.path.abspath(PROFILE_DIR),
          "- over: py alza_dni_scraper_fast.py --isic --max-pages 3")


# z dataLayeru: {"user_login_state":"logged_in","user_isic_active":true,...}
JS_USER = r"""() => {
    const h = document.documentElement.innerHTML;
    const g = k => { const m = h.match(new RegExp('"' + k + '":("?[\\w-]+"?)')); return m ? m[1] : null; };
    return {login: g('user_login_state'), isic: g('user_isic_active')};
}"""


def check_isic(page):
    """Overi prihlasenie + ulozi prvu stranku vypisu na kontrolu ISIC selektorov."""
    u = page.evaluate(JS_USER)
    print("Alza ucet:", u)
    if '"logged_in"' not in str(u.get("login")):
        raise SystemExit("Profil nie je prihlaseny - spusti znova --login")
    if u.get("isic") != "true":
        print("  POZOR: ucet nema aktivny ISIC (user_isic_active != true)")
    with open("alza_isic_vypis.html", "w", encoding="utf-8") as f:
        f.write(page.content())
    n = page.evaluate("() => document.querySelectorAll('.ads-pb--isic, [class*=\"isic\" i]').length")
    print(f"  ISIC prvkov na 1. strane vypisu: {n} (ulozene alza_isic_vypis.html)")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--conc", type=int, default=CONCURRENCY, help="pocet subeznych requestov")
    ap.add_argument("--max-pages", type=int, default=MAX_PAGES)
    ap.add_argument("--headful", action="store_true")
    ap.add_argument("--login", action="store_true",
                    help="otvori bezny Chrome s profilom alza_profil, prihlasis sa a Chrome zatvoris")
    ap.add_argument("--isic", action="store_true",
                    help="scrapuje s prihlasenym profilom (ceny ako vidi ISIC/ITIC ucet)")
    args = ap.parse_args()

    if args.login:
        login_profile()
        return

    t0 = time.time()
    all_found, failed = [], []

    with sync_playwright() as p:
        if args.isic:
            if not os.path.isdir(PROFILE_DIR):
                raise SystemExit(f"Profil {PROFILE_DIR} neexistuje - najprv: py alza_dni_scraper_fast.py --login")
            # ten isty Chrome ako pri --login (Chromium z Playwrightu by profil necital spravne)
            try:
                # headless Chrome dostava od Cloudflare challenge (overene 8.12.2026),
                # okno funguje - ide teda s oknom, ale mimo obrazovky (--headful = viditelne)
                context = p.chromium.launch_persistent_context(
                    PROFILE_DIR, channel="chrome", headless=False,
                    args=[] if args.headful else ["--window-position=-32000,-32000"],
                    locale="sk-SK", ignore_https_errors=True)
                context.new_page().close()
            except Exception as e:
                raise SystemExit(f"Chrome s profilom {PROFILE_DIR} sa nedal spustit - nie je este "
                                 f"otvorene okno z --login? Zatvor ho a skus znova.\n  ({str(e)[:200]})")
            browser = context
        else:
            browser = p.chromium.launch(headless=not args.headful)
            context = browser.new_context(user_agent=UA, locale="sk-SK", ignore_https_errors=True)
        # obrazky/styly/fonty netreba - setri cas aj prenos
        context.route("**/*", lambda route: route.abort()
                      if route.request.resource_type in BLOCK_RESOURCES else route.continue_())

        page = context.new_page()
        page.set_default_timeout(180000)

        # jedina skutocna navigacia: ziska cookies (vratane Cloudflare) pre dalsie fetch-e
        resp = page.goto(START_URL, wait_until="domcontentloaded", timeout=45000)
        try:
            # 60 s: ak je pred strankou JS challenge (napr. Cloudflare), stihne sa vyriesit
            page.wait_for_selector(".coupon-block__label--code", timeout=60000)
        except Exception:
            diagnose_and_exit(page, resp)

        if args.isic:
            check_isic(page)

        found_pages = total_pages(page)
        last = min(found_pages or args.max_pages, args.max_pages)
        print(f"Pocet stran na spracovanie: {last} (concurrency {args.conc})")
        if found_pages is None:
            print("  POZOR: pocet poloziek sa nenasiel, ide sa po poistku --max-pages")
        elif found_pages >= MAX_PAGES:
            print(f"  POZOR: dosiahnuta poistka MAX_PAGES={MAX_PAGES}, zvysok sa nestiahne")

        next_page = 1
        while next_page <= last:
            batch = list(range(next_page, min(next_page + BATCH_PAGES, last + 1)))
            results = scrape_batch(page, batch, args.conc)

            got = 0
            for res in results:
                if res["status"] == 200:
                    for item in res["rows"]:
                        all_found.append(to_row(res["page"], item))
                    got += len(res["rows"])
                else:
                    failed.append(res["page"])

            done = batch[-1]
            elapsed = time.time() - t0
            print(f"strany {batch[0]}-{done}: +{got} poloziek | spolu {len(all_found)} "
                  f"| {elapsed:.0f}s ({elapsed/done:.2f}s/strana)")
            next_page = done + 1

        # druhy pokus pre neuspesne strany (napr. rate limit) - pomalsie a s obnovenim session
        if failed:
            print(f"Opakujem {len(failed)} neuspesnych stran...")
            page.goto(START_URL, wait_until="domcontentloaded", timeout=45000)
            retry, failed = failed, []
            for res in scrape_batch(page, retry, max(2, args.conc // 3)):
                if res["status"] == 200:
                    for item in res["rows"]:
                        all_found.append(to_row(res["page"], item))
                else:
                    failed.append(res["page"])

        browser.close()

    seen, rows = set(), []
    for r in all_found:
        key = (r["product_url"], r["code"])
        if key not in seen:
            seen.add(key)
            rows.append(r)

    # najprv najvyssia zlava %, v ramci rovnakej % od najdrahsieho
    rows.sort(key=lambda x: (-x["discount_pct"], -(money(x["price"]) or 0)))
    save(rows)
    export_shop("alza", "Alza.sk – Alza dni", "https://www.alza.sk/alza-dni/e39.htm", [{
        "section": "alza-dni", "category": r["category"],
        "title": r["product_title"], "url": r["product_url"],
        **web_prices(r),
        "code": r["code"], "desc": r["description"],
        "img": r.get("img", ""),
        "badges": ", ".join(x for x in (r.get("label"), r.get("avail")) if x),
    } for r in rows])

    print(f"Hotovo za {time.time() - t0:.0f}s")
    if failed:
        print("Nepodarilo sa nacitat strany:", sorted(failed))
    if rows:
        print("Top discount found:", rows[0]["code"], rows[0]["discount_pct"], "%", "price:", rows[0]["price"])
    else:
        print("No ALZADNI codes found.")


if __name__ == "__main__":
    main()
