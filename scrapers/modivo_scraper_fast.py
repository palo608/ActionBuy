# modivo_scraper_fast.py
# Rychla verzia podla alza_dni_scraper_fast.py: stranky listingu sa tahaju
# paralelne cez fetch() vnutri prehliadaca (cookies z jednej navigacie)
# a parsuju sa priamo cez DOMParser - nic sa nerenderuje.
#
# Pouzitie:
#   python modivo_scraper_fast.py                       # vsetky sekcie z DEFAULT_URLS do 1 xlsx
#   python modivo_scraper_fast.py --url "https://modivo.sk/c/zeny/omnibus_discount:~r-30-99" --conc 6
#   python modivo_scraper_fast.py --url URL1 URL2 ...   # vlastny zoznam sekcii
#   python modivo_scraper_fast.py --max-pages 3 --headful
import argparse, math, re, time, urllib.parse
from datetime import datetime
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from site_export import export_shop

HYPERLINK_LIMIT = 65000   # Excel: max 65 530 hyperlinkov na harok

# sekcie, ktore sa stiahnu a spoja do jedneho xlsx (stlpec "Section")
DEFAULT_URLS = [
    "https://modivo.sk/c/muzi/omnibus_discount:~r-5-99",
    "https://modivo.sk/c/zeny/omnibus_discount:~r-5-99",
    "https://modivo.sk/c/deti/omnibus_discount:~r-5-99",
    "https://modivo.sk/c/zeny/tasky-a-kabelky/kabelky/omnibus_discount:~r-5-99",
]
DEFAULT_URL = DEFAULT_URLS[0]

# eobuv.sk patri do rovnakej skupiny (MODIVO S.A.) a bezi na rovnakom systeme
SHOPS = {
    "modivo": {"name": "Modivo.sk", "home": "https://modivo.sk", "urls": DEFAULT_URLS},
    "eobuv":  {"name": "eobuv.sk",  "home": "https://eobuv.sk",
               "urls": ["https://eobuv.sk/c/eobuv/omnibus_discount:~r-5-99"]},
}
MAX_PAGES = 3000          # poistka na sekciu (48 produktov/strana)
CONCURRENCY = 8           # kolko stran sa taha naraz
BATCH_PAGES = 50          # stran na jedno kolo (priebezny vypis)
PER_PAGE = 48             # modivo ma 48 produktov na stranu
BLOCK_RESOURCES = {"image", "media", "font", "stylesheet"}

# Parsovanie jednej stranky listingu (SSR HTML z Nuxt).
# Struktura overena na ulozenom HTML:
#   li[data-product-card] > div.product-card-small > a.product-card-link[href="/p/..."]
#     .badges .badge-content            -> Bestseller, Prilezitost...
#     .product-details .title           -> znacka
#     .product-details .description     -> "Nazov · Farba"
#     .price-wrapper                    -> aktualna cena ("Aktuálna cena" je .sr-only)
#     .omnibus .line                    -> "Bežná cena: <.value> <.percent>"
#                                          "Najnižšia cena: <.value> <.percent>"
JS_PARSE = r"""
function parseListing(html){
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const txt = el => el ? (el.textContent || '').replace(/\s+/g, ' ').trim() : '';

    let cards = doc.querySelectorAll('li[data-product-card]');
    if (!cards.length) cards = doc.querySelectorAll('[data-test-id="product-list-item"]');

    const out = [];
    for (const card of cards) {
        const a = card.querySelector('a.product-card-link') || card.querySelector('a[href*="/p/"]');
        const href = a ? a.getAttribute('href') : null;

        const brand = txt(card.querySelector('.product-details .title'));
        const descr = txt(card.querySelector('.product-details .description'));
        const badges = [...card.querySelectorAll('.badges .badge-content')].map(txt).filter(Boolean);

        // aktualna cena bez sr-only popisky
        let price = '';
        const pw = card.querySelector('.price-wrapper');
        if (pw) {
            const c = pw.cloneNode(true);
            c.querySelectorAll('.sr-only').forEach(n => n.remove());
            price = txt(c);
        }

        let regular = '', regularPct = '', lowest = '', lowestPct = '';
        for (const line of card.querySelectorAll('.omnibus .line')) {
            const label = txt(line).toLowerCase();
            const val = txt(line.querySelector('.value'));
            const pct = txt(line.querySelector('.percent'));
            if (label.startsWith('bežná'))         { regular = val; regularPct = pct; }
            else if (label.startsWith('najnižšia')) { lowest = val;  lowestPct = pct; }
        }

        const im = card.querySelector('img.image');
        const img = im ? (im.getAttribute('src') || '') : '';
        const alt = im ? (im.getAttribute('alt') || '').trim() : '';

        // "extra -30% Kód: PROMO" (eobuv/modivo promo akcie)
        const promo = txt(card.querySelector('.badge-promo-wrapper .text-content'));

        out.push({href, brand, descr, img, alt, promo, badges: badges.join(', '),
                  price, regular, regularPct, lowest, lowestPct});
    }

    // posledna strana z linkov paginacie (?p=N), zalozne z poctu produktov
    let lastPage = 0;
    for (const l of doc.querySelectorAll('a[href*="p="]')) {
        const m = (l.getAttribute('href') || '').match(/[?&]p=(\d+)/);
        if (m) lastPage = Math.max(lastPage, +m[1]);
    }
    const counter = txt(doc.querySelector('.products-counter')).replace(/\D/g, '');

    return {rows: out, lastPage, total: counter ? +counter : null};
}
"""

JS_SCRAPE = "async ({urls, conc}) => {\n" + JS_PARSE + r"""
    const results = [];
    let i = 0;
    async function worker(){
        while (i < urls.length) {
            const {page, url} = urls[i++];
            try {
                const r = await fetch(url, {credentials: 'include'});
                if (r.status !== 200) { results.push({page, status: r.status, rows: []}); continue; }
                const parsed = parseListing(await r.text());
                results.push({page, status: 200, rows: parsed.rows, lastPage: parsed.lastPage, total: parsed.total});
            } catch (e) {
                results.push({page, status: 0, error: String(e).slice(0, 120), rows: []});
            }
        }
    }
    await Promise.all(Array.from({length: conc}, worker));
    return results;
}
"""


def page_url(base, n):
    """Strana 1 = URL bez p, ostatne ?p=N (ostatne query parametre zachova)."""
    u = urllib.parse.urlsplit(base)
    q = [(k, v) for k, v in urllib.parse.parse_qsl(u.query, keep_blank_values=True) if k != "p"]
    if n > 1:
        q.append(("p", str(n)))
    # safe=":~" aby ostal filter v ceste aj query citatelny
    return urllib.parse.urlunsplit((u.scheme, u.netloc, u.path,
                                    urllib.parse.urlencode(q, safe=":~"), ""))


def money(s):
    """'1 267,99 €' -> 1267.99 ; prazdne -> None"""
    m = re.search(r"\d[\d\s .]*(?:,\d+)?", s or "")
    if not m:
        return None
    num = re.sub(r"[\s .]", "", m.group(0)).replace(",", ".")
    try:
        return float(num)
    except ValueError:
        return None


def pct(s):
    m = re.search(r"(\d+)\s*%", s or "")
    return int(m.group(1)) if m else 0


def to_row(base, page_no, item):
    purl = page_url(base, page_no)
    href = item.get("href")
    full_url = urllib.parse.urljoin(purl, href) if href else purl

    descr = item.get("descr", "")
    name, _, color = descr.partition("·")

    # alt obrazka = plny nazov, ale znacka je v nom 2x ("Guess Guess Vikendova taska ...")
    brand = item.get("brand", "")
    title = (item.get("alt") or "").strip()
    if brand and title.startswith(f"{brand} {brand} "):
        title = title[len(brand) + 1:]
    if not title:
        title = " ".join(x for x in (brand, name.strip(), color.strip()) if x)

    price = money(item.get("price"))
    promo = item.get("promo") or ""
    m = re.search(r"-\s*(\d+)\s*%.*?k[oó]d\s*:?\s*([A-Za-z0-9_-]+)", promo, re.I)
    code, code_pct = (m.group(2), int(m.group(1))) if m else ("", 0)
    code_price = round(price * (1 - code_pct / 100), 2) if (code and price is not None) else None

    return {
        "code": code,
        "code_pct": code_pct,
        "code_price": code_price,
        "promo": promo,
        "brand": item.get("brand", ""),
        "name": name.strip(),
        "color": color.strip(),
        "product_url": full_url,
        "page_url": purl,
        "page": page_no,
        "price": money(item.get("price")),
        "regular": money(item.get("regular")),
        "regular_pct": pct(item.get("regularPct")),
        "lowest": money(item.get("lowest")),
        "lowest_pct": pct(item.get("lowestPct")),
        "badges": item.get("badges", ""),
        "title": title,
        "img": item.get("img", ""),
    }


def scrape_batch(page, base, page_numbers, conc):
    urls = [{"page": n, "url": page_url(base, n)} for n in page_numbers]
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


def fmt(x):
    return "" if x is None else f"{x:.2f}".replace(".", ",")


def save(rows, prefix="modivo"):
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    fname = f"{prefix}_{timestamp}.xlsx"
    columns = [
        ("Section",              lambda r: r["section"],                      "text",  14),
        ("Brand",                lambda r: r["brand"],                        "text",  18),
        ("Product Name",         lambda r: (r["name"], r["product_url"]),     "link",  35),
        ("Color",                lambda r: r["color"],                        "text",  20),
        ("Price",                lambda r: r["price"],                        "money", 12),
        ("Code",                 lambda r: r["code"],                         "text",  10),
        ("Price with code",      lambda r: r["code_price"],                   "money", 13),
        ("Regular Price",        lambda r: r["regular"],                      "money", 13),
        ("Savings €",            lambda r: round(r["regular"] - r["price"], 2)
                                 if r["regular"] is not None and r["price"] is not None else None,
                                                                              "money", 12),
        ("Discount % (regular)", lambda r: r["regular_pct"],                  "pct",   12),
        ("Lowest 30d Price",     lambda r: r["lowest"],                       "money", 13),
        ("Discount % (lowest)",  lambda r: r["lowest_pct"],                   "pct",   12),
        ("Badges",               lambda r: r["badges"],                       "text",  22),
        ("Product Link",         lambda r: (r["product_url"], r["product_url"]), "link", 50),
        ("Page",                 lambda r: r["page"],                         "int",    7),
    ]
    write_xlsx(fname, columns, rows)
    print("Saved", len(rows), "rows to", fname)


def collect(results, base, all_found, failed):
    got = 0
    for res in results:
        if res["status"] == 200 and res["rows"]:
            for item in res["rows"]:
                all_found.append(to_row(base, res["page"], item))
            got += len(res["rows"])
        else:
            # 200 bez produktov = pravdepodobne challenge/blok, tiez skusime znova
            failed.append(res["page"])
            if res.get("error"):
                print(f"  strana {res['page']}: {res['error']}")
    return got


def section_name(url):
    """https://modivo.sk/c/zeny/tasky-a-kabelky/kabelky/omnibus_discount:~r-5-99 -> kabelky"""
    parts = [x for x in urllib.parse.urlsplit(url).path.split("/") if x and x != "c" and ":" not in x]
    return parts[-1] if parts else url


def scrape_section(page, base, args, t0):
    """Stiahne vsetky strany jednej sekcie. Vrati (riadky, neuspesne_strany)."""
    found, failed = [], []

    # skutocna navigacia - cookies pre dalsie fetch-e
    page.goto(base, wait_until="domcontentloaded", timeout=45000)

    # strana 1 cez fetch - zaroven zisti pocet stran a overi, ze parser funguje
    first = scrape_batch(page, base, [1], 1)[0]
    if first["status"] != 200 or not first["rows"]:
        dump = f"{urllib.parse.urlsplit(base).netloc.split('.')[0]}_debug_{section_name(base)}_page1.html"
        with open(dump, "w", encoding="utf-8") as f:
            f.write(page.content())
        print(f"  strana 1 nevratila produkty (status {first['status']}). HTML ulozene do {dump}.")
        return found, [1]

    collect([first], base, found, failed)
    last = first.get("lastPage") or 0
    if first.get("total"):
        per = max(len(first["rows"]), 1)          # modivo 48, eobuv 72 na stranu
        last = max(last, math.ceil(first["total"] / per))
    if last > args.max_pages and args.max_pages == MAX_PAGES:
        print(f"  POZOR: sekcia ma {last} stran, poistka MAX_PAGES={MAX_PAGES} - zvysok sa nestiahne")
    last = max(1, min(last, args.max_pages))
    print(f"  produktov: {first.get('total')} | stran: {last} (concurrency {args.conc})")

    next_page = 2
    while next_page <= last:
        batch = list(range(next_page, min(next_page + BATCH_PAGES, last + 1)))
        got = collect(scrape_batch(page, base, batch, args.conc), base, found, failed)
        done = batch[-1]
        print(f"  strany {batch[0]}-{done}: +{got} | sekcia {len(found)} | {time.time() - t0:.0f}s")
        next_page = done + 1

    # druhy pokus pre neuspesne strany - pomalsie a s obnovenim session
    if failed:
        print(f"  opakujem {len(failed)} neuspesnych stran...")
        time.sleep(5)
        page.goto(base, wait_until="domcontentloaded", timeout=45000)
        retry, failed = failed, []
        collect(scrape_batch(page, base, retry, max(2, args.conc // 3)), base, found, failed)

    return found, failed


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--shop", choices=sorted(SHOPS), default="modivo")
    ap.add_argument("--url", nargs="+", default=None, help="URL listingu/listingov (bez ?p=); inak podla --shop")
    ap.add_argument("--conc", type=int, default=CONCURRENCY, help="pocet subeznych requestov")
    ap.add_argument("--max-pages", type=int, default=MAX_PAGES, help="max stran na sekciu")
    ap.add_argument("--headful", action="store_true")
    args = ap.parse_args()
    shop = SHOPS[args.shop]
    if not args.url:
        args.url = shop["urls"]

    t0 = time.time()
    by_url = {}           # product_url -> riadok (deduplikacia napriec sekciami)
    failed_all = {}

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not args.headful)
        context = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36",
            locale="sk-SK",
        )
        context.route("**/*", lambda route: route.abort()
                      if route.request.resource_type in BLOCK_RESOURCES else route.continue_())

        page = context.new_page()
        page.set_default_timeout(180000)

        for url in args.url:
            base = page_url(url, 1)
            sec = section_name(base)
            print(f"== {sec}: {base}")
            found, failed = scrape_section(page, base, args, t0)
            if failed:
                failed_all[sec] = sorted(failed)

            for r in found:
                old = by_url.get(r["product_url"])
                if old is None:
                    r["section"] = sec
                    by_url[r["product_url"]] = r
                elif sec not in old["section"].split(", "):
                    # napr. kabelka je aj v "zeny" aj v "kabelky"
                    old["section"] += ", " + sec

        browser.close()

    rows = list(by_url.values())
    # najprv najvyssia zlava %, v ramci rovnakej % od najdrahsieho
    rows.sort(key=lambda x: (-x["regular_pct"], -(x["price"] or 0)))
    save(rows, args.shop)

    def web_row(r):
        final = r["code_price"] if r["code_price"] is not None else r["price"]
        orig = r["regular"] if r["regular"] is not None else r["price"]
        pct_ = round((orig - final) / orig * 100) if orig and final is not None and orig > final else 0
        return {
            "section": r["section"], "category": r["name"], "brand": r["brand"],
            "title": r["title"], "url": r["product_url"],
            "price": final, "orig": orig, "pct": pct_,
            "savings": round(orig - final, 2) if orig is not None and final is not None else None,
            "code": r["code"], "lowest": r["lowest"],
            "lowest_pct": round((r["lowest"] - final) / r["lowest"] * 100)
                          if r["lowest"] and final is not None and r["lowest"] > final else 0,
            "badges": ", ".join(x for x in (r["promo"], r["badges"]) if x), "img": r["img"],
        }
    export_shop(args.shop, shop["name"], shop["home"], [web_row(r) for r in rows])
    print(f"S kodom: {sum(1 for r in rows if r['code'])} z {len(rows)}")

    print(f"Hotovo za {time.time() - t0:.0f}s")
    for sec, pages in failed_all.items():
        print(f"Nepodarilo sa nacitat ({sec}):", pages)
    if rows:
        t = rows[0]
        print(f"Top zlava: {t['brand']} {t['name']} -{t['regular_pct']}% "
              f"({fmt(t['price'])} € z {fmt(t['regular'])} €)")


if __name__ == "__main__":
    main()
