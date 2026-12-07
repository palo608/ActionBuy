# planeo_scraper.py - Planeo.sk kampan (default "Vianoce s Planeo") s kuponmi
# Rovnaky princip ako modivo/alza: jedna navigacia (cookies), potom paralelny fetch()
# stranok ?offset=N priamo v prehliadaci a parsovanie cez DOMParser.
#
# Pouzitie:
#   python planeo_scraper.py
#   python planeo_scraper.py --url "https://www.planeo.sk/ina-kampan" --conc 6
#   python planeo_scraper.py --max-pages 3 --headful
import argparse, math, re, time, urllib.parse
from datetime import datetime
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from site_export import export_shop

HYPERLINK_LIMIT = 65000   # Excel: max 65 530 hyperlinkov na harok

DEFAULT_URL = "https://www.planeo.sk/vianoce-s-planeo"
SHOP_NAME = "Planeo.sk – Vianoce s Planeo"
PER_PAGE = 24             # planeo ma 24 produktov na stranu (offset po 24)
MAX_PAGES = 3000          # poistka
CONCURRENCY = 8
BATCH_PAGES = 50
BLOCK_RESOURCES = {"image", "media", "font", "stylesheet"}

# Struktura overena na ulozenom HTML (vianoce-s-planeo?offset=24):
#   div[data-testid="catalogue.item"]  + data-gtm-product-brand / -item-category..4
#     a[data-testid="catalogue.item.title"]           -> nazov + odkaz
#     p[data-testid="catalogue.item.description"]     -> parametre
#     picture[data-testid="catalogue.item.image"] img -> obrazok
#     [data-testid="catalogue.item.price"]            -> cena (data-test-value="649.00")
#     [data-testid="catalogue.item.before-price"]     -> preciarknuta cena (len niekedy)
#     [data-testid="catalogue.item.voucher"] .fd-mkt-box__text / __value -> "Kupon20%", cena s kuponom
#     [data-testid="catalogue.item.label"]            -> stitky (Kombinuj a usetri...)
#     [data-testid="catalogue.item.availability.delivery.text"] -> dostupnost
#   [data-testid="catalogue.product-count"][data-gtm-page-products]  -> pocet produktov
#   [data-testid="catalogue.paging"][data-gtm-page-max]              -> pocet stran
JS_PARSE = r"""
function parseListing(html){
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const txt = el => el ? (el.textContent || '').replace(/\s+/g, ' ').trim() : '';
    const tid = (root, t) => root.querySelector('[data-testid="' + t + '"]');

    const out = [];
    for (const card of doc.querySelectorAll('[data-testid="catalogue.item"]')) {
        const a = tid(card, 'catalogue.item.title');
        const im = card.querySelector('[data-testid="catalogue.item.image"] img');
        const pr = tid(card, 'catalogue.item.price');
        const vb = tid(card, 'catalogue.item.voucher');
        const cats = ['', '2', '3', '4']
            .map(n => card.getAttribute('data-gtm-product-item-category' + n) || '')
            .filter(Boolean);
        out.push({
            href: a ? a.getAttribute('href') : null,
            title: txt(a),
            brand: card.getAttribute('data-gtm-product-brand') || '',
            cats,
            desc: txt(tid(card, 'catalogue.item.description')),
            img: im ? (im.getAttribute('src') || '') : '',
            price: pr ? (pr.getAttribute('data-test-value') || txt(pr)) : '',
            before: txt(tid(card, 'catalogue.item.before-price')),
            code: vb ? txt(vb.querySelector('.fd-mkt-box__text')) : '',
            codePrice: vb ? txt(vb.querySelector('.fd-mkt-box__value')) : '',
            labels: [...card.querySelectorAll('[data-testid="catalogue.item.label"]')].map(txt).filter(Boolean),
            avail: txt(tid(card, 'catalogue.item.availability.delivery.text')),
        });
    }
    const pc = tid(doc, 'catalogue.product-count');
    const pg = tid(doc, 'catalogue.paging');
    return {
        rows: out,
        total: pc ? (+(pc.getAttribute('data-gtm-page-products') || 0) || null) : null,
        lastPage: pg ? (+(pg.getAttribute('data-gtm-page-max') || 0) || null) : null,
    };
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
                const p = parseListing(await r.text());
                results.push({page, status: 200, rows: p.rows, total: p.total, lastPage: p.lastPage});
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
    """Strana 1 = URL bez offsetu, dalsie ?offset=(n-1)*24 (ostatne parametre zachova)."""
    u = urllib.parse.urlsplit(base)
    q = [(k, v) for k, v in urllib.parse.parse_qsl(u.query, keep_blank_values=True) if k != "offset"]
    if n > 1:
        q.append(("offset", str((n - 1) * PER_PAGE)))
    return urllib.parse.urlunsplit((u.scheme, u.netloc, u.path, urllib.parse.urlencode(q), ""))


def money(s):
    """'1 189,15 €' / '649.00' -> float ; prazdne -> None"""
    s = (s or "").replace(" ", " ")
    m = re.search(r"\d[\d ]*(?:[.,]\d+)?", s)
    if not m:
        return None
    num = m.group(0).replace(" ", "")
    if "," in num:
        num = num.replace(".", "").replace(",", ".")
    try:
        return float(num)
    except ValueError:
        return None


def to_row(base, page_no, item):
    purl = page_url(base, page_no)
    href = item.get("href")
    url = urllib.parse.urljoin(purl, href) if href else purl

    list_price = money(item.get("price"))              # aktualna cena bez kuponu
    before = money(item.get("before"))                 # preciarknuta cena (ak je)
    code = (item.get("code") or "").strip()
    code_price = money(item.get("codePrice"))          # cena s kuponom

    price = code_price if code_price is not None else list_price   # najlepsia cena
    orig = before if before is not None else list_price             # cena pred vsetkymi zlavami
    pct = round((orig - price) / orig * 100) if orig and price is not None and orig > price else 0
    cats = item.get("cats") or []
    badges = [*(item.get("labels") or [])]
    if item.get("avail"):
        badges.append(item["avail"])

    return {
        "title": item.get("title", ""),
        "brand": item.get("brand", ""),
        "section": cats[0] if cats else "",
        "category": cats[-1] if cats else "",
        "url": url,
        "page": page_no,
        "price": price,
        "list_price": list_price,
        "orig": orig,
        "pct": pct,
        "savings": round(orig - price, 2) if orig is not None and price is not None else None,
        "code": code,
        "desc": item.get("desc", ""),
        "img": item.get("img", ""),
        "badges": ", ".join(badges),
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


def save(rows):
    fname = f"planeo_{datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx"
    columns = [
        ("Product Name",        lambda r: (r["title"], r["url"]),  "link",  45),
        ("Brand",               lambda r: r["brand"],              "text",  14),
        ("Code",                lambda r: r["code"],               "text",  12),
        ("Discount % (total)",  lambda r: r["pct"],                "pct",   11),
        ("Price (with code)",   lambda r: r["price"],              "money", 14),
        ("Price (no code)",     lambda r: r["list_price"],         "money", 13),
        ("Original Price",      lambda r: r["orig"],               "money", 13),
        ("Savings €",           lambda r: r["savings"],            "money", 12),
        ("Section",             lambda r: r["section"],            "text",  22),
        ("Category",            lambda r: r["category"],           "text",  22),
        ("Badges",              lambda r: r["badges"],             "text",  25),
        ("Description",         lambda r: r["desc"],               "text",  60),
        ("Product Link",        lambda r: (r["url"], r["url"]),    "link",  45),
        ("Page",                lambda r: r["page"],               "int",    7),
    ]
    write_xlsx(fname, columns, rows)
    print("Saved", len(rows), "rows to", fname)


def open_listing(page, base):
    """Otvori listing a pocka na produkty. Planeo ma pred webom Azure WAF, ktory najprv
    vrati stranku s JS kontrolou (HTTP 403, titul 'Azure WAF'); prehliadac ju spusti
    a nacita skutocnu stranku. Ak sa produkty neobjavia ani po 60 s, skonci s chybou."""
    resp = page.goto(base, wait_until="domcontentloaded", timeout=45000)
    try:
        page.wait_for_selector('[data-testid="catalogue.item"]', timeout=60000)
    except Exception:
        with open("planeo_debug_page1.html", "w", encoding="utf-8") as f:
            f.write(page.content())
        print(f"CHYBA: produkty sa nezobrazili ani po 60 s (HTTP {resp.status if resp else None}, "
              f"titul: {page.title()}, URL: {page.url}). HTML ulozene do planeo_debug_page1.html")
        raise SystemExit(2)
    return resp


def collect(results, base, all_found, failed):
    got = 0
    for res in results:
        if res["status"] == 200 and res["rows"]:
            for item in res["rows"]:
                all_found.append(to_row(base, res["page"], item))
            got += len(res["rows"])
        else:
            failed.append(res["page"])
            if res.get("error"):
                print(f"  strana {res['page']}: {res['error']}")
    return got


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--url", default=DEFAULT_URL, help="URL kampane/kategorie (bez ?offset=)")
    ap.add_argument("--conc", type=int, default=CONCURRENCY)
    ap.add_argument("--max-pages", type=int, default=MAX_PAGES)
    ap.add_argument("--headful", action="store_true")
    args = ap.parse_args()
    base = page_url(args.url, 1)

    t0 = time.time()
    all_found, failed = [], []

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

        # jedina skutocna navigacia - cookies pre dalsie fetch-e
        resp = open_listing(page, base)

        # strana 1 cez fetch - zaroven zisti pocet stran a overi, ze parser funguje
        first = scrape_batch(page, base, [1], 1)[0]
        if first["status"] != 200 or not first["rows"]:
            with open("planeo_debug_page1.html", "w", encoding="utf-8") as f:
                f.write(page.content())
            print(f"Strana 1 nevratila produkty (fetch status {first['status']}, "
                  f"navigacia {resp.status if resp else None}, titul: {page.title()}). "
                  f"HTML ulozene do planeo_debug_page1.html")
            browser.close()
            raise SystemExit(2)

        collect([first], base, all_found, failed)
        last = first.get("lastPage") or 0
        if first.get("total"):
            last = max(last, math.ceil(first["total"] / PER_PAGE))
        if last > args.max_pages and args.max_pages == MAX_PAGES:
            print(f"  POZOR: kampan ma {last} stran, poistka MAX_PAGES={MAX_PAGES} - zvysok sa nestiahne")
        last = max(1, min(last, args.max_pages))
        print(f"Produktov: {first.get('total')} | stran: {last} (concurrency {args.conc})")

        next_page = 2
        while next_page <= last:
            batch = list(range(next_page, min(next_page + BATCH_PAGES, last + 1)))
            got = collect(scrape_batch(page, base, batch, args.conc), base, all_found, failed)
            done = batch[-1]
            print(f"strany {batch[0]}-{done}: +{got} | spolu {len(all_found)} | {time.time() - t0:.0f}s")
            next_page = done + 1

        # druhy pokus pre neuspesne strany - pomalsie a s obnovenim session
        if failed:
            print(f"Opakujem {len(failed)} neuspesnych stran...")
            time.sleep(5)
            open_listing(page, base)
            retry, failed = failed, []
            collect(scrape_batch(page, base, retry, max(2, args.conc // 3)), base, all_found, failed)

        browser.close()

    seen, rows = set(), []
    for r in all_found:
        if r["url"] not in seen:
            seen.add(r["url"])
            rows.append(r)

    # najvyssia zlava %, v ramci rovnakej % od najdrahsieho
    rows.sort(key=lambda x: (-x["pct"], -(x["price"] or 0)))
    save(rows)
    export_shop("planeo", SHOP_NAME, args.url, [{
        "section": r["section"], "category": r["category"], "brand": r["brand"],
        "title": r["title"], "url": r["url"], "price": r["price"], "orig": r["orig"],
        "pct": r["pct"], "savings": r["savings"], "code": r["code"],
        "badges": r["badges"], "img": r["img"], "desc": r["desc"],
    } for r in rows])

    print(f"Hotovo za {time.time() - t0:.0f}s")
    if failed:
        print("Nepodarilo sa nacitat strany:", sorted(failed))
    if rows:
        t = rows[0]
        print(f"Top zlava: {t['title']} -{t['pct']}% ({fmt(t['price'])} € z {fmt(t['orig'])} €, kod {t['code']})")


if __name__ == "__main__":
    main()
