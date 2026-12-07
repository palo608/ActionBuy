# nay_scraper.py - NAY.sk akcia "NAY ZĽAVY" (zľava s kódom cez tlačidlo "Kúpiť s kódom")
#
# Zľavu s kódom (badge "-25 %", cena s kódom) do zoznamu produktov dopĺňa až JavaScript
# (Exponea weblayer) - v surovom HTML nie je. Preto sa tu stránky skutočne otvárajú
# v prehliadači (niekoľko kariet naraz) a parsuje sa vykreslený DOM.
#
# Postup:
#   1. z https://www.nay.sk/nay-zlavy a hlavnej stránky sa zozbierajú kategórie /nay-zlavy-XX-...
#   2. každá kategória sa otvorí (presmeruje sa na kratšiu URL, napr. /nay-zlavy-04) - duplicity sa vynechajú
#   3. z počtu produktov sa určí počet strán (?page=N, 24 na stranu) a stiahnu sa všetky
#
# Pouzitie:
#   python nay_scraper.py
#   python nay_scraper.py --tabs 6            # viac kariet naraz
#   python nay_scraper.py --max-cats 2 --max-pages 2 --headful   # rychly test
import argparse, asyncio, math, re, time, urllib.parse
from datetime import datetime
from playwright.async_api import async_playwright
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from site_export import export_shop

HYPERLINK_LIMIT = 65000   # Excel: max 65 530 hyperlinkov na harok

BASE = "https://www.nay.sk"
START_PAGES = [BASE + "/nay-zlavy", BASE + "/"]
CAT_RE = re.compile(r"^/nay-zlavy-\d{2}(?:-\d{2})*(?:-\d+)?$")
PER_PAGE = 24
MAX_PAGES = 500           # poistka na kategoriu
TABS = 6
BLOCK_RESOURCES = {"image", "media", "font"}   # CSS a JS nechavame - Exponea musi dobehnut
SHOP_NAME = "NAY.sk – NAY ZĽAVY"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36")

# Struktura overena na ulozenom (vykreslenom) HTML /nay-zlavy-04:
#   div.product-box[data-gtm-data-product='{"item_id","item_name","item_brand","item_category","price","item_labels"}']
#     a.product-box-link-box[href]              -> odkaz
#     .item-title a                             -> nazov
#     .item-thumbnail img[src]                  -> obrazok
#     .item-description                         -> parametre
#     .product-flags .flag                      -> stitky (NAY ZĽAVY, CASHBACK, doprava zadarmo)
#     .price-box .actual                        -> cena s DPH (bez kodu)
#     .cut-price--lessOrEqual                   -> najnizsia cena za 30 dni
#     .exponea-category-discount .discount-badge / .discount-price / .cta-text  -> "-25 %", cena s kodom, "Kúpiť s kódom"
#   .filter-parameters-box-info .count strong   -> pocet produktov v kategorii
JS_PARSE = r"""
() => {
    const txt = el => el ? (el.textContent || '').replace(/\s+/g, ' ').trim() : '';
    const noSr = el => { if (!el) return ''; const c = el.cloneNode(true);
        c.querySelectorAll('.sr-only').forEach(n => n.remove()); return txt(c); };
    const out = [];
    for (const b of document.querySelectorAll('div.product-box[data-gtm-data-product]')) {
        let g = {};
        try { g = JSON.parse(b.getAttribute('data-gtm-data-product')); } catch (e) {}
        const a = b.querySelector('a.product-box-link-box') || b.querySelector('.item-title a');
        const im = b.querySelector('.item-thumbnail img');
        const d = b.querySelector('.exponea-category-discount');
        out.push({
            href: a ? a.getAttribute('href') : null,
            name: g.item_name || txt(b.querySelector('.item-title a')),
            id: g.item_id || '',
            brand: g.item_brand || b.getAttribute('data-brand') || '',
            campaign: g.item_category || '',
            gtmPrice: g.price,
            actual: noSr(b.querySelector('.price-box .actual')),
            lowest: noSr(b.querySelector('.cut-price--lessOrEqual')),
            img: im ? (im.getAttribute('src') || '') : '',
            desc: txt(b.querySelector('.item-description')),
            flags: [...b.querySelectorAll('.product-flags .flag')].map(txt).filter(Boolean),
            badge: d ? txt(d.querySelector('.discount-badge')) : '',
            dprice: d ? txt(d.querySelector('.discount-price')) : '',
            cta: d ? txt(d.querySelector('.cta-text')) : '',
        });
    }
    const cnt = document.querySelector('.filter-parameters-box-info .count strong');
    let maxPage = 1;
    for (const a of document.querySelectorAll('a[href*="page="]')) {
        const m = (a.getAttribute('href') || '').match(/[?&]page=(\d+)/);
        if (m) maxPage = Math.max(maxPage, +m[1]);
    }
    return {rows: out, count: cnt ? (+txt(cnt).replace(/\D/g, '') || null) : null,
            maxPage, title: document.title};
}
"""

JS_RESOLVE = r"""
async ({urls, conc}) => {
    const out = {};
    let i = 0;
    async function worker(){
        while (i < urls.length) {
            const u = urls[i++];
            try {
                const r = await fetch(u, {method: 'HEAD', credentials: 'include', redirect: 'follow'});
                out[u] = r.ok ? r.url : null;
            } catch (e) { out[u] = null; }
        }
    }
    await Promise.all(Array.from({length: conc}, worker));
    return out;
}
"""

JS_LINKS = r"""
() => [...document.querySelectorAll('a[href*="/nay-zlavy-"]')].map(a => a.getAttribute('href'))
"""


def money(s):
    """'1 378,50 €' -> 1378.5 ; cislo -> float ; prazdne -> None"""
    if isinstance(s, (int, float)):
        return float(s)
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


def section_of(campaign):
    """'Nay zľavy - Až 30 % zľava Televízory' -> 'Televízory'"""
    s = re.sub(r"^\s*nay zľavy\s*-\s*", "", campaign or "", flags=re.I)
    s = re.sub(r"^až\s*\d+\s*%\s*zľava\s*", "", s, flags=re.I)
    return s.strip() or (campaign or "").strip()


def to_row(page_url, item):
    href = item.get("href")
    url = urllib.parse.urljoin(page_url, href) if href else page_url
    orig = money(item.get("actual")) or money(item.get("gtmPrice"))
    dprice = money(item.get("dprice"))
    price = dprice if dprice is not None else orig
    m = re.search(r"(\d+)\s*%", item.get("badge") or "")
    if m:
        pct = int(m.group(1))
    else:
        pct = round((orig - price) / orig * 100) if orig and price is not None and orig > price else 0
    lowest = money(item.get("lowest"))
    flags = [f for f in (item.get("flags") or []) if f.strip().lower() != "nay zľavy"]
    sec = section_of(item.get("campaign"))
    return {
        "title": re.sub(r"\s+", " ", item.get("name") or "").strip(),
        "brand": item.get("brand", ""),
        "section": sec,
        "category": sec,
        "url": url,
        "page_url": page_url,
        "price": price,
        "orig": orig,
        "pct": pct,
        "savings": round(orig - price, 2) if orig is not None and price is not None else None,
        "code": (item.get("cta") or "Kúpiť s kódom") if dprice is not None else "",
        "lowest": lowest,
        "lowest_pct": round((lowest - price) / lowest * 100) if lowest and price is not None and lowest > price else 0,
        "desc": item.get("desc", ""),
        "img": item.get("img", ""),
        "badges": ", ".join(flags),
    }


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
    fname = f"nay_{datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx"
    columns = [
        ("Product Name",        lambda r: (r["title"], r["url"]),  "link",  45),
        ("Brand",               lambda r: r["brand"],              "text",  14),
        ("Discount %",          lambda r: r["pct"],                "pct",   11),
        ("Price (with code)",   lambda r: r["price"],              "money", 14),
        ("Price (no code)",     lambda r: r["orig"],               "money", 13),
        ("Savings €",           lambda r: r["savings"],            "money", 12),
        ("Lowest 30d Price",    lambda r: r["lowest"],             "money", 13),
        ("Code",                lambda r: r["code"],               "text",  14),
        ("Section",             lambda r: r["section"],            "text",  22),
        ("Badges",              lambda r: r["badges"],             "text",  30),
        ("Description",         lambda r: r["desc"],               "text",  60),
        ("Product Link",        lambda r: (r["url"], r["url"]),    "link",  45),
    ]
    write_xlsx(fname, columns, rows)
    print("Saved", len(rows), "rows to", fname)


def strip_query(u):
    p = urllib.parse.urlsplit(u)
    return urllib.parse.urlunsplit((p.scheme, p.netloc, p.path, "", ""))


async def load(page, url, wait_discount=True):
    """Otvori stranku, pocka na produkty a na Exponea zlavy. Vrati (final_url, data) alebo (url, None)."""
    resp = await page.goto(url, wait_until="domcontentloaded", timeout=60000)
    status = resp.status if resp else None
    try:
        await page.wait_for_selector("div.product-box[data-gtm-data-product]", timeout=30000)
    except Exception:
        return page.url, {"rows": [], "count": None, "title": await page.title(), "status": status}
    if wait_discount:
        # pocka, kym sa pocet tlacidiel "Kupit s kodom" ustali (max ~8 s)
        prev, stable = -1, 0
        for _ in range(40):
            n = await page.evaluate("document.querySelectorAll('.exponea-category-discount').length")
            stable = stable + 1 if (n == prev and n > 0) else 0
            if stable >= 2:
                break
            prev = n
            await page.wait_for_timeout(200)
    data = await page.evaluate(JS_PARSE)
    data["status"] = status
    return page.url, data


async def run(args):
    t0 = time.time()
    rows_all, failed = [], []

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=not args.headful)
        context = await browser.new_context(user_agent=UA, locale="sk-SK")

        async def route(r):
            if r.request.resource_type in BLOCK_RESOURCES:
                await r.abort()
            else:
                await r.continue_()
        await context.route("**/*", route)

        # 1) kategorie
        page = await context.new_page()
        cats = []
        for sp in START_PAGES:
            try:
                await page.goto(sp, wait_until="domcontentloaded", timeout=60000)
                await page.wait_for_timeout(1500)
                for h in await page.evaluate(JS_LINKS):
                    path = urllib.parse.urlsplit(h).path
                    if CAT_RE.match(path) and path not in cats:
                        cats.append(path)
            except Exception as e:
                print(f"  {sp}: {str(e)[:120]}")
        await page.close()
        if args.max_cats:
            cats = cats[:args.max_cats]
        print(f"Kategorii NAY ZĽAVY: {len(cats)} (karty: {args.tabs})")
        if not cats:
            raise SystemExit("Nenasla sa ziadna kategoria /nay-zlavy-... - zmenila sa stranka?")

        # podkategorie casto presmeruju na tu istu stranku (/nay-zlavy-04-86281 -> /nay-zlavy-04)
        # -> rychly HEAD bez vykreslovania, potom len unikatne kategorie
        rp = await context.new_page()
        await rp.goto(BASE + "/nay-zlavy", wait_until="domcontentloaded", timeout=60000)
        finals = await rp.evaluate(JS_RESOLVE, {"urls": [BASE + c for c in cats], "conc": 8})
        await rp.close()
        uniq = []
        for c in cats:
            f = finals.get(BASE + c) or (BASE + c)
            f = strip_query(f)
            if f not in uniq:
                uniq.append(f)
        print(f"Unikatnych kategorii po presmerovani: {len(uniq)}")

        pages = [await context.new_page() for _ in range(args.tabs)]
        seen_final, lock = set(), asyncio.Lock()
        queue = asyncio.Queue()
        for c in uniq:
            queue.put_nowait(("cat", c, None))

        async def worker(pg):
            while True:
                try:
                    kind, url, sec = queue.get_nowait()
                except asyncio.QueueEmpty:
                    return
                try:
                    final, data = await load(pg, url)
                    base = strip_query(final)
                    if kind == "cat":
                        async with lock:
                            dup = base in seen_final
                            seen_final.add(base)
                        if dup:
                            continue
                        n = data.get("count") or len(data["rows"])
                        per = max(len(data["rows"]), 1)
                        last = max(data.get("maxPage") or 1, math.ceil(n / per) if n else 1)
                        last = min(last, args.max_pages)
                        print(f"  {base.replace(BASE, '')}: {n} produktov, {last} stran"
                              f"{'' if data['rows'] else ' (BEZ PRODUKTOV, HTTP ' + str(data.get('status')) + ')'}")
                        for k in range(2, last + 1):
                            queue.put_nowait(("page", f"{base}?page={k}", None))
                    if not data["rows"]:
                        if kind == "page":
                            failed.append(url)
                        continue
                    for it in data["rows"]:
                        rows_all.append(to_row(final, it))
                except Exception as e:
                    failed.append(url)
                    print(f"  CHYBA {url}: {str(e)[:120]}")

        # kategorie najprv (vytvoria dalsie strany do fronty), potom vsetky strany
        await asyncio.gather(*(worker(pg) for pg in pages))
        while not queue.empty():
            await asyncio.gather(*(worker(pg) for pg in pages))
        print(f"Stiahnute: {len(rows_all)} riadkov | {time.time() - t0:.0f}s")

        if failed:
            print(f"Opakujem {len(failed)} neuspesnych stran...")
            retry, failed[:] = list(failed), []
            for u in retry:
                queue.put_nowait(("page", u, None))
            await asyncio.gather(*(worker(pg) for pg in pages[:2]))

        await browser.close()

    seen, rows = set(), []
    for r in rows_all:
        if r["url"] not in seen:
            seen.add(r["url"])
            rows.append(r)
    rows.sort(key=lambda x: (-x["pct"], -(x["price"] or 0)))
    return rows, failed, t0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tabs", type=int, default=TABS, help="kolko stranok sa otvara naraz")
    ap.add_argument("--max-pages", type=int, default=MAX_PAGES, help="max stran na kategoriu")
    ap.add_argument("--max-cats", type=int, default=0, help="len prvych N kategorii (test)")
    ap.add_argument("--headful", action="store_true")
    args = ap.parse_args()

    rows, failed, t0 = asyncio.run(run(args))
    save(rows)
    export_shop("nay", SHOP_NAME, BASE + "/nay-zlavy", [{
        "section": r["section"], "category": r["category"], "brand": r["brand"],
        "title": r["title"], "url": r["url"], "price": r["price"], "orig": r["orig"],
        "pct": r["pct"], "savings": r["savings"], "code": r["code"],
        "lowest": r["lowest"], "lowest_pct": r["lowest_pct"],
        "badges": r["badges"], "img": r["img"], "desc": r["desc"],
    } for r in rows])

    s_code = sum(1 for r in rows if r["code"])
    print(f"Hotovo za {time.time() - t0:.0f}s | produktov {len(rows)}, s kodom {s_code}")
    if failed:
        print("Nepodarilo sa nacitat:", failed[:20], "..." if len(failed) > 20 else "")
    if rows:
        t = rows[0]
        print(f"Top zlava: {t['title']} -{t['pct']}% ({fmt(t['price'])} € z {fmt(t['orig'])} €)")


if __name__ == "__main__":
    main()
