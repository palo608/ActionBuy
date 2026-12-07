# andrea_scraper.py - Andreashop.sk kampane so zľavovým kódom
#
# Andreashop (skupina TPD) má akcie ako "kampane" (/akcie). Pri kampaniach so zľavovým kódom
# je kód priamo v názve produktu, napr.:
#     "Philips 32PHS6050  - 30% zľava s kódom PHI30D26"
#     "Bosch SMV4EVX00E  - 10% zľava s kódom v košíku"
# Cena v zozname je PRED uplatnením kódu.
#
# Postup: /akcie?page=N -> kampane, v ktorých popise je "kód" -> produkty kampane (?page=N)
# Všetko je v HTML zo servera -> paralelný fetch() v prehliadači ako pri Planeo.
#
# Pouzitie:
#   python andrea_scraper.py
#   python andrea_scraper.py --shop tpd         # TPD.sk (rovnaky system)
#   python andrea_scraper.py --all-campaigns       # aj kampane bez kódu (výpis produktov s kódom v názve)
#   python andrea_scraper.py --max-pages 2 --headful
import argparse, math, re, time, urllib.parse
from datetime import datetime
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from site_export import export_shop

HYPERLINK_LIMIT = 65000

# Andreashop a TPD bezia na rovnakom systeme (skupina TPD) - lisi sa len domena
SHOPS = {
    "andrea": ("https://www.andreashop.sk", "Andreashop.sk – akcie s kódom"),
    "tpd":    ("https://www.tpd.sk",        "TPD.sk – akcie s kódom"),
}
BASE, SHOP_NAME = SHOPS["andrea"]
AKCIE = BASE + "/akcie"
MAX_PAGES = 300           # poistka na kampan
CONCURRENCY = 6
BLOCK_RESOURCES = {"image", "media", "font", "stylesheet"}
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36")

# Struktura overena na ulozenom HTML (/akcie, kampane x2809 Philips a x2811 Bosch):
#   .campaigns__item  > .campaigns__item__name a[href]  (+ .campaigns__item__desc, .campaigns__item__time[data-time])
#   .products__item   > a.products__name[href][title]   -> "Nazov  - 30% zľava s kódom PHI30D26"
#                       .products__type p                -> kategorie
#                       a.products__desc                 -> parametre
#                       .products__img__wrapper img[data-src] / noscript img[src]
#                       .products__price--actual .number -> cena pred kodom
#                       .products__availability__title   -> dostupnost
#   strankovanie: a[href*="?page=N"]
JS_FETCH = r"""
async ({urls, conc, mode}) => {
    const txt = el => el ? (el.textContent || '').replace(/\s+/g, ' ').trim() : '';
    const maxPage = doc => {
        let m = 1;
        for (const a of doc.querySelectorAll('a[href*="page="]')) {
            const r = (a.getAttribute('href') || '').match(/[?&]page=(\d+)/);
            if (r) m = Math.max(m, +r[1]);
        }
        return m;
    };
    function parseCampaigns(doc){
        return [...doc.querySelectorAll('.campaigns__item')].map(c => {
            const a = c.querySelector('.campaigns__item__name a') || c.querySelector('a[href]');
            const t = c.querySelector('.campaigns__item__time');
            return { href: a ? a.getAttribute('href') : null, name: txt(a),
                     desc: txt(c.querySelector('.campaigns__item__desc')),
                     until: t ? (t.getAttribute('data-time') || '') : '' };
        }).filter(c => c.href);
    }
    function parseProducts(doc){
        return [...doc.querySelectorAll('.products__item')].map(p => {
            const a = p.querySelector('a.products__name');
            const im = p.querySelector('.products__img__wrapper img[data-src]')
                    || p.querySelector('.products__img__wrapper noscript img');
            let img = '';
            if (im) img = im.getAttribute('data-src') || im.getAttribute('src') || '';
            if (!img) {   // noscript obsah je pri DOMParser textom - vytiahni src regexom
                const ns = p.querySelector('.products__img__wrapper noscript');
                const m = ns ? (ns.textContent || '').match(/src="([^"]+)"/) : null;
                if (m) img = m[1];
            }
            return {
                href: a ? a.getAttribute('href') : null,
                name: a ? (a.getAttribute('title') || txt(a)) : '',
                types: [...p.querySelectorAll('.products__type p')].map(txt).filter(t => t && !/^\d+$/.test(t)),
                desc: txt(p.querySelector('a.products__desc')),
                img,
                price: txt(p.querySelector('.products__price--actual .number')),
                avail: txt(p.querySelector('.products__availability__title')),
            };
        }).filter(p => p.href);
    }
    const results = [];
    let i = 0;
    async function worker(){
        while (i < urls.length) {
            const {key, url} = urls[i++];
            try {
                const r = await fetch(url, {credentials: 'include'});
                if (r.status !== 200) { results.push({key, url, status: r.status, items: []}); continue; }
                const doc = new DOMParser().parseFromString(await r.text(), 'text/html');
                results.push({key, url, status: 200, title: txt(doc.querySelector('title')), maxPage: maxPage(doc),
                              items: mode === 'campaigns' ? parseCampaigns(doc) : parseProducts(doc)});
            } catch (e) {
                results.push({key, url, status: 0, error: String(e).slice(0, 120), items: []});
            }
        }
    }
    await Promise.all(Array.from({length: conc}, worker));
    return results;
}
"""

NAME_RE = re.compile(r"^(?P<title>.*?)\s+-\s+(?P<val>\d+(?:[.,]\d+)?)\s*(?P<unit>%|€)\s*zľava\s+s\s+kódom\s*(?P<code>.*)$",
                     re.I)


def money(s):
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


def page_url(base, n):
    u = urllib.parse.urlsplit(base)
    q = [(k, v) for k, v in urllib.parse.parse_qsl(u.query) if k != "page"]
    if n > 1:
        q.append(("page", str(n)))
    return urllib.parse.urlunsplit((u.scheme, u.netloc, u.path, urllib.parse.urlencode(q), ""))


def to_row(campaign, item):
    url = urllib.parse.urljoin(BASE, item.get("href") or "")
    name = re.sub(r"\s+", " ", item.get("name") or "").strip()
    m = NAME_RE.match(name)
    orig = money(item.get("price"))
    title, code, price, pct = name, "", orig, 0
    if m:
        title = m.group("title").strip()
        code = m.group("code").strip() or "v košíku"
        val = float(m.group("val").replace(",", "."))
        if orig is not None:
            if m.group("unit") == "%":
                price = round(orig * (1 - val / 100), 2)
                pct = int(val)
            else:
                price = round(max(orig - val, 0), 2)
                pct = round(val / orig * 100) if orig else 0
    img = item.get("img") or ""
    if img.startswith("//"):
        img = "https:" + img
    types = item.get("types") or []
    badges = [b for b in [item.get("avail") or ""] if b]
    cb = re.search(r"\+\s*([^-]*cashback[^-]*)", title, re.I)
    if cb:
        badges.insert(0, cb.group(1).strip())
    return {
        "title": title,
        "brand": title.split(" ")[0] if title else "",
        "section": campaign.get("name", ""),
        "category": types[-1] if types else "",
        "url": url,
        "price": price,
        "orig": orig,
        "pct": pct,
        "savings": round(orig - price, 2) if orig is not None and price is not None else None,
        "code": code,
        "desc": item.get("desc", ""),
        "img": img,
        "badges": ", ".join(badges),
        "until": campaign.get("until", ""),
    }


def write_xlsx(fname, columns, rows):
    """columns: [(hlavicka, funkcia(row)->hodnota, typ, sirka)]; typ: text|int|money|pct|link.
    Max 65 530 hyperlinkov na harok - nad limitom ide =HYPERLINK()."""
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
                    cell.value, cell.hyperlink, cell.font = text, url, link_font
                elif url and len(url) <= 255:
                    t = text[:250].replace('"', '""')
                    u = url.replace('"', '""')
                    cell.value, cell.font = f'=HYPERLINK("{u}","{t}")', link_font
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


def save(rows, prefix="andrea"):
    fname = f"{prefix}_{datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx"
    columns = [
        ("Product Name",       lambda r: (r["title"], r["url"]), "link",  45),
        ("Code",               lambda r: r["code"],              "text",  14),
        ("Discount %",         lambda r: r["pct"],               "pct",   11),
        ("Price (with code)",  lambda r: r["price"],             "money", 14),
        ("Price (no code)",    lambda r: r["orig"],              "money", 13),
        ("Savings €",          lambda r: r["savings"],           "money", 12),
        ("Campaign",           lambda r: r["section"],           "text",  35),
        ("Valid until",        lambda r: r["until"],             "text",  17),
        ("Category",           lambda r: r["category"],          "text",  25),
        ("Badges",             lambda r: r["badges"],            "text",  22),
        ("Description",        lambda r: r["desc"],              "text",  60),
        ("Product Link",       lambda r: (r["url"], r["url"]),   "link",  45),
    ]
    write_xlsx(fname, columns, rows)
    print("Saved", len(rows), "rows to", fname)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--conc", type=int, default=CONCURRENCY)
    ap.add_argument("--max-pages", type=int, default=MAX_PAGES, help="max stran na kampan")
    ap.add_argument("--all-campaigns", action="store_true", help="prejst vsetky kampane, nie len s 'kód' v popise")
    ap.add_argument("--headful", action="store_true")
    ap.add_argument("--shop", choices=sorted(SHOPS), default="andrea", help="andrea = andreashop.sk, tpd = tpd.sk")
    args = ap.parse_args()
    global BASE, AKCIE, SHOP_NAME
    BASE, SHOP_NAME = SHOPS[args.shop]
    AKCIE = BASE + "/akcie"
    print(f"Obchod: {SHOP_NAME} ({BASE})")
    t0 = time.time()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not args.headful)
        context = browser.new_context(user_agent=UA, locale="sk-SK")
        context.route("**/*", lambda route: route.abort()
                      if route.request.resource_type in BLOCK_RESOURCES else route.continue_())
        page = context.new_page()
        page.set_default_timeout(180000)
        resp = page.goto(AKCIE, wait_until="domcontentloaded", timeout=60000)

        def fetch(urls, mode):
            return page.evaluate(JS_FETCH, {"urls": urls, "conc": args.conc, "mode": mode})

        # 1) zoznam kampani
        first = fetch([{"key": 1, "url": AKCIE}], "campaigns")[0]
        if first["status"] != 200 or not first["items"]:
            with open(f"{args.shop}_debug_akcie.html", "w", encoding="utf-8") as f:
                f.write(page.content())
            print(f"Zoznam akcii sa nenacital (fetch {first['status']}, navigacia "
                  f"{resp.status if resp else None}, titul: {page.title()}). HTML: andrea_debug_akcie.html")
            browser.close()
            raise SystemExit(2)
        camps = list(first["items"])
        more = [{"key": n, "url": page_url(AKCIE, n)} for n in range(2, first["maxPage"] + 1)]
        for res in fetch(more, "campaigns"):
            camps += res["items"]
        seen, uniq = set(), []
        for c in camps:
            c["href"] = urllib.parse.urljoin(BASE, c["href"])
            if c["href"] not in seen:
                seen.add(c["href"])
                uniq.append(c)
        with_code = [c for c in uniq if args.all_campaigns or "kód" in (c["name"] + " " + c["desc"]).lower()]
        print(f"Kampani: {len(uniq)}, so zľavovým kódom: {len(with_code)}")
        for c in with_code:
            print(f"  - {c['name']}")

        # 2) produkty kampani - prva strana (zisti pocet stran), potom zvysok
        rows_all, failed = [], []
        by_key = {i: c for i, c in enumerate(with_code)}
        firsts = fetch([{"key": i, "url": c["href"]} for i, c in by_key.items()], "products")
        rest = []
        for res in firsts:
            c = by_key[res["key"]]
            if res["status"] != 200:
                failed.append(res["url"])
                continue
            rows_all += [to_row(c, it) for it in res["items"]]
            last = min(res.get("maxPage") or 1, args.max_pages)
            rest += [{"key": res["key"], "url": page_url(c["href"], n)} for n in range(2, last + 1)]
        print(f"Prve strany: {len(rows_all)} produktov, dalsich stran: {len(rest)}")
        for res in fetch(rest, "products"):
            if res["status"] != 200:
                failed.append(res["url"])
                continue
            rows_all += [to_row(by_key[res["key"]], it) for it in res["items"]]
        browser.close()

    # len produkty s kodom (pri --all-campaigns su tam aj ine)
    seen, rows = set(), []
    for r in rows_all:
        if r["code"] and r["url"] not in seen:
            seen.add(r["url"])
            rows.append(r)
    rows.sort(key=lambda x: (-x["pct"], -(x["price"] or 0)))

    save(rows, args.shop)
    export_shop(args.shop, SHOP_NAME, AKCIE, [{
        "section": r["section"], "category": r["category"], "brand": r["brand"],
        "title": r["title"], "url": r["url"], "price": r["price"], "orig": r["orig"],
        "pct": r["pct"], "savings": r["savings"], "code": r["code"],
        "badges": r["badges"], "img": r["img"], "desc": r["desc"],
    } for r in rows])

    print(f"Hotovo za {time.time() - t0:.0f}s | produktov s kodom: {len(rows)} (spolu nacitanych {len(rows_all)})")
    if failed:
        print("Nepodarilo sa nacitat:", failed[:20])
    if rows:
        t = rows[0]
        print(f"Top zlava: {t['title']} -{t['pct']}% ({fmt(t['price'])} € z {fmt(t['orig'])} €, kod {t['code']})")


if __name__ == "__main__":
    main()
