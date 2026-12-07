# vzorky.py - ulozi vzorky stranok (HTML + JSON odpovede API) pre pisanie novych scraperov.
# Spusta sa rovnako ako scrapery (Playwright, z tohto PC). Vysledok: out/vzorky/
#
#   py scrapers/vzorky.py                      # preddefinovane stranky nizsie
#   py scrapers/vzorky.py URL [URL ...]        # vlastne stranky
#   py scrapers/vzorky.py --follow URL ...     # + z kazdej stranky ulozi aj najdene odkazy na vypredaj/akcie
import json, os, re, sys, time, urllib.parse
from playwright.sync_api import sync_playwright

PAGES = [
    "https://www.nay.sk/nay-zlavy-04-86281",
    "https://www.nay.sk/nay-zlavy-04?page=2",
    "https://www.nay.sk/aktualne-akcie",
    "https://www.andreashop.sk/akcie",
    "https://www.andreashop.sk/vypredaj",
]

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "out", "vzorky")
SALE_HINT = re.compile(r"v[yý]predaj|zľav|zlav|akci|sale|outlet|black|friday|kup[oó]n|bomba|lacn|super.?cen|"
                       r"top.?cen|extra|letak|leták|posledn", re.I)
FOLLOW_MAX = 4

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36")


def slug(url):
    u = urllib.parse.urlsplit(url)
    s = (u.netloc.replace("www.", "") + u.path + ("_" + u.query if u.query else "")).strip("/")
    return re.sub(r"[^A-Za-z0-9._-]+", "_", s)[:80]


def main():
    args = sys.argv[1:]
    follow = "--follow" in args
    urls = [a for a in args if a != "--follow"] or PAGES
    queue = [(u, 0) for u in urls]
    done = set()
    os.makedirs(OUT, exist_ok=True)
    print(f"Vystup: {OUT}")
    index = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(user_agent=UA, locale="sk-SK")

        while queue:
            url, depth = queue.pop(0)
            if url in done:
                continue
            done.add(url)
            name = slug(url)
            apis = []

            def on_response(resp, apis=apis):
                try:
                    ct = resp.headers.get("content-type", "")
                    if "json" in ct and resp.request.resource_type in ("xhr", "fetch"):
                        body = resp.text()
                        if len(body) > 500:
                            apis.append((resp.request.method, resp.url, resp.status, body))
                except Exception:
                    pass

            page = context.new_page()
            page.on("response", on_response)
            print(f"== {url}")
            try:
                resp = page.goto(url, wait_until="domcontentloaded", timeout=45000)
                status = resp.status if resp else None
                try:
                    page.wait_for_load_state("networkidle", timeout=30000)
                except Exception:
                    pass
                # trochu poscrollovat, aby sa dotiahli lazy produkty
                for _ in range(6):
                    page.mouse.wheel(0, 2500)
                    page.wait_for_timeout(700)
                page.wait_for_timeout(2000)

                os.makedirs(OUT, exist_ok=True)   # pre istotu tesne pred zapisom
                html_file = f"{name}.html"
                with open(os.path.join(OUT, html_file), "w", encoding="utf-8") as f:
                    f.write(page.content())
                page.screenshot(path=os.path.join(OUT, f"{name}.png"), full_page=False)

                api_files = []
                for i, (method, aurl, astatus, body) in enumerate(apis[:40], 1):
                    fn = f"{name}_api{i:02d}.json"
                    with open(os.path.join(OUT, fn), "w", encoding="utf-8") as f:
                        f.write(body)
                    api_files.append({"file": fn, "method": method, "url": aurl, "status": astatus,
                                      "size": len(body)})
                if follow and depth == 0:
                    host = urllib.parse.urlsplit(page.url).netloc
                    found = []
                    for l in page.evaluate("""() => [...document.querySelectorAll('a[href]')]
                            .map(a => ({h: a.href, t: (a.textContent || '').replace(/\\s+/g, ' ').trim()}))"""):
                        u = urllib.parse.urlsplit(l["h"])
                        if u.netloc != host or not u.path.strip("/"):
                            continue
                        if SALE_HINT.search(u.path) or SALE_HINT.search(l["t"][:60]):
                            clean = urllib.parse.urlunsplit((u.scheme, u.netloc, u.path, u.query, ""))
                            if clean not in found and clean not in done:
                                found.append(clean)
                    print(f"   odkazy na vypredaj/akcie: {len(found)} -> ukladam prve {FOLLOW_MAX}")
                    for f_ in found[:FOLLOW_MAX]:
                        print(f"     + {f_}")
                        queue.append((f_, 1))
                    with open(os.path.join(OUT, f"{name}_links.txt"), "w", encoding="utf-8") as f:
                        f.write("\n".join(found))
                title = page.title()
                print(f"   HTTP {status} | titul: {title} | HTML {len(page.content())//1024} kB | API odpovedi: {len(apis)}")
                index.append({"url": url, "final_url": page.url, "status": status, "title": title,
                              "html": html_file, "api": api_files})
            except Exception as e:
                print(f"   CHYBA: {e}")
                index.append({"url": url, "error": str(e)[:300]})
            finally:
                page.close()

        browser.close()

    os.makedirs(OUT, exist_ok=True)
    with open(os.path.join(OUT, "index.json"), "w", encoding="utf-8") as f:
        json.dump(index, f, ensure_ascii=False, indent=1)
    print(f"\nHotovo. Zbal priecinok {OUT} do zipu a posli ho.")


if __name__ == "__main__":
    main()
