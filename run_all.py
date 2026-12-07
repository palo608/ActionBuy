# run_all.py - spusti vsetky scrapery a (volitelne) publikuje data na GitHub Pages
#
#   python run_all.py                 # vsetky scrapery z SCRAPERS
#   python run_all.py alza            # len vybrane (podla kluca v SCRAPERS)
#   python run_all.py --push          # po dobehnuti commit + push docs/data
#   python run_all.py --max-pages 2   # rychly test (2 strany na obchod/sekciu)
#
# XLSX vystupy sa ukladaju do priecinka out/ (nie su v gite), JSON pre web do docs/data/.
import argparse, os, subprocess, sys, time
from datetime import datetime

ROOT = os.path.dirname(os.path.abspath(__file__))

# novy obchod = novy riadok: kluc -> (skript, extra argumenty)
SCRAPERS = {
    "alza":   ("scrapers/alza_dni_scraper_fast.py", []),
    "modivo": ("scrapers/modivo_scraper_fast.py",   []),
    "eobuv":  ("scrapers/modivo_scraper_fast.py",   ["--shop", "eobuv"]),
    "planeo": ("scrapers/planeo_scraper.py",        []),
    "nay":    ("scrapers/nay_scraper.py",           []),
    "tpd":    ("scrapers/andrea_scraper.py",        ["--shop", "tpd"]),
}


def run(cmd, **kw):
    print("$", " ".join(cmd), flush=True)
    return subprocess.run(cmd, **kw).returncode


def publish(ok):
    """Commit + push docs/data tak, aby nekolidoval s botom na GitHube (a naopak).
    shops.json sa vzdy zahodi a vytvori nanovo zo suborov obchodov -> ziadny konflikt."""
    sys.path.insert(0, os.path.join(ROOT, "scrapers"))
    from site_export import rebuild_manifest, DEFAULT_DIR

    git = lambda *a: run(["git", *a], cwd=ROOT)
    manifest = os.path.join("docs", "data", "shops.json")
    msg = f"data: {', '.join(ok)} {datetime.now():%Y-%m-%d %H:%M}"

    for attempt in range(1, 4):
        git("checkout", "--", manifest)                     # lokalna verzia manifestu nie je potrebna
        if git("pull", "--rebase", "--autostash") != 0:
            print("git pull zlyhal - vyries rucne (git status) a spusti znova.")
            return False
        rebuild_manifest(DEFAULT_DIR)
        git("add", "docs/data")
        if git("diff", "--cached", "--quiet") == 0:
            print("Data sa nezmenili, nic na commit.")
            return True
        if git("commit", "-m", msg) != 0:
            return False
        if git("push") == 0:
            return True
        # niekto (bot) medzitym pushol -> vratit commit a skusit znova
        print(f"Push odmietnuty (pokus {attempt}/3), opakujem...")
        git("reset", "--soft", "HEAD~1")
        git("reset", "-q", "docs/data")
        time.sleep(5)
    return False


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("only", nargs="*", help="len tieto scrapery (napr. alza modivo)")
    ap.add_argument("--push", action="store_true", help="commit + push docs/data po dobehnuti")
    ap.add_argument("--max-pages", type=int, help="max stran na obchod/sekciu (test)")
    args = ap.parse_args()

    names = args.only or list(SCRAPERS)
    unknown = [n for n in names if n not in SCRAPERS]
    if unknown:
        sys.exit(f"Nezname scrapery: {unknown}. Dostupne: {list(SCRAPERS)}")

    out_dir = os.path.join(ROOT, "out")
    os.makedirs(out_dir, exist_ok=True)

    results = {}
    for n in names:
        script, extra = SCRAPERS[n]
        t = time.time()
        print(f"\n===== {n} =====", flush=True)
        cmd = [sys.executable, os.path.join(ROOT, script), *extra]
        if args.max_pages:
            cmd += ["--max-pages", str(args.max_pages)]
        rc = run(cmd, cwd=out_dir)
        results[n] = (rc, time.time() - t)

    print("\n===== suhrn =====")
    for n, (rc, sec) in results.items():
        print(f"{n:10s} {'OK' if rc == 0 else f'CHYBA ({rc})':10s} {sec:6.0f}s")

    if args.push:
        ok = [n for n, (rc, _) in results.items() if rc == 0]
        if not ok:
            sys.exit("Ziadny scraper neprebehol uspesne, nic nepushujem.")
        if not publish(ok):
            sys.exit("Push sa nepodaril - pozri vypis vyssie.")

    if any(rc for rc, _ in results.values()):
        sys.exit(1)


if __name__ == "__main__":
    main()
