# site_export.py - spolocny zapis dat pre web (docs/data)
#
# Kazdy obchod = docs/data/<shop_id>.json:
#   {"id", "name", "url", "updated", "fields": [...], "rows": [
#   [...],            <- jeden produkt na riadok, zoradene podla URL
#   [...]]}
# Vdaka riadku na produkt git ulozi pri dalsom behu len zmenene produkty (nie cely subor).
#
# Navyse:
#   - first_seen / prev_price / changed - sleduje sa oproti predchadzajucemu suboru
#   - docs/data/changes/<shop_id>.jsonl - pribudaju len zmeny (novy, zmena ceny, zmizol)
#   - ochrana: ak novy beh vrati vyrazne menej produktov ako predtym (blokovanie, chyba),
#     data sa neprepisu a skript skonci chybou
#
# Novy obchod: scraper zavola export_shop(...) so zoznamom dict-ov s klucmi z FIELDS
# (chybajuce kluce = prazdne). Na webe nic menit netreba.
import json, os, sys
from datetime import datetime, timezone

FIELDS = [
    "section",     # sekcia v obchode (muzi, zeny, alza-dni...)
    "category",    # kategoria produktu (Notebook, Rolak...)
    "brand",       # znacka
    "title",       # plny nazov
    "url",         # odkaz na produkt (kluc produktu)
    "price",       # aktualna cena (po zlave / po kode) - cislo
    "orig",        # povodna / bezna cena - cislo
    "pct",         # zlava v % (int)
    "savings",     # uspora v € - cislo
    "code",        # zlavovy kod (ak treba)
    "lowest",      # najnizsia cena za 30 dni (omnibus) - cislo
    "lowest_pct",  # zlava oproti najnizsej cene
    "badges",      # stitky obchodu
    "img",         # URL obrazka
    "desc",        # popis / parametre (pouziva sa na vyhladavanie)
    # --- cena pre clenstvo (ISIC/ITIC...) - volitelne; price/orig/pct/savings su pre beznych ---
    "isic",        # stitok, napr. "ISIC Zľava -4 %"; prazdne = produkt nema ISIC cenu
    "price_isic",  # cena, ktoru plati ISIC zakaznik (vratane kodu)
    "orig_isic",   # cena, od ktorej sa rata ISIC uspora (bezna cena bez ISIC aj kodu)
    "pct_isic",    # celkova zlava ISIC + kod v %
    "savings_isic",# celkova uspora ISIC + kod v €
    # --- doplna export_shop, scraper ich neposiela ---
    "first_seen",  # kedy sa produkt prvy raz objavil (prazdne = bol uz pri prvom behu)
    "prev_price",  # predchadzajuca cena, ak sa zmenila
    "changed",     # kedy sa naposledy zmenila cena
]
TRACKED = ("first_seen", "prev_price", "changed")

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# EXPORT_DIR = iny priecinok (napr. testovaci beh v GitHub Actions, aby neprepisal ostre data)
DEFAULT_DIR = os.environ.get("EXPORT_DIR") or os.path.join(REPO_ROOT, "docs", "data")

# novy beh musi mat aspon tolko produktov ako predosly (pomer), inak sa neulozi
MIN_RATIO = float(os.environ.get("EXPORT_MIN_RATIO", "0.5"))


def _clean(v):
    if isinstance(v, float):
        return round(v, 2)
    return "" if v is None else v


def _num(v):
    try:
        return round(float(v), 2)
    except (TypeError, ValueError):
        return None


def _load_prev(path):
    """Predosly export -> {url: dict}. Zvlada aj starsi format bez sledovanych poli."""
    try:
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return None
    fields = d.get("fields", [])
    out = {}
    for r in d.get("rows", []):
        it = dict(zip(fields, r))
        if it.get("url"):
            out[it["url"]] = it
    return out


def _write_rows(path, header, rows):
    """JSON s jednym produktom na riadok (git-friendly diff)."""
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as f:
        head = json.dumps(header, ensure_ascii=False, separators=(",", ":"))
        f.write(head[:-1] + ',"rows":[\n')
        f.write(",\n".join(json.dumps(r, ensure_ascii=False, separators=(",", ":")) for r in rows))
        f.write("\n]}\n")
    os.replace(tmp, path)


def export_shop(shop_id, name, url, items, out_dir=DEFAULT_DIR, min_ratio=MIN_RATIO):
    os.makedirs(out_dir, exist_ok=True)
    now = datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")
    fname = f"{shop_id}.json"
    fpath = os.path.join(out_dir, fname)

    # deduplikacia podla URL (posledny vyhrava), produkty bez URL sa preskocia
    cur = {}
    for it in items:
        if it.get("url"):
            cur[it["url"]] = it

    prev = _load_prev(fpath)

    # ochrana pred prazdnym / ciastocnym behom
    if prev and len(cur) < len(prev) * min_ratio:
        print(f"Web: {shop_id} vratil {len(cur)} produktov, predtym {len(prev)} "
              f"(< {min_ratio:.0%}). Data sa NEPREPISUJU.", file=sys.stderr)
        raise SystemExit(3)

    events = []
    rows = []
    for u in sorted(cur):
        it = dict(cur[u])
        p = prev.get(u) if prev else None
        price = _num(it.get("price"))
        if p is None:
            # prvy beh (bez predosleho suboru) = nevieme, co je nove
            it["first_seen"] = now if prev is not None else ""
            it["prev_price"], it["changed"] = "", ""
            if prev is not None:
                events.append({"type": "new", "url": u, "title": it.get("title", ""), "price": price})
        else:
            it["first_seen"] = p.get("first_seen", "")
            old = _num(p.get("price"))
            if price is not None and old is not None and abs(price - old) >= 0.01:
                it["prev_price"], it["changed"] = old, now
                events.append({"type": "price", "url": u, "title": it.get("title", ""),
                               "price": price, "prev": old})
            else:
                it["prev_price"], it["changed"] = p.get("prev_price", ""), p.get("changed", "")
        rows.append([_clean(it.get(f)) for f in FIELDS])

    if prev:
        for u in sorted(set(prev) - set(cur)):
            events.append({"type": "removed", "url": u, "title": prev[u].get("title", ""),
                           "price": _num(prev[u].get("price"))})

    _write_rows(fpath, {"id": shop_id, "name": name, "url": url, "updated": now, "fields": FIELDS}, rows)

    # log zmien - len pribuda
    if events:
        cdir = os.path.join(out_dir, "changes")
        os.makedirs(cdir, exist_ok=True)
        with open(os.path.join(cdir, f"{shop_id}.jsonl"), "a", encoding="utf-8", newline="\n") as f:
            for e in events:
                f.write(json.dumps({"t": now, **e}, ensure_ascii=False, separators=(",", ":")) + "\n")

    rebuild_manifest(out_dir)

    n = {k: sum(1 for e in events if e["type"] == k) for k in ("new", "price", "removed")}
    print(f"Web: {len(rows)} produktov -> docs/data/{fname} "
          f"(nove {n['new']}, zmena ceny {n['price']}, zmizlo {n['removed']})")


def rebuild_manifest(out_dir=DEFAULT_DIR):
    """shops.json sa vzdy vytvori nanovo zo suborov obchodov v out_dir.
    Vdaka tomu nevznika git konflikt, ked data pushuje viac strojov (GitHub + lokalne PC)."""
    manifest = []
    for fn in sorted(os.listdir(out_dir)):
        if not fn.endswith(".json") or fn == "shops.json":
            continue
        try:
            with open(os.path.join(out_dir, fn), encoding="utf-8") as f:
                d = json.load(f)
        except (OSError, json.JSONDecodeError) as e:
            print(f"Manifest: preskakujem {fn} ({e})", file=sys.stderr)
            continue
        if not d.get("id"):
            continue
        manifest.append({"id": d["id"], "name": d.get("name", d["id"]), "url": d.get("url", ""),
                         "updated": d.get("updated", ""), "count": len(d.get("rows", [])), "file": fn})
    manifest.sort(key=lambda m: m["name"].lower())
    with open(os.path.join(out_dir, "shops.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=1)
        f.write("\n")
    return manifest


if __name__ == "__main__":
    # python scrapers/site_export.py --manifest   -> len pregeneruje docs/data/shops.json
    if "--manifest" in sys.argv:
        for m in rebuild_manifest():
            print(f"{m['id']:10s} {m['count']:7d}  {m['updated']}")
