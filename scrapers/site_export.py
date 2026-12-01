# site_export.py - spolocny zapis dat pre web (docs/data)
#
# Kazdy obchod = jeden subor docs/data/<shop_id>.json v kompaktnom tvare
#   {"id", "name", "url", "updated", "fields": [...], "rows": [[...], ...]}
# a zaznam v docs/data/shops.json (manifest, z ktoreho web vie, co nacitat).
#
# Novy obchod: scraper zavola export_shop(...) so zoznamom dict-ov s klucmi z FIELDS
# (chybajuce kluce = prazdne). Na webe nic menit netreba.
import json, os
from datetime import datetime, timezone

FIELDS = [
    "section",     # sekcia v obchode (muzi, zeny, alza-dni...)
    "category",    # kategoria produktu (Notebook, Rolak...)
    "brand",       # znacka
    "title",       # plny nazov
    "url",         # odkaz na produkt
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
]

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_DIR = os.path.join(REPO_ROOT, "docs", "data")


def _clean(v):
    if isinstance(v, float):
        return round(v, 2)
    return "" if v is None else v


def export_shop(shop_id, name, url, items, out_dir=DEFAULT_DIR):
    os.makedirs(out_dir, exist_ok=True)
    updated = datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")

    rows = [[_clean(it.get(f)) for f in FIELDS] for it in items]
    data = {"id": shop_id, "name": name, "url": url, "updated": updated,
            "fields": FIELDS, "rows": rows}

    fname = f"{shop_id}.json"
    tmp = os.path.join(out_dir, fname + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
    os.replace(tmp, os.path.join(out_dir, fname))

    # manifest - nahradi zaznam obchodu, ostatne obchody necha
    mpath = os.path.join(out_dir, "shops.json")
    try:
        with open(mpath, encoding="utf-8") as f:
            manifest = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        manifest = []
    manifest = [m for m in manifest if m.get("id") != shop_id]
    manifest.append({"id": shop_id, "name": name, "url": url, "updated": updated,
                     "count": len(rows), "file": fname})
    manifest.sort(key=lambda m: m["name"].lower())
    with open(mpath, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=1)

    print(f"Web: {len(rows)} produktov -> docs/data/{fname}")
