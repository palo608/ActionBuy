# Výpredaje

Prehľad zliav z viacerých e-shopov na jednom mieste. Statický web na GitHub Pages: dáta sú JSON súbory
v `docs/data/`, ktoré generujú Python scrapery. Filtrovanie a triedenie beží v prehliadači.

```
scrapers/                    scrapery (Playwright) + site_export.py (spoločný zápis pre web)
docs/                        web (GitHub Pages) – index.html, app.js, style.css
docs/data/shops.json         zoznam obchodov (manifest), aktualizuje sa automaticky
docs/data/<obchod>.json      produkty obchodu (1 riadok = 1 produkt)
docs/data/changes/           história zmien (nové, zmena ceny, zmiznuté)
.github/workflows/scrape.yml automatické spúšťanie + nasadenie webu
run_all.py                   spustí všetky scrapery, voliteľne commit + push
out/                         XLSX výstupy (nie sú v gite)
```

## Inštalácia

```
pip install -r requirements.txt
playwright install chromium
```

## Aktualizácia dát

```
python run_all.py            # všetky obchody
python run_all.py modivo     # len jeden
python run_all.py --push     # a rovno publikovať na web
python run_all.py --max-pages 2   # rýchly test
```

Každý scraper uloží XLSX do `out/` a JSON do `docs/data/`. Po pushnutí sa web zaktualizuje do pár minút.

## Automatické spúšťanie (GitHub Actions)

Workflow `.github/workflows/scrape.yml`:

- **2× denne** (5:17 a 17:17 v zime) spustí všetky scrapery v cloude, commitne zmeny v `docs/data` a nasadí web
- **ručne:** Actions → *Scrape a web* → *Run workflow*
  - `test` = len skúšobný beh, nič sa neuloží, výsledok (xlsx + JSON) je v *Artifacts*
  - `shops` = len vybrané obchody (`alza`, `modivo`, `alza modivo`)
  - `max_pages` = obmedzenie počtu strán (napr. `2` na rýchly test)
- **push do `docs/`** (zmena webu) = len nasadenie webu
- XLSX z každého behu sú 7 dní v *Artifacts* daného behu

Jednorazové nastavenie: **Settings → Pages → Build and deployment → Source: GitHub Actions**.
Na bezplatnom účte musí byť repozitár pri GitHub Pages **verejný**.

Rozvrh sa mení v `cron` vo workflowe (čas je v UTC).

## Ukladajú sa len zmeny

- `docs/data/<obchod>.json` má **jeden produkt na riadok** (zoradené podľa URL), takže commit obsahuje
  len zmenené produkty, nie celý súbor
- pri každom produkte sa sleduje `first_seen` (kedy pribudol), `prev_price` a `changed` (posledná zmena ceny);
  na webe filter **Zmeny** (nové / zlacnené za 24 h / 7 dní) a triedenie *Najnovšie* / *Najväčšie zlacnenie*
- `docs/data/changes/<obchod>.jsonl` = história, len pribúda: `new`, `price`, `removed`
- **ochrana:** ak beh vráti menej ako 50 % produktov oproti predošlému (blokovanie, výpadok),
  dáta obchodu sa neprepíšu a scraper skončí chybou (ostatné obchody sa uložia).
  Hranica sa dá zmeniť premennou `EXPORT_MIN_RATIO`.

Lokálny náhľad: `cd docs && python -m http.server 8000` a otvor http://localhost:8000
(cez `file://` to nepôjde, prehliadač neumožní načítať JSON).

## Pridanie nového obchodu

1. Vytvor `scrapers/<obchod>_scraper.py` (napr. podľa `modivo_scraper_fast.py`).
2. Na konci zavolaj:

   ```python
   from site_export import export_shop
   export_shop("idobchodu", "Názov obchodu", "https://obchod.sk", [
       {"section": "...", "category": "...", "brand": "...", "title": "...", "url": "...",
        "price": 19.99, "orig": 39.99, "pct": 50, "savings": 20.0,
        "code": "", "lowest": None, "lowest_pct": 0, "badges": "", "img": "https://...", "desc": ""},
       ...
   ])
   ```

   Polia, ktoré obchod nemá, môžeš vynechať. Celý zoznam je vo `FIELDS` v `scrapers/site_export.py`.
3. Pridaj riadok do `SCRAPERS` v `run_all.py`.

Na webe nič meniť netreba, nový obchod sa načíta podľa `shops.json`.

## Web

- Fulltext bez diakritiky (hľadá v názve, značke, kategórii, kóde aj v popise / parametroch)
- Filtre: obchod, sekcia, kategória, značka, min. % zľavy, cena od–do, min. úspora v €,
  len so zľavovým kódom, lacnejšie ako najnižšia cena za 30 dní
- Triedenie: % zľavy a potom cena / úspora, úspora €, cena, zľava oproti najnižšej cene, názov
- Karty alebo tabuľka; klik na zľavový kód ho skopíruje
- Stav filtrov je v URL, odkaz sa dá uložiť alebo poslať ďalej
