// Výpredaje – statický prehliadač dát zo scraperov (docs/data/*.json)
// Bez knižníc a build kroku. Stav filtrov sa drží v URL (#...), takže sa dá zdieľať odkaz.
"use strict";

const PAGE_SIZE = 60;
const DATA_DIR = "data/";

const $ = s => document.querySelector(s);
const el = {
    q: $("#q"), shops: $("#shops"), sections: $("#sections"),
    category: $("#category"), categoryList: $("#categoryList"),
    brand: $("#brandIn"), brandList: $("#brandList"),
    minPct: $("#minPct"), minPctLabel: $("#minPctLabel"),
    priceMin: $("#priceMin"), priceMax: $("#priceMax"), minSave: $("#minSave"),
    onlyCode: $("#onlyCode"), belowLowest: $("#belowLowest"), changes: $("#changes"),
    isic: $("#isic"), onlyIsic: $("#onlyIsic"),
    exclIn: $("#exclIn"), exclAdd: $("#exclAdd"), exclList: $("#exclList"),
    sort: $("#sort"), results: $("#results"), pager: $("#pager"),
    count: $("#count"), stats: $("#stats"), updated: $("#updated"),
};

let ITEMS = [];          // vsetky produkty zo vsetkych obchodov
let SHOPS = [];          // manifest
let view = "cards";
let page = 1;
let filtered = [];
let isicOn = false;
let excluded = [];       // skryte kategorie (povodny text, porovnava sa cez fold)      // ceny pre ISIC/ITIC zakaznika (ISIC + kod spolu)

// ---------- pomocne ----------
const fold = s => (s || "").toString().normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
const esc = s => (s == null ? "" : String(s)).replace(/[&<>"']/g,
    c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"}[c]));
const safeUrl = u => /^https?:\/\//i.test(u || "") ? u : "";
const eur = n => (n === "" || n == null || isNaN(n)) ? "" :
    Number(n).toLocaleString("sk-SK", {minimumFractionDigits: 2, maximumFractionDigits: 2}) + " €";
const num = v => { const n = parseFloat(String(v).replace(",", ".")); return isNaN(n) ? null : n; };

function toast(msg){
    const t = $("#toast"); t.textContent = msg; t.classList.add("show");
    clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.remove("show"), 1600);
}
function debounce(fn, ms){ let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; }

// ---------- nacitanie dat ----------
async function load(){
    try {
        SHOPS = await (await fetch(DATA_DIR + "shops.json", {cache: "no-cache"})).json();
    } catch (e) {
        el.stats.textContent = "Nepodarilo sa načítať data/shops.json";
        return;
    }
    let done = 0;
    el.stats.textContent = `Načítavam 0/${SHOPS.length} obchodov…`;

    const parts = await Promise.all(SHOPS.map(async s => {
        try {
            const v = encodeURIComponent(s.updated || "");
            const d = await (await fetch(DATA_DIR + s.file + "?v=" + v)).json();
            const idx = Object.fromEntries(d.fields.map((f, i) => [f, i]));
            const g = (r, f) => idx[f] === undefined ? "" : r[idx[f]];
            const out = d.rows.map(r => {
                const it = {
                    shop: s.id, shopName: s.name,
                    section: g(r, "section"), category: g(r, "category"), brand: g(r, "brand"),
                    title: g(r, "title"), url: g(r, "url"),
                    price: num(g(r, "price")), orig: num(g(r, "orig")), pct: +g(r, "pct") || 0,
                    savings: num(g(r, "savings")), code: g(r, "code"),
                    lowest: num(g(r, "lowest")), lowestPct: +g(r, "lowest_pct") || 0,
                    badges: g(r, "badges"), img: g(r, "img"), desc: g(r, "desc"),
                    isic: g(r, "isic"),
                    firstSeen: Date.parse(g(r, "first_seen")) || 0,
                    prevPrice: num(g(r, "prev_price")),
                    changed: Date.parse(g(r, "changed")) || 0,
                };
                // bezna cena + ISIC cena (ak ju produkt ma); prepina sa cez setIsic()
                it.base = {price: it.price, orig: it.orig, pct: it.pct, savings: it.savings};
                const pi = num(g(r, "price_isic"));
                it.isicV = pi == null ? null : {price: pi, orig: num(g(r, "orig_isic")),
                    pct: +g(r, "pct_isic") || 0, savings: num(g(r, "savings_isic"))};
                // zlacnenie = posledna zmena ceny smerom nadol (vzdy z beznej ceny)
                it.drop = (it.prevPrice != null && it.price != null && it.prevPrice > it.price)
                    ? Math.round((it.prevPrice - it.price) * 100) / 100 : 0;
                it._s = fold([it.title, it.brand, it.category, it.section, it.code, it.desc].join(" "));
                return it;
            });
            el.stats.textContent = `Načítavam ${++done}/${SHOPS.length} obchodov…`;
            return out;
        } catch (e) {
            console.error("Chyba pri", s.file, e);
            s.error = true;
            return [];
        }
    }));
    ITEMS = parts.flat();

    const ok = SHOPS.filter(s => !s.error).length;
    el.stats.textContent = `${ITEMS.length.toLocaleString("sk-SK")} produktov z ${ok} obchodov`;
    el.updated.innerHTML = "<b>Aktualizované</b><br>" + SHOPS.map(s =>
        `${esc(s.name)}: ${s.error ? "chyba načítania" : esc(new Date(s.updated).toLocaleString("sk-SK"))}`
    ).join("<br>");

    readHash();
    setIsic(el.isic.checked);
    buildShopChecks();
    refreshFacets();
    apply();
}

// ---------- ISIC ----------
// Zapnute: produkty s ISIC cenou maju cenu/zlavu/usporu ako ISIC zakaznik (ISIC + kod),
// takze filtre aj radenie idu podla celkovej vyhody.
function setIsic(on){
    isicOn = !!on;
    for (const it of ITEMS) Object.assign(it, isicOn && it.isicV ? it.isicV : it.base);
    try { localStorage.setItem("isic", isicOn ? "1" : ""); } catch (e) {}
}

// ---------- skryte kategorie ----------
function saveExcl(){ try { localStorage.setItem("excl", JSON.stringify(excluded)); } catch (e) {} }
function renderExcl(){
    el.exclList.innerHTML = excluded.map((c, k) =>
        `<span class="chip">${esc(c)}<button type="button" data-k="${k}" title="Zobraziť znova">×</button></span>`).join("");
}
function addExcl(val){
    const v = (typeof val === "string" ? val : el.exclIn.value).trim();
    if (typeof val !== "string") el.exclIn.value = "";
    if (!v || excluded.some(c => fold(c) === fold(v))) return;
    excluded.push(v); saveExcl(); renderExcl(); apply(true);
    toast(`Kategória „${v}“ skrytá`);
}
// tlacidlo pri produkte
const hideBtn = i => i.category
    ? `<button type="button" class="hide-cat" data-cat="${esc(i.category)}" title="Skryť kategóriu „${esc(i.category)}“">⊘ skryť</button>` : "";

// ---------- fasety ----------
function checked(container){
    return [...container.querySelectorAll("input:checked")].map(i => i.value);
}
function checkList(container, entries, selected){
    container.innerHTML = entries.map(([v, label, n]) =>
        `<label><input type="checkbox" value="${esc(v)}" ${selected.includes(v) ? "checked" : ""}>` +
        `<span>${esc(label)}</span><span class="n">${n.toLocaleString("sk-SK")}</span></label>`).join("");
}
function countBy(arr, key){
    const m = new Map();
    for (const it of arr) { const k = it[key]; if (k) for (const p of String(k).split(", ")) m.set(p, (m.get(p) || 0) + 1); }
    return [...m.entries()].sort((a, b) => b[1] - a[1]);
}

let state = {};   // nacitany stav z URL pred vytvorenim checkboxov

function buildShopChecks(){
    const counts = Object.fromEntries(countBy(ITEMS, "shop"));
    checkList(el.shops, SHOPS.filter(s => !s.error).map(s => [s.id, s.name, counts[s.id] || 0]), state.shops || []);
}

// sekcie, kategorie a znacky sa ratia z produktov vybranych obchodov
function refreshFacets(){
    const shops = checked(el.shops);
    const base = shops.length ? ITEMS.filter(i => shops.includes(i.shop)) : ITEMS;

    const prevSec = state.sections || checked(el.sections);
    checkList(el.sections, countBy(base, "section").map(([v, n]) => [v, v, n]), prevSec);
    state.sections = null;

    const secs = checked(el.sections);
    const base2 = secs.length ? base.filter(i => String(i.section).split(", ").some(s => secs.includes(s))) : base;
    el.categoryList.innerHTML = countBy(base2, "category").slice(0, 3000)
        .map(([v, n]) => `<option value="${esc(v)}">${n}</option>`).join("");
    el.brandList.innerHTML = countBy(base2, "brand").slice(0, 3000)
        .map(([v, n]) => `<option value="${esc(v)}">${n}</option>`).join("");
}

// ---------- filtrovanie ----------
function apply(keepPage){
    const q = fold(el.q.value).split(/\s+/).filter(Boolean);
    const shops = checked(el.shops);
    const secs = checked(el.sections);
    const cat = fold(el.category.value.trim());
    const brand = fold(el.brand.value.trim());
    const minPct = +el.minPct.value;
    const pMin = num(el.priceMin.value), pMax = num(el.priceMax.value), minSave = num(el.minSave.value);
    const onlyCode = el.onlyCode.checked, belowLowest = el.belowLowest.checked, onlyIsic = el.onlyIsic.checked;
    const ch = el.changes.value;
    const excl = new Set(excluded.map(fold));
    const since = Date.now() - (ch.endsWith("1") ? 1 : 7) * 864e5;

    el.minPctLabel.textContent = minPct + " %";

    filtered = ITEMS.filter(i => {
        if (shops.length && !shops.includes(i.shop)) return false;
        if (secs.length && !String(i.section).split(", ").some(s => secs.includes(s))) return false;
        if (i.pct < minPct) return false;
        if (pMin != null && (i.price == null || i.price < pMin)) return false;
        if (pMax != null && (i.price == null || i.price > pMax)) return false;
        if (minSave != null && (i.savings == null || i.savings < minSave)) return false;
        if (onlyCode && !i.code) return false;
        if (onlyIsic && !i.isicV) return false;
        if (ch.startsWith("new") && !(i.firstSeen >= since)) return false;
        if (ch.startsWith("cheaper") && !(i.drop > 0 && i.changed >= since)) return false;
        if (belowLowest && !(i.lowest != null && i.price != null && i.price < i.lowest)) return false;
        if (cat && fold(i.category) !== cat) return false;
        if (excl.size && excl.has(fold(i.category))) return false;
        if (brand && fold(i.brand) !== brand) return false;
        for (const w of q) if (!i._s.includes(w)) return false;
        return true;
    });

    sortItems(filtered, el.sort.value);
    if (!keepPage) page = 1;
    writeHash();
    render();
}

function sortItems(arr, how){
    const P = x => x.price ?? -1, S = x => x.savings ?? -1;
    const cmp = {
        pct_price:  (a, b) => b.pct - a.pct || P(b) - P(a),
        pct_save:   (a, b) => b.pct - a.pct || S(b) - S(a),
        save:       (a, b) => S(b) - S(a) || b.pct - a.pct,
        price_asc:  (a, b) => (a.price ?? 1e12) - (b.price ?? 1e12),
        price_desc: (a, b) => P(b) - P(a),
        lowest:     (a, b) => b.lowestPct - a.lowestPct || b.pct - a.pct,
        newest:     (a, b) => b.firstSeen - a.firstSeen || b.pct - a.pct,
        drop:       (a, b) => b.drop - a.drop || b.pct - a.pct,
        title:      (a, b) => String(a.title).localeCompare(String(b.title), "sk"),
    }[how] || ((a, b) => b.pct - a.pct);
    arr.sort(cmp);
}

// ---------- vykreslenie ----------
function render(){
    const total = filtered.length;
    const pages = Math.max(1, Math.ceil(total / PAGE_SIZE));
    page = Math.min(page, pages);
    const slice = filtered.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);

    el.count.textContent = `${total.toLocaleString("sk-SK")} produktov`;

    if (!total) {
        el.results.innerHTML = `<div class="empty">Nič sa nenašlo. Skús zmierniť filtre.</div>`;
    } else if (view === "table") {
        el.results.innerHTML = renderTable(slice);
    } else {
        el.results.innerHTML = `<div class="grid">${slice.map(renderCard).join("")}</div>`;
    }
    renderPager(pages);
}

function isicHtml(i){
    if (!i.isicV) return "";
    const other = isicOn ? `bez ISIC ${eur(i.base.price)}` : `s ISIC ${eur(i.isicV.price)}`;
    return `<div class="isic"><span class="tag isic-t">${esc(i.isic || "ISIC")}</span> <span class="muted">${other}</span></div>`;
}

function codeHtml(i){
    return i.code ? `<span class="code" data-code="${esc(i.code)}" title="Kliknutím skopíruješ">${esc(i.code)}</span>` : "";
}

const WEEK = 7 * 864e5;
function isNew(i){ return i.firstSeen && Date.now() - i.firstSeen < WEEK; }
function changeHtml(i){
    const parts = [];
    if (isNew(i)) parts.push(`<span class="tag new">Nové ${esc(new Date(i.firstSeen).toLocaleDateString("sk-SK"))}</span>`);
    if (i.drop > 0 && Date.now() - i.changed < WEEK)
        parts.push(`<span class="tag drop">Zlacnené z ${eur(i.prevPrice)}</span>`);
    return parts.length ? `<div class="tags">${parts.join("")}</div>` : "";
}

function renderCard(i){
    const url = safeUrl(i.url), img = safeUrl(i.img);
    const ph = img
        ? `<img src="${esc(img)}" alt="" loading="lazy" referrerpolicy="no-referrer">`
        : `<div class="noimg">${esc(i.category || i.shopName)}</div>`;
    const lowest = i.lowest != null
        ? `<div class="low">Najnižšia za 30 dní: ${eur(i.lowest)}${i.lowestPct ? ` (−${i.lowestPct} %)` : ""}</div>` : "";
    return `<article class="card">
        <a class="ph${img ? "" : " ph-none"}" href="${esc(url)}" target="_blank" rel="noopener">${ph}
            ${i.pct ? `<span class="pct">−${i.pct} %</span>` : ""}
            <span class="shop">${esc(i.shopName)}</span>
        </a>
        <div class="body">
            <div class="meta">${[i.brand, i.category, i.section].filter(Boolean).map(esc).join(" · ")}</div>
            <div class="title"><a href="${esc(url)}" target="_blank" rel="noopener">${esc(i.title)}</a></div>
            ${codeHtml(i)}
            ${isicHtml(i)}
            <div class="prices">
                <span class="price">${eur(i.price)}</span>
                ${i.orig ? `<span class="orig">${eur(i.orig)}</span>` : ""}
            </div>
            ${i.savings ? `<div class="save">Ušetríš ${eur(i.savings)}</div>` : ""}
            ${changeHtml(i)}
            ${lowest}
        </div>
        ${hideBtn(i)}
    </article>`;
}

function renderTable(rows){
    return `<table class="tbl"><thead><tr>
        <th class="hide-m"></th><th>Produkt</th><th class="hide-m">Obchod</th><th class="hide-m">Kategória</th>
        <th class="num">Zľava</th><th class="num">Cena</th><th class="num hide-m">Pôvodne</th>
        <th class="num">Úspora</th><th class="num hide-m">Najnižšia 30 d</th><th class="hide-m">Kód</th><th></th>
    </tr></thead><tbody>${rows.map(i => {
        const url = safeUrl(i.url), img = safeUrl(i.img);
        return `<tr>
            <td class="hide-m">${img ? `<img src="${esc(img)}" alt="" loading="lazy" referrerpolicy="no-referrer">` : ""}</td>
            <td><a href="${esc(url)}" target="_blank" rel="noopener">${esc(i.title)}</a>
                ${i.brand ? `<div class="muted">${esc(i.brand)}</div>` : ""}${changeHtml(i)}</td>
            <td class="hide-m">${esc(i.shopName)}<div class="muted">${esc(i.section)}</div></td>
            <td class="hide-m">${esc(i.category)}</td>
            <td class="num pct-c">${i.pct ? "−" + i.pct + " %" : ""}</td>
            <td class="num"><b>${eur(i.price)}</b>${isicHtml(i)}</td>
            <td class="num hide-m orig">${eur(i.orig)}</td>
            <td class="num save">${eur(i.savings)}</td>
            <td class="num hide-m">${eur(i.lowest)}</td>
            <td class="hide-m">${codeHtml(i)}</td>
            <td class="hide-col">${hideBtn(i)}</td>
        </tr>`;
    }).join("")}</tbody></table>`;
}

function renderPager(pages){
    if (pages <= 1) { el.pager.innerHTML = ""; return; }
    const nums = new Set([1, pages, page - 2, page - 1, page, page + 1, page + 2]);
    const list = [...nums].filter(n => n >= 1 && n <= pages).sort((a, b) => a - b);
    let html = `<button data-p="${page - 1}" ${page === 1 ? "disabled" : ""}>‹</button>`;
    let prev = 0;
    for (const n of list) {
        if (n - prev > 1) html += `<button disabled>…</button>`;
        html += `<button data-p="${n}" class="${n === page ? "on" : ""}">${n}</button>`;
        prev = n;
    }
    html += `<button data-p="${page + 1}" ${page === pages ? "disabled" : ""}>›</button>`;
    el.pager.innerHTML = html;
}

// ---------- stav v URL ----------
function writeHash(){
    const p = new URLSearchParams();
    const set = (k, v) => { if (v !== "" && v != null && !(Array.isArray(v) && !v.length)) p.set(k, Array.isArray(v) ? v.join("|") : v); };
    set("q", el.q.value.trim());
    set("shop", checked(el.shops));
    set("sec", checked(el.sections));
    set("cat", el.category.value.trim());
    set("brand", el.brand.value.trim());
    if (+el.minPct.value) set("pct", el.minPct.value);
    set("pmin", el.priceMin.value); set("pmax", el.priceMax.value); set("save", el.minSave.value);
    if (el.onlyCode.checked) set("code", "1");
    if (el.belowLowest.checked) set("low", "1");
    if (el.isic.checked) set("isic", "1");
    if (el.onlyIsic.checked) set("isiconly", "1");
    set("excl", excluded);
    set("ch", el.changes.value);
    if (el.sort.value !== "pct_price") set("sort", el.sort.value);
    if (view !== "cards") set("view", view);
    if (page > 1) set("p", page);
    const h = p.toString();
    history.replaceState(null, "", h ? "#" + h : location.pathname + location.search);
}

function readHash(){
    const p = new URLSearchParams(location.hash.slice(1));
    const arr = k => (p.get(k) || "").split("|").filter(Boolean);
    el.q.value = p.get("q") || "";
    state.shops = arr("shop");
    state.sections = arr("sec");
    el.category.value = p.get("cat") || "";
    el.brand.value = p.get("brand") || "";
    el.minPct.value = p.get("pct") || 0;
    el.priceMin.value = p.get("pmin") || ""; el.priceMax.value = p.get("pmax") || "";
    el.minSave.value = p.get("save") || "";
    el.onlyCode.checked = p.get("code") === "1";
    el.belowLowest.checked = p.get("low") === "1";
    let mem = ""; try { mem = localStorage.getItem("isic") || ""; } catch (e) {}
    el.isic.checked = p.has("isic") ? p.get("isic") === "1" : mem === "1";
    el.onlyIsic.checked = p.get("isiconly") === "1";
    if (p.has("excl")) excluded = arr("excl");
    else { try { excluded = JSON.parse(localStorage.getItem("excl") || "[]"); } catch (e) { excluded = []; } }
    renderExcl();
    el.changes.value = p.get("ch") || "";
    el.sort.value = p.get("sort") || "pct_price";
    setView(p.get("view") || "cards", true);
    page = +p.get("p") || 1;
}

function setView(v, silent){
    view = v === "table" ? "table" : "cards";
    document.querySelectorAll(".seg button").forEach(b => b.classList.toggle("on", b.dataset.view === view));
    if (!silent) { writeHash(); render(); }
}

// ---------- udalosti ----------
const applyDebounced = debounce(() => apply(), 200);
el.q.addEventListener("input", applyDebounced);
[el.category, el.brand, el.priceMin, el.priceMax, el.minSave].forEach(x => x.addEventListener("input", applyDebounced));
el.minPct.addEventListener("input", () => { el.minPctLabel.textContent = el.minPct.value + " %"; applyDebounced(); });
[el.onlyCode, el.belowLowest, el.onlyIsic, el.changes, el.sort].forEach(x => x.addEventListener("change", () => apply()));
el.exclAdd.addEventListener("click", () => addExcl());
el.exclIn.addEventListener("keydown", e => { if (e.key === "Enter") { e.preventDefault(); addExcl(); } });
el.exclList.addEventListener("click", e => {
    const b = e.target.closest("button[data-k]");
    if (!b) return;
    excluded.splice(+b.dataset.k, 1); saveExcl(); renderExcl(); apply();
});
el.isic.addEventListener("change", () => { setIsic(el.isic.checked); apply(); });
el.shops.addEventListener("change", () => { refreshFacets(); apply(); });
el.sections.addEventListener("change", () => { refreshFacets(); apply(); });

document.querySelectorAll(".seg button").forEach(b => b.addEventListener("click", () => setView(b.dataset.view)));

el.pager.addEventListener("click", e => {
    const b = e.target.closest("button[data-p]");
    if (!b || b.disabled) return;
    page = +b.dataset.p; writeHash(); render();
    window.scrollTo({top: 0, behavior: "smooth"});
});

el.results.addEventListener("click", e => {
    const h = e.target.closest(".hide-cat");
    if (h) { addExcl(h.dataset.cat); return; }
    const c = e.target.closest(".code");
    if (!c) return;
    navigator.clipboard?.writeText(c.dataset.code).then(() => toast(`Kód ${c.dataset.code} skopírovaný`));
});

$("#reset").addEventListener("click", () => {
    history.replaceState(null, "", location.pathname + location.search);
    state = {}; readHash();
    el.shops.querySelectorAll("input").forEach(i => i.checked = false);
    el.sections.querySelectorAll("input").forEach(i => i.checked = false);
    refreshFacets(); apply();
});

$("#toggleFilters").addEventListener("click", () => $("#filters").classList.toggle("open"));

load();
