// What's Cooking with Brian – shared cooking checklist PWA.
// Source file. The build step bundles this into ../app.js (see build.mjs).

import XLSX from 'xlsx/dist/xlsx.mini.min.js';
import { WHATS_NEW } from './whatsnew.js';
import { initializeApp } from 'firebase/app';
import {
  initializeAuth, indexedDBLocalPersistence, browserLocalPersistence,
  signInWithEmailAndPassword, sendPasswordResetEmail, onAuthStateChanged, signOut, connectAuthEmulator,
} from 'firebase/auth';
import {
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager, terminate, clearIndexedDbPersistence,
  collection, doc, onSnapshot, getDoc, setDoc, deleteDoc, deleteField, FieldPath, serverTimestamp, connectFirestoreEmulator,
} from 'firebase/firestore';

const APP_NAME = "What's Cooking with Brian";

// ---------------------------------------------------------------- helpers
const $ = (s, r = document) => r.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const norm = (v) => (v == null ? '' : String(v).replace(/\s+/g, ' ').trim());
const slug = (s) => norm(s).toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'x';
const ls = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* storage full or blocked */ } },
};
// Color themes: chosen per phone in Settings (stored on the phone only). index.html applies it before the page draws.
const THEMES = [['teal', 'Teal', '#1f6e68'], ['rust', 'Rust', '#b8472a'], ['blueberry', 'Blueberry', '#2f4f8f'], ['plum', 'Plum', '#7a3b6e'], ['forest', 'Forest', '#2f6b3a'], ['slate', 'Slate', '#44525e'], ['pink', 'Hot Pink', '#d6336c'], ['violet', 'Violet', '#7c3aed'], ['ocean', 'Ocean', '#0b78a8']];
function applyColor() {
  const c = ls.get('color-theme', 'teal');
  if (c && c !== 'teal') document.documentElement.dataset.color = c; else delete document.documentElement.dataset.color;
  const bar = document.querySelector('.topbar'), meta = document.querySelector('meta[name="theme-color"]');
  if (bar && meta) meta.content = getComputedStyle(bar).backgroundColor; // phone status bar matches the header
}
try { matchMedia('(prefers-color-scheme: dark)').addEventListener('change', applyColor); } catch { /* old browser */ }
function hash(str) { // cyrb53, short stable id for a line of text
  let h1 = 0xdeadbeef, h2 = 0x41c6ce57;
  for (let i = 0; i < str.length; i++) { const c = str.charCodeAt(i); h1 = Math.imul(h1 ^ c, 2654435761); h2 = Math.imul(h2 ^ c, 1597334677); }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36);
}
function normTime(s) { // "0:27", "0:27:00", "1:03" -> "0:27"; anything else unchanged
  const m = norm(s).match(/^(\d{1,2}):(\d{2})(?::00)?$/);
  return m ? `${+m[1]}:${m[2]}` : norm(s);
}
function clockMinutes(s) { const m = String(s || '').trim().match(/^(\d{1,2}):(\d{2})\s*(AM|PM)?$/i); if (!m) return null; let h = +m[1] % 12; if (m[3] && /pm/i.test(m[3])) h += 12; if (!m[3]) h = +m[1]; return h * 60 + +m[2]; }
function fmtClock(min) { min = ((Math.round(min) % 1440) + 1440) % 1440; const h = Math.floor(min / 60), m = min % 60; return `${h % 12 || 12}:${String(m).padStart(2, '0')} ${h < 12 ? 'AM' : 'PM'}`; }
function toMinutes(s) { const m = String(s).match(/^(\d+):(\d{2})$/); return m ? +m[1] * 60 + +m[2] : null; }
function fmtDuration(min) { if (min == null) return ''; const h = Math.floor(min / 60), m = min % 60; return h ? `${h} h${m ? ` ${m} min` : ''}` : `${m} min`; }
const displayMealName = (s) => norm(s).replace(/^\d+\s*[.):-]?\s*/, '') || norm(s);
const stem = (w) => w.toLowerCase().replace(/[^a-z]/g, '').replace(/(es|s)$/, '');

let toastTimer;
let undoFn = null;
function toast(msg, ms = 2600) {
  const t = $('#toast'); t.textContent = msg; t.classList.remove('hasundo'); undoFn = null; t.classList.add('show');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('show'), ms);
}
// Deleted straight away, with a few seconds to undo it (instead of an "are you sure?" question).
function undoToast(msg, fn) {
  const t = $('#toast'); t.innerHTML = `<span>${esc(msg)}</span><button type="button" class="toastundo">Undo</button>`;
  undoFn = fn; t.classList.add('show', 'hasundo');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.classList.remove('show', 'hasundo'); undoFn = null; }, 6000);
}
document.addEventListener('click', (e) => {
  if (!e.target.closest('.toastundo')) return;
  const f = undoFn; undoFn = null; $('#toast').classList.remove('show', 'hasundo'); if (f) { f(); toast('Restored'); }
});
function confirmDialog(text, okLabel = 'Clear') {
  const dlg = $('#confirm');
  $('#confirm-text').textContent = text; $('#confirm-ok').textContent = okLabel;
  return new Promise((resolve) => {
    dlg.addEventListener('close', () => resolve(dlg.returnValue === 'ok'), { once: true });
    dlg.returnValue = ''; dlg.showModal();
  });
}
// Small line icons in the tab-bar style; they take the color of the text around them (so they follow the theme).
const IC = (d) => `<svg class="ic" viewBox="0 0 24 24" aria-hidden="true"><path d="${d}" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
const ICONS = {
  cal: IC('M4.5 6.5h15v13h-15zM4.5 10.5h15M8.5 4v4M15.5 4v4'),
  bag: IC('M6 8h12l-1 12H7zM9 8V6.5a3 3 0 0 1 6 0V8'),
  trash: IC('M4.5 7h15M9.5 7V4.5h5V7M6.5 7l1 12.5h9l1-12.5M10.2 10.5v6M13.8 10.5v6'),
  timer: IC('M12 21a7.5 7.5 0 1 0 0-15 7.5 7.5 0 0 0 0 15zM12 10v3.5l2.5 1.5M9.5 3h5'),
  cook: IC('M7.5 17.5h9v3h-9zM7.5 17.5v-4A4 4 0 0 1 8.4 6a4 4 0 0 1 7.2 0 4 4 0 0 1 .9 7.5v4'),
  camera: IC('M4 8.5h3.2l1.8-2.5h6l1.8 2.5H20V19H4zM12 16.5a3.2 3.2 0 1 0 0-6.4 3.2 3.2 0 0 0 0 6.4z'),
  warn: IC('M12 4 2.8 19.5h18.4zM12 10v4.2M12 17v.01'),
  bell: IC('M6.5 16.5V11a5.5 5.5 0 0 1 11 0v5.5l1.5 2h-14zM10 21h4'),
  note: IC('M6 3.5h8.5L19 8v12.5H6zM14 3.5V8h5M9 12h7M9 16h5'),
  list: IC('M9 6.5h11M9 12h11M9 17.5h11M4.5 6.5v.01M4.5 12v.01M4.5 17.5v.01'),
  thumb: IC('M4 10.5h3v9H4zM7 10.5l3.4-6c.4-.7 1.3-1 2-.6s1 1.2.8 2l-.9 3.4h5.3c1.2 0 2 1.1 1.8 2.2l-1.2 6.3c-.2 1-1 1.7-2 1.7H7'),
  nope: IC('M7 7l10 10M17 7 7 17'),
};
const CHECK_SVG = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 12.5l4.2 4.2L19 7" fill="none" stroke="#fff" stroke-width="3.2" stroke-linecap="round" stroke-linejoin="round"/></svg>';

// ---------------------------------------------------------------- recipe parsing
function rowsFromWorkbook(wb) {
  const find = (name) => wb.SheetNames.find((n) => n.trim().toLowerCase() === name);
  const toRows = (n) => (n ? XLSX.utils.sheet_to_json(wb.Sheets[n], { defval: '', raw: false }) : []);
  const recipesName = find('recipes') || wb.SheetNames[0];
  return { recipes: toRows(recipesName), shopping: toRows(find('shopping')), archive: toRows(find('archive')), collections: toRows(find('collections')) };
}
function keyed(row) { // lower-case, trimmed column names
  const o = {}; for (const k in row) o[k.trim().toLowerCase()] = norm(row[k]); return o;
}

function buildModel({ recipes, shopping, archive = [], collections = [] }) {
  const current = buildMeals(recipes);
  const names = new Set(current.map((x) => x.name));
  const past = buildMeals(archive).filter((x) => !names.has(x.name)); // a meal in both tabs counts as current
  past.forEach((x) => { x.archived = true; });
  // The same dish served with more than one meal (same name and type, e.g. Garlic Green Beans with two mains) is one
  // recipe: one Recipe Book line, one photo, one "times made" (all its meals added up). Its key is the first of its IDs.
  const by = new Map();
  for (const meal of [...current, ...past]) for (const d of meal.dishes) { const k = d.type + '|' + d.name.trim().toLowerCase(); if (!by.has(k)) by.set(k, []); by.get(k).push({ meal, dish: d }); }
  for (const g of by.values()) if (g.length > 1) { const canon = g.map((x) => x.dish.id || '').filter(Boolean).sort()[0]; g.forEach((x) => { x.dish.group = g; if (canon) x.dish.canon = canon; }); }
  return { meals: current, past, collections: buildCollections(collections), ...buildShopping(shopping) };
}
// Collections (tab "Collections"): picture ideas grouped under a name, e.g. Christmas cookies. One row per idea:
// Collection, Order, Name, Image (a file in this repository, e.g. images/christmas-cookies/gingerbread.jpg), Text, Link, Recipe (a dish ID).
function buildCollections(rows) {
  const out = new Map();
  rows.map(keyed).forEach((r, i) => {
    const c = r.collection, name = r.name; if (!c || !name) return;
    if (!out.has(c)) out.set(c, { name: c, slug: slug(c), items: [] });
    const o = parseFloat(r.order);
    out.get(c).items.push({ name, image: r.image || '', text: r.text || '', link: r.link || '', recipe: r.recipe || '', order: isNaN(o) ? 1e6 + i : o });
    if (/^(yes|y|true)$/i.test(r.hidden || '')) out.get(c).hidden = true; // Hidden = yes on any row puts the whole collection away for now
  });
  return [...out.values()].filter((c) => !c.hidden).map((c) => ({ ...c, items: c.items.sort((a, b) => a.order - b.order) }));
}
// Shopping details on an ingredient row (columns Shop item / Shop qty / Shop unit / Shop section).
// null = not filled in yet; { none: true } = never bought (e.g. water).
function shopInfo(r) {
  const item = r['shop item'];
  if (!item) return null;
  if (/^\(?none\)?$/i.test(item)) return { none: true };
  const q = parseFloat(String(r['shop qty'] || '').replace(',', '.'));
  return { item, qty: isNaN(q) ? null : q, unit: (r['shop unit'] || '').trim(), section: r['shop section'] || 'Other' };
}
function buildMeals(recipes) {
  const meals = new Map();
  let seq = 0;
  for (const raw of recipes) {
    const r = keyed(raw); seq++;
    const recipe = r.recipe, section = (r.section || '').toLowerCase();
    if (!recipe || !section) continue;
    const mealName = r.meal || recipe;
    let meal = meals.get(mealName);
    if (!meal) { meal = { name: mealName, title: displayMealName(mealName), id: 'm-' + slug(mealName), dishes: new Map(), planTotal: '', planFirst: '', plan: [], uses: [], clock: null }; meals.set(mealName, meal); }
    let dish = meal.dishes.get(recipe);
    if (!dish) { dish = { name: recipe, id: '', type: /side/i.test(r.type) ? 'Side' : /dessert/i.test(r.type) ? 'Dessert' : /breakfast/i.test(r.type) ? 'Breakfast' : 'Main', makes: '', groups: [], steps: [], tips: [], seq }; meal.dishes.set(recipe, dish); }
    if (!dish.id && r.id) dish.id = r.id;
    if (/^(yes|y|true)$/i.test(r['hide from recipe book'] || '')) dish.hideBook = true; // simple sides kept out of the Recipe Book
    const order = r.order === '' ? NaN : parseFloat(r.order);
    switch (section) {
      case 'makes': dish.makes = r.text; break;
      case 'plan total': meal.planTotal = r.text; break;
      case 'plan first': meal.planFirst = r.text; break;
      case 'clock': dish.planHost = true; meal.clock = clockMinutes(r.amount); meal.clockNote = r.text || ''; break; // the clock time of the plan's 0:00 (big meals)
      case 'uses': { const m = String(r.amount || '').match(/(\d{1,2}:\d{2})\s*[-–]\s*(\d{1,2}:\d{2})/); // oven, stove, grill...: what's in it, when
        if (m) meal.uses.push({ what: norm(r.group) || 'Other', from: toMinutes(m[1]), to: toMinutes(m[2]), text: r.text || '', temp: +((String(r.text || '').match(/(\d{2,3})\s*°\s*F/) || [])[1] || 0), burners: +((String(r.text || '').match(/(\d)\s*burners/i) || [])[1] || 1), order });
        break; }
      case 'plan': meal.plan.push({ when: normTime(r.amount), order, text: r.text, seq }); break;
      case 'ingredient': {
        let g = dish.groups.find((x) => x.name === r.group);
        if (!g) { g = { name: r.group, items: [] }; dish.groups.push(g); }
        g.items.push({ amount: r.amount, text: r.text, shop: shopInfo(r) }); break;
      }
      case 'step': dish.steps.push({ order, amount: r.amount, text: r.text, timer: r.timer || '', prep: r['prep task'] || '', prepAmt: r['prep amount'] || '', combo: r['combined order'] === '' || r['combined order'] == null ? NaN : parseFloat(r['combined order']), ahead: r.ahead || '', countUp: r['count up'] ? aheadMinutes(r['count up']) : 0, seq }); break;
      case 'tip': if (r.text) dish.tips.push(r.text); break;
      case 'ahead': if (r.text) (meal.aheadNotes || (meal.aheadNotes = [])).push({ when: r.amount || '', text: r.text }); break;
      case 'source': dish.source = String(r.text || r.amount || '').trim(); break; // the recipe's original web page
      case 'again': dish.again = String(r.amount || r.text || '').trim(); break; // brought back to make again on this date (YYYY-MM-DD)
      case 'made with': dish.madeWith = { id: String(r.text || '').trim(), until: String(r.amount || '').trim() }; break; // an archived side: its old meal's calendar days count for it
      case 'made': dish.madeBefore = Math.max(0, parseInt(r.amount, 10) || 0); dish.madeNote = r.text || ''; break;
      default: break;
    }
  }
  const byOrder = (a, b) => (isNaN(a.order) ? 1e9 : a.order) - (isNaN(b.order) ? 1e9 : b.order) || a.seq - b.seq;

  const out = [];
  for (const meal of meals.values()) {
    const ORDER = { Main: 0, Breakfast: 0, Side: 1, Dessert: 2 };
    const dishes = [...meal.dishes.values()].sort((a, b) => ORDER[a.type] - ORDER[b.type] || a.seq - b.seq);
    meal.dishes = dishes;
    const used = new Map();
    const uniq = (base) => { const n = (used.get(base) || 0) + 1; used.set(base, n); return hash(n > 1 ? `${base}#${n}` : base); };
    dishes.forEach((d, i) => {
      d.color = i % 8; d.chip = `chip-${i % 8}${i >= 8 ? ' chip-alt' : ''}`; d.dc = `dc${i % 8}${i >= 8 ? ' dc-alt' : ''}`; d.anchor = `${meal.id}-d${i}`;
      d.steps.sort(byOrder);
      d.steps.forEach((s, j) => { s.num = isNaN(s.order) ? j + 1 : s.order; s.key = uniq(`step|${d.name}|${s.text}`); });
      for (const g of d.groups) for (const it of g.items) it.key = uniq(`ing|${d.name}|${g.name}|${it.text}`);
    });
    meal.plan.sort(byOrder);
    meal.plan.forEach((p) => { p.key = uniq(`plan|${p.when}|${p.text}`); p.min = toMinutes(p.when); });
    meal.main = dishes.find((d) => d.type === 'Main' && d.planHost) || dishes.find((d) => d.type === 'Main') || dishes.find((d) => d.type === 'Breakfast') || dishes[0];
    meal.sides = dishes.filter((d) => d !== meal.main);
    meal.kind = meal.main.type; // 'Main' or 'Side' (past entries are one dish each)
    meal.rid = meal.main.id || 'd-' + slug(meal.main.name); // ratings and calendar entries are keyed on the main dish's ID
    // A meal named after its dish (Recipe Book entries) gets a short title, like "Chicken Pot Pie" for a planned meal:
    // "Apple Muffins with Cinnamon Crumb" → "Apple Muffins". The dish keeps its full name.
    if (meal.title === meal.main.name) meal.title = meal.title.replace(/\s+with\s+.*$/i, '') || meal.title;
    const mins = meal.plan.map((p) => p.min).filter((m) => m != null);
    meal.totalMin = mins.length ? Math.max(...mins) : null;
    meal.keys = dishes.flatMap((d) => d.steps.map((s) => s.key));
    // Combined plan: every step of every dish in cooking order (the spreadsheet's "Combined order" column).
    // The same steps (same ticks) as the dish-by-dish view; steps without a number go last, dish by dish.
    const all = dishes.flatMap((d, di) => d.steps.map((st) => ({ d, s: st, di })));
    meal.combined = all.some((x) => !isNaN(x.s.combo)) && dishes.length > 1
      ? all.sort((a, b) => (isNaN(a.s.combo) ? 1e9 : a.s.combo) - (isNaN(b.s.combo) ? 1e9 : b.s.combo) || a.di - b.di || a.s.num - b.s.num) : null;
    computeStarts(meal);
    out.push(meal);
  }
  out.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
  return out;
}
function buildShopping(shopping) {
  const sections = new Map();
  let list = '';
  const seen = new Map();
  for (const raw of shopping) {
    const r = keyed(raw); if (!r.item) continue;
    if (!list && r.list) list = r.list;
    const sec = r.section || 'Other';
    if (!sections.has(sec)) sections.set(sec, []);
    const base = `shop|${r.item}`; const n = (seen.get(base) || 0) + 1; seen.set(base, n);
    sections.get(sec).push({ item: r.item, amount: r.amount, usedIn: r['used in'], key: hash(n > 1 ? `${base}#${n}` : base) });
  }
  const pref = ['meat', 'produce', 'dairy', 'pantry'];
  const rank = (s) => { if (s.toLowerCase() === 'other') return -1; const i = pref.indexOf(s.toLowerCase()); return i < 0 ? 99 : i; }; // Other first
  const shop = [...sections.entries()].map(([name, items], i) => ({ name, items, i })).sort((a, b) => rank(a.name) - rank(b.name) || a.i - b.i);
  return { shopping: shop, shopKeys: shop.flatMap((s) => s.items.map((x) => x.key)), shopList: list };
}

// Find references like "(Carrot steps 2-6)" or "Main step 1" in plan text.
const REF_RE = /\b([A-Z][A-Za-z'-]*(?: [a-z][a-z'-]*)?) (steps?) (\d+)((?:\s*[-–]\s*\d+)?)/g;
function resolveRef(phrase, meal) {
  const p = phrase.toLowerCase();
  if (p === 'main') return meal.main;
  if (p === 'side' || p === 'sides') return meal.sides.length === 1 ? meal.sides[0] : null;
  const words = p.split(' ').map(stem).filter(Boolean);
  let best = null, bestScore = 0;
  for (const d of [...meal.sides, meal.main]) {
    const nameWords = new Set(d.name.split(/[\s-]+/).map(stem));
    const head = stem(d.name.replace(/\s*\(.*$/, '').replace(/\s+(with|and|in|on)\s.*$/i, '').split(/[\s-]+/).pop() || ''); // the dish's own noun: "Turkey" in Herb Butter Turkey, not in Turkey Gravy
    const hits = words.filter((w) => nameWords.has(w)).length;
    const score = hits ? hits + (words.includes(head) ? 1 : 0) + (d === meal.main ? -0.5 : 0) : 0;
    if (score > bestScore) { best = d; bestScore = score; }
  }
  return best;
}
function computeStarts(meal) {
  const start = new Map();
  for (const p of meal.plan) {
    p.dishes = new Set();
    for (const m of p.text.matchAll(REF_RE)) { const d = resolveRef(m[1], meal); if (d) p.dishes.add(d); }
    if (p.min == null) continue; // "Before" rows are just preheating
    for (const d of p.dishes) if (!start.has(d)) start.set(d, p.min);
  }
  meal.starts = meal.dishes.filter((d) => start.has(d)).map((d) => ({ dish: d, min: start.get(d) }))
    .sort((a, b) => a.min - b.min || a.dish.color - b.dish.color);
}
function linkRefs(text, meal) {
  return esc(text).replace(REF_RE, (all, name, _w, first) => {
    const d = resolveRef(name, meal);
    if (!d) return all;
    return `<a class="ref ${d.chip}" href="#" data-jump="${d.anchor}-s${first}">${all}</a>`;
  });
}

// ---------------------------------------------------------------- state
const state = {
  model: null,
  recipeInfo: ls.get('recipes-info', null), // {source, at, error}
  ticks: {},               // scopeId -> { key: true }
  sync: 'none',            // ok | pending | offline | local | none | error
  user: null,
  firebase: null,          // { auth, db } when configured
  authReady: false,
  dbError: '',
  plan: {},
  planDone: {},            // calendar/plan .f: day -> { slot: true }, marked finished on the Meals page
  planX: {},               // calendar/plan .x: day -> { breakfast, lunch, dessert } (dinner is in plan)                // 'YYYY-MM-DD' -> meal name (shared calendar)
  ratings: {},             // meal id -> { name, main, sides, votes: { userId: 1-5 } }
  notes: {},               // shopping notes: id -> { text, by, at }
  thumbs: {},              // photos/_thumbs: dish ID -> tiny JPEG for the Recipe Book list
  photos: {},              // photos/<dish ID>: dish ID -> shrunk JPEG (data URL), or null when there's none
  nextTime: {},            // notes/nexttime: main dish ID -> { text, email, at } (note for next time)
  madeOff: {},            // history/adjust m: main dish ID -> days it was made without being on the calendar
  madeAdjust: {},          // history/adjust: dish ID -> change (+/-) to the counted times made
  retired: {},             // history/adjust r: dish ID -> when it was retired ("we didn't like it")
  ideas: {},               // Planning tab: recipe ideas, id -> { text, email, at, sent }
  session: { dinner: {}, timers: {} }, // cooking/session: dinner times and running timers
  staples: {},             // shopping/staples: items we usually have, by name key
  scale: {},               // shopping/bought scale: meal ID -> how many times the recipe (½, 2, 3); missing = 1
  shopOrder: [],           // shopping/bought order: shopping sections in store order
  check: {},               // shopping/bought check: shop item key -> true, marked "Check the pantry first" (press and hold an item)
  dc: {},                  // shopping/bought dc: shop item key -> true, answered "We need it" in Double check (back on the list)
  store: {},               // shopping/bought store: shop item key -> 'Marukai' | 'Costco' | 'Ace' (missing = the usual store)
  need: {},                // shopping/bought need: shop item key -> true, a "usually have" item needed this time
  amtOver: {},             // shopping/bought amt: shop item key -> { text, by (email), at, for (meal IDs) }: a changed amount to buy
  bought: {},              // shopping/bought: meal ID -> { since: 'YYYY-MM-DD', i: { shop item key: true } }
  myName: '',              // this person's name (Settings)
  names: {},               // email (lower-case) -> name, from Firestore profiles/*; used to label notes and added items
  extras: {},              // items added to the shopping list in the app: id -> { name, amount, email, at }
  calWeek: 0,              // calendar page: 0 = this week
};
const CFG = window.APP_CONFIG || {};
const fbConfig = CFG.firebase && CFG.firebase.apiKey && CFG.firebase.projectId ? CFG.firebase : null;

// ---------------------------------------------------------------- ticks store
let unsubFeastShop = null;
let unsubSession = null, unsubStaples = null, unsubBought = null, unsubIdeas = null, unsubAdjust = null, unsubNext = null, unsubThumbs = null, thumbsLoaded = false, boughtLoaded = false, ticksLoaded = false, extrasLoaded = false, unsubTicks = null, unsubPlan = null, unsubRatings = null, unsubNotes = null, unsubProfile = null, unsubExtras = null, lastSnapPending = false;

// The shopping page fills at least the screen, so its buttons sit just above the tabs when the list is short
// (and after the last item, as usual, when it's long).
function fitShopPage() {
  const bar = document.querySelector('.topbar'), pad = parseFloat(getComputedStyle(document.body).paddingBottom) || 0;
  view().style.minHeight = `calc(100dvh - ${Math.round((bar ? bar.offsetHeight : 56) + pad)}px)`;
}
addEventListener('resize', () => { if (document.querySelector('.shopfoot')) fitShopPage(); });
// Tick everything on the shopping list at once (staples stay as they are), with Undo.
// Bought marks: a feast's (Thanksgiving's) live in guest/shop, which a guest may read and change; everything else in shopping/bought.
const isFeastRid = (rid) => !!state.model && state.model.meals.some((m) => isFeast(m) && m.rid === rid);
function saveBoughtRids(rids) {
  if (!state.firebase) { ls.set('local-bought', state.bought); return; }
  const main = {}, feast = {};
  for (const rid of new Set(rids)) { const v = state.bought[rid]; (isFeastRid(rid) ? feast : main)[rid] = v && Object.keys(v.i || {}).length ? v : deleteField(); }
  const put = (a, b, bb) => { const ks = Object.keys(bb); if (!ks.length) return; setDoc(doc(state.firebase.db, a, b), { b: bb }, { mergeFields: ks.map((rid) => new FieldPath('b', rid)) }).catch((err) => toast('Could not save: ' + (err.code || err.message))); };
  if (!state.guest) put('shopping', 'bought', main);
  put('guest', 'shop', feast);
}
// owners: put the two together (and move a feast's old marks from shopping/bought into guest/shop, once)
let boughtMain = {}, boughtFeast = {}, feastShopLoaded = false;
function mergeBought() {
  const b = { ...boughtMain }, move = [];
  for (const rid of Object.keys(boughtMain)) if (isFeastRid(rid)) { if (feastShopLoaded && !(rid in boughtFeast)) move.push(rid); }
  Object.assign(b, boughtFeast); state.bought = b;
  if (move.length && boughtLoaded && state.firebase && !state.guest) {
    setDoc(doc(state.firebase.db, 'guest', 'shop'), { b: Object.fromEntries(move.map((rid) => [rid, boughtMain[rid]])) }, { merge: true })
      .then(() => setDoc(doc(state.firebase.db, 'shopping', 'bought'), { b: Object.fromEntries(move.map((rid) => [rid, deleteField()])) }, { merge: true })).catch(() => {});
  }
}
function markAllBought() {
  const before = JSON.parse(JSON.stringify(state.bought)), today = dayKey(new Date()), ticked = [];
  for (const l of shopLines()) {
    if (l.done || (isStaple(l.item) && !(state.need || {})[l.key])) continue; // a staple marked + Need is on the list
    for (const x of l.open) {
      const old = state.bought[x.rid], cur = !old || cooked(x.rid) ? { since: today, i: {} } : { since: old.since || today, i: { ...(old.i || {}) } };
      cur.i[l.key] = true; state.bought[x.rid] = cur;
    }
  }
  const t = state.ticks[SHOP()] || {};
  for (const [id, x] of Object.entries(state.extras)) if (!isStaple(x.name) && !t[extraKey(id)]) ticked.push(extraKey(id));
  const saveBought = () => saveBoughtRids([...Object.keys(before), ...Object.keys(state.bought)]);
  saveBought(); ticked.forEach((k) => setTick(SHOP(), k, true)); route();
  undoToast('Everything marked as bought', () => { state.bought = before; saveBought(); ticked.forEach((k) => setTick(SHOP(), k, false)); route(); });
}
function setTick(scope, key, value) {
  if (value && !/@(start|end)$/.test(String(key)) && navigator.vibrate) navigator.vibrate(12); // a tiny buzz so you know it registered
  // a started count-up step: remember when it was ticked, so the step keeps showing how long it ran
  if (!/@(start|end)$/.test(String(key)) && typeof (state.ticks[scope] || {})[startKey(key)] === 'number' && countUpStep(scope, key)) setTick(scope, key + '@end', value ? Date.now() : false);
  if (!state.firebase) {
    const t = state.ticks[scope] || (state.ticks[scope] = {});
    if (value) t[key] = value; else delete t[key];
    ls.set('local-ticks', state.ticks); refreshTicks(); return;
  }
  const { db } = state.firebase;
  // optimistic local update; Firestore also fires a local snapshot immediately
  const t = state.ticks[scope] || (state.ticks[scope] = {});
  if (value) t[key] = value; else delete t[key];
  refreshTicks();
  setDoc(doc(db, 'ticks', scope), { k: { [key]: value || deleteField() }, at: serverTimestamp() }, { merge: true })
    .catch((e) => { console.error(e); toast('Could not save tick: ' + (e.code || e.message)); });
}
// Shopping ticks are saved per list (the Shopping tab's List date), so a new weekly list starts unticked.
const SHOP = () => (autoShop() ? 'shopping-auto' : state.model && state.model.shopList ? 'shopping-' + state.model.shopList : 'shopping');
const isShopScope = (scope) => scope === 'shopping' || scope.startsWith('shopping-');
// A meal brought back with an Again date starts with no ticks: once per Again date, its old ticks (from the last time
// it was made) are cleared. The date is kept in the ticks as '@again', so ticks made after that stay.
function resetAgainTicks() {
  if (!state.model || state.guest || (state.firebase && (!state.user || !ticksLoaded))) return;
  for (const meal of state.model.meals) {
    const again = meal.main && meal.main.again; if (!again) continue;
    const t = state.ticks[meal.id] || {}; if (t['@again'] === again) continue;
    if (Object.keys(t).some((k) => k !== '@again')) clearScope(meal.id, { '@again': again }); else setTick(meal.id, '@again', again);
  }
}
async function clearScope(scope, k = {}) { // k: the ticks to put back (for Undo); empty clears them
  if (!state.firebase) { state.ticks[scope] = { ...k }; ls.set('local-ticks', state.ticks); refreshTicks(); return; }
  state.ticks[scope] = { ...k }; refreshTicks();
  setDoc(doc(state.firebase.db, 'ticks', scope), { k: { ...k }, at: serverTimestamp() })
    .catch((e) => toast('Could not clear: ' + (e.code || e.message)));
}
function startFirestore() {
  const { db } = state.firebase;
  stopFirestore();
  if (state.guest === undefined) { // owner or guest? A guest can't read the calendar (the Firestore rules say so).
    const uid = state.user && state.user.uid, cachedRole = uid ? ls.get('role-' + uid, '') : '';
    if (cachedRole === 'guest') { state.guest = { meals: {} }; startGuest(); }
    getDoc(doc(db, 'calendar', 'plan')).then(() => { if (uid) ls.set('role-' + uid, 'owner'); if (state.guest !== null) { state.guest = null; document.body.classList.remove('guest'); startFirestore(); route(); } })
      .catch((err) => { if (err && err.code === 'permission-denied') { if (uid) ls.set('role-' + uid, 'guest'); if (!state.guest) { state.guest = { meals: {} }; startGuest(); } } else if (state.guest === undefined) { state.guest = null; startFirestore(); } });
    return;
  }
  if (state.guest) { startGuest(); return; }
  unsubTicks = onSnapshot(collection(db, 'ticks'), { includeMetadataChanges: true }, safely('ticks', (snap) => {
    const ticks = {};
    snap.forEach((d) => { ticks[d.id] = { ...(d.data().k || {}) }; });
    state.ticks = ticks; state.dbError = '';
    lastSnapPending = snap.metadata.hasPendingWrites;
    updateSync(snap.metadata.fromCache);
    if (!snap.metadata.fromCache) { ticksLoaded = true; tidyOldLists(); setTimeout(resetAgainTicks, 0); }
    refreshTicks();
  }), (err) => {
    console.error(err);
    state.dbError = err.code === 'permission-denied'
      ? 'This account isn’t allowed to see the shared lists.'
      : 'Sync error: ' + (err.code || err.message);
    state.sync = 'error'; renderSync(); route();
  });
  unsubPlan = onSnapshot(doc(db, 'calendar', 'plan'), { includeMetadataChanges: true }, safely('calendar', (snap) => {
    state.plan = { ...((snap.exists() && snap.data().d) || {}) }; syncLoaded('calendar', snap);
    state.planX = { ...((snap.exists() && snap.data().x) || {}) }; // breakfast / lunch / dessert per day
    state.planDone = { ...((snap.exists() && snap.data().f) || {}) }; // finished today: day -> { slot: true }
    state.spots = [...((snap.exists() && snap.data().spots) || [])]; // our usual takeout spots
    setTimeout(syncGuestFeast, 0);
    { const fs = { ...((snap.exists() && snap.data().fs) || {}) }; const moved = JSON.stringify(fs) !== JSON.stringify(state.feastShift || {}); state.feastShift = fs; if (moved && /^#\/meal\//.test(location.hash)) route(); } // big-meal timeline moved earlier or later
    if (changed('calendar', [state.plan, state.planX]) && /^#?\/?(calendar|past|planning)?$/.test(location.hash)) route(); // re-draw Calendar, Meals or Recipe Book
  }), (err) => listenerFailed('calendar', err));
  unsubRatings = onSnapshot(collection(db, 'ratings'), { includeMetadataChanges: true }, safely('ratings', (snap) => {
    const r = {}; snap.forEach((d) => { r[d.id] = d.data(); });
    state.ratings = r; syncLoaded('ratings', snap);
    if (changed('ratings', r) && /^#?\/?(calendar|past|planning|meal\/.*)?$/.test(location.hash)) route();
  }), (err) => listenerFailed('ratings', err));
  unsubNotes = onSnapshot(doc(db, 'notes', 'shopping'), { includeMetadataChanges: true }, safely('notes', (snap) => {
    state.notes = { ...((snap.exists() && snap.data().n) || {}) }; syncLoaded('notes', snap);
    if (changed('notes', state.notes)) renderNotes();
  }), (err) => listenerFailed('notes', err));
  // everyone's names, so notes and added items show the latest name for each email
  unsubProfile = onSnapshot(collection(db, 'profiles'), { includeMetadataChanges: true }, safely('names', (snap) => {
    const names = {};
    snap.forEach((d) => {
      const x = d.data();
      if (x.email && x.name) names[String(x.email).toLowerCase()] = x.name;
      if (d.id === state.user.uid) state.myName = x.name || '';
    });
    state.names = names; syncLoaded('names', snap);
    const inp = $('#myname'); if (inp && document.activeElement !== inp) inp.value = state.myName;
    if (changed('names', names)) { renderNotes(); renderExtras(); }
  }), (err) => listenerFailed('names', err));
  unsubExtras = onSnapshot(doc(db, 'shopping', 'extra'), { includeMetadataChanges: true }, safely('added items', (snap) => {
    state.extras = { ...((snap.exists() && snap.data().i) || {}) }; syncLoaded('added items', snap);
    if (!snap.metadata.fromCache) { extrasLoaded = true; tidyOldLists(); }
    if (changed('added items', state.extras)) renderExtras();
  }), (err) => listenerFailed('added items', err));
  // dinner times, running timers and who's making which dish (one shared record)
  unsubSession = onSnapshot(doc(db, 'cooking', 'session'), { includeMetadataChanges: true }, safely('cooking', (snap) => {
    const d = (snap.exists() && snap.data()) || {};
    state.session = { dinner: { ...(d.dinner || {}) }, timers: { ...(d.timers || {}) } }; syncLoaded('cooking', snap);
    renderTimers();
  }), (err) => listenerFailed('cooking', err));
  unsubStaples = onSnapshot(doc(db, 'shopping', 'staples'), { includeMetadataChanges: true }, safely('staples', (snap) => {
    state.staples = { ...((snap.exists() && snap.data().s) || {}) }; syncLoaded('staples', snap);
    if (changed('staples', state.staples)) renderExtras();
    setTimeout(syncGuestFeast, 0);
  }), (err) => listenerFailed('staples', err));
  unsubBought = onSnapshot(doc(db, 'shopping', 'bought'), { includeMetadataChanges: true }, safely('bought', (snap) => {
    const dd = (snap.exists() && snap.data()) || {};
    boughtMain = { ...(dd.b || {}) }; mergeBought(); syncLoaded('bought', snap); setTimeout(syncGuestFeast, 0); state.amtOver = { ...(dd.amt || {}) }; state.scale = { ...(dd.scale || {}) }; state.shopOrder = dd.order || []; state.need = { ...(dd.need || {}) }; state.store = { ...(dd.store || {}) }; state.dc = { ...(dd.dc || {}) }; state.check = { ...(dd.check || {}) }; syncLoaded('bought', snap);
    if (!snap.metadata.fromCache) { boughtLoaded = true; tidyBought(); }
    if (changed('bought', { b: state.bought, a: state.amtOver, s: state.scale, o: state.shopOrder, n: state.need, st: state.store, dc: state.dc, ck: state.check })) renderExtras();
  }), (err) => listenerFailed('bought', err));
  unsubFeastShop = onSnapshot(doc(db, 'guest', 'shop'), safely('bought', (snap) => {
    boughtFeast = { ...((snap.exists() && snap.data().b) || {}) }; feastShopLoaded = true; mergeBought(); renderExtras();
  }), () => {});
  unsubIdeas = onSnapshot(doc(db, 'ideas', 'list'), { includeMetadataChanges: true }, safely('ideas', (snap) => {
    state.ideas = { ...((snap.exists() && snap.data().i) || {}) }; state.noThanks = { ...((snap.exists() && snap.data().nx) || {}) }; state.soundsGood = { ...((snap.exists() && snap.data().ys) || {}) }; syncLoaded('ideas', snap);
    if (changed('ideas', [state.ideas, state.noThanks, state.soundsGood]) && /^#\/(ideas|collection)/.test(location.hash)) route();
  }), (err) => listenerFailed('ideas', err));
  unsubThumbs = onSnapshot(doc(db, 'photos', '_thumbs'), { includeMetadataChanges: true }, safely('photos', (snap) => {
    state.thumbs = { ...((snap.exists() && snap.data().t) || {}) }; if (!snap.metadata.fromCache) thumbsLoaded = true;
    if (changed('thumbs', state.thumbs) && /^#?\/?(past|planning)?$/.test(location.hash)) route();
  }), (err) => listenerFailed('photos', err));
  unsubNext = onSnapshot(doc(db, 'notes', 'nexttime'), { includeMetadataChanges: true }, safely('next-time notes', (snap) => {
    state.nextTime = { ...((snap.exists() && snap.data().n) || {}) }; syncLoaded('next-time notes', snap);
    if (changed('next-time notes', state.nextTime) && /^#\/meal\//.test(location.hash)) route();
  }), (err) => listenerFailed('next-time notes', err));
  unsubAdjust = onSnapshot(doc(db, 'history', 'adjust'), { includeMetadataChanges: true }, safely('times made', (snap) => {
    state.madeAdjust = { ...((snap.exists() && snap.data().a) || {}) }; state.retired = { ...((snap.exists() && snap.data().r) || {}) }; const mo = { ...((snap.exists() && snap.data().m) || {}) }; syncLoaded('times made', snap);
    const moChanged = JSON.stringify(mo) !== JSON.stringify(state.madeOff); state.madeOff = mo;
    if ((changed('times made', { a: state.madeAdjust, r: state.retired }) && /^#?\/?(past|planning)?$/.test(location.hash)) || moChanged) route();
  }), (err) => listenerFailed('times made', err));
}
// Redraw only when a list's contents change, not when only its "confirmed by server" status changes.
const lastSeen = {};
function changed(what, value) { const sig = JSON.stringify(value); if (lastSeen[what] === sig) return false; lastSeen[what] = sig; return true; }
// Runs a snapshot handler; if it throws, the error is reported instead of silently stopping later updates.
const safely = (what, fn) => (snap) => {
  try { fn(snap); } catch (e) {
    console.error('error handling', what, e);
    syncInfo[what] = { ok: false, error: 'app error: ' + (e && e.message), at: Date.now() };
    state.listenErr = { what, code: 'app error: ' + (e && e.message) };
    toast(`Problem showing ${what}: ${e && e.message}`, 8000);
  }
};
// Sync health: what each shared list last loaded, and any error (shown in Settings and as a banner).
const syncInfo = {};
// Pages that filter by shared data (Meals, Shopping, Calendar, Recipe Book) wait for it, so they don't show everything first.
let gateWaiting = null, gateSince = 0;
const gateNeeds = (pg) => (pg === 'shopping' ? ['calendar', 'times made', 'bought', 'staples'] : pg === 'calendar' ? ['calendar'] : ['calendar', 'times made']);
function filtersReady(pg) {
  if (!state.firebase || !state.user) return true;
  if (gateSince && Date.now() - gateSince > 6000) return true; // offline with nothing saved yet: show what we have
  if (state.guest === undefined) return false; // owner or guest? not known yet
  const need = state.guest ? (pg === 'shopping' ? ['calendar', 'bought'] : ['calendar']) : gateNeeds(pg);
  return need.every((k) => syncInfo[k]);
}
function syncLoaded(what, snap) { syncInfo[what] = { ok: true, server: !snap.metadata.fromCache, at: Date.now() }; if (gateWaiting && filtersReady(gateWaiting)) { gateWaiting = null; setTimeout(route, 0); } if (state.listenErr && state.listenErr.what === what) { state.listenErr = null; route(); } }
function listenerFailed(what, err) {
  console.error('sync failed:', what, err);
  syncInfo[what] = { ok: false, error: err.code || err.message, at: Date.now() };
  state.listenErr = { what, code: err.code || err.message };
  toast(`Couldn't load ${what}: ${err.code || err.message}`, 6000);
  route();
}
// Throw away this phone's saved copy of the shared data and download it all again from Firebase.
// (Uninstalling the app on Android doesn't clear this copy: it belongs to Chrome.)
async function resetLocalData() {
  if (!state.firebase) return;
  if (!(await confirmDialog('Reload all shared data on this phone from Firebase? Anything ticked or added while offline that hasn\'t synced yet will be lost.', 'Reload'))) return;
  toast('Reloading data…');
  try {
    stopFirestore();
    // shutting down and clearing can wait forever while another copy of the app holds the data: give up after 6 seconds
    const busy = new Promise((_, no) => setTimeout(() => no(Object.assign(new Error('busy'), { code: 'failed-precondition' })), 6000));
    await Promise.race([terminate(state.firebase.db), busy]);
    await Promise.race([clearIndexedDbPersistence(state.firebase.db), busy]);
    location.reload();
  } catch (e) {
    toast(e.code === 'failed-precondition' ? 'Close any other copy of the app (for example a Chrome tab), then try again.' : 'Could not reset: ' + (e.code || e.message), 8000);
    setTimeout(() => location.reload(), 8000);
  }
}
// A guest (a helper for one feast, e.g. Thanksgiving) reads guest/feast (which feast, its day and time shift, written by
// our phones), ticks for that feast only, the cooking timers, names and dish photos. Nothing else.
let guestTickUnsubs = {};
function startGuest() {
  const { db } = state.firebase;
  if (!document.body.classList.contains('guest') && !/^#\/meal\//.test(location.hash)) location.replace('#/'); // just signed in: start on the feast
  document.body.classList.add('guest');
  state.plan = {}; state.planX = {}; state.feastShift = {};
  unsubPlan = onSnapshot(doc(db, 'guest', 'feast'), { includeMetadataChanges: true }, safely('calendar', (snap) => {
    const m = (snap.exists() && snap.data().m) || {};
    state.guest = { meals: m }; state.plan = {}; state.feastShift = {};
    const sh = (snap.exists() && snap.data().shop) || {};
    state.staples = { ...(sh.staples || {}) }; state.need = { ...(sh.need || {}) }; state.store = { ...(sh.store || {}) }; state.shopOrder = sh.order || [];
    for (const [id, v] of Object.entries(m)) { if (v && v.day && v.rid) state.plan[v.day] = v.rid; if (v && v.fs) state.feastShift[id] = v.fs; }
    for (const id of Object.keys(m)) if (!guestTickUnsubs[id]) guestTickUnsubs[id] = onSnapshot(doc(db, 'ticks', id), { includeMetadataChanges: true }, safely('ticks', (t) => {
      state.ticks[id] = { ...((t.exists() && t.data().k) || {}) }; state.dbError = ''; updateSync(t.metadata.fromCache); refreshTicks();
    }), (err) => listenerFailed('ticks', err));
    syncLoaded('calendar', snap); route();
  }), (err) => listenerFailed('calendar', err));
  unsubSession = onSnapshot(doc(db, 'cooking', 'session'), { includeMetadataChanges: true }, safely('cooking', (snap) => {
    const d = (snap.exists() && snap.data()) || {};
    state.session = { dinner: { ...(d.dinner || {}) }, timers: { ...(d.timers || {}) } }; syncLoaded('cooking', snap); renderTimers();
  }), (err) => listenerFailed('cooking', err));
  unsubFeastShop = onSnapshot(doc(db, 'guest', 'shop'), safely('bought', (snap) => { // Thanksgiving's bought marks, shared with us
    state.bought = { ...((snap.exists() && snap.data().b) || {}) }; boughtLoaded = true; syncLoaded('bought', snap); if (/^#\/shopping/.test(location.hash)) renderExtras();
  }), (err) => listenerFailed('bought', err));
  unsubProfile = onSnapshot(collection(db, 'profiles'), safely('names', (snap) => {
    const names = {}; snap.forEach((d) => { const x = d.data(); if (x.email) names[String(x.email).toLowerCase()] = x.name || ''; if (d.id === (state.user && state.user.uid)) state.myName = x.name || ''; });
    state.names = names;
  }), () => {});
  unsubThumbs = onSnapshot(doc(db, 'photos', '_thumbs'), safely('photos', (snap) => { state.thumbs = { ...((snap.exists() && snap.data().t) || {}) }; thumbsLoaded = true; }), () => {});
  route();
}
// Our phones keep guest/feast up to date: each feast in the Recipes tab, the day it's on the calendar and its time shift.
function syncGuestFeast() {
  if (!state.firebase || state.guest !== null || !state.model || !state.user) return;
  const m = {};
  for (const meal of state.model.meals.filter(isFeast)) m[meal.id] = { rid: meal.rid, day: tlDay(meal) || '', fs: feastShift(meal) };
  const fl = shopLines().filter((l) => l.parts.some((x) => isFeast(x.meal))), shop = { staples: {}, need: {}, store: {}, order: state.shopOrder || [] };
  for (const l of fl) { if (isStaple(l.item)) shop.staples[stapleId(l.item)] = true; if ((state.need || {})[l.key]) shop.need[l.key] = true; if ((state.store || {})[l.key]) shop.store[l.key] = state.store[l.key]; }
  const j = JSON.stringify({ m, shop }); if (j === ls.get('guest-feast-sent', '')) return;
  ls.set('guest-feast-sent', j);
  setDoc(doc(state.firebase.db, 'guest', 'feast'), { m, shop }).catch(() => ls.set('guest-feast-sent', ''));
}
function stopFirestore() { if (unsubFeastShop) { unsubFeastShop(); unsubFeastShop = null; } boughtMain = {}; boughtFeast = {}; feastShopLoaded = false; for (const k in guestTickUnsubs) { guestTickUnsubs[k](); delete guestTickUnsubs[k]; } for (const k in lastSeen) delete lastSeen[k]; for (const k in photoUnsubs) { photoUnsubs[k](); delete photoUnsubs[k]; } for (const u of [unsubTicks, unsubPlan, unsubRatings, unsubNotes, unsubProfile, unsubExtras, unsubSession, unsubStaples, unsubBought, unsubIdeas, unsubAdjust, unsubThumbs, unsubNext]) if (u) u(); unsubTicks = unsubPlan = unsubRatings = unsubNotes = unsubProfile = unsubExtras = unsubSession = unsubStaples = unsubBought = unsubIdeas = unsubAdjust = unsubThumbs = unsubNext = null; }

// ---------------------------------------------------------------- Planning: recipe ideas
// Stored in Firestore ideas/list as { i: { id: { text, email, at, sent } } } (one document, so one read per app open).
// "Copy for recipe Claude" copies the unsent ideas as a ready-to-paste message, then marks them sent.
function writeIdeas(changes) {
  for (const [id, v] of Object.entries(changes)) { if (v) state.ideas[id] = v; else delete state.ideas[id]; }
  if (/^#\/ideas/.test(location.hash)) route();
  if (!state.firebase) { ls.set('local-ideas', state.ideas); return; }
  const i = {}; for (const [id, v] of Object.entries(changes)) i[id] = v || deleteField();
  setDoc(doc(state.firebase.db, 'ideas', 'list'), { i }, { merge: true }).catch((e) => toast('Could not save idea: ' + (e.code || e.message)));
}
const IDEA_MAX = 1000;
const cleanIdea = (v) => String(v || '').replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim().slice(0, IDEA_MAX);
function linkify(text) { // escaped text with web addresses turned into links that open outside the app
  return esc(text).replace(/https?:\/\/[^\s<]+/g, (u) => {
    const trail = (u.match(/[).,!?;:]+$/) || [''])[0]; const url = u.slice(0, u.length - trail.length);
    let label = url; try { const x = new URL(url.replace(/&amp;/g, '&')); label = esc(x.hostname.replace(/^www\./, '') + (x.pathname.length > 1 ? x.pathname : '')); } catch { /* keep as typed */ }
    if (label.length > 60) label = label.slice(0, 58) + '…';
    return `<a class="idealink" href="${url}" target="_blank" rel="noopener">${label}</a>${trail}`;
  });
}
const ideaList = (sent) => Object.entries(state.ideas).filter(([, x]) => !!x.sent === sent)
  .sort((a, b) => (sent ? (b[1].sent - a[1].sent) || (a[1].at - b[1].at) : (a[1].at || 0) - (b[1].at || 0)));
// An idea is { name, url } (older ones are a single { text }): the recipe name big, the link under it,
// then who added it, then the date small and grey.
const ideaName = (x) => x.name || x.text || '';
const fixUrl = (u) => { u = String(u || '').trim(); return !u ? '' : /^https?:\/\//i.test(u) ? u : 'https://' + u; };
function ideaRowHtml([id, x]) {
  const mine = (x.email || '').toLowerCase() === myEmail();
  return `<li class="idea"><div>
    <span class="ideaname">${x.name ? esc(x.name) : linkify(x.text || '')}</span>
    ${x.url ? `<span class="idealinkline">${linkify(x.url)}</span>` : ''}
    <span class="ideaby">${esc(nameFor(x.email))}${x.at ? `<span class="ideadate"> – ${esc(ideaDay(x.at))}${x.sent ? ` · sent ${esc(ideaDay(x.sent))}` : ''}</span>` : ''}</span></div>
    ${mine ? `<button class="delnote" data-editidea="${esc(id)}" aria-label="Edit idea">✎</button>` : `<button class="delnote" data-delidea="${esc(id)}" aria-label="Delete idea">×</button>`}</li>`;
}
const ideaDay = (at) => new Date(at).toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
// An idea counts as added once a recipe with that name (or containing it) is in the recipes.
const normName = (x) => String(x || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
// "View original": the dish's Source row, or else the link of the Planning idea it came from (matched by name)
function sourceOf(d) {
  const ok = (u) => /^https?:\/\//i.test(String(u || '').trim());
  if (ok(d.source)) return d.source.trim();
  const dn = normName(d.name);
  for (const x of Object.values(state.ideas || {})) {
    if (!x || !ok(x.url)) continue; const n = normName(x.name || ''); if (n.length < 4) continue;
    if (dn === n || dn.includes(n) || (dn.length >= 8 && n.includes(dn))) return x.url.trim();
  }
  return '';
}
// A Source row that isn't a web address is shown as plain text: "Purple People Cookbook" → "From the Purple People Cookbook"
function sourceTextHtml(t) {
  t = String(t || '').trim(); if (!t) return '';
  let line;
  if (/^from\b/i.test(t)) line = t[0].toUpperCase() + t.slice(1);
  else if (/^(the|a|an|my|our)\b/i.test(t) || /'s\b/i.test(t)) line = 'From ' + t;
  else if (/\b(cookbook|book|magazine|blog|website|kit|box|class|show)$/i.test(t)) line = 'From the ' + t;
  else line = 'From ' + t;
  return `<p class="srctext">${esc(line)}</p>`;
}
function sourceLinkHtml(d) {
  if (d.source && !/^https?:\/\//i.test(d.source.trim())) return sourceTextHtml(d.source); // plain text, e.g. a cookbook
  const u = sourceOf(d); if (!u) return '';
  let host = ''; try { host = new URL(u).hostname.replace(/^www\./, ''); } catch { return ''; }
  return `<a class="srclink" href="${esc(u)}" target="_blank" rel="noopener noreferrer">View original <span>${esc(host)}</span> ›</a>`;
}
function ideaRecipe(x) {
  const n = normName(x.name || ''); if (n.length < 4) return null;
  for (const meal of allMeals()) for (const d of meal.dishes) {
    const dn = normName(d.name);
    if (dn === n || (dn.includes(n)) || (dn.length >= 8 && n.includes(dn))) return meal;
  }
  return null;
}
function renderPlanning() {
  setTitle('Planning', false); setTab('planning');
  // keep a half-typed idea when the list redraws
  const added = Object.entries(state.ideas).filter(([, x]) => ideaRecipe(x)).sort((a, b) => (b[1].at || 0) - (a[1].at || 0));
  const isAdded = ([, x]) => !!ideaRecipe(x);
  const open = ideaList(false).filter((e) => !isAdded(e)), sent = ideaList(true).filter((e) => !isAdded(e));
  let h = banners() + planningSwitch('ideas');
  h += '<button class="btn addidea" id="addidea">＋ Add idea</button>';
  h += `<section class="card"><p class="section-label">Ideas${open.length ? ` (${open.length})` : ''}</p>`;
  h += open.length ? `<ul class="list idealist">${open.map(ideaRowHtml).join('')}</ul>`
    : '<p class="small">No ideas waiting. Tap Add idea; it shows up on both phones.</p>';
  h += '</section>';
  if (open.length) h += `<section class="card sendcard"><p class="section-label">Send to the recipe Claude</p>
    <p class="small">Copies the ${open.length === 1 ? 'idea' : `${open.length} ideas`} above as a message to paste to the recipe Claude, then marks ${open.length === 1 ? 'it' : 'them'} as sent.</p>
    <button class="btn" type="button" id="copyideas">Copy for recipe Claude</button></section>`;
  if (sent.length) h += `<details class="card ideasent"${ideasSentOpen ? ' open' : ''}><summary class="section-label">Sent to Claude (${sent.length})</summary>
    <ul class="list idealist">${sent.map(ideaRowHtml).join('')}</ul>
    <div class="sentbtns"><button class="btn ghost" type="button" id="unsendall">Move all back to Ideas</button><button class="btn outline-danger" type="button" id="clearsent">Clear sent ideas</button></div></details>`;
  if (added.length) h += `<details class="card ideasent"${ideasSentOpen ? ' open' : ''}><summary class="section-label">In the Recipe Book ✓ (${added.length})</summary>
    <ul class="list idealist">${added.map(([id, x]) => { const meal = ideaRecipe(x); return ideaRowHtml([id, x]).replace('<span class="ideaname">', `<a class="ideaadded" href="#/meal/${esc(meal.id)}">Open recipe ›</a><span class="ideaname">`); }).join('')}</ul></details>`;
  view().innerHTML = h;
}
let ideasSentOpen = false;
function ideasMessage(list) {
  return `Recipe ideas from the app's Planning tab. Please add each to the Archive tab of recipes.xlsx (not Recipes), so it shows in the app's Recipe Book under "Want to try", following the "Recipe ideas from the app" section of CLAUDE.md: the Main as its own entry with every column filled (Shop, Timer, Prep task), plus any side as a separate entry, using the idea's name in the dish name. Then run the checker and push. For a link, open the page and use that recipe. If an idea is too vague, suggest a recipe and check with me first.\n\n`
    + list.map(([, x], n) => `${n + 1}. ${ideaName(x).replace(/\n+/g, ' / ')}${x.url ? ` - ${x.url}` : ''} (from ${nameFor(x.email)})`).join('\n');
}
async function copyIdeas() {
  const list = ideaList(false).filter(([, x]) => !ideaRecipe(x)); if (!list.length) return;
  const msg = ideasMessage(list);
  let copied = false;
  try { await navigator.clipboard.writeText(msg); copied = true; } catch { /* shown below to copy by hand */ }
  const r = await formDialog(`<p class="picktitle">${copied ? 'Copied' : 'Copy this message'}</p>
    <p class="small">${copied ? 'Paste it to the recipe Claude.' : 'Select all of it, copy, and paste it to the recipe Claude.'} Mark ${list.length === 1 ? 'this idea' : `these ${list.length} ideas`} as sent?</p>
    <textarea class="dlg-input" rows="6" readonly>${esc(msg)}</textarea>
    <div class="row-btns"><button class="btn ghost" value="">Not yet</button><button class="btn" value="save">Mark as sent</button></div>`);
  if (r.value !== 'save') return;
  const now = Date.now(), ch = {};
  for (const [id, x] of list) ch[id] = { ...x, sent: now };
  writeIdeas(ch); toast('Marked as sent');
}
// A collection page: a grid of pictures; tap one for its details (Open recipe, View original, Add to Ideas).
function collectionRecipe(it) { // the full recipe for an idea: its Recipe ID, or a dish whose name contains it
  if (it.recipe) for (const meal of allMeals()) { const di = meal.dishes.findIndex((d) => d.id === it.recipe); if (di >= 0) return { meal, di }; }
  const meal = ideaRecipe({ name: it.name }); if (!meal) return null;
  const n = normName(it.name), di = meal.dishes.findIndex((d) => normName(d.name).includes(n) || n.includes(normName(d.name)));
  return { meal, di: di < 0 ? 0 : di };
}
const colPhotoKey = (c, it) => `c-${c.slug}-${slug(it.name)}`; // an idea without a picture in the repository can have one added in the app (Firestore photos/<key>)
// "No thanks" on a collection idea: shared (ideas/list nx: key -> { email, at }), shown in a folded list at the bottom.
// "Sounds good" (ideas/list ys) goes to the top; "No thanks" (nx) to a folded list. One or the other, or neither.
const noThanks = (key) => !!(state.noThanks || {})[key];
const soundsGood = (key) => !!(state.soundsGood || {})[key];
function setColMark(key, mark) { // 'yes', 'no' or null
  state.noThanks = state.noThanks || {}; state.soundsGood = state.soundsGood || {};
  const v = { email: myEmail(), at: Date.now() };
  if (mark === 'no') state.noThanks[key] = v; else delete state.noThanks[key];
  if (mark === 'yes') state.soundsGood[key] = v; else delete state.soundsGood[key];
  route();
  if (!state.firebase) { ls.set('local-nothanks', state.noThanks); ls.set('local-soundsgood', state.soundsGood); return; }
  setDoc(doc(state.firebase.db, 'ideas', 'list'), { nx: { [key]: mark === 'no' ? v : deleteField() }, ys: { [key]: mark === 'yes' ? v : deleteField() } }, { merge: true }).catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
const colMark = (key) => (soundsGood(key) ? 'yes' : noThanks(key) ? 'no' : null);
const setNoThanks = (key, on) => setColMark(key, on ? 'no' : null);
const inIdeas = (it) => Object.values(state.ideas || {}).some((x) => normName(ideaName(x)) === normName(it.name));
let colNopeOpen = false;
document.addEventListener('toggle', (e) => { if (e.target.classList && e.target.classList.contains('colnope')) colNopeOpen = e.target.open; }, true);
function renderCollection(sl) {
  const c = ((state.model && state.model.collections) || []).find((x) => x.slug === sl);
  if (!c) { if (state.model) location.replace('#/planning'); else view().innerHTML = '<p class="loading">Loading…</p>'; return; }
  setTitle('Planning', false); setTab('planning');
  let h = banners() + planningSwitch('c-' + c.slug);
  const all = c.items.map((it, i) => [it, i]), mk = ([it]) => colMark(colPhotoKey(c, it));
  const good = all.filter((x) => mk(x) === 'yes'), keep = all.filter((x) => !mk(x)), nope = all.filter((x) => mk(x) === 'no');
  h += `<p class="small colintro">${good.length + keep.length} ${good.length + keep.length === 1 ? 'idea' : 'ideas'}. Tap one for details, Sounds good or No thanks.</p>`;
  if (good.length) h += `<p class="section-label colhead">Sounds good (${good.length})</p><div class="colgrid colgood">${good.map((x) => card(x)).join('')}</div>${keep.length ? '<p class="section-label colhead">The rest</p>' : ''}`;
  h += '<div class="colgrid">';
  function card([it, i]) { const rec = collectionRecipe(it);
    const mark = colMark(colPhotoKey(c, it)), ref = `${esc(c.slug)}|${i}`;
    return `<div class="colcard" role="button" tabindex="0" data-colitem="${ref}"><span class="colimg"><i>🍪</i>${it.image ? `<img class="colpic" src="${esc(it.image)}" alt="" loading="lazy" referrerpolicy="no-referrer" onerror="this.remove()">` : `<span class="colphoto" data-photo="${esc(colPhotoKey(c, it))}" data-name="${esc(it.name)}" hidden></span>`}</span>
      <span class="colbody"><b>${esc(it.name)}</b>${it.text ? `<span class="coltext">${esc(it.text)}</span>` : ''}${rec ? '<em class="coltag">Recipe ✓</em>' : inIdeas(it) ? '<em class="coltag idea">In Ideas</em>' : ''}${mark === 'yes' ? '<em class="coltag good">Sounds good</em>' : ''}</span>
      <span class="colacts"><button type="button" class="colact yes${mark === 'yes' ? ' on' : ''}" data-colmark="${ref}|yes" aria-label="Sounds good" aria-pressed="${mark === 'yes'}">${ICONS.thumb}</button><button type="button" class="colact no${mark === 'no' ? ' on' : ''}" data-colmark="${ref}|no" aria-label="No thanks" aria-pressed="${mark === 'no'}">${ICONS.nope}</button></span></div>`; }
  h += keep.map(card).join('') + '</div>';
  if (nope.length) h += `<details class="card colnope"${colNopeOpen ? ' open' : ''}><summary class="section-label">No thanks (${nope.length})</summary><div class="colgrid">${nope.map(card).join('')}</div></details>`;
  view().innerHTML = h;
  paintPhotos();
}
async function collectionItem(sl, i) {
  const c = ((state.model && state.model.collections) || []).find((x) => x.slug === sl), it = c && c.items[+i]; if (!it) return;
  const rec = collectionRecipe(it), site = it.link ? (() => { try { return new URL(fixUrl(it.link)).hostname.replace(/^www\./, ''); } catch { return ''; } })() : '';
  const pk = colPhotoKey(c, it);
  const photoHtml = it.image ? `<img class="colbig" src="${esc(it.image)}" alt="" referrerpolicy="no-referrer" onerror="this.remove()">`
    : `<div class="colbigslot" data-photo="${esc(pk)}" data-name="${esc(it.name)}" hidden></div><div class="colphotobtns"><button type="button" class="photobtn" data-addphoto="${esc(pk)}" hidden>${ICONS.camera} Add photo</button><button type="button" class="photobtn" data-hasphoto="${esc(pk)}" data-replacephoto="${esc(pk)}" hidden>Replace photo</button><button type="button" class="photobtn" data-hasphoto="${esc(pk)}" data-removephoto="${esc(pk)}" data-name="${esc(it.name)}" hidden>Remove</button></div>`;
  setTimeout(paintPhotos, 0);
  const r = await formDialog(`${photoHtml}<p class="picktitle">${esc(it.name)}</p>${it.text ? `<p class="coldesc">${esc(it.text)}</p>` : ''}
    <div class="picklist">${rec ? '<button class="pickopt" value="recipe"><strong>Open recipe</strong><span class="small">The full recipe, with steps and shopping</span></button>' : ''}
      ${it.link ? `<a class="pickopt" href="${esc(fixUrl(it.link))}" target="_blank" rel="noopener"><strong>View original</strong><span class="small">${esc(site)}</span></a>` : ''}
      ${!rec && !inIdeas(it) ? '<button class="pickopt" value="idea"><strong>Add to Ideas</strong><span class="small">So the recipe Claude can write the full recipe</span></button>' : ''}
      ${!rec && inIdeas(it) ? '<p class="small">Already in your Ideas.</p>' : ''}</div>
    <div class="colmarks">${colMark(pk) === 'yes' ? '<button class="btn ghost" value="unmark">Not sure any more</button>' : `<button class="btn colyes" value="yes">${ICONS.thumb} Sounds good</button>`}${colMark(pk) === 'no' ? '<button class="btn ghost" value="unmark">Bring it back</button>' : '<button class="btn ghost colno" value="nothanks">No thanks</button>'}</div>
    <div class="row-btns"><button class="btn ghost" value="">Close</button></div>`);
  const before = colMark(pk);
  if (r.value === 'yes') { setColMark(pk, 'yes'); undoToast(`${it.name}: sounds good`, () => setColMark(pk, before)); return; }
  if (r.value === 'nothanks') { setColMark(pk, 'no'); undoToast(`${it.name}: no thanks`, () => setColMark(pk, before)); return; }
  if (r.value === 'unmark') { setColMark(pk, null); toast(before === 'no' ? `${it.name} is back` : `${it.name}: not sure any more`); return; }
  if (/^#\/collection\//.test(location.hash)) route(); // a photo added or removed in the dialog shows on the card
  if (r.value === 'recipe' && rec) location.hash = `#/meal/${rec.meal.id}${rec.meal.dishes.length > 1 ? '/' + rec.di : ''}`;
  if (r.value === 'idea') { writeIdeas({ [Date.now().toString(36) + Math.random().toString(36).slice(2, 6)]: { name: it.name, url: it.link ? fixUrl(it.link) : '', email: myEmail(), at: Date.now() } }); toast(`${it.name} added to Ideas`); route(); }
}
async function addIdea(name = '', url = '') { // the Add idea dialog (stays near the top: it opens the keyboard)
  const r = await formDialog(`<p class="picktitle">New recipe idea</p>
    <label class="field">Recipe name<input class="dlg-input" name="name" maxlength="120" placeholder="e.g. Salmon teriyaki rice bowls" value="${esc(name)}" autocomplete="off"></label>
    <label class="field">Link <span class="small">(optional)</span><input class="dlg-input" name="url" type="text" inputmode="url" autocapitalize="off" spellcheck="false" maxlength="${IDEA_MAX}" placeholder="Paste a recipe link" value="${esc(url)}" autocomplete="off"></label>
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button><button class="btn" value="save">Add idea</button></div>`);
  if (r.value !== 'save') return;
  const n = clean(r.form.name.value, 120), u = fixUrl(r.form.url.value);
  if (!n) { toast('Type the recipe name first'); addIdea('', r.form.url.value); return; }
  writeIdeas({ [Date.now().toString(36) + Math.random().toString(36).slice(2, 6)]: { name: n, url: u, email: myEmail(), at: Date.now() } });
  toast('Idea added');
}
async function editIdea(id) {
  const x = state.ideas[id]; if (!x) return;
  const r = await formDialog(`<p class="picktitle">Edit idea</p>
    <label class="field">Recipe name<input class="dlg-input" name="name" maxlength="120" value="${esc(ideaName(x))}" autocomplete="off"></label>
    <label class="field">Link <span class="small">(optional)</span><input class="dlg-input" name="url" type="text" inputmode="url" autocapitalize="off" spellcheck="false" maxlength="${IDEA_MAX}" value="${esc(x.url || '')}" autocomplete="off"></label>
    <div class="row-btns"><button class="btn outline-danger" value="delete" style="width:auto;margin-right:auto">Delete</button>${x.sent ? '<button class="btn ghost" value="unsend">Not sent</button>' : ''}<button class="btn ghost" value="">Cancel</button><button class="btn" value="save">Save</button></div>`);
  if (r.value === 'delete') { writeIdeas({ [id]: null }); undoToast('Idea deleted', () => writeIdeas({ [id]: x })); return; }
  if (r.value === 'unsend') { writeIdeas({ [id]: { ...x, sent: null } }); toast('Moved back to Ideas'); return; } // null, not left out: a saved merge would keep the old date
  if (r.value !== 'save') return;
  const name = clean(r.form.name.value, 120), url = fixUrl(r.form.url.value);
  if (!name) { toast('Type the recipe name, or tap Delete'); return; }
  if (name !== ideaName(x) || url !== (x.url || '')) { const { text, ...rest } = x; writeIdeas({ [id]: { ...rest, name, url } }); toast('Idea updated'); }
}

// ---------------------------------------------------------------- dish photos
// One photo per dish in Firestore photos/<dish ID> as { img: JPEG data URL, email, at }. The phone shrinks it first
// (longest side 1100 px, about 100-250 KB) so it fits in a document and the free plan. A dish's photo is only
// loaded when its recipe is opened (1 read), then kept on the phone.
const photoUnsubs = {};
function watchPhoto(key) {
  if (!state.firebase || photoUnsubs[key]) return;
  photoUnsubs[key] = onSnapshot(doc(state.firebase.db, 'photos', key), safely('photos', (snap) => {
    state.photos[key] = (snap.exists() && snap.data().img) || null; paintPhotos();
    if (state.photos[key] && thumbsLoaded && !state.thumbs[key] && !snap.metadata.fromCache) makeThumb(state.photos[key]).then((t) => writeThumb(key, t)).catch(() => {});
  }), (err) => { console.warn('photo', key, err); });
}
function paintPhotos() { // fill each dish's photo slot and its Add photo button
  document.querySelectorAll('[data-photo]').forEach((slot) => {
    const key = slot.dataset.photo; watchPhoto(key);
    const img = state.photos[key];
    if (img) { if (slot.dataset.src !== img) { slot.innerHTML = `<img src="${img}" alt="Photo of ${esc(slot.dataset.name)}">`; slot.dataset.src = img; } }
    else { slot.innerHTML = ''; slot.dataset.src = ''; }
    slot.hidden = !img;
    const unknown = state.photos[key] === undefined && !!state.firebase; // still loading
    document.querySelectorAll(`[data-addphoto="${CSS.escape(key)}"]`).forEach((b) => { b.hidden = !!img || unknown; });
    document.querySelectorAll(`[data-hasphoto="${CSS.escape(key)}"]`).forEach((b) => { b.hidden = !img; }); // Replace / Remove in the recipe menu
  });
}
const bookThumbs = () => Object.keys(state.thumbs).length > 0; // show the thumbnail column once any dish has a photo
function makeThumb(src) { // a 100 px square, centre-cropped, about 3-5 KB
  return new Promise((res, rej) => { const im = new Image(); im.onload = () => {
    const c = document.createElement('canvas'); c.width = c.height = 100; const m = Math.min(im.width, im.height);
    c.getContext('2d').drawImage(im, (im.width - m) / 2, (im.height - m) / 2, m, m, 0, 0, 100, 100); res(c.toDataURL('image/jpeg', 0.6)); };
  im.onerror = rej; im.src = src; });
}
function writeThumb(key, t) {
  if (t) state.thumbs[key] = t; else delete state.thumbs[key];
  if (!state.firebase) { try { ls.set('local-thumbs', state.thumbs); } catch { /* full */ } return; }
  setDoc(doc(state.firebase.db, 'photos', '_thumbs'), { t: { [key]: t || deleteField() } }, { merge: true }).catch(() => {});
}
const PHOTO_SHAPE = 4 / 3; // dish photos are saved this shape (wide), so the whole picture shows on the recipe
async function shrinkPhoto(file, crop) {
  const bmp = await createImageBitmap(file); // turned the right way up from the camera's orientation
  const r = crop || { x: 0, y: 0, w: bmp.width, h: bmp.height };
  const k = Math.min(1, 1100 / Math.max(r.w, r.h));
  const c = document.createElement('canvas'); c.width = Math.round(r.w * k); c.height = Math.round(r.h * k);
  c.getContext('2d').drawImage(bmp, r.x, r.y, r.w, r.h, 0, 0, c.width, c.height);
  let url = '';
  for (const q of [0.8, 0.7, 0.6, 0.5, 0.4]) { url = c.toDataURL('image/jpeg', q); if (url.length < 340000) break; }
  return url;
}
// Crop: drag the photo inside a frame the shape it's shown in; pinch or use the slider to zoom. Resolves with the
// part to keep (in the photo's own pixels), or null if cancelled.
function cropPhoto(file) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file), im = new Image();
    im.onerror = () => { URL.revokeObjectURL(url); reject(new Error('could not open the photo')); };
    im.onload = () => {
      let dlg = $('#cropdlg'); if (!dlg) { dlg = document.createElement('dialog'); dlg.id = 'cropdlg'; document.body.appendChild(dlg); }
      dlg.innerHTML = `<form method="dialog"><p class="picktitle">Choose what shows</p><p class="small" style="margin:0 0 10px">Drag the photo to move it. Pinch or use the slider to zoom.</p>
        <div class="cropframe"><img alt="" draggable="false"></div>
        <input type="range" class="cropzoom" min="1" max="4" step="0.01" value="1" aria-label="Zoom">
        <div class="row-btns"><button class="btn ghost" value="">Cancel</button><button class="btn" value="use">Use photo</button></div></form>`;
      const frame = dlg.querySelector('.cropframe'), img = dlg.querySelector('img'), zoom = dlg.querySelector('.cropzoom');
      img.src = url; const iw = im.naturalWidth, ih = im.naturalHeight;
      let FW = 0, FH = 0, s0 = 1, z = 1, ox = 0, oy = 0;
      const clamp = () => { const s = s0 * z; ox = Math.min(0, Math.max(FW - iw * s, ox)); oy = Math.min(0, Math.max(FH - ih * s, oy)); };
      const draw = () => { clamp(); img.style.width = iw * s0 * z + 'px'; img.style.transform = `translate(${ox}px, ${oy}px)`; };
      const zoomAt = (nz, cx, cy) => { nz = Math.min(4, Math.max(1, nz)); const k = nz / z; ox = cx - (cx - ox) * k; oy = cy - (cy - oy) * k; z = nz; zoom.value = z; draw(); };
      const pts = new Map(); let pinch = null;
      frame.addEventListener('pointerdown', (e) => { frame.setPointerCapture(e.pointerId); pts.set(e.pointerId, { x: e.clientX, y: e.clientY }); if (pts.size === 2) { const [a, b] = [...pts.values()]; pinch = { d: Math.hypot(a.x - b.x, a.y - b.y), z }; } });
      frame.addEventListener('pointermove', (e) => {
        const p = pts.get(e.pointerId); if (!p) return;
        const dx = e.clientX - p.x, dy = e.clientY - p.y; p.x = e.clientX; p.y = e.clientY;
        if (pts.size === 1 && !tpinch) { ox += dx; oy += dy; draw(); return; }
        if (tpinch) return; // two fingers on a touch screen: the touch handler below does the zoom
        const [a, b] = [...pts.values()], r = frame.getBoundingClientRect();
        if (pinch) zoomAt(pinch.z * Math.hypot(a.x - b.x, a.y - b.y) / pinch.d, (a.x + b.x) / 2 - r.left, (a.y + b.y) / 2 - r.top);
      });
      // Pinch with two fingers (touch events: what iPhones reliably hand over), zooming around the middle of the fingers.
      let tpinch = null;
      const two = (t) => { const r = frame.getBoundingClientRect(), [a, b] = [t[0], t[1]]; return { d: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY) || 1, cx: (a.clientX + b.clientX) / 2 - r.left, cy: (a.clientY + b.clientY) / 2 - r.top }; };
      frame.addEventListener('touchstart', (e) => { if (e.touches.length >= 2) { e.preventDefault(); const g = two(e.touches); tpinch = { d: g.d, z, cx: g.cx, cy: g.cy }; } }, { passive: false });
      frame.addEventListener('touchmove', (e) => {
        e.preventDefault(); if (!tpinch || e.touches.length < 2) return;
        const g = two(e.touches); ox += g.cx - tpinch.cx; oy += g.cy - tpinch.cy; tpinch.cx = g.cx; tpinch.cy = g.cy; // the fingers moving together also move the photo
        zoomAt(tpinch.z * g.d / tpinch.d, g.cx, g.cy);
      }, { passive: false });
      const tend = (e) => { if (e.touches.length < 2) tpinch = null; };
      frame.addEventListener('touchend', tend); frame.addEventListener('touchcancel', tend);
      ['gesturestart', 'gesturechange'].forEach((n) => frame.addEventListener(n, (e) => e.preventDefault())); // no page zoom on iPhone
      const up = (e) => { pts.delete(e.pointerId); if (pts.size < 2) pinch = null; };
      frame.addEventListener('pointerup', up); frame.addEventListener('pointercancel', up);
      frame.addEventListener('wheel', (e) => { e.preventDefault(); const r = frame.getBoundingClientRect(); zoomAt(z * (e.deltaY < 0 ? 1.1 : 0.9), e.clientX - r.left, e.clientY - r.top); }, { passive: false });
      zoom.addEventListener('input', () => zoomAt(+zoom.value, FW / 2, FH / 2));
      dlg.addEventListener('close', () => {
        URL.revokeObjectURL(url);
        if (dlg.returnValue !== 'use') { resolve(null); return; }
        const s = s0 * z; resolve({ x: -ox / s, y: -oy / s, w: FW / s, h: FH / s });
      }, { once: true });
      dlg.returnValue = ''; dlg.showModal();
      FW = frame.clientWidth; FH = frame.clientHeight; s0 = Math.max(FW / iw, FH / ih);
      ox = (FW - iw * s0) / 2; oy = (FH - ih * s0) / 2; draw(); // starts showing the middle, filling the frame
    };
    im.src = url;
  });
}
function pickPhoto(key) {
  const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/*';
  inp.addEventListener('change', async () => {
    const f = inp.files && inp.files[0]; if (!f) return;
    let crop; try { crop = await cropPhoto(f); } catch (e) { crop = undefined; } // if the crop screen can't open, keep the whole photo
    if (crop === null) return; // cancelled
    toast('Saving photo…', 10000);
    try { savePhoto(key, await shrinkPhoto(f, crop)); } catch (e) { toast('Couldn’t use that photo: ' + e.message, 4000); }
  });
  inp.click();
}
function removePhoto(key) {
  const old = state.photos[key]; if (!old) return;
  savePhoto(key, null); undoToast('Photo removed', () => savePhoto(key, old));
}
function savePhoto(key, img) {
  state.photos[key] = img; paintPhotos();
  if (img) makeThumb(img).then((t) => writeThumb(key, t)).catch(() => {}); else writeThumb(key, null);
  if (!state.firebase) { try { ls.set('local-photos', state.photos); } catch { /* full */ } if (img) toast('Photo saved'); return; }
  const ref = doc(state.firebase.db, 'photos', key);
  (img ? setDoc(ref, { img, email: myEmail(), at: Date.now() }) : deleteDoc(ref))
    .then(() => { if (img) toast('Photo saved'); })
    .catch((e) => toast('Could not save the photo: ' + (e.code || e.message), 5000));
}
async function photoMenu(key, name) {
  const dlg = formDialog(`<p class="picktitle">${esc(name)}</p>
    <div class="picklist"><button class="pickopt" value="replace"><strong>Replace photo</strong></button><button class="pickopt" value="remove"><strong>Remove photo</strong></button></div>
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button></div>`);
  $('#formdlg').classList.add('centered');
  const r = await dlg;
  if (r.value === 'replace') pickPhoto(key);
  else if (r.value === 'remove') removePhoto(key);
}

// ---------------------------------------------------------------- shopping notes
// Shared notes at the top of the shopping list, stored in Firestore notes/shopping as { n: { id: { text, email, at } } }.
// Notes and added items store who wrote them by email; the name shown is looked up live from profiles,
// so setting or changing a name in Settings relabels everything that person wrote.
const myEmail = () => (state.user && state.user.email ? state.user.email.toLowerCase() : 'local');
function nameFor(email, fallback) {
  if (!email) return fallback || '';
  const e = String(email).toLowerCase();
  if (e === 'local') return state.myName || 'Me';
  return state.names[e] || (e === myEmail() && state.myName) || email;
}
const fmtWhen = (at) => (at ? new Date(at).toLocaleDateString(undefined, { month: 'short', day: 'numeric' }) : ''); // just the date, e.g. "Nov 5"
function writeNotes(changes) {
  for (const [id, v] of Object.entries(changes)) { if (v) state.notes[id] = v; else delete state.notes[id]; }
  renderNotes();
  if (!state.firebase) { ls.set('local-notes', state.notes); return; }
  const n = {}; for (const [id, v] of Object.entries(changes)) n[id] = v || deleteField();
  setDoc(doc(state.firebase.db, 'notes', 'shopping'), { n }, { merge: true }).catch((e) => toast('Could not save note: ' + (e.code || e.message)));
}
const NOTE_LIMIT = 3; // notes per person
const myNoteCount = () => Object.values(state.notes).filter((x) => (x.email || '').toLowerCase() === myEmail()).length;
function addNote(text) {
  if (myNoteCount() >= NOTE_LIMIT) { toast(`You already have ${NOTE_LIMIT} notes. Delete one to add another.`); return false; }
  const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  writeNotes({ [id]: { text, email: myEmail(), at: Date.now() } });
  return true;
}
function notesListHtml() {
  const notes = Object.entries(state.notes).sort((a, b) => (b[1].at || 0) - (a[1].at || 0));
  if (!notes.length) return '';
  // notes tick like shopping items (stored with the shopping ticks, not counted in the shopping progress)
  return notes.map(([id, x]) => itemHtml(SHOP(), 'n-' + id,
    `<span class="body"><span class="notetext">${esc(x.text)}</span>
    <span class="sub">${esc(nameFor(x.email, x.by))}${x.at ? `<span class="notedate"> – ${esc(fmtWhen(x.at))}</span>` : ''}</span></span>${(x.email || '').toLowerCase() === myEmail()
      ? `<button class="delnote" data-editnote="${esc(id)}" aria-label="Edit note">✎</button>`
      : `<button class="delnote" data-delnote="${esc(id)}" aria-label="Delete note">×</button>`}`, 'extra note')).join('');
}
// Folded, the notes card is one line: the newest note, and how many more. Tap to see and tick them all.
let notesOpen = false;
function notesSummaryHtml() {
  const notes = Object.values(state.notes).sort((a, b) => (b.at || 0) - (a.at || 0)); if (!notes.length) return '';
  return `${ICONS.note}<span class="ns-closed"><span class="ns-first">${esc(notes[0].text)}</span>${notes.length > 1 ? `<span class="ns-more">+${notes.length - 1} more</span>` : ''}</span><span class="ns-open">Notes (${notes.length})</span>`;
}
document.addEventListener('toggle', (e) => { if (e.target.id === 'notescard') notesOpen = e.target.open; }, true);
function renderNotes() {
  const ul = $('#notelist'); if (!ul) return;
  ul.innerHTML = notesListHtml(); $('#notesummary').innerHTML = notesSummaryHtml();
  $('#notescard').hidden = !Object.keys(state.notes).length;
  refreshTicks();
}

// ---------------------------------------------------------------- items added to the shopping list
// Stored in Firestore shopping/extra as { i: { id: { name, amount, email, at } } }. Ticked like any other item.
const extraKey = (id) => 'x-' + id;
const extraKeys = () => Object.keys(state.extras).map(extraKey);
function writeExtras(changes) {
  for (const [id, v] of Object.entries(changes)) { if (v) state.extras[id] = v; else delete state.extras[id]; }
  renderExtras();
  if (!state.firebase) { ls.set('local-extras', state.extras); return; }
  const i = {}; for (const [id, v] of Object.entries(changes)) i[id] = v || deleteField();
  setDoc(doc(state.firebase.db, 'shopping', 'extra'), { i }, { merge: true }).catch((e) => toast('Could not save item: ' + (e.code || e.message)));
}
// Categories for added items: the shopping list's own sections, plus "Other".
const shopSections = () => (state.model ? state.model.shopping.map((sec) => sec.name) : []);
const extraSection = (x) => (shopSections().includes(x.section) ? x.section : 'Other');
const extraInCheck = (id, x) => !!(state.check || {})[extraKey(id)] && !isStaple(x.name) && !(state.dc || {})[extraKey(id)] && !(state.ticks[SHOP()] || {})[extraKey(id)];
function extrasListHtml(section, staplesOnly, onlyStore) { // onlyStore: just the items tagged for that store
  const items = Object.entries(state.extras).filter(([id, x]) => (staplesOnly ? isStaple(x.name) : extraSection(x) === section && !isStaple(x.name) && (onlyStore || !extraInCheck(id, x))) && (!onlyStore || (state.store || {})[extraKey(id)] === onlyStore)).sort((a, b) => (a[1].at || 0) - (b[1].at || 0));
  if (!items.length) return '';
  return items.map(([id, x]) => itemHtml(SHOP(), extraKey(id),
    `<span class="body"><strong>${esc(x.name)}</strong>${x.amount ? ` · ${esc(x.amount)}` : ''}<span class="sub">${(state.store || {})[extraKey(id)] ? `<span class="storechip">${esc(state.store[extraKey(id)])}</span> ` : ''}Added by ${esc(nameFor(x.email))}</span></span>${
      (x.email || '').toLowerCase() === myEmail()
        ? `<button class="delnote" data-editextra="${esc(id)}" aria-label="Edit ${esc(x.name)}">✎</button>`
        : `<button class="delnote" data-delextra="${esc(id)}" aria-label="Remove ${esc(x.name)}">×</button>`}`, 'extra', '', x.name)).join('');
}
function renderExtras() { // added items sit inside the shopping sections, so redraw the shopping list
  if (/^#\/shopping/.test(location.hash)) route();
}

// ---------------------------------------------------------------- "+" in the top bar (shopping list)
function formDialog(html) { // shows a small form dialog; resolves with the submit button's value and the form
  let dlg = $('#formdlg');
  if (!dlg) {
    dlg = document.createElement('dialog'); dlg.id = 'formdlg'; document.body.appendChild(dlg);
    // a tap outside the box is the same as Cancel
    dlg.addEventListener('click', (e) => { if (e.target !== dlg) return; const r = dlg.getBoundingClientRect();
      if (e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom) { dlg.returnValue = ''; dlg.close(); } });
  }
  dlg.className = ''; dlg.innerHTML = `<form method="dialog">${html}</form>`;
  dlg.returnValue = '';
  // Enter in a text box saves (otherwise the first button, Cancel or Remove, would be used)
  dlg.querySelectorAll('input').forEach((inp) => inp.addEventListener('keydown', (ev) => {
    if (ev.key === 'Enter') { ev.preventDefault(); const save = dlg.querySelector('button[value="save"]'); if (save) save.click(); }
  }));
  // Nothing to type in? Then no keyboard will open, so it sits in the middle of the screen with nothing focused.
  const typing = dlg.querySelector('input:not([type=checkbox]):not([readonly]), textarea:not([readonly]), select');
  if (!typing) dlg.classList.add('mid');
  return new Promise((resolve) => { dlg.addEventListener('close', () => resolve({ value: dlg.returnValue, form: dlg.querySelector('form') }), { once: true }); dlg.showModal(); if (!typing && document.activeElement) document.activeElement.blur(); });
}
const clean = (v, max) => String(v || '').replace(/\s+/g, ' ').trim().slice(0, max);
async function addMenu() {
  const full = myNoteCount() >= NOTE_LIMIT;
  const dlg = formDialog(`<p class="picktitle">Add to the shopping list</p>
    <div class="picklist">
      <button class="pickopt" value="item"><strong>Item</strong><span class="small">Something to buy, with an amount</span></button>
      <button class="pickopt" value="note"${full ? ' disabled' : ''}><strong>Note</strong><span class="small">${full ? `You have ${NOTE_LIMIT} notes. Delete one to add another.` : `A note for both of you (up to ${NOTE_LIMIT} each)`}</span></button>
    </div><div class="row-btns"><button class="btn ghost" value="">Cancel</button></div>`);
  $('#formdlg').classList.add('mid'); // no typing here, so it sits in the middle
  const r = await dlg;
  if (r.value === 'item') editItem(null);
  else if (r.value === 'note') {
    const nd = formDialog(`<p class="picktitle">New note</p>
      <input class="dlg-input" name="text" maxlength="200" placeholder="e.g. Coupon in the glovebox" autocomplete="off">
      <div class="row-btns"><button class="btn ghost" value="">Cancel</button><button class="btn" value="save">Add note</button></div>`);
    $('#formdlg').classList.add('mid'); // small enough to sit in the middle
    const n = await nd;
    const text = clean(n.form.text.value, 200);
    if (n.value === 'save' && text && addNote(text)) toast('Note added');
  }
}
async function editNote(id) { // your own notes: change the text or delete
  const x = state.notes[id]; if (!x) return;
  const r = await formDialog(`<p class="picktitle">Edit note</p>
    <input class="dlg-input" name="text" maxlength="200" value="${esc(x.text)}" autocomplete="off">
    <div class="row-btns"><button class="btn outline-danger" value="delete" style="width:auto;margin-right:auto">Delete</button><button class="btn ghost" value="">Cancel</button><button class="btn" value="save">Save</button></div>`);
  if (r.value === 'delete') { writeNotes({ [id]: null }); undoToast('Note deleted', () => writeNotes({ [id]: x })); return; }
  if (r.value !== 'save') return;
  const text = clean(r.form.text.value, 200);
  if (!text) { toast('Type the note, or tap Delete'); return; }
  if (text !== x.text) { writeNotes({ [id]: { ...x, text } }); toast('Note updated'); }
}
async function editItem(id) { // id null = new item; otherwise edit your own item
  const x = id ? state.extras[id] : null;
  const r = await formDialog(`<p class="picktitle">${x ? 'Edit item' : 'New item'}</p>
    <label class="field">Item<input class="dlg-input" name="name" maxlength="80" placeholder="e.g. Paper towels" value="${esc(x ? x.name : '')}" autocomplete="off"></label>
    <label class="field">Amount <span class="small">(optional)</span><input class="dlg-input" name="amount" maxlength="40" placeholder="e.g. 1 pack" value="${esc(x ? x.amount : '')}" autocomplete="off"></label>
    <label class="field">Category<select class="dlg-input" name="section">${[...shopSections(), 'Other'].map((sec) => `<option${(x ? extraSection(x) : 'Other') === sec ? ' selected' : ''}>${esc(sec)}</option>`).join('')}</select></label>
    <div class="row-btns">${x ? '<button class="btn outline-danger" value="delete" style="width:auto;margin-right:auto">Remove</button>' : ''}<button class="btn ghost" value="">Cancel</button><button class="btn" value="save">${x ? 'Save' : 'Add item'}</button></div>`);
  if (r.value === 'delete') { writeExtras({ [id]: null }); undoToast(`${x.name} removed`, () => writeExtras({ [id]: x })); return; }
  if (r.value !== 'save') return;
  const name = clean(r.form.name.value, 80), amount = clean(r.form.amount.value, 40), section = r.form.section.value;
  if (!name) { toast('Type the item name'); return; }
  if (x) writeExtras({ [id]: { ...x, name, amount, section } });
  else writeExtras({ [Date.now().toString(36) + Math.random().toString(36).slice(2, 6)]: { name, amount, section, email: myEmail(), at: Date.now() } });
  toast(x ? 'Item updated' : 'Item added');
}

// ---------------------------------------------------------------- ratings
// One record per meal in Firestore (ratings/<meal id>). It keeps the meal's names too,
// so the calendar can still show the rating after the recipe is removed from the sheet.
const myId = () => (state.user ? state.user.uid : 'local');
const votesNeeded = () => (state.firebase ? 2 : 1);
function ratingDoc(key) { // key: meal ID, meal name, or calendar value; ratings are stored under the main dish's ID
  const meal = mealByName(key);
  return (meal ? state.ratings[meal.rid] : state.ratings[key]) || null;
}
function ratingInfo(key) {
  const r = ratingDoc(key);
  const votes = Object.values((r && r.votes) || {}).filter((v) => typeof v === 'number');
  const mine = r && r.votes ? r.votes[myId()] || 0 : 0;
  const done = votes.length >= votesNeeded();
  const avg = votes.length ? votes.reduce((a, b) => a + b, 0) / votes.length : 0;
  return { record: r || null, count: votes.length, mine, done, avg };
}
const starsText = (avg, mine) => `★ ${avg.toFixed(1)} / 5.0${mine ? ` <span class="mine-stars">(${mine})</span>` : ''}`; // the average, then your own vote in brackets (lighter gold)
function setRating(meal, stars) {
  const id = meal.rid;
  const r = state.ratings[id] || (state.ratings[id] = { votes: { ...((ratingDoc(meal) || {}).votes || {}) } });
  Object.assign(r, { name: meal.name, main: meal.main.name, sides: meal.sides.map((d) => d.name) });
  r.votes = { ...(r.votes || {}) };
  if (stars) r.votes[myId()] = stars; else delete r.votes[myId()];
  route();
  if (!state.firebase) { ls.set('local-ratings', state.ratings); return; }
  setDoc(doc(state.firebase.db, 'ratings', id), {
    name: meal.name, main: meal.main.name, sides: meal.sides.map((d) => d.name),
    votes: { [myId()]: stars || deleteField() }, at: serverTimestamp(),
  }, { merge: true }).catch((e) => toast('Could not save rating: ' + (e.code || e.message)));
}
// ---------------------------------------------------------------- notes for next time
// One shared note per recipe (keyed on the main dish's ID). Written under the rating once you've rated;
// from the next day on it also shows at the top of the recipe, so you read it before cooking.
function writeNextTime(rid, v) {
  if (v) state.nextTime[rid] = v; else delete state.nextTime[rid];
  route();
  if (!state.firebase) { ls.set('local-nexttime', state.nextTime); return; }
  setDoc(doc(state.firebase.db, 'notes', 'nexttime'), { n: { [rid]: v || deleteField() } }, { merge: true }).catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
const nextTimeBy = (x) => `${esc(nameFor(x.email))}<span class="notedate"> – ${esc(new Date(x.at).toLocaleDateString(undefined, { month: 'short', day: 'numeric' }))}</span>`;
function nextTimeTopHtml(meal) { // shown at the top once the note is from an earlier day
  const x = state.nextTime[meal.rid]; if (!x || !x.text || dayKey(new Date(x.at)) >= dayKey(new Date())) return '';
  return `<section class="card nexttop">${ICONS.note}<div><p class="section-label">From last time</p><p class="nt-text">${esc(x.text)}</p><p class="small">${nextTimeBy(x)}</p></div></section>`;
}
function nextTimeCardHtml(meal) { // under the rating: add or edit the note (after you've rated, or if there already is one)
  const x = state.nextTime[meal.rid];
  if (!x && !ratingInfo(meal.name).mine) return '';
  return `<section class="card nextcard"><p class="section-label">Note for next time</p>${x
    ? `<div class="nt-row"><div><p class="nt-text">${esc(x.text)}</p><p class="small">${nextTimeBy(x)}</p></div><button class="delnote" data-editnext="${esc(meal.id)}" aria-label="Edit note">✎</button></div>`
    : `<button class="btn ghost" data-editnext="${esc(meal.id)}">＋ Add a note for next time</button>`}</section>`;
}
async function editNextTime(meal) {
  const x = state.nextTime[meal.rid];
  const r = await formDialog(`<p class="picktitle">Note for next time</p><p class="small" style="margin:0 0 8px">${esc(dinnerName(meal))}</p>
    <textarea class="dlg-input" name="text" rows="4" maxlength="400">${esc(x ? x.text : '')}</textarea>
    <div class="row-btns">${x ? '<button class="btn outline-danger" value="delete" style="width:auto;margin-right:auto">Delete</button>' : ''}<button class="btn ghost" value="">Cancel</button><button class="btn" value="save">Save</button></div>`);
  if (r.value === 'delete') { writeNextTime(meal.rid, null); undoToast('Note deleted', () => writeNextTime(meal.rid, x)); return; }
  if (r.value !== 'save') return;
  const text = String(r.form.text.value || '').replace(/[ \t]+/g, ' ').trim().slice(0, 400);
  if (!text) { if (x) { writeNextTime(meal.rid, null); undoToast('Note deleted', () => writeNextTime(meal.rid, x)); } return; }
  if (!x || text !== x.text) { writeNextTime(meal.rid, { text, email: myEmail(), at: Date.now() }); toast('Saved for next time'); }
}
function ratingCardHtml(meal) {
  const info = ratingInfo(meal.name);
  let status;
  if (info.done) status = `<strong class="avg">${starsText(info.avg, info.mine)}</strong> average of ${info.count} votes`;
  else if (info.mine) status = 'Your vote is in. Waiting for the other vote.';
  else if (info.count) status = 'The other vote is in. Add yours to see the average.';
  else status = 'Tap the stars to rate this meal. The average shows once you have both voted.';
  return `<section class="card rate" id="${meal.id}-rate"><p class="section-label">Rate this meal</p>
    <div class="stars-input" role="radiogroup" aria-label="Your rating">${[1, 2, 3, 4, 5].map((n) =>
      `<button class="star${n <= info.mine ? ' on' : ''}" data-rate="${n}" data-meal="${meal.id}" aria-label="${n} star${n > 1 ? 's' : ''}">★</button>`).join('')}</div>
    <p class="small">${info.mine ? `You gave ${info.mine} star${info.mine > 1 ? 's' : ''}. Tap it again to remove your vote. ` : ''}${status}</p></section>`;
}

// ---------------------------------------------------------------- calendar store
const dayKey = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const keyToDate = (k) => { const [y, m, d] = k.split('-').map(Number); return new Date(y, m - 1, d, 12); };
const fmtDay = (d, opts = { weekday: 'short', month: 'short', day: 'numeric' }) => d.toLocaleDateString(undefined, opts);
function weekStart(offset) { const d = new Date(); d.setHours(12, 0, 0, 0); d.setDate(d.getDate() - d.getDay() + offset * 7); return d; }
const allMeals = () => (state.model ? [...state.model.meals, ...(state.model.past || [])] : []);
const mealByName = (v) => (v && typeof v === 'string' ? allMeals().find((x) => x.rid === v || x.name === v) || null : null); // by ID (or name)
const planKey = (v) => { const meal = mealByName(v); return meal ? meal.rid : v; }; // calendar value -> meal ID
const mealById = (id) => allMeals().find((x) => x.id === id) || null;
// A day holds dinner (state.plan, as always) plus optional breakfast, lunch and dessert (state.planX).
const SLOTS = [['breakfast', 'Breakfast'], ['lunch', 'Lunch'], ['dinner', 'Dinner'], ['dessert', 'Dessert']];
const slotName = (slot) => (/^dessert\d+$/.test(slot) ? 'Dessert' : (SLOTS.find((x) => x[0] === slot) || [, 'Dinner'])[1]);
// A day can have several desserts: the first is 'dessert', more are 'dessert2', 'dessert3' … (shown after it).
const daySlots = (day) => { const more = Object.keys(state.planX[day] || {}).filter((k) => /^dessert\d+$/.test(k) && state.planX[day][k]).sort((a, b) => parseInt(a.slice(7), 10) - parseInt(b.slice(7), 10)); return [...SLOTS, ...more.map((k) => [k, 'Dessert'])]; };
const nextDessertSlot = (day) => { const x = state.planX[day] || {}; if (!x.dessert) return 'dessert'; let i = 2; while (x['dessert' + i]) i++; return 'dessert' + i; };
const slotValue = (day, slot) => (slot === 'dinner' ? state.plan[day] : (state.planX[day] || {})[slot]);
function planList() { // every planned thing: [day, value, slot]
  const out = Object.entries(state.plan).map(([k, v]) => [k, v, 'dinner']);
  for (const [k, slots] of Object.entries(state.planX)) for (const [slot, v] of Object.entries(slots || {})) if (v) out.push([k, v, slot]);
  return out;
}
function setPlan(day, mealName, slot = 'dinner') { // mealName: recipe meal name or ID, { text } for a custom entry, or null to remove
  if (slot === 'dinner') { writePlan({ [day]: mealName || null }); return; }
  const cur = { ...(state.planX[day] || {}) };
  if (mealName) cur[slot] = mealName; else delete cur[slot];
  if (Object.keys(cur).length) state.planX[day] = cur; else delete state.planX[day];
  route();
  if (!state.firebase) { ls.set('local-planx', state.planX); return; }
  setDoc(doc(state.firebase.db, 'calendar', 'plan'), { x: { [day]: { [slot]: mealName || deleteField() } }, at: serverTimestamp() }, { merge: true })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
function writePlan(changes) { // { 'YYYY-MM-DD': value or null }, saved together
  const d = {};
  for (const [day, v] of Object.entries(changes)) {
    if (v) state.plan[day] = v; else delete state.plan[day];
    d[day] = v || deleteField();
  }
  route();
  if (!state.firebase) { ls.set('local-plan', state.plan); return; }
  setDoc(doc(state.firebase.db, 'calendar', 'plan'), { d, at: serverTimestamp() }, { merge: true })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
function markDone(day, slot) { // Meals page: mark today's breakfast / lunch / dinner / dessert finished (or not), shared
  const cur = { ...(state.planDone[day] || {}) }, on = !cur[slot];
  if (on) cur[slot] = true; else delete cur[slot];
  if (Object.keys(cur).length) state.planDone[day] = cur; else delete state.planDone[day];
  route();
  if (!state.firebase) { ls.set('local-plandone', state.planDone); return; }
  setDoc(doc(state.firebase.db, 'calendar', 'plan'), { f: { [day]: { [slot]: on || deleteField() } }, at: serverTimestamp() }, { merge: true })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
function moveSlot(from, to, slot) { // drag and drop a breakfast / lunch / dessert: move, or swap with the other day's
  const a = slotValue(from, slot), b = slotValue(to, slot); if (from === to || !a) return;
  const put = (day, v) => { const cur = { ...(state.planX[day] || {}) }; if (v) cur[slot] = v; else delete cur[slot]; if (Object.keys(cur).length) state.planX[day] = cur; else delete state.planX[day]; };
  put(to, a); put(from, b); route();
  if (!state.firebase) { ls.set('local-planx', state.planX); return; }
  setDoc(doc(state.firebase.db, 'calendar', 'plan'), { x: { [to]: { [slot]: a }, [from]: { [slot]: b || deleteField() } }, at: serverTimestamp() }, { merge: true })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
function movePlan(from, to) { // drag and drop: move, or swap if the target day already has something
  if (from === to || !state.plan[from]) return;
  writePlan({ [to]: state.plan[from], [from]: state.plan[to] || null });
}
function nextPlanned(mealName) { // soonest date (today or later) this meal is planned for
  const today = dayKey(new Date());
  const key = planKey(mealName);
  return planList().filter(([k, v]) => k >= today && planKey(v) === key).map(([k]) => k).sort()[0] || null;
}

function updateSync(fromCache) {
  if (!state.firebase) state.sync = 'local';
  else if (!state.user) state.sync = 'none';
  else if (state.dbError) state.sync = 'error';
  else if (!navigator.onLine) state.sync = 'offline';
  else if (lastSnapPending) state.sync = 'pending';
  else if (fromCache) state.sync = 'pending';
  else state.sync = 'ok';
  renderSync();
}
let syncWait = 0;
function renderSync(late) {
  const el = $('#sync');
  // "Syncing…" only if it's still going after about 2 seconds (most saves are instant); offline and errors show at once
  if (state.sync === 'pending' && !late) { if (el.classList.contains('pending')) return; if (!syncWait) { el.className = 'sync ok'; syncWait = setTimeout(() => { syncWait = 0; if (state.sync === 'pending') renderSync(true); }, 2000); } return; }
  clearTimeout(syncWait); syncWait = 0;
  const labels = { ok: 'Synced', pending: 'Syncing…', offline: lastSnapPending ? 'Offline · will sync' : 'Offline', local: 'This phone only', none: 'Signed out', error: 'Sync error' };
  el.className = 'sync ' + state.sync; el.lastElementChild.textContent = labels[state.sync] || '';
  el.title = labels[state.sync] || ''; el.setAttribute('aria-label', el.title); // all synced: nothing shows; otherwise a colored dot with a word or two
}
addEventListener('online', () => updateSync(false));
addEventListener('offline', () => updateSync(true));

// ---------------------------------------------------------------- recipe loading
async function fetchOk(url, type) {
  const r = await fetch(url, { cache: 'no-store' });
  if (!r.ok) throw new Error(`HTTP ${r.status}`);
  return type === 'buf' ? r.arrayBuffer() : r.text();
}
// Recipes come only from recipes.xlsx in the GitHub repository (see CLAUDE.md).
async function fetchRows() {
  return rowsFromWorkbook(XLSX.read(await fetchOk('recipes.xlsx', 'buf'), { type: 'array' }));
}
function setRows(rows, info) {
  const model = buildModel(rows);
  if (!model.meals.length && !model.past.length) throw new Error('No recipes found in recipes.xlsx. Is there a tab named "Recipes" with the usual columns?');
  const sig = JSON.stringify(rows);
  const changed = sig !== state.rowsSig;
  state.rowsSig = sig; state.model = model; setTimeout(syncGuestFeast, 0); setTimeout(resetAgainTicks, 0);
  ls.set('recipes-cache', rows);
  state.recipeInfo = info; ls.set('recipes-info', info);
  if (changed) route();
}
let loading = null;
async function loadRecipes() {
  if (loading) return loading;
  loading = (async () => {
    try {
      setRows(await fetchRows(), { at: Date.now(), error: '' });
      state.recipesFresh = true; tidyOldLists();
    } catch (e) {
      // keep showing the last recipes that loaded (they're saved on the phone)
      console.warn('Recipe load failed', e);
      const info = { ...(state.recipeInfo || {}), error: 'Could not load the latest recipes: ' + e.message };
      state.recipeInfo = info; ls.set('recipes-info', info);
      if (!state.model || location.hash.startsWith('#/settings')) route();
    } finally { loading = null; }
  })();
  return loading;
}

// ---------------------------------------------------------------- weekly shopping list turnover
// When a new list (newer List date) arrives: items added in the app that were ticked on the old list are
// removed (bought), unticked ones carry over, and the old list's ticks are deleted. Only lists OLDER than the
// one this phone has loaded are touched, so a phone that hasn't loaded the new list can't wipe its ticks.
// Runs only with freshly loaded recipes and ticks.
const tidied = new Set();
function tidyOldLists() {
  const cur = autoShop() ? 'auto' : state.model && state.model.shopList; // switching to the automatic list retires the dated lists
  if (!cur || !state.recipesFresh || (state.firebase && !(ticksLoaded && extrasLoaded))) return;
  for (const id of Object.keys(state.ticks)) {
    const m = id === 'shopping' ? [id, ''] : id.match(/^shopping-(.+)$/); // 'shopping' = record from before lists had dates
    if (!m || !(m[1] < cur) || tidied.has(id)) continue;
    tidied.add(id);
    const ticked = state.ticks[id] || {};
    const bought = Object.keys(state.extras).filter((x) => ticked[extraKey(x)]);
    if (bought.length) writeExtras(Object.fromEntries(bought.map((x) => [x, null])));
    deleteTicks(id);
  }
}
function deleteTicks(id) {
  delete state.ticks[id];
  if (!state.firebase) { ls.set('local-ticks', state.ticks); return; }
  deleteDoc(doc(state.firebase.db, 'ticks', id)).catch((e) => console.warn('could not delete ticks', id, e));
}

// ---------------------------------------------------------------- cooking together: dinner time, timers, who makes what
// One shared record, cooking/session: { timers: { id: {...} } }
function writeSession(part, key, value) { // part: 'timers'; value null = delete
  const cur = state.session[part] || (state.session[part] = {});
  if (value == null) delete cur[key]; else cur[key] = value;
  if (!state.firebase) { ls.set('local-session', state.session); renderTimers(); route(); return; }
  renderTimers();
  setDoc(doc(state.firebase.db, 'cooking', 'session'), { [part]: { [key]: value == null ? deleteField() : value } }, { merge: true })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
const dishKey = (d) => d.canon || d.id || 'd-' + slug(d.name); // a dish in several meals shares one key

// Step timers: "Roast 20-25 minutes" gets a 20-minute timer button. Timers are shared, so both phones see them.
function stepMinutes(text) {
  const t = String(text || '');
  let m = /(\d+)(?:\s*(?:-|–|to)\s*\d+)?\s*(?:minutes?|mins?)\b/i.exec(t);
  if (m) return +m[1];
  m = /(\d+)(?:\s*(?:-|–|to)\s*\d+)?\s*(?:hours?|hrs?)\b/i.exec(t);
  return m ? +m[1] * 60 : 0;
}
const timerLabel = (d, st) => st.timer || `${shortName(d)}: step ${st.num}`;
function runningTimerFor(step) { return Object.entries(state.session.timers || {}).find(([, t]) => t.step === step) || null; }
// More (or less) time: +1 / −1 on a running timer adds or takes off a minute; +1 / +2 / +5 on one that's going off starts it again for that long.
// Once time is added, the timer also shows how long it's been going out of its new total (e.g. 6:10 / 7:00).
const timerStart = (t) => t.start || t.ends - ((t.mins || 0) + (t.extra || 0)) * 60000;
function addTime(id, n) {
  const t = (state.session.timers || {})[id]; if (!t) return;
  const now = Date.now(), start = timerStart(t), ends = t.ends <= now ? now + n * 60000 : Math.max(now, t.ends + n * 60000); // −1 with under a minute left: it goes off now
  alarmed.delete(id); delete lastRing[id];
  writeSession('timers', id, { ...t, start, ends, extra: (t.extra || 0) + n });
}
const clock = (ms) => { const sec = Math.max(0, Math.round(ms / 1000)); return `${Math.floor(sec / 60)}:${String(sec % 60).padStart(2, '0')}`; };
function finishTimer(id) { // a timer that has gone off: tapping it ends it and ticks off its step
  const t = (state.session.timers || {})[id]; if (!t) return;
  writeSession('timers', id, null);
  if (t.step && t.meal && !(state.ticks[t.meal] || {})[t.step]) setTick(t.meal, t.step, true);
}
async function timerTap(label, mins, mealId, step) {
  const run = runningTimerFor(step);
  if (run && run[1].ends <= Date.now()) { finishTimer(run[0]); return; }
  if (run) { if (await confirmDialog(`Cancel the "${run[1].label}" timer?`, 'Cancel timer')) writeSession('timers', run[0], null); return; }
  startTimer(label, mins, mealId, step);
}
function startTimer(label, mins, mealId, step) {
  const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
  writeSession('timers', id, { label, mins, start: Date.now(), ends: Date.now() + mins * 60000, meal: mealId, step: step || '', by: myEmail() });
  audioUnlock(); updateWakeLock();
  toast(`Timer started: ${mins < 1 ? Math.round(mins * 60) + ' sec' : mins + ' min'}`);
}
// Quick timer (clock button at the top of a recipe): any length, any name, shared like the step timers.
async function quickTimer() {
  // numbered in order through the day (Quick Timer 1, 2, 3 ...), never the same as one still running
  const today = dayKey(new Date()), last = ls.get('quick-timer-n', {}), used = new Set(Object.values(state.session.timers || {}).map((t) => t.label));
  let n = (last.day === today ? last.n : 0) + 1; while (used.has(`Quick Timer ${n}`)) n++;
  const pr = formDialog(`<p class="picktitle">Quick timer</p>
    <label class="small" for="qtname">Name</label><input id="qtname" class="dlg-input" name="qname" maxlength="40" autocomplete="off" value="Quick Timer ${n}">
    <div class="qtquick">${[1, 2, 3, 4, 5].map((m) => `<button class="btn ghost" value="m${m}">${m} min</button>`).join('')}</div>
    <label class="small" for="qtmins">Or how many minutes</label>
    <div class="customrow"><input id="qtmins" name="qmins" type="number" inputmode="decimal" min="0.1" max="600" step="any" placeholder="e.g. 12 (or .5 for 30 seconds)"><button class="btn" value="save">Start</button></div>
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button></div>`);
  requestAnimationFrame(() => { const i = $('#qtname'); if (i) { i.focus(); i.select(); } }); // start typing to replace the name
  const r = await pr;
  if (!r.value) return;
  const mins = r.value.startsWith('m') ? +r.value.slice(1) : parseFloat(r.form.qmins.value);
  if (!(mins > 0)) { toast('Type how many minutes'); return; }
  const label = String(r.form.qname.value || '').replace(/\s+/g, ' ').trim().slice(0, 40) || `Quick Timer ${n}`;
  const meal = location.hash.startsWith('#/meal/') ? decodeURIComponent(location.hash.split('/')[2] || '') : '';
  if (label === `Quick Timer ${n}`) ls.set('quick-timer-n', { day: today, n });
  startTimer(label, Math.min(600, mins), meal, '');
}
document.addEventListener('click', (e) => { if (e.target.closest('#quicktimer')) quickTimer(); });
const alarmed = new Set();
let timerTick = null;
// Count-up steps that have been started (steaks out of the fridge, marinating) also sit in the timer bar, counting up,
// with ✓ to tick the step off as finished. They stay on the step and the Head start card too.
function countUpsRunning() { return allMeals().flatMap((m) => sinceRunning(m).map(({ d, st }) => ({ m, d, st, v: (state.ticks[m.id] || {})[startKey(st.key)] }))); }
function countUpRowHtml({ m, st, v }) {
  const label = st.timer || st.text.replace(/\s*\(.*?\)/g, '').split(/[.,;]/)[0];
  return `<div class="timer countup"><a href="#/meal/${esc(m.id)}" class="tlabel">${esc(label)}</a><span class="tleft">↑ ${esc(sinceText(v, st.countUp, true))}</span><button class="tadd" data-cudone="${esc(m.id)}|${esc(st.key)}" aria-label="Done: tick this step">✓</button></div>`;
}
function renderTimers() {
  const bar = $('#timerbar'); if (!bar) return;
  const list = Object.entries(state.session.timers || {}).sort((a, b) => a[1].ends - b[1].ends), ups = countUpsRunning();
  const any = list.length + ups.length > 0;
  bar.hidden = !any;
  document.body.classList.toggle('has-timers', any);
  const cookBar = $('#cooktimers');
  if (cookBar) cookBar.hidden = !any;
  if (!any) { clearInterval(timerTick); timerTick = null; bar.innerHTML = ''; if (cookBar) cookBar.innerHTML = ''; markTimerButtons(); return; }
  const now = Date.now();
  bar.innerHTML = ups.map(countUpRowHtml).join('') + list.map(([id, t]) => {
    const left = Math.round((t.ends - now) / 1000), done = left <= 0;
    if (done && !alarmed.has(id)) { alarmed.add(id); lastRing[id] = now; alarm(t.label, (t.by || '').toLowerCase() === myEmail()); }
    else if (done && (t.by || '').toLowerCase() === myEmail() && now - (lastRing[id] || 0) > 5000 && now - t.ends < 15 * 60000) { lastRing[id] = now; ring(3); } // keeps going until someone taps it
    const mm = Math.floor(Math.abs(left) / 60), ss = String(Math.abs(left) % 60).padStart(2, '0');
    const theirs = t.by && t.by.toLowerCase() !== myEmail();
    const who = theirs ? ` <span class="towner">· ${esc(nameFor(t.by))}</span>` : '', st = timerStart(t);
    if (done) return `<div class="timer done" data-tid="${esc(id)}" role="button" aria-label="Timer done: tap to finish"><span class="tlabel">${esc(t.label)}${who}</span><span class="tleft">Done!</span>
      <span class="tadds">${[1, 2, 5].map((n) => `<button class="tadd" data-addtime="${esc(id)}|${n}">+${n} min</button>`).join('')}<span class="tfinish">Tap to finish ✓</span></span></div>`;
    return `<div class="timer" data-tid="${esc(id)}"><a href="#/meal/${esc(t.meal || '')}" class="tlabel">${esc(t.label)}${who}</a>${t.extra ? `<span class="tsofar" title="Time so far / total">${clock(now - st)} / ${clock(t.ends - st)}</span>` : ''}<span class="tleft">${mm}:${ss}</span><button class="tadd tsub" data-addtime="${esc(id)}|-1" aria-label="Take off a minute">−1</button><button class="tadd" data-addtime="${esc(id)}|1" aria-label="Add a minute">+1</button><button class="tclose" data-stoptimer="${esc(id)}" aria-label="Cancel timer">×</button></div>`;
  }).join('');
  if (cookBar) cookBar.innerHTML = bar.innerHTML; // cook mode covers the screen, so it shows the timers too
  if (!timerTick) timerTick = setInterval(renderTimers, 1000);
  markTimerButtons();
}
// timer buttons on steps: filled in and counting down while their timer runs
function markTimerButtons() {
  const now = Date.now();
  document.querySelectorAll('.item.keep').forEach((x) => x.classList.remove('keep')); // a step with a timer going stays visible with "Hide checked" on
  for (const t of Object.values(state.session.timers || {})) if (t.step) document.querySelectorAll(`.item[data-key="${CSS.escape(t.step)}"]`).forEach((x) => x.classList.add('keep'));
  document.querySelectorAll('.cooktimer[data-cookstep]').forEach((btn) => { // the timer button in cook mode
    const run = runningTimerFor(btn.dataset.cookstep);
    const left = run ? Math.round((run[1].ends - now) / 1000) : 0;
    btn.classList.toggle('running', !!run && left > 0);
    btn.classList.toggle('rang', !!run && left <= 0);
    btn.innerHTML = !run ? `${ICONS.timer} Start ${btn.dataset.mins} min timer` : left > 0 ? `${ICONS.timer} ${Math.floor(left / 60)}:${String(left % 60).padStart(2, '0')} · tap to cancel` : `${ICONS.bell} Done · tap to clear`;
  });
  document.querySelectorAll('[data-timer][data-step]').forEach((btn) => {
    const run = runningTimerFor(btn.dataset.step);
    btn.classList.toggle('running', !!run && run[1].ends > now);
    btn.classList.toggle('rang', !!run && run[1].ends <= now);
    const side = btn.classList.contains('tb-side'); // the round button on the right of a step: short labels
    if (!run) { btn.innerHTML = side ? `${ICONS.timer}<span>${btn.dataset.timer}m</span>` : `${ICONS.timer} ${btn.dataset.timer} min`; return; }
    const left = Math.round((run[1].ends - now) / 1000), clock = `${Math.floor(left / 60)}:${String(left % 60).padStart(2, '0')}`;
    btn.innerHTML = side ? (left > 0 ? `${ICONS.timer}<span>${clock}</span>` : `${ICONS.bell}<span>Done</span>`)
      : left > 0 ? `${ICONS.timer} ${clock} · tap to cancel` : `${ICONS.bell} Done · tap to clear`;
  });
}
let audioCtx = null;
// Sound and vibration only on the phone that started the timer; the other phone just shows it.
function audioUnlock() { try { audioCtx = audioCtx || new (window.AudioContext || window.webkitAudioContext)(); if (audioCtx.state === 'suspended') audioCtx.resume(); } catch { /* no sound */ } }
const lastRing = {};
function alarm(label, mine) {
  toast(`Time's up: ${label} · tap the timer to finish`, 8000);
  if (mine) ring();
}
function ring(beeps = 6) {
  if (navigator.vibrate) navigator.vibrate(beeps > 3 ? [400, 150, 400, 150, 800] : [400, 150, 400]);
  try {
    audioCtx = audioCtx || new (window.AudioContext || window.webkitAudioContext)();
    for (let i = 0; i < beeps; i++) {
      const o = audioCtx.createOscillator(), g = audioCtx.createGain(), t0 = audioCtx.currentTime + i * 0.5;
      o.frequency.value = 880; g.gain.setValueAtTime(0.0001, t0); g.gain.exponentialRampToValueAtTime(0.4, t0 + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, t0 + 0.35);
      o.connect(g); g.connect(audioCtx.destination); o.start(t0); o.stop(t0 + 0.4);
    }
  } catch { /* sound not available */ }
}

// Cook mode: one step at a time, big text
let cook = null; // { meal, dish }
// Cook mode's "All" tab (dish -1): the combined order as one list, each step still the dish's own (same ticks).
function combinedDish(meal) {
  return { name: 'All dishes', type: 'Combined', color: 0, chip: 'chip-0', dc: 'dc0', anchor: `${meal.id}-combined`, combined: true,
    steps: meal.combined.map((x, i) => ({ ...x.s, num: i + 1, dishNum: x.s.num, dish: x.d })),
    groups: meal.dishes.flatMap((x) => x.groups.map((g) => ({ name: `${cookTabName(meal, x)}${g.name ? ' · ' + g.name : ''}`, items: g.items }))) };
}
const cookDishOf = (meal) => (cook.dish === -1 && meal.combined ? combinedDish(meal) : meal.dishes[Math.max(0, cook.dish)]);
const stepDish = (d, st) => (st.dish ? [st.dish, { ...st, num: st.dishNum }] : [d, st]); // the real dish and step behind a combined step
function openCook(mealId, dish = 0) {
  const meal = mealById(mealId); if (!meal) return;
  if (dish === -1 && !meal.combined) dish = 0;
  cook = { meal: meal.id, dish: dish === -1 ? -1 : Math.min(dish, meal.dishes.length - 1), step: null };
  renderCook();
}
function renderCook() {
  let el = $('#cookmode');
  if (!cook) { if (el) el.remove(); document.body.classList.remove('cooking'); return; }
  const meal = mealById(cook.meal); if (!meal) { cook = null; renderCook(); return; }
  if (!el) { el = document.createElement('div'); el.id = 'cookmode'; document.body.appendChild(el); }
  document.body.classList.add('cooking');
  curScale = scaleOf(meal.rid);
  const d = cookDishOf(meal), ticks = state.ticks[meal.id] || {}, n = d.steps.length;
  if (cook.step == null) { const i = d.steps.findIndex((x) => !ticks[x.key]); cook.step = i < 0 ? n : i; }
  const others = meal.dishes.length > 1 ? `<div class="cooknext"><p class="small">Cook another part of the meal:</p>${meal.dishes.map((x, i) => { if (i === cook.dish || !x.steps.length) return '';
    const left = x.steps.filter((st2) => !ticks[st2.key]).length;
    return `<button class="btn ghost ${x.chip}" data-cook="dish:${i}">${esc(x.name)}<span class="small">${left ? `${left} step${left > 1 ? 's' : ''} to go` : 'Done ✓'}</span></button>`; }).join('')}</div>` : '';
  // A wheel of steps: the current one in the middle at full size; the ones around it smaller and fainter
  // (done ones in green). Scroll it, tap a nearby step, or use Back / Next.
  el.innerHTML = `<div class="cookhead"><button class="cookx" data-cook="close" aria-label="Close cook mode">×</button>
      <div class="cooktabs">${meal.combined ? `<button class="chip-all${cook.dish === -1 ? ' on' : ''}" data-cook="dish:-1">All</button>` : ''}${meal.dishes.map((x, i) => `<button class="${x.chip}${i === cook.dish ? ' on' : ''}" data-cook="dish:${i}">${esc(cookTabName(meal, x))}</button>`).join('')}</div></div>
    <div class="cookdishrow"><p class="cookdish ${d.dc}"><span>${esc(d.type)}</span><b class="cd-name">${esc(d.name)}</b></p>${d.groups.length ? `<button class="btn ghost cookingsbtn" data-cook="ings">${ICONS.list} Ingredients</button>` : ''}</div>
    <div class="cooksheet" id="cooksheet" hidden><div class="cs-back" data-cook="ingsclose"></div><div class="cs-panel"><div class="cs-head"><strong>Ingredients · ${esc(shortName(d))}</strong><button class="cookx" data-cook="ingsclose" aria-label="Close">×</button></div>
      <div class="cs-body">${d.groups.map((g) => `${g.name ? `<h4>${esc(g.name)}</h4>` : ''}<ul class="list ings">${g.items.map((it) => `<li class="ing">${it.amount ? `<span class="amt">${esc(scaleText(it.amount))}</span> ` : ''}${esc(it.text)}</li>`).join('')}</ul>`).join('')}</div></div></div>
    <div class="cookwheel" id="cookwheel"><div class="cw-pad"></div>
      ${d.steps.map((st, i) => { const cu = countUpStep(meal.id, st.key), mins = cu ? 0 : stepMinutes(st.text); return `<div class="cw-step" data-cwi="${i}" data-cwkey="${esc(st.key)}">
        <p class="cookcount">${st.dish ? `<span class="cw-dish ${st.dish.chip}">${esc(cookTabName(meal, st.dish))}</span>` : ''}Step ${esc(st.num)} of ${n}<span class="cw-donemark"> · done</span></p>
        <p class="cooktext">${esc(st.text)}</p>${(() => { const used = st.amount ? scaleText(st.amount) : stepIngredients(st.dish || d, st.text); return used ? `<p class="cookused">${esc(used)}</p>` : ''; })()}${cu ? `<div class="curow">${sinceHtml(meal, st.key)}${countBtnHtml(meal, st.key, true)}</div>` : ''}
        ${mins ? `<button class="btn ghost cooktimer" data-cook="timer" data-cookstep="${esc(st.key)}" data-mins="${mins}">${ICONS.timer} Start ${mins} min timer</button>` : ''}
        <button class="btn ghost cw-untick" data-cook="untick">↺ Mark not done</button></div>`; }).join('')}
      <div class="cw-step cw-end" data-cwi="${n}"><div class="cw-dishdone"><p class="cookdone">${esc(d.name)} is done 🎉</p>${others}</div>
        <div class="cw-serve"><p class="cookdone">Time to eat! 🍽️</p><ul class="servelist">${meal.dishes.map((x) => `<li><span class="${x.chip}">✓</span> ${esc(x.name)}</li>`).join('')}</ul>
          <button class="btn ghost" data-addphoto="${esc(dishKey(meal.main))}" hidden>${ICONS.camera} Photo of the plate</button><button class="btn" data-cook="close">Close cook mode</button></div></div>
      <div class="cw-pad"></div></div>
    <div class="timerbar cooktimers" id="cooktimers" hidden></div>
    <div class="cookfoot"><button class="btn ghost" data-cook="back" id="cookback">‹ Back</button><button class="btn" data-cook="done" id="cooknextbtn">Next ›</button></div>`;
  const on = el.querySelector('.cooktabs .on'); // keep the chosen dish's tab in view
  if (on) on.scrollIntoView({ block: 'nearest', inline: 'center' });
  renderTimers(); refreshSince(); paintPhotos(); // paintPhotos: shows "Photo of the plate" if the dish has no photo yet
  fitCookName();
  sizeWheel(); wheelTo(cook.step, false);
  const w = $('#cookwheel');
  w.addEventListener('scroll', onWheelScroll, { passive: true });
  // a hard swipe keeps all its momentum; once the wheel stops, it settles on the nearest step
  if ('onscrollend' in window) w.addEventListener('scrollend', settleWheel);
  else w.addEventListener('scroll', () => { clearTimeout(settleTimer); settleTimer = setTimeout(settleWheel, 140); }, { passive: true });
  w.addEventListener('touchstart', () => { fingerDown = true; }, { passive: true });
  w.addEventListener('touchend', () => { fingerDown = false; setTimeout(() => { if (Date.now() - lastWheelScroll > 120) settleWheel(); }, 150); }, { passive: true }); // let go without a fling
}
// Cook mode's dish tabs use just the key food word: "Lemon-Herb Chicken Cutlets" → "Chicken", "Roasted Baby
// Potatoes" → "Potatoes", "Chicken Pot Pie with Biscuit Topping" → "Pot Pie". If two dishes in the meal would
// get the same word, they keep their longer names.
const TAB_PAIRS = ['green beans', 'pot pie', 'garlic bread', 'lettuce wraps', 'pork belly', 'sweet potatoes', 'sweet potato', 'fried rice', 'black beans', 'brussels sprouts', 'mashed potatoes', 'french fries', 'mac and cheese'];
const TAB_SHAPES = new Set(['wedges', 'fries', 'cutlets', 'bites', 'skewers', 'strips', 'fillets', 'filets', 'tenders', 'medallions', 'kebabs', 'chunks', 'slices', 'pieces', 'patties', 'thighs', 'breasts']);
const titleCase = (t) => t.replace(/\b\w/g, (c) => c.toUpperCase());
function keyWord(name) {
  const w = name.replace(/\s+with\s+.*$/i, '').split(',')[0].trim().split(/\s+/);
  while (w.length > 1 && TAB_SHAPES.has(w[w.length - 1].toLowerCase())) w.pop(); // "Steak Bites" → "Steak", "Potato Wedges" → "Potato"
  const n = w.join(' '), low = n.toLowerCase();
  for (const p of TAB_PAIRS) if (low.endsWith(p)) return titleCase(n.slice(n.length - p.length));
  return titleCase(w[w.length - 1].replace(/^[^A-Za-z]+|[^A-Za-z]+$/g, '')) || shortName({ name });
}
function cookTabName(meal, d) {
  const k = keyWord(d.name);
  return meal.dishes.filter((x) => keyWord(x.name) === k).length > 1 ? shortName(d) : k;
}
function fitCookName() { // shrink the dish name (20px down to 16px) to fit one line; if it still can't, wrap it evenly
  const el = $('#cookmode .cd-name'); if (!el) return;
  el.style.fontSize = ''; el.style.whiteSpace = 'nowrap';
  const ps = getComputedStyle(el.parentElement), avail = el.parentElement.clientWidth - parseFloat(ps.paddingLeft) - parseFloat(ps.paddingRight) - 2;
  const base = parseFloat(getComputedStyle(el).fontSize), need = el.scrollWidth;
  if (need > avail) el.style.fontSize = Math.max(16, Math.floor(base * avail / need * 10) / 10) + 'px';
  el.style.whiteSpace = '';
}
function sizeWheel() { // room above the first step and below the last, so each can sit in the middle
  const w = $('#cookwheel'); if (!w) return;
  w.querySelectorAll('.cw-pad').forEach((x) => { x.style.height = Math.max(0, w.clientHeight / 2 - 60) + 'px'; });
}
addEventListener('resize', () => { if (cook) { sizeWheel(); wheelTo(cook.step, false); } });
function wheelTo(i, smooth) {
  const w = $('#cookwheel'); const el = w && w.querySelector(`[data-cwi="${i}"]`); if (!el) return;
  w.scrollTo({ top: el.offsetTop - (w.clientHeight - el.offsetHeight) / 2, behavior: smooth ? 'smooth' : 'auto' });
  markWheel(i);
}
function markWheel(cur) { // size/fade each step by its distance from the current one; done ones turn green
  if (!cook) return; const w = $('#cookwheel'); if (!w) return;
  cook.step = cur;
  const t = state.ticks[cook.meal] || {}, last = w.querySelectorAll('.cw-step').length - 1;
  w.querySelectorAll('.cw-step').forEach((el) => {
    const dist = Math.min(3, Math.abs(+el.dataset.cwi - cur));
    for (let k = 0; k < 4; k++) el.classList.toggle('cw-d' + k, k === dist);
    if (el.dataset.cwkey) el.classList.toggle('ticked', !!t[el.dataset.cwkey]);
  });
  const end = w.querySelector('.cw-end'), ml = mealById(cook.meal); // every step of the meal done: the end becomes "Time to eat!"
  if (end && ml) end.classList.toggle('alldone', ml.keys.every((k) => t[k]));
  const back = $('#cookback'), next = $('#cooknextbtn');
  if (back) back.disabled = cur === 0;
  if (next) next.hidden = cur >= last;
}
let wheelRaf = 0, settleTimer = 0, fingerDown = false, lastWheelScroll = 0;
function settleWheel() {
  const w = $('#cookwheel'); if (!w || !cook || fingerDown) return;
  const el = w.querySelector(`[data-cwi="${cook.step}"]`); if (!el) return;
  const off = el.offsetTop - (w.clientHeight - el.offsetHeight) / 2 - w.scrollTop;
  if (Math.abs(off) > 2) w.scrollTo({ top: w.scrollTop + off, behavior: 'smooth' });
}
function onWheelScroll() { // the step nearest the middle becomes the current one
  lastWheelScroll = Date.now();
  cancelAnimationFrame(wheelRaf);
  wheelRaf = requestAnimationFrame(() => {
    const w = $('#cookwheel'); if (!w || !cook) return;
    const mid = w.scrollTop + w.clientHeight / 2; let best = cook.step, bd = Infinity;
    w.querySelectorAll('.cw-step').forEach((el) => { const dd = Math.abs(el.offsetTop + el.offsetHeight / 2 - mid); if (dd < bd) { bd = dd; best = +el.dataset.cwi; } });
    if (best !== cook.step) markWheel(best);
  });
}
function cookAction(a) {
  if (!cook) return;
  const meal = mealById(cook.meal); const d = cookDishOf(meal);
  if (a === 'ings') { $('#cooksheet').hidden = false; return; }
  if (a === 'ingsclose') { $('#cooksheet').hidden = true; return; }
  if (a === 'close') { // back to the recipe, at the step you were on
    const cur = d.steps[cook.step], anchor = cur ? (cur.dish ? `${cur.dish.anchor}-s${cur.dishNum}` : `${d.anchor}-s${cur.num}`) : d.combined ? `${meal.id}-combined` : d.anchor; cook = null; renderCook(); route();
    const sec = document.getElementById(anchor); if (sec) scrollTo(0, sec.getBoundingClientRect().top + scrollY - 120);
    return;
  }
  if (a.startsWith('dish:')) { cook.dish = +a.slice(5); cook.step = null; renderCook(); return; }
  if (a === 'back') { wheelTo(Math.max(0, cook.step - 1), true); return; }
  const st = d.steps[cook.step]; if (!st) return;
  if (a === 'timer') { timerTap(timerLabel(...stepDish(d, st)), stepMinutes(st.text), meal.id, st.key); return; }
  if (a === 'untick') { setTick(meal.id, st.key, false); markWheel(cook.step); return; }
  if (a === 'done') { if (!(state.ticks[meal.id] || {})[st.key]) setTick(meal.id, st.key, true); wheelTo(cook.step + 1, true); }
}

// Last made and times made: calendar days before today, plus the dish's "Made" row in the spreadsheet
// (times made before the calendar). A side served in a current meal also counts that meal's calendar days.
const pastDays = (rid) => { const today = dayKey(new Date()); return [...new Set([...planList().filter(([k, v]) => k < today && planKey(v) === rid).map(([k]) => k), ...((state.madeOff || {})[rid] || []).filter((k) => k <= today)])].sort(); }; // calendar days, plus days marked "We made it" (today counts at once)
// "We made it": a meal made without being on the calendar. Saved as a day, so it counts like a calendar day (times made, Made before, off the shopping list).
function writeMadeOff(rid, list) {
  if (list.length) state.madeOff[rid] = list; else delete state.madeOff[rid];
  route();
  if (!state.firebase) { ls.set('local-madeoff', state.madeOff); return; }
  setDoc(doc(state.firebase.db, 'history', 'adjust'), { m: { [rid]: list.length ? list : deleteField() } }, { merge: true }).catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
async function madeItFor(meal) {
  const today = dayKey(new Date()), y = new Date(); y.setDate(y.getDate() - 1); const yest = dayKey(y);
  const r = await formDialog(`<p class="picktitle">We made ${esc(dinnerName(meal))}</p>
    <p class="small">When? It counts as made that day, moves to Made before and comes off the shopping list.</p>
    <div class="picklist"><button class="pickopt" value="${today}"><strong>Today</strong></button><button class="pickopt" value="${yest}"><strong>Yesterday</strong></button></div>
    <div class="madeitdate"><input type="date" class="dlg-input" id="madeitday" max="${today}" value="${today}"><button class="btn ghost" value="pick">Use this day</button></div>
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button></div>`);
  let day = r.value === 'pick' ? ($('#madeitday').value || '') : r.value;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day || '')) return;
  if (day > today) day = today;
  const before = [...((state.madeOff || {})[meal.rid] || [])];
  writeMadeOff(meal.rid, [...new Set([...before, day])].sort());
  undoToast(`${dinnerName(meal)}: marked as made`, () => writeMadeOff(meal.rid, before));
}
function lastMade(meal) { return pastDays(meal.rid).pop() || null; }
// calendar + spreadsheet. A side in a meal without its own Made row shares the main's (they were made together).
// A side split off from a meal ("Made with" row): the days that meal was on the calendar, up to when the side was split off
const withDays = (dish) => (dish.madeWith && dish.madeWith.id ? pastDays(dish.madeWith.id).filter((k) => !dish.madeWith.until || k <= dish.madeWith.until) : []);
const countedOne = (meal, dish) => pastDays(meal.rid).length + withDays(dish).length + (dish.madeBefore != null ? dish.madeBefore : (meal.main.madeBefore || 0));
const countedMade = (meal, dish = meal.main) => (dish.group ? dish.group.reduce((n, x) => n + countedOne(x.meal, x.dish), 0) : countedOne(meal, dish)); // a shared side: every meal it's in
const madeCount = (meal, dish = meal.main) => Math.max(0, countedMade(meal, dish) + (Number(state.madeAdjust[dishKey(dish)]) || 0)); // plus your change
function writeAdjust(id, delta) {
  if (delta) state.madeAdjust[id] = delta; else delete state.madeAdjust[id];
  route();
  if (!state.firebase) { ls.set('local-adjust', state.madeAdjust); return; }
  setDoc(doc(state.firebase.db, 'history', 'adjust'), { a: { [id]: delta || deleteField() } }, { merge: true }).catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
async function madeMenu(meal, dish) { // press and hold a Recipe Book line: times made (and your rating)
  const id = dishKey(dish), counted = countedMade(meal, dish);
  const rateable = dish === meal.main; // a side served in a current meal shares the meal's rating
  const before = rateable ? ratingInfo(meal.name).mine : 0;
  let n = madeCount(meal, dish), stars = before;
  const dlg = formDialog(`<p class="picktitle">${esc(dish.name)}</p>
    <button class="btn calbtn" value="cal">${ICONS.cal} Add to calendar</button>
    <p class="small menulabel">Times made</p>
    <div class="stepper"><button type="button" class="btn ghost" data-step="-1" aria-label="One less">−</button><output id="madeval">${n}</output><button type="button" class="btn ghost" data-step="1" aria-label="One more">+</button></div>
    <p class="small menulabel">Photo</p>
    <div class="menuphoto" data-photo="${esc(id)}" data-name="${esc(dish.name)}" hidden></div>
    <div class="menuphotobtns"><button type="button" class="photobtn" data-addphoto="${esc(id)}" hidden>${ICONS.camera} Add photo</button><button type="button" class="photobtn" data-hasphoto="${esc(id)}" data-replacephoto="${esc(id)}" hidden>Replace</button><button type="button" class="photobtn" data-hasphoto="${esc(id)}" data-removephoto="${esc(id)}" data-name="${esc(dish.name)}" hidden>Remove</button></div>
    ${rateable ? `<p class="small menulabel">Your rating</p><div class="menustars">${[1, 2, 3, 4, 5].map((k) => `<button type="button" data-menustar="${k}" aria-label="${k} star${k > 1 ? 's' : ''}">★</button>`).join('')}</div>` : ''}
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button><button class="btn" value="save">Save</button></div>
    ${rateable ? '<div class="row-btns retirerow"><button class="btn ghost" value="madeit">✓ We made it (pick the day)</button></div>' : ''}
    <div class="row-btns retirerow">${(state.retired || {})[id] ? '<button class="btn ghost" value="unretire">Bring it back</button>' : '<button class="btn ghost retirebtn" value="retire">Retire (we didn’t like it)</button>'}</div>`);
  const f = $('#formdlg');
  f.classList.add('centered'); // no keyboard here, so it can sit in the middle
  paintPhotos();
  const paint = () => f.querySelectorAll('[data-menustar]').forEach((b) => b.classList.toggle('on', +b.dataset.menustar <= stars));
  paint();
  f.querySelectorAll('[data-menustar]').forEach((b) => b.addEventListener('click', () => { const k = +b.dataset.menustar; stars = stars === k ? 0 : k; paint(); }));
  f.querySelectorAll('[data-step]').forEach((b) => b.addEventListener('click', () => { n = Math.max(0, Math.min(999, n + Number(b.dataset.step))); $('#madeval').textContent = n; }));
  const r = await dlg;
  if (r.value === 'cal') { pickDayFor(meal, dish.type === 'Dessert' ? 'dessert' : dish.type === 'Breakfast' ? 'breakfast' : 'dinner'); return; }
  if (r.value === 'madeit') { madeItFor(meal); return; }
  if (r.value === 'retire') { setRetired(id, true); undoToast(`${dish.name} retired`, () => setRetired(id, false)); return; }
  if (r.value === 'unretire') { setRetired(id, false); toast(`${dish.name} is back`); return; }
  if (r.value !== 'save') return;
  let saved = false;
  if (n !== madeCount(meal, dish)) { writeAdjust(id, n - counted); saved = true; }
  if (rateable && stars !== before) { setRating(meal, stars || null); saved = true; }
  if (saved) toast('Saved');
}
const timesText = (n) => (n === 1 ? 'Made once' : n === 2 ? 'Made twice' : `Made ${n} times`);
function lastMadeText(meal, dish = meal.main) {
  const k = (dish.group ? dish.group.flatMap((x) => [lastMade(x.meal), withDays(x.dish).pop()]) : [lastMade(meal), withDays(dish).pop()]).filter(Boolean).sort().pop(), n = madeCount(meal, dish);
  if (!n) return 'Not made yet';
  if (!k) return timesText(n) + (dish.madeNote ? ` · last ${dish.madeNote}` : '');
  const days = Math.round((keyToDate(dayKey(new Date())) - keyToDate(k)) / 86400000);
  const ago = days <= 0 ? 'today' : days === 1 ? 'yesterday' : days < 14 ? `${days} days ago` : days < 60 ? `${Math.round(days / 7)} weeks ago` : `${Math.round(days / 30)} months ago`;
  return `${timesText(n)} · last ${ago}`;
}
// Suggestions for a day: well rated, and not had in a while (never made counts as a while)
function suggestions(day) {
  const today = keyToDate(dayKey(new Date()));
  return allMeals().filter((x) => x.kind === 'Main' && !isRetired(x) && !plannedElsewhere(x.rid, day) && planKey(state.plan[day]) !== x.rid)
    .map((x) => { const k = lastMade(x), ri = ratingInfo(x.name); const weeks = k ? (today - keyToDate(k)) / 604800000 : 8;
      return { x, score: (ri.done ? ri.avg : 3.5) + Math.min(weeks, 8) * 0.3 }; })
    .sort((a, b) => b.score - a.score).slice(0, 3).map((o) => o.x);
}

// whether the folded "Usually have" card is open, kept across redraws (ticking redraws the list)
let staplesOpen = false, mealChipsOpen = false; // folded cards on the shopping list (remembered while the app is open)
document.addEventListener('toggle', (e) => { if (e.target.matches && e.target.matches('details.mealfold')) mealChipsOpen = e.target.open; }, true);
document.addEventListener('toggle', (e) => { if (e.target.matches && e.target.matches('details.staples')) staplesOpen = e.target.open; }, true);
// Staples: items we usually have. They sit in their own folded card and don't count toward the list.
const stapleId = (name) => 's-' + slug(name);
const isStaple = (name) => !!state.staples[stapleId(name)];
function toggleStaple(name) {
  const id = stapleId(name), on = !isStaple(name);
  if (on) state.staples[id] = { name, by: myEmail() }; else delete state.staples[id];
  toast(on ? `"${name}" moved to Usually have` : `"${name}" is back on the list`);
  if (!state.firebase) { ls.set('local-staples', state.staples); route(); return; }
  route();
  setDoc(doc(state.firebase.db, 'shopping', 'staples'), { s: { [id]: on ? { name, by: myEmail() } : deleteField() } }, { merge: true })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
// press and hold a shopping item to mark it as a staple. Any movement or scrolling cancels the hold:
// once the page starts scrolling the phone stops reporting finger movement, so scroll and cancel events are watched too.
let holdTimer = null, held = false, liftAt = 0;
// After a press-and-hold opens a menu, the phone sends a tap where the finger lifts. That tap (and only that one,
// within a moment of lifting) is ignored, so it can't press a button in the menu or tick the item. Later taps all count.
const markLift = () => { if (held) { held = false; liftAt = Date.now(); } };
document.addEventListener('pointerup', markLift, true); document.addEventListener('touchend', markLift, true);
document.addEventListener('click', (e) => { if (liftAt && Date.now() - liftAt < 450) { liftAt = 0; e.preventDefault(); e.stopImmediatePropagation(); } else liftAt = 0; }, true);
document.addEventListener('pointerdown', (e) => {
  const it = e.target.closest('.item[data-name], .bookrow[data-dish]'); if (!it || state.guest) return;
  held = false; const x0 = e.clientX, y0 = e.clientY, sy = scrollY;
  const stop = () => { clearTimeout(holdTimer); for (const [t, f] of offs) document.removeEventListener(t, f, true); removeEventListener('scroll', stop, true); };
  const moved = (ev) => { const p = ev.touches ? ev.touches[0] : ev; if (!p || Math.hypot(p.clientX - x0, p.clientY - y0) > 8) stop(); };
  const offs = [['pointermove', moved], ['touchmove', moved], ['pointercancel', stop], ['pointerup', stop], ['touchend', stop]];
  for (const [t, f] of offs) document.addEventListener(t, f, { capture: true, passive: true });
  addEventListener('scroll', stop, { capture: true, passive: true });
  clearTimeout(holdTimer);
  holdTimer = setTimeout(() => { stop(); if (Math.abs(scrollY - sy) > 2) return; held = true; liftAt = 0; if (navigator.vibrate) navigator.vibrate(25);
    if (it.matches('.bookrow')) { const meal = mealById(it.dataset.meal); if (meal) madeMenu(meal, meal.dishes[+it.dataset.dish]); } else if (it.dataset.line) lineMenu(it.dataset.line); else stapleMenu(it.dataset.name, it.classList.contains('extra') ? it.dataset.key : ''); }, 400); // press and hold: 0.4 seconds
});
document.addEventListener('contextmenu', (e) => { if (e.target.closest('.item[data-name], .bookrow')) e.preventDefault(); });
// No browser "Open link address / Copy link" menu when pressing and holding parts of the app (they're links underneath).
document.addEventListener('change', (e) => { const sel = e.target.closest('[data-dishfilter]'); if (sel) { ls.set('shop-dish-filter', sel.value); route(); } });
// Text boxes keep their menu, for copy and paste.
document.addEventListener('contextmenu', (e) => { if (!e.target.closest('input, textarea, [contenteditable="true"]')) e.preventDefault(); });
// Press and hold a shopping line: change how much to buy (shared, with who changed it), or mark it as usually have.
// A changed amount belongs to the meals the line was for at the time; if that changes, the recipe amount is back.
function forList(parts) { // "Butter Chicken, Thanksgiving Dinner (Turkey, Gravy)"
  const out = new Map();
  for (const x of parts) { const k = mealLabel(x.meal); if (!out.has(k)) out.set(k, new Set()); if (isFeast(x.meal) && x.dish) out.get(k).add(cookTabName(x.meal, x.dish)); }
  return [...out].map(([k, ds]) => (ds.size ? `${k} (${[...ds].join(', ')})` : k)).join(', ');
}
const lineParts = (l) => (l.done ? l.parts : l.open);
const lineFor = (l) => [...new Set(lineParts(l).map((x) => x.rid))].sort().join(',');
function amtOverride(l) { const o = (state.amtOver || {})[l.key]; return o && o.for === lineFor(l) ? o : null; }
function saveAmt(key, val) {
  state.amtOver = state.amtOver || {}; if (val) state.amtOver[key] = val; else delete state.amtOver[key];
  route();
  if (!state.firebase) { ls.set('local-amt', state.amtOver); return; }
  setDoc(doc(state.firebase.db, 'shopping', 'bought'), { amt: { [key]: val || deleteField() } }, { mergeFields: [new FieldPath('amt', key)] })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
const STORES = ['Marukai', 'Costco', 'Ace']; // anything else is the usual ("Standard") store
function setStore(key, v) {
  state.store = state.store || {}; if (v) state.store[key] = v; else delete state.store[key];
  route();
  if (!state.firebase) { ls.set('local-store', state.store); return; }
  setDoc(doc(state.firebase.db, 'shopping', 'bought'), { store: { [key]: v || deleteField() } }, { mergeFields: [new FieldPath('store', key)] })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
async function lineMenu(key) {
  setTimeout(() => { const sel = $('#storesel'); if (sel) sel.addEventListener('change', () => { setStore(key, sel.value); toast(sel.value ? `${sel.value} item` : 'Standard store'); }); }, 0);
  const l = shopLines().find((x) => x.key === key); if (!l) return;
  const on = isStaple(l.item), o = amtOverride(l), recipeAmt = amountText(lineParts(l)) || 'as needed';
  const forTxt = forList(lineParts(l));
  const r = await formDialog(`<p class="picktitle">${esc(l.item)}</p>
    <p class="small" style="margin:0 0 10px">For: ${esc(forTxt)} · the recipe${lineParts(l).length > 1 ? 's' : ''} call${lineParts(l).length > 1 ? '' : 's'} for ${esc(recipeAmt)}${o ? `<br>Changed to ${esc(o.text)} by ${esc(nameFor(o.by, 'someone'))}` : ''}</p>
    <label class="small" for="amtin">How much to buy</label>
    <input id="amtin" name="amt" maxlength="40" autocomplete="off" value="${esc(o ? o.text : recipeAmt === 'as needed' ? '' : recipeAmt)}" placeholder="e.g. 1½ dozen">
    <label class="small" for="storesel" style="display:block;margin-top:10px">Store</label>
    <select id="storesel" class="dlg-input" name="store">${['', ...STORES].map((x) => `<option value="${x}"${((state.store || {})[key] || '') === x ? ' selected' : ''}>${x || 'Standard'}</option>`).join('')}</select>
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button><button class="btn" value="save">Save amount</button></div>
    <div class="row-btns linemenu-more">${o ? '<button class="btn ghost" value="reset">Use the recipe amount</button>' : ''}<button class="btn ghost" value="staple">${on ? 'Put it back on the list' : 'We usually have this'}</button><button class="btn ghost" value="check">${(state.check || {})[key] ? 'Stop checking the pantry' : 'Check the pantry first'}</button></div>`);
  if (r.value === 'staple') { toggleStaple(l.item); return; }
  if (r.value === 'check') { const was = !!(state.check || {})[key]; setCheck(key, !was); toast(was ? `${l.item}: no longer checked first` : `${l.item}: check the pantry first`); return; }
  if (r.value === 'reset') { saveAmt(key, null); return; }
  if (r.value !== 'save') return;
  const text = String(r.form.amt.value || '').replace(/\s+/g, ' ').trim().slice(0, 40);
  if (!text || text === recipeAmt) { if (o) saveAmt(key, null); return; }
  if (o && o.text === text) return;
  saveAmt(key, { text, by: myEmail(), at: Date.now(), for: lineFor(l) });
}
async function stapleMenu(name, storeKey) { // storeKey: an item you added yourself, which can also have a store
  const on = isStaple(name);
  if (storeKey) setTimeout(() => { const sel = $('#storesel'); if (sel) sel.addEventListener('change', () => { setStore(storeKey, sel.value); toast(sel.value ? `${sel.value} item` : 'Standard store'); }); }, 0);
  const r = await formDialog(`<p class="picktitle">${esc(name)}</p><p class="small" style="margin:0 0 12px">${on ? 'You marked this as something you usually have.' : 'Usually have this at home? Staples move to a folded "Usually have" card and don’t count toward the list.'}</p>
    ${storeKey ? `<label class="small" for="storesel" style="display:block">Store</label><select id="storesel" class="dlg-input" name="store" style="margin-bottom:12px">${['', ...STORES].map((x) => `<option value="${x}"${((state.store || {})[storeKey] || '') === x ? ' selected' : ''}>${x || 'Standard'}</option>`).join('')}</select>` : ''}
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button><button class="btn" value="save">${on ? 'Put it back on the list' : 'We usually have this'}</button></div>
    ${storeKey ? `<div class="row-btns linemenu-more"><button class="btn ghost" value="check">${(state.check || {})[storeKey] ? 'Stop checking the pantry' : 'Check the pantry first'}</button></div>` : ''}`);
  if (r.value === 'save') toggleStaple(name);
  if (r.value === 'check' && storeKey) { const was = !!(state.check || {})[storeKey]; setCheck(storeKey, !was); toast(was ? `${name}: no longer checked first` : `${name}: check the pantry first`); }
}

// ---------------------------------------------------------------- automatic shopping list
// Built from the ingredients of every current meal, plus anything planned for today or later, combined by
// shopping name. Ticking a line marks it "bought" for the meals it's for (shopping/bought). A meal's bought
// marks are used up once one of its calendar days has passed since they were set (it's been cooked).
function shopMeals() {
  if (!state.model) return [];
  if (state.guest) return state.model.meals.filter((m) => (state.guest.meals || {})[m.id]); // a guest shops for the feast only
  const today = dayKey(new Date()), seen = new Set(), out = [];
  const add = (m) => { if (m && !seen.has(m.rid)) { seen.add(m.rid); out.push(m); } };
  state.model.meals.filter(isPlannedMeal).forEach(add); // made meals drop off until they're planned again
  planList().filter(([k]) => k >= today).sort((a, b) => a[0].localeCompare(b[0])).forEach(([, v]) => add(mealByName(v)));
  return out;
}
// The automatic list is used once every included dish has shopping details on all its ingredients.
function autoShop() {
  const meals = shopMeals();
  return meals.length > 0 && meals.every((m) => m.dishes.every((d) => d.groups.every((g) => g.items.every((it) => it.shop))));
}
const shopKey = (item) => 'i-' + slug(item);
function cooked(rid) { // a calendar day for this meal has passed since it was bought for
  const b = state.bought[rid]; if (!b) return false;
  const today = dayKey(new Date());
  return planList().some(([k, v]) => k >= (b.since || '') && k < today && planKey(v) === rid);
}
const partId = (x) => (x.dish ? x.dish.id || 'd-' + slug(x.dish.name) : '');
const partBought = (key, x) => isBought(x.rid, key) || (!!x.dish && isFeast(x.meal) && isBought(x.rid, `${key}~${partId(x)}`)); // a feast dish can be shopped for on its own
const isBought = (rid, key) => !!(state.bought[rid] && state.bought[rid].i && state.bought[rid].i[key]) && !cooked(rid);
function shopLines() {
  const lines = new Map();
  for (const meal of shopMeals()) {
    for (const d of meal.dishes) for (const g of d.groups) for (const it of g.items) {
      if (!it.shop || it.shop.none) continue;
      const key = shopKey(it.shop.item);
      if (!lines.has(key)) lines.set(key, { key, item: it.shop.item, section: it.shop.section, parts: [] });
      lines.get(key).parts.push({ rid: meal.rid, meal, dish: d, qty: it.shop.qty == null || it.shop.qty === '' ? it.shop.qty : it.shop.qty * scaleOf(meal.rid), unit: it.shop.unit });
    }
  }
  for (const l of lines.values()) {
    l.open = l.parts.filter((x) => !partBought(l.key, x));
    l.done = l.open.length === 0;
    l.partly = !l.done && l.open.length < l.parts.length;
  }
  // meals marked as shopped for (every item bought): their lines leave the list and the counter
  const rids = new Set([...lines.values()].flatMap((l) => l.parts.map((x) => x.rid)));
  const shopped = new Set([...rids].filter((rid) => [...lines.values()].every((l) => !l.parts.some((x) => x.rid === rid) || isBought(rid, l.key))));
  for (const l of lines.values()) l.mealDone = l.parts.every((x) => shopped.has(x.rid));
  return [...lines.values()];
}
// Mark a whole meal as shopped for: all its items count as bought (until its calendar day has passed), with Undo.
function mealShopKeys(rid) { return shopLines().filter((l) => l.parts.some((x) => x.rid === rid)).map((l) => l.key); }
function mealShopped(rid) { const ks = mealShopKeys(rid); return ks.length > 0 && ks.every((k) => isBought(rid, k)); }
function saveMealBought(rid) {
  if (!state.firebase) { ls.set('local-bought', state.bought); return; }
  saveBoughtRids([rid]);
}
function toggleMealShopped(rid) {
  const meal = allMeals().find((x) => x.rid === rid); if (!meal) return;
  const before = state.bought[rid] ? JSON.parse(JSON.stringify(state.bought[rid])) : null, on = !mealShopped(rid);
  if (on) {
    const old = state.bought[rid], today = dayKey(new Date());
    const cur = !old || cooked(rid) ? { since: today, i: {} } : { since: old.since || today, i: { ...(old.i || {}) } };
    for (const k of mealShopKeys(rid)) cur.i[k] = true;
    state.bought[rid] = cur;
  } else delete state.bought[rid];
  saveMealBought(rid); route();
  undoToast(on ? `${mealLabel(meal)}: all bought` : `${mealLabel(meal)} back on the list`, () => { if (before) state.bought[rid] = before; else delete state.bought[rid]; saveMealBought(rid); route(); });
}
function mealChipsHtml() {
  const meals = shopMeals().filter((x) => mealShopKeys(x.rid).length); if (!meals.length) return '';
  const done = meals.filter((x) => mealShopped(x.rid)).length;
  return `<details class="mealfold"${mealChipsOpen ? ' open' : ''}><summary><span>Shopped for a meal?</span>${done ? `<span class="small">${done} of ${meals.length} done</span>` : ''}</summary><div class="mealchips"><span class="small">Tap a meal you've already bought everything for:</span>${meals.map((x) => { const on = mealShopped(x.rid);
    return `<button class="mchip${on ? ' on' : ''}" data-mealshopped="${esc(x.rid)}" aria-pressed="${on}">${on ? '✓ ' : ''}${esc(mealLabel(x))}</button>`; }).join('')}</div></details>`;
}
const FRACTIONS = [[0.25, '¼'], [0.5, '½'], [0.75, '¾'], [1 / 3, '⅓'], [2 / 3, '⅔']];
function fmtQty(q) {
  const whole = Math.floor(q + 1e-9), rest = q - whole;
  const f = FRACTIONS.find(([v]) => Math.abs(rest - v) < 0.02);
  if (rest < 0.02) return String(whole);
  return f ? (whole ? whole + f[1] : f[1]) : String(Math.round(q * 100) / 100);
}
const PLURAL = { clove: 'cloves', head: 'heads', bunch: 'bunches', can: 'cans', package: 'packages', jar: 'jars', bag: 'bags', box: 'boxes', stalk: 'stalks', sprig: 'sprigs', slice: 'slices', cup: 'cups', bottle: 'bottles', loaf: 'loaves', piece: 'pieces' };
const WHOLE_UNITS = new Set(['each', 'head', 'bunch', 'can', 'package', 'jar', 'bag', 'box', 'bottle', 'loaf', 'piece']);
function amountText(parts) {
  const byUnit = new Map(); let loose = false;
  for (const x of parts) {
    if (x.qty == null) { loose = true; continue; }
    byUnit.set(x.unit, (byUnit.get(x.unit) || 0) + x.qty);
  }
  const bits = [...byUnit.entries()].map(([u, q]) => {
    if (WHOLE_UNITS.has(u || 'each')) q = Math.ceil(q - 0.01); // half an onion or half a package: buy a whole one
    const unit = !u || u === 'each' ? '' : q > 1 && PLURAL[u] ? PLURAL[u] : u;
    return `${fmtQty(q)}${unit ? ' ' + unit : ''}`;
  });
  if (loose && !bits.length) bits.push('as needed');
  return bits.join(' + ');
}
const mealLabel = (m) => m.title; // short meal name, e.g. "Chicken Pot Pie", "Apple Muffins"
// "Before you go: check the pantry": items you've marked (press and hold → Check the pantry first) that might already
// be at home. "Have it" ticks it; "Buy it" puts it back on the normal list, unticked. That answer is cleared once it's
// bought, so the next shop asks again. Nothing is marked to start with.
const isDoubleCheck = (l) => !!(state.check || {})[l.key] && !l.done && !l.mealDone && !isStaple(l.item) && !(state.dc || {})[l.key];
function setCheck(key, on) {
  state.check = state.check || {}; if (on) state.check[key] = true; else delete state.check[key];
  route();
  if (!state.firebase) { ls.set('local-check', state.check); return; }
  setDoc(doc(state.firebase.db, 'shopping', 'bought'), { check: { [key]: on || deleteField() } }, { mergeFields: [new FieldPath('check', key)] })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
function setDc(key, on) {
  state.dc = state.dc || {}; if (on) state.dc[key] = true; else delete state.dc[key];
  route();
  if (!state.firebase) { ls.set('local-dc', state.dc); return; }
  setDoc(doc(state.firebase.db, 'shopping', 'bought'), { dc: { [key]: on || deleteField() } }, { mergeFields: [new FieldPath('dc', key)] })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
function setNeed(key, on) {
  state.need = state.need || {}; if (on) state.need[key] = true; else delete state.need[key];
  route();
  if (!state.firebase) { ls.set('local-need', state.need); return; }
  setDoc(doc(state.firebase.db, 'shopping', 'bought'), { need: { [key]: on || deleteField() } }, { mergeFields: [new FieldPath('need', key)] })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
// Shop for one dish of a feast (just the cheesecake): the list shows that dish's items and amounts, and ticks count for it alone.
function dishFilter() { const id = ls.get('shop-dish-filter', ''); return id && shopMeals().some((m) => isFeast(m) && m.dishes.some((d) => (d.id || 'd-' + slug(d.name)) === id)) ? id : ''; }
const menuName = (meal, d) => { const n = cookTabName(meal, d); return d.name.includes(`(${n})`) ? d.name.replace(/\s*\(.*\)/, '') : n; }; // short, but "Stovetop Stuffing", not "Backup"
function forDish(lines, id) {
  return lines.map((l) => { const parts = l.parts.filter((x) => partId(x) === id); if (!parts.length) return null; const open = parts.filter((x) => !partBought(l.key, x));
    return { ...l, parts, open, done: open.length === 0, partly: false }; }).filter(Boolean);
}
function toggleLine(key) {
  const fid = dishFilter();
  const l = (fid ? forDish(shopLines(), fid) : shopLines()).find((x) => x.key === key); if (!l) return;
  const today = dayKey(new Date()), changes = {};
  const set = (rid, on) => {
    const cur = cooked(rid) ? { since: today, i: {} } : { since: (state.bought[rid] && state.bought[rid].since) || today, i: { ...((state.bought[rid] && state.bought[rid].i) || {}) } };
    if (on) cur.i[key] = true; else delete cur.i[key];
    state.bought[rid] = cur; changes[rid] = cur;
  };
  if (fid) { // one dish: mark just its share; unticking a line bought for everything keeps the other dishes bought
    const setK = (rid, k, on) => { const cur = cooked(rid) ? { since: today, i: {} } : { since: (state.bought[rid] && state.bought[rid].since) || today, i: { ...((state.bought[rid] && state.bought[rid].i) || {}) } }; if (on) cur.i[k] = true; else delete cur.i[k]; state.bought[rid] = cur; changes[rid] = cur; };
    if (!l.done) { l.open.forEach((x) => setK(x.rid, `${key}~${fid}`, true)); if (navigator.vibrate) navigator.vibrate(12); }
    else for (const x of l.parts) {
      if (isBought(x.rid, key)) { const others = (shopLines().find((y) => y.key === key) || { parts: [] }).parts.filter((y) => y.rid === x.rid && partId(y) !== fid); setK(x.rid, key, false); others.forEach((y) => setK(x.rid, `${key}~${partId(y)}`, true)); }
      setK(x.rid, `${key}~${fid}`, false);
    }
  } else if (l.done) l.parts.forEach((x) => set(x.rid, false)); else { l.open.forEach((x) => set(x.rid, true)); if (navigator.vibrate) navigator.vibrate(12); }
  route();
  if (!state.firebase) { ls.set('local-bought', state.bought); return; }
  saveBoughtRids(Object.keys(changes)); // replaces each changed meal's record whole, so a reset after cooking doesn't keep old marks
}
// once both lists are loaded: drop bought marks for meals that have been cooked
function tidyBought() {
  if (!state.model || (state.firebase && !boughtLoaded)) return;
  const gone = Object.keys(state.bought).filter((rid) => cooked(rid));
  if (!gone.length) return;
  gone.forEach((rid) => delete state.bought[rid]);
  if (!state.firebase) { ls.set('local-bought', state.bought); return; }
  saveBoughtRids(gone);
}
function renderAutoShopping(m) {
  const all = shopLines(), fid = dishFilter(), lines = fid ? forDish(all, fid) : all;
  const order = ['other', 'meat', 'produce', 'dairy', 'frozen', 'bakery', 'pantry'], mine = (state.shopOrder || []).map((x) => String(x).toLowerCase());
  const rank = (x) => { const k = x.toLowerCase(), j = mine.indexOf(k); if (j >= 0) return j; const i = order.indexOf(k); return 100 + (i < 0 ? 50 : i); }; // your store order first (press and hold a section name to move it)
  const sections = [...new Set([...lines.map((l) => l.section), ...Object.values(state.extras).map((x) => x.section || 'Other')])].sort((a, b) => rank(a) - rank(b));
  const row = (l, inStaples) => { const o = amtOverride(l), amt = o ? o.text : amountText(lineParts(l)), needed = isStaple(l.item) && !inStaples;
    return `<li class="item gline${l.done ? ' done' : ''}${inStaples && !l.done ? ' hasneed' : ''}" data-line="${esc(l.key)}" data-name="${esc(l.item)}" role="checkbox" aria-checked="${l.done}" tabindex="0"><span class="box">${CHECK_SVG}</span>
    <span class="body"><strong>${esc(l.item)}</strong>${amt ? ` · ${o ? '<span class="amtchanged">' : ''}${esc(amt)}${o ? '</span>' : ''}` : ''}${l.partly ? ' <span class="more">more</span>' : ''}
    <span class="sub">${(state.store || {})[l.key] ? `<span class="storechip">${esc(state.store[l.key])}</span> ` : ''}${needed ? 'Running low · ' : ''}${fid ? '' : `For: ${esc(forList(lineParts(l)))}`}${o ? ` · amount changed by ${esc(nameFor(o.by, 'someone'))}` : ''}</span></span>${inStaples && !l.done ? `<button class="needbtn" data-need="${esc(l.key)}" aria-label="Need ${esc(l.item)} this time">+ Need</button>` : ''}</li>`; };
  const away = (l) => isStaple(l.item) && !(state.need || {})[l.key]; // staples stay in "Usually have" unless marked as needed this time
  let h = '';
  // Store filter: only offered while a specialty store has something left to buy; everything shows by default
  const tk = state.ticks[SHOP()] || {};
  const left = (st) => lines.filter((l) => (state.store || {})[l.key] === st && !l.done && !l.mealDone && !away(l)).length
    + Object.entries(state.extras).filter(([id, x]) => (state.store || {})[extraKey(id)] === st && !tk[extraKey(id)] && !isStaple(x.name)).length; // and items you added
  const offered = STORES.filter((st) => left(st));
  let only = ls.get('shop-store-filter', ''); if (only && !offered.includes(only)) only = '';
  { // feasts: shop for one dish
    const feasts = shopMeals().filter(isFeast);
    if (feasts.length) {
      const leftFor = (id) => forDish(all, id).filter((l) => !l.done && !l.mealDone && !away(l)).length;
      h += `<label class="dishfilter${fid ? ' on' : ''}"><span>Shop for</span><select data-dishfilter><option value="">Everything</option>${feasts.map((f) => `<optgroup label="${esc(f.title)}">${f.dishes.slice().sort((a, b) => menuName(f, a).localeCompare(menuName(f, b))).map((d) => { const id = d.id || 'd-' + slug(d.name), n = leftFor(id);
        return `<option value="${esc(id)}"${id === fid ? ' selected' : ''}>${esc(menuName(f, d))}${n ? ` · ${n} left` : ' ✓'}</option>`; }).join('')}</optgroup>`).join('')}</select></label>`;
    }
  }
  if (offered.length) h += `<div class="storefilter"><button class="${only ? '' : 'on'}" data-storefilter="">All</button>${offered.map((st) => `<button class="${only === st ? 'on' : ''}" data-storefilter="${esc(st)}">${esc(st)} <b>${left(st)}</b></button>`).join('')}</div>`;
  const dcl = only ? [] : lines.filter(isDoubleCheck).sort((a, b) => a.item.localeCompare(b.item));
  const dcx = only ? [] : Object.entries(state.extras).filter(([id, x]) => extraInCheck(id, x)); // items you added, marked too
  const dcRow = (key, name, amt, sub, extra) => `<li class="dcrow"><span class="body"><strong>${esc(name)}</strong>${amt ? ` · ${esc(amt)}` : ''}<span class="sub">${esc(sub)}</span></span>
      <span class="dcbtns"><button class="btn ghost" data-dchave="${esc(key)}"${extra ? ' data-extra="1"' : ''}>✓ Have it</button><button class="btn ghost" data-dcneed="${esc(key)}">Buy it</button></span></li>`;
  if (dcl.length + dcx.length) h += `<section class="card dcheck"><p class="section-label">Before you go: check the pantry <span class="bk-count">${dcl.length + dcx.length}</span></p><ul class="list">${dcl.map((l) => { const o = amtOverride(l);
    return dcRow(l.key, l.item, o ? o.text : amountText(lineParts(l)), 'For: ' + forList(lineParts(l)), false); }).join('')}${dcx.map(([id, x]) => dcRow(extraKey(id), x.name, x.amount, 'Added by ' + nameFor(x.email), true)).join('')}</ul></section>`;
  for (const sec of sections) {
    const here = lines.filter((l) => l.section === sec && !away(l) && !l.mealDone && !dcl.includes(l) && (!only || (state.store || {})[l.key] === only)).sort((a, b) => a.done - b.done || a.item.localeCompare(b.item));
    const rows = here.map((l) => row(l)).join('') + (fid ? '' : extrasListHtml(sec, false, only));
    if (rows) h += `<section class="card shopsec" data-sec="${esc(sec)}"><p class="section-label secdrag">${esc(sec)}</p><ul class="list">${rows}</ul></section>`;
  }
  const staples = lines.filter(away).sort((a, b) => a.item.localeCompare(b.item));
  const stapleExtras = fid ? '' : extrasListHtml(null, true);
  if (!only && (staples.length || stapleExtras)) h += `<details class="card staples"${staplesOpen ? ' open' : ''}><summary class="section-label">Usually have (${staples.length + (stapleExtras.match(/data-key=/g) || []).length})</summary>
<ul class="list">${staples.map((l) => row(l, true)).join('')}${stapleExtras}</ul></details>`;
  if (!lines.length && !Object.keys(state.extras).length) h += '<p class="empty">Nothing to buy. Plan a meal on the calendar, or tap + to add an item.</p>';
  return h;
}
function autoCounts() { // [done, total] for the counter: list lines (not staples) and items you added (not staples)
  const lines = shopLines().filter((l) => (!isStaple(l.item) || (state.need || {})[l.key]) && !l.mealDone);
  const extras = Object.entries(state.extras).filter(([, x]) => !isStaple(x.name));
  const t = state.ticks[SHOP()] || {};
  return [lines.filter((l) => l.done).length + extras.filter(([id]) => t[extraKey(id)]).length, lines.length + extras.length];
}

// ---------------------------------------------------------------- views
const view = () => $('#view');
function setTitle(text, back) {
  $('#title').textContent = text; $('#back').hidden = !back;
  document.title = text === APP_NAME ? APP_NAME : `${text} · ${APP_NAME}`;
}
function setTab(name) {
  document.querySelectorAll('#tabs a').forEach((a) => a.classList.toggle('active', a.dataset.tab === name));
}
const countDone = (scope, keys) => { const t = state.ticks[scope] || {}; let n = 0; for (const k of keys) if (t[k]) n++; return n; };
const progressHtml = (scope, keys) => `<span class="progress" data-progress="${scope}"><span class="bar"><b></b></span><span class="pct"></span></span>`;
const itemHtml = (scope, key, inner, extraClass = '', id = '', name = '') =>
  `<li class="item ${extraClass}" data-scope="${scope}" data-key="${key}" role="checkbox" aria-checked="false" tabindex="0"${id ? ` id="${id}"` : ''}${name ? ` data-name="${esc(name)}"` : ''}><span class="box">${CHECK_SVG}</span>${inner}</li>`;

function banners() {
  let h = '';
  if (state.dbError) h += `<div class="banner">${esc(state.dbError)}</div>`;
  if (state.listenErr) h += `<div class="banner">Couldn't load ${esc(state.listenErr.what)} (${esc(state.listenErr.code)}). Try closing and reopening the app; if it keeps happening, tell Claude this message.</div>`;
  return h;
}

function planningSwitch(active) {
  return `<nav class="seg" aria-label="Planning">
    <a href="#/planning" class="${active === 'book' ? 'on' : ''}">Recipe Book</a>
    <a href="#/ideas" class="${active === 'ideas' ? 'on' : ''}">Ideas</a>${((state.model && state.model.collections) || []).map((c) => `<a href="#/collection/${esc(c.slug)}" class="${active === 'c-' + c.slug ? 'on' : ''}">${esc(c.name)}</a>`).join('')}</nav>`;
}
// Planned = on the calendar for today or later, or a current meal (Recipes tab) that hasn't been made yet.
// Used by the Meals list, the Recipe Book's Planned section and the shopping list.
// A current meal stays on the Planned list until it's been cooked on the calendar; times made from before the
// calendar (Made rows) don't count, so a recipe brought back to make again shows up straight away.
// An "Again" row (the date it was brought back) means only cooking it after that date counts.
const isPlannedMeal = (meal) => !!nextPlanned(meal.name) || (!meal.archived && !pastDays(meal.rid).filter((k) => !meal.main.again || k >= meal.main.again).length && !isRetired(meal));
// Retire: "we didn't like it". Kept in a folded Retired list in the Recipe Book, left out of suggestions and the Planned list.
const isRetired = (meal, dish = meal.main) => !!(state.retired || {})[dishKey(dish)];
function setRetired(id, on) {
  state.retired = state.retired || {}; if (on) state.retired[id] = Date.now(); else delete state.retired[id];
  route();
  if (!state.firebase) { ls.set('local-retired', state.retired); return; }
  setDoc(doc(state.firebase.db, 'history', 'adjust'), { r: { [id]: on ? Date.now() : deleteField() } }, { merge: true }).catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
const kindBadge = (meal) => `<span class="kind kchip-${meal.kind === 'Side' ? 1 : meal.kind === 'Dessert' ? 3 : meal.kind === 'Breakfast' ? 2 : 0}">${meal.kind}</span>`;
function plannedChip(meal) {
  const n = nextPlanned(meal.name);
  return n ? `<span class="planned">${ICONS.cal} ${n === dayKey(new Date()) ? 'Tonight' : esc(fmtDay(keyToDate(n), { weekday: 'short', month: 'short', day: 'numeric' }))}</span>` : '';
}
// Recipe Book: every dish on its own line (mains and sides split), as a short index. A search box, then sections:
// Planned (on the Planned list or the calendar), Made before (best rated first) and Want to try, each with Mains then Sides.
function bookRowHtml(meal, dish, inPlanned) {
  const ri = dish === meal.main ? ratingInfo(meal.name) : { done: false };
  const n = madeCount(meal, dish), next = nextPlanned(meal.name);
  const words = [dish.name, ...dish.groups.flatMap((g) => g.items.map((x) => (x.shop && x.shop.item ? x.shop.item + ' ' : '') + x.text))].join(' ').toLowerCase();
  const withs = dish.group ? [...new Set(dish.group.filter((x) => x.dish !== x.meal.main).map((x) => x.meal.main.name))] : dish !== meal.main ? [meal.main.name] : [];
  const meta = [withs.length ? `with ${withs.map(esc).join(' or ')}` : '', n ? `<b class="bk-made">${esc(lastMadeText(meal, dish))}</b>` : inPlanned ? '' : 'Not made yet',
    next ? `${ICONS.cal} ${next === dayKey(new Date()) ? 'Tonight' : esc(fmtDay(keyToDate(next), { weekday: 'short', month: 'short', day: 'numeric' }))}` : ''].filter(Boolean).join(' · ');
  const starsHtml = ri.done ? `<span class="bk-stars">★ ${ri.avg.toFixed(1)}${ri.mine ? ` <span class="mine-stars">(${ri.mine})</span>` : ''}</span>`
    : ri.mine ? `<span class="bk-stars mine" title="Your rating (waiting for the other vote)">★ ${ri.mine}</span>` : ''; // only your vote so far: paler
  const di = meal.dishes.indexOf(dish), th = state.thumbs[dishKey(dish)];
  return `<li class="bookli">${bookThumbs() ? `<span class="bk-thumb">${th ? `<img src="${th}" alt="">` : ''}</span>` : ''}<a class="bookrow" href="#/meal/${meal.id}${meal.dishes.length > 1 && !(isFeast(meal) && dish === meal.main) ? '/' + di : ''}" data-meal="${esc(meal.id)}" data-dish="${di}" data-search="${esc(words)}">
    <span class="bk-name">${esc(isFeast(meal) && dish === meal.main ? meal.title : dish.name)}</span>${starsHtml}
    <span class="bk-meta">${meta}</span></a><button class="bookmore" data-bookmenu="1" data-meal="${esc(meal.id)}" data-dish="${di}" aria-label="More for ${esc(dish.name)}">⋯</button></li>`;
}
let bookQuery = '';
const BOOK_SORTS = [['rated', 'Best rated'], ['made', 'Most made'], ['ago', 'Not made lately']];
function madeSort() { // how "Made before" is ordered (this phone's choice)
  const by = ls.get('book-sort', 'rated'), name = (a, b) => a.dish.name.localeCompare(b.dish.name);
  if (by === 'made') return (a, b) => b.made - a.made || b.stars - a.stars || name(a, b);
  if (by === 'ago') return (a, b) => (lastMade(a.meal) || '').localeCompare(lastMade(b.meal) || '') || name(a, b); // never on the calendar counts as longest ago
  return (a, b) => b.stars - a.stars || b.made - a.made || name(a, b);
}
function renderPast() {
  setTitle('Planning', false); setTab('planning');
  const m = state.model;
  if (!m) { view().innerHTML = '<p class="loading">Loading recipes…</p>'; return; }
  let h = banners() + planningSwitch('book');
  // one entry per dish: current meals give their main and each side; archived entries are one dish already
  const all = [...m.meals.flatMap((meal) => meal.dishes.map((d) => ({ meal, dish: d, kind: d.type }))),
    ...(m.past || []).map((x) => ({ meal: x, dish: x.main, kind: x.kind }))].filter((e) => !e.dish.hideBook);
  all.forEach((e, i) => { e.i = i; e.made = madeCount(e.meal, e.dish); e.next = nextPlanned(e.meal.name); e.planned = isPlannedMeal(e.meal); // on the calendar soon, or its meal is on the Planned list and hasn't been made yet (a side skipped when the meal was made goes to Want to try)
    const ri = e.dish === e.meal.main ? ratingInfo(e.meal.name) : null; e.stars = ri && ri.done ? ri.avg : 0; });
  { // a dish in several meals gets one line: the planned copy if any, else the first; planned if any copy is
    const seen = new Set();
    for (let i = all.length - 1; i >= 0; i--) if (all[i].dish.group) { all[i].dup = true; }
    const keep = [];
    for (const e of all) {
      if (!e.dup) { keep.push(e); continue; }
      const k = dishKey(e.dish); if (seen.has(k)) continue; seen.add(k);
      const mem = all.filter((x) => x.dup && dishKey(x.dish) === k), best = mem.find((x) => x.planned) || mem[0];
      best.planned = mem.some((x) => x.planned); best.next = mem.map((x) => x.next).filter(Boolean).sort()[0] || null; keep.push(best);
    }
    all.splice(0, all.length, ...keep);
  }
  const retired = all.filter((e) => isRetired(e.meal, e.dish) && !e.next); // planned again on the calendar = back in play
  all.splice(0, all.length, ...all.filter((e) => !retired.includes(e)));
  const groups = [
    ['planned', 'Planned', all.filter((e) => e.planned), (a, b) => (a.next || '9').localeCompare(b.next || '9') || a.i - b.i],
    ['made', 'Made before', all.filter((e) => !e.planned && e.made), madeSort()],
    ['try', 'Want to try', all.filter((e) => !e.planned && !e.made), (a, b) => a.dish.name.localeCompare(b.dish.name)],
  ];
  h += `<div class="booksearch"><input type="search" id="booksearch" placeholder="Search recipes or ingredients" value="${esc(bookQuery)}" autocomplete="off" enterkeyhint="search"></div>`;
  for (const [id, title, list, sort] of groups) {
    if (!list.length) continue;
    const part = (label, rows) => (rows.length ? `<li class="bk-sub" data-sub>${label}</li>${rows.sort(sort).map((e) => bookRowHtml(e.meal, e.dish, id === 'planned')).join('')}` : '');
    const sortRow = id === 'made' && list.length > 1 ? `<div class="booksort">${BOOK_SORTS.map(([v, label]) => `<button class="filter${ls.get('book-sort', 'rated') === v ? ' on' : ''}" data-booksort="${v}">${label}</button>`).join('')}</div>` : '';
    h += `<details class="card booksec" data-sec="${id}"${id !== 'planned' || ls.get('book-planned-open', false) ? ' open' : ''}><summary><span class="section-label">${title}</span><span class="bk-count">${list.length}</span></summary>${sortRow}
      <ul class="booklist">${part('Mains', list.filter((e) => e.kind === 'Main'))}${part('Sides', list.filter((e) => e.kind === 'Side'))}${part('Breakfasts', list.filter((e) => e.kind === 'Breakfast'))}${part('Desserts', list.filter((e) => e.kind === 'Dessert'))}</ul></details>`;
  }
  if (retired.length) h += `<details class="card booksec retiredsec" data-sec="retired"><summary><span class="section-label">Retired</span><span class="bk-count">${retired.length}</span></summary><ul class="booklist">${retired.sort((a, b) => a.dish.name.localeCompare(b.dish.name)).map((e) => bookRowHtml(e.meal, e.dish, false)).join('')}</ul></details>`;
  h += '<p class="empty" id="booknone" hidden>No recipes match.</p>';
  h += '<p class="small staplehint">Tip: tap ⋯ (or press and hold a recipe) to rate it, add a photo or change how many times it’s been made.</p>';
  view().innerHTML = h;
  filterBook();
}
function filterBook() { // hide rows (and empty sections) that don't match the search
  const q = bookQuery.trim().toLowerCase().split(/\s+/).filter(Boolean);
  let any = false;
  document.querySelectorAll('.booksec').forEach((sec) => {
    let n = 0;
    // each word you type has to start a word in the recipe (so "apple" finds apples, not pineapple)
    sec.querySelectorAll('.bookrow').forEach((a) => { const ok = q.every((w) => new RegExp('(^|[^a-z0-9])' + w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).test(a.dataset.search)); a.parentElement.hidden = !ok; if (ok) n++; });
    sec.querySelectorAll('[data-sub]').forEach((li) => { let x = li.nextElementSibling, vis = false; while (x && !x.hasAttribute('data-sub')) { if (!x.hidden) vis = true; x = x.nextElementSibling; } li.hidden = !vis; });
    sec.hidden = !n; sec.querySelector('.bk-count').textContent = n; if (q.length && n) sec.open = true;
    any = any || n > 0;
  });
  const none = $('#booknone'); if (none) none.hidden = any;
}
document.addEventListener('toggle', (e) => { if (e.target.matches && e.target.matches('.booksec[data-sec="planned"]') && !bookQuery) ls.set('book-planned-open', e.target.open); }, true);
document.addEventListener('input', (e) => { if (e.target.id === 'booksearch') { bookQuery = e.target.value; filterBook(); } });

// Shrink each "with …" sides line just enough to fit on one line (between 12.5px and 13.5px); wraps if still too long.
function fitSides() {
  document.querySelectorAll('.meal-card .sides').forEach((el) => {
    el.style.fontSize = ''; el.style.whiteSpace = 'nowrap';
    const base = parseFloat(getComputedStyle(el).fontSize), need = base * el.clientWidth / el.scrollWidth;
    el.style.whiteSpace = '';
    if (need < base) el.style.fontSize = Math.max(12.5, Math.floor(need * 10) / 10) + 'px';
  });
}
addEventListener('resize', fitSides);
// After the first step is ticked: the next unticked step, in the combined cooking order when there is one,
// otherwise in the plan's start order (dish by dish). null before starting, and when everything is done.
function nextStepOf(meal) {
  const t = state.ticks[meal.id] || {}; if (!meal.keys.some((k) => t[k])) return null;
  const order = meal.combined ? meal.combined.map((x) => ({ d: x.d, st: x.s }))
    : [...(meal.starts.length ? meal.starts.map((x) => x.dish) : []), ...meal.dishes].filter((d, i, a) => a.indexOf(d) === i).flatMap((d) => d.steps.map((st) => ({ d, st })));
  return order.find((x) => !t[x.st.key]) || null;
}
// ---------------------------------------------------------------- servings: make a recipe ½, 2 or 3 times over
const scaleOf = (rid) => +((state.scale || {})[rid]) || 1;
let curScale = 1; // the scale of the recipe or cook mode being drawn
const UNI = { '¼': 0.25, '½': 0.5, '¾': 0.75, '⅓': 1 / 3, '⅔': 2 / 3, '⅛': 0.125, '⅜': 0.375, '⅝': 0.625, '⅞': 0.875 };
function scaleText(text, k = curScale) { // "1¼ lb" ×2 → "2½ lb"; leaves times, temperatures, sizes and "⅓ of the sauce" alone
  const t = String(text || ''); if (k === 1 || !t) return t;
  return t.replace(/(\d+\s+\d+\/\d+|\d+\/\d+|\d+(?:\.\d+)?\s*[¼½¾⅓⅔⅛⅜⅝⅞]|[¼½¾⅓⅔⅛⅜⅝⅞]|\d+(?:\.\d+)?)(?![\d/])(?=(\s*[-–]?\s*)([A-Za-z°%"]*))/g, (m, num, _sp, word, off, all) => {
    const after = all.slice(off + m.length, off + m.length + 12).toLowerCase();
    if (/^\s*(°|%|-?\s*inch|"|x\s*\d|min|hour|hr|sec|degree|of\b)/.test(after)) return m;
    let v = 0; const n = num.replace(/\s+/g, ' ').trim();
    const mix = n.match(/^(\d+) (\d+)\/(\d+)$/), fr = n.match(/^(\d+)\/(\d+)$/), uni = n.match(/^(\d+(?:\.\d+)?)?\s*([¼½¾⅓⅔⅛⅜⅝⅞])$/);
    if (mix) v = +mix[1] + mix[2] / mix[3]; else if (fr) v = fr[1] / fr[2]; else if (uni) v = (+uni[1] || 0) + UNI[uni[2]]; else v = +n;
    return fmtQty(v * k);
  });
}
// What a recipe makes, from its Makes line: "2 servings", "14 muffins", "2-3 servings" (not times or sizes)
const YIELD_RE = /(\d+)(?:\s*(?:-|–|to)\s*(\d+))?\s+([a-z]+)/i;
function yieldOf(makes) {
  const m = String(makes || '').match(YIELD_RE); if (!m || /^(min|minutes?|hours?|hrs?|inch|inches|degrees?)$/i.test(m[3])) return null;
  return { a: +m[1], b: m[2] ? +m[2] : 0, unit: m[3].toLowerCase() };
}
const scaleServings = (makes, k = curScale) => { if (k === 1 || !yieldOf(makes)) return makes; return String(makes).replace(YIELD_RE, (m, a, b, unit) => `${fmtQty(a * k)}${b ? '–' + fmtQty(b * k) : ''} ${unit}`); };
function servingsHtml(meal) {
  const k = scaleOf(meal.rid), y = yieldOf(meal.main.makes), base = y ? y.a : 0, servings = !y || /^servings?$/.test(y.unit);
  const opts = [0.5, 1, 2, 3];
  const label = !base ? 'Make' : servings ? 'Servings' : `<span class="mk">Makes </span><span class="yunit">(${esc(y.unit)})</span>`; // muffins: Makes (muffins) 7 · 14 · 28 · 42
  return `<div class="servings"><span class="small">${label}</span>${opts.map((x) => `<button class="${x === k ? 'on' : ''}" data-scale="${x}" data-rid="${esc(meal.rid)}">${base ? fmtQty(base * x) : (x === 0.5 ? '½' : x) + '×'}</button>`).join('')}<label class="hidesw"><input type="checkbox" id="hidesteps"${ls.get('hide-steps', false) ? ' checked' : ''}><span>Hide checked</span></label></div>${k !== 1 ? `<p class="small scalenote">Amounts are ×${fmtQty(k)}${base ? ` (${fmtQty(base * k)} ${esc(y.unit)})` : ''}, on the shopping list too. Cooking times and pan sizes aren't changed.</p>` : ''}`;
}
function setScale(rid, k) {
  state.scale = state.scale || {}; if (k === 1) delete state.scale[rid]; else state.scale[rid] = k;
  route();
  if (!state.firebase) { ls.set('local-scale', state.scale); return; }
  setDoc(doc(state.firebase.db, 'shopping', 'bought'), { scale: { [rid]: k === 1 ? deleteField() : k } }, { mergeFields: [new FieldPath('scale', rid)] })
    .catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
// 6) Cook mode: a step with no amount listed shows the ingredients it mentions, with their amounts.
function stepIngredients(dish, text) {
  const t = ' ' + String(text || '').toLowerCase().replace(/[^a-z ]+/g, ' ') + ' ', out = [];
  for (const g of dish.groups) for (const it of g.items) {
    const names = [it.shop && !it.shop.none && it.shop.item, it.text.split(/[,(]/)[0]].filter(Boolean).map((x) => x.toLowerCase().replace(/[^a-z ]+/g, ' ').trim());
    const hit = names.some((nm) => { const w = nm.split(/\s+/).filter((x) => x.length > 2); if (!w.length) return false;
      const key = w.slice(-2).join(' '), one = w[w.length - 1], sing = one.replace(/(es|s)$/, '');
      return t.includes(' ' + key + ' ') || t.includes(' ' + one + ' ') || (sing.length > 3 && new RegExp(' ' + sing + '(s|es)? ').test(t)); });
    if (hit && !out.includes(it)) out.push(it);
  }
  return out.map((it) => `${it.amount ? scaleText(it.amount) + ' ' : ''}${it.text}`).join('; ');
}
function mealCardHtml(meal, tonight, label = 'Tonight') { // tonight: today's highlighted card; label: Tonight / For lunch / Dessert ...
  const ri = ratingInfo(meal.name);
  const sides = isFeast(meal) ? `${meal.dishes.length} dishes` : meal.sides.map((d) => esc(d.name)).join(' &amp; ');
  const time = meal.planTotal ? esc(meal.planTotal.split(/[.,;(]/)[0].trim().replace(/\s+on \w+day$/i, '')) : meal.totalMin != null ? `≈ ${fmtDuration(meal.totalMin)}` : '';
  const timeAndProgress = `${time ? `<span class="time">${ICONS.timer} ${time}</span>` : ''}${progressHtml(meal.id, meal.keys)}`;
  return `<a class="card meal-card${tonight ? ' tonight-card' : ri.done && !(meal.main && meal.main.again) && !nextPlanned(meal.name) ? ' rated' : ''}" href="#/meal/${meal.id}">
      <div class="eyebrow">${tonight ? `<span class="tonight-label">${esc(label)}</span>` : `${isFeast(meal) ? '' : esc(meal.title)}${plannedChip(meal)}`}</div>
      ${(() => { const th = state.thumbs[dishKey(meal.main)]; return th ? `<div class="mc-titlerow"><h2>${esc(dinnerName(meal))}</h2><img class="mc-thumb" src="${th}" alt=""></div>` : `<h2>${esc(dinnerName(meal))}</h2>`; })()}
      ${sides ? `<p class="sides">${isFeast(meal) ? '' : 'with '}${sides}</p>` : ''}
      ${tonight || !madeCount(meal) ? '' : `<p class="lastmade">${esc(lastMadeText(meal))}</p>`}
      ${tonight || nextPlanned(meal.name) ? '' : `<span class="mc-actions"><span class="pickday" role="button" tabindex="0" data-pickday="${esc(meal.id)}">${ICONS.cal} Pick a day</span><span class="pickday madeit" role="button" tabindex="0" data-madeit="${esc(meal.id)}">✓ We made it</span></span>`}
      <div class="meta">${tonight ? timeAndProgress : ri.done ? `<span class="avg">${starsText(ri.avg, ri.mine)}</span>` : timeAndProgress}</div>
      ${tonight ? headStartReminder(meal) : ''}
      ${tonight && meal.clock != null ? `<div class="tlbanner mc-tl" data-tlbanner="${esc(meal.id)}">${tlBannerHtml(meal)}</div>` : ''}
      ${tonight && !isFeast(meal) ? (() => { const first = meal.starts.length ? meal.starts[0].dish : meal.dishes.find((x) => x.steps.length); const i = first ? meal.dishes.indexOf(first) : -1;
        if (i < 0) return '';
        const nx = nextStepOf(meal); // started cooking: the next step to do
        if (nx) return `<span class="tonightcook" role="button" tabindex="0" data-tonightcook="${esc(meal.id)}" data-dish="${meal.dishes.indexOf(nx.d)}"><span class="tc-main">${ICONS.cook} Keep cooking</span><span class="tc-sub">Next${meal.dishes.length > 1 ? ` (${esc(cookTabName(meal, nx.d))})` : ''}: ${esc(nx.st.text.length > 90 ? nx.st.text.slice(0, 88) + '…' : nx.st.text)}</span></span>`;
        return `<span class="tonightcook" role="button" tabindex="0" data-tonightcook="${esc(meal.id)}" data-dish="${i}"><span class="tc-main">${ICONS.cook} Start cooking</span>${meal.dishes.length > 1 ? `<span class="tc-sub">${esc(first.name)} first</span>` : ''}</span>`; })() : ''}
      ${tonight && ri.done ? `<p class="small votes"><span class="avg">${starsText(ri.avg, ri.mine)}</span> last time</p>` : ''}
      ${!ri.done && ri.count ? `<p class="small votes">${ri.mine ? 'You rated it. Waiting for the other vote.' : 'Rated by the other person. Add your vote.'}</p>` : ''}
    </a>`;
}
// The day after a meal (up to 3 days), ask for your rating right on the Meals screen.
function ratePromptHtml() {
  const today = dayKey(new Date()), dismissed = ls.get('rate-dismissed', {});
  for (const [k, v, slot] of planList().filter(([x]) => x < today).sort((a, b) => b[0].localeCompare(a[0]) || (a[2] === 'dinner' ? -1 : 1))) {
    const ago = Math.round((keyToDate(today) - keyToDate(k)) / 86400000); if (ago > 3) break;
    const dk = slot === 'dinner' ? k : `${k}-${slot}`;
    const meal = mealByName(v); if (!meal || dismissed[dk] || ratingInfo(meal.name).mine) continue;
    const when = ago === 1 ? (slot === 'dinner' ? 'last night' : 'yesterday') : 'on ' + fmtDay(keyToDate(k), { weekday: 'long' });
    return `<section class="card rateprompt"><button class="rp-x" data-ratedismiss="${dk}" aria-label="Not now">×</button>
      <p class="rp-q">How was <strong>${esc(dinnerName(meal))}</strong> ${esc(when)}?</p>
      <div class="menustars">${[1, 2, 3, 4, 5].map((n) => `<button type="button" data-quickrate="${n}" data-meal="${esc(meal.id)}" aria-label="${n} star${n > 1 ? 's' : ''}">★</button>`).join('')}</div></section>`;
  }
  return '';
}
// "Pick a day" on a planned meal with no calendar day yet: the next two weeks, one tap to plan it.
async function pickDayFor(meal, kind = 'dinner') { // kind: dinner, breakfast or dessert (a day can hold several desserts)
  const today = new Date(), days = [];
  for (let i = 0; i < 14; i++) { const d = new Date(today); d.setDate(d.getDate() + i); days.push(d); }
  const curOf = (k) => (kind === 'dinner' ? state.plan[k] : kind === 'dessert' ? null : slotValue(k, kind)); // another dessert never replaces one
  const dlg = formDialog(`<p class="picktitle">${esc(dinnerName(meal))}</p><p class="small" style="margin:0 0 10px">Which day${kind === 'dinner' ? '' : ` (as ${kind})`}?</p>
    <div class="picklist daylist">${days.map((d, i) => { const k = dayKey(d), cur = curOf(k), other = customText(cur) || (mealByName(cur) ? dinnerName(mealByName(cur)) : '');
      return `<button class="pickopt" value="${k}"><strong>${i === 0 ? (kind === 'dinner' ? 'Tonight' : 'Today') : i === 1 ? 'Tomorrow' : esc(fmtDay(d, { weekday: 'long' }))} <span class="small">${esc(fmtDay(d, { month: 'short', day: 'numeric' }))}</span></strong>${other ? `<span class="small">Replaces ${esc(other)}</span>` : ''}</button>`; }).join('')}</div>
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button></div>`);
  $('#formdlg').classList.add('centered');
  const r = await dlg;
  if (!r.value) return;
  setPlan(r.value, meal.rid, kind === 'dessert' ? nextDessertSlot(r.value) : kind);
  toast(`Planned for ${r.value === dayKey(today) ? (kind === 'dinner' ? 'tonight' : 'today') : fmtDay(keyToDate(r.value), { weekday: 'long' })}`);
}
let todayWasDone = null; // was everything for today done when the Meals page was last drawn (to slide it shut once)
function renderMeals() {
  setTitle('Meals', false); setTab('meals');
  const m = state.model;
  if (!m) { view().innerHTML = '<p class="loading">Loading recipes…</p>'; return; }
  let h = banners();
  if (!state.firebase) h += '<div class="banner">Sharing is not set up yet, so ticks stay on this phone. See SETUP.md.</div>';
  h += ratePromptHtml();
  // Everything planned for today gets a highlighted card at the top (and isn't repeated below).
  // Just one thing: "Tonight" for dinner, "For lunch" etc. Several: a "Today" heading and each card says which meal.
  const todayK = dayKey(new Date()), todays = daySlots(todayK).map(([sl, name]) => [sl, name, slotValue(todayK, sl)]).filter((x) => x[2]);
  const one = todays.length === 1;
  // Several: one "Today" section around them all, each with a Done button; finished ones go to the bottom, greyed.
  const fin = { ...(state.planDone[todayK] || {}) };
  for (const [sl, , v] of todays) { const mm = mealByName(v), t = mm ? state.ticks[mm.id] || {} : {}; if (mm && mm.keys.length && mm.keys.every((k) => t[k])) fin[sl] = true; } // every step ticked = done
  if (!one) todays.sort((a, b) => !!fin[a[0]] - !!fin[b[0]]);
  // Everything done: the section folds to one line ("Today · all done ✓"); it slides shut when the last one is marked Done
  const allDone = todays.length > 0 && todays.every(([sl]) => fin[sl]), justDone = allDone && todayWasDone === false;
  todayWasDone = allDone;
  const doneLabel = one ? `${todays[0][0] === 'dinner' ? 'Tonight' : todays[0][1]} · all done ✓` : 'Today · all done ✓';
  if (todays.length && (allDone || !one)) h += allDone
    ? `<details class="todaybox alldone${one ? ' single' : ''}" id="todaybox" data-autofold="today"${justDone ? ' open' : ''}><summary class="section-label todaylabel">${esc(doneLabel)}</summary>`
    : '<section class="todaybox"><p class="section-label todaylabel">Today</p>';
  const shownToday = new Set();
  for (const [sl, name, v] of todays) {
    const label = one ? (sl === 'dinner' ? 'Tonight' : `For ${name.toLowerCase()}`) : name, mm = mealByName(v);
    let card = '';
    if (mm && !shownToday.has(mm)) { shownToday.add(mm); card = mealCardHtml(mm, true, label); }
    else if (customText(v)) card = `<a class="card tonight" href="#/calendar"><span class="section-label">${esc(label)}</span><strong>${esc(customText(v))}</strong></a>`;
    if (!card) continue;
    h += one ? card : `<div class="todayitem${fin[sl] ? ' finished' : ''}">${card}<button class="todaydone" data-todaydone="${sl}" aria-pressed="${!!fin[sl]}">${fin[sl] ? '↺ Not done' : '✓ Done'}</button></div>`;
  }
  if (todays.length && (allDone || !one)) h += allDone ? '</details>' : '</section>';
  if (justDone) setTimeout(() => { const el = $('#todaybox'); if (el && el.open) animateFold(el, true, (c) => { el.open = !c; }); }, 500);
  const tonight = todays.length ? true : null;
  // Order: meals planned for today or later (soonest first), then unplanned meals, then rated meals.
  const rank = (meal) => { const n = nextPlanned(meal.name); return n ? [0, n] : [ratingInfo(meal.name).done ? 2 : 1, '']; };
  const sorted = [...m.meals, ...(m.past || [])].filter((meal) => !shownToday.has(meal) && isPlannedMeal(meal)).map((meal, i) => ({ meal, i, r: rank(meal) }))
    .sort((a, b) => a.r[0] - b.r[0] || a.r[1].localeCompare(b.r[1]) || a.i - b.i).map((x) => x.meal);
  for (const meal of sorted) h += mealCardHtml(meal, false);
  if (!sorted.length && !tonight) h += '<p class="empty">Nothing planned right now.<br><span class="small">Pick something from Planning → Recipe Book and put it on the calendar.</span></p>';
  view().innerHTML = h;
  fitSides();
  refreshTicks();
}

// Prep list: steps marked with a Prep task, gathered across the main and sides and combined by task
// ("Mince garlic: 2 cloves · Chicken + 3 cloves · Garlic bread"). Ticking a task ticks those steps in each dish.
// ---------------------------------------------------------------- Head start: steps to do well before cooking
// Steps with an "Ahead" time in the spreadsheet (marinate 1 hour, soak skewers 30 min, thaw overnight), longest first.
function aheadMinutes(t) {
  const x = String(t || '').toLowerCase();
  if (/overnight/.test(x)) return 12 * 60;
  const n = parseFloat((x.match(/\d+(\.\d+)?/) || [])[0]); if (isNaN(n)) return 0;
  return /day/.test(x) ? n * 1440 : /h(ou)?r/.test(x) ? n * 60 : n;
}
const aheadLabel = (t) => { const x = String(t).trim(); return /overnight/i.test(x) ? 'The night before' : `${x} before`; };
function headStart(meal) { return meal.dishes.flatMap((d) => d.steps.filter((st) => st.ahead).map((st) => ({ d, st }))).sort((a, b) => aheadMinutes(b.st.ahead) - aheadMinutes(a.st.ahead)); }
// Count-up steps (spreadsheet column "Count up", e.g. marinating): once ticked, show when that started and how long
// it's been, up to the limit ("4+ hours"). Hidden again once the dish's next step is ticked.
function countUpStep(scope, key) { const m = mealById(scope); if (!m) return null; for (const d of m.dishes) { const st = d.steps.find((x) => x.key === key && x.countUp); if (st) return { d, st }; } return null; }
const fmtSpan = (m) => (m < 60 ? `${m} min` : `${Math.floor(m / 60)} hr${m % 60 ? ` ${m % 60} min` : ''}`);
const fmtLimit = (m) => (m % 60 === 0 ? `${m / 60}+ hour${m === 60 ? '' : 's'}` : `${m}+ min`);
// The start time is saved in the meal's ticks as "<step key>@start" (tap Start); ticking the step means it's finished.
const startKey = (key) => key + '@start';
function sinceHtml(meal, key) {
  const x = countUpStep(meal.id, key); if (!x) return '';
  return `<span class="since" data-since="${esc(key)}" data-scope="${esc(meal.id)}" data-limit="${x.st.countUp}" hidden></span>`;
}
function countBtnHtml(meal, key, big) { // Start / running (tap to stop)
  return `<button class="${big ? 'btn ghost cubig' : 'timerbtn tb-side'} cubtn" data-countup="${esc(key)}" data-scope="${esc(meal.id)}" aria-label="Start counting">${ICONS.timer}<span>Start</span></button>`;
}
function sinceRunning(meal) { // count-up steps started and not ticked off yet
  const t = state.ticks[meal.id] || {};
  return meal.dishes.flatMap((d) => d.steps.filter((st) => st.countUp && typeof t[startKey(st.key)] === 'number' && !t[st.key]).map((st) => ({ d, st })));
}
function sinceText(v, limit, short, end) {
  if (end === null) return `\u0001Started \u0002${new Date(v).toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })}`; // ticked, but when isn't known
  const m = Math.max(0, Math.floor(((end || Date.now()) - v) / 60000)), over = limit && m >= limit;
  if (short) return over ? `${Math.round(limit / 60) || limit}+${limit % 60 ? 'm' : 'h'}` : m < 60 ? `${m}m` : `${Math.floor(m / 60)}h${m % 60 ? String(m % 60).padStart(2, '0') : ''}`;
  const when = new Date(v), at = (dayKey(when) === dayKey(new Date()) ? '' : when.toLocaleDateString([], { weekday: 'short' }) + ' ') + when.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
  return `\u0001Started \u0002${at} · ${over ? fmtLimit(limit) : fmtSpan(m)}`;
}
function refreshSince() {
  document.querySelectorAll('[data-since]').forEach((el) => {
    const t = state.ticks[el.dataset.scope] || {}, v = t[startKey(el.dataset.since)], done = !!t[el.dataset.since], end = t[el.dataset.since + '@end'];
    // running: counts up; ticked off: stays on the step, stopped at how long it ran (the Meals card and timer bar drop it)
    const show = typeof v === 'number' && (!done || !el.closest('.sincenote')); el.hidden = !show; if (!show) return;
    el.classList.toggle('stopped', done);
    el.innerHTML = `${ICONS.timer} <span>${esc(done ? sinceText(v, +el.dataset.limit || 0, false, typeof end === 'number' ? end : null) : sinceText(v, +el.dataset.limit || 0)).replace('\u0001', '<span class="sl">').replace('\u0002', '</span>')}</span>`; // "Started" drops when the line is narrow
  });
  document.querySelectorAll('[data-countup]').forEach((el) => {
    const t = state.ticks[el.dataset.scope] || {}, v = t[startKey(el.dataset.countup)], x = countUpStep(el.dataset.scope, el.dataset.countup);
    const run = typeof v === 'number' && !t[el.dataset.countup], big = el.classList.contains('cubig');
    el.classList.toggle('running', run); el.hidden = !!t[el.dataset.countup];
    if (big) { const html = run ? '<i class="stopsq"></i><span>Stop</span>' : `${ICONS.timer}<span>Start counting</span>`; if (el.innerHTML !== html) el.innerHTML = html; }
    else el.querySelector('span').textContent = run ? sinceText(v, x ? x.st.countUp : 0, true) : 'Start';
    el.setAttribute('aria-label', run ? 'Stop counting' : 'Start counting');
  });
  document.querySelectorAll('.sincenote').forEach((n) => { const sn = n.querySelector('.since'); n.hidden = !sn || sn.hidden; }); // Meals card: gone once ticked
  document.querySelectorAll('.curow').forEach((row) => { // keep Stop and the time on one line: drop "Started", then the word Stop
    const sn = row.querySelector('.since'); if (!sn || sn.hidden) return;
    row.classList.remove('tight', 'tighter');
    if (sn.scrollWidth > sn.clientWidth + 1) row.classList.add('tight');
    if (sn.scrollWidth > sn.clientWidth + 1) row.classList.add('tighter');
  });
}
function countTap(scope, key) {
  const t = state.ticks[scope] || {}, v = t[startKey(key)];
  if (typeof v === 'number') { setTick(scope, startKey(key), false); undoToast('Stopped counting', () => setTick(scope, startKey(key), v)); }
  else setTick(scope, startKey(key), Date.now());
}
setInterval(refreshSince, 20000);
function headStartHtml(meal) {
  const list = headStart(meal); if (!list.length) return '';
  const t = state.ticks[meal.id] || {}, allDone = list.every((x) => t[x.st.key]);
  return `<details class="card headstart"${allDone ? '' : ' open'} id="${meal.id}-ahead" data-autofold="ahead" data-meal="${esc(meal.id)}"><summary class="section-label">${ICONS.bell} Head start · do these early</summary>${meal.aheadNotes && meal.aheadNotes.length ? `<p class="aheadsum">${esc(headStartSummary(meal))}</p>` : ''}
    <ul class="list">${list.map(({ d, st }) => itemHtml(meal.id, st.key, `<span class="body"><span class="aheadwhen">${esc(aheadLabel(st.ahead))}</span><strong>${esc(st.text)}</strong>${st.amount ? `<span class="used">${esc(scaleText(st.amount))}</span>` : ''}${st.countUp ? `<span class="curow">${sinceHtml(meal, st.key)}${countBtnHtml(meal, st.key, true)}</span>` : ''}<span class="sub"><span class="${d.chip} prepdish">${esc(cookTabName(meal, d))}</span> step ${esc(st.num)}</span></span>`, 'aheaditem')).join('')}</ul></details>`;
}
// A short summary of the head start for the Meals card and the top of the Head start card: the spreadsheet's
// "Ahead" rows if there are any ("Marinate the steak · about 1 hour ahead"); otherwise the early step that actually
// waits (marinate / rest / thaw), plus how many other early steps go with it.
const aheadWhen = (t) => (/overnight/i.test(t) ? 'the night before' : t ? `about ${String(t).trim()} ahead` : '');
function headStartSummary(meal) {
  if (meal.aheadNotes && meal.aheadNotes.length) return meal.aheadNotes.map((n) => `${n.text}${n.when ? ` · ${aheadWhen(n.when)}` : ''}`).join('; ');
  const list = headStart(meal); if (!list.length) return '';
  const waits = list.find(({ st }) => /\b(marinat|thaw|soak|chill|brine)/i.test(st.text)) || list.find(({ st }) => stepMinutes(st.text))
    || list.find(({ st }) => /\b(rest|sit)\b(?! of)/i.test(st.text)) || list[0];
  const others = list.length - 1, first = waits.st.text.replace(/\s*\(.*?\)\s*/g, ' ').split(/(?<=\.)\s/)[0].replace(/\s+/g, ' ').replace(/\.$/, '').trim();
  return `${first}${others ? ` (+${others} more step${others > 1 ? 's' : ''})` : ''} · ${aheadWhen(waits.st.ahead)}`;
}
// ---- Big meals (Thanksgiving): a Clock row gives the plan's 0:00 a clock time, so every Plan row gets a real time
// ("3:20 PM"), and Uses rows say what's in the oven, on the stove, grill or air fryer when. The whole day can be moved
// earlier or later in the app (calendar/plan fs: meal ID -> minutes), for both phones.
const feastShift = (meal) => Number((state.feastShift || {})[meal.id]) || 0;
const tlClock = (meal, min) => meal.clock + feastShift(meal) + min; // minutes of the day
const tlStrip = (t) => String(t).replace(/\s*\((?:[^()]*\bsteps?\b[^()]*)\)/g, '').replace(/\s+\./g, '.').trim();
function planRowKeys(meal, p) {
  const keys = [];
  for (const m of String(p.text).matchAll(REF_RE)) {
    const d = resolveRef(m[1], meal); if (!d) continue;
    const a = +m[3], b = m[4] ? +m[4].replace(/\D/g, '') : a;
    for (let i = a; i <= b; i++) if (d.steps[i - 1]) keys.push(d.steps[i - 1].key);
  }
  return keys.length ? keys : [p.key]; // a row without steps ("Eat.") ticks itself
}
const isFeast = (meal) => !!meal && meal.clock != null; // a big meal (Thanksgiving): its own hub page, and named by the meal, not the turkey
const dinnerName = (meal) => (isFeast(meal) ? meal.title : meal.main.name);
function tlRows(meal) { return meal.plan.filter((p) => p.min != null).slice().sort((a, b) => a.min - b.min || a.order - b.order); }
const tlDay = (meal) => nextPlanned(meal.name);
const nowMinutes = () => { const d = new Date(); return d.getHours() * 60 + d.getMinutes(); };
function tlRowDone(meal, p) { const t = state.ticks[meal.id] || {}; return planRowKeys(meal, p).every((k) => t[k]); }
function tlNext(meal) { // today only: what's due now (overdue, not ticked) and what's next
  if (meal.clock == null || tlDay(meal) !== dayKey(new Date())) return null;
  const now = nowMinutes(), rows = tlRows(meal).filter((p) => !tlRowDone(meal, p));
  return { late: rows.filter((p) => tlClock(meal, p.min) <= now), next: rows.find((p) => tlClock(meal, p.min) > now) || null, now };
}
function tlBannerHtml(meal) {
  const n = tlNext(meal); if (!n) return '';
  const late = n.late[n.late.length - 1];
  const nx = n.next ? `<p class="tlnx"><span class="tlwhen">Next · ${fmtClock(tlClock(meal, n.next.min))}${(() => { const m = tlClock(meal, n.next.min) - n.now; return m <= 90 ? ` (in ${fmtDuration(m)})` : ''; })()}</span>${esc(tlStrip(n.next.text))}</p>` : '';
  const now = late ? `<p class="tlnow"><span class="tlwhen">Now${n.late.length > 1 ? ` · ${n.late.length} to catch up on` : ''}</span>${esc(tlStrip(late.text))}</p>` : '';
  return now || nx ? now + nx : '<p class="tlnx"><span class="tlwhen">All done</span>Time to eat!</p>';
}
function timelineHtml(meal, dayOnly = false) {
  if (meal.clock == null || !meal.plan.length) return '';
  const day = tlDay(meal), today = dayKey(new Date()), rows = tlRows(meal), before = dayOnly ? [] : meal.plan.filter((p) => p.min == null);
  const eat = rows.length ? tlClock(meal, rows[rows.length - 1].min) : null, sh = feastShift(meal);
  const row = (p, timed) => { const keys = planRowKeys(meal, p);
    return `<li class="item preptask tlrow" data-prepkeys="${esc(keys.join(','))}" data-scope="${esc(meal.id)}"${timed ? ` data-tlat="${tlClock(meal, p.min)}"` : ''} role="checkbox" aria-checked="false" tabindex="0"><span class="box">${CHECK_SVG}</span>
      ${timed ? `<span class="tltime">${fmtClock(tlClock(meal, p.min))}</span>` : ''}<span class="tltext">${linkRefs(p.text, meal)}</span></li>`; };
  const dayLabel = day ? (day === today ? 'Today' : fmtDay(keyToDate(day), { weekday: 'long', month: 'short', day: 'numeric' })) : 'Not on the calendar yet';
  return `<details class="card timeline" id="${esc(meal.id)}-timeline" open><summary class="plan-sum"><div class="planhead"><p class="section-label">Timeline</p><span class="plantime">${ICONS.cal} ${esc(dayLabel)}</span></div></summary>
    ${eat != null ? `<div class="tleat"><span>Eat at <strong>${fmtClock(eat)}</strong>${sh ? ` <span class="small">(${fmtDuration(Math.abs(sh))} ${sh > 0 ? 'later' : 'earlier'} than planned)</span>` : ''}</span>
      <span class="tlshift"${state.guest ? ' hidden' : ''}><button type="button" data-tlshift="-15" data-meal="${esc(meal.id)}" aria-label="15 minutes earlier">−15</button><button type="button" data-tlshift="15" data-meal="${esc(meal.id)}" aria-label="15 minutes later">+15</button>${sh ? `<button type="button" data-tlshift="0" data-meal="${esc(meal.id)}">Reset</button>` : ''}</span></div>` : ''}
    <div class="tlbanner" data-tlbanner="${esc(meal.id)}">${tlBannerHtml(meal)}</div>
    ${before.length ? `<p class="section-label">Before the day</p><ul class="list tllist">${before.map((p) => row(p, false)).join('')}</ul>` : ''}
    <p class="section-label">${day === today ? 'Today' : 'On the day'}</p><ul class="list tllist">${rows.map((p) => row(p, true)).join('')}</ul></details>`;
}
// Oven, stove, grill, air fryer: one lane each across the day, with clashes called out.
function equipClashes(meal) {
  const out = [], over = (a, b) => a.from < b.to && b.from < a.to;
  const by = new Map(); meal.uses.forEach((u) => { if (!by.has(u.what)) by.set(u.what, []); by.get(u.what).push(u); });
  for (const [what, list] of by) {
    if (/stove|burner|cooktop/i.test(what)) {
      let worst = 0, at = 0;
      for (const u of list) { const n = list.filter((v) => v.from <= u.from && u.from < v.to).reduce((s, v) => s + v.burners, 0); if (n > worst) { worst = n; at = u.from; } }
      if (worst > 4) out.push({ what, at, msg: `The stove needs ${worst} burners at once` , items: list.filter((v) => v.from <= at && at < v.to) });
      continue;
    }
    for (let i = 0; i < list.length; i++) for (let j = i + 1; j < list.length; j++) {
      const a = list[i], b = list[j]; if (!over(a, b)) continue;
      if (/oven/i.test(what)) { if (a.temp && b.temp && a.temp !== b.temp) out.push({ what, at: Math.max(a.from, b.from), msg: `Oven at ${a.temp}°F and ${b.temp}°F at the same time`, items: [a, b] }); }
      else out.push({ what, at: Math.max(a.from, b.from), msg: `Two things in the ${what.toLowerCase()} at once`, items: [a, b] });
    }
  }
  return out.sort((a, b) => a.at - b.at);
}
function equipHtml(meal) {
  if (!meal.uses.length || meal.clock == null) return '';
  const lanes = [...new Set(meal.uses.map((u) => u.what))], clashes = equipClashes(meal), bad = new Set(clashes.flatMap((c) => c.items));
  const lo = Math.floor(tlClock(meal, Math.min(...meal.uses.map((u) => u.from))) / 60) * 60, hi = Math.ceil(tlClock(meal, Math.max(...meal.uses.map((u) => u.to))) / 60) * 60;
  const pct = (m) => ((m - lo) / (hi - lo)) * 100, isToday = tlDay(meal) === dayKey(new Date()), now = nowMinutes();
  const hours = []; for (let m = lo; m <= hi; m += 60) hours.push(m);
  const axis = `<div class="eqaxis">${hours.map((m, i) => `<span style="left:${pct(m)}%"${i === hours.length - 1 ? ' class="last"' : ''}>${(Math.floor(m / 60) % 12) || 12}${i === 0 || Math.floor(m / 60) === 12 ? (m < 720 ? 'am' : 'pm') : ''}</span>`).join('')}</div>`;
  const laneHtml = lanes.map((what) => {
    const list = meal.uses.filter((u) => u.what === what).slice().sort((a, b) => a.from - b.from), rowsEnd = []; // stack overlapping uses
    list.forEach((u) => { let r = rowsEnd.findIndex((e) => e <= u.from); if (r < 0) { r = rowsEnd.length; rowsEnd.push(0); } rowsEnd[r] = u.to; u._row = r; });
    return `<div class="eqlane"><span class="eqname">${esc(what)}</span><div class="eqtrack" style="height:${rowsEnd.length * 26}px">${hours.map((m) => `<i class="eqgrid" style="left:${pct(m)}%"></i>`).join('')}
      ${list.map((u) => { const a = tlClock(meal, u.from), b = tlClock(meal, u.to); return `<button type="button" class="eqbar${bad.has(u) ? ' clash' : ''}" style="left:${pct(a)}%;width:max(4px,calc(${pct(b) - pct(a)}% - 2px));top:${u._row * 26}px" data-eqtip="${esc(`${fmtClock(a)}–${fmtClock(b)} · ${what}: ${u.text}`)}" aria-label="${esc(`${fmtClock(a)} to ${fmtClock(b)}: ${u.text}`)}"><span>${esc(u.text.split(/[,(]/)[0])}</span></button>`; }).join('')}
      ${isToday && now >= lo && now <= hi ? `<i class="eqnow" style="left:${pct(now)}%"></i>` : ''}</div></div>`;
  }).join('');
  const listHtml = lanes.map((what) => `<h4>${esc(what)}</h4><ul class="eqlist">${meal.uses.filter((u) => u.what === what).slice().sort((a, b) => a.from - b.from).map((u) => `<li${bad.has(u) ? ' class="clash"' : ''}><span class="tltime">${fmtClock(tlClock(meal, u.from))}–${fmtClock(tlClock(meal, u.to))}</span>${esc(u.text)}</li>`).join('')}</ul>`).join('');
  return `<details class="card equip" open><summary class="plan-sum"><div class="planhead"><p class="section-label">Oven, stove &amp; grill</p>${clashes.length ? `<span class="plantime eqwarn">${ICONS.warn} ${clashes.length} clash${clashes.length > 1 ? 'es' : ''}</span>` : '<span class="plantime">No clashes</span>'}</div></summary>
    ${clashes.map((c) => `<div class="startfirst eqclash"><strong>${ICONS.warn} ${fmtClock(tlClock(meal, c.at))}</strong>${esc(c.msg)}: ${c.items.map((u) => esc(u.text.split(/[,(]/)[0])).join(' and ')}</div>`).join('')}
    <button type="button" class="btn tlviewbtn" data-tlview="${esc(meal.id)}">${ICONS.cal} View timeline</button>
    <details class="ingfold eqfold"><summary><h3>As a list</h3></summary>${listHtml}</details></details>`;
}
// ---- The feast hub: buttons for each day ahead, the day itself, and one big button per dish (by start time; done ones last)
const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const rowDay = (p) => { const m = String(p.text).match(/^(Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday)\b/i); return m ? m[1][0].toUpperCase() + m[1].slice(1).toLowerCase() : 'Before'; };
function feastWeekday(meal) {
  const d = tlDay(meal); if (d) return WEEKDAYS[keyToDate(d).getDay()];
  const m = String(meal.clockNote || '').match(/^(Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday)/i); return m ? m[1][0].toUpperCase() + m[1].slice(1).toLowerCase() : 'The day';
}
function aheadDays(meal) { // [{ day, rows }] in plan order (Sunday … Wednesday)
  const out = [];
  for (const p of meal.plan.filter((x) => x.min == null)) { const d = rowDay(p); let g = out.find((x) => x.day === d); if (!g) out.push(g = { day: d, rows: [] }); g.rows.push(p); }
  return out;
}
function daysBefore(meal, day) {
  const f = WEEKDAYS.indexOf(feastWeekday(meal)), d = WEEKDAYS.indexOf(day); if (f < 0 || d < 0) return '';
  const n = (f - d + 7) % 7; return n === 1 ? 'The day before' : n ? `${n} days before` : '';
}
function dishStart(meal, d) { // when a dish starts: the first plan row that mentions it
  const rows = meal.plan.filter((p) => p.dishes && p.dishes.has(d));
  const before = rows.filter((p) => p.min == null), timed = rows.filter((p) => p.min != null).sort((a, b) => a.min - b.min);
  if (before.length) { const p = before[0]; return { rank: meal.plan.filter((x) => x.min == null).indexOf(p), text: rowDay(p) }; }
  if (timed.length) return { rank: 1000 + timed[0].min, text: fmtClock(tlClock(meal, timed[0].min)) };
  return { rank: 5000, text: '' };
}
function dishProgress(meal, d) { const t = state.ticks[meal.id] || {}; const n = d.steps.filter((x) => t[x.key]).length; return { n, total: d.steps.length, done: d.steps.length > 0 && n === d.steps.length }; }
function feastDishStatusHtml(meal, d) { const s = dishStart(meal, d), pr = dishProgress(meal, d); return pr.done ? '<p class="fdstatus done">✓ Done</p>' : s.text ? `<p class="fdstatus">Starts ${/^\d/.test(s.text) ? 'at ' : ''}${esc(s.text)}${pr.n ? ` · ${pr.n} of ${pr.total} steps done` : ''}</p>` : ''; }
function hubSignature(meal) { return meal.dishes.map((d) => +dishProgress(meal, d).done).join('') + aheadDays(meal).map((g) => +g.rows.every((p) => tlRowDone(meal, p))).join(''); }
function guestFooterHtml() {
  return `<div class="guestfoot"><span>Signed in as ${esc((state.user && state.user.email) || '')}</span><button type="button" class="btn ghost" data-guestupdate>Check for updates</button><button type="button" class="btn ghost" id="signout">Sign out</button></div>`;
}
function renderFeastHub(meal) {
  setTitle(meal.title, true); setTab('meals'); curScale = scaleOf(meal.rid);
  const S = meal.id, ahead = aheadDays(meal), wd = feastWeekday(meal), today = dayKey(new Date());
  const dayBtn = (href, title, sub, done, cls = '') => `<a class="fbtn fday${done ? ' done' : ''}${cls}" href="${href}"><b>${esc(title)}</b><span>${done ? '✓ Done' : esc(sub)}</span></a>`;
  const days = ahead.map((g) => { const n = g.rows.filter((p) => tlRowDone(meal, p)).length;
    return dayBtn(`#/meal/${S}/ahead-${encodeURIComponent(g.day)}`, g.day, `${daysBefore(meal, g.day) || 'Ahead'} · ${n} of ${g.rows.length} jobs`, n === g.rows.length); });
  const rows = tlRows(meal), eat = rows.length ? fmtClock(tlClock(meal, rows[rows.length - 1].min)) : '';
  days.push(dayBtn(`#/meal/${S}/day`, tlDay(meal) === today ? 'Today' : wd, `The timeline${eat ? ` · eat at ${eat}` : ''}`, rows.length > 0 && rows.every((p) => tlRowDone(meal, p)), ' fthe'));
  const dishes = meal.dishes.map((d, i) => ({ d, i, s: dishStart(meal, d), p: dishProgress(meal, d) }))
    .sort((a, b) => a.p.done - b.p.done || a.s.rank - b.s.rank || a.i - b.i);
  let h = banners();
  h += `<div class="listhead">${progressHtml(S, meal.keys)}</div>`;
  h += `<div class="tlbanner" data-tlbanner="${esc(S)}">${tlBannerHtml(meal)}</div>`;
  h += `<p class="section-label fhlabel">Days</p><div class="fgrid">${days.join('')}</div>`;
  if (meal.uses.length || rows.length) h += `<button type="button" class="btn tlviewbtn fhtl" data-tlview="${esc(S)}">${ICONS.cal} View ${esc(wd)}’s timeline</button>`;
  h += `<p class="section-label fhlabel">Dishes <span class="small">by when they start</span></p><div class="fgrid">${dishes.map(({ d, i, s, p }) =>
    `<a class="fbtn fdish ft-${d.type.toLowerCase()}${p.done ? ' done' : ''}" href="#/meal/${S}/${i}"><em class="ftype">${esc(d.type)}</em><b>${esc(d.name)}</b><span>${p.done ? '✓ Done' : `${s.text ? `Starts ${/^\d/.test(s.text) ? '' : ''}${esc(s.text)}` : esc(d.type)}${p.n ? ` · ${p.n}/${p.total}` : ''}`}</span></a>`).join('')}</div>`;
  h += `<a class="partof fhall" href="#/meal/${S}/all">Everything on one page<span>›</span></a>`;
  if (!state.guest) h += ratingCardHtml(meal) + nextTimeCardHtml(meal);
  view().innerHTML = `<div class="feasthub" data-sig="${hubSignature(meal)}" data-meal="${esc(S)}">${h}</div>`;
  refreshTicks();
}
function renderFeastDay(meal) {
  setTitle(`${feastWeekday(meal)} · ${meal.title}`, true); setTab('meals'); curScale = scaleOf(meal.rid);
  let h = banners() + `<a class="partof" href="#/meal/${esc(meal.id)}">Back to <b>${esc(meal.title)}</b><span>All the dishes ›</span></a>`;
  h += timelineHtml(meal, true) + equipHtml(meal) + headStartHtml(meal) + prepCardHtml(meal);
  view().innerHTML = h; refreshTicks();
}
function renderFeastAhead(meal, day) {
  const g = aheadDays(meal).find((x) => x.day === day); if (!g) { location.replace(`#/meal/${meal.id}`); return; }
  setTitle(`${day} · ${meal.title}`, true); setTab('meals'); curScale = scaleOf(meal.rid);
  const S = meal.id, prepOf = new Map();
  let h = banners() + `<a class="partof" href="#/meal/${esc(S)}">Back to <b>${esc(meal.title)}</b><span>All the dishes ›</span></a>`;
  h += `<section class="card"><p class="section-label">${esc(day)}${daysBefore(meal, day) ? ` · ${esc(daysBefore(meal, day).toLowerCase())}` : ''}</p><ul class="list tllist">${g.rows.map((p) => { const keys = planRowKeys(meal, p);
    return `<li class="item preptask tlrow" data-prepkeys="${esc(keys.join(','))}" data-scope="${esc(S)}" role="checkbox" aria-checked="false" tabindex="0"><span class="box">${CHECK_SVG}</span><span class="tltext">${linkRefs(p.text, meal)}</span></li>`; }).join('')}</ul></section>`;
  // the steps those jobs cover, dish by dish (same ticks and timers as the full recipe)
  const want = new Map();
  for (const p of g.rows) for (const m of String(p.text).matchAll(REF_RE)) { const d = resolveRef(m[1], meal); if (!d) continue; const a = +m[3], b = m[4] ? +m[4].replace(/\D/g, '') : a; if (!want.has(d)) want.set(d, new Set()); for (let i = a; i <= b; i++) want.get(d).add(i); }
  for (const [d, nums] of want) {
    const steps = d.steps.filter((x, i) => nums.has(i + 1)), di = meal.dishes.indexOf(d);
    const aid = `${d.anchor}-ahead-${slug(day)}`; // folds by itself once that day's steps for the dish are all ticked
    h += `<section class="card dish${foldedDishes.has(aid) ? ' folded' : ''}" id="${aid}" data-dishkeys="${esc(steps.map((x) => x.key).join(','))}" data-meal="${esc(S)}"><div class="dish-head foldable ${d.dc}" title="Fold or open this dish"><p class="section-label">${d.type}</p><h2>${esc(d.name)}</h2><p class="makes"><a class="fdlink" href="#/meal/${esc(S)}/${di}">Whole recipe ›</a></p></div>`;
    if (d.groups.length) h += `<details class="ingfold"><summary><h3>Ingredients</h3></summary>${d.groups.map((gr) => `${gr.name ? `<h4>${esc(gr.name)}</h4>` : ''}<ul class="list ings">${gr.items.map((it) => `<li class="ing">${it.amount ? `<span class="amt">${esc(scaleText(it.amount))}</span> ` : ''}${esc(it.text)}</li>`).join('')}</ul>`).join('')}</details>`;
    h += stepsHeadHtml(meal, steps.map((x) => x.key)) + '<ul class="list">' + steps.map((x) => stepItemHtml(meal, d, x, prepOf, false)).join('') + '</ul></section>';
  }
  view().innerHTML = h; refreshTicks();
}
// Full-screen timeline: one lane per appliance, then one per dish (from its first to its last job on the day).
// It scrolls sideways and zooms: pinch (or − / + / Fit), from the whole day on one screen up to every 5-minute job readable.
// Everything is placed in hours times --px (pixels per hour), so zooming only changes that one number.
function openTimeline(meal) {
  const rows = tlRows(meal); if (!rows.length) return;
  const NAME = 108, MAXPX = 1200, isToday = tlDay(meal) === dayKey(new Date()), now = nowMinutes();
  const dishLanes = meal.dishes.map((d) => { const mine = rows.filter((p) => p.dishes && p.dishes.has(d)); if (!mine.length) return null;
    const last = mine[mine.length - 1], nxt = rows.find((p) => p.min > last.min);
    return { d, from: tlClock(meal, mine[0].min), to: tlClock(meal, nxt ? nxt.min : last.min + 10), jobs: mine }; }).filter(Boolean).sort((a, b) => a.from - b.from);
  const ahead = meal.dishes.filter((d) => !dishLanes.some((x) => x.d === d));
  const uses = meal.uses.map((u) => ({ ...u, a: tlClock(meal, u.from), b: tlClock(meal, u.to) }));
  const all = [...uses.flatMap((u) => [u.a, u.b]), ...dishLanes.flatMap((x) => [x.from, x.to]), ...rows.map((p) => tlClock(meal, p.min))];
  const lo = Math.floor(Math.min(...all) / 60) * 60, hi = Math.ceil(Math.max(...all) / 60) * 60, H = (hi - lo) / 60;
  const h = (m) => ((m - lo) / 60).toFixed(4); // hours from the left edge
  const at = (m) => `calc(var(--px) * ${h(m)})`;
  const bad = new Set(equipClashes(meal).flatMap((c) => c.items.map((u) => u.text + u.from)));
  const grid = []; for (let m = lo; m <= hi; m += 30) grid.push(`<i class="tg${m % 60 ? ' half' : ''}" style="left:${at(m)}"></i>`);
  const axis = []; for (let m = lo; m < hi; m += 60) axis.push(`<span class="${((m - lo) / 60) % 2 ? 'odd' : ''}" style="left:${at(m)}">${fmtClock(m).replace(':00', '')}</span>`);
  const stack = (items) => { const ends = []; items.forEach((it) => { let r = ends.findIndex((e) => e <= it.a); if (r < 0) { r = ends.length; ends.push(0); } ends[r] = it.b; it.row = r; }); return Math.max(1, ends.length); };
  const lane = (name, items, cls = '') => { const n = stack(items); return `<div class="tlane${cls}"><div class="tlname">${name}</div><div class="tltrack" style="width:calc(var(--px) * ${H});height:calc(var(--lh) * ${n} + 6px)">${grid.join('')}${items.map((it) =>
    `<button type="button" class="tbar ${it.cls || ''}" data-h0="${h(it.a)}" data-h1="${h(it.b)}" style="left:calc(var(--px) * ${h(it.a)} + 1px);width:max(14px, calc(var(--px) * ${(((it.b - it.a) / 60)).toFixed(4)} - 2px));top:calc(var(--lh) * ${it.row} + 4px)" data-eqtip="${esc(it.tip)}"><b>${esc(it.label)}</b><small>${fmtClock(it.a)}–${fmtClock(it.b)}</small></button>`).join('')}</div></div>`; };
  const order = ['oven', 'stove', 'grill', 'air fryer'], whats = [...new Set(uses.map((u) => u.what))].sort((a, b) => order.indexOf(a.toLowerCase()) - order.indexOf(b.toLowerCase()));
  let body = `<div class="tlaxis" style="width:calc(var(--px) * ${H})">${axis.join('')}</div>`;
  body += whats.map((w) => lane(esc(w), uses.filter((u) => u.what === w).sort((a, b) => a.a - b.a).map((u) => ({ a: u.a, b: u.b, label: u.text, tip: `${fmtClock(u.a)}–${fmtClock(u.b)} · ${w}: ${u.text}`, cls: 'eq' + (bad.has(u.text + u.from) ? ' clash' : '') })))).join('');
  body += `<div class="tlsep">Dishes</div>`;
  body += dishLanes.map(({ d, from, to, jobs }) => lane(`<span class="${d.chip} tldot"></span>${esc(cookTabName(meal, d))}`, [{ a: from, b: to, label: d.name, tip: `${d.name}: ${jobs.map((p) => `${fmtClock(tlClock(meal, p.min))} ${tlStrip(p.text)}`).join(' · ')}`, cls: `dish ${d.chip}` }], ' dl')).join('');
  if (isToday) body += `<i class="tlnowline" hidden><b></b></i>`; // on the day: a line at the time now, moving along
  let dlg = $('#tldlg'); if (!dlg) { dlg = document.createElement('dialog'); dlg.id = 'tldlg'; document.body.appendChild(dlg); }
  dlg.innerHTML = `<div class="tldhead"><div><p class="section-label">Timeline</p><h2>${esc(meal.title)}</h2></div><button type="button" class="btn ghost" data-tlclose>Close</button></div>
    <div class="tlzoom"><span class="small">Pinch to zoom.${ahead.length ? ` Made ahead: ${ahead.map((d) => esc(cookTabName(meal, d))).join(', ')}.` : ''}</span><span class="tlzbtns"><button type="button" data-tlz="out" aria-label="Zoom out">−</button><button type="button" data-tlz="fit">Fit</button><button type="button" data-tlz="in" aria-label="Zoom in">+</button></span></div>
    <div class="tlscroll"><div class="tlinner">${body}</div></div><p class="tldetail" hidden></p>`;
  dlg.querySelector('[data-tlclose]').addEventListener('click', () => dlg.close());
  dlg.onclick = (e) => {
    const z = e.target.closest('[data-tlz]');
    if (z) { e.stopPropagation(); const mid = sc.clientWidth / 2; if (z.dataset.tlz === 'fit') zoomTo(fitPx(), mid); else zoomTo(px * (z.dataset.tlz === 'in' ? 1.6 : 1 / 1.6), mid); return; }
    const b = e.target.closest('[data-eqtip]'); if (!b) return; e.stopPropagation(); const d = dlg.querySelector('.tldetail'); d.textContent = b.dataset.eqtip; d.hidden = false;
  };
  dlg.showModal();
  const sc = dlg.querySelector('.tlscroll'), inner = dlg.querySelector('.tlinner');
  const fitPx = () => Math.max(20, (sc.clientWidth - NAME - 8) / H), minPx = () => Math.min(fitPx(), 200);
  let px = 200;
  const bars = [...dlg.querySelectorAll('.tbar')].map((el) => ({ h0: +el.dataset.h0, h1: +el.dataset.h1, kids: [...el.children] }));
  const keepLabels = () => { const v = sc.scrollLeft; for (const b of bars) { const left = b.h0 * px, w = (b.h1 - b.h0) * px; const off = Math.max(0, Math.min(v - left, w - 70)); const t = off > 0 ? `translateX(${off}px)` : ''; b.kids.forEach((k) => { k.style.transform = t; }); } }; // a bar that starts off to the left keeps its name in view
  const apply = () => { inner.style.setProperty('--px', px + 'px'); inner.style.width = `${px * H + NAME}px`; inner.classList.toggle('dense', px < 90); inner.classList.toggle('tiny', px < 55); keepLabels(); };
  // zoom keeping the time under `x` (pixels from the left of the scroll box) in place
  const zoomTo = (want, x) => { const t = (sc.scrollLeft + x - NAME) / px; px = Math.max(minPx(), Math.min(MAXPX, want)); apply(); sc.scrollLeft = t * px + NAME - x; };
  sc.addEventListener('scroll', () => requestAnimationFrame(keepLabels), { passive: true });
  let pinch = null;
  const two = (e) => { const [a, b] = e.touches, r = sc.getBoundingClientRect(); return { d: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY), x: (a.clientX + b.clientX) / 2 - r.left }; };
  sc.addEventListener('touchstart', (e) => { if (e.touches.length === 2) { const t = two(e); pinch = { d: t.d, px }; } }, { passive: true });
  sc.addEventListener('touchmove', (e) => { if (!pinch || e.touches.length !== 2) return; e.preventDefault(); const t = two(e); zoomTo(pinch.px * (t.d / pinch.d), t.x); }, { passive: false });
  sc.addEventListener('touchend', (e) => { if (e.touches.length < 2) pinch = null; }, { passive: true });
  sc.addEventListener('gesturestart', (e) => e.preventDefault()); // Safari: don't zoom the whole page
  sc.addEventListener('wheel', (e) => { if (!e.ctrlKey) return; e.preventDefault(); const r = sc.getBoundingClientRect(); zoomTo(px * Math.exp(-e.deltaY / 200), e.clientX - r.left); }, { passive: false }); // trackpad pinch on a computer
  px = fitPx(); apply(); // opens zoomed out: the whole day on one screen
  const nowLine = dlg.querySelector('.tlnowline');
  const moveNow = () => { if (!nowLine || !dlg.open) return; const n = nowMinutes(), show = tlDay(meal) === dayKey(new Date()) && n >= lo && n <= hi;
    nowLine.hidden = !show; if (show) { nowLine.style.left = at(n); nowLine.firstChild.textContent = fmtClock(n); } };
  moveNow(); const nowTimer = setInterval(() => { if (!dlg.open) { clearInterval(nowTimer); return; } moveNow(); }, 20000);
  keepLabels();
}
// Wide screens (sideways tablet, laptop): a feast shows its plan on the left (Thursday's timeline, or a day ahead) and,
// on the right, the dish you picked (or the dish buttons). Each side scrolls on its own and keeps its place.
let splitInner = false;
const feastPane = {};
function renderFeastSplit(meal, only) {
  const fp = feastPane[meal.id] || (feastPane[meal.id] = { left: 'day', right: null });
  if (only === 'day' || /^ahead-/.test(only || '')) fp.left = only;
  else if (only != null && /^\d+$/.test(only)) fp.right = only;
  else if (only == null) fp.right = null;
  const old = document.querySelector('.fsplit');
  const keepL = old && old.dataset.meal === meal.id && old.dataset.left === fp.left ? old.querySelector('.fleft').scrollTop : 0;
  const keepR = old && old.dataset.meal === meal.id && old.dataset.right === String(fp.right) ? old.querySelector('.fright').scrollTop : 0;
  splitInner = true;
  try {
    if (fp.left === 'day') renderFeastDay(meal); else renderFeastAhead(meal, decodeURIComponent(fp.left.slice(6)));
    const left = view().innerHTML;
    if (fp.right == null) renderFeastHub(meal); else renderMeal(meal.id, fp.right);
    const right = view().innerHTML;
    view().innerHTML = `<div class="fsplit" data-meal="${esc(meal.id)}" data-left="${esc(fp.left)}" data-right="${esc(String(fp.right))}"><div class="fleft">${left}</div><div class="fright">${right}</div></div>`;
  } finally { splitInner = false; }
  setTitle(meal.title, true); setTab('meals');
  const sp = view().querySelector('.fsplit');
  sp.querySelector('.fleft').scrollTop = keepL; sp.querySelector('.fright').scrollTop = keepR;
  paintPhotos(); refreshTicks();
}
function setFeastShift(id, n) {
  state.feastShift = state.feastShift || {};
  if (n) state.feastShift[id] = n; else delete state.feastShift[id];
  route();
  if (!state.firebase) { ls.set('local-fs', state.feastShift); return; }
  setDoc(doc(state.firebase.db, 'calendar', 'plan'), { fs: { [id]: n || deleteField() } }, { merge: true }).catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
// While the app is open on the day: a heads-up (toast and buzz) when a timeline step comes due.
function tlAlerts() {
  const today = dayKey(new Date()), now = nowMinutes(), fired = ls.get('tl-fired', {}); let changedF = false;
  for (const meal of (state.model && state.model.meals) || []) {
    if (meal.clock == null || tlDay(meal) !== today) continue;
    for (const p of tlRows(meal)) {
      const at = tlClock(meal, p.min), k = `${today}|${meal.id}|${p.key}|${at}`;
      if (at > now || now - at > 3 || fired[k] || tlRowDone(meal, p)) continue;
      fired[k] = 1; changedF = true;
      toast(`${fmtClock(at)}: ${tlStrip(p.text)}`, 9000); if (navigator.vibrate) navigator.vibrate([200, 100, 200]);
    }
  }
  if (changedF) { for (const k of Object.keys(fired)) if (k.slice(0, 10) < today) delete fired[k]; ls.set('tl-fired', fired); }
  document.querySelectorAll('[data-tlbanner]').forEach((el) => { const meal = mealById(el.dataset.tlbanner); if (meal) el.innerHTML = tlBannerHtml(meal); });
  paintDue();
  document.querySelectorAll('.tlrow[data-tlat]').forEach((el) => el.classList.toggle('late', tlDay(mealById(el.dataset.scope) || {}) === today && +el.dataset.tlat <= now && !el.classList.contains('done')));
}
// On the day, on a dish's own page: a step whose text has a clock time ("12:15 PM: take the ham out") shows
// "in 23 min" when that's under an hour away (moved with the timeline's −15 / +15), and "now" for a few minutes after.
function paintDue() {
  const m = location.hash.match(/^#\/meal\/([^/]+)\/(\d+)$/), meal = m && mealById(decodeURIComponent(m[1]));
  const on = meal && isFeast(meal) && tlDay(meal) === dayKey(new Date());
  document.querySelectorAll('.card.dish .item[data-key]').forEach((el) => {
    let badge = el.querySelector('.duein');
    if (el.dataset.clock === undefined) { const t = (el.querySelector('.body') || el).textContent.match(/\b(\d{1,2}):(\d{2})\s*(AM|PM)\b/i); el.dataset.clock = t ? clockMinutes(`${t[1]}:${t[2]} ${t[3]}`) : ''; } // read once, before any badge
    let txt = '';
    if (on && !el.classList.contains('done') && el.dataset.clock !== '') { const at = +el.dataset.clock + feastShift(meal), d = at - nowMinutes(); txt = d > 0 && d <= 60 ? `in ${d} min` : d <= 0 && d > -10 ? 'now' : ''; }
    if (!txt) { if (badge) badge.remove(); return; }
    if (!badge) { badge = document.createElement('span'); badge.className = 'duein'; const num = el.querySelector('.body .num'), body = el.querySelector('.body') || el; if (num) num.after(badge); else body.prepend(badge); }
    badge.textContent = txt; badge.classList.toggle('isnow', txt === 'now');
  });
}
setInterval(tlAlerts, 30000);
function headStartReminder(meal) { // today's card on Meals: until every early step is ticked, then how long it's been
  const t = state.ticks[meal.id] || {}, run = sinceRunning(meal);
  if (run.length) return run.map(({ st }) => `<p class="aheadnote sincenote"><span><strong>${esc(st.text.replace(/\s*\(.*?\)/g, ''))}</strong>${sinceHtml(meal, st.key)}</span></p>`).join('');
  const hs = headStart(meal), waits = hs.filter((y) => y.st.countUp); // the waiting step ticked = the head start is done
  if (waits.length ? waits.every((y) => t[y.st.key]) : hs.every((y) => t[y.st.key])) return '';
  const sum = headStartSummary(meal);
  return sum ? `<p class="aheadnote">${ICONS.bell}<span><strong>Head start:</strong> ${esc(sum)}</span></p>` : '';
}
function prepTasks(meal) {
  const tasks = new Map();
  meal.dishes.forEach((d) => d.steps.forEach((st) => {
    if (!st.prep || st.ahead) return; // head-start steps have their own card
    const k = st.prep.trim().toLowerCase();
    if (!tasks.has(k)) tasks.set(k, { name: st.prep.trim(), parts: [] });
    tasks.get(k).parts.push({ dish: d, amount: st.prepAmt, key: st.key, num: st.num });
  }));
  return [...tasks.values()];
}
function prepByDish(t) { // [[dish, [amounts]]], one entry per dish
  const m = new Map();
  for (const x of t.parts) { if (!m.has(x.dish)) m.set(x.dish, []); if (x.amount) m.get(x.dish).push(scaleText(x.amount)); }
  return [...m.entries()];
}
function prepCardHtml(meal) {
  const tasks = prepTasks(meal);
  if (!tasks.length) return '';
  const allPrepped = tasks.every((t) => t.parts.every((x) => (state.ticks[meal.id] || {})[x.key]));
  return `<details class="card prep"${allPrepped ? '' : ' open'} id="${meal.id}-prep" data-autofold="prep" data-meal="${esc(meal.id)}"><summary class="section-label">Prep list · do these first</summary>
    <ul class="list">${tasks.map((t, ti) => `<li class="item preptask" id="${esc(meal.id)}-p${ti}" data-prepkeys="${esc(t.parts.map((x) => x.key).join(','))}" data-scope="${esc(meal.id)}" role="checkbox" aria-checked="false" tabindex="0"><span class="box">${CHECK_SVG}</span>
      <span class="body"><strong>${esc(t.name)}</strong><span class="sub">${prepByDish(t).map(([d, amts]) => `${amts.length ? esc(amts.join(' + ')) + ' · ' : ''}<span class="${d.chip} prepdish">${esc(shortName(d))}</span>`).join(' + ')}</span></span>
      <button class="prepgo" data-prepgo="${esc(prepByDish(t).map(([d]) => `${d.anchor}-s${t.parts.find((x) => x.dish === d).num}|${d.type + ': ' + d.name.replace(/;|\|/g, ' ')}`).join(';'))}" aria-label="Go to the step">↓</button></li>`).join('')}</ul></details>`;
}

function renderMeal(id, only) {
  const full = mealById(id);
  if (!full) { if (state.model) location.replace('#/'); else view().innerHTML = '<p class="loading">Loading…</p>'; return; }
  if (isFeast(full) && !splitInner && only !== 'all' && matchMedia('(min-width: 900px)').matches) return renderFeastSplit(full, only); // wide screen: plan | recipe
  if (isFeast(full)) {
    if (only == null) return renderFeastHub(full);
    if (only === 'day') return renderFeastDay(full);
    if (/^ahead-/.test(only)) return renderFeastAhead(full, decodeURIComponent(only.slice(6)));
    if (only === 'all') only = null;
  }
  // #/meal/<id>/<n>: just one dish of the meal (from the Recipe Book). Same ticks; the meal's plan and rating stay with the whole meal.
  const one = only != null && full.dishes.length > 1 ? full.dishes[+only] : null;
  const meal = one ? Object.assign(Object.create(full), { dishes: [one], combined: null, starts: [], planTotal: '', planFirst: '', aheadNotes: one === full.main ? full.aheadNotes : [], keys: one.steps.map((x) => x.key) }) : full;
  setTitle(one ? one.name : meal.title, true); setTab('meals'); curScale = scaleOf(full.rid);
  const S = meal.id;
  const hasPlan = !!(meal.planTotal || meal.planFirst || meal.starts.length > 1);
  let h = '<nav class="jump">' + (hasPlan ? '<a href="#" data-jump="' + S + '-plan">Plan</a>' : '') + (prepTasks(meal).length ? '<a href="#" data-jump="' + S + '-prep">Prep</a>' : '') +
    (meal.combined ? '<a href="#" class="jump-all" data-jump="' + S + '-combined">All</a>' : '') +
    meal.dishes.map((d) => `<a href="#" class="${d.chip}" data-jump="${d.anchor}">${esc(cookTabName(meal, d))}</a>`).join('') + '</nav>';
  h += banners();
  // Everything ticked: a button at the top to start fresh (shown and hidden as you tick, in refreshTicks)
  h += `<button class="btn ghost untickall" data-untickall="${esc(S)}" data-keys="${esc(meal.keys.join(','))}" hidden>↺ Untick everything</button>`;
  if (one) h += isFeast(full) ? `<a class="partof" href="#/meal/${esc(full.id)}">Part of <b>${esc(full.title)}</b><span>All the dishes ›</span></a>${feastDishStatusHtml(full, one)}`
    : `<a class="partof" href="#/meal/${esc(full.id)}">${one === full.main ? 'Served with' : 'Part of'} <b>${esc(one === full.main ? full.sides.map((x) => x.name).join(' & ') : full.title)}</b><span>See the whole meal ›</span></a>`;
  else { const ri = ratingInfo(meal.name); h += `<div class="listhead">${progressHtml(S, meal.keys)}<a href="#" data-jump="${meal.id}-rate" class="rate-link">${ri.done ? starsText(ri.avg, ri.mine) : ri.mine ? '★ Rated' : '☆ Rate'}</a></div>`; }
  if (!one || one === full.main) h += nextTimeTopHtml(meal);
  h += servingsHtml(full);

  // ---- Plan first
  if (meal.planTotal || meal.planFirst || meal.starts.length > 1) {
    h += `<details class="card plan" id="${S}-plan" data-autofold="plan" data-meal="${esc(S)}"${planStarted(meal) ? '' : ' open'}><summary class="plan-sum">${planHeadHtml(meal)}</summary>`;
    if (meal.planFirst) h += `<div class="startfirst"><strong>${ICONS.warn} Start first</strong>${esc(meal.planFirst)}</div>`;
    if (meal.starts.length > 1) {
      const mainStart = (meal.starts.find((s) => s.dish === meal.main) || {}).min;
      h += '<p class="section-label">Start order</p><ol class="startorder">' + meal.starts.map((s, i) => {
        const early = i === 0 && s.dish !== meal.main && mainStart != null && s.min < mainStart;
        return `<li class="${s.dish.chip}" data-jump="${s.dish.anchor}">${early ? '<span class="first-badge">First</span>' : ''}${esc(s.dish.name)}<span class="at">${s.min === 0 ? 'at 0:00' : 'at ' + Math.floor(s.min / 60) + ':' + String(s.min % 60).padStart(2, '0')}</span></li>`;
      }).join('') + '</ol>';
    }
    h += '</details>';
  }

  if (!one && !isFeast(meal)) h += timelineHtml(meal) + equipHtml(meal);
  h += headStartHtml(meal);
  h += prepCardHtml(meal);
  const prepOf = new Map(); prepTasks(meal).forEach((t, ti) => t.parts.forEach((x) => prepOf.set(x.key, `${meal.id}-p${ti}`)));
  headStart(meal).forEach(({ st }) => prepOf.set(st.key, `${meal.id}-ahead`)); // the ↑ on a head-start step goes to that card

  // ---- steps all together, in cooking order (when the meal has a combined order and that view is chosen)
  const combinedView = !!meal.combined && ls.get('combined-view', true);
  if (meal.combined) h += `<nav class="seg viewseg" aria-label="Steps"><a href="#" data-stepview="split" class="${combinedView ? '' : 'on'}">By dish</a><a href="#" data-stepview="combined" class="${combinedView ? 'on' : ''}">Combined</a></nav>`;
  if (combinedView) {
    const ingAnchor = `${S}-combined`; // all the dishes' ingredients, grouped by dish, folded like each dish's own list
    const ings = meal.dishes.filter((x) => x.groups.length).map((x) => x.groups.map((g) => `<h4><span class="stepdish ${x.chip}">${esc(cookTabName(meal, x))}</span>${g.name ? esc(g.name) : ''}</h4><ul class="list ings">${g.items.map((it) =>
      `<li class="ing">${it.amount ? `<span class="amt">${esc(scaleText(it.amount))}</span> ` : ''}${esc(it.text)}</li>`).join('')}</ul>`).join('')).join('');
    const allDone = meal.combined.every((x) => (state.ticks[meal.id] || {})[x.s.key]);
    h += `<details class="card combined" id="${S}-combined" data-autofold="all" data-meal="${esc(meal.id)}"${allDone ? '' : ' open'}><summary class="comb-sum"><div class="dish-head comb-head"><p class="section-label">Combined</p><h2>All steps, in order</h2></div></summary>
      <div class="dishbtns"><button class="cookdishbtn" data-opencook="${esc(meal.id)}" data-dish="-1">${ICONS.cook} Cook mode</button></div>
      ${ings ? `<details class="ingfold" data-ings="${ingAnchor}"${openIngs.has(ingAnchor) ? ' open' : ''}><summary><h3>Ingredients</h3></summary>${ings}</details>` : ''}
      ${stepsHeadHtml(meal, meal.combined.map((x) => x.s.key))}<ul class="list">${meal.combined.map((x) => stepItemHtml(meal, x.d, x.s, prepOf, true)).join('')}</ul></details>`;
  }

  // ---- dishes (side by side on wide screens)
  h += `<div class="dishes cols-${meal.dishes.length}">`;
  for (const d of meal.dishes) {
    const pk = dishKey(d);
    h += `<section class="card dish${foldedDishes.has(d.anchor) ? ' folded' : ''}" id="${d.anchor}" data-dishkeys="${esc(d.steps.map((x) => x.key).join(','))}" data-meal="${esc(meal.id)}"><div class="dishphoto" data-photo="${esc(pk)}" data-name="${esc(d.name)}" hidden></div><div class="dish-head foldable ${d.dc}" title="Fold or open this dish"><p class="section-label">${d.type}</p><h2>${esc(d.name)}</h2>${d.makes ? `<p class="makes">${esc(scaleServings(d.makes))}</p>` : ''}${sourceLinkHtml(d)}<div class="dishbtns">${d.steps.length ? `<button class="cookdishbtn" data-opencook="${esc(meal.id)}" data-dish="${full.dishes.indexOf(d)}">${ICONS.cook} Cook mode</button>` : ''}<button class="photobtn" data-addphoto="${esc(pk)}" hidden>${ICONS.camera} Add photo</button></div></div>`;
    for (const t of d.tips) h += `<div class="tip tip-top"><strong>Tip:</strong> ${esc(t)}</div>`; // read before cooking, not after
    if (d.groups.length) {
      h += `<details class="ingfold" data-ings="${esc(d.anchor)}"${openIngs.has(d.anchor) ? ' open' : ''}><summary><h3>Ingredients</h3></summary>`;
      for (const g of d.groups) {
        if (g.name) h += `<h4>${esc(g.name)}</h4>`;
        h += '<ul class="list ings">' + g.items.map((it) =>
          `<li class="ing">${it.amount ? `<span class="amt">${esc(scaleText(it.amount))}</span> ` : ''}${esc(it.text)}</li>`).join('') + '</ul>';
      }
      h += '</details>';
    }
    if (d.steps.length && !combinedView) h += stepsHeadHtml(meal, d.steps.map((x) => x.key)) + '<ul class="list">' + d.steps.map((x) => stepItemHtml(meal, d, x, prepOf, false)).join('') + '</ul>';
    h += '</section>';
  }
  h += '</div>';
  if (!one && !state.guest) { h += ratingCardHtml(meal); h += nextTimeCardHtml(meal); }
  if (!one) h += `<button class="btn outline-danger" data-clear="${S}" data-label="${esc(meal.title)}">Clear ticks for this meal</button>`;
  view().innerHTML = h;
  fitJumpBar();
  refreshTicks();
}
// Plan card folds once every dish has been started; Prep list folds once everything on it is ticked.
// (Only when that happens, so you can open them again.) Ingredient lists fold by hand and stay folded.
const openIngs = new Set(), lastFoldDone = {}; // ingredient lists start folded (the steps show each amount); remember the ones opened
// "THE PLAN  (clock) About 1 hour", then whatever the Plan total row says beyond the time ("all in one skillet"), if anything
function planHeadHtml(meal) {
  const m = String(meal.planTotal || '').trim().match(/^([^.,;]*)[.,;]?\s*(.*)$/);
  const time = (m && m[1].trim()) || (meal.totalMin != null ? `About ${fmtDuration(meal.totalMin)}` : '');
  let extra = m ? m[2].trim() : ''; if (extra) extra = extra[0].toUpperCase() + extra.slice(1);
  return `<div class="planhead"><p class="section-label">The plan</p>${time ? `<span class="plantime">${ICONS.timer} ${esc(time)}</span>` : ''}</div>${extra ? `<p class="planextra">${esc(extra)}</p>` : ''}`;
}
// Fold or open a card smoothly: its height slides to the new size. If the card's top is above the screen, the page
// scrolls along with it, so what you're looking at stays put instead of jumping.
function animateFold(el, close, apply) {
  if (el._folding) return;
  if (matchMedia('(prefers-reduced-motion: reduce)').matches || !el.isConnected || !el.offsetParent) { apply(close); return; }
  const root = document.documentElement; root.style.overflowAnchor = 'none'; // we keep the place ourselves
  const y = scrollY, r = el.getBoundingClientRect();
  const from = el.offsetHeight; apply(close); const to = el.offsetHeight; apply(!close); scrollTo(0, y); // measure both sizes
  if (r.bottom < innerHeight * 0.4) { // mostly above the screen: nothing to watch, so change it at once and stay put
    apply(close); if (r.top < 0) scrollTo(0, y + (to - from)); root.style.overflowAnchor = ''; return;
  }
  // on screen: the browser slides the height (smoother than changing it ourselves every frame)
  if (!close) apply(false);
  el._folding = true; el.style.overflow = 'hidden';
  const a = el.animate([{ height: from + 'px' }, { height: to + 'px' }], { duration: 340, easing: 'cubic-bezier(.65,0,.35,1)', fill: 'forwards' });
  a.onfinish = () => { if (close) apply(true); a.cancel(); el.style.overflow = ''; el._folding = false; root.style.overflowAnchor = ''; };
}
function planStarted(meal) { const t = state.ticks[meal.id] || {}; return meal.dishes.filter((d) => d.steps.length).every((d) => d.steps.some((x) => t[x.key])); }
function autoFold() {
  document.querySelectorAll('details[data-autofold]').forEach((el) => {
    const meal = mealById(el.dataset.meal); if (!meal) return;
    const done = el.dataset.autofold === 'plan' ? planStarted(meal) : [...el.querySelectorAll('.item')].every((x) => x.classList.contains('done'));
    if (done && lastFoldDone[el.id] === false) animateFold(el, true, (c) => { el.open = !c; });
    lastFoldDone[el.id] = done;
  });
  // each dish card folds once all its steps are ticked (and starts folded when they already are)
  document.querySelectorAll('.card.dish[data-dishkeys]').forEach((el) => {
    const t = state.ticks[el.dataset.meal] || {}, keys = el.dataset.dishkeys.split(',').filter(Boolean);
    const done = keys.length > 0 && keys.every((k) => t[k]);
    if (done && lastFoldDone[el.id] === false) animateFold(el, true, (c) => setDishFold(el, c)); // just finished: slide shut
    else if (done && lastFoldDone[el.id] === undefined) setDishFold(el, true); // already finished when the page opened
    lastFoldDone[el.id] = done;
  });
}
const foldedDishes = new Set(); // dish cards folded by hand or when finished; kept while the app is open
function setDishFold(el, fold) { el.classList.toggle('folded', fold); if (fold) foldedDishes.add(el.id); else foldedDishes.delete(el.id); }
document.addEventListener('toggle', (e) => { const el = e.target; if (el.matches && el.matches('details.ingfold')) { if (el.open) openIngs.add(el.dataset.ings); else openIngs.delete(el.dataset.ings); } }, true);
// "STEPS  2/37 ▬▬▬" on one line: how many of these steps are ticked (kept up to date by refreshTicks)
const stepsHeadHtml = (meal, keys) => `<div class="stepshead"><h3>Steps</h3><span class="stepprog" data-stepscope="${esc(meal.id)}" data-stepkeys="${esc(keys.join(','))}"><span class="sp-n"></span><span class="bar"><b></b></span></span></div>`;
// One step of a recipe. In the combined list each step is tagged with its dish and numbered as in that dish.
function stepItemHtml(meal, d, s, prepOf, tagged) {
  const mins = s.countUp ? 0 : stepMinutes(s.text);
  return itemHtml(meal.id, s.key,
    `<span class="body">${tagged ? `<span class="stepdish ${d.chip}">${esc(cookTabName(meal, d))} ${esc(s.num)}</span>` : `<span class="num">${esc(s.num)}.</span>`}${prepOf.has(s.key) ? `<a href="#" class="toprep toprep-ic" data-jump="${esc(prepOf.get(s.key))}" aria-label="In the prep list" title="In the prep list">↑</a>` : ''}${esc(s.text)}${s.amount ? `<br><span class="used">${esc(scaleText(s.amount))}</span>` : ''}${sinceHtml(meal, s.key)}</span>${mins ? `<button class="timerbtn tb-side" data-timer="${mins}" data-step="${esc(s.key)}" data-label="${esc(timerLabel(d, s))}" data-meal="${esc(meal.id)}" aria-label="Start a ${mins} minute timer">${ICONS.timer}<span>${mins}m</span></button>` : s.countUp ? countBtnHtml(meal, s.key) : ''}`,
    mins || s.countUp ? 'hastimer' : '', `${d.anchor}-s${s.num}`);
}
function fitJumpBar() { // keep every top button on screen: shrink the text a little (down to 12.5px) if they don't fit
  const bar = document.querySelector('.jump'); if (!bar) return;
  bar.style.removeProperty('--jump-font');
  for (let f = 14.5; f >= 12.5 && bar.scrollWidth > bar.clientWidth + 1; f -= 0.5) bar.style.setProperty('--jump-font', f + 'px');
}
addEventListener('resize', fitJumpBar);
function shortName(d) { // short label for the jump bar
  const n = d.name.replace(/\s+with\s+.*$/i, '');
  return n.length > 26 ? n.slice(0, 24) + '…' : n;
}

// Variety check for the week on screen: the same meat two dinners in a row, or the same side three times.
// Each warning can be dismissed for a week (on this phone).
function proteinOf(meal) {
  const items = meal.main.groups.flatMap((g) => g.items).filter((it) => it.shop && !it.shop.none && /meat|seafood|fish/i.test(it.shop.section || '')).map((it) => it.shop.item.toLowerCase());
  for (const x of items) {
    if (/chicken/.test(x)) return 'Chicken'; if (/turkey/.test(x)) return 'Turkey';
    if (/beef|steak|ribeye|sirloin|brisket|chuck/.test(x)) return 'Beef'; if (/pork|bacon|sausage|kielbasa|ham\b/.test(x)) return 'Pork';
    if (/shrimp|prawn/.test(x)) return 'Shrimp'; if (/salmon|cod|tilapia|fish|tuna/.test(x)) return 'Fish';
  }
  return '';
}
function varietyHtml(keys) {
  const now = Date.now(), dis = ls.get('variety-dismissed', {}), out = [];
  const meals = keys.map((k) => { const v = state.plan[k], m = v && !customText(v) ? mealByName(v) : null; return { k, m }; });
  const day = (k) => fmtDay(keyToDate(k), { weekday: 'short' });
  for (let i = 0; i < meals.length - 1; i++) {
    const a = meals[i].m, b = meals[i + 1].m; if (!a || !b) continue;
    const pa = proteinOf(a); if (!pa || pa !== proteinOf(b)) continue;
    let j = i + 1; while (j + 1 < meals.length && meals[j + 1].m && proteinOf(meals[j + 1].m) === pa) j++;
    out.push({ id: `p|${pa}|${meals[i].k}`, text: `${pa} ${j - i + 1 === 2 ? 'twice' : j - i + 1 + ' nights'} in a row (${day(meals[i].k)}–${day(meals[j].k)})` }); i = j;
  }
  const sides = new Map(); meals.forEach(({ k, m }) => m && m.sides.forEach((d) => { const n = d.name; if (!sides.has(n)) sides.set(n, []); sides.get(n).push(k); }));
  for (const [n, ks] of sides) if (ks.length >= 3) out.push({ id: `s|${n}|${keys[0]}`, text: `${n} ${ks.length} times this week` });
  return out.filter((w) => !(dis[w.id] > now)).map((w) => `<div class="varietywarn"><span>⚠️ ${esc(w.text)}</span><button class="vw-x" data-varietyok="${esc(w.id)}" aria-label="Hide this for a week" title="Hide for a week">×</button></div>`).join('');
}
function renderCalendar() {
  setTitle('Calendar', false); setTab('calendar');
  const start = weekStart(state.calWeek), end = new Date(start); end.setDate(end.getDate() + 6);
  const today = dayKey(new Date());
  const label = state.calWeek === 0 ? 'This week' : state.calWeek === 1 ? 'Next week' : state.calWeek === -1 ? 'Last week' : '';
  let h = banners();
  if (!ls.get('cal-hint-seen', false)) h += `<div class="card hintcard"><p>Tap a day to choose or change its meal. Press and hold a meal (or a lunch, dessert or breakfast line) to drag it to another day.</p><button class="btn ghost" data-hintok="cal-hint-seen">Got it</button></div>`;
  h += `<div class="weeknav">
    <button class="btn ghost" data-week="-1" aria-label="Previous week">‹</button>
    <div><strong>${esc(fmtDay(start, { month: 'short', day: 'numeric' }))} – ${esc(fmtDay(end, { month: 'short', day: 'numeric' }))}</strong>${label ? `<span class="small">${label}</span>` : '<button class="linkbtn" data-week="0">Back to this week</button>'}</div>
    <button class="btn ghost" data-week="1" aria-label="Next week">›</button></div>`;
  { // the week at a glance: dinners planned, days still open, and (this week) what's left to buy
    const keys = [...Array(7)].map((_, i) => { const d = new Date(start); d.setDate(d.getDate() + i); return dayKey(d); });
    const dinners = keys.filter((k) => state.plan[k]).length, open = keys.filter((k) => k >= today && !state.plan[k]).length;
    const bits = [`${dinners} dinner${dinners === 1 ? '' : 's'} planned`];
    if (keys[6] >= today) bits.push(open ? `${open} day${open === 1 ? '' : 's'} open` : 'every day planned');
    if (state.calWeek === 0 && autoShop()) { const [dn, tot] = autoCounts(); bits.push(tot - dn ? `<a href="#/shopping">${tot - dn} item${tot - dn === 1 ? '' : 's'} to buy</a>` : 'shopping done'); }
    h += `<p class="weeksum">${bits.join(' · ')}</p>`;
    h += varietyHtml(keys);
  }
  h += `<ul class="days${weekSlide ? ' slide-' + weekSlide : ''}">`; weekSlide = '';
  for (let i = 0; i < 7; i++) {
    const d = new Date(start); d.setDate(d.getDate() + i);
    const k = dayKey(d), custom = customText(state.plan[k]), name = custom ? '' : state.plan[k], meal = name ? mealByName(name) : null;
    const past = k < today;
    const extras = daySlots(k).filter(([sl]) => sl !== 'dinner' && slotValue(k, sl)).map(([sl, label]) => { const v = slotValue(k, sl), mm = mealByName(v);
      return `<span class="xslot${(state.planDone[k] || {})[sl] ? ' isdone' : ''}" role="button" tabindex="0" data-slotpick="${k}|${sl}"><b>${label}</b> ${esc(customText(v) || (mm ? dinnerName(mm).replace(/\s+with\s+.*$/i, '') : 'No longer in the recipes'))}</span>`; }).join('');
    h += `<li class="day${k === today ? ' today' : ''}${past ? ' past' : ''}${state.plan[k] || extras ? '' : ' noplan'}">
      <div class="date"><span>${esc(fmtDay(d, { weekday: 'short' }))}</span><b>${d.getDate()}</b>${state.plan[k] || extras ? `<button class="addslot" data-addslot="${k}" aria-label="Add breakfast, lunch or dessert">＋</button>` : ''}</div>
      <button class="pick${(state.planDone[k] || {}).dinner ? ' dinnerdone' : ''}" data-day="${k}">${custom
        ? `<strong>${esc(custom)}</strong>`
        : name
        ? (() => {
          const ri = ratingInfo(name), rec = ri.record;
          const main = meal ? dinnerName(meal) : rec && rec.main ? rec.main : displayMealName(name);
          const sides = meal ? (isFeast(meal) ? [] : meal.sides.map((x) => x.name)) : rec && rec.sides ? rec.sides : [];
          return `${meal && meal.kind !== 'Main' ? kindBadge(meal) : ''}<strong>${esc(main)}</strong>${sides.length ? `<span class="small">with ${sides.map(esc).join(' &amp; ')}</span>` : ''}${ri.done ? `<span class="avg">${starsText(ri.avg, ri.mine)}</span>` : ''}${meal ? '' : '<span class="small">No longer in the recipes</span>'}`;
        })()
        : `<span class="addmeal">${k === today ? '+ Plan tonight' : '+ Add meal'}</span>`}${extras ? `<span class="xslots">${extras}</span>` : ''}</button>
      ${meal && k <= today ? (() => { const ri = ratingInfo(meal.name); return `<button class="ratebtn${ri.mine ? ' voted' : ''}" data-rateday="${k}" aria-label="Rate this meal">${ri.mine ? `★ ${ri.mine}` : '☆ Rate'}</button>`; })() : ''}
      ${state.plan[k] || extras ? '' : `<button class="addslot" data-addslot="${k}" aria-label="Add breakfast, lunch or dessert">＋</button>`}
      ${meal ? `<a class="open" href="#/meal/${meal.id}" aria-label="Open recipe">›</a>` : ''}
    </li>`;
  }
  h += '</ul>';
  view().innerHTML = h;
}
// A plan entry is either a recipe meal name (string) or a custom note ({ text: 'Chipotle + Leftovers' }).
const customText = (v) => (v && typeof v === 'object' && v.text ? String(v.text) : '');
// A meal can sit on only one upcoming day (today or later). Past days don't count, so meals can be repeated.
function plannedElsewhere(mealName, day) {
  const today = dayKey(new Date());
  const key = planKey(mealName);
  return planList().filter(([k, v]) => k !== day && k >= today && planKey(v) === key).map(([k]) => k).sort()[0] || null;
}
async function rateDialog(meal) {
  const ri = ratingInfo(meal.name);
  let dlg = $('#ratedlg');
  if (!dlg) { dlg = document.createElement('dialog'); dlg.id = 'ratedlg'; document.body.appendChild(dlg); }
  const status = ri.done ? `<strong class="avg">${starsText(ri.avg, ri.mine)}</strong> average of ${ri.count} votes`
    : ri.count && !ri.mine ? 'The other vote is in. Add yours to see the average.'
    : ri.mine ? 'Waiting for the other vote.' : 'The average shows once you have both voted.';
  dlg.innerHTML = `<form method="dialog"><p class="picktitle">Rate ${esc(dinnerName(meal))}</p>
    <div class="stars-input">${[1, 2, 3, 4, 5].map((n) => `<button class="star${n <= ri.mine ? ' on' : ''}" value="${n}" aria-label="${n} star${n > 1 ? 's' : ''}">★</button>`).join('')}</div>
    <p class="small">${status}</p>
    <div class="row-btns">${ri.mine ? '<button class="btn outline-danger" value="clear" style="width:auto">Remove my vote</button>' : ''}<button class="btn ghost" value="">Close</button></div></form>`;
  dlg.returnValue = '';
  const v = await new Promise((resolve) => { dlg.addEventListener('close', () => resolve(dlg.returnValue), { once: true }); dlg.showModal(); });
  if (v === 'clear') setRating(meal, null);
  else if (/^[1-5]$/.test(v)) { setRating(meal, Number(v)); toast(`You gave ${v} star${v > 1 ? 's' : ''}`); }
}
async function pickSlot(day) { // the + on a calendar day: which meal?
  const r = await formDialog(`<p class="picktitle">${esc(fmtDay(keyToDate(day), { weekday: 'long', month: 'long', day: 'numeric' }))}</p>
    <div class="picklist">${daySlots(day).map(([sl, label]) => { const v = slotValue(day, sl), mm = mealByName(v);
      return `<button class="pickopt" value="${sl}"><strong>${label}</strong>${v ? `<span class="small">${esc(customText(v) || (mm ? dinnerName(mm) : ''))}</span>` : ''}</button>`; }).join('')}
      ${slotValue(day, 'dessert') ? `<button class="pickopt" value="${nextDessertSlot(day)}"><strong>＋ Another dessert</strong><span class="small">Bake more than one that day</span></button>` : ''}</div>
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button></div>`);
  if (r.value) pickMeal(day, r.value);
}
const pkThumb = (x) => { const th = state.thumbs[dishKey(x.main)]; return th ? `<img class="pk-thumb" src="${th}" alt="">` : ''; };
// Takeout: pick one of our usual spots (shared list, kept in calendar/plan), plain "Takeout", or add / edit spots.
function saveSpots(list) {
  state.spots = list.map((x) => String(x).replace(/\s+/g, ' ').trim().slice(0, 40)).filter(Boolean).filter((x, i, a) => a.findIndex((y) => y.toLowerCase() === x.toLowerCase()) === i);
  if (!state.firebase) { ls.set('local-spots', state.spots); return; }
  setDoc(doc(state.firebase.db, 'calendar', 'plan'), { spots: state.spots }, { merge: true }).catch((e) => toast('Could not save: ' + (e.code || e.message)));
}
async function takeoutMenu(day, slot) {
  const spots = state.spots || [], cur = slotValue(day, slot), curSpot = cur && typeof cur === 'object' ? cur.takeout : null;
  const r = await formDialog(`<p class="picktitle">Takeout · ${esc(fmtDay(keyToDate(day), { weekday: 'long', month: 'short', day: 'numeric' }))}</p>
    <div class="picklist spotlist">${spots.map((sp, i) => `<button class="pickopt${curSpot === sp ? ' sel' : ''}" value="s${i}"><strong>${esc(sp)}</strong></button>`).join('')}
      <button class="pickopt${curSpot === true ? ' sel' : ''}" value="plain"><strong>Takeout</strong><span class="small">Not sure where yet</span></button></div>
    <div class="row-btns"><button class="btn ghost" value="edit">${spots.length ? 'Edit spots' : 'Add our spots'}</button><button class="btn ghost" value="">Cancel</button></div>`);
  if (!r.value) return;
  if (r.value === 'edit') { await editSpots(); takeoutMenu(day, slot); return; }
  if (r.value === 'plain') { setPlan(day, { text: 'Takeout', takeout: true }, slot); return; }
  const spot = /^s\d+$/.test(r.value) ? spots[+r.value.slice(1)] : '';
  if (spot) setPlan(day, { text: `Takeout · ${spot}`, takeout: spot }, slot);
}
// Edit spots: the one place to add, rename, remove and reorder our usual spots; saved all at once.
async function editSpots() {
  const row = (v) => `<div class="spotrow"><button type="button" class="spotmove" data-spotup aria-label="Move up">↑</button><input class="dlg-input" maxlength="40" value="${esc(v)}" placeholder="e.g. Chipotle" autocomplete="off"><button type="button" class="spotdel" data-spotdel aria-label="Remove">×</button></div>`;
  const dlgP = formDialog(`<p class="picktitle">Our usual spots</p>
    <div class="spotrows">${(state.spots || []).map(row).join('')}${row('')}</div>
    <button type="button" class="btn ghost spotadd">+ Add a spot</button>
    <div class="row-btns"><button class="btn ghost" value="">Cancel</button><button class="btn" value="save">Save</button></div>`);
  const f = $('#formdlg'), rows = f.querySelector('.spotrows');
  f.querySelector('.spotadd').addEventListener('click', () => { rows.insertAdjacentHTML('beforeend', row('')); rows.lastElementChild.querySelector('input').focus(); });
  rows.addEventListener('click', (e) => {
    const r = e.target.closest('.spotrow'); if (!r) return;
    if (e.target.closest('[data-spotdel]')) { r.remove(); if (!rows.children.length) rows.insertAdjacentHTML('beforeend', row('')); }
    if (e.target.closest('[data-spotup]') && r.previousElementSibling) r.previousElementSibling.before(r);
  });
  const res = await dlgP;
  if (res.value !== 'save') return;
  saveSpots([...rows.querySelectorAll('input')].map((x) => x.value));
  toast('Spots saved');
}
async function pickMeal(day, slot = 'dinner') {
  const m = state.model; if (!m) return;
  const current = slotValue(day, slot), currentCustom = customText(current);
  let dlg = $('#picker');
  if (!dlg) { dlg = document.createElement('dialog'); dlg.id = 'picker'; document.body.appendChild(dlg);
    dlg.addEventListener('click', (e) => { if (e.target !== dlg) return; const r = dlg.getBoundingClientRect(); // a tap outside = Cancel
      if (e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom) { dlg.returnValue = ''; dlg.close(); } }); }
  // Dinner: a few suggestions first. Breakfast / dessert: every breakfast / dessert first. Otherwise those kinds go last.
  const want = slot === 'breakfast' ? 'Breakfast' : /^dessert/.test(slot) ? 'Dessert' : null;
  const top = slot === 'dinner' ? suggestions(day) : want ? allMeals().filter((x) => x.kind === want) : [];
  const topLabel = slot === 'dinner' ? 'Suggested' : want === 'Breakfast' ? 'Breakfasts' : 'Desserts';
  const sgIds = new Set(top.map((x) => x.rid)), many = m.meals.length + (m.past || []).length > 8;
  const odd = (x) => x.kind === 'Dessert' || x.kind === 'Breakfast';
  const pastSorted = [...(m.past || [])].sort((a, b) => odd(a) - odd(b));
  dlg.innerHTML = `<form method="dialog"><p class="picktitle" tabindex="-1" autofocus>${esc(fmtDay(keyToDate(day), { weekday: 'long', month: 'long', day: 'numeric' }))}${slot === 'dinner' ? '' : ` · ${slotName(slot)}`}</p>
    ${(state.planDone[day] || {})[slot] ? '<button class="btn ghost pk-notdone" value="__notdone">↺ Mark not done</button>' : ''}
    ${many ? '<input type="search" class="dlg-input pksearch" placeholder="Search meals" autocomplete="off" enterkeyhint="search">' : ''}
    <div class="pk-body">${(() => { const sg = top; return sg.length ? `<p class="section-label pastlabel" style="margin-top:0">${topLabel}</p><div class="picklist suggest">${sg.map((x) => `<button class="pickopt${x.rid === planKey(current) ? ' sel' : ''}" value="${esc(x.rid)}">${pkThumb(x)}${x.archived && !want ? kindBadge(x) : ''}<strong>${esc(dinnerName(x))}</strong><span class="small">${esc(lastMadeText(x))}${ratingInfo(x.name).done ? ` · ${starsText(ratingInfo(x.name).avg, ratingInfo(x.name).mine)}` : ''}</span></button>`).join('')}</div><p class="section-label pastlabel">All meals</p>` : ''; })()}
    <div class="picklist">${[...m.meals].filter((x) => !sgIds.has(x.rid)).sort((a, b) => !!plannedElsewhere(a.rid, day) - !!plannedElsewhere(b.rid, day) || ratingInfo(a.name).done - ratingInfo(b.name).done).map((x) => {
      const other = plannedElsewhere(x.rid, day);
      return `<button class="pickopt${x.rid === planKey(current) ? ' sel' : ''}" value="${esc(x.rid)}"${other ? ' disabled' : ''}>${pkThumb(x)}<strong>${esc(dinnerName(x))}</strong>${x.sides.length && !isFeast(x) ? `<span class="small">with ${x.sides.map((s) => esc(s.name)).join(' &amp; ')}</span>` : ''}${ratingInfo(x.name).done ? `<span class="small avg">${starsText(ratingInfo(x.name).avg, ratingInfo(x.name).mine)}</span>` : ''}${other ? `<span class="small taken">Already planned for ${esc(fmtDay(keyToDate(other)))}</span>` : ''}</button>`;
    }).join('')}${pastSorted.filter((x) => !sgIds.has(x.rid)).length ? `<p class="section-label pastlabel">Recipe Book</p>${pastSorted.filter((x) => !sgIds.has(x.rid)).sort((a, b) => !!plannedElsewhere(a.rid, day) - !!plannedElsewhere(b.rid, day)).map((x) => {
      const other = plannedElsewhere(x.rid, day);
      return `<button class="pickopt past${x.rid === planKey(current) ? ' sel' : ''}" value="${esc(x.rid)}"${other ? ' disabled' : ''}>${pkThumb(x)}${kindBadge(x)}<strong>${esc(dinnerName(x))}</strong>${x.sides.length && !isFeast(x) ? `<span class="small">with ${x.sides.map((s) => esc(s.name)).join(' &amp; ')}</span>` : ''}${ratingInfo(x.name).done ? `<span class="small avg">${starsText(ratingInfo(x.name).avg, ratingInfo(x.name).mine)}</span>` : ''}${other ? `<span class="small taken">Already planned for ${esc(fmtDay(keyToDate(other)))}</span>` : ''}</button>`;
    }).join('')}` : ''}</div></div>
    ${slot === 'dinner' || slot === 'lunch' ? `<button class="btn ghost takeoutbtn" value="__takeout">${ICONS.bag} Takeout<span class="small">${(state.spots || []).length ? esc(state.spots.slice(0, 3).join(' · ')) + (state.spots.length > 3 ? ' …' : '') : 'Pick one of your usual spots'}</span></button>` : ''}
    <div class="custom">
      <label class="small" for="customtext">Or type your own</label>
      <div class="customrow"><input type="text" id="customtext" maxlength="80" placeholder="e.g. Chipotle + Leftovers" value="${esc(currentCustom)}" autocomplete="off"><button class="btn" value="__custom" id="customsave">Save</button></div>
    </div>
    <div class="row-btns">${current ? '<button class="btn outline-danger" value="__none" style="width:auto">Remove</button>' : ''}<button class="btn ghost" value="">Cancel</button></div></form>`;
  dlg.returnValue = '';
  // Already a recipe here: a way to open it (a link under the date, and › on its line in the list)
  const curMeal = current && !currentCustom ? mealByName(current) : null;
  if (curMeal) {
    const go = `#/meal/${curMeal.id}`, close = () => dlg.close('');
    const row = document.createElement('a'); row.className = 'pk-openrow'; row.href = go; row.innerHTML = `<span>Open <b>${esc(dinnerName(curMeal))}</b></span><span aria-hidden="true">›</span>`;
    dlg.querySelector('.picktitle').after(row); row.addEventListener('click', close);
    dlg.querySelectorAll('.pickopt.sel').forEach((b) => { const wrap = document.createElement('div'); wrap.className = 'pk-selrow'; b.replaceWith(wrap); wrap.appendChild(b);
      const a = document.createElement('a'); a.className = 'pk-open'; a.href = go; a.setAttribute('aria-label', 'Open recipe'); a.textContent = '›'; a.addEventListener('click', close); wrap.appendChild(a); });
  }
  const input = $('#customtext', dlg), srch = $('.pksearch', dlg);
  if (srch) { // filter the list as you type; Enter mustn't pick the first meal
    srch.addEventListener('keydown', (ev) => { if (ev.key === 'Enter') ev.preventDefault(); });
    srch.addEventListener('input', () => { const q = srch.value.trim().toLowerCase(); dlg.querySelectorAll('.picklist .pickopt').forEach((b) => { b.hidden = !!q && !b.textContent.toLowerCase().includes(q); }); dlg.querySelectorAll('.pastlabel').forEach((l) => { l.hidden = !!q; }); });
  }
  input.addEventListener('keydown', (ev) => { if (ev.key === 'Enter') { ev.preventDefault(); $('#customsave', dlg).click(); } });
  const choice = await new Promise((resolve) => { dlg.addEventListener('close', () => resolve(dlg.returnValue), { once: true }); dlg.showModal(); });
  if (choice === '__custom') {
    const text = input.value.replace(/\s+/g, ' ').trim().slice(0, 80);
    if (text && text !== currentCustom) setPlan(day, { text }, slot);
    return;
  }
  if (choice === '__takeout') { takeoutMenu(day, slot); return; }
  if (choice === '__notdone') { if ((state.planDone[day] || {})[slot]) markDone(day, slot); return; }
  if (choice === '__none') setPlan(day, null, slot);
  else if (choice && choice !== planKey(current) && !plannedElsewhere(choice, day)) setPlan(day, choice, slot);
}

function renderShopping() {
  setTitle('Shopping list', false); setTab('shopping');
  const m = state.model;
  if (!m) { view().innerHTML = '<p class="loading">Loading…</p>'; return; }
  let h = banners();
  if (!state.guest) h += `<details class="card notes" id="notescard"${Object.keys(state.notes).length ? '' : ' hidden'}${notesOpen ? ' open' : ''}><summary id="notesummary">${notesSummaryHtml()}</summary>
    <ul id="notelist" class="list notelist">${notesListHtml()}</ul></details>`;
  h += `<div class="listhead">${progressHtml(SHOP(), m.shopKeys)}</div>
    <div class="shoptools"><label class="switch hidetoggle"><input type="checkbox" id="hideticked"${ls.get('hide-ticked', false) ? ' checked' : ''}><span>Hide ticked</span></label><button class="btn ghost addinline" id="addinline">＋ Add item</button></div>
    <p class="donemsg" id="donemsg" hidden></p>`;
  if (autoShop()) {
    h += mealChipsHtml();
    h += renderAutoShopping(m);
    h += `<div class="shopfoot"><p class="small staplehint">Tip: press and hold an item to change the amount or mark it as usually have; press and hold a section name (like PRODUCE) to move it into your store's order</p>
      <div class="shopbtns"><button class="btn outline-danger" data-clearauto="1">Clear all ticks</button><button class="btn" id="markall">Mark all bought</button></div></div>`;
    view().innerHTML = h;
    fitShopPage();
    refreshTicks();
    return;
  }
  // "Other" goes first. Its own card holds items added in the app as Other, unless the spreadsheet also has an Other section.
  const other = m.shopping.some((sec) => sec.name === 'Other') ? '' : extrasListHtml('Other');
  if (other) h += `<section class="card"><p class="section-label">Other</p><ul class="list">${other}</ul></section>`;
  const shopRow = (x) => itemHtml(SHOP(), x.key,
    `<span class="body"><strong>${esc(x.item)}</strong>${x.amount ? ` · ${esc(x.amount)}` : ''}${x.usedIn ? `<span class="sub">For: ${esc(x.usedIn)}</span>` : ''}</span>`, '', '', x.item);
  for (const sec of m.shopping) {
    const rows = sec.items.filter((x) => !isStaple(x.item)).map(shopRow).join('') + extrasListHtml(sec.name);
    if (rows) h += `<section class="card"><p class="section-label">${esc(sec.name)}</p><ul class="list">${rows}</ul></section>`;
  }
  const staples = m.shopping.flatMap((sec) => sec.items).filter((x) => isStaple(x.item));
  const stapleExtras = extrasListHtml(null, true);
  if (staples.length || stapleExtras) h += `<details class="card staples"${staplesOpen ? ' open' : ''}><summary class="section-label">Usually have (${staples.length + (stapleExtras.match(/data-key=/g) || []).length})</summary>
    <p class="small">Things you usually have at home. They don't count toward the list. Tick one if you're buying it this time.</p><ul class="list">${staples.map(shopRow).join('')}${stapleExtras}</ul></details>`;
  h += '<p class="small staplehint">Tip: press and hold items you usually have at home</p>';
  if (!m.shopping.length && !other) h += '<p class="empty">The shopping list is empty. Tap + to add an item.</p>';
  if (m.shopping.length || other) h += `<button class="btn outline-danger" data-clear="${SHOP()}" data-label="the shopping list">Clear shopping ticks</button>`;
  view().innerHTML = h;
  refreshTicks();
}

function renderSettings() {
  setTitle('Settings', false); setTab('settings');
  const info = state.recipeInfo || {};
  let h = banners();
  // one small card for the two everyday settings, so the whole page fits on a phone screen
  h += `<section class="card settop"><label class="switch"><span>Keep screen on while cooking</span><input type="checkbox" id="wake" ${ls.get('wake', true) ? 'checked' : ''}></label>
    <div class="updrow"><button class="btn ghost" type="button" id="update">Check for updates</button><span class="ver">${esc(window.APP_VERSION || 'dev')}</span></div>
    ${info.error ? `<p class="err">${esc(info.error)}</p>` : ''}</section>`;
  // What's new: the version history, folded (newest first)
  const wn = ([v, items]) => `<div class="wn"><p class="wn-v">v-${esc(v)}</p><ul>${items.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></div>`;
  if (!state.guest) h += `<details class="card whatsnew"><summary class="section-label">What’s new</summary>${WHATS_NEW.slice(0, 5).map(wn).join('')}${WHATS_NEW.length > 5 ? `<details class="wn-older"><summary>Older</summary>${WHATS_NEW.slice(5).map(wn).join('')}</details>` : ''}</details>`;
  const cur = ls.get('color-theme', 'teal');
  const curT = THEMES.find((x) => x[0] === cur) || THEMES[0]; // folded: the summary shows the color in use
  h += `<details class="card colorfold"><summary class="section-label">Color<span class="acct-who"><i class="colordot" style="background:${curT[2]}"></i>${esc(curT[1])}</span></summary><div class="swatches">${THEMES.map(([id, name, sw]) => `<button class="swatch${id === cur ? ' on' : ''}" data-colortheme="${id}" aria-pressed="${id === cur}"><i style="background:${sw}"></i>${name}</button>`).join('')}</div></details>`;
  // Account: rarely needed, so folded; the summary shows who you are
  h += `<details class="card account"><summary class="section-label">Account<span class="acct-who">${esc(state.myName || (state.user && state.user.email) || '')}</span></summary>
    ${!state.firebase ? '<p>Not set up: everything stays on this phone.</p>' : state.user ? `<div class="signedin"><span>${esc(state.user.email)}</span><button class="btn ghost" id="signout">Sign out</button></div>` : ''}
    <form id="nameform"><label class="field">Your name <span class="small">(on your notes, items and ideas; saves by itself)</span>
    <input type="text" id="myname" class="dlg-input" maxlength="40" placeholder="${esc((state.user && state.user.email) || 'Your name')}" value="${esc(state.myName)}" autocomplete="off" enterkeyhint="done"></label></form></details>`;
  if (state.firebase && state.user && !state.guest) {
    const row = (what, n) => { const x = syncInfo[what]; return `<li>${esc(what)}: ${x ? (x.ok ? `${n} ${x.server ? '✓' : '(from this phone, not yet confirmed)'}` : `<span class="err">error: ${esc(x.error)}</span>`) : 'not loaded yet'}</li>`; };
    h += `<details class="card synccheck"><summary class="section-label">Diagnostics</summary><ul class="small">
      ${row('notes', Object.keys(state.notes).length + ' notes')}${row('added items', Object.keys(state.extras).length + ' items')}
      ${row('calendar', Object.keys(state.plan).length + ' days')}${row('ratings', Object.keys(state.ratings).length + ' rated')}
      ${row('names', Object.keys(state.names).length + ' names')}${row('cooking', Object.keys(state.session.timers || {}).length + ' timers')}${row('staples', Object.keys(state.staples).length + ' staples')}${row('bought', Object.keys(state.bought).length + ' meals')}${row('ideas', Object.keys(state.ideas).length + ' ideas')}${row('times made', Object.keys(state.madeAdjust).length + ' changed')}${row('next-time notes', Object.keys(state.nextTime).length + ' notes')}<li>shopping list: ${autoShop() ? 'automatic, from the recipes' : 'from the Shopping tab (not every dish has shopping details yet)'}</li></ul>
      <p class="small">If this phone is missing things the other phone shows, reload everything from Firebase. Close any other copy of the app (e.g. a Chrome tab on the same address) first.</p>
      <button class="btn ghost" type="button" id="resetcache">Reload all data from Firebase</button></details>`;
  }
  view().innerHTML = h;
}

function renderLogin(err = '') {
  setTitle(APP_NAME, false);
  $('#tabs').hidden = true;
  view().innerHTML = `<section class="card login"><h2>Sign in</h2>
    <form id="loginform">
      <label class="field">Email<input type="email" id="email" autocomplete="username" required value="${esc(ls.get('last-email', ''))}"></label>
      <label class="field">Password<input type="password" id="password" autocomplete="current-password" required></label>
      ${err ? `<p class="err">${esc(err)}</p>` : ''}
      <button class="btn block" type="submit">Sign in</button>
    </form>
    <p style="text-align:center"><a href="#" id="forgot">Forgot password?</a></p></section>`;
}

// ---------------------------------------------------------------- tick rendering
function refreshTicks() {
  refreshSince(); renderTimers(); setTimeout(tlAlerts, 0);
  { const hub = document.querySelector('.feasthub'); if (hub && !splitInner) { const m = mealById(hub.dataset.meal); if (m && hubSignature(m) !== hub.dataset.sig) setTimeout(() => (hub.closest('.fsplit') ? route() : renderFeastHub(m)), 0); } } // count-ups in the timer bar follow the ticks
  document.querySelectorAll('[data-untickall]').forEach((b) => { const t = state.ticks[b.dataset.untickall] || {}, ks = b.dataset.keys.split(',').filter(Boolean); b.hidden = !ks.length || !ks.every((k) => t[k]); });
  document.querySelectorAll('.item[data-key]').forEach((el) => {
    const on = !!(state.ticks[el.dataset.scope] || {})[el.dataset.key];
    el.classList.toggle('done', on); el.setAttribute('aria-checked', on);
  });
  setTimeout(autoFold, 0);
  if (cook) markWheel(cook.step);
  document.querySelectorAll('.item.preptask').forEach((el) => { // a prep task is done when all its steps are
    const t = state.ticks[el.dataset.scope] || {};
    const on = el.dataset.prepkeys.split(',').every((k) => t[k]);
    el.classList.toggle('done', on); el.setAttribute('aria-checked', on);
  });
  // shopping list only: ticked items move to the bottom of their section, unticked ones keep their order
  document.querySelectorAll('ul.list').forEach((ul) => {
    const items = [...ul.children].filter((li) => li.dataset.key);
    if (!items.length || !isShopScope(items[0].dataset.scope)) return;
    items.forEach((li, i) => { if (li.dataset.i == null) li.dataset.i = i; });
    const want = [...items].sort((a, b) => a.classList.contains('done') - b.classList.contains('done') || a.dataset.i - b.dataset.i);
    if (want.some((li, i) => li !== items[i])) want.forEach((li) => ul.appendChild(li));
  });
  document.querySelectorAll('[data-stepkeys]').forEach((el) => { // per-list step counts under "Steps"
    const t = state.ticks[el.dataset.stepscope] || {}, keys = el.dataset.stepkeys.split(',').filter(Boolean), done = keys.filter((k) => t[k]).length;
    el.querySelector('.sp-n').textContent = `${done}/${keys.length}`; el.querySelector('b').style.width = keys.length ? (100 * done / keys.length) + '%' : 0;
    el.classList.toggle('complete', keys.length > 0 && done === keys.length);
  });
  document.querySelectorAll('[data-progress]').forEach((el) => {
    const scope = el.dataset.progress, m = state.model; if (!m) return;
    let keys = isShopScope(scope) ? shopCountKeys() : (mealById(scope) || {}).keys || [];
    let done = countDone(scope, keys), total = keys.length;
    if (isShopScope(scope) && autoShop()) [done, total] = autoCounts();
    el.querySelector('b').style.width = total ? (100 * done / total) + '%' : 0;
    el.querySelector('.pct').textContent = isShopScope(scope) ? (total - done ? `${total - done} to buy` : 'All bought') : `${done} of ${total} steps`;
    if (isShopScope(scope)) showDoneMessage(total > 0 && done === total);
  });
  // shopping list: optionally hide ticked items (this phone only), and any card left with nothing showing
  const hide = !!$('#hideticked') && ls.get('hide-ticked', false);
  document.body.classList.toggle('hide-ticked', hide);
  if ($('#hideticked')) document.querySelectorAll('main section.card').forEach((card) => {
    const items = card.querySelectorAll('.item[data-key], .item.gline');
    card.classList.toggle('all-ticked', items.length > 0 && [...items].every((x) => x.classList.contains('done')));
  });
}

// Shown under the shopping counter when every item (not notes) is ticked. A new one is picked each time.
// shopping items that count toward the list (staples don't)
function shopCountKeys() {
  const m = state.model; if (!m) return [];
  return [...m.shopping.flatMap((sec) => sec.items).filter((x) => !isStaple(x.item)).map((x) => x.key),
    ...Object.entries(state.extras).filter(([, x]) => !isStaple(x.name)).map(([id]) => extraKey(id))];
}
const DONE_MESSAGES = [
  "It's in the bag 🛍️", 'Groceries: handled 🥕', "Shopping done. Dinner's on its way 🍽️", 'Nailed it! 🎉', 'Every last thing. Nice work 🙌',
  "That's a wrap 🛒", 'Fridge, prepare yourself 😄', 'List conquered 💪', 'All set. Time to cook 🧑‍🍳', 'Look at you go ✨',
  'Cart: full. Mission: complete 🚀', 'Pantry restocked like a pro 🏆', 'Shopping champion of the week 🥇', 'The fridge thanks you 🧊',
  'Done and dusted 🧹', 'Groceries secured. Snacks earned 🍪', 'Flawless grocery run 👌', 'Smooth shopping, smooth sailing ⛵',
  'Everything ticked. High five ✋', 'Bags packed, dinner sorted 🥡',
];
// keep the same message while you're on the screen (ticks redraw the list); pick a new one on each visit
let doneMsg = '';
function showDoneMessage(complete) {
  const el = $('#donemsg'); if (!el) return;
  if (!complete) { doneMsg = ''; el.hidden = true; el.textContent = ''; return; }
  if (!doneMsg) doneMsg = DONE_MESSAGES[Math.floor(Math.random() * DONE_MESSAGES.length)];
  if (el.textContent !== doneMsg) el.textContent = doneMsg;
  el.hidden = false;
}

// ---------------------------------------------------------------- events
document.addEventListener('click', async (e) => {
  const jump = e.target.closest('[data-jump]');
  if (jump) {
    e.preventDefault();
    const how = jump.dataset.instant ? 'auto' : 'smooth'; // opening another recipe at a step: straight there
    if (jump.classList.contains('jump-all') && !document.getElementById(jump.dataset.jump)) { // in By dish view: switch to Combined, then go there
      ls.set('combined-view', true); const y = scrollY; route(); scrollTo(0, y);
      const again = document.querySelector('.jump-all'); if (again) setTimeout(() => again.click(), 30);
      return;
    }
    { // a step that isn't on this page (a feast's timeline or day page): open that dish and go to the step
      const m = jump.dataset.jump.match(/^(.+)-d(\d+)-s(\d+)$/), fm = m && mealById(m[1]);
      if (m && fm && !document.getElementById(jump.dataset.jump) && fm.dishes[+m[2]]) {
        const go = jump.dataset.jump;
        addEventListener('hashchange', () => setTimeout(() => { const a = document.createElement('a'); a.dataset.jump = go; a.dataset.instant = '1'; a.hidden = true; document.body.appendChild(a); a.click(); a.remove(); }, 80), { once: true });
        location.hash = `#/meal/${fm.id}/${m[2]}`; return;
      }
    }
    const target = document.getElementById(jump.dataset.jump) || document.getElementById(jump.dataset.jump.replace(/-s\d+$/, ''));
    if (target) {
      for (let f = target.closest('details'); f; f = f.parentElement && f.parentElement.closest('details')) f.open = true; // open any folded card it's in
      { const dc = target.closest('.card.dish.folded'); if (dc) setDishFold(dc, false); }
      // a dish column that scrolls on its own (wide screens): scroll inside it; otherwise scroll the page
      // All, and the first dish in By dish view: bring the By dish / Combined switch into view too
      const seg = document.querySelector('.viewseg');
      const toSeg = seg && (jump.classList.contains('jump-all') || (!ls.get('combined-view', true) && jump === jump.parentElement.querySelector('[class*="chip-"]')));
      const col = target.closest('.dishes .card.dish');
      if (toSeg) {
        scrollTo({ top: seg.getBoundingClientRect().top + scrollY - 118, behavior: how });
        if (col) col.scrollTo({ top: 0, behavior: how });
      } else if (col && col.scrollHeight > col.clientHeight + 2) {
        col.scrollTo({ top: col.scrollTop + target.getBoundingClientRect().top - col.getBoundingClientRect().top - col.clientHeight / 3, behavior: how });
        const ct = col.getBoundingClientRect().top; if (ct < 56 || ct > innerHeight / 2) scrollTo({ top: ct + scrollY - 130, behavior: how });
      } else if (target.closest('.fleft, .fright')) {
        const pane = target.closest('.fleft, .fright');
        pane.scrollTo({ top: pane.scrollTop + target.getBoundingClientRect().top - pane.getBoundingClientRect().top - 70, behavior: how });
      } else {
        scrollTo({ top: target.getBoundingClientRect().top + scrollY - 130, behavior: how });
      }
      if (target.classList.contains('item')) { target.classList.remove('flash'); void target.offsetWidth; target.classList.add('flash'); }
    }
    return;
  }
  const dh = e.target.closest('.card.dish > .dish-head.foldable');
  if (dh && !e.target.closest('button, a')) { const card = dh.parentElement; animateFold(card, !card.classList.contains('folded'), (c) => setDishFold(card, c)); return; }
  const fsum = e.target.closest('details[data-autofold] > summary'); // the folding cards slide open and shut
  if (fsum && !e.target.closest('button, a')) { e.preventDefault(); const d = fsum.parentElement; animateFold(d, d.open, (c) => { d.open = !c; }); return; }
  const wk = e.target.closest('[data-week]');
  if (wk) { state.calWeek = wk.dataset.week === '0' ? 0 : state.calWeek + Number(wk.dataset.week); route(); return; }
  const star = e.target.closest('[data-rate]');
  if (star) {
    const meal = mealById(star.dataset.meal);
    if (meal) { const n = Number(star.dataset.rate); setRating(meal, ratingInfo(meal.name).mine === n ? null : n); }
    return;
  }
  if (e.target.closest('#addbtn, #addinline')) { addMenu(); return; }
  const sfl = e.target.closest('[data-storefilter]');
  if (sfl) { ls.set('shop-store-filter', sfl.dataset.storefilter); route(); return; }
  const vok = e.target.closest('[data-varietyok]');
  if (vok) { const d = ls.get('variety-dismissed', {}), now = Date.now(); for (const k of Object.keys(d)) if (d[k] < now) delete d[k]; d[vok.dataset.varietyok] = now + 7 * 86400000; ls.set('variety-dismissed', d); route(); toast('Hidden for a week'); return; }
  const scl = e.target.closest('[data-scale]');
  if (scl) { setScale(scl.dataset.rid, +scl.dataset.scale); return; }
  const uta = e.target.closest('[data-untickall]');
  if (uta) { // untick this recipe's steps (and their count-up times), with Undo
    const scope = uta.dataset.untickall, before = { ...(state.ticks[scope] || {}) }, ks = new Set(uta.dataset.keys.split(','));
    const keep = Object.fromEntries(Object.entries(before).filter(([k]) => !ks.has(k.replace(/@(start|end)$/, ''))));
    clearScope(scope, keep); undoToast('All unticked', () => clearScope(scope, before)); return;
  }
  const tdn = e.target.closest('[data-todaydone]');
  if (tdn) { e.preventDefault(); markDone(dayKey(new Date()), tdn.dataset.todaydone); return; }
  const cub = e.target.closest('[data-countup]');
  if (cub) { e.preventDefault(); e.stopPropagation(); countTap(cub.dataset.scope, cub.dataset.countup); return; }
  const tb = e.target.closest('[data-timer]');
  if (tb) { timerTap(tb.dataset.label, +tb.dataset.timer, tb.dataset.meal, tb.dataset.step); return; }
  const cud = e.target.closest('[data-cudone]');
  if (cud) { e.preventDefault(); const [scope, key] = cud.dataset.cudone.split('|'); setTick(scope, key, true); return; }
  const adt = e.target.closest('[data-addtime]');
  if (adt) { e.preventDefault(); const [id, n] = adt.dataset.addtime.split('|'); addTime(id, +n); return; }
  const rang = e.target.closest('.timer.done[data-tid]');
  if (rang) { e.preventDefault(); finishTimer(rang.dataset.tid); return; }
  const stp = e.target.closest('[data-stoptimer]');
  if (stp) { writeSession('timers', stp.dataset.stoptimer, null); return; }
  const oc = e.target.closest('[data-opencook]');
  if (oc) { openCook(oc.dataset.opencook, +(oc.dataset.dish || 0)); return; }
  const cw = e.target.closest('.cw-step:not(.cw-d0)');
  if (cw) { wheelTo(+cw.dataset.cwi, true); return; }
  const ca = e.target.closest('[data-cook]');
  if (ca) { cookAction(ca.dataset.cook); return; }
  if (e.target.id === 'resetcache') { resetLocalData(); return; }
  const qr = e.target.closest('[data-quickrate]');
  if (qr) { const meal = mealById(qr.dataset.meal); if (meal) { const n = +qr.dataset.quickrate; setRating(meal, n); toast(`You gave ${n} star${n > 1 ? 's' : ''}`); } return; }
  const rd = e.target.closest('[data-ratedismiss]');
  if (rd) { const d = ls.get('rate-dismissed', {}); d[rd.dataset.ratedismiss] = 1; ls.set('rate-dismissed', d); route(); return; }
  const tc = e.target.closest('[data-tonightcook]');
  if (tc) { e.preventDefault(); const id = tc.dataset.tonightcook, tm = mealById(id), i = tm && tm.combined && ls.get('combined-view', true) ? -1 : +tc.dataset.dish; addEventListener('hashchange', () => openCook(id, i), { once: true }); location.hash = '#/meal/' + id; return; }
  const pd = e.target.closest('[data-pickday]');
  if (pd) { e.preventDefault(); const meal = mealById(pd.dataset.pickday); if (meal) pickDayFor(meal); return; }
  const mi = e.target.closest('[data-madeit]');
  if (mi) { e.preventDefault(); const meal = mealById(mi.dataset.madeit); if (meal) madeItFor(meal); return; }
  const hk = e.target.closest('[data-hintok]');
  if (hk) { ls.set(hk.dataset.hintok, true); route(); return; }
  const rp = e.target.closest('[data-replacephoto]');
  if (rp) { pickPhoto(rp.dataset.replacephoto); return; }
  const xp = e.target.closest('[data-removephoto]');
  if (xp) { removePhoto(xp.dataset.removephoto); return; }
  const bm = e.target.closest('[data-bookmenu]');
  if (bm) { const meal = mealById(bm.dataset.meal); if (meal) madeMenu(meal, meal.dishes[+bm.dataset.dish]); return; }
  const ap = e.target.closest('[data-addphoto]');
  if (ap) { pickPhoto(ap.dataset.addphoto); return; }
  const ph = e.target.closest('.dishphoto[data-photo]');
  if (ph) { photoMenu(ph.dataset.photo, ph.dataset.name); return; }
  const ct = e.target.closest('[data-colortheme]');
  if (ct) { ls.set('color-theme', ct.dataset.colortheme); applyColor(); route(); return; }
  if (e.target.id === 'copyideas') { copyIdeas(); return; }
  const enx = e.target.closest('[data-editnext]');
  if (enx) { const meal = mealById(enx.dataset.editnext); if (meal) editNextTime(meal); return; }
  if (e.target.id === 'addidea') { addIdea(); return; }
  if (e.target.id === 'unsendall') { // every sent idea back to the Ideas list (anyone's), with Undo
    const n = ideaList(true).filter(([, x]) => !ideaRecipe(x)); if (!n.length) return;
    writeIdeas(Object.fromEntries(n.map(([id, x]) => [id, { ...x, sent: null }])));
    undoToast(`${n.length} idea${n.length === 1 ? '' : 's'} moved back`, () => writeIdeas(Object.fromEntries(n))); return; }
  if (e.target.id === 'clearsent') { const n = ideaList(true).filter(([, x]) => !ideaRecipe(x)); if (n.length) { writeIdeas(Object.fromEntries(n.map(([id]) => [id, null]))); undoToast(`${n.length} sent idea${n.length === 1 ? '' : 's'} cleared`, () => writeIdeas(Object.fromEntries(n))); } return; }
  const ei = e.target.closest('[data-editidea]');
  if (ei) { editIdea(ei.dataset.editidea); return; }
  const di = e.target.closest('[data-delidea]');
  if (di) { const id = di.dataset.delidea, x = state.ideas[id]; if (x) { writeIdeas({ [id]: null }); undoToast('Idea deleted', () => writeIdeas({ [id]: x })); } return; }
  const en = e.target.closest('[data-editnote]');
  if (en) { editNote(en.dataset.editnote); return; }
  const ex = e.target.closest('[data-editextra]');
  if (ex) { editItem(ex.dataset.editextra); return; }
  const dx = e.target.closest('[data-delextra]');
  if (dx) { const id = dx.dataset.delextra, x = state.extras[id]; if (x) { writeExtras({ [id]: null }); undoToast(`${x.name} removed`, () => writeExtras({ [id]: x })); } return; }
  const dn = e.target.closest('[data-delnote]');
  if (dn) { const id = dn.dataset.delnote, x = state.notes[id]; if (x) { writeNotes({ [id]: null }); undoToast('Note deleted', () => writeNotes({ [id]: x })); } return; }
  const bsrt = e.target.closest('[data-booksort]');
  if (bsrt) { ls.set('book-sort', bsrt.dataset.booksort); route(); return; }
  const sv = e.target.closest('[data-stepview]');
  if (sv) { e.preventDefault(); ls.set('combined-view', sv.dataset.stepview === 'combined'); route(); return; }
  const pf = e.target.closest('[data-pastfilter]');
  if (pf) { ls.set('past-filter', pf.dataset.pastfilter); route(); return; }
  const rm = e.target.closest('[data-ratemeal]');
  if (rm) { const meal = mealById(rm.dataset.ratemeal); if (meal) rateDialog(meal); return; }
  const rb = e.target.closest('[data-rateday]');
  if (rb) { const meal = mealByName(state.plan[rb.dataset.rateday]); if (meal) rateDialog(meal); return; }
  const sp = e.target.closest('[data-slotpick]');
  if (sp) { if (!suppressClick) { const [d, sl] = sp.dataset.slotpick.split('|'); pickMeal(d, sl); } return; }
  const as = e.target.closest('[data-addslot]');
  if (as) { pickSlot(as.dataset.addslot); return; }
  const pick = e.target.closest('.pick[data-day]');
  if (pick) { if (!suppressClick) pickMeal(pick.dataset.day); return; }
  if (e.target.closest('.delnote')) return;
  const pg = e.target.closest('[data-prepgo]');
  if (pg) { // jump to the step; ask which dish when the task is used by more than one
    const opts = pg.dataset.prepgo.split(';').map((x) => x.split('|'));
    let go = opts[0][0];
    if (opts.length > 1) {
      const r = await formDialog(`<p class="picktitle">Go to which dish?</p><div class="picklist">${opts.map(([id, name]) => `<button class="pickopt" value="${esc(id)}"><strong>${esc(name)}</strong></button>`).join('')}</div><div class="row-btns"><button class="btn ghost" value="">Cancel</button></div>`);
      if (!r.value) return; go = r.value;
    }
    const a = document.createElement('a'); a.dataset.jump = go; a.hidden = true; document.body.appendChild(a); a.click(); a.remove();
    return;
  }
  if (e.target.closest('[data-guestupdate]')) { checkForUpdates(); return; }
  const cmk = e.target.closest('[data-colmark]');
  if (cmk) { // the 👍 / ✕ on a card: tap again to undo
    const [sl, i, m] = cmk.dataset.colmark.split('|'), c = ((state.model && state.model.collections) || []).find((x) => x.slug === sl), it = c && c.items[+i]; if (!it) return;
    const key = colPhotoKey(c, it), before = colMark(key), next = before === m ? null : m; setColMark(key, next);
    if (next) undoToast(`${it.name}: ${next === 'yes' ? 'sounds good' : 'no thanks'}`, () => setColMark(key, before)); return;
  }
  const cit = e.target.closest('[data-colitem]');
  if (cit) { const [a, b] = cit.dataset.colitem.split('|'); collectionItem(a, b); return; }
  const tls = e.target.closest('[data-tlshift]');
  if (tls && !state.guest) { const meal = mealById(tls.dataset.meal); if (meal) { const v = +tls.dataset.tlshift; setFeastShift(meal.id, v ? feastShift(meal) + v : 0); } return; }
  const tlv = e.target.closest('[data-tlview]');
  if (tlv) { const meal = mealById(tlv.dataset.tlview); if (meal) openTimeline(meal); return; }
  const eqt = e.target.closest('[data-eqtip]');
  if (eqt) { toast(eqt.dataset.eqtip, 5000); return; }
  const pt = e.target.closest('.item.preptask');
  if (pt) { const on = !pt.classList.contains('done'); pt.dataset.prepkeys.split(',').forEach((k) => setTick(pt.dataset.scope, k, on)); return; }
  const gl = e.target.closest('.item.gline');
  const dch = e.target.closest('[data-dchave]');
  if (dch && dch.dataset.extra) { const k = dch.dataset.dchave; setTick(SHOP(), k, true); route(); undoToast(`Have it: ${dch.closest('.dcrow').querySelector('strong').textContent}`, () => { setTick(SHOP(), k, false); route(); }); return; }
  if (dch) { const k = dch.dataset.dchave; toggleLine(k); undoToast(`Have it: ${dch.closest('.dcrow').querySelector('strong').textContent}`, () => toggleLine(k)); return; }
  const dcn = e.target.closest('[data-dcneed]');
  if (dcn) { const k = dcn.dataset.dcneed; setDc(k, true); undoToast(`Buy it: ${dcn.closest('.dcrow').querySelector('strong').textContent} is on the list`, () => setDc(k, false)); return; }
  const nb = e.target.closest('[data-need]');
  if (nb) { e.stopPropagation(); setNeed(nb.dataset.need, true); toast(`${nb.closest('[data-name]').dataset.name} added to the list`); return; }
  if (gl) {
    if (!gl.classList.contains('done') && (state.need || {})[gl.dataset.line]) setNeed(gl.dataset.line, false); // bought: back to "Usually have"
    if (!gl.classList.contains('done') && (state.dc || {})[gl.dataset.line]) setDc(gl.dataset.line, false); // bought: ask again next time
    const hides = !gl.classList.contains('done') && !!$('#hideticked') && ls.get('hide-ticked', false); // it's about to disappear
    toggleLine(gl.dataset.line);
    if (hides) undoToast(`${gl.dataset.name || 'Item'} ticked`, () => toggleLine(gl.dataset.line));
    return;
  }
  if (e.target.id === 'markall') { markAllBought(); return; }
  const msh = e.target.closest('[data-mealshopped]');
  if (msh) { toggleMealShopped(msh.dataset.mealshopped); return; }
  const ca2 = e.target.closest('[data-clearauto]');
  if (ca2) { // clear straight away, with Undo
    const beforeB = JSON.parse(JSON.stringify(state.bought)), beforeT = { ...(state.ticks[SHOP()] || {}) };
    const saveBought = () => saveBoughtRids([...Object.keys(beforeB), ...Object.keys(state.bought)]);
    state.bought = {}; saveBought(); if (!state.guest) clearScope(SHOP()); route();
    undoToast('All ticks cleared', () => { state.bought = beforeB; saveBought(); if (!state.guest) clearScope(SHOP(), beforeT); route(); });
    return;
  }
  const item = e.target.closest('.item[data-key]');
  if (item) {
    const on = !item.classList.contains('done');
    if (on && (state.dc || {})[item.dataset.key]) setDc(item.dataset.key, false); // an added item answered "Buy it" and now bought: ask again next time
    setTick(item.dataset.scope, item.dataset.key, on);
    // Undo only where a ticked item disappears: the shopping list with "Hide ticked" on
    if (on && isShopScope(item.dataset.scope) && !!$('#hideticked') && ls.get('hide-ticked', false)) undoToast(`${item.dataset.name || 'Item'} ticked`, () => setTick(item.dataset.scope, item.dataset.key, false));
    return;
  }
  const clr = e.target.closest('[data-clear]');
  if (clr) {
    if (await confirmDialog(`Clear all ticks for ${clr.dataset.label}? This clears them on both phones.`)) { clearScope(clr.dataset.clear); toast('Ticks cleared'); }
    return;
  }
  if (e.target.closest('#back')) { if (navCount > 1) history.back(); else location.hash = '#/'; return; }
  if (e.target.id === 'signout') { stopFirestore(); await signOut(state.firebase.auth); return; }
  if (e.target.id === 'update') { checkForUpdates(); return; }
  if (e.target.id === 'forgot') {
    e.preventDefault();
    const email = $('#email').value.trim();
    if (!email) { toast('Type your email first'); return; }
    try { await sendPasswordResetEmail(state.firebase.auth, email); toast('Reset email sent'); } catch (err) { toast('Could not send: ' + (err.code || err.message)); }
  }
});
document.addEventListener('keydown', (e) => {
  if ((e.key === ' ' || e.key === 'Enter') && e.target.matches('.item[data-key], .item.gline')) { e.preventDefault(); e.target.click(); }
});
document.addEventListener('toggle', (e) => { if (e.target.matches && e.target.matches('details.ideasent')) ideasSentOpen = e.target.open; }, true);
function saveName() { // the Your name box saves itself when you leave it
  const name = $('#myname').value.replace(/\s+/g, ' ').trim().slice(0, 40);
  if (name === state.myName) return;
  state.myName = name;
    if (state.user) { if (name) state.names[myEmail()] = name; else delete state.names[myEmail()]; }
    renderNotes(); renderExtras();
    if (state.firebase && state.user) setDoc(doc(state.firebase.db, 'profiles', state.user.uid), { name, email: state.user.email }, { merge: true }).catch((err) => toast('Could not save: ' + (err.code || err.message)));
    else ls.set('local-name', name);
    toast(name ? `Saved. Your notes and items will show "${name}"` : 'Saved. Your notes and items will show your email');
  const who = $('.account .acct-who'); if (who) who.textContent = name || (state.user && state.user.email) || '';
}
document.addEventListener('change', (e) => { if (e.target.id === 'myname') saveName(); });
document.addEventListener('submit', async (e) => {
  if (e.target.id === 'nameform') {
    e.preventDefault(); $('#myname').blur(); // saving happens on change (below)
    return;
  }
  if (e.target.id === 'loginform') {
    e.preventDefault();
    const email = $('#email').value.trim(), pw = $('#password').value;
    ls.set('last-email', email);
    const btn = e.target.querySelector('button'); btn.disabled = true; btn.textContent = 'Signing in…';
    try { await signInWithEmailAndPassword(state.firebase.auth, email, pw); } catch (err) {
      const msg = { 'auth/invalid-credential': 'Wrong email or password.', 'auth/network-request-failed': 'No connection. Sign-in needs internet the first time.', 'auth/too-many-requests': 'Too many tries. Wait a few minutes.' }[err.code] || (err.code || err.message);
      renderLogin(msg);
    }
  }
});
document.addEventListener('change', (e) => {
  if (e.target.id === 'wake') { ls.set('wake', e.target.checked); updateWakeLock(); }
  if (e.target.id === 'hidesteps') { ls.set('hide-steps', e.target.checked); view().classList.toggle('hidesteps', e.target.checked); }
  if (e.target.id === 'hideticked') { ls.set('hide-ticked', e.target.checked); refreshTicks(); }
});

// keep screen on while a meal is open
let wakeLock = null;
async function updateWakeLock() {
  const myTimer = Object.values(state.session.timers || {}).some((t) => (t.by || '').toLowerCase() === myEmail() && t.ends > Date.now());
  const want = ls.get('wake', true) && (location.hash.startsWith('#/meal/') || myTimer) && document.visibilityState === 'visible';
  try {
    if (want && !wakeLock && 'wakeLock' in navigator) { wakeLock = await navigator.wakeLock.request('screen'); wakeLock.addEventListener('release', () => { wakeLock = null; }); }
    else if (!want && wakeLock) { await wakeLock.release(); wakeLock = null; }
  } catch { wakeLock = null; }
}
document.addEventListener('visibilitychange', () => { updateWakeLock(); if (document.visibilityState === 'visible') loadRecipes(); });

async function checkForUpdates() { // Settings → Check for updates, and pulling down from the top of a page. Short messages: Updating… → Up to Date! (or Already Up to Date)
  toast('Updating…', 20000);
  const before = state.rowsSig;
  await loadRecipes();
  const recipesFailed = !!(state.recipeInfo && state.recipeInfo.error), recipesChanged = state.rowsSig !== before;
  if (location.hash.startsWith('#/settings')) route();
  try {
    const r = await fetch('sw.js', { cache: 'no-store' });
    const v = ((await r.text()).match(/VERSION = '([^']+)'/) || [])[1];
    if (!v) throw new Error('no version found');
    if (v === window.APP_VERSION) {
      toast(recipesFailed ? 'Couldn’t update. Check your connection.' : recipesChanged ? 'Up to Date!' : 'Already Up to Date', 3000);
      return;
    }
    const reg = await navigator.serviceWorker.getRegistration();
    if (reg) {
      await reg.update();
      const sw = reg.installing || reg.waiting;
      if (sw && sw.state !== 'activated') await new Promise((res) => { sw.addEventListener('statechange', () => sw.state === 'activated' && res()); setTimeout(res, 15000); });
    }
    ls.set('just-updated', true); // the reloaded app says "Up to Date!"
    location.reload();
  } catch { toast('Couldn’t update. Check your connection.', 3500); }
}
// Pull down from the very top of a page to update (recipes, and the app itself if there's a new version).
let pull = null;
document.addEventListener('touchstart', (e) => {
  if (e.touches.length !== 1 || scrollY > 0 || cook || document.querySelector('dialog[open]') || (drag && drag.active) || secDrag) { pull = null; return; }
  pull = { x: e.touches[0].clientX, y: e.touches[0].clientY, dy: 0 };
}, { passive: true });
document.addEventListener('touchmove', (e) => {
  if (!pull) return;
  const dx = e.touches[0].clientX - pull.x, dy = e.touches[0].clientY - pull.y;
  if (dy < 0 || Math.abs(dx) > Math.abs(dy) || scrollY > 0) { pull = null; pullShow(0); return; }
  pull.dy = dy; if (dy > 8) e.preventDefault(); pullShow(dy);
}, { passive: false });
document.addEventListener('touchend', () => { if (!pull) return; const go = pull.dy > 90; pull = null; pullShow(0); if (go) checkForUpdates(); });
function pullShow(dy) {
  let el = $('#pullind'); if (!el) { el = document.createElement('div'); el.id = 'pullind'; document.body.appendChild(el); }
  el.style.height = Math.min(110, dy * 0.6) + 'px'; el.style.opacity = dy > 8 ? 1 : 0;
  el.textContent = dy > 90 ? '↻ Let go to update' : '↓ Pull to update';
}

// ---------------------------------------------------------------- shopping: drag sections into store order
// Press and hold a section name (MEAT, PRODUCE ...), then drag it up or down. Saved for both phones.
let secDrag = null;
document.addEventListener('pointerdown', (e) => {
  const lab = e.target.closest('.shopsec > .secdrag'); if (!lab || state.guest || (e.pointerType === 'mouse' && e.button !== 0)) return;
  secDrag = { card: lab.parentElement, x0: e.clientX, y0: e.clientY, y: e.clientY, active: false };
  secDrag.timer = setTimeout(() => { if (!secDrag) return; secDrag.active = true; secDrag.card.classList.add('secmoving'); document.body.classList.add('is-dragging'); if (navigator.vibrate) navigator.vibrate(25); }, 350);
});
document.addEventListener('pointermove', (e) => {
  if (!secDrag) return;
  if (!secDrag.active) { if (Math.hypot(e.clientX - secDrag.x0, e.clientY - secDrag.y0) > 10) { clearTimeout(secDrag.timer); secDrag = null; } return; }
  secDrag.y = e.clientY; const c = secDrag.card, prev = c.previousElementSibling, next = c.nextElementSibling;
  if (prev && prev.classList.contains('shopsec')) { const r = prev.getBoundingClientRect(); if (e.clientY < r.top + Math.min(r.height / 2, 60)) prev.before(c); }
  if (next && next.classList.contains('shopsec')) { const r = next.getBoundingClientRect(); if (e.clientY > r.top + Math.min(r.height / 2, 60)) next.after(c); }
  if (e.clientY < 120) scrollBy(0, -12); else if (e.clientY > innerHeight - 110) scrollBy(0, 12);
});
function secDragEnd() {
  if (!secDrag) return; clearTimeout(secDrag.timer);
  const was = secDrag.active; secDrag.card.classList.remove('secmoving'); document.body.classList.remove('is-dragging'); secDrag = null;
  if (!was) return;
  suppressClick = true; setTimeout(() => { suppressClick = false; }, 400);
  const order = [...document.querySelectorAll('.shopsec')].map((x) => x.dataset.sec);
  state.shopOrder = order;
  if (!state.firebase) { ls.set('local-shoporder', order); return; }
  setDoc(doc(state.firebase.db, 'shopping', 'bought'), { order }, { mergeFields: ['order'] }).catch((err) => toast('Could not save: ' + (err.code || err.message)));
}
document.addEventListener('pointerup', secDragEnd);
document.addEventListener('pointercancel', () => { if (secDrag && !secDrag.active) { clearTimeout(secDrag.timer); secDrag = null; } });
document.addEventListener('touchmove', (e) => { if (secDrag && secDrag.active) e.preventDefault(); }, { passive: false });

// ---------------------------------------------------------------- calendar drag and drop
// Press and hold a planned day (~0.35 s), then drag it onto another day. Works with touch and mouse.
let drag = null, suppressClick = false;
// Swipe the calendar left/right to go to the next/previous week (not while dragging a meal).
let weekSlide = '', calSwipe = null;
document.addEventListener('touchstart', (e) => {
  calSwipe = e.touches.length === 1 && /^#\/calendar/.test(location.hash) && !e.target.closest('dialog') ? { x: e.touches[0].clientX, y: e.touches[0].clientY, t: Date.now() } : null;
}, { passive: true });
document.addEventListener('touchend', (e) => {
  if (!calSwipe || (drag && drag.active)) { calSwipe = null; return; }
  const t = e.changedTouches[0], dx = t.clientX - calSwipe.x, dy = t.clientY - calSwipe.y, quick = Date.now() - calSwipe.t < 700; calSwipe = null;
  if (!quick || Math.abs(dx) < 70 || Math.abs(dy) > Math.abs(dx) * 0.6) return;
  state.calWeek += dx < 0 ? 1 : -1; weekSlide = dx < 0 ? 'next' : 'prev';
  suppressClick = true; setTimeout(() => { suppressClick = false; }, 350);
  route();
}, { passive: true });
function dragCleanup() {
  if (!drag) return;
  clearTimeout(drag.timer); clearTimeout(drag.weekTimer);
  if (drag.ghost) drag.ghost.remove();
  if (drag.held) drag.held.remove();
  document.querySelectorAll('.day.drop-target, .day.dragging, [data-week].drop-target, #dropremove.drop-target').forEach((el) => el.classList.remove('drop-target', 'dragging'));
  const rz = $('#dropremove'); if (rz) rz.classList.remove('show');
  document.body.classList.remove('is-dragging');
  drag = null;
}
function dragStart() {
  const src = document.querySelector(drag.slot ? `.xslot[data-slotpick="${drag.from}|${drag.slot}"]` : `.pick[data-day="${drag.from}"]`);
  if (!src) { dragCleanup(); return; }
  drag.active = true;
  const r = src.getBoundingClientRect();
  const g = src.cloneNode(true); g.className = 'drag-ghost' + (drag.slot ? ' slot-ghost' : ''); g.style.width = r.width + 'px';
  drag.dx = drag.x - r.left; drag.dy = drag.y - r.top;
  document.body.appendChild(g); drag.ghost = g; dragMoveGhost();
  src.closest('.day').classList.add('dragging'); document.body.classList.add('is-dragging');
  let rz = $('#dropremove'); // drop here to take it off the calendar
  if (!rz) { rz = document.createElement('div'); rz.id = 'dropremove'; document.body.appendChild(rz); }
  rz.innerHTML = `<span>${ICONS.trash} Drop here to remove</span>`; rz.classList.add('show');
  // The finger's touch stays tied to this element. Keep a hidden copy of it in the page for the whole drag,
  // so redrawing the calendar (changing week, or an update from the other phone) doesn't drop the drag.
  const holder = document.createElement('div'); holder.className = 'drag-holder';
  const placeholder = src.cloneNode(true); src.replaceWith(placeholder);
  holder.appendChild(src); document.body.appendChild(holder); drag.held = holder;
  if (navigator.vibrate) navigator.vibrate(25);
}
function dragMoveGhost() { drag.ghost.style.transform = `translate(${drag.x - drag.dx}px, ${drag.y - drag.dy}px)`; }
function dragTargetAt(x, y) {
  const el = document.elementFromPoint(x, y);
  return el ? el.closest('#dropremove, .day, .weeknav [data-week]') : null;
}
document.addEventListener('pointerdown', (e) => {
  if (e.pointerType === 'mouse' && e.button !== 0) return;
  const xs = e.target.closest('.day .xslot'); // a breakfast / lunch / dessert line drags on its own
  if (xs) { const [day, slot] = xs.dataset.slotpick.split('|'); dragCleanup(); drag = { from: day, slot, x: e.clientX, y: e.clientY, x0: e.clientX, y0: e.clientY, active: false }; drag.timer = setTimeout(dragStart, 350); return; }
  const pick = e.target.closest('.day .pick');
  if (!pick || !state.plan[pick.dataset.day]) return;
  dragCleanup();
  drag = { from: pick.dataset.day, x: e.clientX, y: e.clientY, x0: e.clientX, y0: e.clientY, active: false };
  drag.timer = setTimeout(dragStart, 350);
});
document.addEventListener('pointermove', (e) => {
  if (!drag) return;
  drag.x = e.clientX; drag.y = e.clientY;
  if (!drag.active) { if (Math.hypot(drag.x - drag.x0, drag.y - drag.y0) > 10) dragCleanup(); return; } // it's a scroll
  dragMoveGhost();
  const t = dragTargetAt(drag.x, drag.y);
  document.querySelectorAll('.drop-target').forEach((el) => el !== t && el.classList.remove('drop-target'));
  if (t && !t.classList.contains('drop-target')) {
    t.classList.add('drop-target');
    clearTimeout(drag.weekTimer);
    if (t.dataset.week) drag.weekTimer = setTimeout(() => { // hover on ‹ › to change week
      drag.paged = true;
      state.calWeek += Number(t.dataset.week); route(); document.body.classList.add('is-dragging');
      const from = document.querySelector(`.day .pick[data-day="${drag.from}"]`); if (from) from.closest('.day').classList.add('dragging');
    }, drag.paged ? 900 : 600);
  } else if (!t) clearTimeout(drag.weekTimer);
  // scroll the page when dragging near the top or bottom edge
  const edge = 90;
  if (t && t.id === 'dropremove') { /* hovering Remove: keep still */ } else if (drag.y < edge + 60) scrollBy(0, -12); else if (drag.y > innerHeight - edge - 70) scrollBy(0, 12);
});
document.addEventListener('pointerup', () => {
  if (!drag) return;
  if (drag.active) {
    const t = dragTargetAt(drag.x, drag.y);
    const to = t && t.classList.contains('day') ? t.querySelector('.pick').dataset.day : null;
    const from = drag.from, slot = drag.slot, remove = !!(t && t.id === 'dropremove');
    suppressClick = true; setTimeout(() => { suppressClick = false; }, 400);
    dragCleanup();
    if (remove) { // dropped on Remove: off the calendar, with Undo
      const sl = slot || 'dinner', was = slotValue(from, sl), mm = mealByName(was);
      setPlan(from, null, sl); undoToast(`${customText(was) || (mm ? dinnerName(mm) : 'Meal')} removed`, () => setPlan(from, was, sl));
    } else if (to && to !== from) { if (slot) moveSlot(from, to, slot); else movePlan(from, to); toast('Moved'); }
  } else dragCleanup();
});
document.addEventListener('pointercancel', () => { if (drag && !drag.active) dragCleanup(); });
// once a drag has started, stop the page from scrolling under the finger
document.addEventListener('touchmove', (e) => { if (drag && drag.active) e.preventDefault(); }, { passive: false });
document.addEventListener('contextmenu', (e) => { if (e.target.closest('.day .pick')) e.preventDefault(); });

// ---------------------------------------------------------------- router
let lastRoute = '', navCount = 0;
function route() {
  if (state.firebase && !state.authReady) { view().innerHTML = '<p class="loading">Loading…</p>'; return; }
  if (state.firebase && !state.user) { renderLogin(); return; }
  $('#tabs').hidden = false;
  if (state.guest) { // a guest only sees the feast(s) shared with them
    const ok = Object.keys(state.guest.meals || {}), [pg, ar] = location.hash.replace(/^#\/?/, '').split('/');
    if (!(pg === 'meal' && ok.includes(decodeURIComponent(ar || ''))) && pg !== 'settings' && pg !== 'shopping') { // Meals goes straight to the feast; Shopping (feast items only) and Settings are theirs too
      if (ok.length && state.model && mealById(ok[0])) { location.replace('#/meal/' + ok[0]); return; }
      setTitle(APP_NAME); view().innerHTML = `<p class="empty">${state.model ? 'Nothing has been shared with you yet.' : 'Loading…'}</p>${guestFooterHtml()}`; return;
    }
  }
  const hash = location.hash.replace(/^#\/?/, '');
  const [page, arg, sub] = hash.split('/');
  const keepScroll = hash === lastRoute;
  if (!keepScroll) doneMsg = ''; // a new visit to a screen gets a new cheer
  const y = scrollY;
  $('#addbtn').hidden = true; // adding is the "+ Add item" button on the list itself
  $('#quicktimer').hidden = page !== 'meal'; // the clock button: recipes only
  setTimeout(updateWakeLock, 0); // "Keep screen on while cooking": on for recipes and cook mode, off elsewhere
  view().style.minHeight = ''; // only the shopping page stretches to fill the screen
  view().classList.toggle('hidesteps', page === 'meal' && ls.get('hide-steps', false)); // "Hide checked" on recipe pages (this phone)
  if (cook && !(page === 'meal' && decodeURIComponent(arg || '') === cook.meal)) { cook = null; renderCook(); }
  if (!['meal', 'settings', 'ideas', 'collection'].includes(page) && !filtersReady(page || 'meals')) {
    if (!gateWaiting) { gateSince = Date.now(); setTimeout(() => { if (gateWaiting) route(); }, 6100); }
    gateWaiting = page || 'meals'; view().innerHTML = '<p class="loading">Loading…</p>'; return;
  }
  gateWaiting = null;
  if (page === 'meal') renderMeal(decodeURIComponent(arg || ''), sub);
  else if (page === 'shopping') renderShopping();
  else if (page === 'calendar') renderCalendar();
  else if (page === 'past' || page === 'planning') renderPast(); // Recipe Book (Planning tab)
  else if (page === 'ideas') renderPlanning();
  else if (page === 'collection') renderCollection(decodeURIComponent(arg || ''));
  else if (page === 'settings') renderSettings();
  else renderMeals();
  paintPhotos();
  if (keepScroll) scrollTo(0, y); else scrollTo(0, 0);
  if (hash !== lastRoute) navCount++;
  lastRoute = hash;
  updateWakeLock();
}
addEventListener('hashchange', route);
{ const mq = matchMedia('(min-width: 900px)'); const f = () => { if (/^#\/meal\//.test(location.hash)) route(); }; if (mq.addEventListener) mq.addEventListener('change', f); }

// ---------------------------------------------------------------- start
function start() {
  applyColor();
  if (ls.get('just-updated', false)) { ls.set('just-updated', false); setTimeout(() => toast('Up to Date!', 3000), 300); }
  try { localStorage.removeItem('sheet-url'); localStorage.removeItem('clock-timer'); } catch { /* old settings, no longer used */ }
  const cached = ls.get('recipes-cache', null);
  if (cached) { try { state.model = buildModel(cached); state.rowsSig = JSON.stringify(cached); } catch { /* ignore bad cache */ } }

  if (fbConfig) {
    const app = initializeApp(fbConfig);
    const auth = initializeAuth(app, { persistence: [indexedDBLocalPersistence, browserLocalPersistence] });
    const db = initializeFirestore(app, { localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() }) });
    if (CFG.emulator) { // local testing only
      connectAuthEmulator(auth, 'http://127.0.0.1:9099', { disableWarnings: true });
      connectFirestoreEmulator(db, '127.0.0.1', 8080);
    }
    state.firebase = { auth, db };
    onAuthStateChanged(auth, (user) => {
      state.user = user; state.authReady = true; state.dbError = '';
      if (user) startFirestore(); else { // signed out: forget everything shared, so the next account (e.g. a guest) starts clean
        stopFirestore(); state.guest = undefined; document.body.classList.remove('guest'); for (const k in syncInfo) delete syncInfo[k]; gateSince = 0;
        Object.assign(state, { ticks: {}, notes: {}, extras: {}, plan: {}, planX: {}, planDone: {}, ratings: {}, bought: {}, amtOver: {}, need: {}, store: {}, check: {}, dc: {}, staples: {}, ideas: {}, noThanks: {}, soundsGood: {}, nextTime: {}, madeAdjust: {}, retired: {}, madeOff: {}, feastShift: {}, spots: [] });
      }
      updateSync(true); route();
    });
  } else {
    state.ticks = ls.get('local-ticks', {});
    state.plan = ls.get('local-plan', {}); state.spots = ls.get('local-spots', []); state.feastShift = ls.get('local-fs', {});
    state.planX = ls.get('local-planx', {}); state.planDone = ls.get('local-plandone', {});
    state.ratings = ls.get('local-ratings', {});
    state.notes = ls.get('local-notes', {});
    state.myName = ls.get('local-name', '');
    state.extras = ls.get('local-extras', {});
    state.session = ls.get('local-session', { dinner: {}, timers: {} });
    state.staples = ls.get('local-staples', {});
    state.bought = ls.get('local-bought', {}); state.amtOver = ls.get('local-amt', {}); state.scale = ls.get('local-scale', {}); state.shopOrder = ls.get('local-shoporder', []); state.need = ls.get('local-need', {}); state.store = ls.get('local-store', {}); state.dc = ls.get('local-dc', {}); state.check = ls.get('local-check', {});
    state.ideas = ls.get('local-ideas', {}); state.noThanks = ls.get('local-nothanks', {}); state.soundsGood = ls.get('local-soundsgood', {});
    state.nextTime = ls.get('local-nexttime', {});
    state.madeAdjust = ls.get('local-adjust', {}); state.retired = ls.get('local-retired', {}); state.madeOff = ls.get('local-madeoff', {});
    state.photos = ls.get('local-photos', {});
    state.thumbs = ls.get('local-thumbs', {}); thumbsLoaded = true;
    state.sync = 'local'; renderSync(); renderTimers();
  }
  route();
  loadRecipes();
  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    navigator.serviceWorker.register('sw.js').catch((e) => console.warn('SW failed', e));
  }
}
start();
