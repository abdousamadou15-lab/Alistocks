const TPL = /*__TEMPLATES__*/;
const SEED = /*__DATA__*/;
const KEY = 'alistocks.v1';
const TYPES = ['Entrée', 'Sortie', 'Correction+', 'Correction-'];
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const today = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
const uniq = a => [...new Set(a)];

function load() {
  try { const j = localStorage.getItem(KEY); if (j) return JSON.parse(j); } catch (e) { }
  return JSON.parse(JSON.stringify(SEED));
}
function save() { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { toast('Mémoire pleine : exportez une sauvegarde'); } }
function toast(m) { const t = $('#toast'); t.textContent = m; t.classList.add('on'); clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove('on'), 2800); }

let S = load();
S.inv = S.inv || {};
S.mvts.forEach(m => { if (!m.id) m.id = uid(); });
const ui = { doc: 'entree', key: {}, type: 'Sortie', cur: null, editArt: null };

/* ---------- Calculs (mêmes règles que les formules du classeur) ---------- */
function artMap() { const m = {}; S.articles.forEach(a => m[a.ref] = a); return m; }
function calc() {
  const A = artMap(), cum = {};
  S.mvts.forEach(m => {
    const a = A[m.ref]; const c = cum[m.ref] || (cum[m.ref] = { in: 0, out: 0, val: 0 });
    const q = +m.qte || 0;
    if (m.type === 'Entrée') { c.in += q; c.val += q * (+m.pu || 0); }
    else if (m.type === 'Correction+') c.in += q;
    else c.out += q;
    m._stock = (a ? +a.init || 0 : 0) + c.in - c.out; // Mouvement!O = stock après le mouvement
  });
  S.articles.forEach(a => {
    const c = cum[a.ref] || { in: 0, out: 0, val: 0 };
    a._in = c.in; a._out = c.out; a._stock = (+a.init || 0) + c.in - c.out; // Stock!N
    const den = (+a.init || 0) + c.in;
    a._cmup = den ? (c.val + (+a.pu || 0) * (+a.init || 0)) / den : (+a.pu || 0); // Stock!O
  });
  return A;
}

/* ---------- Formats de nombre Excel (simplifiés) ---------- */
function fmt(v, f) {
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) { const [y, m, d] = v.split('-'); return d + '/' + m + '/' + y; }
  if (typeof v !== 'number') return String(v);
  f = f || '';
  if (f === '@') return String(v);
  if (/"-"/.test(f) && Math.abs(v) < 1e-9) return '-';
  let dec;
  const m = f.match(/0\.(0+)/);
  if (m) dec = m[1].length; else if (/[#0]/.test(f)) dec = 0;
  else dec = Number.isInteger(v) ? 0 : Math.min(2, (String(v).split('.')[1] || '').length);
  let s = Math.abs(v).toFixed(dec);
  const p = s.split('.');
  if (/#,##0/.test(f)) p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
  s = p.join(',');
  return (v < 0 ? '-' : '') + s;
}

/* ---------- Rendu fidèle d'une feuille Excel ---------- */
function renderSheet(key, head, items, rowFn, opts = {}) {
  const t = TPL[key];
  const W = t.cols.reduce((a, c) => a + c.w, 0);
  const [ds, de] = t.data;
  const pre = t.rows.filter(r => r.r < ds), dat = t.rows.filter(r => r.r >= ds && r.r <= de), post = t.rows.filter(r => r.r > de);
  let h = `<div class="xls t-${key}" style="width:${W}px">`;
  t.imgs.forEach(i => h += `<img class="logo" alt="" src="${i.src}" style="left:${i.x}px;top:${i.y}px;width:${i.w}px;height:${i.h}px">`);
  h += `<table style="width:${W}px"><colgroup>` + t.cols.map(c => `<col style="width:${c.w}px">`).join('') + '</colgroup><tbody>';
  const idx = {}; t.rows.forEach((r, i) => idx[r.r] = i);
  const tr = (r, vals, extra = '') => {
    let s = `<tr style="height:${r.h}px"${extra}>`;
    for (const c of r.cells) {
      const span = (c.cs ? ` colspan="${c.cs}"` : '') + (c.rs ? ` rowspan="${c.rs}"` : '');
      let content = '', cls = c.k, attr = '';
      if (vals && Object.prototype.hasOwnProperty.call(vals, c.c)) {
        const v = vals[c.c];
        if (v && typeof v === 'object' && v.edit) { attr = ` data-ref="${esc(v.ref)}"`; cls += ' ed'; content = esc(fmt(v.v, c.f)); }
        else content = esc(fmt(v, c.f));
      } else if (c.html) { content = c.html; cls += ' st'; }
      else if (c.t) { content = esc(c.t); cls += ' st'; }
      let hh = r.h;
      if (c.rs) { hh = 0; const i0 = idx[r.r]; for (let j = 0; j < c.rs; j++) hh += (t.rows[i0 + j] || r).h; }
      s += `<td class="${cls}"${span}${attr}><div class="c" style="height:${Math.max(0, hh - 1).toFixed(1)}px"><span>${content}</span></div></td>`;
    }
    return s + '</tr>';
  };
  pre.forEach(r => h += tr(r, head[r.r]));
  const n = Math.max(opts.minRows ?? dat.length, items.length);
  for (let i = 0; i < n; i++) {
    const r = dat[Math.min(i, dat.length - 1)];
    const vals = Object.assign({}, i < items.length ? rowFn(items[i], i) : {}, opts.number ? { [opts.number]: i + 1 } : {});
    const pb = opts.breakAfter && r.r === opts.breakAfter && i < n - 1 ? ' class="pb"' : '';
    h += tr(r, vals, pb);
  }
  post.forEach(r => h += tr(r, head[r.r]));
  h += '</tbody></table>';
  return h + '</div>';
}

/* ---------- Les 5 documents (logique des formules FILTER / VLOOKUP du classeur) ---------- */
const DOCS = {
  entree: { label: "Bon d'entrée", keyLabel: 'N° RI (réception)', keys: () => riKeys('Entrée') },
  sortie: { label: 'Bon de sortie', keyLabel: 'N° RI (sortie)', keys: () => riKeys('Sortie') },
  colisage: { label: 'Liste de colisage', keyLabel: 'N° Waybill', keys: () => uniq(S.mvts.map(m => m.wb).filter(Boolean)).reverse().map(v => [v, v]) },
  fiche: { label: 'Fiche de stock', keyLabel: 'Article', keys: () => S.articles.map(a => [a.ref, (a.fiche ? a.fiche + ' – ' : '') + a.ref]) },
  inventaire: { label: "Fiche d'inventaire", keyLabel: null, keys: () => [] }
};
function riKeys(type) { return uniq(S.mvts.filter(m => m.type === type).map(m => m.ri)).reverse().map(k => [k, k || '(sans N° RI)']); }

function renderDoc(doc, k) {
  const A = calc();
  const head = {};
  let items = [], rowFn = () => ({}), opts = {};
  if (doc === 'entree' || doc === 'sortie') {
    const type = doc === 'entree' ? 'Entrée' : 'Sortie';
    items = S.mvts.filter(m => m.type === type && m.ri === k);
    const a0 = items[0] && A[items[0].ref];
    const bail = a0 ? a0.bail : '', date = items[0] ? items[0].date : '';
    if (doc === 'entree') {
      Object.assign(head, { 5: { H: bail, N: k }, 6: { H: S.settings.projet, N: date } });
      rowFn = m => { const a = A[m.ref] || {}; return { B: m.ref, H: a.unit, K: m.qte, L: a.fiche }; };
    } else {
      Object.assign(head, { 4: { H: bail, S: k }, 5: { H: S.settings.projet, S: date } });
      rowFn = m => { const a = A[m.ref] || {}; return { B: m.ref, H: a.unit, K: m.qte, R: a.fiche }; };
    }
    opts.number = 'A';
  } else if (doc === 'colisage') {
    items = S.mvts.filter(m => m.wb && m.wb === k);
    head[2] = { N: k };
    rowFn = m => { const a = A[m.ref] || {}; return { A: m.ref, G: a.unit, J: m.qte, N: m.ri, P: m.colis }; };
  } else if (doc === 'fiche') {
    const a = A[k] || {};
    const b = (S.bailleurs.find(x => x.code === a.bail) || {}).nom || '';
    Object.assign(head, {
      4: { G: a.fiche }, 6: { E: a.des }, 8: { B: a.min }, 9: { G: (a.unit || '') + ' / ' + (a.cond || '') },
      10: { B: b }, 11: { B: a.bail }, 12: { F: S.settings.mission + '-' + S.settings.projet }, 15: { E: a.init }
    });
    items = S.mvts.filter(m => m.ref === k);
    rowFn = m => ({ A: m.date, B: a.des, C: m.type, D: m.qte, E: m._stock, F: m.ri, G: m.dem });
    opts.breakAfter = 132;
  } else if (doc === 'inventaire') {
    items = S.articles;
    let pos = 0, neg = 0;
    const ec = items.map(a => { const c = S.inv[a.ref]; const e = (c === undefined || c === '' ? 0 : +c) - a._stock; if (e > 0) pos++; if (e < 0) neg++; return e; });
    Object.assign(head, { 6: { B: S.settings.projet }, 7: { E: pos, F: neg }, 8: { B: S.invDate || today() } });
    rowFn = (a, i) => ({ B: a.ref, D: a.bail, E: a.cond, F: a.unit, G: a.cat, H: a._stock, I: { edit: 1, ref: a.ref, v: S.inv[a.ref] ?? '' }, J: ec[i], K: '' });
    opts.number = 'A'; opts.minRows = 0;
  }
  return renderSheet(doc, head, items, rowFn, opts);
}

/* ---------- Impression ---------- */
function pageCss(doc) {
  const t = TPL[doc], p = t.page;
  const W = t.cols.reduce((a, c) => a + c.w, 0);
  const [mt, mr, mb, ml] = p.margins;
  const pageW = (p.orientation === 'landscape' ? 11.69 : 8.27) - ml - mr;
  let z = p.scale / 100;
  if (p.fit) z = Math.min(1, pageW * 96 / W);
  z = Math.min(z, pageW * 96 / W); // jamais plus large que la page
  const q = v => JSON.stringify(v || '');
  const ft = t.footer || {};
  const boxes = Object.keys(ft).length ? `@bottom-left{content:${q(ft.left)};font:11pt Calibri,Carlito,Arial,sans-serif;vertical-align:middle}@bottom-center{content:${q(ft.center)};font:11pt Calibri,Carlito,Arial,sans-serif;vertical-align:middle}@bottom-right{content:${q(ft.right)};font:11pt Calibri,Carlito,Arial,sans-serif;vertical-align:middle}` : '';
  return `@page{size:A4 ${p.orientation};margin:${mt}in ${mr}in ${mb}in ${ml}in;${boxes}}
@media print{#print-root .xls{zoom:${z.toFixed(4)}}}`;
}
function doPrint(doc, k) {
  const root = $('#print-root');
  root.innerHTML = renderDoc(doc, k);
  $('#page-style').textContent = pageCss(doc);
  const name = DOCS[doc].label + (k ? ' ' + k : '');
  document.title = name.replace(/[\\/:*?"<>|]/g, '-');
  setTimeout(() => {
    if (window.AndroidBridge && AndroidBridge.print) AndroidBridge.print(document.title);
    else window.print();
  }, 80);
}

/* ---------- Vue Impression ---------- */
function buildDocChips() {
  $('#doc-chips').innerHTML = Object.entries(DOCS).map(([k, d]) => `<button data-d="${k}" class="${k === ui.doc ? 'on' : ''}">${d.label}</button>`).join('');
}
function refreshKeys() {
  const d = DOCS[ui.doc];
  $('#key-box').style.display = d.keyLabel ? '' : 'none';
  $('#inv-hint').style.display = ui.doc === 'inventaire' ? '' : 'none';
  if (!d.keyLabel) return;
  $('#key-label').textContent = d.keyLabel;
  const ks = d.keys();
  if (!ks.some(x => x[0] === ui.key[ui.doc])) ui.key[ui.doc] = ks.length ? ks[0][0] : '';
  $('#key-sel').innerHTML = ks.length ? ks.map(([v, l]) => `<option value="${esc(v)}"${v === ui.key[ui.doc] ? ' selected' : ''}>${esc(l)}</option>`).join('') : '<option value="">(aucun document – vierge)</option>';
}
function refreshPreview() {
  const pv = $('#preview');
  pv.innerHTML = renderDoc(ui.doc, ui.key[ui.doc] || '');
  fitPreview();
}
function fitPreview() {
  const pv = $('#preview'); const x = pv.firstElementChild; if (!x) return;
  const W = x.offsetWidth, avail = pv.parentElement.clientWidth - 20;
  const z = Math.min(1, avail / W);
  pv.style.width = W + 'px'; pv.style.transform = `scale(${z})`;
  pv.style.height = x.offsetHeight + 'px';
  pv.parentElement.style.height = (x.offsetHeight * z + 20) + 'px';
}
function showPrintView() { buildDocChips(); refreshKeys(); refreshPreview(); }

$('#doc-chips').addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; ui.doc = b.dataset.d; showPrintView(); });
$('#key-sel').addEventListener('change', e => { ui.key[ui.doc] = e.target.value; refreshPreview(); });
$('#btn-print').addEventListener('click', () => doPrint(ui.doc, ui.key[ui.doc] || ''));
$('#preview').addEventListener('focusout', e => {
  const td = e.target.closest('td[data-ref]'); if (!td) return;
  td.querySelector('span').removeAttribute('contenteditable');
  const raw = td.textContent.trim().replace(/\s/g, '').replace(',', '.');
  if (raw === '') delete S.inv[td.dataset.ref];
  else if (!isNaN(+raw)) S.inv[td.dataset.ref] = +raw;
  else { toast('Valeur numérique attendue'); }
  if (!S.invDate) S.invDate = today();
  save(); const y = window.scrollY; refreshPreview(); window.scrollTo(0, y);
});
$('#preview').addEventListener('click', e => {
  const td = e.target.closest('td[data-ref]'); if (!td) return;
  const sp = td.querySelector('span'); if (sp.isContentEditable) return;
  sp.setAttribute('contenteditable', 'true'); sp.setAttribute('inputmode', 'decimal'); sp.focus();
  const r = document.createRange(); r.selectNodeContents(sp); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
});
$('#preview').addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.closest('td[data-ref]')) { e.preventDefault(); e.target.blur(); } });
window.addEventListener('resize', fitPreview);

/* ---------- Vue Saisie ---------- */
function fillLists() {
  const A = calc();
  $('#dl-art').innerHTML = S.articles.map(a => `<option value="${esc(a.ref)}">${esc(a.cat)} · stock ${fmt(a._stock)}</option>`).join('');
  $('#dl-ri').innerHTML = uniq(S.mvts.map(m => m.ri).filter(Boolean)).map(v => `<option value="${esc(v)}">`).join('');
  $('#dl-wb').innerHTML = uniq(S.mvts.map(m => m.wb).filter(Boolean)).map(v => `<option value="${esc(v)}">`).join('');
  $('#dl-unit').innerHTML = uniq([...(S.unites || []), ...S.articles.map(a => a.unit)].filter(Boolean)).map(v => `<option value="${esc(v)}">`).join('');
  $('#m-dem').innerHTML = '<option value=""></option>' + S.demandeurs.map(d => `<option>${esc(d)}</option>`).join('');
  return A;
}
function buildTypeChips() {
  $('#type-chips').innerHTML = TYPES.map(t => `<button data-t="${t}" class="${t === ui.type ? 'on' : ''}">${t}</button>`).join('');
  $('#lbl-pu').textContent = ui.type === 'Entrée' ? 'Prix unitaire' : 'CMUP';
}
$('#type-chips').addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; ui.type = b.dataset.t; buildTypeChips(); artInfo(); renderCur(); });
function artInfo() {
  const A = calc(); const a = A[$('#m-art').value];
  if (!a) { $('#m-info').textContent = $('#m-art').value ? 'Référence inconnue – créez l\'article dans l\'onglet Articles.' : ''; return; }
  $('#m-info').innerHTML = `${esc(a.des)} · ${esc(a.unit)} · Fiche ${esc(a.fiche)} · <b>Stock actuel : ${fmt(a._stock)}</b> (mini ${fmt(a.min)})`;
  if (!$('#m-pu').value || $('#m-pu')._auto) { $('#m-pu').value = Math.round((ui.type === 'Entrée' ? a.pu : a._cmup) * 100) / 100; $('#m-pu')._auto = true; }
}
$('#m-art').addEventListener('input', () => { $('#m-pu')._auto = true; $('#m-pu').value = ''; artInfo(); });
$('#m-pu').addEventListener('input', () => { $('#m-pu')._auto = false; });
$('#m-ri').addEventListener('input', renderCur);
$('#btn-add').addEventListener('click', () => {
  const A = calc(); const ref = $('#m-art').value.trim(); const a = A[ref];
  const q = parseFloat(String($('#m-qte').value).replace(',', '.'));
  if (!a) return toast('Choisissez un article existant');
  if (!(q > 0)) return toast('Quantité invalide');
  if ((ui.type === 'Sortie' || ui.type === 'Correction-') && q > a._stock && !confirm(`Stock insuffisant (${fmt(a._stock)}). Enregistrer quand même ?`)) return;
  const m = {
    id: uid(), date: $('#m-date').value || today(), ref, type: ui.type, qte: q, pu: parseFloat($('#m-pu').value) || 0,
    ri: $('#m-ri').value.trim(), dem: $('#m-dem').value, colis: $('#m-colis').value.trim(), wb: $('#m-wb').value.trim(), per: $('#m-per').value || ''
  };
  S.mvts.push(m); save();
  $('#m-art').value = ''; $('#m-qte').value = ''; $('#m-pu').value = ''; $('#m-colis').value = ''; $('#m-per').value = ''; $('#m-info').textContent = '';
  toast('Ligne ajoutée'); fillLists(); renderCur(); renderMv(); $('#m-art').focus();
});
function curItems() { const ri = $('#m-ri').value.trim(); return S.mvts.filter(m => m.type === ui.type && m.ri === ri); }
function pillCls(t) { return t === 'Entrée' ? 'in' : t === 'Sortie' ? 'out' : 'cor'; }
function mvRow(m, A) {
  const a = A[m.ref] || {};
  return `<div class="it"><div class="grow"><b>${esc(m.ref)}</b><span><span class="pill ${pillCls(m.type)}">${esc(m.type)}</span> ${fmt(m.qte)} ${esc(a.unit || '')} · ${fmt(m.date)}${m.ri ? ' · RI ' + esc(m.ri) : ''}${m.wb ? ' · WB ' + esc(m.wb) : ''}${m.dem ? ' · ' + esc(m.dem) : ''}</span></div>
  <button class="icon-btn" data-del="${m.id}" aria-label="Supprimer"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6"/></svg></button></div>`;
}
function renderCur() {
  const A = calc(); const it = curItems(); const ri = $('#m-ri').value.trim();
  $('#cur-title').textContent = `Lignes du bon (${ui.type}${ri ? ' – RI ' + ri : ''}) : ${it.length}`;
  $('#cur-lines').innerHTML = it.length ? it.map(m => mvRow(m, A)).join('') : '<div class="it"><span>Aucune ligne pour ce N° RI.</span></div>';
}
function renderMv() {
  const A = calc(); const q = $('#mv-search').value.trim().toLowerCase();
  const list = S.mvts.filter(m => !q || [m.ref, m.ri, m.wb, m.dem, m.type].join(' ').toLowerCase().includes(q)).slice(-60).reverse();
  $('#mv-list').innerHTML = list.length ? list.map(m => mvRow(m, A)).join('') : '<div class="it"><span>Aucun mouvement.</span></div>';
}
$('#mv-search').addEventListener('input', renderMv);
document.addEventListener('click', e => {
  const b = e.target.closest('[data-del]'); if (!b) return;
  const m = S.mvts.find(x => x.id === b.dataset.del); if (!m) return;
  if (!confirm(`Supprimer ce mouvement ?\n${m.type} ${m.qte} × ${m.ref}`)) return;
  S.mvts = S.mvts.filter(x => x !== m); save(); renderCur(); renderMv(); fillLists();
});
$('#btn-print-cur').addEventListener('click', () => {
  const ri = $('#m-ri').value.trim();
  if (ui.type === 'Entrée') doPrint('entree', ri);
  else if (ui.type === 'Sortie') doPrint('sortie', ri);
  else toast('Les corrections n\'ont pas de bon imprimable');
});
$('#btn-new-bon').addEventListener('click', () => { $('#m-ri').value = ''; $('#m-wb').value = ''; $('#m-date').value = today(); renderCur(); $('#m-ri').focus(); });
function showSaisie() { fillLists(); buildTypeChips(); if (!$('#m-date').value) $('#m-date').value = today(); renderCur(); renderMv(); }

/* ---------- Vue Articles ---------- */
function renderArts() {
  const A = calc(); const q = $('#art-search').value.trim().toLowerCase();
  const list = S.articles.filter(a => !q || [a.ref, a.cat, a.fiche, a.cond].join(' ').toLowerCase().includes(q));
  $('#art-list').innerHTML = list.map(a => `<div class="it" data-art="${esc(a.ref)}"><div class="grow"><b>${esc(a.fiche)} · ${esc(a.des)}</b><span>${esc(a.bail)} · ${esc(a.cat)} · ${esc(a.unit)} · stock <b style="display:inline;color:${a._stock <= a.min ? 'var(--err)' : 'var(--ok)'}">${fmt(a._stock)}</b></span></div>
    <button class="icon-btn" data-fiche="${esc(a.ref)}" aria-label="Fiche de stock"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M6 9V2h12v7"/><rect x="6" y="14" width="12" height="8"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/></svg></button></div>`).join('') || '<div class="it"><span>Aucun article.</span></div>';
}
$('#art-search').addEventListener('input', renderArts);
$('#art-list').addEventListener('click', e => {
  const f = e.target.closest('[data-fiche]');
  if (f) { ui.doc = 'fiche'; ui.key.fiche = f.dataset.fiche; go('v-print'); return; }
  const it = e.target.closest('[data-art]'); if (it) openArt(it.dataset.art);
});
function opts(sel, arr, v) { $(sel).innerHTML = arr.map(x => `<option${x === v ? ' selected' : ''}>${esc(x)}</option>`).join(''); }
function openArt(ref) {
  const a = ref ? S.articles.find(x => x.ref === ref) : null; ui.editArt = a;
  $('#art-dlg-title').textContent = a ? 'Modifier l\'article' : 'Nouvel article';
  opts('#a-bail', S.bailleurs.map(b => b.code), a ? a.bail : (S.bailleurs[0] || {}).code);
  opts('#a-cat', S.categories, a ? a.cat : S.categories[0]);
  const nextFiche = String(Math.max(0, ...S.articles.map(x => parseInt(x.fiche) || 0)) + 1).padStart(4, '0');
  $('#a-des').value = a ? a.des : ''; $('#a-fiche').value = a ? a.fiche : nextFiche;
  $('#a-cond').value = a ? a.cond : ''; $('#a-unit').value = a ? a.unit : '';
  $('#a-pu').value = a ? a.pu : ''; $('#a-init').value = a ? a.init : 0; $('#a-min').value = a ? a.min : 0; $('#a-max').value = a ? a.max : 0;
  $('#a-del').style.display = a ? '' : 'none';
  $('#a-ref').textContent = a ? 'Référence : ' + a.ref : 'La référence sera « Désignation-Bailleur ».';
  $('#dlg-art').showModal();
}
$('#btn-new-art').addEventListener('click', () => openArt(null));
$('#a-cancel').addEventListener('click', () => $('#dlg-art').close());
$('#a-save').addEventListener('click', () => {
  const des = $('#a-des').value.trim(); const bail = $('#a-bail').value;
  if (!des) return toast('Désignation obligatoire');
  const ref = des + '-' + bail; // = Stock!B (C&"-"&D)
  const a = ui.editArt;
  if (S.articles.some(x => x.ref === ref && x !== a)) return toast('Cette référence existe déjà');
  const o = { date: a ? a.date : today(), ref, des, bail, cond: $('#a-cond').value.trim(), unit: $('#a-unit').value.trim(), cat: $('#a-cat').value,
    pu: +$('#a-pu').value || 0, init: +$('#a-init').value || 0, min: +$('#a-min').value || 0, max: +$('#a-max').value || 0, fiche: $('#a-fiche').value.trim() };
  if (a) { if (a.ref !== ref) S.mvts.forEach(m => { if (m.ref === a.ref) m.ref = ref; }); Object.assign(a, o); }
  else S.articles.push(o);
  save(); $('#dlg-art').close(); renderArts(); toast('Article enregistré');
});
$('#a-del').addEventListener('click', () => {
  const a = ui.editArt; if (!a) return;
  const n = S.mvts.filter(m => m.ref === a.ref).length;
  if (!confirm(`Supprimer « ${a.ref} » ?` + (n ? `\n${n} mouvement(s) liés seront aussi supprimés.` : ''))) return;
  S.articles = S.articles.filter(x => x !== a); S.mvts = S.mvts.filter(m => m.ref !== a.ref);
  save(); $('#dlg-art').close(); renderArts();
});

/* ---------- Vue Données ---------- */
function showData() {
  $('#p-mission').value = S.settings.mission || ''; $('#p-projet').value = S.settings.projet || ''; $('#p-annee').value = S.settings.annee || '';
  $('#p-bail').value = S.bailleurs.map(b => b.code + '=' + b.nom).join('\n');
  $('#p-dem').value = S.demandeurs.join('\n'); $('#p-cat').value = S.categories.join('\n');
  $('#stats').textContent = `${S.articles.length} articles · ${S.mvts.length} mouvements · ${Object.keys(S.inv).length} comptages d'inventaire`;
}
const lines = v => v.split('\n').map(x => x.trim()).filter(Boolean);
$('#btn-save-p').addEventListener('click', () => {
  S.settings = { mission: $('#p-mission').value.trim(), projet: $('#p-projet').value.trim(), annee: $('#p-annee').value.trim() };
  S.bailleurs = lines($('#p-bail').value).map(l => { const [c, ...n] = l.split('='); return { code: c.trim(), nom: n.join('=').trim() }; });
  S.demandeurs = lines($('#p-dem').value); S.categories = lines($('#p-cat').value);
  save(); setSub(); toast('Paramètres enregistrés');
});
function download(name, text, mime) {
  if (window.AndroidBridge && AndroidBridge.saveFile) { AndroidBridge.saveFile(name, mime, text); return; }
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], { type: mime })); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}
$('#btn-export').addEventListener('click', () => {
  const o = JSON.parse(JSON.stringify(S)); o.mvts.forEach(m => delete m._stock); o.articles.forEach(a => { for (const k in a) if (k[0] === '_') delete a[k]; });
  download(`alistocks_sauvegarde_${today()}.json`, JSON.stringify(o), 'application/json');
});
$('#btn-csv').addEventListener('click', () => {
  calc();
  const head = ['Date', 'Reference', 'Entrée/Sortie/Correction', 'Qté', 'PU/CMUP', 'Montant', 'Stock Actuel', 'Ref RI/Bon Sortie', 'Demandeur', 'Colisage', 'Waybill', 'Date Péremption'];
  const q = v => { v = v ?? ''; v = String(v); return /[;"\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
  const d = v => v ? fmt(v) : '';
  const rows = S.mvts.map(m => [d(m.date), m.ref, m.type, String(m.qte).replace('.', ','), String(m.pu).replace('.', ','), String((m.qte || 0) * (m.pu || 0)).replace('.', ','), String(m._stock).replace('.', ','), m.ri, m.dem, m.colis, m.wb, d(m.per)].map(q).join(';'));
  download(`mouvements_${today()}.csv`, '﻿' + [head.join(';'), ...rows].join('\r\n'), 'text/csv');
});
$('#f-json').addEventListener('change', async e => {
  const f = e.target.files[0]; if (!f) return;
  try { const o = JSON.parse(await f.text()); if (!o.articles || !o.mvts) throw 0; S = o; S.inv = S.inv || {}; S.mvts.forEach(m => { if (!m.id) m.id = uid(); }); save(); setSub(); showData(); toast('Sauvegarde restaurée'); }
  catch (err) { toast('Fichier de sauvegarde invalide'); }
  e.target.value = '';
});
$('#btn-reset').addEventListener('click', () => {
  if (!confirm('Remplacer toutes les données par celles du classeur d\'origine ?')) return;
  S = JSON.parse(JSON.stringify(SEED)); S.mvts.forEach(m => m.id = uid()); save(); setSub(); showData(); toast('Données réinitialisées');
});

/* ---------- Import direct du classeur .xlsm/.xlsx (sans bibliothèque) ---------- */
async function unzip(buf) {
  const dv = new DataView(buf), u8 = new Uint8Array(buf);
  let eocd = -1;
  for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 70000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('Fichier non reconnu (zip)');
  const n = dv.getUint16(eocd + 10, true); let p = dv.getUint32(eocd + 16, true);
  const files = {}; const td = new TextDecoder();
  for (let i = 0; i < n; i++) {
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
    const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const name = td.decode(u8.subarray(p + 46, p + 46 + nl));
    files[name] = { method, csize, off };
    p += 46 + nl + xl + cl;
  }
  return {
    has: nm => !!files[nm],
    async text(nm) {
      const f = files[nm]; if (!f) return null;
      const lo = f.off; const start = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
      const data = u8.subarray(start, start + f.csize);
      if (f.method === 0) return td.decode(data);
      const ds = new DecompressionStream('deflate-raw');
      const out = await new Response(new Blob([data]).stream().pipeThrough(ds)).arrayBuffer();
      return td.decode(out);
    }
  };
}
const xmlUnesc = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (m, c) => String.fromCharCode(+c)).replace(/&#x([0-9a-f]+);/gi, (m, c) => String.fromCharCode(parseInt(c, 16))).replace(/&amp;/g, '&');
function parseShared(x) {
  const out = []; if (!x) return out;
  const re = /<si>([\s\S]*?)<\/si>/g; let m;
  while ((m = re.exec(x))) { let t = ''; const r2 = /<t[^>]*>([\s\S]*?)<\/t>/g; let k; while ((k = r2.exec(m[1].replace(/<rPh[\s\S]*?<\/rPh>/g, '')))) t += k[1]; out.push(xmlUnesc(t)); }
  return out;
}
function parseSheet(x, ss, minRow, cols) {
  const rows = {}; const want = new Set(cols);
  const re = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let m;
  while ((m = re.exec(x))) {
    const r = +m[2]; if (r < minRow || !want.has(m[1]) || m[4] === undefined) continue;
    const t = (m[3].match(/t="(\w+)"/) || [])[1];
    let v;
    if (t === 'inlineStr') { const k = m[4].match(/<t[^>]*>([\s\S]*?)<\/t>/); v = k ? xmlUnesc(k[1]) : ''; }
    else { const k = m[4].match(/<v>([\s\S]*?)<\/v>/); if (!k) continue; v = k[1];
      if (t === 's') v = ss[+v]; else if (t === 'str') v = xmlUnesc(v); else if (t === 'e') v = ''; else if (t === 'b') v = v === '1'; else v = +v; }
    (rows[r] || (rows[r] = {}))[m[1]] = v;
  }
  return rows;
}
const serial2iso = v => { if (typeof v !== 'number' || !v) return typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v) ? v.slice(0, 10) : ''; const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5); return d.toISOString().slice(0, 10); };
const str = v => v === undefined || v === null ? '' : String(v).trim();
const nb = v => typeof v === 'number' ? v : (parseFloat(String(v || '').replace(',', '.')) || 0);
async function importXlsx(file) {
  if (typeof DecompressionStream === 'undefined') throw new Error('Navigateur trop ancien (mettez à jour Chrome / Android System WebView)');
  const st = $('#imp-status'); st.textContent = 'Lecture du fichier…';
  const z = await unzip(await file.arrayBuffer());
  const wbx = await z.text('xl/workbook.xml'), rels = await z.text('xl/_rels/workbook.xml.rels');
  const rid = {}; rels.replace(/<Relationship [^>]*>/g, r => { const id = (r.match(/Id="([^"]+)"/) || [])[1], tg = (r.match(/Target="([^"]+)"/) || [])[1]; rid[id] = tg; return r; });
  const sheets = {}; wbx.replace(/<sheet [^>]*>/g, s => { const nm = xmlUnesc((s.match(/name="([^"]+)"/) || [])[1] || ''); const id = (s.match(/r:id="([^"]+)"/) || [])[1]; let p = rid[id] || ''; p = p.startsWith('/') ? p.slice(1) : 'xl/' + p.replace(/^\.\//, ''); sheets[nm.trim()] = p; return s; });
  if (!sheets.Stock || !sheets.Mouvement) throw new Error('Onglets « Stock » et « Mouvement » introuvables');
  st.textContent = 'Lecture des textes…';
  const ss = parseShared(await z.text('xl/sharedStrings.xml'));
  st.textContent = 'Lecture des articles…';
  const sx = await z.text(sheets.Stock);
  const top = parseSheet(sx.slice(0, 200000), ss, 3, ['O']);
  const sr = parseSheet(sx, ss, 8, ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'Q']);
  const arts = [];
  Object.keys(sr).map(Number).sort((a, b) => a - b).forEach(r => { const o = sr[r]; if (!str(o.C)) return;
    arts.push({ date: serial2iso(o.A), ref: str(o.B) || str(o.C) + '-' + str(o.D), des: str(o.C), bail: str(o.D), cond: str(o.E), unit: str(o.F), cat: str(o.G),
      pu: nb(o.H), init: nb(o.I), min: nb(o.J), max: nb(o.K), fiche: str(o.Q) }); });
  st.textContent = 'Lecture des mouvements…';
  const mr = parseSheet(await z.text(sheets.Mouvement), ss, 8, ['A', 'C', 'K', 'L', 'M', 'P', 'Q', 'R', 'S', 'V']);
  const mv = [];
  Object.keys(mr).map(Number).sort((a, b) => a - b).forEach(r => { const o = mr[r]; if (!str(o.C)) return;
    mv.push({ id: uid(), date: serial2iso(o.A), ref: str(o.C), type: str(o.K), qte: nb(o.L), pu: nb(o.M), ri: str(o.P), dem: str(o.Q), colis: str(o.R), wb: str(o.S), per: serial2iso(o.V) }); });
  const N = { ...S };
  if (sheets.Data) {
    const dr = parseSheet(await z.text(sheets.Data), ss, 3, ['B', 'C', 'E', 'G', 'I']);
    const bail = [], dem = [], cat = [], uni = [];
    for (let r = 3; r <= 40; r++) { const o = dr[r] || {};
      if (r <= 13 && str(o.B)) bail.push({ code: str(o.B), nom: str(o.C) });
      if (r <= 12 && str(o.E)) dem.push(str(o.E));
      if (r <= 12 && str(o.G)) cat.push(str(o.G));
      if (r >= 11 && r <= 28 && str(o.I)) uni.push(str(o.I)); }
    if (bail.length) N.bailleurs = bail; if (dem.length) N.demandeurs = dem; if (cat.length) N.categories = cat; if (uni.length) N.unites = uniq(uni);
  }
  N.settings = { mission: str((top[3] || {}).O) || S.settings.mission, projet: str((top[4] || {}).O) || S.settings.projet, annee: str((top[5] || {}).O) || S.settings.annee };
  N.articles = arts; N.mvts = mv; N.inv = {};
  return N;
}
$('#f-xls').addEventListener('change', async e => {
  const f = e.target.files[0]; if (!f) return;
  try { const N = await importXlsx(f);
    if (!confirm(`Importer ${N.articles.length} articles et ${N.mvts.length} mouvements ?\nLes données actuelles de l'application seront remplacées.`)) { $('#imp-status').textContent = 'Import annulé.'; return; }
    S = N; save(); setSub(); showData(); $('#imp-status').textContent = `Import terminé : ${N.articles.length} articles, ${N.mvts.length} mouvements.`; toast('Classeur importé');
  } catch (err) { $('#imp-status').textContent = 'Erreur : ' + (err.message || err); }
  e.target.value = '';
});

/* ---------- Navigation ---------- */
function setSub() { $('#hdr-sub').textContent = [S.settings.mission, S.settings.projet, S.settings.annee].filter(Boolean).join(' · '); }
function go(v) {
  document.querySelectorAll('section.view').forEach(s => s.classList.toggle('on', s.id === v));
  document.querySelectorAll('#tabs button').forEach(b => b.classList.toggle('on', b.dataset.v === v));
  if (v === 'v-print') showPrintView(); else if (v === 'v-saisie') showSaisie(); else if (v === 'v-art') renderArts(); else if (v === 'v-data') showData();
  window.scrollTo(0, 0);
}
$('#tabs').addEventListener('click', e => { const b = e.target.closest('button'); if (b) go(b.dataset.v); });
setSub(); showPrintView();
if (document.fonts && document.fonts.ready) document.fonts.ready.then(fitPreview);
