/* Scrittoio app: storage, views, paragraph editor, references, Word export. */
{
const $ = (id) => document.getElementById(id);
const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const LIBS = {
  mammoth: 'https://cdn.jsdelivr.net/npm/mammoth@1.8.0/mammoth.browser.min.js',
  docx: 'https://cdn.jsdelivr.net/npm/docx@9.16.1/dist/index.iife.js',
  pdfMake: 'https://cdn.jsdelivr.net/npm/pdfmake@0.2.23/build/pdfmake.min.js'
};
const LOCAL = !!window.SCRITTOIO_LOCAL;
if (LOCAL) { LIBS.mammoth = 'lib/mammoth.browser.min.js'; LIBS.docx = 'lib/docx.iife.js'; LIBS.pdfMake = 'lib/pdfmake.min.js'; }
const libP = {};
function loadLib(name) {
  if (window[name]) return Promise.resolve(window[name]);
  if (!libP[name]) libP[name] = new Promise((res, rej) => {
    const s = document.createElement('script'); s.src = LIBS[name];
    s.onload = () => window[name] ? res(window[name]) : rej(new Error(name + ' did not load'));
    s.onerror = () => { delete libP[name]; rej(new Error('Could not load ' + name)); };
    document.body.appendChild(s);
  });
  return libP[name];
}

/* ---------------- state ---------------- */
const S = {
  mode: 'connecting', col: null, papers: [], refs: new Map(), paper: null, blocks: [], lastChunks: [],
  editing: null, undo: [], redo: [], readOnly: false, find: '', findIdx: -1, panel: null, refQ: '', sideTab: 'notes', prefs: null, activeCe: null, selMem: null
};
let downloadsP = null;
if (window.__DT_TEST) window.__DT_TEST.S = S;

/* ---------------- storage ---------------- */
const LS = {
  k: (id) => 'draftingtable:' + id,
  get(id) { try { return JSON.parse(localStorage.getItem(this.k(id))); } catch (e) { return null; } },
  set(id, v) { try { localStorage.setItem(this.k(id), JSON.stringify(v)); return true; } catch (e) { return false; } },
  del(id) { try { localStorage.removeItem(this.k(id)); } catch (e) { } },
  all() { const out = []; try { for (let i = 0; i < localStorage.length; i++) { const k = localStorage.key(i); if (k && k.startsWith('draftingtable:')) { const v = this.get(k.slice(14)); if (v) out.push(v); } } } catch (e) { } return out; }
};
const Store = {
  async init() {
    if (LOCAL) {
      try { await IDB.init(); S.mode = 'device'; }
      catch (e) { S.mode = 'none'; S.loadErr = 'This device would not let Scrittoio save (' + (e && (e.message || e.name) || 'error') + '). In Safari, private browsing blocks saving.'; }
      return;
    }
    let db = null, user = null, uid = null;
    if (window.claude && claude.use) {
      const t = new Promise(r => setTimeout(() => r(null), 15000));
      const got = await Promise.race([Promise.all([claude.use('db'), claude.use('user')]), t]).catch(() => null);
      if (got) { db = got[0]; user = got[1]; }
      if (user) try { uid = await user.id(); } catch (e) { uid = null; }
      downloadsP = claude.use('downloads').catch(() => null);
    }
    if (db && uid) { S.mode = 'cloud'; S.col = db.collection('data/users/' + uid); }
    else { try { localStorage.setItem('draftingtable:test', '1'); localStorage.removeItem('draftingtable:test'); S.mode = 'local'; } catch (e) { S.mode = 'none'; } }
  },
  async query(field, value) {
    if (S.mode === 'cloud') {
      let last;
      for (let a = 0; a < 3; a++) {
        try { const snap = await S.col.where(field, '==', value).get(); return { rows: snap.docs.map(d => Object.assign({}, d.data())), cached: snap.metadata.fromCache }; }
        catch (e) { last = e; await sleep(600 + 600 * a); }
      }
      throw last;
    }
    if (S.mode === 'device') return { rows: IDB.query(field, value), cached: false };
    if (S.mode === 'local') return { rows: LS.all().filter(r => r[field] === value), cached: false };
    return { rows: [], cached: false };
  },
  async write(id, data) {
    if (S.mode === 'cloud') { const ref = S.col.doc(id); return data === null ? ref.delete() : ref.set(data); }
    if (S.mode === 'device') return IDB.write(id, data);
    if (S.mode === 'local') { if (data === null) LS.del(id); else if (!LS.set(id, data)) throw { code: 'quota_exceeded', message: 'This browser has no room left to save.' }; }
  }
};
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const Q = new Map(); let qRunning = false; let saveErr = '';
function put(id, data) { Q.delete(id); Q.set(id, data); kick(); }
async function kick() {
  if (qRunning) return; qRunning = true; showSave();
  let tries = 0;
  while (Q.size) {
    const [id, data] = Q.entries().next().value;
    Q.delete(id);
    try { await Store.write(id, data); tries = 0; saveErr = ''; }
    catch (e) {
      const code = e && e.code;
      if ((code === 'unavailable' || code === 'resource_exhausted' || !code) && tries < 6) { if (!Q.has(id)) { const rest = [...Q]; Q.clear(); Q.set(id, data); rest.forEach(([k, v]) => Q.set(k, v)); } tries++; await sleep(500 * 2 ** tries); continue; }
      saveErr = code === 'quota_exceeded' ? 'Storage is full: ' + (e.message || '') : code === 'invalid_argument' ? 'A save was refused (the paper may be too large for one part).' : 'Saving stopped: ' + (e && e.message || 'unknown error');
      showSave();
    }
  }
  qRunning = false; showSave();
  if (LOCAL) driveSoon();
}
let saveTimer = null, pendingSave = false;
function showSave() {
  const el = $('save');
  el.classList.toggle('err', !!saveErr);
  if (saveErr) { el.textContent = saveErr; return; }
  if (S.mode === 'connecting') el.textContent = 'Connecting…';
  else if (pendingSave || qRunning || Q.size) el.textContent = 'Saving…';
  else el.textContent = S.mode === 'cloud' ? 'Saved' : S.mode === 'device' ? 'Saved on this device' : S.mode === 'local' ? 'Saved in this browser only' : 'Not saving';
}
window.addEventListener('beforeunload', (e) => { if (pendingSave || Q.size) { flushSave(); e.preventDefault(); e.returnValue = ''; } });

/* ---------------- helpers ---------------- */
const refsById = () => Object.fromEntries([...S.refs.values()].map(r => [r.id, r]));
const refsByKey = () => Object.fromEntries([...S.refs.values()].map(r => [r.key, r]));
const textBlocks = () => S.blocks.filter(b => b.t !== 'tbl');
function toast(msg, ms) { const t = $('toast'); t.textContent = msg; t.classList.remove('hide'); clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.add('hide'), ms || 3200); }
function fmtDate(ms) { if (!ms) return ''; const d = new Date(ms); return d.toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: 'numeric' }) + ', ' + d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' }); }
function blockWords(b) { return b.t === 'tbl' ? 0 : PE.words(b.text); }
function sfxMap() { const pr = PE.paperRefs(S.paper, S.blocks, refsByKey(), refsById()); return PE.yearSuffixes(pr.list); }


/* inline markup -> HTML for reading. ctx: {refs, style, sfx, n (running note number), inNote} */
function inlineHTML(text, ctx) {
  let h = ''; const nb = PE.isNB(ctx.style) && !ctx.inNote;
  const cstyle = PE.isNB(ctx.style) ? 'chicago' : ctx.style;
  const gs = PE.parseInline(text);
  for (const g of (nb ? PE.hugGroups(gs) : gs)) {
    if (g.t === 'text') { let s = esc(g.text); if (g.i) s = '<em>' + s + '</em>'; if (g.b) s = '<strong>' + s + '</strong>'; h += s; }
    else if (g.t === 'cite') {
      const bad = g.items.some(x => !ctx.refs[x.key]);
      if (nb) { ctx.n = (ctx.n || 0) + 1; h += '<sup class="fn nbc' + (bad ? ' bad' : '') + '" data-ni="' + ctx.n + '" title="' + esc(PE.formatCite(g.items, ctx.refs, 'chicago')) + '">' + ctx.n + '</sup>'; }
      else h += '<span class="cite' + (bad ? ' bad' : '') + '" title="' + esc(chipTitleCite(g.items, ctx.refs)) + '">' + esc(PE.formatCite(g.items, ctx.refs, cstyle, ctx.sfx)) + '</span>';
    }
    else if (g.t === 'note') {
      ctx.n = (ctx.n || 0) + 1;
      h += '<sup class="fn" data-ni="' + ctx.n + '" title="' + esc(PE.plain(g.text, ctx.refs, cstyle)) + '">' + ctx.n + '</sup>';
    }
  }
  return h;
}
function readCtx() { const p = S.paper; const refs = refsByKey(); return { refs, style: p.style, sfx: sfxMap(), n: 0, list: PE.noteList(S.blocks, refs, p.style) }; }
function notesListHTML(ctx) {
  const p = S.paper; const list = ctx.list || [];
  if (!list.length) return '';
  const word = PE.isNB(p.style) ? 'Notes' : p.notes === 'end' ? 'Endnotes' : 'Footnotes';
  return '<div class="fnlist" id="fnl"><h3>' + word + ' <button class="lnk" id="fnSide">Edit in the side bar</button></h3><ol>' + list.map((x, i) => '<li data-nli="' + i + '">' + inlineHTML(x.show, { refs: ctx.refs, style: p.style, sfx: ctx.sfx, inNote: true }) + '</li>').join('') + '</ol></div>';
}

/* ---------------- paper view ---------------- */
function renderPaper() {
  const p = S.paper; if (!p) return;
  document.title = (p.title || 'Untitled paper') + ' · Scrittoio';
  $('pTitle').textContent = p.title || 'Untitled paper';
  const refs = refsByKey(); const ctx = readCtx();
  let h = '';
  if (p.importNote) h += importReportHTML(p.importNote);
  if (S.readOnly) h += '<div class="note warn">Part of this paper did not load, so editing is paused to protect what is stored. Reload the page to try again.</div>';
  h += '<div class="titleblock" id="tb" title="Edit title, subtitle and author line"><h1>' + inlineHTML(p.title || 'Untitled paper', { refs, style: 'chicago' }) + '</h1>' + (p.subtitle ? '<div class="sub">' + esc(p.subtitle) + '</div>' : '') + (p.authorLine ? '<div class="au">' + esc(p.authorLine) + '</div>' : '') + '</div>';
  h += '<div id="blocks">' + S.blocks.map(b => blockHTML(b, ctx)).join('') + '</div>';
  h += '<div class="addend"><button id="bAddEnd">+ Add paragraph at the end</button></div>';
  h += notesListHTML(ctx);
  $('doc').innerHTML = h;
  renderOutline();
  if (S.editing) mountEditor();
  sideSoon(0);
}
function blockHTML(b, ctx) {
  const cls = 'blk t-' + b.t + (b.t === 'h' ? ' l' + (b.lvl || 1) : '') + (b.ord ? ' ord' : '') + (S.editing === b.id ? ' editing' : '');
  let body;
  if (b.t === 'tbl') body = '<table>' + b.rows.map(r => '<tr>' + r.map(c => '<td>' + inlineHTML(c, ctx) + '</td>').join('') + '</tr>').join('') + '</table>';
  else body = b.text ? inlineHTML(b.text, ctx) : '<span class="empty-p">Empty paragraph – click to write</span>';
  const check = b.t === 'h' ? '<span></span>' : '<button class="chk' + (b.ok ? ' on' : '') + '" data-chk="' + b.id + '" title="' + (b.ok ? 'Edited. Click to clear the tick' : 'Click to mark this paragraph as edited') + '" aria-pressed="' + !!b.ok + '"><span class="chkc"><svg class="tk" viewBox="0 0 16 16" aria-hidden="true" focusable="false"><path d="M3.5 8.4l3 3 6-6.6" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/></svg></span></button>';
  const style = b.t === 'li' ? ' style="--d:' + (b.lvl || 0) + '"' : '';
  return '<div class="' + cls + '" id="b-' + b.id + '" data-id="' + b.id + '"' + style + '>' + check +
    '<div class="body" data-edit="' + b.id + '" lang="' + esc(S.prefs.lang || 'en') + '">' + body + '</div>' +
    '<div class="acts"><button data-up="' + b.id + '" title="Move up" aria-label="Move up">↑</button><button data-down="' + b.id + '" title="Move down" aria-label="Move down">↓</button><button data-add="' + b.id + '" title="Add paragraph below" aria-label="Add paragraph below">+</button><button data-delb="' + b.id + '" title="Delete" aria-label="Delete">×</button></div></div>';
}
/* where in a reading paragraph was clicked, counted in text units */
function caretUnitsAt(body, x, y) {
  let node = null, off = 0;
  if (document.caretRangeFromPoint) { const r = document.caretRangeFromPoint(x, y); if (r) { node = r.startContainer; off = r.startOffset; } }
  else if (document.caretPositionFromPoint) { const p = document.caretPositionFromPoint(x, y); if (p) { node = p.offsetNode; off = p.offset; } }
  if (!node || !body.contains(node)) return null;
  try { return unitsTo(body, node, off); } catch (e) { return null; }
}

/* ---------------- home ---------------- */
async function loadAll() {
  try {
    const [p, r, pf] = await Promise.all([Store.query('kind', 'paper'), Store.query('kind', 'ref'), Store.query('kind', 'prefs').catch(() => ({ rows: [] }))]);
    S.papers = p.rows.sort((a, b) => (b.updated || 0) - (a.updated || 0));
    S.refs = new Map(r.rows.map(x => [x.id, stripKind(x)]));
    S.listCached = p.cached;
    const saved = pf.rows.find(x => x.id === 'prefs');
    if (saved) { const x = Object.assign({}, saved); delete x.kind; delete x.id; S.prefs = normPrefs(x); }
    else if (S.papers[0] && S.papers[0].font) { const q = S.papers[0]; S.prefs = normPrefs(Object.assign(defaultPrefs(q.font, q.size), { spacing: +q.spacing || 1.5, pageNumbers: q.pageNumbers !== false })); }
  } catch (e) {
    S.loadErr = 'Your papers could not be loaded just now (' + (e && (e.message || e.code) || 'error') + '). Reload the page to try again.';
  }
}
const stripKind = (x) => { const o = Object.assign({}, x); delete o.kind; return o; };
function renderHome() {
  document.title = 'Scrittoio';
  $('home').classList.remove('hide'); $('paper').classList.add('hide'); $('paperTools').classList.add('hide'); $('pTitle').textContent = '';
  closeDrawer(); closeThes(); $('side').classList.add('hide'); document.body.classList.remove('side-on');
  const sn = $('storeNote');
  sn.innerHTML = S.mode === 'device' ? '<div class="note">Your papers are saved on this device. Use <b>Back up everything</b> below to keep a copy in Google Drive, or to move your work to your other device.</div>'
    : S.mode === 'local' ? '<div class="note warn">Cloud saving is not available in this view, so papers are kept in this browser only. Open the page on claude.ai while signed in to keep them in your cloud space.</div>'
    : S.mode === 'none' ? '<div class="note warn">Saving is not available in this view. You can still edit and export, but nothing will be kept after you close the page.</div>' : '';
  if (S.loadErr) sn.innerHTML += '<div class="note warn">' + esc(S.loadErr) + '</div>';
  const el = $('papers');
  if (S.mode === 'connecting') { el.innerHTML = '<div class="empty">Loading your papers…</div>'; return; }
  if (!S.papers.length) { el.innerHTML = '<div class="empty">No papers yet. Upload a draft or start a blank paper.' + (S.listCached ? ' (The list may still be loading.)' : '') + '</div>'; return; }
  el.innerHTML = S.papers.map(p => {
    const pct = p.nblocks ? Math.round(100 * (p.nreviewed || 0) / p.nblocks) : 0;
    return '<div class="prow"><div><div class="t" data-open="' + esc(p.id) + '">' + esc(p.title || 'Untitled paper') + '</div>' +
      (p.subtitle ? '<div class="muted" style="font-family:var(--serif)">' + esc(p.subtitle) + '</div>' : '') +
      '<div class="m">' + (p.words || 0).toLocaleString() + ' words · ' + pct + '% of paragraphs edited · ' + esc(PE.STYLES[p.style] || '') + ' · last changed ' + esc(fmtDate(p.updated)) + '</div>' +
      '<div class="meter"><i style="width:' + pct + '%"></i></div></div>' +
      '<div style="display:flex;gap:6px"><button data-open="' + esc(p.id) + '">Open</button><button class="ghost danger" data-del="' + esc(p.id) + '">Delete</button></div></div>';
  }).join('');
}

/* ---------------- open / create / delete ---------------- */
async function openPaper(id) {
  const meta = S.papers.find(p => p.id === id);
  if (!meta) { location.hash = ''; renderHome(); return; }
  $('doc').innerHTML = '<p class="muted">Opening…</p>';
  showPaperShell();
  let rows;
  try { rows = (await Store.query('pid', id)).rows.filter(r => r.kind === 'body').sort((a, b) => a.i - b.i); }
  catch (e) { $('doc').innerHTML = '<div class="note warn">This paper could not be loaded just now. Reload the page to try again.</div>'; return; }
  S.readOnly = rows.length !== (meta.chunks || 0) || rows.some((r, i) => r.i !== i);
  S.paper = Object.assign({}, meta); delete S.paper.kind;
  S.blocks = rows.flatMap(r => r.blocks || []);
  S.lastChunks = rows.map(r => JSON.stringify(r.blocks));
  S.undo = []; S.redo = []; S.editing = null; S.find = ''; $('find').value = '';
  renderPaper();
  if (S.readOnly) toast('Part of this paper did not load, so editing is paused to protect it. Reload to try again.', 8000);
  restoreHot();
}
function showPaperShell() {
  $('home').classList.add('hide'); $('paper').classList.remove('hide'); $('paperTools').classList.remove('hide');
  const wide = !window.matchMedia || matchMedia('(min-width: 768px)').matches;
  if (S.prefs.side !== false && wide) { $('side').classList.remove('hide'); document.body.classList.add('side-on'); $('bSide').setAttribute('aria-pressed', 'true'); }
  else { $('side').classList.add('hide'); document.body.classList.remove('side-on'); $('bSide').setAttribute('aria-pressed', 'false'); }
  syncNav();
}
function newPaperMeta(extra) {
  return Object.assign({ id: PE.uid(), kind: 'paper', title: 'Untitled paper', subtitle: '', authorLine: '', style: S.prefs.defStyle || 'chicago', notes: 'foot', refIds: [], refHeading: PE.isNB(S.prefs.defStyle) ? 'Bibliography' : 'References', created: Date.now(), updated: Date.now(), chunks: 0, words: 0, nblocks: 0, nreviewed: 0 }, extra || {});
}
function createPaper(meta, blocks) {
  S.papers.unshift(meta);
  S.paper = Object.assign({}, meta); delete S.paper.kind;
  S.blocks = blocks; S.lastChunks = []; S.undo = []; S.redo = []; S.editing = null; S.readOnly = false;
  saveNow();
  location.hash = 'p-' + meta.id;
  showPaperShell(); renderPaper();
}
function newBlank() {
  const b1 = { id: PE.uid(), t: 'h', lvl: 1, text: 'Introduction' }, b2 = { id: PE.uid(), t: 'p', text: '' };
  createPaper(newPaperMeta(), [b1, b2]);
  startEdit(b2.id);
}
async function deletePaper(id) {
  const p = S.papers.find(x => x.id === id); if (!p) return;
  const ok = await confirmBox('Delete “' + (p.title || 'Untitled paper') + '”?', 'The paper and its text are removed from your cloud space. References stay in your library.', 'Delete paper');
  if (!ok) return;
  for (let i = 0; i < (p.chunks || 0) + 2; i++) put('body-' + id + '-' + i, null);
  put('paper-' + id, null); drvNoteDeleted('papers', id);
  S.papers = S.papers.filter(x => x.id !== id);
  if (S.paper && S.paper.id === id) { S.paper = null; location.hash = ''; }
  renderHome();
}

/* ---------------- saving ---------------- */
function scheduleSave() {
  if (S.readOnly || !S.paper) return;
  pendingSave = true; showSave();
  clearTimeout(saveTimer); saveTimer = setTimeout(saveNow, 1200);
  updateOutlineSoon();
}
function flushSave() { if (pendingSave) { clearTimeout(saveTimer); saveNow(); } }
const enc = new TextEncoder();
function saveNow() {
  pendingSave = false;
  if (S.readOnly || !S.paper || S.mode === 'none') { showSave(); return; }
  const p = S.paper, chunks = []; let cur = [], size = 0;
  for (const b of S.blocks) {
    const n = enc.encode(JSON.stringify(b)).length + 1;
    if (cur.length && size + n > 180000) { chunks.push(cur); cur = []; size = 0; }
    cur.push(b); size += n;
  }
  if (cur.length || !chunks.length) chunks.push(cur);
  chunks.forEach((c, i) => { const j = JSON.stringify(c); if (S.lastChunks[i] !== j) { put('body-' + p.id + '-' + i, { kind: 'body', pid: p.id, i, blocks: c }); S.lastChunks[i] = j; } });
  for (let i = chunks.length; i < S.lastChunks.length; i++) put('body-' + p.id + '-' + i, null);
  S.lastChunks.length = chunks.length;
  const tb = textBlocks();
  Object.assign(p, { chunks: chunks.length, updated: Date.now(), words: S.blocks.reduce((a, b) => a + blockWords(b), 0), nblocks: tb.filter(b => b.t !== 'h').length, nreviewed: tb.filter(b => b.t !== 'h' && b.ok).length });
  const meta = Object.assign({ kind: 'paper' }, p);
  put('paper-' + p.id, meta);
  const i = S.papers.findIndex(x => x.id === p.id); if (i >= 0) S.papers[i] = meta;
  showSave();
}
function saveRef(r) { r.updated = Date.now(); S.refs.set(r.id, r); put('ref-' + r.id, Object.assign({ kind: 'ref' }, r)); }
function setPaper(changes) { Object.assign(S.paper, changes); scheduleSave(); }

/* ---------------- undo ---------------- */
function pushUndo() { S.undo.push(JSON.stringify(S.blocks)); if (S.undo.length > 80) S.undo.shift(); S.redo = []; $('bUndo').disabled = false; }
function undo() {
  if (!S.undo.length || S.readOnly) return;
  closeThes(); S.redo.push(JSON.stringify(S.blocks)); S.blocks = JSON.parse(S.undo.pop()); S.editing = null; S.activeCe = null;
  $('bUndo').disabled = !S.undo.length; renderPaper(); scheduleSave(); toast('Undone');
}
function redo() {
  if (!S.redo.length || S.readOnly) return;
  closeThes(); S.undo.push(JSON.stringify(S.blocks)); S.blocks = JSON.parse(S.redo.pop()); S.editing = null; S.activeCe = null;
  $('bUndo').disabled = false; renderPaper(); scheduleSave();
}


function importReportHTML(n) {
  const li = [];
  li.push(n.headings + ' headings ' + (n.guessed ? '(' + n.guessed + ' recognised from numbering, bold or section names)' : '(from Word heading styles)'));
  li.push(n.paras + ' paragraphs' + (n.notes ? ', ' + n.notes + ' footnotes' : '') + (n.tables ? ', ' + n.tables + ' table' + (n.tables > 1 ? 's' : '') : ''));
  if (n.refEntries) li.push('Reference list “' + esc(n.refHeading) + '”: ' + n.refEntries + ' entries (' + n.newRefs + ' added to your library' + (n.reused ? ', ' + n.reused + ' already there' : '') + '). It is rebuilt automatically on export.');
  else li.push('No reference list found. Add references from the References panel.');
  li.push(n.linked + ' in-text citations linked to references' + (n.unmatched && n.unmatched.length ? '; ' + n.unmatched.length + ' left as typed: ' + n.unmatched.slice(0, 6).map(esc).join(', ') + (n.unmatched.length > 6 ? '…' : '') : ''));
  if (n.images) li.push(n.images + ' image' + (n.images > 1 ? 's' : '') + ' not imported; a placeholder marks where each one was.');
  return '<div class="report"><button class="ghost x" id="bDismiss">Dismiss</button><b>Imported from ' + esc(n.file) + '</b><ul>' + li.map(x => '<li>' + x + '</li>').join('') + '</ul></div>';
}

/* outline */
let outlineT = null;
function updateOutlineSoon() { clearTimeout(outlineT); outlineT = setTimeout(renderOutline, 400); }
function renderOutline() {
  const bl = S.blocks;
  let cur = { name: 'Opening', lvl: 1, id: bl[0] && bl[0].id, words: 0, n: 0, ok: 0, start: true, qs: [] };
  const secs = [cur];
  let intro = null;
  for (const b of bl) {
    if (b.t === 'h') { cur = { name: PE.plain(b.text) || 'Untitled heading', lvl: b.lvl || 1, id: b.id, words: 0, n: 0, ok: 0, qs: [] }; secs.push(cur); intro = null; continue; }
    if (b.t === 'tbl') continue;
    cur.words += blockWords(b); cur.n++; if (b.ok) cur.ok++;
    // a block quotation sits under the paragraph that introduces it
    if (b.t === 'q') {
      const g = cur.qs[cur.qs.length - 1];
      if (g && g.intro === (intro && intro.id)) g.quotes.push(b); else cur.qs.push({ intro: intro && intro.id, introB: intro, quotes: [b] });
    } else intro = b;
  }
  if (!secs[0].n) secs.shift();
  for (let i = secs.length - 1; i >= 0; i--) { secs[i].tw = secs[i].words; secs[i].tn = secs[i].n; secs[i].tok = secs[i].ok; }
  for (let i = 0; i < secs.length; i++) for (let j = i + 1; j < secs.length && secs[j].lvl > secs[i].lvl && !secs[i].start; j++) { secs[i].tw += secs[j].words; secs[i].tn += secs[j].n; secs[i].tok += secs[j].ok; }
  const tw = bl.reduce((a, b) => a + blockWords(b), 0), tn = bl.filter(b => b.t !== 'h' && b.t !== 'tbl').length, tok = bl.filter(b => b.t !== 'h' && b.t !== 'tbl' && b.ok).length;
  const words = (b, n) => { const w = PE.plain(b.text).trim().split(/\s+/).filter(Boolean); return w.slice(0, n).join(' ') + (w.length > n ? '…' : ''); };
  const pad = (lvl) => ' style="padding-left:' + (8 + 12 * Math.min(5, lvl)) + 'px"';
  $('outline').innerHTML = '<h3>Outline</h3>' + secs.map(s => '<button class="oi l' + Math.min(4, s.lvl) + '" data-go="' + esc(s.id) + '"><span class="n">' + esc(s.name) + '</span><span class="c' + (s.tn && s.tok === s.tn ? ' done' : '') + '">' + s.tw + 'w · ' + s.tok + '/' + s.tn + '</span></button>' +
    s.qs.map(g => (g.introB ? '<button class="oi op" data-go="' + esc(g.introB.id) + '"' + pad(s.lvl) + '><span class="n">' + esc(words(g.introB, 7) || 'Paragraph') + '</span></button>' : '') +
      g.quotes.map(q => '<button class="oi oq" data-go="' + esc(q.id) + '"' + pad(s.lvl + (g.introB ? 1 : 0)) + '><span class="n">“' + esc(words(q, 6)) + '”</span><span class="c">quote</span></button>').join('')).join('')).join('') +
    '<div class="ototal">' + tw.toLocaleString() + ' words in total, ' + tok + ' of ' + tn + ' paragraphs marked as edited.<br>Each line shows the words, and the paragraphs marked as edited, in that section. Block quotations are listed under the paragraph that introduces them.</div>';
}
function goTo(id) {
  const el = $('b-' + id); if (!el) return;
  el.scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'center' });
  el.classList.remove('flash'); void el.offsetWidth; el.classList.add('flash');
  $('outline').classList.remove('open');
}


/* ---------------- rich text fields ----------------
   Every editable text (a paragraph, a table cell, a note in the side bar) is a contenteditable field
   that shows formatting as it will print. Formatting, splits and inserts go through PE units, so they
   behave the same in Chrome and Safari; plain typing is left to the browser and read back on input. */
const ZW = '\u200B';
const isChip = (n) => n && n.nodeType === 1 && (n.hasAttribute('data-c') || n.hasAttribute('data-n') || (n.classList && (n.classList.contains('cite') || n.classList.contains('fn'))));
function chipTitleCite(items, refs) {
  return items.map(x => { const r = refs[x.key]; return r ? PE.plain(PE.formatRef(r, 'chicago')) : '@' + x.key + ' is not in your library'; }).join('\n');
}
/* HTML for a field being edited. ctx: {refs, style, sfx, nb, n0 = notes before this field, noteCites = cites as numbers} */
function editHTML(markup, ctx) {
  const gs = PE.parseInline(markup); let h = ''; let n = ctx.n0 || 0;
  gs.forEach((g, k) => {
    if (g.t === 'text') { let s = esc(g.text); if (g.i) s = '<i>' + s + '</i>'; if (g.b) s = '<b>' + s + '</b>'; h += s; return; }
    if (k === 0 || gs[k - 1].t !== 'text') h += ZW;
    if (g.t === 'cite') {
      const raw = PE.citeMarkup(g.items); const bad = g.items.some(x => !ctx.refs[x.key]);
      if (ctx.nb) h += '<sup class="fn chip nbc' + (bad ? ' bad' : '') + '" contenteditable="false" data-c="' + esc(raw) + '" title="' + esc('Citation: ' + PE.formatCite(g.items, ctx.refs, 'chicago') + '. Click to edit it in the side bar.') + '">' + (++n) + '</sup>';
      else h += '<span class="cite chip' + (bad ? ' bad' : '') + '" contenteditable="false" data-c="' + esc(raw) + '" title="' + esc(chipTitleCite(g.items, ctx.refs) + '\nClick to edit this citation in the side bar.') + '">' + esc(PE.formatCite(g.items, ctx.refs, ctx.style, ctx.sfx)) + '</span>';
    } else h += '<sup class="fn chip" contenteditable="false" data-n="' + esc(g.text) + '" title="' + esc(PE.plain(g.text, ctx.refs, ctx.style) || 'Empty note') + '">' + (++n) + '</sup>';
  });
  if (gs.length && gs[gs.length - 1].t !== 'text') h += ZW;
  return h;
}
/* DOM -> segments. With paras, block elements and line breaks become paragraph breaks (for pasting). */
function domSegs(node, st, segs, paras) {
  for (const n of Array.from(node.childNodes)) {
    if (n.nodeType === 3) { const t = n.nodeValue.replace(/\u200B/g, '').replace(/\u00A0/g, ' '); if (t) segs.push({ text: t, b: st.b, i: st.i }); continue; }
    if (n.nodeType !== 1) continue;
    if (n.hasAttribute('data-c')) { segs.push({ raw: n.getAttribute('data-c') }); continue; }
    if (n.hasAttribute('data-n')) { if (!paras) segs.push({ raw: '^[' + n.getAttribute('data-n') + ']' }); continue; }
    const tag = n.tagName;
    if (tag === 'BR') { segs.push(paras ? { brk: true } : { text: ' ', b: st.b, i: st.i }); continue; }
    if (/^(STYLE|SCRIPT|META|LINK|TITLE|HEAD|TEMPLATE|svg|SVG|IMG|BUTTON|INPUT|SELECT|TEXTAREA)$/.test(tag)) continue;
    const ns = { b: st.b, i: st.i };
    if (tag === 'B' || tag === 'STRONG') ns.b = true;
    if (tag === 'I' || tag === 'EM' || tag === 'CITE') ns.i = true;
    const sty = n.getAttribute('style') || '';
    const fw = sty.match(/font-weight\s*:\s*([a-z0-9]+)/i); if (fw) ns.b = /bold/i.test(fw[1]) || +fw[1] >= 600;
    const fs = sty.match(/font-style\s*:\s*([a-z]+)/i); if (fs) ns.i = /italic|oblique/i.test(fs[1]);
    const block = /^(DIV|P|LI|H[1-6]|TR|BLOCKQUOTE|TABLE|UL|OL|SECTION|ARTICLE|PRE)$/.test(tag);
    if (block) segs.push(paras ? { brk: true } : { text: ' ', b: false, i: false });
    domSegs(n, ns, segs, paras);
    if (block) segs.push(paras ? { brk: true } : { text: ' ', b: false, i: false });
    if (tag === 'TD' || tag === 'TH') segs.push({ text: ' ', b: false, i: false });
  }
  return segs;
}
const ceRead = (el) => PE.segsToMarkup(domSegs(el, { b: false, i: false }, []));
/* visit each unit of a field's DOM in order, collapsing white space as stored markup does */
function walkUnits(el, visit) {
  let prevWs = true;
  const rec = (node) => {
    const kids = node.childNodes;
    for (let ci = 0; ci < kids.length; ci++) {
      const n = kids[ci];
      if (n.nodeType === 3) {
        const v = n.nodeValue;
        for (let i = 0; i < v.length; i++) {
          const c = v[i]; if (c === ZW) continue;
          const ws = c === ' ' || c === '\u00A0' || c === '\n' || c === '\t' || c === '\r';
          if (ws) { if (prevWs) continue; prevWs = true; } else prevWs = false;
          if (visit('ch', n, i) === false) return false;
        }
      } else if (n.nodeType === 1) {
        if (isChip(n)) { prevWs = false; if (visit('chip', n, ci) === false) return false; }
        else if (n.tagName === 'BR') { if (!prevWs) { prevWs = true; if (visit('br', n, ci) === false) return false; } }
        else if (n.classList && n.classList.contains('empty-p')) continue;
        else if (rec(n) === false) return false;
      }
    }
  };
  rec(el);
}
function unitsTo(el, node, off) {
  const br = document.createRange(); br.setStart(node, off); br.collapse(true);
  let n = 0;
  walkUnits(el, (kind, nd, i) => {
    const after = kind === 'ch' ? [nd, i + 1] : [nd.parentNode, i + 1];
    let c; try { c = br.comparePoint(after[0], after[1]); } catch (e) { c = 1; }
    if (c <= 0) { n++; return true; }
    return false;
  });
  return n;
}
function afterChip(chip) {
  const nx = chip.nextSibling;
  if (nx && nx.nodeType === 3 && nx.nodeValue[0] === ZW) return { node: nx, off: 1 };
  return { node: chip.parentNode, off: Array.prototype.indexOf.call(chip.parentNode.childNodes, chip) + 1 };
}
function posOf(el, k) {
  let cnt = 0, res = null, last = null;
  walkUnits(el, (kind, nd, i) => {
    if (cnt === k) {
      if (last && last.kind === 'ch') res = { node: last.nd, off: last.i + 1 };
      else if (last && last.kind === 'chip') res = afterChip(last.nd);
      else res = kind === 'ch' ? { node: nd, off: i } : { node: nd.parentNode, off: i };
      return false;
    }
    cnt++; last = { kind, nd, i }; return true;
  });
  if (res) return res;
  if (last) return last.kind === 'ch' ? { node: last.nd, off: last.i + 1 } : last.kind === 'chip' ? afterChip(last.nd) : { node: last.nd.parentNode, off: last.i + 1 };
  return { node: el, off: el.childNodes.length };
}
function ceGetSel(el) {
  const sel = window.getSelection && window.getSelection(); if (!sel || !sel.rangeCount) return null;
  const r = sel.getRangeAt(0);
  if (!el.contains(r.startContainer) || !el.contains(r.endContainer)) return null;
  const a = unitsTo(el, r.startContainer, r.startOffset), z = r.collapsed ? a : unitsTo(el, r.endContainer, r.endOffset);
  return [Math.min(a, z), Math.max(a, z)];
}
function ceSetSel(el, a, z) {
  const sel = window.getSelection && window.getSelection(); if (!sel) return;
  const p = posOf(el, a), q = z == null || z === a ? p : posOf(el, z);
  const r = document.createRange();
  try { r.setStart(p.node, p.off); r.setEnd(q.node, q.off); } catch (e) { r.selectNodeContents(el); r.collapse(false); }
  sel.removeAllRanges(); sel.addRange(r);
}
function ceRender(el, markup) { el.innerHTML = editHTML(markup, el._f.ctx()); }
function ceModel(el) {
  const u = PE.toUnits(ceRead(el));
  const s = (S.selMem && S.selMem.el === el ? S.selMem.s : null) || ceGetSel(el) || [u.length, u.length];
  return { u, a: Math.min(s[0], u.length), z: Math.min(s[1], u.length) };
}
function snap(el) { el._hist = el._hist || []; el._hist.push({ m: ceRead(el), s: ceGetSel(el) }); if (el._hist.length > 100) el._hist.shift(); el._fut = []; el._snapAt = Date.now(); }
function ceApply(el, u, a, z, noSnap) {
  if (!noSnap) snap(el);
  const m = PE.fromUnits(u);
  ceRender(el, m); el._f.commit(m);
  if (document.activeElement !== el) el.focus();
  ceSetSel(el, a, z == null ? a : z);
  el._pend = null; syncTools();
}
function ceUndo(el, redo) {
  const from = redo ? el._fut : el._hist, to = redo ? (el._hist = el._hist || []) : (el._fut = el._fut || []);
  if (!from || !from.length) { toast(redo ? 'Nothing to redo in this paragraph.' : 'Nothing more to undo in this paragraph. Press Done, then Undo, to undo earlier changes.'); return; }
  to.push({ m: ceRead(el), s: ceGetSel(el) });
  const st = from.pop();
  ceRender(el, st.m); el._f.commit(st.m); el.focus();
  if (st.s) ceSetSel(el, st.s[0], st.s[1]);
}
/* bold / italic / normal on the selection; with no selection it applies to what you type next */
function fmtAt(u, a) { const x = u[a - 1] && u[a - 1].raw == null ? u[a - 1] : u[a] && u[a].raw == null ? u[a] : null; return { b: !!(x && x.b), i: !!(x && x.i) }; }
function ceFmt(el, prop) {
  if (!el) return;
  const { u, a, z } = ceModel(el);
  if (a === z) {
    const cur = el._pend || fmtAt(u, a);
    el._pend = prop === 'n' ? { b: false, i: false } : Object.assign({}, cur, { [prop]: !cur[prop] }); el._pendAt = a;
    syncTools(); return;
  }
  let v = u;
  if (prop === 'n') { v = PE.setFmt(v, a, z, 'b', false); v = PE.setFmt(v, a, z, 'i', false); }
  else v = PE.setFmt(v, a, z, prop, 'toggle');
  ceApply(el, v, a, z);
}
function ceInsertUnits(el, ins, opt) {
  const { u, a, z } = ceModel(el);
  const v = u.slice(0, a);
  if (opt && opt.space && v.length && !/[\s(\[“‘—–\/-]/.test(v[v.length - 1].ch || 'x')) ins = [{ ch: ' ', b: false, i: false }].concat(ins);
  const rest = u.slice(z);
  if (opt && opt.space && rest.length && rest[0].raw == null && /[\p{L}\p{N}]/u.test(rest[0].ch)) ins = ins.concat([{ ch: ' ', b: false, i: false }]);
  const out = v.concat(ins, rest);
  const caret = v.length + ins.length - (opt && opt.space && rest.length && rest[0].raw == null && /[\p{L}\p{N}]/u.test(rest[0].ch) ? 1 : 0);
  ceApply(el, out, caret);
  return { at: v.length, caret };
}
const textUnits = (s, f) => Array.from(s).map(ch => ({ ch, b: !!(f && f.b), i: !!(f && f.i) }));

/* ---------------- block editing ---------------- */
const TYPES = [['p', 'Paragraph'], ['h1', 'Heading 1'], ['h2', 'Heading 2'], ['h3', 'Heading 3'], ['h4', 'Heading 4'], ['q', 'Block quote'], ['li', 'Bullet item'], ['ol', 'Numbered item'], ['fig', 'Image placeholder']];
const typeOf = (b) => b.t === 'h' ? 'h' + (b.lvl || 1) : b.t === 'li' ? (b.ord ? 'ol' : 'li') : b.t;
function setType(b, v) {
  if (/^h\d$/.test(v)) { b.t = 'h'; b.lvl = +v[1]; delete b.ord; delete b.ok; }
  else if (v === 'li' || v === 'ol') { const was = b.t === 'li'; b.t = 'li'; b.ord = v === 'ol'; b.lvl = was ? (b.lvl || 0) : 0; }
  else { b.t = v; delete b.lvl; delete b.ord; }
}
const findB = (id) => S.blocks.findIndex(b => b.id === id);
const blk = (id) => S.blocks[findB(id)];
/* notes (and, in notes-bibliography style, citations) that come before a field, for numbering */
function notesBefore(bid, r, c) {
  const nb = PE.isNB(S.paper.style); let n = 0;
  for (const f of PE.fields(S.blocks)) {
    if (f.b.id === bid && (r == null || (f.r === r && f.c === c))) break;
    for (const g of PE.parseInline(f.text)) if (g.t === 'note' || (nb && g.t === 'cite')) n++;
  }
  return n;
}
function fieldCtx(bid, r, c) { const st = S.paper.style; return { refs: refsByKey(), style: st, sfx: sfxMap(), nb: PE.isNB(st), n0: bid ? notesBefore(bid, r, c) : 0 }; }
function startEdit(id, caret) {
  if (S.readOnly) return;
  if (S.editing && S.editing !== id) finishEdit(true);
  const b = blk(id); if (!b) return;
  if (S.editing !== id) pushUndo();
  S.editing = id; S.caret = caret;
  rerenderBlock(id); mountEditor();
  sideSoon(0);
}
function rerenderBlock(id) {
  const el = $('b-' + id); const b = blk(id);
  if (!el || !b) { renderPaper(); return; }
  const ctx = readCtx();
  const order = findB(id);
  ctx.n = ctx.list.filter(x => findB(x.bid) < order).length;
  const tmp = document.createElement('div'); tmp.innerHTML = blockHTML(b, ctx);
  el.replaceWith(tmp.firstChild);
}
function toolsHTML(b) {
  const isT = b.t === 'tbl';
  const sel = isT ? '<span class="small muted">Table</span>' : '<select id="edType" aria-label="Paragraph type">' + TYPES.map(([v, n]) => '<option value="' + v + '"' + (typeOf(b) === v ? ' selected' : '') + '>' + n + '</option>').join('') + '</select>';
  const mac = /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent || '');
  const k = mac ? '⌘' : 'Ctrl+';
  return '<div class="tools" role="toolbar" aria-label="Formatting">' + sel + '<span class="sep"></span>' +
    '<button data-fmt="b" id="tbB" title="Bold (' + k + 'B)" aria-pressed="false"><strong>B</strong></button><button data-fmt="i" id="tbI" title="Italic (' + k + 'I)" aria-pressed="false"><em>I</em></button><button data-fmt="n" title="Normal text: remove bold and italic">Normal</button><span class="sep"></span>' +
    '<button id="edNote" title="Add a footnote at the cursor">Footnote</button><button id="edCite" title="Insert a citation (' + k + 'K)">Cite</button><button id="edThes" title="Synonyms for the selected word, or the word at the cursor (Shift+F7)">Synonyms</button><span class="sep"></span>' +
    (isT ? '<button data-tbl="row+">+ Row</button><button data-tbl="col+">+ Column</button><button data-tbl="row-">− Row</button><button data-tbl="col-">− Column</button>'
      : '<button id="edSplit" title="Split at the cursor (Enter)">Split</button><button id="edMerge" title="Join with the paragraph above">Join above</button>') +
    (b.t !== 'h' ? okBtnHTML(b) : '') +
    '<span class="sep"></span><button id="edPrev" title="Previous paragraph (Alt+↑)">↑ Prev</button><button id="edNext" title="Next paragraph (Alt+↓)">Next ↓</button><button class="primary" id="edDone" title="Done (Esc)">Done</button></div>';
}
function mountEditor() {
  const id = S.editing; const el = $('b-' + id); const b = blk(id);
  if (!el || !b) { S.editing = null; return; }
  el.classList.add('editing');
  const body = el.querySelector('.body');
  const lang = esc(S.prefs.lang || 'en');
  if (b.t === 'tbl') {
    const ncol = Math.max(1, ...b.rows.map(r => r.length));
    body.outerHTML = '<div class="ed" id="ed">' + toolsHTML(b) + '<table class="tedit" id="edT"><tbody>' + b.rows.map((r, ri) => '<tr>' + Array.from({ length: ncol }, (_, ci) => '<td><div class="ce cell" contenteditable="true" spellcheck="true" lang="' + lang + '" data-r="' + ri + '" data-c="' + ci + '" role="textbox" aria-label="Row ' + (ri + 1) + ', column ' + (ci + 1) + '"></div></td>').join('') + '</tr>').join('') + '</tbody></table>' +
      '<div class="hint">Click a cell to edit it · Tab moves to the next cell · Esc finishes · Right-click a word for synonyms</div></div>';
    el.querySelectorAll('.ce.cell').forEach(c => {
      const r = +c.dataset.r, ci = +c.dataset.c;
      c._f = { kind: 'cell', bid: id, r, c: ci, notes: true, ctx: () => fieldCtx(id, r, ci), commit: (m) => { const bb = blk(id); if (!bb) return; while (bb.rows[r].length <= ci) bb.rows[r].push(''); bb.rows[r][ci] = m; scheduleSave(); sideSoon(); } };
      ceRender(c, b.rows[r][ci] || '');
    });
    const first = el.querySelector('.ce.cell'); if (first) { first.focus(); ceSetSel(first, 0); S.activeCe = first; }
    S.caret = null; return;
  }
  body.outerHTML = '<div class="ed" id="ed">' + toolsHTML(b) +
    '<div class="ce body" id="edCE" contenteditable="true" spellcheck="true" lang="' + lang + '" role="textbox" aria-multiline="true" aria-label="Paragraph text"></div>' +
    '<div class="hint">Enter splits the paragraph · Esc finishes · Alt+↓ next paragraph · Right-click a word for synonyms (Shift+right-click for the browser’s own menu)</div></div>';
  const ce = $('edCE');
  ce._f = { kind: 'para', bid: id, notes: true, ctx: () => fieldCtx(id), commit: (m) => { const bb = blk(id); if (!bb) return; const before = (bb.text.match(/\^\[|\[-?@/g) || []).length; bb.text = m; scheduleSave(); if ((m.match(/\^\[|\[-?@/g) || []).length !== before) sideSoon(); else sideSoon(600); } };
  ceRender(ce, b.text);
  ce.focus(); S.activeCe = ce;
  const n = PE.toUnits(b.text).length;
  ceSetSel(ce, S.caret == null ? n : Math.min(S.caret, n)); S.caret = null;
  syncTools();
}
function curEditCe() { const a = S.activeCe; if (a && document.body.contains(a)) return a; return $('edCE'); }
function finishEdit(silent) {
  closeThes();
  const i = findB(S.editing); const id = S.editing; S.editing = null; S.activeCe = null;
  if (i < 0) { if (!silent) renderPaper(); return; }
  const b = S.blocks[i];
  if (b.t !== 'tbl') b.text = (b.text || '').trim();
  if (b.t === 'p' && !b.text && S.blocks.length > 1) { S.blocks.splice(i, 1); scheduleSave(); if (!silent) renderPaper(); else { const el = $('b-' + id); if (el) el.remove(); } sideSoon(0); return; }
  scheduleSave();
  if (silent) rerenderBlock(id); else renderPaper();
  sideSoon(0);
}
function moveEdit(dir) {
  const i = findB(S.editing); if (i < 0) return;
  const target = S.blocks[i + dir];
  finishEdit(true);
  if (target) { startEdit(target.id, dir < 0 ? 1e9 : 0); const e = $('b-' + target.id); if (e) e.scrollIntoView({ block: 'nearest' }); }
  else renderPaper();
}
function splitAt() {
  const ce = $('edCE'); const i = findB(S.editing); const b = S.blocks[i]; if (!b || !ce) return;
  const { u, a, z } = ceModel(ce);
  b.text = PE.fromUnits(u.slice(0, a));
  const nb = { id: PE.uid(), t: b.t === 'h' ? 'p' : b.t, text: PE.fromUnits(u.slice(z)) };
  if (b.t === 'li') { nb.ord = b.ord; nb.lvl = b.lvl; }
  S.blocks.splice(i + 1, 0, nb);
  S.editing = null; scheduleSave(); renderPaper();
  startEdit(nb.id, 0); S.undo.pop();
}
function mergeUp() {
  const i = findB(S.editing); if (i <= 0) { toast('There is no paragraph above to join.'); return; }
  const b = S.blocks[i], prev = S.blocks[i - 1];
  if (prev.t === 'tbl') { toast('A paragraph can’t be joined to a table.'); return; }
  const ce = $('edCE'); if (ce) b.text = ceRead(ce);
  const caret = PE.toUnits(prev.text).length + (prev.text && b.text ? 1 : 0);
  prev.text = [prev.text, b.text].filter(Boolean).join(' ');
  S.blocks.splice(i, 1); S.editing = null; scheduleSave(); renderPaper();
  startEdit(prev.id, caret); S.undo.pop();
}
function mergeDown() {
  const i = findB(S.editing); const b = S.blocks[i], next = S.blocks[i + 1];
  if (!next || next.t === 'tbl') return;
  const ce = $('edCE'); if (ce) b.text = ceRead(ce);
  const caret = PE.toUnits(b.text).length;
  b.text = [b.text, next.text].filter(Boolean).join(' ');
  S.blocks.splice(i + 1, 1); S.editing = null; scheduleSave(); renderPaper();
  startEdit(b.id, caret); S.undo.pop();
}
function insertNote() {
  const el = curEditCe(); if (!el || !el._f.notes) { toast('Click in the paragraph where the note should go.'); return; }
  const { u, a, z } = ceModel(el);
  const sel = PE.fromUnits(u.slice(a, z).filter(x => x.raw == null || x.cite));
  const ins = [{ raw: '^[' + sel + ']', note: sel }];
  const { at } = ceInsertUnits(el, ins);
  const nk = u.slice(0, a).filter(x => x.note != null).length;
  void at;
  openSide('notes', { bid: el._f.bid, r: el._f.r, c: el._f.c, nk });
}
function tableOp(op) {
  const b = blk(S.editing); if (!b || b.t !== 'tbl') return;
  const a = S.activeCe && S.activeCe._f && S.activeCe._f.kind === 'cell' ? S.activeCe._f : { r: b.rows.length - 1, c: 0 };
  const ncol = Math.max(1, ...b.rows.map(r => r.length));
  b.rows = b.rows.map(r => Array.from({ length: ncol }, (_, i) => r[i] || ''));
  if (op === 'row+') b.rows.splice(a.r + 1, 0, Array(ncol).fill(''));
  else if (op === 'col+') b.rows.forEach(r => r.splice(a.c + 1, 0, ''));
  else if (op === 'row-') { if (b.rows.length > 1) b.rows.splice(a.r, 1); else return toast('A table needs at least one row.'); }
  else if (op === 'col-') { if (ncol > 1) b.rows.forEach(r => r.splice(a.c, 1)); else return toast('A table needs at least one column.'); }
  scheduleSave(); rerenderBlock(b.id); mountEditor();
}
function syncTools() {
  const el = curEditCe(); const bB = $('tbB'), bI = $('tbI'); if (!el || !bB) return;
  let f;
  if (el._pend) f = el._pend;
  else { const s = ceGetSel(el); if (!s) return; const u = PE.toUnits(ceRead(el)); if (s[0] === s[1]) f = fmtAt(u, s[0]); else { const t = u.slice(s[0], s[1]).filter(x => x.raw == null && /\S/.test(x.ch)); f = { b: t.length && t.every(x => x.b), i: t.length && t.every(x => x.i) }; } }
  bB.setAttribute('aria-pressed', !!f.b); bI.setAttribute('aria-pressed', !!f.i);
}
function okBtnHTML(b) {
  return '<button id="edOk" class="okb' + (b.ok ? ' on' : '') + '" aria-pressed="' + !!b.ok + '" title="' + (b.ok ? 'Marked as edited. Click to clear the tick' : 'Mark this paragraph as edited') + '"><span class="okc" aria-hidden="true"><svg class="tk" viewBox="0 0 16 16" aria-hidden="true" focusable="false"><path d="M3.5 8.4l3 3 6-6.6" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/></svg></span><span class="okl">' + (b.ok ? 'Edited' : 'Mark as edited') + '</span></button>';
}
function toggleOk(id) {
  const b = blk(id); if (!b || S.readOnly) return;
  b.ok = !b.ok; scheduleSave();
  if (S.editing === id) {
    const bt = $('edOk');
    if (bt) {
      bt.classList.toggle('on', !!b.ok); bt.setAttribute('aria-pressed', !!b.ok);
      bt.title = b.ok ? 'Marked as edited. Click to clear the tick' : 'Mark this paragraph as edited';
      const lb = bt.querySelector('.okl'); if (lb) lb.textContent = b.ok ? 'Edited' : 'Mark as edited';
    }
    const el = $('b-' + id), c = el && el.querySelector('.chk');
    if (c) { c.classList.toggle('on', !!b.ok); c.setAttribute('aria-pressed', !!b.ok); c.title = b.ok ? 'Edited. Click to clear the tick' : 'Click to mark this paragraph as edited'; }
  } else rerenderBlock(id);
  if (typeof renderOutline === 'function') renderOutline();
}
function moveBlock(id, dir) {
  const i = findB(id), j = i + dir; if (i < 0 || j < 0 || j >= S.blocks.length || S.readOnly) return;
  pushUndo(); const t = S.blocks[i]; S.blocks[i] = S.blocks[j]; S.blocks[j] = t; scheduleSave(); renderPaper(); goTo(id);
}
function addAfter(id) {
  if (S.readOnly) return;
  const i = id ? findB(id) : S.blocks.length - 1; pushUndo();
  const nb = { id: PE.uid(), t: 'p', text: '' }; S.blocks.splice(i + 1, 0, nb); S.editing = null; renderPaper(); startEdit(nb.id); S.undo.pop();
}
async function delBlock(id) {
  const i = findB(id); if (i < 0 || S.readOnly) return;
  pushUndo(); S.blocks.splice(i, 1); if (S.editing === id) S.editing = null; scheduleSave(); renderPaper(); toast('Deleted. Undo brings it back.');
}
/* paste: keep bold and italic, turn several pasted paragraphs into separate paragraphs */
function pasteInto(el, e) {
  const cd = e.clipboardData; if (!cd) return;
  e.preventDefault();
  const html = cd.getData('text/html'), txt = cd.getData('text/plain');
  let paras;
  if (html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const segs = domSegs(doc.body, { b: false, i: false }, [], true);
    paras = [[]]; for (const s of segs) { if (s.brk) { if (paras[paras.length - 1].length) paras.push([]); } else paras[paras.length - 1].push(s); }
    paras = paras.map(p => PE.segsToMarkup(p)).filter(Boolean);
  } else paras = (txt || '').split(/\r?\n\s*\r?\n|\r?\n/).map(t => PE.segsToMarkup([{ text: t }])).filter(Boolean);
  if (!paras.length) return;
  if (el._f.kind !== 'para' || paras.length === 1) {
    const u = PE.toUnits(paras.join(' ')).filter(x => x.raw == null);
    ceInsertUnits(el, u); return;
  }
  const { u, a, z } = ceModel(el);
  const i = findB(S.editing); const b = S.blocks[i];
  const left = u.slice(0, a), right = u.slice(z);
  b.text = PE.fromUnits(left.concat(PE.toUnits(paras[0])));
  const mids = paras.slice(1, -1).map(t => ({ id: PE.uid(), t: 'p', text: t }));
  const lastU = PE.toUnits(paras[paras.length - 1]);
  const last = { id: PE.uid(), t: 'p', text: PE.fromUnits(lastU.concat(right)) };
  S.blocks.splice(i + 1, 0, ...mids, last);
  S.editing = null; scheduleSave(); renderPaper(); startEdit(last.id, lastU.length); S.undo.pop();
  toast('Pasted ' + paras.length + ' paragraphs.');
}

/* ---------------- find ---------------- */
function runFind(step) {
  const q = $('find').value.trim().toLowerCase();
  document.querySelectorAll('.blk.hit').forEach(e => e.classList.remove('hit'));
  if (!q) { $('findN').textContent = ''; return; }
  const refs = refsByKey();
  const hits = S.blocks.filter(b => (b.t === 'tbl' ? b.rows.flat().join(' ') : PE.plain(b.text, refs, S.paper.style) + ' ' + PE.parseInline(b.text).filter(g => g.t === 'note').map(g => PE.plain(g.text)).join(' ')).toLowerCase().includes(q));
  hits.forEach(b => { const e = $('b-' + b.id); if (e) e.classList.add('hit'); });
  if (!hits.length) { $('findN').textContent = '0'; return; }
  S.findIdx = ((S.findIdx + (step || 1)) % hits.length + hits.length) % hits.length;
  $('findN').textContent = (S.findIdx + 1) + '/' + hits.length;
  goTo(hits[S.findIdx].id);
}


/* ---------------- drawer: paper details and export ---------------- */
function openDrawer(kind) { S.panel = kind; $('drawer').classList.remove('hide'); if (kind === 'details') renderDetails(); else if (kind === 'export') renderExport(); }
function closeDrawer() { S.panel = null; $('drawer').classList.add('hide'); }
/* ---------------- references: form, DOI lookup, BibTeX ---------------- */

function refForm(r, isNew) {
  const L = (l) => l.map(a => a.given ? a.family + ', ' + a.given : a.family).join('\n');
  const f = (id, label, val, attrs) => '<div><label for="' + id + '">' + label + '</label><input id="' + id + '" value="' + esc(val || '') + '" ' + (attrs || '') + '></div>';
  const types = { book: 'Book', article: 'Journal article', chapter: 'Book chapter', thesis: 'Thesis', report: 'Report', web: 'Web page', other: 'Other' };
  return '<h2>' + (isNew ? 'New reference' : 'Edit reference') + '</h2>' +
    '<div class="lookup"><label for="fLook">' + (isNew ? 'Fill in from a DOI' : 'Refill the fields from a DOI') + '</label><div class="lk"><input id="fLook" value="' + esc(r.doi || '') + '" placeholder="10.1080/… or https://doi.org/10.1080/…" autocapitalize="off" spellcheck="false"><button id="fLookGo">Look up</button></div><div id="fLookMsg" class="small muted" aria-live="polite"></div></div>' +
    '<div class="row"><div><label for="fType">Type</label><select id="fType">' + Object.entries(types).map(([k, v]) => '<option value="' + k + '"' + (r.type === k ? ' selected' : '') + '>' + v + '</option>').join('') + '</select></div>' + f('fKey', 'Citation key', r.key, 'autocapitalize="off" spellcheck="false"') + f('fYear', 'Year', r.year) + '</div>' +
    '<div class="row"><div><label for="fAu">Authors (one per line: Surname, Given names)</label><textarea id="fAu" rows="3">' + esc(L(r.authors)) + '</textarea></div><div><label for="fEd">Editors (one per line)</label><textarea id="fEd" rows="3">' + esc(L(r.editors)) + '</textarea></div></div>' +
    f('fTitle', 'Title', r.title) +
    f('fCont', 'Journal, book or site title (for articles, chapters and web pages)', r.container) +
    '<div class="row">' + f('fVol', 'Volume', r.volume) + f('fIss', 'Issue', r.issue) + f('fPages', 'Pages', r.pages) + f('fEdn', 'Edition', r.edition) + '</div>' +
    '<div class="row">' + f('fPub', 'Publisher or university', r.publisher) + f('fPlace', 'Place', r.place) + f('fThesis', 'Thesis type', r.thesisType) + '</div>' +
    '<div class="row">' + f('fDoi', 'DOI', r.doi, 'autocapitalize="off"') + f('fUrl', 'URL', r.url, 'autocapitalize="off"') + f('fAcc', 'Accessed', r.accessed) + '</div>' +
    (r.raw ? '<label for="fRaw">Wording from your original reference list</label><textarea id="fRaw" rows="3">' + esc(r.raw) + '</textarea><label style="display:flex;gap:8px;align-items:center;color:var(--ink);font-size:14px"><input type="checkbox" id="fUseRaw"' + (r.useRaw ? ' checked' : '') + ' style="width:auto"> Use this wording as it is (untick to format from the fields above in the paper’s style)</label>' : '') +
    '<div class="note" id="fPv"></div>' +
    '<div class="foot">' + (isNew ? '' : '<button class="danger" id="fDel">Delete from library</button><span class="spacer"></span>') + '<button id="fCancel">Cancel</button><button class="primary" id="fSave">Save reference</button></div>';
}
function readRefForm(r) {
  const v = (id) => ($(id) ? $(id).value.trim() : '');
  const names = (t) => t.split('\n').map(l => l.trim()).filter(Boolean).map(l => { const i = l.indexOf(','); return i < 0 ? { family: l, given: '' } : { family: l.slice(0, i).trim(), given: l.slice(i + 1).trim() }; });
  return Object.assign({}, r, { type: v('fType'), key: v('fKey').replace(/[\s;,\]\[]+/g, '-'), year: v('fYear'), authors: names($('fAu').value), editors: names($('fEd').value), title: v('fTitle'), container: v('fCont'), volume: v('fVol'), issue: v('fIss'), pages: v('fPages'), edition: v('fEdn'), publisher: v('fPub'), place: v('fPlace'), thesisType: v('fThesis'), doi: v('fDoi'), url: v('fUrl'), accessed: v('fAcc'), raw: $('fRaw') ? $('fRaw').value.trim() : (r.raw || ''), useRaw: $('fUseRaw') ? $('fUseRaw').checked : false });
}
function editRef(r, isNew, onSaved, opts) {
  openModal(refForm(r, isNew));
  const pv = () => { const x = readRefForm(r); $('fPv').innerHTML = '<b>Preview</b><br>' + inlineHTML(PE.formatRef(x, S.paper ? S.paper.style : 'chicago'), { refs: {} }) + '<br><span class="small muted">In the text: ' + esc(PE.formatCite([{ key: x.key }], { [x.key]: x }, S.paper ? S.paper.style : 'chicago')) + '</span>'; };
  pv(); $('modal').addEventListener('input', pv);
  $('fLookGo').onclick = () => lookupDoi(r, pv);
  $('fLook').onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); lookupDoi(r, pv); } };
  if (opts && opts.doi) { $('fLook').focus(); }
  $('fCancel').onclick = closeModal;
  if ($('fDel')) $('fDel').onclick = async () => {
    closeModal();
    if (!await confirmBox('Delete this reference from your library?', 'Citations of @' + r.key + ' will show as missing until you add it again.', 'Delete reference')) return;
    S.refs.delete(r.id); put('ref-' + r.id, null); drvNoteDeleted('refs', r.id);
    if (S.paper) setPaper({ refIds: (S.paper.refIds || []).filter(x => x !== r.id) });
    renderPaper();
  };
  $('fSave').onclick = () => {
    const x = readRefForm(r);
    if (!x.key) { x.key = PE.makeKey(x, new Set([...S.refs.values()].filter(y => y.id !== r.id).map(y => y.key))); }
    const clash = [...S.refs.values()].find(y => y.key === x.key && y.id !== r.id);
    if (clash) { toast('Another reference already uses the key @' + x.key + '. Choose a different key.'); return; }
    const oldKey = r.key;
    saveRef(x);
    if (!isNew && oldKey && oldKey !== x.key && S.paper) {
      const re = new RegExp('(\\[[^\\]]*?-?@)' + oldKey.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?=[\\s,;\\]])', 'g');
      pushUndo();
      S.blocks.forEach(b => { if (b.t === 'tbl') b.rows = b.rows.map(row => row.map(c => c.replace(re, '$1' + x.key))); else b.text = b.text.replace(re, '$1' + x.key); });
      scheduleSave(); toast('Key changed; citations in this paper were updated.');
    }
    closeModal();
    if (onSaved) onSaved(x);
    renderPaper();
  };
}
// DOI lookup. A page can't reach Crossref or doi.org itself, so it asks Claude with web search
// to find the record on a page that shows that exact DOI, then fills the form for you to check.
let lookupBusy = false;
async function lookupDoi(r, pv) {
  if (LOCAL) return lookupDoiLocal(r, pv);
  const msg = $('fLookMsg'), btn = $('fLookGo');
  const say = (html, warn) => { if ($('fLookMsg')) { msg.innerHTML = html; msg.className = 'small ' + (warn ? 'warnt' : 'muted'); } };
  const doi = PE.normDoi($('fLook').value);
  if (!doi) return say('That doesn’t look like a DOI. A DOI starts with 10. followed by a slash, for example 10.1080/13556207.2019.1574440.', true);
  if (lookupBusy) return;
  let sample = null;
  try { sample = await claude.use('sample'); } catch (e) { }
  if (!sample) return say('DOI lookup isn’t available in this view of the page, so the fields stay as they are.', true);
  let lim = {};
  try { lim = await sample.limits(); } catch (e) { }
  if (!lim.webSearch) return say('DOI lookup needs web search, which isn’t available here right now. I won’t fill the fields from memory, since that could be wrong.', true);
  lookupBusy = true; btn.disabled = true; btn.textContent = 'Looking up…';
  say('Searching the web for ' + esc(doi) + '. This can take 20 to 40 seconds.');
  let res;
  try { res = await sample(PE.doiPrompt(doi), { webSearch: true, cache: true }); }
  catch (e) {
    lookupBusy = false; if ($('fLookGo')) { btn.disabled = false; btn.textContent = 'Look up'; }
    const c = e && e.code;
    return say(c === 'not_granted' ? 'The lookup wasn’t allowed, so nothing was filled. You can allow it next time you press Look up.' : c === 'rate_limited' ? 'Too many lookups just now. Wait a minute and try again.' : 'The lookup didn’t finish' + (e && e.message ? ' (' + esc(e.message) + ')' : '') + '. Try again, or fill in the fields by hand.', true);
  }
  lookupBusy = false;
  if (!$('fLookGo')) return; // the form was closed meanwhile
  btn.disabled = false; btn.textContent = 'Look up';
  const out = PE.refFromLookup(PE.parseLookupJson(res && res.text), doi);
  const srcs = ((res && res.sources) || []).filter(x => x && /^https:\/\//.test(x.url)).slice(0, 4);
  if (out.source && !srcs.some(x => x.url === out.source)) srcs.unshift({ url: out.source, title: out.source });
  const srcHtml = srcs.length ? '<br>Source' + (srcs.length > 1 ? 's' : '') + ': ' + srcs.map(x => '<a href="' + esc(x.url) + '" target="_blank" rel="noopener">' + esc(x.title || x.url) + '</a>').join(' · ') : '';
  if (out.error === 'notfound' || out.error === 'unreadable') return say('No record found for ' + esc(doi) + (out.reason ? ' (' + esc(out.reason) + ')' : '') + '. Check the DOI, or fill in the fields by hand. Nothing was changed.', true);
  if (out.error === 'mismatch') return say('The record that came back has a different DOI (' + esc(out.got) + '), so I didn’t use it. Check the DOI, or fill in the fields by hand.', true);
  const x = out.ref;
  const L = (l) => l.map(a => a.given ? a.family + ', ' + a.given : a.family).join('\n');
  const set = (id, v) => { if ($(id)) $(id).value = v || ''; };
  set('fType', x.type); set('fYear', x.year); set('fAu', L(x.authors)); set('fEd', L(x.editors)); set('fTitle', x.title); set('fCont', x.container);
  set('fVol', x.volume); set('fIss', x.issue); set('fPages', x.pages); set('fEdn', x.edition); set('fPub', x.publisher); set('fPlace', x.place); set('fDoi', x.doi);
  if (x.url) set('fUrl', x.url);
  if (!$('fKey').value.trim()) set('fKey', PE.makeKey(Object.assign({}, r, x), new Set([...S.refs.values()].filter(y => y.id !== r.id).map(y => y.key))));
  if ($('fUseRaw')) $('fUseRaw').checked = false;
  pv();
  say('Filled in from the web. Check each field against the source before saving' + ($('fRaw') ? '; your original wording is kept below if you prefer it' : '') + '.' + (srcs.length ? '' : ' No source page came back with this answer, so check it with extra care.') + srcHtml, !srcs.length);
}
function blankRef(key) { return { id: PE.uid(), key: key || '', type: 'book', authors: [], editors: [], year: '', title: '', container: '', volume: '', issue: '', pages: '', publisher: '', place: '', edition: '', url: '', doi: '', accessed: '', thesisType: '', raw: '', useRaw: false }; }
function importBib() {
  openModal('<h2>Import BibTeX</h2><p class="small muted">Paste entries exported from Zotero, EndNote, Mendeley or Google Scholar, or choose a .bib file. They go into your library; citing one adds it to this paper.</p><textarea id="bibTa" rows="10" style="width:100%;font:13px/1.4 ui-monospace,monospace" placeholder="@book{key, author = {...}, title = {...}, year = {...}}"></textarea><div style="margin-top:8px"><input type="file" id="bibFile" accept=".bib,.txt,.bibtex"></div><div class="foot"><button id="bibCancel">Cancel</button><button class="primary" id="bibGo">Import</button></div>');
  $('bibCancel').onclick = closeModal;
  $('bibFile').onchange = async (e) => { const f = e.target.files[0]; if (f) $('bibTa').value = await f.text(); };
  $('bibGo').onclick = () => {
    const got = PE.parseBibtex($('bibTa').value);
    if (!got.length) { toast('No BibTeX entries found.'); return; }
    const lib = [...S.refs.values()]; const taken = new Set(lib.map(r => r.key));
    let added = 0, skipped = 0;
    for (const r of got) {
      if (lib.some(x => PE.sameRef(x, r))) { skipped++; continue; }
      if (taken.has(r.key) || !/^[^\s,;\]]+$/.test(r.key)) r.key = PE.makeKey(r, taken); else taken.add(r.key);
      saveRef(r); added++;
    }
    closeModal(); toast(added + ' added to your library' + (skipped ? ', ' + skipped + ' already there' : '') + '.');
    S.sideTab = 'lib'; renderPaper();
  };
}
async function copyBib() {
  const p = S.paper; const pr = PE.paperRefs(p, S.blocks, refsByKey(), refsById());
  const list = S.sideTab !== 'lib' ? pr.list : [...S.refs.values()];
  try { await navigator.clipboard.writeText(PE.toBibtex(list)); toast('Copied ' + list.length + ' entries as BibTeX.'); }
  catch (e) { openModal('<h2>BibTeX</h2><p class="small muted">Copying was blocked here; select the text and copy it.</p><textarea rows="14" style="width:100%;font:12px/1.4 ui-monospace,monospace">' + esc(PE.toBibtex(list)) + '</textarea><div class="foot"><button id="bc">Close</button></div>'); $('bc').onclick = closeModal; }
}


/* ---------------- side bar: notes and references, editable beside the text ---------------- */
let sideT = null;
function sideIsOpen() { return !$('side').classList.contains('hide'); }
function sideSoon(ms) { clearTimeout(sideT); sideT = setTimeout(() => renderSide(), ms == null ? 300 : ms); }
function openSide(tab, focus) {
  if (tab) S.sideTab = tab;
  $('side').classList.remove('hide'); document.body.classList.add('side-on');
  $('bSide').setAttribute('aria-pressed', 'true');
  if (S.prefs.side !== true) { S.prefs.side = true; savePrefs(); }
  syncNav();
  renderSide(focus);
}
function closeSide() {
  $('side').classList.add('hide'); document.body.classList.remove('side-on'); $('bSide').setAttribute('aria-pressed', 'false');
  if (S.prefs.side !== false) { S.prefs.side = false; savePrefs(); }
  syncNav();
}
/* the outline on the left: docked from tablet width up, a pull-out panel on a phone.
   Below 1100px there is room for the outline or the side bar beside the text, not both. */
const mq = (q) => !!(window.matchMedia && matchMedia(q).matches);
const navNarrow = () => mq('(max-width: 767px)');
const navMid = () => mq('(max-width: 1099px)');
function navShown() {
  if (navNarrow()) return $('outline').classList.contains('open');
  if (S.prefs.nav === false) return false;
  return !(navMid() && document.body.classList.contains('side-on'));
}
/* the header can wrap to two lines on a narrow screen: keep the panels below it */
function syncBar() { const b = $('bar'); if (b && b.offsetHeight) document.documentElement.style.setProperty('--barh', b.offsetHeight + 'px'); }
if (window.ResizeObserver) { try { new ResizeObserver(() => syncBar()).observe($('bar')); } catch (e) {} }
function syncNav() {
  syncBar();
  document.body.classList.toggle('nav-off', S.prefs.nav === false);
  const bt = $('bOutline'); if (bt) bt.setAttribute('aria-pressed', navShown() ? 'true' : 'false');
}
function toggleNav() {
  if (navNarrow()) { $('outline').classList.toggle('open'); syncNav(); return; }
  if (navShown()) S.prefs.nav = false;
  else { S.prefs.nav = true; if (navMid() && document.body.classList.contains('side-on')) closeSide(); }
  savePrefs(); syncNav();
}
/* the field the citations section follows: the paragraph or table cell being edited */
function curField() {
  if (!S.editing) return null;
  const b = blk(S.editing); if (!b) return null;
  if (b.t === 'tbl') { const a = S.activeCe && S.activeCe._f && S.activeCe._f.kind === 'cell' ? S.activeCe._f : null; return a ? { bid: b.id, r: a.r, c: a.c } : null; }
  return { bid: b.id };
}
function fieldText(d) { const b = blk(d.bid); if (!b) return ''; return d.r == null ? b.text : ((b.rows[d.r] || [])[d.c] || ''); }
function fieldEl(d) {
  if (S.editing !== d.bid) return null;
  if (d.r == null) return $('edCE');
  return document.querySelector('#edT .ce[data-r="' + d.r + '"][data-c="' + d.c + '"]');
}
function setFieldText(d, m) {
  const b = blk(d.bid); if (!b) return;
  if (d.r == null) b.text = m; else b.rows[d.r][d.c] = m;
  scheduleSave();
  const el = fieldEl(d);
  if (el) { const s = ceGetSel(el); ceRender(el, m); if (s && document.activeElement === el) ceSetSel(el, s[0], s[1]); }
  else rerenderBlock(d.bid);
  notesListSoon();
}
let nlT = null;
function notesListSoon() { clearTimeout(nlT); nlT = setTimeout(renderNotesList, 400); }
function renderSide(focus) {
  if (!S.paper || !sideIsOpen()) return;
  const ae = document.activeElement;
  if (!focus && ae && $('sBody').contains(ae) && (ae.classList.contains('ce') || ae.tagName === 'INPUT')) { S.sideDirty = true; return; }
  S.sideDirty = false;
  const p = S.paper; const refs = refsByKey(); const nb = PE.isNB(p.style);
  const list = PE.noteList(S.blocks, refs, p.style);
  const pr = PE.paperRefs(p, S.blocks, refs, refsById());
  const tab = S.sideTab || 'notes';
  const noteWord = nb ? 'Notes' : p.notes === 'end' ? 'Endnotes' : 'Footnotes';
  $('sTabs').innerHTML = '<button data-stab="notes" class="' + (tab === 'notes' ? 'on' : '') + '" aria-pressed="' + (tab === 'notes') + '">' + noteWord + ' (' + list.length + ')</button>' +
    '<button data-stab="refs" class="' + (tab === 'refs' ? 'on' : '') + '" aria-pressed="' + (tab === 'refs') + '">References (' + pr.list.length + ')</button>' +
    '<button data-stab="lib" class="' + (tab === 'lib' ? 'on' : '') + '" aria-pressed="' + (tab === 'lib') + '">Library</button>';
  const body = $('sBody');
  if (tab === 'notes') renderSideNotes(body, list, focus);
  else renderSideRefs(body, pr, tab, focus);
}
function paraLabel(bid, r) {
  const b = blk(bid); if (!b) return '';
  if (b.t === 'tbl') return 'Table, row ' + ((r || 0) + 1);
  const t = PE.plain(b.text).trim(); return t.length > 46 ? t.slice(0, 44).trim() + '…' : t || 'Empty paragraph';
}
function renderSideNotes(body, list, focus) {
  const p = S.paper; const nb = PE.isNB(p.style); const refs = refsByKey();
  let h = '<p class="small muted">' + (nb ? 'In Chicago notes and bibliography every citation becomes a note; edit its page or reference under References. ' : '') +
    (p.notes === 'end' ? 'These print as endnotes at the end of the Word file.' : 'These print as footnotes at the foot of each page in Word.') + ' <button class="lnk" id="sNoteSet">Change</button></p>';
  if (S.editing) h += '<button id="sAddNote" class="wide">+ Add a footnote at the cursor</button>';
  if (!list.length) h += '<p class="muted">No notes yet. While editing a paragraph, put the cursor where the note goes and press Footnote.</p>';
  h += list.map((x, i) => {
    const cur = x.bid === S.editing ? ' cur' : '';
    if (x.kind === 'cite') return '<div class="ni nbcite' + cur + '" data-ni="' + i + '"><div class="nh"><b>' + x.n + '</b><button class="lnk" data-ngo="' + i + '">' + esc(paraLabel(x.bid, x.r)) + '</button><span class="spacer"></span><button data-nced="' + i + '">Edit citation</button></div><div class="nshow">' + inlineHTML(x.show, { refs, style: p.style, inNote: true }) + '</div></div>';
    return '<div class="ni' + cur + '" data-ni="' + i + '"><div class="nh"><b>' + x.n + '</b><button class="lnk" data-ngo="' + i + '" title="Show this note in the text">' + esc(paraLabel(x.bid, x.r)) + '</button><span class="spacer"></span>' +
      '<span class="nt"><button data-nfmt="b" title="Bold"><strong>B</strong></button><button data-nfmt="i" title="Italic"><em>I</em></button><button data-nfmt="n" title="Normal text">N</button><button data-ncite="' + i + '" title="Cite in this note">Cite</button></span>' +
      '<button data-ndel="' + i + '" title="Delete this note">Delete</button></div>' +
      '<div class="ce nce" contenteditable="true" spellcheck="true" lang="' + esc(S.prefs.lang || 'en') + '" role="textbox" aria-label="Note ' + x.n + '" data-nf="' + i + '"></div></div>';
  }).join('');
  body.innerHTML = h;
  S.sideList = list;
  body.querySelectorAll('.nce').forEach(el => {
    const x = list[+el.dataset.nf];
    const d = { bid: x.bid, r: x.r, c: x.c };
    el._f = { kind: 'note', bid: x.bid, r: x.r, c: x.c, nk: x.nk, notes: false, ctx: () => ({ refs: refsByKey(), style: S.paper.style === 'chicago-nb' ? 'chicago' : S.paper.style, sfx: sfxMap(), nb: false, n0: 0 }), commit: (m) => setNote(d, x.nk, m) };
    ceRender(el, x.src);
  });
  const cur = body.querySelector('.ni.cur');
  if (focus && focus.nk != null) {
    const i = list.findIndex(x => x.kind === 'note' && x.bid === focus.bid && x.nk === focus.nk && (focus.r == null || (x.r === focus.r && x.c === focus.c)));
    const el = body.querySelector('.nce[data-nf="' + i + '"]');
    if (el) { el.scrollIntoView({ block: 'center' }); el.focus(); ceSetSel(el, PE.toUnits(list[i].src).length); el.closest('.ni').classList.add('flash'); }
  } else if (focus && focus.ni != null) {
    const it = body.querySelector('[data-ni="' + focus.ni + '"]'); if (it) { it.scrollIntoView({ block: 'center' }); it.classList.add('flash'); }
  } else if (cur && S.editing) cur.scrollIntoView({ block: 'nearest' });
}
/* change the nk-th footnote of a field: in the open editor if it is there, else in the stored text */
function setNote(d, nk, m) {
  const el = fieldEl(d);
  if (el) {
    const chips = el.querySelectorAll('[data-n]');
    if (chips[nk]) { chips[nk].setAttribute('data-n', m); chips[nk].title = PE.plain(m, refsByKey(), S.paper.style) || 'Empty note'; el._f.commit(ceRead(el)); notesListSoon(); return; }
  }
  const b = blk(d.bid); if (!b) return;
  const t = fieldText(d); const nt = PE.replaceNote(t, nk, m);
  if (d.r == null) b.text = nt; else b.rows[d.r][d.c] = nt;
  scheduleSave(); notesListSoon();
  if (S.editing !== d.bid) { clearTimeout(S.rbT); S.rbT = setTimeout(() => { if (S.editing !== d.bid) rerenderBlock(d.bid); }, 500); }
}
async function deleteNote(i) {
  const x = S.sideList && S.sideList[i]; if (!x) return;
  if (PE.plain(x.src).trim() && !await confirmBox('Delete note ' + x.n + '?', 'The note and its text are removed. Undo brings it back.', 'Delete note')) return;
  pushUndo();
  const d = { bid: x.bid, r: x.r, c: x.c };
  const el = fieldEl(d);
  if (el) { const ch = el.querySelectorAll('[data-n]')[x.nk]; if (ch) { const nx = ch.nextSibling; if (nx && nx.nodeType === 3 && nx.nodeValue === ZW) nx.remove(); ch.remove(); el._f.commit(ceRead(el)); ceRender(el, ceRead(el)); } }
  else setFieldText(d, PE.removeNote(fieldText(d), x.nk).replace(/ ([.,;:!?])/g, '$1'));
  renderPaperKeep(); renderSide();
}
/* re-render the text but keep the open editor and its cursor */
function renderPaperKeep() {
  const el = curEditCe(); const s = el && ceGetSel(el); const id = S.editing;
  const isPara = el && el.id === 'edCE';
  if (id && el) { const b = blk(id); if (b && isPara) b.text = ceRead(el); }
  renderPaper();
  if (id && isPara && s) { const ne = $('edCE'); if (ne) ceSetSel(ne, s[0], s[1]); }
}
function renderNotesList() {
  const box = $('fnl'); const ctx = readCtx();
  const h = notesListHTML(ctx);
  if (box) box.outerHTML = h || '<div id="fnl"></div>'; else if (h) { const d = $('doc'); d.insertAdjacentHTML('beforeend', h); }
}
/* citations: in the field being edited, editable in place */
function citeCards(d) {
  const p = S.paper; const refs = refsByKey(); const nb = PE.isNB(p.style);
  const gs = PE.parseInline(fieldText(d)).filter(g => g.t === 'cite');
  if (!gs.length) return '<p class="small muted">No citations in this ' + (d.r == null ? 'paragraph' : 'cell') + ' yet.</p>';
  const list = nb ? PE.noteList(S.blocks, refs, p.style).filter(x => x.kind === 'cite' && x.bid === d.bid && (d.r == null || (x.r === d.r && x.c === d.c))) : [];
  return gs.map((g, k) => '<div class="cc" data-ck="' + k + '"><div class="cl">' + (nb ? '<b>Note ' + (list[k] ? list[k].n : '') + '</b> ' : '') + esc(PE.formatCite(g.items, refs, nb ? 'chicago' : p.style, sfxMap())) + '</div>' +
    g.items.map((it, j) => {
      const r = refs[it.key];
      return '<div class="ci"><div class="cr">' + (r ? inlineHTML(PE.formatRef(r, p.style), { refs: {} }) : '<span class="warnt">@' + esc(it.key) + ' is not in your library.</span> <button class="lnk" data-mk="' + esc(it.key) + '">Create it</button>') + '</div>' +
        '<div class="cf"><label>Page<input data-loc="' + k + ':' + j + '" value="' + esc(it.loc) + '" placeholder="e.g. 23" size="8"></label>' +
        (nb ? '' : '<label class="chkl"><input type="checkbox" data-sup="' + k + ':' + j + '"' + (it.sup ? ' checked' : '') + '> Year only</label>') +
        (r ? '<button data-redit="' + esc(r.id) + '">Edit reference</button>' : '') + '<button data-crm="' + k + ':' + j + '">Remove</button></div></div>';
    }).join('') + '<button class="lnk" data-cadd="' + k + '">+ Add another reference to this citation</button></div>').join('');
}
function changeCite(d, k, fn) {
  const gs = PE.parseInline(fieldText(d)).filter(g => g.t === 'cite'); const g = gs[k]; if (!g) return;
  const items = fn(g.items.map(x => Object.assign({}, x)));
  pushUndo();
  const el = fieldEl(d);
  if (el) {
    const chip = el.querySelectorAll('[data-c]')[k];
    if (chip) {
      if (!items.length) { const nx = chip.nextSibling; if (nx && nx.nodeType === 3 && nx.nodeValue === ZW) nx.remove(); chip.remove(); }
      else chip.setAttribute('data-c', PE.citeMarkup(items));
      const m = ceRead(el).replace(/ ([.,;:!?])/g, '$1'); el._f.commit(m); ceRender(el, m);
    }
  } else setFieldText(d, PE.replaceCite(fieldText(d), k, items).replace(/ ([.,;:!?])/g, '$1'));
  sideSoon(0); notesListSoon();
}
function renderSideRefs(body, pr, tab, focus) {
  const p = S.paper; const byKey = refsByKey();
  const sfx = PE.yearSuffixes(pr.list);
  let h = '';
  const d = curField();
  if (tab === 'refs') {
    h += '<div class="sec"><h3>' + (d ? (d.r == null ? 'Citations in this paragraph' : 'Citations in this cell') : 'Citations') + '</h3>';
    if (d) h += citeCards(d) + '<button id="sCiteHere" class="wide">+ Cite here (at the cursor)</button>';
    else h += '<p class="small muted">Click a paragraph to see its citations here, change page numbers and add more.</p>';
    h += '</div>';
  }
  const lib = [...S.refs.values()].sort((a, b) => PE.sortKey(a) < PE.sortKey(b) ? -1 : 1);
  const q = (S.refQ || '').toLowerCase();
  const src = tab === 'refs' ? pr.list : lib;
  const list = src.filter(r => !q || (r.key + ' ' + PE.plain(PE.formatRef(r, p.style))).toLowerCase().includes(q));
  const inPaper = new Set(pr.list.map(r => r.id));
  h += '<div class="sec"><h3>' + (tab === 'refs' ? esc(p.refHeading || 'References') + ' for this paper' : 'Your library (all papers)') + '</h3>';
  h += '<p class="small muted">' + esc(PE.STYLES[p.style]) + '. <button class="lnk" id="sStyle">Change style</button></p>';
  h += '<div class="rbtns"><button id="rAdd">Add</button><button id="rDoi">Add by DOI</button><button id="rBib">Import BibTeX</button><button id="rCopy">Copy as BibTeX</button></div>';
  h += '<input id="rQ" type="search" placeholder="Filter references" value="' + esc(S.refQ || '') + '" aria-label="Filter references">';
  if (pr.missing.length && tab === 'refs') h += '<div class="note warn">Cited but not in your library: ' + pr.missing.map(k => '<button class="lnk" data-mk="' + esc(k) + '">@' + esc(k) + ' – create</button>').join(' ') + '</div>';
  h += list.map(r => {
    const n = pr.cited[r.key] || 0;
    return '<div class="rrow"><div class="e">' + inlineHTML(PE.formatRef(r, p.style, sfx[r.id]), { refs: byKey }) + '</div><div class="k">' +
      (tab === 'refs' ? '<span class="badge' + (n ? '' : ' w') + '">' + (n ? 'cited ' + n + '×' : 'not cited') + '</span>' : (inPaper.has(r.id) ? '<span class="badge">in this paper</span>' : '')) +
      (r.useRaw ? '<span class="badge">as imported</span>' : '') +
      (d ? '<button data-citeref="' + esc(r.key) + '" title="Cite at the cursor">Cite</button>' : '') +
      '<button data-redit="' + esc(r.id) + '">Edit</button>' +
      (tab === 'refs' ? ((p.refIds || []).includes(r.id) && !n ? '<button data-rrem="' + esc(r.id) + '">Remove from paper</button>' : '') : (!inPaper.has(r.id) ? '<button data-radd="' + esc(r.id) + '">Add to paper</button>' : '')) +
      '</div></div>';
  }).join('') || '<p class="muted">' + (q ? 'No references match.' : tab === 'refs' ? 'No references in this paper yet.' : 'Your library is empty.') + '</p>';
  h += '</div>';
  body.innerHTML = h;
  if (focus && focus.ck != null) { const c = body.querySelector('.cc[data-ck="' + focus.ck + '"]'); if (c) { c.scrollIntoView({ block: 'center' }); c.classList.add('flash'); const i = c.querySelector('input'); if (i) i.focus(); } }
}
/* insert a citation into the field at the remembered cursor */
function citeTargetNow() {
  const el = curEditCe(); const ae = document.activeElement;
  const f = ae && ae.classList && ae.classList.contains('ce') ? ae : el;
  if (!f) return null;
  const s = ceGetSel(f); const u = PE.toUnits(ceRead(f));
  return { el: f, s: s || [u.length, u.length] };
}
function insertCite(t, items) {
  if (!t || !document.body.contains(t.el)) { toast('Click in the text where the citation goes, then try again.'); return; }
  S.selMem = { el: t.el, s: t.s };
  try { ceInsertUnits(t.el, [{ raw: PE.citeMarkup(items), cite: items }], { space: true }); } finally { S.selMem = null; }
  sideSoon(0); notesListSoon();
}
function openCite(opt) {
  opt = opt || {};
  const target = opt.append ? null : citeTargetNow();
  if (!opt.append && !target) { toast('Click in the text where the citation goes first.'); return; }
  const nb = PE.isNB(S.paper.style);
  openModal('<h2>' + (opt.append ? 'Add a reference to this citation' : 'Insert a citation') + '</h2><input id="cq" type="search" placeholder="Search author, year, title or key" style="width:100%" autocomplete="off">' +
    '<div class="row" style="margin-top:6px"><div><label for="cloc">Page or location (optional)</label><input id="cloc" placeholder="e.g. 23 or 45–47"></div>' +
    (nb ? '' : '<div><label>&nbsp;</label><label class="chkl" style="margin:8px 0"><input type="checkbox" id="cyr"> Year only – the author is named in the sentence</label></div>') + '</div>' +
    '<div class="pick" id="cl"></div><div class="foot"><button id="cNew">New reference</button><button id="cDoi">New from DOI</button><span class="spacer"></span><button id="cCancel">Cancel</button></div>');
  const draw = () => {
    const q = $('cq').value.toLowerCase().trim(); const p = S.paper;
    const pr = PE.paperRefs(p, S.blocks, refsByKey(), refsById()); const inP = new Set(pr.list.map(r => r.id));
    const all = [...S.refs.values()].sort((a, b) => (inP.has(b.id) - inP.has(a.id)) || (PE.sortKey(a) < PE.sortKey(b) ? -1 : 1));
    const rows = all.filter(r => !q || (r.key + ' ' + PE.plain(PE.formatRef(r, p.style))).toLowerCase().includes(q)).slice(0, 80);
    $('cl').innerHTML = rows.map(r => '<button data-cite="' + esc(r.key) + '"><b>' + esc(PE.formatCite([{ key: r.key }], { [r.key]: r }, nb ? 'chicago' : p.style)) + '</b>' + (inP.has(r.id) ? ' <span class="badge">in paper</span>' : '') + '<br>' + inlineHTML(PE.formatRef(r, p.style), { refs: {} }) + '</button>').join('') || '<p class="muted" style="padding:10px">No references match. Use “New reference” to add one.</p>';
  };
  const done = (key) => {
    const loc = $('cloc').value.trim(); const yr = $('cyr') ? $('cyr').checked : false;
    const item = { key, loc, sup: yr };
    closeModal();
    if (opt.append) changeCite(opt.append.d, opt.append.k, (items) => items.concat(item));
    else insertCite(target, [item]);
  };
  draw(); $('cq').oninput = draw; $('cq').focus();
  $('cq').onkeydown = (e) => { if (e.key === 'Enter') { const f = $('cl').querySelector('[data-cite]'); if (f) { e.preventDefault(); done(f.dataset.cite); } } };
  $('cCancel').onclick = () => { closeModal(); if (target) { target.el.focus(); ceSetSel(target.el, target.s[0], target.s[1]); } };
  const newRef = (doi) => { const r = blankRef(); const keep = { loc: $('cloc').value.trim(), yr: $('cyr') ? $('cyr').checked : false }; closeModal(); editRef(r, true, (x) => { const item = { key: x.key, loc: keep.loc, sup: keep.yr }; if (opt.append) changeCite(opt.append.d, opt.append.k, (items) => items.concat(item)); else insertCite(target, [item]); }, doi ? { doi: true } : null); };
  $('cNew').onclick = () => newRef(false);
  $('cDoi').onclick = () => newRef(true);
  $('cl').onclick = (e) => { const b = e.target.closest('[data-cite]'); if (b) done(b.dataset.cite); };
}

/* ---------------- settings: language, text styles, referencing ---------------- */
const LANGS = [['en-AU', 'English (Australia)'], ['en-GB', 'English (UK)'], ['en-US', 'English (US)'], ['it-IT', 'Italiano'], ['fr-FR', 'Français'], ['de-DE', 'Deutsch'], ['es-ES', 'Español']];
/* Word font name -> what the screen uses when that font isn't installed (metric-compatible where one exists) */
const FONTS = {
  'Times New Roman': { css: '"Times New Roman", Tinos, Times, serif', gf: 'Tinos' },
  'Garamond': { css: 'Garamond, "EB Garamond", "Adobe Garamond Pro", serif', gf: 'EB Garamond' },
  'Georgia': { css: 'Georgia, Gelasio, serif', gf: 'Gelasio' },
  'Palatino Linotype': { css: '"Palatino Linotype", Palatino, "Book Antiqua", "TeX Gyre Pagella", serif', gf: '' },
  'Baskerville': { css: 'Baskerville, "Baskerville Old Face", "Libre Baskerville", serif', gf: 'Libre Baskerville' },
  'Cambria': { css: 'Cambria, Caladea, Georgia, serif', gf: 'Caladea' },
  'Calibri': { css: 'Calibri, Carlito, "Helvetica Neue", Arial, sans-serif', gf: 'Carlito' },
  'Arial': { css: 'Arial, Arimo, "Helvetica Neue", Helvetica, sans-serif', gf: 'Arimo' },
  'Helvetica': { css: 'Helvetica, "Helvetica Neue", Arimo, Arial, sans-serif', gf: 'Arimo' }
};
const TYPE_ROWS = [['title', 'Title'], ['h1', 'Heading 1'], ['h2', 'Heading 2'], ['h3', 'Heading 3'], ['body', 'Main text'], ['q', 'Block quote']];
function defaultPrefs(font, size) {
  const t = PE.defaultType(font || 'Times New Roman', size || 12); delete t.h4;
  return { lang: 'en-AU', type: t, spacing: 1.5, zoom: 1, pageNumbers: true, defStyle: 'chicago', side: true, nav: true, author: 'Giorgio Marfella', exportFmt: 'docx' };
}
function normPrefs(x) {
  const d = defaultPrefs();
  const p = Object.assign({}, d, x || {});
  p.type = Object.assign({}, d.type, (x && x.type) || {});
  TYPE_ROWS.forEach(([k]) => { const v = Object.assign({}, d.type[k], p.type[k] || {}); if (!FONTS[v.font]) v.font = d.type[k].font; v.size = Math.min(40, Math.max(8, +v.size || d.type[k].size)); v.b = !!v.b; v.i = !!v.i; p.type[k] = v; });
  if (!LANGS.some(l => l[0] === p.lang)) p.lang = 'en-AU';
  if (!PE.STYLES[p.defStyle]) p.defStyle = 'chicago';
  p.author = typeof p.author === 'string' ? p.author.slice(0, 120) : d.author;
  if (!['docx', 'pdf', 'md', 'txt'].includes(p.exportFmt)) p.exportFmt = 'docx';
  return p;
}
const fontCss = (f) => (FONTS[f] || FONTS['Times New Roman']).css;
const gfLoaded = new Set();
function loadWebFonts(t) {
  const fams = [...new Set(TYPE_ROWS.map(([k]) => FONTS[t[k].font] && FONTS[t[k].font].gf).filter(f => f && !gfLoaded.has(f)))];
  if (!fams.length) return;
  fams.forEach(f => gfLoaded.add(f));
  const l = document.createElement('link'); l.rel = 'stylesheet';
  l.href = 'https://fonts.googleapis.com/css2?' + fams.map(f => 'family=' + f.replace(/ /g, '+') + ':ital,wght@0,400;0,700;1,400;1,700').join('&') + '&display=swap';
  document.head.appendChild(l);
}
function applyPrefs(target, P) {
  P = P || S.prefs; const st = (target || document.documentElement).style; const z = +P.zoom || 1;
  const px = (pt) => (pt * 4 / 3 * z).toFixed(2) + 'px';
  TYPE_ROWS.forEach(([k]) => {
    const v = P.type[k];
    st.setProperty('--f-' + k, fontCss(v.font)); st.setProperty('--s-' + k, px(v.size));
    st.setProperty('--w-' + k, v.b ? '700' : '400'); st.setProperty('--i-' + k, v.i ? 'italic' : 'normal');
  });
  st.setProperty('--f-h4', fontCss(P.type.h3.font)); st.setProperty('--s-h4', px(P.type.body.size));
  st.setProperty('--lh', String(Math.max(1.3, 1.25 * (+P.spacing || 1.5))));
  loadWebFonts(P.type);
  if (!target) syncExportLabel();
}
function savePrefs() { S.prefs.updated = Date.now(); put('prefs', Object.assign({ kind: 'prefs', id: 'prefs' }, S.prefs)); }
const langName = (l) => (LANGS.find(x => x[0] === l) || [l, l])[1];
function setStyle(v) {
  const p = S.paper; if (!p || p.style === v) return;
  const ch = { style: v };
  if (PE.isNB(v) && (p.refHeading || 'References') === 'References') ch.refHeading = 'Bibliography';
  if (!PE.isNB(v) && p.refHeading === 'Bibliography') ch.refHeading = 'References';
  setPaper(ch);
  const ed = S.editing; if (ed) finishEdit(true);
  renderPaper(); if (ed) startEdit(ed);
}
function typeRowHTML(k, label, v) {
  const sizes = []; for (let s = 8; s <= 36; s++) if (s <= 14 || s % 2 === 0) sizes.push(s);
  if (!sizes.includes(v.size)) { sizes.push(v.size); sizes.sort((a, b) => a - b); }
  return '<tr data-tk="' + k + '"><th scope="row">' + label + '</th>' +
    '<td><select data-tf="font" aria-label="' + label + ' font">' + Object.keys(FONTS).map(f => '<option' + (v.font === f ? ' selected' : '') + '>' + f + '</option>').join('') + '</select></td>' +
    '<td><select data-tf="size" aria-label="' + label + ' size">' + sizes.map(s => '<option value="' + s + '"' + (+v.size === s ? ' selected' : '') + '>' + s + ' pt</option>').join('') + '</select></td>' +
    '<td><label class="tog"><input type="checkbox" data-tf="b"' + (v.b ? ' checked' : '') + '><b>B</b><span class="sr">' + label + ' bold</span></label></td>' +
    '<td><label class="tog"><input type="checkbox" data-tf="i"' + (v.i ? ' checked' : '') + '><i>I</i><span class="sr">' + label + ' italic</span></label></td></tr>';
}
function settingsPreview(P, style, notes) {
  const nb = PE.isNB(style);
  // Sample text written for Scrittoio; only the block quotation is quoted, from Ruskin (1849, p. 7), which is out of copyright.
  const sum = { key: 'summerson1980', type: 'book', authors: [{ family: 'Summerson', given: 'John' }], editors: [], year: '1980', title: 'The Classical Language of Architecture', edition: 'Rev. and enl.', publisher: 'Thames and Hudson', place: 'London' };
  const wit = { key: 'wittkower1949', type: 'book', authors: [{ family: 'Wittkower', given: 'Rudolf' }], editors: [], year: '1949', title: 'Architectural Principles in the Age of Humanism', edition: '', publisher: 'Warburg Institute', place: 'London' };
  const rus = { key: 'ruskin1849', type: 'book', authors: [{ family: 'Ruskin', given: 'John' }], editors: [], year: '1849', title: 'The Seven Lamps of Architecture', edition: '', publisher: 'John Wiley', place: 'New York' };
  const refs = { summerson1980: sum, wittkower1949: wit, ruskin1849: rus };
  const seen = new Set();
  const cite = (k, loc, n) => nb ? '<sup>' + n + '</sup>' : ' ' + esc(PE.formatCite([{ key: k, loc }], refs, style));
  const note = (k, loc) => PE.plain(PE.formatNoteCite([{ key: k, loc }], refs, seen) + '.');
  const notesList = nb ? [note('summerson1980'), note('wittkower1949'), note('ruskin1849', '7')] : ['The orders are treated here as conventions of use rather than as fixed rules of proportion.'];
  const list = [sum, wit, rus].sort((a, b) => a.authors[0].family.localeCompare(b.authors[0].family));
  return '<div class="pv" id="setPv" lang="' + esc(P.lang) + '"><div class="pv-t">The grammar of the orders</div><div class="pv-h1">1. Introduction</div><div class="pv-h2">A classical vocabulary</div><div class="pv-h3">Column, entablature and pediment</div>' +
    '<p class="pv-b">Read as a <i>language</i>, the classical tradition offers architects a shared vocabulary of columns, entablatures and pediments, and a <b>grammar</b> for combining them' + cite('summerson1980', '', 1) + '.' + (nb ? '' : '<sup>1</sup>') + ' Renaissance architects grounded the same vocabulary in harmonic proportion' + cite('wittkower1949', '', 2) + '. Victorian critics drew the line between architecture and mere construction more sharply:</p>' +
    '<p class="pv-q">Architecture is the art which so disposes and adorns the edifices raised by man for whatsoever uses, that the sight of them contribute to his mental health, power and pleasure. It is very necessary, in the outset of all inquiry, to distinguish carefully between Architecture and Building.' + (nb ? '<sup>3</sup>' : cite('ruskin1849', '7')) + '</p>' +
    '<div class="pv-n">' + notesList.map((n, i) => (i + 1) + '. ' + esc(n)).join('<br>') + '</div>' +
    list.map(r => '<div class="pv-r">' + inlineHTML(PE.formatRef(r, style), { refs: {}, style: 'chicago' }) + '</div>').join('') +
    '<div class="small muted">' + (notes === 'end' ? 'Notes print as endnotes.' : 'Notes print as footnotes.') + '</div></div>';
}
function openSettings() {
  const P = JSON.parse(JSON.stringify(S.prefs)); const p = S.paper;
  let style = p ? p.style : P.defStyle; let notes = p ? (p.notes || 'foot') : 'foot';
  const styleOpts = (cur) => Object.entries(PE.STYLES).map(([k, v]) => '<option value="' + k + '"' + (cur === k ? ' selected' : '') + '>' + esc(v) + '</option>').join('');
  openModal('<h2>Settings</h2><div class="setgrid"><div class="setform">' +
    '<h3>Language</h3><select id="stLang" aria-label="Language">' + LANGS.map(([v, n]) => '<option value="' + v + '"' + (P.lang === v ? ' selected' : '') + '>' + n + '</option>').join('') + '</select>' +
    '<p class="small muted">Used for spell checking as you write and for proofing in the Word file. The thesaurus has English words; for other languages it asks Claude.</p>' +
    '<h3>Text styles</h3><p class="small muted">These apply on screen and in the Word file, for all your papers.</p><table class="ttab"><thead><tr><th></th><th>Font</th><th>Size</th><th>Bold</th><th>Italic</th></tr></thead><tbody>' +
    TYPE_ROWS.map(([k, l]) => typeRowHTML(k, l, P.type[k])).join('') + '</tbody></table>' +
    '<button class="lnk" id="stSame">Use the main text font for the title and headings</button>' +
    '<div class="row"><div><label for="stSp">Line spacing</label><select id="stSp">' + [[1, 'Single'], [1.15, '1.15'], [1.5, '1.5'], [2, 'Double']].map(([v, n]) => '<option value="' + v + '"' + (+P.spacing === v ? ' selected' : '') + '>' + n + '</option>').join('') + '</select></div>' +
    '<div><label for="stZm">Size on screen</label><select id="stZm">' + [[0.9, '90%'], [1, '100%'], [1.1, '110%'], [1.25, '125%'], [1.5, '150%']].map(([v, n]) => '<option value="' + v + '"' + (+P.zoom === v ? ' selected' : '') + '>' + n + '</option>').join('') + '</select></div></div>' +
    '<label class="chkl"><input type="checkbox" id="stPN"' + (P.pageNumbers ? ' checked' : '') + '> Page numbers in the Word file’s footer</label>' +
    (LOCAL ? '<h3>Google Drive sync</h3><div id="drvBox"></div>' : '') +
    '<h3>Export</h3><label for="stFmt">Export format</label><select id="stFmt">' + [['docx', 'Word (.docx)'], ['pdf', 'PDF (.pdf)'], ['md', 'Markdown (.md)'], ['txt', 'Plain text (.txt)']].map(([v, n]) => '<option value="' + v + '"' + (P.exportFmt === v ? ' selected' : '') + '>' + n + '</option>').join('') + '</select>' +
    '<label for="stAu">Author and Last saved by</label><input id="stAu" style="width:100%" value="' + esc(P.author || '') + '" placeholder="Your name">' +
    '<p class="small muted">Shown in the file’s properties (in Word under File, Info; in PDF readers under Document Properties). Word replaces Last saved by with its own user name when you save the file again in Word.</p>' +
    '<h3>Referencing</h3>' +
    (p ? '<label for="stSt">Style for this paper</label><select id="stSt">' + styleOpts(style) + '</select>' +
      '<div class="row"><div><label for="stNt">Notes print as</label><select id="stNt"><option value="foot"' + (notes === 'foot' ? ' selected' : '') + '>Footnotes</option><option value="end"' + (notes === 'end' ? ' selected' : '') + '>Endnotes</option></select></div>' +
      '<div><label for="stRH">Reference list heading</label><input id="stRH" value="' + esc(p.refHeading || (PE.isNB(style) ? 'Bibliography' : 'References')) + '"></div></div>' : '') +
    '<label for="stDef">Style for new papers</label><select id="stDef">' + styleOpts(P.defStyle) + '</select>' +
    '</div><div class="setpv"><div class="small muted">Preview</div><div id="pvBox"></div></div></div>' +
    '<p class="small muted" id="stVer">Scrittoio version ' + esc((document.querySelector('meta[name=dt-version]') || {}).content || 'dev') + '</p>' +
    '<div class="foot"><button id="stReset">Reset to defaults</button><span class="spacer"></span><button id="stCancel">Cancel</button><button class="primary" id="stSave">Save settings</button></div>');
  $('modal').classList.add('wide');
  if (LOCAL) drvRenderBox();
  const draw = () => { const box = $('pvBox'); box.innerHTML = settingsPreview(P, style, notes); applyPrefs(box, Object.assign({}, P, { zoom: Math.min(1, +P.zoom || 1) })); };
  draw();
  const m = $('modal');
  m.onchange = (e) => {
    const t = e.target; const tr = t.closest('[data-tk]');
    if (tr) { const k = tr.dataset.tk, f = t.dataset.tf; P.type[k][f] = f === 'size' ? +t.value : f === 'font' ? t.value : t.checked; }
    else if (t.id === 'stLang') P.lang = t.value;
    else if (t.id === 'stSp') P.spacing = +t.value;
    else if (t.id === 'stZm') P.zoom = +t.value;
    else if (t.id === 'stPN') P.pageNumbers = t.checked;
    else if (t.id === 'stAu') P.author = t.value.trim();
    else if (t.id === 'stFmt') P.exportFmt = t.value;
    else if (t.id === 'stDef') P.defStyle = t.value;
    else if (t.id === 'stSt') { const was = style; style = t.value; const rh = $('stRH'); if (rh && PE.isNB(style) !== PE.isNB(was)) { if (PE.isNB(style) && rh.value === 'References') rh.value = 'Bibliography'; else if (!PE.isNB(style) && rh.value === 'Bibliography') rh.value = 'References'; } }
    else if (t.id === 'stNt') notes = t.value;
    draw();
  };
  m.onclick = (e) => {
    const t = e.target;
    if (t.closest('#stSame')) { TYPE_ROWS.forEach(([k]) => { if (k !== 'body') P.type[k].font = P.type.body.font; }); m.querySelectorAll('[data-tf="font"]').forEach(s => { s.value = P.type.body.font; }); draw(); }
    else if (t.closest('#stReset')) { const keep = P.defStyle; const d = defaultPrefs(); Object.keys(P).forEach(k => delete P[k]); Object.assign(P, d, { defStyle: keep, side: S.prefs.side, author: P.author }); closeModal(); S.prefsDraft = P; openSettingsFrom(P); }
    else if (t.closest('#stCancel')) closeModal();
    else if (t.closest('#stSave')) {
      if ($('stAu')) P.author = $('stAu').value.trim();
      const langChanged = P.lang !== S.prefs.lang;
      S.prefs = normPrefs(P); savePrefs(); applyPrefs(); syncExportLabel(); if (S.panel === 'export') renderExport();
      if (p) {
        const ch = { notes }; const rh = $('stRH'); if (rh) ch.refHeading = rh.value.trim() || (PE.isNB(style) ? 'Bibliography' : 'References');
        setPaper(ch);
        if (style !== p.style) setStyle(style); else { const ed = S.editing; if (ed) finishEdit(true); renderPaper(); if (ed) startEdit(ed); }
      }
      closeModal(); toast('Settings saved.' + (langChanged ? ' Spell checking now uses ' + langName(S.prefs.lang) + '.' : ''));
    }
  };
}
function openSettingsFrom(P) { const save = S.prefs; S.prefs = P; try { openSettings(); } finally { S.prefs = save; } }

/* ---------------- drawer: paper details ---------------- */
function renderDetails() {
  $('dTitle').textContent = 'Paper details';
  const p = S.paper;
  $('dBody').innerHTML =
    '<label for="sT">Title</label><input id="sT" style="width:100%" value="' + esc(p.title) + '">' +
    '<label for="sS">Subtitle</label><input id="sS" style="width:100%" value="' + esc(p.subtitle) + '">' +
    '<label for="sA">Author line</label><input id="sA" style="width:100%" value="' + esc(p.authorLine) + '" placeholder="Name, affiliation">' +
    '<label for="sRH">Reference list heading</label><input id="sRH" style="width:100%" value="' + esc(p.refHeading || 'References') + '">' +
    '<p class="small" style="margin-top:16px">' + esc(PE.STYLES[p.style]) + ', ' + (p.notes === 'end' ? 'endnotes' : 'footnotes') + '. Language, fonts and text sizes are in <button class="lnk" id="sOpenSet">Settings</button>.</p>' +
    '<p class="small muted" style="margin-top:22px">Created ' + esc(fmtDate(p.created)) + (p.source ? ' from ' + esc(p.source) : '') + '. Last edited ' + esc(fmtDate(p.updated)) + '.</p>' +
    '<button class="danger" id="sDel">Delete this paper</button>';
}

/* ---------------- thesaurus (right-click a word) ---------------- */
const thesCache = {};
function thesFile(letter) {
  if (!thesCache[letter]) thesCache[letter] = fetch('thes/' + letter + '.json').then(r => { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); }).catch(e => { delete thesCache[letter]; throw e; });
  return thesCache[letter];
}
const IRREG = { was: 'be', were: 'be', is: 'be', are: 'be', been: 'be', am: 'be', had: 'have', has: 'have', did: 'do', done: 'do', does: 'do', went: 'go', gone: 'go', made: 'make', built: 'build', took: 'take', taken: 'take', gave: 'give', given: 'give', found: 'find', thought: 'think', brought: 'bring', began: 'begin', begun: 'begin', wrote: 'write', written: 'write', held: 'hold', kept: 'keep', left: 'leave', became: 'become', came: 'come', saw: 'see', seen: 'see', knew: 'know', known: 'know', told: 'tell', said: 'say', laid: 'lay', led: 'lead', stood: 'stand', understood: 'understand', better: 'good', best: 'good', worse: 'bad', worst: 'bad', men: 'man', women: 'woman', children: 'child', people: 'person', ran: 'run', set: 'set', put: 'put', cut: 'cut', got: 'get', sought: 'seek', taught: 'teach', bought: 'buy', meant: 'mean', felt: 'feel', lost: 'lose', paid: 'pay', sent: 'send', spent: 'spend', rose: 'rise', risen: 'rise', fell: 'fall', fallen: 'fall', drew: 'draw', drawn: 'draw', grew: 'grow', grown: 'grow', shown: 'show', chose: 'choose', chosen: 'choose', spoke: 'speak', spoken: 'speak', analyses: 'analysis', theses: 'thesis', bases: 'basis', crises: 'crisis', criteria: 'criterion', phenomena: 'phenomenon', data: 'datum' };
/* candidate dictionary forms of a word, with how it was inflected */
function lemmas(w) {
  const out = [[w, '']]; const add = (x, how) => { if (x && x.length > 1 && !out.some(o => o[0] === x)) out.push([x, how]); };
  if (IRREG[w]) add(IRREG[w], 'irr');
  let m;
  if ((m = w.match(/^(.+)ies$/))) { add(m[1] + 'y', 's'); }
  if ((m = w.match(/^(.+(?:s|x|z|ch|sh))es$/))) add(m[1], 's');
  if ((m = w.match(/^(.+[^s])s$/))) add(m[1], 's');
  if ((m = w.match(/^(.+)ied$/))) add(m[1] + 'y', 'ed');
  if ((m = w.match(/^(.+)ed$/))) { add(m[1], 'ed'); add(m[1] + 'e', 'ed'); if (/(.)\1$/.test(m[1])) add(m[1].slice(0, -1), 'ed'); }
  if ((m = w.match(/^(.+)ing$/))) { add(m[1], 'ing'); add(m[1] + 'e', 'ing'); if (/(.)\1$/.test(m[1])) add(m[1].slice(0, -1), 'ing'); }
  if ((m = w.match(/^(.+)ier$/))) add(m[1] + 'y', 'er');
  if ((m = w.match(/^(.+)iest$/))) add(m[1] + 'y', 'est');
  if ((m = w.match(/^(.+)er$/))) { add(m[1], 'er'); add(m[1] + 'e', 'er'); }
  if ((m = w.match(/^(.+)est$/))) { add(m[1], 'est'); add(m[1] + 'e', 'est'); }
  if ((m = w.match(/^(.+)ly$/))) add(m[1], 'ly');
  return out;
}
function plural(w) {
  const parts = w.split(' '); const last = parts.pop();
  let p;
  if (/(s|x|z|ch|sh)$/.test(last)) p = last + 'es';
  else if (/[^aeiou]y$/.test(last)) p = last.slice(0, -1) + 'ies';
  else p = last + 's';
  return parts.concat(p).join(' ');
}
function matchCase(word, orig) {
  if (orig.length > 1 && orig === orig.toUpperCase() && orig !== orig.toLowerCase()) return word.toUpperCase();
  if (orig[0] && orig[0] !== orig[0].toLowerCase()) return word[0].toUpperCase() + word.slice(1);
  return word;
}
async function thesLookup(word) {
  const w = word.toLowerCase().replace(/[’']/g, "'");
  const POS = { n: 'noun', v: 'verb', a: 'adjective', s: 'adjective', r: 'adverb' };
  const res = []; const seen = new Set();
  for (const [lem, how] of lemmas(w)) {
    const L = lem[0]; if (!/[a-z]/.test(L)) continue;
    let d; try { d = await thesFile(L); } catch (e) { throw e; }
    const ids = d.w[lem.replace(/ /g, '_')] || d.w[lem] || [];
    for (const i of ids) {
      if (seen.has(i)) continue; const s = d.s[i]; if (!s) continue;
      const pos = s[0];
      if (how === 's' && pos !== 'n' && pos !== 'v') continue;
      if ((how === 'ed' || how === 'ing') && pos !== 'v' && pos !== 'a' && pos !== 's') continue;
      if ((how === 'er' || how === 'est') && pos !== 'a' && pos !== 's') continue;
      if (how === 'ly' && pos !== 'r' && pos !== 'a' && pos !== 's') continue;
      seen.add(i);
      const fix = (x) => x.replace(/_/g, ' ');
      const pl = how === 's';
      const syn = s[2].map(fix).filter(x => x.toLowerCase() !== lem).map(x => pl ? plural(x) : x);
      const rel = (s[3] || []).map(fix).filter(x => x.toLowerCase() !== lem).map(x => pl ? plural(x) : x);
      if (!syn.length && !rel.length) continue;
      res.push({ pos: POS[pos] || pos, gloss: s[1], syn, rel, lem, how, base: (how === 'ed' || how === 'ing' || (how === 'irr' && pos === 'v')) });
    }
    if (res.length >= 10) break;
  }
  return res.slice(0, 10);
}
/* the word at position k of a field */
function wordAt(u, k) {
  const isW = (x) => x && x.raw == null && /[\p{L}\p{N}]/u.test(x.ch);
  const isJ = (x) => x && x.raw == null && /['’-]/.test(x.ch);
  let a = k, z = k;
  if (!isW(u[a]) && isW(u[a - 1])) { a--; z--; }
  if (!isW(u[a])) return null;
  while (a > 0 && (isW(u[a - 1]) || (isJ(u[a - 1]) && isW(u[a - 2])))) a--;
  while (z < u.length && (isW(u[z]) || (isJ(u[z]) && isW(u[z + 1])))) z++;
  return { a, z, text: u.slice(a, z).map(x => x.ch).join('') };
}
function closeThes() { const m = $('thes'); if (m && !m.classList.contains('hide')) { m.classList.add('hide'); m.innerHTML = ''; } S.thes = null; }
async function openThes(el, k, x, y, selRange) {
  const u = PE.toUnits(ceRead(el));
  let w;
  if (selRange && selRange[1] > selRange[0] && selRange[1] - selRange[0] < 40 && u.slice(selRange[0], selRange[1]).every(q => q.raw == null)) {
    const t = u.slice(selRange[0], selRange[1]).map(q => q.ch).join('');
    const tr = t.trim(); const lead = t.length - t.replace(/^\s+/, '').length;
    if (tr && tr.split(/\s+/).length <= 3) w = { a: selRange[0] + lead, z: selRange[0] + lead + tr.length, text: tr };
  }
  if (!w) w = wordAt(u, k);
  const m = $('thes');
  if (!w) { closeThes(); return false; }
  S.thes = { el, a: w.a, z: w.z, text: w.text, f: u[w.a] };
  ceSetSel(el, w.a, w.z);
  const en = /^en/.test(S.prefs.lang || 'en-AU');
  m.innerHTML = '<div class="th-h"><b>' + esc(w.text) + '</b><span class="spacer"></span><button class="lnk" data-thx>Close</button></div><div class="th-b" id="thB">' + (en ? '<p class="muted small">Looking up…</p>' : '') + '</div>' +
    (LOCAL ? (en ? '' : '<div class="th-f muted small" style="padding:8px 12px">Synonyms in ' + esc(langName(S.prefs.lang)) + ' are only available in the claude.ai version.</div>') : '<div class="th-f"><button data-thai>' + (en ? 'Suggest in context with Claude' : 'Suggest synonyms with Claude (' + esc(langName(S.prefs.lang)) + ')') + '</button></div>');
  m.classList.remove('hide');
  placeThes(x, y);
  const myT = S.thes;
  if (en) {
    let res;
    try { res = await thesLookup(w.text); }
    catch (e) { if (S.thes === myT) $('thB').innerHTML = '<p class="warnt small">The thesaurus could not load just now (' + esc(e.message || 'network error') + '). Try again in a moment.</p>'; return true; }
    if (S.thes !== myT) return true;
    $('thB').innerHTML = res.length ? res.map(s => '<div class="th-s"><div class="th-g"><i>' + esc(s.pos) + '</i> ' + esc(s.gloss) + (s.base ? ' <span class="small muted">(base form)</span>' : '') + '</div>' +
      '<div class="th-w">' + s.syn.slice(0, 12).map(t => '<button data-thw="' + esc(t) + '">' + esc(matchCase(t, w.text)) + '</button>').join('') +
      (s.rel.length ? '<span class="th-rl">related:</span>' + s.rel.slice(0, 6).map(t => '<button class="rel" data-thw="' + esc(t) + '">' + esc(matchCase(t, w.text)) + '</button>').join('') : '') + '</div></div>').join('')
      : '<p class="muted small">No entries for “' + esc(w.text) + '” in the thesaurus. Claude can suggest some from the sentence.</p>';
    placeThes(x, y);
  }
  const first = m.querySelector('[data-thw]') || m.querySelector('[data-thai]'); if (first) first.focus({ preventScroll: true });
  return true;
}
function placeThes(x, y) {
  const m = $('thes'); const vw = window.innerWidth, vh = window.innerHeight;
  m.style.left = '0px'; m.style.top = '0px';
  const r = m.getBoundingClientRect();
  m.style.left = Math.max(6, Math.min(x, vw - r.width - 6)) + 'px';
  m.style.top = Math.max(6, (y + r.height + 6 > vh ? Math.max(6, y - r.height - 4) : y + 4)) + 'px';
}
function thesReplace(word) {
  const t = S.thes; if (!t || !document.body.contains(t.el)) { closeThes(); return; }
  const el = t.el; const u = PE.toUnits(ceRead(el));
  const cur = u.slice(t.a, t.z).map(q => q.raw == null ? q.ch : '').join('');
  if (cur !== t.text) { closeThes(); toast('The text changed, so nothing was replaced.'); return; }
  const f = t.f || {}; const rep = matchCase(word, t.text);
  const ins = textUnits(rep, { b: f.b, i: f.i });
  const v = u.slice(0, t.a).concat(ins, u.slice(t.z));
  closeThes();
  ceApply(el, v, t.a + ins.length);
}
async function thesAI() {
  const t = S.thes; if (!t) return;
  const box = $('thB'); const btn = $('thes').querySelector('[data-thai]');
  let sample = null; try { sample = await claude.use('sample'); } catch (e) { }
  if (!sample) { box.insertAdjacentHTML('beforeend', '<p class="warnt small">Suggestions from Claude aren’t available in this view of the page.</p>'); return; }
  btn.disabled = true; btn.textContent = 'Asking Claude…';
  const u = PE.toUnits(ceRead(t.el)); const full = u.map(q => q.raw == null ? q.ch : ' ').join('');
  const from = Math.max(0, t.a - 300), to = Math.min(full.length, t.z + 300);
  const ctx = full.slice(from, t.a) + '[[' + t.text + ']]' + full.slice(t.z, to);
  const lang = langName(S.prefs.lang);
  const prompt = 'You help an academic writer find a better word. The text is in ' + lang + '. In the passage below, the word or phrase to replace is marked with [[double brackets]].\n\nPassage:\n' + ctx +
    '\n\nSuggest up to 8 replacements in ' + lang + ' that keep the meaning in this sentence and fit its grammar exactly as written (same number, tense and agreement), in a scholarly register. Reply with only a JSON array of strings, best first, and nothing else.';
  let out = [];
  try {
    const res = await sample(prompt, { modelTier: 'quick' });
    const m = String(res && res.text || '').match(/\[[\s\S]*\]/);
    if (m) out = JSON.parse(m[0]).filter(x => typeof x === 'string' && x.trim() && x.length < 60).map(x => x.trim()).slice(0, 8);
  } catch (e) {
    if (S.thes !== t) return;
    btn.disabled = false; btn.textContent = 'Try again';
    const c = e && e.code;
    box.insertAdjacentHTML('beforeend', '<p class="warnt small">' + (c === 'not_granted' ? 'Claude wasn’t allowed to answer. You can allow it next time.' : c === 'rate_limited' ? 'Too many requests just now. Try again in a minute.' : 'Claude didn’t answer just now.') + '</p>');
    return;
  }
  if (S.thes !== t) return;
  btn.remove();
  box.insertAdjacentHTML('beforeend', '<div class="th-s ai"><div class="th-g"><i>Claude, from your sentence</i></div><div class="th-w">' + (out.length ? out.map(x => '<button data-thw="' + esc(x) + '" data-exact="1">' + esc(x) + '</button>').join('') : '<span class="muted small">No suggestions came back.</span>') + '</div></div>');
  const b = box.querySelector('.ai [data-thw]'); if (b) b.focus({ preventScroll: true });
}

/* ---------------- export ---------------- */
function exportCheck() {
  const p = S.paper; const pr = PE.paperRefs(p, S.blocks, refsByKey(), refsById());
  const typed = [];
  const yr = /\(([^()]*\b(1[5-9]\d\d|20\d\d)[a-z]?[^()]*)\)/g;
  for (const b of S.blocks) { if (b.t === 'tbl') continue; const pl = PE.parseInline(b.text).filter(g => g.t === 'text').map(g => g.text).join(''); let m; while ((m = yr.exec(pl))) if (/[A-Z][a-z]/.test(m[1]) || /^\d{4}/.test(m[1])) typed.push(m[0]); }
  const tb = S.blocks.filter(b => b.t !== 'h' && b.t !== 'tbl');
  return { pr, typed, notes: S.blocks.reduce((a, b) => a + (b.t === 'tbl' ? 0 : PE.parseInline(b.text).filter(g => g.t === 'note').length), 0), heads: S.blocks.filter(b => b.t === 'h').length, paras: tb.length, unrev: tb.filter(b => !b.ok).length, words: S.blocks.reduce((a, b) => a + blockWords(b), 0) };
}
function renderExport() {
  $('dTitle').textContent = 'Export to ' + fmt().name;
  const p = S.paper; const c = exportCheck();
  let h = '<div class="stats"><div><b>' + c.words.toLocaleString() + '</b><span>words</span></div><div><b>' + c.heads + '</b><span>headings</span></div><div><b>' + c.paras + '</b><span>paragraphs</span></div><div><b>' + c.notes + '</b><span>' + (PE.isNB(p.style) ? 'notes' : p.notes === 'end' ? 'endnotes' : 'footnotes') + '</span></div><div><b>' + c.pr.list.length + '</b><span>references</span></div></div>';
  const P = S.prefs;
  h += '<p class="small">' + esc(PE.STYLES[p.style]) + ' · ' + (p.notes === 'end' ? 'endnotes' : 'footnotes') + ' · ' + esc(P.type.body.font) + ' ' + P.type.body.size + ' pt · line spacing ' + P.spacing + (P.pageNumbers ? ' · page numbers' : '') + ' · ' + esc(langName(P.lang)) + '.</p><p class="small">Format: <b>' + esc(fmt().name) + ' (' + fmt().ext + ')</b>. <button class="lnk" id="xSet">Change the format or styles in Settings</button></p>';
  if (c.pr.missing.length) h += '<div class="note warn">' + c.pr.missing.length + ' citation key' + (c.pr.missing.length > 1 ? 's are' : ' is') + ' not in your library and will print as “?key”: ' + c.pr.missing.map(esc).join(', ') + '.</div>';
  const unc = c.pr.list.filter(r => !c.pr.cited[r.key]);
  if (unc.length) h += '<div class="note">' + unc.length + ' entr' + (unc.length > 1 ? 'ies' : 'y') + ' in the reference list ' + (unc.length > 1 ? 'are' : 'is') + ' not cited anywhere in the text: ' + unc.slice(0, 5).map(r => esc(PE.inTextNames(r, p.style) + ' ' + (r.year || 'n.d.'))).join(', ') + (unc.length > 5 ? '…' : '') + '. ' + (unc.length > 1 ? 'They' : 'It') + ' will still be listed; remove ' + (unc.length > 1 ? 'them' : 'it') + ' under References if you don’t want ' + (unc.length > 1 ? 'them' : 'it') + '.</div>';
  if (c.typed.length) h += '<div class="note warn">' + c.typed.length + ' citation' + (c.typed.length > 1 ? 's are' : ' is') + ' still typed by hand, so ' + (c.typed.length > 1 ? 'they' : 'it') + ' won’t follow the reference style: ' + c.typed.slice(0, 5).map(esc).join(', ') + (c.typed.length > 5 ? '…' : '') + '</div>';
  if (c.unrev) h += '<p class="small muted">' + c.unrev + ' paragraph' + (c.unrev > 1 ? 's are' : ' is') + ' not yet marked as edited. This does not stop the export.</p>';
  h += '<button class="primary" id="xGo" style="width:100%;min-height:46px;font-size:16px">' + (LOCAL ? 'Make ' : 'Download ') + esc(fileName()) + '</button><p class="small muted" id="xMsg"></p>';
  h += '<p class="small muted">' + ({ docx: 'The Word file uses real heading styles (so Word’s navigation pane and table of contents work), real footnotes, block quotations in their own style, and a reference list with hanging indents. Image placeholders are printed in grey where images need to go back in.',
    pdf: 'The PDF uses your text styles on A4 pages, with block quotations indented and page numbers if you chose them. Notes print as numbered endnotes before the reference list, because the PDF is laid out without room for footnotes. Fonts are Liberation Serif or Liberation Sans, which match Times New Roman and Arial in size and spacing.',
    md: 'Markdown keeps headings, bold and italic, lists, tables and block quotations (as > lines). Notes become footnotes ([^1]) and the reference list follows the text.',
    txt: 'Plain text keeps the words only: headings on their own lines, block quotations indented, notes numbered [1] and listed at the end with the references.' })[fmtKey()] + '</p>';
  $('dBody').innerHTML = h;
}
const fileName = () => ((S.paper.title || 'paper').replace(/[^\p{L}\p{N} _-]+/gu, '').trim().slice(0, 80) || 'paper') + fmt().ext;
/* ---------------- export formats: Word, PDF, Markdown, plain text (chosen in Settings) ---------------- */
const FMTS = { docx: { name: 'Word', ext: '.docx', type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }, pdf: { name: 'PDF', ext: '.pdf', type: 'application/pdf' }, md: { name: 'Markdown', ext: '.md', type: 'text/markdown' }, txt: { name: 'Plain text', ext: '.txt', type: 'text/plain' } };
const fmtKey = () => FMTS[S.prefs && S.prefs.exportFmt] ? S.prefs.exportFmt : 'docx';
const fmt = () => FMTS[fmtKey()];
const SANS_FONT = /Calibri|Arial|Helvetica/i;
function pdfFontFamilies() {
  const u = (f) => new URL('pdffonts/' + f, location.href).href;
  const fam = (n) => ({ normal: u('Liberation' + n + '-Regular.ttf'), bold: u('Liberation' + n + '-Bold.ttf'), italics: u('Liberation' + n + '-Italic.ttf'), bolditalics: u('Liberation' + n + '-BoldItalic.ttf') });
  return { Serif: fam('Serif'), Sans: fam('Sans') };
}
function syncExportLabel() { const b = $('bExport'); if (b) b.textContent = 'Export to ' + fmt().name; }
async function doExport() {
  const msg = $('xMsg'); const btn = $('xGo'); const F = fmt(), k = fmtKey();
  btn.disabled = true; msg.textContent = 'Building the ' + (k === 'docx' ? 'Word' : F.name) + ' file…';
  try {
    flushSave();
    const p = S.paper; const byKey = refsByKey(); const pr = PE.paperRefs(p, S.blocks, byKey, refsById());
    const P = S.prefs;
    let blob;
    if (k === 'docx') {
      const D = await loadLib('docx');
      const { doc } = PE.buildDocx(D, p, S.blocks, pr.list, byKey, { type: P.type, spacing: +P.spacing, pageNumbers: P.pageNumbers, refHeading: p.refHeading, notes: p.notes === 'end' ? 'end' : 'foot', lang: P.lang, author: P.author });
      blob = await D.Packer.toBlob(doc);
    } else {
      const fd = PE.flowDoc(p, S.blocks, pr.list, byKey, { refHeading: p.refHeading });
      if (k === 'md') blob = new Blob([PE.toMarkdown(fd)], { type: F.type + ';charset=utf-8' });
      else if (k === 'txt') blob = new Blob([PE.toPlainText(fd)], { type: F.type + ';charset=utf-8' });
      else {
        const pm = await loadLib('pdfMake');
        const famOf = (t) => SANS_FONT.test(t.font) ? 'Sans' : 'Serif';
        const def = PE.toPdfDef(fd, { type: P.type, spacing: +P.spacing, pageNumbers: P.pageNumbers, title: PE.plain(p.title || '') || 'Paper', author: P.author, font: famOf(P.type.body), fam: famOf });
        blob = await new Promise((res, rej) => { try { pm.createPdf(def, null, pdfFontFamilies()).getBlob(res); } catch (e) { rej(e); } });
      }
    }
    await saveFile(fileName(), blob, msg);
  } catch (e) {
    const code = e && e.code;
    msg.textContent = code === 'declined' ? 'Download cancelled.' : code === 'rate_limited' ? 'A download prompt is already open; try again in a moment.' : code === 'host_unavailable' ? 'This app cannot save files; open the page in a browser or on a computer.' : 'Export failed: ' + (e && (e.message || code) || 'unknown error');
  } finally { btn.disabled = false; }
}

/* ---------------- import ---------------- */
async function importFile(file) {
  const up = $('upMsg');
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  if (ext === 'doc' || ext === 'pages' || ext === 'odt' || ext === 'rtf') { up.textContent = 'That format can’t be read here. Save it from Word as .docx and upload again.'; return; }
  if (!['docx', 'md', 'markdown', 'txt'].includes(ext)) { up.textContent = 'Choose a .docx, .md or .txt file.'; return; }
  up.textContent = 'Reading ' + file.name + '…';
  try {
    let draft;
    if (ext === 'docx') {
      const m = await loadLib('mammoth');
      const r = await m.convertToHtml({ arrayBuffer: await file.arrayBuffer() }, { styleMap: window.STYLE_MAP });
      draft = PE.htmlToDraft(r.value, new DOMParser());
    } else if (ext === 'txt') draft = PE.txtToDraft(await file.text());
    else draft = PE.mdToDraft(await file.text());
    if (!draft.blocks.length && !draft.title) { up.textContent = 'No text was found in that file.'; return; }
    const res = PE.importDraft(draft, [...S.refs.values()]);
    res.newRefs.forEach(saveRef);
    const harvardish = res.newRefs.filter(r => /^[^.(“"]+\s(1[5-9]|20)\d\d[a-z]?,\s/.test(PE.plain(r.raw))).length;
    const style = res.newRefs.length && harvardish > res.newRefs.length / 2 ? 'harvard' : (S.prefs.defStyle === 'harvard' ? 'chicago' : S.prefs.defStyle);
    const st = draft.stats || {};
    const meta = newPaperMeta({
      title: draft.title || file.name.replace(/\.[^.]+$/, ''), subtitle: draft.subtitle || '', authorLine: draft.authorLine || '', style, refIds: res.refIds, refHeading: res.refHeading || (PE.isNB(style) ? 'Bibliography' : 'References'), source: file.name,
      importNote: { file: file.name, headings: draft.blocks.filter(b => b.t === 'h').length, guessed: st.guessedHeadings || 0, paras: draft.blocks.filter(b => b.t !== 'h' && b.t !== 'tbl').length, notes: st.notes || 0, tables: st.tables || 0, images: st.images || 0, refHeading: res.refHeading, refEntries: res.refIds.length, newRefs: res.newRefs.length, reused: res.reused, linked: res.link.linked, unmatched: res.link.unmatched.slice(0, 30) }
    });
    up.textContent = '';
    createPaper(meta, draft.blocks);
  } catch (e) {
    up.textContent = 'Could not read that file: ' + (e && e.message || e);
  }
}

/* ---------------- modal ---------------- */
function openModal(html) { $('modal').innerHTML = html; $('scrim').classList.remove('hide'); const f = $('modal').querySelector('input,select,textarea,button'); if (f) f.focus(); }
function closeModal() { $('scrim').classList.add('hide'); $('modal').innerHTML = ''; }
function confirmBox(title, text, okLabel) {
  return new Promise(res => {
    openModal('<h2>' + esc(title) + '</h2><p>' + esc(text) + '</p><div class="foot"><button id="cbNo">Cancel</button><button class="primary" id="cbYes">' + esc(okLabel) + '</button></div>');
    $('cbNo').onclick = () => { closeModal(); res(false); };
    $('cbYes').onclick = () => { closeModal(); res(true); };
  });
}


/* ---------------- backup, restore and the installable (local) version ----------------
   LOCAL is true in the installable app: papers live in IndexedDB on the device, files are saved
   through the Save dialog or the iPad share sheet, and DOI lookup asks Crossref directly. */
const IDB = {
  db: null, rows: new Map(),
  open() {
    return new Promise((res, rej) => {
      const r = indexedDB.open('scrittoio', 1);
      r.onupgradeneeded = () => r.result.createObjectStore('rows');
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); r.onblocked = () => rej(new Error('blocked'));
    });
  },
  async init() {
    this.db = await this.open();
    this.rows = await new Promise((res, rej) => {
      const out = new Map(); const c = this.db.transaction('rows').objectStore('rows').openCursor();
      c.onsuccess = () => { const cur = c.result; if (cur) { out.set(cur.key, cur.value); cur.continue(); } else res(out); };
      c.onerror = () => rej(c.error);
    });
    try { if (navigator.storage && navigator.storage.persist) S.persisted = await navigator.storage.persist(); } catch (e) { }
  },
  write(id, data) {
    return new Promise((res, rej) => {
      const tx = this.db.transaction('rows', 'readwrite'), st = tx.objectStore('rows');
      if (data === null) st.delete(id); else st.put(JSON.parse(JSON.stringify(data)), id);
      tx.oncomplete = () => { if (data === null) this.rows.delete(id); else this.rows.set(id, JSON.parse(JSON.stringify(data))); res(); };
      tx.onerror = () => rej(tx.error);
      tx.onabort = () => rej(tx.error && tx.error.name === 'QuotaExceededError' ? { code: 'quota_exceeded', message: 'This device has no room left to save.' } : (tx.error || new Error('Not saved')));
    });
  },
  query(field, value) { const out = []; for (const v of this.rows.values()) if (v && v[field] === value) out.push(JSON.parse(JSON.stringify(v))); return out; }
};

/* Row id of a stored row, from its contents (the cloud store doesn't return ids). */
function rowId(x) {
  if (x.kind === 'paper') return 'paper-' + x.id;
  if (x.kind === 'body') return 'body-' + x.pid + '-' + x.i;
  if (x.kind === 'ref') return 'ref-' + x.id;
  if (x.kind === 'prefs') return 'prefs';
  return '';
}

/* Save a file: Claude's download prompt on claude.ai; elsewhere a Save button that uses the
   Save dialog (Chrome or Edge on a computer), the share sheet (iPad: Save to Files) or a download. */
async function saveFile(name, blob, msg) {
  if (!LOCAL) {
    const dl = downloadsP ? await downloadsP : null;
    if (!dl) { msg.textContent = 'Downloads are not available in this view. Open the page on claude.ai in a browser, signed in, to save the file.'; return; }
    msg.textContent = 'Confirm the download to save it.';
    try { await dl.save({ filename: name, data: blob }); msg.textContent = 'Saved ' + name + ' (' + Math.round(blob.size / 1024) + ' KB).'; }
    catch (e) { const c = e && e.code; msg.textContent = c === 'declined' ? 'Download cancelled.' : c === 'rate_limited' ? 'A download prompt is already open; try again in a moment.' : 'Saving failed: ' + (e && (e.message || c) || 'unknown error'); }
    return;
  }
  // A Save dialog or the share sheet only opens straight after a tap, and building the file can take
  // longer than that, so the file is offered with its own Save button.
  const file = new File([blob], name, { type: blob.type || 'application/octet-stream' });
  const canPick = !!window.showSaveFilePicker;
  const canShare = !canPick && navigator.canShare && (() => { try { return navigator.canShare({ files: [file] }); } catch (e) { return false; } })();
  msg.innerHTML = '<b>' + esc(name) + '</b> is ready (' + Math.round(blob.size / 1024) + ' KB). ' +
    '<button class="primary" data-savefile>' + (canPick ? 'Save…' : canShare ? 'Save to Files…' : 'Download') + '</button>' +
    (canShare ? ' <button class="lnk" data-savedl>Download instead</button>' : '') +
    '<br><span class="muted">' + (canPick ? 'Choose your Google Drive folder in the Save dialog to keep it in the cloud.' : canShare ? 'In the share sheet, choose Save to Files, then Google Drive.' : '') + '</span>';
  const done = (t) => { msg.textContent = t; };
  const dlAnchor = () => { const u = URL.createObjectURL(blob); const a = document.createElement('a'); a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60000); done('Downloaded ' + name + '.'); };
  msg.querySelector('[data-savefile]').onclick = async () => {
    try {
      if (canPick) {
        const ext = (name.match(/\.[a-z0-9]+$/i) || ['.bin'])[0];
        const h = await window.showSaveFilePicker({ suggestedName: name, types: [{ description: ext === '.docx' ? 'Word document' : 'Scrittoio backup', accept: { [file.type]: [ext] } }] });
        const w = await h.createWritable(); await w.write(blob); await w.close(); done('Saved ' + h.name + '.');
      } else if (canShare) { await navigator.share({ files: [file], title: name }); done('Sent ' + name + ' to the share sheet.'); }
      else dlAnchor();
    } catch (e) { if (e && e.name === 'AbortError') return; msg.insertAdjacentHTML('beforeend', '<br><span class="warnt">That didn’t work (' + esc(e && e.message || 'error') + '). Try Download instead.</span>'); }
  };
  const d2 = msg.querySelector('[data-savedl]'); if (d2) d2.onclick = dlAnchor;
}

/* ---- backup ---- */
async function collectRows() {
  const [p, r, pf] = await Promise.all([Store.query('kind', 'paper'), Store.query('kind', 'ref'), Store.query('kind', 'prefs').catch(() => ({ rows: [] }))]);
  const rows = [];
  for (const x of [...p.rows, ...r.rows, ...pf.rows]) rows.push({ id: rowId(x), data: x });
  for (const x of p.rows) { const b = await Store.query('pid', x.id); b.rows.filter(y => y.kind === 'body').forEach(y => rows.push({ id: rowId(y), data: y })); }
  return rows.filter(x => x.id);
}
async function backupAll() {
  const msg = $('bkMsg'); msg.className = 'small'; msg.textContent = 'Preparing the backup…';
  flushSave();
  try {
    const rows = await collectRows();
    const n = rows.filter(x => x.data.kind === 'paper').length, nr = rows.filter(x => x.data.kind === 'ref').length;
    const d = new Date(), pad = (v) => String(v).padStart(2, '0');
    const name = 'Scrittoio backup ' + d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + '.json';
    const blob = new Blob([JSON.stringify({ app: 'Scrittoio', format: 1, exported: d.toISOString(), papers: n, references: nr, rows })], { type: 'application/json' });
    await saveFile(name, blob, msg);
    if (msg.textContent.startsWith('Saved')) msg.textContent += ' It holds ' + n + ' paper' + (n === 1 ? '' : 's') + ', ' + nr + ' reference' + (nr === 1 ? '' : 's') + ' and your settings.';
  } catch (e) { msg.textContent = 'The backup could not be made (' + esc(e && (e.message || e.code) || 'error') + ').'; }
}
function readBackup(text) {
  let j; try { j = JSON.parse(text); } catch (e) { return { error: 'This file isn’t a Scrittoio backup (it couldn’t be read).' }; }
  if (!j || j.app !== 'Scrittoio' || !Array.isArray(j.rows)) return { error: 'This file isn’t a Scrittoio backup.' };
  if (j.format > 1) return { error: 'This backup comes from a newer Scrittoio. Update this copy first.' };
  const rows = j.rows.filter(x => x && x.data && typeof x.data === 'object' && x.id === rowId(x.data));
  return { rows, exported: j.exported };
}
/* What restoring would change: papers that are new or newer in the backup are taken; others are kept. */
function planRestore(rows) {
  const have = new Map(S.papers.map(p => [p.id, p]));
  const papers = rows.filter(x => x.data.kind === 'paper').map(x => x.data);
  const take = papers.filter(p => !have.has(p.id) || (p.updated || 0) > (have.get(p.id).updated || 0));
  const keep = papers.filter(p => !take.includes(p));
  const refs = rows.filter(x => x.data.kind === 'ref');
  return { take, keep, refs, prefs: rows.find(x => x.id === 'prefs') };
}
let restoreRows = null;
const readText = (f) => f.text ? f.text() : new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = () => rej(r.error); r.readAsText(f); });
async function restoreFile(f) {
  const msg = $('bkMsg'); msg.className = 'small';
  const out = readBackup(await readText(f));
  if (out.error) { msg.className = 'small warnt'; msg.textContent = out.error; return; }
  restoreRows = out.rows;
  const pl = planRestore(out.rows);
  const li = (l) => l.map(p => '<li>' + esc(p.title || 'Untitled paper') + ' <span class="muted">(' + esc(fmtDate(p.updated)) + ')</span></li>').join('');
  openModal('<h2>Restore from backup</h2>' +
    '<p>Backup made ' + esc(out.exported ? fmtDate(Date.parse(out.exported)) : 'on an unknown date') + '.</p>' +
    (pl.take.length ? '<p>These papers will be added, or replaced by the newer copy in the backup:</p><ul>' + li(pl.take) + '</ul>' : '<p>Every paper in the backup is already here in the same or a newer version, so no papers will change.</p>') +
    (pl.keep.length ? '<p class="muted small">Kept as they are here, because this copy is the same or newer: ' + pl.keep.map(p => esc(p.title || 'Untitled')).join(', ') + '.</p>' : '') +
    '<p class="small">' + pl.refs.length + ' reference' + (pl.refs.length === 1 ? '' : 's') + ' will be added or updated' + (pl.prefs ? ', and your settings will be taken from the backup' : '') + '. Nothing here is deleted.</p>' +
    '<div class="row" style="justify-content:flex-end;gap:8px"><button class="ghost" data-mclose>Cancel</button><button class="primary" id="bRestoreGo">Restore</button></div>');
}
async function restoreGo() {
  const rows = restoreRows; restoreRows = null; closeModal();
  const msg = $('bkMsg'); msg.className = 'small'; msg.textContent = 'Restoring…';
  try {
    const pl = planRestore(rows), takeIds = new Set(pl.take.map(p => p.id));
    for (const p of pl.take) {
      const old = S.papers.find(x => x.id === p.id);
      const n = rows.filter(x => x.data.kind === 'body' && x.data.pid === p.id).length;
      if (old) for (let i = n; i < (old.chunks || 0) + 2; i++) await Store.write('body-' + p.id + '-' + i, null);
    }
    for (const x of rows) {
      const k = x.data.kind;
      if (k === 'ref' || k === 'prefs' || (k === 'paper' && takeIds.has(x.data.id)) || (k === 'body' && takeIds.has(x.data.pid))) await Store.write(x.id, x.data);
    }
    await loadAll(); applyPrefs(); renderHome();
    $('bkMsg').textContent = 'Restored ' + pl.take.length + ' paper' + (pl.take.length === 1 ? '' : 's') + ' and ' + pl.refs.length + ' reference' + (pl.refs.length === 1 ? '' : 's') + '.';
  } catch (e) { msg.className = 'small warnt'; msg.textContent = 'Restoring stopped part way (' + (e && (e.message || e.code) || 'error') + '). Try again; papers already restored are kept.'; }
}

/* ---- DOI lookup through Crossref (installable version) ---- */
const CR_TYPE = { 'journal-article': 'article', 'article-journal': 'article', 'book-chapter': 'chapter', chapter: 'chapter', 'proceedings-article': 'chapter', 'paper-conference': 'chapter', book: 'book', monograph: 'book', 'edited-book': 'book', 'reference-book': 'book', dissertation: 'thesis', thesis: 'thesis', report: 'report', 'report-component': 'report', webpage: 'web', 'posted-content': 'other', dataset: 'other' };
function crossrefRecord(m, doi) {
  const one = (v) => Array.isArray(v) ? (v[0] || '') : (v || '');
  const dp = (m.issued && m.issued['date-parts']) || (m['published-print'] && m['published-print']['date-parts']) || (m['published-online'] && m['published-online']['date-parts']) || [[]];
  const ppl = (l) => (l || []).map(a => a.family ? { family: a.family, given: a.given || '' } : { family: a.name || a.literal || '', given: '' }).filter(a => a.family);
  const t = CR_TYPE[m.type] || '';
  let title = one(m.title); const sub = one(m.subtitle); if (sub && title && !title.includes(sub)) title += ': ' + sub;
  return {
    found: true, doi: m.DOI || doi, type: t || (one(m['container-title']) ? 'article' : 'book'), authors: ppl(m.author), editors: ppl(m.editor),
    year: String((dp[0] && dp[0][0]) || ''), title, container: one(m['container-title']), volume: m.volume || '', issue: m.issue || '',
    pages: m.page || '', edition: m['edition-number'] || m.edition || '', publisher: m.publisher || '', place: m['publisher-location'] || m['publisher-place'] || '',
    url: m.resource && m.resource.primary && m.resource.primary.URL || '', source: ''
  };
}
async function fetchDoiRecord(doi) {
  const tryJson = async (url, opt) => { const ctl = new AbortController(); const t = setTimeout(() => ctl.abort(), 20000); try { const r = await fetch(url, Object.assign({ signal: ctl.signal }, opt || {})); if (r.status === 404) return { notfound: true }; if (!r.ok) throw new Error('HTTP ' + r.status); return { json: await r.json() }; } finally { clearTimeout(t); } };
  let a = null;
  try { a = await tryJson('https://api.crossref.org/works/' + encodeURIComponent(doi)); } catch (e) { a = { err: e }; }
  if (a.json && a.json.message) return { rec: crossrefRecord(a.json.message, doi), source: 'https://api.crossref.org/works/' + doi, via: 'Crossref' };
  // Not a Crossref DOI (for example a DataCite one): ask doi.org for its citation record.
  let b = null;
  try { b = await tryJson('https://doi.org/' + doi.split('/').map(encodeURIComponent).join('/'), { headers: { Accept: 'application/vnd.citationstyles.csl+json' } }); } catch (e) { b = { err: e }; }
  if (b.json && (b.json.title || b.json.DOI)) return { rec: crossrefRecord(b.json, doi), source: 'https://doi.org/' + doi, via: 'doi.org' };
  if (a.notfound || b.notfound) return { rec: { found: false, reason: 'neither Crossref nor doi.org knows this DOI' } };
  return { error: (a.err || b.err) };
}
async function lookupDoiLocal(r, pv) {
  const msg = $('fLookMsg'), btn = $('fLookGo');
  const say = (html, warn) => { if ($('fLookMsg')) { msg.innerHTML = html; msg.className = 'small ' + (warn ? 'warnt' : 'muted'); } };
  const doi = PE.normDoi($('fLook').value);
  if (!doi) return say('That doesn’t look like a DOI. A DOI starts with 10. followed by a slash, for example 10.1080/13556207.2019.1574440.', true);
  if (lookupBusy) return;
  if (navigator.onLine === false) return say('DOI lookup needs an internet connection. Nothing was changed.', true);
  lookupBusy = true; btn.disabled = true; btn.textContent = 'Looking up…';
  say('Asking Crossref for ' + esc(doi) + '…');
  const got = await fetchDoiRecord(doi);
  lookupBusy = false;
  if (!$('fLookGo')) return;
  btn.disabled = false; btn.textContent = 'Look up';
  if (got.error) return say('The lookup didn’t finish (' + esc(got.error && got.error.name === 'AbortError' ? 'no answer in 20 seconds' : got.error && got.error.message || 'network error') + '). Check the connection and try again, or fill in the fields by hand.', true);
  const out = PE.refFromLookup(got.rec, doi);
  if (out.error === 'notfound' || out.error === 'unreadable') return say('No record found for ' + esc(doi) + (out.reason ? ' (' + esc(out.reason) + ')' : '') + '. Check the DOI, or fill in the fields by hand. Nothing was changed.', true);
  if (out.error === 'mismatch') return say('The record that came back has a different DOI (' + esc(out.got) + '), so I didn’t use it. Nothing was changed.', true);
  const x = out.ref;
  const L = (l) => l.map(a => a.given ? a.family + ', ' + a.given : a.family).join('\n');
  const set = (id, v) => { if ($(id)) $(id).value = v || ''; };
  set('fType', x.type); set('fYear', x.year); set('fAu', L(x.authors)); set('fEd', L(x.editors)); set('fTitle', x.title); set('fCont', x.container);
  set('fVol', x.volume); set('fIss', x.issue); set('fPages', x.pages); set('fEdn', x.edition); set('fPub', x.publisher); set('fPlace', x.place); set('fDoi', x.doi);
  if (x.url) set('fUrl', x.url);
  if (!$('fKey').value.trim()) set('fKey', PE.makeKey(Object.assign({}, r, x), new Set([...S.refs.values()].filter(y => y.id !== r.id).map(y => y.key))));
  if ($('fUseRaw')) $('fUseRaw').checked = false;
  pv();
  say('Filled in from ' + got.via + '’s record for this DOI. Check the fields before saving; titles in Crossref are sometimes in capitals or lack italics' + ($('fRaw') ? '. Your original wording is kept below if you prefer it' : '') + '.');
}

/* ---- installable version: thesaurus kept for offline use ---- */
function cacheThesaurus() {
  if (!LOCAL || !window.caches) return;
  const letters = 'abcdefghijklmnopqrstuvwxyz'.split('');
  caches.open('scrittoio-thes-1').then(async (c) => {
    for (const l of letters) { const u = 'thes/' + l + '.json'; try { if (!(await c.match(u))) await c.add(u); } catch (e) { return; } }
  }).catch(() => { });
}
function initLocalUi() {
  const bk = $('bkBar'); if (!bk) return;
  bk.classList.remove('hide');
  document.addEventListener('click', (e) => {
    const t = e.target.closest && e.target.closest('#bBackup,#bRestore,#bRestoreGo'); if (!t) return;
    if (t.id === 'bBackup') backupAll(); else if (t.id === 'bRestore') $('bkFile').click(); else if (t.id === 'bRestoreGo' && restoreRows) restoreGo();
  });
  $('bkFile').addEventListener('change', (e) => { const f = e.target.files && e.target.files[0]; e.target.value = ''; if (f) restoreFile(f); });
  if (LOCAL && 'serviceWorker' in navigator && (location.protocol === 'https:' || /^(localhost|127\.0\.0\.1)$/.test(location.hostname))) navigator.serviceWorker.register('sw.js').catch(() => { });
  if (LOCAL) { const idle = window.requestIdleCallback || ((f) => setTimeout(f, 4000)); idle(cacheThesaurus); }
}

/* ---------------- Google Drive sync (installable version) ----------------
   Each paper is one file in a private "Scrittoio" folder in the user's Google Drive, plus library.json for
   references and settings. Scrittoio signs in with Google's own page (no password passes through Scrittoio)
   and asks only for drive.file, so it can see the files it made and nothing else in the Drive.
   The newer copy of a paper wins. If a paper changed on both devices since the last sync, this device's
   version is kept as a separate copy so no work is lost. */
const DRV = { key: 'scrittoio-drive', tokKey: 'scrittoio-drive-token', scope: 'https://www.googleapis.com/auth/drive.file', busy: false, timer: null, state: '', err: '', again: false };
const DAPI = 'https://www.googleapis.com/drive/v3/files', UAPI = 'https://www.googleapis.com/upload/drive/v3/files';
function drvState() {
  let x = {}; try { x = JSON.parse(localStorage.getItem(DRV.key) || '{}') || {}; } catch (e) { x = {}; }
  const st = Object.assign({ clientId: '', connected: false, folderId: '', last: {}, deleted: {}, lastSync: 0 }, x);
  st.deleted = Object.assign({ papers: {}, refs: {} }, st.deleted || {});
  return st;
}
function drvSave(st) { try { localStorage.setItem(DRV.key, JSON.stringify(st)); } catch (e) { } }
function drvToken() { try { const t = JSON.parse(localStorage.getItem(DRV.tokKey) || 'null'); return t && t.exp > Date.now() + 60000 ? t.token : ''; } catch (e) { return ''; } }
function drvNoteDeleted(kind, id) { if (!LOCAL) return; const st = drvState(); if (!st.connected) return; st.deleted[kind][id] = Date.now(); drvSave(st); driveSoon(); }
const drvRedirect = () => location.origin + location.pathname;
function drvSignIn() {
  const st = drvState(); if (!st.clientId) return;
  flushSave();
  const state = Math.random().toString(36).slice(2) + Date.now().toString(36);
  try { sessionStorage.setItem('scrittoio-oauth', JSON.stringify({ state, hash: /^#p-/.test(location.hash) ? location.hash : '' })); sessionStorage.setItem('scrittoio-oauth-try', String(Date.now())); } catch (e) { }
  const q = new URLSearchParams({ client_id: st.clientId, redirect_uri: drvRedirect(), response_type: 'token', scope: DRV.scope, include_granted_scopes: 'true', state });
  const go = () => { if (Q.size || qRunning) return setTimeout(go, 150); location.assign('https://accounts.google.com/o/oauth2/v2/auth?' + q.toString()); };
  go();
}
/* Coming back from Google's sign-in page: keep the access token, put the page's own address back. */
function drvHandleReturn() {
  const h = location.hash || '';
  if (!/(^#|&)(access_token|error)=/.test(h)) return false;
  const p = new URLSearchParams(h.slice(1)); let saved = {};
  try { saved = JSON.parse(sessionStorage.getItem('scrittoio-oauth') || '{}') || {}; sessionStorage.removeItem('scrittoio-oauth'); } catch (e) { }
  if (p.get('access_token') && p.get('state') && p.get('state') === saved.state) {
    try { localStorage.setItem(DRV.tokKey, JSON.stringify({ token: p.get('access_token'), exp: Date.now() + (+p.get('expires_in') || 3600) * 1000 })); } catch (e) { }
    const st = drvState(); st.connected = true; drvSave(st); DRV.err = '';
  } else DRV.err = p.get('error') ? 'Google didn’t allow the sign-in (' + p.get('error') + ').' : 'The sign-in didn’t finish. Try again.';
  history.replaceState(null, '', location.pathname + location.search + (saved.hash || ''));
  return true;
}
async function gapi(method, url, body, headers) {
  const t = drvToken(); if (!t) throw { code: 'auth' };
  const ctl = new AbortController(); const tm = setTimeout(() => ctl.abort(), 30000);
  let r;
  try { r = await fetch(url, { method, headers: Object.assign({ Authorization: 'Bearer ' + t }, headers || {}), body, signal: ctl.signal }); }
  finally { clearTimeout(tm); }
  if (r.status === 401) { try { localStorage.removeItem(DRV.tokKey); } catch (e) { } throw { code: 'auth' }; }
  if (!r.ok) { let m = ''; try { m = (await r.json()).error.message; } catch (e) { } throw new Error('Google Drive answered ' + r.status + (m ? ': ' + m : '')); }
  return r.status === 204 ? null : r.json();
}
async function drvFolder(st) {
  if (st.folderId) {
    try { const f = await gapi('GET', DAPI + '/' + encodeURIComponent(st.folderId) + '?fields=id,trashed'); if (f && !f.trashed) return st.folderId; }
    catch (e) { if (e && e.code === 'auth') throw e; }
  }
  const l = await gapi('GET', DAPI + '?' + new URLSearchParams({ q: "mimeType='application/vnd.google-apps.folder' and name='Scrittoio' and trashed=false", fields: 'files(id,appProperties)', spaces: 'drive' }));
  const mine = (l.files || []).find(f => f.appProperties && f.appProperties.scrittoio === '1') || (l.files || [])[0];
  if (mine) st.folderId = mine.id;
  else st.folderId = (await gapi('POST', DAPI + '?fields=id', JSON.stringify({ name: 'Scrittoio', mimeType: 'application/vnd.google-apps.folder', appProperties: { scrittoio: '1' } }), { 'Content-Type': 'application/json' })).id;
  drvSave(st); return st.folderId;
}
async function drvList(folder) {
  const out = []; let pageToken = '';
  do {
    const prm = { q: "'" + folder + "' in parents and trashed=false", fields: 'nextPageToken,files(id,name,appProperties)', pageSize: '1000', spaces: 'drive' };
    if (pageToken) prm.pageToken = pageToken;
    const r = await gapi('GET', DAPI + '?' + new URLSearchParams(prm));
    out.push(...(r.files || [])); pageToken = r.nextPageToken || '';
  } while (pageToken);
  return out;
}
async function drvUpload(id, name, folder, obj, updated) {
  const meta = { name, mimeType: 'application/json', appProperties: { updated: String(updated) } };
  if (!id) meta.parents = [folder];
  const b = 'scrittoio' + Math.random().toString(36).slice(2);
  const body = '--' + b + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(meta) + '\r\n--' + b + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(obj) + '\r\n--' + b + '--';
  const r = await gapi(id ? 'PATCH' : 'POST', UAPI + (id ? '/' + encodeURIComponent(id) : '') + '?uploadType=multipart&fields=id', body, { 'Content-Type': 'multipart/related; boundary=' + b });
  return r && r.id;
}
const drvDownload = (id) => gapi('GET', DAPI + '/' + encodeURIComponent(id) + '?alt=media');
async function drvBodies(id) { return (await Store.query('pid', id)).rows.filter(r => r.kind === 'body').sort((a, b) => a.i - b.i); }
async function drvKeepCopy(lp) {
  const nid = PE.uid();
  for (const b of await drvBodies(lp.id)) await Store.write('body-' + nid + '-' + b.i, Object.assign({}, b, { pid: nid }));
  const d = new Date(), when = d.toLocaleDateString(undefined, { day: 'numeric', month: 'short' }) + ' ' + d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
  await Store.write('paper-' + nid, Object.assign({}, lp, { id: nid, title: (lp.title || 'Untitled paper') + ' (this device’s version, ' + when + ')', updated: Date.now() }));
  DRV.copies = (DRV.copies || 0) + 1;
}
async function drvApplyPaper(id, data, lp) {
  const old = lp ? (lp.chunks || 0) + 2 : 0;
  if (data && data.deleted) {
    for (let i = 0; i < old; i++) await Store.write('body-' + id + '-' + i, null);
    if (lp) await Store.write('paper-' + id, null);
    if (S.paper && S.paper.id === id) { S.paper = null; location.hash = ''; }
    return 'deleted';
  }
  if (!data || !data.paper || data.paper.id !== id) return '';
  const bodies = (data.bodies || []).filter(b => b && b.kind === 'body' && b.pid === id);
  for (const b of bodies) await Store.write('body-' + id + '-' + b.i, b);
  for (let i = bodies.length; i < Math.max(old, (data.paper.chunks || 0) + 2); i++) await Store.write('body-' + id + '-' + i, null);
  await Store.write('paper-' + id, Object.assign({}, data.paper, { kind: 'paper' }));
  return 'updated';
}
const stableRefs = (o) => JSON.stringify(Object.keys(o).sort().map(k => [k, o[k]]));
async function drvSyncLibrary(st, folder, rf) {
  let remote = null;
  if (rf) { try { remote = await drvDownload(rf.id); } catch (e) { if (e && e.code === 'auth') throw e; remote = null; } }
  const R = Object.assign({ refs: {}, deletedRefs: {}, prefs: null }, remote || {});
  const deleted = Object.assign({}, R.deletedRefs);
  for (const [id, ts] of Object.entries(st.deleted.refs)) deleted[id] = Math.max(deleted[id] || 0, ts);
  const local = new Map((await Store.query('kind', 'ref')).rows.map(r => [r.id, r]));
  let changed = false;
  for (const [id, r] of Object.entries(R.refs || {})) {
    if ((deleted[id] || 0) >= (r.updated || 0)) continue;
    const l = local.get(id);
    if (!l || (r.updated || 0) > (l.updated || 0)) { const x = Object.assign({}, r, { kind: 'ref' }); await Store.write('ref-' + id, x); local.set(id, x); changed = true; }
  }
  for (const [id, ts] of Object.entries(deleted)) { const l = local.get(id); if (l && (l.updated || 0) <= ts) { await Store.write('ref-' + id, null); local.delete(id); changed = true; } }
  const lpRow = (await Store.query('kind', 'prefs')).rows.find(x => x.id === 'prefs') || null;
  let prefs = lpRow;
  if (R.prefs && (R.prefs.updated || 0) > ((lpRow && lpRow.updated) || 0)) {
    const keep = lpRow ? { side: lpRow.side, nav: lpRow.nav, zoom: lpRow.zoom } : {};
    prefs = Object.assign({}, R.prefs, keep, { kind: 'prefs', id: 'prefs' });
    Object.keys(keep).forEach(k => { if (keep[k] === undefined) delete prefs[k]; });
    await Store.write('prefs', prefs); changed = true;
  }
  const refsOut = {}; for (const [id, r] of local) { const x = Object.assign({}, r); delete x.kind; refsOut[id] = x; }
  const out = { app: 'Scrittoio', format: 1, refs: refsOut, deletedRefs: deleted, prefs: prefs ? Object.assign({}, prefs) : null };
  const same = remote && stableRefs(R.refs || {}) === stableRefs(refsOut) && stableRefs(R.deletedRefs || {}) === stableRefs(deleted) && JSON.stringify(R.prefs || null) === JSON.stringify(out.prefs);
  if (!same) await drvUpload(rf && rf.id, 'library.json', folder, out, Date.now());
  st.deleted.refs = {};
  return changed;
}
async function driveSync() {
  if (!LOCAL) return;
  const st = drvState(); if (!st.connected || !st.clientId) { drvShow(); return; }
  if (DRV.busy) { DRV.again = true; return; }
  if (navigator.onLine === false) { drvShow('offline'); return; }
  if (!drvToken()) { drvShow('signin'); return; }
  if (Q.size || qRunning || pendingSave) { driveSoon(2500); return; }
  DRV.busy = true; DRV.again = false; DRV.copies = 0; drvShow('syncing');
  let changed = false, reopen = '';
  try {
    const folder = await drvFolder(st);
    const files = await drvList(folder);
    const remote = new Map(files.map(f => [f.name, f]));
    const local = (await Store.query('kind', 'paper')).rows; const lmap = new Map(local.map(p => [p.id, p]));
    const ids = new Set([...local.map(p => p.id), ...files.filter(f => /^paper-.+\.json$/.test(f.name)).map(f => f.name.slice(6, -5)), ...Object.keys(st.deleted.papers)]);
    for (const id of ids) {
      const name = 'paper-' + id + '.json', rf = remote.get(name), lp = lmap.get(id);
      const ru = rf ? +((rf.appProperties || {}).updated || 0) : 0;
      const lu = lp ? (lp.updated || 0) : (st.deleted.papers[id] || 0);
      const lastU = st.last[name] || 0;
      if (rf && ru > lu && ru > lastU) {
        const open = S.paper && S.paper.id === id;
        if (open && (S.editing || pendingSave)) { DRV.again = true; continue; }
        const data = await drvDownload(rf.id);
        if (lp && lu > lastU) await drvKeepCopy(lp);
        const how = await drvApplyPaper(id, data, lp);
        st.last[name] = ru; if (how) changed = true;
        if (open && how === 'updated') reopen = id;
        delete st.deleted.papers[id];
      } else if (lu > ru && lu > 0) {
        const obj = lp ? { app: 'Scrittoio', format: 1, paper: lp, bodies: await drvBodies(id) } : { app: 'Scrittoio', format: 1, deleted: true, id, updated: lu };
        await drvUpload(rf && rf.id, name, folder, obj, lu);
        st.last[name] = lu; delete st.deleted.papers[id];
      } else if (rf) st.last[name] = Math.max(lastU, ru);
    }
    if (await drvSyncLibrary(st, folder, remote.get('library.json'))) changed = true;
    if (DRV.copies) DRV.again = true; // upload the kept copies on the next round
    st.lastSync = Date.now(); drvSave(st); DRV.err = '';
    if (changed || DRV.copies) {
      await loadAll(); applyPrefs();
      if (reopen && S.paper && S.paper.id === reopen && !S.editing) { S.paper = null; openPaper(reopen); }
      else if (!S.paper) renderHome();
      if (DRV.copies) toast(DRV.copies === 1 ? 'A paper changed on two devices, so this device’s version was kept as a copy.' : DRV.copies + ' papers changed on two devices, so this device’s versions were kept as copies.');
    }
    drvShow('ok');
  } catch (e) {
    if (e && e.code === 'auth') drvShow('signin');
    else { DRV.err = e && e.name === 'AbortError' ? 'Google Drive didn’t answer in time.' : ((e && e.message) || 'unknown error'); drvShow('error'); }
  } finally {
    DRV.busy = false;
    if (DRV.again) driveSoon(4000);
  }
}
function driveSoon(ms) { if (!LOCAL) return; clearTimeout(DRV.timer); DRV.timer = setTimeout(driveSync, ms || 4000); }
function drvShow(state) {
  if (state !== undefined) DRV.state = state;
  const el = $('drvPill'); if (!el) return;
  const st = drvState();
  if (!LOCAL || !st.connected) { el.classList.add('hide'); if ($('drvBox')) drvRenderBox(); return; }
  const t = st.lastSync ? new Date(st.lastSync).toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' }) : '';
  const txt = { syncing: 'Drive: syncing…', ok: 'Drive: synced' + (t ? ' ' + t : ''), offline: 'Drive: offline, will sync later', signin: 'Drive: tap to sign in', error: 'Drive: not synced, tap to retry' }[DRV.state] || 'Drive';
  el.textContent = txt; el.classList.remove('hide');
  el.classList.toggle('warn', DRV.state === 'signin' || DRV.state === 'error');
  el.title = DRV.state === 'error' ? DRV.err : DRV.state === 'signin' ? 'Sign in to Google again to keep syncing. Your papers stay on this device meanwhile.' : 'Papers sync with the Scrittoio folder in your Google Drive.';
  if ($('drvBox')) drvRenderBox();
}
function drvRenderBox() {
  const box = $('drvBox'); if (!box) return;
  const st = drvState();
  const t = st.lastSync ? new Date(st.lastSync).toLocaleString(undefined, { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }) : 'not yet';
  box.innerHTML = '<label for="drvCid">Google Cloud client ID</label><input id="drvCid" style="width:100%" value="' + esc(st.clientId) + '" placeholder="…apps.googleusercontent.com" autocomplete="off" autocapitalize="off" spellcheck="false">' +
    '<div class="row" style="display:flex;gap:8px;flex-wrap:wrap;margin-top:8px">' +
    (st.connected ? '<button id="drvNow">Sync now</button><button id="drvAgain">Sign in again</button><button class="ghost danger" id="drvOff">Stop syncing</button>' : '<button class="primary" id="drvOn">Connect Google Drive</button>') + '</div>' +
    '<p class="small ' + (DRV.err ? 'warnt' : 'muted') + '">' + (DRV.err ? esc(DRV.err) : st.connected ? 'Syncing with the Scrittoio folder in your Google Drive. Last sync: ' + esc(t) + '.' : 'Keeps your papers, references and settings in a private Scrittoio folder in your Google Drive, so each device opens the newest version. Scrittoio can only see the files it creates there.') + '</p>';
}
function drvClick(e) {
  const t = e.target.closest && e.target.closest('#drvOn,#drvOff,#drvNow,#drvAgain,#drvPill'); if (!t) return;
  const cidEl = $('drvCid');
  if (t.id === 'drvOn' || t.id === 'drvAgain') {
    const cid = cidEl ? cidEl.value.trim() : drvState().clientId;
    if (!/^[\w-]+\.apps\.googleusercontent\.com$/.test(cid)) { DRV.err = 'That doesn’t look like a client ID. It ends in .apps.googleusercontent.com.'; drvRenderBox(); return; }
    const st = drvState(); if (st.clientId !== cid) { st.clientId = cid; st.folderId = ''; st.last = {}; } drvSave(st);
    drvSignIn();
  } else if (t.id === 'drvOff') {
    const st = drvState(); st.connected = false; st.last = {}; st.folderId = ''; drvSave(st);
    try { localStorage.removeItem(DRV.tokKey); } catch (x) { }
    DRV.err = ''; drvShow(); drvRenderBox();
  } else if (t.id === 'drvNow') driveSync();
  else if (t.id === 'drvPill') { if (DRV.state === 'signin') drvSignIn(); else driveSync(); }
}
function driveStart() {
  if (!LOCAL) return;
  const save = $('save');
  if (save && !$('drvPill')) save.insertAdjacentHTML('afterend', '<button class="lnk drvpill hide" id="drvPill" type="button"></button>');
  document.addEventListener('click', drvClick);
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') driveSoon(500); });
  window.addEventListener('online', () => driveSoon(500));
  setInterval(() => { if (document.visibilityState === 'visible') driveSync(); }, 120000);
  const st = drvState(); drvShow(st.connected ? (drvToken() ? 'syncing' : 'signin') : undefined);
  if (!st.connected) return;
  if (drvToken()) { driveSync(); return; }
  // Signed out of Google since last time: go back through Google's page once, so this device opens the newest papers.
  let last = 0; try { last = +sessionStorage.getItem('scrittoio-oauth-try') || 0; } catch (e) { }
  if (navigator.onLine !== false && Date.now() - last > 10 * 60000 && !DRV.err) drvSignIn();
}

/* ---------------- events ---------------- */
const isMac = /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent || '');
$('bHome').onclick = () => { if (S.editing) finishEdit(true); flushSave(); location.hash = ''; S.paper = null; renderHome(); };
$('bUpload').onclick = () => $('file').click();
$('file').onchange = (e) => { const f = e.target.files[0]; if (f) importFile(f); e.target.value = ''; };
$('bNew').onclick = newBlank;
const dz = $('dz');
dz.addEventListener('dragover', (e) => { e.preventDefault(); dz.classList.add('over'); });
dz.addEventListener('dragleave', () => dz.classList.remove('over'));
dz.addEventListener('drop', (e) => { e.preventDefault(); dz.classList.remove('over'); const f = e.dataTransfer.files[0]; if (f) importFile(f); });
$('papers').onclick = (e) => {
  const o = e.target.closest('[data-open]'); if (o) { location.hash = 'p-' + o.dataset.open; return; }
  const d = e.target.closest('[data-del]'); if (d) deletePaper(d.dataset.del);
};
$('bOutline').onclick = () => toggleNav();
window.addEventListener('resize', () => syncNav());
$('outline').onclick = (e) => { const g = e.target.closest('[data-go]'); if (g) goTo(g.dataset.go); };
$('bUndo').onclick = undo;
$('bRefs').onclick = () => { if (sideIsOpen() && S.sideTab === 'refs') closeSide(); else openSide('refs'); };
$('bSide').onclick = () => sideIsOpen() ? closeSide() : openSide();
$('bSettings').onclick = () => S.panel === 'details' ? closeDrawer() : openDrawer('details');
$('bPrefs').onclick = () => openSettings();
$('bExport').onclick = () => { if (S.editing) finishEdit(); openDrawer('export'); };
$('dClose').onclick = closeDrawer;
$('sClose').onclick = closeSide;
$('find').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); runFind(e.shiftKey ? -1 : 1); } if (e.key === 'Escape') { $('find').value = ''; runFind(); } });
$('find').addEventListener('input', () => { S.findIdx = -1; runFind(); });
$('scrim').addEventListener('mousedown', (e) => { if (e.target === $('scrim')) closeModal(); });

/* reading view and paragraph toolbar */
$('doc').addEventListener('click', (e) => {
  const t = e.target;
  if (t.closest('#bDismiss')) { setPaper({ importNote: null }); renderPaper(); return; }
  if (t.closest('#tb')) { openDrawer('details'); return; }
  if (t.closest('#bAddEnd')) { addAfter(null); return; }
  if (t.closest('#fnSide')) { openSide('notes'); return; }
  let b;
  if ((b = t.closest('[data-nli]'))) { openSide('notes', { ni: +b.dataset.nli }); return; }
  if ((b = t.closest('[data-chk]'))) return toggleOk(b.dataset.chk);
  if ((b = t.closest('[data-up]'))) return moveBlock(b.dataset.up, -1);
  if ((b = t.closest('[data-down]'))) return moveBlock(b.dataset.down, 1);
  if ((b = t.closest('[data-add]'))) return addAfter(b.dataset.add);
  if ((b = t.closest('[data-delb]'))) return delBlock(b.dataset.delb);
  if (t.closest('#ed')) { if (!t.closest('.ce')) edTool(t); return; }
  const body = t.closest('[data-edit]'); if (!body) return;
  const id = body.dataset.edit;
  const fn = t.closest('sup.fn[data-ni]');
  if (fn) { openSide('notes', { ni: +fn.dataset.ni - 1 }); return; }
  if (window.getSelection && String(getSelection()).length) return;
  const td = t.closest('td');
  if (td) { const r = td.parentNode.rowIndex, c = td.cellIndex; startEdit(id); const cell = document.querySelector('#edT .ce[data-r="' + r + '"][data-c="' + c + '"]'); if (cell) { cell.focus(); S.activeCe = cell; ceSetSel(cell, PE.toUnits(blk(id).rows[r][c] || '').length); } return; }
  const k = caretUnitsAt(body, e.clientX, e.clientY);
  const cite = t.closest('.cite');
  let ck = null;
  if (cite) ck = Array.prototype.indexOf.call(body.querySelectorAll('.cite, sup.nbc'), cite);
  startEdit(id, k);
  if (ck != null && ck >= 0) openSide('refs', { ck });
});
function thesHere(el) {
  if (!el) return;
  const s = ceGetSel(el) || [0, 0];
  const sel = getSelection(); let rr = null;
  if (sel.rangeCount && el.contains(sel.getRangeAt(0).startContainer)) { rr = sel.getRangeAt(0).getBoundingClientRect(); if (!rr.width && !rr.height) rr = null; }
  if (!rr) rr = el.getBoundingClientRect();
  openThes(el, s[0], rr.left, rr.bottom || rr.top + 20, s);
}
function edTool(t) {
  let b;
  if (t.closest('#edThes')) return thesHere(curEditCe());
  if ((b = t.closest('[data-fmt]'))) return ceFmt(curEditCe(), b.dataset.fmt);
  if ((b = t.closest('[data-tbl]'))) return tableOp(b.dataset.tbl);
  if (t.closest('#edNote')) return insertNote();
  if (t.closest('#edCite')) return openCite();
  if (t.closest('#edSplit')) return splitAt();
  if (t.closest('#edMerge')) return mergeUp();
  if (t.closest('#edOk')) return toggleOk(S.editing);
  if (t.closest('#edPrev')) return moveEdit(-1);
  if (t.closest('#edNext')) return moveEdit(1);
  if (t.closest('#edDone')) return finishEdit();
}
/* On an iPad a tap on a toolbar button would first take the cursor out of the paragraph
   (closing the keyboard and losing the selection). Acting on the tap itself keeps both. */
const TAP = '#ed .tools button, .blk .chk';
let tapT = null, tapDone = null;
const tapKey = (b) => b.id ? '#' + b.id : b.dataset.chk ? 'chk:' + b.dataset.chk : b.dataset.fmt ? 'fmt:' + b.dataset.fmt : b.dataset.tbl ? 'tbl:' + b.dataset.tbl : 'x';
$('doc').addEventListener('click', (e) => {
  if (!tapDone || Date.now() - tapDone.t > 800) return;
  const b = e.target.closest ? e.target.closest(TAP) : null;
  if (b && tapKey(b) === tapDone.k) { tapDone = null; e.preventDefault(); e.stopImmediatePropagation(); }
}, true);
$('doc').addEventListener('touchstart', (e) => {
  const b = e.target.closest ? e.target.closest(TAP) : null;
  tapT = b && e.touches && e.touches.length === 1 ? { b, x: e.touches[0].clientX, y: e.touches[0].clientY } : null;
}, { passive: true });
$('doc').addEventListener('touchmove', (e) => {
  if (!tapT || !e.touches || !e.touches[0]) return;
  if (Math.abs(e.touches[0].clientX - tapT.x) > 10 || Math.abs(e.touches[0].clientY - tapT.y) > 10) tapT = null;
}, { passive: true });
$('doc').addEventListener('touchcancel', () => { tapT = null; });
$('doc').addEventListener('touchend', (e) => {
  const tt = tapT; tapT = null; if (!tt) return;
  const b = e.target.closest ? e.target.closest(TAP) : null;
  if (b !== tt.b || b.disabled || !document.body.contains(b)) return;
  e.preventDefault();
  tapDone = { k: tapKey(b), t: Date.now() };
  if (b.classList.contains('chk')) toggleOk(b.dataset.chk); else edTool(b);
}, { passive: false });
$('doc').addEventListener('mousedown', (e) => {
  if (e.target.closest('#ed .tools button')) { e.preventDefault(); return; }
  const chip = e.target.closest('.ce .chip');
  if (chip) { e.preventDefault(); chipClick(chip); }
});
$('doc').addEventListener('change', (e) => {
  if (e.target.id === 'edType') {
    const b = blk(S.editing); if (!b) return;
    const ce = $('edCE'); const s = ce && ceGetSel(ce); if (ce) b.text = ceRead(ce);
    setType(b, e.target.value); scheduleSave();
    const id = S.editing; S.editing = null; renderPaper(); S.editing = id; S.caret = s ? s[0] : null; rerenderBlock(id); mountEditor();
  }
});
function chipClick(chip) {
  const el = chip.closest('.ce'); const f = el._f;
  if (chip.hasAttribute('data-n')) {
    const nk = Array.prototype.indexOf.call(el.querySelectorAll('[data-n]'), chip);
    openSide('notes', { bid: f.bid, r: f.r, c: f.c, nk });
  } else {
    const ck = Array.prototype.indexOf.call(el.querySelectorAll('[data-c]'), chip);
    if (f.kind === 'note') { toast('This citation is inside a note. Edit it there by deleting and citing again.'); return; }
    el.focus(); S.activeCe = el;
    const r = document.createRange(); const p = afterChip(chip); r.setStart(p.node, p.off); r.collapse(true); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
    openSide('refs', { ck });
  }
}
$('side').addEventListener('mousedown', (e) => { const c = e.target.closest('.ce .chip'); if (c) { e.preventDefault(); chipClick(c); return; } if (e.target.closest('button') && !e.target.closest('.modal')) e.preventDefault(); });

/* every editable field: paragraphs, table cells, notes in the side bar */
const ceOf = (t) => t && t.closest ? t.closest('.ce') : null;
document.addEventListener('keydown', (e) => {
  const el = ceOf(e.target); if (!el || !el._f) return;
  if (!$('thes').classList.contains('hide')) closeThes();
  const mod = isMac ? e.metaKey : e.ctrlKey; const k = e.key; const f = el._f;
  if (mod && !e.altKey) {
    const kl = k.toLowerCase();
    if (kl === 'b') { e.preventDefault(); ceFmt(el, 'b'); return; }
    if (kl === 'i') { e.preventDefault(); ceFmt(el, 'i'); return; }
    if (kl === 'u') { e.preventDefault(); return; }
    if (kl === 'k') { e.preventDefault(); openCite(); return; }
    if (kl === 'z') { e.preventDefault(); ceUndo(el, e.shiftKey); return; }
    if (kl === 'y' && !isMac) { e.preventDefault(); ceUndo(el, true); return; }
  }
  if (k === 'F7' && e.shiftKey) { e.preventDefault(); thesHere(el); return; }
  if (f.kind === 'note') {
    if (k === 'Enter') { e.preventDefault(); return; }
    if (k === 'Escape') { e.preventDefault(); el.blur(); return; }
    return;
  }
  if (k === 'Escape' || (k === 'Enter' && mod)) { e.preventDefault(); finishEdit(); return; }
  if (e.altKey && (k === 'ArrowDown' || k === 'ArrowUp')) { e.preventDefault(); moveEdit(k === 'ArrowDown' ? 1 : -1); return; }
  if (f.kind === 'cell') {
    if (k === 'Enter') { e.preventDefault(); return; }
    if (k === 'Tab') {
      const cells = Array.from(document.querySelectorAll('#edT .ce')); const i = cells.indexOf(el); const n = cells[i + (e.shiftKey ? -1 : 1)];
      if (n) { e.preventDefault(); n.focus(); ceSetSel(n, PE.toUnits(ceRead(n)).length); }
    }
    return;
  }
  if (k === 'Enter') { e.preventDefault(); if (!e.shiftKey) splitAt(); return; }
  if (k === 'Backspace' || k === 'Delete') {
    const s = ceGetSel(el);
    if (s && s[0] === s[1]) {
      if (k === 'Backspace' && s[0] === 0) { e.preventDefault(); mergeUp(); return; }
      if (k === 'Delete' && s[0] === PE.toUnits(ceRead(el)).length) { e.preventDefault(); mergeDown(); return; }
    }
  }
});
document.addEventListener('beforeinput', (e) => {
  const el = ceOf(e.target); if (!el || !el._f) return;
  const it = e.inputType || '';
  if (it === 'historyUndo' || it === 'historyRedo') { e.preventDefault(); ceUndo(el, it === 'historyRedo'); return; }
  if (it.indexOf('format') === 0) { e.preventDefault(); if (it === 'formatBold') ceFmt(el, 'b'); else if (it === 'formatItalic') ceFmt(el, 'i'); return; }
  if (it === 'insertParagraph') { e.preventDefault(); if (el._f.kind === 'para') splitAt(); return; }
  if (it === 'insertLineBreak') { e.preventDefault(); return; }
  if (it === 'insertFromDrop') { e.preventDefault(); toast('Dropping text isn’t supported here. Cut and paste it instead.'); return; }
  const now = Date.now();
  if (now - (el._lastIn || 0) > 1000) snap(el);
  el._lastIn = now;
  if (it === 'insertText' && el._pend && typeof e.data === 'string' && e.data) {
    e.preventDefault();
    const pend = el._pend; S.selMem = null;
    const { u, a, z } = ceModel(el);
    const ins = textUnits(e.data, pend);
    const v = u.slice(0, a).concat(ins, u.slice(z));
    ceApply(el, v, a + ins.length, null, true);
    el._pend = (pend.b !== fmtAt(v, a + ins.length).b || pend.i !== fmtAt(v, a + ins.length).i) ? pend : null; el._pendAt = a + ins.length;
    syncTools();
  }
});
document.addEventListener('input', (e) => {
  const el = ceOf(e.target); if (!el || !el._f) return;
  el._f.commit(ceRead(el));
});
document.addEventListener('paste', (e) => { const el = ceOf(e.target); if (el && el._f) pasteInto(el, e); });
document.addEventListener('drop', (e) => { const el = ceOf(e.target); if (el && el._f) { e.preventDefault(); } });
document.addEventListener('selectionchange', () => {
  const el = S.activeCe; if (!el || !document.body.contains(el)) return;
  if (el._pend) { const s = ceGetSel(el); if (!s || s[0] !== s[1] || s[0] !== el._pendAt) el._pend = null; }
  syncTools();
});
document.addEventListener('focusin', (e) => {
  const el = ceOf(e.target); if (el && el._f) { S.activeCe = el; if (el._f.kind === 'cell') sideSoon(200); }
});
$('sBody').addEventListener('focusout', () => { setTimeout(() => { const a = document.activeElement; if (S.sideDirty && !(a && $('sBody').contains(a) && (a.classList.contains('ce') || a.tagName === 'INPUT'))) renderSide(); }, 150); });

/* right-click: thesaurus */
document.addEventListener('contextmenu', (e) => {
  if (e.shiftKey || S.readOnly) return;
  const t = e.target;
  let el = ceOf(t);
  const read = !el && t.closest && t.closest('#doc [data-edit]');
  if (!el && !read) return;
  if (el && !el._f) return;
  const host = el || read;
  if (t.closest('.chip, .cite, sup.fn')) return;
  const k = caretUnitsAt(host, e.clientX, e.clientY); if (k == null) return;
  const u = el ? PE.toUnits(ceRead(el)) : null;
  const sel = el ? ceGetSel(el) : null;
  if (el && !(sel && sel[1] > sel[0] && k >= sel[0] && k <= sel[1]) && !wordAt(u, k)) return;
  if (read) {
    const id = read.dataset.edit; const b = blk(id); if (!b) return;
    if (b.t === 'tbl') {
      const td = t.closest('td'); if (!td) return;
      e.preventDefault(); const r = td.parentNode.rowIndex, c = td.cellIndex; startEdit(id);
      const cell = document.querySelector('#edT .ce[data-r="' + r + '"][data-c="' + c + '"]'); if (!cell) return;
      cell.focus(); S.activeCe = cell;
      const k2 = caretUnitsAt(td, e.clientX, e.clientY);
      setTimeout(() => openThes(cell, k2 == null ? 0 : k2, e.clientX, e.clientY), 0); return;
    }
    if (!wordAt(PE.toUnits(b.text), k)) return;
    e.preventDefault(); startEdit(id, k);
    const ce = $('edCE'); if (ce) setTimeout(() => openThes(ce, k, e.clientX, e.clientY), 0);
    return;
  }
  e.preventDefault();
  openThes(el, k, e.clientX, e.clientY, sel && sel[1] > sel[0] && k >= sel[0] && k <= sel[1] ? sel : null);
});
$('thes').addEventListener('mousedown', (e) => { if (e.target.closest('button')) e.preventDefault(); });
let thTap = null, thDone = 0;
$('thes').addEventListener('click', (e) => { if (e.isTrusted && Date.now() - thDone < 800) { thDone = 0; e.preventDefault(); e.stopImmediatePropagation(); } }, true);
$('thes').addEventListener('touchstart', (e) => { const b = e.target.closest ? e.target.closest('button') : null; thTap = b && e.touches && e.touches.length === 1 ? { b, x: e.touches[0].clientX, y: e.touches[0].clientY } : null; }, { passive: true });
$('thes').addEventListener('touchmove', (e) => { if (thTap && e.touches && e.touches[0] && (Math.abs(e.touches[0].clientX - thTap.x) > 10 || Math.abs(e.touches[0].clientY - thTap.y) > 10)) thTap = null; }, { passive: true });
$('thes').addEventListener('touchend', (e) => {
  const tt = thTap; thTap = null; if (!tt) return;
  const b = e.target.closest ? e.target.closest('button') : null;
  if (b !== tt.b || b.disabled) return;
  e.preventDefault(); b.click(); thDone = Date.now();
}, { passive: false });
$('thes').addEventListener('click', (e) => {
  const b = e.target.closest('button'); if (!b) return;
  if (b.hasAttribute('data-thw')) thesReplace(b.dataset.thw);
  else if (b.hasAttribute('data-thai')) thesAI();
  else if (b.hasAttribute('data-thx')) { const el = S.thes && S.thes.el; closeThes(); if (el) el.focus(); }
});
$('thes').addEventListener('keydown', (e) => {
  const bs = Array.from($('thes').querySelectorAll('button:not([disabled])')); const i = bs.indexOf(document.activeElement);
  if (e.key === 'Escape') { e.preventDefault(); const t = S.thes; closeThes(); if (t) { t.el.focus(); ceSetSel(t.el, t.a, t.z); } return; }
  if (['ArrowDown', 'ArrowRight', 'ArrowUp', 'ArrowLeft'].includes(e.key)) {
    e.preventDefault(); const d = e.key === 'ArrowDown' || e.key === 'ArrowRight' ? 1 : -1;
    const n = bs[(i + d + bs.length) % bs.length]; if (n) n.focus();
  }
});
document.addEventListener('mousedown', (e) => { if (!$('thes').classList.contains('hide') && !e.target.closest('#thes') && !e.target.closest('#edThes')) closeThes(); });
window.addEventListener('resize', closeThes);
$('doc').addEventListener('scroll', closeThes, { passive: true });

/* global shortcuts */
document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') {
    if (!$('thes').classList.contains('hide')) { closeThes(); return; }
    if (!$('scrim').classList.contains('hide')) { closeModal(); return; }
  }
  if (!S.paper || $('paper').classList.contains('hide')) return;
  const a = document.activeElement;
  if (e.defaultPrevented) return;
  const inField = a && (/INPUT|TEXTAREA|SELECT/.test(a.tagName) || a.isContentEditable || !!(a.closest && a.closest('.ce')));
  if ((isMac ? e.metaKey : e.ctrlKey) && !inField && (e.key === 'z' || e.key === 'Z')) { e.preventDefault(); e.shiftKey ? redo() : undo(); }
  if (e.key === 'Escape' && !inField && S.panel) closeDrawer();
});

/* side bar */
$('side').addEventListener('click', (e) => {
  const t = e.target; let b;
  if (t.closest('.ce')) return;
  if ((b = t.closest('[data-stab]'))) { S.sideTab = b.dataset.stab; renderSide({}); return; }
  if (t.closest('#sNoteSet') || t.closest('#sStyle')) return openSettings();
  if (t.closest('#sAddNote')) return insertNote();
  if ((b = t.closest('[data-ngo]'))) { const x = S.sideList[+b.dataset.ngo]; if (x) goTo(x.bid); return; }
  if ((b = t.closest('[data-ndel]'))) return deleteNote(+b.dataset.ndel);
  if ((b = t.closest('[data-nfmt]'))) { const ni = b.closest('.ni'); const el = ni && ni.querySelector('.nce'); if (el) { if (document.activeElement !== el) { el.focus(); ceSetSel(el, PE.toUnits(ceRead(el)).length); } ceFmt(el, b.dataset.nfmt); } return; }
  if ((b = t.closest('[data-ncite]'))) { const el = $('sBody').querySelector('.nce[data-nf="' + b.dataset.ncite + '"]'); if (el) { if (document.activeElement !== el) { el.focus(); ceSetSel(el, PE.toUnits(ceRead(el)).length); } S.activeCe = el; openCite(); } return; }
  if ((b = t.closest('[data-nced]'))) {
    const x = S.sideList[+b.dataset.nced]; if (!x) return;
    if (S.editing !== x.bid) startEdit(x.bid);
    if (x.r != null) { const cell = document.querySelector('#edT .ce[data-r="' + x.r + '"][data-c="' + x.c + '"]'); if (cell) { cell.focus(); S.activeCe = cell; } }
    openSide('refs', { ck: x.ck }); return;
  }
  if (t.closest('#sCiteHere')) return openCite();
  if ((b = t.closest('[data-citeref]'))) return insertCite(citeTargetNow(), [{ key: b.dataset.citeref, loc: '', sup: false }]);
  if ((b = t.closest('[data-cadd]'))) { const d = curField(); if (d) openCite({ append: { d, k: +b.dataset.cadd } }); return; }
  if ((b = t.closest('[data-crm]'))) { const d = curField(); const [k, j] = b.dataset.crm.split(':').map(Number); if (d) changeCite(d, k, (items) => items.filter((_, i) => i !== j)); return; }
  if (t.closest('#rAdd')) return editRef(blankRef(), true);
  if (t.closest('#rDoi')) return editRef(blankRef(), true, null, { doi: true });
  if (t.closest('#rBib')) return importBib();
  if (t.closest('#rCopy')) return copyBib();
  if ((b = t.closest('[data-mk]'))) return editRef(blankRef(b.dataset.mk), true);
  if ((b = t.closest('[data-redit]'))) { const r = S.refs.get(b.dataset.redit); if (r) editRef(r, false); return; }
  if ((b = t.closest('[data-rrem]'))) { setPaper({ refIds: (S.paper.refIds || []).filter(x => x !== b.dataset.rrem) }); renderSide({}); return; }
  if ((b = t.closest('[data-radd]'))) { setPaper({ refIds: (S.paper.refIds || []).concat(b.dataset.radd) }); renderSide({}); toast('Added to this paper’s reference list.'); return; }
});
$('side').addEventListener('input', (e) => {
  const t = e.target;
  if (t.id === 'rQ') { S.refQ = t.value; const pos = t.selectionStart; renderSide({}); const q = $('rQ'); if (q) { q.focus(); q.setSelectionRange(pos, pos); } }
});
$('side').addEventListener('change', (e) => {
  const t = e.target; const d = curField(); if (!d) return;
  if (t.dataset.loc) { const [k, j] = t.dataset.loc.split(':').map(Number); const v = t.value.trim(); changeCite(d, k, (items) => { if (items[j]) items[j].loc = v; return items; }); }
  else if (t.dataset.sup) { const [k, j] = t.dataset.sup.split(':').map(Number); const v = t.checked; changeCite(d, k, (items) => { if (items[j]) items[j].sup = v; return items; }); }
});
$('side').addEventListener('keydown', (e) => { if (e.target.dataset && e.target.dataset.loc && e.key === 'Enter') { e.preventDefault(); e.target.blur(); } });

/* drawer: paper details and export */
$('dBody').addEventListener('click', (e) => {
  const t = e.target;
  if (t.closest('#xGo')) return doExport();
  if (t.closest('#xSet') || t.closest('#sOpenSet')) return openSettings();
  if (t.closest('#sDel')) { const id = S.paper.id; closeDrawer(); deletePaper(id); }
});
$('dBody').addEventListener('input', (e) => {
  const t = e.target;
  const map = { sT: 'title', sS: 'subtitle', sA: 'authorLine', sRH: 'refHeading' };
  if (map[t.id]) { setPaper({ [map[t.id]]: t.value }); clearTimeout(S.tbT); S.tbT = setTimeout(() => { const tb = $('tb'); const p = S.paper; if (tb) tb.innerHTML = '<h1>' + esc(p.title || 'Untitled paper') + '</h1>' + (p.subtitle ? '<div class="sub">' + esc(p.subtitle) + '</div>' : '') + (p.authorLine ? '<div class="au">' + esc(p.authorLine) + '</div>' : ''); sideSoon(); }, 300); $('pTitle').textContent = S.paper.title; }
});

/* hash routing */
function route() {
  const m = location.hash.match(/^#p-([a-z0-9]+)$/);
  if (m) { if (!S.paper || S.paper.id !== m[1]) { if (S.editing) finishEdit(true); flushSave(); openPaper(m[1]); } }
  else if (S.paper || $('home').classList.contains('hide')) { if (S.editing) finishEdit(true); flushSave(); S.paper = null; renderHome(); }
}
window.addEventListener('hashchange', route);

/* keep an unsaved paragraph across a page update */
let hotData = null;
function restoreHot() {
  const d = hotData; hotData = null;
  if (!d || !S.paper || d.pid !== S.paper.id || !d.editing) return;
  const b = S.blocks[findB(d.editing)]; if (!b || S.readOnly) return;
  if (typeof d.text === 'string' && b.t !== 'tbl' && d.text !== b.text) { b.text = d.text; scheduleSave(); }
  renderPaper(); startEdit(d.editing);
}
const hot = window.claude && window.claude.hot;
if (hot) {
  hot.snapshot(() => { const b = S.editing && S.blocks[findB(S.editing)]; return { pid: S.paper && S.paper.id, editing: S.editing, text: b && b.t !== 'tbl' ? b.text : null }; });
}

/* ---------------- boot ---------------- */
async function boot(data) {
  if (LOCAL) drvHandleReturn();
  hotData = data || null;
  S.prefs = normPrefs(null); applyPrefs();
  showSave();
  await Store.init();
  showSave();
  await loadAll();
  applyPrefs();
  renderHome();
  initLocalUi();
  driveStart();
  route();
  const idle = window.requestIdleCallback || ((f) => setTimeout(f, 1500));
  idle(() => { loadLib('mammoth').catch(() => { }); loadLib('docx').catch(() => { }); });
}
if (hot && hot.ready) hot.ready(boot); else boot(hot && hot.data);
}
