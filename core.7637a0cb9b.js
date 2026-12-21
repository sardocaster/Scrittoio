/* Scrittoio core: parsing, structure detection, citations, references and Word export.
   Plain script: defines window.PE in the browser, module.exports in Node (for tests). */
(function (root) {
  'use strict';
  const PE = {};
  const uid = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-3);
  PE.uid = uid;
  const YEAR = '(?:1[5-9]\\d\\d|20\\d\\d)';

  /* ---------------- inline markup ----------------
     *italic*  **bold**  ^[footnote text]  [@key]  [@key, 23]  [@a; @b]  [-@key] (year only)
     Backslash escapes * [ ] ^ \  */
  function findClose(s, i) {
    let d = 0;
    for (let j = i; j < s.length; j++) {
      const c = s[j];
      if (c === '\\') { j++; continue; }
      if (c === '[') d++;
      else if (c === ']') { d--; if (d === 0) return j; }
    }
    return -1;
  }
  function parseCite(inner) {
    const items = [];
    for (let p of inner.split(';')) {
      p = p.trim();
      const m = p.match(/^(-?)@([^\s,;\]]+)\s*(?:,\s*(.*))?$/);
      if (!m) return null;
      items.push({ key: m[2], sup: !!m[1], loc: (m[3] || '').trim() });
    }
    return items.length ? items : null;
  }
  PE.parseInline = function (s) {
    s = s || '';
    const out = []; let b = false, it = false, buf = '';
    const flush = () => { if (buf) { out.push({ t: 'text', text: buf, b, i: it }); buf = ''; } };
    for (let i = 0; i < s.length; i++) {
      const c = s[i];
      if (c === '\\' && i + 1 < s.length && '*[]^\\'.includes(s[i + 1])) { buf += s[i + 1]; i++; continue; }
      if (c === '^' && s[i + 1] === '[') {
        const j = findClose(s, i + 1);
        if (j > 0) { flush(); out.push({ t: 'note', text: s.slice(i + 2, j) }); i = j; continue; }
      }
      if (c === '[' && (s[i + 1] === '@' || (s[i + 1] === '-' && s[i + 2] === '@'))) {
        const j = findClose(s, i);
        if (j > 0) {
          const items = parseCite(s.slice(i + 1, j));
          if (items) { flush(); out.push({ t: 'cite', items, b, i: it }); i = j; continue; }
        }
      }
      if (c === '*') { flush(); if (s[i + 1] === '*') { b = !b; i++; } else it = !it; continue; }
      buf += c;
    }
    flush();
    return out;
  };
  PE.citeKeys = function (s) {
    const keys = [];
    const walk = (txt) => PE.parseInline(txt).forEach(g => {
      if (g.t === 'cite') g.items.forEach(x => keys.push(x.key));
      else if (g.t === 'note') walk(g.text);
    });
    walk(s);
    return keys;
  };
  PE.plain = function (s, refs, style) {
    return PE.parseInline(s).map(g => g.t === 'text' ? g.text : g.t === 'cite' ? (refs ? PE.formatCite(g.items, refs, style) : '') : '').join('');
  };
  PE.words = function (s) { const t = PE.plain(s).trim(); return t ? t.split(/\s+/).length : 0; };

  function escText(t) {
    t = t.replace(/\\/g, '\\\\').replace(/\*/g, '\\*').replace(/\^\[/g, '\\^[');
    let d = 0, ok = true;
    for (const c of t) { if (c === '[') d++; else if (c === ']') { d--; if (d < 0) ok = false; } }
    if (d !== 0) ok = false;
    if (!ok) t = t.replace(/\[/g, '\\[').replace(/\]/g, '\\]');
    else t = t.replace(/\[(-?@)/g, '\\[$1');
    return t;
  }
  /* segs: [{text,b,i}] or {raw} -> markup string */
  PE.segsToMarkup = function (segs) {
    const m = [];
    for (const s of segs) {
      if (s.raw != null) { m.push({ raw: s.raw }); continue; }
      if (!s.text) continue;
      const last = m[m.length - 1];
      if (last && last.raw == null && last.b === !!s.b && last.i === !!s.i) last.text += s.text;
      else m.push({ text: s.text, b: !!s.b, i: !!s.i });
    }
    return m.map(s => {
      if (s.raw != null) return s.raw;
      const mk = (s.b ? '**' : '') + (s.i ? '*' : '');
      if (!mk || !s.text.trim()) return escText(s.text);
      const lead = s.text.match(/^\s*/)[0], trail = s.text.match(/\s*$/)[0];
      const core = s.text.trim();
      return lead + mk + escText(core) + mk.split('').reverse().join('') + trail;
    }).join('').replace(/\s+/g, ' ').trim();
  };

  /* ---------------- import: HTML (from mammoth), Markdown, plain text ---------------- */
  function nodeSegs(node, notes, st, segs, stats) {
    for (const n of Array.from(node.childNodes)) {
      if (n.nodeType === 3) { segs.push({ text: n.nodeValue, b: st.b, i: st.i }); continue; }
      if (n.nodeType !== 1) continue;
      const tag = n.tagName.toLowerCase();
      if (tag === 'sup' || tag === 'a') {
        const a = tag === 'a' ? n : n.querySelector('a');
        const href = a && a.getAttribute('href') || '';
        const m = href.match(/^#((?:foot|end)note-[\w-]+)$/);
        if (m && !/-ref-/.test(m[1])) {
          const txt = notes[m[1]];
          if (txt != null) { segs.push({ raw: '^[' + txt + ']' }); stats.notes++; }
          continue;
        }
      }
      if (tag === 'img') { stats.images++; continue; }
      if (tag === 'br') { segs.push({ text: ' ', b: st.b, i: st.i }); continue; }
      const ns = { b: st.b || tag === 'strong' || tag === 'b', i: st.i || tag === 'em' || tag === 'i' };
      nodeSegs(n, notes, ns, segs, stats);
    }
    return segs;
  }
  function markupOf(node, notes, stats) { return PE.segsToMarkup(nodeSegs(node, notes, { b: false, i: false }, [], stats)); }

  PE.htmlToDraft = function (html, parser) {
    const doc = parser.parseFromString('<!DOCTYPE html><html><body>' + html + '</body></html>', 'text/html');
    const stats = { notes: 0, images: 0, tables: 0, styledHeadings: 0 };
    const notes = {};
    const noteLists = new Set();
    doc.querySelectorAll('li[id^="footnote-"], li[id^="endnote-"]').forEach(li => {
      li.querySelectorAll('a[href*="-ref-"]').forEach(a => a.remove());
      const parts = Array.from(li.children).length ? Array.from(li.children) : [li];
      notes[li.id] = parts.map(p => markupOf(p, {}, stats)).filter(Boolean).join(' ').trim();
      if (li.parentElement) noteLists.add(li.parentElement);
    });
    noteLists.forEach(ol => ol.remove());
    const blocks = []; let title = '', subtitle = '', authorLine = '';
    const push = (b) => { b.id = uid(); blocks.push(b); };
    const listItems = (list, depth) => {
      for (const li of Array.from(list.children)) {
        if (li.tagName.toLowerCase() !== 'li') continue;
        const clone = li.cloneNode(true);
        clone.querySelectorAll('ul,ol').forEach(x => x.remove());
        const text = markupOf(clone, notes, stats);
        if (text) push({ t: 'li', ord: list.tagName.toLowerCase() === 'ol', lvl: depth, text });
        li.querySelectorAll(':scope > ul, :scope > ol').forEach(sub => listItems(sub, depth + 1));
      }
    };
    for (const el of Array.from(doc.body.children)) {
      const tag = el.tagName.toLowerCase();
      if (/^h[1-6]$/.test(tag)) {
        const text = markupOf(el, notes, stats);
        if (!text) continue;
        if (el.classList.contains('doc-title') && !title) { title = PE.plain(text); continue; }
        stats.styledHeadings++;
        push({ t: 'h', lvl: Math.min(4, +tag[1]), text: text.replace(/^\*\*(.*)\*\*$/, '$1') });
      } else if (tag === 'p') {
        const imgs = el.querySelectorAll('img').length;
        const text = markupOf(el, notes, stats);
        if (el.classList.contains('doc-subtitle') && !subtitle) { subtitle = PE.plain(text); continue; }
        if (el.classList.contains('doc-author') && !authorLine) { authorLine = PE.plain(text); continue; }
        if (imgs && !PE.plain(text).trim()) { push({ t: 'fig', text: 'Image ' + stats.images + ' from the original draft' }); continue; }
        if (!text) continue;
        push({ t: el.classList.contains('quote') ? 'q' : 'p', text });
      } else if (tag === 'blockquote') {
        const ps = el.querySelectorAll('p');
        (ps.length ? Array.from(ps) : [el]).forEach(p => { const text = markupOf(p, notes, stats); if (text) push({ t: 'q', text }); });
      } else if (tag === 'ul' || tag === 'ol') {
        listItems(el, 0);
      } else if (tag === 'table') {
        stats.tables++;
        const rows = Array.from(el.querySelectorAll('tr')).map(tr => Array.from(tr.children).map(td => markupOf(td, notes, stats)));
        if (rows.length) push({ t: 'tbl', rows, text: '' });
      } else {
        const text = markupOf(el, notes, stats);
        if (text) push({ t: 'p', text });
      }
    }
    return { title, subtitle, authorLine, blocks, stats };
  };

  PE.mdToDraft = function (src) {
    const stats = { notes: 0, images: 0, tables: 0, styledHeadings: 0 };
    src = src.replace(/\r\n?/g, '\n');
    const defs = {};
    src = src.replace(/^\[\^([^\]]+)\]:\s*(.+(?:\n(?: {2,}|\t).+)*)/gm, (m, id, txt) => { defs[id] = txt.replace(/\s+/g, ' ').trim(); return ''; });
    const conv = (t) => {
      t = t.replace(/\[\^([^\]]+)\]/g, (m, id) => defs[id] != null ? (stats.notes++, '^[' + defs[id] + ']') : m);
      t = t.replace(/(^|[\s(])_([^_\n]+)_(?=$|[\s.,;:!?)])/g, '$1*$2*');
      t = t.replace(/!\[[^\]]*\]\([^)]*\)/g, () => { stats.images++; return ''; });
      t = t.replace(/\[([^\]@^][^\]]*)\]\((https?:[^)]+)\)/g, '$1');
      return t.replace(/\s+/g, ' ').trim();
    };
    const blocks = []; let title = '';
    const push = (b) => { if (b.text || b.t === 'tbl') { b.id = uid(); blocks.push(b); } };
    for (const chunk of src.split(/\n\s*\n/)) {
      const lines = chunk.split('\n').filter(l => l.trim());
      if (!lines.length) continue;
      let para = [];
      const flushPara = () => { if (para.length) push({ t: 'p', text: conv(para.join(' ')) }); para = []; };
      if (lines.every(l => /^\s*\|/.test(l))) {
        stats.tables++;
        const rows = lines.filter(l => !/^\s*\|?\s*:?-{2,}/.test(l)).map(l => l.trim().replace(/^\||\|$/g, '').split('|').map(c => conv(c)));
        push({ t: 'tbl', rows, text: '' });
        continue;
      }
      for (const l of lines) {
        let m;
        if ((m = l.match(/^(#{1,6})\s+(.*?)\s*#*$/))) {
          flushPara();
          if (m[1].length === 1 && !title && !blocks.length) { title = conv(m[2]).replace(/\*/g, ''); continue; }
          stats.styledHeadings++;
          push({ t: 'h', lvl: Math.min(4, m[1].length), text: conv(m[2]) });
        } else if ((m = l.match(/^\s*>\s?(.*)$/))) { flushPara(); push({ t: 'q', text: conv(m[1]) }); }
        else if ((m = l.match(/^(\s*)[-*+]\s+(.*)$/))) { flushPara(); push({ t: 'li', ord: false, lvl: Math.min(3, Math.floor(m[1].length / 2)), text: conv(m[2]) }); }
        else if ((m = l.match(/^(\s*)\d+[.)]\s+(.*)$/)) && (para.length === 0)) { push({ t: 'li', ord: true, lvl: Math.min(3, Math.floor(m[1].length / 2)), text: conv(m[2]) }); }
        else para.push(l.trim());
      }
      flushPara();
    }
    // titles found before any heading count as headings shift
    if (title) { const hs = blocks.filter(b => b.t === 'h'); if (hs.length && Math.min(...hs.map(h => h.lvl)) > 1) { const d = Math.min(...hs.map(h => h.lvl)) - 1; hs.forEach(h => h.lvl -= d); } }
    return { title, subtitle: '', blocks, stats };
  };

  PE.txtToDraft = function (src) {
    src = src.replace(/\r\n?/g, '\n');
    let paras = src.split(/\n\s*\n/);
    if (paras.length < 3) paras = src.split('\n');
    const blocks = paras.map(p => p.replace(/\s+/g, ' ').trim()).filter(Boolean).map(t => ({ id: uid(), t: 'p', text: escText(t) }));
    return { title: '', subtitle: '', blocks, stats: { notes: 0, images: 0, tables: 0, styledHeadings: 0 } };
  };

  /* ---------------- structure detection ---------------- */
  const SECTION_WORDS = /^(abstract|keywords?|introduction|background|context|literature review|method(s|ology)?|materials and methods|results|findings|discussion|analysis|conclusions?|concluding remarks|acknowledge?ments?|notes|endnotes|references|bibliography|works cited|reference list|sources|appendix( [a-z0-9]+)?|appendices|case stud(y|ies)|preface|epilogue|postscript)\.?$/i;
  const REF_HEAD = /^(references|bibliography|works cited|reference list|list of references|sources|literature( cited)?|select bibliography)\.?$/i;
  PE.REF_HEAD = REF_HEAD;

  function headingGuess(b) {
    if (b.t !== 'p') return 0;
    const raw = b.text, p = PE.plain(raw).trim();
    if (!p || p.length > 120 || /\^\[|\[-?@/.test(raw)) return 0;
    const endsSentence = /[.;:,]$/.test(p) && !/^\d+(\.\d+)*\.?$/.test(p.split(/\s/)[0] + (p.endsWith('.') ? '' : ''));
    let m;
    if ((m = p.match(/^(\d+(?:\.\d+){0,3})\.?\s+(\S.*)$/)) && !/[.;:]$/.test(m[2]) && m[2].split(/\s+/).length <= 14 && /^[A-Z\u00C0-\u024F'"“‘(]/.test(m[2])) return m[1].split('.').filter(Boolean).length;
    if ((m = p.match(/^([IVXLC]+)\.\s+(\S.*)$/)) && !/[.;]$/.test(m[2]) && m[2].split(/\s+/).length <= 14) return 1;
    if ((m = p.match(/^([A-H])\.\s+([A-Z].*)$/)) && !/[.;]$/.test(m[2]) && m[2].split(/\s+/).length <= 10) return 2;
    if (SECTION_WORDS.test(p)) return 1;
    const wholeBold = /^\*\*[^*].*\*\*$/.test(raw) || /^\*\*\*.*\*\*\*$/.test(raw);
    const wholeItal = /^\*[^*].*\*$/.test(raw) && !/\*\s+\*/.test(raw.slice(1, -1));
    if (wholeBold && !endsSentence && p.split(/\s+/).length <= 16) return 2;
    if (p.length >= 4 && p === p.toUpperCase() && /[A-Z]/.test(p) && !endsSentence && p.split(/\s+/).length <= 12) return 1;
    if (wholeItal && !endsSentence && p.split(/\s+/).length <= 10) return 3;
    return 0;
  }

  PE.detectStructure = function (draft) {
    const blocks = draft.blocks;
    const styled = blocks.some(b => b.t === 'h');
    let guessed = 0;
    const takeSubtitle = () => {
      const s = blocks[0];
      if (!draft.subtitle && s && s.t === 'p' && /^\*[^*].*\*$/.test(s.text) && PE.plain(s.text).length < 160 && !/[.]$/.test(PE.plain(s.text))) { draft.subtitle = PE.plain(s.text); blocks.shift(); }
    };
    if (draft.title) takeSubtitle();
    if (!draft.title && blocks.length > 1) {
      const f = blocks[0], p = PE.plain(f.text || '');
      if ((f.t === 'p' || f.t === 'h') && p.length > 0 && p.length < 180 && !/[.;,]$/.test(p) && !SECTION_WORDS.test(p) && !/^\d/.test(p)) {
        draft.title = p.replace(/\s+/g, ' ').trim(); blocks.shift();
        takeSubtitle();
      }
    }
    for (const b of blocks) {
      const lvl = headingGuess(b);
      if (lvl && (!styled || /^\d+(\.\d+)*\.?\s|^[IVXLC]+\.\s/.test(PE.plain(b.text)) || SECTION_WORDS.test(PE.plain(b.text).trim()))) {
        b.t = 'h'; b.lvl = Math.min(4, lvl); b.text = b.text.replace(/^\*\*\*?(.*?)\*?\*\*$/, '$1').replace(/^\*(.*)\*$/, '$1'); guessed++;
      }
    }
    const hs = blocks.filter(b => b.t === 'h');
    if (hs.length) { const min = Math.min(...hs.map(h => h.lvl)); if (min > 1) hs.forEach(h => h.lvl -= (min - 1)); }
    draft.stats = Object.assign(draft.stats || {}, { guessedHeadings: guessed });
    return draft;
  };

  /* ---------------- references: parsing ---------------- */
  const stripMk = (s) => PE.plain(s || '');
  PE.normName = (s) => (s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z]/g, '');

  PE.parseAuthors = function (str) {
    str = (str || '').replace(/\(\s*eds?\.?\s*\)|,?\s+eds?\.(?=$|[,;\s])|,?\s+editors?$/gi, '').replace(/\bet al\.?/gi, '').replace(/[.,;:\s]+$/, '').trim();
    if (!str) return [];
    const out = [];
    const pieces = str.split(/\s*(?:;|\s&\s|,?\s+and\s+)\s*/).filter(Boolean);
    for (const piece of pieces) {
      const toks = piece.split(/\s*,\s*/).filter(Boolean);
      if (toks.length === 1) {
        const w = toks[0].split(/\s+/);
        if (w.length > 1 && w.length <= 4 && w.every(x => /^[A-Z\u00C0-\u024F]/.test(x) || /^(de|da|di|van|von|der|del|della|la|le|du|dos)$/i.test(x))) {
          let k = w.length - 1;
          while (k > 1 && /^(de|da|di|van|von|der|del|della|la|le|du|dos)$/i.test(w[k - 1])) k--;
          out.push({ family: w.slice(k).join(' '), given: w.slice(0, k).join(' ') });
        } else out.push({ family: toks[0], given: '' });
        continue;
      }
      out.push({ family: toks[0], given: toks[1] });
      for (let k = 2; k < toks.length; k++) {
        const t = toks[k];
        if (/\s/.test(t) && !/^([A-Z]\.?\s?)+$/.test(t)) {
          const w = t.split(/\s+/); out.push({ family: w[w.length - 1], given: w.slice(0, -1).join(' ') });
        } else { out.push({ family: t, given: toks[k + 1] || '' }); k++; }
      }
    }
    return out.filter(a => a.family);
  };

  PE.parseRefString = function (mk) {
    const ref = { id: uid(), type: 'other', authors: [], editors: [], year: '', title: '', container: '', volume: '', issue: '', pages: '', publisher: '', place: '', edition: '', url: '', doi: '', accessed: '', raw: mk, useRaw: true };
    const plainAll = stripMk(mk);
    const yre = new RegExp('\\(?\\b(' + YEAR + '[a-z]?)\\b\\)?|\\(?\\bn\\.\\s?d\\.\\)?', 'i');
    let ym = mk.match(yre);
    let authorEnd, after;
    const firstStop = (() => { const r = /\.\s/g; let m; while ((m = r.exec(mk))) { const pre = mk.slice(0, m.index); if (!/(^|[\s.,])[A-Z]$/.test(pre) && !/\b(eds?|et al|Jr|Sr|St)$/i.test(pre)) return m.index; } return -1; })();
    if (ym && ym.index < 160 && !/["“‘*]/.test(mk.slice(0, ym.index))) {
      authorEnd = ym.index; after = mk.slice(ym.index + ym[0].length);
      ref.year = /n\.\s?d/i.test(ym[0]) ? 'n.d.' : ym[1];
    } else {
      authorEnd = firstStop >= 0 ? firstStop : 0; after = mk.slice(authorEnd);
      const all = plainAll.match(new RegExp('\\b(' + YEAR + '[a-z]?)\\b', 'g'));
      ref.year = all ? all[all.length - 1] : 'n.d.';
    }
    const authStr = stripMk(mk.slice(0, authorEnd));
    const isEd = /\(\s*eds?\.?\s*\)|,\s*eds?\.|\beditors?\b/i.test(authStr);
    const names = PE.parseAuthors(authStr);
    if (isEd) ref.editors = names; else ref.authors = names;
    after = after.replace(/^[\s.,:;)]+/, '');
    let m;
    if ((m = after.match(/^["“‘']([^"”’]+?)[,.]?["”’']/))) {
      ref.title = m[1].replace(/[.,]$/, ''); after = after.slice(m[0].length);
      const c = after.match(/\*([^*]+)\*/);
      if (c) { ref.container = c[1].replace(/[.,]$/, ''); ref.type = /\bIn\b|\bin\b/.test(after.slice(0, c.index)) ? 'chapter' : 'article'; }
    } else if ((m = after.match(/^\*([^*]+)\*/))) {
      ref.title = m[1].replace(/[.,]$/, ''); ref.type = 'book'; after = after.slice(m[0].length);
    } else {
      const t = after.match(/^([^.]+)\./); if (t) { ref.title = stripMk(t[1]).trim(); after = after.slice(t[0].length); }
      const c = after.match(/\*([^*]+)\*/); if (c) { ref.container = c[1].replace(/[.,]$/, ''); ref.type = 'article'; }
    }
    const pl = stripMk(after);
    if ((m = pl.match(/\b(\d+)\s*\((\d+[\w/–-]*)\)/))) { ref.volume = m[1]; ref.issue = m[2]; }
    else { if ((m = pl.match(/\bvol\.?\s*(\d+)/i))) ref.volume = m[1]; if ((m = pl.match(/\bno\.?\s*(\d+)/i))) ref.issue = m[1]; }
    if ((m = pl.match(/(?:pp?\.\s*|:\s*|,\s*)(\d+)\s*[–—-]\s*(\d+)/))) ref.pages = m[1] + '–' + m[2];
    if ((m = plainAll.match(/\b(10\.\d{4,9}\/[^\s>,]+[^\s>,.])/))) ref.doi = m[1];
    if ((m = plainAll.match(/https?:\/\/[^\s>]+[^\s>.,)]/))) ref.url = m[0];
    if ((m = pl.match(/\b(PhD|doctoral|master'?s|MPhil|MA|MSc)\b[^.,]*\b(thesis|dissertation|diss\.)/i))) ref.type = 'thesis';
    if (ref.type === 'book' || ref.type === 'chapter' || ref.type === 'other') {
      if ((m = pl.match(/([A-Z][A-Za-z\u00C0-\u024F .'-]{2,40}):\s*([^.,;:]{2,80})/))) { ref.place = m[1].trim(); ref.publisher = m[2].trim(); }
    }
    if (ref.type === 'book' && !ref.publisher && (m = stripMk(after).match(/^\s*[,.]?\s*([^,.:]{3,80}),\s*([^,.:]{2,40})\.?\s*$/))) { ref.publisher = m[1].trim(); ref.place = m[2].trim(); }
    if (ref.type === 'other' && ref.url && !ref.container) ref.type = 'web';
    if (ref.type === 'other' && ref.title && !ref.container) ref.type = 'book';
    return ref;
  };

  PE.makeKey = function (ref, taken) {
    const a = (ref.authors[0] || ref.editors[0] || {}).family || (ref.title || 'anon').split(/\s+/)[0];
    const w = (ref.title || '').replace(/^(the|a|an|il|la|le|lo|gli|i)\s+/i, '').split(/\s+/)[0] || '';
    let base = (PE.normName(a) || 'ref') + (String(ref.year || '').replace(/[^0-9a-z]/gi, '') || 'nd') + PE.normName(w).slice(0, 12);
    let k = base, n = 2;
    while (taken.has(k)) k = base + '-' + n++;
    taken.add(k);
    return k;
  };

  PE.sameRef = function (a, b) {
    const fa = PE.normName(((a.authors[0] || a.editors[0]) || {}).family), fb = PE.normName(((b.authors[0] || b.editors[0]) || {}).family);
    if (!fa || fa !== fb || String(a.year) !== String(b.year)) return false;
    const ta = PE.normName(a.title).slice(0, 25), tb = PE.normName(b.title).slice(0, 25);
    return !!ta && ta === tb;
  };

  /* Find the reference list in a draft, take it out of the body and parse its entries. */
  PE.extractReferenceList = function (draft) {
    const bl = draft.blocks;
    let start = -1;
    for (let i = bl.length - 1; i >= 0; i--) if (bl[i].t === 'h' && REF_HEAD.test(PE.plain(bl[i].text).trim())) { start = i; break; }
    if (start < 0) return { heading: '', entries: [] };
    const lvl = bl[start].lvl;
    let end = start + 1;
    while (end < bl.length && !(bl[end].t === 'h' && bl[end].lvl <= lvl)) end++;
    const items = bl.slice(start + 1, end).filter(b => b.t === 'p' || b.t === 'li' || b.t === 'q');
    const heading = PE.plain(bl[start].text).trim();
    bl.splice(start, end - start);
    return { heading, entries: items.map(b => PE.parseRefString(b.text)) };
  };

  /* Turn written author-date citations into citation tokens where they match the library. */
  PE.linkCitations = function (blocks, refs) {
    const idx = {};
    for (const r of refs) {
      const fam = PE.normName(((r.authors[0] || r.editors[0]) || {}).family);
      if (!fam) continue;
      const y = String(r.year || '').toLowerCase();
      (idx[fam + '|' + y] = idx[fam + '|' + y] || []).push(r);
      const yb = y.replace(/[a-z]$/, '');
      if (yb !== y) (idx[fam + '|' + yb + '*'] = idx[fam + '|' + yb + '*'] || []).push(r);
    }
    const find = (name, year) => {
      const fam = PE.normName(name); const y = year.toLowerCase();
      let c = idx[fam + '|' + y];
      if (c && c.length === 1) return c[0];
      return null;
    };
    const firstSurname = (names) => {
      names = names.replace(/\bet al\.?/i, '').trim();
      const n = names.split(/\s+(?:and|&)\s+|,\s*/)[0].trim();
      const w = n.split(/\s+/);
      // allow particles: "van der Berg", "De Stefano"
      return w.length > 1 && /^(de|da|di|van|von|der|del|della|la|le|du|dos)$/i.test(w[0]) ? n : w[w.length - 1];
    };
    let linked = 0; const unmatched = [];
    const yr = new RegExp('^(' + YEAR + '[a-z]?)(?:\\s*,\\s*(.+))?$');
    const full = new RegExp('^(.+?),?\\s+(' + YEAR + '[a-z]?)(?:\\s*,\\s*(.+))?$');
    const fix = (text) => {
      // skip footnotes' own text handled recursively
      return text.replace(/\(([^()]*\d{4}[^()]*)\)/g, (whole, inner, offset, s) => {
        if (/\[-?@/.test(inner)) return whole;
        const parts = inner.split(/\s*;\s*/);
        const items = [];
        for (let part of parts) {
          part = part.trim();
          let m;
          if ((m = part.match(yr))) {
            if (items.length) {
              const prev = items[items.length - 1];
              const r = find(prev.surname, m[1]); if (!r) return fail(whole);
              items.push({ key: r.key, sup: prev.sup, loc: m[2] || '', surname: prev.surname }); continue;
            }
            const pre = stripMk(s.slice(Math.max(0, offset - 80), offset));
            const nm = pre.match(/([A-Z\u00C0-\u024F][\p{L}'’-]+)(?:\s+(?:and|&)\s+[A-Z\u00C0-\u024F][\p{L}'’-]+|\s+et al\.?)?[’']?s?\s*$/u);
            if (!nm) return fail(whole);
            const r = find(nm[1], m[1]); if (!r) return fail(whole);
            items.push({ key: r.key, sup: true, loc: m[2] || '', surname: nm[1] });
            continue;
          }
          if ((m = part.match(full))) {
            let loc = m[3] || '';
            const extraYears = [];
            while (new RegExp('^' + YEAR + '[a-z]?(\\s*,|$)').test(loc)) { const mm = loc.match(new RegExp('^(' + YEAR + '[a-z]?)\\s*,?\\s*')); extraYears.push(mm[1]); loc = loc.slice(mm[0].length); }
            const sn = firstSurname(stripMk(m[1]));
            const r = find(sn, m[2]); if (!r) return fail(whole);
            if (extraYears.length) {
              items.push({ key: r.key, sup: false, loc: '', surname: sn });
              for (let k = 0; k < extraYears.length; k++) { const r2 = find(sn, extraYears[k]); if (!r2) return fail(whole); items.push({ key: r2.key, sup: true, loc: k === extraYears.length - 1 ? loc : '', surname: sn }); }
            } else items.push({ key: r.key, sup: false, loc, surname: sn });
            continue;
          }
          return fail(whole);
        }
        linked += items.length;
        return '[' + items.map(x => (x.sup ? '-@' : '@') + x.key + (x.loc ? ', ' + x.loc : '')).join('; ') + ']';
      });
    };
    function fail(w) { if (new RegExp('\\b' + YEAR).test(w) && /[A-Z]/.test(w) || /^\(\d{4}/.test(w)) unmatched.push(stripMk(w)); return w; }
    const fixAll = (text) => {
      // handle footnote contents too
      let out = '', i = 0;
      while (i < text.length) {
        const j = text.indexOf('^[', i);
        if (j < 0 || (j > 0 && text[j - 1] === '\\')) { out += fix(text.slice(i)); break; }
        const k = findClose(text, j + 1);
        if (k < 0) { out += fix(text.slice(i)); break; }
        out += fix(text.slice(i, j)) + '^[' + fixAll(text.slice(j + 2, k)) + ']';
        i = k + 1;
      }
      return out;
    };
    for (const b of blocks) {
      if (b.t === 'tbl') { b.rows = b.rows.map(r => r.map(fixAll)); continue; }
      if (b.text) b.text = fixAll(b.text);
    }
    return { linked, unmatched };
  };

  /* ---------------- BibTeX ---------------- */
  const TEX = { "\\'": { a: 'á', e: 'é', i: 'í', o: 'ó', u: 'ú', A: 'Á', E: 'É', I: 'Í', O: 'Ó', U: 'Ú', c: 'ć', n: 'ń', s: 'ś', z: 'ź', y: 'ý' }, '\\`': { a: 'à', e: 'è', i: 'ì', o: 'ò', u: 'ù', A: 'À', E: 'È', I: 'Ì', O: 'Ò', U: 'Ù' }, '\\"': { a: 'ä', e: 'ë', i: 'ï', o: 'ö', u: 'ü', A: 'Ä', O: 'Ö', U: 'Ü' }, '\\^': { a: 'â', e: 'ê', i: 'î', o: 'ô', u: 'û' }, '\\~': { a: 'ã', n: 'ñ', o: 'õ', N: 'Ñ' }, '\\c': { c: 'ç', C: 'Ç' } };
  function detex(s) {
    s = s.replace(/\{?\\([`'"^~c])\s*\{?\\?([A-Za-z])\}?\}?/g, (m, a, ch) => (TEX['\\' + a] || {})[ch] || ch);
    s = s.replace(/\\ss\b/g, 'ß').replace(/\\o\b/g, 'ø').replace(/\\&/g, '&').replace(/---/g, '—').replace(/--/g, '–').replace(/~/g, ' ');
    s = s.replace(/\\emph\{([^}]*)\}|\\textit\{([^}]*)\}/g, (m, a, b) => a || b);
    return s.replace(/[{}]/g, '').replace(/\s+/g, ' ').trim();
  }
  PE.parseBibtex = function (src) {
    const out = [];
    let i = 0;
    while ((i = src.indexOf('@', i)) >= 0) {
      const m = src.slice(i).match(/^@(\w+)\s*[{(]\s*([^,\s]+)\s*,/);
      if (!m) { i++; continue; }
      const type = m[1].toLowerCase();
      if (/^(comment|string|preamble)$/.test(type)) { i++; continue; }
      let j = i + m[0].length, depth = 1; const startBody = j;
      while (j < src.length && depth > 0) { if (src[j] === '{') depth++; else if (src[j] === '}') depth--; j++; }
      const body = src.slice(startBody, j - 1);
      const f = {};
      const re = /(\w[\w-]*)\s*=\s*/g; let mm;
      while ((mm = re.exec(body))) {
        let k = re.lastIndex, val = '';
        if (body[k] === '{') { let d = 0, s = k; for (; k < body.length; k++) { if (body[k] === '{') d++; else if (body[k] === '}') { d--; if (d === 0) break; } } val = body.slice(s + 1, k); k++; }
        else if (body[k] === '"') { const e = body.indexOf('"', k + 1); val = body.slice(k + 1, e); k = e + 1; }
        else { const e = body.slice(k).search(/[,\n}]/); val = body.slice(k, e < 0 ? undefined : k + e); k += e < 0 ? val.length : e; }
        f[mm[1].toLowerCase()] = val; re.lastIndex = k;
      }
      const names = (v) => (v ? (/^\s*\{[^{}]*\}\s*$/.test(v) ? [{ family: detex(v), given: '' }] : detex(v).split(/\s+and\s+/i).map(n => {
        n = n.trim(); if (!n) return null;
        if (n.includes(',')) { const [fam, ...g] = n.split(','); return { family: fam.trim(), given: g.join(',').trim() }; }
        const w = n.split(/\s+/); return w.length === 1 ? { family: w[0], given: '' } : { family: w[w.length - 1], given: w.slice(0, -1).join(' ') };
      }).filter(Boolean)) : []);
      const tmap = { article: 'article', book: 'book', incollection: 'chapter', inbook: 'chapter', inproceedings: 'chapter', conference: 'chapter', phdthesis: 'thesis', mastersthesis: 'thesis', thesis: 'thesis', techreport: 'report', report: 'report', online: 'web', misc: f.url ? 'web' : 'other', unpublished: 'other' };
      out.push({
        id: uid(), key: m[2], type: tmap[type] || 'other',
        authors: names(f.author), editors: names(f.editor),
        year: detex(f.year || (f.date || '').slice(0, 4) || ''),
        title: detex(f.title || ''), container: detex(f.journal || f.journaltitle || f.booktitle || ''),
        volume: detex(f.volume || ''), issue: detex(f.number || f.issue || ''), pages: detex(f.pages || '').replace(/-+/g, '–'),
        publisher: detex(f.publisher || f.school || f.institution || f.organization || ''), place: detex(f.address || f.location || ''),
        edition: detex(f.edition || ''), url: (f.url || '').trim(), doi: (f.doi || '').trim(), accessed: detex(f.urldate || ''),
        thesisType: type === 'phdthesis' ? 'PhD thesis' : type === 'mastersthesis' ? "Master's thesis" : detex(f.type || ''),
        raw: '', useRaw: false
      });
      i = j;
    }
    return out;
  };
  PE.toBibtex = function (refs) {
    const t = { article: 'article', book: 'book', chapter: 'incollection', thesis: 'phdthesis', report: 'techreport', web: 'online', other: 'misc' };
    const nm = (l) => l.map(a => a.given ? a.family + ', ' + a.given : '{' + a.family + '}').join(' and ');
    return refs.map(r => {
      const f = [['author', nm(r.authors)], ['editor', nm(r.editors)], ['year', r.year], ['title', stripMk(r.title)], [r.type === 'article' ? 'journal' : 'booktitle', stripMk(r.container)], ['volume', r.volume], ['number', r.issue], ['pages', (r.pages || '').replace(/–/g, '--')], ['publisher', r.publisher], ['address', r.place], ['edition', r.edition], ['doi', r.doi], ['url', r.url], ['note', r.useRaw ? stripMk(r.raw) : '']].filter(x => x[1]);
      return '@' + t[r.type || 'other'] + '{' + r.key + ',\n' + f.map(([k, v]) => '  ' + k + ' = {' + v + '}').join(',\n') + '\n}';
    }).join('\n\n');
  };

  /* ---------------- formatting: citations and reference list ---------------- */
  PE.STYLES = { chicago: 'Chicago author-date (17th ed.)', 'chicago-nb': 'Chicago notes and bibliography (17th ed.)', harvard: 'Harvard (AGPS, Australian)' };
  const initials = (g) => (g || '').split(/[\s.]+/).filter(Boolean).map(w => w.split('-').map(x => x[0] ? x[0].toUpperCase() : '').join('-')).join('');
  const names = (r) => r.authors.length ? r.authors : r.editors.length ? r.editors : [];
  function fullYear(r, sfx) { return (r.year || 'n.d.') + (sfx && !/[a-z]$/.test(r.year || '') ? sfx : ''); }

  PE.inTextNames = function (r, style) {
    const n = names(r);
    if (!n.length) return stripMk(r.title).split(/[:.]/)[0] || r.key;
    const f = n.map(a => a.family);
    const and = style === 'harvard' ? ' & ' : ' and ';
    if (f.length === 1) return f[0];
    if (f.length === 2) return f[0] + and + f[1];
    if (f.length === 3) return f[0] + ', ' + f[1] + (style === 'harvard' ? ' & ' : ', and ') + f[2];
    return f[0] + ' et al.';
  };
  // Page locators follow the style: Chicago author-date gives bare numbers (45–47),
  // Harvard (AGPS) puts p. / pp. in front. Other locators (ch. 3, fig. 2) are left alone.
  PE.styleLoc = function (loc, style) {
    loc = (loc || '').trim(); if (!loc) return '';
    const bare = loc.replace(/^pp?\.\s*/i, '');
    if (!/^\d+[a-z]?(\s*[-–]\s*\d+[a-z]?)?(\s*,\s*\d+[a-z]?(\s*[-–]\s*\d+[a-z]?)?)*$/i.test(bare)) return loc;
    const norm = bare.replace(/\s*[-–]\s*/g, '–');
    if (style !== 'harvard') return norm;
    return (/[–,]/.test(norm) ? 'pp. ' : 'p. ') + norm;
  };
  PE.formatCite = function (items, refs, style, sfx) {
    let out = '';
    items.forEach((it, n) => {
      const r = refs[it.key];
      let part;
      if (!r) part = '?' + it.key;
      else {
        const y = fullYear(r, sfx && sfx[r.id]);
        const loc = PE.styleLoc(it.loc, style);
        part = (it.sup ? y : PE.inTextNames(r, style) + ' ' + y) + (loc ? ', ' + loc : '');
      }
      if (n) out += (it.sup && !items[n - 1].loc && !items[0].sup) ? ', ' : '; ';
      out += part;
    });
    return '(' + out + ')';
  };

  const end = (s) => { s = (s || '').trim(); const t = s.replace(/[*"”’]+$/, ''); return /[.?!]$/.test(t) ? s : s + '.'; };
  const it = (s) => s ? '*' + s.replace(/\*/g, '') + '*' : '';
  function chicagoNames(l, isEd) {
    if (!l.length) return '';
    const fmt = l.map((a, i) => i === 0 ? (a.given ? a.family + ', ' + a.given : a.family) : (a.given ? a.given + ' ' + a.family : a.family));
    let s = fmt.length === 1 ? fmt[0] : fmt.length === 2 ? fmt[0] + ', and ' + fmt[1] : fmt.slice(0, -1).join(', ') + ', and ' + fmt[fmt.length - 1];
    if (isEd) s += l.length > 1 ? ', eds' : ', ed';
    return s;
  }
  function natNames(l) { const f = l.map(a => (a.given ? a.given + ' ' : '') + a.family); return f.length <= 2 ? f.join(' and ') : f.slice(0, -1).join(', ') + ', and ' + f[f.length - 1]; }
  function harvardNames(l) { const f = l.map(a => a.family + (a.given ? ', ' + initials(a.given) : '')); return f.length === 1 ? f[0] : f.slice(0, -1).join(', ') + ' & ' + f[f.length - 1]; }
  function harvardInitNames(l) { const f = l.map(a => (a.given ? initials(a.given) + ' ' : '') + a.family); return f.length === 1 ? f[0] : f.slice(0, -1).join(', ') + ' & ' + f[f.length - 1]; }
  const doiUrl = (r) => r.doi ? 'https://doi.org/' + r.doi.replace(/^https?:\/\/(dx\.)?doi\.org\//, '') : r.url || '';

  PE.formatRef = function (r, style, sfx) {
    if (r.useRaw && r.raw) return r.raw;
    if (style === 'chicago-nb') return nbBibliography(r);
    const y = fullYear(r, sfx);
    const ttl = (r.title || '').trim();
    if (style === 'harvard') {
      const au = r.authors.length ? harvardNames(r.authors) : r.editors.length ? harvardNames(r.editors) + (r.editors.length > 1 ? ' (eds)' : ' (ed.)') : it(ttl);
      const pp = r.pages ? (r.type === 'article' ? 'pp. ' : 'pp. ') + r.pages : '';
      const ed = r.edition ? r.edition + (/\d$/.test(r.edition) ? (r.edition == 1 ? 'st' : r.edition == 2 ? 'nd' : r.edition == 3 ? 'rd' : 'th') : '') + ' edn' : '';
      const pub = [r.publisher, r.place].filter(Boolean).join(', ');
      let p;
      switch (r.type) {
        case 'article': p = [au + ' ' + y, "'" + ttl + "'", it(r.container), r.volume && 'vol. ' + r.volume, r.issue && 'no. ' + r.issue, pp]; break;
        case 'chapter': p = [au + ' ' + y, "'" + ttl + "'", 'in ' + (r.editors.length ? harvardInitNames(r.editors) + (r.editors.length > 1 ? ' (eds), ' : ' (ed.), ') : '') + it(r.container), ed, pub, pp]; break;
        case 'thesis': p = [au + ' ' + y, "'" + ttl + "'", r.thesisType || 'PhD thesis', r.publisher, r.place]; break;
        case 'web': p = [au + ' ' + y, it(ttl), r.container || r.publisher, r.accessed && 'viewed ' + r.accessed]; break;
        default: p = [r.authors.length || r.editors.length ? au + ' ' + y : it(ttl) + ' ' + y, (r.authors.length || r.editors.length) ? it(ttl) : '', ed, r.type === 'report' ? r.container : '', pub];
      }
      let s = p.filter(Boolean).join(', ');
      const link = doiUrl(r);
      if (link) s += ', ' + (r.doi ? 'doi:' + r.doi.replace(/^https?:\/\/(dx\.)?doi\.org\//, '') : '<' + link + '>');
      return end(s);
    }
    // Chicago author-date
    const au = r.authors.length ? chicagoNames(r.authors) : r.editors.length ? chicagoNames(r.editors, true) : '';
    const head = au ? end(au) + ' ' + end(y) : end(it(ttl)) + ' ' + end(y);
    const pubBits = [r.place, r.publisher].filter(Boolean).join(': ');
    const ed = r.edition ? (/^\d+$/.test(r.edition) ? r.edition + (r.edition == 2 ? 'nd' : r.edition == 3 ? 'rd' : 'th') + ' ed.' : /\b(ed\.?|edn|edition)$/i.test(r.edition) ? r.edition : r.edition + ' ed.') : '';
    let s;
    switch (r.type) {
      case 'article':
        s = head + ' “' + end(ttl) + '” ' + it(r.container) + (r.volume ? ' ' + r.volume : '') + (r.issue ? ' (' + r.issue + ')' : '') + (r.pages ? ': ' + r.pages : '');
        s = end(s); break;
      case 'chapter':
        s = head + ' “' + end(ttl) + '” In ' + it(r.container) + (r.editors.length ? ', edited by ' + natNames(r.editors) : '') + (r.pages ? ', ' + r.pages : '') + '.' + (ed ? ' ' + end(ed) : '') + (pubBits ? ' ' + end(pubBits) : '');
        break;
      case 'thesis':
        s = head + ' “' + end(ttl) + '” ' + end([r.thesisType || 'PhD diss.', r.publisher].filter(Boolean).join(', ')); break;
      case 'web':
        s = head + ' “' + end(ttl) + '”' + (r.container || r.publisher ? ' ' + end(r.container || r.publisher) : '') + (r.accessed ? ' Accessed ' + end(r.accessed) : ''); break;
      default:
        s = (au ? head + ' ' + end(it(ttl)) : head) + (ed ? ' ' + end(ed) : '') + (r.type === 'report' && r.container ? ' ' + end(r.container) : '') + (pubBits ? ' ' + end(pubBits) : '');
    }
    const link = doiUrl(r);
    if (link) s = end(s) + ' ' + end(link);
    return end(s);
  };

  PE.sortKey = function (r) {
    const n = names(r);
    const a = n.length ? n.map(x => PE.normName(x.family) + ' ' + PE.normName(x.given)).join(' ') : PE.normName(stripMk(r.title));
    return a + ' ' + (r.year || '0000') + ' ' + PE.normName(stripMk(r.title));
  };
  /* a/b suffixes for same author list + same year */
  PE.yearSuffixes = function (list) {
    const groups = {};
    for (const r of list) {
      if (r.useRaw || /[a-z]$/.test(r.year || '')) continue;
      const g = names(r).map(x => PE.normName(x.family)).join('+') + '|' + r.year;
      (groups[g] = groups[g] || []).push(r);
    }
    const sfx = {};
    for (const g of Object.values(groups)) if (g.length > 1) g.sort((a, b) => PE.normName(a.title) < PE.normName(b.title) ? -1 : 1).forEach((r, i) => sfx[r.id] = 'abcdefghijklmnopqrstuvwxyz'[i]);
    return sfx;
  };

  /* Which references belong in a paper's list: its own list plus anything cited. */
  PE.paperRefs = function (paper, blocks, refsByKey, byId) {
    const cited = {};
    for (const b of blocks) {
      const texts = b.t === 'tbl' ? b.rows.flat() : [b.text];
      for (const t of texts) for (const k of PE.citeKeys(t)) cited[k] = (cited[k] || 0) + 1;
    }
    const list = []; const seen = new Set();
    for (const id of paper.refIds || []) { const r = byId[id]; if (r && !seen.has(r.id)) { seen.add(r.id); list.push(r); } }
    const missing = [];
    for (const k of Object.keys(cited)) { const r = refsByKey[k]; if (!r) missing.push(k); else if (!seen.has(r.id)) { seen.add(r.id); list.push(r); } }
    list.sort((a, b) => PE.sortKey(a) < PE.sortKey(b) ? -1 : 1);
    return { list, cited, missing };
  };

  /* ---------------- Word export ----------------
     opt.type: {title,h1,h2,h3,h4,body} each {font, size (pt), b, i}. opt.notes: 'foot' | 'end'. opt.lang: e.g. 'en-AU'. */
  PE.defaultType = function (font, size) {
    font = font || 'Times New Roman'; size = +size || 12;
    return { title: { font, size: size + 6, b: true, i: false }, h1: { font, size: size + 2, b: true, i: false }, h2: { font, size: size + 1, b: true, i: false }, h3: { font, size, b: true, i: true }, h4: { font, size, b: false, i: true }, body: { font, size, b: false, i: false }, q: { font, size: Math.max(8, size - 1), b: false, i: false } };
  };
  PE.buildDocx = function (D, paper, blocks, refList, refsByKey, opt) {
    opt = Object.assign({ font: 'Times New Roman', size: 12, spacing: 1.5, pageNumbers: true, refHeading: 'References', notes: 'foot', lang: '' }, opt || {});
    const T = Object.assign(PE.defaultType(opt.font, opt.size), opt.type || {});
    if (!opt.type || !opt.type.h4) T.h4 = { font: T.h3.font, size: T.body.size, b: false, i: true };
    const style = paper.style || 'chicago', nb = PE.isNB(style);
    const sfx = PE.yearSuffixes(refList);
    const hp = (pt) => Math.round(pt * 2);
    const sz = hp(T.body.size);
    const Note = opt.notes === 'end' ? D.EndnoteReferenceRun : D.FootnoteReferenceRun;
    const seen = new Set(); let fn = 0;
    const noteRun = (markup) => { fn++; return new Note({ children: [new D.Paragraph({ style: opt.notes === 'end' ? 'EndnoteText' : 'FootnoteText', children: runs(markup, true) })] }); };
    const runs = (text, inNote) => {
      const out = [];
      const gs = PE.parseInline(text);
      for (const g of (nb && !inNote ? PE.hugGroups(gs) : gs)) {
        if (g.t === 'text') { if (g.text) out.push(new D.TextRun({ text: g.text, bold: g.b || undefined, italics: g.i || undefined })); }
        else if (g.t === 'cite') {
          if (!nb) out.push(new D.TextRun({ text: PE.formatCite(g.items, refsByKey, style, sfx), bold: g.b || undefined, italics: g.i || undefined }));
          else if (inNote) out.push(...runs(PE.formatNoteCite(g.items, refsByKey, seen, true), true));
          else out.push(noteRun(PE.formatNoteCite(g.items, refsByKey, seen) + '.'));
        }
        else if (g.t === 'note') {
          if (inNote) { out.push(new D.TextRun({ text: ' (' + PE.plain(g.text, refsByKey, style) + ')' })); continue; }
          out.push(noteRun(nb ? PE.nbNoteText(g.text, refsByKey, seen) : g.text));
        }
      }
      return out;
    };
    const H = [D.HeadingLevel.HEADING_1, D.HeadingLevel.HEADING_2, D.HeadingLevel.HEADING_3, D.HeadingLevel.HEADING_4];
    const children = [];
    if (paper.title) children.push(new D.Paragraph({ heading: D.HeadingLevel.TITLE, children: runs(paper.title) }));
    if (paper.subtitle) children.push(new D.Paragraph({ style: 'Subtitle', children: runs(paper.subtitle) }));
    if (paper.authorLine) children.push(new D.Paragraph({ style: 'AuthorLine', children: runs(paper.authorLine) }));
    let olInstance = 0, prevOrdered = false;
    for (const b of blocks) {
      if (b.t !== 'li' || !b.ord) prevOrdered = false;
      if (b.t === 'h') children.push(new D.Paragraph({ heading: H[Math.min(3, (b.lvl || 1) - 1)], children: runs(b.text) }));
      else if (b.t === 'q') children.push(new D.Paragraph({ style: 'BlockQuote', children: runs(b.text) }));
      else if (b.t === 'li') {
        if (b.ord) { if (!prevOrdered) olInstance++; prevOrdered = true; children.push(new D.Paragraph({ numbering: { reference: 'ol', level: Math.min(3, b.lvl || 0), instance: olInstance }, children: runs(b.text) })); }
        else children.push(new D.Paragraph({ bullet: { level: Math.min(3, b.lvl || 0) }, children: runs(b.text) }));
      }
      else if (b.t === 'fig') children.push(new D.Paragraph({ style: 'Placeholder', children: [new D.TextRun({ text: '[' + PE.plain(b.text) + ']' })] }));
      else if (b.t === 'tbl') {
        const ncol = Math.max(1, ...b.rows.map(r => r.length));
        children.push(new D.Table({
          width: { size: 100, type: D.WidthType.PERCENTAGE },
          rows: b.rows.map((r, ri) => new D.TableRow({
            tableHeader: ri === 0 || undefined,
            children: Array.from({ length: ncol }, (_, ci) => new D.TableCell({ children: [new D.Paragraph({ style: 'TableText', children: runs(r[ci] || '') })] }))
          }))
        }));
        children.push(new D.Paragraph({ children: [] }));
      }
      else children.push(new D.Paragraph({ style: b.first ? 'FirstPara' : undefined, children: runs(b.text) }));
    }
    if (refList.length) {
      children.push(new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [new D.TextRun(opt.refHeading || (nb ? 'Bibliography' : 'References'))] }));
      for (const r of refList) children.push(new D.Paragraph({ style: 'Reference', children: runs(PE.formatRef(r, style, sfx[r.id]), true) }));
    }
    const line = Math.round(240 * opt.spacing);
    const lang = opt.lang ? { value: opt.lang } : undefined;
    const rs = (t, extra) => Object.assign({ font: t.font, size: hp(t.size), bold: !!t.b, italics: !!t.i, color: '000000' }, extra || {});
    const B = T.body;
    const doc = new D.Document({
      creator: (opt.author || '').trim() || 'Scrittoio', lastModifiedBy: (opt.author || '').trim() || 'Scrittoio', title: stripMk(paper.title) || 'Paper',
      styles: {
        default: {
          document: { run: Object.assign({ font: B.font, size: sz }, lang ? { language: lang } : {}), paragraph: { spacing: { line, after: 120 } } },
          title: { run: rs(T.title), paragraph: { spacing: { after: 120 } } },
          heading1: { run: rs(T.h1), paragraph: { spacing: { before: 360, after: 120 }, keepNext: true } },
          heading2: { run: rs(T.h2), paragraph: { spacing: { before: 240, after: 120 }, keepNext: true } },
          heading3: { run: rs(T.h3), paragraph: { spacing: { before: 240, after: 60 }, keepNext: true } },
          heading4: { run: rs(T.h4), paragraph: { spacing: { before: 200, after: 60 }, keepNext: true } }
        },
        paragraphStyles: [
          { id: 'Normal', name: 'Normal', run: { font: B.font, size: sz, bold: !!B.b, italics: !!B.i }, paragraph: { spacing: { line, after: 120 } } },
          { id: 'Subtitle', name: 'Subtitle', basedOn: 'Normal', next: 'Normal', run: { font: T.title.font, size: hp(Math.max(T.body.size, T.title.size - 4)), italics: true, bold: false }, paragraph: { spacing: { after: 120 } } },
          { id: 'AuthorLine', name: 'Author', basedOn: 'Normal', next: 'Normal', run: { font: B.font, size: sz, bold: false, italics: false }, paragraph: { spacing: { after: 360 } } },
          { id: 'BlockQuote', name: 'Block Quote', basedOn: 'Normal', next: 'Normal', run: rs(T.q || { font: B.font, size: Math.max(8, T.body.size - 1), b: false, i: false }), paragraph: { indent: { left: 720, right: 720 }, spacing: { line: 240, before: 60, after: 180 } } },
          { id: 'Reference', name: 'Reference', basedOn: 'Normal', next: 'Reference', run: { font: B.font, size: sz, bold: false, italics: false }, paragraph: { indent: { left: 720, hanging: 720 }, spacing: { line: 240, after: 120 } } },
          { id: 'TableText', name: 'Table Text', basedOn: 'Normal', run: { size: Math.max(16, sz - 2) }, paragraph: { spacing: { line: 240, after: 0 } } },
          { id: 'Placeholder', name: 'Image Placeholder', basedOn: 'Normal', run: { italics: true, color: '808080' } },
          { id: 'FirstPara', name: 'First Paragraph', basedOn: 'Normal', next: 'Normal' },
          { id: 'FootnoteText', name: 'footnote text', basedOn: 'Normal', run: { font: B.font, size: Math.max(16, sz - 4), bold: false, italics: false }, paragraph: { spacing: { line: 240, after: 0 } } },
          { id: 'EndnoteText', name: 'endnote text', basedOn: 'Normal', run: { font: B.font, size: Math.max(16, sz - 2), bold: false, italics: false }, paragraph: { spacing: { line: 240, after: 80 } } }
        ]
      },
      numbering: { config: [{ reference: 'ol', levels: [0, 1, 2, 3].map(l => ({ level: l, format: [D.LevelFormat.DECIMAL, D.LevelFormat.LOWER_LETTER, D.LevelFormat.LOWER_ROMAN, D.LevelFormat.DECIMAL][l], text: '%' + (l + 1) + '.', alignment: D.AlignmentType.START, style: { paragraph: { indent: { left: 720 * (l + 1), hanging: 360 } } } })) }] },
      sections: [{
        properties: Object.assign({ page: { margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, opt.notes === 'end' ? { endnoteProperties: { numberFormat: { type: 'decimal' }, position: 'docEnd' } } : {}),
        footers: opt.pageNumbers ? { default: new D.Footer({ children: [new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: [new D.TextRun({ children: [D.PageNumber.CURRENT], size: Math.max(16, sz - 4) })] })] }) } : undefined,
        children
      }]
    });
    return { doc, footnotes: opt.notes === 'end' ? 0 : fn, endnotes: opt.notes === 'end' ? fn : 0 };
  };

  /* ---------------- whole import pipeline ---------------- */
  PE.importDraft = function (draft, library) {
    PE.detectStructure(draft);
    const { heading, entries } = PE.extractReferenceList(draft);
    const taken = new Set(library.map(r => r.key));
    const refIds = []; const newRefs = []; let reused = 0;
    for (const e of entries) {
      const same = library.find(r => PE.sameRef(r, e)) || newRefs.find(r => PE.sameRef(r, e));
      if (same) { if (!refIds.includes(same.id)) refIds.push(same.id); reused++; continue; }
      e.key = PE.makeKey(e, taken);
      newRefs.push(e); refIds.push(e.id);
    }
    const all = library.concat(newRefs);
    const paperRefs = all.filter(r => refIds.includes(r.id));
    const link = PE.linkCitations(draft.blocks, paperRefs.length ? paperRefs : all);
    // mark first paragraph after each heading
    return { draft, refHeading: heading, newRefs, refIds, reused, link };
  };


  /* ---------------- DOI lookup helpers ---------------- */
  // Accepts "10.1234/abc", "doi:10.1234/abc", "https://doi.org/10.1234/abc" or a DOI inside other text.
  PE.normDoi = function (s) {
    s = (s || '').trim().replace(/^<|>$/g, '');
    try { s = decodeURIComponent(s); } catch (e) { }
    const m = s.match(/\b(10\.\d{4,9}\/[^\s"'<>]+)/);
    if (!m) return '';
    return m[1].replace(/[.,;:)\]]+$/, '').toLowerCase();
  };
  // The prompt sent to Claude (with web search) for one DOI. It asks for a record only from a page that shows that exact DOI.
  PE.doiPrompt = function (doi) {
    return 'Find the bibliographic record for the DOI ' + doi + '.\n' +
      'Search the web for this exact DOI, for example its doi.org or Crossref record or the publisher\'s page for the work. ' +
      'Use only details shown on a page that names this exact DOI. Never fill a field from memory or by guessing; leave anything you did not see as an empty string.\n' +
      'Reply with JSON only, no other text, in this shape:\n' +
      '{"found": true, "doi": "", "type": "article|book|chapter|thesis|report|web|other", "authors": [{"family": "", "given": ""}], "editors": [{"family": "", "given": ""}], ' +
      '"year": "", "title": "", "container": "journal title, or book title for a chapter", "volume": "", "issue": "", "pages": "", "edition": "", "publisher": "", "place": "", "url": "", "source": "address of the page you read it from"}\n' +
      'Give given names in full where the page does. Use the work\'s own title with its original capitalisation, without HTML tags, putting the italic parts in *asterisks*. ' +
      'If no page you can find shows this DOI, reply {"found": false, "reason": "short reason"}.';
  };
  // Pull the JSON object out of Claude's answer (which may be wrapped in a code fence or have text around it).
  PE.parseLookupJson = function (text) {
    if (!text) return null;
    if (typeof text === 'object') return text;
    let t = String(text).replace(/```(?:json)?/gi, '');
    const a = t.indexOf('{'), z = t.lastIndexOf('}');
    if (a < 0 || z < a) return null;
    try { return JSON.parse(t.slice(a, z + 1)); } catch (e) { return null; }
  };
  const TYPES = ['article', 'book', 'chapter', 'thesis', 'report', 'web', 'other'];
  const typeAlias = { 'journal-article': 'article', journal: 'article', 'book-chapter': 'chapter', incollection: 'chapter', 'edited-book': 'book', monograph: 'book', dissertation: 'thesis', 'proceedings-article': 'chapter', 'conference paper': 'chapter', website: 'web', 'web page': 'web' };
  const clean = (v) => String(v == null ? '' : v).replace(/<\/?(i|em)>/gi, '*').replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim();
  const people = (l) => (Array.isArray(l) ? l : []).map(a => typeof a === 'string' ? (PE.parseAuthors(a)[0] || { family: a, given: '' }) : { family: clean(a && (a.family || a.last || a.name)), given: clean(a && (a.given || a.first)) }).filter(a => a.family);
  // Turn the looked-up record into a reference, or say why not.
  PE.refFromLookup = function (rec, doi) {
    if (!rec) return { error: 'unreadable' };
    if (rec.found === false) return { error: 'notfound', reason: clean(rec.reason) };
    const got = PE.normDoi(rec.doi || '');
    if (got && got !== doi) return { error: 'mismatch', got };
    const title = clean(rec.title);
    if (!title) return { error: 'notfound', reason: 'no title in the record' };
    let type = clean(rec.type).toLowerCase(); type = typeAlias[type] || type; if (!TYPES.includes(type)) type = rec.container ? 'article' : 'book';
    const year = (clean(rec.year).match(/\b(1[5-9]\d\d|20\d\d)\b/) || [''])[0];
    return {
      ref: {
        type, authors: people(rec.authors), editors: people(rec.editors), year, title,
        container: clean(rec.container), volume: clean(rec.volume), issue: clean(rec.issue), pages: clean(rec.pages).replace(/\s*[-–—]\s*/g, '–'),
        edition: clean(rec.edition), publisher: clean(rec.publisher), place: clean(rec.place), doi,
        url: /^https?:\/\//.test(clean(rec.url)) && !/doi\.org\//i.test(clean(rec.url)) ? clean(rec.url) : ''
      },
      source: /^https:\/\//.test(clean(rec.source)) ? clean(rec.source) : ''
    };
  };



  /* ---------------- other export formats: Markdown, plain text, PDF ----------------
     PE.flowDoc turns a paper into a simple list of items made of styled pieces, with notes numbered
     in reading order and the reference list formatted. Each format is then drawn from that list. */
  PE.flowDoc = function (paper, blocks, refList, refsByKey, opt) {
    opt = opt || {};
    const style = paper.style || 'chicago', nb = PE.isNB(style);
    const sfx = PE.yearSuffixes(refList);
    const seen = new Set(); const notes = [];
    const addNote = (markup, out) => { notes.push(null); const n = notes.length; out.push({ note: n }); notes[n - 1] = segs(markup, true); };
    const segs = (text, inNote) => {
      const out = [];
      const gs = PE.parseInline(text || '');
      for (const g of (nb && !inNote ? PE.hugGroups(gs) : gs)) {
        if (g.t === 'text') { if (g.text) out.push({ text: g.text, b: !!g.b, i: !!g.i }); }
        else if (g.t === 'cite') {
          if (!nb) out.push({ text: PE.formatCite(g.items, refsByKey, style, sfx), b: !!g.b, i: !!g.i });
          else if (inNote) out.push(...segs(PE.formatNoteCite(g.items, refsByKey, seen, true), true));
          else addNote(PE.formatNoteCite(g.items, refsByKey, seen) + '.', out);
        } else if (g.t === 'note') {
          if (inNote) { out.push({ text: ' (' + PE.plain(g.text, refsByKey, style) + ')' }); continue; }
          addNote(nb ? PE.nbNoteText(g.text, refsByKey, seen) : g.text, out);
        }
      }
      return out;
    };
    const items = [];
    if (paper.title) items.push({ k: 'title', s: segs(paper.title) });
    if (paper.subtitle) items.push({ k: 'subtitle', s: segs(paper.subtitle) });
    if (paper.authorLine) items.push({ k: 'author', s: segs(paper.authorLine) });
    for (const b of blocks) {
      if (b.t === 'h') items.push({ k: 'h', lvl: Math.min(4, b.lvl || 1), s: segs(b.text) });
      else if (b.t === 'q') items.push({ k: 'q', s: segs(b.text) });
      else if (b.t === 'li') items.push({ k: 'li', ord: !!b.ord, lvl: Math.min(3, b.lvl || 0), s: segs(b.text) });
      else if (b.t === 'fig') items.push({ k: 'fig', s: [{ text: '[' + PE.plain(b.text) + ']' }] });
      else if (b.t === 'tbl') items.push({ k: 'tbl', rows: b.rows.map(r => r.map(c => segs(c || ''))) });
      else items.push({ k: 'p', s: segs(b.text) });
    }
    const refs = refList.map(r => segs(PE.formatRef(r, style, sfx[r.id]), true));
    return { items, notes, refs, refHeading: opt.refHeading || (nb ? 'Bibliography' : 'References'), notesHeading: 'Notes', style };
  };
  const joinSegs = (ss, f) => { const out = []; for (const x of ss) out.push(x.note ? f.note(x.note) : f.text(x)); return out.join(''); };
  // Markdown: *italic*, **bold**, footnotes as [^1], block quotes with >.
  PE.toMarkdown = function (fd) {
    const escMd = (t) => t.replace(/([\\`*_[\]#<>|])/g, '\\$1');
    const md = (ss) => joinSegs(ss, {
      note: (n) => '[^' + n + ']',
      text: (x) => { const m = /^(\s*)([\s\S]*?)(\s*)$/.exec(x.text); if (!m[2]) return x.text; const w = (x.b ? '**' : '') + (x.i ? '*' : ''); return m[1] + w + escMd(m[2]) + w.split('').reverse().join('') + m[3]; }
    });
    const out = []; let olN = [];
    let prev = '';
    for (const it of fd.items) {
      const t = md(it.s || []);
      if (it.k !== 'li') olN = [];
      if (prev === 'li' && it.k !== 'li') out.push('');
      if (prev === 'q' && it.k !== 'q') out.push('');
      switch (it.k) {
        case 'title': out.push('# ' + t, ''); break;
        case 'subtitle': out.push('*' + t.replace(/^\*+|\*+$/g, '') + '*', ''); break;
        case 'author': out.push(t, ''); break;
        case 'h': out.push('#'.repeat(Math.min(6, it.lvl + 1)) + ' ' + t, ''); break;
        case 'q': if (prev === 'q') out.push('>'); out.push('> ' + t); break;
        case 'li': { olN[it.lvl] = (olN[it.lvl] || 0) + 1; olN.length = it.lvl + 1; out.push('   '.repeat(it.lvl) + (it.ord ? olN[it.lvl] + '. ' : '- ') + t); break; }
        case 'fig': out.push(escMd(t), ''); break;
        case 'tbl': {
          const rows = it.rows.map(r => r.map(c => md(c).replace(/\n/g, ' ')));
          const n = Math.max(1, ...rows.map(r => r.length));
          const line = (r) => '| ' + Array.from({ length: n }, (_, i) => r[i] || '').join(' | ') + ' |';
          out.push(line(rows[0] || []), '|' + ' --- |'.repeat(n), ...rows.slice(1).map(line), ''); break;
        }
        default: out.push(t, '');
      }
      prev = it.k;
    }
    if (prev === 'li' || prev === 'q') out.push('');
    if (fd.refs.length) { out.push('## ' + fd.refHeading, ''); for (const r of fd.refs) out.push(md(r), ''); }
    if (fd.notes.length) { fd.notes.forEach((n, i) => out.push('[^' + (i + 1) + ']: ' + md(n))); out.push(''); }
    return out.join('\n').replace(/\n{3,}/g, '\n\n');
  };
  // Plain text: notes as [1], block quotes indented, notes and references at the end.
  PE.toPlainText = function (fd) {
    const tx = (ss) => joinSegs(ss, { note: (n) => '[' + n + ']', text: (x) => x.text });
    const out = []; const olN = [];
    let prev = '';
    for (const it of fd.items) {
      const t = tx(it.s || []);
      if (prev === 'li' && it.k !== 'li') out.push('');
      switch (it.k) {
        case 'title': out.push(t, '='.repeat(Math.min(72, Math.max(3, t.length))), ''); break;
        case 'h': if (it.lvl === 1) out.push(t, '-'.repeat(Math.min(72, Math.max(3, t.length))), ''); else out.push(t, ''); break;
        case 'q': out.push('    ' + t, ''); break;
        case 'li': { olN[it.lvl] = (it.ord ? (prev === 'li' ? (olN[it.lvl] || 0) : 0) : 0) + 1; out.push('  '.repeat(it.lvl) + (it.ord ? olN[it.lvl] + '. ' : '• ') + t); break; }
        case 'tbl': for (const r of it.rows) out.push(r.map(tx).join('\t')); out.push(''); break;
        default: out.push(t, '');
      }
      prev = it.k;
    }
    if (prev === 'li') out.push('');
    if (fd.notes.length) { out.push(fd.notesHeading, ''); fd.notes.forEach((n, i) => out.push((i + 1) + '. ' + tx(n))); out.push(''); }
    if (fd.refs.length) { out.push(fd.refHeading, ''); for (const r of fd.refs) out.push(tx(r), ''); }
    return out.join('\n').replace(/\n{3,}/g, '\n\n').replace(/\s+$/, '') + '\n';
  };
  // PDF (pdfmake document): notes print as endnotes, since PDF pages are laid out without footnote space.
  PE.toPdfDef = function (fd, opt) {
    opt = opt || {};
    const T = opt.type || PE.defaultType('Times New Roman', 12);
    const lh = Math.max(1, (+opt.spacing || 1.5) * 1.15);
    const run = (ss, extra) => ss.map(x => x.note ? Object.assign({ text: String(x.note), sup: true }, extra || {}) : Object.assign({ text: x.text, bold: x.b || undefined, italics: x.i || undefined }, extra || {}));
    const ty = (t) => Object.assign({ fontSize: t.size, bold: !!t.b, italics: !!t.i }, opt.fam ? { font: opt.fam(t) } : {});
    const content = [];
    let list = null;
    const flushList = () => { if (list) { content.push(list.node); list = null; } };
    for (const it of fd.items) {
      if (it.k !== 'li') flushList();
      switch (it.k) {
        case 'title': content.push(Object.assign({ text: run(it.s), margin: [0, 0, 0, 6] }, ty(T.title))); break;
        case 'subtitle': content.push({ text: run(it.s), italics: true, fontSize: Math.max(T.body.size, T.title.size - 4), margin: [0, 0, 0, 6] }); break;
        case 'author': content.push({ text: run(it.s), fontSize: T.body.size, margin: [0, 0, 0, 18] }); break;
        case 'h': { const t = T['h' + it.lvl] || T.h3; content.push(Object.assign({ text: run(it.s), margin: [0, it.lvl === 1 ? 16 : 10, 0, 6], headlineLevel: it.lvl }, ty(t))); break; }
        case 'q': { const t = T.q || { size: Math.max(8, T.body.size - 1), b: false, i: false }; content.push(Object.assign({ text: run(it.s), margin: [36, 2, 36, 8], lineHeight: 1.1 }, ty(t))); break; }
        case 'li': {
          if (!list || list.ord !== it.ord) { flushList(); list = { ord: it.ord, node: it.ord ? { ol: [], margin: [0, 0, 0, 8], lineHeight: lh } : { ul: [], margin: [0, 0, 0, 8], lineHeight: lh } }; }
          (list.node.ol || list.node.ul).push({ text: run(it.s), margin: [it.lvl * 18, 0, 0, 2] }); break;
        }
        case 'fig': content.push({ text: run(it.s), color: '#777777', margin: [0, 0, 0, 8] }); break;
        case 'tbl': { const n = Math.max(1, ...it.rows.map(r => r.length)); content.push({ table: { headerRows: 1, widths: Array(n).fill('*'), body: it.rows.map(r => Array.from({ length: n }, (_, i) => ({ text: run(r[i] || []), fontSize: Math.max(8, T.body.size - 2) }))) }, layout: 'lightHorizontalLines', margin: [0, 4, 0, 10] }); break; }
        default: content.push({ text: run(it.s), margin: [0, 0, 0, 8], lineHeight: lh });
      }
    }
    flushList();
    // keep each heading on the same page as the first lines that follow it
    for (let i = content.length - 2; i >= 0; i--) {
      if (content[i].headlineLevel && !content[i + 1].headlineLevel && !content[i + 1].table) content.splice(i, 2, { stack: [content[i], content[i + 1]], unbreakable: true });
    }
    const small = Math.max(8, T.body.size - 2);
    if (fd.notes.length) {
      content.push(Object.assign({ text: fd.notesHeading, margin: [0, 18, 0, 6] }, ty(T.h1)));
      fd.notes.forEach((n, i) => content.push({ columns: [{ width: 22, text: (i + 1) + '.', fontSize: small }, { width: '*', text: run(n), fontSize: small }], columnGap: 4, margin: [0, 0, 0, 4] }));
    }
    if (fd.refs.length) {
      content.push(Object.assign({ text: fd.refHeading, margin: [0, 18, 0, 6] }, ty(T.h1)));
      for (const r of fd.refs) content.push({ text: run(r), margin: [36, 0, 0, 6], leadingIndent: -36, fontSize: T.body.size });
    }
    return {
      info: { title: opt.title || 'Paper', author: opt.author || '', creator: 'Scrittoio', producer: 'Scrittoio' },
      pageSize: 'A4', pageMargins: [72, 72, 72, 72],
      defaultStyle: { font: opt.font || 'Serif', fontSize: T.body.size },
      footer: opt.pageNumbers === false ? undefined : (cur) => ({ text: String(cur), alignment: 'center', fontSize: Math.max(8, T.body.size - 2), margin: [0, 30, 0, 0] }),
      content
    };
  };

  /* ---------------- editing model: markup <-> units ----------------
     A paragraph is a list of units: one per character {ch,b,i}, or one per citation / note {raw}.
     The editor works on units, so bold, italic, splits and inserts behave the same in every browser. */
  PE.citeMarkup = function (items) {
    return '[' + items.map(x => (x.sup ? '-@' : '@') + x.key + (x.loc ? ', ' + x.loc.replace(/[;\]]/g, ' ') : '')).join('; ') + ']';
  };
  PE.groupsToMarkup = function (groups) {
    return PE.segsToMarkup(groups.map(g => g.t === 'text' ? { text: g.text, b: g.b, i: g.i } : g.t === 'cite' ? { raw: PE.citeMarkup(g.items) } : { raw: '^[' + g.text + ']' }));
  };
  PE.toUnits = function (markup) {
    const u = [];
    for (const g of PE.parseInline(markup)) {
      if (g.t === 'text') { for (let k = 0; k < g.text.length; k++) u.push({ ch: g.text[k], b: !!g.b, i: !!g.i }); }
      else if (g.t === 'cite') u.push({ raw: PE.citeMarkup(g.items), cite: g.items });
      else u.push({ raw: '^[' + g.text + ']', note: g.text });
    }
    // collapse whitespace the way markup is stored, so offsets match the stored text
    const out = [];
    for (const x of u) {
      const ws = x.raw == null && /\s/.test(x.ch);
      if (ws && (!out.length || (out[out.length - 1].raw == null && /\s/.test(out[out.length - 1].ch)))) continue;
      out.push(ws ? { ch: ' ', b: x.b, i: x.i } : x);
    }
    while (out.length && out[out.length - 1].raw == null && out[out.length - 1].ch === ' ') out.pop();
    return out;
  };
  PE.fromUnits = function (u) { return PE.segsToMarkup(u.map(x => x.raw != null ? { raw: x.raw } : { text: x.ch, b: x.b, i: x.i })); };
  PE.unitText = function (u) { return u.map(x => x.raw != null ? '\uFFFC' : x.ch).join(''); };
  /* set bold or italic on units a..z. on: true, false, or 'toggle' (off when every letter is already on) */
  PE.setFmt = function (u, a, z, prop, on) {
    const txt = u.slice(a, z).filter(x => x.raw == null && /\S/.test(x.ch));
    if (on === 'toggle') on = !(txt.length && txt.every(x => x[prop]));
    return u.map((x, k) => k >= a && k < z && x.raw == null ? Object.assign({}, x, { [prop]: on }) : x);
  };
  /* the nth footnote (not citation) in a field */
  function mapNote(text, nk, fn) {
    const gs = PE.parseInline(text); let k = -1; const out = [];
    for (const g of gs) { if (g.t === 'note' && ++k === nk) { const r = fn(g); if (r != null) out.push(r); } else out.push(g); }
    return PE.groupsToMarkup(out);
  }
  PE.replaceNote = (text, nk, note) => mapNote(text, nk, (g) => Object.assign({}, g, { text: note }));
  PE.removeNote = (text, nk) => mapNote(text, nk, () => null);
  PE.replaceCite = function (text, ck, items) {
    const gs = PE.parseInline(text); let k = -1; const out = [];
    for (const g of gs) { if (g.t === 'cite' && ++k === ck) { if (items && items.length) out.push(Object.assign({}, g, { items })); } else out.push(g); }
    return PE.groupsToMarkup(out);
  };
  /* every text field of a paper in reading order */
  PE.fields = function (blocks) {
    const out = [];
    for (const b of blocks) {
      if (b.t === 'tbl') b.rows.forEach((row, r) => row.forEach((c, ci) => out.push({ b, r, c: ci, text: c || '' })));
      else out.push({ b, text: b.text || '' });
    }
    return out;
  };
  PE.isNB = (style) => style === 'chicago-nb';
  /* in notes style a citation becomes a note number, which sits right after the word: drop the space before it */
  PE.hugGroups = (gs) => gs.map((g, i) => g.t === 'text' && gs[i + 1] && gs[i + 1].t === 'cite' ? Object.assign({}, g, { text: g.text.replace(/\s+$/, '') }) : g);
  /* All notes in reading order. In Chicago notes-bibliography each citation in the text is a note too.
     Each item: {bid, r, c, nk (index among footnotes in that field), ck (index among citations), kind, src, show} */
  PE.noteList = function (blocks, refs, style) {
    const nb = PE.isNB(style); const seen = new Set(); const list = [];
    for (const f of PE.fields(blocks)) {
      let nk = -1, ck = -1;
      for (const g of PE.parseInline(f.text)) {
        if (g.t === 'note') { nk++; list.push({ bid: f.b.id, r: f.r, c: f.c, nk, kind: 'note', src: g.text, show: nb ? PE.nbNoteText(g.text, refs, seen) : g.text }); }
        else if (g.t === 'cite') { ck++; if (nb) list.push({ bid: f.b.id, r: f.r, c: f.c, ck, kind: 'cite', items: g.items, show: PE.formatNoteCite(g.items, refs, seen) + '.' }); }
      }
    }
    list.forEach((x, i) => x.n = i + 1);
    return list;
  };
  /* a footnote's own text with any citations in it written out as note citations */
  PE.nbNoteText = function (text, refs, seen) {
    const segs = [];
    for (const g of PE.parseInline(text)) {
      if (g.t === 'text') segs.push({ text: g.text, b: g.b, i: g.i });
      else if (g.t === 'cite') {
        const named = g.items.every(x => x.sup);
        if (named && segs.length && segs[segs.length - 1].text != null) segs[segs.length - 1] = Object.assign({}, segs[segs.length - 1], { text: segs[segs.length - 1].text.replace(/\s+$/, '') });
        segs.push({ raw: (named ? ', ' : '') + PE.formatNoteCite(g.items, refs, seen, true) });
      }
    }
    return PE.segsToMarkup(segs);
  };

  /* ---------------- Chicago notes and bibliography (17th ed.) ---------------- */
  function noteNames(l) { const f = l.map(a => (a.given ? a.given + ' ' : '') + a.family); return f.length > 3 ? f[0] + ' et al.' : f.length === 3 ? f[0] + ', ' + f[1] + ', and ' + f[2] : f.join(' and '); }
  function shortNames(l) { const f = l.map(a => a.family); return f.length > 3 ? f[0] + ' et al.' : f.length === 3 ? f[0] + ', ' + f[1] + ', and ' + f[2] : f.join(' and '); }
  const qt = (t, more) => '“' + t + (more && !/[?!]$/.test(t) ? ',' : '') + '”';
  function shortTitle(t) { t = stripMk(t).split(/[:.?!]/)[0].trim(); const w = t.split(/\s+/); return w.length > 4 ? w.slice(0, 4).join(' ') : t; }
  PE.formatNoteCite = function (items, refs, seen, inline) {
    return items.map(it0 => {
      const it = it0; const r0 = refs[it.key]; if (!r0) return '?' + it.key;
      // inside a note, "see Ferraro [-@key]" names the author already, so leave the names out
      const r = inline && it.sup ? Object.assign({}, r0, { authors: [], editors: [] }) : r0;
      const loc = (it.loc || '').trim();
      const ttl = (r.title || '').trim();
      const quoted = ['article', 'chapter', 'thesis', 'web'].includes(r.type);
      if (seen && seen.has(r.key)) {
        const who = r.authors.length ? shortNames(r.authors) : r.editors.length ? shortNames(r.editors) : '';
        const st = shortTitle(ttl);
        return [who, quoted ? qt(st, !!loc).replace(/,”$/, '”') : it_(st)].filter(Boolean).join(', ') + (loc ? ', ' + loc : '');
      }
      if (seen) seen.add(r.key);
      const au = r.authors.length ? noteNames(r.authors) : r.editors.length ? noteNames(r.editors) + (r.editors.length > 1 ? ', eds.' : ', ed.') : '';
      const y = r.year || 'n.d.';
      const pubIn = [[r.place, r.publisher].filter(Boolean).join(': '), y].filter(Boolean).join(', ');
      const L = loc ? ', ' + loc : '';
      const link = r.doi ? 'https://doi.org/' + r.doi.replace(/^https?:\/\/(dx\.)?doi\.org\//, '') : r.url || '';
      const ed = r.edition ? (/^\d+$/.test(r.edition) ? r.edition + (r.edition == 2 ? 'nd' : r.edition == 3 ? 'rd' : 'th') + ' ed.' : /\b(ed\.?|edn|edition)$/i.test(r.edition) ? r.edition : r.edition + ' ed.') : '';
      let s;
      switch (r.type) {
        case 'article':
          s = (au ? au + ', ' : '') + qt(ttl, true) + ' ' + it_(r.container) + (r.volume ? ' ' + r.volume : '') + (r.issue ? ', no. ' + r.issue : '') + ' (' + y + ')' + (loc ? ': ' + loc : '') + (link ? ', ' + link : ''); break;
        case 'chapter':
          s = (au ? au + ', ' : '') + qt(ttl, true) + ' in ' + it_(r.container) + (r.editors.length && r.authors.length ? ', ed. ' + noteNames(r.editors) : '') + (ed ? ', ' + ed : '') + ' (' + pubIn + ')' + L; break;
        case 'thesis':
          s = (au ? au + ', ' : '') + qt(ttl) + ' (' + [r.thesisType || 'PhD diss.', r.publisher, y].filter(Boolean).join(', ') + ')' + L; break;
        case 'web':
          s = (au ? au + ', ' : '') + qt(ttl, true) + ' ' + (r.container || r.publisher || '') + (r.accessed ? ', accessed ' + r.accessed : '') + (link ? ', ' + link : '') + L; s = s.replace(/,” ,/, ',”'); break;
        default:
          s = (au ? au + ', ' : '') + it_(ttl) + (ed ? ', ' + ed : '') + (r.type === 'report' && r.container ? ', ' + r.container : '') + ' (' + pubIn + ')' + L;
      }
      return s.replace(/\s+/g, ' ').trim();
    }).join('; ');
  };
  const it_ = (s) => s ? '*' + String(s).replace(/\*/g, '') + '*' : '';
  function nbBibliography(r) {
    const end2 = (s) => { s = (s || '').trim(); const t = s.replace(/[*"”’]+$/, ''); return /[.?!]$/.test(t) ? s : s + '.'; };
    const cn = (l, isEd) => { if (!l.length) return ''; const f = l.map((a, i) => i === 0 ? (a.given ? a.family + ', ' + a.given : a.family) : (a.given ? a.given + ' ' + a.family : a.family)); let s = f.length === 1 ? f[0] : f.length === 2 ? f[0] + ', and ' + f[1] : f.slice(0, -1).join(', ') + ', and ' + f[f.length - 1]; if (isEd) s += l.length > 1 ? ', eds' : ', ed'; return s; };
    const au = r.authors.length ? cn(r.authors) : r.editors.length ? cn(r.editors, true) : '';
    const y = r.year || 'n.d.'; const ttl = (r.title || '').trim();
    const pubY = [[r.place, r.publisher].filter(Boolean).join(': '), y].filter(Boolean).join(', ');
    const nat = (l) => { const f = l.map(a => (a.given ? a.given + ' ' : '') + a.family); return f.length <= 2 ? f.join(' and ') : f.slice(0, -1).join(', ') + ', and ' + f[f.length - 1]; };
    const ed = r.edition ? (/^\d+$/.test(r.edition) ? r.edition + (r.edition == 2 ? 'nd' : r.edition == 3 ? 'rd' : 'th') + ' ed.' : /\b(ed\.?|edn|edition)$/i.test(r.edition) ? r.edition : r.edition + ' ed.') : '';
    const head = au ? end2(au) + ' ' : '';
    let s;
    switch (r.type) {
      case 'article': s = head + '“' + end2(ttl) + '” ' + it_(r.container) + (r.volume ? ' ' + r.volume : '') + (r.issue ? ', no. ' + r.issue : '') + ' (' + y + ')' + (r.pages ? ': ' + r.pages : ''); break;
      case 'chapter': s = head + '“' + end2(ttl) + '” In ' + it_(r.container) + (r.editors.length && r.authors.length ? ', edited by ' + nat(r.editors) : '') + (r.pages ? ', ' + r.pages : '') + '.' + (ed ? ' ' + end2(ed) : '') + ' ' + pubY; break;
      case 'thesis': s = head + '“' + end2(ttl) + '” ' + [r.thesisType || 'PhD diss.', r.publisher, y].filter(Boolean).join(', '); break;
      case 'web': s = head + '“' + end2(ttl) + '”' + (r.container || r.publisher ? ' ' + end2(r.container || r.publisher) : '') + (r.accessed ? ' Accessed ' + end2(r.accessed) : ''); break;
      default: s = head + end2(it_(ttl)) + (ed ? ' ' + end2(ed) : '') + (r.type === 'report' && r.container ? ' ' + end2(r.container) : '') + ' ' + pubY;
    }
    const link = r.doi ? 'https://doi.org/' + r.doi.replace(/^https?:\/\/(dx\.)?doi\.org\//, '') : r.url || '';
    if (link) s = end2(s) + ' ' + link;
    return end2(s.replace(/\s+/g, ' ').trim());
  }
  PE.nbBibliography = nbBibliography;

  if (typeof module !== 'undefined' && module.exports) module.exports = PE; else root.PE = PE;
})(typeof window !== 'undefined' ? window : globalThis);
