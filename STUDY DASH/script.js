import * as THREE from 'three';

(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };
  var css = getComputedStyle(document.documentElement);
  var C = function (n) { return css.getPropertyValue(n).trim(); };
  var CORAL = C('--coral'), BLUE = C('--blue'), VIOLET = C('--violet'), SUN = C('--sun'), INK = C('--ink');
  var LC = [CORAL, BLUE, VIOLET], DISPLAY = "'Fredoka','Trebuchet MS',sans-serif";
  var REDUCE = window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;

  /* ---------- helpers ---------- */
  function rnd(n) { return Math.floor(Math.random() * n); }
  function shuffle(a) {
    a = a.slice();
    for (var i = a.length - 1; i > 0; i--) {
      var j = rnd(i + 1); var t = a[i]; a[i] = a[j]; a[j] = t;
    }
    return a;
  }
  function clean(s) { return String(s).replace(/\s+/g, ' ').trim(); }
  function norm(s) { return clean(s).toLowerCase().replace(/[^\p{L}\p{N} ]/gu, ''); }
  function uniq(arr) {
    var seen = {}, out = [];
    arr.forEach(function (x) { var k = norm(x); if (k && !seen[k]) { seen[k] = 1; out.push(x); } });
    return out;
  }
  function decode(s) {
    return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }

  /* ---------- settings ---------- */
  var S = { think: 'normal', per: '10' };
  try {
    var j0 = JSON.parse(localStorage.getItem('studydash') || '{}');
    if (j0.think) S.think = j0.think;
    if (j0.per) S.per = String(j0.per);
  } catch (e) {}
  var SLOW = { quick: 6, normal: 4, relaxed: 2.4 };
  function saveS() { try { localStorage.setItem('studydash', JSON.stringify(S)); } catch (e) {} }
  function paintSeg() {
    document.querySelectorAll('.seg').forEach(function (seg) {
      var k = seg.getAttribute('data-key');
      seg.querySelectorAll('button').forEach(function (b) {
        b.setAttribute('aria-pressed', String(b.getAttribute('data-v') === S[k]));
      });
    });
  }
  document.querySelectorAll('.seg button').forEach(function (b) {
    b.addEventListener('click', function () {
      var k = b.parentNode.parentNode.getAttribute('data-key');
      S[k] = b.getAttribute('data-v'); saveS(); paintSeg(); updateCount();
    });
  });
  paintSeg();

  /* ---------- file reading ---------- */
  var files = [], fid = 0, QS = [];
  function loadScript(src) {
    return new Promise(function (res, rej) {
      var s = document.createElement('script');
      s.src = src; s.onload = res; s.onerror = function () { rej(new Error('load')); };
      document.head.appendChild(s);
    });
  }
  var zipP = null;
  function needZip() {
    if (window.JSZip) return Promise.resolve();
    return zipP || (zipP = loadScript('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js'));
  }
  function xmlToText(x, para) {
    return decode(x.replace(new RegExp('</' + para + '>', 'g'), '\u0001').replace(/<w:tab\/>/g, ' ').replace(/<[^>]+>/g, '').replace(/\u0001/g, '\n'));
  }
  async function readDocx(f) {
    await needZip();
    var z = await JSZip.loadAsync(await f.arrayBuffer());
    var x = await z.file('word/document.xml').async('string');
    return xmlToText(x, 'w:p');
  }
  async function readPptx(f) {
    await needZip();
    var z = await JSZip.loadAsync(await f.arrayBuffer());
    var names = Object.keys(z.files)
      .filter(function (n) { return /^ppt\/slides\/slide\d+\.xml$/.test(n); })
      .sort(function (a, b) { return parseInt(a.match(/(\d+)/)[1]) - parseInt(b.match(/(\d+)/)[1]); });
    var out = [];
    for (var i = 0; i < names.length; i++) {
      var x = await z.file(names[i]).async('string');
      out.push(xmlToText(x, 'a:p'));
    }
    return out.join('\n\n');
  }
  async function readPdf(f) {
    if (!window.pdfjsLib) {
      await loadScript('https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js');
      var w = URL.createObjectURL(new Blob(
        ["importScripts('https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js');"],
        { type: 'text/javascript' }
      ));
      pdfjsLib.GlobalWorkerOptions.workerSrc = w;
    }
    var pdf = await pdfjsLib.getDocument({ data: new Uint8Array(await f.arrayBuffer()) }).promise;
    var out = '';
    for (var p = 1; p <= pdf.numPages; p++) {
      var pg = await pdf.getPage(p), tc = await pg.getTextContent(), lastY = null, line = '';
      for (var k = 0; k < tc.items.length; k++) {
        var it = tc.items[k], y = it.transform[5];
        if (lastY !== null && Math.abs(y - lastY) > 3) { out += line.trim() + '\n'; line = ''; }
        line += it.str; lastY = y;
        if (it.hasEOL) { out += line.trim() + '\n'; line = ''; lastY = null; }
      }
      out += line.trim() + '\n\n';
    }
    return out;
  }
  function jsonToText(raw) {
    try {
      var d = JSON.parse(raw), lines = [];
      var qk = ['question', 'prompt', 'front', 'q'], ak = ['answer', 'back', 'a'], tk = ['term', 'word', 'name'], dk = ['definition', 'meaning', 'description'];
      var pick = function (o, keys) { for (var i = 0; i < keys.length; i++) { if (typeof o[keys[i]] === 'string') return o[keys[i]]; } return null; };
      var walk = function (v) {
        if (typeof v === 'string') { lines.push(v); return; }
        if (Array.isArray(v)) { v.forEach(walk); return; }
        if (v && typeof v === 'object') {
          var q = pick(v, qk), a = pick(v, ak), t = pick(v, tk), df = pick(v, dk);
          if (q && a) { lines.push('Q: ' + q); lines.push('A: ' + a); return; }
          if (t && df) { lines.push(t + ': ' + df); return; }
          Object.keys(v).forEach(function (k) { walk(v[k]); });
        }
      };
      walk(d); return lines.join('\n');
    } catch (e) { return raw; }
  }
  async function readFile(f, ext) {
    if (ext === 'docx') return readDocx(f);
    if (ext === 'pptx') return readPptx(f);
    if (ext === 'pdf') return readPdf(f);
    var t = await f.text();
    if (ext === 'json') t = jsonToText(t);
    if (ext === 'html' || ext === 'htm') {
      t = t.replace(/<\/(p|div|li|h[1-6]|tr)>|<br\s*\/?>/gi, '\n');
      var d = new DOMParser().parseFromString(t, 'text/html');
      d.querySelectorAll('script,style').forEach(function (n) { n.remove(); });
      t = d.body ? d.body.textContent : '';
    }
    return t;
  }
  async function addFiles(list) {
    var addedReadableFile = false;
    for (var i = 0; i < list.length; i++) {
      var f = list[i];
      var rec = { id: ++fid, name: f.name, ext: (f.name.split('.').pop() || '').toLowerCase(), text: '', state: 'reading' };
      files.push(rec); renderChips();
      try { rec.text = await readFile(f, rec.ext); rec.state = rec.text.trim() ? 'ok' : 'empty'; if (rec.state === 'ok') addedReadableFile = true; }
      catch (e) { rec.state = 'fail'; }
      renderChips(); rebuild();
    }
    // One AI request after the complete drop/selection has finished reading.
    if (addedReadableFile) await generateAIReviewer(true);
  }
  function renderChips() {
    var ul = $('chips'); ul.textContent = '';
    files.forEach(function (r) {
      var li = document.createElement('li');
      var nm = document.createElement('span'); nm.className = 'nm'; nm.textContent = r.name;
      var st = document.createElement('span'); st.className = 'st';
      if (r.state === 'reading') st.textContent = 'Reading…';
      else if (r.state === 'ok') st.textContent = Math.max(1, Math.round(r.text.length / 1000)) + 'k characters';
      else if (r.state === 'empty') { st.textContent = 'No text found'; st.className = 'st bad'; }
      else { st.textContent = "Couldn't read it. Paste its text instead."; st.className = 'st bad'; }
      var x = document.createElement('button');
      x.type = 'button'; x.className = 'x'; x.textContent = '×'; x.setAttribute('aria-label', 'Remove ' + r.name);
      x.addEventListener('click', function () { files = files.filter(function (q) { return q.id !== r.id; }); renderChips(); rebuild(); });
      li.appendChild(nm); li.appendChild(st); li.appendChild(x); ul.appendChild(li);
    });
  }
  var drop = $('drop');
  ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('hot'); }); });
  ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('hot'); }); });
  drop.addEventListener('drop', function (e) {
    if (e.dataTransfer && e.dataTransfer.files.length) addFiles(Array.prototype.slice.call(e.dataTransfer.files));
  });
  $('browse').addEventListener('click', function () { $('file').click(); });
  $('file').addEventListener('change', function (e) { addFiles(Array.prototype.slice.call(e.target.files)); e.target.value = ''; });
  var pt = null;
  $('paste').addEventListener('input', function () { clearTimeout(pt); pt = setTimeout(rebuild, 250); });

  /* ---------- question making ---------- */
  var STOP = new Set(('the of and to in is are was were be been being a an that this these those for on with as by at from it its or but not which who whom whose what when where why how can could may might shall should will would have has had do does did into than then so such their there they them he she his her we our you your also more most other some any each both between during after before over under about above below up down out off again further once here all only own same too very just because while if until against through').split(' '));
  var TOK = /[\p{L}\p{N}]+(?:[-'’][\p{L}\p{N}]+)*/gu;

  function extractEmbeddedChoices(text) {
    var lines = text.replace(/\r/g, '').split('\n').map(function (l) { return l.trim(); });
    var out = [];
    for (var i = 0; i < lines.length; i++) {
      var line = lines[i];
      if (!line) continue;
      var singleMatch = line.match(/^(?:Q|Question)\s*\d*\s*[:.)]\s*(.+?)\s+(?=[A-Ea-e][).:]\s)/i);
      if (singleMatch) {
        var optRe = /\b([A-Ea-e])[).:]\s*([^A-Ea-e]+?)(?=\s+[A-Ea-e][).:]|\s*$)/g;
        var opts = [], o;
        while ((o = optRe.exec(line))) opts.push({ letter: o[1].toUpperCase(), text: clean(o[2]) });
        if (opts.length >= 2) {
          var ansLetter = null;
          for (var j = i + 1; j < Math.min(i + 12, lines.length); j++) {
            var am = lines[j].match(/^(?:A|Ans|Answer)\s*\d*\s*[:.)]\s*([A-Ea-e])\b/i);
            if (am) { ansLetter = am[1].toUpperCase(); i = j; break; }
          }
          var correct = ansLetter ? opts.find(function (x) { return x.letter === ansLetter; }) : opts[0];
          if (!correct) correct = opts[0];
          out.push({ t: singleMatch[1], d: correct.text, kind: 'qa', opts: opts.map(function (x) { return x.text; }), correctText: correct.text });
          continue;
        }
      }
      if (/^(?:Q|Question)\s*\d*\s*[:.)]/i.test(line)) {
        var qText2 = line.replace(/^(?:Q|Question)\s*\d*\s*[:.)]\s*/i, '').trim();
        if (!qText2) continue;
        var opts2 = [], k = i + 1;
        while (k < lines.length && opts2.length < 5) {
          var om = lines[k].match(/^([A-Ea-e])[).:]\s*(.+)$/);
          if (!om) break;
          opts2.push({ letter: om[1].toUpperCase(), text: clean(om[2]) }); k++;
        }
        if (opts2.length >= 2) {
          var ansLetter2 = null;
          for (var z = k; z < Math.min(k + 6, lines.length); z++) {
            var am2 = lines[z].match(/^(?:A|Ans|Answer)\s*\d*\s*[:.)]\s*([A-Ea-e])\b/i);
            if (am2) { ansLetter2 = am2[1].toUpperCase(); k = z + 1; break; }
          }
          var correct2 = ansLetter2 ? opts2.find(function (x) { return x.letter === ansLetter2; }) : null;
          if (!correct2) correct2 = opts2[0];
          out.push({ t: qText2, d: correct2.text, kind: 'qa', opts: opts2.map(function (x) { return x.text; }), correctText: correct2.text });
          i = k - 1; continue;
        }
      }
      if (/^[A-Ea-e][).:]\s/.test(lines[i + 1] || '')) {
        var qText3 = line;
        if (qText3.length > 20 && qText3.length < 300 && !/^[A-Ea-e][).:]\s/.test(qText3)) {
          var opts3 = [], kk = i + 1;
          while (kk < lines.length && opts3.length < 5) {
            var om3 = lines[kk].match(/^([A-Ea-e])[).:]\s*(.+)$/);
            if (!om3) break;
            opts3.push({ letter: om3[1].toUpperCase(), text: clean(om3[2]) }); kk++;
          }
          if (opts3.length >= 2) {
            var ansLetter3 = null;
            for (var zz = kk; zz < Math.min(kk + 6, lines.length); zz++) {
              var am3 = lines[zz].match(/^(?:A|Ans|Answer)\s*\d*\s*[:.)]\s*([A-Ea-e])\b/i);
              if (am3) { ansLetter3 = am3[1].toUpperCase(); kk = zz + 1; break; }
            }
            var correct3 = ansLetter3 ? opts3.find(function (x) { return x.letter === ansLetter3; }) : opts3[0];
            if (!correct3) correct3 = opts3[0];
            out.push({ t: qText3, d: correct3.text, kind: 'qa', opts: opts3.map(function (x) { return x.text; }), correctText: correct3.text });
            i = kk - 1; continue;
          }
        }
      }
    }
    return out;
  }

  function parseSource(text, ext) {
    var pairs = [], sents = [];
    var lines = text.replace(/\r/g, '').split('\n').map(function (l) { return l.trim(); }).filter(Boolean);
    if (ext === 'csv' || ext === 'tsv') {
      lines.forEach(function (l, i) {
        var a, b, m;
        if (ext === 'tsv' || l.indexOf('\t') > -1) {
          var p = l.split('\t'); if (p.length < 2) return; a = p[0]; b = p.slice(1).join(' ');
        } else {
          m = l.match(/^"([^"]+)"\s*,\s*"?(.*?)"?$/) || l.match(/^([^,]+),\s*(.+)$/); if (!m) return; a = m[1]; b = m[2];
        }
        a = clean(a); b = clean(String(b).replace(/^"|"$/g, ''));
        if (i === 0 && /^(term|question|front|word|prompt)$/i.test(a)) return;
        if (a && b) pairs.push({ t: a, d: b, kind: (/\?$/.test(a) || a.split(' ').length > 8) ? 'qa' : 'td' });
      });
      return { pairs: pairs, sents: sents };
    }
    var embedded = extractEmbeddedChoices(text);
    embedded.forEach(function (p) { pairs.push(p); });
    var merged = [];
    lines.forEach(function (l) {
      var last = merged[merged.length - 1];
      if (last && /^[a-z]/.test(l) && !/[.!?:;]$/.test(last)) merged[merged.length - 1] = last + ' ' + l;
      else merged.push(l);
    });
    for (var i = 0; i < merged.length; i++) {
      var l = merged[i].replace(/^#+\s*/, '').replace(/^(?:[-*•▪]\s+|\d+[.)]\s+)/, '');
      var m = l.match(/^(?:Q|Question)\s*\d*\s*[:.)]\s*(.+?)\s+(?:A|Ans|Answer)\s*[:.)]\s*(.+)$/i);
      if (m) { pairs.push({ t: clean(m[1]), d: clean(m[2]), kind: 'qa' }); continue; }
      m = l.match(/^(?:Q|Question)\s*\d*\s*[:.)]\s*(.+)$/i);
      if (m) {
        var n = (merged[i + 1] || '').match(/^(?:A|Ans|Answer)\s*\d*\s*[:.)]\s*(.+)$/i);
        if (n) { pairs.push({ t: clean(m[1]), d: clean(n[1]), kind: 'qa' }); i++; }
        continue;
      }
      m = l.match(/^(.{2,60}?)\s*(?::|\s[-–—]\s|\s=\s)\s*(.{10,260})$/);
      if (m) {
        var term = m[1].replace(/\*+/g, ''); var wc = term.split(' ').length;
        if (wc <= 4 && !/[.!?]$/.test(term) && !/\b(is|are|was|were|can|will|has|have)\b/i.test(term) && !/^https?/i.test(m[2])) {
          pairs.push({ t: clean(term), d: clean(m[2].replace(/\*+/g, '')), kind: 'td' }); continue;
        }
      }
      var parts = l.length > 220 ? (l.match(/[^.!?]+[.!?]+(?:\s|$)/g) || [l]) : [l];
      parts.forEach(function (p) { p = clean(p); if (p.split(' ').length >= 6 && p.length <= 230) sents.push(p); });
    }
    return { pairs: pairs, sents: sents };
  }

  function mc(prompt, hint, ans, pool, explicitOpts) {
    if (explicitOpts && explicitOpts.length >= 2) {
      var unique = uniq(explicitOpts); if (unique.length < 2) unique = explicitOpts.slice();
      var shuffled = shuffle(unique);
      if (shuffled.indexOf(ans) < 0) shuffled[0] = ans;
      return { prompt: prompt, hint: hint, opts: shuffled, correct: shuffled.indexOf(ans), id: norm(prompt).slice(0, 80) };
    }
    var a = norm(ans); var c = pool.filter(function (x) { return norm(x) !== a; });
    if (c.length < 2) return null;
    var d = c.map(function (x) { return { x: x, k: Math.abs(x.length - ans.length) + Math.random() * 12 }; })
             .sort(function (u, v) { return u.k - v.k; }).slice(0, 2).map(function (o) { return o.x; });
    return { prompt: prompt, hint: hint, opts: [ans, d[0], d[1]], correct: 0, id: norm(prompt).slice(0, 80) };
  }

  function cloze(sent, words, freq) {
    var toks = [], m; TOK.lastIndex = 0;
    while ((m = TOK.exec(sent))) toks.push({ s: m[0], i: m.index });
    var ls = sent.toLowerCase(), best = null, bs = -1;
    toks.forEach(function (t, k) {
      var l = t.s.toLowerCase();
      if (k === 0 || t.s.length < 4 || STOP.has(l)) return;
      if (ls.split(l).length - 1 !== 1) return;
      var sc = Math.random() * 1.5;
      if (/^\p{Lu}/u.test(t.s)) sc += 3;
      if (/\d/.test(t.s)) sc += 2.5;
      if (t.s.length >= 8) sc += 2; else if (t.s.length >= 6) sc += 1;
      if ((freq[l] || 1) <= 3) sc += 1;
      if (sc > bs) { bs = sc; best = t; }
    });
    if (!best) return null;
    var ans = best.s, al = ans.toLowerCase(), isNum = /^\d+$/.test(ans), isCap = /^\p{Lu}/u.test(ans);
    var base = words.filter(function (w) { return w.l !== al && ls.indexOf(w.l) < 0 && (isNum ? /^\d+$/.test(w.s) : !/^\d+$/.test(w.s)); });
    var pool = base.filter(function (w) { return /^\p{Lu}/u.test(w.s) === isCap; });
    if (pool.length < 2) pool = base;
    var d = pool.map(function (w) { return { s: w.s, k: Math.abs(w.s.length - ans.length) + Math.random() * 8 }; })
                .sort(function (u, v) { return u.k - v.k; }).slice(0, 2).map(function (o) { return o.s; });
    if (isNum && d.length < 2) {
      var n = parseInt(ans, 10), offs = shuffle([1, 2, 5, 10, 50]), k = 0;
      while (d.length < 2 && k < offs.length) {
        var v = String(n + (Math.random() < .5 ? -1 : 1) * offs[k++]);
        if (+v >= 0 && v !== ans && d.indexOf(v) < 0) d.push(v);
      }
    }
    if (d.length < 2) return null;
    var prompt = sent.slice(0, best.i) + '_____' + sent.slice(best.i + ans.length);
    return { prompt: prompt, hint: 'Fill in the blank', opts: [ans, d[0], d[1]], correct: 0, id: norm(sent).slice(0, 80) };
  }

  function buildQuestions(srcs) {
    var pairs = [], sents = [], all = '';
    srcs.forEach(function (s) {
      var r = parseSource(s.text, s.ext);
      pairs = pairs.concat(r.pairs); sents = sents.concat(r.sents); all += '\n' + s.text;
    });
    var seen = {};
    pairs = pairs.filter(function (p) { var k = norm(p.t) + '|' + norm(p.d); if (seen[k]) return false; seen[k] = 1; return true; });
    var termPool = uniq(pairs.filter(function (p) { return p.kind === 'td'; }).map(function (p) { return p.t; }));
    var ansPool = uniq(pairs.filter(function (p) { return p.kind === 'qa'; }).map(function (p) { return p.d; }));
    var out = [];
    pairs.forEach(function (p) {
      var q;
      if (p.opts && p.opts.length >= 2) q = mc(p.t, 'Pick the answer', p.d, [], p.opts);
      else if (p.kind === 'td') q = mc(p.d, 'Which term matches?', p.t, termPool);
      else q = mc(p.t, 'Pick the answer', p.d, ansPool);
      if (q) out.push(q);
      else if (p.d.split(' ').length >= 6) sents.push(p.d);
    });
    var freq = {}, words = [], wseen = {};
    (all.match(TOK) || []).forEach(function (w) {
      var l = w.toLowerCase(); freq[l] = (freq[l] || 0) + 1;
      if (w.length >= 4 && !STOP.has(l) && !wseen[l]) { wseen[l] = 1; words.push({ s: w, l: l }); }
    });
    var sseen = {};
    shuffle(sents).forEach(function (s) {
      var k = norm(s); if (sseen[k]) return; sseen[k] = 1;
      var q = cloze(s, words, freq); if (q) out.push(q);
    });
    var qs = {};
    out = out.filter(function (q) { if (qs[q.id]) return false; qs[q.id] = 1; return true; });
    return shuffle(out).slice(0, 80);
  }

  function rebuild() {
    try {
      var srcs = files.filter(function (f) { return f.state === 'ok'; })
        .map(function (f) { return { text: f.text, ext: (f.ext === 'csv' || f.ext === 'tsv') ? f.ext : 'txt' }; });
      var pasted = $('paste').value;
      if (pasted.trim()) srcs.push({ text: pasted, ext: 'txt' });
      QS = srcs.length ? buildQuestions(srcs) : [];
      QS.hasSource = srcs.length > 0;
    } catch (e) { QS = []; QS.hasSource = true; }
    updateCount();
  }
  function updateCount() {
    var n = QS.length, c = $('count');
    if (n) {
      var per = S.per === 'all' ? n : Math.min(+S.per, n);
      c.textContent = n + ' question' + (n === 1 ? '' : 's') + ' ready, ' + per + ' per run';
    } else {
      c.textContent = QS.hasSource ? 'No questions found yet. Try lines like “Term: definition”.' : 'Add a file or paste notes to begin.';
    }
    $('start').disabled = !n;
  }

  /* ---------- AI reviewer generation ---------- */
  var aiBusy = false, aiPending = false;
  function setAIStatus(message, state) {
    var node = $('aiStatus');
    node.textContent = message;
    node.className = 'ai-status' + (state ? ' ' + state : '');
  }
  async function generateAIReviewer(automatic) {
    if (aiBusy) { aiPending = true; return; }
    var docs = files.filter(function (f) { return f.state === 'ok' && f.text.trim(); })
      .map(function (f) { return { name: f.name, text: f.text }; });
    var pasted = $('paste').value.trim();
    if (pasted) docs.push({ name: 'Pasted notes', text: pasted });
    if (!docs.length) {
      if (!automatic) setAIStatus('Upload a readable file or paste your notes first.', 'bad');
      return;
    }
    aiBusy = true; $('aiGenerate').disabled = true; $('aiGenerate').textContent = '✦ Examining files…';
    setAIStatus('AI is examining all readable material and building questions. Please wait…', 'busy');
    try {
      var response = await fetch('/api/generate-reviewer', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ documents: docs, count: Number($('aiCount').value) || 20 })
      });
      var payload = await response.json().catch(function () { return {}; });
      if (!response.ok) throw new Error(payload.error || ('AI request failed (' + response.status + ').'));
      if (!payload.questions || !payload.questions.length) throw new Error('The AI could not find enough supported material to create questions.');
      var made = payload.questions.map(function (q, i) {
        var opts = Array.isArray(q.options) ? q.options.map(clean) : [];
        var correct = Number(q.correctIndex);
        if (opts.length < 3 || opts.length > 5 || !Number.isInteger(correct) || correct < 0 || correct >= opts.length) return null;
        return { prompt: clean(q.question), hint: clean(q.topic || q.explanation || 'AI reviewer'), opts: opts, correct: correct, id: 'ai-' + i + '-' + norm(q.question).slice(0, 70), explanation: clean(q.explanation || '') };
      }).filter(Boolean);
      if (!made.length) throw new Error('The AI response did not contain valid multiple-choice questions. Please try again.');
      QS = made; QS.hasSource = true; updateCount();
      setAIStatus('Reviewer ready! AI created ' + made.length + ' questions from ' + docs.length + ' source' + (docs.length === 1 ? '' : 's') + '. Press Start running to play.', 'good');
    } catch (err) {
      var msg = err && err.message ? err.message : 'Unknown error';
      if (/failed to fetch|networkerror/i.test(msg)) msg = 'Cannot reach the AI server. Start StudyDash with “npm start” and make sure your API key is set in .env.';
      setAIStatus('AI generation unavailable: ' + msg + (QS.length ? ' Your existing local reviewer is still available.' : ''), 'bad');
    } finally {
      aiBusy = false; $('aiGenerate').disabled = false; $('aiGenerate').textContent = '✦ Generate Reviewer';
      if (aiPending) { aiPending = false; await generateAIReviewer(true); }
    }
  }
  // FIX: call the defined function name (was generateReviewer -> ReferenceError).
  $('aiGenerate').addEventListener('click', function () { generateAIReviewer(false); });

  var SAMPLE = [
    'Information Technology (IT): The use of computers, networks, software, and digital systems to store, process, and communicate information.',
    'Computer: An electronic device that accepts data, processes it, stores it, and produces output.',
    'Hardware: The physical components of a computer that can be seen and touched.',
    'Software: A set of programs and instructions that tells a computer how to perform specific tasks.',
    'Operating System: System software that manages computer hardware, software resources, and applications.',
    'CPU (Central Processing Unit): The main component of a computer that executes instructions and processes data.',
    'RAM (Random Access Memory): Temporary memory that stores data and programs currently being used by the computer.',
    'ROM (Read-Only Memory): Non-volatile memory that stores permanent instructions needed to start a computer.',
    'Motherboard: The main circuit board that connects and allows communication between computer components.',
    'Algorithm: A step-by-step procedure used to solve a problem or perform a task.',
    'Programming Language: A formal language used to write instructions that a computer can execute.',
    'Variable: A named storage location used to hold data that can change during program execution.',
    'Database: An organized collection of information that can be stored, accessed, managed, and updated.',
    'DBMS (Database Management System): Software used to create, organize, retrieve, and manage databases.',
    'Primary Key: A field that uniquely identifies each record in a database table.',
    'Foreign Key: A field in one table that references the primary key of another table.',
    'HTML (HyperText Markup Language): The standard markup language used to structure content on web pages.',
    'CSS (Cascading Style Sheets): A stylesheet language used to control the appearance and layout of web pages.',
    'JavaScript: A programming language used to add interactivity and dynamic behavior to websites.',
    'IP Address: A unique numerical address assigned to a device connected to a network.',
    'LAN (Local Area Network): A network that connects computers and devices within a limited geographical area.',
    'WAN (Wide Area Network): A network that connects computers and networks across large geographical areas.',
    'HTTP (Hypertext Transfer Protocol): A protocol used to transfer data between web browsers and web servers.',
    'HTTPS: The secure version of HTTP that uses encryption to protect data during communication.',
    'Cybersecurity: The practice of protecting computers, networks, and information from unauthorized access and attacks.',
    'Firewall: A security system that monitors and controls incoming and outgoing network traffic.',
    'Malware: Software designed to damage, disrupt, or gain unauthorized access to computer systems.',
    'Phishing: A cyberattack that tricks people into revealing sensitive information through fake messages or websites.',
    'Cloud Computing: The delivery of computing services such as storage, servers, and software through the internet.',
    'Artificial Intelligence (AI): The ability of computer systems to perform tasks that normally require human intelligence.',
    '',
    'Q: What does BSIT stand for?',
    'A: Bachelor of Science in Information Technology',
    'Q: What is the brain of the computer?',
    'A: Central Processing Unit (CPU)',
    'Q: Which computer memory temporarily stores running programs and data?',
    'A: RAM (Random Access Memory)',
    'Q: What is the main function of an operating system?',
    'A: To manage computer hardware, software, and system resources.',
    'Q: Which programming language is commonly used to create interactive websites?',
    'A: JavaScript',
    'Q: What language is used to structure web pages?',
    'A: HTML',
    'Q: What is the purpose of CSS?',
    'A: To style and design the appearance of web pages.',
    'Q: What does SQL stand for?',
    'A: Structured Query Language',
    'Q: Which SQL command is used to retrieve data from a database?',
    'A: SELECT',
    'Q: Which SQL command is used to add new records to a table?',
    'A: INSERT',
    'Q: What is a primary key used for?',
    'A: To uniquely identify each record in a database table.',
    'Q: What is the smallest unit of digital information?',
    'A: Bit',
    'Q: How many bits are in one byte?',
    'A: 8 bits',
    'Q: What does URL stand for?',
    'A: Uniform Resource Locator',
    'Q: What device connects different networks together?',
    'A: Router',
    'Q: What device connects multiple computers within a LAN?',
    'A: Network Switch',
    'Q: What does DNS stand for?',
    'A: Domain Name System',
    'Q: What is the purpose of an IP address?',
    'A: To identify a device on a network and enable communication.',
    'Q: What is the process of finding and fixing errors in a program called?',
    'A: Debugging',
    'Q: What symbol is commonly used for comments in JavaScript single-line code?',
    'A: Double forward slash (//)',
    'Q: What is an algorithm?',
    'A: A step-by-step set of instructions for solving a problem.',
    'Q: What is the process of converting source code into machine code called?',
    'A: Compilation',
    'Q: What is a loop in programming?',
    'A: A structure that repeatedly executes a block of code while a condition is met.',
    'Q: What is a conditional statement?',
    'A: A programming structure that executes code based on whether a condition is true or false.',
    'Q: What is the purpose of a firewall?',
    'A: To monitor and control network traffic to protect systems from unauthorized access.',
    'Q: What is phishing?',
    'A: A cyberattack that uses fake messages or websites to steal sensitive information.',
    'Q: What is cloud computing?',
    'A: Using internet-based services to access computing resources such as storage and software.',
    'Q: What does AI stand for?',
    'A: Artificial Intelligence',
    '',
    'A database table organizes information into rows and columns, where each row represents a record and each column represents a field.',
    'An operating system manages processes, memory, files, devices, and user interaction.',
    'In programming, a function is a reusable block of code designed to perform a specific task.',
    'The software development life cycle (SDLC) includes planning, analysis, design, development, testing, deployment, and maintenance.',
    'A computer network allows connected devices to exchange information and share resources.',
    'Normalization organizes database tables to reduce data redundancy and improve data integrity.',
    'Object-oriented programming is based on objects and classes and commonly uses encapsulation, inheritance, polymorphism, and abstraction.',
    'Cybersecurity uses authentication, authorization, encryption, and other security measures to protect digital information.',
    'Responsive web design allows websites to adjust their layout to different screen sizes and devices.',
    'Version control systems track changes in source code and allow developers to collaborate on software projects.'
  ].join('\n');
  $('sample').addEventListener('click', function () { $('paste').value = SAMPLE; rebuild(); });

  /* ---------- game state ---------- */
  var cv = $('cv'), ctx = cv.getContext('2d'), stage = $('stage');
  var W = 0, H = 0, DPR = 1, laneW = 0, horizon = 0, bottom = 0;
  var F = 7, GR = 26, JV = 7.2, SLOWZ = 40;
  var G = null, running = false, attempt = 0, missed = new Set(), last = 0, raf = 0;
  var coins = 0, HINT_COST = 3;
  var hills = [], trees = [];
  function genScenery() {
    hills = []; trees = [];
    for (var i = 0; i < 15; i++) hills.push({ x: Math.random() * 2, w: 0.2 + Math.random() * 0.4, h: 0.1 + Math.random() * 0.15 });
    for (var j = 0; j < 20; j++) trees.push({ x: Math.random() * 1.8 - 0.4, side: Math.random() > 0.5 ? 1 : -1, h: 0.2 + Math.random() * 0.4 });
  }
  genScenery();
  function resize() {
    var r = stage.getBoundingClientRect(); if (!r.width) return;
    DPR = Math.min(2, window.devicePixelRatio || 1);
    W = r.width; H = r.height;
    cv.width = Math.round(W * DPR); cv.height = Math.round(H * DPR);
    ctx.setTransform(DPR, 0, 0, DPR, 0, 0);
    laneW = Math.min(W * .3, H * .2); horizon = H * .35; bottom = H * .86;
  }
  window.addEventListener('resize', function () { if (running) resize(); });
  function laneCountFor(q) { return Math.max(3, Math.min(5, q.opts.length)); }
  function makeDeck() {
    var miss = shuffle(QS.filter(function (q) { return missed.has(q.id); }));
    var rest = shuffle(QS.filter(function (q) { return !missed.has(q.id); }));
    var d = miss.concat(rest);
    var n = S.per === 'all' ? d.length : Math.min(+S.per, d.length);
    return d.slice(0, n);
  }
  function newRun() {
    attempt++;
    var deck = makeDeck();
    G = {
      state: 'run', dist: 0, speed: 11, base: 11, px: 0, lane: 0,
      vx: 0, jy: 0, vy: 0, slide: 0, tilt: 0,
      phase: 0, objs: [], coinsObj: [], cursor: 34, rowsSince: 0, rowsNeed: 2, qi: 0, deck: deck,
      answered: 0, streak: 0, best: 0, parts: [], shake: 0, t: 0, deadT: 0, wonT: 0,
      cause: null, wrong: null, shown: null, overShown: false, final: false,
      lanes: 3, hintUsed: false,
      // Keep answer identity separate from the runner's animated position.
      selectedOption: 1, selectedGate: null
    };
    hideQ(); $('over').hidden = true;
    fillWorld(); updateHud();
  }
  function fillWorld() {
    while (!G.final && G.cursor < G.dist + 120) {
      if (G.rowsSince >= G.rowsNeed) {
        var q = G.deck[G.qi]; var n = laneCountFor(q); G.lanes = n;
        var order = shuffle(q.opts.map(function (_, i) { return i; }));
        var opts = order.map(function (i) { return q.opts[i]; });
        var correct = order.indexOf(q.correct);
        G.objs.push({ type: 'gate', wz: G.cursor + 30, idx: G.qi, q: q, opts: opts, correct: correct, done: false, broke: null, lanes: n });
        G.qi++; G.rowsSince = 0; G.rowsNeed = 1 + rnd(3); G.cursor += 64;
        if (G.qi >= G.deck.length) G.final = true;
      } else { spawnRow(G.cursor); G.cursor += 15 + rnd(8); G.rowsSince++; }
    }
  }
  function spawnRow(wz) {
    var k = rnd(3); var lanes = G.lanes; var laneList = [];
    for (var i = 0; i < lanes; i++) laneList.push(i - Math.floor(lanes / 2));
    if (k === 0) {
      shuffle(laneList).slice(0, 1 + rnd(2)).forEach(function (l) { G.objs.push({ type: 'barrier', wz: wz, lane: l }); });
    } else if (k === 1) {
      laneList.forEach(function (l) { G.objs.push({ type: 'overhead', wz: wz, lane: l }); });
    } else {
      shuffle(laneList).slice(0, 1 + rnd(2)).forEach(function (l) { G.objs.push({ type: 'train', wz: wz, lane: l, speed: 5 + Math.random() * 7, dir: Math.random() > 0.5 ? 1 : -1, offset: Math.random() * 20 }); });
    }
    if (Math.random() < 0.55) {
      var cl = laneList[rnd(laneList.length)];
      for (var c = 0; c < 1 + rnd(3); c++) G.coinsObj.push({ wz: wz + c * 2, lane: cl, taken: false, spin: Math.random() * 6.28 });
    }
  }
  function nextGate() {
    for (var i = 0; i < G.objs.length; i++) { var o = G.objs[i]; if (o.type === 'gate' && !o.done) return o; }
    return null;
  }
  function showQ(g) {
    if (G.shown === g) return;
    G.shown = g; G.hintUsed = false;
    $('qn').textContent = 'Question ' + (g.idx + 1) + ' of ' + G.deck.length;
    $('qhint').textContent = g.q.hint;
    $('qtext').textContent = g.q.prompt;
    var box = $('qopts'); box.textContent = '';
    g.opts.forEach(function (t, i) {
      var b = document.createElement('button'); b.type = 'button'; b.className = 'opt'; b.setAttribute('data-lane', String(i - Math.floor(g.opts.length / 2)));
      var bd = document.createElement('span'); bd.className = 'bd'; bd.textContent = String.fromCharCode(65 + i);
      bd.style.background = LC[i % LC.length] || VIOLET;
      var tx = document.createElement('span'); tx.className = 'tx'; tx.textContent = t;
      b.appendChild(bd); b.appendChild(tx);
      // Select this exact answer index. Do not infer A/B/C from a moving lane.
      b.addEventListener('click', function () { selectOption(g, i); });
      box.appendChild(b);
    });
    $('qcard').hidden = false; paintOpts();
    // Re-clamp the lane to this question's option count as soon as it appears.
    setLane(G.lane);
  }
  function hideQ() { $('qcard').hidden = true; if (G) G.shown = null; }
  function paintOpts() { $('qopts').querySelectorAll('.opt').forEach(function (b) { b.classList.toggle('on', +b.getAttribute('data-lane') === G.lane); }); }
  function updateHud() {
    $('hq').textContent = 'Answered ' + G.answered + ' / ' + G.deck.length;
    $('hs').textContent = 'Streak ' + G.streak;
    $('ha').textContent = 'Attempt ' + attempt;
    $('hcoins').textContent = '🪙 ' + coins;
    $('bar').style.width = (G.deck.length ? G.answered / G.deck.length * 100 : 0) + '%';
  }
  function useHint() {
    if (!G || G.state !== 'run' || !G.shown || G.hintUsed) return;
    if (coins < HINT_COST) {
      var toast = $('hintToast'); toast.hidden = false;
      clearTimeout(toast._t); toast._t = setTimeout(function () { toast.hidden = true; }, 1500);
      return;
    }
    coins -= HINT_COST; G.hintUsed = true; updateHud();
    var g = G.shown;
    $('qopts').querySelectorAll('.opt').forEach(function (b, i) { if (i === g.correct) b.classList.add('hint-glow'); });
  }

  function setLane(l) {
    if (!G || G.state !== 'run') return;
    var g = G.shown || nextGate();
    var n = g ? g.opts.length : G.lanes;
    var minLane = -Math.floor(n / 2), maxLane = Math.floor((n - 1) / 2);
    G.lane = Math.max(minLane, Math.min(maxLane, l));
    if (g) {
      G.selectedGate = g;
      G.selectedOption = G.lane + Math.floor(n / 2);
    }
    if (G.shown) paintOpts();
  }

  function selectOption(g, index) {
    if (!G || G.state !== 'run' || !g || G.shown !== g) return;
    var n = g.opts.length;
    index = Math.max(0, Math.min(n - 1, Math.trunc(index)));
    G.selectedGate = g;
    G.selectedOption = index;
    G.lane = index - Math.floor(n / 2);
    paintOpts();
  }

  function move(d) { setLane(G.lane + d); }
  function jump() { if (!G || G.state !== 'run' || G.jy > 0) return; G.vy = JV; G.jy = .001; G.slide = 0; }
  function slide() { if (!G || G.state !== 'run') return; G.slide = .55; if (G.jy > 0) G.vy = -14; }
  window.addEventListener('keydown', function (e) {
    if (!running || !G) return;
    var k = e.key;
    if (k === 'ArrowLeft' || k === 'a' || k === 'A') move(-1);
    else if (k === 'ArrowRight' || k === 'd' || k === 'D') move(1);
    else if (k === 'ArrowUp' || k === 'w' || k === 'W' || k === ' ') jump();
    else if (k === 'ArrowDown' || k === 's' || k === 'S') slide();
    else if (k === 'h' || k === 'H') useHint();
    else if (/^[1-5]$/.test(k)) { var n = G.shown ? G.shown.opts.length : 3; var idx = +k - 1; if (idx < n && G.shown) selectOption(G.shown, idx); else if (idx < n) setLane(idx - Math.floor(n / 2)); }
    else return;
    e.preventDefault();
  });
  var sx = 0, sy = 0, sd = false;
  cv.addEventListener('pointerdown', function (e) { sx = e.clientX; sy = e.clientY; sd = true; try { cv.setPointerCapture(e.pointerId); } catch (x) {} });
  cv.addEventListener('pointerup', function (e) {
    if (!sd) return; sd = false;
    var dx = e.clientX - sx, dy = e.clientY - sy;
    if (Math.max(Math.abs(dx), Math.abs(dy)) < 28) { var r = cv.getBoundingClientRect(); move(e.clientX < r.left + r.width / 2 ? -1 : 1); return; }
    if (Math.abs(dx) > Math.abs(dy)) move(dx > 0 ? 1 : -1);
    else if (dy < 0) jump(); else slide();
  });
  function burst(x, y, n, colors, power) {
    for (var i = 0; i < n; i++) {
      var a = Math.random() * Math.PI * 2, sp = (.3 + Math.random()) * power;
      G.parts.push({ x: x, y: y, vx: Math.cos(a) * sp, vy: Math.sin(a) * sp - power * .5, life: 0, max: .7 + Math.random() * .5, c: colors[rnd(colors.length)], s: 4 + Math.random() * 5 });
    }
  }
  function stepParts(dt) { G.parts.forEach(function (p) { p.life += dt; p.vy += 700 * dt; p.x += p.vx * dt; p.y += p.vy * dt; }); G.parts = G.parts.filter(function (p) { return p.life < p.max; }); }
  function die(cause) { G.state = 'dead'; G.cause = cause; G.speed = 0; G.shake = REDUCE ? 0 : 1; hideQ(); burst(W / 2 + G.px * laneW, bottom - laneW * .6, 26, [CORAL, SUN, '#fff'], 380); }
  function resolveGate(o) {
    if (!o || o.done) return;

    var optionIndex = G.selectedGate === o ? G.selectedOption : -1;
    if (!Number.isInteger(optionIndex) || optionIndex < 0 || optionIndex >= o.opts.length) {
      optionIndex = Math.max(0, Math.min(o.opts.length - 1, G.lane + Math.floor(o.opts.length / 2)));
    }
    var picked = o.opts[optionIndex];
    var isCorrect = optionIndex === o.correct;
    var selectedLane = optionIndex - Math.floor(o.opts.length / 2);
    o.done = true;

    if (isCorrect) {
      G.answered++;
      G.streak++;
      G.best = Math.max(G.best, G.streak);
      o.broke = selectedLane;
      burst(W / 2 + selectedLane * laneW, bottom - laneW * .7, 34, [CORAL, BLUE, VIOLET, SUN, '#fff'], 420);
      missed.delete(o.q.id);
      hideQ();
      updateHud();
      if (G.answered >= G.deck.length) G.state = 'won';
    } else {
      G.wrong = {
        q: o.q,
        picked: picked || 'No answer selected',
        right: o.opts[o.correct]
      };
      missed.add(o.q.id);
      G.streak = 0;
      die('wrong');
    }
  }
  function update(dt) {
    G.t += dt;
    if (G.state === 'dead') {
      G.deadT += dt; G.shake = Math.max(0, G.shake - dt * 2.5); stepParts(dt);
      if (G.deadT > .9 && !G.overShown) showOver();
      return;
    }
    if (G.state === 'won') {
      G.wonT += dt; G.dist += G.speed * dt; G.phase += dt * (6 + G.speed * .8);
      G.px += (G.lane - G.px) * Math.min(1, dt * 13); stepParts(dt);
      if (G.wonT > .9 && !G.overShown) showOver();
      return;
    }
    var g = nextGate(), tgt = G.base + Math.min(4, G.answered * .3);
    if (g && g.wz - G.dist <= SLOWZ) { tgt = SLOW[S.think]; showQ(g); }
    G.speed += (tgt - G.speed) * Math.min(1, dt * (tgt < G.speed ? 3 : 1.5));
    G.dist += G.speed * dt; G.phase += dt * (6 + G.speed * .8);
    var targetX = G.lane, stiffness = 18, damping = 6;
    var dx = targetX - G.px;
    G.vx += dx * stiffness * dt - G.vx * damping * dt;
    G.px += G.vx * dt;
    var targetTilt = G.vx * 0.08;
    G.tilt += (targetTilt - G.tilt) * Math.min(1, dt * 10);
    if (G.jy > 0 || G.vy > 0) { G.vy -= GR * dt; G.jy += G.vy * dt; if (G.jy <= 0) { G.jy = 0; G.vy = 0; } }
    if (G.slide > 0) G.slide -= dt;
    fillWorld();
    var lane = Math.round(G.px);
    for (var i = 0; i < G.objs.length; i++) {
      var o = G.objs[i], rel = o.wz - G.dist;
      if (o.type === 'gate') { if (!o.done && rel <= .3) { resolveGate(o); if (G.state !== 'run') break; } continue; }
      if (rel > .9 || rel < -.6) continue;
      if (Math.abs(G.px - o.lane) > .6) continue;
      if (o.type === 'barrier' && G.jy < .52) { die('barrier'); break; }
      if (o.type === 'overhead' && G.slide <= 0) { die('overhead'); break; }
      if (o.type === 'train') { die('train'); break; }
    }
    for (var c = 0; c < G.coinsObj.length; c++) {
      var co = G.coinsObj[c]; if (co.taken) continue;
      var cr = co.wz - G.dist;
      if (cr < 1.5 && cr > -0.8 && Math.abs(G.px - co.lane) < 0.7 && G.jy < 1.4) { co.taken = true; coins++; burst(W / 2 + co.lane * laneW, bottom - laneW * 0.9, 10, ['#ffd54f', '#ffb300', '#fff59d'], 200); updateHud(); }
    }
    G.coinsObj = G.coinsObj.filter(function (co) { return co.wz - G.dist > -2 && !co.taken; });
    G.objs = G.objs.filter(function (o) { return o.wz - G.dist > -3; });
    stepParts(dt);
  }
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }
  function showOver() {
    G.overShown = true;
    var won = G.state === 'won', body = $('obody');
    body.textContent = ''; body.style.display = 'flex'; body.style.flexDirection = 'column'; body.style.gap = '10px';
    if (won) { $('otitle').textContent = 'Deck cleared'; body.appendChild(el('p', null, 'You made it through all ' + G.deck.length + ' questions in one run.')); $('again').textContent = 'Run it again'; }
    else if (G.cause === 'wrong') {
      $('otitle').textContent = 'Wrong lane';
      body.appendChild(el('p', 'qq', G.wrong.q.prompt));
      body.appendChild(el('p', 'you', 'You picked: ' + G.wrong.picked));
      body.appendChild(el('p', 'ans', 'Answer: ' + G.wrong.right));
      $('again').textContent = 'Try again';
    } else {
      $('otitle').textContent = 'You crashed';
      var msg = G.cause === 'barrier' ? 'Jump over low barriers with ↑ or a swipe up.' : G.cause === 'overhead' ? 'Slide under the yellow bars with ↓ or a swipe down.' : 'Switch lanes to get around the moving trains.';
      body.appendChild(el('p', null, msg)); $('again').textContent = 'Try again';
    }
    $('ostats').textContent = 'Answered ' + G.answered + ' of ' + G.deck.length + ' · Best streak ' + G.best + ' · Attempt ' + attempt + ' · 🪙 ' + coins;
    $('over').hidden = false; $('again').focus();
  }
  $('again').addEventListener('click', function () { newRun(); });
  function toSetup() { running = false; cancelAnimationFrame(raf); stage.hidden = true; $('setup').hidden = false; window.scrollTo(0, 0); }
  $('edit').addEventListener('click', toSetup);
  $('quit').addEventListener('click', toSetup);
  $('start').addEventListener('click', function () {
    if (!QS.length) return;
    $('setup').hidden = true; stage.hidden = false; resize();
    attempt = 0; missed = new Set(); coins = 0;
    newRun(); running = true; last = performance.now();
    cancelAnimationFrame(raf); raf = requestAnimationFrame(frame);
    stage.scrollIntoView({ block: 'start' });
  });

  /* ---------- 2D fallback ---------- */
  function rr(x, y, w, h, r) { ctx.beginPath(); if (ctx.roundRect) ctx.roundRect(x, y, w, h, r); else ctx.rect(x, y, w, h); }
  function drawBackdrop() {
    var sky = ctx.createLinearGradient(0, 0, 0, horizon);
    sky.addColorStop(0, '#4facfe'); sky.addColorStop(1, '#fde6c4');
    ctx.fillStyle = sky; ctx.fillRect(0, 0, W, horizon + 2);
    ctx.fillStyle = '#ffdf85'; ctx.beginPath(); ctx.arc(W * 0.8, horizon * 0.5, W * 0.12, 0, 7); ctx.fill();
    ctx.fillStyle = 'rgba(255, 223, 133, 0.4)'; ctx.beginPath(); ctx.arc(W * 0.8, horizon * 0.5, W * 0.18, 0, 7); ctx.fill();
    var span = W * 2; ctx.fillStyle = '#6da27f'; var off = (G.dist * 0.5) % span;
    hills.forEach(function (h) { var x = (h.x * W - off) % span; if (x < -W) x += span; ctx.beginPath(); ctx.moveTo(x - h.w * W, horizon); ctx.quadraticCurveTo(x, horizon - h.h * H, x + h.w * W, horizon); ctx.fill(); });
    ctx.fillStyle = '#4f8a5f'; var treeOff = (G.dist * 1.5) % span;
    trees.forEach(function (t) { var x = (t.x * W - treeOff) % span; if (x < -W) x += span; if (Math.abs(x - W / 2) < laneW * 2.5) return; var base = horizon + 10; var h = t.h * H * 0.6; ctx.beginPath(); ctx.moveTo(x, base); ctx.lineTo(x - h * 0.3, base - h); ctx.lineTo(x + h * 0.3, base - h); ctx.fill(); });
  }
  function drawGround() {
    var grass = ctx.createLinearGradient(0, horizon, 0, H); grass.addColorStop(0, '#86b866'); grass.addColorStop(1, '#5c8f40');
    ctx.fillStyle = grass; ctx.fillRect(0, horizon, W, H - horizon);
    var step = 3, span = bottom - horizon;
    for (var y = Math.ceil(horizon); y < H; y += step) {
      var sc = (y - horizon) / span; if (sc <= .001) continue;
      var z = F / sc - F; var band = Math.floor((z + G.dist) / 3) & 1;
      var tieW = 3.4 * laneW * sc; var tieH = Math.max(2, 0.12 * laneW * sc);
      if (band) { ctx.fillStyle = '#5a3a1e'; ctx.fillRect(W / 2 - tieW / 2, y, tieW, tieH); ctx.fillStyle = 'rgba(0,0,0,0.18)'; for (var g = 0; g < 4; g++) ctx.fillRect(W / 2 - tieW / 2 + (g + 0.5) * tieW / 4, y + tieH * 0.3, tieW / 8, tieH * 0.15); ctx.fillStyle = '#4a2e15'; ctx.fillRect(W / 2 - tieW / 2, y + tieH * 0.8, tieW, tieH * 0.2); }
      var railW = Math.max(1.5, 0.09 * laneW * sc); var laneSpan = laneW * sc; var lanes = G.lanes || 3;
      for (var li = 0; li < lanes; li++) {
        var offset = (li - (lanes - 1) / 2) * laneSpan;
        ctx.fillStyle = '#b0bec5'; ctx.fillRect(W / 2 + offset - railW / 2, y, railW, step);
        ctx.fillStyle = '#e3e8ee'; ctx.fillRect(W / 2 + offset - railW / 2, y, railW * 0.4, step);
        ctx.fillStyle = '#78909c'; ctx.fillRect(W / 2 + offset + railW * 0.1, y + step * 0.5, railW * 0.3, step * 0.5);
      }
    }
  }
  function drawObj(o, rel) {
    var s = F / (rel + F); if (s <= .03) return;
    var u = laneW * s, y = horizon + (bottom - horizon) * s;
    if (o.type === 'gate') { drawGate(o, s, u, y); return; }
    var x = W / 2 + o.lane * laneW * s;
    if (o.type === 'barrier') {
      var w = u * .88, h = u * .5;
      ctx.fillStyle = '#3a4352'; ctx.fillRect(x - w * .4, y - h, u * .07, h); ctx.fillRect(x + w * .4 - u * .07, y - h, u * .07, h);
      ctx.fillStyle = '#fff'; rr(x - w / 2, y - h, w, h * .55, u * .05); ctx.fill();
      ctx.fillStyle = CORAL; for (var i = 0; i < 4; i++) ctx.fillRect(x - w / 2 + w * (i / 4 + .0625), y - h, w / 8, h * .55);
    } else if (o.type === 'overhead') {
      var w2 = laneW * s; ctx.fillStyle = SUN; ctx.fillRect(x - w2 / 2, y - u * 1.2, w2, u * .5);
      ctx.fillStyle = INK; for (var k = 0; k < 3; k++) ctx.fillRect(x - w2 / 2 + w2 * (k / 3 + .1), y - u * 1.2, w2 * .16, u * .5);
      ctx.fillStyle = '#3a4352'; if (o.lane === -1) ctx.fillRect(x - w2 / 2, y - u * 1.2, u * .07, u * 1.2); if (o.lane === 1) ctx.fillRect(x + w2 / 2 - u * .07, y - u * 1.2, u * .07, u * 1.2);
    } else if (o.type === 'train') {
      var tw = u * 0.92, th = u * 1.4; var bob = Math.sin((G.t * 6 + (o.offset || 0)) * 3) * u * 0.02;
      ctx.save(); ctx.translate(x, y + bob);
      var tg = ctx.createLinearGradient(-tw / 2, 0, tw / 2, 0); tg.addColorStop(0, '#2c3e50'); tg.addColorStop(0.5, '#4a6a8a'); tg.addColorStop(1, '#1a2a3a');
      ctx.fillStyle = tg; rr(-tw / 2, -th, tw, th, u * .06); ctx.fill();
      ctx.fillStyle = '#1f2a37'; ctx.beginPath(); ctx.moveTo(-tw / 2, -th); ctx.lineTo(tw / 2, -th); ctx.lineTo(tw * .42, -th - u * .12); ctx.lineTo(-tw * .42, -th - u * .12); ctx.closePath(); ctx.fill();
      ctx.fillStyle = '#9fd3f0'; for (var wi = 0; wi < 3; wi++) { rr(-tw * .32 + wi * tw * .22, -th * .82, tw * .16, th * .22, u * .02); ctx.fill(); }
      ctx.fillStyle = CORAL; ctx.fillRect(-tw / 2, -th * .38, tw, u * .06);
      ctx.fillStyle = '#111'; for (var wh = 0; wh < 3; wh++) { ctx.beginPath(); ctx.arc(-tw * .3 + wh * tw * .3, -u * .1, u * .09, 0, 7); ctx.fill(); }
      ctx.fillStyle = '#ffe082'; ctx.beginPath(); ctx.arc(tw * .32, -th * .3, u * .05, 0, 7); ctx.fill();
      ctx.restore();
    }
  }
  function drawGate(o, s, u, y) {
    var n = o.opts.length; var bw = u * .9, bh = u * 1.45;
    for (var i = 0; i < n; i++) {
      var lane = i - Math.floor(n / 2);
      if (o.done && o.broke === lane) continue;
      var x = W / 2 + lane * laneW * s; var col = LC[i % LC.length] || VIOLET;
      ctx.fillStyle = col; rr(x - bw / 2, y - bh, bw, bh, u * .1); ctx.fill();
      ctx.strokeStyle = 'rgba(31,42,55,.4)'; ctx.lineWidth = Math.max(1, u * .03); ctx.stroke();
      ctx.fillStyle = '#fff'; ctx.font = '600 ' + (u * .7) + 'px ' + DISPLAY; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
      ctx.fillText(String.fromCharCode(65 + i), x, y - bh / 2);
    }
    var bwid = laneW * s * (n * 1.05);
    ctx.fillStyle = INK; rr(W / 2 - bwid / 2, y - bh - u * .34, bwid, u * .3, u * .06); ctx.fill();
    ctx.fillStyle = '#fff'; ctx.font = '600 ' + (u * .19) + 'px ' + DISPLAY; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
    ctx.fillText('QUESTION ' + (o.idx + 1), W / 2, y - bh - u * .19);
  }
  function drawCoins() {
    G.coinsObj.forEach(function (co) {
      var rel = co.wz - G.dist; if (rel > 110 || rel < -2) return;
      var s = F / (rel + F); if (s <= .03) return;
      var u = laneW * s; var x = W / 2 + co.lane * laneW * s;
      var y = horizon + (bottom - horizon) * s - u * 0.65 + Math.sin(G.t * 4 + co.spin) * u * 0.08;
      var spin = Math.sin(G.t * 6 + co.spin);
      ctx.save(); ctx.translate(x, y); ctx.scale(0.6 + 0.4 * Math.abs(spin), 1);
      ctx.fillStyle = '#ffd54f'; ctx.beginPath(); ctx.arc(0, 0, u * 0.28, 0, 7); ctx.fill();
      ctx.strokeStyle = '#ff8f00'; ctx.lineWidth = Math.max(1, u * 0.04); ctx.stroke();
      ctx.fillStyle = '#ffb300'; ctx.font = '600 ' + (u * 0.32) + 'px ' + DISPLAY;
      ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText('$', 0, u * 0.02);
      ctx.restore();
    });
  }
  function drawPlayer() {
    var u = laneW, x = W / 2 + G.px * laneW, base = bottom - G.jy * laneW;
    ctx.fillStyle = 'rgba(0,0,0,.25)'; ctx.beginPath(); ctx.ellipse(x, bottom + 4, u * .35 * (1 - Math.min(.6, G.jy * .4)), u * .08, 0, 0, 7); ctx.fill();
    ctx.save(); ctx.translate(x, base); ctx.rotate(G.tilt);
    if (G.state === 'dead') { var a = Math.min(1.5, G.deadT * 4); ctx.rotate(-a * 0.9); } else if (G.slide > 0) { ctx.scale(1.2, 0.55); ctx.translate(0, u * 0.4); }
    var sw = Math.sin(G.phase) * (G.jy > 0 ? .2 : .7); ctx.lineCap = 'round';
    [-1, 1].forEach(function (sd) {
      var fx = sd * u * .12 + sd * sw * u * .16;
      var fy = -Math.max(0, sd * Math.sin(G.phase + (sd > 0 ? 0 : Math.PI)) * u * .15) * (G.jy > 0 ? 0 : 1);
      ctx.strokeStyle = '#1a2238'; ctx.lineWidth = u * .14;
      ctx.beginPath(); ctx.moveTo(sd * u * .1, -u * .35); ctx.lineTo(fx, fy - u * .02); ctx.stroke();
      ctx.fillStyle = '#e0e0e0'; ctx.beginPath(); ctx.ellipse(fx, fy + u * 0.02, u * .1, u * .06, 0, 0, 7); ctx.fill();
      ctx.fillStyle = CORAL; ctx.beginPath(); ctx.ellipse(fx + sd * u * 0.02, fy + u * 0.02, u * .05, u * .04, 0, 0, 7); ctx.fill();
    });
    [-1, 1].forEach(function (sd) {
      ctx.strokeStyle = '#d49c31'; ctx.lineWidth = u * .12;
      ctx.beginPath(); ctx.moveTo(sd * u * .22, -u * .65); ctx.lineTo(sd * u * .26 - sd * sw * u * .1, -u * .45 - sw * sd * u * .08); ctx.stroke();
    });
    var bg = ctx.createLinearGradient(-u * .2, 0, u * .2, 0); bg.addColorStop(0, '#1e3a8a'); bg.addColorStop(1, '#3b82f6');
    ctx.fillStyle = bg; rr(-u * .22, -u * .7, u * .44, u * .45, u * .1); ctx.fill();
    var jg = ctx.createLinearGradient(-u * .2, 0, u * .2, 0); jg.addColorStop(0, '#f59e0b'); jg.addColorStop(1, '#fbbf24');
    ctx.fillStyle = jg; rr(-u * .22, -u * .72, u * .44, u * .42, u * .08); ctx.fill();
    ctx.fillStyle = '#ef4444'; rr(-u * .1, -u * .72, u * .2, u * .2, u * .04); ctx.fill();
    var hg = ctx.createRadialGradient(-u * .05, -u * .95, u * .02, 0, -u * .9, u * .2); hg.addColorStop(0, '#fcd34d'); hg.addColorStop(1, '#d97706');
    ctx.fillStyle = hg; ctx.beginPath(); ctx.arc(0, -u * .9, u * .18, 0, 7); ctx.fill();
    var bng = ctx.createLinearGradient(0, -u * 1.1, 0, -u * .9); bng.addColorStop(0, '#ef4444'); bng.addColorStop(1, '#b91c1c');
    ctx.fillStyle = bng; ctx.beginPath(); ctx.arc(0, -u * .94, u * .19, Math.PI, 0); ctx.fill(); ctx.fillRect(-u * .19, -u * .94, u * .38, u * .06);
    ctx.restore();
  }
  function drawWorld() {
    var list = G.objs.filter(function (o) { var r = o.wz - G.dist; return r > -2.5 && r < 115; }).sort(function (a, b) { return b.wz - a.wz; });
    var pd = false;
    for (var i = 0; i < list.length; i++) { var rel = list[i].wz - G.dist; if (!pd && rel <= 0) { drawCoins(); drawPlayer(); pd = true; } drawObj(list[i], rel); }
    if (!pd) { drawCoins(); drawPlayer(); } else drawCoins();
  }
  function drawParts() { G.parts.forEach(function (p) { ctx.globalAlpha = Math.max(0, 1 - p.life / p.max); ctx.fillStyle = p.c; ctx.fillRect(p.x, p.y, p.s, p.s); }); ctx.globalAlpha = 1; }
  function draw2D() {
    ctx.clearRect(0, 0, W, H); ctx.save();
    if (G.shake > 0) ctx.translate((Math.random() - .5) * 10 * G.shake, (Math.random() - .5) * 10 * G.shake);
    drawBackdrop(); drawGround(); drawWorld(); drawParts(); ctx.restore();
    ctx.textAlign = 'start'; ctx.textBaseline = 'alphabetic';
  }

  /* ---------- 3D renderer ---------- */
  var R3D = { ready: false };
  try {
    var renderer = new THREE.WebGLRenderer({ antialias: true });
    renderer.setPixelRatio(Math.min(2, window.devicePixelRatio || 1));
    renderer.shadowMap.enabled = true;
    renderer.shadowMap.type = THREE.PCFSoftShadowMap;
    var glCanvas = renderer.domElement;
    glCanvas.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;z-index:0';
    var topCanvas = document.getElementById('cv');
    topCanvas.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;z-index:1;pointer-events:auto;background:transparent';
    stage.insertBefore(glCanvas, topCanvas);

    var scene = new THREE.Scene();
    var HAZE = '#cfe6ee';
    var skyCv = document.createElement('canvas'); skyCv.width = 4; skyCv.height = 512;
    var skyCx = skyCv.getContext('2d'), skyG = skyCx.createLinearGradient(0, 0, 0, 512);
    skyG.addColorStop(0, '#4fa8e0'); skyG.addColorStop(0.22, '#8fcfea'); skyG.addColorStop(0.34, HAZE); skyG.addColorStop(1, HAZE);
    skyCx.fillStyle = skyG; skyCx.fillRect(0, 0, 4, 512);
    var skyTex = new THREE.CanvasTexture(skyCv); skyTex.colorSpace = THREE.SRGBColorSpace;
    scene.background = skyTex;
    scene.fog = new THREE.Fog(new THREE.Color(HAZE), 40, 125);
    var camera = new THREE.PerspectiveCamera(60, 1, 0.5, 300);

    scene.add(new THREE.HemisphereLight(0xffffff, 0x667755, 1.4));
    var sun = new THREE.DirectionalLight(0xfff0d0, 2.2);
    sun.position.set(8, 22, -6); sun.target.position.set(0, 0, -18); scene.add(sun.target); sun.castShadow = true;
    sun.shadow.bias = -0.0004; sun.shadow.normalBias = 0.03;
    sun.shadow.mapSize.set(2048, 2048);
    var sc = sun.shadow.camera; sc.left = sc.bottom = -30; sc.right = sc.top = 30; sc.far = 80;
    scene.add(sun);

    var M = {};
    function mat(c, r) { return new THREE.MeshStandardMaterial({ color: c, roughness: r !== undefined ? r : 0.7 }); }
    function m(c) { return M[c] || (M[c] = mat(c)); }
    var unit = new THREE.BoxGeometry(1, 1, 1);
    function box(parent, w, h, d, c, x, y, z) {
      var b = new THREE.Mesh(unit, m(c));
      b.scale.set(w, h, d); b.position.set(x, y, z);
      b.castShadow = b.receiveShadow = true; parent.add(b); return b;
    }

    /* --- PROCEDURAL TEXTURES --- */
    var ANISO = renderer.capabilities.getMaxAnisotropy();
    function canvasTex(w, h, paint) {
      var c = document.createElement('canvas'); c.width = w; c.height = h;
      paint(c.getContext('2d'), w, h);
      var t = new THREE.CanvasTexture(c);
      t.colorSpace = THREE.SRGBColorSpace; t.anisotropy = ANISO;
      t.wrapS = t.wrapT = THREE.RepeatWrapping;
      return t;
    }
    function speckle(x, w, h, n, colors, min, max) {
      for (var i = 0; i < n; i++) {
        x.fillStyle = colors[rnd(colors.length)];
        var s = min + Math.random() * (max - min);
        x.fillRect(Math.random() * w, Math.random() * h, s, s);
      }
    }

    /* --- GROUND --- */
    var TRACK_FRONT = 24, TRACK_BACK = -220;
    var GROUND_LEN = TRACK_FRONT - TRACK_BACK, GROUND_MID = (TRACK_FRONT + TRACK_BACK) / 2;
    var groundTex = [];
    function strip(width, x, y, tex, tileW, tileL) {
      tex.repeat.set(width / tileW, GROUND_LEN / tileL);
      var p = new THREE.Mesh(new THREE.PlaneGeometry(width, GROUND_LEN), new THREE.MeshStandardMaterial({ map: tex, roughness: 0.95 }));
      p.rotation.x = -Math.PI / 2; p.position.set(x, y, GROUND_MID); p.receiveShadow = true; scene.add(p);
      groundTex.push({ t: tex, len: tileL });
    }
    function grassTex() {
      return canvasTex(256, 256, function (x, w, h) {
        x.fillStyle = '#79aa5c'; x.fillRect(0, 0, w, h);
        speckle(x, w, h, 1400, ['#6d9c50', '#86b767', '#719f56', '#8fbd6e'], 2, 5);
      });
    }
    function gravelTex() {
      return canvasTex(256, 256, function (x, w, h) {
        x.fillStyle = '#8b8279'; x.fillRect(0, 0, w, h);
        speckle(x, w, h, 1800, ['#726a62', '#a29a90', '#7f776e', '#b3aba0', '#665f58'], 2, 6);
      });
    }
    function pavingTex() {
      return canvasTex(256, 256, function (x, w, h) {
        x.fillStyle = '#bdb6aa'; x.fillRect(0, 0, w, h);
        speckle(x, w, h, 700, ['#b2ab9f', '#c8c1b5'], 2, 4);
        x.fillStyle = '#948d82';
        for (var i = 0; i < 4; i++) {
          x.fillRect(0, i * 64, w, 3);
          for (var k = 0; k < 4; k++) x.fillRect(k * 64 + (i % 2) * 32, i * 64, 3, 64);
        }
      });
    }
    strip(120, 0, -0.30, grassTex(), 6, 6);
    strip(11.4, 0, -0.14, gravelTex(), 3, 3);
    [-1, 1].forEach(function (side) {
      strip(3.6, side * 7.7, -0.08, pavingTex(), 3.6, 3.6);
      box(scene, 0.22, 0.22, GROUND_LEN, 0xd8d2c6, side * 5.82, -0.1, GROUND_MID);
    });

    /* --- RAILWAY --- */
    var woodTex = canvasTex(256, 64, function (x, w, h) {
      x.fillStyle = '#6a4729'; x.fillRect(0, 0, w, h);
      for (var i = 0; i < 60; i++) {
        x.fillStyle = i % 2 ? 'rgba(45,26,12,.35)' : 'rgba(160,115,70,.28)';
        x.fillRect(Math.random() * w - 40, Math.random() * h, 40 + Math.random() * 120, 1 + Math.random() * 2);
      }
    });
    var sleeperMat = new THREE.MeshStandardMaterial({ map: woodTex, roughness: 0.9 });
    var plateMat = new THREE.MeshStandardMaterial({ color: 0x4b4743, roughness: 0.6, metalness: 0.3 });
    var LANES_X = [-4, -2, 0, 2, 4], SLEEPER_SPACING = 1.1;
    var sleeperCount = Math.ceil(GROUND_LEN / SLEEPER_SPACING);
    var sleepers = new THREE.InstancedMesh(new THREE.BoxGeometry(1.72, 0.12, 0.42), sleeperMat, sleeperCount * LANES_X.length);
    var plates = new THREE.InstancedMesh(new THREE.BoxGeometry(0.3, 0.04, 0.3), plateMat, sleeperCount * LANES_X.length * 2);
    var dummy = new THREE.Object3D(), si = 0, pi = 0;
    for (var row = 0; row < sleeperCount; row++) {
      var rz = TRACK_FRONT - row * SLEEPER_SPACING;
      LANES_X.forEach(function (lx) {
        dummy.position.set(lx, -0.08, rz); dummy.updateMatrix(); sleepers.setMatrixAt(si++, dummy.matrix);
        [-0.55, 0.55].forEach(function (o) {
          dummy.position.set(lx + o, 0, rz); dummy.updateMatrix(); plates.setMatrixAt(pi++, dummy.matrix);
        });
      });
    }
    sleepers.receiveShadow = true;
    sleepers.frustumCulled = plates.frustumCulled = false;
    var ties = new THREE.Group(); ties.add(sleepers); ties.add(plates); scene.add(ties);

    var railSide = new THREE.MeshStandardMaterial({ color: 0x6f625a, roughness: 0.6, metalness: 0.35 });
    var railTop = new THREE.MeshStandardMaterial({ color: 0xdce3ea, roughness: 0.3, metalness: 0.45 });
    function railPart(w, h, material, x, y) {
      var r = new THREE.Mesh(unit, material);
      r.scale.set(w, h, GROUND_LEN); r.position.set(x, y, GROUND_MID);
      r.receiveShadow = true; r.frustumCulled = false; scene.add(r);
    }
    LANES_X.forEach(function (lx) {
      [-0.55, 0.55].forEach(function (o) {
        railPart(0.18, 0.04, railSide, lx + o, 0.01);
        railPart(0.07, 0.09, railSide, lx + o, 0.07);
        railPart(0.12, 0.05, railTop, lx + o, 0.135);
      });
    });

    /* --- BUILDINGS --- */
    var BAY = 1.2, FLOOR = 1.5;
    function facadeTex(st) {
      return canvasTex(512, 640, function (x, w, h) {
        x.fillStyle = st.wall; x.fillRect(0, 0, w, h);
        if (st.kind === 'brick') {
          for (var by = 0; by < h; by += 16) {
            for (var bx = -((by / 16) % 2) * 20; bx < w; bx += 40) {
              var v = Math.random();
              x.fillStyle = v < 0.3 ? 'rgba(0,0,0,.10)' : v < 0.55 ? 'rgba(255,255,255,.10)' : 'rgba(0,0,0,0)';
              x.fillRect(bx, by, 38, 14);
              x.fillStyle = 'rgba(245,232,215,.45)'; x.fillRect(bx + 38, by, 2, 16);
            }
            x.fillStyle = 'rgba(245,232,215,.45)'; x.fillRect(0, by + 14, w, 2);
          }
        } else {
          speckle(x, w, h, 2600, ['rgba(0,0,0,.05)', 'rgba(255,255,255,.09)'], 2, 5);
        }
        for (var r = 0; r < 4; r++) {
          var top = r * 160;
          if (st.kind === 'glass') {
            for (var c = 0; c < 4; c++) {
              var gx = c * 128;
              var g = x.createLinearGradient(gx, top, gx + 128, top + 140);
              g.addColorStop(0, '#d4eef8'); g.addColorStop(0.45, st.glass); g.addColorStop(1, '#2d4f6b');
              x.fillStyle = g; x.fillRect(gx + 4, top + 4, 120, 132);
              x.fillStyle = 'rgba(255,255,255,.2)';
              x.beginPath(); x.moveTo(gx + 20, top + 136); x.lineTo(gx + 70, top + 4); x.lineTo(gx + 96, top + 4); x.lineTo(gx + 46, top + 136); x.fill();
              x.fillStyle = st.trim; x.fillRect(gx + 62, top + 4, 4, 132);
            }
            x.fillStyle = st.trim; x.fillRect(0, top + 140, w, 20);
            continue;
          }
          x.fillStyle = st.trim; x.fillRect(0, top + 150, w, 10);
          x.fillStyle = 'rgba(0,0,0,.18)'; x.fillRect(0, top, w, 5);
          for (var k = 0; k < 4; k++) {
            var wx = k * 128 + 28, wy = top + 30;
            x.fillStyle = 'rgba(0,0,0,.22)'; x.fillRect(wx - 4, wy - 4, 84, 108);
            x.fillStyle = st.trim; x.fillRect(wx - 8, wy - 10, 88, 108);
            var lit = Math.random() < 0.14;
            var gr = x.createLinearGradient(wx, wy, wx + 72, wy + 90);
            gr.addColorStop(0, lit ? '#fff0b8' : '#bfe3f2'); gr.addColorStop(0.5, lit ? '#f5c86a' : '#5b8cab'); gr.addColorStop(1, lit ? '#d99a45' : '#2b4a63');
            x.fillStyle = gr; x.fillRect(wx, wy, 72, 90);
            if (Math.random() < 0.35) { x.fillStyle = 'rgba(250,240,225,.8)'; x.fillRect(wx, wy, 72, 14 + rnd(30)); }
            x.fillStyle = st.trim; x.fillRect(wx + 34, wy, 5, 90); x.fillRect(wx, wy + 38, 72, 4);
            x.fillStyle = st.trim; x.fillRect(wx - 12, wy + 96, 96, 9);
            x.fillStyle = 'rgba(0,0,0,.25)'; x.fillRect(wx - 12, wy + 105, 96, 5);
            if (st.kind === 'balcony' && r % 2 === 1) {
              x.fillStyle = '#3d4652'; x.fillRect(wx - 12, wy + 58, 96, 5);
              for (var q = 0; q <= 96; q += 12) x.fillRect(wx - 12 + q, wy + 58, 3, 40);
            }
          }
        }
      });
    }
    var STYLES = [
      { kind: 'brick', wall: '#b9654a', trim: '#f1e3cf' },
      { kind: 'brick', wall: '#9c7258', trim: '#e9dcc6' },
      { kind: 'plaster', wall: '#e8bd6a', trim: '#fff4dd' },
      { kind: 'balcony', wall: '#e59a84', trim: '#fff1e8' },
      { kind: 'plaster', wall: '#8fbfb4', trim: '#eef8f3' },
      { kind: 'balcony', wall: '#b7a5cf', trim: '#f4eefb' },
      { kind: 'glass', wall: '#5c84a3', glass: '#6fa9cc', trim: '#e2ebf1' },
      { kind: 'glass', wall: '#4c7c78', glass: '#62aaa2', trim: '#d9ebe7' }
    ].map(function (st) {
      var glass = st.kind === 'glass';
      return {
        wall: new THREE.MeshStandardMaterial({ map: facadeTex(st), roughness: glass ? 0.3 : 0.85, metalness: glass ? 0.25 : 0 }),
        trim: st.trim
      };
    });
    var roofTex = canvasTex(128, 128, function (x, w, h) {
      x.fillStyle = '#6b625a'; x.fillRect(0, 0, w, h);
      speckle(x, w, h, 400, ['#5c544d', '#7a7168'], 2, 4);
    });
    var roofMat = new THREE.MeshStandardMaterial({ map: roofTex, roughness: 0.95 });
    var shops = [['#c8483a', 'CAFE'], ['#2f6f9f', 'BOOKS'], ['#3f8a5c', 'MARKET'], ['#7b5fc8', 'ARCADE'], ['#d98a2b', 'BAKERY']].map(function (sh) {
      return new THREE.MeshStandardMaterial({ roughness: 0.7, map: canvasTex(512, 256, function (x, w, h) {
        x.fillStyle = '#4a4440'; x.fillRect(0, 0, w, h);
        x.fillStyle = sh[0]; x.fillRect(0, 0, w, 62);
        x.fillStyle = '#fff'; x.font = '600 40px Fredoka, sans-serif'; x.textAlign = 'center'; x.textBaseline = 'middle'; x.fillText(sh[1], w / 2, 33);
        for (var i = 0; i < 16; i++) { x.fillStyle = i % 2 ? '#fff6e8' : sh[0]; x.fillRect(i * 32, 62, 32, 34); }
        [[20, 190], [302, 190]].forEach(function (p) {
          var g = x.createLinearGradient(p[0], 110, p[0] + p[1], 240);
          g.addColorStop(0, '#fff0c2'); g.addColorStop(0.5, '#9cc9da'); g.addColorStop(1, '#41667d');
          x.fillStyle = g; x.fillRect(p[0], 112, p[1], 120);
          x.fillStyle = '#efe6d6'; x.fillRect(p[0] + p[1] / 2 - 3, 112, 6, 120);
        });
        x.fillStyle = '#2d2825'; x.fillRect(224, 112, 64, 144);
        x.fillStyle = '#9cc9da'; x.fillRect(232, 122, 48, 80);
      }) });
    });
    function facadeBox(w, h, d) {
      var geo = new THREE.BoxGeometry(w, h, d), uv = geo.attributes.uv;
      for (var i = 0; i < uv.count; i++) {
        var face = Math.floor(i / 4);
        if (face === 2 || face === 3) continue;
        var across = face < 2 ? d : w;
        uv.setXY(i, uv.getX(i) * across / (BAY * 4), uv.getY(i) * h / (FLOOR * 4));
      }
      return geo;
    }
    var SHOP_H = 1.9;
    function makeBuilding(side, d) {
      var g = new THREE.Group(), st = STYLES[rnd(STYLES.length)];
      var w = BAY * (3 + rnd(3)), floors = 3 + rnd(7), h = floors * FLOOR;
      var main = new THREE.Mesh(facadeBox(w, h, d), [st.wall, st.wall, roofMat, roofMat, st.wall, st.wall]);
      main.position.y = SHOP_H + h / 2; main.castShadow = main.receiveShadow = true; g.add(main);
      var base = new THREE.Mesh(unit, shops[rnd(shops.length)]);
      base.scale.set(w + 0.1, SHOP_H, d + 0.1); base.position.y = SHOP_H / 2 - 0.1; base.receiveShadow = true; g.add(base);
      var top = SHOP_H + h;
      box(g, w + 0.35, 0.18, d + 0.35, st.trim, 0, SHOP_H, 0);
      box(g, w + 0.4, 0.28, d + 0.4, st.trim, 0, top + 0.1, 0);
      box(g, w - 0.3, 0.08, d - 0.3, 0x5c544d, 0, top + 0.27, 0);
      box(g, 0.9, 0.55, 0.9, 0xb8bec4, (Math.random() - 0.5) * (w - 1.4), top + 0.55, (Math.random() - 0.5) * (d - 1.4));
      if (Math.random() < 0.4) {
        var tank = new THREE.Mesh(new THREE.CylinderGeometry(0.6, 0.6, 1, 16), m(0x8a6a4f));
        tank.position.set(0, top + 1.1, 0); tank.castShadow = true; g.add(tank);
        var lid = new THREE.Mesh(new THREE.ConeGeometry(0.72, 0.4, 16), m(0x4a4038));
        lid.position.set(0, top + 1.8, 0); g.add(lid);
      }
      g.position.x = side * (9.5 + w / 2 + Math.random() * 0.8);
      scene.add(g); return g;
    }
    var scroll = [], SCENE_FRONT = 28;
    [-1, 1].forEach(function (side) {
      var at = 0, row = [];
      while (at < 220) {
        var d = BAY * (4 + rnd(3));
        row.push({ o: makeBuilding(side, d), at: at + d / 2 });
        at += d + 0.7;
      }
      row.forEach(function (r) { r.len = at; scroll.push(r); });
    });

    /* --- STREET TREES & LAMPS --- */
    var leafGeo = new THREE.IcosahedronGeometry(0.8, 1), trunkGeo = new THREE.CylinderGeometry(0.12, 0.16, 1.3, 8);
    var lampMat = new THREE.MeshStandardMaterial({ color: 0xfff1b5, emissive: 0xffdd77, emissiveIntensity: 0.7 });
    [-1, 1].forEach(function (side) {
      for (var i = 0; i < 20; i++) {
        var g = new THREE.Group(); g.position.x = side * 8.4;
        if (i % 2) {
          var trunk = new THREE.Mesh(trunkGeo, m(0x6a4729)); trunk.position.y = 0.55; trunk.castShadow = true; g.add(trunk);
          var crown = new THREE.Mesh(leafGeo, m(i % 4 === 1 ? 0x4f8a4a : 0x66a052)); crown.position.y = 1.75; crown.castShadow = true; g.add(crown);
        } else {
          g.position.x = side * 6.5;
          box(g, 0.12, 3.2, 0.12, 0x38424f, 0, 1.5, 0);
          box(g, 0.6, 0.08, 0.1, 0x38424f, -side * 0.26, 3.1, 0);
          var bulb = new THREE.Mesh(unit, lampMat); bulb.scale.set(0.28, 0.14, 0.24); bulb.position.set(-side * 0.5, 3.0, 0); g.add(bulb);
        }
        scene.add(g); scroll.push({ o: g, at: i * 11, len: 220 });
      }
    });

    /* --- RUNNER --- */
    var player = new THREE.Group(), body = new THREE.Group();
    player.add(body); scene.add(player);
    var TEAL = 0x14a89a, NAVY = 0x25324d, SKIN = 0xc98d66, WHITE = 0xf4f6f8, LIME = 0xb6e34a, PLUM = 0x6d3fa0;
    var gloss = {};
    function shape(parent, geo, c, x, y, z) {
      var s = new THREE.Mesh(geo, gloss[c] || (gloss[c] = new THREE.MeshPhysicalMaterial({ color: c, roughness: 0.45, clearcoat: 0.5 })));
      s.position.set(x, y, z); s.castShadow = true; parent.add(s); return s;
    }
    function cap(r, len) { return new THREE.CapsuleGeometry(r, len, 8, 24); }
    function ball(r) { return new THREE.SphereGeometry(r, 40, 28); }
    function limb(x, y, r, c, low, end) {
      var top = new THREE.Group(), mid = new THREE.Group();
      top.position.set(x, y, 0); mid.position.y = -0.38;
      shape(top, cap(r, 0.28), c, 0, -0.19, 0);
      shape(mid, cap(r * 0.88, 0.26), low, 0, -0.17, 0);
      end(mid); top.add(mid); body.add(top); top.userData.mid = mid; return top;
    }
    function shoe(g) {
      shape(g, cap(0.11, 0.18), WHITE, 0, -0.37, -0.07).rotation.x = Math.PI / 2;
      shape(g, new THREE.BoxGeometry(0.2, 0.05, 0.4), LIME, 0, -0.47, -0.07);
    }
    function hand(g) { shape(g, ball(0.11), SKIN, 0, -0.39, 0); }
    var legs = [limb(-0.17, 0.97, 0.13, NAVY, NAVY, shoe), limb(0.17, 0.97, 0.13, NAVY, NAVY, shoe)];
    var arms = [limb(-0.43, 1.52, 0.11, TEAL, SKIN, hand), limb(0.43, 1.52, 0.11, TEAL, SKIN, hand)];
    shape(body, cap(0.25, 0.1), NAVY, 0, 0.99, 0).scale.set(1.15, 0.8, 0.9);
    shape(body, cap(0.31, 0.28), TEAL, 0, 1.33, 0).scale.z = 0.8;
    shape(body, cap(0.19, 0.2), PLUM, 0, 1.31, 0.28).scale.set(1.2, 1, 0.75);
    shape(body, cap(0.05, 0.18), LIME, 0, 1.24, 0.43).rotation.z = Math.PI / 2;
    shape(body, new THREE.TorusGeometry(0.17, 0.065, 16, 32), TEAL, 0, 1.66, 0.02).rotation.x = Math.PI / 2;
    shape(body, ball(0.29), SKIN, 0, 1.94, 0);
    shape(body, new THREE.SphereGeometry(0.32, 40, 24, 0, Math.PI * 2, 0, Math.PI * 0.55), WHITE, 0, 1.98, 0.01).rotation.x = 0.2;
    shape(body, new THREE.TorusGeometry(0.322, 0.025, 12, 40, Math.PI), LIME, 0, 1.98, 0.01).rotation.y = Math.PI / 2;
    [-1, 1].forEach(function (d) {
      shape(body, ball(0.11), PLUM, d * 0.3, 1.9, 0).scale.x = 0.6;
      shape(body, ball(0.035), NAVY, d * 0.1, 1.94, -0.275);
    });

    /* --- GATES & TRAINS --- */
    function letter(ch, color) {
      var c = document.createElement('canvas'); c.width = c.height = 128;
      var x = c.getContext('2d'); x.fillStyle = '#' + color.toString(16).padStart(6, '0');
      x.fillRect(0, 0, 128, 128); x.fillStyle = '#fff'; x.font = 'bold 90px Fredoka, sans-serif';
      x.textAlign = 'center'; x.textBaseline = 'middle'; x.fillText(ch, 64, 70);
      var t = new THREE.CanvasTexture(c); t.colorSpace = THREE.SRGBColorSpace;
      return new THREE.MeshBasicMaterial({ map: t });
    }
    var signCache = {};
    function signMat(ch, color) { var key = ch + '_' + color; if (!signCache[key]) signCache[key] = letter(ch, color); return signCache[key]; }
    var plane = new THREE.PlaneGeometry(1.7, 1.7);
    var LC3D = [0xef5d4a, 0x2f7fc1, 0x7b5fc8, 0xffc857, 0x14a89a];

    var trainBodyMat = new THREE.MeshStandardMaterial({ color: 0x2c3e50, roughness: 0.4, metalness: 0.6 });
    var trainStripeMat = new THREE.MeshStandardMaterial({ color: 0xef5d4a, roughness: 0.5 });
    var trainRoofMat = new THREE.MeshStandardMaterial({ color: 0x1a2430, roughness: 0.8 });
    var trainWindowMat = new THREE.MeshStandardMaterial({ color: 0x9ad1e8, emissive: 0x1a3a4a, emissiveIntensity: 0.6, roughness: 0.2 });
    var trainWheelMat = new THREE.MeshStandardMaterial({ color: 0x151515, roughness: 0.9 });
    var trainLightMat = new THREE.MeshStandardMaterial({ color: 0xffee88, emissive: 0xffee88, emissiveIntensity: 1.2 });

    function makeTrainCar(parent, zOffset, isFront) {
      var g = new THREE.Group(); g.position.z = zOffset;
      var bodyMesh = new THREE.Mesh(unit, trainBodyMat);
      bodyMesh.scale.set(1.8, 2.2, 3.2); bodyMesh.position.y = 1.3;
      bodyMesh.castShadow = true; bodyMesh.receiveShadow = true; g.add(bodyMesh);
      var roof = new THREE.Mesh(unit, trainRoofMat);
      roof.scale.set(1.9, 0.35, 3.3); roof.position.y = 2.55; roof.castShadow = true; g.add(roof);
      var stripe = new THREE.Mesh(unit, trainStripeMat);
      stripe.scale.set(1.82, 0.18, 3.22); stripe.position.y = 1.2; g.add(stripe);
      [-1, 1].forEach(function (s) {
        for (var wi = 0; wi < 3; wi++) {
          var win = new THREE.Mesh(unit, trainWindowMat);
          win.scale.set(0.04, 0.7, 0.7); win.position.set(s * 0.91, 1.75, -1 + wi * 1.0); g.add(win);
        }
      });
      if (isFront) {
        var ws = new THREE.Mesh(unit, trainWindowMat);
        ws.scale.set(1.4, 0.7, 0.05); ws.position.set(0, 1.75, 1.61); g.add(ws);
      }
      var light = new THREE.Mesh(new THREE.SphereGeometry(0.12, 12, 12), trainLightMat);
      light.position.set(0, 0.9, 1.62); g.add(light);
      var wheelGeo = new THREE.CylinderGeometry(0.22, 0.22, 0.15, 12);
      [-0.5, 0.5].forEach(function (sx) {
        [-1.1, 0.2, 1.1].forEach(function (wz) {
          var wh = new THREE.Mesh(wheelGeo, trainWheelMat);
          wh.rotation.z = Math.PI / 2; wh.position.set(sx, 0.25, wz); g.add(wh);
        });
      });
      var frame = new THREE.Mesh(unit, trainRoofMat);
      frame.scale.set(1.7, 0.25, 3.1); frame.position.y = 0.45; g.add(frame);
      parent.add(g); return g;
    }

    function build(o) {
      var g = new THREE.Group();
      if (o.type === 'gate') {
        var n = o.opts.length; g.userData.panels = [];
        for (var i = 0; i < n; i++) {
          var lane = i - Math.floor(n / 2); var p = new THREE.Group();
          box(p, 1.8, 2.9, 0.2, LC3D[i % LC3D.length], lane * 2, 1.45, 0);
          var s = new THREE.Mesh(plane, signMat(String.fromCharCode(65 + i), LC3D[i % LC3D.length]));
          s.position.set(lane * 2, 1.55, 0.12); p.add(s); g.add(p); g.userData.panels.push(p);
        }
        box(g, n * 2 + 0.8, 0.5, 0.4, 0x1f2a37, 0, 3.2, 0);
      } else if (o.type === 'barrier') {
        box(g, 1.7, 0.45, 0.25, 0xef5d4a, 0, 0.75, 0);
        box(g, 0.15, 0.9, 0.2, 0x3a4352, -0.7, 0.45, 0); box(g, 0.15, 0.9, 0.2, 0x3a4352, 0.7, 0.45, 0);
        box(g, 1.6, 0.12, 0.26, 0xffffff, 0, 0.75, 0);
      } else if (o.type === 'overhead') {
        box(g, 2, 0.9, 0.3, 0xffc857, 0, 1.9, 0);
        box(g, 1.9, 0.15, 0.31, 0x111111, 0, 1.9, 0);
        if (o.lane) box(g, 0.15, 2.4, 0.15, 0x3a4352, o.lane * 0.95, 1.2, 0);
      } else if (o.type === 'train') {
        makeTrainCar(g, 3.5, true);
        makeTrainCar(g, 0, false);
        makeTrainCar(g, -3.5, false);
        g.position.x = o.lane * 2;
        g.userData.trainOffset = o.offset || 0;
      }
      if (o.type !== 'gate' && o.type !== 'train') g.position.x = o.lane * 2;
      scene.add(g); return g;
    }

    /* --- SHINY 3D COINS --- */
    var coinCanvas = document.createElement('canvas'); coinCanvas.width = coinCanvas.height = 256;
    var cx = coinCanvas.getContext('2d');
    cx.fillStyle = '#f57c00'; cx.beginPath(); cx.arc(128, 128, 128, 0, 7); cx.fill();
    var cg = cx.createRadialGradient(128, 128, 20, 128, 128, 110);
    cg.addColorStop(0, '#ffe082'); cg.addColorStop(0.6, '#ffca28'); cg.addColorStop(1, '#ff8f00');
    cx.fillStyle = cg; cx.beginPath(); cx.arc(128, 128, 110, 0, 7); cx.fill();
    cx.fillStyle = '#ffca28'; cx.strokeStyle = '#e65100'; cx.lineWidth = 10; cx.lineJoin = 'round';
    cx.beginPath();
    for (var i = 0; i < 10; i++) {
      var r = i % 2 === 0 ? 60 : 25;
      var a = (i * Math.PI) / 5 - Math.PI / 2;
      cx.lineTo(128 + Math.cos(a) * r, 128 + Math.sin(a) * r);
    }
    cx.closePath(); cx.stroke(); cx.fill();
    var coinTex = new THREE.CanvasTexture(coinCanvas);
    coinTex.colorSpace = THREE.SRGBColorSpace;

    var coinGeo = new THREE.CylinderGeometry(0.45, 0.45, 0.1, 32);
    coinGeo.rotateX(Math.PI / 2);
    var coinMat = new THREE.MeshStandardMaterial({
      map: coinTex, metalness: 0.8, roughness: 0.15, emissive: 0xffaa00, emissiveIntensity: 0.6
    });
    var coinEdgeMat = new THREE.MeshStandardMaterial({ color: 0xff8f00, metalness: 0.9, roughness: 0.2 });
    var coinMeshCache = new Map();

    /* --- ANIMATION --- */
    var pose = {}, before = 0, wasAir = false, squash = 0;
    function ease(key, target, rate, dt) {
      if (pose[key] === undefined) pose[key] = target;
      pose[key] += (target - pose[key]) * Math.min(1, dt * rate);
      return pose[key];
    }
    function animate(G) {
      var now = performance.now(), dt = Math.min(0.05, (now - before) / 1000 || 0.016);
      before = now;
      var dead = G.state === 'dead', air = !dead && G.jy > 0, sliding = !dead && !air && G.slide > 0;
      if (wasAir && !air && !dead) squash = 1; wasAir = air; squash = Math.max(0, squash - dt * 6);
      var p = G.phase, s = Math.sin(p), c = Math.cos(p);
      var lean = -0.1 - Math.min(0.14, G.speed * 0.012), twist = s * 0.14;
      var lift = Math.abs(c) * 0.11 - squash * 0.14, rate = 22;
      var hip = [s * 0.85, -s * 0.85];
      var knee = [-0.2 - Math.max(0, c) * 1.5 - squash * 0.7, -0.2 - Math.max(0, -c) * 1.5 - squash * 0.7];
      var arm = [-s * 0.9, s * 0.9], elbow = [1.25 + Math.max(0, -s) * 0.4, 1.25 + Math.max(0, s) * 0.4];
      var out = 0.12;
      if (air) {
        var up = G.vy > 0;
        lean = up ? -0.28 : -0.08; twist = 0; lift = 0; rate = 12; out = up ? 0.35 : 0.75;
        hip = up ? [1.25, -0.25] : [0.7, 0.35]; knee = up ? [-1.7, -1.2] : [-0.8, -0.6];
        arm = up ? [2.2, -0.5] : [0.7, 0.5]; elbow = [0.7, 0.9];
      } else if (sliding) {
        lean = 1.2; twist = 0; lift = 0.05; rate = 18; out = 0.5;
        hip = [0.35, 0.05]; knee = [-0.1, -1.3]; arm = [-0.9, -0.4]; elbow = [0.5, 0.8];
      } else if (dead) {
        lean = 1.45; twist = 0; lift = 0.28; rate = 9; out = 1.2;
        hip = [0.8, 0.3]; knee = [-0.9, -0.3]; arm = [2.4, 1.9]; elbow = [0.3, 0.4];
      }
      body.rotation.x = ease('lean', lean, rate, dt);
      body.rotation.y = ease('twist', twist, rate, dt);
      body.scale.y = 1 - squash * 0.08;
      [0, 1].forEach(function (k) {
        var side = k ? 1 : -1;
        legs[k].rotation.x = ease('hip' + k, hip[k], rate, dt);
        legs[k].userData.mid.rotation.x = ease('knee' + k, knee[k], rate, dt);
        arms[k].rotation.x = ease('arm' + k, arm[k], rate, dt);
        arms[k].rotation.z = side * ease('out', out, rate, dt);
        arms[k].userData.mid.rotation.x = ease('elbow' + k, elbow[k], rate, dt);
      });
      player.position.set(G.px * 2, G.jy * 2 + ease('lift', lift, 30, dt), 0);
      player.rotation.z = -(G.tilt || 0) * 1.3;
      player.rotation.y = -(G.vx || 0) * (dead ? 0 : 0.09);
    }

    var live = new Map(), W3 = 0, H3 = 0;
    R3D.draw = function (G) {
      var w = stage.clientWidth, hh = stage.clientHeight;
      if (w !== W3 || hh !== H3) {
        W3 = w; H3 = hh;
        renderer.setSize(W3, H3, false);
        camera.aspect = W3 / H3; camera.updateProjectionMatrix();
      }

      scroll.forEach(function (s) { s.o.position.z = ((s.at + G.dist) % s.len) - s.len + SCENE_FRONT; });
      ties.position.z = G.dist % SLEEPER_SPACING;
      groundTex.forEach(function (g) { g.t.offset.y = (G.dist / g.len) % 1; });

      var seen = new Set(G.objs);
      live.forEach(function (g, o) { if (!seen.has(o)) { scene.remove(g); live.delete(o); } });
      G.objs.forEach(function (o) {
        var g = live.get(o);
        if (!g) { g = build(o); live.set(o, g); }
        g.position.z = -(o.wz - G.dist);
        g.visible = g.position.z > -115;
        if (o.type === 'gate' && o.done && o.broke !== null) {
          var idx = o.broke + Math.floor(o.opts.length / 2);
          if (g.userData.panels[idx]) g.userData.panels[idx].visible = false;
        }
        if (o.type === 'train') {
          g.position.x = o.lane * 2 + Math.sin(G.t * 2 + (o.offset || 0)) * 0.04;
        }
      });

      var coinSeen = new Set(G.coinsObj);
      coinMeshCache.forEach(function (mesh, co) {
        if (!coinSeen.has(co)) { scene.remove(mesh); coinMeshCache.delete(co); }
      });
      G.coinsObj.forEach(function (co) {
        var mesh = coinMeshCache.get(co);
        if (!mesh) {
          mesh = new THREE.Mesh(coinGeo, coinMat);
          var edge = new THREE.Mesh(new THREE.TorusGeometry(0.45, 0.06, 16, 32), coinEdgeMat);
          edge.rotation.x = Math.PI / 2;
          mesh.add(edge);
          mesh.castShadow = true;
          coinMeshCache.set(co, mesh);
          scene.add(mesh);
        }
        var rel = co.wz - G.dist;
        mesh.visible = rel > -2 && rel < 115;
        mesh.position.set(co.lane * 2, 1.0 + Math.sin(G.t * 4 + co.spin) * 0.15, -rel);
        mesh.rotation.set(0, Math.sin(G.t * 4 + co.spin) * 0.4, G.t * 6 + co.spin);
      });

      animate(G);
      var shake = G.shake > 0 ? (Math.random() - 0.5) * 0.3 * G.shake : 0;
      camera.position.set(G.px * 2 * 0.4 + shake, 4.5 + G.jy * 0.3 + shake, 9);
      camera.lookAt(G.px * 2 * 0.25, 1.2, -10);
      renderer.render(scene, camera);
    };
    R3D.ready = true;
  } catch (e) {
    console.warn('3D renderer unavailable, using 2D fallback.', e);
    R3D.ready = false;
  }

  function frame(ts) {
    if (!running) return;
    raf = requestAnimationFrame(frame);
    var dt = Math.min(.05, (ts - last) / 1000 || 0);
    last = ts; update(dt);
    if (R3D.ready) { R3D.draw(G); drawParts2D(); }
    else draw2D();
  }
  function drawParts2D() { ctx.clearRect(0, 0, W, H); drawParts(); }
})();