/* IBI barcode scanner — shared by IBI Order Processing and IBI Returns Logger (same file in both, 21 Dec 2026).
   Reads the IBI-00001 labels made by IBI Inventory Management with the phone camera, a USB / Bluetooth hand
   scanner, or typing. It only READS the public item list of the Inventory app; it never changes stock.
     IBIScan.open({ title, onItem: function (item) {} })   item = { id, code, product }
     IBIScan.open({ title, hint, onText: function (text) {} })   reads ANY code and hands its text over (the round package label, 27 Dec 2026)
     IBIScan.open({ ..., onPackage: function (text) {} })   in a product scan: called when the round package label is scanned instead
     IBIScan.rel(scannedId, wantedId)   'same' | 'unit' (scanned = one piece of the wanted pack) | 'pack' (same product, other pack) | 'other'
     IBIScan.packRow(id, n)             id of the same product's n Qty row, or ''
     IBIScan.parts(id)                  [{id, qty, product}] of a set (kit) row, or null
     IBIScan.stop({ title, rows, note, again, pin })   loud red alert (beeps + vibrates); see stop()                         */
(function () {
  'use strict';
  var URL_ = 'https://script.google.com/macros/s/AKfycbzXTGd4PyjkGKoMr64VAYFKxKN23yZEzaMsUViOCJ8xEIvN9c8XgY00VF1VB6uBvslvOg/exec';
  var LIB = 'https://cdn.jsdelivr.net/npm/html5-qrcode@2.3.8/html5-qrcode.min.js';
  var KEY = 'ibi_scan_items_v2', FRESH = 10 * 60 * 1000;
  var S = { items: [], at: 0, links: {}, kits: {}, busy: null, dlg: null };

  /* ── item list: [[id, code, maker's barcode, product]] ── */
  function use(o) { S.items = o.items; S.at = o.at; S.links = links(o.items); S.kits = o.kits || {}; }
  function ask(action, tries) {
    var sig; try { sig = AbortSignal.timeout(30000); } catch (e) {}
    return fetch(URL_ + '?action=' + action + '&t=' + Date.now(), { signal: sig }).then(function (r) { return r.json(); })
      .then(function (j) { if (!j || j.status !== 'ok' || !(j.items || j.kits)) throw new Error('no list'); return j.items || j.kits; })
      .catch(function (e) { if (tries > 1) return new Promise(function (ok) { setTimeout(ok, 1500); }).then(function () { return ask(action, tries - 1); }); throw e; });
  }
  function load(force) {
    if (S.busy) return S.busy;
    if (!force && S.items.length && Date.now() - S.at < FRESH) return Promise.resolve();
    S.busy = Promise.all([ask('getCodes', 3), ask('getAll', 3), ask('getKits', 2).catch(function () { return S.kits; })]).then(function (r) {
      var name = {}; r[1].forEach(function (e) { name[e.id] = String(e.product || '').trim(); });
      var kits = {}; Object.keys(r[2] || {}).forEach(function (k) { kits[k] = ((r[2][k] || {}).parts || r[2][k] || []).map(function (p) { return p.id ? { id: p.id, qty: +p.qty || 1 } : p; }); });
      var o = { at: Date.now(), kits: kits, items: r[0].filter(function (m) { return name[m[0]]; }).map(function (m) { return [m[0], m[1], m[2] || '', name[m[0]]]; }) };
      use(o); try { localStorage.setItem(KEY, JSON.stringify(o)); } catch (e) {}
    });
    var done = function () { S.busy = null; }; S.busy.then(done, done);
    return S.busy;
  }
  function find(t) {
    t = String(t || '').trim().toLowerCase(); if (!t) return null;
    if (/^\d{1,5}$/.test(t)) t = 'ibi-' + ('0000' + t).slice(-5);           // typing just 17 finds IBI-00017
    for (var i = 0; i < S.items.length; i++) { var m = S.items[i]; if (String(m[1]).toLowerCase() === t || (m[2] && String(m[2]).toLowerCase() === t)) return { id: m[0], code: m[1], product: m[3] }; }
    return null;
  }

  /* ── pack rows ↔ 1 Qty rows. Keep in step with packLinks() in IBI Inventory Management. ── */
  var OVER = { 'SK1788247249817':'SK1783673775876_252', 'SK1788246999848':'SK1783673775876_254', 'SK1783673775876_8':'SK1783673775876_9', 'SK1783673775876_26':'SK1783673775876_27', 'SK1788248180120':'SK1783673775876_27' };
  function tail(n) { var m = String(n || '').match(/[,\s]*\b(\d+)\s*qty\s*$/i); return m ? (parseInt(m[1], 10) || 0) : 0; }
  function unitLike(n) { return /qty\s+pack|\bset\s+of\b|\bpack\s+of\b|combo|carton/i.test(String(n || '')); }
  function key(n) {
    return String(n || '').replace(/[,\s]*\b(\d+)\s*qty\s*$/i, '').toLowerCase().replace(/\beach\b/g, ' ').replace(/\b\d+(\.\d+)?\s*(gm|gms|g|kg)\b/g, ' ')
      .replace(/\s*x\s*/g, 'x').replace(/[^a-z0-9.x]+/g, ' ').trim();
  }
  function links(rows) {
    var ones = {}, ids = {}, map = {};
    rows.forEach(function (r) { ids[r[0]] = 1; if (unitLike(r[3]) || tail(r[3]) !== 1) return; var k = key(r[3]); (ones[k] = ones[k] || []).push(r[0]); });
    rows.forEach(function (r) { if (unitLike(r[3])) return; var t = tail(r[3]); if (t < 2) return; var c = ones[key(r[3])] || [], b = OVER[r[0]] || (c.length === 1 ? c[0] : ''); if (b && ids[b]) map[r[0]] = { base: b, pack: t }; });
    return map;
  }
  function base(id) { return S.links[id] ? S.links[id].base : id; }
  function rel(a, b) { return a === b ? 'same' : base(b) === a ? 'unit' : base(a) === base(b) ? 'pack' : 'other'; }
  function parts(id) {
    var k = S.kits[id]; if (!k || !k.length) return null;
    return k.map(function (p) { var m = S.items.filter(function (x) { return x[0] === p.id; })[0]; return { id: p.id, qty: p.qty, product: m ? m[3] : p.id }; });
  }
  function packRow(id, n) {
    var b = base(id); if (n === 1) return b;
    for (var k in S.links) if (S.links[k].base === b && S.links[k].pack === n) return k;
    return '';
  }

  /* ── the scan window ── */
  var CSS = '.ibisc{position:fixed;inset:0;height:100vh;height:100dvh;z-index:10050;background:rgba(0,0,0,.7);display:flex;align-items:center;justify-content:center;padding:16px;font-family:Roboto,Arial,sans-serif}' +
    '.ibisc *{box-sizing:border-box}.ibisc-c{display:flex;flex-direction:column;width:min(520px,100%);max-height:100%;background:#11161c;color:#fff;border:1px solid rgba(0,197,255,.4);border-radius:14px;overflow:hidden}' +
    '.ibisc-h{display:flex;align-items:center;gap:8px;background:#000;border-bottom:2px solid #00c5ff;padding:6px 6px 6px 14px}.ibisc-h b{flex:1;color:#00c5ff;font-size:17px;line-height:1.3}' +
    '.ibisc-h button{min-width:46px;min-height:46px;background:none;border:0;color:#fff;font-size:24px;cursor:pointer}' +
    '.ibisc-b{padding:12px 14px 14px;overflow-y:auto}#ibiscBox{width:100%;min-height:120px;background:#000;border-radius:10px;overflow:hidden}#ibiscBox video{display:block;width:100%!important}' +
    '.ibisc p{margin:10px 0;font-size:15px;line-height:1.45;color:#d5dde5}.ibisc p.bad{color:#ff9d94;font-weight:700}' +
    '.ibisc form{display:flex;gap:8px;margin:0}.ibisc input{flex:1;min-width:0;min-height:48px;padding:10px 12px;font-size:16px;border-radius:8px;border:1px solid #46525e;background:#0a0e12;color:#fff;text-transform:none}' +
    '.ibisc form button{min-height:48px;padding:0 20px;border:0;border-radius:8px;background:#00c5ff;color:#001018;font-size:16px;font-weight:700;cursor:pointer}' +
    '.ibisc-stop .ibisc-c{border:3px solid #ff3b30}.ibisc-stop .ibisc-h{background:#c62828;border-color:#ff8a80}.ibisc-stop .ibisc-h b{color:#fff;font-size:20px}' +
    '.ibisc-r{margin:0 0 12px;padding:10px 12px;background:#1b222a;border-radius:8px}.ibisc-r span{display:block;font-size:13.5px;color:#aeb9c4;margin-bottom:3px}.ibisc-r strong{font-size:16.5px;line-height:1.4;overflow-wrap:anywhere}' +
    '.ibisc-go{width:100%;min-height:50px;border:0;border-radius:8px;background:#00c5ff;color:#001018;font-size:17px;font-weight:800;cursor:pointer}' +
    '.ibisc form.ibisc-pin{display:block;margin-top:16px;padding-top:12px;border-top:1px solid #333e49}.ibisc-pin label{display:block;text-transform:none;letter-spacing:0;font-weight:500;font-size:14.5px;line-height:1.4;color:#d5dde5;margin:0 0 8px}.ibisc-pin div{display:flex;gap:8px}.ibisc-pin p{margin:8px 0 0}.ibisc form.ibisc-pin button{background:transparent;color:#ffb74d;border:1px solid #ffb74d}' +
    '@media(max-width:560px){.ibisc{padding:0;align-items:stretch}.ibisc-c{width:100%;border:0;border-radius:0}}';
  /* The sound is unlocked by the tap on Scan; three short beeps when the item is wrong. */
  var AC = null;
  function wake() { try { AC = AC || new (window.AudioContext || window.webkitAudioContext)(); if (AC.state === 'suspended') AC.resume(); } catch (e) {} }
  function beep() {
    if (navigator.vibrate) navigator.vibrate([300, 120, 300, 120, 300]);
    try { wake(); [0, .28, .56].forEach(function (d) { var o = AC.createOscillator(), g = AC.createGain(), t = AC.currentTime + d; o.type = 'square'; o.frequency.value = 880; g.gain.value = .25; o.connect(g); g.connect(AC.destination); o.start(t); o.stop(t + .18); }); } catch (e) {}
  }
  /* stop({ title, rows: [[label, text]], note, again: fn, pin: { label, check: function (pin) → Promise('' = right, or why not), ok: fn } })
     Closing it (✕, Esc, Back, tap outside) decides nothing: the page keeps the order blocked. */
  function stop(o) {
    if (S.dlg) return; css();
    var w = document.createElement('div'), ov = document.body.style.overflow, shut = false, busy = false;
    function el(t, c, x) { var e = document.createElement(t); if (c) e.className = c; if (x) e.textContent = x; return e; }
    w.className = 'ibisc ibisc-stop'; w.setAttribute('role', 'alertdialog'); w.setAttribute('aria-modal', 'true'); w.setAttribute('aria-label', o.title);
    var c = el('div', 'ibisc-c'), h = el('div', 'ibisc-h'), b = el('div', 'ibisc-b'), x = el('button', '', '✕'); x.type = 'button'; x.setAttribute('aria-label', 'Close');
    h.appendChild(el('b', '', o.title)); h.appendChild(x); c.appendChild(h); c.appendChild(b); w.appendChild(c);
    (o.rows || []).forEach(function (r) { var d = el('div', 'ibisc-r'); d.appendChild(el('span', '', r[0])); d.appendChild(el('strong', '', r[1])); b.appendChild(d); });
    if (o.note) b.appendChild(el('p', '', o.note));
    var again = el('button', 'ibisc-go', '📷 Scan the right product'); again.type = 'button'; b.appendChild(again);
    function gone() { if (shut) return; shut = true; S.dlg = null; w.remove(); document.body.style.overflow = ov; window.removeEventListener('popstate', gone); document.removeEventListener('keydown', esc, true); }
    function close(then) { if (shut) return; if (then) window.addEventListener('popstate', function () { setTimeout(then, 30); }, { once: true }); history.back(); }
    function esc(e) { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(); } }
    if (o.pin) {
      var f = el('form', 'ibisc-pin'), i = el('input'), k = el('button', '', 'Accept'), m = el('p', 'bad'), l = el('label', '', o.pin.label);
      i.type = 'password'; i.inputMode = 'numeric'; i.autocomplete = 'off'; i.id = 'ibiscPin'; i.placeholder = 'Owner PIN'; l.htmlFor = 'ibiscPin'; k.type = 'submit'; m.setAttribute('role', 'alert');
      var row = el('div'); row.appendChild(i); row.appendChild(k); f.appendChild(l); f.appendChild(row); f.appendChild(m); b.appendChild(f);
      f.onsubmit = function (e) {
        e.preventDefault(); e.stopPropagation(); if (busy) return; if (!i.value) { m.textContent = 'Enter the Owner PIN.'; return; }
        busy = true; k.disabled = true; k.textContent = 'Checking…'; m.textContent = '';
        o.pin.check(i.value).then(function (why) { busy = false; k.disabled = false; k.textContent = 'Accept'; i.value = ''; if (shut) return; if (why) { m.textContent = why; i.focus(); return; } close(o.pin.ok); });
      };
    }
    document.body.style.overflow = 'hidden'; document.body.appendChild(w); S.dlg = w;
    history.pushState({ ibiScan: 1 }, ''); window.addEventListener('popstate', gone); document.addEventListener('keydown', esc, true);
    x.onclick = function () { close(); }; w.onmousedown = function (e) { if (e.target === w) close(); }; again.onclick = function () { close(o.again); };
    again.focus(); beep();
  }
  function css() { if (!document.getElementById('ibiscCss')) { var st = document.createElement('style'); st.id = 'ibiscCss'; st.textContent = CSS; document.head.appendChild(st); } }
  function open(o) {
    if (S.dlg) return; wake();
    css();
    var w = document.createElement('div'), back = document.activeElement, cam = null, shut = false, hit = false;
    w.className = 'ibisc'; w.setAttribute('role', 'dialog'); w.setAttribute('aria-modal', 'true'); w.setAttribute('aria-label', o.title || 'Scan a barcode');
    w.innerHTML = '<div class="ibisc-c"><div class="ibisc-h"><b></b><button type="button" aria-label="Close">✕</button></div><div class="ibisc-b"><div id="ibiscBox"></div><p role="status">Starting the camera…</p>' +
      '<form><input type="text" autocomplete="off" autocapitalize="characters" spellcheck="false" enterkeyhint="done" aria-label="Item code" placeholder="Or type IBI-00017"><button type="submit">OK</button></form></div></div>';
    w.querySelector('b').textContent = o.title || 'Scan a barcode';
    var p = w.querySelector('p'), inp = w.querySelector('input');
    if (o.hint) { inp.placeholder = o.hint; inp.setAttribute('aria-label', o.hint); }
    function say(t, bad) { p.textContent = t; p.className = bad ? 'bad' : ''; }
    function camOff() { var c = cam; cam = null; if (c) try { c.stop().catch(function () {}); } catch (e) {} }
    function gone() { if (shut) return; shut = true; S.dlg = null; camOff(); w.remove(); document.body.style.overflow = ov; window.removeEventListener('popstate', gone); document.removeEventListener('keydown', esc, true); try { back.focus({ preventScroll: true }); } catch (e) {} }
    function close(then) { if (shut) return; if (then) window.addEventListener('popstate', function () { setTimeout(then, 30); }, { once: true }); history.back(); }   // the phone's Back button closes it too
    function esc(e) { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(); } }
    function got(t) {
      if (hit || shut) return; hit = true; t = String(t || '').trim();
      var isPkg = /^P\d{1,9}-\d{1,2}-[A-Z0-9]{5}$/i.test(t);                    // the round package label of Order Processing
      if (o.onText || (isPkg && o.onPackage)) { if (navigator.vibrate) navigator.vibrate(60); return close(function () { (o.onText || o.onPackage)(t); }); }
      if (isPkg) { say('That is the round package label. Scan the IBI barcode on the product itself.', true); setTimeout(function () { hit = false; }, 1500); return; }
      var it = find(t), ok = function (x) { if (navigator.vibrate) navigator.vibrate(60); close(function () { o.onItem(x); }); };
      if (it) return ok(it);
      say('Looking up ' + t + '…');
      load(true).then(function () {
        if (shut) return; it = find(t); if (it) return ok(it);
        say('"' + t + '" is not an IBI item code. Scan the IBI label on the product, not the courier label.', true); setTimeout(function () { hit = false; }, 1500);
      }, function () { if (shut) return; say('The item list could not be read. Check the internet and scan again.', true); setTimeout(function () { hit = false; }, 1500); });
    }
    var ov = document.body.style.overflow; document.body.style.overflow = 'hidden'; document.body.appendChild(w); S.dlg = w;
    history.pushState({ ibiScan: 1 }, ''); window.addEventListener('popstate', gone); document.addEventListener('keydown', esc, true);
    w.querySelector('.ibisc-h button').onclick = function () { close(); }; w.onmousedown = function (e) { if (e.target === w) close(); };
    w.querySelector('form').onsubmit = function (e) { e.preventDefault(); e.stopPropagation(); if (inp.value.trim()) { hit = false; got(inp.value); } };
    if (!('ontouchstart' in window)) inp.focus();                              // laptop: a USB / Bluetooth hand scanner types here and presses Enter
    if (!o.onText) load().catch(function () {});
    function start() {
      if (shut) return; var q = new window.Html5Qrcode('ibiscBox');
      var cfg = { fps: 10, qrbox: function (vw, vh) { return { width: Math.floor(vw * .85), height: Math.floor(Math.min(vh, vw) * .5) }; } };
      if (o.onText) {                                                          // a 10 mm QR: square box, sharper picture
        cfg.qrbox = function (vw, vh) { var m = Math.floor(Math.min(vw, vh) * .7); return { width: m, height: m }; };
        cfg.videoConstraints = { facingMode: 'environment', width: { ideal: 1280 }, height: { ideal: 720 } };
      }
      q.start({ facingMode: 'environment' }, cfg, got, function () {})
        .then(function () { cam = q; if (shut) return camOff(); if (!hit) say(o.onText ? 'Hold the round label inside the box, about a hand away.' : 'Hold the barcode inside the box.'); }, function () { if (!shut) say('The camera could not start. Allow the camera for this site, or type the code below.', true); });
    }
    if (window.Html5Qrcode) return start();
    var j = document.createElement('script'); j.src = LIB; j.onload = start; j.onerror = function () { say('The camera scanner could not load. Check the internet, or type the code below.', true); }; document.head.appendChild(j);
  }
  try { var c0 = JSON.parse(localStorage.getItem(KEY) || 'null'); if (c0 && c0.items && c0.items.length) use(c0); } catch (e) {}   // last: it needs the pack rules above
  window.IBIScan = { open: open, stop: stop, parts: parts, rel: rel, packRow: packRow, find: find, load: load };
})();
