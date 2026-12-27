/* IBI package labels (Order Processing v15.29, 27 Dec 2026).
   A round 22 mm label for every parcel, 80 per A4 (8 x 10 on a plain A4 sticker sheet).
   The QR holds only  P<serial>-<parcel no>-<5 letters>: nothing about the buyer.
   IBI Returns Logger scans it and, signed in, reads the order from Order Processing.

   IBILabel.init({ host: element, post: function (body) -> Promise(json), toast: function (html, kind) })
   IBILabel.add({ serial, parcels, code, orderId, date })     after an order is saved
   The list of labels waiting to print lives on this device (localStorage). */
(function () {
  'use strict';
  var KEY = 'ibi_op_labels_v1', COLS = 8, ROWS = 10, PER = COLS * ROWS, CW = 24.75, RH = 26.8, LEFT = 6, TOP = 13, D = 22, QR_MM = 10, MAXP = 20;
  var S = { wait: [], next: 1 }, O = { host: null, post: null, toast: null }, ASK = null;

  /* ── QR code: version 2 (25 x 25), error level H, alphanumeric. Fits 20 characters. ── */
  var AL = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ $%*+-./:', N = 25, DATA = 16, ECC = 28;
  function gf() {
    var e = [], l = [], x = 1, i;
    for (i = 0; i < 255; i++) { e[i] = x; l[x] = i; x <<= 1; if (x & 256) x ^= 0x11D; }
    for (i = 255; i < 512; i++) e[i] = e[i - 255];
    return { e: e, l: l };
  }
  function ecc(data) {
    var g = gf(), gen = [1], i, j;
    for (i = 0; i < ECC; i++) {                       // gen = gen * (x + a^i)
      var nx = [];
      for (j = 0; j <= gen.length; j++) nx[j] = (j < gen.length ? gen[j] : 0) ^ (j > 0 && gen[j - 1] ? g.e[g.l[gen[j - 1]] + i] : 0);
      gen = nx;
    }
    var poly = gen, rem = [];                          // gen[0] = 1 is the leading coefficient
    for (i = 0; i < ECC; i++) rem[i] = 0;
    for (i = 0; i < data.length; i++) {
      var f = data[i] ^ rem.shift(); rem.push(0);
      if (f) for (j = 0; j < ECC; j++) if (poly[j + 1]) rem[j] ^= g.e[g.l[poly[j + 1]] + g.l[f]];
    }
    return rem;
  }
  function matrix(text) {
    text = String(text || '').toUpperCase();
    var bits = [], i, j, k;
    function put(v, n) { for (var b = n - 1; b >= 0; b--) bits.push((v >> b) & 1); }
    for (i = 0; i < text.length; i++) if (AL.indexOf(text.charAt(i)) < 0) throw new Error('label text has a character a QR label cannot hold');
    put(2, 4); put(text.length, 9);
    for (i = 0; i + 1 < text.length; i += 2) put(AL.indexOf(text.charAt(i)) * 45 + AL.indexOf(text.charAt(i + 1)), 11);
    if (text.length % 2) put(AL.indexOf(text.charAt(text.length - 1)), 6);
    if (bits.length > DATA * 8) throw new Error('label text is too long');
    put(0, Math.min(4, DATA * 8 - bits.length));
    while (bits.length % 8) bits.push(0);
    var data = [];
    for (i = 0; i < bits.length; i += 8) { var v = 0; for (j = 0; j < 8; j++) v = (v << 1) | bits[i + j]; data.push(v); }
    for (k = 0; data.length < DATA; k++) data.push(k % 2 ? 0x11 : 0xEC);
    var all = data.concat(ecc(data));

    var m = [], fn = [];
    for (i = 0; i < N; i++) { m[i] = []; fn[i] = []; for (j = 0; j < N; j++) { m[i][j] = 0; fn[i][j] = 0; } }
    function set(x, y, d) { if (x < 0 || y < 0 || x >= N || y >= N) return; m[y][x] = d ? 1 : 0; fn[y][x] = 1; }
    for (i = 0; i < N; i++) { set(6, i, i % 2 === 0); set(i, 6, i % 2 === 0); }
    [[3, 3], [N - 4, 3], [3, N - 4]].forEach(function (c) {
      for (var dy = -4; dy <= 4; dy++) for (var dx = -4; dx <= 4; dx++) { var ds = Math.max(Math.abs(dx), Math.abs(dy)); set(c[0] + dx, c[1] + dy, ds !== 2 && ds !== 4); }
    });
    for (var ay = -2; ay <= 2; ay++) for (var ax = -2; ax <= 2; ax++) set(18 + ax, 18 + ay, Math.max(Math.abs(ax), Math.abs(ay)) !== 1);
    function format(mask) {
      var d = (2 << 3) | mask, r = d;                 // level H = 2
      for (var b = 0; b < 10; b++) r = (r << 1) ^ ((r >>> 9) * 0x537);
      var f = ((d << 10) | r) ^ 0x5412, bit = function (n) { return (f >>> n) & 1; }, q;
      for (q = 0; q <= 5; q++) set(8, q, bit(q));
      set(8, 7, bit(6)); set(8, 8, bit(7)); set(7, 8, bit(8));
      for (q = 9; q < 15; q++) set(14 - q, 8, bit(q));
      for (q = 0; q < 8; q++) set(N - 1 - q, 8, bit(q));
      for (q = 8; q < 15; q++) set(8, N - 15 + q, bit(q));
      set(8, N - 8, 1);
    }
    format(0);
    var n = 0;
    for (var right = N - 1; right >= 1; right -= 2) {
      if (right === 6) right = 5;
      for (var vert = 0; vert < N; vert++) for (j = 0; j < 2; j++) {
        var x = right - j, up = ((right + 1) & 2) === 0, y = up ? N - 1 - vert : vert;
        if (!fn[y][x] && n < all.length * 8) { m[y][x] = (all[n >>> 3] >>> (7 - (n & 7))) & 1; n++; }
      }
    }
    function flip(mask) {
      for (var y2 = 0; y2 < N; y2++) for (var x2 = 0; x2 < N; x2++) {
        if (fn[y2][x2]) continue;
        var t;
        switch (mask) {
          case 0: t = (x2 + y2) % 2 === 0; break;
          case 1: t = y2 % 2 === 0; break;
          case 2: t = x2 % 3 === 0; break;
          case 3: t = (x2 + y2) % 3 === 0; break;
          case 4: t = (Math.floor(x2 / 3) + Math.floor(y2 / 2)) % 2 === 0; break;
          case 5: t = (x2 * y2) % 2 + (x2 * y2) % 3 === 0; break;
          case 6: t = ((x2 * y2) % 2 + (x2 * y2) % 3) % 2 === 0; break;
          default: t = ((x2 + y2) % 2 + (x2 * y2) % 3) % 2 === 0;
        }
        if (t) m[y2][x2] ^= 1;
      }
    }
    function penalty() {
      var p = 0, a, b, run, dark = 0, line, s;
      for (a = 0; a < N; a++) for (var dir = 0; dir < 2; dir++) {
        line = []; for (b = 0; b < N; b++) line.push(dir ? m[b][a] : m[a][b]);
        run = 1;
        for (b = 1; b <= N; b++) { if (b < N && line[b] === line[b - 1]) run++; else { if (run >= 5) p += run - 2; run = 1; } }
        s = line.join('');
        for (b = 0; b + 11 <= N; b++) { var w = s.substr(b, 11); if (w === '10111010000' || w === '00001011101') p += 40; }
      }
      for (a = 0; a < N - 1; a++) for (b = 0; b < N - 1; b++) { var c = m[a][b]; if (c === m[a][b + 1] && c === m[a + 1][b] && c === m[a + 1][b + 1]) p += 3; }
      for (a = 0; a < N; a++) for (b = 0; b < N; b++) dark += m[a][b];
      p += Math.floor(Math.abs(dark * 100 / (N * N) - 50) / 5) * 10;
      return p;
    }
    var best = 0, low = Infinity;
    for (var mk = 0; mk < 8; mk++) { flip(mk); format(mk); var pn = penalty(); if (pn < low) { low = pn; best = mk; } flip(mk); }
    flip(best); format(best);
    return m;
  }

  /* ── the label ── */
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function codeText(l, parcel) { return 'P' + l.serial + '-' + parcel + '-' + l.code; }
  var UID = 0;
  function svg(l, parcel, where) {
    var m = matrix(codeText(l, parcel)), s = QR_MM / N, x0 = -QR_MM / 2, y0 = -1.2 - QR_MM / 2, d = '', r, c, e;
    for (r = 0; r < N; r++) for (c = 0; c < N; c++) {
      if (!m[r][c]) continue;
      e = c; while (e < N && m[r][e]) e++;
      d += 'M' + (x0 + c * s).toFixed(3) + ' ' + (y0 + r * s).toFixed(3) + 'h' + ((e - c) * s).toFixed(3) + 'v' + s.toFixed(3) + 'h' + (-(e - c) * s).toFixed(3) + 'z';
      c = e;
    }
    var k = ++UID, oid = String(l.orderId || '').slice(0, 24);
    return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="-11 -11 22 22" width="' + D + 'mm" height="' + D + 'mm" font-family="Arial,Helvetica,sans-serif" font-weight="700">' +
      '<defs><path id="la' + k + '" d="M-8.95 0A8.95 8.95 0 0 1 8.95 0"/><path id="lb' + k + '" d="M-10.2 0A10.2 10.2 0 0 0 10.2 0"/></defs>' +
      '<circle r="10.8" fill="#fff" stroke="#000" stroke-width=".3"' + (where === 'INSIDE' ? ' stroke-dasharray="1 .7"' : '') + '/>' +
      '<text font-size="1.65" text-anchor="middle"><textPath href="#la' + k + '" startOffset="50%">' + where + ' · ' + parcel + ' OF ' + l.parcels + ' · ' + esc(String(l.date || '').toUpperCase()) + '</textPath></text>' +
      '<path d="' + d + '" shape-rendering="crispEdges"/>' +
      '<text y="6.7" font-size="' + (String(l.serial).length > 6 ? 2.5 : 2.9) + '" text-anchor="middle">' + esc(l.serial) + '</text>' +
      '<text font-size="1.65" text-anchor="middle"><textPath href="#lb' + k + '" startOffset="50%">' + esc(oid) + '</textPath></text></svg>';
  }
  /* Every label to print, in order: each parcel OUTSIDE then INSIDE. */
  function expand(list) {
    var out = [];
    (list || []).forEach(function (l) { for (var p = 1; p <= l.parcels; p++) { out.push({ l: l, p: p, w: 'OUTSIDE' }); out.push({ l: l, p: p, w: 'INSIDE' }); } });
    return out;
  }
  /* The A4 page(s): labels fill the sheet from `start` (1..80); later sheets start at place 1. */
  function sheet(list, start) {
    var labs = expand(list), pages = [], at = Math.min(PER, Math.max(1, parseInt(start, 10) || 1)) - 1, i, c, r;
    labs.forEach(function (x) {
      var pg = Math.floor(at / PER), pos = at % PER; at++;
      (pages[pg] = pages[pg] || []).push('<div class="l" style="left:' + (LEFT + (pos % COLS) * CW + (CW - D) / 2).toFixed(3) + 'mm;top:' + (TOP + Math.floor(pos / COLS) * RH + (RH - D) / 2).toFixed(3) + 'mm">' + svg(x.l, x.p, x.w) + '</div>');
    });
    var lines = '';
    for (c = 0; c <= COLS; c++) lines += '<i style="left:' + (LEFT + c * CW) + 'mm;top:' + TOP + 'mm;height:' + (ROWS * RH) + 'mm;border-left:.2mm dotted #999"></i>';
    for (r = 0; r <= ROWS; r++) lines += '<i style="top:' + (TOP + r * RH) + 'mm;left:' + LEFT + 'mm;width:' + (COLS * CW) + 'mm;border-top:.2mm dotted #999"></i>';
    var body = '';
    for (i = 0; i < pages.length; i++) body += '<section>' + lines + (pages[i] || []).join('') + '</section>';
    return '<!doctype html><html lang="en"><head><meta charset="utf-8"><title>IBI package labels</title><style>@page{size:210mm 297mm;margin:0}*{box-sizing:border-box}html,body{margin:0;padding:0;background:#fff}' +
      'section{position:relative;width:210mm;height:296.8mm;overflow:hidden;break-after:page;page-break-after:always}section:last-child{break-after:auto;page-break-after:auto}i{position:absolute}.l{position:absolute;width:' + D + 'mm;height:' + D + 'mm}.l svg{display:block}' +
      '@media print{html,body{-webkit-print-color-adjust:exact;print-color-adjust:exact}}</style></head><body>' + body + '</body></html>';
  }
  function count(list) { var n = 0; (list || []).forEach(function (l) { n += 2 * l.parcels; }); return n; }

  /* ── the list on this device ── */
  function load() {
    try { var j = JSON.parse(localStorage.getItem(KEY) || 'null'); if (j && Array.isArray(j.wait)) { S.wait = j.wait.filter(ok); S.next = Math.min(PER, Math.max(1, parseInt(j.next, 10) || 1)); } } catch (e) {}
  }
  function save() { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) {} }
  function ok(l) { return l && /^\d{1,9}$/.test(String(l.serial)) && /^[A-Z0-9]{5}$/.test(String(l.code)) && l.parcels >= 1 && l.parcels <= MAXP; }
  function today() { try { return new Date().toLocaleDateString('en-GB', { timeZone: 'Asia/Kolkata', day: '2-digit', month: 'short', year: 'numeric' }).replace(/,/g, ''); } catch (e) { return ''; } }
  function add(l, quiet) {
    if (!l) return false;
    var x = { serial: String(l.serial == null ? '' : l.serial).trim(), parcels: Math.min(MAXP, Math.max(1, parseInt(l.parcels, 10) || 1)), code: String(l.code || '').trim().toUpperCase(),
              orderId: String(l.orderId || '').trim(), date: String(l.date || today()).trim() };
    if (!ok(x)) return false;
    S.wait = S.wait.filter(function (w) { return w.serial !== x.serial; }); S.wait.push(x); save(); paint();
    if (!quiet && O.toast) O.toast('🏷 Label ready for serial <b>' + esc(x.serial) + '</b>: ' + (2 * x.parcels) + ' round labels are waiting under <b>Package Labels</b>.', 'ok');
    return true;
  }

  /* ── the card ── */
  var CSS = '.lbl-b{padding:12px 16px 16px;font-family:"Roboto",sans-serif;color:var(--text);font-size:15px;line-height:1.45}.lbl-b p{margin:0 0 10px;color:var(--text-sec);font-size:14px}' +
    '.lbl-row{display:flex;align-items:center;gap:8px;padding:8px 0;border-top:1px solid var(--border);flex-wrap:wrap}.lbl-row b{font-size:16px}.lbl-id{flex:1 1 100%;min-width:0;overflow-wrap:anywhere;color:var(--text-sec);font-size:13px}.lbl-id b{color:var(--text);margin-right:8px}' +
    '.lbl-q{display:inline-flex;flex:0 0 auto;align-items:center;gap:8px;font-size:14px;color:var(--text-sec);white-space:nowrap}.lbl-q button,.lbl-x{min-width:44px;min-height:44px;border:1px solid var(--border);background:var(--input-bg);color:var(--text);border-radius:8px;font-size:18px;font-weight:700;cursor:pointer}' +
    '.lbl-q b{min-width:22px;text-align:center;color:var(--text)}.lbl-x{color:var(--danger);margin-left:auto}' +
    '.lbl-grid{display:grid;grid-template-columns:repeat(8,1fr);gap:3px;max-width:288px;margin:8px 0 4px}.lbl-grid button{aspect-ratio:1;min-width:0;padding:0;border:1px solid var(--border);border-radius:50%;background:var(--input-bg);cursor:pointer;font-size:10px;color:var(--text-muted)}' +
    '.lbl-grid button.u{background:rgba(128,128,128,.28);border-color:transparent}.lbl-grid button.n{background:#00c5ff;border-color:#00c5ff;color:#001018;font-weight:800}' +
    '.lbl-act{display:flex;gap:8px;flex-wrap:wrap;margin-top:12px}.lbl-go{flex:1 1 200px;min-height:48px;border:0;border-radius:8px;background:#00c5ff;color:#001018;font:800 16px "Roboto",sans-serif;cursor:pointer}.lbl-go:disabled{opacity:.45;cursor:default}' +
    '.lbl-sec{min-height:44px;padding:0 14px;border:1px solid var(--border);border-radius:8px;background:var(--input-bg);color:var(--text);font:700 14px "Roboto",sans-serif;cursor:pointer}' +
    '.lbl-re{display:flex;gap:8px;margin-top:14px;padding-top:12px;border-top:1px solid var(--border)}.lbl-re input{flex:1 1 auto;min-width:0;min-height:44px;padding:0 12px;border:1px solid var(--border);border-radius:8px;background:var(--input-bg);color:var(--text);font-size:16px}' +
    '.lbl-msg{margin-top:8px;font-size:14px;color:var(--text-sec)}.lbl-msg.bad{color:var(--danger);font-weight:700}.lbl-ask{margin-top:12px;padding:12px;border:2px solid #00c5ff;border-radius:10px}.lbl-ask b{display:block;margin-bottom:8px}' +
    '.lbl-ov{position:fixed;inset:0;z-index:99990;background:rgba(0,0,0,.72);display:flex;flex-direction:column}.lbl-bar{display:flex;gap:8px;align-items:center;padding:10px 12px;background:#000;color:#fff;flex-wrap:wrap}.lbl-bar b{flex:1 1 160px;font:700 15px "Roboto",sans-serif}' +
    '.lbl-bar small{flex:1 1 100%;font:400 13px "Roboto",sans-serif;color:#cfe8f5}.lbl-view{flex:1 1 auto;overflow:auto;padding:10px;-webkit-overflow-scrolling:touch}.lbl-fit{background:#fff;margin:0 auto;overflow:hidden}.lbl-fit iframe{border:0;display:block;width:794px;transform-origin:0 0;background:#fff}';
  function css() { if (document.getElementById('lblCss')) return; var st = document.createElement('style'); st.id = 'lblCss'; st.textContent = CSS; document.head.appendChild(st); }
  function msg(t, bad) { var e = O.host && O.host.querySelector('.lbl-msg'); if (e) { e.textContent = t || ''; e.className = 'lbl-msg' + (bad ? ' bad' : ''); } }
  function paint() {
    if (!O.host) return; css();
    var n = count(S.wait), h = '<div class="history-header"><span>🏷 Package Labels</span><span class="history-count">' + n + ' to print</span></div><div class="lbl-b">';
    h += '<p>Every parcel gets 2 round labels: <b>OUTSIDE</b> on the box, away from the courier label, and <b>INSIDE</b> on the product cover.</p>';
    if (!S.wait.length) h += '<p>No labels are waiting. Save an order and its labels come here.</p>';
    S.wait.forEach(function (l, i) {
      h += '<div class="lbl-row"><span class="lbl-id"><b>' + esc(l.serial) + '</b>' + esc(l.orderId || 'no Order ID') + ' · ' + esc(l.date) + '</span>' +
        '<span class="lbl-q">Parcels <button type="button" data-a="less" data-i="' + i + '" aria-label="One parcel less for ' + esc(l.serial) + '">−</button><b>' + l.parcels + '</b><button type="button" data-a="more" data-i="' + i + '" aria-label="One parcel more for ' + esc(l.serial) + '">+</button></span>' +
        '<button type="button" class="lbl-x" data-a="del" data-i="' + i + '" aria-label="Remove ' + esc(l.serial) + ' from the list">✕</button></div>';
    });
    if (S.wait.length) {
      h += '<div class="lbl-row" style="display:block"><b style="font-size:15px">Where is the next free label on the sheet?</b><div style="font-size:13px;color:var(--text-sec)">Tap it. Grey = used already. Blue = these labels. New sheet = tap the first one.</div><div class="lbl-grid" role="group" aria-label="Place of the next free label">';
      for (var p = 1; p <= PER; p++) h += '<button type="button" data-a="at" data-i="' + p + '" class="' + (p < S.next ? 'u' : (p < S.next + n ? 'n' : '')) + '" aria-label="Place ' + p + (p === S.next ? ', chosen' : '') + '"></button>';
      h += '</div><div style="font-size:13px;color:var(--text-sec)">Starts at place ' + S.next + ' of ' + PER + (S.next - 1 + n > PER ? '. It needs ' + Math.ceil((S.next - 1 + n) / PER) + ' sheets.' : '.') + '</div></div>';
    }
    if (ASK) h += '<div class="lbl-ask"><b>Did all ' + ASK.n + ' labels print well?</b><div class="lbl-act" style="margin-top:0"><button type="button" class="lbl-go" data-a="yes">Yes, clear the list</button><button type="button" class="lbl-sec" data-a="no">No, keep them</button></div></div>';
    else h += '<div class="lbl-act"><button type="button" class="lbl-go" data-a="print"' + (n ? '' : ' disabled') + '>🖨 Print ' + (n || '') + ' label' + (n === 1 ? '' : 's') + '</button></div>';
    h += '<form class="lbl-re"><input type="text" inputmode="numeric" autocomplete="off" aria-label="Serial number to print a label again" placeholder="Print again: serial number"><button type="submit" class="lbl-sec">Add</button></form><div class="lbl-msg" role="status"></div></div>';
    O.host.innerHTML = h;
  }
  function server(body) { return O.post ? O.post(body) : Promise.reject(new Error('no server')); }
  function setParcels(i, d) {
    var l = S.wait[i]; if (!l) return;
    var want = Math.min(MAXP, Math.max(1, l.parcels + d)); if (want === l.parcels) return;
    l.parcels = want; save(); paint();
    server({ action: 'orderLabel', serial: l.serial, parcels: want }).then(function (j) {
      if (!j || !j.ok || !j.found) msg('The parcel count of ' + l.serial + ' was not saved on the server. The labels still print.', true);
    }, function () { msg('The parcel count of ' + l.serial + ' was not saved on the server (no internet). The labels still print.', true); });
  }
  function again(serial, show) {
    serial = String(serial || '').trim();
    if (!/^\d{1,9}$/.test(serial)) { msg('Type the serial number, for example 608301.', true); return; }
    msg('Looking for ' + serial + '…');
    server({ action: 'orderLabel', serial: serial }).then(function (j) {
      if (j && j.code === 'auth') { msg('Sign in first, then press Add again.', true); return; }
      if (j && j.code === 'unknown-action') { msg('Labels are not ready on the server yet.', true); return; }
      if (!j || !j.ok) { msg((j && (j.error || j.message)) || 'The server did not answer. Try again.', true); return; }
      if (!j.found || !j.label) { msg('No order has the serial number ' + serial + '.', true); return; }
      add(j.label, true); msg('Added ' + serial + '.');
      if (show) { try { O.host.scrollIntoView({ block: 'center', behavior: 'smooth' }); } catch (e) {} }
    }, function () { msg('No answer. Check the internet and press Add again.', true); });
  }
  function preview() {
    var n = count(S.wait); if (!n) return;
    var html = sheet(S.wait, S.next), ov = document.createElement('div'), pages = Math.ceil((S.next - 1 + n) / PER);
    ov.className = 'lbl-ov'; ov.setAttribute('role', 'dialog'); ov.setAttribute('aria-modal', 'true'); ov.setAttribute('aria-label', 'Package labels to print');
    ov.innerHTML = '<div class="lbl-bar"><b>' + n + ' labels, ' + pages + ' sheet' + (pages === 1 ? '' : 's') + '</b><button type="button" class="lbl-go" style="flex:0 0 auto;padding:0 18px" data-a="do">🖨 Print</button><button type="button" class="lbl-sec" data-a="shut">Close</button>' +
      '<small>In the print window choose: Paper A4, Scale 100 (not Fit to page), Margins None. Load the sticker sheet in the printer first.</small></div><div class="lbl-view"><div class="lbl-fit"><iframe title="Label sheet"></iframe></div></div>';
    document.body.appendChild(ov);
    var f = ov.querySelector('iframe'), fit = ov.querySelector('.lbl-fit'), prev = document.body.style.overflow, gone = false; document.body.style.overflow = 'hidden';
    function size() { var w = Math.min(794, ov.querySelector('.lbl-view').clientWidth - 20), k = w / 794; f.style.transform = 'scale(' + k + ')'; f.style.height = (1123 * pages) + 'px'; fit.style.width = w + 'px'; fit.style.height = (1123 * pages * k) + 'px'; }
    f.srcdoc = html; size(); window.addEventListener('resize', size);
    function shut(printed) {
      if (gone) return; gone = true; window.removeEventListener('resize', size); document.removeEventListener('keydown', key, true); document.body.style.overflow = prev; ov.remove();
      if (printed) { ASK = { n: n }; paint(); try { O.host.scrollIntoView({ block: 'center' }); } catch (e) {} }
    }
    function key(e) { if (e.key === 'Escape') { e.preventDefault(); shut(false); } }
    document.addEventListener('keydown', key, true);
    ov.addEventListener('click', function (e) {
      var a = e.target && e.target.getAttribute && e.target.getAttribute('data-a');
      if (a === 'shut') shut(false);
      if (a === 'do') {
        try { f.contentWindow.focus(); f.contentWindow.print(); }
        catch (x) { var w = window.open('', '_blank'); if (w) { w.document.write(html); w.document.close(); w.focus(); setTimeout(function () { try { w.print(); } catch (e2) {} }, 400); } }
        setTimeout(function () { shut(true); }, 600);
      }
    });
    ov.querySelector('[data-a="do"]').focus();
  }
  function click(e) {
    var t = e.target; while (t && t !== O.host && !(t.getAttribute && t.getAttribute('data-a'))) t = t.parentNode;
    if (!t || t === O.host) return;
    var a = t.getAttribute('data-a'), i = parseInt(t.getAttribute('data-i'), 10);
    if (a === 'less') setParcels(i, -1);
    else if (a === 'more') setParcels(i, +1);
    else if (a === 'del') { S.wait.splice(i, 1); save(); paint(); }
    else if (a === 'at') { S.next = i; save(); paint(); }
    else if (a === 'print') preview();
    else if (a === 'yes') { S.next = ((S.next - 1 + ASK.n) % PER) + 1; S.wait = []; ASK = null; save(); paint(); msg('Done. The next label will start at place ' + S.next + '.'); }
    else if (a === 'no') { ASK = null; paint(); msg('The labels are kept. Press Print when the printer is ready.'); }
  }
  function init(o) {
    O.host = o.host; O.post = o.post; O.toast = o.toast || null; load(); paint();
    O.host.addEventListener('click', click);
    O.host.addEventListener('submit', function (e) { e.preventDefault(); var inp = O.host.querySelector('.lbl-re input'); again(inp && inp.value); });
  }
  window.IBILabel = { init: init, add: add, again: again, matrix: matrix, svg: svg, sheet: sheet, expand: expand, codeText: codeText, state: function () { return S; } };
})();
