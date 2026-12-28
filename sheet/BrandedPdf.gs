/**
 * Lucky Catalog 8 branded documents, drawn the same way as the lc8-documents skill's
 * make_doc.py (same page, fonts, sizes, spacing and positions), so an invoice made
 * from Jobo looks exactly like one Claude makes.
 *
 * lc8DocPdf_(jsPDF, assets, spec) -> Uint8Array of the PDF
 *   assets: { regular, bold, mascot } as base64 (DejaVu Sans, DejaVu Sans Bold, mascot PNG),
 *           photos: [{ data: base64, format: 'JPEG' | 'PNG' }] for invoice receipt pages
 *   spec:   same fields as make_doc.py: type, number, date (YYYY-MM-DD), client {name, email, address, phone},
 *           job, items [{description, amount}], notes, payment_terms, payment_instructions,
 *           valid_until, scope_notes, paid_date, payment_method, invoice_ref
 *   biz:    business details (business.json)
 *
 * Plain JavaScript with no Apps Script calls, so the same file is tested locally.
 */

// Apps Script has no TextEncoder, TextDecoder, atob or btoa; jsPDF needs them.
function lc8Polyfill_(g) {
  if (!g.TextEncoder) {
    g.TextEncoder = function () {};
    g.TextEncoder.prototype.encode = function (str) {
      var out = [];
      str = String(str);
      for (var i = 0; i < str.length; i++) {
        var c = str.codePointAt(i);
        if (c > 0xffff) i++;
        if (c < 0x80) out.push(c);
        else if (c < 0x800) out.push(0xc0 | (c >> 6), 0x80 | (c & 63));
        else if (c < 0x10000) out.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
        else out.push(0xf0 | (c >> 18), 0x80 | ((c >> 12) & 63), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
      }
      return new Uint8Array(out);
    };
  }
  if (!g.TextDecoder) {
    g.TextDecoder = function () {};
    g.TextDecoder.prototype.decode = function (buf) {
      var b = buf instanceof Uint8Array ? buf : new Uint8Array(buf || []);
      var s = '';
      for (var i = 0; i < b.length;) {
        var c = b[i++];
        if (c >= 0xf0) c = ((c & 7) << 18) | ((b[i++] & 63) << 12) | ((b[i++] & 63) << 6) | (b[i++] & 63);
        else if (c >= 0xe0) c = ((c & 15) << 12) | ((b[i++] & 63) << 6) | (b[i++] & 63);
        else if (c >= 0xc0) c = ((c & 31) << 6) | (b[i++] & 63);
        s += String.fromCodePoint(c);
      }
      return s;
    };
  }
  var A = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  if (!g.btoa) {
    g.btoa = function (bin) {
      var out = '';
      for (var i = 0; i < bin.length; i += 3) {
        var a = bin.charCodeAt(i), b = bin.charCodeAt(i + 1), c = bin.charCodeAt(i + 2);
        var n = (a << 16) | ((b || 0) << 8) | (c || 0);
        out += A[(n >> 18) & 63] + A[(n >> 12) & 63] + (i + 1 < bin.length ? A[(n >> 6) & 63] : '=') + (i + 2 < bin.length ? A[n & 63] : '=');
      }
      return out;
    };
  }
  if (!g.atob) {
    g.atob = function (s) {
      s = String(s).replace(/[^A-Za-z0-9+/]/g, '');
      var out = '', bits = 0, val = 0;
      for (var i = 0; i < s.length; i++) {
        val = (val << 6) | A.indexOf(s[i]);
        bits += 6;
        if (bits >= 8) { bits -= 8; out += String.fromCharCode((val >> bits) & 255); }
      }
      return out;
    };
  }
}

var LC8_BIZ = {
  business_name: 'Lucky Catalog 8',
  owner: 'Brent Layson',
  phone: '929-549-4455',
  location: 'Brooklyn, NY',
  email: 'luckycatalog8@gmail.com',
  default_payment_terms: 'Due on receipt',
  default_payment_instructions: ''
};

// one page set-up shared by every branded document: fonts, drawing helpers and the header.
function lc8Kit_(jsPDF, assets, biz) {
  var k = { BIZ: biz || LC8_BIZ, INCH: 72, W: 612, H: 792, INK: '#111111', GREY: '#6b6b6b', RULE: '#d6d6d6', REG: 'LC-Reg', BOLD: 'LC-Bold' };
  var doc = new jsPDF({ unit: 'pt', format: 'letter', compress: true });
  doc.addFileToVFS('DejaVuSans.ttf', assets.regular);
  doc.addFont('DejaVuSans.ttf', 'LC-Reg', 'normal');
  doc.addFileToVFS('DejaVuSans-Bold.ttf', assets.bold);
  doc.addFont('DejaVuSans-Bold.ttf', 'LC-Bold', 'normal');
  k.doc = doc;
  // reportlab measures from the bottom of the page; jsPDF from the top
  k.Y = function (y) { return k.H - y; };
  k.font = function (f, size) { doc.setFont(f, 'normal'); doc.setFontSize(size); };
  k.width = function (t, f, size) { k.font(f, size); return doc.getTextWidth(String(t)); };
  k.fill = function (c) { doc.setTextColor(c); };
  k.stroke = function (c, w) { doc.setDrawColor(c); doc.setLineWidth(w); };
  k.draw = function (x, y, t) { doc.text(String(t), x, k.Y(y), { baseline: 'alphabetic' }); };
  k.drawRight = function (x, y, t, f, size) { k.draw(x - k.width(t, f, size), y, t); };
  k.drawCentre = function (x, y, t, f, size) { k.draw(x - k.width(t, f, size) / 2, y, t); };
  k.line = function (x1, y1, x2, y2) { doc.line(x1, k.Y(y1), x2, k.Y(y2)); };
  k.money = function (x) {
    var n = Math.round(Number(x) * 100) / 100;
    var parts = Math.abs(n).toFixed(2).split('.');
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    return (n < 0 ? '-' : '') + '$' + parts.join('.');
  };
  var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  k.niceDate = function (s) {
    if (!s) return '';
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
    return m ? MONTHS[Number(m[2]) - 1] + ' ' + Number(m[3]) + ', ' + m[1] : String(s);
  };
  k.spaced = function (text, x, y, f, size, spacing, center) {
    var chars = String(text).split('');
    var w = 0;
    chars.forEach(function (ch) { w += k.width(ch, f, size); });
    w += spacing * (chars.length - 1);
    if (center) x = x - w / 2;
    k.font(f, size);
    chars.forEach(function (ch) {
      k.draw(x, y, ch);
      x += k.width(ch, f, size) + spacing;
    });
  };
  k.wrap = function (text, f, size, maxW) {
    var lines = [];
    String(text).split('\n').forEach(function (para) {
      var words = para.split(/\s+/).filter(function (w) { return w; });
      var cur = '';
      words.forEach(function (w) {
        var t = (cur + ' ' + w).trim();
        if (k.width(t, f, size) <= maxW) cur = t;
        else {
          if (cur) lines.push(cur);
          cur = w;
        }
      });
      lines.push(cur);
    });
    return lines;
  };
  // header: mascot centered, business name, contact line, rule. returns the rule's y (make_doc.py header()).
  k.header = function (mascot) {
    var W = k.W, INCH = k.INCH;
    var src = 'data:image/png;base64,' + mascot;
    var mp = doc.getImageProperties(src);
    var mh = 1.35 * INCH;
    var mw = mh * mp.width / mp.height;
    var top = k.H - 0.55 * INCH;
    doc.addImage(src, 'PNG', (W - mw) / 2, k.Y(top), mw, mh, mascot === assets.mascot ? 'mascot' : 'mascot2', 'SLOW');
    var y = top - mh - 0.32 * INCH;
    k.fill(k.INK);
    k.spaced(k.BIZ.business_name.toUpperCase(), W / 2, y, k.BOLD, 17, 3.2, true);
    y -= 0.27 * INCH;
    k.fill(k.GREY);
    var contact = [k.BIZ.owner, k.BIZ.phone, k.BIZ.location, k.BIZ.email].filter(function (v) { return v; }).join('  \u00b7  ');
    k.font(k.REG, 9);
    k.drawCentre(W / 2, y, contact, k.REG, 9);
    y -= 0.25 * INCH;
    k.stroke(k.INK, 1.4);
    k.line(0.75 * INCH, y, W - 0.75 * INCH, y);
    return y;
  };
  return k;
}

function lc8DocPdf_(jsPDF, assets, spec, biz) {
  var k = lc8Kit_(jsPDF, assets, biz);
  var BIZ = k.BIZ, INCH = k.INCH, W = k.W, H = k.H, INK = k.INK, GREY = k.GREY, RULE = k.RULE, REG = k.REG, BOLD = k.BOLD, doc = k.doc;
  var Y = k.Y, font = k.font, width = k.width, fill = k.fill, stroke = k.stroke, draw = k.draw, drawRight = k.drawRight, drawCentre = k.drawCentre,
    line = k.line, money = k.money, niceDate = k.niceDate, spaced = k.spaced, wrap = k.wrap;
  var TITLES = { invoice: 'INVOICE', quote: 'QUOTE', receipt: 'RECEIPT' };
  var kind = String(spec.type || '').toLowerCase();
  if (!TITLES[kind]) throw new Error('type must be invoice, quote or receipt');
  doc.setProperties({ title: TITLES[kind].charAt(0) + TITLES[kind].slice(1).toLowerCase() + ' ' + spec.number + ' - ' + BIZ.business_name, author: BIZ.owner });

  var L = 0.75 * INCH, R = W - 0.75 * INCH;
  var y = k.header(assets.mascot) - 0.5 * INCH;

  // title + meta
  fill(INK);
  spaced(TITLES[kind], L, y, BOLD, 24, 2.5);
  var meta = [['No.', spec.number], ['Date', niceDate(spec.date)]];
  if (kind === 'quote' && spec.valid_until) meta.push(['Valid until', niceDate(spec.valid_until)]);
  if (kind === 'receipt' && spec.invoice_ref) meta.push([spec.ref_label || 'For invoice', spec.invoice_ref]);
  var my = y + 0.12 * INCH;
  meta.forEach(function (kv) {
    font(REG, 9); fill(GREY);
    draw(R - 2.6 * INCH, my, kv[0].toUpperCase());
    font(BOLD, 10); fill(INK);
    drawRight(R, my, kv[1], BOLD, 10);
    my -= 0.2 * INCH;
  });
  y = Math.min(y, my) - 0.4 * INCH;

  // client block
  var label = { invoice: 'BILL TO', quote: 'PREPARED FOR', receipt: 'RECEIVED FROM' }[kind];
  var JX = W / 2 + 0.3 * INCH;
  fill(GREY);
  spaced(label, L, y, REG, 8.5, 1.2);
  if (spec.job) spaced('JOB', JX, y, REG, 8.5, 1.2);
  y -= 0.22 * INCH;
  var jy = y;
  var cl = spec.client || {};
  font(BOLD, 11); fill(INK);
  draw(L, y, cl.name || '');
  [cl.address || '', cl.phone || '', cl.email || ''].forEach(function (ln) {
    if (!ln) return;
    wrap(ln, REG, 10, 3.2 * INCH).forEach(function (l) {
      y -= 0.18 * INCH;
      font(REG, 10);
      draw(L, y, l);
    });
  });
  if (spec.job) {
    wrap(spec.job, BOLD, 11, R - JX).forEach(function (l) {
      font(BOLD, 11);
      draw(JX, jy, l);
      jy -= 0.18 * INCH;
    });
    y = Math.min(y, jy + 0.18 * INCH);
  }
  y -= 0.5 * INCH;

  // items table
  stroke(INK, 1);
  line(L, y + 0.16 * INCH, R, y + 0.16 * INCH);
  fill(GREY);
  spaced('DESCRIPTION', L, y, REG, 8.5, 1.2);
  font(REG, 8.5);
  drawRight(R, y, 'AMOUNT', REG, 8.5);
  y -= 0.12 * INCH;
  stroke(RULE, 0.6);
  line(L, y, R, y);
  var total = 0;
  (spec.items || []).forEach(function (it) {
    var lines = wrap(it.description, REG, 10.5, 4.9 * INCH);
    y -= 0.26 * INCH;
    fill(INK); font(REG, 10.5);
    draw(L, y, lines[0]);
    font(BOLD, 10.5);
    drawRight(R, y, money(it.amount), BOLD, 10.5);
    font(REG, 10.5);
    lines.slice(1).forEach(function (l) {
      y -= 0.18 * INCH;
      draw(L, y, l);
    });
    y -= 0.14 * INCH;
    doc.setDrawColor(RULE);
    line(L, y, R, y);
    total += Number(it.amount) || 0;
  });

  y -= 0.38 * INCH;
  var tlabel = { invoice: 'TOTAL DUE', quote: 'QUOTE TOTAL', receipt: 'AMOUNT PAID' }[kind];
  fill(INK);
  spaced(tlabel, R - 3.0 * INCH, y, BOLD, 10, 1.5);
  font(BOLD, 16);
  drawRight(R, y - 0.02 * INCH, money(total), BOLD, 16);
  stroke(INK, 1.4);
  line(R - 3.0 * INCH, y - 0.16 * INCH, R, y - 0.16 * INCH);
  y -= 0.6 * INCH;

  // footer sections
  var sections = [];
  if (kind === 'invoice') {
    var terms = spec.payment_terms || BIZ.default_payment_terms;
    if (terms) sections.push(['PAYMENT TERMS', terms]);
    var instr = spec.payment_instructions || BIZ.default_payment_instructions;
    if (instr) sections.push(['HOW TO PAY', instr]);
  }
  if (kind === 'quote' && spec.scope_notes) sections.push(['SCOPE', spec.scope_notes]);
  if (kind === 'quote' && spec.deposit_note) sections.push([spec.deposit_title || 'DEPOSIT REQUIRED', spec.deposit_note]);
  if (kind === 'quote' && spec.deposit_note && spec.payment_instructions) sections.push(['HOW TO PAY THE DEPOSIT', spec.payment_instructions]);
  if (kind === 'receipt') {
    var paid = spec.paid_label || 'Paid in full';
    if (spec.paid_date) paid += ' on ' + niceDate(spec.paid_date);
    if (spec.payment_method) paid += ' by ' + spec.payment_method;
    sections.push(['PAYMENT', paid + '.']);
  }
  if (spec.notes) sections.push(['NOTES', spec.notes]);
  sections.forEach(function (s) {
    // a long scope carries on over the page instead of running off it
    var room = function (need) { if (y - need < 0.9 * INCH) { doc.addPage('letter'); y = H - 0.95 * INCH; } };
    room(0.4 * INCH);
    fill(GREY);
    spaced(s[0], L, y, REG, 8.5, 1.2);
    fill(INK);
    wrap(s[1], REG, 10, R - L).forEach(function (l) {
      room(0.18 * INCH);
      y -= 0.18 * INCH;
      font(REG, 10); fill(INK);
      draw(L, y, l);
    });
    y -= 0.34 * INCH;
  });

  // QR codes: pay an invoice or deposit, approve a quote, send client details
  // (spec.qr = one or a list of { modules: ['1010...', ...], title, text, link }; the code and the words beside it are one link)
  [].concat(spec.qr || []).filter(function (q) { return q && q.modules && q.modules.length; }).forEach(function (qr) {
    var mods = qr.modules, n = mods.length, size = 0.95 * INCH, cell = size / n;
    var top = y + 0.1 * INCH;
    // short of room: next page, never over the text above
    if (top - size < 0.85 * INCH) { doc.addPage('letter'); top = H - 0.75 * INCH; }
    fill(INK);
    mods.forEach(function (row, r) {
      for (var c = 0; c < n; c++) if (row.charAt(c) === '1') doc.rect(L + c * cell, k.Y(top - r * cell), cell + 0.05, cell + 0.05, 'F');
    });
    var tx = L + size + 0.22 * INCH, ty = top - 0.16 * INCH;
    fill(GREY);
    spaced(qr.title || 'CLIENT DETAILS', tx, ty, REG, 8.5, 1.2);
    fill(INK);
    wrap(qr.text || '', REG, 10, R - tx).forEach(function (l) { ty -= 0.18 * INCH; font(REG, 10); draw(tx, ty, l); });
    if (qr.link) {
      // people on a screen need to see it's a link, not only something to scan
      var tap = 'Click or tap here';
      ty -= 0.21 * INCH;
      font(BOLD, 10); draw(tx, ty, tap);
      doc.rect(tx, k.Y(ty - 2), doc.getTextWidth(tap), 0.8, 'F');
    }
    if (qr.link) doc.link(L, k.Y(top), R - L, size, { url: qr.link });
    y = top - size - 0.3 * INCH;
  });

  fill(GREY); font(REG, 9);
  drawCentre(W / 2, 0.6 * INCH, 'Thank you.', REG, 9);

  // material receipt photos (invoice only), one per page
  if (kind === 'invoice') {
    (assets.photos || []).forEach(function (p, i) {
      doc.addPage('letter');
      var src = 'data:image/' + p.format.toLowerCase() + ';base64,' + p.data;
      var ip = doc.getImageProperties(src);
      var maxw = W - 1.5 * INCH, maxh = H - 1.8 * INCH;
      var s = Math.min(maxw / ip.width, maxh / ip.height);
      fill(GREY); font(REG, 9);
      draw(L, H - 0.6 * INCH, 'Material receipt \u2014 ' + spec.number);
      doc.addImage(src, p.format, (W - ip.width * s) / 2, Y(H - 0.85 * INCH), ip.width * s, ip.height * s, 'photo' + i, 'SLOW');
    });
  }

  return new Uint8Array(doc.output('arraybuffer'));
}

/**
 * The signed record of a quote approved on the approval page (Code.gs finishApproval_).
 *   s: { number, date, content: { quote, client, job, price, deposit, scope, check, terms, pdf, drawing }, name, when, print }
 */
function lc8ApprovalPdf_(jsPDF, assets, s, biz) {
  var k = lc8Kit_(jsPDF, assets, biz), doc = k.doc, INCH = k.INCH, REG = k.REG, BOLD = k.BOLD, c = s.content;
  var L = 0.75 * INCH, R = k.W - 0.75 * INCH, MID = k.W / 2 + 0.3 * INCH;
  doc.setProperties({ title: 'Signed approval ' + s.number + ' - ' + k.BIZ.business_name, author: k.BIZ.owner });
  var y = k.header(assets.mascot) - 0.5 * INCH;
  var room = function (need) { if (y - need < 0.8 * INCH) { doc.addPage('letter'); y = k.H - 0.95 * INCH; } };
  var label = function (t, x) { k.fill(k.GREY); k.spaced(t, x, y, REG, 8.5, 1.2); };
  k.fill(k.INK);
  k.spaced('APPROVAL', L, y, BOLD, 24, 2.5);
  var my = y + 0.12 * INCH;
  [['No.', s.number], ['Quote', c.quote], ['Signed', k.niceDate(s.date)]].forEach(function (kv) {
    k.font(REG, 9); k.fill(k.GREY);
    k.draw(R - 2.6 * INCH, my, kv[0].toUpperCase());
    k.fill(k.INK); k.font(BOLD, 10);
    k.drawRight(R, my, kv[1], BOLD, 10);
    my -= 0.2 * INCH;
  });
  y = my - 0.2 * INCH;
  label('CLIENT', L); label('JOB', MID);
  y -= 0.2 * INCH;
  var a = k.wrap(c.client, BOLD, 11, MID - L - 12), b = k.wrap(c.job, BOLD, 11, R - MID);
  k.fill(k.INK); k.font(BOLD, 11);
  for (var i = 0; i < Math.max(a.length, b.length); i++) {
    if (i) y -= 0.18 * INCH;
    if (a[i]) k.draw(L, y, a[i]);
    if (b[i]) k.draw(MID, y, b[i]);
  }
  y -= 0.36 * INCH;
  var section = function (t, text) {
    room(0.4 * INCH);
    label(t, L);
    k.wrap(text, REG, 10, R - L).forEach(function (l) {
      room(0.18 * INCH);
      y -= 0.18 * INCH;
      k.fill(k.INK); k.font(REG, 10);
      k.draw(L, y, l);
    });
    y -= 0.3 * INCH;
  };
  section('SCOPE APPROVED', c.scope);
  section('PRICE APPROVED', k.money(c.price) + ' total.' + (!(c.deposit > 0) ? '' : c.deposit >= c.price ? ' Payment in full required.' : ' Deposit required: ' + k.money(c.deposit) + '. It comes off the final invoice.'));
  section('WHAT THEY AGREED TO', 'Checked: "' + c.check + '"\n"' + c.terms + '"');
  room(1.9 * INCH);
  k.stroke(k.INK, 1.4);
  k.line(L, y + 0.08 * INCH, R, y + 0.08 * INCH);
  y -= 0.16 * INCH;
  label('SIGNED BY', L); label('WHEN', MID);
  y -= 0.24 * INCH;
  k.fill(k.INK);
  var size = 14;
  while (size > 8 && k.width(s.name, BOLD, size) > MID - L - 12) size -= 0.5;
  k.font(BOLD, size); k.draw(L, y, s.name);
  var when = k.wrap(s.when, BOLD, 10, R - MID);
  when.forEach(function (l, i) { if (i) y -= 0.17 * INCH; k.font(BOLD, 10); k.draw(MID, y, l); });
  y -= 0.18 * INCH;
  k.fill(k.GREY); k.font(REG, 8.5);
  k.draw(L, y, 'Signed electronically by typing their name.');
  y -= 0.32 * INCH;
  label('FINGERPRINTS (SHA-256)', L);
  [['Approval', s.print], ['Quote', c.pdf], ['Drawing', c.drawing]].forEach(function (f) {
    if (!f[1]) return;
    y -= 0.17 * INCH;
    k.fill(k.INK); k.font(REG, 8);
    k.draw(L, y, f[0]); k.draw(L + 0.75 * INCH, y, f[1]);
  });
  y -= 0.18 * INCH;
  k.font(REG, 8.5); k.fill(k.GREY);
  k.draw(L, y, 'Codes made from the exact files that were approved. A changed file won\'t match its code.');
  k.drawCentre(k.W / 2, 0.5 * INCH, 'Thank you.', REG, 9);
  return new Uint8Array(doc.output('arraybuffer'));
}

/**
 * Private job file (make_job_file.py): cover with the striped "private" mascot and stat tiles, then hours by
 * task, documents (each number links to its PDF), material receipts, the time log by day and receipt photos.
 *   assets: as above plus privateMascot (base64 PNG, the star with yellow construction stripes)
 *   j: job, client, client_email, client_address, client_phone, price, status, completed, notes, day_rate (default 600), made,
 *      log [{date, task, hours}], receipts [{date, vendor, amount, add_to_invoice, notes, photo: {data, format}}],
 *      documents [{number, type, date, amount, related, link}]
 */
function lc8JobFilePdf_(jsPDF, assets, j, biz) {
  var k = lc8Kit_(jsPDF, assets, biz);
  var doc = k.doc, INCH = k.INCH, W = k.W, H = k.H, REG = k.REG, BOLD = k.BOLD;
  var L = 0.75 * INCH, R = W - 0.75 * INCH;
  var hrs = function (x) { return (Math.round(x * 10) / 10).toFixed(1).replace(/\B(?=(\d{3})+(?!\d))/g, ',') + ' h'; };
  var cut = function (t, f, size, maxW) {
    t = String(t == null ? '' : t);
    if (k.width(t, f, size) <= maxW) return t;
    while (t.length > 1 && k.width(t + '\u2026', f, size) > maxW) t = t.slice(0, -1);
    return t + '\u2026';
  };
  doc.setProperties({ title: 'Job file - ' + j.job, author: k.BIZ.owner });

  // ---- cover ----
  var y = k.header(assets.privateMascot || assets.mascot) - 0.55 * INCH;
  // the yellow bar says "private" at a glance, like the stripes on the mascot
  doc.setFillColor('#FFC400');
  doc.rect(W / 2 - 1.1 * INCH, k.Y(y + 0.14 * INCH), 2.2 * INCH, 0.24 * INCH, 'F');
  k.fill(k.INK);
  k.spaced('PRIVATE JOB FILE', W / 2, y - 0.01 * INCH, BOLD, 9, 2, true);
  y -= 0.42 * INCH;
  k.fill(k.INK);
  k.wrap(j.job, BOLD, 22, R - L).forEach(function (l, i) {
    if (i) y -= 0.32 * INCH;
    k.font(BOLD, 22);
    k.drawCentre(W / 2, y, l, BOLD, 22);
  });
  y -= 0.28 * INCH;
  k.fill(k.GREY);
  var sub = [j.client, j.status, k.niceDate(j.completed)].filter(function (v) { return v; }).join('  \u00b7  ');
  k.font(REG, 10.5);
  k.drawCentre(W / 2, y, sub, REG, 10.5);
  y -= 0.2 * INCH;
  [j.client_address, j.client_phone, j.client_email].forEach(function (ln) {
    if (!ln) return;
    y -= 0.02 * INCH;
    k.drawCentre(W / 2, y, ln, REG, 10.5);
    y -= 0.18 * INCH;
  });

  var log = j.log || [];
  var receipts = j.receipts || [];
  var totalH = log.reduce(function (a, r) { return a + (Number(r.hours) || 0); }, 0);
  var price = Number(j.price) || 0;
  var mat = receipts.reduce(function (a, r) { return a + (Number(r.amount) || 0); }, 0);
  var dayRate = Number(j.day_rate) || 600;
  var baseHr = dayRate / 8;
  var eff = totalH ? price / totalH : null;
  var netEff = totalH ? (price - mat) / totalH : null;
  var vs = netEff !== null ? Math.round((netEff / baseHr - 1) * 100) : null;
  var trips = j.miles || [];
  var miles = trips.reduce(function (a, r) { return a + (Number(r.miles) || 0); }, 0);
  var dash = '\u2014';
  // money, then time, then how it compares: profit is price minus materials; effective day rate = $/hr after materials x 8
  var tiles = [['PRICE', k.money(price)], ['MATERIALS', k.money(mat)], ['PROFIT', k.money(price - mat)],
    ['HOURS', hrs(totalH)], ['$/HR AFTER MAT.', netEff !== null ? k.money(netEff) : dash], ['EFFECTIVE DAY RATE', netEff !== null ? k.money(netEff * 8) : dash],
    ['VS DAY RATE', vs !== null ? (vs >= 0 ? '+' : '') + vs + '%' : dash], ['$/HR BEFORE MAT.', eff !== null ? k.money(eff) : dash],
    ['MILES', (Math.round(miles * 10) / 10) + ' mi']];
  y -= 0.55 * INCH;
  var tw = (R - L) / 3;
  tiles.forEach(function (t, i) {
    var x = L + (i % 3) * tw, ty = y - Math.floor(i / 3) * 0.95 * INCH;
    k.stroke(k.RULE, 0.8);
    doc.rect(x + 4, k.Y(ty + 0.14 * INCH), tw - 8, 0.82 * INCH, 'S');
    k.fill(k.GREY);
    k.spaced(t[0], x + 14, ty - 0.05 * INCH, REG, 8, 1.1);
    k.fill(k.INK);
    k.font(BOLD, 17);
    k.draw(x + 14, ty - 0.45 * INCH, t[1]);
  });
  y -= 3.0 * INCH;
  k.fill(k.GREY); k.font(REG, 8.5);
  k.draw(L, y, 'Day rate baseline: ' + k.money(dayRate) + '/day = ' + k.money(baseHr) + '/hr (8-hour day). Profit = price \u2212 materials.');
  y -= 0.16 * INCH;
  k.draw(L, y, '$/hr after materials = profit \u00f7 hours; effective day rate = that \u00d7 8. Price includes change orders.');
  if (j.notes) {
    y -= 0.3 * INCH;
    k.fill(k.INK);
    k.wrap('Notes: ' + j.notes, REG, 9.5, R - L).forEach(function (l) { k.font(REG, 9.5); k.draw(L, y, l); y -= 0.16 * INCH; });
  }
  k.fill(k.GREY); k.font(REG, 8);
  k.drawCentre(W / 2, 0.55 * INCH, 'Private record \u2014 contains hours and rates. Not for clients.' + (j.made ? '  Made ' + j.made + '.' : ''), REG, 8);

  // ---- detail pages ----
  var p = { y: 0 };
  var newPage = function () {
    doc.addPage('letter');
    doc.setFillColor('#FFC400');
    doc.rect(0, 0, W, 0.16 * INCH, 'F');
    k.fill(k.GREY); k.font(REG, 8.5);
    k.draw(L, H - 0.55 * INCH, cut(k.BIZ.business_name.toUpperCase() + '  \u00b7  JOB FILE  \u00b7  ' + j.job, REG, 8.5, R - L - 2.2 * INCH));
    k.drawRight(R, H - 0.55 * INCH, 'PRIVATE \u2014 NOT FOR CLIENTS', REG, 8.5);
    p.y = H - 0.95 * INCH;
  };
  var need = function (h) { if (p.y - h < 0.8 * INCH) newPage(); };
  var section = function (name) {
    need(0.9 * INCH);
    p.y -= 0.15 * INCH;
    k.fill(k.INK);
    k.spaced(name, L, p.y, BOLD, 10.5, 1.6);
    p.y -= 0.1 * INCH;
    k.stroke(k.INK, 1);
    k.line(L, p.y, R, p.y);
    p.y -= 0.24 * INCH;
  };
  var plain = function (t) { k.fill(k.INK); k.font(REG, 9.5); k.draw(L, p.y, t); p.y -= 0.35 * INCH; };
  // rows: arrays of cells; a cell may be { text, link }. a row whose first cell starts with __ is bold.
  var table = function (cols, rows, widths, align) {
    var xs = [L];
    widths.slice(0, -1).forEach(function (w) { xs.push(xs[xs.length - 1] + w * INCH); });
    var drawRow = function (vals, f, color) {
      vals.forEach(function (v, i) {
        var text = v && typeof v === 'object' ? v.text : String(v == null ? '' : v);
        var w = widths[i] * INCH - 6;
        k.font(f, 9.5); k.fill(color);
        text = cut(text, f, 9.5, w);
        var x = align[i] === 'r' ? xs[i] + widths[i] * INCH - 4 - k.width(text, f, 9.5) : xs[i];
        if (v && typeof v === 'object' && v.link) {
          k.fill('#1a4fa0');
          doc.textWithLink(text, x, k.Y(p.y), { url: v.link, baseline: 'alphabetic' });
        } else k.draw(x, p.y, text);
      });
    };
    need(0.5 * INCH);
    drawRow(cols, REG, k.GREY);
    p.y -= 0.22 * INCH;
    rows.forEach(function (r) {
      need(0.3 * INCH);
      var bold = String(r[0]).indexOf('__') === 0;
      var vals = [typeof r[0] === 'string' ? r[0].replace(/^_+/, '') : r[0]].concat(r.slice(1));
      drawRow(vals, bold ? BOLD : REG, k.INK);
      p.y -= 0.08 * INCH;
      k.stroke(k.RULE, 0.5);
      k.line(L, p.y, R, p.y);
      p.y -= 0.17 * INCH;
    });
    p.y -= 0.15 * INCH;
  };
  newPage();

  // hours by task
  var ORDER = ['Design', 'Prep', 'Fab', 'Finishing', 'Install', 'Drive', 'Material Run'];
  var byTask = {};
  log.forEach(function (r) { byTask[r.task] = (byTask[r.task] || 0) + (Number(r.hours) || 0); });
  var taskNames = ORDER.filter(function (t) { return byTask[t] > 0; })
    .concat(Object.keys(byTask).filter(function (t) { return ORDER.indexOf(t) < 0 && byTask[t] > 0; }));
  section('HOURS BY TASK');
  if (taskNames.length) {
    var mx = Math.max.apply(null, taskNames.map(function (t) { return byTask[t]; }));
    taskNames.forEach(function (t) {
      need(0.3 * INCH);
      k.fill(k.INK); k.font(REG, 9.5);
      k.draw(L, p.y, cut(t, REG, 9.5, 1.25 * INCH));
      doc.setFillColor(k.INK);
      doc.rect(L + 1.3 * INCH, k.Y(p.y - 1) - 9, 4.2 * INCH * byTask[t] / mx, 9, 'F');
      k.drawRight(R, p.y, hrs(byTask[t]) + '  (' + Math.round(byTask[t] / totalH * 100) + '%)', BOLD, 9.5);
      p.y -= 0.27 * INCH;
    });
    p.y -= 0.1 * INCH;
  } else plain('No hours logged.');

  // documents
  section('DOCUMENTS');
  var docs = (j.documents || []).slice().sort(function (a, b) { return (String(a.date) + a.number).localeCompare(String(b.date) + b.number); });
  if (docs.length) {
    table(['NUMBER', 'TYPE', 'DATE', 'RELATED TO', 'AMOUNT'],
      docs.map(function (d) { return [d.link ? { text: d.number, link: d.link } : d.number, d.type, k.niceDate(d.date), d.related || '', d.amount === '' ? '' : k.money(d.amount || 0)]; }),
      [1.5, 1.4, 1.6, 1.4, 1.1], ['l', 'l', 'l', 'l', 'r']);
  } else plain('No documents yet.');

  // material receipts
  section('MATERIAL RECEIPTS');
  if (receipts.length) {
    var rrows = receipts.map(function (r) { return [k.niceDate(r.date), r.vendor || '', r.add_to_invoice ? 'Yes' : 'No', r.notes || '', k.money(r.amount || 0)]; });
    rrows.push(['__Total', '', '', '', k.money(mat)]);
    table(['DATE', 'VENDOR', 'ON INVOICE', 'NOTES', 'AMOUNT'], rrows, [1.6, 1.6, 0.9, 1.7, 1.2], ['l', 'l', 'l', 'l', 'r']);
  } else plain('No material receipts.');

  // time log by day
  section('TIME LOG');
  if (log.length) {
    var days = {}, order = [];
    log.slice().sort(function (a, b) { return String(a.date).localeCompare(String(b.date)); }).forEach(function (r) {
      if (!days[r.date]) { days[r.date] = {}; days[r.date].__keys = []; order.push(r.date); }
      if (!(r.task in days[r.date])) { days[r.date][r.task] = 0; days[r.date].__keys.push(r.task); }
      days[r.date][r.task] += Number(r.hours) || 0;
    });
    var trows = order.map(function (d) {
      var t = days[d], sum = 0;
      var txt = t.__keys.map(function (n) { sum += t[n]; return n + ' ' + t[n].toFixed(1); }).join(', ');
      return [k.niceDate(d), txt, hrs(sum)];
    });
    trows.push(['__Total', '', hrs(totalH)]);
    table(['DATE', 'TASKS', 'HOURS'], trows, [1.7, 3.9, 1.4], ['l', 'l', 'r']);
  } else plain('No time logged.');

  // trips logged on Jobo
  if (trips.length) {
    section('MILEAGE');
    var mrows = trips.map(function (r) { return [k.niceDate(r.date), r.notes || '', (Math.round((Number(r.miles) || 0) * 10) / 10) + ' mi']; });
    mrows.push(['__Total', '', (Math.round(miles * 10) / 10) + ' mi']);
    table(['DATE', 'NOTES', 'MILES'], mrows, [1.7, 3.9, 1.4], ['l', 'l', 'r']);
  }

  // receipt photos, one per page
  receipts.forEach(function (r, i) {
    if (!r.photo || !r.photo.data) return;
    doc.addPage('letter');
    var src = 'data:image/' + r.photo.format.toLowerCase() + ';base64,' + r.photo.data;
    var ip = doc.getImageProperties(src);
    var s = Math.min((W - 1.5 * INCH) / ip.width, (H - 1.8 * INCH) / ip.height);
    k.fill(k.GREY); k.font(REG, 9);
    k.draw(L, H - 0.6 * INCH, cut('Material receipt \u2014 ' + (r.vendor || '') + ' \u2014 ' + k.niceDate(r.date) + ' \u2014 ' + k.money(r.amount || 0), REG, 9, R - L));
    doc.addImage(src, r.photo.format, (W - ip.width * s) / 2, k.Y(H - 0.85 * INCH), ip.width * s, ip.height * s, 'rphoto' + i, 'SLOW');
  });

  return new Uint8Array(doc.output('arraybuffer'));
}

/**
 * A branded report (tax set-aside, year-end packet): header, title, a grid of tiles, notes, then tables.
 * r: { title, subtitle, kicker, tiles: [[label, value]], notes: [text], sections: [{ name, cols, widths (inches), align ('l'|'r'), rows, empty }], footer }
 * a row whose first cell starts with __ is bold.
 */
function lc8ReportPdf_(jsPDF, assets, r, biz) {
  var k = lc8Kit_(jsPDF, assets, biz);
  var doc = k.doc, INCH = k.INCH, W = k.W, H = k.H, REG = k.REG, BOLD = k.BOLD;
  var L = 0.75 * INCH, R = W - 0.75 * INCH;
  var cut = function (t, f, size, maxW) {
    t = String(t == null ? '' : t);
    if (k.width(t, f, size) <= maxW) return t;
    while (t.length > 1 && k.width(t + '\u2026', f, size) > maxW) t = t.slice(0, -1);
    return t + '\u2026';
  };
  doc.setProperties({ title: r.title + (r.subtitle ? ' - ' + r.subtitle : ''), author: k.BIZ.owner });

  var y = k.header(assets.mascot) - 0.55 * INCH;
  if (r.kicker) { k.fill(k.GREY); k.spaced(r.kicker, W / 2, y, BOLD, 9, 2, true); y -= 0.38 * INCH; }
  k.fill(k.INK);
  k.wrap(r.title, BOLD, 22, R - L).forEach(function (l, i) { if (i) y -= 0.32 * INCH; k.font(BOLD, 22); k.drawCentre(W / 2, y, l, BOLD, 22); });
  if (r.subtitle) { y -= 0.28 * INCH; k.fill(k.GREY); k.font(REG, 10.5); k.drawCentre(W / 2, y, r.subtitle, REG, 10.5); }

  var tiles = r.tiles || [];
  y -= 0.5 * INCH;
  var tw = (R - L) / 3;
  tiles.forEach(function (t, i) {
    var x = L + (i % 3) * tw, ty = y - Math.floor(i / 3) * 0.95 * INCH;
    k.stroke(k.RULE, 0.8);
    doc.rect(x + 4, k.Y(ty + 0.14 * INCH), tw - 8, 0.82 * INCH, 'S');
    k.fill(k.GREY);
    k.spaced(t[0], x + 14, ty - 0.05 * INCH, REG, 8, 1.1);
    k.fill(k.INK);
    var size = k.width(t[1], BOLD, 17) > tw - 30 ? 13 : 17;
    k.font(BOLD, size);
    k.draw(x + 14, ty - 0.45 * INCH, t[1]);
  });
  y -= Math.ceil(tiles.length / 3) * 0.95 * INCH + 0.05 * INCH;
  k.fill(k.GREY);
  (r.notes || []).forEach(function (n) {
    k.wrap(n, REG, 9, R - L).forEach(function (l) { k.font(REG, 9); k.draw(L, y, l); y -= 0.16 * INCH; });
    y -= 0.06 * INCH;
  });

  var p = { y: y - 0.2 * INCH };
  var footer = function () {
    if (!r.footer) return;
    k.fill(k.GREY); k.font(REG, 8);
    k.drawCentre(W / 2, 0.55 * INCH, cut(r.footer, REG, 8, R - L), REG, 8);
  };
  footer();
  var newPage = function () {
    doc.addPage('letter');
    k.fill(k.GREY); k.font(REG, 8.5);
    k.draw(L, H - 0.55 * INCH, cut(k.BIZ.business_name.toUpperCase() + '  \u00b7  ' + r.title.toUpperCase() + (r.subtitle ? '  \u00b7  ' + r.subtitle : ''), REG, 8.5, R - L));
    k.stroke(k.RULE, 0.8);
    k.line(L, H - 0.65 * INCH, R, H - 0.65 * INCH);
    p.y = H - 0.95 * INCH;
    footer();
  };
  var need = function (h) { if (p.y - h < 0.85 * INCH) newPage(); };
  (r.sections || []).forEach(function (s) {
    need(1.0 * INCH);
    p.y -= 0.15 * INCH;
    k.fill(k.INK);
    k.spaced(s.name, L, p.y, BOLD, 10.5, 1.6);
    p.y -= 0.1 * INCH;
    k.stroke(k.INK, 1);
    k.line(L, p.y, R, p.y);
    p.y -= 0.24 * INCH;
    if (!s.rows.length) { k.fill(k.GREY); k.font(REG, 9.5); k.draw(L, p.y, s.empty || 'None.'); p.y -= 0.35 * INCH; return; }
    var xs = [L];
    s.widths.slice(0, -1).forEach(function (w) { xs.push(xs[xs.length - 1] + w * INCH); });
    var drawRow = function (vals, f, color) {
      vals.forEach(function (v, i) {
        var w = s.widths[i] * INCH - 6;
        k.font(f, 9.5); k.fill(color);
        var text = cut(v, f, 9.5, w);
        var x = s.align[i] === 'r' ? xs[i] + s.widths[i] * INCH - 4 - k.width(text, f, 9.5) : xs[i];
        k.draw(x, p.y, text);
      });
    };
    drawRow(s.cols, REG, k.GREY);
    p.y -= 0.22 * INCH;
    s.rows.forEach(function (row) {
      if (p.y - 0.3 * INCH < 0.85 * INCH) { newPage(); drawRow(s.cols, REG, k.GREY); p.y -= 0.22 * INCH; }
      var bold = String(row[0]).indexOf('__') === 0;
      drawRow([String(row[0]).replace(/^_+/, '')].concat(row.slice(1)), bold ? BOLD : REG, k.INK);
      p.y -= 0.08 * INCH;
      k.stroke(k.RULE, 0.5);
      k.line(L, p.y, R, p.y);
      p.y -= 0.17 * INCH;
    });
    p.y -= 0.15 * INCH;
  });
  return new Uint8Array(doc.output('arraybuffer'));
}
