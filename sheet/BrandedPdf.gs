/**
 * Lucky Catalog 8 branded documents, drawn the same way as the lc8-documents skill's
 * make_doc.py (same page, fonts, sizes, spacing and positions), so an invoice made
 * from Jobo looks exactly like one Claude makes.
 *
 * lc8DocPdf_(jsPDF, assets, spec) -> Uint8Array of the PDF
 *   assets: { regular, bold, mascot } as base64 (DejaVu Sans, DejaVu Sans Bold, mascot PNG),
 *           photos: [{ data: base64, format: 'JPEG' | 'PNG' }] for invoice receipt pages
 *   spec:   same fields as make_doc.py: type, number, date (YYYY-MM-DD), client {name, email, address},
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

function lc8DocPdf_(jsPDF, assets, spec, biz) {
  var BIZ = biz || LC8_BIZ;
  var INCH = 72;
  var W = 612, H = 792; // letter
  var INK = '#111111', GREY = '#6b6b6b', RULE = '#d6d6d6';
  var TITLES = { invoice: 'INVOICE', quote: 'QUOTE', receipt: 'RECEIPT' };
  var kind = String(spec.type || '').toLowerCase();
  if (!TITLES[kind]) throw new Error('type must be invoice, quote or receipt');

  var doc = new jsPDF({ unit: 'pt', format: 'letter', compress: true });
  doc.addFileToVFS('DejaVuSans.ttf', assets.regular);
  doc.addFont('DejaVuSans.ttf', 'LC-Reg', 'normal');
  doc.addFileToVFS('DejaVuSans-Bold.ttf', assets.bold);
  doc.addFont('DejaVuSans-Bold.ttf', 'LC-Bold', 'normal');
  var REG = 'LC-Reg', BOLD = 'LC-Bold';
  doc.setProperties({ title: TITLES[kind].charAt(0) + TITLES[kind].slice(1).toLowerCase() + ' ' + spec.number + ' - ' + BIZ.business_name, author: BIZ.owner });

  // reportlab measures from the bottom of the page; jsPDF from the top
  var Y = function (y) { return H - y; };
  var font = function (f, size) { doc.setFont(f, 'normal'); doc.setFontSize(size); };
  var width = function (t, f, size) { font(f, size); return doc.getTextWidth(t); };
  var fill = function (c) { doc.setTextColor(c); };
  var stroke = function (c, w) { doc.setDrawColor(c); doc.setLineWidth(w); };
  var draw = function (x, y, t) { doc.text(String(t), x, Y(y), { baseline: 'alphabetic' }); };
  var drawRight = function (x, y, t, f, size) { draw(x - width(t, f, size), y, t); };
  var drawCentre = function (x, y, t, f, size) { draw(x - width(t, f, size) / 2, y, t); };
  var line = function (x1, y1, x2, y2) { doc.line(x1, Y(y1), x2, Y(y2)); };

  var money = function (x) {
    var n = Math.round(Number(x) * 100) / 100;
    var parts = Math.abs(n).toFixed(2).split('.');
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    return (n < 0 ? '-' : '') + '$' + parts.join('.');
  };
  var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  var niceDate = function (s) {
    if (!s) return '';
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
    return m ? MONTHS[Number(m[2]) - 1] + ' ' + Number(m[3]) + ', ' + m[1] : String(s);
  };
  var spaced = function (text, x, y, f, size, spacing, center) {
    var chars = String(text).split('');
    var w = 0;
    chars.forEach(function (ch) { w += width(ch, f, size); });
    w += spacing * (chars.length - 1);
    if (center) x = x - w / 2;
    font(f, size);
    chars.forEach(function (ch) {
      draw(x, y, ch);
      x += width(ch, f, size) + spacing;
    });
  };
  var wrap = function (text, f, size, maxW) {
    var lines = [];
    String(text).split('\n').forEach(function (para) {
      var words = para.split(/\s+/).filter(function (w) { return w; });
      var cur = '';
      words.forEach(function (w) {
        var t = (cur + ' ' + w).trim();
        if (width(t, f, size) <= maxW) cur = t;
        else {
          if (cur) lines.push(cur);
          cur = w;
        }
      });
      lines.push(cur);
    });
    return lines;
  };

  var L = 0.75 * INCH, R = W - 0.75 * INCH;

  // header: mascot centered, business name, contact line, rule
  var mp = doc.getImageProperties('data:image/png;base64,' + assets.mascot);
  var mh = 1.35 * INCH;
  var mw = mh * mp.width / mp.height;
  var top = H - 0.55 * INCH;
  doc.addImage('data:image/png;base64,' + assets.mascot, 'PNG', (W - mw) / 2, Y(top), mw, mh, 'mascot', 'SLOW');
  var y = top - mh - 0.32 * INCH;
  fill(INK);
  spaced(BIZ.business_name.toUpperCase(), W / 2, y, BOLD, 17, 3.2, true);
  y -= 0.27 * INCH;
  fill(GREY);
  var contact = [BIZ.owner, BIZ.phone, BIZ.location, BIZ.email].filter(function (v) { return v; }).join('  \u00b7  ');
  font(REG, 9);
  drawCentre(W / 2, y, contact, REG, 9);
  y -= 0.25 * INCH;
  stroke(INK, 1.4);
  line(0.75 * INCH, y, W - 0.75 * INCH, y);
  y -= 0.5 * INCH;

  // title + meta
  fill(INK);
  spaced(TITLES[kind], L, y, BOLD, 24, 2.5);
  var meta = [['No.', spec.number], ['Date', niceDate(spec.date)]];
  if (kind === 'quote' && spec.valid_until) meta.push(['Valid until', niceDate(spec.valid_until)]);
  if (kind === 'receipt' && spec.invoice_ref) meta.push(['For invoice', spec.invoice_ref]);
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
  [cl.address || '', cl.email || ''].forEach(function (ln) {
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
  if (kind === 'receipt') {
    var paid = 'Paid in full';
    if (spec.paid_date) paid += ' on ' + niceDate(spec.paid_date);
    if (spec.payment_method) paid += ' by ' + spec.payment_method;
    sections.push(['PAYMENT', paid + '.']);
  }
  if (spec.notes) sections.push(['NOTES', spec.notes]);
  sections.forEach(function (s) {
    fill(GREY);
    spaced(s[0], L, y, REG, 8.5, 1.2);
    fill(INK);
    wrap(s[1], REG, 10, R - L).forEach(function (l) {
      y -= 0.18 * INCH;
      font(REG, 10);
      draw(L, y, l);
    });
    y -= 0.34 * INCH;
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
