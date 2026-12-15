/* Shared helpers for the Laudora ticket site. */
(function () {
  var API = (window.LAUDORA_API || '').trim();

  function q(s, el) { return (el || document).querySelector(s); }
  function esc(v) { return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function rp(n) { return 'Rp ' + Math.round(+n || 0).toLocaleString('id-ID'); }
  function dateLong(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
    return m ? new Date(+m[1], m[2] - 1, +m[3]).toLocaleDateString('id-ID', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }) : (iso || '');
  }
  function when(t) { return new Date(t).toLocaleString('id-ID', { weekday: 'short', day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }); }

  function withTimeout(p, ms) {
    return Promise.race([p, new Promise(function (_, rej) { setTimeout(function () { rej(new Error('Koneksi lambat. Coba lagi.')); }, ms); })]);
  }
  function parse(r) { return r.json().then(function (d) { if (d && d.error) throw new Error(d.error); return d; }); }
  function apiGet(params) {
    if (!API) return Promise.reject(new Error('Situs tiket belum terhubung ke sistem.'));
    return withTimeout(fetch(API + '?' + new URLSearchParams(params)).then(parse), 30000);
  }
  function apiPost(body) {
    if (!API) return Promise.reject(new Error('Situs tiket belum terhubung ke sistem.'));
    // text/plain body keeps this a simple CORS request that Apps Script accepts.
    return withTimeout(fetch(API, { method: 'POST', body: JSON.stringify(body) }).then(parse), 45000);
  }

  /* Three lancet windows, coloured light falling to the left, paths converging. */
  function drawWindows(svg) {
    var W = 640, H = 760, glass = ['#2a37c9', '#c2335b', '#e2b443', '#7fa2ff', '#f6f1ff', '#3b4fe0', '#e2b443', '#c2335b', '#9ab8ff'];
    function lancet(x, w, top, bot) {
      return 'M' + x + ' ' + bot + ' V' + (top + w * 0.95) + ' Q' + x + ' ' + (top + w * 0.18) + ' ' + (x + w / 2) + ' ' + top +
        ' Q' + (x + w) + ' ' + (top + w * 0.18) + ' ' + (x + w) + ' ' + (top + w * 0.95) + ' V' + bot + ' Z';
    }
    var wins = [{ x: 146, w: 92, t: 210, b: 590 }, { x: 262, w: 128, t: 90, b: 590 }, { x: 414, w: 92, t: 210, b: 590 }];
    var s = '<defs>';
    [['r1', '#c2335b'], ['r2', '#2a37c9'], ['r3', '#e2b443']].forEach(function (g) {
      s += '<linearGradient id="' + g[0] + '" x1="1" y1="0" x2="0" y2="1"><stop offset="0" style="stop-color:' + g[1] + ';stop-opacity:var(--ray)"/><stop offset="1" style="stop-color:' + g[1] + ';stop-opacity:0"/></linearGradient>';
    });
    s += '<radialGradient id="pool" cx="50%" cy="50%" r="50%"><stop offset="0" stop-color="#e2b443" stop-opacity=".22"/><stop offset="1" stop-color="#e2b443" stop-opacity="0"/></radialGradient>';
    wins.forEach(function (w, i) { s += '<clipPath id="cw' + i + '"><path d="' + lancet(w.x + 7, w.w - 14, w.t + 9, w.b - 6) + '"/></clipPath>'; });
    s += '</defs>';
    // light falling to the lower left
    s += '<path d="M146 560 L262 590 L-40 760 L-260 760 Z" fill="url(#r1)"/>';
    s += '<path d="M262 520 L390 590 L80 760 L-150 760 Z" fill="url(#r2)"/>';
    s += '<path d="M414 560 L506 590 L250 760 L60 760 Z" fill="url(#r3)"/>';
    s += '<ellipse cx="170" cy="720" rx="260" ry="70" fill="url(#pool)"/>';
    wins.forEach(function (w, i) {
      s += '<path d="' + lancet(w.x, w.w, w.t, w.b) + '" fill="var(--bg)" stroke="var(--ink)" stroke-width="1.6"/>';
      s += '<path d="' + lancet(w.x + 7, w.w - 14, w.t + 9, w.b - 6) + '" fill="var(--lead)"/>';
      var g = '', cell = 18, cols = Math.ceil(w.w / cell) + 1, rows = Math.ceil((w.b - w.t) / cell) + 1;
      for (var r = 0; r < rows; r++) for (var c = 0; c < cols; c++) {
        var cx = w.x + c * cell + (r % 2 ? cell / 2 : 0), cy = w.t + r * cell;
        var col = glass[(r * 7 + c * 3 + i * 5 + ((r * c) % 4)) % glass.length];
        g += '<path d="M' + cx + ' ' + (cy - cell / 2 + 1.2) + ' L' + (cx + cell / 2 - 1.2) + ' ' + cy + ' L' + cx + ' ' + (cy + cell / 2 - 1.2) + ' L' + (cx - cell / 2 + 1.2) + ' ' + cy + ' Z" fill="' + col + '" opacity="' + (0.78 + ((r + c) % 3) * 0.1).toFixed(2) + '"/>';
      }
      s += '<g clip-path="url(#cw' + i + ')">' + g + '</g>';
      var cx0 = w.x + w.w / 2, cy0 = w.t + w.w * 0.62, rr = w.w * 0.26;
      s += '<circle cx="' + cx0 + '" cy="' + cy0 + '" r="' + rr + '" fill="var(--lead)" stroke="var(--bg)" stroke-width="3"/>';
      for (var k = 0; k < 6; k++) {
        var a = k * Math.PI / 3;
        s += '<circle cx="' + (cx0 + Math.cos(a) * rr * 0.55).toFixed(1) + '" cy="' + (cy0 + Math.sin(a) * rr * 0.55).toFixed(1) + '" r="' + (rr * 0.36).toFixed(1) + '" fill="' + glass[(k + i * 2) % glass.length] + '" stroke="var(--lead)" stroke-width="1.5"/>';
      }
      s += '<circle cx="' + cx0 + '" cy="' + cy0 + '" r="' + (rr * 0.24).toFixed(1) + '" fill="#fff8e1"/>';
      s += '<path d="M' + (w.x + 7) + ' ' + (w.t + (w.b - w.t) * 0.62) + ' H' + (w.x + w.w - 7) + '" stroke="var(--bg)" stroke-width="3"/>';
    });
    s += '<path d="M120 598 H532" stroke="var(--ink)" stroke-width="1.6"/>';
    // different paths, one call
    [[-20, 760], [90, 760], [326, 760], [520, 760], [660, 760]].forEach(function (p, i) {
      s += '<path d="M' + p[0] + ' ' + p[1] + ' C ' + p[0] + ' 690, ' + ((p[0] + 326) / 2) + ' 650, 326 604" fill="none" stroke="var(--ink)" stroke-opacity="' + (i === 2 ? .7 : .28) + '" stroke-width="1.2"' + (i % 2 ? ' stroke-dasharray="3 6"' : '') + '/>';
    });
    svg.setAttribute('viewBox', '0 0 ' + W + ' ' + H);
    svg.setAttribute('preserveAspectRatio', 'xMaxYMid meet');
    svg.innerHTML = s;
  }

  window.L = { API: API, q: q, esc: esc, rp: rp, dateLong: dateLong, when: when, apiGet: apiGet, apiPost: apiPost, drawWindows: drawWindows };
})();
