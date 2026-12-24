'use strict';
/* PPT(.pptx) 를 원본 배치대로 그린다: 배경·테마 색·그림·도형·선·표·그룹·글자 서식 (보기 전용, 파일은 고치지 않는다).
   openPptx(ArrayBuffer) → { w, h, count, slide(i) → HTML, close() }   크기는 화면 px (가로 960 기준) */
const PPTX = (() => {
  const RID = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const e1 = s => String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const kid = (n, ...path) => { for (const p of path) { if (!n) return null; let f = null; for (let c = n.firstElementChild; c; c = c.nextElementSibling) if (c.localName === p) { f = c; break; } n = f; } return n || null; };
  const kids = (n, name) => { const a = []; if (n) for (let c = n.firstElementChild; c; c = c.nextElementSibling) if (!name || c.localName === name) a.push(c); return a; };
  const at = (n, a) => n ? n.getAttribute(a) : null;
  const num = (v, d) => { const x = parseFloat(v); return isFinite(x) ? x : d; };
  const r1 = v => Math.round(v * 100) / 100;
  const on = v => v === '1' || v === 'true' || v === 'on';

  /* ---- 색 ---- */
  const PRST = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', cyan: '00FFFF', magenta: 'FF00FF', dkBlue: '00008B', dkRed: '8B0000', dkGreen: '006400', ltGray: 'D3D3D3', dkGray: 'A9A9A9', navy: '000080', purple: '800080', lime: '00FF00', brown: 'A52A2A', pink: 'FFC0CB' };
  const hex = h => /^[0-9a-f]{6}$/i.test(h || '') ? [0, 2, 4].map(i => parseInt(h.substr(i, 2), 16)) : null;
  const toHsl = ([r, g, b]) => { r /= 255; g /= 255; b /= 255; const M = Math.max(r, g, b), m = Math.min(r, g, b), l = (M + m) / 2, d = M - m; if (!d) return [0, 0, l]; const s = d / (1 - Math.abs(2 * l - 1)); const h = M === r ? ((g - b) / d + 6) % 6 : M === g ? (b - r) / d + 2 : (r - g) / d + 4; return [h * 60, s, l]; };
  const toRgb = ([h, s, l]) => { const c = (1 - Math.abs(2 * l - 1)) * s, x = c * (1 - Math.abs(h / 60 % 2 - 1)), m = l - c / 2, k = Math.floor(h / 60) % 6; return [[c, x, 0], [x, c, 0], [0, c, x], [0, x, c], [x, 0, c], [c, 0, x]][k].map(v => Math.round((v + m) * 255)); };
  const cl = v => Math.max(0, Math.min(1, v));
  const css = c => !c ? 'none' : c.a >= 1 ? `rgb(${c.r.join(',')})` : `rgba(${c.r.join(',')},${r1(c.a)})`;
  function color(el, cx, ph) {
    let c = null;
    for (const n of kids(el)) if (/Clr$/.test(n.localName)) { c = n; break; }
    if (!c) return null;
    let rgb = null, a = 1; const v = at(c, 'val');
    if (c.localName === 'srgbClr') rgb = hex(v);
    else if (c.localName === 'sysClr') rgb = hex(at(c, 'lastClr')) || (v === 'window' ? [255, 255, 255] : [0, 0, 0]);
    else if (c.localName === 'prstClr') rgb = hex(PRST[v]) || [0, 0, 0];
    else if (c.localName === 'scrgbClr') rgb = ['r', 'g', 'b'].map(k => Math.round(255 * Math.pow(cl(num(at(c, k), 0) / 100000), 1 / 2.2)));
    else if (c.localName === 'schemeClr') { if (v === 'phClr') { if (!ph) return null; rgb = ph.r.slice(); a = ph.a; } else rgb = cx.scheme[cx.map[v] || v]; }
    if (!rgb) return null;
    for (const m of kids(c)) {
      const x = num(at(m, 'val'), 100000) / 100000; let h;
      switch (m.localName) {
        case 'alpha': a = x; break;
        case 'lumMod': h = toHsl(rgb); h[2] = cl(h[2] * x); rgb = toRgb(h); break;
        case 'lumOff': h = toHsl(rgb); h[2] = cl(h[2] + x); rgb = toRgb(h); break;
        case 'satMod': h = toHsl(rgb); h[1] = cl(h[1] * x); rgb = toRgb(h); break;
        case 'tint': rgb = rgb.map(q => Math.round(255 - (255 - q) * x)); break;
        case 'shade': rgb = rgb.map(q => Math.round(q * x)); break;
      }
    }
    return { r: rgb, a };
  }

  /* ---- 도형 모양 (가로 w, 세로 h 안의 경로) ---- */
  const poly = pts => 'M' + pts.map(p => r1(p[0]) + ' ' + r1(p[1])).join('L') + 'Z';
  function shapePath(t, w, h, adj) {
    const s = Math.min(w, h), A = (n, d) => (adj[n] !== undefined ? adj[n] : d) / 100000;
    const rr = (a, b, c, d) => `M${a} 0H${w - b}${b ? `A${b} ${b} 0 0 1 ${w} ${b}` : ''}V${h - c}${c ? `A${c} ${c} 0 0 1 ${w - c} ${h}` : ''}H${d}${d ? `A${d} ${d} 0 0 1 0 ${h - d}` : ''}V${a}${a ? `A${a} ${a} 0 0 1 ${a} 0` : ''}Z`;
    const ell = (cx, cy, rx, ry) => `M${cx - rx} ${cy}A${rx} ${ry} 0 1 1 ${cx + rx} ${cy}A${rx} ${ry} 0 1 1 ${cx - rx} ${cy}Z`;
    const star = (n, k) => { const p = []; for (let i = 0; i < n * 2; i++) { const g = Math.PI * i / n - Math.PI / 2, q = i % 2 ? k : 1; p.push([w / 2 + w / 2 * q * Math.cos(g), h / 2 + h / 2 * q * Math.sin(g)]); } return poly(p); };
    const ngon = (n, o) => { const p = []; for (let i = 0; i < n; i++) { const g = 2 * Math.PI * i / n + o; p.push([w / 2 + w / 2 * Math.cos(g), h / 2 + h / 2 * Math.sin(g)]); } return poly(p); };
    switch (t) {
      case 'ellipse': case 'flowChartConnector': return ell(w / 2, h / 2, w / 2, h / 2);
      case 'roundRect': case 'flowChartAlternateProcess': { const r = s * Math.min(.5, A('adj', 16667)); return rr(r, r, r, r); }
      case 'flowChartTerminator': { const r = s / 2; return rr(r, r, r, r); }
      case 'round1Rect': return rr(0, s * Math.min(.5, A('adj', 16667)), 0, 0);
      case 'round2SameRect': { const a = s * Math.min(.5, A('adj1', 16667)), b = s * Math.min(.5, A('adj2', 0)); return rr(a, a, b, b); }
      case 'round2DiagRect': { const a = s * Math.min(.5, A('adj1', 16667)), b = s * Math.min(.5, A('adj2', 0)); return rr(a, b, a, b); }
      case 'snip1Rect': { const a = s * A('adj', 16667); return poly([[0, 0], [w - a, 0], [w, a], [w, h], [0, h]]); }
      case 'snip2SameRect': { const a = s * A('adj1', 16667); return poly([[a, 0], [w - a, 0], [w, a], [w, h], [0, h], [0, a]]); }
      case 'triangle': case 'flowChartExtract': { const x = w * A('adj', 50000); return poly([[x, 0], [w, h], [0, h]]); }
      case 'flowChartMerge': return poly([[0, 0], [w, 0], [w / 2, h]]);
      case 'rtTriangle': return poly([[0, 0], [w, h], [0, h]]);
      case 'diamond': case 'flowChartDecision': return poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]);
      case 'parallelogram': case 'flowChartInputOutput': { const a = t === 'parallelogram' ? s * A('adj', 25000) : w / 5; return poly([[a, 0], [w, 0], [w - a, h], [0, h]]); }
      case 'trapezoid': { const a = s * A('adj', 25000); return poly([[a, 0], [w - a, 0], [w, h], [0, h]]); }
      case 'pentagon': return ngon(5, -Math.PI / 2);
      case 'hexagon': case 'flowChartPreparation': { const a = Math.min(w / 2, s * A('adj', 25000)); return poly([[a, 0], [w - a, 0], [w, h / 2], [w - a, h], [a, h], [0, h / 2]]); }
      case 'octagon': { const a = s * A('adj', 29289); return poly([[a, 0], [w - a, 0], [w, a], [w, h - a], [w - a, h], [a, h], [0, h - a], [0, a]]); }
      case 'star4': return star(4, .38); case 'star5': return star(5, .382); case 'star6': return star(6, .577); case 'star8': return star(8, .75);
      case 'irregularSeal1': case 'irregularSeal2': return star(12, .65);
      case 'homePlate': { const a = s * A('adj', 50000); return poly([[0, 0], [w - a, 0], [w, h / 2], [w - a, h], [0, h]]); }
      case 'chevron': { const a = s * A('adj', 50000); return poly([[0, 0], [w - a, 0], [w, h / 2], [w - a, h], [0, h], [a, h / 2]]); }
      case 'rightArrow': case 'leftArrow': case 'stripedRightArrow': case 'notchedRightArrow': {
        const y = h * (1 - Math.min(1, A('adj1', 50000))) / 2, a = Math.min(w, s * A('adj2', 50000)), x = w - a;
        if (t === 'leftArrow') return poly([[w, y], [a, y], [a, 0], [0, h / 2], [a, h], [a, h - y], [w, h - y]]);
        const q = s / 32, body = o => poly([[o, y], [x, y], [x, 0], [w, h / 2], [x, h], [x, h - y], [o, h - y]]);
        if (t === 'stripedRightArrow') return poly([[0, y], [q, y], [q, h - y], [0, h - y]]) + poly([[q * 2, y], [q * 4, y], [q * 4, h - y], [q * 2, h - y]]) + body(q * 5);
        return t === 'notchedRightArrow' ? poly([[0, y], [x, y], [x, 0], [w, h / 2], [x, h], [x, h - y], [0, h - y], [a * (h - 2 * y) / h, h / 2]]) : body(0);
      }
      case 'upArrow': case 'downArrow': { const x = w * (1 - Math.min(1, A('adj1', 50000))) / 2, a = Math.min(h, s * A('adj2', 50000)); return t === 'upArrow' ? poly([[x, h], [x, a], [0, a], [w / 2, 0], [w, a], [w - x, a], [w - x, h]]) : poly([[x, 0], [x, h - a], [0, h - a], [w / 2, h], [w, h - a], [w - x, h - a], [w - x, 0]]); }
      case 'leftRightArrow': { const y = h * (1 - Math.min(1, A('adj1', 50000))) / 2, a = Math.min(w / 2, s * A('adj2', 50000)); return poly([[0, h / 2], [a, 0], [a, y], [w - a, y], [w - a, 0], [w, h / 2], [w - a, h], [w - a, h - y], [a, h - y], [a, h]]); }
      case 'upDownArrow': { const x = w * (1 - Math.min(1, A('adj1', 50000))) / 2, a = Math.min(h / 2, s * A('adj2', 50000)); return poly([[w / 2, 0], [w, a], [w - x, a], [w - x, h - a], [w, h - a], [w / 2, h], [0, h - a], [x, h - a], [x, a], [0, a]]); }
      case 'bentArrow': { const th = s * A('adj1', 25000), hw = s * A('adj2', 25000), hl = s * A('adj3', 25000), r = Math.min(s * A('adj4', 43750), w - hl), y = hw - th / 2, q = Math.max(0, r - th); return `M0 ${h}V${y + r}A${r} ${r} 0 0 1 ${r} ${y}H${w - hl}V0L${w} ${hw}L${w - hl} ${hw * 2}V${y + th}H${r}A${q} ${q} 0 0 0 ${th} ${y + r}V${h}Z`; }
      case 'plus': case 'mathPlus': { const a = s * A(t === 'plus' ? 'adj' : 'adj9', t === 'plus' ? 25000 : 38000); return poly([[a, 0], [w - a, 0], [w - a, a], [w, a], [w, h - a], [w - a, h - a], [w - a, h], [a, h], [a, h - a], [0, h - a], [0, a], [a, a]]); }
      case 'donut': { const a = s * A('adj', 25000); return ell(w / 2, h / 2, w / 2, h / 2) + ell(w / 2, h / 2, w / 2 - a, h / 2 - a); }
      case 'frame': { const a = s * A('adj1', 12500); return `M0 0H${w}V${h}H0ZM${a} ${a}V${h - a}H${w - a}V${a}Z`; }
      case 'can': case 'flowChartMagneticDisk': { const a = t === 'can' ? s * A('adj', 25000) / 2 : h / 6; return `M0 ${a}A${w / 2} ${a} 0 0 1 ${w} ${a}V${h - a}A${w / 2} ${a} 0 0 1 0 ${h - a}ZM0 ${a}A${w / 2} ${a} 0 0 0 ${w} ${a}A${w / 2} ${a} 0 0 0 0 ${a}Z`; }
      case 'flowChartMagneticDrum': { const a = w / 6; return `M${a} 0H${w - a}A${a} ${h / 2} 0 0 1 ${w - a} ${h}H${a}A${a} ${h / 2} 0 0 1 ${a} 0ZM${w - a} 0A${a} ${h / 2} 0 0 0 ${w - a} ${h}A${a} ${h / 2} 0 0 0 ${w - a} 0Z`; }
      case 'flowChartDocument': return `M0 0H${w}V${h * .82}C${w * .5} ${h * .82} ${w * .5} ${h * 1.1} 0 ${h * .94}Z`;
      case 'flowChartPredefinedProcess': return `M0 0H${w}V${h}H0ZM${w / 8} 0V${h}M${w * 7 / 8} 0V${h}`;
      case 'cube': { const a = s * A('adj', 25000); return `M0 ${a}H${w - a}V${h}H0ZM0 ${a}L${a} 0H${w}L${w - a} ${a}ZM${w} 0V${h - a}L${w - a} ${h}V${a}Z`; }
      case 'foldedCorner': { const a = s * A('adj', 16667); return `M0 0H${w}V${h - a}L${w - a} ${h}H0ZM${w - a} ${h}V${h - a}H${w}`; }
      case 'wedgeRectCallout': case 'wedgeRoundRectCallout': case 'borderCallout1': {
        const px = w / 2 + w * A('adj1', -20833), py = h / 2 + h * A('adj2', 62500);
        if (t === 'borderCallout1') { const y1 = h * A('adj1', 18750), x1 = w * A('adj2', -8333), y2 = h * A('adj3', 112500), x2 = w * A('adj4', -38333); return `M0 0H${w}V${h}H0ZM${x1} ${y1}L${x2} ${y2}`; }
        const dx = px - w / 2, dy = py - h / 2, inX = px >= 0 && px <= w, inY = py >= 0 && py <= h; const p = [[0, 0], [w, 0], [w, h], [0, h]];
        if (inX && inY) return poly(p);
        const lo = 7 / 24, hi = 5 / 12;
        if (Math.abs(dy) * w >= Math.abs(dx) * h) { const a = dx < 0 ? [w / 6, w * hi] : [w * (1 - hi), w * 5 / 6]; if (dy > 0) p.splice(3, 0, [a[1], h], [px, py], [a[0], h]); else p.splice(1, 0, [a[0], 0], [px, py], [a[1], 0]); }
        else { const a = dy < 0 ? [h / 6, h * hi] : [h * (1 - hi), h * 5 / 6]; if (dx > 0) p.splice(2, 0, [w, a[0]], [px, py], [w, a[1]]); else p.push([0, a[1]], [px, py], [0, a[0]]); }
        return poly(p);
      }
      case 'wedgeEllipseCallout': { const px = w / 2 + w * A('adj1', -20833), py = h / 2 + h * A('adj2', 62500), g = Math.atan2((py - h / 2) / h, (px - w / 2) / w), P = q => [w / 2 + w / 2 * Math.cos(q), h / 2 + h / 2 * Math.sin(q)], a = P(g + .2), b = P(g - .2); return `M${a.join(' ')}A${w / 2} ${h / 2} 0 1 1 ${b.join(' ')}L${px} ${py}Z`; }
      case 'cloud': case 'cloudCallout': { const c = [[.22, .4, .2, .24], [.42, .24, .2, .22], [.68, .26, .2, .22], [.82, .5, .18, .24], [.66, .74, .22, .22], [.36, .76, .22, .22], [.16, .62, .15, .2]]; const n = 24, o = []; for (let i = 0; i < n * 4; i++) { const g = 2 * Math.PI * i / (n * 4); let k = 0; for (const [x, y, rx, ry] of c) for (let q = .3; q < .75; q += .01) { const ux = .5 + q * Math.cos(g), uy = .5 + q * Math.sin(g); if (((ux - x) / rx) ** 2 + ((uy - y) / ry) ** 2 <= 1 && q > k) k = q; } k = k || .4; o.push([w * (.5 + k * Math.cos(g)), h * (.5 + k * Math.sin(g))]); }
        let d = poly(o); if (t === 'cloudCallout') { const px = w / 2 + w * A('adj1', -20833), py = h / 2 + h * A('adj2', 62500); [[.55, .07], [.78, .05], [1, .03]].forEach(([k, r]) => { d += ell(w / 2 + (px - w / 2) * k, h / 2 + (py - h / 2) * k, s * r, s * r); }); } return d; }
      case 'arc': case 'pie': case 'chord': case 'blockArc': {
        const d1 = t === 'arc' ? [270, 0] : t === 'pie' ? [0, 270] : t === 'chord' ? [45, 270] : [180, 0], g = (n, d) => (adj[n] !== undefined ? adj[n] / 60000 : d) * Math.PI / 180, a = g('adj1', d1[0]), b = g('adj2', d1[1]);
        let sw = b - a; while (sw <= 0) sw += 2 * Math.PI; const P = (q, k) => `${r1(w / 2 + w / 2 * k * Math.cos(q))} ${r1(h / 2 + h / 2 * k * Math.sin(q))}`, big = sw > Math.PI ? 1 : 0;
        if (t === 'blockArc') { const k = 1 - 2 * A('adj3', 25000); return `M${P(a, 1)}A${w / 2} ${h / 2} 0 ${big} 1 ${P(b, 1)}L${P(b, k)}A${w / 2 * k} ${h / 2 * k} 0 ${big} 0 ${P(a, k)}Z`; }
        return `M${P(a, 1)}A${w / 2} ${h / 2} 0 ${big} 1 ${P(b, 1)}` + (t === 'arc' ? '' : t === 'pie' ? `L${w / 2} ${h / 2}Z` : 'Z');
      }
      case 'leftBracket': case 'rightBracket': { const r = Math.min(w, h / 2); return t === 'leftBracket' ? `M${w} 0Q0 0 0 ${r}V${h - r}Q0 ${h} ${w} ${h}` : `M0 0Q${w} 0 ${w} ${r}V${h - r}Q${w} ${h} 0 ${h}`; }
      case 'leftBrace': case 'rightBrace': { const q = Math.min(s * A('adj1', 8333), h / 4), m = h * A('adj2', 50000), x = v => t === 'leftBrace' ? w - v : v, c = w / 2; return `M${x(0)} 0Q${x(c)} 0 ${x(c)} ${q}V${m - q}Q${x(c)} ${m} ${x(w)} ${m}Q${x(c)} ${m} ${x(c)} ${m + q}V${h - q}Q${x(c)} ${h} ${x(0)} ${h}`; }
      case 'line': case 'straightConnector1': return `M0 0L${w} ${h}`;
      case 'bentConnector2': return `M0 0H${w}V${h}`;
      case 'bentConnector3': { const x = w * A('adj1', 50000); return `M0 0H${x}V${h}H${w}`; }
      case 'bentConnector4': { const x = w * A('adj1', 50000), y = h * A('adj2', 50000); return `M0 0H${x}V${y}H${w}V${h}`; }
      case 'bentConnector5': { const x = w * A('adj1', 50000), y = h * A('adj2', 50000), z = w * A('adj3', 50000); return `M0 0H${x}V${y}H${z}V${h}H${w}`; }
      case 'curvedConnector2': return `M0 0Q${w} 0 ${w} ${h}`;
      case 'curvedConnector3': { const x = w * A('adj1', 50000); return `M0 0C${x} 0 ${x} 0 ${x} ${h / 2}C${x} ${h} ${x} ${h} ${w} ${h}`; }
      default: return `M0 0H${w}V${h}H0Z`;
    }
  }
  const OPEN = /^(line|.*Connector\d|arc|leftBra.*|rightBra.*)$/;
  /* 자유형 */
  function custPath(cg, w, h) {
    const gd = { l: 0, t: 0, r: w, b: h, w, h, hc: w / 2, vc: h / 2 }; let out = '', open = false;
    for (const p of kids(kid(cg, 'pathLst'), 'path')) {
      const kx = w / (num(at(p, 'w'), 0) || w), ky = h / (num(at(p, 'h'), 0) || h); let cx = 0, cy = 0;
      const V = v => gd[v] !== undefined ? gd[v] : num(v, 0), P = n => kids(n, 'pt').map(q => { cx = V(at(q, 'x')) * kx; cy = V(at(q, 'y')) * ky; return r1(cx) + ' ' + r1(cy); }).join(' ');
      let closed = false;
      for (const c of kids(p)) {
        if (c.localName === 'moveTo') out += 'M' + P(c); else if (c.localName === 'lnTo') out += 'L' + P(c); else if (c.localName === 'cubicBezTo') out += 'C' + P(c); else if (c.localName === 'quadBezTo') out += 'Q' + P(c); else if (c.localName === 'close') { out += 'Z'; closed = true; }
        else if (c.localName === 'arcTo') { const rx = V(at(c, 'wR')) * kx, ry = V(at(c, 'hR')) * ky, a = num(at(c, 'stAng'), 0) / 60000 * Math.PI / 180, sw = num(at(c, 'swAng'), 0) / 60000 * Math.PI / 180, ox = cx - rx * Math.cos(a), oy = cy - ry * Math.sin(a), mid = a + sw / 2, f = q => { cx = ox + rx * Math.cos(q); cy = oy + ry * Math.sin(q); return r1(cx) + ' ' + r1(cy); }; out += `A${r1(rx)} ${r1(ry)} 0 0 ${sw > 0 ? 1 : 0} ${f(mid)}A${r1(rx)} ${r1(ry)} 0 0 ${sw > 0 ? 1 : 0} ${f(a + sw)}`; }
      }
      if (!closed) open = true;
    }
    return { d: out, open };
  }

  /* ---- 글자 서식 ---- */
  const fillEl = n => { for (const c of kids(n)) if (/^(solidFill|gradFill|noFill|blipFill|pattFill|grpFill)$/.test(c.localName)) return c; return null; };
  function readR(n, cx) {
    const o = {}; if (!n) return o; const g = a => at(n, a);
    if (g('sz')) o.sz = num(g('sz'), 1800) / 100; if (g('b') !== null) o.b = on(g('b')); if (g('i') !== null) o.i = on(g('i')); if (g('u')) o.u = g('u') !== 'none'; if (g('strike')) o.st = g('strike') !== 'noStrike';
    if (g('baseline')) o.bl = num(g('baseline'), 0); if (g('spc')) o.spc = num(g('spc'), 0) / 100; if (g('cap')) o.cap = g('cap');
    const f = fillEl(n); if (f) { const c = f.localName === 'gradFill' ? color(kid(f, 'gsLst', 'gs'), cx) : color(f, cx); if (c) o.c = c; }
    const hl = kid(n, 'highlight'); if (hl) o.hl = color(hl, cx);
    const lt = at(kid(n, 'latin'), 'typeface'); if (lt) o.f = lt;
    if (kid(n, 'hlinkClick')) { o.u = true; o.c = { r: cx.scheme.hlink || [5, 99, 193], a: 1 }; }
    return o;
  }
  function readP(n, cx) {
    const o = {}; if (!n) return o; const g = a => at(n, a);
    if (g('algn')) o.al = g('algn'); if (g('marL') !== null) o.ml = num(g('marL'), 0); if (g('indent') !== null) o.ind = num(g('indent'), 0);
    const sp = t => { const e = kid(n, t); if (!e) return undefined; const p = kid(e, 'spcPct'), q = kid(e, 'spcPts'); return p ? { pct: num(at(p, 'val'), 100000) / 100000 } : q ? { pt: num(at(q, 'val'), 0) / 100 } : undefined; };
    ['lnSpc', 'spcBef', 'spcAft'].forEach(t => { const v = sp(t); if (v) o[t] = v; });
    if (kid(n, 'buNone')) o.bu = ''; const bc = kid(n, 'buChar'), ba = kid(n, 'buAutoNum'); if (bc) o.bu = { ch: at(bc, 'char') || '•', f: at(kid(n, 'buFont'), 'typeface') }; if (ba) o.bu = { num: at(ba, 'type') || 'arabicPeriod', from: num(at(ba, 'startAt'), 1) };
    const bcl = kid(n, 'buClr'); if (bcl) o.buc = color(bcl, cx);
    const d = kid(n, 'defRPr'); if (d) o.r = readR(d, cx);
    return o;
  }
  const mergeP = (a, b) => Object.assign({}, a, b, { r: Object.assign({}, a.r, b.r) });
  const WING = { '§': '▪', 'Ø': '➢', 'ü': '✓', 'v': '❖', 'q': '❑', 'l': '●', 'n': '■', 'à': '→', 'è': '➔', 'u': '◆' };
  const autoNum = (t, n) => { const al = i => { let s = ''; for (; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(97 + (i - 1) % 26) + s; return s; }, ro = i => [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']].reduce((s, [v, c]) => { while (i >= v) { s += c; i -= v; } return s; }, '');
    let s = /^circle/.test(t) && n <= 20 ? String.fromCharCode(0x245F + n) : /^alphaLc/.test(t) ? al(n) : /^alphaUc/.test(t) ? al(n).toUpperCase() : /^romanLc/.test(t) ? ro(n) : /^romanUc/.test(t) ? ro(n).toUpperCase() : /^ganada/i.test(t) ? '가나다라마바사아자차카타파하'[(n - 1) % 14] : String(n);
    return /ParenBoth$/.test(t) ? '(' + s + ')' : /ParenR$/.test(t) ? s + ')' : /Period$/.test(t) ? s + '.' : s; };

  async function open(buf) {
    const zip = await openZip(buf), xmls = {}, rels = {}, urls = {}, themes = {};
    const file = (p, max) => { const f = zip.file(p); return f && !(f._data && f._data.uncompressedSize > max) ? f : null; };   // 풀었을 때 지나치게 큰 것은 열지 않는다
    const text = async p => { const f = file(p, 40e6); return f ? await f.async('string') : null; };
    const xml = async p => { if (!(p in xmls)) { const t = await text(p); const d = t === null ? null : new DOMParser().parseFromString(t, 'application/xml').documentElement; xmls[p] = d && d.localName !== 'parsererror' ? d : null; } return xmls[p]; };
    const join = (from, t) => { if (t[0] === '/') return t.slice(1); const a = from.split('/').slice(0, -1); t.split('/').forEach(s => { if (s === '..') a.pop(); else if (s !== '.') a.push(s); }); return a.join('/'); };
    const rel = async p => { if (!rels[p]) { const o = {}, i = p.lastIndexOf('/'); const d = await xml(p.slice(0, i + 1) + '_rels/' + p.slice(i + 1) + '.rels'); kids(d, 'Relationship').forEach(r => { if (at(r, 'TargetMode') !== 'External') o[at(r, 'Id')] = { path: join(p, at(r, 'Target') || ''), type: (at(r, 'Type') || '').split('/').pop() }; }); rels[p] = o; } return rels[p]; };
    const relOf = async (p, type) => { const r = await rel(p); const k = Object.keys(r).find(x => r[x].type === type); return k ? r[k].path : null; };
    const IMG = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jfif: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };
    const sniff = u => u[0] === 0x89 && u[1] === 0x50 ? 'image/png' : u[0] === 0xFF && u[1] === 0xD8 ? 'image/jpeg' : u[0] === 0x47 && u[1] === 0x49 ? 'image/gif' : u[0] === 0x42 && u[1] === 0x4D ? 'image/bmp' : null;
    /* EMF 안에 든 비트맵(스크린샷 붙여넣기)은 꺼내서 보여 준다 */
    function emfBitmap(u) {
      const v = new DataView(u.buffer, u.byteOffset, u.byteLength); if (u.length < 88 || v.getUint32(0, true) !== 1) return null;
      let best = null;
      for (let o = 0; o + 8 <= u.length;) {
        const t = v.getUint32(o, true), n = v.getUint32(o + 4, true); if (n < 8 || o + n > u.length) break;
        const at0 = t === 81 ? 48 : t === 76 || t === 77 || t === 114 ? 84 : 0;   // STRETCHDIBITS / BITBLT / STRETCHBLT / ALPHABLEND
        if (at0 && n > at0 + 16) { const ob = v.getUint32(o + at0, true), cb = v.getUint32(o + at0 + 4, true), od = v.getUint32(o + at0 + 8, true), cd = v.getUint32(o + at0 + 12, true); if (cb >= 40 && cd > 0 && ob + cb <= n && od + cd <= n && (!best || cd > best[3])) best = [o + ob, cb, o + od, cd]; }
        if (t === 14) break; o += n;
      }
      if (!best) return null;
      const [ob, cb, od, cd] = best, f = new Uint8Array(14 + cb + cd), w = new DataView(f.buffer); f[0] = 0x42; f[1] = 0x4D; w.setUint32(2, f.length, true); w.setUint32(10, 14 + cb, true); f.set(u.subarray(ob, ob + cb), 14); f.set(u.subarray(od, od + cd), 14 + cb);
      return new Blob([f], { type: 'image/bmp' });
    }
    async function image(p) {
      if (p in urls) return urls[p]; urls[p] = null; const f = file(p, 80e6); if (!f) return null;
      const u = await f.async('uint8array'), ex = p.split('.').pop().toLowerCase(); let b = null;
      const mime = sniff(u) || IMG[ex]; if (mime) b = new Blob([u], { type: mime }); else if (ex === 'emf') b = emfBitmap(u);
      return urls[p] = b ? URL.createObjectURL(b) : null;
    }

    /* 투명색으로 지정한 색(보통 흰 배경)을 실제로 비운다 */
    async function keyed(p, u, rgb) {
      const k = p + '#' + rgb; if (k in urls) return urls[k] || u; urls[k] = null;
      try {
        const im = new Image(); await new Promise((ok, no) => { im.onload = ok; im.onerror = () => no(new Error('그림')); im.src = u; }); const q = Math.min(1, 1000 / Math.max(im.naturalWidth, im.naturalHeight)), w = Math.round(im.naturalWidth * q), h = Math.round(im.naturalHeight * q); if (!w || !h) return u;
        const c = document.createElement('canvas'); c.width = w; c.height = h; const g = c.getContext('2d', { willReadFrequently: true }); g.drawImage(im, 0, 0); const d = g.getImageData(0, 0, w, h), a = d.data;
        for (let i = 0; i < a.length; i += 4) if (a[i] === rgb[0] && a[i + 1] === rgb[1] && a[i + 2] === rgb[2]) a[i + 3] = 0;
        g.putImageData(d, 0, 0); const b = await new Promise(r => c.toBlob(r)); c.width = c.height = 0; if (b) urls[k] = URL.createObjectURL(b);
      } catch (e) { console.warn('pptx', e); }
      return urls[k] || u;
    }

    const PRES = (await relOf('', 'officeDocument').catch(() => null)) || 'ppt/presentation.xml', pres = await xml(PRES); if (!pres) throw new Error('PPT 내용을 읽지 못했어요');
    const prel = await rel(PRES), sz = kid(pres, 'sldSz'), CX = num(at(sz, 'cx'), 12192000) || 12192000, CY = num(at(sz, 'cy'), 6858000) || 6858000, K = 960 / CX, PT = 12700 * K, W = 960, H = r1(CY * K);
    const list = kids(kid(pres, 'sldIdLst'), 'sldId').map(s => prel[s.getAttributeNS(RID, 'id')]).filter(Boolean).map(x => x.path);
    const tblStyles = {}; { const p = await relOf(PRES, 'tableStyles'), d = p && await xml(p); kids(d, 'tblStyle').forEach(s => { tblStyles[at(s, 'styleId')] = s; }); }
    async function theme(p) {
      if (themes[p]) return themes[p]; const d = p && await xml(p), el = kid(d, 'themeElements'), scheme = {};
      kids(kid(el, 'clrScheme')).forEach(c => { const x = color(c, { scheme: {}, map: {} }); if (x) scheme[c.localName] = x.r; });
      const fm = kid(el, 'fmtScheme'); return themes[p] = { scheme, fills: kids(kid(fm, 'fillStyleLst')), bgs: kids(kid(fm, 'bgFillStyleLst')), lns: kids(kid(fm, 'lnStyleLst')) };
    }
    let uid = 0;

    async function slideHtml(i) {
      const sp = list[i], sld = await xml(sp); if (!sld) return '';
      const lp = await relOf(sp, 'slideLayout'), lay = lp && await xml(lp), mp = lp && await relOf(lp, 'slideMaster'), mas = mp && await xml(mp), th = await theme(mp && await relOf(mp, 'theme'));
      const map = {}; const cm = kid(mas, 'clrMap'); if (cm) for (const a of cm.attributes) map[a.name] = a.value;
      [lay, sld].forEach(d => { const ov = kid(d, 'clrMapOvr', 'overrideClrMapping'); if (ov) for (const a of ov.attributes) map[a.name] = a.value; });
      const cx = { scheme: th.scheme, map, th, no: i + 1 };
      const tx = kid(mas, 'txStyles'), levels = (n, c) => { const o = {}; if (n) for (let k = 1; k <= 9; k++) { const p = kid(n, 'lvl' + k + 'pPr'); if (p) o[k] = readP(p, c); } return o; };
      const STY = { title: levels(kid(tx, 'titleStyle'), cx), body: levels(kid(tx, 'bodyStyle'), cx), other: levels(kid(tx, 'otherStyle'), cx), def: levels(kid(pres, 'defaultTextStyle'), cx) };
      const phKey = s => { const p = kid(s, 'nvSpPr', 'nvPr', 'ph') || kid(s, 'nvPicPr', 'nvPr', 'ph'); return p ? { t: at(p, 'type') || 'obj', i: at(p, 'idx') } : null; };
      const same = (a, b) => a === b || (/^(title|ctrTitle)$/.test(a) && /^(title|ctrTitle)$/.test(b));
      const findPh = (doc, ph, byIdx) => { if (!doc || !ph) return null; const l = kids(kid(doc, 'cSld', 'spTree')).map(s => [s, phKey(s)]).filter(x => x[1]); let f = byIdx && ph.i !== null ? l.find(x => x[1].i === ph.i) : null; f = f || l.find(x => same(x[1].t, ph.t)); if (!f && !byIdx && !/^(title|ctrTitle|dt|ftr|sldNum)$/.test(ph.t)) f = l.find(x => x[1].t === 'body'); return f ? f[0] : null; };

      /* 채우기 → { css(배경용), svg(도형용), defs } */
      async function fill(f, part, ph, w, h) {
        if (!f || f.localName === 'noFill') return null;
        if (f.localName === 'solidFill') { const c = color(f, cx, ph); return c ? { css: css(c), svg: css(c), defs: '' } : null; }
        if (f.localName === 'pattFill') { const fg = color(kid(f, 'fgClr'), cx, ph), bg = color(kid(f, 'bgClr'), cx, ph) || { r: [255, 255, 255], a: 1 }; if (!fg) return null; const id = 'pp' + (++uid), pr = at(f, 'prst') || '', m = /^pct(\d+)/.exec(pr), k = m ? +m[1] / 100 : 0;
          const mix = { r: bg.r.map((q, z) => Math.round(q + (fg.r[z] - q) * (m ? k : .35))), a: 1 }; if (m) return { css: css(mix), svg: css(mix), defs: '' };
          const d = /horz/i.test(pr) ? 'M0 1.5H6' : /vert/i.test(pr) ? 'M1.5 0V6' : /up/i.test(pr) ? 'M-1 7L7 -1M-1 1L1 -1M5 7L7 5' : /cross|grid|trellis/i.test(pr) ? 'M0 3H6M3 0V6' : 'M-1 -1L7 7M5 -1L7 1M-1 5L1 7';
          return { css: css(mix), svg: `url(#${id})`, defs: `<pattern id="${id}" width="6" height="6" patternUnits="userSpaceOnUse"><rect width="6" height="6" fill="${css(bg)}"/><path d="${d}" stroke="${css(fg)}" stroke-width="1.2" fill="none"/></pattern>` }; }
        if (f.localName === 'gradFill') {
          const st = kids(kid(f, 'gsLst'), 'gs').map(g => [num(at(g, 'pos'), 0) / 1000, color(g, cx, ph)]).filter(x => x[1]).sort((a, b) => a[0] - b[0]); if (!st.length) return null;
          const lin = kid(f, 'lin'), deg = lin ? num(at(lin, 'ang'), 0) / 60000 : 0, id = 'pg' + (++uid), g = deg * Math.PI / 180, stops = st.map(s => `<stop offset="${s[0]}%" stop-color="rgb(${s[1].r.join(',')})" stop-opacity="${s[1].a}"/>`).join(''), cs = st.map(s => css(s[1]) + ' ' + s[0] + '%').join(',');
          return lin ? { css: `linear-gradient(${deg + 90}deg,${cs})`, svg: `url(#${id})`, defs: `<linearGradient id="${id}" x1="${r1(.5 - Math.cos(g) / 2)}" y1="${r1(.5 - Math.sin(g) / 2)}" x2="${r1(.5 + Math.cos(g) / 2)}" y2="${r1(.5 + Math.sin(g) / 2)}">${stops}</linearGradient>` } : { css: `radial-gradient(${cs})`, svg: `url(#${id})`, defs: `<radialGradient id="${id}">${stops}</radialGradient>` };
        }
        if (f.localName === 'blipFill') { const r = (await rel(part))[(kid(f, 'blip') || { getAttributeNS: () => null }).getAttributeNS(RID, 'embed')], u = r && await image(r.path); if (!u) return null; const id = 'pi' + (++uid); return { css: `url('${u}') center/100% 100% no-repeat`, svg: `url(#${id})`, defs: `<pattern id="${id}" width="1" height="1"><image href="${u}" width="${w}" height="${h}" preserveAspectRatio="none"/></pattern>` }; }
        return null;
      }
      /* 선 */
      function line(ln, ref) {
        const idx = ref ? num(at(ref, 'idx'), 0) : 0, base = idx > 0 ? th.lns[idx - 1] : null, ph = ref ? color(ref, cx) : null; if (!ln && !base) return null;
        const f = fillEl(ln) || (idx > 0 ? fillEl(base) : null); if (!f || f.localName === 'noFill') return null;
        const c = f.localName === 'gradFill' ? color(kid(f, 'gsLst', 'gs'), cx, ph) : color(f.localName === 'pattFill' ? kid(f, 'fgClr') : f, cx, ph); if (!c) return null;
        const w = Math.max(.6, num(at(ln, 'w') || at(base, 'w'), 9525) * K), d = at(kid(ln, 'prstDash'), 'val'), D = { dash: [4, 3], sysDash: [3, 1], sysDot: [1, 1], dot: [1, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], sysDashDot: [3, 1, 1, 1] }[d];
        const end = t => { const e = kid(ln, t), y = at(e, 'type'); return y && y !== 'none' ? { y, k: { sm: 2, med: 3, lg: 5 }[at(e, 'w') || 'med'] || 3 } : null; };
        return { c, w, dash: D ? D.map(x => r1(x * w)).join(' ') : '', head: end('headEnd'), tail: end('tailEnd') };
      }
      const marker = (e, c, start) => { const id = 'pm' + (++uid), s = Math.max(e.k, 3), b = e.y === 'oval' ? `<circle cx="5" cy="5" r="4.5"` : e.y === 'diamond' ? '<path d="M5 0L10 5L5 10L0 5Z"' : e.y === 'arrow' ? null : '<path d="M0 0L10 5L0 10Z"'; return { id, defs: `<marker id="${id}" viewBox="0 0 10 10" refX="${/oval|diamond/.test(e.y) ? 5 : 9}" refY="5" markerWidth="${s}" markerHeight="${s}" orient="${start ? 'auto-start-reverse' : 'auto'}">${b ? b + ` fill="${css(c)}"/>` : `<path d="M1 1L9 5L1 9" fill="none" stroke="${css(c)}" stroke-width="2"/>`}</marker>` }; };

      const xf = (x, g) => { if (!x) return null; const o = kid(x, 'off'), e = kid(x, 'ext'); if (!o || !e) return null; return { x: (num(at(o, 'x'), 0) - g.ox) * g.sx * K, y: (num(at(o, 'y'), 0) - g.oy) * g.sy * K, w: Math.max(0, num(at(e, 'cx'), 0) * g.sx * K), h: Math.max(0, num(at(e, 'cy'), 0) * g.sy * K), rot: num(at(x, 'rot'), 0) / 60000, fh: on(at(x, 'flipH')), fv: on(at(x, 'flipV')) }; };
      const boxCss = b => `left:${r1(b.x)}px;top:${r1(b.y)}px;width:${r1(b.w)}px;height:${r1(b.h)}px;` + (b.rot ? `transform:rotate(${r1(b.rot)}deg);` : '');
      const G0 = { ox: 0, oy: 0, sx: 1, sy: 1 };

      /* 글상자 */
      function textHtml(tb, chain, dflt, o) {
        if (!tb) return ''; const paras = kids(tb, 'p'); if (!paras.some(p => kids(p).some(c => /^(r|fld|br)$/.test(c.localName)))) return '';
        const own = levels(kid(tb, 'lstStyle'), cx), all = chain.concat([own]), scale = o.scale || 1, cut = o.cut || 0, cnt = {}; let h = '';
        paras.forEach((p, pi) => {
          const pp = kid(p, 'pPr'), lv = Math.min(9, num(at(pp, 'lvl'), 0) + 1); let S = { r: Object.assign({}, dflt) }; all.forEach(c => { if (c[lv]) S = mergeP(S, c[lv]); }); if (o.over) S.r = Object.assign(S.r, o.over); S = mergeP(S, readP(pp, cx));
          const runs = kids(p).filter(c => /^(r|fld|br)$/.test(c.localName)); let body = '', big = 0, firstC = null;
          const base = Object.assign({ sz: 18 }, S.r);
          runs.forEach(r => {
            if (r.localName === 'br') { body += '<br>'; return; }
            const q = Object.assign({}, base, readR(kid(r, 'rPr'), cx)); let t = (kid(r, 't') || {}).textContent || ''; if (r.localName === 'fld' && /slidenum/i.test(at(r, 'type') || '')) t = String(cx.no); if (!t) return;
            const fz = q.sz * PT * scale * (q.bl ? .66 : 1); big = Math.max(big, q.sz * scale); firstC = firstC || q.c;
            let s = `font-size:${r1(fz)}px;`; if (q.b) s += 'font-weight:700;'; if (q.i) s += 'font-style:italic;'; if (q.u || q.st) s += `text-decoration:${q.u ? 'underline ' : ''}${q.st ? 'line-through' : ''};`; if (q.c) s += `color:${css(q.c)};`; if (q.hl) s += `background:${css(q.hl)};`; if (q.spc) s += `letter-spacing:${r1(q.spc * PT)}px;`; if (q.bl) s += `vertical-align:${q.bl > 0 ? 'super' : 'sub'};`; if (q.cap === 'all') s += 'text-transform:uppercase;'; if (/consol|courier|mono/i.test(q.f || '')) s += 'font-family:monospace;';
            body += `<span style="${s}">${e1(t)}</span>`;
          });
          const esz = big || (readR(kid(p, 'endParaRPr'), cx).sz || base.sz) * scale, ls = S.lnSpc, lh = ls ? (ls.pct ? Math.max(.6, ls.pct - cut) * 1.2 : null) : 1.2 * (1 - cut), gap = (g, z) => !g ? 0 : g.pct ? g.pct * z * 1.2 * PT : g.pt * PT * scale;
          let st = `text-align:${{ ctr: 'center', r: 'right', just: 'justify', dist: 'justify' }[S.al] || 'left'};font-size:${r1(esz * PT)}px;line-height:${lh ? r1(lh) : r1(ls.pt * PT) + 'px'};`;
          const mb = pi ? gap(S.spcBef, esz) : 0, ma = gap(S.spcAft, esz); if (mb) st += `margin-top:${r1(mb)}px;`; if (ma) st += `margin-bottom:${r1(ma)}px;`;
          const ml = (S.ml || 0) * K, ind = (S.ind || 0) * K; if (ml) st += `padding-left:${r1(ml)}px;`; if (ind) st += `text-indent:${r1(ind)}px;`;
          let bu = ''; for (let k = lv + 1; k <= 9; k++) delete cnt[k];
          if (S.bu && body) { let ch; if (S.bu.num) { cnt[lv] = (cnt[lv] === undefined ? S.bu.from : cnt[lv] + 1); ch = autoNum(S.bu.num, cnt[lv]); } else { ch = S.bu.ch; if (/wingdings|symbol/i.test(S.bu.f || '')) ch = WING[ch] || (ch.charCodeAt(0) >= 0xF000 ? '•' : ch); } const c = S.buc || firstC; bu = `<span style="display:inline-block;text-indent:0;min-width:${r1(Math.max(0, -ind))}px;${c ? 'color:' + css(c) + ';' : ''}">${e1(ch)}${ind < 0 ? '' : ' '}</span>`; }
          if (!(S.bu && S.bu.num) && body) delete cnt[lv];
          h += `<div style="${st}">${bu}${body || '&nbsp;'}</div>`;
        });
        return h;
      }
      function textBox(tb, chain, dflt, bps, b, up) {
        const g = a => { for (const x of bps) if (at(x, a) !== null) return at(x, a); return null; }, fit = bps.map(x => kid(x, 'normAutofit')).find(Boolean), scale = fit ? num(at(fit, 'fontScale'), 100000) / 100000 : 1, cut = fit ? num(at(fit, 'lnSpcReduction'), 0) / 100000 : 0;
        const h = textHtml(tb, chain, dflt, { scale, cut }); if (!h) return '';
        const ins = (a, d) => r1(num(g(a), d) * K), an = { ctr: 'center', b: 'flex-end' }[g('anchor')] || 'flex-start', nw = g('wrap') === 'none', vt = g('vert'), cols = num(g('numCol'), 1);
        let st = `padding:${ins('tIns', 45720)}px ${ins('rIns', 91440)}px ${ins('bIns', 45720)}px ${ins('lIns', 91440)}px;justify-content:${an};`; if (nw) st += 'white-space:pre;align-items:' + (on(g('anchorCtr')) ? 'center' : 'stretch') + ';';
        let geo = 'left:0;top:0;width:100%;height:100%;'; const tr = [];
        if (vt && vt !== 'horz') { if (vt === 'vert' || vt === 'vert270') { geo = `left:${r1((b.w - b.h) / 2)}px;top:${r1((b.h - b.w) / 2)}px;width:${r1(b.h)}px;height:${r1(b.w)}px;`; tr.push(`rotate(${vt === 'vert' ? 90 : 270}deg)`); } else st += 'writing-mode:vertical-rl;' + (Math.abs(b.rot - 270) < 1 ? 'text-orientation:sideways;' : ''); }   // 왼쪽으로 눕힌 상자의 세로글은 가로로 읽힌다
        if (up) tr.push('rotate(180deg)'); if (tr.length) geo += `transform:${tr.join(' ')};`;
        return `<div class="tx${fit ? ' fit' : bps.some(x => kid(x, 'spAutoFit')) ? ' auto' : ''}" style="${geo}${st}"><div${cols > 1 ? ` style="column-count:${cols}"` : ''}>${h}</div></div>`;
      }

      async function shape(s, part, g, isPh) {
        const pr = kid(s, 'spPr'), ph = phKey(s), L = ph && isPh ? findPh(lay, ph, true) : null, M = ph && isPh ? findPh(mas, L ? phKey(L) : ph, false) : null;
        const b = xf(kid(pr, 'xfrm'), g) || xf(kid(L, 'spPr', 'xfrm'), G0) || xf(kid(M, 'spPr', 'xfrm'), G0); if (!b) return '';
        const sty = kid(s, 'style'), pg = kid(pr, 'prstGeom') || kid(L, 'spPr', 'prstGeom'), cg = kid(pr, 'custGeom'), t = at(pg, 'prst') || 'rect', adj = {}; kids(kid(pg, 'avLst'), 'gd').forEach(d => { const m = /^val\s+(-?\d+)/.exec(at(d, 'fmla') || ''); if (m) adj[at(d, 'name')] = +m[1]; });
        const isLine = s.localName === 'cxnSp', w = r1(b.w), h = r1(b.h); let d, opened;
        if (cg) { const c = custPath(cg, b.w, b.h); d = c.d; opened = c.open; } else { d = shapePath(t, b.w, b.h, adj); opened = OPEN.test(t); }
        const fr = kid(sty, 'fillRef'), fi = num(at(fr, 'idx'), 0); let fe = fillEl(pr), fph = null;
        if (fe && fe.localName === 'grpFill') fe = g.fill || null;
        if (!fe) { fe = fillEl(kid(L, 'spPr')) || fillEl(kid(M, 'spPr')); if (!fe && fi > 0) { fe = th.fills[(fi - 1) % 1000] || null; fph = color(fr, cx); } }
        const F = isLine || (opened && !cg) ? null : await fill(fe, part, fph, w, h), ln = line(kid(pr, 'ln') || kid(L, 'spPr', 'ln') || kid(M, 'spPr', 'ln'), kid(sty, 'lnRef'));
        let out = '';
        if (F || ln) {
          let defs = F ? F.defs : '', a = `fill="${F ? F.svg : 'none'}" fill-rule="evenodd"`; if (ln) { a += ` stroke="${css(ln.c)}" stroke-width="${r1(ln.w)}"`; if (ln.dash) a += ` stroke-dasharray="${ln.dash}"`; if (ln.head) { const m = marker(ln.head, ln.c, true); defs += m.defs; a += ` marker-start="url(#${m.id})"`; } if (ln.tail) { const m = marker(ln.tail, ln.c, false); defs += m.defs; a += ` marker-end="url(#${m.id})"`; } }
          out += `<svg width="${w}" height="${h}" style="${b.fh || b.fv ? `transform:scale(${b.fh ? -1 : 1},${b.fv ? -1 : 1})` : ''}">${defs ? '<defs>' + defs + '</defs>' : ''}<path d="${d}" ${a}/></svg>`;
        }
        const tb = kid(s, 'txBody'); if (tb) {
          const k = ph ? (/^(title|ctrTitle)$/.test(ph.t) ? 'title' : /^(dt|ftr|sldNum)$/.test(ph.t) ? 'other' : 'body') : 'other', chain = [STY.def, STY[k]]; if (M) chain.push(levels(kid(M, 'txBody', 'lstStyle'), cx)); if (L) chain.push(levels(kid(L, 'txBody', 'lstStyle'), cx));
          const fc = color(kid(sty, 'fontRef'), cx), dc = th.scheme[map.tx1 || 'dk1'] || [0, 0, 0]; if (fc) chain.push(Object.fromEntries([1, 2, 3, 4, 5, 6, 7, 8, 9].map(x => [x, { r: { c: fc } }])));
          out += textBox(tb, chain, { c: { r: dc, a: 1 }, sz: 18 }, [kid(tb, 'bodyPr'), kid(L, 'txBody', 'bodyPr'), kid(M, 'txBody', 'bodyPr')].filter(Boolean), b, b.fv && !isLine);
        }
        return out ? `<div class="o" style="${boxCss(b)}">${out}</div>` : '';
      }
      async function picture(s, part, g) {
        const pr = kid(s, 'spPr'), ph = phKey(s), L = ph ? findPh(lay, ph, true) : null, b = xf(kid(pr, 'xfrm'), g) || xf(kid(L, 'spPr', 'xfrm'), G0); if (!b) return '';
        const bf = kid(s, 'blipFill'), bl = kid(bf, 'blip'), r = bl && (await rel(part))[bl.getAttributeNS(RID, 'embed')], ln = line(kid(pr, 'ln'), kid(s, 'style', 'lnRef')); let u = r && await image(r.path);
        const cc = kid(bl, 'clrChange'), cf = cc && color(kid(cc, 'clrFrom'), cx), ct = cc && color(kid(cc, 'clrTo'), cx); if (u && cf && ct && ct.a < .01) u = await keyed(r.path, u, cf.r);
        const am = kid(bl, 'alphaModFix'), op = am ? num(at(am, 'amt'), 100000) / 100000 : 1, t = at(kid(pr, 'prstGeom'), 'prst'); let cs = boxCss(b), inner;
        if (u) {
          const c = kid(bf, 'srcRect'), q = a => num(at(c, a), 0) / 100000, l = q('l'), tp = q('t'), kw = 1 / Math.max(.01, 1 - l - q('r')), kh = 1 / Math.max(.01, 1 - tp - q('b'));
          inner = `<div class="cr" style="${t === 'ellipse' ? 'border-radius:50%;' : t === 'roundRect' ? `border-radius:${r1(Math.min(b.w, b.h) / 6)}px;` : ''}${b.fh || b.fv ? `transform:scale(${b.fh ? -1 : 1},${b.fv ? -1 : 1});` : ''}"><img alt="" src="${u}" style="left:${r1(-l * kw * 100)}%;top:${r1(-tp * kh * 100)}%;width:${r1(kw * 100)}%;height:${r1(kh * 100)}%;${op < 1 ? 'opacity:' + op : ''}"></div>`;
        } else inner = '<div class="no">표시할 수 없는 그림</div>';
        if (ln) inner += `<div class="bd" style="border:${r1(ln.w)}px ${ln.dash ? 'dashed' : 'solid'} ${css(ln.c)}"></div>`;
        return `<div class="o" style="${cs}">${inner}</div>`;
      }
      async function table(fr, part, g) {
        const b = xf(kid(fr, 'xfrm'), g), tb = kid(fr, 'graphic', 'graphicData', 'tbl'); if (!b || !tb) return '';
        const tp = kid(tb, 'tblPr'), S = tblStyles[(kid(tp, 'tableStyleId') || {}).textContent] || null, rows = kids(tb, 'tr'), cw = kids(kid(tb, 'tblGrid'), 'gridCol').map(c => num(at(c, 'w'), 0) * K * g.sx), F = a => on(at(tp, a)), tot = cw.reduce((a, c) => a + c, 0) || b.w;
        const parts = (r, c) => { const l = ['wholeTbl']; const rr = r - (F('firstRow') ? 1 : 0), cc = c - (F('firstCol') ? 1 : 0); if (F('bandCol') && cc >= 0) l.push(cc % 2 ? 'band2V' : 'band1V'); if (F('bandRow') && rr >= 0) l.push(rr % 2 ? 'band2H' : 'band1H'); if (F('lastCol') && c === cw.length - 1) l.push('lastCol'); if (F('firstCol') && !c) l.push('firstCol'); if (F('lastRow') && r === rows.length - 1) l.push('lastRow'); if (F('firstRow') && !r) l.push('firstRow'); return l.map(n => [n, kid(S, n)]).filter(x => x[1]); };
        let h = `<table class="o" style="left:${r1(b.x)}px;top:${r1(b.y)}px;width:${r1(tot)}px"><colgroup>${cw.map(c => `<col style="width:${r1(c)}px">`).join('')}</colgroup>`;
        for (let r = 0; r < rows.length; r++) {
          h += `<tr style="height:${r1(num(at(rows[r], 'h'), 0) * K * g.sy)}px">`; const cells = kids(rows[r], 'tc');
          for (let c = 0; c < cells.length; c++) {
            const tc = cells[c]; if (on(at(tc, 'hMerge')) || on(at(tc, 'vMerge'))) continue; const pr = kid(tc, 'tcPr'), P = parts(r, c), cs = num(at(tc, 'gridSpan'), 1), rs = num(at(tc, 'rowSpan'), 1); let bg = null; const bd = {}, over = {};
            for (const [n, p] of P) {
              const st = kid(p, 'tcStyle'), f = fillEl(kid(st, 'fill')); if (f) bg = await fill(f, part, null, 10, 10); const fx = kid(st, 'fillRef'); if (fx) { const q = color(fx, cx); if (q && num(at(fx, 'idx'), 0) > 0) bg = { css: css(q) }; }
              const B = kid(st, 'tcBdr'), whole = n === 'wholeTbl', put = (k, q) => { const e = kid(B, q); if (e) { const v = line(kid(e, 'ln'), kid(e, 'lnRef')); bd[k] = v; } }, lastR = r + rs >= rows.length, lastC = c + cs >= cw.length;
              if (B) { put('L', !whole || !c ? 'left' : 'insideV'); put('R', !whole || lastC ? 'right' : 'insideV'); put('T', !whole || !r ? 'top' : 'insideH'); put('B', !whole || lastR ? 'bottom' : 'insideH'); }
              const ts = kid(p, 'tcTxStyle'); if (ts) { if (at(ts, 'b')) over.b = on(at(ts, 'b')); const q = color(ts, cx) || color(kid(ts, 'fontRef'), cx); const q2 = color(ts, cx); if (q2 || q) over.c = q2 || q; }
            }
            const own = fillEl(pr); if (own) bg = await fill(own, part, null, 10, 10);
            [['L', 'lnL'], ['R', 'lnR'], ['T', 'lnT'], ['B', 'lnB']].forEach(([k, q]) => { const e = kid(pr, q); if (e && fillEl(e)) bd[k] = line(e, null); });
            const m = (a, d) => r1(num(at(pr, a), d) * K), bs = (k, n) => bd[k] ? `border-${n}:${r1(Math.max(.75, bd[k].w))}px ${bd[k].dash ? 'dashed' : 'solid'} ${css(bd[k].c)};` : '', dc = th.scheme[map.tx1 || 'dk1'] || [0, 0, 0], vt = at(pr, 'vert');
            h += `<td${cs > 1 ? ` colspan="${cs}"` : ''}${rs > 1 ? ` rowspan="${rs}"` : ''} style="padding:${m('marT', 45720)}px ${m('marR', 91440)}px ${m('marB', 45720)}px ${m('marL', 91440)}px;vertical-align:${{ ctr: 'middle', b: 'bottom' }[at(pr, 'anchor')] || 'top'};${bg ? 'background:' + bg.css + ';' : ''}${bs('L', 'left')}${bs('R', 'right')}${bs('T', 'top')}${bs('B', 'bottom')}${vt && vt !== 'horz' ? 'writing-mode:vertical-rl;' : ''}">${textHtml(kid(tc, 'txBody'), [STY.def], { c: { r: dc, a: 1 }, sz: 18 }, { over })}</td>`;
          }
          h += '</tr>';
        }
        return h + '</table>';
      }
      async function nodes(tree, part, g, mode) {
        let h = '';
        for (const n of kids(tree)) {
          try {
            const hid = kid(n, 'nvSpPr', 'cNvPr') || kid(n, 'nvPicPr', 'cNvPr') || kid(n, 'nvGrpSpPr', 'cNvPr') || kid(n, 'nvGraphicFramePr', 'cNvPr') || kid(n, 'nvCxnSpPr', 'cNvPr'); if (on(at(hid, 'hidden'))) continue;
            if (n.localName === 'AlternateContent') { h += await nodes(kid(n, 'Fallback') || kid(n, 'Choice'), part, g, mode); continue; }
            if (mode !== 'slide' && phKey(n)) continue;                               // 서식 파일의 안내 글자리는 그리지 않는다
            if (n.localName === 'sp' || n.localName === 'cxnSp') h += await shape(n, part, g, mode === 'slide');
            else if (n.localName === 'pic') h += await picture(n, part, g);
            else if (n.localName === 'grpSp') {
              const gp = kid(n, 'grpSpPr'), x = kid(gp, 'xfrm'), b = xf(x, g), co = kid(x, 'chOff'), ce = kid(x, 'chExt'), gf = fillEl(gp), fillG = gf && gf.localName !== 'grpFill' ? gf : g.fill; if (!b || !co || !ce) { h += await nodes(n, part, Object.assign({}, g, { fill: fillG }), mode); continue; }
              const cw = num(at(ce, 'cx'), 0), ch = num(at(ce, 'cy'), 0), q = { ox: num(at(co, 'x'), 0), oy: num(at(co, 'y'), 0), sx: cw ? b.w / K / cw : 1, sy: ch ? b.h / K / ch : 1, fill: fillG };
              h += `<div class="o" style="${boxCss(b)}${b.fh || b.fv ? `transform:rotate(${b.rot}deg) scale(${b.fh ? -1 : 1},${b.fv ? -1 : 1});` : ''}">${await nodes(n, part, q, mode)}</div>`;
            } else if (n.localName === 'graphicFrame') {
              const gd = kid(n, 'graphic', 'graphicData'); if (kid(gd, 'tbl')) { h += await table(n, part, g); continue; }
              const b = xf(kid(n, 'xfrm'), g); if (!b) continue; const dg = kid(gd, 'relIds');
              if (dg) {   // 스마트아트: 미리 그려 둔 도형 파일을 쓴다
                const R = await rel(part), dr = Object.values(R).filter(x => x.type === 'diagramDrawing'), dn = (R[dg.getAttributeNS(RID, 'dm')] || { path: '' }).path.replace(/^.*data(\d*)\.xml$/, '$1'), f = dr.find(x => x.path.endsWith('drawing' + dn + '.xml')) || dr[0], d = f && await xml(f.path), t = kid(d, 'spTree');
                if (t) { h += `<div class="o" style="${boxCss(b)}">${await nodes(t, f.path, G0, 'slide')}</div>`; continue; }
              }
              const ole = kid(gd, 'oleObj') || kid(gd, 'AlternateContent', 'Fallback', 'oleObj') || kid(gd, 'AlternateContent', 'Choice', 'oleObj'), pic = kid(ole, 'pic'); if (pic) { h += await picture(pic, part, g); continue; }
              h += `<div class="o" style="${boxCss(b)}"><div class="no">${kid(gd, 'chart') ? '차트' : '개체'} (PC 에서 확인)</div></div>`;
            }
          } catch (e) { console.warn('pptx', e); }
        }
        return h;
      }
      async function back() {
        for (const [d, p] of [[sld, sp], [lay, lp], [mas, mp]]) {
          const bg = kid(d, 'cSld', 'bg'); if (!bg) continue; const bp = kid(bg, 'bgPr'), br = kid(bg, 'bgRef'); let f = null;
          if (bp) f = await fill(fillEl(bp), p, null, W, H); else if (br) { const c = color(br, cx), ix = num(at(br, 'idx'), 0), e = ix > 1000 ? th.bgs[ix - 1001] : th.fills[ix - 1], tp = mp && await relOf(mp, 'theme'); f = e ? await fill(e, tp || p, c, W, H) : c ? { css: css(c) } : null; }
          if (f) return f.css;
        }
        return '#fff';
      }
      const showM = d => at(d, 'showMasterSp') !== '0' && at(d, 'showMasterSp') !== 'false'; let h = '';
      if (showM(sld)) { if (mas && showM(lay)) h += await nodes(kid(mas, 'cSld', 'spTree'), mp, G0, 'back'); if (lay) h += await nodes(kid(lay, 'cSld', 'spTree'), lp, G0, 'back'); }
      h += await nodes(kid(sld, 'cSld', 'spTree'), sp, G0, 'slide');
      return `<div class="ps" style="width:${W}px;height:${H}px;background:${e1(await back()).replace(/&#39;/g, "'")}">${h}</div>`;
    }
    return { w: W, h: H, count: list.length, paths: list, slide: slideHtml, close: () => { Object.values(urls).forEach(u => u && URL.revokeObjectURL(u)); } };
  }

  /* 자동 맞춤 글상자가 폰 글꼴 때문에 넘치면 그만큼만 줄인다 */
  function fitText(root) {
    root.querySelectorAll('.tx.fit').forEach(t => { const c = t.firstElementChild, room = t.clientHeight - parseFloat(t.style.paddingTop || 0) - parseFloat(t.style.paddingBottom || 0), need = c.offsetHeight; if (room > 20 && need > room * 1.03) c.style.zoom = Math.max(.5, Math.sqrt(room / need)).toFixed(3); });
    fitAuto(root);
  }

  const fitAuto = root => root.querySelectorAll('.tx.auto').forEach(t => {   // 글에 맞춘 상자: 글꼴 폭 차이로 한 줄 더 넘어가면 조금만 줄인다
    const c = t.firstElementChild, room = t.clientHeight - parseFloat(t.style.paddingTop || 0) - parseFloat(t.style.paddingBottom || 0); if (room < 5) return;
    for (let k = .97; k >= .84 && c.offsetHeight * (parseFloat(c.style.zoom) || 1) > room * 1.12; k -= .03) c.style.zoom = k.toFixed(2);
  });
  /* 화면: 슬라이드를 세로로 이어 보여 준다. 보이는 쪽만 그려서 큰 파일도 가볍다. */
  async function show(box, buf, onPage) {
    const doc = await open(buf); let z = 1, dead = false;
    box.className = 'pptv'; box.style.setProperty('--w', doc.w); box.style.setProperty('--h', doc.h);
    box.innerHTML = Array.from({ length: doc.count }, (_, i) => `<div class="pw" data-i="${i}"></div>`).join('') || '<p class="empty">슬라이드가 없어요</p>';
    const ap = () => { box.style.setProperty('--k', Math.max(.05, (box.clientWidth - 16) / doc.w * z)); };
    const set = (v, cx, cy) => { v = Math.min(5, Math.max(.4, v)); if (v === z) return; const r = v / z, x = cx === undefined ? box.clientWidth / 2 : cx, y = cy === undefined ? box.clientHeight / 2 : cy, l = (box.scrollLeft + x) * r - x, t = (box.scrollTop + y) * r - y; z = v; ap(); box.scrollLeft = l; box.scrollTop = t; };
    ap();
    const draw = async el => { if (el.dataset.on) return; el.dataset.on = '1'; try { const h = await doc.slide(+el.dataset.i); if (dead || !el.dataset.on) return; el.innerHTML = h; fitText(el); } catch (e) { console.warn('pptx', e); el.innerHTML = '<div class="no">이 슬라이드는 그리지 못했어요</div>'; } };
    let q = Promise.resolve();
    const io = new IntersectionObserver(es => es.forEach(e => { const el = e.target; el._vis = e.isIntersecting; if (e.isIntersecting) q = q.then(() => dead || !el._vis ? 0 : draw(el)); else if (el.dataset.on && doc.count > 12) { delete el.dataset.on; el.textContent = ''; } }), { root: box, rootMargin: '1200px 0px' });
    const page = () => { const f = box.firstElementChild; if (!onPage || !f || !doc.count) return; const end = box.scrollTop > 0 && box.scrollTop + box.clientHeight >= box.scrollHeight - 4; onPage(end ? doc.count : Math.min(doc.count, 1 + Math.floor((box.scrollTop + box.clientHeight * .3) / (f.offsetHeight + 10))), doc.count); };
    box.addEventListener('scroll', page, { passive: true }); page();
    box.querySelectorAll('.pw').forEach(p => { io.observe(p); });
    let d0 = 0, z0 = 1, last = 0; const dist = e => Math.hypot(e.touches[0].clientX - e.touches[1].clientX, e.touches[0].clientY - e.touches[1].clientY);
    box.addEventListener('touchstart', e => { if (e.touches.length === 2) { d0 = dist(e); z0 = z; } }, { passive: true });
    box.addEventListener('touchmove', e => { if (e.touches.length === 2 && d0) { const r = box.getBoundingClientRect(); set(z0 * dist(e) / d0, (e.touches[0].clientX + e.touches[1].clientX) / 2 - r.left, (e.touches[0].clientY + e.touches[1].clientY) / 2 - r.top); } }, { passive: true });
    box.addEventListener('touchend', e => { if (e.touches.length < 2) d0 = 0; }, { passive: true });
    box.addEventListener('click', e => { const n = Date.now(); if (n - last < 300) { const r = box.getBoundingClientRect(); set(z > 1.05 ? 1 : 2.2, e.clientX - r.left, e.clientY - r.top); last = 0; } else last = n; });
    const rs = () => ap(); window.addEventListener('resize', rs);
    return { zoom: f => set(z * f), close: () => { if (dead) return; dead = true; io.disconnect(); window.removeEventListener('resize', rs); doc.close(); } };
  }
  /* 슬라이드 파일 이름을 보이는 순서대로 */
  async function order(zip) {
    try {
      const X = async p => new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xml').documentElement, m = {}; kids(await X('ppt/_rels/presentation.xml.rels'), 'Relationship').forEach(r => { m[at(r, 'Id')] = 'ppt/' + (at(r, 'Target') || '').replace(/^\/?ppt\//, ''); });
      return kids(kid(await X('ppt/presentation.xml'), 'sldIdLst'), 'sldId').map(s => m[s.getAttributeNS(RID, 'id')]).filter(p => p && zip.file(p));
    } catch (e) { return []; }
  }
  return { open, show, order, fitText };
})();
