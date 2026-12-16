'use strict';
/* Multi Pad 모바일 — 폰 안에서 문서를 보고·만들고·고친다 (PC 연결 없이 동작하는 이 앱의 중심 기능).
   파일은 앱 안(IndexedDB)에 보관하고, 밖으로는 공유(내보내기)할 때만 나간다.
   워드/PPT 는 원본 파일을 그대로 두고 글자만 바꿔서(서식 유지), 엑셀은 칸 값을 고쳐 저장한다. */

/* ---------- 필요한 라이브러리는 쓸 때 불러온다 (시작 속도) ---------- */
const _libs = {};
const needLib = name => _libs[name] || (_libs[name] = new Promise((res, rej) => { const s = document.createElement('script'); s.src = 'lib/' + name; s.onload = res; s.onerror = () => { delete _libs[name]; rej(new Error('도구를 불러오지 못했어요')); }; document.head.appendChild(s); }));
const needZip = () => needLib('jszip.min.js');
const needXlsx = () => needLib('xlsx.full.min.js');
const needMammoth = () => needLib('mammoth.browser.min.js');

/* ---------- 저장소 (IndexedDB) ---------- */
const LDB = (() => {
  let p;
  const open = () => p || (p = new Promise((res, rej) => { const q = indexedDB.open('mpdocs', 1); q.onupgradeneeded = () => q.result.createObjectStore('files', { keyPath: 'name' }); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }));
  const run = async (mode, fn) => { const db = await open(); return new Promise((res, rej) => { const t = db.transaction('files', mode); let out; try { out = fn(t.objectStore('files')); } catch (e) { return rej(e); } t.oncomplete = () => res(out && out.result !== undefined ? out.result : out); t.onerror = t.onabort = () => rej(t.error || new Error('저장소 오류')); }); };
  return {
    list: async () => { const db = await open(); return new Promise((res, rej) => { const a = []; const q = db.transaction('files').objectStore('files').openCursor(); q.onsuccess = () => { const c = q.result; if (c) { a.push({ name: c.value.name, size: c.value.size, mod: c.value.mod }); c.continue(); } else res(a.sort((x, y) => y.mod - x.mod)); }; q.onerror = () => rej(q.error); }); },
    get: n => run('readonly', s => s.get(n)),
    put: (n, data) => run('readwrite', s => s.put({ name: n, data, size: data.byteLength, mod: Date.now() })),
    del: n => run('readwrite', s => s.delete(n)),
    clear: () => run('readwrite', s => s.clear()),
  };
})();

const lErr = e => window.__toast(e && e.message ? e.message : String(e));
const toBuf = s => new TextEncoder().encode(s).buffer;
const fromBuf = b => new TextDecoder('utf-8').decode(b);
const b64of = ab => { const u = new Uint8Array(ab); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
const MAX_LOCAL = 40 * 1048576;

async function uniqueName(name) {
  const have = new Set((await LDB.list()).map(x => x.name)); if (!have.has(name)) return name;
  const dot = name.lastIndexOf('.'), base = dot > 0 ? name.slice(0, dot) : name, ex = dot > 0 ? name.slice(dot) : '';
  for (let i = 2; ; i++) if (!have.has(`${base} (${i})${ex}`)) return `${base} (${i})${ex}`;
}
const safeName = n => String(n).replace(/[\\/:*?"<>|\x00-\x1f]/g, '_').replace(/[. ]+$/, '').slice(0, 100) || '문서';

/* ---------- 새로 만들기 / 가져오기 ---------- */
async function blankDocx() {
  await needZip(); const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>');
  return z.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
async function blankXlsx() { await needXlsx(); const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, { '!ref': 'A1' }, 'Sheet1'); return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }); }

async function localCreate(kind) {
  const d = new Date(), p = n => String(n).padStart(2, '0');
  const label = { txt: '메모', md: '노트', xlsx: '시트', docx: '문서' }[kind];
  const name = await uniqueName(`${label} ${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}.${kind}`);
  try {
    const data = kind === 'xlsx' ? await blankXlsx() : kind === 'docx' ? await blankDocx() : toBuf('');
    await LDB.put(name, data); localOpen(name);
  } catch (e) { lErr(e); }
}

async function localImport() {
  const r = await nat('pickLocalFile'); if (r.cancel) return; if (r.error) return lErr(r.error);
  try {
    if (r.size > MAX_LOCAL) throw new Error('파일이 너무 커요 (최대 40MB)');
    const res = await fetch('/docs/' + encodeURIComponent(r.path)); if (!res.ok) throw new Error('가져오지 못했어요');
    const name = await uniqueName(safeName(r.name)); await LDB.put(name, await res.arrayBuffer());
    window.__toast('가져왔어요: ' + name); if (typeof showHome === 'function' && tab === 'home') showFiles(); else localOpen(name);
  } catch (e) { lErr(e); }
}

/* ---------- 목록 (홈 화면) ---------- */
async function localList(box) {
  const l = await LDB.list();
  if (!l.length) { box.innerHTML = '<p class="empty small">아직 문서가 없어요. 위에서 새로 만들거나 ‘폰에서 가져오기’ 로 열어 보세요</p>'; return; }
  box.innerHTML = '';
  const LIM = 4, all = box.dataset.all === '1', shown = all ? l : l.slice(0, LIM);
  shown.forEach(f => {
    const d = document.createElement('div'); d.className = 'file';
    d.innerHTML = `<div class="ico t-${esc(ext(f.name))}">${esc(ext(f.name).slice(0, 4).toUpperCase() || 'FILE')}</div><div class="nm"><b>${esc(f.name)}</b><small>${typeLabel(f.name)} · ${kb(f.size)} · ${esc(new Date(f.mod).toLocaleString('ko-KR', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' }))}</small></div><button class="x" aria-label="삭제">×</button>`;
    d.onclick = async ev => { if (ev.target.classList.contains('x')) { if (await ask('"' + f.name + '" 문서를 삭제할까요? (되돌릴 수 없어요)', '삭제', true)) { await LDB.del(f.name); localList(box); } return; } localOpen(f.name); };
    box.appendChild(d);
  });
  if (l.length > LIM) { const m = document.createElement('a'); m.className = 'more'; m.textContent = all ? '접기' : '전체 ' + l.length + '개 보기'; m.onclick = () => { box.dataset.all = all ? '0' : '1'; localList(box); }; box.appendChild(m); }
}

/* ---------- 열기 ---------- */
const lFile = (name, rec) => ({ name, size: rec.size, modified: '', where: 'local', local: true });
function leaveLocal() { activeDoc = ''; renderDocTabs(); tab = 'home'; showFiles(); }

async function localOpen(name) {
  closeSheet();
  const rec = await LDB.get(name); if (!rec) { window.__toast('문서를 찾을 수 없어요'); return showFiles(); }
  const f = lFile(name, rec), e = ext(name);
  tabs.hidden = true; backFn = leaveLocal; setHeader(name, true); $('#fab').hidden = true; trackDoc(f);
  view.className = 'flush'; view.innerHTML = '<p class="empty">여는 중…</p>';
  try {
    if (e === 'xlsx' || e === 'xlsm') { await needXlsx(); return await showXlsx(f, await xlAdapter(f, rec)); }
    if (e === 'docx') return await docxView(f, rec);
    if (e === 'pptx') return await pptxView(f, rec);
    if (e === 'pdf') return await pdfView(f, rec);
    if (T_IMG.includes(e)) return imgView(f, rec);
    if (T_TEXT.includes(e)) return editText(f, fromBuf(rec.data), { save: async t => { await LDB.put(name, toBuf(t)); } });
    view.innerHTML = `<div class="card" style="margin:14px"><h2>${esc(name)}</h2><p>이 형식은 앱에서 열 수 없어요. 다른 앱으로 공유해서 열어 보세요.</p><button class="btn" id="sh">공유</button></div>`;
    $('#sh').onclick = () => localShare(name);
  } catch (err) { lErr(err); showFiles(); }
}

const mimeOfLocal = n => MIME[ext(n)] || 'application/octet-stream';
async function localShare(name) {
  try {
    const rec = await LDB.get(name); window.__toast('준비 중…');
    const r = await nat('saveBytes', name, b64of(rec.data)); if (r.error) throw new Error(r.error);
    Native.shareFile(r.path, mimeOfLocal(name));
  } catch (e) { lErr(e); }
}
async function localToPc(name) {
  if (!linkOn() || !st.session) return window.__toast('설정에서 PC 연결을 켜고 PC 와 연결한 뒤 보낼 수 있어요');
  try {
    const rec = await LDB.get(name); window.__toast('PC 로 보내는 중…');
    const s = await nat('saveBytes', name, b64of(rec.data)); if (s.error) throw new Error(s.error);
    const r = await nat('uploadSaved', base() + '/api/upload?name=' + encodeURIComponent(name), hdr(), s.path);
    if (r.error) throw new Error(r.error); if (r.status !== 200) throw new Error((JSON.parse(r.text || '{}').error) || 'PC 가 받지 못했어요');
    window.__toast('PC 의 받은 파일로 보냈어요');
  } catch (e) { lErr(e); }
}

function imgView(f, rec) {
  const url = URL.createObjectURL(new Blob([rec.data], { type: mimeOfLocal(f.name) }));
  view.innerHTML = `<div class="imgv"><img src="${url}"></div><div class="bar"><button class="btn g" id="sh">공유</button></div>`;
  $('#sh').onclick = () => localShare(f.name);
  const old = backFn; backFn = () => { URL.revokeObjectURL(url); old(); };
}

/* ---------- 워드 ---------- */
const docHtml = body => `<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><style>body{font-family:'Malgun Gothic',sans-serif;margin:14px;line-height:1.6;color:#111;background:#fff;word-break:break-word}table{border-collapse:collapse;margin:8px 0}td,th{border:1px solid #999;padding:4px 8px}img{max-width:100%;height:auto}.s{border:1px solid #bbb;border-radius:8px;padding:14px;margin:12px 0;background:#fafafa}.s h4{margin:0 0 6px;color:#555}</style></head><body>${body}</body></html>`;

function docFrame(f, html, withEdit) {
  view.className = 'flush';
  view.innerHTML = `<iframe sandbox="" id="fr"></iframe><div class="bar"><button class="btn g" id="zo">축소</button><button class="btn g" id="zi">확대</button>${withEdit ? '<button class="btn" id="ed">수정</button>' : ''}<button class="btn g" id="sh">공유</button>${linkOn() && st.session ? '<button class="btn g" id="tp">PC로</button>' : ''}</div>`;
  const fr = $('#fr'); fr.srcdoc = html; let z = 1;
  $('#zo').onclick = () => { z = Math.max(.4, z - .2); fr.style.zoom = z; }; $('#zi').onclick = () => { z = Math.min(3, z + .2); fr.style.zoom = z; };
  $('#sh').onclick = () => localShare(f.name); if ($('#tp')) $('#tp').onclick = () => localToPc(f.name);
}

async function docxView(f, rec) {
  await needMammoth();
  const r = await mammoth.convertToHtml({ arrayBuffer: rec.data.slice(0) });
  docFrame(f, docHtml(r.value || '<p style="color:#888">(내용이 없어요)</p>'), true);
  $('#ed').onclick = async () => showParas(f, await zipAdapter(f, rec, 'docx'));
}

async function pptxView(f, rec) {
  const ad = await zipAdapter(f, rec, 'pptx'), doc = await ad.load();
  const body = doc.slides.map((s, i) => `<div class="s"><h4>슬라이드 ${i + 1}</h4>${s.paras.filter(t => t.trim()).map(t => `<p>${esc(t)}</p>`).join('') || '<p style="color:#999">(글자 없음)</p>'}</div>`).join('');
  docFrame(f, docHtml('<p style="color:#888;font-size:13px">글자만 보여 줘요 (그림·도형은 PC 에서 확인)</p>' + body), true);
  $('#ed').onclick = () => showParas(f, ad);
}

/* 워드/PPT: 원본 zip 안의 xml 에서 글자만 바꾼다 → 서식·그림·표는 그대로 */
async function zipAdapter(f, rec, kind) {
  await needZip();
  const zip = await JSZip.loadAsync(rec.data.slice(0));
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', A = 'http://schemas.openxmlformats.org/drawingml/2006/main', XNS = 'http://www.w3.org/XML/1998/namespace';
  const paths = kind === 'docx' ? ['word/document.xml'] : Object.keys(zip.files).filter(p => /^ppt\/slides\/slide\d+\.xml$/.test(p)).sort((a, b) => parseInt(a.match(/\d+/)[0]) - parseInt(b.match(/\d+/)[0]));
  if (!paths.length || !zip.file(paths[0])) throw new Error('문서 내용을 읽지 못했어요');
  const NS = kind === 'docx' ? W : A, P = 'p', R = 'r', T = 't', pre = kind === 'docx' ? 'w:' : 'a:';
  const parts = [];
  for (const p of paths) parts.push({ path: p, dom: new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xml') });
  const parasOf = part => Array.from(part.dom.getElementsByTagNameNS(NS, P));
  const textOf = p => Array.from(p.getElementsByTagNameNS(NS, T)).map(x => x.textContent).join('');
  const kids = (p, n) => Array.from(p.childNodes).filter(x => x.localName === n && x.namespaceURI === NS);
  function setText(p, text) {
    const runs = kids(p, R).filter(r => r.getElementsByTagNameNS(NS, T).length);
    let run = runs[0];
    if (!run) { run = part0(p).createElementNS(NS, pre + R); const end = kids(p, 'endParaRPr')[0]; end ? p.insertBefore(run, end) : p.appendChild(run); }
    runs.slice(1).forEach(r => { if (!r.getElementsByTagNameNS(NS, 'drawing').length) r.remove(); });
    Array.from(run.getElementsByTagNameNS(NS, T)).forEach(x => x.remove());
    const t = part0(p).createElementNS(NS, pre + T); t.setAttributeNS(XNS, 'xml:space', 'preserve'); t.textContent = text; run.appendChild(t);
  }
  const part0 = p => p.ownerDocument;
  async function commit() {
    for (const part of parts) { let x = new XMLSerializer().serializeToString(part.dom); if (!/^<\?xml/.test(x)) x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + x; zip.file(part.path, x); }
    const data = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
    await LDB.put(f.name, data); rec.data = data;
  }
  return {
    where: '폰',
    load: async () => kind === 'docx' ? { kind, paras: parasOf(parts[0]).map(textOf) } : { kind, slides: parts.map(pt => ({ paras: parasOf(pt).map(textOf) })) },
    edit: async o => {
      const part = parts[o.s || 0], list = parasOf(part), p = list[o.p]; if (!p) throw new Error('문단을 찾을 수 없어요');
      if (o.op === 'add') {
        const np = part.dom.createElementNS(NS, pre + P), ppr = kids(p, 'pPr')[0]; if (ppr) np.appendChild(ppr.cloneNode(true));
        if (o.text) setText(np, o.text); p.parentNode.insertBefore(np, p.nextSibling);
      } else if (o.op === 'del') {
        const par = p.parentNode; if (par.localName === 'tc' && kids(par, P).length === 1) setText(p, ''); else p.remove();
      } else setText(p, o.text);
      await commit();
    },
    share: () => localShare(f.name),
  };
}

/* ---------- 엑셀 ---------- */
async function xlAdapter(f, rec) {
  const macro = ext(f.name) === 'xlsm';
  let wb = XLSX.read(rec.data, { type: 'array', cellFormula: true, cellDates: false });
  const enc = XLSX.utils.encode_cell, dec = XLSX.utils.decode_range;
  const numOf = c => c && (c.t === 'n' || (c.t === 's' && c.v !== '' && !isNaN(Number(c.v)))) ? Number(c.v) : undefined;
  const range = (ws, a, b) => { const s = XLSX.utils.decode_cell(a), e = XLSX.utils.decode_cell(b || a), out = []; for (let r = Math.min(s.r, e.r); r <= Math.max(s.r, e.r); r++) for (let c = Math.min(s.c, e.c); c <= Math.max(s.c, e.c); c++) out.push(numOf(ws[enc({ r, c })])); return out.filter(x => x !== undefined); };
  /* 간단한 수식(SUM/AVERAGE/MIN/MAX/COUNT)은 폰에서도 다시 계산해 값을 채운다 */
  function recalc(ws) {
    for (const a of Object.keys(ws)) {
      if (a[0] === '!') continue; const c = ws[a]; if (!c.f) continue;
      const m = /^(SUM|AVERAGE|MIN|MAX|COUNT)\(\s*\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?\s*\)$/i.exec(c.f.trim()); if (!m) continue;
      const v = range(ws, m[2].toUpperCase() + m[3], m[4] ? m[4].toUpperCase() + m[5] : null); const fn = m[1].toUpperCase();
      const val = fn === 'COUNT' ? v.length : !v.length ? 0 : fn === 'SUM' ? v.reduce((x, y) => x + y, 0) : fn === 'AVERAGE' ? v.reduce((x, y) => x + y, 0) / v.length : fn === 'MIN' ? Math.min(...v) : Math.max(...v);
      c.t = 'n'; c.v = val; delete c.w;
    }
  }
  const build = () => ({ sheets: wb.SheetNames.map(nm => {
    const ws = wb.Sheets[nm]; recalc(ws);
    const ref = ws['!ref'] ? dec(ws['!ref']) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
    const rows = Math.min(300, Math.max(Math.min(ref.e.r + 1, 300) + 10, 30)), cols = Math.min(40, Math.max(Math.min(ref.e.c + 1, 40) + 2, 8));
    const cells = [], raw = [];
    for (let r = 0; r < rows; r++) { cells.push([]); raw.push([]); for (let c = 0; c < cols; c++) { const x = ws[enc({ r, c })]; cells[r][c] = x ? (x.w !== undefined && !x.f ? x.w : x.v !== undefined && x.v !== null ? String(x.v) : x.f ? '=' + x.f : '') : ''; raw[r][c] = x ? (x.f ? '=' + x.f : x.v === undefined || x.v === null ? '' : String(x.v)) : ''; } }
    return { name: nm, rows, cols, cells, raw };
  }) });
  let warned = false;
  return {
    where: '폰',
    load: async () => build(),
    set: async (si, r, c, v) => {
      if (macro) throw new Error('매크로 통합 문서(.xlsm)는 PC 에서 고쳐 주세요');
      if (!warned) { warned = true; if (!await ask('폰에서 고치면 글꼴·색 같은 서식이 단순해질 수 있어요. 값만 바뀌어요. 계속할까요?', '계속')) throw new Error('취소했어요'); }
      const ws = wb.Sheets[wb.SheetNames[si]], a = enc({ r, c }); v = String(v);
      if (v === '') delete ws[a];
      else if (v[0] === '=') ws[a] = { t: 'n', f: v.slice(1) };
      else if (/^-?\d+(\.\d+)?$/.test(v) && !/^-?0\d/.test(v)) ws[a] = { t: 'n', v: Number(v) };
      else ws[a] = { t: 's', v };
      const cur = ws['!ref'] ? dec(ws['!ref']) : { s: { r, c }, e: { r, c } };
      cur.s.r = Math.min(cur.s.r, r); cur.s.c = Math.min(cur.s.c, c); cur.e.r = Math.max(cur.e.r, r); cur.e.c = Math.max(cur.e.c, c); ws['!ref'] = XLSX.utils.encode_range(cur);
      recalc(ws);
      const out = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }); await LDB.put(f.name, out); rec.data = out;
    },
    share: () => localShare(f.name),
  };
}

/* ---------- PDF (보기 전용: 안드로이드 PDF 렌더러로 쪽마다 그림으로) ---------- */
async function pdfView(f, rec) {
  if (rec.size > 25 * 1048576) throw new Error('PDF 가 너무 커요 (최대 25MB)');
  window.__toast('PDF 여는 중…');
  const s = await nat('saveBytes', f.name, b64of(rec.data)); if (s.error) throw new Error(s.error);
  return pdfShow(f, s.path, () => localShare(f.name));
}
async function pdfShow(f, path, share) {
  const w = Math.min(1400, Math.round(screen.width * (window.devicePixelRatio || 2)));
  const first = await nat('pdfPage', path, 0, w); if (first.error) throw new Error(first.error);
  const n = first.pages; view.className = 'flush';
  view.innerHTML = `<div class="pdfv" id="pv"></div><div class="bar"><span class="pg" id="pgn">1 / ${n}</span><button class="btn g" id="sh">공유</button></div>`;
  $('#sh').onclick = share;
  const box = $('#pv'), imgs = [];
  for (let i = 0; i < n; i++) { const im = document.createElement('img'); im.className = 'pdfp'; im.alt = (i + 1) + '쪽'; im.dataset.i = i; box.appendChild(im); imgs.push(im); }
  imgs[0].src = '/docs/' + encodeURIComponent(first.img);
  let busy = false; const queue = [];
  const pump = async () => { if (busy) return; busy = true; while (queue.length) { const im = queue.shift(); if (im.getAttribute('src')) continue; const r = await nat('pdfPage', path, +im.dataset.i, w); if (r.img) im.src = '/docs/' + encodeURIComponent(r.img); } busy = false; };
  const io = new IntersectionObserver(es => es.forEach(e => { if (e.isIntersecting) { queue.push(e.target); io.unobserve(e.target); pump(); $('#pgn') && ($('#pgn').textContent = (+e.target.dataset.i + 1) + ' / ' + n); } }), { root: box, rootMargin: '600px 0px' });
  imgs.forEach(im => { im.style.minHeight = '60vh'; io.observe(im); });
}
/* ---------- 저장 공간 (설정) ---------- */
async function localUsage() { const l = await LDB.list(); return { n: l.length, size: l.reduce((a, x) => a + x.size, 0) }; }

/* ---------- PC 파일 탐색기 (폰 설정에서 켜고, PC 에서도 허용해야 동작 · 읽기 전용 · 골라서 내 문서로 가져오기) ---------- */
const browseOn = () => linkOn() && localStorage.getItem('pcbrowse') === '1';
async function showBrowse(path) {
  closeSheet(); tabs.hidden = true; $('#fab').hidden = true; view.className = ''; setHeader('PC 파일 찾아보기', true);
  backFn = () => { tab = 'home'; showFiles(); };
  view.innerHTML = '<p class="empty">불러오는 중…</p>';
  let j;
  try {
    const r = await api('/api/fs' + (path ? '?path=' + encodeURIComponent(path) : '')); j = JSON.parse(r.text || '{}');
    if (r.status !== 200) throw new Error(j.error || '열지 못했어요');
  } catch (e) { window.__toast(e.message); view.innerHTML = `<p class="empty">${esc(e.message)}</p>`; return; }
  const cur = j.path || '', crumbs = cur ? cur.split('\\').filter(Boolean) : [];
  view.innerHTML = `<div class="path">${cur ? '<button class="chip" data-p="">내 PC</button>' + crumbs.map((c, i) => `<button class="chip" data-p="${esc(crumbs.slice(0, i + 1).join('\\') + (i === 0 ? '\\' : ''))}">${esc(c)}</button>`).join('<span>›</span>') : '<b>내 PC</b>'}</div><div id="fl"></div><p class="hint">PC 의 파일을 눌러 <b>내 문서로 가져와서</b> 열어요 (읽기 전용 · 최대 200MB)</p>`;
  view.querySelectorAll('.path .chip').forEach(b => b.onclick = () => showBrowse(b.dataset.p));
  const box = $('#fl');
  if (cur && j.parent !== undefined) { const up = document.createElement('div'); up.className = 'file'; up.innerHTML = '<div class="ico t-dir">↰</div><div class="nm"><b>위로</b><small>' + esc(j.parent || '내 PC') + '</small></div>'; up.onclick = () => showBrowse(j.parent); box.appendChild(up); }
  if (!j.items.length) box.insertAdjacentHTML('beforeend', '<p class="empty small">비어 있어요</p>');
  j.items.forEach(it => {
    const d = document.createElement('div'); d.className = 'file';
    d.innerHTML = it.dir ? `<div class="ico t-dir">▸</div><div class="nm"><b>${esc(it.name)}</b><small>폴더${it.modified ? ' · ' + esc(it.modified) : ''}</small></div>` : `<div class="ico t-${esc(ext(it.name))}">${esc(ext(it.name).slice(0, 4).toUpperCase() || 'FILE')}</div><div class="nm"><b>${esc(it.name)}</b><small>${kb(it.size)} · ${esc(it.modified)}</small></div>`;
    d.onclick = () => it.dir ? showBrowse(it.path) : browsePull(it);
    box.appendChild(d);
  });
  if (l.length > LIM) { const m = document.createElement('a'); m.className = 'more'; m.textContent = all ? '접기' : '전체 ' + l.length + '개 보기'; m.onclick = () => { box.dataset.all = all ? '0' : '1'; localList(box); }; box.appendChild(m); }
}
async function browsePull(it) {
  if (it.size > MAX_LOCAL) return window.__toast('너무 커요 (최대 40MB)');
  if (!await ask('"' + it.name + '" (' + kb(it.size) + ') 을(를) 폰의 내 문서로 가져올까요?', '가져오기')) return;
  try {
    window.__toast('가져오는 중…');
    const r = await nat('download', base() + '/api/fs/get?path=' + encodeURIComponent(it.path), hdr(), it.name);
    if (r.error) throw new Error(r.error); if (r.status !== 200) throw new Error(r.text || 'PC 가 허용하지 않았어요');
    const res = await fetch('/docs/' + encodeURIComponent(r.path)); if (!res.ok) throw new Error('가져오지 못했어요');
    const name = await uniqueName(safeName(it.name)); await LDB.put(name, await res.arrayBuffer());
    window.__toast('가져왔어요: ' + name); localOpen(name);
  } catch (e) { lErr(e); }
}
/* ---------- 클립보드 공유 (누를 때만, PC 에서도 허용·확인) ---------- */
const clipOn = () => linkOn() && localStorage.getItem('pcclip') === '1';
async function clipFromPc() {
  if (!st.session) return window.__toast('PC 와 연결한 뒤 쓸 수 있어요');
  try {
    window.__toast('PC 에서 허용을 기다려요…');
    const r = await api('/api/clip'); const j = JSON.parse(r.text || '{}'); if (r.status !== 200) throw new Error(j.error || '가져오지 못했어요');
    if (!j.text) return window.__toast('PC 클립보드가 비어 있어요');
    const c = await nat('clipSet', j.text); if (c.error) throw new Error(c.error);
    window.__toast('폰 클립보드에 넣었어요 (' + j.text.length + '자)');
  } catch (e) { lErr(e); }
}
async function clipToPc() {
  if (!st.session) return window.__toast('PC 와 연결한 뒤 쓸 수 있어요');
  try {
    const c = await nat('clipGet'); if (c.error) throw new Error(c.error);
    if (!c.text) return window.__toast('폰 클립보드가 비어 있어요');
    if (!await ask('폰 클립보드 글(' + c.text.length + '자)을 PC 로 보낼까요?', '보내기')) return;
    window.__toast('PC 에서 허용을 기다려요…');
    const r = await api('/api/clip', 'PUT', c.text, { 'Content-Type': 'text/plain; charset=utf-8' });
    if (r.status !== 200) throw new Error((JSON.parse(r.text || '{}').error) || '보내지 못했어요');
    window.__toast('PC 클립보드에 넣었어요');
  } catch (e) { lErr(e); }
}