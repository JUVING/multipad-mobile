'use strict';
/* Multi Pad 모바일 — 폰 안에서 문서를 보고·만들고·고친다 (PC 연결 없이 동작하는 이 앱의 중심 기능).
   파일은 앱 안(IndexedDB)에 보관하고, 밖으로는 공유(내보내기)할 때만 나간다.
   워드/PPT 는 원본 파일을 그대로 두고 글자만 바꿔서(서식 유지), 엑셀은 칸 값을 고쳐 저장한다. */

/* ---------- 필요한 라이브러리는 쓸 때 불러온다 (시작 속도) ---------- */
const _libs = {};
const needLib = name => _libs[name] || (_libs[name] = new Promise((res, rej) => { const s = document.createElement('script'); s.src = 'lib/' + name; s.onload = res; s.onerror = () => { delete _libs[name]; rej(new Error('도구를 불러오지 못했어요')); }; document.head.appendChild(s); }));
const needZip = () => needLib('jszip.min.js');
const needXlsx = () => needLib('xlsx.full.min.js');
/* 조작된 엑셀 파일이 앱 전체의 공용 값(Object.prototype)을 바꾸지 못하게, 읽은 뒤 끼어든 값은 지운다 */
const readXlsx = (d, o) => { try { return XLSX.read(d, o); } finally { for (const k of Object.keys(Object.prototype)) delete Object.prototype[k]; } };
const needMammoth = () => needLib('mammoth.browser.min.js');
const needPptx = () => needLib('pptx.js');
const openZip = async b => { await needZip(); try { return await JSZip.loadAsync(b); } catch (e) { throw new Error('파일이 손상됐거나 암호가 걸려 있어 열 수 없어요'); } };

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
/* 큰 파일도 폰 메모리가 모자라지 않게 3MB 씩 나눠 앱 임시 폴더에 쓴다 */
async function saveLocal(name, data) {
  const u8 = new Uint8Array(data), CH = 3 * 1048576;
  if (typeof Native.saveChunk !== 'function') return nat('saveBytes', name, b64of(data));
  let r = null;
  for (let o = 0; o === 0 || o < u8.length; o += CH) { r = await nat('saveChunk', name, b64of(u8.slice(o, o + CH)), o === 0); if (r.error) return r; }
  return r;
}
const maxMb = () => { const v = +localStorage.getItem('maxmb'); return [40, 100, 200].includes(v) ? v : 40; };
const MAX_LOCAL_F = () => maxMb() * 1048576;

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
    if (r.size > MAX_LOCAL_F()) throw new Error('파일이 너무 커요 (설정에서 최대 크기를 늘릴 수 있어요: 지금 ' + maxMb() + 'MB)');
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
    d.innerHTML = `<div class="ico t-${esc(ext(f.name))}">${esc(ext(f.name).slice(0, 4).toUpperCase() || 'FILE')}</div><div class="nm"><b>${esc(f.name)}</b><small>${typeLabel(f.name)} · ${kb(f.size)} · ${esc(new Date(f.mod).toLocaleString('ko-KR', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' }))}</small></div><button class="x" aria-label="더 보기">⋮</button>`;
    d.onclick = ev => { if (ev.target.classList.contains('x')) { ev.stopPropagation(); return localMenu(f, box); } localOpen(f.name); };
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
    const r = await saveLocal(name, rec.data); if (r.error) throw new Error(r.error);
    Native.shareFile(r.path, mimeOfLocal(name));
  } catch (e) { lErr(e); }
}
async function localToPc(name) {
  if (!linkOn() || !st.session) return window.__toast('설정에서 PC 연결을 켜고 PC 와 연결한 뒤 보낼 수 있어요');
  try {
    const rec = await LDB.get(name); window.__toast('PC 로 보내는 중…');
    const s = await saveLocal(name, rec.data); if (s.error) throw new Error(s.error);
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
  await openZip(rec.data.slice(0)); await needMammoth();
  const r = await mammoth.convertToHtml({ arrayBuffer: rec.data.slice(0) });
  docFrame(f, docHtml(r.value || '<p style="color:#888">(내용이 없어요)</p>'), true);
  $('#ed').onclick = async () => showParas(f, await zipAdapter(f, rec, 'docx'));
}

/* PPT: 원본 배치 그대로 (그림·도형·표). 그리지 못하는 파일은 글자만 보여 준다. */
async function pptxView(f, rec) {
  const edit = async () => showParas(f, await zipAdapter(f, rec, 'pptx'));
  try { return await pptShow(f, rec.data.slice(0), edit, () => localShare(f.name), linkOn() && st.session ? () => localToPc(f.name) : null); } catch (e) { console.warn('pptx', e); }
  const doc = await (await zipAdapter(f, rec, 'pptx')).load();
  const body = doc.slides.map((s, i) => `<div class="s"><h4>슬라이드 ${i + 1}</h4>${s.paras.filter(t => t.trim()).map(t => `<p>${esc(t)}</p>`).join('') || '<p style="color:#999">(글자 없음)</p>'}</div>`).join('');
  docFrame(f, docHtml('<p style="color:#888;font-size:13px">그림을 그리지 못해 글자만 보여 줘요</p>' + body), true);
  $('#ed').onclick = edit;
}
async function pptShow(f, buf, edit, share, toPc) {
  await needPptx();
  const box = document.createElement('div');
  view.className = 'flush'; view.innerHTML = ''; view.appendChild(box);
  view.insertAdjacentHTML('beforeend', `<div class="bar"><span class="pg" id="pgn"></span><button class="btn g" id="zo">축소</button><button class="btn g" id="zi">확대</button><button class="btn" id="ed">수정</button><button class="btn g" id="sh">공유</button>${toPc ? '<button class="btn g" id="tp">PC로</button>' : ''}</div>`);
  const pgn = $('#pgn'), v = await PPTX.show(box, buf, (i, n) => { pgn.textContent = i + ' / ' + n; });
  if (!box.isConnected) return v.close();                      // 여는 동안 다른 화면으로 나갔으면 정리만
  const end = new MutationObserver(() => { if (!box.isConnected) { end.disconnect(); v.close(); } }); end.observe(view, { childList: true });
  $('#zo').onclick = () => v.zoom(.8); $('#zi').onclick = () => v.zoom(1.25); $('#ed').onclick = edit; $('#sh').onclick = share; if (toPc) $('#tp').onclick = toPc;
}

/* 워드/PPT: 원본 zip 안의 xml 에서 글자만 바꾼다 → 서식·그림·표는 그대로 */
async function zipAdapter(f, rec, kind) {
  await needZip();
  const zip = await openZip(rec.data.slice(0));
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', A = 'http://schemas.openxmlformats.org/drawingml/2006/main', XNS = 'http://www.w3.org/XML/1998/namespace';
  const paths = kind === 'docx' ? ['word/document.xml'] : Object.keys(zip.files).filter(p => /^ppt\/slides\/slide\d+\.xml$/.test(p)).sort((a, b) => parseInt(a.match(/\d+/)[0]) - parseInt(b.match(/\d+/)[0]));
  if (kind === 'pptx') { await needPptx(); const o = await PPTX.order(zip); paths.sort((a, b) => (o.indexOf(a) + 1 || 1e6) - (o.indexOf(b) + 1 || 1e6)); }   // 보이는 순서와 같은 번호로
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
  let wb = readXlsx(rec.data, { type: 'array', cellFormula: true, cellDates: false });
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
  const s = await saveLocal(f.name, rec.data); if (s.error) throw new Error(s.error);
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
  if (it.size > MAX_LOCAL_F()) return window.__toast('너무 커요 (설정에서 최대 크기를 늘릴 수 있어요: 지금 ' + maxMb() + 'MB)');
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
/* ---------- 달력: PC 캘린더와 같은 입력 항목(종일·할 일·D-day·장소·비용·반복·알림·메모)과 월 보기 ---------- */
let calCur = new Date(); calCur.setDate(1); calCur.setHours(0, 0, 0, 0);
let calSel = new Date(); calSel.setHours(0, 0, 0, 0);
const dkey = d => d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
const kdate = k => { const [y, m, d] = k.split('-').map(Number); return new Date(y, m - 1, d); };
const addD = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
const dayDiff = (a, b) => Math.round((new Date(b.getFullYear(), b.getMonth(), b.getDate()) - new Date(a.getFullYear(), a.getMonth(), a.getDate())) / 86400000);
const evSpan = e => dayDiff(kdate((e.Start || '').slice(0, 10)), kdate((e.End || e.Start || '').slice(0, 10)));
const NTHDOW = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const daysIn = (y, m) => new Date(y, m + 1, 0).getDate();

/* 반복 일정의 시작 날짜들 (범위 안) */
function occStarts(e, from, to) {
  const S = kdate((e.Start || '').slice(0, 10)), r = e.Recur, out = [], span = evSpan(e);
  const ex = new Set((e.Exceptions || []).map(x => String(x).slice(0, 10)));
  const lo = addD(from, -span), until = r && r.Until ? kdate(String(r.Until).slice(0, 10)) : null;
  const lim = until && until < to ? until : to; let n = 0;
  const push = d => { n++; if (d >= lo && d <= lim && !ex.has(dkey(d))) out.push(d); };
  const maxN = r && r.Count > 0 ? r.Count : 1e9;
  if (!r || !r.Kind || r.Kind === 'None') { if (S >= lo && S <= to) out.push(S); return out; }
  const iv = Math.max(1, r.Interval || 1);
  if (r.Kind === 'Daily') { for (let d = S, g = 0; d <= lim && n < maxN && g < 5000; d = addD(d, iv), g++) push(d); }
  else if (r.Kind === 'Weekly') {
    const bits = r.WeekDays || (1 << S.getDay()), ws = addD(S, -S.getDay());
    for (let d = S, g = 0; d <= lim && n < maxN && g < 20000; d = addD(d, 1), g++) { if (!(bits & (1 << d.getDay()))) continue; if (Math.floor(dayDiff(ws, d) / 7) % iv !== 0) continue; push(d); }
  } else if (r.Kind === 'MonthlyDay' || r.Kind === 'MonthlyNth') {
    for (let k = 0, g = 0; g < 1200; k += iv, g++) {
      const y = S.getFullYear() + Math.floor((S.getMonth() + k) / 12), m = (S.getMonth() + k) % 12; if (new Date(y, m, 1) > lim || n >= maxN) break;
      let d = null;
      if (r.Kind === 'MonthlyDay') { const md = r.MonthDay === -1 ? daysIn(y, m) : (r.MonthDay || S.getDate()); if (md <= daysIn(y, m)) d = new Date(y, m, md); }
      else { const dow = NTHDOW.indexOf(r.NthWeekday); const list = []; for (let x = 1; x <= daysIn(y, m); x++) if (new Date(y, m, x).getDay() === dow) list.push(x); const x = r.Nth === -1 ? list[list.length - 1] : list[r.Nth - 1]; if (x) d = new Date(y, m, x); }
      if (d && d >= S) push(d);
    }
  } else if (r.Kind === 'Yearly') {
    for (let k = 0, g = 0; g < 200; k += iv, g++) { const y = S.getFullYear() + k; if (new Date(y, 0, 1) > lim || n >= maxN) break; if (S.getDate() <= daysIn(y, S.getMonth())) push(new Date(y, S.getMonth(), S.getDate())); }
  } else if (S >= lo && S <= to) out.push(S);   // 음력 반복 등은 시작일만 보여 준다 (PC 에서 확인)
  return out;
}
/* 날짜별 일정 {키: [{e, 시작날짜}]} */
function calMap(from, to) {
  const M = {};
  calLoad().forEach(e => {
    if (e.Deleted || !e.Start) return; const span = evSpan(e);
    occStarts(e, from, to).forEach(s => { for (let i = 0; i <= span; i++) { const d = addD(s, i); if (d >= from && d <= to) (M[dkey(d)] = M[dkey(d)] || []).push({ e, s }); } });
  });
  Object.values(M).forEach(a => a.sort((x, y) => (x.e.AllDay ? '' : x.e.Start || '') < (y.e.AllDay ? '' : y.e.Start || '') ? -1 : 1));
  return M;
}
/* ---- #태그: PC 의 Pad Calendar 와 같은 규칙으로 색을 정한다 (일정 개별 색 > 첫 번째 태그 색 > 기본색) ---- */
const TAG_RE = /(^|[^\p{L}\p{N}_#])#([\p{L}\p{N}_]+)/gu;
const tagsOf = (...texts) => { const l = []; texts.forEach(t => { if (!t || String(t).indexOf('#') < 0) return; for (const m of String(t).matchAll(TAG_RE)) if (!l.some(x => x.toLowerCase() === m[2].toLowerCase())) l.push(m[2]); }); return l; };
const TAG_DEF = { '출장': '#F76B15', '회의': '#3E63DD', '개인': '#30A46C', '중요': '#E5484D' };
const tagReg = () => { try { const j = JSON.parse(localStorage.getItem('tagcol') || 'null'); return j && Object.keys(j).length ? j : TAG_DEF; } catch (e) { return TAG_DEF; } };
function tagAuto(tag) { let h = 2166136261; for (const c of tag.toLowerCase()) h = Math.imul(h ^ c.charCodeAt(0), 16777619) >>> 0; const hue = h % 360, a = 0.55 * 0.45, F = n => { const k = (n + hue / 30) % 12, v = 0.45 - a * Math.max(-1, Math.min(Math.min(k - 3, 9 - k), 1)); return Math.round(v * 255).toString(16).padStart(2, '0'); }; return '#' + F(0) + F(8) + F(4); }
const tagColor = t => { const r = tagReg(); for (const k of Object.keys(r)) if (k.toLowerCase() === t.toLowerCase() && r[k]) return r[k]; return tagAuto(t); };
const evColor = e => { if (/^#[0-9a-fA-F]{6}$/.test(e.Color || '')) return e.Color; const t = tagsOf(e.Title, e.Memo); return t.length ? tagColor(t[0]) : '#2689f5'; };
const evTime = e => e.AllDay ? '종일' : (e.Start || '').slice(11, 16) + (e.End && e.End.slice(11, 16) !== (e.Start || '').slice(11, 16) && (e.End || '').slice(0, 10) === (e.Start || '').slice(0, 10) ? '~' + e.End.slice(11, 16) : '');
const tagless = t => String(t || '').replace(/\s*#\S+/g, '').trim() || String(t || '');

function showCalendar() {
  closeSheet(); tabs.hidden = true; $('#fab').hidden = true; view.className = ''; setHeader('일정', true); backFn = () => { tab = 'home'; showFiles(); };
  const y = calCur.getFullYear(), m = calCur.getMonth(), first = new Date(y, m, 1), start = new Date(y, m, 1 - first.getDay()), end = addD(start, 41), today = dkey(new Date()), sel = dkey(calSel), M = calMap(start, end);
  /* 기간 일정은 주마다 이어진 막대로 그린다 (칸을 넘어 이어짐) */
  const occ = []; calLoad().forEach(e => { if (e.Deleted || !e.Start) return; const sp = evSpan(e); occStarts(e, start, end).forEach(s => occ.push({ e, a: s, b: addD(s, sp) })); });
  occ.sort((p, q) => p.a - q.a || (q.b - q.a) - (p.b - p.a));
  let wk = '';
  for (let w = 0; w < 6; w++) {
    const w0 = addD(start, w * 7), w1 = addD(w0, 6), segs = [];
    occ.forEach(o => { if (o.b < w0 || o.a > w1) return; const c0 = Math.max(0, dayDiff(w0, o.a)), c1 = Math.min(6, dayDiff(w0, o.b)); segs.push({ o, c0, c1, l: o.a < w0, r: o.b > w1 }); });
    const lanes = []; segs.forEach(sg => { let k = 0; while (lanes[k] && lanes[k].some(x => !(sg.c1 < x.c0 || sg.c0 > x.c1))) k++; (lanes[k] = lanes[k] || []).push(sg); sg.lane = k; });
    const MAXL = 3, hid = Array(7).fill(0); segs.forEach(sg => { if (sg.lane >= MAXL) for (let c = sg.c0; c <= sg.c1; c++) hid[c]++; });
    let h = '';
    for (let c = 0; c < 7; c++) { const d = addD(w0, c), k = dkey(d); h += `<div class="dn${d.getMonth() !== m ? ' o' : ''}${k === today ? ' t' : ''}${k === sel ? ' s' : ''}${c === 0 ? ' sun' : c === 6 ? ' sat' : ''}" style="grid-column:${c + 1};grid-row:1" data-k="${k}">${d.getDate()}${hid[c] ? `<small>+${hid[c]}</small>` : ''}</div>`; }
    segs.filter(sg => sg.lane < MAXL).forEach(sg => { const e = sg.o.e; h += `<div class="bar5${sg.l ? ' cl' : ''}${sg.r ? ' cr' : ''}${e.IsTodo && e.Done ? ' dn2' : ''}" style="grid-column:${sg.c0 + 1}/${sg.c1 + 2};grid-row:${sg.lane + 2};background:${evColor(e)}" data-id="${esc(e.Id)}">${esc(tagless(e.Title))}</div>`; });
    wk += `<div class="wk" data-w="${w}" style="grid-template-rows:auto repeat(${MAXL},17px)">${h}</div>`;
  }
  view.innerHTML = `<div class="cal-h"><button id="cp">‹</button><b id="ct0">${y}년 ${m + 1}월</b><button id="cn">›</button><button id="ctd" class="tx">오늘</button></div><div class="cal-g"><div class="wd"><span class="sun">일</span><span>월</span><span>화</span><span>수</span><span>목</span><span>금</span><span class="sat">토</span></div>${wk}</div>
    <h3 class="sec">${calSel.getMonth() + 1}월 ${calSel.getDate()}일 (${'일월화수목금토'[calSel.getDay()]}) <span class="act" id="ca">＋ 일정 추가</span></h3><div id="cl"></div>`;
  $('#cp').onclick = () => { calCur = new Date(y, m - 1, 1); showCalendar(); }; $('#cn').onclick = () => { calCur = new Date(y, m + 1, 1); showCalendar(); };
  $('#ctd').onclick = () => { calCur = new Date(); calCur.setDate(1); calSel = new Date(); calSel.setHours(0, 0, 0, 0); showCalendar(); };
  const byId = id => calLoad().find(x => x.Id === id);
  view.querySelectorAll('.wk').forEach(el => el.onclick = ev => {
    const bar = ev.target.closest('.bar5'); if (bar) { const e = byId(bar.dataset.id); if (e) { calSel = kdate(dkey(calSel)); calEdit(e); } return; }
    const r = el.getBoundingClientRect(), c = Math.max(0, Math.min(6, Math.floor((ev.clientX - r.left) / (r.width / 7)))); calSel = addD(addD(start, +el.dataset.w * 7), c);
    if (calSel.getMonth() !== m) calCur = new Date(calSel.getFullYear(), calSel.getMonth(), 1); showCalendar();
  });
  $('#ca').onclick = () => calEdit(null);
  const box = $('#cl'), list = M[sel] || [];
  if (!list.length) box.innerHTML = '<p class="empty small">이 날은 일정이 없어요</p>';
  list.forEach(({ e }) => { const d = document.createElement('div'); d.className = 'file'; d.innerHTML = `<div class="bar4" style="background:${evColor(e)}"></div><div class="nm"><b>${e.IsTodo ? (e.Done ? '☑ ' : '☐ ') : ''}${esc(e.Title || '(제목 없음)')}</b><small>${esc(e.Start.slice(5, 10).replace('-', '/'))}${(e.End || '').slice(0, 10) !== (e.Start || '').slice(0, 10) ? ' ~ ' + esc(e.End.slice(5, 10).replace('-', '/')) : ''} · ${esc(evTime(e))}${e.Location ? ' · ' + esc(e.Location) : ''}${e.Recur && e.Recur.Kind && e.Recur.Kind !== 'None' ? ' · 반복' : ''}${e.Source === 'mobile' ? '' : ' · PC'}</small></div>`; d.onclick = () => calEdit(e); box.appendChild(d); });
}
const ALARMS = [[0, '정시'], [5, '5분 전'], [10, '10분 전'], [15, '15분 전'], [30, '30분 전'], [60, '1시간 전'], [1440, '1일 전']];
const REPS = [['', '반복 안 함'], ['Daily', '매일'], ['Weekly', '매주'], ['MonthlyDay', '매월 (같은 날짜)'], ['MonthlyNth', '매월 (N번째 요일)'], ['MonthEnd', '매월 말일'], ['Yearly', '매년']];

/* 일정 등록/수정/삭제 (e=null 이면 새 일정). 폼 항목은 PC 의 일정 편집 창과 같다 */
function calEdit(e) {
  closeSheet();
  const n = new Date(), base = new Date(calSel); if (!e) base.setHours(n.getHours() + 1, 0, 0, 0);
  const S = e ? (e.Start || '') : isoLocal(base), E = e ? (e.End || e.Start || '') : isoLocal(new Date(base.getTime() + 3600000));
  const r = e && e.Recur && e.Recur.Kind && e.Recur.Kind !== 'None' ? e.Recur : null, lunar = r && r.Kind === 'LunarYearly';
  const rk = !r ? '' : lunar ? 'Lunar' : r.Kind === 'MonthlyDay' && r.MonthDay === -1 ? 'MonthEnd' : r.Kind;
  const bits = r && r.WeekDays ? r.WeekDays : 1 << kdate(S.slice(0, 10)).getDay(), al = new Set(e && e.Reminders ? e.Reminders : []);
  const ek = r && r.Until ? 'until' : r && r.Count > 0 ? 'count' : 'none';
  const s = document.createElement('div'); s.className = 'sheet tall';
  s.innerHTML = `<div><h3>${e ? '일정 편집' : '새 일정'}</h3>
    <label>제목 <small>(#태그 가능)</small></label><input type="text" id="ct" value="${esc(e ? e.Title || '' : '')}" placeholder="제목">
    <div id="tagrow" class="chips2"></div>
    <div class="ck"><label><input type="checkbox" id="k-all" ${e && e.AllDay ? 'checked' : ''}> 종일</label><label><input type="checkbox" id="k-todo" ${e && e.IsTodo ? 'checked' : ''}> 할 일</label><label id="l-done"><input type="checkbox" id="k-done" ${e && e.Done ? 'checked' : ''}> 완료</label><label><input type="checkbox" id="k-dd" ${e && e.DDay ? 'checked' : ''}> D-day 표시</label></div>
    <label>일시</label><div class="two"><input type="date" id="sd" value="${S.slice(0, 10)}"><input type="time" id="st" value="${S.slice(11, 16) || '09:00'}"></div><div class="two"><input type="date" id="ed" value="${E.slice(0, 10)}"><input type="time" id="et" value="${E.slice(11, 16) || '10:00'}"></div>
    <label>장소</label><input type="text" id="loc" value="${esc(e ? e.Location || '' : '')}">
    <label>비용 <small>(음수는 차감)</small></label><input type="text" id="amt" inputmode="decimal" value="${e && e.Amount != null ? e.Amount : ''}" placeholder="예: 30000">
    <label>반복</label><select id="rep">${REPS.map(([v, t]) => `<option value="${v}" ${rk === v ? 'selected' : ''}>${t}</option>`).join('')}${lunar ? '<option value="Lunar" selected>음력 매년 (PC 에서 수정)</option>' : ''}</select>
    <div id="rbox"><label>간격 <small>(매 N 일/주/개월/년)</small></label><input type="number" id="riv" min="1" max="99" value="${r ? r.Interval || 1 : 1}">
      <div id="rdays" class="chips2">${'일월화수목금토'.split('').map((t, i) => `<button type="button" data-b="${1 << i}" class="${bits & (1 << i) ? 'on' : ''}">${t}</button>`).join('')}</div>
      <label>반복 끝</label><select id="rend"><option value="none" ${ek === 'none' ? 'selected' : ''}>끝 없음</option><option value="until" ${ek === 'until' ? 'selected' : ''}>날짜까지</option><option value="count" ${ek === 'count' ? 'selected' : ''}>횟수</option></select>
      <input type="date" id="runtil" value="${r && r.Until ? String(r.Until).slice(0, 10) : dkey(addD(kdate(S.slice(0, 10)), 90))}"><input type="number" id="rcnt" min="1" value="${r && r.Count > 0 ? r.Count : 10}"></div>
    <label>알림</label><div id="als" class="chips2">${ALARMS.map(([m, t]) => `<button type="button" data-m="${m}" class="${al.has(m) ? 'on' : ''}">${t}</button>`).join('')}</div>
    <label>메모</label><textarea id="memo" rows="3">${esc(e ? e.Memo || '' : '')}</textarea>
    <div class="row"><button class="btn g" id="cc">취소</button><button class="btn" id="co">확인</button></div>${e ? '<button class="btn d" id="cd">삭제</button>' : ''}</div>`;
  document.body.appendChild(s); const q = x => s.querySelector(x);
  // 태그 칩: 누르면 제목에 #태그 를 넣고/빼며, PC 달력과 같은 색으로 보인다 (직접 #태그 를 써도 된다)
  const tagList = () => { const m = new Map(); Object.keys(tagReg()).forEach(k => m.set(k.toLowerCase(), k)); calLoad().forEach(ev => tagsOf(ev.Title, ev.Memo).forEach(t => { if (!m.has(t.toLowerCase())) m.set(t.toLowerCase(), t); })); return [...m.values()].slice(0, 24); };
  const paintTags = () => {
    const cur = tagsOf(q('#ct').value).map(x => x.toLowerCase());
    q('#tagrow').innerHTML = tagList().map(t => { const on = cur.includes(t.toLowerCase()), c = tagColor(t); return `<button type="button" data-t="${esc(t)}" class="${on ? 'on' : ''}" style="border-color:${c};${on ? 'background:' + c + ';color:#fff' : 'color:' + c}">#${esc(t)}</button>`; }).join('');
    q('#tagrow').querySelectorAll('button').forEach(b => b.onclick = () => {
      const t = b.dataset.t, inp = q('#ct'), src = '\\s*#' + t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?![\\p{L}\\p{N}_])';
      if (new RegExp(src, 'iu').test(inp.value)) inp.value = inp.value.replace(new RegExp(src, 'giu'), '').trim(); else inp.value = (inp.value.trim() + ' #' + t).trim();
      paintTags();
    });
  };
  q('#ct').addEventListener('input', paintTags); paintTags();
  const sync = () => { const all = q('#k-all').checked; q('#st').style.display = q('#et').style.display = all ? 'none' : ''; q('#l-done').style.display = q('#k-todo').checked ? '' : 'none'; const v = q('#rep').value; q('#rbox').style.display = v && v !== 'Lunar' ? '' : 'none'; q('#rdays').style.display = v === 'Weekly' ? '' : 'none'; q('#runtil').style.display = q('#rend').value === 'until' ? '' : 'none'; q('#rcnt').style.display = q('#rend').value === 'count' ? '' : 'none'; };
  ['#k-all', '#k-todo', '#rep', '#rend'].forEach(x => q(x).onchange = sync); sync();
  q('#sd').onchange = () => { if (q('#ed').value < q('#sd').value) q('#ed').value = q('#sd').value; };
  s.querySelectorAll('#rdays button,#als button').forEach(b => b.onclick = () => b.classList.toggle('on'));
  const done = () => { s.remove(); if (document.querySelector('.cal-g')) showCalendar(); else if (tab === 'home') showFiles(); };
  q('#cc').onclick = () => s.remove();
  q('#co').onclick = () => {
    const t = q('#ct').value.trim(), all = q('#k-all').checked, sd = q('#sd').value, ed0 = q('#ed').value || sd; if (!t || !sd) return window.__toast('제목과 날짜를 입력해 주세요');
    let A = sd + 'T' + (all ? '00:00' : q('#st').value || '00:00') + ':00', B = (ed0 < sd ? sd : ed0) + 'T' + (all ? '00:00' : q('#et').value || '00:00') + ':00'; if (B < A) B = A;
    const av = q('#amt').value.replace(/[,\s]/g, ''); if (av && isNaN(Number(av))) return window.__toast('비용은 숫자로 입력해 주세요');
    const l = calLoad(), x = e ? l.find(z => z.Id === e.Id) : { Id: Array.from(crypto.getRandomValues(new Uint8Array(8))).map(b => b.toString(16).padStart(2, '0')).join(''), Source: 'mobile' };
    if (!x) return s.remove();
    Object.assign(x, { Title: t, Start: A, End: B, AllDay: all, IsTodo: q('#k-todo').checked, Done: q('#k-todo').checked && q('#k-done').checked, DDay: q('#k-dd').checked, Location: q('#loc').value.trim() || null, Memo: q('#memo').value.trim() || null, Amount: av ? Number(av) : null, Reminders: [...s.querySelectorAll('#als button.on')].map(b => +b.dataset.m), Modified: nowTicks() });
    const rv = q('#rep').value;
    if (rv !== 'Lunar') {
      if (!rv) x.Recur = null;
      else {
        const sdt = kdate(sd), rr = { Kind: rv === 'MonthEnd' ? 'MonthlyDay' : rv, Interval: Math.max(1, Math.min(99, +q('#riv').value || 1)), WeekDays: 0, MonthDay: rv === 'MonthEnd' ? -1 : rv === 'MonthlyDay' ? sdt.getDate() : 0, Nth: 0, NthWeekday: 'Sunday', LunarMonth: 0, LunarDay: 0, LunarLeap: false, Until: null, Count: 0 };
        if (rv === 'Weekly') rr.WeekDays = [...s.querySelectorAll('#rdays button.on')].reduce((a, b) => a | +b.dataset.b, 0) || (1 << sdt.getDay());
        if (rv === 'MonthlyNth') { const nth = Math.ceil(sdt.getDate() / 7); rr.Nth = sdt.getDate() + 7 > daysIn(sdt.getFullYear(), sdt.getMonth()) && nth >= 4 ? -1 : nth; rr.NthWeekday = NTHDOW[sdt.getDay()]; }
        const ek2 = q('#rend').value; if (ek2 === 'until') rr.Until = q('#runtil').value + 'T00:00:00'; if (ek2 === 'count') rr.Count = Math.max(1, +q('#rcnt').value || 1);
        x.Recur = rr;
      }
    }
    if (!e) l.push(x); calSave(l); window.__toast(linkOn() ? '저장했어요 · 동기화하면 PC 에 반영돼요' : '저장했어요'); done();
  };
  if (e) q('#cd').onclick = async () => { if (!await ask('"' + (e.Title || '일정') + '" 일정을 삭제할까요?' + (r ? ' (반복 일정 전체가 삭제돼요)' : '') + (linkOn() ? ' (동기화하면 PC 에서도 지워져요)' : ''), '삭제', true)) return; const l = calLoad(), x = l.find(z => z.Id === e.Id); if (x) { x.Deleted = true; x.Modified = nowTicks(); calSave(l); } done(); };
}
/* ---------- ⋮ 메뉴 (두 가지만): 경로 위치로 이동 / 삭제 ---------- */
// 'PC 파일'을 폰의 다운로드 폴더(Download/MultiPad)로 받고 그 폴더를 연다 — 형식·크기 제한 없음
function choose3(msg, a, b) {
  return new Promise(res => {
    const s = document.createElement('div'); s.className = 'sheet';
    s.innerHTML = '<div><h3>' + esc(msg) + '</h3><button class="btn" id="c1">' + esc(a) + '</button><button class="btn g" id="c2">' + esc(b) + '</button><button class="btn g" id="c0">취소</button></div>';
    document.body.appendChild(s);
    s.querySelector('#c1').onclick = () => { s.remove(); res(1); }; s.querySelector('#c2').onclick = () => { s.remove(); res(2); }; s.querySelector('#c0').onclick = () => { s.remove(); res(0); };
  });
}
const dlKey = f => 'dl|' + f.name + '|' + f.size + '|' + f.modified;
async function toDownloads(f, openAfter, batch) {
  try {
    // 이미 받은 파일이면 사본(1),(2)…를 또 만들지 않고 폴더만 연다 (없어졌으면 '다시 받기')
    let got = {}; try { got = JSON.parse(localStorage.getItem('dlDone') || '{}'); } catch (e) { }
    if (batch) { if (got[dlKey(f)]) return true; }
    else if (got[dlKey(f)]) {
      const c = await choose3('이미 받은 파일이에요.\n' + f.name, '폴더 열기', '다시 받기');
      if (c === 0) return;
      if (c === 1) { if (typeof Native.openDownloads === 'function') Native.openDownloads(); return; }
    } else if (f.size > 100 * 1048576 && !batch) {
      if (!await ask(f.name + '\n' + kb(f.size) + ' 파일이에요. 폰에 받을까요?\n(와이파이에서 받는 걸 권해요)', '받기')) return;
    }
    if (!batch) window.__toast('받는 중… (큰 파일은 시간이 걸려요)');
    if (typeof Native.downloadToDownloads === 'function') {
      const d = await nat('downloadToDownloads', base() + '/api/file?name=' + enc(f.name), hdr(), f.name);
      if (d.error || d.status !== 200) throw new Error(d.error || '받지 못했어요');
    } else {
      if (f.size > MAX_LOCAL_F()) return window.__toast('너무 커요 (앱을 새 버전으로 설치하면 큰 파일도 받을 수 있어요)');
      const r = await nat('download', base() + '/api/file?name=' + enc(f.name), hdr(), f.name);
      if (r.error || r.status !== 200) throw new Error(r.error || '받지 못했어요');
      if (typeof Native.exportDownload !== 'function') { window.__toast('앱을 새 버전으로 설치하면 다운로드 폴더에 바로 저장돼요. 지금은 공유 창에서 저장 위치를 골라 주세요'); return Native.shareFile(r.path, mimeOfLocal(f.name)); }
      const x = await nat('exportDownload', r.path, f.name); if (x.error) throw new Error(x.error);
    }
    try { const g = JSON.parse(localStorage.getItem('dlDone') || '{}'); g[dlKey(f)] = 1; const ks = Object.keys(g); if (ks.length > 200) delete g[ks[0]]; localStorage.setItem('dlDone', JSON.stringify(g)); } catch (e) { }
    if (batch) return true;
    window.__toast('저장했어요: 내 파일 → 다운로드 → MultiPad → ' + f.name);
    if (openAfter !== false && typeof Native.openDownloads === 'function') setTimeout(() => Native.openDownloads(), 600);
    return true;
  } catch (e) { if (batch) { window.__toast('받지 못했어요: ' + f.name + ' (' + (e && e.message || e) + ')'); return false; } lErr(e); return false; }
}
function menuSheet(title, mvLabel, onMove, onDel) {
  closeSheet();
  const s = document.createElement('div'); s.className = 'sheet';
  s.innerHTML = `<div><h3>${esc(title)}</h3><button class="btn" id="mv">${mvLabel}</button><button class="btn d" id="dl">삭제</button></div>`;
  document.body.appendChild(s);
  s.onclick = e => { if (e.target === s) s.remove(); };
  s.querySelector('#mv').onclick = () => { s.remove(); onMove(); };
  s.querySelector('#dl').onclick = () => { s.remove(); onDel(); };
}
function localMenu(f, box) {
  menuSheet(f.name, '경로 위치로 이동', async () => {
    try {
      const rec = await LDB.get(f.name); window.__toast('저장 중…');
      const r = await saveLocal(f.name, rec.data); if (r.error) throw new Error(r.error);
      if (typeof Native.exportDownload !== 'function') return Native.shareFile(r.path, mimeOfLocal(f.name));
      const x = await nat('exportDownload', r.path, f.name); if (x.error) throw new Error(x.error);
      window.__toast('저장했어요: 내 파일 → 다운로드 → MultiPad → ' + f.name);
      if (typeof Native.openDownloads === 'function') setTimeout(() => Native.openDownloads(), 600);
    } catch (e) { lErr(e); }
  }, async () => {
    if (await ask('"' + f.name + '" 문서를 삭제할까요? (되돌릴 수 없어요)', '삭제', true)) { await LDB.del(f.name); localList(box); }
  });
}
function fileMenu(f) {
  menuSheet(f.name, '경로 위치로 이동', () => toDownloads(f, true), async () => {
    if (!await ask('"' + f.name + '" 을(를) PC 에서 삭제할까요?\nPC 에서 허용해야 하고, 삭제된 파일은 .백업 폴더로 옮겨져요.', '삭제', true)) return;
    try {
      window.__toast('PC 에서 허용을 기다려요…');
      const r = await api('/api/del?name=' + enc(f.name), 'POST', '');
      if (r.status !== 200) throw new Error((JSON.parse(r.text || '{}').error) || '삭제하지 못했어요');
      window.__toast('삭제했어요'); showFiles();
    } catch (e) { lErr(e); }
  });
}