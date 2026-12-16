'use strict';
/* Multi Pad 모바일 — 같은 와이파이의 PC(Multi Pad)와 연결해 파일을 보고, 글 파일은 고쳐서 PC 에 저장한다. */
const $ = s => document.querySelector(s);
const view = $('#view'), titleEl = $('#title'), backBtn = $('#back'), tabs = $('#tabs'), stateEl = $('#state');
const T_TEXT = ['txt', 'md', 'csv', 'ini', 'json', 'log', 'xml', 'cfg', 'conf', 'bat', 'ps1', 'cs', 'py', 'js', 'html', 'htm', 'css'];
const T_HTML = ['docx', 'pptx', 'xlsx', 'xlsm'];
const T_IMG = ['png', 'jpg', 'jpeg', 'gif', 'webp', 'bmp'];

/* ---------- 폰 기능 호출 (Promise) ---------- */
let seq = 0; const pend = {};
window.__cb = (id, s) => { const f = pend[id]; if (f) { delete pend[id]; f(JSON.parse(s)); } };
const nat = (fn, ...a) => new Promise(r => { const id = ++seq; pend[id] = r; try { Native[fn](id, ...a); } catch (e) { delete pend[id]; r({ error: String(e) }); } });
const info = JSON.parse(window.Native ? Native.info() : '{"ui":0,"source":"-","apk":"-","model":"폰"}');

/* ---------- 저장된 연결 ---------- */
const st = { host: '', port: 0, session: '', pc: '' };
try { Object.assign(st, JSON.parse(localStorage.getItem('conn') || '{}')); } catch (e) { }
const save = () => { localStorage.setItem('conn', JSON.stringify(st)); try { Native.setConn(st.host || '', st.port || 0, st.session || '', st.pc || ''); } catch (e) { } };
const base = () => `https://${st.host}:${st.port}`;
const hdr = () => JSON.stringify({ 'X-Session': st.session });

async function api(path, method = 'GET', body = '', extra = {}) {
  const r = await nat('http', method, base() + path, JSON.stringify(Object.assign({ 'X-Session': st.session }, extra)), body);
  if (r.error) throw new Error(r.error);
  if (r.status === 401) { const e = new Error('연결이 끊겼어요. PC의 QR을 다시 찍어 주세요.'); e.auth = true; throw e; }
  return r;
}

/* ---------- 작은 도구 ---------- */
/* WebView 에서는 confirm() 이 안 뜨므로 직접 만든 확인창 */
function ask(msg, okText, danger) { return new Promise(res => { const s = document.createElement('div'); s.className = 'sheet'; s.innerHTML = '<div><h3>' + esc(msg) + '</h3><button class=\"btn ' + (danger ? 'd' : '') + '\" id=\"ok\">' + esc(okText || '확인') + '</button><button class=\"btn g\" id=\"no\">취소</button></div>'; document.body.appendChild(s); s.querySelector('#ok').onclick = () => { s.remove(); res(true); }; s.querySelector('#no').onclick = () => { s.remove(); res(false); }; }); }
let toastT;
window.__toast = m => { const t = $('#toast'); t.textContent = m; t.classList.add('on'); clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('on'), 2600); };
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const ext = n => (n.split('.').pop() || '').toLowerCase();
const kb = n => n >= 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB';
function setHeader(title, back) { titleEl.textContent = title; backBtn.hidden = !back; }
function setState(txt, cls) { stateEl.hidden = !txt; stateEl.textContent = txt || ''; stateEl.className = 'pill ' + (cls || ''); }

/* ---------- 화면 이동 ---------- */
let backFn = null, tab = 'home';
window.__back = () => { if (document.querySelector('.sheet')) { closeSheet(); return true; } if (backFn) { const f = backFn; backFn = null; f(); return true; } return false; };
backBtn.onclick = () => window.__back();
$('#menu').onclick = openMenu;
tabs.querySelectorAll('button').forEach(b => b.onclick = () => { tab = b.dataset.tab; showFiles(); });

/* ---------- 연결 ---------- */
function showConnect(msg) {
  tabs.hidden = true; $('#fab').hidden = true; view.className = ''; backFn = null; setHeader('PC 연결', false); setState('');
  view.innerHTML = `
    <div class="card"><h2>QR 로 연결</h2><p>PC 의 Multi Pad → 휴대폰 연결 창에 보이는 QR 을 찍어 주세요. 같은 와이파이여야 해요.</p>
      <button class="btn" id="scan">QR 스캔</button></div>
    <div class="card"><h2>번호로 연결</h2><p>QR 이 안 되면 PC 화면의 주소와 4자리 번호를 입력하세요.</p>
      <label>PC 주소 (예: 192.168.0.12:48210)</label><input type="text" id="addr" inputmode="url" value="${esc(st.host ? st.host + ':' + st.port : '')}">
      <label>4자리 번호</label><input type="tel" id="pin" maxlength="4">
      <button class="btn g" id="manual">연결</button></div>
    <p class="empty" id="msg">${esc(msg || '')}</p>`;
  $('#scan').onclick = scanQr;
  $('#manual').onclick = async () => {
    const m = /^\s*(?:http:\/\/)?([\d.]+):(\d{2,5})\s*$/.exec($('#addr').value); const pin = $('#pin').value.trim();
    if (!m) return window.__toast('주소를 192.168.0.12:48210 처럼 입력해 주세요');
    if (!/^\d{4}$/.test(pin)) return window.__toast('4자리 번호를 입력해 주세요');
    // 번호로 연결: 먼저 PC 의 확인 코드를 폰에 보여 주고, PC 화면의 코드와 같을 때만 번호를 보낸다 (가짜 PC 방지)
    window.__toast('PC 확인 중…');
    const h = await nat('hello', 'https://' + m[1] + ':' + m[2] + '/api/hello');
    if (h.error || !h.fp) return window.__toast('PC 에 연결하지 못했어요: ' + (h.error || ''));
    const code = (h.fp.slice(0, 4) + '-' + h.fp.slice(4, 8)).toUpperCase();
    if (!await ask('PC 화면의 확인 코드가 ' + code + ' 인가요? (다르면 연결하지 마세요)', '같아요, 연결')) return;
    Native.setFp(h.fp); pair(m[1], +m[2], 'pin=' + pin);
  };
}

async function scanQr() {
  const r = await nat('scan');
  if (r.cancel) return;
  if (r.error) return window.__toast(r.error);
  try {
    const u = new URL(r.text);
    const t = u.searchParams.get('t');
    const fp = u.searchParams.get('fp');
    if (!t || !u.port || !/^[0-9a-f]{64}$/i.test(fp || '')) throw 0;
    Native.setFp(fp);
    pair(u.hostname, +u.port, 't=' + encodeURIComponent(t));
  } catch (e) { window.__toast('Multi Pad 의 연결 QR 이 아니에요'); }
}

async function pair(host, port, q) {
  window.__toast('연결 중…');
  const url = `https://${host}:${port}/api/pair?${q}&name=${encodeURIComponent(info.model)}`;
  const r = await nat('http', 'GET', url, '{}', '');
  if (r.error) return window.__toast('연결 실패: ' + r.error);
  let j = {}; try { j = JSON.parse(r.text); } catch (e) { }
  if (r.status !== 200 || !j.session) return window.__toast(j.error || '연결하지 못했어요');
  Object.assign(st, { host, port, session: j.session, pc: j.pc || 'PC' }); save();
  window.__toast(st.pc + ' 에 연결됐어요'); syncAsked = false;
  showFiles();
}

function disconnect() { st.session = ''; save(); showConnect('연결을 해제했어요'); }

/* ---------- 열린 문서 탭 (멀티 패드처럼 여러 문서를 탭으로) ---------- */
let openDocs = [], activeDoc = '';
const dtabs = $('#dtabs');
function renderDocTabs() {
  dtabs.hidden = !openDocs.length;
  dtabs.innerHTML = openDocs.map(d => `<div class="dt${d.name === activeDoc ? ' on' : ''}" data-n="${esc(d.name)}"><span>${esc(d.name)}</span><b data-x="1">×</b></div>`).join('');
  dtabs.querySelectorAll('.dt').forEach(el => el.onclick = ev => {
    const n = el.dataset.n, i = openDocs.findIndex(d => d.name === n); if (i < 0) return;
    if (ev.target.dataset.x) { openDocs.splice(i, 1); if (activeDoc === n) { activeDoc = ''; renderDocTabs(); showFiles(); } else renderDocTabs(); return; }
    if (activeDoc !== n) openFile(openDocs[i]);
  });
  const on = dtabs.querySelector('.on'); if (on) on.scrollIntoView({ inline: 'nearest', block: 'nearest' });
}
function trackDoc(f) {
  if (!openDocs.find(d => d.name === f.name)) { openDocs.push(f); if (openDocs.length > 8) openDocs.shift(); }
  activeDoc = f.name; renderDocTabs();
  const rec = JSON.parse(localStorage.getItem('recent') || '[]').filter(x => x.name !== f.name); rec.unshift({ name: f.name, where: f.where, size: f.size, modified: f.modified });
  localStorage.setItem('recent', JSON.stringify(rec.slice(0, 8)));
}
const recentFiles = () => { try { return JSON.parse(localStorage.getItem('recent') || '[]'); } catch (e) { return []; } };
const typeLabel = n => ({ xlsx: '시트', xlsm: '시트', docx: '문서', pptx: '슬라이드', pdf: 'PDF', md: '마크다운', txt: '메모' }[ext(n)] || (T_IMG.includes(ext(n)) ? '이미지' : '파일'));
const fileRow = f => { const d = document.createElement('div'); d.className = 'file'; d.innerHTML = `<div class="ico t-${esc(ext(f.name))}">${esc(ext(f.name).slice(0, 4).toUpperCase() || 'FILE')}</div><div class="nm"><b>${esc(f.name)}</b><small>${typeLabel(f.name)} · ${kb(f.size)} · ${esc(f.modified)}</small></div>`; d.onclick = () => openFile(f); return d; };

/* ---------- 홈 / 파일 ---------- */
let files = [], scope = 'share', ftype = 'all', fquery = '';
async function loadFiles() { const r = await api('/api/files'); files = JSON.parse(r.text); setState('연결됨', 'ok'); }
function connFail(e) {
  setState('끊김', 'bad'); if (e.auth) return showConnect(e.message);
  view.innerHTML = `<p class="empty">PC 에 연결하지 못했어요<br>${esc(e.message)}</p><button class="btn g" id="retry">다시 시도</button><button class="btn g" id="rc">다시 연결</button>`; $('#retry').onclick = showFiles; $('#rc').onclick = () => showConnect();
}

async function showFiles() {
  closeSheet(); backFn = null; view.className = ''; activeDoc = ''; renderDocTabs();
  tabs.hidden = false; $('#fab').hidden = tab !== 'files'; tabs.querySelectorAll('button').forEach(b => b.classList.toggle('on', b.dataset.tab === tab));
  setHeader(tab === 'home' ? 'Multi Pad' : tab === 'files' ? '파일' : 'PC로 보내기', false);
  if (tab === 'send') return showSend();
  view.innerHTML = '<p class="empty">불러오는 중…</p>';
  try { await loadFiles(); } catch (e) { return connFail(e); }
  if (tab === 'home') { showHome(); if (!syncAsked) { syncAsked = true; calSync(true); } } else showFileList();
}

/* ---------- 일정 (PC 의 Pad Calendar 와 동기화) ---------- */
/* 같은 일정(같은 Id)은 수정 시각이 나중인 쪽으로, 한쪽에만 있는 일정은 서로 채운다. 동기화 전에는 항상 사용자에게 묻는다. Modified 는 18자리라 BigInt 로 비교 */
const calLoad = () => { try { return JSON.parse(localStorage.getItem('cal') || '[]'); } catch (e) { return []; } };
const calSave = l => localStorage.setItem('cal', JSON.stringify(l));
const big = s => { try { return BigInt(s || '0'); } catch (e) { return 0n; } };
const nowTicks = () => String(BigInt(Date.now()) * 10000n + 621355968000000000n);
const pad2 = n => String(n).padStart(2, '0');
const isoLocal = d => d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()) + 'T' + pad2(d.getHours()) + ':' + pad2(d.getMinutes()) + ':00';
const calLast = l => l.reduce((m, e) => big(e.Modified) > m ? big(e.Modified) : m, 0n);
const ticksText = t => t > 0n ? new Date(Number((t - 621355968000000000n) / 10000n)).toLocaleString('ko-KR', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' }) : '없음';

function calDiff(local, pc) {
  const L = new Map(local.map(e => [e.Id, e])), P = new Map(pc.map(e => [e.Id, e]));
  const toPc = [], toPhone = [];
  for (const [id, e] of L) { const p = P.get(id); if (!p) toPc.push(e); else if (big(e.Modified) > big(p.Modified)) toPc.push(e); else if (big(e.Modified) < big(p.Modified)) toPhone.push(p); }
  for (const [id, p] of P) if (!L.has(id)) toPhone.push(p);
  return { toPc, toPhone };
}

let syncAsked = false;
/* auto=true: 연결 직후 자동 확인 (차이가 있을 때만 묻는다) */
async function calSync(auto) {
  let j;
  try { const r = await api('/api/cal'); if (r.status !== 200) throw new Error('PC 가 일정 동기화를 지원하지 않아요 (PC 프로그램을 최신으로 업데이트해 주세요)'); j = JSON.parse(r.text); }
  catch (e) { if (!auto) window.__toast(e.message); return; }
  const local = calLoad(), d = calDiff(local, j.events);
  if (!d.toPc.length && !d.toPhone.length) { if (!auto) window.__toast('일정이 PC 와 같아요'); return; }
  const msg = `일정 동기화\nPC 마지막 수정: ${j.lastText || '없음'} · 폰 마지막 수정: ${ticksText(calLast(local))}\nPC → 폰 ${d.toPhone.length}건, 폰 → PC ${d.toPc.length}건 (같은 일정은 최근에 고친 쪽 기준). 동기화할까요?`;
  if (!await ask(msg, '동기화')) return;
  try {
    if (d.toPc.length) { const r = await api('/api/cal/commit', 'POST', JSON.stringify({ events: d.toPc }), { 'Content-Type': 'application/json' }); if (r.status !== 200) throw new Error((JSON.parse(r.text || '{}').error) || 'PC 저장 실패'); }
    const M = new Map(local.map(e => [e.Id, e])); d.toPhone.forEach(p => M.set(p.Id, p)); calSave([...M.values()]);
    window.__toast(`동기화 완료 (PC→폰 ${d.toPhone.length}, 폰→PC ${d.toPc.length})`);
    if (tab === 'home' && !document.querySelector('.sheet')) showHome();
  } catch (e) { window.__toast('동기화 실패: ' + e.message); }
}

function calUpcoming() {
  const today = new Date(); today.setHours(0, 0, 0, 0);
  return calLoad().filter(e => !e.Deleted && new Date(e.End || e.Start) >= today).sort((a, b) => a.Start < b.Start ? -1 : 1).slice(0, 5);
}
const dayText = e => { const d = new Date(e.Start); return (d.getMonth() + 1) + '/' + d.getDate() + ' (' + '일월화수목금토'[d.getDay()] + ')' + (e.AllDay ? ' 종일' : ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes())); };

function calRows(box) {
  const l = calUpcoming();
  if (!l.length) { box.innerHTML = '<p class="empty small">다가오는 일정이 없어요</p>'; return; }
  box.innerHTML = '';
  l.forEach(e => {
    const d = document.createElement('div'); d.className = 'file';
    d.innerHTML = `<div class="ico cal">${new Date(e.Start).getDate()}</div><div class="nm"><b>${esc(e.Title || '(제목 없음)')}</b><small>${dayText(e)}</small></div>`;
    d.onclick = async () => { if (await ask('"' + (e.Title || '일정') + '" 일정을 삭제할까요? (동기화하면 PC 에서도 지워져요)', '삭제', true)) { e.Deleted = true; e.Modified = nowTicks(); calSave(calLoad().map(x => x.Id === e.Id ? e : x)); calRows(box); } };
    box.appendChild(d);
  });
}

function calAdd(onDone) {
  closeSheet();
  const now = new Date(); now.setMinutes(0, 0, 0); now.setHours(now.getHours() + 1);
  const s = document.createElement('div'); s.className = 'sheet';
  s.innerHTML = `<div><h3>일정 추가</h3><input type="text" id="ct" placeholder="제목"><label>날짜·시간</label><input type="datetime-local" id="cd" value="${isoLocal(now).slice(0, 16)}"><label><input type="checkbox" id="ca"> 종일</label><button class="btn" id="cs">추가</button><button class="btn g" id="cc">취소</button></div>`;
  document.body.appendChild(s);
  s.querySelector('#cc').onclick = () => s.remove();
  s.querySelector('#cs').onclick = () => {
    const t = s.querySelector('#ct').value.trim(), v = s.querySelector('#cd').value; if (!t || !v) return window.__toast('제목과 날짜를 입력해 주세요');
    const st0 = new Date(v), all = s.querySelector('#ca').checked, en = all ? new Date(st0.getFullYear(), st0.getMonth(), st0.getDate()) : new Date(st0.getTime() + 3600000);
    if (all) st0.setHours(0, 0, 0, 0);
    const id = Array.from(crypto.getRandomValues(new Uint8Array(8))).map(b => b.toString(16).padStart(2, '0')).join('');
    const l = calLoad(); l.push({ Id: id, Title: t, Start: isoLocal(st0), End: isoLocal(en), AllDay: all, Source: 'mobile', Modified: nowTicks() }); calSave(l);
    s.remove(); window.__toast('일정을 추가했어요 · 동기화하면 PC 에 들어가요'); onDone();
  };
}

function showHome() {
  const rec = recentFiles(), nShare = files.filter(f => f.where !== 'inbox').length, nIn = files.filter(f => f.where === 'inbox').length;
  view.innerHTML = `
    <div class="hero"><img src="logo.png" alt=""><div><b>${esc(st.pc || 'PC')}</b><small>연결됨 · 공유 ${nShare}개 · 받은 파일 ${nIn}개</small></div></div>
    <h3 class="sec">새로 작성</h3>
    <div class="quick">
      <button data-k="txt"><i>≡</i>메모</button><button data-k="md"><i>M↓</i>마크다운</button>
      <button data-k="xlsx"><i>▦</i>시트</button><button data-k="docx"><i>W</i>문서</button>
    </div>
    <h3 class="sec">다가오는 일정 <span class="act" id="cal-add">＋ 추가</span><span class="act" id="cal-sync">동기화</span></h3><div id="calbox"></div>
    <h3 class="sec">최근 연 파일</h3><div id="rec"></div>
    <h3 class="sec">바로 가기</h3>
    <div class="quick two"><button id="go-files"><i>▤</i>PC 파일 보기</button><button id="go-send"><i>⇪</i>PC로 보내기</button></div>
    <p class="hint">다른 앱에서 파일을 <b>공유 → Multi Pad 모바일</b> 로 보내면 폰에 저장하지 않고 바로 PC 로 복사돼요.</p>`;
  const box = $('#rec'); const have = rec.filter(r => files.find(f => f.name === r.name));
  if (!have.length) box.innerHTML = '<p class="empty small">아직 연 파일이 없어요</p>'; else have.forEach(r => box.appendChild(fileRow(files.find(f => f.name === r.name))));
  calRows($('#calbox')); $('#cal-sync').onclick = () => calSync(false); $('#cal-add').onclick = () => calAdd(() => calRows($('#calbox')));
  view.querySelectorAll('.quick [data-k]').forEach(b => b.onclick = () => quickNew(b.dataset.k));
  $('#go-files').onclick = () => { tab = 'files'; showFiles(); }; $('#go-send').onclick = () => { tab = 'send'; showFiles(); };
}

async function quickNew(kind) {
  const d = new Date(), p = n => String(n).padStart(2, '0');
  const name = ({ txt: '메모', md: '노트', xlsx: '시트', docx: '문서' })[kind] + ' ' + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes());
  try {
    const r = await api(`/api/new?kind=${kind}&name=${enc(name)}`, 'POST', ''); const j = JSON.parse(r.text || '{}');
    if (r.status !== 200) throw new Error(j.error || '만들지 못했어요');
    await loadFiles(); const nf = files.find(x => x.name === j.saved); window.__toast('만들었어요: ' + j.saved); if (nf) openFile(nf);
  } catch (e) { window.__toast(e.message); }
}

const TYPES = [['all', '전체'], ['sheet', '시트'], ['doc', '문서'], ['slide', 'PPT'], ['pdf', 'PDF'], ['text', '글'], ['img', '이미지']];
const typeOf = n => { const e = ext(n); return e === 'xlsx' || e === 'xlsm' ? 'sheet' : e === 'docx' ? 'doc' : e === 'pptx' ? 'slide' : e === 'pdf' ? 'pdf' : T_IMG.includes(e) ? 'img' : T_TEXT.includes(e) ? 'text' : 'other'; };
function showFileList() {
  view.innerHTML = `<div class="seg"><button data-s="share">공유 파일</button><button data-s="inbox">받은 파일</button></div>
    <input type="text" id="fq" class="search" placeholder="파일 이름 검색" value="${esc(fquery)}">
    <div class="chips">${TYPES.map(([k, l]) => `<button data-t="${k}" class="${k === ftype ? 'on' : ''}">${l}</button>`).join('')}</div><div id="fl"></div>`;
  view.querySelectorAll('.seg button').forEach(b => { b.classList.toggle('on', b.dataset.s === scope); b.onclick = () => { scope = b.dataset.s; showFileList(); }; });
  view.querySelectorAll('.chips button').forEach(b => b.onclick = () => { ftype = b.dataset.t; showFileList(); });
  const paint = () => {
    const q = fquery.trim().toLowerCase();
    const list = files.filter(f => (f.where === 'inbox') === (scope === 'inbox') && (ftype === 'all' || typeOf(f.name) === ftype) && (!q || f.name.toLowerCase().includes(q)));
    const box = $('#fl'); box.innerHTML = '';
    if (!list.length) { box.innerHTML = `<p class="empty">${files.length ? '조건에 맞는 파일이 없어요' : scope === 'inbox' ? '폰에서 보낸 파일이 없어요' : '공유된 파일이 없어요<br>PC 의 공유 폴더에 파일을 넣으면 여기에 보여요'}</p>`; return; }
    list.forEach(f => box.appendChild(fileRow(f)));
  };
  $('#fq').oninput = e => { fquery = e.target.value; paint(); };
  paint();
}

/* ---------- 간단한 마크다운 미리보기 ---------- */
function mdHtml(src) {
  const lines = src.replace(/\r/g, '').split('\n'); let out = '', inCode = false, list = '', tbl = [];
  const inl = s => esc(s).replace(/`([^`]+)`/g, '<code>$1</code>').replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>').replace(/(^|[^*])\*([^*\s][^*]*)\*/g, '$1<i>$2</i>').replace(/~~([^~]+)~~/g, '<s>$1</s>').replace(/\[([^\]]*)\]\([^)]*\)/g, '$1');
  const endList = () => { if (list) { out += `</${list}>`; list = ''; } };
  const endTbl = () => { if (tbl.length) { const cells = l => l.trim().replace(/^\||\|$/g, '').split('|').map(c => inl(c.trim())); out += '<table class="mdt">' + tbl.filter((_, i) => i !== 1).map((l, i) => '<tr>' + cells(l).map(c => i === 0 ? `<th>${c}</th>` : `<td>${c}</td>`).join('') + '</tr>').join('') + '</table>'; tbl = []; } };
  for (const ln of lines) {
    if (/^```/.test(ln)) { endList(); endTbl(); out += inCode ? '</pre>' : '<pre>'; inCode = !inCode; continue; }
    if (inCode) { out += esc(ln) + '\n'; continue; }
    if (/^\s*\|/.test(ln)) { endList(); tbl.push(ln); continue; } else endTbl();
    let m;
    if ((m = /^(#{1,6})\s+(.*)$/.exec(ln))) { endList(); out += `<h${m[1].length}>${inl(m[2])}</h${m[1].length}>`; }
    else if ((m = /^\s*[-*+]\s+(.*)$/.exec(ln))) { if (list !== 'ul') { endList(); out += '<ul>'; list = 'ul'; } out += `<li>${inl(m[1])}</li>`; }
    else if ((m = /^\s*\d+[.)]\s+(.*)$/.exec(ln))) { if (list !== 'ol') { endList(); out += '<ol>'; list = 'ol'; } out += `<li>${inl(m[1])}</li>`; }
    else if (/^\s*---+\s*$/.test(ln)) { endList(); out += '<hr>'; }
    else if ((m = /^>\s?(.*)$/.exec(ln))) { endList(); out += `<blockquote>${inl(m[1])}</blockquote>`; }
    else if (!ln.trim()) { endList(); }
    else { endList(); out += `<p>${inl(ln)}</p>`; }
  }
  endList(); endTbl(); return out;
}

/* ---------- 파일 열기 ---------- */
const MIME = { pdf: 'application/pdf', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12', txt: 'text/plain', md: 'text/plain', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif' };
const mimeOf = n => MIME[ext(n)] || '*/*';
const enc = encodeURIComponent;

async function openFile(f) {
  const e = ext(f.name), n = enc(f.name);
  tabs.hidden = true; backFn = showFiles; setHeader(f.name, true); $('#fab').hidden = true; trackDoc(f);
  view.className = 'flush'; view.innerHTML = '<p class="empty">여는 중…</p>';
  try {
    if (e === 'xlsx' || e === 'xlsm') return await showXlsx(f);
    if (e === 'docx' || e === 'pptx') {
      const r = await api('/api/view?name=' + n);
      if (r.status !== 200) throw new Error('열 수 없어요 (' + r.status + ')');
      view.innerHTML = `<iframe sandbox="" id="fr"></iframe><div class="bar"><button class="btn g" id="zo">축소</button><button class="btn g" id="zi">확대</button><button class="btn" id="ed">수정</button><button class="btn g" id="sh">공유</button></div>`;
      const fr = $('#fr'); fr.srcdoc = r.text; let z = 1;
      $('#zo').onclick = () => { z = Math.max(.4, z - .2); fr.style.zoom = z; }; $('#zi').onclick = () => { z = Math.min(3, z + .2); fr.style.zoom = z; };
      $('#ed').onclick = () => showParas(f);
      $('#sh').onclick = () => shareFile(f);
    } else if (T_IMG.includes(e)) {
      const r = await nat('download', base() + '/api/file?name=' + n, hdr(), f.name);
      if (r.error || r.status !== 200) throw new Error(r.error || '받지 못했어요');
      view.innerHTML = `<div class="imgv"><img src="/docs/${enc(r.path)}"></div><div class="bar"><button class="btn g" id="dl">다른 앱으로 열기</button><button class="btn g" id="sh">공유</button></div>`;
      $('#dl').onclick = () => Native.openExternal(r.path, mimeOf(f.name));
      $('#sh').onclick = () => Native.shareFile(r.path, mimeOf(f.name));
    } else if (T_TEXT.includes(e) && f.size < 2 * 1048576) {
      const r = await api('/api/file?name=' + n);
      if (r.status !== 200) throw new Error('열 수 없어요 (' + r.status + ')');
      editText(f, r.text);
    } else if (e === 'pdf') {
      view.innerHTML = `<div class="card" style="margin:14px"><h2>${esc(f.name)}</h2><p>PDF 는 폰의 PDF 앱으로 열어요 (보기 전용).</p><button class="btn" id="op">PDF 열기</button><button class="btn g" id="sh">공유</button></div>`;
      $('#op').onclick = () => external(f); $('#sh').onclick = () => shareFile(f);
    } else { await external(f); showFiles(); }
  } catch (err) { window.__toast(err.message); if (err.auth) showConnect(err.message); else showFiles(); }
}

async function external(f) {
  window.__toast('받는 중…');
  const r = await nat('download', base() + '/api/file?name=' + enc(f.name), hdr(), f.name);
  if (r.error || r.status !== 200) return window.__toast(r.error || '받지 못했어요');
  Native.openExternal(r.path, mimeOf(f.name));
}

/** 다른 앱(카카오톡·메일 등)으로 바로 공유: 앱 임시 폴더로 받아 공유 창을 띄운다 (폰 저장소에는 남지 않음) */
async function shareFile(f) {
  window.__toast('준비 중…');
  const r = await nat('download', base() + '/api/file?name=' + enc(f.name), hdr(), f.name);
  if (r.error || r.status !== 200) return window.__toast(r.error || '받지 못했어요');
  Native.shareFile(r.path, mimeOf(f.name));
}

/* ---------- 엑셀: 칸을 눌러 수정 ---------- */
const colName = i => { let s = ''; for (i++; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
async function showXlsx(f) {
  const r = await api('/api/doc?name=' + enc(f.name));
  if (r.status !== 200) throw new Error(JSON.parse(r.text || '{}').error || '열 수 없어요');
  let doc = JSON.parse(r.text), si = 0, z = 1;
  const paint = () => {
    const sh = doc.sheets[si]; let h = '<table class="xl"><tr><th></th>';
    for (let c = 0; c < sh.cols; c++) h += `<th>${colName(c)}</th>`;
    h += '</tr>';
    for (let rr = 0; rr < sh.rows; rr++) { h += `<tr><th>${rr + 1}</th>`; for (let c = 0; c < sh.cols; c++) h += `<td data-r="${rr}" data-c="${c}">${esc(sh.cells[rr][c])}</td>`; h += '</tr>'; }
    $('#grid').innerHTML = h + '</table>'; $('#grid').firstChild.style.zoom = z;
    $('#sheets').innerHTML = doc.sheets.map((s, i) => `<button class="${i === si ? 'on' : ''}" data-i="${i}">${esc(s.name)}</button>`).join('');
    $('#sheets').querySelectorAll('button').forEach(b => b.onclick = () => { si = +b.dataset.i; paint(); });
  };
  view.innerHTML = `<div id="grid" class="grid"></div><div id="sheets" class="sheets"></div><div class="bar"><button class="btn g" id="zo">축소</button><button class="btn g" id="zi">확대</button><button class="btn g" id="sh">공유</button></div>`;
  $('#zo').onclick = () => { z = Math.max(.5, z - .2); paint(); }; $('#zi').onclick = () => { z = Math.min(2.5, z + .2); paint(); };
  $('#sh').onclick = () => shareFile(f);
  $('#grid').onclick = ev => {
    const td = ev.target.closest('td'); if (!td) return;
    const rr = +td.dataset.r, c = +td.dataset.c, sh = doc.sheets[si];
    sheetInput(`${colName(c)}${rr + 1}`, sh.raw[rr][c], async v => {
      const q = await api(`/api/edit?name=${enc(f.name)}&sheet=${si + 1}&r=${rr + 1}&c=${c + 1}`, 'PUT', v, { 'Content-Type': 'text/plain; charset=utf-8' });
      if (q.status !== 200) throw new Error(JSON.parse(q.text || '{}').error || '저장하지 못했어요');
      const d2 = await api('/api/doc?name=' + enc(f.name)); doc = JSON.parse(d2.text); paint(); window.__toast('PC 에 저장했어요');
    });
  };
  paint();
}

/** 값 하나를 입력받는 아래 창 */
function sheetInput(title, value, onSave) {
  closeSheet();
  const s = document.createElement('div'); s.className = 'sheet';
  s.innerHTML = `<div><h3>${esc(title)}</h3><textarea id="si" spellcheck="false" style="min-height:90px;white-space:pre-wrap"></textarea><div class="row"><button class="btn g" id="c">취소</button><button class="btn" id="o">PC에 저장</button></div></div>`;
  document.body.appendChild(s); const ta = s.querySelector('#si'); ta.value = value || ''; ta.focus();
  s.onclick = e => { if (e.target === s) s.remove(); };
  s.querySelector('#c').onclick = () => s.remove();
  s.querySelector('#o').onclick = async () => { s.querySelector('#o').disabled = true; try { await onSave(ta.value); s.remove(); } catch (e) { window.__toast(e.message); s.querySelector('#o').disabled = false; } };
}

/* ---------- 워드/PPT: 문단을 눌러 수정 ---------- */
async function showParas(f) {
  const r = await api('/api/doc?name=' + enc(f.name));
  if (r.status !== 200) return window.__toast(JSON.parse(r.text || '{}').error || '수정할 수 없어요');
  const doc = JSON.parse(r.text), isPpt = doc.kind === 'pptx';
  backFn = () => openFile(f); setHeader(f.name + ' · 수정', true);
  let h = '<div class="paras">';
  if (isPpt) doc.slides.forEach((s, si) => { h += `<h4>슬라이드 ${si + 1}</h4>`; s.paras.forEach((t, pi) => { if (t.trim()) h += `<div class="para" data-s="${si}" data-p="${pi}">${esc(t)}</div>`; }); });
  else { doc.paras.forEach((t, pi) => { h += `<div class="para${t.trim() ? '' : ' blank'}" data-p="${pi}">${t.trim() ? esc(t) : '(빈 줄)'}</div>`; }); if (!doc.paras.length) h += '<p class="empty">내용이 없어요</p><button class="btn" id="first">첫 문단 쓰기</button>'; }
  view.className = ''; view.innerHTML = h + '</div>';
  if ($('#first')) $('#first').onclick = () => sheetInput('첫 문단', '', async v => { await editCall(f, 'para=0&op=add', v); showParas(f); });
  view.querySelectorAll('.para').forEach(d => d.onclick = () => {
    const p = +d.dataset.p, s = d.dataset.s;
    closeSheet();
    const sh = document.createElement('div'); sh.className = 'sheet';
    sh.innerHTML = `<div><h3>${isPpt ? '슬라이드 ' + (+s + 1) : '문단 ' + (p + 1)}</h3><textarea id="si" spellcheck="false" style="min-height:120px;white-space:pre-wrap"></textarea>
      <div class="row"><button class="btn g" id="c">취소</button><button class="btn" id="o">PC에 저장</button></div>
      ${isPpt ? '' : '<div class="row"><button class="btn g" id="ad">아래에 문단 추가</button><button class="btn d" id="dl">이 문단 삭제</button></div>'}</div>`;
    document.body.appendChild(sh); const ta = sh.querySelector('#si'); ta.value = d.classList.contains('blank') ? '' : d.textContent; ta.focus();
    sh.onclick = e => { if (e.target === sh) sh.remove(); }; sh.querySelector('#c').onclick = () => sh.remove();
    const run = async (q, v) => { try { await editCall(f, q, v); sh.remove(); window.__toast('PC 에 저장했어요'); showParas(f); } catch (e) { window.__toast(e.message); } };
    sh.querySelector('#o').onclick = () => run(isPpt ? `slide=${s}&para=${p}` : `para=${p}`, ta.value);
    if (!isPpt) {
      sh.querySelector('#ad').onclick = () => run(`para=${p}&op=add`, '');
      sh.querySelector('#dl').onclick = async () => { if (await ask('이 문단을 삭제할까요?', '삭제', true)) run(`para=${p}&op=del`, ''); };
    }
  });
}
async function editCall(f, q, body) {
  const r = await api(`/api/edit?name=${enc(f.name)}&${q}`, 'PUT', body, { 'Content-Type': 'text/plain; charset=utf-8' });
  if (r.status !== 200) throw new Error(JSON.parse(r.text || '{}').error || '저장하지 못했어요');
}

/* ---------- 새 파일 만들기 ---------- */
function newFileSheet() {
  closeSheet();
  const s = document.createElement('div'); s.className = 'sheet';
  s.innerHTML = `<div><h3>새로 만들기</h3><label>파일 이름</label><input type="text" id="nn" placeholder="예: 회의록"><label>종류</label>
    <div class="row"><button class="btn g k" data-k="txt">메모(.txt)</button><button class="btn g k" data-k="md">마크다운(.md)</button></div>
    <div class="row"><button class="btn g k" data-k="xlsx">엑셀(.xlsx)</button><button class="btn g k" data-k="docx">워드(.docx)</button></div>
    <button class="btn g" id="cl">닫기</button></div>`;
  document.body.appendChild(s); s.onclick = e => { if (e.target === s) s.remove(); }; s.querySelector('#cl').onclick = () => s.remove();
  s.querySelectorAll('.k').forEach(b => b.onclick = async () => {
    const name = s.querySelector('#nn').value.trim() || '새 파일';
    try {
      const r = await api(`/api/new?kind=${b.dataset.k}&name=${enc(name)}`, 'POST', '');
      const j = JSON.parse(r.text || '{}'); if (r.status !== 200) throw new Error(j.error || '만들지 못했어요');
      s.remove(); tab = 'files'; scope = 'share'; const l = await api('/api/files'); files = JSON.parse(l.text);
      const nf = files.find(x => x.name === j.saved); window.__toast('만들었어요: ' + j.saved); if (nf) openFile(nf); else showFiles();
    } catch (e) { window.__toast(e.message); }
  });
}
$('#fab').onclick = newFileSheet;

/* ---------- 간단한 수정 (글 파일) ---------- */
function editText(f, text) {
  view.className = 'flush';
  view.innerHTML = `<div style="flex:1;padding:10px;display:flex"><textarea id="ta" spellcheck="false" style="flex:1;min-height:0"></textarea></div>
    <div class="bar">${ext(f.name) === 'md' ? '<button class="btn g" id="pv">미리보기</button>' : ''}<button class="btn g" id="cp">복사</button><button class="btn g" id="rv">되돌리기</button><button class="btn" id="sv" disabled>PC에 저장</button></div>`;
  const ta = $('#ta'); ta.value = text; let orig = text, dirty = false;
  const upd = () => { dirty = ta.value !== orig; $('#sv').disabled = !dirty; };
  ta.oninput = upd;
  $('#rv').onclick = () => { ta.value = orig; upd(); };
  if ($('#pv')) $('#pv').onclick = () => { const box = $('#mdv'); if (box) { box.remove(); ta.parentElement.style.display = 'flex'; $('#pv').textContent = '미리보기'; return; } const d = document.createElement('div'); d.id = 'mdv'; d.className = 'mdview'; d.innerHTML = mdHtml(ta.value); ta.parentElement.style.display = 'none'; ta.parentElement.after(d); $('#pv').textContent = '편집'; };
  $('#cp').onclick = () => { ta.select(); let ok = false; try { ok = document.execCommand('copy'); } catch (e) { } ta.setSelectionRange(0, 0); window.__toast(ok ? '복사했어요' : '복사하지 못했어요'); };
  $('#sv').onclick = async () => {
    $('#sv').disabled = true;
    try {
      const r = await api('/api/upload?name=' + encodeURIComponent(f.name) + '&overwrite=1', 'PUT', ta.value, { 'Content-Type': 'text/plain; charset=utf-8' });
      if (r.status !== 200) throw new Error((JSON.parse(r.text || '{}').error) || '저장하지 못했어요');
      orig = ta.value; upd(); window.__toast('PC 에 저장했어요 (이전 파일은 PC 의 .백업 폴더에 보관)');
    } catch (e) { window.__toast(e.message); upd(); }
  };
  const leave = () => { if (!dirty) return showFiles(); backFn = leave; ask('저장하지 않은 수정이 있어요. 나갈까요?', '나가기').then(ok => { if (ok) { backFn = null; showFiles(); } }); };
  backFn = leave;
}

/* ---------- 폰 → PC ---------- */
function showSend() {
  setHeader(st.pc || 'PC', false); view.className = '';
  view.innerHTML = `<div class="card"><h2>PC 로 파일 보내기</h2><p>폰의 파일을 골라 PC 의 '받은 파일' 폴더로 보내요.</p><button class="btn" id="pk">파일 고르기</button></div><p class="empty" id="res"></p>`;
  $('#pk').onclick = async () => {
    const p = await nat('pick'); if (p.cancel) return; if (p.error) return window.__toast(p.error);
    $('#res').textContent = p.name + ' 보내는 중…';
    const r = await nat('uploadPicked', base() + '/api/upload?name=' + encodeURIComponent(p.name), hdr());
    if (r.error) { $('#res').textContent = ''; return window.__toast(r.error); }
    $('#res').textContent = r.status === 200 ? '✔ ' + p.name + ' 을(를) 보냈어요' : '보내지 못했어요 (' + r.status + ')';
  };
}

/* ---------- 좌우로 밀어서 탭 이동 ---------- */
const TABS = ['home', 'files', 'send'];
(function swipe() {
  let x0 = 0, y0 = 0, t0 = 0, ok = false;
  document.addEventListener('touchstart', e => {
    ok = !tabs.hidden && !document.querySelector('.sheet') && e.touches.length === 1 && !e.target.closest('textarea,input');
    x0 = e.touches[0].clientX; y0 = e.touches[0].clientY; t0 = Date.now();
  }, { passive: true });
  document.addEventListener('touchend', e => {
    if (!ok) return; ok = false;
    const dx = e.changedTouches[0].clientX - x0, dy = e.changedTouches[0].clientY - y0;
    if (Math.abs(dx) < 70 || Math.abs(dy) > Math.abs(dx) * 0.6 || Date.now() - t0 > 700) return;
    const i = TABS.indexOf(tab) + (dx < 0 ? 1 : -1);
    if (i < 0 || i >= TABS.length) return;
    tab = TABS[i];
    view.style.transition = 'none'; view.style.transform = `translateX(${dx < 0 ? 40 : -40}px)`; view.style.opacity = '.3';
    showFiles();
    requestAnimationFrame(() => requestAnimationFrame(() => { view.style.transition = 'transform .18s,opacity .18s'; view.style.transform = ''; view.style.opacity = ''; }));
  }, { passive: true });
})();

/* ---------- 설정 메뉴 / 업데이트 ---------- */
let updState = null;
function closeSheet() { const s = document.querySelector('.sheet'); if (s) s.remove(); }
function openMenu() {
  closeSheet();
  const s = document.createElement('div'); s.className = 'sheet';
  s.innerHTML = `<div><h3>설정</h3>
    <div class="kv"><span>연결된 PC</span><b>${esc(st.session ? st.pc + ' (' + st.host + ')' : '없음')}</b></div>
    <div class="kv"><span>화면 버전</span><b>${info.ui} (${esc(info.source)})</b></div>
    <div class="kv"><span>앱 버전</span><b>${esc(info.apk)}</b></div>
    <button class="btn g" id="upd">${updState === 'available' ? '새 화면 받기' : '업데이트 확인'}</button>
    ${st.session ? '<button class="btn g" id="dc">연결 해제</button>' : ''}
    <button class="btn g" id="cl">닫기</button></div>`;
  s.onclick = e => { if (e.target === s) closeSheet(); };
  document.body.appendChild(s);
  $('#cl').onclick = closeSheet;
  if ($('#dc')) $('#dc').onclick = () => { closeSheet(); disconnect(); };
  $('#upd').onclick = async () => {
    const b = $('#upd'); b.disabled = true;
    if (updState !== 'available') { b.textContent = '확인 중…'; const r = await nat('updateCheck'); updState = r.state;
      if (r.state === 'available') { b.textContent = '새 화면 받기'; b.disabled = false; return window.__toast('새 화면 ' + r.version + ' 이(가) 있어요'); }
      b.textContent = '업데이트 확인'; b.disabled = false;
      return window.__toast(r.state === 'latest' ? '최신 화면이에요' : r.state === 'needApk' ? '앱을 새로 설치해야 해요' : (r.error || '확인하지 못했어요')); }
    b.textContent = '받는 중…'; const r = await nat('updateApply');
    if (r.state === 'applied') { window.__toast('적용했어요. 다시 시작합니다'); setTimeout(() => Native.reload(), 700); }
    else { b.disabled = false; b.textContent = '새 화면 받기'; window.__toast(r.error || '받지 못했어요'); }
  };
}

/* ---------- 시작 ---------- */
if (window.Native) { try { Native.setConn(st.host || '', st.port || 0, st.session || '', st.pc || ''); } catch (e) { } }
(async function start() {
  if (!st.session || !st.host) showConnect(); else {
    view.innerHTML = '<p class="empty">PC 에 연결하는 중…</p>'; setHeader(st.pc || 'Multi Pad', false);
    try { await api('/api/ping'); showFiles(); } catch (e) { setState('끊김', 'bad'); showConnect(e.auth ? e.message : 'PC 에 연결하지 못했어요. PC 가 켜져 있고 같은 와이파이인지 확인하고 QR 을 다시 찍어 주세요.'); }
  }
  if (window.Native) { Native.bootOk(); nat('updateCheck').then(r => { updState = r.state; if (r.state === 'available') window.__toast('새 화면이 있어요 (⋮ → 새 화면 받기)'); }); }
})();
