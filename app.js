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
const XF = ['download', 'downloadToDownloads', 'http', 'uploadPicked', 'uploadSaved'];
const nat = (fn, ...a) => new Promise(r0 => { const id = ++seq; let r = r0; if (XF.includes(fn)) { xferBusy++; r = v => { xferBusy--; r0(v); }; } pend[id] = r; try { Native[fn](id, ...a); } catch (e) { delete pend[id]; r({ error: String(e) }); } });
const info = JSON.parse(window.Native ? Native.info() : '{"ui":0,"source":"-","apk":"-","model":"폰"}');

/* ---------- 저장된 연결 ---------- */
const st = { host: '', port: 0, session: '', pc: '' };
try { Object.assign(st, JSON.parse(localStorage.getItem('conn') || '{}')); } catch (e) { }
/* PC 연결(테더링)은 선택 기능: 설정에서 켜야 쓴다 (기본 꺼짐 — 꺼져 있으면 네트워크를 전혀 쓰지 않는 단독 앱) */
const linkOn = () => localStorage.getItem('pclink') === '1';
/* PC 연결 허용 시간: 끝나면 자동으로 끄되, 파일을 주고받는 중이거나 PC 문서를 열어 둔 동안은 유지 */
const linkUntil = () => +localStorage.getItem('pcuntil') || 0;
let xferBusy = 0;
const ticksLeft = () => { const m = Math.max(0, Math.round((linkUntil() - Date.now()) / 60000)); return m >= 60 ? Math.floor(m / 60) + '시간 ' + (m % 60) + '분' : m + '분'; };
/* 허용 시간 맞추기: PC 와 폰의 남은 시간을 비교해 더 짧은 쪽을 서로 따른다 */
async function allowSync() {
  if (!linkOn() || !st.session || !st.host || xferBusy > 0) return;
  try {
    const r = await api('/api/ping'); if (r.status !== 200) return; const pcLeft = +JSON.parse(r.text || '{}').left;
    const u = linkUntil(), own = u ? Math.max(0, (u - Date.now()) / 1000) : -1;
    if (pcLeft >= 0 && (own < 0 || pcLeft < own - 2)) { localStorage.setItem('pcuntil', String(Date.now() + pcLeft * 1000)); }
    else if (own >= 0 && (pcLeft < 0 || own < pcLeft - 2)) { await api('/api/allow?sec=' + Math.floor(own), 'POST', ''); }
  } catch (e) { }
}
setInterval(allowSync, 20000);
let extAsking = false;
async function linkExpireCheck() {
  const u = linkUntil(); if (!linkOn() || !u || Date.now() < u) return;
  if (xferBusy > 0 || (activeDoc && activeDocPc) || extAsking) return;
  extAsking = true;
  const m = +localStorage.getItem('pcdur') || 10;
  const yes = await Promise.race([ask('PC 연결 허용 시간이 끝났어요.\n' + m + '분 더 연장할까요?', '연장'), new Promise(r => setTimeout(() => { closeSheet(); r(false); }, 30000))]);
  extAsking = false;
  if (yes) { localStorage.setItem('pcuntil', String(Date.now() + m * 60000)); return window.__toast('연장했어요'); }
  localStorage.setItem('pclink', '0'); localStorage.removeItem('pcuntil'); applyConn(); renderTabs();
  window.__toast('PC 연결을 껐어요'); if (!document.querySelector('.sheet') && !activeDoc) showFiles();
}setInterval(linkExpireCheck, 15000);
/* 화면을 2분 넘게 떠나면(앱 쪽에서 감지) PC 연결을 끊고 끈다. 다시 켜면 PC 연결은 꺼진 상태 */
function lockNow() { st.session = ''; try { save(); } catch (e) { } localStorage.setItem('pclink', '0'); localStorage.removeItem('pcuntil'); try { applyConn(); } catch (e) { } }
window.__lock = lockNow;

const LINK_OPTS = [['10분', 10], ['15분', 15], ['30분', 30], ['1시간', 60], ['2시간', 120], ['계속', 0]];
const applyConn = () => { try { Native.setConn(linkOn() ? st.host || '' : '', linkOn() ? st.port || 0 : 0, linkOn() ? st.session || '' : '', linkOn() ? st.pc || '' : ''); } catch (e) { } };
const save = () => { localStorage.setItem('conn', JSON.stringify(st)); applyConn(); };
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
/* 연결한 PC 별칭 (이 폰 안에만 저장, PC 이름별) */
const pcAliases = () => { try { return JSON.parse(localStorage.getItem('pcalias') || '{}') || {}; } catch (e) { return {}; } };
const pcName = () => pcAliases()[st.pc] || st.pc || '';
function askName(title, cur) { return new Promise(res => { const s = document.createElement('div'); s.className = 'sheet'; s.innerHTML = '<div><h3>' + esc(title) + '</h3><input id="nm" maxlength="30" placeholder="별칭 (비우면 원래 이름)" style="width:100%;box-sizing:border-box;margin:8px 0"><button class="btn" id="ok">저장</button><button class="btn g" id="no">취소</button></div>'; document.body.appendChild(s); const i = s.querySelector('#nm'); i.value = cur || ''; setTimeout(() => i.focus(), 100); s.querySelector('#ok').onclick = () => { const v = i.value.trim(); s.remove(); res(v); }; s.querySelector('#no').onclick = () => { s.remove(); res(null); }; i.onkeydown = e => { if (e.key === 'Enter') s.querySelector('#ok').click(); }; }); }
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
let exitAsking = false;
window.__back = () => { if (document.querySelector('.sheet')) { closeSheet(); return true; } if (backFn) { const f = backFn; backFn = null; f(); return true; } if (tab !== 'home') { tab = 'home'; showFiles(); return true; } if (!exitAsking) { exitAsking = true; ask('앱을 종료할까요?', '종료', true).then(y => { exitAsking = false; if (y) { try { Native.quit(); } catch (e) { } } }); } return true; };
backBtn.onclick = () => window.__back();
$('#menu').onclick = () => { tab = 'settings'; showFiles(); };
tabs.querySelectorAll('button').forEach(b => b.onclick = () => { tab = b.dataset.tab; showFiles(); });

/* ---------- 연결 ---------- */
function showConnect(msg) {
  tabs.hidden = true; $('#fab').hidden = true; view.className = ''; backFn = () => { tab = 'home'; showFiles(); }; setHeader('PC 연결', true); setState('');
  view.innerHTML = `
    <div class="card"><h2>QR 로 연결</h2><p>PC 의 Multi Pad → 휴대폰 연결 창에 보이는 QR 을 찍어 주세요. 같은 와이파이여야 해요.</p>
      <button class="btn" id="scan">QR 스캔</button></div>
    <div class="card"><h2>번호로 연결</h2><p>QR 이 안 되면 PC 화면의 주소와 4자리 번호를 입력하세요.</p>
      <label>PC 주소 (예: 192.168.0.12:48210)</label><input type="text" id="addr" inputmode="url" value="${esc(st.host ? st.host + ':' + st.port : '')}">
      <label>4자리 번호</label><input type="tel" id="pin" maxlength="4" enterkeyhint="go" autocomplete="off">
      <button class="btn g" id="manual">연결</button></div>
    <p class="empty" id="msg">${esc(msg || '')}</p><div style="height:45vh"></div>`;
  $('#scan').onclick = scanQr;
  // 키보드가 '연결' 버튼을 가리지 않게: 입력칸이 보이도록 스크롤하고, 키보드의 이동(Enter) 키로도 연결
  ['#addr', '#pin'].forEach(x => $(x).addEventListener('focus', e => setTimeout(() => e.target.scrollIntoView({ block: 'center', behavior: 'smooth' }), 350)));
  $('#pin').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); $('#pin').blur(); $('#manual').click(); } });
  $('#addr').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); $('#pin').focus(); } });
  if (st.host && st.port) setTimeout(() => { try { $('#pin').focus(); } catch (x) { } }, 400);   // 이전에 연결한 PC 면 번호만 넣으면 됨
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
  const url = `https://${host}:${port}/api/pair?${q}&name=${encodeURIComponent(info.model)}&dk=${devKey()}`;
  const r = await nat('http', 'GET', url, '{}', '');
  if (r.error) return window.__toast('연결 실패: ' + r.error);
  let j = {}; try { j = JSON.parse(r.text); } catch (e) { }
  if (r.status !== 200 || !j.session) return window.__toast(j.error || '연결하지 못했어요');
  Object.assign(st, { host, port, session: j.session, pc: j.pc || 'PC' }); save();
  window.__toast(st.pc + ' 에 연결됐어요'); syncAsked = false;
  enableLink(); tab = 'home';   // 연결했다는 건 PC 연결을 쓰겠다는 뜻 → 켜 두고 문서 화면(PC 파일)으로
  showFiles();
}

function disconnect() { st.session = ''; save(); showConnect('연결을 해제했어요'); }

/* ---------- 열린 문서 탭 (멀티 패드처럼 여러 문서를 탭으로) ---------- */
let openDocs = [], activeDoc = '', activeDocPc = false;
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
  activeDoc = f.name; activeDocPc = !f.local; renderDocTabs();
  const rec = JSON.parse(localStorage.getItem('recent') || '[]').filter(x => x.name !== f.name); rec.unshift({ name: f.name, where: f.where, size: f.size, modified: f.modified });
  localStorage.setItem('recent', JSON.stringify(rec.slice(0, 8)));
}
const recentFiles = () => { try { return JSON.parse(localStorage.getItem('recent') || '[]'); } catch (e) { return []; } };
const typeLabel = n => ({ xlsx: '시트', xlsm: '시트', docx: '문서', pptx: '슬라이드', pdf: 'PDF', md: '마크다운', txt: '메모' }[ext(n)] || (T_IMG.includes(ext(n)) ? '이미지' : '파일'));
const fileRow = f => { const d = document.createElement('div'); d.className = 'file'; d.innerHTML = `<div class="ico t-${esc(ext(f.name))}">${esc(ext(f.name).slice(0, 4).toUpperCase() || 'FILE')}</div><div class="nm"><b>${esc(f.name)}</b><small>${typeLabel(f.name)} · ${kb(f.size)} · ${esc(f.modified)}</small></div><button class="kb" aria-label="더 보기">⋮</button>`; if (selMode) { d.classList.toggle('sel', selSet.has(f.name)); d.querySelector('.kb').textContent = selSet.has(f.name) ? '☑' : '☐'; } d.onclick = ev => { if (selMode) { selSet.has(f.name) ? selSet.delete(f.name) : selSet.add(f.name); const h = d.parentElement && d.parentElement.parentElement; if (h && h._paint) h._paint(); return; } if (ev.target.classList.contains('kb')) { ev.stopPropagation(); return fileMenu(f); } if (typeOf(f.name) === 'other') return toDownloads(f, true); openFile(f); }; return d; };

/* ---------- 홈 / 파일 ---------- */
let files = [], scope = 'share', ftype = 'all', fquery = '';
const SORTS = [['new', '최신순'], ['old', '오래된순'], ['name', '이름순'], ['size', '큰 순'], ['type', '종류순']];
let fsort = localStorage.getItem('fsort') || 'new', selMode = false, selVisible = []; const selSet = new Set();
let showSeq = 0;
async function loadFiles() { const r = await api('/api/files'); files = JSON.parse(r.text); setState('연결됨', 'ok'); }
function connFail(e) {
  setState('끊김', 'bad'); if (e.auth) return showConnect(e.message);
  view.innerHTML = `<p class="empty">PC 에 연결하지 못했어요<br>${esc(e.message)}</p><button class="btn g" id="retry">다시 시도</button><button class="btn g" id="rc">다시 연결</button>`; $('#retry').onclick = showFiles; $('#rc').onclick = () => { if (st.host && st.pc) resumePc(); else showConnect(); };
}

async function showFiles() {
  if (tab === 'link' && !linkOn()) tab = 'home';
  closeSheet(); backFn = null; view.className = ''; activeDoc = ''; renderDocTabs();
  tabs.hidden = false; $('#fab').hidden = true; tabs.querySelectorAll('button').forEach(b => b.classList.toggle('on', b.dataset.tab === tab));
  setHeader(tab === 'home' ? 'Multi Pad' : tab === 'link' ? '테더링' : '설정', false);
  if (tab === 'link') return showLink();
  if (tab === 'settings') return showSettings();
  // 홈을 다시 읽을 때 화면을 비우지 않고 스크롤 위치를 지킨다 (목록이 갑자기 바뀌어 엉뚱한 곳을 누르는 문제 방지)
  const keepTop = (tab === 'home' && view.querySelector('.hero')) ? view.scrollTop : 0;
  const keepScroll = () => { if (keepTop) { view.scrollTop = keepTop; setTimeout(() => { view.scrollTop = keepTop; }, 250); } };
  if (!keepTop) view.innerHTML = '<p class="empty">불러오는 중…</p>'; const mySeq = ++showSeq;
  try { if (!linkOn() || !st.session || !st.host) throw Object.assign(new Error('연결 안 됨'), { off: true }); await Promise.race([loadFiles(), new Promise((_, no) => setTimeout(() => no(new Error('PC 응답이 없어요')), 12000))]); if (mySeq !== showSeq) return; }
  catch (e) { if (mySeq !== showSeq) return; if (tab === 'home') { files = []; setState(linkOn() ? (st.session ? '끊김' : '연결 안 됨') : '', 'bad'); showHome(true); return keepScroll(); } if (e.off) return showLinkNeeded(); return connFail(e); }
  if (tab === 'home') { showHome(false); keepScroll(); allowSync(); if (!syncAsked) { syncAsked = true; calSync(true); } }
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
  try { const r = await api('/api/cal'); if (r.status !== 200) throw new Error('PC 가 일정 동기화를 지원하지 않아요 (PC 프로그램을 최신으로 업데이트해 주세요)'); j = JSON.parse(r.text); if (j.tags && typeof j.tags === 'object') localStorage.setItem('tagcol', JSON.stringify(j.tags)); }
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
  const t = new Date(); t.setHours(0, 0, 0, 0); const M = calMap(t, addD(t, 90)), out = [];
  for (const k of Object.keys(M).sort()) for (const x of M[k]) { if (out.length >= 3) return out; if (!out.some(o => o._o.Id === x.e.Id)) out.push(Object.assign({}, x.e, { Start: k + 'T' + (x.e.Start || '').slice(11), _o: x.e })); }
  return out;
}const dayText = e => { const d = new Date(e.Start); return (d.getMonth() + 1) + '/' + d.getDate() + ' (' + '일월화수목금토'[d.getDay()] + ')' + (e.AllDay ? ' 종일' : ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes())); };

function calRows(box) {
  const l = calUpcoming();
  if (!l.length) { box.innerHTML = '<p class="empty small">다가오는 일정이 없어요</p>'; return; }
  box.innerHTML = '';
  l.forEach(e => {
    const d = document.createElement('div'); d.className = 'file';
    d.innerHTML = `<div class="ico cal" style="color:${evColor(e)};box-shadow:inset 0 0 0 2px ${evColor(e)}">${new Date(e.Start).getDate()}</div><div class="nm"><b>${esc(tagless(e.Title) || '(제목 없음)')}</b><small>${dayText(e)}</small></div>`;
    d.onclick = () => { calSel = new Date((e.Start || '').slice(0, 10) + 'T00:00:00'); calEdit(e._o || e); };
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

/* 연결 버튼: 이전에 연결한 PC 가 있으면 다시 연결할지 먼저 묻는다 */
function enableLink() {
  localStorage.setItem('pclink', '1'); if (!localStorage.getItem('pcdur')) localStorage.setItem('pcdur', '10');
  const m = +localStorage.getItem('pcdur'); if (m) localStorage.setItem('pcuntil', String(Date.now() + m * 60000)); else localStorage.removeItem('pcuntil');
  syncAsked = false; try { applyConn(); renderTabs(); } catch (e) { }
}
/* 이 폰의 '다시 연결' 열쇠 (이 앱 안에만 저장). 한 번 연결한 PC 에 번호 없이, PC 의 허용만으로 다시 연결할 때 쓴다 */
function devKey() { let k = localStorage.getItem('dk'); if (!k || k.length < 24) { k = Array.from(crypto.getRandomValues(new Uint8Array(24))).map(b => 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789'[b % 62]).join(''); localStorage.setItem('dk', k); } return k; }
async function resumePc() {
  window.__toast('PC 에 다시 연결을 요청했어요 (PC 에 허용 창이 떠요)…');
  const r = await nat('http', 'GET', `https://${st.host}:${st.port}/api/resume?dk=${devKey()}&name=${encodeURIComponent(info.model)}`, '{}', '');
  let j = {}; try { j = JSON.parse(r.text || '{}'); } catch (e) { }
  if (r.error || r.status !== 200 || !j.session) { showConnect(r.error ? 'PC 에 닿지 않아요. PC 의 Multi Pad → 휴대폰 연결 창을 열어 두고(공유 켜기), 같은 와이파이인지 확인해 주세요. PC 를 다시 켰다면 QR 이나 번호로 연결해 주세요' : (j.error || '다시 연결하지 못했어요. 번호로 연결해 주세요')); return false; }
  Object.assign(st, { session: j.session, pc: j.pc || st.pc }); save();
  window.__toast(st.pc + ' 에 다시 연결됐어요'); syncAsked = false; enableLink(); try { applyConn(); renderTabs(); } catch (e) { } tab = 'home'; showFiles(); return true;
}
async function goConnect() {
  if (st.host && st.pc) { if (!await ask('이전에 연결한 PC 가 있어요.\n' + st.pc + ' (' + st.host + ')\n다시 연결할까요?\n(PC 에서 허용만 누르면 돼요)', '연결')) return; enableLink(); return resumePc(); }
  if (!linkOn()) enableLink();
  tab = 'link'; showFiles();
}
function showLinkNeeded() { view.innerHTML = '<p class="empty">PC 와 연결하면 볼 수 있어요</p><button class="btn" id="gl">테더링 · 연결</button>'; $('#gl').onclick = goConnect; }

/* ---------- 메인 화면: 보기 · 작성 · 수정 (폰 안에서 동작, PC 연결은 선택) ---------- */
function showHome(offline) {
  const solo = !linkOn(), nShare = files.filter(f => f.where !== 'inbox').length, nIn = files.filter(f => f.where === 'inbox').length;
  // 연결 중에는 PC 파일을 위쪽에(주 용도), 연결이 없을 때는 안내만 아래쪽에
  const PCBLK = `<h3 class="sec">PC 파일 <span id="go-refresh" class="rf" aria-label="새로고침">⟳</span> ${browseOn() ? '<span class="act" id="go-browse">▤ 찾아보기</span>' : ''}<span class="act" id="go-send">⇪ PC로 보내기</span></h3>${clipOn() ? '<div class="quick two"><button id="clip-get"><i>⎘</i>PC 클립보드 가져오기</button><button id="clip-put"><i>⎗</i>폰 클립보드 보내기</button></div>' : ''}<div id="pcfiles"></div>`;
  view.innerHTML = `
    <div class="hero"><img src="logo.png" alt=""><div><b>${solo || offline ? 'Multi Pad' : esc(pcName() || 'PC')}</b><small>${solo ? '문서 보기 · 작성 · 수정' : offline ? 'PC 연결 안 됨 · 폰 문서는 그대로 쓸 수 있어요' : '연결됨 · 공유 ' + nShare + '개 · 받은 파일 ' + nIn + '개'}</small></div>${offline || solo ? `<button class="btn" id="hero-link">${solo ? 'PC 연결' : '연결'}</button>` : ''}</div>
    <h3 class="sec">새로 작성</h3>
    <div class="quick">
      <button data-k="txt"><i><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 6h14M5 12h14M5 18h9"/></svg></i>메모</button><button data-k="md"><i><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 18V6l5 6 5-6v12M19 6v11M16 14l3 3 3-3"/></svg></i>마크다운</button>
      <button data-k="xlsx"><i><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M10 10v10"/></svg></i>시트</button><button data-k="docx"><i><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6M8 12l2 6 2-4 2 4 2-6"/></svg></i>문서</button>
    </div>
    ${solo || offline ? '' : PCBLK}
    <h3 class="sec">내 문서 <span id="my-refresh" class="rf" aria-label="새로고침">⟳</span> <span class="act" id="imp">⤓ 폰에서 가져오기</span></h3><div id="mydocs"></div>
    <h3 class="sec">다가오는 일정 <span class="act" id="cal-add">＋ 추가</span><span class="act" id="cal-open">▦ 달력</span>${solo ? '' : '<span class="act" id="cal-sync">동기화</span>'}</h3><div id="calbox"></div>
    ${solo || !offline ? '' : PCBLK}
    <p class="hint">${solo ? '다른 앱에서 <b>공유 → Multi Pad 모바일</b> 로 보내도 열려요' : '다른 앱에서 파일을 <b>공유 → Multi Pad 모바일</b> 로 보내면 폰에 저장하지 않고 바로 PC 로 복사돼요.'}</p>`;
  localList($('#mydocs')).catch(lErr);
  calRows($('#calbox')); if ($('#cal-sync')) $('#cal-sync').onclick = () => calSync(false); $('#cal-add').onclick = () => { calSel = new Date(); calSel.setHours(0, 0, 0, 0); calEdit(null); }; $('#cal-open').onclick = () => { calCur = new Date(); calCur.setDate(1); calSel = new Date(); calSel.setHours(0, 0, 0, 0); showCalendar(); };
  $('#imp').onclick = localImport;
  $('#my-refresh').onclick = () => { window.__toast('내 문서를 새로 읽어요…'); localList($('#mydocs')).catch(lErr); };
  if ($('#hero-link')) $('#hero-link').onclick = goConnect;
  view.querySelectorAll('.quick [data-k]').forEach(b => b.onclick = () => localCreate(b.dataset.k));
  if (solo) { } else if (offline) $('#pcfiles').innerHTML = '<p class="empty small">PC 와 연결하면 PC 의 문서를 열어 보고 고칠 수 있어요 (테더링 탭)</p>'; else showFileList($('#pcfiles'));
  if ($('#go-browse')) $('#go-browse').onclick = () => { if (!st.session) return window.__toast('PC 와 연결한 뒤 쓸 수 있어요'); showBrowse(''); };
  if ($('#clip-get')) { $('#clip-get').onclick = clipFromPc; $('#clip-put').onclick = clipToPc; }
  if ($('#go-refresh')) $('#go-refresh').onclick = async () => { window.__toast('공유 폴더를 새로 읽어요…'); await showFiles(); };
  if ($('#go-send')) $('#go-send').onclick = () => { if (!st.session) return window.__toast('PC 와 연결한 뒤 보낼 수 있어요'); showSend(); };
}

/* 다른 앱에서 '공유/열기' 로 들어온 파일: PC 연결이 꺼져 있으면 내 문서로 가져온다 */
window.__incoming = async () => {
  let a = []; try { a = JSON.parse(Native.takeIncoming() || '[]'); } catch (e) { }
  let n = 0, last = '';
  for (const x of a) {
    try { const res = await fetch('/docs/' + encodeURIComponent(x.path)); if (!res.ok) continue; const buf = await res.arrayBuffer(); if (buf.byteLength > MAX_LOCAL_F()) { window.__toast('너무 커서 건너뛰었어요: ' + x.name); continue; } last = await uniqueName(safeName(x.name)); await LDB.put(last, buf); n++; } catch (e) { }
  }
  if (!n) return;
  window.__toast(n === 1 ? '열었어요: ' + last : n + '개를 내 문서로 가져왔어요');
  if (n === 1) localOpen(last); else { tab = 'home'; showFiles(); }
};
async function quickNew(kind) {
  const d = new Date(), p = n => String(n).padStart(2, '0');
  const name = ({ txt: '메모', md: '노트', xlsx: '시트', docx: '문서' })[kind] + ' ' + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes());
  try {
    const r = await api(`/api/new?kind=${kind}&name=${enc(name)}`, 'POST', ''); const j = JSON.parse(r.text || '{}');
    if (r.status !== 200) throw new Error(j.error || '만들지 못했어요');
    await loadFiles(); const nf = files.find(x => x.name === j.saved); window.__toast('만들었어요: ' + j.saved); if (nf) openFile(nf);
  } catch (e) { window.__toast(e.message); }
}

const TYPES = [['all', '전체'], ['sheet', '시트'], ['doc', '문서'], ['slide', 'PPT'], ['pdf', 'PDF'], ['text', '글'], ['img', '이미지'], ['other', '기타']];
const typeOf = n => { const e = ext(n); return e === 'xlsx' || e === 'xlsm' ? 'sheet' : e === 'docx' ? 'doc' : e === 'pptx' ? 'slide' : e === 'pdf' ? 'pdf' : T_IMG.includes(e) ? 'img' : T_TEXT.includes(e) ? 'text' : 'other'; };
function showFileList(host) {
  host = host || view; const $h = s => host.querySelector(s);
  host.innerHTML = `<div class="seg"><button data-s="share">공유 파일</button><button data-s="inbox">받은 파일</button></div>
    <input type="text" id="fq" class="search" placeholder="파일 이름 검색" value="${esc(fquery)}">
    <div class="ftools"><select id="fsort" aria-label="정렬">${SORTS.map(([k, l]) => `<option value="${k}" ${k === fsort ? 'selected' : ''}>${l}</option>`).join('')}</select><button class="btn g" id="fsel">${selMode ? '선택 끝내기' : '선택'}</button></div>
    <div class="chips">${TYPES.map(([k, l]) => `<button data-t="${k}" class="${k === ftype ? 'on' : ''}">${l}</button>`).join('')}</div><div id="fl"></div>`;
  host.querySelectorAll('.seg button').forEach(b => { b.classList.toggle('on', b.dataset.s === scope); b.onclick = () => { scope = b.dataset.s; showFileList(host); }; });
  host.querySelectorAll('.chips button').forEach(b => b.onclick = () => { ftype = b.dataset.t; showFileList(host); });
  const paint = () => {
    const q = fquery.trim().toLowerCase();
    const list = files.filter(f => (f.where === 'inbox') === (scope === 'inbox') && (ftype === 'all' || typeOf(f.name) === ftype) && (!q || f.name.toLowerCase().includes(q)));
    const cmp = { new: (a, b) => String(b.modified).localeCompare(String(a.modified)), old: (a, b) => String(a.modified).localeCompare(String(b.modified)), name: (a, b) => a.name.localeCompare(b.name, 'ko'), size: (a, b) => b.size - a.size, type: (a, b) => ext(a.name).localeCompare(ext(b.name)) || a.name.localeCompare(b.name, 'ko') }[fsort] || (() => 0);
    list.sort(cmp);
    const box = $h('#fl'); box.innerHTML = ''; selVisible = list;
    selBar(host);
    if (!list.length) { box.innerHTML = `<p class="empty">${files.length ? '조건에 맞는 파일이 없어요' : scope === 'inbox' ? '폰에서 보낸 파일이 없어요' : '공유된 파일이 없어요<br>PC 의 공유 폴더에 파일을 넣으면 여기에 보여요'}</p>`; return; }
    list.forEach(f => box.appendChild(fileRow(f)));
  };
  $h('#fq').oninput = e => { fquery = e.target.value; paint(); };
  $h('#fsort').onchange = e => { fsort = e.target.value; localStorage.setItem('fsort', fsort); paint(); };
  $h('#fsel').onclick = () => { selMode = !selMode; selSet.clear(); showFileList(host); };
  host._paint = paint;
  paint();
}

/* ---------- 여러 개 선택: 폰에 저장 / PC 에서 삭제 ---------- */
function selBar(host) {
  let bar = host.querySelector('.selbar'); if (!selMode) { if (bar) bar.remove(); return; }
  if (!bar) { bar = document.createElement('div'); bar.className = 'selbar'; host.appendChild(bar); }
  const n = selSet.size;
  bar.innerHTML = `<span>${n}개 선택</span><button class="btn g" id="sa">${n && n === selVisible.length ? '선택 해제' : '전체'}</button><button class="btn" id="sdn" ${n ? '' : 'disabled'}>폰에 저장</button><button class="btn d" id="sdl" ${n ? '' : 'disabled'}>삭제</button>`;
  bar.querySelector('#sa').onclick = () => { if (n && n === selVisible.length) selSet.clear(); else selVisible.forEach(f => selSet.add(f.name)); host._paint(); };
  bar.querySelector('#sdn').onclick = async () => {
    const L = selVisible.filter(f => selSet.has(f.name)); if (!L.length) return;
    const big = L.reduce((s, f) => s + f.size, 0);
    if (!await ask(L.length + '개 (' + kb(big) + ') 를 폰의 다운로드 폴더에 저장할까요?' + (big > 200 * 1048576 ? '\n용량이 커요. 와이파이에서 받는 걸 권해요.' : ''), '저장')) return;
    let ok = 0; for (let i = 0; i < L.length; i++) { window.__toast('받는 중 ' + (i + 1) + '/' + L.length + ' · ' + L[i].name); if (await toDownloads(L[i], false, true)) ok++; }
    window.__toast(ok + '개를 저장했어요: 내 파일 → 다운로드 → MultiPad'); selMode = false; selSet.clear(); showFileList(host);
    if (ok && typeof Native.openDownloads === 'function') setTimeout(() => Native.openDownloads(), 600);
  };
  bar.querySelector('#sdl').onclick = async () => {
    const L = selVisible.filter(f => selSet.has(f.name)); if (!L.length) return;
    if (!await ask(L.length + '개를 PC 에서 삭제할까요?\n파일마다 PC 에서 허용해야 하고, 삭제된 파일은 .백업 폴더로 옮겨져요.', '삭제', true)) return;
    let ok = 0; for (let i = 0; i < L.length; i++) {
      window.__toast('PC 에서 허용을 기다려요 ' + (i + 1) + '/' + L.length);
      try { const r = await api('/api/del?name=' + enc(L[i].name), 'POST', ''); if (r.status === 200) ok++; else if (r.status === 403 || r.status === 409) break; } catch (e) { break; }
    }
    window.__toast(ok + '개를 삭제했어요'); selMode = false; selSet.clear(); showFiles();
  };
}

/* ---------- 간단한 마크다운 미리보기 ---------- */
// PC 에서 붙인 문서 속성(맨 앞 --- 이름: 값 ---)·줄 메모·표 설정 줄은 미리보기에 글로 나오지 않게 뺀다
function mdClean(src, map) {
  const L = src.replace(/\r/g, '').split('\n'); const skip = mdPropEnd(L);
  let code = false; const out = [];
  for (let i = skip; i < L.length; i++) {
    const x = L[i]; if (/^```/.test(x)) code = !code;
    if (code || !/^\s*<!-- pad:.*-->\s*$/.test(x)) { out.push(x.replace(/[ \t]*<!-- memo.*?-->/g, '')); if (map) map.push(i); }
  }
  return out.join('\n');
}
/* 맨 앞 문서 속성(--- 이름: 값 ---)이 차지하는 줄 수 */
function mdPropEnd(L) {
  if ((L[0] || '').trim() !== '---') return 0;
  const e = L.findIndex((x, i) => i > 0 && x.trim() === '---'); if (e <= 0) return 0;
  const body = L.slice(1, e);
  return body.some(x => /^[^\s:#][^:]*:(\s|$)/.test(x)) && body.every(x => /^[^\s:#][^:]*:(\s|$)/.test(x) || /^\s*-\s/.test(x) || /^#/.test(x)) ? e + 1 : 0;
}
function mdHtml(src, marks) {
  const map = []; const lines = mdClean(src, map).split('\n'); let out = '', inCode = false, list = '', tbl = [], tblAt = 0;
  const at = i => marks ? ` data-a="${map[i]}"` : '';   // 원문 몇째 줄인지 (블록 손잡이용)
  const inl = s => esc(s).replace(/`([^`]+)`/g, '<code>$1</code>').replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>').replace(/(^|[^*])\*([^*\s][^*]*)\*/g, '$1<i>$2</i>').replace(/~~([^~]+)~~/g, '<s>$1</s>').replace(/\[([^\]]*)\]\([^)]*\)/g, '$1');
  const chk = s => { const m = /^(?:[-*+]\s+)?\[([ xX])\](?:\s+|$)/.exec(s); return m ? `<input type="checkbox" class="mdck" disabled${m[1] === ' ' ? '' : ' checked'}> ` + inl(s.slice(m[0].length)) : inl(s); };   // [ ] / [x] = 체크박스 (목록·표 칸)
  const endList = () => { if (list) { out += `</${list}>`; list = ''; } };
  const endTbl = () => { if (tbl.length) { const cells = l => l.trim().replace(/^\||\|$/g, '').split('|').map(c => chk(c.trim())); out += '<table class="mdt"' + at(tblAt) + '>' + tbl.filter((_, i) => i !== 1).map((l, i) => '<tr>' + cells(l).map(c => i === 0 ? `<th>${c}</th>` : `<td>${c}</td>`).join('') + '</tr>').join('') + '</table>'; tbl = []; } };
  const SEP = /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$/;
  for (let li = 0; li < lines.length; li++) {
    const ln = lines[li];
    if (/^```/.test(ln)) { endList(); endTbl(); out += inCode ? '</pre>' : '<pre' + at(li) + '>'; inCode = !inCode; continue; }
    if (inCode) { out += esc(ln) + '\n'; continue; }
    if (tbl.length ? ln.includes('|') && ln.trim() : ln.includes('|') && li + 1 < lines.length && SEP.test(lines[li + 1]) && lines[li + 1].includes('-')) { endList(); if (!tbl.length) tblAt = li; tbl.push(ln); continue; } else endTbl();
    let m;
    if ((m = /^(#{1,6})\s+(.*)$/.exec(ln))) { endList(); out += `<h${m[1].length}${at(li)}>${inl(m[2])}</h${m[1].length}>`; }
    else if ((m = /^\s*[-*+]\s+(.*)$/.exec(ln))) { if (list !== 'ul') { endList(); out += '<ul>'; list = 'ul'; } out += /^\[[ xX]\](\s|$)/.test(m[1]) ? `<li class="mdtk"${at(li)}>${chk(m[1])}</li>` : `<li${at(li)}>${inl(m[1])}</li>`; }
    else if ((m = /^\s*(\d+)[.)]\s+(.*)$/.exec(ln))) { if (list !== 'ol') { endList(); out += +m[1] === 1 ? '<ol>' : `<ol start="${+m[1]}"${m[1].length > 2 ? ` style="padding-left:${m[1].length + 1}em"` : ''}>`; list = 'ol'; } out += `<li${+m[1] >= 1000 ? ` value="${+m[1]}"` : ''}${at(li)}>${inl(m[2])}</li>`; }   // 연도처럼 큰 수는 쓴 그대로
    else if (/^\s*---+\s*$/.test(ln)) { endList(); out += `<hr${at(li)}>`; }
    else if ((m = /^>\s?(.*)$/.exec(ln))) { endList(); out += `<blockquote${at(li)}>${inl(m[1])}</blockquote>`; }
    else if (!ln.trim()) { endList(); }
    else { endList(); out += `<p${at(li)}>${inl(ln)}</p>`; }
  }
  endList(); endTbl(); return out;
}

/* ---------- 연결 · 테더링 탭 ---------- */
async function showLink() {
  const fp = (() => { try { return Native.getFp() || ''; } catch (e) { return ''; } })();
  const code = fp ? (fp.slice(0, 4) + '-' + fp.slice(4, 8)).toUpperCase() : '-';
  view.innerHTML = `
    <div class="card"><h2>현재 연결</h2>
      <div class="kv"><span>PC</span><b>${esc(pcName() || '-')}${pcName() !== st.pc && st.pc ? ' <small>('+esc(st.pc)+')</small>' : ''} <button class="btn g" id="lalias" style="padding:2px 10px;margin-left:6px">별칭</button></b></div>
      <div class="kv"><span>주소</span><b>${esc(st.host ? st.host + ':' + st.port : '-')}</b></div>
      <div class="kv"><span>확인 코드</span><b>${esc(code)}</b></div>
      <div class="kv"><span>상태</span><b id="lstate">확인 중…</b></div>
      <button class="btn g" id="lping">연결 확인</button></div>
    <div class="card"><h2>연결 방법</h2>
      <p><b>① 같은 와이파이</b><br>PC 와 폰이 같은 와이파이에 있으면 PC 의 Multi Pad → <b>휴대폰</b> 메뉴의 QR 을 찍어요.</p>
      <p><b>② USB 테더링</b><br>와이파이가 없을 때: USB 케이블로 PC 와 폰을 잇고 폰 <b>설정 → 연결 → 모바일 핫스팟 및 테더링 → USB 테더링</b> 을 켠 뒤 QR 을 찍어요.</p>
      <p><b>③ 폰 핫스팟</b><br>폰 핫스팟을 켜고 PC 를 거기에 연결해도 돼요.</p>
      <button class="btn" id="lqr">QR 로 연결</button>
      <button class="btn g" id="lman">주소·번호로 연결</button></div>
    <div class="card"><h2>보안</h2><p>연결은 암호화(TLS)되고 PC 인증서를 확인해요. 같은 사설망의 PC 하고만 연결하며, PC 화면의 <b>확인 코드</b>와 같을 때만 연결해 주세요.</p>
      <button class="btn d" id="ldis">연결 해제</button></div>`;
  const ping = async () => {
    const s = $('#lstate'); if (!s) return;
    if (!st.session) { s.textContent = '연결 안 됨'; return; }
    s.textContent = '확인 중…';
    try { const r = await api('/api/files'); s.textContent = r.status === 200 ? '연결됨' : '응답 이상 (' + r.status + ')'; setState('연결됨', 'ok'); }
    catch (e) { s.textContent = e.auth ? '세션 만료 - 다시 연결' : '끊김 (PC 꺼짐/다른 와이파이)'; setState('끊김', 'bad'); }
  };
  $('#lalias').onclick = async () => { if (!st.pc) return window.__toast('연결한 PC 가 없어요'); const v = await askName('이 PC 의 별칭', pcAliases()[st.pc] || ''); if (v === null) return; const m = pcAliases(); if (v) m[st.pc] = v; else delete m[st.pc]; localStorage.setItem('pcalias', JSON.stringify(m)); window.__toast(v ? '별칭을 저장했어요' : '별칭을 지웠어요'); showLink(); };
  $('#lping').onclick = ping; $('#lqr').onclick = scanQr; $('#lman').onclick = () => showConnect(); $('#ldis').onclick = async () => { if (await ask('PC 와의 연결을 해제할까요?', '해제', true)) disconnect(); };
  ping();
}
/* ---------- 파일 열기 ---------- */
const MIME = { pdf: 'application/pdf', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12', txt: 'text/plain', md: 'text/plain', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif' };
const mimeOf = n => MIME[ext(n)] || '*/*';
const enc = encodeURIComponent;

async function openFile(f) {
  if (f.local) return localOpen(f.name);
  const e = ext(f.name), n = enc(f.name);
  tabs.hidden = true; backFn = showFiles; setHeader(f.name, true); $('#fab').hidden = true; trackDoc(f);
  view.className = 'flush'; view.innerHTML = '<p class="empty">여는 중…</p>';
  try {
    if (e === 'xlsx' || e === 'xlsm') return await showXlsx(f);
    if (e === 'pptx' && f.size < 80 * 1048576) {                  // 원본 파일을 받아 폰에서 그대로 그린다. 안 되면 아래 PC 화면으로
      try {
        const r = await nat('download', base() + '/api/file?name=' + n, hdr(), f.name); if (r.error || r.status !== 200) throw new Error(r.error || '받지 못했어요');
        return await pptShow(f, await (await fetch('/docs/' + enc(r.path))).arrayBuffer(), () => showParas(f), () => shareFile(f));
      } catch (x) { console.warn('pptx', x); view.innerHTML = '<p class="empty">여는 중…</p>'; }
    }
    if (e === 'docx' || e === 'pptx') {
      const r = await api('/api/view?name=' + n);
      if (r.status !== 200) throw new Error('열 수 없어요 (' + r.status + ')');
      const bar = `<div class="bar"><button class="btn g" id="zo">축소</button><button class="btn g" id="zi">확대</button><button class="btn" id="ed">수정</button><button class="btn g" id="sh">공유</button></div>`;
      if (e === 'pptx') {
        view.innerHTML = `<div id="frw" style="flex:1;overflow:auto;background:#17191e"><div id="frs" style="position:relative"><iframe sandbox="allow-same-origin" id="fr" style="position:absolute;left:0;top:0;width:1000px;flex:none;transform-origin:0 0"></iframe></div></div>` + bar;
        const fr = $('#fr'), bx = $('#frs'), wr = $('#frw'); let k = wr.clientWidth / 1000, H = 800;
        const ap = () => { fr.style.transform = `scale(${k})`; fr.style.height = H + 'px'; bx.style.width = 1000 * k + 'px'; bx.style.height = H * k + 'px'; };
        fr.onload = () => { try { H = fr.contentDocument.documentElement.scrollHeight; } catch (x) { } ap(); };
        fr.srcdoc = r.text; ap();
        $('#zo').onclick = () => { k = Math.max(.2, k * .8); ap(); }; $('#zi').onclick = () => { k = Math.min(3, k * 1.25); ap(); };
      } else {
        view.innerHTML = `<iframe sandbox="" id="fr"></iframe>` + bar;
        const fr = $('#fr'); fr.srcdoc = r.text; let z = 1;
        $('#zo').onclick = () => { z = Math.max(.4, z - .2); fr.style.zoom = z; }; $('#zi').onclick = () => { z = Math.min(3, z + .2); fr.style.zoom = z; };
      }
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
      if (f.size > 25 * 1048576) throw new Error('PDF 가 너무 커요 (최대 25MB)');
      const r = await nat('download', base() + '/api/file?name=' + n, hdr(), f.name);
      if (r.error || r.status !== 200) throw new Error(r.error || '받지 못했어요');
      await pdfShow(f, r.path, () => shareFile(f));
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
const pcXl = f => ({ where: 'PC', share: () => shareFile(f),
  load: async () => { const r = await api('/api/doc?name=' + enc(f.name)); if (r.status !== 200) throw new Error(JSON.parse(r.text || '{}').error || '열 수 없어요'); return JSON.parse(r.text); },
  set: async (si, rr, c, v) => { const q = await api('/api/edit?name=' + enc(f.name) + '&sheet=' + (si + 1) + '&r=' + (rr + 1) + '&c=' + (c + 1), 'PUT', v, { 'Content-Type': 'text/plain; charset=utf-8' }); if (q.status !== 200) throw new Error(JSON.parse(q.text || '{}').error || '저장하지 못했어요'); } });
async function showXlsx(f, ad) {
  ad = ad || pcXl(f);
  let doc = await ad.load(), si = 0, z = 1;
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
  $('#zo').onclick = () => { z = Math.max(.15, z * .8); paint(); }; $('#zi').onclick = () => { z = Math.min(4, z * 1.25); paint(); };
  { const g = $('#grid'); let d0 = 0, z0 = 1; const dist = e => Math.hypot(e.touches[0].clientX - e.touches[1].clientX, e.touches[0].clientY - e.touches[1].clientY);
    g.style.touchAction = 'pan-x pan-y';
    g.addEventListener('touchstart', e => { if (e.touches.length === 2) { d0 = dist(e); z0 = z; } }, { passive: true });
    g.addEventListener('touchmove', e => { if (e.touches.length === 2 && d0) { z = Math.min(4, Math.max(.15, z0 * dist(e) / d0)); if (g.firstChild) g.firstChild.style.zoom = z; } }, { passive: true });
    g.addEventListener('touchend', e => { if (e.touches.length < 2) d0 = 0; }, { passive: true }); }
  $('#sh').onclick = () => ad.share();
  $('#grid').onclick = ev => {
    const td = ev.target.closest('td'); if (!td) return;
    const rr = +td.dataset.r, c = +td.dataset.c, sh = doc.sheets[si];
    sheetInput(`${colName(c)}${rr + 1}`, sh.raw[rr][c], async v => {
      await ad.set(si, rr, c, v); doc = await ad.load(); paint(); window.__toast(ad.where === 'PC' ? 'PC 에 저장했어요' : '폰에 저장했어요');
    }, ad.where);
  };
  paint();
}

/** 값 하나를 입력받는 아래 창 */
function sheetInput(title, value, onSave, where) {
  closeSheet();
  const s = document.createElement('div'); s.className = 'sheet';
  s.innerHTML = `<div><h3>${esc(title)}</h3><textarea id="si" spellcheck="false" style="min-height:90px;white-space:pre-wrap"></textarea><div class="row"><button class="btn g" id="c">취소</button><button class="btn" id="o">${where === '폰' ? '저장' : 'PC에 저장'}</button></div></div>`;
  document.body.appendChild(s); const ta = s.querySelector('#si'); ta.value = value || ''; ta.focus();
  s.onclick = e => { if (e.target === s) s.remove(); };
  s.querySelector('#c').onclick = () => s.remove();
  s.querySelector('#o').onclick = async () => { s.querySelector('#o').disabled = true; try { await onSave(ta.value); s.remove(); } catch (e) { window.__toast(e.message); s.querySelector('#o').disabled = false; } };
}

/* ---------- 워드/PPT: 문단을 눌러 수정 ---------- */
const pcParas = f => ({ where: 'PC',
  load: async () => { const r = await api('/api/doc?name=' + enc(f.name)); if (r.status !== 200) throw new Error(JSON.parse(r.text || '{}').error || '수정할 수 없어요'); return JSON.parse(r.text); },
  edit: async o => { const q = (o.s !== undefined ? 'slide=' + o.s + '&' : '') + 'para=' + o.p + (o.op ? '&op=' + o.op : ''); await editCall(f, q, o.text || ''); } });
async function showParas(f, ad) {
  ad = ad || pcParas(f);
  let doc; try { doc = await ad.load(); } catch (e) { return window.__toast(e.message); }
  const isPpt = doc.kind === 'pptx', sv = ad.where === 'PC' ? 'PC에 저장' : '저장';
  backFn = () => openFile(f); setHeader(f.name + ' · 수정', true);
  let h = '<div class="paras">';
  if (isPpt) doc.slides.forEach((s, si) => { const it = s.paras.map((t, pi) => t.trim() ? `<div class="para" data-s="${si}" data-p="${pi}">${esc(t)}</div>` : '').join(''); h += `<div class="scard"><h4>슬라이드 ${si + 1} / ${doc.slides.length}</h4>${it || '<p class="empty" style="padding:6px">(글자 없음)</p>'}</div>`; });
  else { doc.paras.forEach((t, pi) => { h += `<div class="para${t.trim() ? '' : ' blank'}" data-p="${pi}">${t.trim() ? esc(t) : '(빈 줄)'}</div>`; }); if (!doc.paras.length) h += '<p class="empty">내용이 없어요</p><button class="btn" id="first">첫 문단 쓰기</button>'; }
  view.className = ''; view.innerHTML = h + '</div>';
  if ($('#first')) $('#first').onclick = () => sheetInput('첫 문단', '', async v => { await ad.edit({ p: 0, op: 'add', text: v }); showParas(f, ad); }, ad.where);
  view.querySelectorAll('.para').forEach(d => d.onclick = () => {
    const p = +d.dataset.p, s = d.dataset.s;
    closeSheet();
    const sh = document.createElement('div'); sh.className = 'sheet';
    sh.innerHTML = `<div><h3>${isPpt ? '슬라이드 ' + (+s + 1) : '문단 ' + (p + 1)}</h3><textarea id="si" spellcheck="false" style="min-height:120px;white-space:pre-wrap"></textarea>
      <div class="row"><button class="btn g" id="c">취소</button><button class="btn" id="o">${sv}</button></div>
      ${isPpt ? '' : '<div class="row"><button class="btn g" id="ad">아래에 문단 추가</button><button class="btn d" id="dl">이 문단 삭제</button></div>'}</div>`;
    document.body.appendChild(sh); const ta = sh.querySelector('#si'); ta.value = d.classList.contains('blank') ? '' : d.textContent; ta.focus();
    sh.onclick = e => { if (e.target === sh) sh.remove(); }; sh.querySelector('#c').onclick = () => sh.remove();
    const run = async o => { try { await ad.edit(o); sh.remove(); window.__toast(ad.where === 'PC' ? 'PC 에 저장했어요' : '폰에 저장했어요'); showParas(f, ad); } catch (e) { window.__toast(e.message); } };
    sh.querySelector('#o').onclick = () => run(isPpt ? { s: +s, p, text: ta.value } : { p, text: ta.value });
    if (!isPpt) {
      sh.querySelector('#ad').onclick = () => run({ p, op: 'add', text: '' });
      sh.querySelector('#dl').onclick = async () => { if (await ask('이 문단을 삭제할까요?', '삭제', true)) run({ p, op: 'del' }); };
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
      s.remove(); tab = 'home'; scope = 'share'; const l = await api('/api/files'); files = JSON.parse(l.text);
      const nf = files.find(x => x.name === j.saved); window.__toast('만들었어요: ' + j.saved); if (nf) openFile(nf); else showFiles();
    } catch (e) { window.__toast(e.message); }
  });
}
$('#fab').onclick = newFileSheet;

/* ---------- 마크다운 블록 추가·옮기기 (PC 의 블록 손잡이와 같은 기준) ---------- */
const RX_LIST = /^(\s*)([-*+]|\d+[.)])\s+(\[[ xX]\]\s+)?/;
const RX_SEP = /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$/;
const SOLID = ['table', 'quote', 'columns', 'toggle'];   // 앞뒤 글과 붙으면 모양이 깨지는 덩어리
const isBlank = x => !x.trim();
const indentOf = x => { let n = 0; for (const c of x) { if (c === ' ') n++; else if (c === '\t') n += 4; else break; } return n; };

/* 문서를 블록 { a, b, kind } 로 나눈다 (a..b 줄, 양 끝 포함) */
function mdBlocks(ls) {
  const res = [];
  for (let i = 0; i < ls.length;) {
    const a = i, x = ls[i], add = (b, kind) => { res.push({ a, b, kind }); i = b + 1; };
    if (isBlank(x)) { add(i, 'blank'); continue; }
    const f = /^\s*(```|~~~)/.exec(x);
    if (f) { let j = i + 1; while (j < ls.length && !ls[j].trimStart().startsWith(f[1])) j++; add(Math.min(j, ls.length - 1), 'code'); continue; }
    if (x.startsWith(':::columns')) { let j = i + 1; while (j < ls.length && ls[j].trim() !== ':::') j++; if (j < ls.length) { add(j, 'columns'); continue; } }
    if (x.trimStart().startsWith('<details')) {
      let d = 0, j = i; for (; j < ls.length; j++) { d += ls[j].split('<details').length - ls[j].split('</details>').length; if (d <= 0) break; }
      if (j < ls.length) { add(j, 'toggle'); continue; }
    }
    const t = x.trimStart().startsWith('<!-- pad:table') ? i + 1 : i;   // 표 앞의 설정 줄은 표와 함께 움직인다
    if (t < ls.length && ls[t].trimStart().startsWith('|')) { let j = t + 1; while (j < ls.length && ls[j].trimStart().startsWith('|')) j++; add(j - 1, 'table'); continue; }
    if (t < ls.length - 1 && ls[t].includes('|') && ls[t + 1].includes('-') && RX_SEP.test(ls[t + 1])) { let j = t + 2; while (j < ls.length && ls[j].includes('|') && ls[j].trim()) j++; add(j - 1, 'table'); continue; }
    if (x.startsWith('>')) { let j = i + 1; while (j < ls.length && ls[j].startsWith('>')) j++; add(j - 1, 'quote'); continue; }
    add(i, RX_LIST.test(x) ? 'list' : 'text');
  }
  return res;
}
/* 줄 line 이 든 블록 (목록 항목은 더 깊이 들여 쓴 하위 줄까지) */
function mdBlockAt(ls, line) {
  const b = mdBlocks(ls).find(q => line >= q.a && line <= q.b); if (!b || b.kind !== 'list') return b;
  const ind = indentOf(ls[b.a]); let end = b.a;
  for (let i = b.a + 1; i < ls.length; i++) { if (isBlank(ls[i])) continue; if (indentOf(ls[i]) <= ind) break; end = i; }
  return { a: b.a, b: end, kind: b.kind };
}
/* 블록을 d 번째 줄 앞으로. 돌려주는 값: { lines, at } (제자리면 null) */
function mdMove(ls, blk, d) {
  const { a, b, kind } = blk;
  if (d < mdPropEnd(ls) || d > ls.length || (d >= a && d <= b + 1)) return null;
  let part = ls.slice(a, b + 1);
  if (kind === 'list') {   // 목록 사이에 놓으면 그 자리 들여쓰기를 따른다
    const near = d < ls.length && RX_LIST.test(ls[d]) ? d : d > 0 && RX_LIST.test(ls[d - 1]) ? d - 1 : -1;
    const diff = (near >= 0 ? indentOf(ls[near]) : 0) - indentOf(part[0]);
    if (diff > 0) part = part.map(x => isBlank(x) ? x : ' '.repeat(diff) + x);
    else if (diff < 0) part = part.map(x => x.replace(new RegExp('^ {0,' + -diff + '}'), ''));
  }
  const near = i => i >= 0 && i < ls.length && !(i >= a && i <= b) && !isBlank(ls[i]), solid = SOLID.includes(kind);
  if (solid && near(d)) part.push('');
  const lead = solid && near(d - 1) ? 1 : 0; if (lead) part.unshift('');
  return d < a ? { lines: [...ls.slice(0, d), ...part, ...ls.slice(d, a), ...ls.slice(b + 1)], at: d + lead }
    : { lines: [...ls.slice(0, a), ...ls.slice(b + 1, d), ...part, ...ls.slice(d)], at: a + (d - b - 1) + lead };
}
/* 한 블록 위/아래로 (빈 줄은 건너뛴다) */
function mdStep(ls, blk, up) {
  if (up) {
    let p = blk.a - 1; while (p >= 0 && isBlank(ls[p])) p--; if (p < mdPropEnd(ls)) return null;
    let a = mdBlockAt(ls, p).a;
    if (blk.kind === 'list') while (a > 0 && RX_LIST.test(ls[a]) && indentOf(ls[a]) > indentOf(ls[blk.a])) a--;
    return mdMove(ls, blk, a);
  }
  let n = blk.b + 1; while (n < ls.length && isBlank(ls[n])) n++;
  return n >= ls.length ? null : mdMove(ls, blk, mdBlockAt(ls, n).b + 1);
}
/* 번호 목록 묶음: 빈 줄·다른 글·글머리 목록에서 끊긴다 */
function mdNumRuns(ls) {
  const all = [], open = new Map(); let code = false;
  const close = min => { for (const k of [...open.keys()]) if (k >= min) open.delete(k); };
  ls.forEach((x, i) => {
    if (/^\s*(```|~~~)/.test(x)) { code = !code; close(0); return; }
    if (code || isBlank(x)) { close(0); return; }
    const num = /^\s*(\d+)[.)]\s/.exec(x), ind = indentOf(x);
    if (num) { close(ind + 1); let r = open.get(ind); if (!r) { open.set(ind, r = { rows: [] }); all.push(r); } r.rows.push({ i, n: +num[1] }); }
    else close(RX_LIST.test(x) || ind === 0 ? ind : ind + 1);
  });
  all.forEach(r => r.key = r.rows.map(q => ls[q.i]).join('\n'));
  return all;
}
/* 번호 다시 매기기: 이번 편집이 바꾼 묶음만, 그것도 원래 번호가 1씩 늘던 목록만 (날짜 '2026. 12. 27' 같은 줄은 건드리지 않는다) */
function mdRenumber(before, after) {
  const old = mdNumRuns(before), keys = new Set(old.map(r => r.key)), out = after.slice();
  const body = x => x.replace(/^\s*\d+[.)]\s+/, ''), seq = r => r.rows.every((q, k) => !k || q.n === r.rows[k - 1].n + 1);
  for (const r of mdNumRuns(after)) {
    if (keys.has(r.key) || r.rows.some(q => q.n >= 1000)) continue;
    const mine = new Set(r.rows.map(q => body(after[q.i])));
    const src = old.map(o => ({ o, hit: o.rows.filter(q => mine.has(body(before[q.i]))).length })).filter(q => q.hit).sort((x, y) => y.hit - x.hit);
    if (!src.length || !src.every(q => seq(q.o) && q.o.rows[0].n < 1000)) continue;
    let n = src[0].o.rows[0].n; r.rows.forEach(q => { out[q.i] = out[q.i].replace(/^(\s*)\d+/, (_, sp) => sp + n++); });
  }
  return out;
}

const BH_POS = [['left', '왼쪽'], ['right', '오른쪽'], ['end', '줄 끝']];
const bhPos = () => { const v = localStorage.getItem('bhpos'); return v === 'left' || v === 'right' ? v : 'end'; };
const BH_PLUS = '<svg width="18" height="18" viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M9 3v12M3 9h12"/></svg>';
const BH_GRIP = '<svg width="18" height="18" viewBox="0 0 18 18" fill="currentColor"><circle cx="6" cy="4" r="1.6"/><circle cx="12" cy="4" r="1.6"/><circle cx="6" cy="9" r="1.6"/><circle cx="12" cy="9" r="1.6"/><circle cx="6" cy="14" r="1.6"/><circle cx="12" cy="14" r="1.6"/></svg>';

/* 미리보기에서 줄을 누르면 [+] 와 이동 손잡이가 나온다. ta 의 원문 줄만 옮기고, 바뀌면 changed() 를 부른다. */
function mdHandles(ta, changed) {
  let box = null, sel = -1;
  const lines = () => ta.value.split('\n');
  const parts = blk => [...box.querySelectorAll('[data-a]')].filter(e => +e.dataset.a >= blk.a && +e.dataset.a <= blk.b);

  function render() {
    const top = box.scrollTop; box.className = 'mdview bh-' + bhPos(); box.innerHTML = mdHtml(ta.value, true); box.scrollTop = top;
    if (sel >= 0) select(sel);
  }
  function unselect() { sel = -1; box.querySelectorAll('.bh').forEach(e => e.remove()); box.querySelectorAll('.bsel').forEach(e => e.classList.remove('bsel')); }
  function select(line) {
    unselect();
    const ls = lines(), blk = mdBlockAt(ls, line); if (!blk) return;
    const els = parts(blk); if (!els.length) return;
    sel = blk.a; els.forEach(e => e.classList.add('bsel'));
    const pos = bhPos(), el = els[0], bar = document.createElement('span'); bar.className = 'bh ' + pos;
    bar.innerHTML = `<button class="bh-add" aria-label="아래에 줄 추가">${BH_PLUS}</button><button class="bh-grip" aria-label="옮기기·메뉴">${BH_GRIP}</button>`;
    if (pos !== 'end') { bar.style.top = Math.max(0, el.offsetTop - 2) + 'px'; box.appendChild(bar); }
    else if (el.tagName === 'PRE' || el.tagName === 'TABLE' || el.tagName === 'HR') { bar.classList.add('below'); el.after(bar); }
    else el.appendChild(bar);
    bar.querySelector('.bh-add').onclick = () => addSheet(blk);
    drag(bar.querySelector('.bh-grip'), blk);
    bar.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
  /* 편집 결과를 원문에 넣고 다시 그린다 */
  function apply(res) {
    if (!res) return window.__toast('더 옮길 곳이 없어요');
    ta.value = mdRenumber(lines(), res.lines).join('\n'); sel = res.at; changed(); render();
  }
  function textSheet(title, value, extra, done) {
    closeSheet();
    const s = document.createElement('div'); s.className = 'sheet';
    s.innerHTML = `<div><h3>${esc(title)}</h3>${extra}<textarea id="si" spellcheck="false" style="min-height:96px;white-space:pre-wrap"></textarea><div class="row"><button class="btn g" id="c">취소</button><button class="btn" id="o">확인</button></div></div>`;
    document.body.appendChild(s); const t = s.querySelector('#si'); t.value = value; t.focus();
    s.onclick = e => { if (e.target === s) s.remove(); };
    s.querySelector('#c').onclick = () => s.remove();
    s.querySelector('#o').onclick = () => { const v = t.value; s.remove(); done(v); };
    return s;
  }
  function addSheet(blk) {
    const kinds = [['', '본문'], ['- [ ] ', '할 일'], ['- ', '글머리'], ['1. ', '번호'], ['## ', '제목']];
    const cur = lines()[blk.a] || '', m = RX_LIST.exec(cur);
    let pre = !m ? '' : m[3] ? '- [ ] ' : /\d/.test(m[2]) ? '1. ' : '- ';   // 목록 아래에는 같은 종류를 먼저 고른다
    const s = textSheet('아래에 줄 추가', '', `<div class="chips2">${kinds.map(([k, l]) => `<button data-k="${k}" class="${k === pre ? 'on' : ''}">${l}</button>`).join('')}</div>`, v => {
      const ls = lines(), ind = m && /^(- |- \[ \] |1\. )$/.test(pre) ? m[1] : '';
      let num = pre === '1. ' && m && /\d/.test(m[2]) ? parseInt(m[2], 10) : 0;   // 번호 목록 아래에는 다음 번호
      const add = v.split('\n').map(x => isBlank(x) && pre ? '' : ind + (num ? ++num + '. ' : pre) + x);
      if (!pre && (blk.kind === 'list' || blk.kind === 'quote' || blk.kind === 'table')) add.unshift('');   // 목록·인용·표에 이어 붙지 않게
      const next = ls[blk.b + 1]; if (!pre && next !== undefined && !isBlank(next) && RX_LIST.test(next)) add.push('');
      const lead = add[0] === '' && add.length > 1 ? 1 : 0;
      ls.splice(blk.b + 1, 0, ...add); apply({ lines: ls, at: blk.b + 1 + lead });
    });
    s.querySelectorAll('.chips2 button').forEach(b => b.onclick = () => { pre = b.dataset.k; s.querySelectorAll('.chips2 button').forEach(q => q.classList.toggle('on', q === b)); });
  }
  function menuSheet(blk) {
    closeSheet();
    const ls = lines(), s = document.createElement('div'); s.className = 'sheet';
    const head = (ls.slice(blk.a, blk.b + 1).find(x => !isBlank(x) && !x.trimStart().startsWith('<!--')) || '').trim();
    s.innerHTML = `<div><h3>${esc(head.length > 40 ? head.slice(0, 40) + '…' : head)}</h3>
      <div class="row"><button class="btn g" data-c="up">위로 옮기기</button><button class="btn g" data-c="down">아래로 옮기기</button></div>
      <div class="row"><button class="btn g" data-c="edit">수정</button><button class="btn g" data-c="dup">복제</button></div>
      <div class="row"><button class="btn d" data-c="del">삭제</button><button class="btn g" data-c="close">닫기</button></div></div>`;
    document.body.appendChild(s); s.onclick = e => { if (e.target === s) s.remove(); };
    s.querySelectorAll('[data-c]').forEach(b => b.onclick = async () => {
      s.remove(); const c = b.dataset.c, now = lines(), part = now.slice(blk.a, blk.b + 1);
      if (c === 'up' || c === 'down') return apply(mdStep(now, blk, c === 'up'));
      if (c === 'edit') return textSheet('수정', part.join('\n'), '', v => { const l = lines(); l.splice(blk.a, part.length, ...v.split('\n')); apply({ lines: l, at: blk.a }); });
      if (c === 'dup') { const gap = SOLID.includes(blk.kind) ? [''] : []; now.splice(blk.b + 1, 0, ...gap, ...part); return apply({ lines: now, at: blk.b + 1 + gap.length }); }
      if (c === 'del') { if (!await ask('이 블록을 삭제할까요?', '삭제', true)) return; const before = now.slice(); now.splice(blk.a, part.length); sel = -1; ta.value = mdRenumber(before, now).join('\n'); changed(); render(); }
    });
  }
  /* 손잡이를 끌면 옮기고, 누르기만 하면 메뉴 */
  function drag(grip, blk) {
    let y0 = 0, moving = false, down = false, dragged = false, target = -1, bar = null;
    const end = () => { down = moving = false; if (bar) { bar.remove(); bar = null; } };
    grip.onpointerdown = e => { down = true; dragged = false; moving = false; target = -1; y0 = e.clientY; try { grip.setPointerCapture(e.pointerId); } catch (x) { } e.preventDefault(); };
    grip.onpointermove = e => {
      if (!down) return; if (!moving && Math.abs(e.clientY - y0) < 8) return; moving = true;
      const r = box.getBoundingClientRect(); if (e.clientY < r.top + 36) box.scrollTop -= 14; else if (e.clientY > r.bottom - 36) box.scrollTop += 14;
      const over = document.elementFromPoint(r.left + r.width / 2, e.clientY), el = over && over.closest('[data-a]'); if (!el || !box.contains(el)) return;
      const t = mdBlockAt(lines(), +el.dataset.a), els = t && parts(t); if (!els || !els.length) return;
      const top = els[0].getBoundingClientRect().top, bottom = els[els.length - 1].getBoundingClientRect().bottom, after = e.clientY > (top + bottom) / 2;
      target = after ? t.b + 1 : t.a;
      if (!bar) { bar = document.createElement('div'); bar.className = 'bh-drop'; box.appendChild(bar); }
      const z = box.offsetHeight ? r.height / box.offsetHeight : 1;   // 글자 크기 설정(화면 확대)만큼 나눈다
      bar.style.top = ((after ? bottom : top) - r.top) / z + box.scrollTop - 1 + 'px';
    };
    grip.onpointerup = () => { if (!down) return; dragged = moving; const to = target; end(); if (dragged && to >= 0) { const res = mdMove(lines(), blk, to); if (res) apply(res); } };
    grip.onclick = () => { if (!dragged) menuSheet(blk); };   // 누르기만 하면 메뉴 (pointerup 에서 열면 뒤따르는 click 이 창을 바로 닫는다)
    grip.onpointercancel = end;
  }

  function attach(d) {
    box = d; sel = -1; render();
    box.onclick = e => {
      if (e.target.closest('.bh')) return;
      const el = e.target.closest('[data-a]'); if (!el) return unselect();
      const blk = mdBlockAt(lines(), +el.dataset.a); if (!blk) return;
      if (blk.a === sel) unselect(); else select(blk.a);
    };
    if (!localStorage.getItem('bhtip') && box.querySelector('[data-a]')) { localStorage.setItem('bhtip', '1'); window.__toast('줄을 누르면 + 와 이동 손잡이가 나와요'); }
  }
  return { attach, render: () => { sel = -1; render(); } };
}

/* ---------- 간단한 수정 (글 파일) ---------- */
function editText(f, text, local) {
  view.className = 'flush';
  view.innerHTML = `<div style="flex:1;padding:10px;display:flex"><textarea id="ta" spellcheck="false" style="flex:1;min-height:0"></textarea></div>
    <div class="bar">${ext(f.name) === 'md' ? '<button class="btn g" id="pv">미리보기</button>' : ''}<button class="btn g" id="cp">복사</button><button class="btn g" id="rv">되돌리기</button>${local && linkOn() && st.session ? '<button class="btn g" id="tp">PC로</button>' : ''}<button class="btn g" id="shr">공유</button><button class="btn" id="sv" disabled>${local ? '저장' : 'PC에 저장'}</button></div>`;
  if ($('#tp')) $('#tp').onclick = async () => {
    try { const r = await api('/api/upload?name=' + encodeURIComponent(f.name), 'PUT', $('#ta').value, { 'Content-Type': 'text/plain; charset=utf-8' }); if (r.status !== 200) throw new Error((JSON.parse(r.text || '{}').error) || '보내지 못했어요'); window.__toast('PC 의 받은 파일로 보냈어요'); } catch (e) { window.__toast(e.message); }
  };
  $('#shr').onclick = async () => { if (local) { if (!$('#sv').disabled) await local.save($('#ta').value); localShare(f.name); } else shareFile(f); };
  const ta = $('#ta'); ta.value = text; let orig = text, dirty = false;
  const upd = () => { dirty = ta.value !== orig; $('#sv').disabled = !dirty; };
  ta.oninput = upd;
  $('#rv').onclick = () => { ta.value = orig; upd(); if ($('#mdv')) bh.render(); };
  const bh = mdHandles(ta, () => upd());
  if ($('#pv')) $('#pv').onclick = () => {
    const box = $('#mdv'); if (box) { box.remove(); ta.parentElement.style.display = 'flex'; $('#pv').textContent = '미리보기'; return; }
    const d = document.createElement('div'); d.id = 'mdv'; d.className = 'mdview'; ta.parentElement.style.display = 'none'; ta.parentElement.after(d); bh.attach(d); $('#pv').textContent = '편집';
  };
  if ($('#pv') && ta.value.trim()) $('#pv').click();   // 마크다운은 열면 바로 보기 모양(렌더링)으로
  $('#cp').onclick = () => { ta.select(); let ok = false; try { ok = document.execCommand('copy'); } catch (e) { } ta.setSelectionRange(0, 0); window.__toast(ok ? '복사했어요' : '복사하지 못했어요'); };
  $('#sv').onclick = async () => {
    if (local) { try { await local.save(ta.value); orig = ta.value; upd(); window.__toast('저장했어요'); } catch (e) { window.__toast(e.message); } return; }
    $('#sv').disabled = true;
    try {
      const r = await api('/api/upload?name=' + encodeURIComponent(f.name) + '&overwrite=1', 'PUT', ta.value, { 'Content-Type': 'text/plain; charset=utf-8' });
      if (r.status !== 200) throw new Error((JSON.parse(r.text || '{}').error) || '저장하지 못했어요');
      orig = ta.value; upd(); window.__toast('PC 에 저장했어요 (이전 파일은 PC 의 .백업 폴더에 보관)');
    } catch (e) { window.__toast(e.message); upd(); }
  };
  const out = () => { activeDoc = ''; renderDocTabs(); local ? leaveLocal() : showFiles(); };
  const leave = () => { if (!dirty) return out(); backFn = leave; ask('저장하지 않은 수정이 있어요. 나갈까요?', '나가기').then(ok => { if (ok) { backFn = null; out(); } }); };
  backFn = leave;
}

/* ---------- 폰 → PC ---------- */
function showSend() {
  tabs.hidden = true; backFn = () => { tab = 'home'; showFiles(); }; setHeader('PC로 보내기', true); view.className = '';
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
const TABS = ['home', 'link', 'settings'];
const tabList = () => TABS.filter(x => x !== 'link' || linkOn());
function renderTabs() { const b = tabs.querySelector('[data-tab="link"]'); if (b) b.hidden = !linkOn(); }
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
    const L = tabList(), i = L.indexOf(tab) + (dx < 0 ? 1 : -1);
    if (i < 0 || i >= L.length) return;
    tab = L[i];
    view.style.transition = 'none'; view.style.transform = `translateX(${dx < 0 ? 40 : -40}px)`; view.style.opacity = '.3';
    showFiles();
    requestAnimationFrame(() => requestAnimationFrame(() => { view.style.transition = 'transform .18s,opacity .18s'; view.style.transform = ''; view.style.opacity = ''; }));
  }, { passive: true });
})();

const FS = { s: 0.92, m: 1, l: 1.12 };
const applyFs = () => { document.body.style.zoom = FS[localStorage.getItem('fs') || 'm'] || 1; };
applyFs();

async function showSettings() {
  const u = await localUsage().catch(() => ({ n: 0, size: 0 })), fs = localStorage.getItem('fs') || 'm', on = linkOn(), dur = +localStorage.getItem('pcdur') || (localStorage.getItem('pcdur') === '0' ? 0 : 10);
  const tg = (id, c) => `<label class="tg"><input type="checkbox" id="${id}" ${c ? 'checked' : ''}><i></i></label>`;
  view.innerHTML = `
    <div class="sg"><h4>PC 연결 (테더링)</h4>
      <div class="srow"><span>PC 연결 사용<small>꺼 두면 앱은 폰 안에서만 동작하고 통신하지 않아요</small></span>${tg('slink', on)}</div>
      ${on ? `<div class="srow"><span>허용 시간<small>${linkUntil() ? ticksLeft() + ' 뒤 자동으로 꺼져요 (전송 중엔 유지)' : '끄기 전까지 켜져 있어요'}</small></span><select id="sdur">${LINK_OPTS.map(([l, m]) => `<option value="${m}" ${dur === m ? 'selected' : ''}>${l}</option>`).join('')}</select></div>
      <div class="srow"><span>PC 파일 탐색기<small>PC 에서도 허용 필요</small></span>${tg('sbr', browseOn())}</div>
      <div class="srow"><span>클립보드 공유<small>누를 때만 · PC 에서도 허용 필요</small></span>${tg('sclip', clipOn())}</div>
      <div class="srow"><span>연결된 PC<small>${esc(st.session ? st.pc + ' (' + st.host + ')' : '연결 안 됨')}</small></span>${st.session ? '<button class="btn g" id="sdc">해제</button>' : '<button class="btn" id="sgo">연결</button>'}</div>
      ${st.session ? '<div class="srow"><span>일정 동기화<small>PC 캘린더와 지금 맞추기</small></span><button class="btn g" id="scal">동기화</button></div>' : ''}` : ''}</div>
    <div class="sg"><h4>내 문서</h4>
      <div class="srow"><span>저장된 문서<small>이 폰의 앱 안에만 저장돼요</small></span><b>${u.n}개 · ${kb(u.size)}</b></div>
      <div class="srow"><span>받을 수 있는 최대 크기<small>PC 파일을 내 문서로 받을 때 · 크면 폰이 느려질 수 있어요</small></span><select id="smax">${[40, 100, 200].map(m => `<option value="${m}" ${maxMb() === m ? 'selected' : ''}>${m}MB</option>`).join('')}</select></div>
      <div class="srow"><span>모두 삭제<small>되돌릴 수 없어요</small></span><button class="btn d" id="swipe">삭제</button></div></div>
    <div class="sg"><h4>화면</h4>
      <div class="srow"><span>글자 크기</span><div class="seg inl" id="sfs"><button data-v="s" class="${fs === 's' ? 'on' : ''}">작게</button><button data-v="m" class="${fs === 'm' ? 'on' : ''}">보통</button><button data-v="l" class="${fs === 'l' ? 'on' : ''}">크게</button></div></div>
      <div class="srow"><span>블록 손잡이 위치<small>마크다운 미리보기에서 줄을 누르면 + 와 이동 손잡이가 나와요</small></span><div class="seg inl" id="sbh">${BH_POS.map(([v, l]) => `<button data-v="${v}" class="${bhPos() === v ? 'on' : ''}">${l}</button>`).join('')}</div></div></div>
    <div class="sg"><h4>보안 · 개인정보</h4>
      <div class="srow"><span>문서·일정은 폰 안에만 있고 서버로 올리지 않아요<small>PC 연결은 암호화(TLS)+PC 인증서 확인 · 화면 나간 지 2분 지나면 연결을 끊고 앱을 꺼요 · 업데이트는 서명 확인 후 적용 · 앱 데이터는 백업 안 됨</small></span></div></div>
    <div class="sg"><h4>앱 정보</h4>
      <div class="srow"><span>버전</span><b>${esc(info.apk)}.${info.ui}</b></div>
      <div class="srow"><span>업데이트</span><button class="btn g" id="supd">${updState === 'available' ? '새로운 버전 받기' : '확인'}</button></div></div>`;
  $('#slink').onchange = async e => {
    if (e.target.checked) { localStorage.setItem('pclink', '1'); if (!localStorage.getItem('pcdur')) localStorage.setItem('pcdur', '10'); const m = +localStorage.getItem('pcdur'); if (m) localStorage.setItem('pcuntil', String(Date.now() + m * 60000)); else localStorage.removeItem('pcuntil'); syncAsked = false; window.__toast('PC 연결을 켰어요 (테더링 탭)'); }
    else { if (!await ask('PC 연결을 끌까요? 앱은 폰 안에서만 동작하고 PC 와 통신하지 않아요.', '끄기', true)) { e.target.checked = true; return; } localStorage.setItem('pclink', '0'); localStorage.removeItem('pcuntil'); }
    applyConn(); renderTabs(); showFiles();
  };
  if ($('#sdur')) $('#sdur').onchange = e => { const m = +e.target.value; localStorage.setItem('pcdur', String(m)); if (m) localStorage.setItem('pcuntil', String(Date.now() + m * 60000)); else localStorage.removeItem('pcuntil'); showSettings(); };
  if ($('#sbr')) $('#sbr').onchange = e => { localStorage.setItem('pcbrowse', e.target.checked ? '1' : '0'); window.__toast(e.target.checked ? '켰어요 (PC 설정 > 테더링 에서도 허용해야 해요)' : '껐어요'); };
  if ($('#sclip')) $('#sclip').onchange = e => { localStorage.setItem('pcclip', e.target.checked ? '1' : '0'); window.__toast(e.target.checked ? '켰어요 (PC 설정 > 테더링 에서도 허용해야 해요)' : '껐어요'); };
  if ($('#sdc')) $('#sdc').onclick = async () => { if (await ask('PC 와의 연결을 해제할까요?', '해제', true)) { st.session = ''; save(); showSettings(); } };
  if ($('#sgo')) $('#sgo').onclick = goConnect;
  if ($('#scal')) $('#scal').onclick = () => calSync(false);
  $('#smax').onchange = e => { localStorage.setItem('maxmb', e.target.value); window.__toast('최대 ' + e.target.value + 'MB 로 바꿨어요'); };
  $('#swipe').onclick = async () => { if (!u.n) return window.__toast('삭제할 문서가 없어요'); if (await ask('내 문서 ' + u.n + '개를 모두 삭제할까요? 되돌릴 수 없어요.', '모두 삭제', true)) { await LDB.clear(); window.__toast('삭제했어요'); showSettings(); } };
  $('#sfs').querySelectorAll('button').forEach(b => b.onclick = () => { localStorage.setItem('fs', b.dataset.v); applyFs(); showSettings(); });
  $('#sbh').querySelectorAll('button').forEach(b => b.onclick = () => { localStorage.setItem('bhpos', b.dataset.v); showSettings(); });
  $('#supd').onclick = async () => {
    const b = $('#supd'); b.disabled = true;
    if (updState !== 'available') { b.textContent = '확인 중…'; const r = await nat('updateCheck'); updState = r.state;
      if (r.state === 'available') { b.textContent = '새로운 버전 받기'; b.disabled = false; return window.__toast('새로운 버전 ' + r.version + ' 이(가) 있어요'); }
      b.textContent = '확인'; b.disabled = false;
      return window.__toast(r.state === 'latest' ? '최신 화면이에요' : r.state === 'needApk' ? '앱을 새로 설치해야 해요' : (r.error || '확인하지 못했어요')); }
    b.textContent = '받는 중…'; const r = await applyUpdate();
    if (r.state === 'applied') b.textContent = '받았어요';
    else { b.disabled = false; b.textContent = '새로운 버전 받기'; window.__toast(r.error || '받지 못했어요'); }
  };
}
/* ---------- 설정 메뉴 / 업데이트 ---------- */
let updState = null, keepLogo = null;
/* 새 화면 받기. 예전 앱 본체(restartUi 없음)는 화면을 다시 띄우면 이전 화면의 2분 자동 종료가 남아 앱이 꺼지므로
   다시 띄우지 않고 다음에 켤 때 적용한다. 받으면 지금 화면의 파일이 지워지므로 나중에 쓰는 도구는 미리 읽어 둔다. */
async function applyUpdate() {
  const restart = typeof Native.restartUi === 'function';
  if (!restart) {
    try { await needZip(); await Promise.all([needXlsx(), needMammoth(), needPptx()]); } catch (e) { console.warn('preload', e); }
    keepLogo = new Image(); keepLogo.src = 'logo.png';
  }
  const r = await nat('updateApply');
  if (r.state === 'applied') {
    updState = 'latest';
    window.__toast(restart ? '업데이트했어요. 다시 시작합니다' : '업데이트를 받았어요. 앱을 껐다 켜면 적용돼요');
    if (restart) setTimeout(() => Native.restartUi(), 700);
  }
  return r;
}
function closeSheet() { const s = document.querySelector('.sheet'); if (s) s.remove(); }
function openMenu() {
  closeSheet();
  const s = document.createElement('div'); s.className = 'sheet';
  s.innerHTML = `<div><h3>설정</h3>
    <div class="kv"><span>연결된 PC</span><b>${esc(st.session ? st.pc + ' (' + st.host + ')' : '없음')}</b></div>
    <div class="kv"><span>버전</span><b>${esc(info.apk)}.${info.ui}</b></div>
    <button class="btn g" id="upd">${updState === 'available' ? '새로운 버전 받기' : '업데이트 확인'}</button>
    ${st.session ? '<button class="btn g" id="dc">연결 해제</button>' : ''}
    <button class="btn g" id="cl">닫기</button></div>`;
  s.onclick = e => { if (e.target === s) closeSheet(); };
  document.body.appendChild(s);
  $('#cl').onclick = closeSheet;
  if ($('#dc')) $('#dc').onclick = () => { closeSheet(); disconnect(); };
  $('#upd').onclick = async () => {
    const b = $('#upd'); b.disabled = true;
    if (updState !== 'available') { b.textContent = '확인 중…'; const r = await nat('updateCheck'); updState = r.state;
      if (r.state === 'available') { b.textContent = '새로운 버전 받기'; b.disabled = false; return window.__toast('새로운 버전 ' + r.version + ' 이(가) 있어요'); }
      b.textContent = '업데이트 확인'; b.disabled = false;
      return window.__toast(r.state === 'latest' ? '최신 화면이에요' : r.state === 'needApk' ? '앱을 새로 설치해야 해요' : (r.error || '확인하지 못했어요')); }
    b.textContent = '받는 중…'; const r = await applyUpdate();
    if (r.state === 'applied') b.textContent = '받았어요';
    else { b.disabled = false; b.textContent = '새로운 버전 받기'; window.__toast(r.error || '받지 못했어요'); }
  };
}

/* ---------- 시작 ---------- */
/* 처리하지 못한 오류로 버튼이 조용히 반응하지 않는 일이 없게 이유를 알려 준다 */
window.addEventListener('unhandledrejection', e => { const m = e.reason && e.reason.message; console.warn('app', e.reason); if (m && m.length < 120) window.__toast(m); });
try { if (window.Native && Native.takeLocked()) lockNow(); } catch (e) { }
applyConn(); renderTabs();
(async function start() {
  showFiles();   // PC 연결이 없어도 홈(내 문서·일정)은 쓸 수 있다
  if (window.Native) setTimeout(() => window.__incoming(), 300);
  if (window.Native && typeof Native.lastCrash === 'function') { const cr = Native.lastCrash(); if (cr) { const s = document.createElement('div'); s.className = 'sheet'; s.innerHTML = `<div><h3>지난번에 앱이 멈췄어요</h3><pre style="white-space:pre-wrap;font-size:11px;max-height:45vh;overflow:auto;color:var(--mu)">${esc(cr.split('\n').slice(0, 14).join('\n'))}</pre><button class="btn g" id="cr-x">닫기</button></div>`; document.body.appendChild(s); s.querySelector('#cr-x').onclick = () => s.remove(); } }
  if (window.Native && typeof Native.downloadToDownloads !== 'function' && localStorage.getItem('oldApk') !== '1') {
  // 화면(웹)은 자동으로 새로워지지만 앱 본체는 직접 설치해야 한다: 본체가 오래되면 '다운로드 폴더에 저장' 같은 기능이 빠져 공유 창이 뜨거나 앱이 꺼질 수 있다
  setTimeout(async () => { await ask('이 폰의 앱 본체가 오래된 버전이에요.\n파일을 폰의 다운로드 폴더(Download/MultiPad)에 바로 저장하는 기능이 없어서 공유 창이 뜨고 앱이 꺼질 수 있어요.\n\nPC 의 새 앱 설치 파일(MultiPad모바일.apk)로 다시 설치해 주세요. 폴더는 새 앱이 저장할 때 자동으로 만들어요.', '확인'); localStorage.setItem('oldApk', '1'); }, 2500);
}
if (window.Native) { Native.bootOk(); nat('updateCheck').then(async r => { updState = r.state; if (r.state !== 'available') return; window.__toast('새로운 버전을 받는 중…'); const a = await applyUpdate(); if (a.state !== 'applied') window.__toast(a.error || '업데이트하지 못했어요 (설정에서 다시 시도)'); }); }
})();
