import { FIREBASE_CONFIG } from './firebase-config.js';
import { parseBody, buildDocx } from './docx.js';

const APP_VERSION = 16;
const FB = 'https://www.gstatic.com/firebasejs/10.14.1/';
const G = 'https://generativelanguage.googleapis.com';
const DEFAULT_MODEL = 'gemini-flash-latest';

// 아이폰은 accept를 걸면 음성 메모 파일이 흐리게 나와 못 고르는 일이 있어, 안드로이드에서만 건다.
// 아이폰·아이패드는 작은 글자 칸을 누르면 화면을 확대한다. 이 설정이 있으면 확대하지 않는다(두 손가락 확대와는 별개).
if (/iPhone|iPad|iPod/.test(navigator.userAgent) || (/Mac/.test(navigator.userAgent) && navigator.maxTouchPoints > 1)) {
  document.querySelector('meta[name="viewport"]').content += ', maximum-scale=1';
}
const IS_ANDROID = /Android/i.test(navigator.userAgent);

const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
// 선 아이콘(24×24)
const ICONS = {
  back: '<path d="M15 5l-7 7 7 7"/>',
  undo: '<path d="M8 4.5L3.5 9 8 13.5"/><path d="M4 9h10a5.5 5.5 0 0 1 0 11H9"/>',
  paste: '<rect x="5" y="5" width="14" height="16" rx="2.5"/><path d="M9 5V3.5h6V5M9 11h6M9 15h4"/>',
  mic: '<rect x="9" y="3" width="6" height="11" rx="3"/><path d="M5.5 11.5a6.5 6.5 0 0 0 13 0M12 18v3"/>',
  pen: '<path d="M4 20l1-4.5L16 4.5l3.5 3.5L8.5 19z"/><path d="M13.5 7l3.5 3.5"/>',
  copy: '<rect x="8.5" y="8.5" width="12" height="12" rx="2.5"/><path d="M15.5 8.5v-3a2 2 0 0 0-2-2h-8a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h3"/>',
  print: '<path d="M7 8V3.5h10V8M7 17H5a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="7" y="14" width="10" height="6.5" rx="1"/>',
  trash: '<path d="M4 6.5h16M9.5 6.5V4h5v2.5M6.5 6.5l1 14h9l1-14M10.5 10.5v6M13.5 10.5v6"/>',
  save: '<path d="M12 3.5v11M7.5 10.5L12 15l4.5-4.5M4 18v2.5h16V18"/>',
  image: '<rect x="3.5" y="4.5" width="17" height="15" rx="2.5"/><circle cx="9" cy="10" r="1.6"/><path d="M4 17.5l5-4 3.5 2.5 3.5-3.5 4 3.5"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  search: '<circle cx="11" cy="11" r="6.5"/><path d="M16 16l4.5 4.5"/>',
};
const ic = (n) => `<svg class="ic" viewBox="0 0 24 24" aria-hidden="true">${ICONS[n]}</svg>`;
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const ymd = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const today = () => ymd(new Date());
const newId = (date) => `${date}-${Math.random().toString(36).slice(2, 8)}`;
const parseDate = (s) => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const fmtDate = (s) => {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s || '')) return s || '';
  const d = parseDate(s);
  return `${d.getFullYear()}년 ${d.getMonth() + 1}월 ${d.getDate()}일 (${'일월화수목금토'[d.getDay()]})`;
};
const byDateDesc = (a, b) => (b.date || '').localeCompare(a.date || '') || (b.updatedAt || 0) - (a.updatedAt || 0);

const S = {
  tab: 'minutes',
  view: { name: 'list' },
  minutes: [],
  bulletins: [],
  q: '',
  cloud: !!FIREBASE_CONFIG,
  user: null,
  space: localStorage.getItem('seogi.space') || '',
};
const canEdit = () => !S.cloud || !!S.user;
const isEditing = () => ['edit', 'rec'].includes(S.view.name) || (S.view.name === 'bedit' && canEdit());

function toast(msg, ms = 2600) {
  const t = $('#toast');
  t.textContent = msg;
  t.classList.add('on');
  clearTimeout(toast.t);
  toast.t = setTimeout(() => t.classList.remove('on'), ms);
}

/* ───────── 저장소: 이 기기(IndexedDB) 또는 클라우드(Firestore) ───────── */

function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open('seogi', 2);
    r.onupgradeneeded = () => {
      const names = r.result.objectStoreNames;
      if (!names.contains('docs')) r.result.createObjectStore('docs', { keyPath: 'key' });
      if (!names.contains('rec')) r.result.createObjectStore('rec', { autoIncrement: true }); // 녹음 중 조각(끊겨도 되살리기 위함)
    };
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
}
async function idbRun(mode, fn, store = 'docs') {
  const db = await idb();
  return new Promise((res, rej) => {
    const q = fn(db.transaction(store, mode).objectStore(store));
    q.onsuccess = () => res(q.result);
    q.onerror = () => rej(q.error);
  });
}
const idbAll = () => idbRun('readonly', (s) => s.getAll());

async function loadLocal() {
  const rows = window.__seogiTestRows || await idbAll(); // 화면 확인용 자료가 있으면 그것을 쓴다
  S.minutes = rows.filter((r) => r.kind === 'minutes');
  S.bulletins = rows.filter((r) => r.kind === 'bulletins');
}

let fb = null;
let unsub = [];

async function initCloud() {
  const [a, f, u] = await Promise.all([import(FB + 'firebase-app.js'), import(FB + 'firebase-firestore.js'), import(FB + 'firebase-auth.js')]);
  const app = a.initializeApp(FIREBASE_CONFIG);
  let db;
  try {
    db = f.initializeFirestore(app, { localCache: f.persistentLocalCache({ tabManager: f.persistentMultipleTabManager() }) });
  } catch {
    db = f.getFirestore(app);
  }
  fb = { f, u, db, auth: u.getAuth(app) };
  u.onAuthStateChanged(fb.auth, (user) => { S.user = user; refresh(); });
  subscribe();
}

function subscribe() {
  unsub.forEach((x) => x());
  unsub = [];
  S.minutes = [];
  S.bulletins = [];
  if (!fb || !S.space) return refresh();
  for (const kind of ['minutes', 'bulletins']) {
    unsub.push(fb.f.onSnapshot(
      fb.f.collection(fb.db, 'spaces', S.space, kind),
      (snap) => { S[kind] = snap.docs.map((d) => ({ ...d.data(), id: d.id })); refresh(); },
      (err) => toast('불러오지 못했습니다: ' + err.message, 5000),
    ));
  }
}

async function saveDoc(kind, doc) {
  doc.updatedAt = Date.now();
  if (S.cloud) {
    if (!S.space) throw new Error('설정에서 열람 코드를 먼저 만들어 주세요');
    const { id, key, kind: _k, ...data } = doc;
    await fb.f.setDoc(fb.f.doc(fb.db, 'spaces', S.space, kind, id), data);
  } else {
    await idbRun('readwrite', (s) => s.put({ ...doc, kind, key: `${kind}:${doc.id}` }));
    await loadLocal();
  }
}

async function removeDoc(kind, id) {
  if (S.cloud) await fb.f.deleteDoc(fb.f.doc(fb.db, 'spaces', S.space, kind, id));
  else { await idbRun('readwrite', (s) => s.delete(`${kind}:${id}`)); await loadLocal(); }
}

/* ───────── 검색 ───────── */

const terms = () => S.q.toLowerCase().split(/\s+/).filter(Boolean);

function hl(text, ts = terms()) {
  if (!ts.length) return esc(text);
  const re = new RegExp('(' + ts.map((t) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|') + ')', 'gi');
  return String(text ?? '').split(re).map((p, i) => (i % 2 ? `<mark>${esc(p)}</mark>` : esc(p))).join('');
}

function snippet(text, i) {
  const from = Math.max(0, i - 30);
  const to = Math.min(text.length, i + 70);
  return (from > 0 ? '…' : '') + text.slice(from, to).replace(/#+ /g, '').replace(/\s+/g, ' ') + (to < text.length ? '…' : '');
}

const plain = (t) => String(t || '').replace(/\*\*/g, '');
const mFields = (m) => [['제목', m.title], ['키워드', (m.keywords || []).join(', ')], ['참석', plain(m.attendees)], ['장소', m.place], ['안건', plain(m.agenda)], ['요약', m.summary], ['회의록', plain(m.body)], ['녹취', m.transcript]];

function searchMinutes() {
  const ts = terms();
  const list = [...S.minutes].sort(byDateDesc);
  if (!ts.length) return list.map((m) => ({ m, hits: [] }));
  const out = [];
  for (const m of list) {
    const fields = mFields(m).filter((f) => f[1]);
    const all = fields.map((f) => f[1]).join('\n').toLowerCase();
    if (!ts.every((t) => all.includes(t))) continue;
    const hits = [];
    for (const [label, text] of fields) {
      if (label === '제목' || label === '키워드') continue;
      const low = text.toLowerCase();
      const i = Math.min(...ts.map((t) => low.indexOf(t)).filter((x) => x >= 0));
      if (Number.isFinite(i)) hits.push({ label, snip: snippet(text, i) });
    }
    out.push({ m, hits: hits.slice(0, 3) });
  }
  return out;
}

function topKeywords() {
  const n = new Map();
  for (const m of S.minutes) for (const k of m.keywords || []) n.set(k, (n.get(k) || 0) + 1);
  return [...n.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'ko')).slice(0, 16).map((e) => e[0]);
}

/* ───────── 회의록 화면 ───────── */

function needSpaceHtml() {
  return `<div class="empty">열람 코드가 필요합니다.<br>서기에게 받은 링크로 접속하거나, <b>설정</b>에서 코드를 입력해 주세요.</div>`;
}

function minutesListHtml() {
  if (S.cloud && !S.space) return needSpaceHtml();
  return `
    <div class="searchbar">${ic('search')}<input id="q" type="search" aria-label="회의록 검색" value="${esc(S.q)}" autocomplete="off"></div>
    <div id="chips" class="chips">${chipsHtml()}</div>
    ${canEdit() ? `<h2 class="sech">새 회의록</h2>
    <div class="start">
      <button class="tile main" data-act="m-text">${ic('paste')}<b>클로바노트</b></button>
      <button class="tile" data-act="m-rec">${ic('mic')}<b>녹음</b></button>
      <button class="tile" data-act="m-new">${ic('pen')}<b>직접 쓰기</b></button>
    </div>` : ''}
    <div id="mlist">${resultsHtml()}</div>`;
}

function chipsHtml() {
  return topKeywords().map((k) => `<button class="chip${S.q === k ? ' on' : ''}" data-act="chip" data-arg="${esc(k)}">${esc(k)}</button>`).join('');
}

function resultsHtml() {
  const res = searchMinutes();
  if (!S.minutes.length) return `<div class="empty">회의록이 없습니다</div>`;
  if (!res.length) return `<div class="empty">‘${esc(S.q)}’ 검색 결과가 없습니다</div>`;
  let html = S.q.trim() ? `<div class="count">검색 결과 ${res.length}건</div>` : '';
  let month = '';
  for (const { m, hits } of res) {
    const mo = (m.date || '').slice(0, 7);
    if (mo !== month) {
      month = mo;
      const [y, mm] = mo.split('-');
      html += `<h2 class="month">${y}년 ${Number(mm)}월</h2>`;
    }
    const d = /^\d{4}-\d{2}-\d{2}$/.test(m.date || '') ? parseDate(m.date) : null;
    html += `<button class="card mcard" data-act="m-open" data-arg="${esc(m.id)}">
      <div class="day">${d ? `<b>${d.getDate()}</b><span>${'일월화수목금토'[d.getDay()]}요일</span>` : ''}</div>
      <div class="mbody">
        <div class="card-title">${hl(m.title || '제목 없음')}</div>
        ${hits.length
          ? hits.map((h) => `<div class="snip"><span class="tag">${h.label}</span>${hl(h.snip)}</div>`).join('')
          : m.summary ? `<div class="snip two-line">${esc(m.summary.slice(0, 120))}</div>` : ''}
        ${(m.keywords || []).length ? `<div class="kw${hits.length ? '' : ' one-line'}">${m.keywords.slice(0, 6).map((k) => `<span>${hl(k)}</span>`).join('')}</div>` : ''}
      </div>
    </button>`;
  }
  return html;
}

// 회의록 한 건을 양식 순서대로 늘어놓는다. 앱 화면·출력·Word가 모두 이것을 쓴다.
function minutesBlocks(m) {
  const li = (label, text, level = 0) => ({ type: 'li', level, runs: [{ t: label, b: true }, ...(text ? [{ t: ' ' + text, b: false }] : [])] });
  const people = plain(m.attendees).split('\n').map((l) => l.replace(/^[\s\-•]+/, '').trim()).filter(Boolean);
  const out = [{ type: 'h', runs: [{ t: '1) 회의 개요', b: true }] }];
  out.push(li('일시:', [fmtDate(m.date).replace(' (', '('), m.time].filter(Boolean).join(' ')));
  out.push(li('장소:', m.place || '미기재'));
  if (people.length > 1) {
    out.push(li('참석자:'));
    for (const p of people) {
      const g = p.match(/^([^:：]{1,30})[:：]\s*(.+)$/);
      out.push(g ? li(g[1] + ':', g[2], 1) : { type: 'li', level: 1, runs: [{ t: p, b: false }] });
    }
  } else out.push(li('참석자:', people[0] || '미기재'));
  if (m.agenda) out.push(li('안건:', plain(m.agenda).replace(/\s*\n\s*/g, ' / ')));
  return [...out, ...parseBody(m.body)];
}

function blocksHtml(blocks) {
  const n = [0, 0, 0];
  return blocks.map((b, i) => {
    const html = b.runs.map((r) => (r.b ? `<b>${hl(r.t)}</b>` : hl(r.t))).join('');
    if (b.type === 'h') return `<h3>${html}</h3>`;
    if (b.type === 'p') return `<p>${html}</p>`;
    let mark = ['●', '○', '■'][b.level];
    if (b.type === 'num') {
      if (blocks[i - 1]?.group !== b.group) n.fill(0);
      n[b.level]++;
      n.fill(0, b.level + 1);
      mark = n[b.level] + '.';
    }
    return `<div class="li l${b.level}${b.type === 'num' ? ' num' : ''}"><span class="mk">${mark}</span><span>${html}</span></div>`;
  }).join('');
}

function minutesDocx(m) {
  const name = `${m.date}_${(m.title || '회의록').replace(/[\\/:*?"<>|\n]/g, ' ').trim()}.docx`;
  return buildDocx(minutesBlocks(m), m.title || '회의록', name);
}

function minutesDetailHtml(m) {
  if (!m) return `<div class="empty">회의록을 찾을 수 없습니다.</div><button class="btn" data-act="back">목록</button>`;
  const ts = terms();
  const inTranscript = ts.length && ts.some((t) => (m.transcript || '').toLowerCase().includes(t));
  return `
    <div class="bar no-print">
      <button class="btn ghost" data-act="back">${ic('back')}목록</button>
      <span class="grow"></span>
      ${canEdit() ? `<button class="btn ghost" data-act="m-edit" data-arg="${esc(m.id)}">${ic('pen')}수정</button>` : ''}
    </div>
    <div class="dochead no-print">
      <div class="card-date">${esc(fmtDate(m.date))}</div>
      <h2>${hl(m.title || '제목 없음')}</h2>
      ${(m.keywords || []).length ? `<div class="kw">${m.keywords.map((k) => `<span>${hl(k)}</span>`).join('')}</div>` : ''}
      ${m.summary ? `<div class="summary">${hl(m.summary)}</div>` : ''}
    </div>
    <div class="acts no-print">
      <button class="btn primary" data-act="m-word" data-arg="${esc(m.id)}">${ic('save')}Word 저장</button>
      <button class="btn" data-act="m-copy" data-arg="${esc(m.id)}">${ic('copy')}복사</button>
      <button class="btn" data-act="print">${ic('print')}출력</button>
    </div>
    <article class="doc">
      <div class="body">${blocksHtml(minutesBlocks(m))}</div>
      ${m.transcript ? `<details class="transcript no-print"${inTranscript ? ' open' : ''}><summary>녹취 전문</summary><div class="pre">${hl(m.transcript)}</div></details>` : ''}
    </article>
    ${canEdit() ? `<div class="foot no-print"><button class="btn ghost danger" data-act="m-del" data-arg="${esc(m.id)}">${ic('trash')}삭제</button></div>` : ''}`;
}

function minutesEditHtml(d) {
  return `
    <h2 class="vt">${d.id ? '회의록 수정' : '회의록 작성'}</h2>
    ${d.note ? `<div class="notice">${esc(d.note)}</div>` : ''}
    <section class="sec">
      <label>제목<input id="f-title" type="text" value="${esc(d.title || '')}"></label>
      <div class="duo"><label>날짜<input id="f-date" type="date" value="${esc(d.date || today())}"></label>
      <label>장소<input id="f-place" type="text" value="${esc(d.place || '')}"></label></div>
      <label>시간<input id="f-time" type="text" value="${esc(d.time || '')}"></label>
    </section>
    <section class="sec">
      <label>참석자<textarea id="f-att" rows="3">${esc(d.attendees || '')}</textarea></label>
      <label>안건<textarea id="f-agenda" rows="2">${esc(d.agenda || '')}</textarea></label>
    </section>
    <section class="sec">
      <label>본문<textarea id="f-body" rows="16">${esc(d.body || '')}</textarea></label>
    </section>
    <section class="sec">
      <label>요약<textarea id="f-sum" rows="3">${esc(d.summary || '')}</textarea></label>
      <label>키워드<input id="f-kw" type="text" value="${esc((d.keywords || []).join(', '))}"></label>
    </section>
    <section class="sec">
      <label>녹취 전문<textarea id="f-tr" rows="6">${esc(d.transcript || '')}</textarea></label>
    </section>
    <div class="actions"><div class="row">
      <button class="btn" data-act="m-cancel">취소</button>
      <button class="btn primary grow" data-act="m-save">저장</button>
    </div></div>`;
}

function recHtml() {
  const text = !!S.view.text;
  const hasKey = !!localStorage.getItem('seogi.gkey');
  return `
    <h2 class="vt">${text ? '클로바노트' : '녹음'}</h2>
    ${hasKey ? '' : `<div class="notice"><b>설정</b>에서 API 키를 먼저 넣어 주세요.</div>`}
    ${text ? `
    <section class="sec">
      <label>대화 내용
        <textarea id="r-text" rows="9">${esc(localStorage.getItem('seogi.draft') || '')}</textarea></label>
      <p class="help cnt" id="r-count"></p>
      <label>텍스트 파일(.txt)<input id="r-txt" type="file"></label>
    </section>` : `
    <section class="sec">
      <div id="rec-box" class="recbox"></div>
      <div class="or"><span>또는</span></div>
      <label>녹음 파일<input id="r-file" type="file"${IS_ANDROID ? ' accept="audio/*"' : ''}></label>
      ${IS_ANDROID ? '<button class="linkbtn" data-act="rec-anyfile">모든 파일에서 고르기</button>' : ''}
    </section>`}
    <section class="sec">
      <label>날짜<input id="r-date" type="date" value="${today()}"></label>
      <label>참석자 이름, 고유명사
        <textarea id="r-hint" rows="3">${esc(localStorage.getItem('seogi.hint') || '')}</textarea></label>
    </section>
    <div class="actions">
      <div id="r-prog" class="prog"></div>
      <div class="row">
        <button class="btn" data-act="m-cancel">취소</button>
        <button class="btn primary grow" data-act="rec-start" ${hasKey ? '' : 'disabled'}>회의록 만들기</button>
      </div>
    </div>`;
}

/* ───────── 앱에서 바로 녹음 ─────────
   화면이 꺼지거나 전화가 오면 휴대폰이 마이크를 끊는다. 그때까지의 녹음은 '부분'으로 닫아 보관하고,
   앱이 다시 화면에 오면 새 부분으로 저절로 이어 녹음한다. 회의록은 모든 부분을 차례로 이어 만든다. */

const REC = {
  on: false, mr: null, stream: null, chunks: [], parts: [], files: null, mime: '',
  run: false, t0: 0, acc: 0, partAcc: 0, timer: null, lock: null,
  stopping: false, resuming: false, lastData: 0, hiddenAt: 0, gapMs: 0, restored: false, urls: [],
};
const recElapsed = () => REC.acc + (REC.run ? Date.now() - REC.t0 : 0);
function setRun(v) {
  if (v === REC.run) return;
  if (v) REC.t0 = Date.now(); else REC.acc += Date.now() - REC.t0;
  REC.run = v;
}
const mmss = (ms) => {
  const t = Math.floor(ms / 1000);
  const h = Math.floor(t / 3600);
  return (h ? h + ':' : '') + String(Math.floor((t % 3600) / 60)).padStart(h ? 2 : 1, '0') + ':' + String(t % 60).padStart(2, '0');
};
const recFileOf = (chunks, mime, n) => new File(chunks, `회의녹음_${today()}_${n}.${/mp4/.test(mime) ? 'm4a' : 'webm'}`, { type: (mime || 'audio/webm').split(';')[0] });
const getMic = () => navigator.mediaDevices.getUserMedia({ audio: { echoCancellation: false, noiseSuppression: true, autoGainControl: true } });
const keepAwake = async () => { REC.lock = await navigator.wakeLock?.request('screen').catch(() => null); };

function recUi() {
  const box = $('#rec-box');
  if (!box) return;
  if (REC.on) {
    const paused = REC.mr?.state === 'paused';
    const lost = !REC.mr;
    box.innerHTML = `
      <div class="rec-live"><span class="rec-dot${paused || lost ? ' paused' : ''}"></span><b id="rec-time">${mmss(recElapsed())}</b>
        <span>${lost ? '다시 연결하는 중…' : paused ? '일시정지' : '녹음 중'}</span></div>
      ${REC.gapMs ? `<div class="notice">약 ${Math.max(1, Math.round(REC.gapMs / 60000))}분은 녹음되지 않았을 수 있습니다.</div>` : ''}
      <div class="row"><button class="btn" data-act="rec-pause">${lost ? '이어서 녹음' : paused ? '계속 녹음' : '일시정지'}</button><button class="btn primary grow" data-act="rec-stop">녹음 끝내기</button></div>
      <p class="help">화면을 켜 두세요</p>`;
  } else if (REC.files) {
    if (!REC.urls.length) REC.urls = REC.files.map((f) => URL.createObjectURL(f));
    const secs = REC.files.reduce((a, f) => a + (f.secs || 0), 0);
    const mb = REC.files.reduce((a, f) => a + f.size, 0) / 1048576;
    box.innerHTML = `
      <div class="rec-done"><b>${REC.restored ? '저장해 둔 지난 녹음' : '녹음 완료'}</b>${secs ? ' · ' + mmss(secs * 1000) : ''} · ${mb.toFixed(1)}MB${REC.files.length > 1 ? ` · ${REC.files.length}개 부분(중간에 끊긴 뒤 이어 녹음)` : ''}</div>
      ${REC.urls.map((u) => `<audio controls src="${u}"></audio>`).join('')}
      <div class="row wrap"><button class="btn sm" data-act="rec-save">녹음 파일 보관하기</button><button class="btn sm danger" data-act="rec-clear">지우고 다시 녹음</button></div>`;
  } else {
    box.innerHTML = `<button class="btn rec-go" data-act="rec-go"><span class="rec-dot"></span>앱에서 바로 녹음</button>`;
  }
}

// 새 '부분' 녹음을 시작한다.
function recBegin(stream) {
  const mime = ['audio/mp4', 'audio/webm;codecs=opus', 'audio/webm'].find((m) => MediaRecorder.isTypeSupported(m)) || '';
  const mr = new MediaRecorder(stream, { ...(mime ? { mimeType: mime } : {}), audioBitsPerSecond: 48000 });
  const p = REC.parts.length;
  Object.assign(REC, { mr, stream, chunks: [], mime: mr.mimeType || mime, partAcc: REC.acc, lastData: Date.now() });
  mr.ondataavailable = (e) => {
    REC.lastData = Date.now();
    if (!e.data.size) return;
    REC.chunks.push(e.data);
    idbRun('readwrite', (s) => s.add({ p, b: e.data }), 'rec').catch(() => {}); // 5초마다 기기에 보관
  };
  mr.onstop = () => partEnd(mr);
  mr.onerror = () => recCut();
  stream.getTracks().forEach((t) => { t.onended = () => { if (REC.mr === mr) recCut(); }; });
  mr.start(5000);
  setRun(true);
}

// 지금 부분을 닫는다(끊겼을 때·끝낼 때). 멈춘 녹음기가 대답하지 않아도 1.5초 뒤 강제로 닫는다.
function recCut() {
  const mr = REC.mr;
  if (!mr) return;
  try { if (mr.state !== 'inactive') mr.stop(); } catch { /* 이미 멈춤 */ }
  setTimeout(() => partEnd(mr), 1500);
}

function partEnd(mr) {
  if (REC.mr !== mr) return;
  setRun(false);
  const size = REC.chunks.reduce((a, c) => a + c.size, 0);
  if (size > 20000) {
    const f = recFileOf(REC.chunks, REC.mime, REC.parts.length + 1);
    f.secs = Math.round((REC.acc - REC.partAcc) / 1000);
    REC.parts.push(f);
  }
  REC.stream?.getTracks().forEach((t) => { t.onended = null; t.stop(); });
  Object.assign(REC, { mr: null, stream: null, chunks: [] });
  if (REC.stopping) return recFinish();
  recUi();
  recResume();
}

// 끊긴 뒤 이어 녹음. 앱이 화면에 보일 때만 마이크를 다시 잡을 수 있다.
async function recResume() {
  if (!REC.on || REC.mr || REC.resuming || REC.stopping || document.visibilityState !== 'visible') return;
  REC.resuming = true;
  try {
    const stream = await getMic();
    if (REC.on && !REC.mr && !REC.stopping) recBegin(stream); else stream.getTracks().forEach((t) => t.stop());
    await keepAwake();
  } catch { /* 다음 확인 때 다시 시도 */ }
  REC.resuming = false;
  recUi();
}

async function recStart() {
  if (!navigator.mediaDevices?.getUserMedia || !window.MediaRecorder) return toast('이 브라우저에서는 녹음할 수 없습니다', 4000);
  let stream;
  try { stream = await getMic(); } catch { return toast('마이크 사용을 허용해 주세요', 4000); }
  idbRun('readwrite', (s) => s.clear(), 'rec').catch(() => {});
  REC.urls.forEach((u) => URL.revokeObjectURL(u));
  Object.assign(REC, { on: true, parts: [], files: null, urls: [], acc: 0, run: false, gapMs: 0, restored: false, stopping: false });
  recBegin(stream);
  await keepAwake();
  REC.timer = setInterval(recTick, 1000);
  recUi();
}

function recTick() {
  const t = $('#rec-time');
  if (t) t.textContent = mmss(recElapsed());
  if (document.visibilityState !== 'visible') return;
  if (!REC.mr) return recResume();
  // 녹음 중인데 20초 넘게 소리 조각이 오지 않으면 녹음기가 멈춘 것으로 보고 새 부분으로 잇는다.
  if (REC.mr.state === 'recording' && Date.now() - REC.lastData > 20000) recCut();
}

function recPause() {
  if (!REC.on) return;
  if (!REC.mr) return recResume();
  if (REC.mr.state === 'recording') { REC.mr.pause(); setRun(false); } else { REC.mr.resume(); REC.lastData = Date.now(); setRun(true); }
  recUi();
}

function recStop() {
  if (!REC.on || REC.stopping) return;
  REC.stopping = true;
  if (REC.mr) recCut(); else recFinish();
}

function recFinish() {
  clearInterval(REC.timer);
  REC.lock?.release?.();
  Object.assign(REC, { on: false, stopping: false, lock: null, files: REC.parts.length ? REC.parts : null, parts: [] });
  if (!REC.files) toast('녹음된 내용이 없습니다');
  recUi();
}

// 녹음 도중 앱이 닫혔다면, 기기에 보관해 둔 조각으로 되살린다.
async function recRestore() {
  if (REC.on || REC.files) return;
  const rows = await idbRun('readonly', (s) => s.getAll(), 'rec').catch(() => []);
  if (!rows.length || REC.on || REC.files) return;
  const byPart = new Map();
  for (const r of rows) {
    const { p, b } = r instanceof Blob ? { p: 0, b: r } : r;
    if (!byPart.has(p)) byPart.set(p, []);
    byPart.get(p).push(b);
  }
  const files = [...byPart.keys()].sort((a, b) => a - b).map((p, i) => recFileOf(byPart.get(p), byPart.get(p)[0].type, i + 1)).filter((f) => f.size > 20000);
  if (!files.length) return;
  Object.assign(REC, { files, restored: true, urls: [] });
  recUi();
}

document.addEventListener('visibilitychange', () => {
  if (!REC.on) return;
  if (document.visibilityState !== 'visible') { REC.hiddenAt = Date.now(); return; }
  const away = REC.hiddenAt ? Date.now() - REC.hiddenAt : 0;
  REC.hiddenAt = 0;
  REC.lastData = Date.now();
  keepAwake();
  // 돌아온 뒤 잠깐 기다렸다가 마이크가 살아 있는지 본다. 죽었으면 새 부분으로 잇는다.
  setTimeout(() => {
    if (!REC.on) return;
    const track = REC.stream?.getAudioTracks()[0];
    const dead = !REC.mr || !track || track.readyState === 'ended' || track.muted;
    if (dead && away > 5000) REC.gapMs += away;
    if (REC.mr && dead) recCut(); else if (!REC.mr) recResume();
    recUi();
  }, 1200);
});

/* ───────── Gemini: 녹음 → 녹취 → 회의록 ───────── */

async function gErr(r) {
  let msg = '';
  try { msg = (await r.json()).error?.message || ''; } catch { /* 본문 없음 */ }
  if (r.status === 429) return '무료 사용 한도를 넘었습니다. 잠시 뒤 다시 시도해 주세요. ' + msg;
  if (r.status === 400 && /API key/i.test(msg)) return 'API 키가 올바르지 않습니다.';
  if (r.status >= 500) return `지금 Gemini 서버가 붐빕니다 (${r.status}). 5~10분 뒤 ‘회의록 만들기’를 다시 눌러 주세요. 이미 글로 옮긴 부분은 이어서 진행합니다.`;
  return `AI 요청 실패 (${r.status}) ${msg}`;
}

function audioMime(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  const map = { m4a: 'audio/mp4', qta: 'video/quicktime', mov: 'video/quicktime', mp4: 'video/mp4', mp3: 'audio/mp3', wav: 'audio/wav', aac: 'audio/aac', ogg: 'audio/ogg', flac: 'audio/flac', aiff: 'audio/aiff', webm: 'audio/webm', weba: 'audio/webm', '3gp': 'video/3gpp', amr: 'audio/amr' };
  return map[ext] || file.type || 'audio/mp3';
}

async function gUpload(file, key, onProg) {
  const start = await fetch(`${G}/upload/v1beta/files`, {
    method: 'POST',
    headers: {
      'x-goog-api-key': key,
      'X-Goog-Upload-Protocol': 'resumable',
      'X-Goog-Upload-Command': 'start',
      'X-Goog-Upload-Header-Content-Length': String(file.size),
      'X-Goog-Upload-Header-Content-Type': audioMime(file),
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({ file: { display_name: 'meeting-audio' } }),
  });
  if (!start.ok) throw Object.assign(new Error(await gErr(start)), { status: start.status });
  const url = start.headers.get('x-goog-upload-url');
  if (!url) throw new Error('업로드 주소를 받지 못했습니다.');
  const info = await new Promise((res, rej) => {
    const x = new XMLHttpRequest();
    x.open('POST', url);
    x.setRequestHeader('X-Goog-Upload-Offset', '0');
    x.setRequestHeader('X-Goog-Upload-Command', 'upload, finalize');
    x.upload.onprogress = (e) => e.lengthComputable && onProg(e.loaded / e.total);
    x.onload = () => {
      if (x.status >= 300) return rej(Object.assign(new Error(`업로드 실패 (${x.status})`), { status: x.status }));
      try { res(JSON.parse(x.responseText)); } catch { rej(new Error('업로드 응답을 읽지 못했습니다.')); }
    };
    x.onerror = () => rej(Object.assign(new Error('업로드 중 연결이 끊겼습니다.'), { status: 0 }));
    x.send(file);
  });
  let f = info.file;
  while (f.state === 'PROCESSING') {
    await sleep(3000);
    const r = await fetch(`${G}/v1beta/${f.name}`, { headers: { 'x-goog-api-key': key } });
    if (!r.ok) throw new Error(await gErr(r));
    f = await r.json();
  }
  if (f.state && f.state !== 'ACTIVE') throw new Error('녹음 파일을 처리하지 못했습니다. 다른 형식(mp3, m4a)으로 시도해 주세요.');
  return f;
}

async function gGen(key, model, parts, cfg) {
  const r = await fetch(`${G}/v1beta/models/${encodeURIComponent(model)}:generateContent`, {
    method: 'POST',
    headers: { 'x-goog-api-key': key, 'Content-Type': 'application/json' },
    body: JSON.stringify({ contents: [{ role: 'user', parts }], generationConfig: cfg }),
  });
  if (!r.ok) throw Object.assign(new Error(await gErr(r)), { status: r.status });
  const j = await r.json();
  const c = j.candidates?.[0];
  const text = (c?.content?.parts || []).filter((p) => !p.thought).map((p) => p.text || '').join('');
  if (!text.trim()) {
    const u = j.usageMetadata || {};
    const audioTok = (u.promptTokensDetails || []).find((d) => d.modality === 'AUDIO')?.tokenCount || 0;
    const diag = [model, c?.finishReason || j.promptFeedback?.blockReason || '답 없음', `음성 ${audioTok}`, `생각 ${u.thoughtsTokenCount || 0}`].join(' · ');
    throw Object.assign(new Error(`Gemini가 빈 답을 보냈습니다. 잠시 뒤 다시 눌러 주세요. [${diag}]`), { empty: true });
  }
  return { text, truncated: c.finishReason === 'MAX_TOKENS' };
}

// 잠깐 기다리면 풀리는 오류: 서버 혼잡(5xx), 연결 끊김(status 없음/0)
const isBusy = (e) => e.status >= 500 || e.status === 0 || e instanceof TypeError;

// 고른 모델이 계속 붐빌 때 대신 쓸 모델들. 이름이 자주 바뀌므로 이 키로 쓸 수 있는 목록을 받아 고른다.
async function otherModels(key, model) {
  try {
    const r = await fetch(`${G}/v1beta/models?pageSize=1000`, { headers: { 'x-goog-api-key': key } });
    if (!r.ok) return [];
    const ver = (n) => parseFloat(n.split('-')[1]) || 0;
    return ((await r.json()).models || [])
      .filter((m) => (m.supportedGenerationMethods || []).includes('generateContent'))
      .map((m) => m.name.replace('models/', ''))
      .filter((n) => /^gemini-[\d.]+-flash(-lite)?$/.test(n) && n !== model)
      .sort((a, b) => a.includes('lite') - b.includes('lite') || ver(b) - ver(a))
      .slice(0, 4);
  } catch { return []; }
}

let workingModel = ''; // 이번 작업에서 실제로 응답한 모델(다음 구간은 여기부터 시도)

// 붐비면 5·15·30초, 사용 한도면 65초 기다려 다시 시도하고, 그래도 안 되면 다른 모델로 넘어간다.
// emptyOut: 빈 답이 두 번 오면 다른 모델로 넘기지 않고 바로 알린다(녹음을 잘라서 다시 하려고).
async function gGenRetry(key, model, parts, cfg, onWait, emptyOut = false) {
  const queue = [workingModel || model];
  let listed = false;
  let firstErr = null;
  while (queue.length) {
    const m = queue.shift();
    for (let busy = 0, quota = 0, empty = 0; ;) {
      try {
        const out = await gGen(key, m, parts, cfg);
        workingModel = m;
        return out;
      } catch (e) {
        firstErr = firstErr || e;
        const tries = listed ? 1 : 3;
        if (e.empty && empty < (listed ? 0 : 1)) {
          empty++;
          onWait('빈 답이 와서 다시 시도합니다');
          await sleep(3000);
        } else if (e.empty && emptyOut) {
          throw e;
        } else if (isBusy(e) && busy < tries) {
          const sec = [5, 15, 30][busy++];
          onWait(`서버가 붐벼 ${sec}초 뒤 다시 시도합니다`);
          await sleep(sec * 1000);
        } else if (e.status === 429 && quota < (listed ? 0 : 2)) {
          quota++;
          onWait('사용 한도 때문에 1분쯤 기다립니다');
          await sleep(65000);
        } else if (e.empty || isBusy(e) || e.status === 429 || e.status === 404) {
          break; // 다음 모델로
        } else throw e;
      }
    }
    if (!listed) {
      listed = true;
      queue.push(...await otherModels(key, m));
    }
    if (queue.length) onWait('다른 Gemini 모델로 바꿔 시도합니다');
  }
  throw firstErr instanceof TypeError ? new Error('인터넷 연결이 끊겼습니다. 화면을 켜 둔 채 다시 눌러 주세요. 이미 글로 옮긴 부분은 이어서 진행합니다.') : firstErr;
}

async function gUploadRetry(file, key, onProg, onWait) {
  for (let i = 0; ; i++) {
    try { return await gUpload(file, key, onProg); } catch (e) {
      if (!isBusy(e) || i >= 2) throw e;
      onWait(`다시 시도하는 중 (${i + 2}번째)`);
      await sleep(5000 * (i + 1));
    }
  }
}

// 글로 옮긴 구간을 앱이 열려 있는 동안 기억해, 실패 뒤 다시 눌러도 처음부터 하지 않는다.
const trCache = new Map();

// 녹음 길이(초). 알 수 없으면 0.
function audioDuration(file) {
  return new Promise((res) => {
    const a = new Audio();
    const url = URL.createObjectURL(file);
    const done = (v) => { URL.revokeObjectURL(url); res(Number.isFinite(v) && v > 0 ? v : file.secs || 0); };
    a.preload = 'metadata';
    a.onloadedmetadata = () => done(a.duration);
    a.onerror = () => done(0);
    setTimeout(() => done(0), 8000);
    a.src = url;
  });
}

// 녹음을 짧은 WAV 조각으로 자른다. 긴 녹음에 Gemini가 빈 답을 보낼 때 쓴다.
const CHUNK_SECS = 5 * 60;
async function splitAudio(file) {
  const RATE = 16000;
  const buf = await new OfflineAudioContext(1, 1, RATE).decodeAudioData(await file.arrayBuffer());
  const chans = Array.from({ length: buf.numberOfChannels }, (_, i) => buf.getChannelData(i));
  const size = CHUNK_SECS * RATE;
  const out = [];
  for (let at = 0; at < buf.length; at += size) {
    const n = Math.min(size, buf.length - at);
    if (out.length && n < RATE) break; // 1초도 안 되는 꼬리는 버린다
    const v = new DataView(new ArrayBuffer(44 + n * 2));
    const str = (o, t) => [...t].forEach((ch, i) => v.setUint8(o + i, ch.charCodeAt(0)));
    str(0, 'RIFF'); v.setUint32(4, 36 + n * 2, true); str(8, 'WAVEfmt ');
    v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, 1, true);
    v.setUint32(24, RATE, true); v.setUint32(28, RATE * 2, true); v.setUint16(32, 2, true); v.setUint16(34, 16, true);
    str(36, 'data'); v.setUint32(40, n * 2, true);
    for (let i = 0; i < n; i++) {
      let x = 0;
      for (const c of chans) x += c[at + i];
      v.setInt16(44 + i * 2, Math.max(-1, Math.min(1, x / chans.length)) * 32767, true);
    }
    out.push({ file: new File([v], 'part.wav', { type: 'audio/wav' }), from: at / RATE, to: (at + n) / RATE });
  }
  return out;
}

const SEG_SECS = 20 * 60; // 긴 녹음은 20분씩 나눠 받아 적는다(한 번에 받을 수 있는 글 분량에 한계가 있어서).

const TRANSCRIBE_PROMPT = (hint, range) => `이 녹음은 교회 청년부 임원회의(목사님과 임원진)입니다. ${range ? `녹음 전체 중 [${mmss(range.from * 1000)}]부터 [${mmss(range.to * 1000)}]까지의 구간만 한국어로 빠짐없이 받아 적어 주세요. 그 밖의 구간은 쓰지 않습니다. 시간 표시는 녹음 전체 기준으로 씁니다.` : '한국어로 처음부터 끝까지 빠짐없이 받아 적어 주세요.'}

규칙:
- 말한 사람이 바뀌면 줄을 바꾸고 "이름: " 또는 "화자1: "처럼 앞에 표시합니다. 이름을 알 수 있으면 이름을 씁니다.
- 대략 1~2분마다 줄 앞에 [분:초] 시간을 붙입니다.
- "어", "음" 같은 군말은 빼되, 내용은 줄이거나 요약하지 않습니다.
- 말소리가 전혀 없으면 "[말소리 없음]"이라고만 씁니다.
- 받아 적은 내용만 출력합니다. 머리말이나 설명은 쓰지 않습니다.
${hint ? `\n참고 정보(이름·고유명사 표기에 사용):\n${hint}\n` : ''}`;

const MINUTES_PROMPT = (transcript, date, hint) => `아래는 ${date} 교회 청년부 임원회의의 녹취입니다. 이 내용으로 회의록을 작성해 주세요.

작성 규칙:
- 녹취에 실제로 나온 내용만 씁니다. 없는 내용을 지어내지 않습니다.
- 녹취는 음성 인식 결과라 잘못 적힌 낱말이 있을 수 있습니다. 문맥상 분명한 것만 바로잡고, 이름·날짜·금액이 불확실하면 뒤에 "(확인 필요)"를 붙입니다.
- "참석자 1", "화자1" 같은 표시는 참고 정보나 대화 속에서 누구인지 분명할 때만 이름으로 바꿉니다.
- title: 회의 성격이 드러나는 짧은 제목 (예: "1월 정기 임원회의")
- time: 회의 시작 시각과 길이. 녹취나 참고 정보에 나올 때만 "오후 2:00 (약 60분 진행)"처럼 씁니다. 모르면 빈 문자열.
- place: 회의 장소. 나오지 않으면 빈 문자열. 추측하지 않습니다.
- attendees: 확인되는 참석자. 한 줄에 한 묶음씩 "교역자: 김○○ 목사님" / "임원진: 이○○ 회장, 박○○ 서기" 형식. 묶음을 나눌 수 없으면 한 줄에 쉼표로. 알 수 없으면 빈 문자열.
- agenda: 이 회의에서 다룬 안건을 한 문장(명사형)으로.
- keywords: 나중에 검색할 때 쓸 핵심 키워드 5~12개 (행사명, 안건, 사람 이름, 부서, 날짜가 걸린 일 등). 짧은 명사로.
- summary: 회의 전체를 2~3문장으로 요약.
- body: 회의록 본문. 문장은 "~함", "~하기로 함"으로 끝나는 개조식. 중요한 결정·날짜·금액은 **굵게** 표시합니다. 하위 항목은 앞에 빈칸 두 개를 둡니다. 정확히 아래 세 부분으로, 이 형식 그대로 씁니다(회의 개요는 따로 들어가므로 쓰지 않습니다):
## 2) 주요 협의 내용
- **주제 제목**
  - 논의한 내용 -> 나온 의견이나 문제 -> 정해진 방향. 흐름을 " -> "로 잇습니다.
  - 같은 주제의 다른 논의
    - **세부 항목:** 필요할 때만
## 3) 결론 및 결정 사항
1. **항목:** 결정된 내용
2. **항목:** 결정된 내용
## 4) 향후 계획 (Action Items)
- **[담당자]** 할 일과 기한
- **차기 회의 일정:** 날짜와 시간 (안건)
- **주요 리스크 사항:**
  - 주의하거나 걱정되는 점으로 나온 내용
- **기도제목:**
  - 나눈 기도제목
  녹취에 나오지 않은 항목(차기 회의, 리스크, 기도제목 등)은 줄째 뺍니다. 담당자가 정해지지 않았으면 **[담당 미정]**으로 씁니다.
${hint ? `\n참고 정보:\n${hint}\n` : ''}
녹취:
${transcript}`;

const MINUTES_SCHEMA = {
  type: 'OBJECT',
  properties: {
    title: { type: 'STRING' },
    time: { type: 'STRING' },
    place: { type: 'STRING' },
    attendees: { type: 'STRING' },
    agenda: { type: 'STRING' },
    keywords: { type: 'ARRAY', items: { type: 'STRING' } },
    summary: { type: 'STRING' },
    body: { type: 'STRING' },
  },
  required: ['title', 'time', 'place', 'attendees', 'agenda', 'keywords', 'summary', 'body'],
};

// 클로바노트에서 내려받은 글 파일을 읽는다(UTF-8, UTF-16, 옛 한글 인코딩).
async function readTextFile(file) {
  if (!/\.(txt|md|srt|csv)$/i.test(file.name) && !/^text\//.test(file.type)) throw new Error('텍스트(.txt) 파일만 읽을 수 있습니다. 다른 형식이면 내용을 복사해 붙여 넣어 주세요');
  const buf = await file.arrayBuffer();
  const b = new Uint8Array(buf);
  if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(buf);
  if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(buf);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch { return new TextDecoder('euc-kr').decode(buf); }
}

function draftChanged() {
  const v = $('#r-text').value;
  try { localStorage.setItem('seogi.draft', v); } catch { /* 저장 공간 부족: 화면의 글은 그대로 */ }
  $('#r-count').textContent = v.trim() ? `${v.trim().length.toLocaleString()}자` : '';
}

// 진행 막대. 업로드는 실제 전송량으로, AI가 처리하는 동안은 진행률을 알려 주지 않으므로 걸릴 시간을 어림해 천천히 채운다.
function progressBar(el) {
  const t0 = Date.now();
  let from = 0, to = 0, start = t0, expect = 0, shown = 0;
  el.innerHTML = `<div class="pbar">
    <div class="pbar-top"><span class="pbar-msg"></span><b class="pbar-pct">0%</b></div>
    <div class="pbar-track" role="progressbar" aria-valuemin="0" aria-valuemax="100"><i></i></div>
    <div class="pbar-sub"></div></div>`;
  const draw = (v) => {
    shown = Math.max(shown, Math.min(100, v)); // 뒤로 가지 않는다
    const n = Math.floor(shown);
    const bar = $('.pbar-track', el);
    if (!bar) return;
    bar.firstElementChild.style.width = shown + '%';
    bar.setAttribute('aria-valuenow', n);
    $('.pbar-pct', el).textContent = n + '%';
    $('.pbar-sub', el).textContent = `${mmss(Date.now() - t0)} 지남${expect ? ' · 예상 진행률' : ''}`;
  };
  const tick = () => draw(expect ? from + (to - from) * 0.97 * (1 - Math.exp(-1.6 * (Date.now() - start) / 1000 / expect)) : shown);
  const timer = setInterval(tick, 500);
  return {
    msg(m) { const x = $('.pbar-msg', el); if (x) x.textContent = m; },
    phase(a, b, sec = 0) { draw(a); from = a; to = b; expect = sec; start = Date.now(); tick(); }, // sec=0이면 at()으로 직접 채운다
    at(f) { draw(from + (to - from) * f); },
    stop() { clearInterval(timer); },
  };
}

async function makeMinutes() {
  if (REC.on) return toast('먼저 녹음을 끝내 주세요');
  const textMode = !!$('#r-text');
  const pasted = textMode ? $('#r-text').value.trim() : '';
  if (textMode && pasted.length < 30) return toast('클로바노트의 대화 내용을 붙여 넣어 주세요');
  const picked = $('#r-file')?.files[0];
  const files = textMode ? [] : picked ? [picked] : REC.files || [];
  const date = $('#r-date').value || today();
  const hint = $('#r-hint').value.trim();
  const key = localStorage.getItem('seogi.gkey');
  const model = localStorage.getItem('seogi.gmodel') || DEFAULT_MODEL;
  if (!textMode && !files.length) return toast('녹음을 하거나 녹음 파일을 선택해 주세요');
  if (picked && !/^(audio|video)\//.test(audioMime(picked))) return toast('녹음 파일이 아닌 것 같습니다: ' + picked.name, 5000);
  if (picked && !picked.size) return toast('파일 내용이 비어 있습니다. 파일 앱에서 먼저 내려받아 주세요', 5000);
  localStorage.setItem('seogi.hint', hint);
  const prog = $('#r-prog');
  const bar = progressBar(prog);
  const step = bar.msg;
  const btn = $('[data-act="rec-start"]');
  btn.disabled = true;
  let lock = null;
  const uploads = [];
  workingModel = '';
  try {
    lock = await navigator.wakeLock?.request('screen').catch(() => null);
    const tr = { text: pasted, truncated: false, missed: 0 };
    const byChunks = async (file, ck, tag, err, p0, p1) => {
      step(`2/3 빈 답이 와서 녹음을 짧게 나누는 중…${tag}`);
      let chunks;
      try { chunks = await splitAudio(file); } catch { throw err; }
      const texts = [];
      let missed = 0;
      for (const [k, c] of chunks.entries()) {
        const label = `2/3 짧게 나눠 글로 옮기는 중…${tag} (${k + 1}/${chunks.length} 조각)`;
        const wait = (w) => step(`${label} — ${w}`);
        const at = (x) => p0 + (p1 - p0) * (k + x) / chunks.length;
        let t = trCache.get(`${ck}|c${k}`);
        if (!t) {
          step(label);
          bar.phase(at(0), at(0.2));
          const up = await gUploadRetry(c.file, key, bar.at, wait);
          uploads.push(up);
          bar.phase(at(0.2), at(1), 35);
          const note = `\n이 녹음은 전체 회의의 [${mmss(c.from * 1000)}]~[${mmss(c.to * 1000)}] 부분입니다. 시간 표시는 [${mmss(c.from * 1000)}]부터 시작하는 것으로 계산해 씁니다.`;
          try {
            t = (await gGenRetry(key, model, [{ file_data: { mime_type: up.mimeType || 'audio/wav', file_uri: up.uri } }, { text: TRANSCRIBE_PROMPT(hint) + note }], { maxOutputTokens: 65536 }, wait)).text.trim();
            trCache.set(`${ck}|c${k}`, t);
          } catch (e) {
            if (!e.empty) throw e;
            err = e;
            missed++;
            t = `[${mmss(c.from * 1000)}~${mmss(c.to * 1000)} 받아 적지 못한 부분]`;
          }
        }
        texts.push(t);
      }
      if (missed === chunks.length) throw err;
      return { text: texts.join('\n'), truncated: false, missed };
    };
    for (const [fi, file] of files.entries()) {
      // 전체 막대: 녹음마다 0~90%를 똑같이 나눠 갖고(그중 앞 20%가 업로드), 회의록 정리가 90~100%
      const f0 = 90 * fi / files.length;
      const f1 = 90 * (fi + 1) / files.length;
      const fu = f0 + (f1 - f0) * 0.2;
      const tag = files.length > 1 ? ` [녹음 ${fi + 1}/${files.length}]` : '';
      let audio = null;
      const upload = async () => {
        const label = `1/3 녹음 파일 올리는 중…${tag}`;
        step(label);
        bar.phase(f0, fu);
        const up = await gUploadRetry(file, key, (p) => { step(label); bar.at(p); }, (w) => step(`${label} ${w}`));
        uploads.push(up);
        audio = { file_data: { mime_type: up.mimeType || audioMime(file), file_uri: up.uri } };
      };
      const dur = await audioDuration(file);
      const segs = dur > 30 * 60 ? Math.ceil(dur / SEG_SECS) : 1;
      if (fi > 0) tr.text += `\n— 녹음이 잠시 끊긴 뒤 이어진 부분 (${fi + 1}번째) —\n`;
      for (let i = 0; i < segs; i++) {
        const ck = [file.name, file.size, file.lastModified, i, segs, hint].join('|');
        let part = trCache.get(ck);
        if (!part) {
          if (!audio) await upload();
          const label = `2/3 음성을 글로 옮기는 중…${tag}${segs > 1 ? ` (${i + 1}/${segs} 구간)` : ' (가장 오래 걸립니다)'}`;
          step(label);
          bar.phase(fu + (f1 - fu) * i / segs, fu + (f1 - fu) * (i + 1) / segs, Math.min(180, Math.max(25, (dur ? dur / segs : 600) * 0.12)));
          const range = segs > 1 ? { from: i * SEG_SECS, to: Math.min(dur, (i + 1) * SEG_SECS) } : null;
          const wait = (w) => step(`${label} — ${w}`);
          const canSplit = segs === 1 && file.size < 80e6; // 한 시간이 넘는 녹음을 통째로 풀면 폰 메모리가 모자랄 수 있다
          try {
            part = await gGenRetry(key, model, [audio, { text: TRANSCRIBE_PROMPT(hint, range) }], { maxOutputTokens: 65536 }, wait, canSplit);
          } catch (e) {
            if (!e.empty || !canSplit) throw e;
            part = await byChunks(file, ck, tag, e, fu, f1);
          }
          if (!part.missed) trCache.set(ck, part);
        }
        tr.text += part.text.trim() + '\n';
        tr.truncated = tr.truncated || part.truncated;
        tr.missed += part.missed || 0;
      }
    }
    const last = textMode ? '회의록으로 정리하는 중…' : '3/3 회의록으로 정리하는 중…';
    step(last);
    bar.phase(textMode ? 0 : 90, 100, textMode ? 20 + pasted.length / 1500 : 25);
    const mi = await gGenRetry(key, model, [{ text: MINUTES_PROMPT(tr.text, fmtDate(date), hint) }], { maxOutputTokens: 32768, responseMimeType: 'application/json', responseSchema: MINUTES_SCHEMA }, (w) => step(`${last} — ${w}`));
    let j;
    try { j = JSON.parse(mi.text); } catch { j = { title: '', attendees: '', keywords: [], summary: '', body: mi.text }; }
    S.view = {
      name: 'edit',
      doc: {
        date, title: j.title, time: j.time, place: j.place, agenda: j.agenda, attendees: j.attendees, keywords: j.keywords || [], summary: j.summary, body: j.body, transcript: tr.text.trim(), fromText: textMode,
        note: (tr.missed ? `녹음 중 ${tr.missed}곳(약 5분씩)은 받아 적지 못했습니다. 녹취 전문에 시간이 표시돼 있으니 그 부분은 직접 확인해 주세요. ` : '') + (tr.truncated ? '녹음이 길어 녹취 일부가 잘렸을 수 있습니다. ' : '') + 'AI가 작성한 초안입니다. 이름과 결정 사항을 확인하고 저장해 주세요.',
      },
    };
    render();
    window.scrollTo(0, 0);
  } catch (e) {
    if (prog.isConnected) prog.innerHTML = `<div class="err">${esc(e.message)}</div>`;
    if (btn.isConnected) btn.disabled = false;
  } finally {
    bar.stop();
    lock?.release?.();
    for (const up of uploads) if (up?.name) fetch(`${G}/v1beta/${up.name}`, { method: 'DELETE', headers: { 'x-goog-api-key': key } }).catch(() => {});
  }
}

/* ───────── 주보 (다드림 청년부 양식: 가로 A4 두 면) ───────── */

const B_BLANK = () => ({
  org: '다드림 청년부',
  cellTitle: '말씀 제목\n본문',
  cell: [{ h: '1. 마음 열기 (나눔)', t: '' }, { h: '2. 적용하기 (나눔)', t: '' }, { h: '3. 기도하기', t: '' }],
  coverSub: '다드림 예배',
  series: 'Begin Again',
  verse: '',
  qr: [{ label: '청년부 홈페이지', img: '' }, { label: '인스타그램', img: '' }, { label: '유튜브', img: '' }],
  contacts: '',
  place: '',
  order: [['예배 전 기도', ''], ['찬   양', ''], ['대표기도', ''], ['말   씀', ''], ['결   단', '다 같 이'], ['헌   금', ''], ['축   도', '']].map(([label, who]) => ({ label, mid: '', who, whoSub: '' })),
  dutyHead: ['기도인도', '대표기도', '헌금위원', '주차위원', '청소 담당'],
  duty: [{ date: '', cells: ['', '', '', '', ''], merged: false }, { date: '', cells: ['', '', '', '', ''], merged: false }],
  timeLine: '예배시간: 주일 오후 4시 30분',
  noticeIntro: '다드림 예배에 나오신 여러분, 주님의 이름으로 사랑하고 축복합니다. ☺',
  notices: [{ h: '1. ', t: '' }],
  attend: '※ 재적   명 / 출석   명 (새가족   명)',
  newcomers: [['', '']],
  cellup: [''],
});
const B_NEW_ITEM = {
  cell: () => ({ h: '', t: '' }),
  order: () => ({ label: '', mid: '', who: '', whoSub: '' }),
  duty: () => ({ date: '', cells: ['', '', '', '', ''], merged: false }),
  notices: () => ({ h: '', t: '' }),
  newcomers: () => ['', ''],
  cellup: () => '',
};
const normB = (b) => ({ ...B_BLANK(), ...b });
const fmtDot = (s) => (s || '').replace(/-/g, '.');
const getPath = (o, path) => path.split('.').reduce((x, k) => x?.[k], o);
function setPath(o, path, v) {
  const ks = path.split('.');
  const last = ks.pop();
  const t = ks.reduce((x, k) => x?.[k], o);
  if (t) t[last] = v;
}

function nextSunday() {
  const d = new Date();
  d.setDate(d.getDate() + ((7 - d.getDay()) % 7));
  return ymd(d);
}

function bulletinListHtml() {
  if (S.cloud && !S.space) return needSpaceHtml();
  const list = [...S.bulletins].sort(byDateDesc);
  return `
    ${canEdit() ? `<button class="btn primary wide-btn" data-act="b-new">${ic('plus')}새 주보 만들기</button>` : ''}
    ${list.length ? '' : `<div class="empty">주보가 없습니다</div>`}
    ${list.map((b) => `<button class="card" data-act="b-open" data-arg="${esc(b.id)}">
      <div class="card-date">${esc(fmtDate(b.date))}</div>
      <div class="card-title">${esc((b.cellTitle || '주보').split('\n')[0])}</div>
      <div class="snip">${esc(b.series || '')}</div>
    </button>`).join('')}`;
}

function bulletinPageHtml(b, edit) {
  const ce = edit ? ' contenteditable="plaintext-only" spellcheck="false"' : '';
  const F = (path, cls = '', tag = 'div') => {
    const v = String(getPath(b, path) ?? '');
    return `<${tag} class="bf ${cls}${v.trim() ? '' : ' is-empty'}" data-p="${path}"${ce}>${esc(v)}</${tag}>`;
  };
  const rm = (path) => (edit ? `<button class="b-tool rm" data-act="b-rm" data-arg="${path}" title="삭제">×</button>` : '');
  const add = (list, label) => (edit ? `<button class="b-tool add" data-act="b-add" data-arg="${list}">+ ${label}</button>` : '');
  const head = `<div class="p-head">${F('org', '', 'span')}<span class="b-datetxt">${esc(fmtDot(b.date))}</span></div>`;

  const cell = `<section class="panel p-cell">
    ${head}
    <h2 class="star-title"><span class="star">✦</span>셀모임 나눔</h2>
    ${F('cellTitle', 'cell-title')}
    ${b.cell.map((c, i) => `<div class="cell-sec has-rm">${F(`cell.${i}.h`, 'cell-h')}${F(`cell.${i}.t`, 'cell-t')}${rm(`cell.${i}`)}</div>`).join('')}
    ${add('cell', '나눔 항목')}
  </section>`;

  const cover = `<section class="panel p-cover">
    ${head}
    <img class="cover-art" src="cover-art.svg" alt="">
    <div class="cover-brand">DADREAM</div>
    ${F('coverSub', 'cover-sub')}
    ${F('series', 'cover-series')}
    ${F('verse', 'cover-verse')}
    <div class="qrs">${b.qr.map((q, i) => `<figure>
      ${q.img ? `<img src="${esc(q.img)}" alt=""${edit ? ` data-act="b-qr" data-arg="${i}" title="눌러서 바꾸기"` : ''}>` : edit ? `<button class="qr-empty" data-act="b-qr" data-arg="${i}">QR 이미지<br>넣기</button>` : '<div class="qr-none"></div>'}
      ${F(`qr.${i}.label`, 'qr-label', 'figcaption')}
    </figure>`).join('')}</div>
    <div class="cover-foot">${F('contacts', 'cover-contacts')}${F('place', 'cover-place')}</div>
  </section>`;

  const order = `<section class="panel p-order">
    ${head}
    <h2 class="dot-title center">● 예배순서</h2>
    <div class="order">
      ${b.order.map((r, i) => `<div class="o-row has-rm">
        ${F(`order.${i}.label`, 'o-label')}
        <div class="o-line"><i></i>${F(`order.${i}.mid`, 'o-mid opt')}<i></i></div>
        <div class="o-whobox">${F(`order.${i}.who`, 'o-who')}${F(`order.${i}.whoSub`, 'o-sub opt')}</div>
        ${rm(`order.${i}`)}
      </div>`).join('')}
      ${add('order', '순서')}
    </div>
    <div class="duty-block">
      <h2 class="dot-title center">● 예배위원</h2>
      <table class="duty">
        <thead><tr><th></th>${b.dutyHead.map((_, i) => `<th>${F(`dutyHead.${i}`)}</th>`).join('')}</tr></thead>
        <tbody>${b.duty.map((r, i) => `<tr class="has-rm">
          <td class="d-date">${F(`duty.${i}.date`)}</td>
          ${r.merged ? `<td colspan="5" class="merged">${F(`duty.${i}.cells.0`)}</td>` : r.cells.map((_, j) => `<td>${F(`duty.${i}.cells.${j}`)}</td>`).join('')}
          ${edit ? `<td class="tool"><button class="b-tool" data-act="b-merge" data-arg="${i}" title="칸 합치기/나누기">⇔</button>${rm(`duty.${i}`)}</td>` : ''}
        </tr>`).join('')}</tbody>
      </table>
      ${add('duty', '주차')}
    </div>
  </section>`;

  const notice = `<section class="panel p-notice">
    <div class="p-head right">${F('timeLine', '', 'span')}</div>
    <h2 class="dot-title">● 광고</h2>
    ${F('noticeIntro', 'n-intro')}
    ${b.notices.map((n, i) => `<div class="n-item has-rm">${F(`notices.${i}.h`, 'n-h')}${F(`notices.${i}.t`, 'n-t')}${rm(`notices.${i}`)}</div>`).join('')}
    ${add('notices', '광고')}
    <div class="attend-block">
      <h2 class="dot-title">● 출석</h2>
      ${F('attend', 'attend-line')}
      <div class="two">
        <div>
          <div class="mini-h">새가족</div>
          ${b.newcomers.map((_, i) => `<div class="mini-row split has-rm">${F(`newcomers.${i}.0`)}${F(`newcomers.${i}.1`)}${rm(`newcomers.${i}`)}</div>`).join('')}
          ${add('newcomers', '새가족')}
        </div>
        <div>
          <div class="mini-h">셀 등반</div>
          ${b.cellup.map((_, i) => `<div class="mini-row has-rm">${F(`cellup.${i}`)}${rm(`cellup.${i}`)}</div>`).join('')}
          ${add('cellup', '셀 등반')}
        </div>
      </div>
    </div>
  </section>`;

  return `<div class="sheet s-out">${cell}${cover}</div><div class="sheet s-in">${order}${notice}</div>`;
}

/* 휴대폰·태블릿: 종이 위에 바로 쓰거나(page), 묶음별 큰 입력 칸(form)에 쓴다. */
const inForm = () => !!S.view.phone && S.view.mode === 'form';
const B_SECS = [['cover', '표지'], ['cell', '셀모임'], ['order', '예배순서'], ['duty', '예배위원'], ['notice', '광고'], ['attend', '출석']];
const needForm = () => document.documentElement.clientWidth < 1000 || matchMedia('(pointer: coarse)').matches;

const hasText = (v) => (typeof v === 'string' ? !!v.trim() : !!v && typeof v === 'object' && Object.values(v).some(hasText));

function bulletinFormHtml(b) {
  const sec = S.view.sec;
  const I = (path, label, rows = 1, bare = false) => `<label>${bare ? '' : esc(label)}<textarea class="auto"${bare ? ` aria-label="${esc(label)}"` : ''} rows="${rows}" data-f="${path}">${esc(getPath(b, path) ?? '')}</textarea></label>`;
  const rm = (path) => `<button class="btn ghost danger xbtn" data-act="b-rm" data-arg="${path}" aria-label="삭제">${ic('trash')}</button>`;
  const add = (list, label) => `<button class="btn wide-btn" data-act="b-add" data-arg="${list}">${ic('plus')}${label}</button>`;
  const item = (title, path, inner, tool = '') => `<section class="sec"><div class="itemh"><h3>${esc(title)}</h3>${tool}${rm(path)}</div>${inner}</section>`;
  const html = {
    cover: () => `<section class="sec">${I('series', '주제')}${I('verse', '말씀 구절', 3)}${I('coverSub', '예배 이름')}</section>
      <section class="sec">${I('contacts', '연락처', 2)}${I('place', '장소와 시간')}${I('org', '부서 이름')}</section>
      <section class="sec"><h3>QR</h3>${b.qr.map((q, i) => `<div class="qrrow">
        <button class="qrbtn" data-act="b-qr" data-arg="${i}" aria-label="QR 이미지 바꾸기">${q.img ? `<img src="${esc(q.img)}" alt="">` : ic('image')}</button>${I(`qr.${i}.label`, '이름')}</div>`).join('')}</section>`,
    cell: () => `<section class="sec">${I('cellTitle', '말씀 제목과 본문', 2)}</section>
      ${b.cell.map((_, i) => item(`나눔 ${i + 1}`, `cell.${i}`, I(`cell.${i}.h`, '제목') + I(`cell.${i}.t`, '내용', 4))).join('')}
      ${add('cell', '나눔 추가')}`,
    order: () => `${b.order.map((r, i) => item(r.label.replace(/\s+/g, ' ').trim() || `순서 ${i + 1}`, `order.${i}`, `<div class="duo">${I(`order.${i}.label`, '순서')}${I(`order.${i}.who`, '담당')}${I(`order.${i}.mid`, '가운데 글')}${I(`order.${i}.whoSub`, '담당 아래 글')}</div>`)).join('')}
      ${add('order', '순서 추가')}`,
    duty: () => `${b.duty.map((r, i) => item(r.date || `${i + 1}주차`, `duty.${i}`,
      r.merged ? I(`duty.${i}.date`, '날짜') + I(`duty.${i}.cells.0`, '내용')
        : `<div class="duo">${I(`duty.${i}.date`, '날짜')}${r.cells.map((_, j) => I(`duty.${i}.cells.${j}`, b.dutyHead[j] || `칸 ${j + 1}`)).join('')}</div>`,
      `<button class="btn sm" data-act="b-merge" data-arg="${i}">${r.merged ? '칸 나누기' : '한 칸으로'}</button>`)).join('')}
      ${add('duty', '주차 추가')}
      <section class="sec"><h3>맡은 일 이름</h3><div class="duo">${b.dutyHead.map((_, i) => I(`dutyHead.${i}`, `맡은 일 ${i + 1}`, 1, true)).join('')}</div></section>`,
    notice: () => `${b.notices.map((_, i) => item(`광고 ${i + 1}`, `notices.${i}`, I(`notices.${i}.h`, '제목') + I(`notices.${i}.t`, '내용', 3))).join('')}
      ${add('notices', '광고 추가')}
      <section class="sec">${I('noticeIntro', '인사말', 2)}${I('timeLine', '예배 시간')}</section>`,
    attend: () => `<section class="sec">${I('attend', '출석 인원')}</section>
      <section class="sec"><h3>새가족</h3>${b.newcomers.map((_, i) => `<div class="linerow">${I(`newcomers.${i}.0`, '이름')}${I(`newcomers.${i}.1`, '지역')}${rm(`newcomers.${i}`)}</div>`).join('')}${add('newcomers', '새가족 추가')}</section>
      <section class="sec"><h3>셀 등반</h3>${b.cellup.map((_, i) => `<div class="linerow bare">${I(`cellup.${i}`, `셀 등반 ${i + 1}`, 1, true)}${rm(`cellup.${i}`)}</div>`).join('')}${add('cellup', '셀 등반 추가')}</section>`,
  }[sec]();
  return `<nav class="secnav">${B_SECS.map(([k, n]) => `<button class="${k === sec ? 'on' : ''}" data-act="b-sec" data-arg="${k}">${n}</button>`).join('')}</nav>${html}`;
}

// 입력한 만큼 칸을 늘린다. 높이를 다시 재는 동안 화면이 밀리지 않게 위치를 지킨다.
function growAll(els = $$('textarea.auto')) {
  const y = window.scrollY;
  for (const el of els) { el.style.height = 'auto'; el.style.height = `${el.scrollHeight + 2}px`; }
  if (window.scrollY !== y) window.scrollTo(0, y);
}

// 쓰던 주보를 기기에 남겨 두었다가, 저장 전에 앱이 꺼지면 다시 연다.
let draftTimer = 0;
function keepDraft() {
  clearTimeout(draftTimer);
  draftTimer = setTimeout(flushDraft, 400);
}
function flushDraft() {
  clearTimeout(draftTimer);
  draftTimer = 0;
  if (S.view.name !== 'bedit' || !canEdit()) return;
  try { localStorage.setItem('seogi.bdraft', JSON.stringify(readBulletin())); } catch { /* 저장 공간 부족: 화면의 내용은 그대로 */ }
}
function dropDraft() {
  clearTimeout(draftTimer);
  draftTimer = 0;
  localStorage.removeItem('seogi.bdraft');
}
function resumeDraft() {
  try {
    const doc = JSON.parse(localStorage.getItem('seogi.bdraft') || 'null');
    if (!doc || !canEdit() || S.view.name !== 'list') return;
    S.tab = 'bulletin';
    go({ name: 'bedit', doc: normB(doc) });
    toast('작성 중이던 주보를 열었습니다');
  } catch { dropDraft(); }
}

// 지운 항목이 있으면 ‘되돌리기’ 단추를 보여 준다.
const UNDO_HTML = '<div class="row undo" id="b-undo" hidden><button class="btn grow" data-act="b-undo"></button></div>';
const firstText = (v) => (typeof v === 'string' ? v.trim() : v && typeof v === 'object' ? Object.values(v).map(firstText).find(Boolean) || '' : '');
function undoUi() {
  const el = $('#b-undo');
  if (!el) return;
  const u = S.view.undo?.[S.view.undo.length - 1];
  el.hidden = !u;
  if (!u) return;
  const name = firstText(u.item).split('\n')[0].replace(/\s+/g, ' ');
  $('button', el).innerHTML = `${ic('undo')}<span>삭제 되돌리기${name ? ` · ${esc(name)}` : ''}</span>`;
}

// 종이 칸을 넘쳐 잘리는 쪽이 있으면 알린다. 편집 단추가 없는 실제 인쇄 모양을 화면 밖에 그려서 잰다.
let overTimer = 0;
function checkOverflow() {
  clearTimeout(overTimer);
  const el = $('#b-over');
  if (!el) return;
  const b = readBulletin();
  const box = document.createElement('div');
  box.className = 'pagewrap export no-print';
  box.innerHTML = bulletinPageHtml({ ...b, qr: b.qr.map((q) => ({ ...q, img: '' })) }, false);
  document.body.append(box);
  const names = { 'p-cover': '표지', 'p-cell': '셀모임', 'p-order': '예배순서', 'p-notice': '광고' };
  const over = $$('.panel', box).filter((p) => {
    const end = p.getBoundingClientRect().bottom + 1;
    return $$('.bf', p).some((f) => f.getBoundingClientRect().bottom > end);
  }).map((p) => names[[...p.classList].find((c) => names[c])]);
  box.remove();
  el.hidden = !over.length;
  el.textContent = over.length ? `${over.join(', ')} 쪽의 글이 넘쳐 잘립니다. 내용을 줄여 주세요.` : '';
}

function bulletinEditHtml(b) {
  const edit = canEdit();
  S.view.phone ??= edit && needForm();
  S.view.mode ??= 'page';
  S.view.sec ??= 'cover';
  const phone = S.view.phone;
  const form = inForm();
  const acts = `<div class="acts no-print">
      <button class="btn" data-act="b-png">${ic('image')}이미지 저장</button>
      <button class="btn" data-act="print">${ic('print')}출력</button>
      ${edit && b.saved ? `<button class="btn danger" data-act="b-del">${ic('trash')}삭제</button>` : ''}
    </div>`;
  return `
    <div class="bar no-print">
      <button class="btn ghost" data-act="back">${ic('back')}목록</button>
      <span class="grow"></span>
      ${edit ? `<input id="b-date" type="date" aria-label="주보 날짜" value="${esc(b.date)}">` : ''}
      ${edit && !phone ? '<button class="btn primary" data-act="b-save">저장</button>' : ''}
    </div>
    ${form ? '' : acts}
    ${edit ? `<input id="b-qrfile" type="file" accept="image/*" hidden>` : ''}
    ${phone && !form ? '<div id="b-over" class="notice no-print" hidden></div>' : ''}
    ${form ? `<div id="bform" class="no-print">${bulletinFormHtml(b)}</div>` : ''}
    <div class="pagewrap${edit && !form ? ' editing' : ''}${form ? ' off' : ''}" id="pagewrap">${bulletinPageHtml(b, edit && !form)}</div>
    ${edit && !phone ? `<div class="pcundo no-print">${UNDO_HTML}</div>` : ''}
    ${phone ? `<div class="actions no-print">${UNDO_HTML}<div class="row">
      <button class="btn grow" data-act="b-mode" data-arg="${form ? 'page' : 'form'}">${form ? '주보로 보기' : '칸별로 쓰기'}</button>
      <button class="btn primary grow" data-act="b-save">저장</button>
    </div></div>` : ''}`;
}

// 화면에 적힌 내용을 주보 자료로 옮긴다.
function readBulletin() {
  const b = S.view.doc;
  b.date = $('#b-date')?.value || b.date;
  for (const el of $$('#pagewrap [data-p][contenteditable]')) setPath(b, el.dataset.p, el.innerText.replace(/ /g, ' ').replace(/\n+$/, ''));
  return b;
}

function rerenderPage(edit = canEdit()) {
  const y = window.scrollY;
  $('#pagewrap').innerHTML = bulletinPageHtml(S.view.doc, edit && !inForm());
  if ($('#bform')) { $('#bform').innerHTML = bulletinFormHtml(S.view.doc); growAll(); }
  window.scrollTo(0, y);
  undoUi();
  checkOverflow();
}

// 넓은 화면은 인쇄 모양(가로 두 쪽) 그대로, 좁은 화면은 쪽을 세로로 쌓아 크게 보여 준다.
function fitPage() {
  const vw = document.documentElement.clientWidth;
  const w = $('#pagewrap');
  if (!w) return;
  const narrow = vw < 1000;
  w.classList.toggle('narrow', narrow);
  w.style.zoom = narrow ? Math.min(1.2, (vw - 32) / 561) : Math.min(1, (Math.min(vw, 1180) - 32) / 1123);
}

async function qrPicked(file) {
  const img = new Image();
  img.src = URL.createObjectURL(file);
  await img.decode();
  const n = Math.min(360, Math.max(img.width, img.height));
  const c = document.createElement('canvas');
  c.width = Math.round(img.width * n / Math.max(img.width, img.height));
  c.height = Math.round(img.height * n / Math.max(img.width, img.height));
  const g = c.getContext('2d');
  g.imageSmoothingEnabled = false;
  g.drawImage(img, 0, 0, c.width, c.height);
  URL.revokeObjectURL(img.src);
  readBulletin().qr[qrPicked.i].img = c.toDataURL('image/png');
  rerenderPage();
  keepDraft();
}

async function bulletinPng() {
  if (!window.html2canvas) return toast('이미지 기능을 불러오지 못했습니다');
  const b = canEdit() ? readBulletin() : S.view.doc;
  toast('이미지를 만드는 중…', 8000);
  const box = document.createElement('div');
  box.className = 'pagewrap export';
  box.innerHTML = bulletinPageHtml(b, false);
  document.body.append(box);
  try {
    await document.fonts?.ready;
    await Promise.all($$('img', box).map((i) => i.decode?.().catch(() => {})));
    await sleep(300);
    await document.fonts?.ready;
    const files = [];
    for (const [i, sheet] of $$('.sheet', box).entries()) {
      const canvas = await window.html2canvas(sheet, { scale: 2, backgroundColor: '#ffffff', logging: false });
      const blob = await new Promise((r) => canvas.toBlob(r, 'image/png'));
      files.push(new File([blob], `주보_${b.date}_${i ? '2_안쪽면' : '1_바깥면'}.png`, { type: 'image/png' }));
    }
    if (/iPhone|iPad|Android/i.test(navigator.userAgent) && navigator.canShare?.({ files })) {
      await navigator.share({ files }).catch(() => {});
    } else {
      for (const f of files) {
        const a = document.createElement('a');
        a.href = URL.createObjectURL(f);
        a.download = f.name;
        a.click();
        await sleep(400);
      }
      toast('이미지 2장을 저장했습니다');
    }
  } catch (e) {
    toast('이미지 저장 실패: ' + e.message, 5000);
  } finally {
    box.remove();
  }
}

/* ───────── 설정 ───────── */

function settingsHtml() {
  const link = S.space ? `${location.origin}${location.pathname}?s=${S.space}` : '';
  return `
    ${S.cloud ? `
    <section class="set">
      <h3>서기 로그인</h3>
      ${S.user
        ? `<p>${esc(S.user.email)} 로 로그인됨 — 작성·수정할 수 있습니다.</p><button class="btn" data-act="logout">로그아웃</button>`
        : `<p class="help">회의록과 주보를 작성·수정하려면 로그인합니다. 열람만 하실 분은 로그인하지 않아도 됩니다.</p>
           <label>이메일<input id="s-email" type="email" autocomplete="username"></label>
           <label>비밀번호<input id="s-pw" type="password" autocomplete="current-password"></label>
           <button class="btn primary" data-act="login">로그인</button>`}
    </section>
    <section class="set">
      <h3>열람 코드</h3>
      <p class="help">이 코드를 아는 사람만 회의록과 주보를 볼 수 있습니다.</p>
      <label>코드<input id="s-space" type="text" value="${esc(S.space)}" autocomplete="off"></label>
      <div class="row wrap">
        <button class="btn" data-act="space-set">코드 적용</button>
        ${S.user ? `<button class="btn" data-act="space-new">새 코드 만들기</button>` : ''}
        ${link ? `<button class="btn" data-act="link-copy" data-arg="${esc(link)}">공유 링크 복사</button>` : ''}
      </div>
      ${S.user && S.space ? `<button class="btn" data-act="upload-local">이 기기에 저장했던 자료를 클라우드로 올리기</button>` : ''}
    </section>` : `
`}
    ${canEdit() ? `
    <section class="set">
      <h3>회의록 AI</h3>
      <label>API 키<input id="s-gkey" type="password" value="${esc(localStorage.getItem('seogi.gkey') || '')}" autocomplete="off"></label>
      <label>모델<input id="s-gmodel" type="text" value="${esc(localStorage.getItem('seogi.gmodel') || DEFAULT_MODEL)}" autocomplete="off"></label>
      <div class="row"><button class="btn primary grow" data-act="key-save">저장하고 확인</button></div>
    </section>
    <section class="set">
      <h3>백업</h3>
      <div class="duo">
        <button class="btn" data-act="export">내보내기</button>
        <label class="btn filebtn">가져오기<input id="s-import" type="file" accept=".json,application/json" hidden></label>
      </div>
    </section>` : ''}
    <p class="ver">서기노트 v${APP_VERSION}</p>`;
}

/* ───────── 그리기 ───────── */

function render() {
  const main = $('#main');
  $$('.tabs button').forEach((b) => b.classList.toggle('on', b.dataset.arg === S.tab));
  $('#mode').textContent = !S.cloud ? '' : S.user ? '서기' : '열람';
  const v = S.view;
  let html = '';
  if (S.tab === 'minutes') {
    if (v.name === 'detail') html = minutesDetailHtml(S.minutes.find((m) => m.id === v.id));
    else if (v.name === 'edit') html = minutesEditHtml(v.doc);
    else if (v.name === 'rec') html = recHtml();
    else html = minutesListHtml();
  } else if (S.tab === 'bulletin') {
    html = v.name === 'bedit' ? bulletinEditHtml(v.doc) : bulletinListHtml();
  } else {
    html = settingsHtml();
  }
  main.innerHTML = html;
  main.classList.toggle('wide', v.name === 'bedit' && !v.phone);
  fitPage();
  if (v.name === 'bedit') { growAll(); undoUi(); checkOverflow(); document.fonts?.ready.then(checkOverflow); }
  if (v.name === 'rec') { if (v.text) draftChanged(); else { recUi(); recRestore(); } }
}

// 자료가 바뀌었을 때: 작성 중인 화면은 건드리지 않고, 검색 중이면 결과만 바꾼다.
function refresh() {
  if (isEditing()) return;
  if (S.tab === 'minutes' && S.view.name === 'list' && $('#mlist')) {
    $('#mlist').innerHTML = resultsHtml();
    $('#chips').innerHTML = chipsHtml();
    $$('.tabs button').forEach((b) => b.classList.toggle('on', b.dataset.arg === S.tab));
    $('#mode').textContent = !S.cloud ? '' : S.user ? '서기' : '열람';
    return;
  }
  if (S.tab === 'bulletin' && S.view.name === 'bedit') {
    const cur = S.bulletins.find((b) => b.id === S.view.doc.id);
    if (cur) S.view.doc = { ...normB(cur), saved: true };
  }
  render();
}

function go(view) {
  if (REC.on && view.name !== 'rec') recStop(); // 화면을 떠나면 녹음을 끝내고 보관한다
  S.view = view;
  render();
  window.scrollTo(0, 0);
}

function minutesText(m) {
  let n = 0;
  return minutesBlocks(m).map((b) => {
    const t = b.runs.map((r) => r.t).join('');
    if (b.type === 'h') { n = 0; return '\n' + t; }
    if (b.type === 'p') return t;
    return '  '.repeat(b.level) + (b.type === 'num' && !b.level ? `${++n}. ` : '- ') + t;
  }).join('\n').trim();
}

// 휴대폰은 공유 창(→ ‘파일에 저장’)을 열고, PC는 바로 내려받는다.
async function giveFile(file) {
  if (/iPhone|iPad|Android/i.test(navigator.userAgent) && navigator.canShare?.({ files: [file] })) {
    try { await navigator.share({ files: [file] }); return; } catch (e) { if (e.name === 'AbortError') return; }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(file);
  a.download = file.name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}

const ACT = {
  tab(t) {
    if (isEditing() && !confirm('작성 중인 내용이 저장되지 않습니다. 이동할까요?')) return;
    if (S.view.name === 'bedit') dropDraft();
    S.tab = t;
    go({ name: 'list' });
  },
  back() {
    if (S.view.name === 'bedit' && canEdit() && !confirm('저장하지 않은 내용은 사라집니다. 목록으로 갈까요?')) return;
    if (S.view.name === 'bedit') dropDraft();
    go({ name: 'list' });
  },
  print() { window.print(); },

  'm-open'(id) { go({ name: 'detail', id }); },
  'm-new'() { go({ name: 'edit', doc: { date: today(), keywords: [], body: '## 2) 주요 협의 내용\n- **안건 제목**\n  - \n## 3) 결론 및 결정 사항\n1. \n## 4) 향후 계획 (Action Items)\n- **[담당자]** \n- **차기 회의 일정:** ' } }); },
  'm-rec'() { go({ name: 'rec' }); },
  'm-text'() { go({ name: 'rec', text: true }); },
  'm-edit'(id) { go({ name: 'edit', doc: { ...S.minutes.find((m) => m.id === id) } }); },
  'm-cancel'() {
    const id = S.view.doc?.id;
    go(id ? { name: 'detail', id } : { name: 'list' });
  },
  async 'm-save'() {
    const d = S.view.doc;
    const doc = {
      id: d.id || newId($('#f-date').value || today()),
      date: $('#f-date').value || today(),
      title: $('#f-title').value.trim(),
      time: $('#f-time').value.trim(),
      place: $('#f-place').value.trim(),
      attendees: $('#f-att').value.trim(),
      agenda: $('#f-agenda').value.trim(),
      keywords: [...new Set($('#f-kw').value.split(/[,，]/).map((s) => s.trim()).filter(Boolean))],
      summary: $('#f-sum').value.trim(),
      body: $('#f-body').value.trim(),
      transcript: $('#f-tr').value.trim(),
    };
    try {
      await saveDoc('minutes', doc);
      if (d.fromText) localStorage.removeItem('seogi.draft');
      toast('저장했습니다');
      go({ name: 'detail', id: doc.id });
    } catch (e) { toast('저장 실패: ' + e.message, 5000); }
  },
  async 'm-del'(id) {
    if (!confirm('이 회의록을 삭제할까요? 되돌릴 수 없습니다.')) return;
    try { await removeDoc('minutes', id); go({ name: 'list' }); toast('삭제했습니다'); } catch (e) { toast('삭제 실패: ' + e.message, 5000); }
  },
  'm-word'(id) { return giveFile(minutesDocx(S.minutes.find((m) => m.id === id))); },
  async 'm-copy'(id) {
    await navigator.clipboard.writeText(minutesText(S.minutes.find((m) => m.id === id)));
    toast('회의록을 복사했습니다');
  },
  chip(k) {
    S.q = S.q === k ? '' : k;
    $('#q').value = S.q;
    $('#mlist').innerHTML = resultsHtml();
    $('#chips').innerHTML = chipsHtml();
  },
  'rec-start': makeMinutes,
  'rec-go': recStart,
  'rec-pause': recPause,
  'rec-stop': recStop,
  async 'rec-save'() {
    if (/iPhone|iPad|Android/i.test(navigator.userAgent) && navigator.canShare?.({ files: REC.files })) return navigator.share({ files: REC.files }).catch(() => {});
    for (const [i, f] of REC.files.entries()) {
      const a = document.createElement('a');
      a.href = REC.urls[i];
      a.download = f.name;
      a.click();
      await sleep(400);
    }
  },
  'rec-clear'() {
    if (!confirm('이 녹음을 지울까요? 되돌릴 수 없습니다.')) return;
    REC.urls.forEach((u) => URL.revokeObjectURL(u));
    Object.assign(REC, { files: null, urls: [], restored: false });
    idbRun('readwrite', (s) => s.clear(), 'rec').catch(() => {});
    recUi();
  },

  'b-new'() {
    const last = [...S.bulletins].sort(byDateDesc)[0];
    const date = nextSunday();
    go({ name: 'bedit', doc: { ...normB(last ? structuredClone(last) : {}), id: newId(date), date } });
    if (last) toast('지난 주보 내용을 불러왔습니다');
  },
  'b-open'(id) { go({ name: 'bedit', doc: { ...normB(structuredClone(S.bulletins.find((b) => b.id === id))), saved: true } }); },
  async 'b-save'() {
    const { saved, ...b } = readBulletin();
    try {
      await saveDoc('bulletins', b);
      S.view.doc.saved = true;
      dropDraft();
      toast('저장했습니다');
      render();
    } catch (e) { toast('저장 실패: ' + e.message, 5000); }
  },
  async 'b-del'() {
    if (!confirm('이 주보를 삭제할까요? 되돌릴 수 없습니다.')) return;
    try { await removeDoc('bulletins', S.view.doc.id); dropDraft(); go({ name: 'list' }); toast('삭제했습니다'); } catch (e) { toast('삭제 실패: ' + e.message, 5000); }
  },
  'b-png': bulletinPng,
  'b-add'(list) { readBulletin()[list].push(B_NEW_ITEM[list]()); rerenderPage(); keepDraft();
    if (S.view.phone) $$(inForm() ? `[data-f^="${list}."]` : `#pagewrap [data-p^="${list}."]`).find((el) => (el.dataset.f || el.dataset.p).startsWith(`${list}.${S.view.doc[list].length - 1}`))?.focus();
  },
  'b-mode'(mode) { readBulletin(); S.view.mode = mode; render(); window.scrollTo(0, 0); },
  'b-sec'(sec) { readBulletin(); S.view.sec = sec; render(); window.scrollTo(0, 0); },
  'b-rm'(path) {
    const ks = path.split('.');
    const i = Number(ks.pop());
    if (S.view.phone && hasText(getPath(S.view.doc, path)) && !confirm('삭제할까요?')) return;
    const list = ks.join('.');
    const [item] = getPath(readBulletin(), list).splice(i, 1);
    (S.view.undo ??= []).push({ list, i, item });
    rerenderPage();
    keepDraft();
  },
  // 마지막에 지운 것부터 원래 자리에 되살린다.
  'b-undo'() {
    const u = S.view.undo?.pop();
    if (!u) return;
    const arr = readBulletin()[u.list];
    const i = Math.min(u.i, arr.length);
    arr.splice(i, 0, u.item);
    rerenderPage();
    keepDraft();
    $$(inForm() ? '[data-f]' : '#pagewrap [data-p]')
      .find((el) => `${el.dataset.f || el.dataset.p}.`.startsWith(`${u.list}.${i}.`))?.scrollIntoView({ block: 'center' });
  },
  'b-merge'(i) { const r = readBulletin().duty[i]; r.merged = !r.merged; rerenderPage(); keepDraft(); },
  'b-qr'(i) { qrPicked.i = Number(i); $('#b-qrfile').click(); },

  async login() {
    try { await fb.u.signInWithEmailAndPassword(fb.auth, $('#s-email').value.trim(), $('#s-pw').value); toast('로그인했습니다'); } catch { toast('이메일 또는 비밀번호가 맞지 않습니다', 4000); }
  },
  async logout() { await fb.u.signOut(fb.auth); },
  'space-set'() { setSpace($('#s-space').value.trim()); toast('코드를 적용했습니다'); },
  'space-new'() {
    if (S.space && !confirm('새 코드를 만들면 빈 공간이 새로 생깁니다(기존 자료는 예전 코드에 그대로 남습니다). 계속할까요?')) return;
    const a = crypto.getRandomValues(new Uint8Array(16));
    setSpace([...a].map((x) => (x % 36).toString(36)).join(''));
    toast('새 코드를 만들었습니다');
  },
  async 'link-copy'(link) { await navigator.clipboard.writeText(link); toast('공유 링크를 복사했습니다'); },
  async 'upload-local'() {
    const rows = await idbAll();
    if (!rows.length) return toast('이 기기에 저장된 자료가 없습니다');
    if (!confirm(`이 기기의 자료 ${rows.length}건을 클라우드로 올릴까요?`)) return;
    try {
      for (const { key, kind, ...doc } of rows) await saveDoc(kind, doc);
      toast('올렸습니다');
    } catch (e) { toast('올리기 실패: ' + e.message, 5000); }
  },
  async 'key-save'() {
    const key = $('#s-gkey').value.trim();
    localStorage.setItem('seogi.gkey', key);
    localStorage.setItem('seogi.gmodel', $('#s-gmodel').value.trim() || DEFAULT_MODEL);
    if (!key) return toast('키를 지웠습니다');
    try {
      const r = await fetch(`${G}/v1beta/models?pageSize=1`, { headers: { 'x-goog-api-key': key } });
      toast(r.ok ? '저장했습니다. 키가 정상입니다' : '저장했지만 키가 올바르지 않은 것 같습니다', 4000);
    } catch { toast('저장했습니다 (연결 확인은 못 했습니다)', 4000); }
  },
  export() {
    const data = JSON.stringify({ app: 'seogi', exportedAt: new Date().toISOString(), minutes: S.minutes, bulletins: S.bulletins }, null, 1);
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([data], { type: 'application/json' }));
    a.download = `서기노트_백업_${today()}.json`;
    a.click();
  },
};

function setSpace(code) {
  S.space = code;
  localStorage.setItem('seogi.space', code);
  subscribe();
  render();
}

async function importBackup(file) {
  try {
    const j = JSON.parse(await file.text());
    const rows = [...(j.minutes || []).map((d) => ['minutes', d]), ...(j.bulletins || []).map((d) => ['bulletins', d])];
    if (!rows.length) return toast('가져올 자료가 없습니다');
    if (!confirm(`${rows.length}건을 가져올까요? 같은 자료는 덮어씁니다.`)) return;
    for (const [kind, { key, kind: _k, ...doc }] of rows) if (doc.id) await saveDoc(kind, doc);
    toast('가져왔습니다');
    render();
  } catch (e) { toast('가져오기 실패: ' + e.message, 5000); }
}

document.addEventListener('click', (e) => {
  const el = e.target.closest('[data-act]');
  if (!el || el.disabled) return;
  const fn = ACT[el.dataset.act];
  if (fn) Promise.resolve(fn(el.dataset.arg)).catch((err) => toast(err.message, 5000));
});
document.addEventListener('input', (e) => {
  if (e.target.id === 'q') {
    S.q = e.target.value;
    $('#mlist').innerHTML = resultsHtml();
    $('#chips').innerHTML = chipsHtml();
  } else if (e.target.id === 'r-text') {
    draftChanged();
  } else if (e.target.id === 'b-date') {
    $$('.b-datetxt').forEach((el) => { el.textContent = fmtDot(e.target.value); });
    keepDraft();
  } else if (e.target.dataset?.f) {
    setPath(S.view.doc, e.target.dataset.f, e.target.value);
    growAll([e.target]);
    keepDraft();
  } else if (e.target.dataset?.p) {
    e.target.classList.toggle('is-empty', !e.target.innerText.trim());
    keepDraft();
    clearTimeout(overTimer);
    overTimer = setTimeout(checkOverflow, 800);
  }
});
document.addEventListener('change', (e) => {
  if (e.target.id === 's-import' && e.target.files[0]) importBackup(e.target.files[0]);
  if (e.target.id === 'r-txt' && e.target.files[0]) {
    readTextFile(e.target.files[0]).then((t) => { if ($('#r-text')) { $('#r-text').value = t; draftChanged(); toast('글을 불러왔습니다'); } }, (err) => toast(err.message, 6000));
  }
  if (e.target.id === 'b-qrfile' && e.target.files[0]) qrPicked(e.target.files[0]).catch(() => toast('이미지를 읽지 못했습니다'));
});
// 출력할 때는 편집 표시(추가·삭제 단추, 빈칸 표시)를 걷어낸 모양으로 바꿨다가 되돌린다.
window.addEventListener('beforeprint', () => { if (S.view.name === 'bedit' && canEdit()) { readBulletin(); rerenderPage(false); } });
window.addEventListener('afterprint', () => { if (S.view.name === 'bedit' && canEdit()) rerenderPage(true); });
window.addEventListener('resize', fitPage);
window.addEventListener('pagehide', () => { if (draftTimer) flushDraft(); });
document.addEventListener('visibilitychange', () => { if (draftTimer && document.hidden) flushDraft(); });
window.addEventListener('beforeunload', (e) => { if (isEditing()) e.preventDefault(); });

async function start() {
  const p = new URLSearchParams(location.search);
  if (p.get('s')) {
    S.space = p.get('s');
    localStorage.setItem('seogi.space', S.space);
    history.replaceState(null, '', location.pathname);
  }
  render();
  try {
    if (S.cloud) await initCloud();
    else { await loadLocal(); render(); resumeDraft(); }
  } catch (e) {
    toast('자료를 불러오지 못했습니다: ' + e.message, 6000);
  }
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
}
start();
