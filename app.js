// 책발자국 v3 — 가족 독서기록 PWA
// 데이터
//   profiles   : 프로필 { id, name, color, rewards: { [보상id]: 보상 } }
//                보상 = { id, text, target, metric, type, repeat:'once'|'every', start, claims:[{ id, date, text }],
//                         ms(누적 단계 보상: start 없이 처음부터 셈), skip(만들 때 이미 지난 횟수), fix(한글책·영어책으로 나누기 전의 쪽수 보상: 그때까지 달성한 횟수에서 멈춤), off(목록에서 지움. 받은 내역만 남김), src(지운 챌린지 이름) }
//                (프로필 안에 넣어서 Firestore 규칙을 바꾸지 않아도 가족끼리 동기화돼요)
//   books      : 책 { id, isbn, title, authors, publisher, pages(전체 쪽수), cover, lang:'ko'|'en', owned }
//                같은 제목이라도 저자·출판사가 다르면 다른 책
//                isbns[](다른 판의 ISBN), mergedIds[](이 책으로 합쳐져 없어진 책들의 id)
//   reads      : 기록 { id, bookId, profileId, date, kind:'read'|'listen', status:'reading'|'done',
//                       fromPage, toPage, pages, whole }  (whole = 처음부터 끝까지 한 번에 완료)
//                date가 NODATE(2000-01-01)면 읽은 날짜를 모르는 지난 기록
//                한꺼번에 많이 넣은 책·기록은 Firestore에 200개씩 묶어 올림 (store.packs)
//   wishes     : 도서관 빌릴 책 { id, profileId, title, authors, publisher, isbn, lang, note, status:'want'|'borrowed'|'done',
//                borrowedAt, dueAt(반납 예정일), doneAt, way:'direct'|'inter'(직접 대출/상호대차),
//                areas[](찾은 지역), libs:[{ code, name, area, call, room, home }](소장 도서관), libCode, libName, callNo, room(고른 도서관) }
//   challenges : 독서 챌린지 { name, unit:'day'|'week'|'month'|'quarter'|'custom', start, end,
//                              metric:'books'|'pages', target, type:'all'|'ko'|'en'|'listen', profileIds[],
//                              shelf·steps[](우리집 책 챌린지와 고른 단계), shelfAll(읽은 책까지 모두),
//                              reward(달성 보상), rewardFrom, claims:[{ id, pid, key(기간 시작일), date, text }] }

const CFG = window.APP_CONFIG || {};
const HAS_FB = !!(CFG.firebase && CFG.firebase.apiKey);
const FB_VER = '10.12.2';
const LIB = {
  xlsx: 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js',
  pdf: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
  pdfWorker: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',
  zxing: 'https://cdn.jsdelivr.net/npm/@zxing/library@0.21.3/umd/index.min.js'
};

/* ---------- helpers ---------- */
const $ = s => document.querySelector(s);
const $$ = s => [...document.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const pad = n => String(n).padStart(2, '0');
const ymd = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const parseYmd = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const addDays = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
const today = () => ymd(new Date());
const WD = ['일', '월', '화', '수', '목', '금', '토'];
const fmtDate = s => { const d = parseYmd(s); return `${d.getMonth() + 1}월 ${d.getDate()}일 (${WD[d.getDay()]})`; };
const fmtShort = s => { const d = parseYmd(s); return `${d.getMonth() + 1}/${d.getDate()}`; };
// 읽은 날짜를 모르는 지난 기록. 진짜 날짜 모양이라 예전 버전 앱에서도 열리고, 기간 통계·챌린지에는 들어가지 않음
const NODATE = '2000-01-01';
// 기록의 날짜 표시: 올해가 아니면 연도까지
const fmtRec = (s, short = false) => s === NODATE ? '날짜 모름' : s.slice(0, 4) === today().slice(0, 4) ? (short ? fmtShort(s) : fmtDate(s)) : short ? s.split('-').map(Number).join('.') : `${s.slice(0, 4)}년 ${fmtDate(s)}`;
const daysBetween = (a, b) => Math.round((parseYmd(b) - parseYmd(a)) / 864e5);
const daysSince = s => daysBetween(s, today());
const hue = s => [...String(s)].reduce((a, c) => (a * 31 + c.charCodeAt(0)) % 360, 7);
const num = v => { const n = parseInt(v, 10); return Number.isFinite(n) && n > 0 ? n : null; };
const COLORS = ['#d9402b', '#2f6fde', '#16946a', '#b4499c', '#e08a00', '#5b5bd6', '#0f8b8d', '#8a5a2b'];

const detectLang = t => /[ㄱ-ㅎㅏ-ㅣ가-힣]/.test(t || '') ? 'ko' : 'en';
const bookLang = b => b?.lang || detectLang(b?.title);
const norm = s => String(s || '').toLowerCase().replace(/[\s\p{P}\p{S}]/gu, '');
const kindOf = r => r.kind === 'listen' ? 'listen' : 'read';
const isDone = r => r.status !== 'reading';
// 이 기록으로 읽은 쪽수
function pagesOf(r) {
  if (r.whole || (r.status == null && r.pages == null && r.toPage == null)) return +(state.books.get(r.bookId)?.pages) || 0;
  return +r.pages || 0;
}
const isVideo = r => r.kind === 'video';
const isBookDone = r => !isVideo(r) && isDone(r);
const minutesOf = r => +r.minutes || 0; // 책 기록은 시간을 적지 않았으면 0
const typeOf = r => isVideo(r) ? 'video' : bookLang(state.books.get(r.bookId)) === 'ko' ? 'ko' : (kindOf(r) === 'listen' ? 'listen' : 'en');
const TYPES = {
  ko: { label: '한글책', color: 'var(--red)' },
  en: { label: '영어책', color: 'var(--blue)' },
  listen: { label: '집중듣기', color: 'var(--sun)' },
  video: { label: '영어영상', color: 'var(--violet)' }
};
const TYPE_ORDER = ['ko', 'en', 'listen', 'video'];
const tagCls = ty => ({ ko: 'ko', en: 'en', listen: 'ls', video: 'vd' }[ty]);
// 시간 표시
const fmtMin = m => { m = Math.round(+m || 0); const h = Math.floor(m / 60), mm = m % 60; return h ? `${h}시간${mm ? ' ' + mm + '분' : ''}` : `${mm}분`; };
const fmtMinShort = m => { m = Math.round(+m || 0); return m >= 60 ? `${Math.floor(m / 60)}<em>시간</em>${m % 60 ? ` ${m % 60}<em>분</em>` : ''}` : `${m}<em>분</em>`; };
// 별점 (책은 가족별 book.ratings[profileId], 영상은 기록마다 rating)
const ratingOf = (b, pid) => +(b?.ratings?.[pid]) || 0;
const starsMini = n => n ? `<span class="rate" aria-label="별점 ${n}점">${'★'.repeat(n)}<span>${'★'.repeat(5 - n)}</span></span>` : '';
function starInput(id, v) {
  v = +v || 0;
  return `<div class="stars" data-for="${id}">${[1, 2, 3, 4, 5].map(n => `<button type="button" data-act="star" data-n="${n}" class="${n <= v ? 'on' : ''}" aria-label="${n}점">★</button>`).join('')}
    <input type="hidden" id="${id}" value="${v || ''}"><span class="snum">${v ? v + '점' : '선택 안 함'}</span></div>`;
}
const LANG_LABEL = { ko: '한글책', en: '영어책' };
const METRIC = { books: { label: '권수', short: '권수', unit: '권' }, pages: { label: '쪽수', short: '쪽수', unit: '쪽' }, minutes: { label: '시간', short: '시간', unit: '분' }, reads: { label: '기록 횟수', short: '횟수', unit: '회' } };
const valueOf = (r, m) => m === 'minutes' ? minutesOf(r) : isVideo(r) ? (m === 'reads' ? 1 : 0) : m === 'pages' ? pagesOf(r) : m === 'books' ? (isDone(r) ? 1 : 0) : 1;
const fmtVal = (v, m) => m === 'minutes' ? fmtMin(v) : v.toLocaleString() + METRIC[m].unit;
const bookSub = b => [b?.authors, b?.publisher].filter(Boolean).join(' · ');
// 영어책 레벨: AR 지수(0.0~13.9)
const normAR = v => { const n = parseFloat(String(v ?? '').replace(/^\s*ar\s*/i, '')); return Number.isFinite(n) && n >= 0 && n < 20 ? Math.round(n * 10) / 10 : null; };
const audioTag = b => bookLang(b) !== 'en' ? '' : (b?.audio ? '<span class="tag au">음원 있음</span>' : (b?.owned ? '<span class="tag au no">음원 없음</span>' : ''));
// 렉사일 지수: 숫자로 저장 (470L → 470, 초보 단계 BR100L → -100)
const normLex = v => { const m = String(v ?? '').trim().match(/^(br)?\s*(\d{1,4})\s*l?$/i); return !m || +m[2] > 2000 ? null : m[1] ? -m[2] : +m[2]; };
const fmtLex = n => n == null || n === '' ? '' : n < 0 ? `BR${-n}L` : `${n}L`;
const lvTags = b => stepTag(b) + (bookLang(b) !== 'en' ? '' : `${b?.lex != null ? `<span class="tag lv lx">렉사일 ${esc(fmtLex(b.lex))}</span>` : ''}${b?.ar != null && b.ar !== '' ? `<span class="tag lv">AR ${b.arEst ? '약 ' : ''}${esc(b.ar)}</span>` : ''}${audioTag(b)}`);
// 우리집 단계: 가족이 직접 정하는 이름 (books.step). 숫자만 적으면 '3' → '3단계'
const normStep = v => { const s = String(v ?? '').trim().replace(/\s+/g, ' ').slice(0, 20); return /^\d+(\.\d+)?(\s?단계)?$/.test(s) ? s.replace(/\s?단계$/, '') + '단계' : s; };
const stepTag = b => b?.step ? `<span class="tag stp">${esc(b.step)}</span>` : '';
const bySteps = (a, b) => !a - !b || String(a || '').localeCompare(String(b || ''), 'ko', { numeric: true }); // 단계 없는 책은 맨 뒤
// 시리즈 이름 (books.series). 책 화면·목록에 함께 보여 주고, 책장에서 시리즈별로 묶을 수 있음
const normSeries = v => String(v ?? '').trim().replace(/\s+/g, ' ').slice(0, 60);
const seriesNames = () => [...new Set([...state.books.values()].map(b => b.series).filter(Boolean))].sort(bySteps);
const byTitle = (a, b) => a.title.localeCompare(b.title, 'ko', { numeric: true }) || (a.authors || '').localeCompare(b.authors || '', 'ko');
const stepNames = () => [...new Set([...state.books.values()].map(b => b.step).filter(Boolean))].sort(bySteps);
const yes = v => /^(y|yes|o|○|◯|●|〇|ㅇ|ｏ|⭕️?|v|✓|✔|있음|있어요|보유|유|true|1|cd|mp3)$/i.test(String(v ?? '').trim());

const LS = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { } },
  del(k) { try { localStorage.removeItem(k); } catch { } }
};

function toast(msg) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('on');
  clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove('on'), 2800);
}
function loadScript(src) {
  return new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = no; document.head.appendChild(s); });
}

/* ---------- 새 버전 확인 ---------- */
const APP_VER = '4.17';
const BUILD = 'bookfoot-v21'; // sw.js의 V와 똑같이 맞춰요
const CHECK_GAP = 60e3; // 너무 자주 묻지 않게 1분에 한 번까지만
let checkedAt = Date.now();
async function checkUpdate() {
  if (document.hidden || Date.now() - checkedAt < CHECK_GAP) return;
  checkedAt = Date.now();
  try { await (await navigator.serviceWorker.getRegistration())?.update(); } catch { } // 오프라인이면 다음에 다시
}
// 새 버전이 준비되면 화면을 멋대로 바꾸지 않고 알림 띠만 보여 줘요. (입력하던 내용이 사라지지 않게)
function onNewWorker() {
  const sw = navigator.serviceWorker.controller; if (!sw) return;
  const ch = new MessageChannel();
  ch.port1.onmessage = e => { if (e.data !== BUILD) showUpdateBar(); };
  sw.postMessage({ type: 'ver' }, [ch.port2]);
}
function showUpdateBar() {
  if ($('#updateBar')) return;
  const b = document.createElement('div');
  b.id = 'updateBar'; b.className = 'updbar'; b.setAttribute('role', 'status');
  b.innerHTML = '<span>새 버전이 나왔어요</span><button data-act="reload">새로고침</button>';
  document.body.append(b);
}

/* ---------- state ---------- */
const COLS = ['profiles', 'books', 'reads', 'wishes', 'challenges'];
const state = {
  profiles: new Map(), books: new Map(), reads: new Map(), wishes: new Map(), challenges: new Map(),
  current: LS.get('bf-current', null),
  view: 'home', query: '', homeMode: 'dates', homeType: 'all', homeLimit: 60,
  cal: { month: today().slice(0, 7), sel: today() }, presetDate: null,
  lib: { tab: 'shelf', wtab: 'want', lang: 'ko', q: '', filter: 'all', audio: 'all', step: 'all', who: '', sort: LS.get('bf-libsort', 'title'), limit: 100 },
  stats: { tab: 'stats', period: 'month', anchor: today(), who: null, type: 'all', metric: 'books', chart: LS.get('bf-chart', 'bar'), gotWho: 'all' },
  mode: 'local', loaded: true, sync: '',
};

const profilesSorted = () => [...state.profiles.values()].sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
const cur = () => state.profiles.get(state.current);
function ensureCurrent() {
  if (!state.profiles.has(state.current)) {
    const p = profilesSorted()[0];
    state.current = p ? p.id : null;
    LS.set('bf-current', state.current);
  }
}
const readsOf = pid => [...state.reads.values()].filter(r => r.profileId === pid);
const byDate = (a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : (a.createdAt || 0) - (b.createdAt || 0);

/* ---------- 책 찾기 (같은 제목 구분) ---------- */
const isbnsOf = b => [b.isbn, ...(b.isbns || [])].filter(Boolean);
const findByIsbn = isbn => isbn ? (state.books.get(isbn) || [...state.books.values()].find(b => isbnsOf(b).includes(isbn))) : null;
// 책에 ISBN을 더함. 이미 다른 ISBN이 있으면(다른 판) isbns에 넣어 어느 바코드를 찍어도 이 책이 열리게 함
const withIsbn = (b, isbn) => !isbn || isbnsOf(b).includes(isbn) ? {} : b.isbn ? { isbns: [...(b.isbns || []), isbn] } : { isbn };
const titleMatches = (title, lang) => { const n = norm(title); return n ? [...state.books.values()].filter(b => norm(b.title) === n && (!lang || bookLang(b) === lang)) : []; };
// 저자·출판사가 비어 있으면 같은 책일 수 있다고 봄. 둘 다 적혀 있는데 다르면 다른 책.
const looseSame = (b, a, p) => (!a || !b.authors || norm(b.authors) === norm(a)) && (!p || !b.publisher || norm(b.publisher) === norm(p));
const exactSame = (b, a, p) => norm(b.authors) === norm(a) && norm(b.publisher) === norm(p);
function findLoose({ isbn, title, authors, publisher, lang }, onlyNoIsbn = false) {
  return (isbn && findByIsbn(isbn)) || titleMatches(title, lang).find(b => looseSame(b, authors, publisher) && (!onlyNoIsbn || !b.isbn)) || null;
}

/* ---------- 제목이 비슷한 책 ---------- */
const bitsMemo = new Map();
function titleBits(t) {
  t = String(t || ''); let o = bitsMemo.get(t); if (o) return o;
  const bare = t.toLowerCase().replace(/[(\[（［【〈<][^)\]）］】〉>]*[)\]）］】〉>]/g, ' '); // 괄호 안(양장본 등)은 뺌
  const cut = bare.search(/\s*:|\s[-–—=/]\s/), n = norm(bare) || norm(t), head = cut > 0 ? norm(bare.slice(0, cut)) : n;
  const grams = new Set(); for (let i = 0; i < n.length - 1; i++) grams.add(n.slice(i, i + 2));
  o = { full: norm(t), bare: n, head, grams, words: ` ${bare.replace(/[\p{P}\p{S}\s]+/gu, ' ').trim()} `, nums: (t.match(/\d+/g) || []).map(Number) };
  if (bitsMemo.size > 8000) bitsMemo.clear();
  bitsMemo.set(t, o); return o;
}
// 0~1. 0.7 이상이면 같은 책일 가능성이 높다고 봄
function titleScore(x, y) {
  const a = titleBits(x), b = titleBits(y);
  if (!a.full || !b.full) return 0;
  if (a.full === b.full) return 1;
  if (!a.nums.every(n => b.nums.includes(n)) && !b.nums.every(n => a.nums.includes(n))) return 0; // 1권과 2권은 다른 책
  if (a.bare === b.bare) return .95;
  if (a.head === b.head && (a.head === a.bare || b.head === b.bare)) return .9; // 한쪽에만 부제가 있음
  const [s, l] = a.bare.length < b.bare.length ? [a, b] : [b, a], ko = /[가-힣]/.test(s.bare);
  if (l.words.includes(s.words) || (ko && s.bare.length >= 3 && l.bare.includes(s.bare)))
    return s.bare.length >= (ko ? 4 : 8) || s.bare.length / l.bare.length >= .5 ? .8 : .5;
  let hit = 0; for (const g of s.grams) if (l.grams.has(g)) hit++;
  const dice = 2 * hit / (s.grams.size + l.grams.size || 1);
  return dice >= .6 ? Math.min(.85, dice) * .8 : 0;
}
const authorWords = a => String(a || '').toLowerCase().split(/[\s,;·/]+/).map(norm).filter(w => w.length > 1);
// [{ b, score }] 비슷한 순서. 제목이 똑같은 책도 들어 있음
function similarBooks({ title, authors, lang }, ok = () => true, limit = 5) {
  if (norm(title).length < 2) return [];
  const out = [], aw = authorWords(authors);
  for (const b of state.books.values()) {
    if (!ok(b)) continue;
    let score = titleScore(title, b.title);
    if (b.series && norm(b.series + b.title) === norm(title)) score = Math.max(score, .95);
    if (!score || (score < 1 && lang && bookLang(b) !== lang)) continue;
    const bw = authorWords(b.authors);
    if (aw.length && bw.length) score += aw.some(w => bw.includes(w)) ? .05 : score < 1 ? -.05 : 0;
    out.push({ b, score });
  }
  return out.sort((x, y) => y.score - x.score || !!y.b.owned - !!x.b.owned || byTitle(x.b, y.b)).slice(0, limit);
}
const LIKELY = .7;
// 책장에서 직접 찾기. 띄어쓰기와 문장부호는 무시하고, 적은 낱말이 모두 들어 있는 책
function searchBooks(q, skip) {
  const ws = q.split(/\s+/).map(norm).filter(Boolean); if (!ws.length) return [];
  return [...state.books.values()].filter(b => { if (b.id === skip) return false; const t = [b.title, b.series, b.authors, b.publisher, b.step, ...isbnsOf(b)].map(norm).join('|'); return ws.every(w => t.includes(w)) || t.includes(norm(q)); })
    .sort((a, b) => !!b.owned - !!a.owned || byTitle(a, b));
}
const bookLine = b => esc([b.series, bookSub(b) || '저자·출판사 미입력', b.step, b.pages ? b.pages + '쪽' : ''].filter(Boolean).join(' · ')) + (b.owned ? '<em>우리집 책장</em>' : '');
const pickList = (list, act) => `<ul class="picks">${list.map(b => `<li><button type="button" data-act="${act}" data-id="${esc(b.id)}">${cover(b)}<span><b>${esc(b.title)}</b><small>${bookLine(b)}</small></span></button></li>`).join('')}</ul>`;
function searchHtml(q, act, skip) {
  const list = searchBooks(q, skip);
  return !norm(q) ? '' : !list.length ? '<p class="note">찾는 책이 없어요. 제목의 일부만 적어 보세요.</p>'
    : pickList(list.slice(0, 30), act) + (list.length > 30 ? `<p class="note">${list.length - 30}권이 더 있어요. 제목을 더 적어 주세요.</p>` : '');
}

/* ---------- 진행 상황 (읽는 중 / 듣는 중) ---------- */
// upto: 이 기록보다 앞선 것만 봄 (기록을 고칠 때)
function progressOf(bookId, profileId, kind, upto = null) {
  const rs = [...state.reads.values()].filter(r => r.bookId === bookId && r.profileId === profileId && kindOf(r) === kind && (!upto || (r.id !== upto.id && byDate(r, upto) < 0))).sort(byDate);
  const last = rs[rs.length - 1];
  if (!last || isDone(last)) return null;
  return { lastPage: +last.toPage || 0, date: last.date };
}
function inProgressList(pid) {
  const last = {};
  for (const r of [...state.reads.values()].filter(r => r.profileId === pid).sort(byDate)) last[r.bookId + '|' + kindOf(r)] = r;
  return Object.values(last).filter(r => !isDone(r) && state.books.has(r.bookId)).sort((a, b) => -byDate(a, b));
}

/* ---------- storage ---------- */
const store = {
  db: null, fs: null, family: null,
  // 한꺼번에 많이 넣은 책·기록은 가족 저장소에 200개씩 한 문서(묶음)로 올림: { id, pack:true, r:{ [id]: 책이나 기록 } }
  // Firestore는 앱을 열 때 받는 문서 수로 하루 무료 한도를 세기 때문. 화면(state)에서는 묶음을 풀어서 하나씩 다룸
  packs: {}, solo: {}, // 모음마다 { id → 묶음 id }, 따로 올라간 문서의 id들
  loadLocal() {
    const d = LS.get('bf-data', {});
    for (const c of COLS) state[c] = new Map((d[c] || []).map(o => [o.id, o]));
  },
  saveLocal() {
    clearTimeout(this.t);
    this.t = setTimeout(() => {
      const d = {}; for (const c of COLS) d[c] = [...state[c].values()];
      LS.set('bf-data', d);
    }, 0);
  },
  put(col, obj) {
    obj.updatedAt = Date.now();
    state[col].set(obj.id, obj);
    if (this.db) {
      if (this.packOf(col, obj.id)) { this.batch([['put', col, obj]]); return; }
      const clean = JSON.parse(JSON.stringify(obj));
      this.fs.setDoc(this.fs.doc(this.db, 'families', this.family, col, obj.id), clean)
        .catch(e => toast('저장 실패: ' + (e.code || e.message)));
    } else this.saveLocal();
  },
  del(col, id) {
    state[col].delete(id);
    if (this.db) {
      if (this.packs[col]?.has(id)) { this.batch([['del', col, id]]); return; }
      this.fs.deleteDoc(this.fs.doc(this.db, 'families', this.family, col, id))
        .catch(e => toast('삭제 실패: ' + (e.code || e.message)));
    } else this.saveLocal();
  },
  packOf(col, id) { return this.solo[col]?.has(id) ? null : this.packs[col]?.get(id); },
  // 받은 문서들을 책·기록으로 풀기. 같은 id가 묶음과 따로 올라간 문서에 모두 있으면 따로 올라간 것을 씀
  unpack(col, docs) {
    const out = new Map(), packs = this.packs[col] = new Map(), solo = this.solo[col] = new Set();
    for (const [pid, d] of docs) if (d.pack) for (const [id, o] of Object.entries(d.r || {})) { out.set(id, o); packs.set(id, pid); }
    for (const [id, d] of docs) if (!d.pack) { out.set(id, d); solo.add(id); }
    return out;
  },
  // 여러 개를 한꺼번에 저장. 인터넷이 끊겨도 일부만 저장되는 일이 없게 함. ops: [['put', 모음, 객체] | ['del', 모음, id]] (지우기는 맨 뒤에)
  // pack: 새로 생기는 책·기록이 많으면 묶음으로 올림
  batch(ops, pack = false) {
    const at = Date.now(), fresh = { books: [], reads: [] };
    for (const [op, col, x] of ops) if (op === 'del') state[col].delete(x); else { if (fresh[col] && !state[col].has(x.id)) fresh[col].push(x); x.updatedAt = at; state[col].set(x.id, x); }
    if (!this.db) { this.saveLocal(); return; }
    const { fs } = this, ref = (col, id) => fs.doc(this.db, 'families', this.family, col, id), json = x => JSON.parse(JSON.stringify(x));
    const jobs = [], tail = [], edits = new Map(), packed = new Set();
    if (pack) for (const col of ['books', 'reads']) if (fresh[col].length >= 30) for (let i = 0; i < fresh[col].length; i += 200) {
      const id = 'pack-' + uid(), part = fresh[col].slice(i, i + 200);
      for (const x of part) { packed.add(x); (this.packs[col] ||= new Map()).set(x.id, id); }
      // date·title 같은 빈 값은 묶음을 모르는 예전 버전 앱이 멈추지 않게 넣어 둠
      jobs.push(w => w.set(ref(col, id), { id, pack: true, r: Object.fromEntries(part.map(x => [x.id, json(x)])), ...(col === 'reads' ? { bookId: '', profileId: '', date: NODATE, kind: 'read', status: 'reading' } : { title: '', owned: false }) }));
    }
    const edit = (col, id, v) => { const pid = this.packs[col].get(id), k = col + '/' + pid; if (!edits.has(k)) edits.set(k, { col, pid, list: [] }); edits.get(k).list.push(new fs.FieldPath('r', id), v); };
    for (const [op, col, x] of ops) {
      if (op === 'put') { if (packed.has(x)) continue; if (this.packOf(col, x.id)) edit(col, x.id, json(x)); else jobs.push(w => w.set(ref(col, x.id), json(x))); }
      else { if (this.packs[col]?.has(x)) { edit(col, x, fs.deleteField()); if (!this.solo[col]?.has(x)) continue; } tail.push(w => w.delete(ref(col, x))); }
    }
    const all = [...jobs, ...[...edits.values()].map(({ col, pid, list }) => w => w.update(ref(col, pid), ...list)), ...tail];
    for (let i = 0; i < all.length; i += 400) { // Firestore는 한 번에 500개까지
      const wb = fs.writeBatch(this.db);
      for (const f of all.slice(i, i + 400)) f(wb);
      wb.commit().catch(e => toast('저장 실패: ' + (e.code || e.message)));
    }
  }
};
// 다른 폰이 합치기 전의 책에 남긴 기록이 뒤늦게 올라와도, 합친 책의 기록으로 보이게 함
function relink() {
  const to = new Map(); for (const b of state.books.values()) for (const id of b.mergedIds || []) if (!state.books.has(id)) to.set(id, b.id);
  if (to.size) for (const r of state.reads.values()) if (to.has(r.bookId)) r.bookId = to.get(r.bookId);
}

async function connectCloud(family, { upload = false } = {}) {
  state.mode = 'cloud'; state.loaded = false; setSync('connecting');
  const base = `https://www.gstatic.com/firebasejs/${FB_VER}/`;
  const [appM, authM, fsM] = await Promise.all([
    import(base + 'firebase-app.js'), import(base + 'firebase-auth.js'), import(base + 'firebase-firestore.js')
  ]);
  const app = appM.getApps().length ? appM.getApp() : appM.initializeApp(CFG.firebase);
  let db;
  try { db = fsM.initializeFirestore(app, { localCache: fsM.persistentLocalCache({ tabManager: fsM.persistentMultipleTabManager() }) }); }
  catch { db = fsM.getFirestore(app); }
  const auth = authM.getAuth(app);
  await auth.authStateReady();
  if (!auth.currentUser) await authM.signInAnonymously(auth);

  store.db = db; store.fs = fsM; store.family = family;

  if (upload) {
    const local = LS.get('bf-data', {});
    const jobs = [];
    for (const c of COLS) for (const o of (local[c] || []))
      jobs.push(fsM.setDoc(fsM.doc(db, 'families', family, c, o.id), JSON.parse(JSON.stringify(o)), { merge: true }));
    await Promise.all(jobs);
    if (jobs.length) LS.set('bf-data-backup', local);
    LS.del('bf-data');
  }

  const got = new Set(), live = new Set(); // live: 서버에서 끝까지 받은 모음
  for (const col of COLS) {
    fsM.onSnapshot(fsM.collection(db, 'families', family, col), { includeMetadataChanges: true }, snap => {
      state[col] = store.unpack(col, snap.docs.map(d => [d.id, d.data()]));
      if (col === 'books' || col === 'reads') relink();
      got.add(col); live[snap.metadata.fromCache ? 'delete' : 'add'](col);
      if (got.size === COLS.length) state.loaded = true;
      if (['profiles', 'books', 'reads'].every(c => live.has(c))) splitPages();
      ensureCurrent();
      setSync(snap.metadata.fromCache ? 'offline' : 'online');
      render();
    }, err => { setSync('error'); toast('동기화 오류: ' + err.code); });
  }
}

function setSync(s) {
  state.sync = s;
  const m = { connecting: '연결 중…', online: '● 동기화됨', offline: '○ 오프라인', error: '⚠ 동기화 오류' };
  $('#syncDot').textContent = state.mode === 'cloud' ? (m[s] || '') : '';
}

function genCode() {
  const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const r = crypto.getRandomValues(new Uint8Array(12));
  return [...r].map(x => A[x % A.length]).join('');
}
const normCode = s => String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
const fmtCode = c => c.replace(/(.{4})(?=.)/g, '$1-');

/* ---------- ISBN & book lookup ---------- */
function isIsbn13(c) {
  if (!/^97[89]\d{10}$/.test(c)) return false;
  let s = 0; for (let i = 0; i < 12; i++) s += +c[i] * (i % 2 ? 3 : 1);
  return (10 - s % 10) % 10 === +c[12];
}
function toIsbn13(raw) {
  const s = String(raw || '').toUpperCase().replace(/[^0-9X]/g, '');
  if (s.length === 13) return isIsbn13(s) ? s : null;
  if (s.length === 10) {
    const b = '978' + s.slice(0, 9);
    let t = 0; for (let i = 0; i < 12; i++) t += +b[i] * (i % 2 ? 3 : 1);
    return b + ((10 - t % 10) % 10);
  }
  return null;
}

// 렉사일(Lexile) 지수 → AR 지수 환산표. 25L부터 25씩 올라가요. 환산값이라 실제 AR과 조금 다를 수 있어요(추정).
const LEX_AR = [1.1, 1.1, 1.2, 1.2, 1.3, 1.3, 1.4, 1.5, 1.6, 1.6, 1.7, 1.8, 1.9, 2.0, 2.1, 2.2, 2.3, 2.5, 2.6, 2.7, 2.9, 3.0, 3.2, 3.3, 3.5, 3.7,
  3.9, 4.1, 4.3, 4.5, 4.7, 5.0, 5.2, 5.5, 5.8, 6.0, 6.4, 6.7, 7.0, 7.4, 7.8, 8.2, 8.6, 9.0, 9.5, 10.0, 10.5, 11.0, 11.6, 12.2, 12.8, 13.5];
const lexToAR = n => n > 0 && n <= 1300 ? LEX_AR[Math.max(0, Math.round(n / 25) - 1)] : null;
// 한 책에 값이 여러 개면 가운데 값
function lexOf(v) {
  const a = [].concat(v ?? []).map(x => parseInt(x, 10)).filter(n => n > 0 && n <= 2000).sort((x, y) => x - y);
  return a.length ? a[a.length >> 1] : null;
}
// Open Library: 키 없이 쓰는 공개 책 정보. 영어책 제목·저자·쪽수와 렉사일 지수를 받아요.
async function openLib(q) {
  const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 8000);
  try {
    const r = await fetch('https://openlibrary.org/search.json?' + new URLSearchParams({
      q, limit: 10, fields: 'title,subtitle,author_name,number_of_pages_median,cover_i,lexile,editions,editions.title,editions.publisher,editions.publish_date'
    }), { signal: ctl.signal });
    if (!r.ok) throw new Error('서버 응답 ' + r.status);
    return (await r.json()).docs || [];
  } finally { clearTimeout(t); }
}
const isKoIsbn = i => /^(97889|97911)/.test(i || '');
async function openLibIsbn(isbn) {
  const d = (await openLib('isbn:' + isbn))[0]; if (!d) return null;
  const e = d.editions?.docs?.[0] || {};
  return {
    title: e.title || d.title, authors: (d.author_name || []).slice(0, 3).join(', '), publisher: [].concat(e.publisher || [])[0] || '',
    cover: d.cover_i ? `https://covers.openlibrary.org/b/id/${d.cover_i}-M.jpg` : '', pubdate: [].concat(e.publish_date || [])[0] || '',
    pages: d.number_of_pages_median || null, lex: lexOf(d.lexile)
  };
}
// 렉사일 찾기: ISBN으로 먼저, 없으면 제목과 저자로
async function findLex(isbn, title, authors) {
  if (isbn) { const b = await openLibIsbn(isbn); if (b?.lex != null) return b.lex; }
  const norm = x => String(x || '').toLowerCase().replace(/\([^)]*\)/g, '').replace(/[^a-z0-9]/g, '');
  const clean = x => x.replace(/\([^)]*\)/g, ' ').replace(/[^\p{L}\p{N}' ]/gu, ' ').trim();
  const t = clean(title || ''), a = clean((authors || '').split(/[,;·]/)[0]);
  if (!t) return null;
  // 제목이 같은 다른 책일 수 있어서 저자를 알 때만 제목으로 찾아요
  if (!a) return null;
  const hit = (await openLib(`title:"${t}" author:"${a}"`)).find(d => norm(d.title) === norm(title) && lexOf(d.lexile) != null);
  return hit ? lexOf(hit.lexile) : null;
}

async function lookupIsbn(isbn) {
  let out = null;
  const olP = isKoIsbn(isbn) ? null : openLibIsbn(isbn).catch(() => null);
  if (CFG.kakaoRestKey) {
    try {
      const r = await fetch(`https://dapi.kakao.com/v3/search/book?target=isbn&query=${isbn}`,
        { headers: { Authorization: 'KakaoAK ' + CFG.kakaoRestKey } });
      if (r.ok) {
        const d = (await r.json()).documents?.[0];
        if (d) out = { title: d.title, authors: (d.authors || []).join(', '), publisher: d.publisher || '', cover: d.thumbnail || '', pubdate: (d.datetime || '').slice(0, 10), pages: null };
      }
    } catch { }
  }
  try {
    const r = await fetch(`https://www.googleapis.com/books/v1/volumes?q=isbn:${isbn}`);
    if (r.ok) {
      const v = (await r.json()).items?.[0]?.volumeInfo;
      if (v) {
        const g = {
          title: v.title + (v.subtitle ? ' : ' + v.subtitle : ''), authors: (v.authors || []).join(', '), publisher: v.publisher || '',
          cover: (v.imageLinks?.thumbnail || '').replace(/^http:/, 'https:'), pubdate: v.publishedDate || '', pages: v.pageCount || null
        };
        if (out) out.pages = g.pages; else out = g;
      }
    }
  } catch { }
  const ol = await olP;
  if (ol) {
    if (!out) out = ol;
    else for (const k of ['authors', 'publisher', 'cover', 'pubdate', 'pages']) out[k] = out[k] || ol[k];
    out.lex = ol.lex;
  }
  return out;
}

/* ---------- small renderers ---------- */
function cover(b, cls = 'cv') {
  if (b?.cover) return `<img class="${cls}" src="${esc(b.cover)}" alt="" loading="lazy" referrerpolicy="no-referrer">`;
  const t = (b?.title || '?').trim().charAt(0) || '?';
  return `<div class="${cls} ph" style="--h:${hue(b?.title || '')}">${esc(t)}</div>`;
}
const avatar = p => `<span class="av" style="--pc:${esc(p.color)}">${esc((p.name || '?').charAt(0))}</span>`;
const profileOptions = sel => profilesSorted().map(p => `<option value="${esc(p.id)}"${p.id === sel ? ' selected' : ''}>${esc(p.name)}</option>`).join('');
const langTag = l => `<span class="tag ${l}">${l === 'en' ? '영어' : '한글'}</span>`;
function radios(name, opts, sel) {
  return `<div class="rseg">${opts.map(([v, l]) => `<label><input type="radio" name="${name}" value="${v}"${v === sel ? ' checked' : ''}><span data-for="${name}-${v}">${l}</span></label>`).join('')}</div>`;
}
const radioVal = name => document.querySelector(`[name=${name}]:checked`)?.value;
function setRadio(name, v) { const r = document.querySelector(`[name=${name}][value="${v}"]`); if (r) { r.checked = true; r.dispatchEvent(new Event('change', { bubbles: true })); } }
function chips(act, list, sel) {
  return `<div class="chips">${list.map(([v, l, dot]) => `<button data-act="${act}" data-v="${esc(v)}" class="${sel === v ? 'on' : ''}">${dot ? `<span class="dot" style="background:${esc(dot)}"></span>` : ''}${esc(l)}</button>`).join('')}</div>`;
}
const typeChips = (act, sel) => chips(act, [['all', '전체'], ...TYPE_ORDER.map(k => [k, TYPES[k].label, TYPES[k].color])], sel);
const takePreset = () => { const d = state.presetDate || today(); state.presetDate = null; return d; };
function recLabel(r) {
  if (isVideo(r)) return minutesOf(r) ? fmtMin(r.minutes) : '시간 모름';
  const verbIng = kindOf(r) === 'listen' ? '듣는 중' : '읽는 중';
  const range = r.fromPage && r.toPage ? `${r.fromPage}~${r.toPage}쪽` : '';
  const min = minutesOf(r) ? ' · ' + fmtMin(r.minutes) : '';
  if (!isDone(r)) return `${verbIng}${range ? ' · ' + range : ''}${min}`;
  return `완료${range ? ' · ' + range : (pagesOf(r) ? ' · ' + pagesOf(r) + '쪽' : '')}${min}`;
}

/* ---------- render ---------- */
const VIEWS = ['home', 'library', 'stats', 'settings'];
function render() {
  const p = cur();
  $('#profileBtn').innerHTML = p ? `${avatar(p)}<span>${esc(p.name)}</span>` : '';
  $$('.tabs [data-view]').forEach(b => b.classList.toggle('on', b.dataset.view === state.view));
  for (const v of VIEWS) $('#view-' + v).hidden = state.view !== v;
  const fid = document.activeElement?.id;
  const loading = state.mode === 'cloud' && !state.loaded;
  if (loading) $('#view-' + state.view).innerHTML = '<p class="empty">가족 기록을 불러오는 중…</p>';
  else if (state.view === 'home') renderHome();
  else if (state.view === 'library') renderLibrary();
  else if (state.view === 'stats') renderStatsView();
  else renderSettings();
  if (fid === 'q' || fid === 'lq') { const q = $('#' + fid); if (q) { q.focus(); q.setSelectionRange(q.value.length, q.value.length); } }
  if (sheetRefresh && !$('#sheet').hidden) sheetRefresh();
  syncDue();
}

/* ---------- home (기록) ---------- */
function renderHome() {
  const el = $('#view-home');
  const p = cur();
  if (!p) { el.innerHTML = onboardingHtml(); return; }
  const mine = readsOf(p.id);
  const t = today();
  const month = mine.filter(r => r.date.startsWith(t.slice(0, 7)));
  const mBooks = month.filter(isBookDone).length, mPages = month.reduce((s, r) => s + pagesOf(r), 0);
  const mMin = month.reduce((s, r) => s + minutesOf(r), 0);
  const by = { ko: 0, en: 0, listen: 0, video: 0 }; for (const r of month) if (isDone(r)) by[typeOf(r)]++;
  const ing = inProgressList(p.id);
  const chs = activeChallenges().filter(c => c.profileIds.includes(p.id)).slice(0, 3);
  const rws = homeRewards(p), dues = homeDue();
  el.innerHTML = `
    <div class="hero" style="--pc:${esc(p.color)}">
      <div><small>${esc(p.name)}의 이번 달 완료</small><strong>${mBooks}<em>권</em></strong></div>
      <div class="hs"><b>${mPages.toLocaleString()}</b><span>이번 달 쪽수</span></div>
      <div class="hs"><b>${fmtMinShort(mMin)}</b><span>이번 달 시간</span></div>
      <div class="split">${TYPE_ORDER.map(k => `<span><i style="background:${k === 'ko' ? '#fff' : TYPES[k].color}"></i>${TYPES[k].label} <b>${by[k]}${k === 'video' ? '회' : '권'}</b></span>`).join('')}</div>
    </div>
    ${dues ? `<div class="minich">${dues}</div>` : ''}
    ${chs.length ? `<div class="minich">${chs.map(c => miniChallenge(c, p.id)).join('')}</div>` : ''}
    ${rws.length ? `<div class="minich">${rws.map(miniReward).join('')}</div>` : ''}
    ${ing.length ? `<h3>읽는 중 · 듣는 중</h3><div class="ing">${ing.map(r => {
    const b = state.books.get(r.bookId); const k = kindOf(r); const tot = +b.pages || 0; const pct = tot ? Math.min(100, Math.round(r.toPage / tot * 100)) : 0;
    return `<button class="ingcard" data-act="book" data-id="${esc(b.id)}" data-kind="${k}">${cover(b)}
        <span class="meta"><b>${esc(b.title)}</b><small>${k === 'listen' ? '<span class="tag ls">집중듣기</span>' : ''}${esc(r.toPage || 0)}쪽까지${tot ? ` · ${pct}%` : ''}</small>
        ${tot ? `<span class="pbar"><i style="width:${pct}%"></i></span>` : ''}<small class="go">이어서 기록 ›</small></span></button>`;
  }).join('')}</div>` : ''}
    <div class="addrow">
      <button class="addline" data-act="manual">＋ 책 직접 기록</button>
      <button class="addline vd" data-act="videoAdd">＋ 영어영상 기록</button>
      <button class="addline all" data-act="rdOpen">＋ 그동안 읽은 책·영상 엑셀로 넣기</button>
    </div>
    <div class="tools">
      <input id="q" type="search" placeholder="제목, 저자, 출판사, ISBN 검색" value="${esc(state.query)}" autocomplete="off">
      <div class="seg">
        <button data-act="homeMode" data-v="dates" class="${state.homeMode === 'dates' ? 'on' : ''}">날짜별</button>
        <button data-act="homeMode" data-v="books" class="${state.homeMode === 'books' ? 'on' : ''}">책별</button>
      </div>
    </div>
    ${typeChips('homeType', state.homeType)}
    <div id="homeList"></div>`;
  renderHomeList();
}

// 기록 한 줄 (책 / 영상)
function recRow(r, ord = {}) {
  if (isVideo(r)) {
    return `<li><button class="row" data-act="video" data-id="${esc(r.id)}"><div class="cv vdcv" aria-hidden="true"><i></i></div>
      <span class="meta"><b>${esc(r.title || '영어영상')}</b>
      <small><span class="tag vd">영어영상</span>${stepTag(r)}<span class="st done">${esc(recLabel(r))}</span>${starsMini(r.rating)}</small>
      ${r.note ? `<small>${esc(r.note)}</small>` : ''}</span></button></li>`;
  }
  const b = state.books.get(r.bookId); const ty = typeOf(r);
  return `<li><button class="row" data-act="book" data-id="${esc(r.bookId)}" data-kind="${kindOf(r)}">${cover(b)}
    <span class="meta"><b>${esc(b?.title || '(삭제된 책)')}</b><small>${esc(bookSub(b))}</small>
    <small class="wrap">${ty !== 'ko' ? `<span class="tag ${tagCls(ty)}">${TYPES[ty].label}</span>${lvTags(b)}` : ''}<span class="st ${isDone(r) ? 'done' : 'ing'}">${esc(recLabel(r))}</span>${starsMini(ratingOf(b, r.profileId))}</small></span>
    ${ord[r.id] > 1 ? `<span class="badge ${ty === 'listen' ? 'ls' : 're'}">${ord[r.id]}번째</span>` : ''}</button></li>`;
}

function renderHomeList() {
  const box = $('#homeList'); const p = cur(); if (!box || !p) return;
  const q = state.query.trim().toLowerCase();
  const match = r => {
    if (state.homeType !== 'all' && typeOf(r) !== state.homeType) return false;
    if (!q) return true;
    if (isVideo(r)) return [r.title, r.note].some(v => String(v || '').toLowerCase().includes(q));
    const b = state.books.get(r.bookId) || {};
    return [b.title, b.series, b.authors, b.publisher, ...isbnsOf(b)].some(v => String(v || '').toLowerCase().includes(q));
  };
  const sorted = readsOf(p.id).sort(byDate);
  const ord = {}, cnt = {};
  for (const r of sorted) if (isBookDone(r)) { const k = r.bookId + kindOf(r); cnt[k] = (cnt[k] || 0) + 1; ord[r.id] = cnt[k]; }

  if (state.homeMode === 'books') {
    if (!sorted.length) { box.innerHTML = `<p class="empty">아직 기록이 없어요.<br>아래 <b>스캔</b> 버튼으로 책 바코드를 찍어 보세요.</p>`; return; }
    const g = {};
    for (const r of sorted) if (match(r)) {
      const key = isVideo(r) ? 'v:' + (r.title || '영어영상') : r.bookId;
      const o = (g[key] ||= { read: 0, listen: 0, pages: 0, min: 0, n: 0, last: '' });
      o.n++; if (isBookDone(r)) o[kindOf(r)]++; o.pages += pagesOf(r); o.min += minutesOf(r); o.last = r.date;
    }
    const arr = Object.entries(g).sort((a, b) => b[1].last.localeCompare(a[1].last));
    box.innerHTML = arr.length ? `<ul class="list">${arr.map(([id, v]) => {
      if (id.startsWith('v:')) return `<li><div class="row"><div class="cv vdcv" aria-hidden="true"><i></i></div>
        <span class="meta"><b>${esc(id.slice(2))}</b><small><span class="tag vd">영어영상</span>마지막 ${fmtRec(v.last)}</small></span>
        <span class="badges"><span class="badge vd">${v.n}회 · ${esc(fmtMin(v.min))}</span></span></div></li>`;
      const b = state.books.get(id);
      return `<li><button class="row" data-act="book" data-id="${esc(id)}">${cover(b)}
        <span class="meta"><b>${esc(b?.title || '(삭제된 책)')}</b><small>${langTag(bookLang(b))}${lvTags(b)}${esc(bookSub(b))}</small><small>마지막 ${fmtRec(v.last)}${v.pages ? ` · 모두 ${v.pages.toLocaleString()}쪽` : ''}${v.min ? ` · ${fmtMin(v.min)}` : ''}${starsMini(ratingOf(b, p.id))}</small></span>
        <span class="badges">${v.read ? `<span class="badge${v.read > 1 ? ' re' : ''}">${bookLang(b) === 'en' ? '읽기 ' : ''}완료 ${v.read}</span>` : ''}${v.listen ? `<span class="badge ls">듣기 완료 ${v.listen}</span>` : ''}${!v.read && !v.listen ? '<span class="badge">진행 중</span>' : ''}</span></button></li>`;
    }).join('')}</ul>` : '<p class="empty">해당하는 기록이 없어요.</p>';
    return;
  }

  // 검색어가 있으면 결과 목록
  if (q) {
    const list = sorted.slice().reverse().filter(match);
    if (!list.length) { box.innerHTML = '<p class="empty">검색 결과가 없어요.</p>'; return; }
    let html = `<p class="note">검색 결과 ${list.length}건</p>`, last = '';
    for (const r of list.slice(0, state.homeLimit)) {
      if (r.date !== last) { if (last) html += '</ul>'; html += `<h3 class="day">${fmtRec(r.date)}</h3><ul class="list">`; last = r.date; }
      html += recRow(r, ord);
    }
    html += '</ul>';
    if (list.length > state.homeLimit) html += `<button class="more" data-act="more">더 보기 (${list.length - state.homeLimit}개 남음)</button>`;
    box.innerHTML = html; return;
  }

  // 달력 + 고른 날의 기록
  const list = sorted.filter(match);
  const C = state.cal, t = today();
  const day = list.filter(r => r.date === C.sel).sort(byDate), noDay = list.filter(r => r.date === NODATE).length;
  box.innerHTML = calendarHtml(list) + `
    <div class="dayhead"><h3 class="day">${fmtDate(C.sel)}${C.sel === t ? ' · 오늘' : ''} · ${day.length}건</h3>
      <div class="dayadd"><button class="ghost sm" data-act="dayBook">＋ 책</button><button class="ghost sm" data-act="dayVideo">＋ 영상</button></div></div>
    ${day.length ? `<ul class="list">${day.map(r => recRow(r, ord)).join('')}</ul>` : '<p class="note">이 날은 기록이 없어요.</p>'}
    ${noDay ? `<button class="gotlink" data-act="homeMode" data-v="books">날짜를 모르는 기록 ${noDay}건 · 책별로 보기</button>` : ''}`;
}

function calendarHtml(list) {
  const C = state.cal; const [y, m] = C.month.split('-').map(Number);
  const lead = new Date(y, m - 1, 1).getDay(), days = new Date(y, m, 0).getDate();
  const map = {}; for (const r of list) if (r.date.startsWith(C.month)) (map[r.date] ||= new Set()).add(typeOf(r));
  const t = today();
  let cells = '';
  for (let i = 0; i < lead; i++) cells += '<span class="cd blank"></span>';
  for (let d = 1; d <= days; d++) {
    const ds = `${C.month}-${pad(d)}`, set = map[ds], wd = (lead + d - 1) % 7;
    cells += `<button class="cd${ds === C.sel ? ' sel' : ''}${ds === t ? ' today' : ''}${wd === 0 ? ' sun' : wd === 6 ? ' sat' : ''}${ds > t ? ' future' : ''}" data-act="calDay" data-d="${ds}" aria-label="${fmtDate(ds)}${set ? ' 기록 있음' : ''}">
      <b>${d}</b><span class="dots">${set ? TYPE_ORDER.filter(k => set.has(k)).map(k => `<i style="background:${TYPES[k].color}"></i>`).join('') : ''}</span></button>`;
  }
  const nDays = Object.keys(map).length;
  return `<div class="cal">
    <div class="calnav"><button data-act="calMove" data-d="-1" aria-label="이전 달">‹</button><b>${y}년 ${m}월</b><button data-act="calMove" data-d="1" aria-label="다음 달">›</button></div>
    <div class="calgrid">${WD.map((w, i) => `<span class="cw${i === 0 ? ' sun' : i === 6 ? ' sat' : ''}">${w}</span>`).join('')}${cells}</div>
    <div class="calfoot"><span>기록한 날 <b>${nDays}</b>일</span>
      <span class="calkey">${TYPE_ORDER.map(k => `<span><i style="background:${TYPES[k].color}"></i>${TYPES[k].label}</span>`).join('')}</span>
      ${C.month !== t.slice(0, 7) || C.sel !== t ? '<button data-act="calToday">오늘</button>' : ''}</div>
  </div>`;
}

/* ---------- 영어영상 ---------- */
function videoForm(r) {
  const isNew = !r; r = r || {};
  const titles = [...new Set([...state.reads.values()].filter(x => isVideo(x) && x.title).sort((a, b) => -byDate(a, b)).map(x => x.title))].slice(0, 40);
  return `<h2>${isNew ? '영어영상 기록' : '영어영상 기록 수정'}</h2>
  <form id="videoForm" data-id="${esc(r.id || '')}">
    <label>제목 (선택)<input id="vfTitle" list="vfTitles" maxlength="100" value="${esc(r.title || '')}" placeholder="예: Peppa Pig, Octonauts" autocomplete="off"></label>
    <datalist id="vfTitles">${titles.map(x => `<option value="${esc(x)}">`).join('')}</datalist>
    <div class="two">
      <label>날짜<input type="date" id="vfDate" value="${esc(r.date === NODATE ? '' : r.date || takePreset())}" max="${today()}"></label>
      <label>누가<select id="vfWho">${profileOptions(r.profileId || state.current)}</select></label>
    </div>
    ${r.date === NODATE ? '<p class="note">본 날짜를 모르는 기록이에요. 날짜를 비워 두면 그대로 있어요.</p>' : ''}
    <label>시청 시간</label>
    ${durHtml('vf', r.minutes)}
    <label>별점 (선택)</label>${starInput('vfRate', r.rating)}
    <label>우리집 단계 (선택)<input id="vfStep" maxlength="20" value="${esc(r.step || '')}" placeholder="예: 1단계" autocomplete="off"></label>
    <label>메모 (선택)<input id="vfNote" maxlength="100" value="${esc(r.note || '')}" placeholder="예: 넷플릭스 시즌2 3화, 자막 없이"></label>
    <div class="btns">${isNew ? '' : `<button type="button" class="danger" data-act="delRead" data-id="${esc(r.id)}">삭제</button>`}
      <button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary">저장</button></div>
  </form>`;
}
/* 시간 입력칸. pfx: 'vf'(영상) | 'ad'(책 화면) | 'nb'(새 책) | 'er'(기록 고치기) */
function durHtml(pfx, minutes) {
  const t = +minutes || 0;
  return `<div class="dur"><input id="${pfx}H" type="number" inputmode="numeric" min="0" max="24" value="${Math.floor(t / 60) || ''}" placeholder="0" aria-label="시간"><span>시간</span>
      <input id="${pfx}M" type="number" inputmode="numeric" min="0" max="600" value="${t ? t % 60 : ''}" placeholder="0" aria-label="분"><span>분</span><b id="${pfx}DurSum"></b></div>
    <div class="chips quick">${[[1, '+1분'], [5, '+5분'], [10, '+10분'], [30, '+30분'], [60, '+1시간']].map(([n, l]) => `<button type="button" data-act="durAdd" data-p="${pfx}" data-m="${n}">${l}</button>`).join('')}
      <button type="button" data-act="durAdd" data-p="${pfx}" data-m="0">지우기</button></div>`;
}
function durTotal(pfx) {
  const h = Math.max(0, parseInt($(`#${pfx}H`)?.value, 10) || 0), m = Math.max(0, parseInt($(`#${pfx}M`)?.value, 10) || 0);
  const t = h * 60 + m; const el = $(`#${pfx}DurSum`); if (el) el.textContent = t ? '= ' + fmtMin(t) : '';
  return t;
}
function setDur(pfx, t) {
  if (!$(`#${pfx}H`)) return;
  t = Math.max(0, t); $(`#${pfx}H`).value = Math.floor(t / 60) || ''; $(`#${pfx}M`).value = t ? t % 60 : ''; durTotal(pfx);
}
function openVideo(id) {
  const r = id ? state.reads.get(id) : null;
  openSheet(videoForm(r)); durTotal('vf');
  if (!r) setTimeout(() => $('#vfTitle')?.focus(), 50);
}

function onboardingHtml() {
  return `<div class="onb">
    <h2>우리 가족 독서를<br>한곳에 기록해요</h2>
    <p>프로필을 만들고, 읽은 책의 바코드를 찍으면 끝. 읽다 만 책은 다음에 이어서 쪽수가 자동으로 채워져요.</p>
    <form id="onbForm">
      <label for="onbName">첫 프로필 이름</label>
      <input id="onbName" required maxlength="20" placeholder="예: 아빠, 지우">
      <button class="primary full" style="margin-top:14px">시작하기</button>
    </form>
    ${HAS_FB ? `<div class="or">다른 가족 폰에서 이미 쓰고 있다면</div>
      <button class="ghost full" data-act="joinFamily">가족 코드로 참여하기</button>` : ''}
  </div>`;
}

/* ---------- library (책장 · 빌릴 책) ---------- */
function renderLibrary() {
  const el = $('#view-library'); const L = state.lib;
  if (!cur()) { el.innerHTML = '<p class="empty">먼저 <b>기록</b> 탭에서 프로필을 만들어 주세요.</p>'; return; }
  el.innerHTML = `<div class="seg big2">
      <button data-act="libTab" data-v="shelf" class="${L.tab === 'shelf' ? 'on' : ''}">우리집 책장</button>
      <button data-act="libTab" data-v="wish" class="${L.tab === 'wish' ? 'on' : ''}">도서관 빌릴 책</button>
    </div>${L.tab === 'shelf' ? shelfHtml() : wishHtml()}`;
  if (L.tab === 'shelf') renderShelfList();
}

function shelfHtml() {
  const L = state.lib; const p = cur();
  const owned = [...state.books.values()].filter(b => b.owned);
  const n = { ko: 0, en: 0 }; for (const b of owned) n[bookLang(b)]++;
  const sc = {}; for (const b of owned) if (bookLang(b) === L.lang) sc[b.step || ''] = (sc[b.step || ''] || 0) + 1;
  const steps = Object.keys(sc).filter(Boolean).sort(bySteps);
  if (L.step !== 'all' && !sc[L.step]) L.step = 'all'; // 이름이 바뀌었거나 없어진 단계
  const hasSeries = owned.some(b => b.series && bookLang(b) === L.lang), ps = profilesSorted();
  if (L.who === p.id || (L.who !== 'all' && !state.profiles.has(L.who))) L.who = ''; // 비어 있으면 지금 고른 사용자
  const sel = v => L.step === v ? ' selected' : '';
  return `
    <div class="langtabs">${['ko', 'en'].map(l => `<button data-act="libLang" data-v="${l}" class="${L.lang === l ? 'on ' + l : ''}">
      <b>${LANG_LABEL[l]}</b><span>${n[l]}권</span></button>`).join('')}</div>
    <div class="acts">
      <button class="primary" data-act="shelfScan">바코드로 연속 추가</button>
      <button class="ghost" data-act="shelfAdd">한 권 직접 입력</button>
      <button class="ghost" data-act="shelfFile">엑셀·PDF 불러오기</button>
      <button class="ghost" data-act="shelfPaste">목록 붙여넣기</button>
    </div>
    <input type="file" id="shelfFile" accept=".xlsx,.xls,.csv,.pdf,.txt" hidden>
    <input id="lq" type="search" placeholder="${LANG_LABEL[L.lang]} 책장에서 찾기" value="${esc(L.q)}" autocomplete="off">
    ${steps.length || hasSeries || L.lang === 'en' || ps.length > 1 ? `<div class="filters">
      ${ps.length > 1 ? `<label class="inl">누가<select id="libWho">${ps.map(x => `<option value="${esc(x.id)}"${x.id === (L.who || p.id) ? ' selected' : ''}>${esc(x.name)}</option>`).join('')}<option value="all"${L.who === 'all' ? ' selected' : ''}>가족 모두</option></select></label>` : ''}
      ${steps.length ? `<label class="inl">단계<select id="libStep"><option value="all">전체</option>${steps.map(s => `<option value="${esc(s)}"${sel(s)}>${esc(s)} (${sc[s]}권)</option>`).join('')}${sc[''] ? `<option value=""${sel('')}>단계 없음 (${sc['']}권)</option>` : ''}</select></label>` : ''}
      ${steps.length || hasSeries ? `<label class="inl">순서<select id="libSort"><option value="title">제목순</option>${steps.length ? `<option value="step"${L.sort === 'step' ? ' selected' : ''}>단계순</option>` : ''}${hasSeries ? `<option value="series"${L.sort === 'series' ? ' selected' : ''}>시리즈순</option>` : ''}</select></label>` : ''}
      ${L.lang === 'en' ? `<label class="inl">음원<select id="libAudio"><option value="all">전체</option><option value="yes"${L.audio === 'yes' ? ' selected' : ''}>음원 있음</option><option value="no"${L.audio === 'no' ? ' selected' : ''}>음원 없음</option></select></label>` : ''}
    </div>` : ''}
    <div id="shelfList"></div>`;
}

// 책마다 몇 번 읽었는지. who: 프로필 id 또는 'all'(가족 모두)
function shelfCounts(who) {
  const c = {};
  for (const r of state.reads.values()) if (!isVideo(r) && (who === 'all' || r.profileId === who)) { const o = (c[r.bookId] ||= { read: 0, listen: 0 }); if (isDone(r)) o[kindOf(r)]++; }
  return c;
}
const shelfState = k => !k ? 'unread' : k.read || k.listen ? 'read' : 'reading'; // 한 번이라도 완료(집중듣기 포함)했으면 읽은 책
const bookRow = (b, badges, who, series = true) => `<li><button class="row" data-act="book" data-id="${esc(b.id)}" data-who="${esc(who)}">${cover(b)}
      <span class="meta"><b>${esc(b.title)}</b>${series && b.series ? `<small class="series">${esc(b.series)}</small>` : ''}<small>${esc(bookSub(b))}${b.pages ? ` · ${b.pages}쪽` : ''}</small>${lvTags(b) || ratingOf(b, who) ? `<small>${lvTags(b)}${starsMini(ratingOf(b, who))}</small>` : ''}${b.needsInfo ? '<small class="warn">책 정보를 채워 주세요</small>' : ''}</span>
      <span class="badges">${badges}</span>
    </button></li>`;

function renderShelfList() {
  const box = $('#shelfList'); const p = cur(); const L = state.lib; if (!box || !p) return;
  const q = L.q.trim().toLowerCase(), who = L.who || p.id;
  const c = shelfCounts(who);
  const all = [...state.books.values()].filter(b => b.owned && bookLang(b) === L.lang);
  if (!all.length) {
    box.innerHTML = `<p class="empty">${LANG_LABEL[L.lang]} 책장이 비어 있어요.<br>바코드로 찍거나 엑셀·PDF 목록을 불러와 보세요.</p>`;
    return;
  }
  const by = ['step', 'series'].includes(L.sort) && all.some(b => b[L.sort]) ? L.sort : ''; // 무엇으로 묶어 보여 줄지
  const base = all.filter(b => (!q || [b.title, b.series, b.authors, b.publisher, ...isbnsOf(b)].some(v => String(v || '').toLowerCase().includes(q)))
    && (L.lang !== 'en' || L.audio === 'all' || (L.audio === 'yes' ? !!b.audio : !b.audio))
    && (L.step === 'all' || (b.step || '') === L.step));
  const n = { all: base.length, unread: 0, reading: 0, read: 0 }; for (const b of base) n[shelfState(c[b.id])]++;
  const list = base.filter(b => L.filter === 'all' || shelfState(c[b.id]) === L.filter)
    .sort((a, b) => (by && bySteps(a[by], b[by])) || byTitle(a, b));
  const lim = list.slice(0, L.limit);
  const per = {}; if (by) for (const b of list) per[b[by] || ''] = (per[b[by] || ''] || 0) + 1;
  const nAu = L.lang === 'en' ? list.filter(b => b.audio).length : 0;
  box.innerHTML = `${chips('libFilter', [['all', `전체 ${n.all}`], ['unread', `안 읽은 책 ${n.unread}`], ['reading', `읽는 중 ${n.reading}`], ['read', `읽은 책 ${n.read}`]], L.filter)}
    <p class="note">${who === 'all' ? '가족 모두의 기록으로 나눴어요. 안 읽은 책은 가족 중 아무도 읽지 않은 책이에요.' : `${esc(state.profiles.get(who)?.name)}님 기록으로 나눴어요.`}</p>
    ${L.filter === 'unread' && list.length ? '<button class="ghost full shch" data-act="shelfCh">안 읽은 책 읽기 챌린지 만들기</button>' : ''}
    <p class="note">${list.length}권${list.length !== all.length ? ` / 전체 ${all.length}권` : ''}${L.lang === 'en' ? ` · 음원 있음 ${nAu}권` : ''}</p>
    ${list.length ? '' : '<p class="empty">여기에 해당하는 책이 없어요.</p>'}
    <ul class="list">${lim.map((b, i) => {
    const k = c[b.id], g = by && (b[by] || '');
    return `${by && (!i || (lim[i - 1][by] || '') !== g) ? `<li class="stephead"><b>${esc(g || (by === 'step' ? '단계 없음' : '시리즈 없음'))}</b> ${per[g]}권</li>` : ''}${bookRow(b, k ? `${k.read ? `<span class="badge re">읽기 ${k.read}</span>` : ''}${k.listen ? `<span class="badge ls">듣기 ${k.listen}</span>` : ''}${!k.read && !k.listen ? '<span class="badge">읽는 중</span>' : ''}` : '<span class="badge">안 읽음</span>', who === 'all' ? p.id : who, by !== 'series')}`;
  }).join('')}</ul>
    ${list.length > L.limit ? `<button class="more" data-act="libMore">더 보기 (${list.length - L.limit}권 남음)</button>` : ''}`;
}

function ownedMatch(w) {
  const lang = w.lang || detectLang(w.title);
  const b = findLoose({ isbn: w.isbn, title: w.title, authors: w.authors, publisher: w.publisher, lang });
  return b && b.owned ? b : null;
}
const WAYS = { direct: '직접 대출', inter: '상호대차' };
const wishesOf = (pid, st) => [...state.wishes.values()].filter(w => w.profileId === pid && (!st || w.status === st));
// 반납 예정일. 예전 기록처럼 날짜가 없으면 빌린 날 + 14일로 봄
const LOAN_DAYS = 14, DUE_BEFORE = 2;
const dueOf = w => w.dueAt || (w.borrowedAt ? ymd(addDays(parseYmd(w.borrowedAt), LOAN_DAYS)) : '');
const dueLeft = w => daysBetween(today(), dueOf(w));
const dueText = n => n > 0 ? `반납 ${n}일 전` : n === 0 ? '오늘 반납' : `${-n}일 연체`;
const dueSoon = () => [...state.wishes.values()].filter(w => w.status === 'borrowed' && dueOf(w) && state.profiles.has(w.profileId) && dueLeft(w) <= DUE_BEFORE)
  .sort((a, b) => dueOf(a).localeCompare(dueOf(b)));
// 구글 캘린더에 '반납 2일 전 오전 9시' 일정 넣기
function calUrl(w) {
  const day = ymd(addDays(parseYmd(dueOf(w)), -DUE_BEFORE)).replace(/-/g, '');
  return 'https://calendar.google.com/calendar/render?' + new URLSearchParams({
    action: 'TEMPLATE', text: `도서관 책 반납 ${DUE_BEFORE}일 전: ${w.title}`, dates: `${day}T090000/${day}T093000`, ctz: 'Asia/Seoul',
    details: `반납일 ${fmtDate(dueOf(w))}${w.libName ? ` · ${w.libName}` : ''}`
  });
}
function wishHtml() {
  const p = cur(), T = state.lib.wtab;
  const want = wishesOf(p.id, 'want').sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
  const bor = wishesOf(p.id, 'borrowed').sort((a, b) => dueOf(a).localeCompare(dueOf(b)));
  const done = wishesOf(p.id, 'done').sort((a, b) => (b.doneAt || '').localeCompare(a.doneAt || ''));
  const row = w => {
    const own = ownedMatch(w), i = esc(w.id), st = w.status;
    let acts = '', info = '';
    if (st === 'want') acts = `<button class="primary sm" data-act="wishBorrow" data-id="${i}">대출 완료</button><button class="ghost sm" data-act="wishEdit" data-id="${i}">${w.libName ? '수정' : '도서관 찾기'}</button>`;
    if (st === 'borrowed') {
      const n = dueOf(w) ? dueLeft(w) : null;
      if (n != null) info = `<small class="${n <= DUE_BEFORE ? 'warn' : ''}">${fmtDate(dueOf(w))}까지 · ${dueText(n)}</small>`;
      if (w.borrowedAt) info += `<small>${fmtDate(w.borrowedAt)}에 빌림</small>`;
      acts = `<button class="primary sm" data-act="wishRead" data-id="${i}">기록하기</button><button class="ghost sm" data-act="wishDone" data-id="${i}">반납했어요</button>
        <button class="ghost sm" data-act="wishDue" data-id="${i}">반납일 바꾸기</button>${n > DUE_BEFORE ? `<a class="ghost sm lnk" href="${esc(calUrl(w))}" target="_blank" rel="noopener">캘린더에 넣기</a>` : ''}`;
    }
    if (st === 'done') {
      if (w.doneAt) info = `<small>${fmtDate(w.doneAt)} 반납</small>`;
      acts = `<button class="ghost sm" data-act="wishBack" data-id="${i}">다시 빌릴 책으로</button>`;
    }
    return `<li class="wrow">
      <div class="meta"><b>${esc(w.title)}</b>
        <small>${langTag(w.lang || detectLang(w.title))}${esc([w.authors, w.publisher].filter(Boolean).join(' · '))}</small>
        ${w.libName || w.callNo ? `<span class="libln"><span>${esc(w.libName || '도서관 미정')}</span>${w.callNo ? `<b>${esc(w.callNo)}</b>` : '<em>청구기호 없음</em>'}${w.room ? `<em>${esc(w.room)}</em>` : ''}</span>` : ''}
        ${w.note ? `<small>${esc(w.note)}</small>` : ''}${info}
        ${own ? '<small class="own">우리집 책장에 있어요</small>' : ''}
        ${st === 'want' ? `<span class="ways" role="group" aria-label="빌리는 방법">${Object.entries(WAYS).map(([k, l]) => `<button data-act="wishWay" data-id="${i}" data-v="${k}" class="${w.way === k ? 'on' : ''}" aria-pressed="${w.way === k}"><i></i>${l}</button>`).join('')}</span>`
        : w.way ? `<small>${WAYS[w.way] || ''}</small>` : ''}
      </div>
      <div class="wacts">${acts}<button class="x" data-act="wishDel" data-id="${i}" aria-label="목록에서 지우기">×</button></div>
    </li>`;
  };
  const list = { want, borrowed: bor, done }[T];
  const empty = { want: '도서관에서 빌리고 싶은 책을 추가해 두세요.', borrowed: '지금 대출 중인 책이 없어요. 빌릴 책에서 「대출 완료」를 누르면 여기로 와요.', done: '반납한 책이 없어요.' }[T];
  return `
    <div class="wishhead"><div><h2>${esc(p.name)}의 도서관 책</h2><p class="note">다른 가족 목록은 위쪽 이름 버튼으로 바꿔 보세요.</p></div>
      <button class="primary" data-act="wishAdd">＋ 추가</button></div>
    <div class="seg wtabs">${[['want', '빌릴 책', want], ['borrowed', '대출 완료', bor], ['done', '반납', done]].map(([k, l, a]) => `<button data-act="wishTab" data-v="${k}" class="${T === k ? 'on' : ''}">${l} ${a.length}</button>`).join('')}</div>
    ${T === 'borrowed' ? dueBoxHtml() : ''}
    ${list.length ? `<ul class="wlist">${list.map(row).join('')}</ul>` : `<p class="empty">${empty}</p>`}`;
}

/* ---------- 도서관 정보나루: 소장 도서관 · 청구기호 ---------- */
// 지역을 늘리려면 [세부지역코드, 이름]을 추가하면 돼요. (앞 두 자리가 시·도 코드: 31 = 경기)
const AREAS = [['31120', '구리시'], ['31220', '안성시'], ['31070', '평택시']];
const areaName = c => AREAS.find(a => a[0] === c)?.[1] || '';
// 인증키는 공개 저장소에 올리지 않게 이 폰(과 가족 저장소의 프로필)에만 보관
const libKey = () => LS.get('bf-libkey', '') || [...state.profiles.values()].map(p => p.libKey).find(Boolean) || '';
function saveLibKey(k) {
  if (k) LS.set('bf-libkey', k); else LS.del('bf-libkey');
  for (const p of [...state.profiles.values()]) if (p.libKey) { const { libKey: _, ...rest } = p; store.put('profiles', rest); }
  if (k && state.mode === 'cloud' && cur()) store.put('profiles', { ...cur(), libKey: k });
}
const libKeyHtml = () => `<div class="inrow"><input id="libKeyIn" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="인증키 붙여넣기" aria-label="도서관 정보나루 인증키"><button type="button" class="ghost" data-act="libKeySave">저장</button></div>`;
async function d4l(path, params) {
  const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 20000);
  try {
    const r = await fetch(`https://data4library.kr/api/${path}?` + new URLSearchParams({ authKey: libKey(), ...params, format: 'json' }), { signal: ctl.signal });
    if (!r.ok) throw new Error('서버 응답 ' + r.status);
    const d = (await r.json()).response || {};
    if (d.error || d.errCode) throw Object.assign(new Error(d.error || d.errCode), { api: true, auth: d.errCode === 'authErr' });
    return d;
  } finally { clearTimeout(t); }
}
const unwrap = (list, k) => (Array.isArray(list) ? list : list ? [list] : []).map(x => x?.[k] ?? x).filter(Boolean);
// 정보나루는 청구기호를 조각으로 줘서 '별치기호 분류번호-도서기호-권' 순서로 이어 붙임
function callOf(docs) {
  const calls = new Set(), rooms = new Set();
  for (const d of docs) {
    const cns = unwrap(d.callNumbers, 'callNumber');
    for (const c of cns.length ? cns : [{}]) {
      if (typeof c === 'string') { calls.add(c); continue; }
      const main = [d.class_no, c.book_code, d.vol].map(x => String(x ?? '').trim()).filter(Boolean).join('-');
      if (main) calls.add([c.separate_shelf_name || c.separate_shelf_code, main, c.book_code ? '' : '(분류번호만)'].filter(Boolean).join(' '));
      if (c.shelf_loc_name) rooms.add(c.shelf_loc_name);
    }
  }
  return { call: [...calls].join(', '), room: [...rooms].join(', ') };
}
async function findLibs(isbn, areas) {
  const libs = [];
  for (const a of areas) {
    const d = await d4l('libSrchByBook', { isbn, region: a.slice(0, 2), dtl_region: a, pageSize: 100 });
    for (const l of unwrap(d.libs, 'lib')) if (l.libCode && !libs.some(x => x.code === String(l.libCode)))
      libs.push({ code: String(l.libCode), name: l.libName || '', area: a, call: '', room: '', home: /^https?:\/\//.test(l.homepage || '') ? l.homepage : '' });
  }
  // 도서관마다 청구기호 조회 (한 번에 4곳씩)
  const q = [...libs];
  await Promise.all([1, 2, 3, 4].map(async () => {
    for (let l; (l = q.shift());) {
      try { Object.assign(l, callOf(unwrap((await d4l('itemSrch', { libCode: l.code, type: 'ALL', isbn13: isbn, pageSize: 20 })).docs, 'doc'))); }
      catch { l.fail = true; }
    }
  }));
  return libs;
}
async function findIsbns(title, authors) {
  const ask = async o => unwrap((await d4l('srchBooks', { ...o, pageSize: 10 })).docs, 'doc').filter(d => isIsbn13(String(d.isbn13 || '')));
  const first = authors.split(/[,;·]/)[0].trim();
  let r = first ? await ask({ title, author: first }) : [];
  if (!r.length) r = await ask({ title });
  return r.map(d => ({ isbn: String(d.isbn13), title: d.bookname || '', authors: String(d.authors || '').replace(/(지은이|글쓴이|저자)\s*:\s*/g, ''), publisher: d.publisher || '', year: d.publication_year || '' }));
}

/* 빌릴 책 입력 화면의 도서관 찾기 칸 */
let WF = null;
const wfReset = (w = {}) => { WF = { run: (WF?.run || 0) + 1, areas: w.areas?.length ? [...w.areas] : LS.get('bf-areas', []).filter(areaName), libs: w.libs || [], sel: w.libCode || '', room: w.room || '', cands: [], busy: '', msg: '', keyOpen: false }; };
function wfErr(e) {
  if (e.auth) { WF.keyOpen = true; return '인증키가 맞지 않아요. 키를 다시 붙여 넣어 주세요. 방금 신청했다면 승인된 뒤에 쓸 수 있어요.'; }
  if (e.api) return '도서관 정보나루 답변: ' + e.message;
  return '도서관 정보를 불러오지 못했어요. 인터넷 연결을 확인하고 다시 눌러 주세요.';
}
function renderWF() {
  const box = $('#wfLib'); if (!box) return;
  const { areas, libs, sel, cands, busy, msg } = WF;
  const needKey = !libKey() || WF.keyOpen;
  box.innerHTML = `<b>소장 도서관 찾기</b>
    <div class="chips">${AREAS.map(([c, n]) => `<button type="button" data-act="wfArea" data-v="${c}" class="${areas.includes(c) ? 'on' : ''}" aria-pressed="${areas.includes(c)}">${n}</button>`).join('')}</div>
    ${needKey ? `<p class="note">처음 한 번만 <a href="https://www.data4library.kr/apiUtilization" target="_blank" rel="noopener">도서관 정보나루</a>에서 무료 인증키를 받아 넣어 주세요.</p>${libKeyHtml()}` : ''}
    ${libKey() ? `<button type="button" class="ghost full" data-act="wfFind"${busy ? ' disabled' : ''}>${esc(busy || (libs.length ? '다시 찾기' : '도서관·청구기호 찾기'))}</button>` : ''}
    ${msg ? `<p class="note" role="status">${esc(msg)}</p>` : ''}
    ${cands.length ? `<ul class="cands">${cands.map((c, i) => `<li><button type="button" data-act="wfCand" data-i="${i}"><b>${esc(c.title)}</b><small>${esc([c.authors, c.publisher, c.year].filter(Boolean).join(' · '))}</small></button></li>`).join('')}</ul>` : ''}
    ${libs.map(l => `<label class="check libopt"><input type="radio" name="wfSel" value="${esc(l.code)}"${l.code === sel ? ' checked' : ''}>
      <span>${esc(l.name)}<b>${l.call ? esc(l.call) : l.fail ? '청구기호를 못 불러왔어요' : '청구기호 정보 없음'}</b><small>${esc([areaName(l.area), l.room].filter(Boolean).join(' · '))}${l.loan ? ` · ${esc(l.loan)}` : ''}${l.home ? ` · <a href="${esc(l.home)}" target="_blank" rel="noopener">홈페이지</a>` : ''}</small></span></label>`).join('')}`;
}
async function wfFind() {
  if (!$('#wfLib')) return;
  const title = $('#wfTitle').value.trim(), raw = $('#wfIsbn').value.trim(), isbn = toIsbn13(raw);
  const say = m => { WF.msg = m; renderWF(); };
  if (!libKey()) return;
  if (raw && !isbn) return say('ISBN 번호를 확인해 주세요 (13자리).');
  if (!isbn && !title) return say('책 제목이나 ISBN을 먼저 적어 주세요.');
  if (!WF.areas.length) return say('찾을 지역을 골라 주세요.');
  const run = ++WF.run, areas = [...WF.areas], live = () => WF.run === run && $('#wfLib');
  Object.assign(WF, { busy: isbn ? '도서관을 찾는 중…' : '책을 찾는 중…', msg: '', cands: [], libs: [] }); renderWF();
  try {
    if (!isbn) {
      const cands = await findIsbns(title, $('#wfAuthors').value.trim()); if (!live()) return;
      Object.assign(WF, { busy: '', cands, msg: cands.length ? '어떤 책인지 골라 주세요. 고르면 도서관을 찾아요.' : '이 제목의 책을 못 찾았어요. 띄어쓰기를 확인하거나 책 뒷면 ISBN을 넣어 보세요.' });
      return renderWF();
    }
    const libs = await findLibs(isbn, areas); if (!live()) return;
    const names = areas.map(areaName).join('·');
    Object.assign(WF, { busy: '', libs, msg: libs.length ? `${names}에서 ${libs.length}곳을 찾았어요. 빌릴 도서관을 골라 주세요.` : `${names} 도서관에는 이 책(ISBN ${isbn})이 없어요. 같은 책도 판이 다르면 ISBN이 달라요. ISBN을 지우고 제목으로 찾으면 다른 판을 고를 수 있어요.` });
    if (WF.sel && !libs.some(l => l.code === WF.sel)) WF.sel = '';
    if (libs.length === 1) wfPick(libs[0].code); else renderWF();
  } catch (e) { if (live()) { WF.busy = ''; say(wfErr(e)); } }
}
async function wfPick(code) {
  const l = WF.libs.find(x => x.code === code); if (!l) return;
  WF.sel = code; WF.room = l.room; $('#wfLibName').value = l.name; $('#wfCall').value = l.call; renderWF();
  const isbn = toIsbn13($('#wfIsbn').value); if (!isbn || l.loan) return;
  try {
    const r = (await d4l('bookExist', { libCode: code, isbn13: isbn })).result || {};
    if (r.loanAvailable) { l.loan = r.loanAvailable === 'Y' ? '어제 기준 대출 가능' : '어제 기준 대출 중'; if (WF.libs.includes(l)) renderWF(); }
  } catch { }
}

/* ---------- 반납 알림 ---------- */
const dueOn = () => LS.get('bf-due', false) && 'Notification' in window && Notification.permission === 'granted';
let bgOk = null; // 앱을 닫아도 확인되는지 (설치한 앱에서만 true)
async function swReg() {
  if (!('serviceWorker' in navigator)) return null;
  return Promise.race([navigator.serviceWorker.ready, new Promise(r => setTimeout(() => r(null), 4000))]);
}
async function setupBg() {
  const reg = await swReg(); let ok = false;
  try {
    if (reg?.periodicSync && (await navigator.permissions.query({ name: 'periodic-background-sync' })).state === 'granted') {
      await reg.periodicSync.register('due', { minInterval: 12 * 36e5 }); ok = true;
    }
  } catch { }
  if (ok !== bgOk) { bgOk = ok; if (state.view === 'library') render(); }
}
// 대출 중인 책 목록을 서비스 워커에 넘겨 둠 → 앱이 닫혀 있어도 서비스 워커가 날짜를 확인
let dueSent = '';
async function syncDue() {
  if (!state.loaded) return;
  const items = dueOn() ? [...state.wishes.values()].filter(w => w.status === 'borrowed' && dueOf(w) && state.profiles.has(w.profileId))
    .map(w => ({ key: w.id + '|' + dueOf(w), title: w.title, who: state.profiles.get(w.profileId).name, due: dueOf(w) })) : [];
  const sig = today() + JSON.stringify(items); if (sig === dueSent) return;
  dueSent = sig;
  (await swReg())?.active?.postMessage({ type: 'due', items, before: DUE_BEFORE });
}
function dueBoxHtml() {
  if (!('Notification' in window)) return '<p class="note">이 브라우저는 알림을 지원하지 않아요. 「캘린더에 넣기」를 써 주세요.</p>';
  if (!dueOn()) return `<div class="duebox"><b>반납 ${DUE_BEFORE}일 전 알림</b><p class="note">${Notification.permission === 'denied' ? '폰에서 이 앱의 알림이 막혀 있어요. 크롬 설정 → 사이트 설정 → 알림에서 허용해 주세요.' : '켜 두면 반납일 이틀 전에 이 폰으로 알려 줘요.'}</p>
    ${Notification.permission === 'denied' ? '' : '<button class="primary sm" data-act="dueOn">알림 켜기</button>'}</div>`;
  return `<div class="duebox on"><b>반납 ${DUE_BEFORE}일 전 알림이 켜져 있어요</b>
    <p class="note">${bgOk ? '앱을 닫아도 하루에 한두 번 폰이 확인해요. 시각은 폰이 정해서 늦을 수 있으니, 꼭 챙겨야 하는 책은 「캘린더에 넣기」도 눌러 두세요.' : '지금은 앱을 열 때만 확인해요. 홈 화면에 설치한 앱으로 며칠 쓰면 닫혀 있을 때도 확인해요. 확실하게 받으려면 「캘린더에 넣기」를 눌러 두세요.'}</p>
    <button class="ghost sm" data-act="dueTest">시험 알림 보내기</button> <button class="ghost sm" data-act="dueOff">끄기</button></div>`;
}
// 기록 탭 위쪽 반납 안내 (가족 모두)
function homeDue() {
  const g = {}; for (const w of dueSoon()) (g[w.profileId] ||= []).push(w);
  return Object.entries(g).map(([pid, ws]) => `<button class="mch due" data-act="goLoan" data-id="${esc(pid)}"><span><b>${esc(ws[0].title)}${ws.length > 1 ? ` 외 ${ws.length - 1}권` : ''}</b><small>${esc(state.profiles.get(pid).name)} · 도서관 책</small></span><strong>${dueText(dueLeft(ws[0]))}</strong></button>`).join('');
}
function goLoan(pid) {
  if (pid && state.profiles.has(pid)) { state.current = pid; LS.set('bf-current', pid); }
  state.view = 'library'; state.lib.tab = 'wish'; state.lib.wtab = 'borrowed'; render(); scrollTo(0, 0);
}
function loanForm(w) {
  const isNew = w.status !== 'borrowed', from = isNew ? today() : (w.borrowedAt || today());
  return `<h2>${isNew ? '대출 완료' : '반납일 바꾸기'}</h2><p class="note">${esc(w.title)}</p>
  <form id="loanForm" data-id="${esc(w.id)}">
    <div class="two"><label>빌린 날<input type="date" id="lnFrom" value="${from}" max="${today()}" required></label>
      <label>반납 예정일<input type="date" id="lnDue" value="${isNew ? ymd(addDays(parseYmd(from), LOAN_DAYS)) : dueOf(w)}" required></label></div>
    <div class="chips quick">${isNew ? [7, 14, 21].map(n => `<button type="button" data-act="loanDays" data-n="${n}">${n}일 동안</button>`).join('') : '<button type="button" data-act="loanMore" data-n="7">7일 연장</button><button type="button" data-act="loanMore" data-n="14">14일 연장</button>'}</div>
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary">저장</button></div>
  </form>`;
}

/* ---------- 기간 ---------- */
function periodInfo(period, anchor) {
  const d = parseYmd(anchor); let start, end, label; const buckets = [];
  if (period === 'day') {
    start = end = d; label = `${d.getFullYear()}년 ${fmtDate(anchor)}`;
  } else if (period === 'week') {
    start = addDays(d, -((d.getDay() + 6) % 7)); end = addDays(start, 6);
    label = `${start.getMonth() + 1}월 ${start.getDate()}일 – ${end.getMonth() + 1}월 ${end.getDate()}일`;
    for (let i = 0; i < 7; i++) { const x = ymd(addDays(start, i)); buckets.push({ l: WD[(i + 1) % 7], a: x, z: x, drill: 'day' }); }
  } else if (period === 'month') {
    start = new Date(d.getFullYear(), d.getMonth(), 1); end = new Date(d.getFullYear(), d.getMonth() + 1, 0);
    label = `${d.getFullYear()}년 ${d.getMonth() + 1}월`;
    for (let i = 1; i <= end.getDate(); i++) { const x = ymd(new Date(d.getFullYear(), d.getMonth(), i)); buckets.push({ l: (i === 1 || i % 5 === 0) ? String(i) : '', a: x, z: x, drill: 'day' }); }
  } else if (period === 'quarter') {
    const q = Math.floor(d.getMonth() / 3);
    start = new Date(d.getFullYear(), q * 3, 1); end = new Date(d.getFullYear(), q * 3 + 3, 0);
    label = `${d.getFullYear()}년 ${q + 1}분기 (${q * 3 + 1}~${q * 3 + 3}월)`;
    let w = addDays(start, -((start.getDay() + 6) % 7)), lastM = -1;
    while (w <= end) {
      const a = w < start ? start : w, zz = addDays(w, 6), z = zz > end ? end : zz;
      const m = z.getMonth(), lab = m !== lastM ? `${m + 1}월` : ''; lastM = m;
      buckets.push({ l: lab, a: ymd(a), z: ymd(z), drill: 'week' });
      w = addDays(w, 7);
    }
  } else {
    start = new Date(d.getFullYear(), 0, 1); end = new Date(d.getFullYear(), 11, 31); label = `${d.getFullYear()}년`;
    for (let m = 0; m < 12; m++) buckets.push({ l: `${m + 1}월`, a: ymd(new Date(d.getFullYear(), m, 1)), z: ymd(new Date(d.getFullYear(), m + 1, 0)), drill: 'month' });
  }
  return { start, end, label, buckets };
}
function shiftAnchor(period, anchor, dir) {
  const d = parseYmd(anchor);
  if (period === 'day') return ymd(addDays(d, dir));
  if (period === 'week') return ymd(addDays(d, 7 * dir));
  if (period === 'month') return ymd(new Date(d.getFullYear(), d.getMonth() + dir, 1));
  if (period === 'quarter') return ymd(new Date(d.getFullYear(), Math.floor(d.getMonth() / 3) * 3 + 3 * dir, 1));
  return ymd(new Date(d.getFullYear() + dir, 0, 1));
}

/* ---------- stats ---------- */
function renderStatsView() {
  const el = $('#view-stats');
  if (!state.profiles.size) { el.innerHTML = '<p class="empty">먼저 프로필을 만들어 주세요.</p>'; return; }
  const T = state.stats.tab;
  el.innerHTML = `<div class="seg big2 four">
      <button data-act="statsTab" data-v="stats" class="${T === 'stats' ? 'on' : ''}">통계</button>
      <button data-act="statsTab" data-v="ch" class="${T === 'ch' ? 'on' : ''}">챌린지</button>
      <button data-act="statsTab" data-v="rw" class="${T === 'rw' ? 'on' : ''}">보상</button>
      <button data-act="statsTab" data-v="got" class="${T === 'got' ? 'on' : ''}">받은 보상</button>
    </div><div id="statsBody"></div>`;
  if (T === 'stats') renderStats(); else if (T === 'rw') renderRewards(); else if (T === 'got') renderGot(); else renderChallenges();
}

function renderStats() {
  const el = $('#statsBody'); const s = state.stats;
  if (s.who !== 'all' && !state.profiles.has(s.who)) s.who = state.current || 'all';
  const { start, end, label, buckets } = periodInfo(s.period, s.anchor);
  const a = ymd(start), z = ymd(end), t = today();
  const rsAll = [...state.reads.values()].filter(r => r.date >= a && r.date <= z && (s.who === 'all' || r.profileId === s.who));
  const rs = s.type === 'all' ? rsAll : rsAll.filter(r => typeOf(r) === s.type);
  // 영상에는 권·쪽이 없어서 시간으로 보여 주고, 다른 종류로 가면 보던 기준으로 돌아옴
  if (s.type === 'video' && (s.metric === 'books' || s.metric === 'pages')) { s.back = s.metric; s.metric = 'minutes'; }
  else if (s.type !== 'video' && s.back) { s.metric = s.back; s.back = null; }
  const M = s.metric, U = METRIC[M].unit;
  const total = rs.reduce((x, r) => x + valueOf(r, M), 0);
  const doneBooks = rs.filter(isBookDone);
  const mins = rs.reduce((x, r) => x + minutesOf(r), 0);
  const uniqDone = new Set(doneBooks.map(r => r.bookId)).size;
  const pages = rs.reduce((x, r) => x + pagesOf(r), 0);
  const tEnd = parseYmd(t);
  const elapsed = tEnd < start ? 0 : Math.round((Math.min(end, tEnd) - start) / 864e5) + 1;
  const inPeriod = t >= a && t <= z;
  const P = { day: '일', week: '주', month: '월', quarter: '분기', year: '년' };
  const TT = s.type === 'all' ? TYPE_ORDER : [s.type];
  // 이 기준에서 값이 생기는 종류만 (권·쪽 → 책 종류, 시간·횟수 → 모두)
  const TTm = s.type !== 'all' ? TT : M === 'minutes' || M === 'reads' ? TYPE_ORDER : ['ko', 'en', 'listen'];
  const by = { ko: 0, en: 0, listen: 0, video: 0 }; for (const r of rs) by[typeOf(r)] += valueOf(r, M);
  const isVid = s.type === 'video';

  const avg = elapsed ? total / elapsed : 0;
  const tiles = isVid ? `<div class="tiles">
      <div><b>${rs.length}</b><span>본 횟수</span></div>
      <div><b>${new Set(rs.map(r => r.title || '')).size}</b><span>서로 다른 영상</span></div>
      ${s.period !== 'day' ? `<div><b>${fmtMin(elapsed ? mins / elapsed : 0)}</b><span>하루 평균 시청</span></div>` : ''}
    </div>` : `<div class="tiles">
      ${s.type === 'all' && TTm.length > 1 ? TTm.map(k => `<div class="tt" style="--tc:${TYPES[k].color}"><b>${M === 'minutes' ? fmtMin(by[k]) : by[k].toLocaleString()}</b><span>${TYPES[k].label} ${M === 'minutes' ? '' : U}</span></div>`).join('') : ''}
      ${M !== 'books' ? `<div><b>${doneBooks.length}</b><span>완료 권수</span></div>` : ''}
      ${M !== 'pages' ? `<div><b>${pages.toLocaleString()}</b><span>읽은 쪽수</span></div>` : ''}
      ${M !== 'minutes' ? `<div><b>${fmtMin(mins)}</b><span>기록한 시간</span></div>` : ''}
      <div><b>${uniqDone}</b><span>서로 다른 책</span></div>
      <div><b>${doneBooks.length - uniqDone}</b><span>${s.type === 'listen' ? '다시 들은' : '다시 읽은'} 횟수</span></div>
      ${s.period !== 'day' ? `<div><b>${M === 'minutes' ? fmtMin(avg) : avg.toFixed(1)}</b><span>하루 평균${M === 'minutes' ? ' 시간' : ' ' + U}</span></div>` : ''}
    </div>`;

  let chart = '', lineData = null;
  if (buckets.length) {
    const cnts = buckets.map(b => { const o = { ko: 0, en: 0, listen: 0, video: 0, n: 0 }; for (const r of rs) if (r.date >= b.a && r.date <= b.z) { const v = valueOf(r, M); o[typeOf(r)] += v; o.n += v; } return o; });
    const max = Math.max(1, ...cnts.map(o => o.n));
    const head = `<div class="charthead"><span>${{ week: '요일별', month: '날짜별', quarter: '주별', year: '월별' }[s.period]} ${METRIC[M].label}</span>
      <div class="seg mseg">${[['bar', '막대'], ['line', '꺾은선']].map(([k, l]) => `<button data-act="chartType" data-v="${k}" class="${s.chart === k ? 'on' : ''}">${l}</button>`).join('')}</div></div>`;
    const legend = s.type === 'all' ? `<div class="legend">${TTm.map(k => `<span><i style="background:${TYPES[k].color}"></i>${TYPES[k].label}</span>`).join('')}${s.chart === 'line' ? '<span><i class="tot"></i>합계</span>' : ''}</div>` : '';
    if (s.chart === 'line') {
      lineData = { buckets, cnts, TT, U, today: t };
      chart = head + `<div id="lineBox" class="linebox"></div>` + legend;
    } else chart = head + `<div class="chart ${s.period}${M === 'pages' ? ' pg' : ''}">${buckets.map((b, i) => {
      const o = cnts[i];
      return `<button class="col" data-act="drill" data-p="${b.drill}" data-a="${b.a}" aria-label="${esc(b.a)} ${o.n}${U}">
        <span class="v">${o.n ? (o.n >= 1000 ? (o.n / 1000).toFixed(1) + 'k' : o.n) : ''}</span><span class="stk" style="height:${Math.round(o.n / max * 140)}px">${TT.map(k => o[k] ? `<i style="flex:${o[k]};background:${TYPES[k].color}"></i>` : '').join('')}</span></button>`;
    }).join('')}</div>
      <div class="axis">${buckets.map(b => `<span class="${t >= b.a && t <= b.z ? 'now' : ''}">${b.l || (t >= b.a && t <= b.z ? '•' : '')}</span>`).join('')}</div>
      ${legend}`;
  }

  let byProfile = '';
  if (s.who === 'all' && total) {
    const c = {}; for (const r of rs) c[r.profileId] = (c[r.profileId] || 0) + valueOf(r, M);
    const max = Math.max(...Object.values(c));
    byProfile = `<h3>사람별</h3>` + profilesSorted().filter(p => c[p.id]).sort((x, y) => c[y.id] - c[x.id]).map(p =>
      `<div class="hbar"><span>${esc(p.name)}</span><div><i style="width:${c[p.id] / max * 100}%;background:${esc(p.color)}"></i></div><b>${esc(fmtVal(c[p.id], M))}</b></div>`).join('');
  }

  const g = {}; for (const r of rs) { const k = (isVideo(r) ? 'v:' + (r.title || '영어영상') : r.bookId) + '|' + typeOf(r); const o = (g[k] ||= { done: 0, pages: 0, min: 0, n: 0 }); o.n++; if (isBookDone(r)) o.done++; o.pages += pagesOf(r); o.min += minutesOf(r); }
  const sortKey = o => M === 'pages' ? o.pages : M === 'minutes' ? o.min : M === 'books' ? o.done * 1e6 + o.n : o.n;
  const top = Object.entries(g).sort((x, y) => sortKey(y[1]) - sortKey(x[1])).slice(0, s.period === 'day' ? 50 : 10);
  const books = top.length ? `<h3>${s.period === 'day' ? '이날 기록' : isVid ? '많이 본 영상' : '많이 읽은 책'}</h3><ul class="list">${top.map(([k, o]) => {
    const [id, ty] = [k.slice(0, k.lastIndexOf('|')), k.slice(k.lastIndexOf('|') + 1)];
    if (ty === 'video') return `<li><div class="row"><div class="cv vdcv" aria-hidden="true"><i></i></div><span class="meta"><b>${esc(id.slice(2))}</b><small><span class="tag vd">영어영상</span></small></span>
      <span class="badges"><span class="badge vd">${o.n}회</span><span class="badge">${esc(fmtMin(o.min))}</span></span></div></li>`;
    const b = state.books.get(id);
    return `<li><button class="row" data-act="book" data-id="${esc(id)}">${cover(b)}<span class="meta"><b>${esc(b?.title || '(삭제된 책)')}</b><small><span class="tag ${tagCls(ty)}">${TYPES[ty].label}</span>${esc(bookSub(b))}${starsMini(ratingOf(b, s.who !== 'all' ? s.who : state.current))}</small></span>
      <span class="badges">${o.done ? `<span class="badge${o.done > 1 ? (ty === 'listen' ? ' ls' : ' re') : ''}">완료 ${o.done}</span>` : ''}${o.pages ? `<span class="badge">${o.pages}쪽</span>` : ''}${o.min ? `<span class="badge">${esc(fmtMin(o.min))}</span>` : ''}</span></button></li>`;
  }).join('')}</ul>` : '<p class="empty">이 기간에는 기록이 없어요.</p>';

  const levels = levelHtml(rs, s);
  const verb = M === 'books' ? (s.type === 'listen' ? '권 집중듣기 완료' : '권 완료했어요') : M === 'pages' ? (s.type === 'listen' ? '쪽 들었어요' : '쪽 읽었어요') : M === 'minutes' ? { all: '읽고 듣고 봤어요', ko: '읽었어요', en: '읽었어요', listen: '집중듣기를 했어요', video: '영어영상을 봤어요' }[s.type] : '번 기록했어요';
  const noMin = M === 'minutes' ? rs.filter(r => !minutesOf(r)).length : 0;
  const noDay = [...state.reads.values()].filter(r => r.date === NODATE && (s.who === 'all' || r.profileId === s.who) && (s.type === 'all' || typeOf(r) === s.type)).length;
  const bigNum = M === 'minutes' ? fmtMinShort(total) : total.toLocaleString();
  el.innerHTML = `
    <div class="seg periods">${Object.entries(P).map(([k, v]) => `<button data-act="period" data-v="${k}" class="${s.period === k ? 'on' : ''}">${v}</button>`).join('')}</div>
    ${chips('who', [['all', '가족 전체'], ...profilesSorted().map(p => [p.id, p.name, p.color])], s.who)}
    ${typeChips('stype', s.type)}
    <div class="pnav"><button data-act="shift" data-d="-1" aria-label="이전">‹</button><b>${label}</b><button data-act="shift" data-d="1" aria-label="다음">›</button></div>
    ${inPeriod ? '' : `<button class="today-link" data-act="toToday">오늘로 돌아가기</button>`}
    <div class="bigrow"><div class="big${M === 'minutes' ? ' tm' : ''}" style="--tc:${s.type === 'all' ? 'var(--ink)' : TYPES[s.type].color}"><strong>${bigNum}</strong><span>${verb}</span></div>
      <div class="seg mseg">${Object.entries(METRIC).map(([k, v]) => `<button data-act="metric" data-v="${k}" class="${M === k ? 'on' : ''}">${v.short}</button>`).join('')}</div></div>
    ${noMin ? `<p class="note">시간을 적지 않은 기록 ${noMin}건은 시간에 들어가지 않아요.</p>` : ''}
    ${noDay ? `<p class="note">날짜를 모르는 기록 ${noDay}건은 기간별 통계에 들어가지 않아요.</p>` : ''}
    ${tiles}${chart}${byProfile}${levels}${books}`;
  setupLine(lineData);
}

/* 꺾은선 그래프 (SVG, 화면 폭에 맞춰 다시 그림) */
let lineRO = null, lineLast = null;
function setupLine(d) {
  lineRO?.disconnect(); lineLast = d;
  const box = $('#lineBox'); if (!d || !box) return;
  drawLine();
  if (window.ResizeObserver) { lineRO = new ResizeObserver(() => drawLine()); lineRO.observe(box); }
}
function niceStep(v) { const p = 10 ** Math.floor(Math.log10(v)); return [1, 2, 2.5, 5, 10].map(m => m * p).find(x => x >= v); }
const fmtN = v => v >= 10000 ? (v / 1000).toFixed(0) + 'k' : v >= 1000 ? (v / 1000).toFixed(1) + 'k' : String(Math.round(v * 10) / 10);
function drawLine() {
  const d = lineLast, box = $('#lineBox'); if (!d || !box) return;
  const W = Math.max(280, box.clientWidth), H = 210, L = 36, R = 10, T = 18, B = 26;
  const n = d.buckets.length, step = (W - L - R) / n, X = i => L + step * (i + 0.5);
  const multi = d.TT.length > 1;
  const keys = multi ? [...d.TT, 'n'] : d.TT;
  const top = Math.max(1, ...d.cnts.map(o => multi ? o.n : o[d.TT[0]]));
  const st = Math.max(1, niceStep(top / 4)), max = st * 4;
  const Y = v => T + (H - T - B) * (1 - v / max);
  const color = k => k === 'n' ? 'var(--ink)' : TYPES[k].color;
  let g = '';
  for (let k = 0; k <= 4; k++) {
    const v = st * k, y = Y(v).toFixed(1);
    g += `<line x1="${L}" x2="${W - R}" y1="${y}" y2="${y}" style="stroke:var(--line)" stroke-width="1"${k ? ' stroke-dasharray="3 4"' : ''}/>
      <text x="${L - 6}" y="${(+y + 4).toFixed(1)}" text-anchor="end" style="fill:var(--mute)" font-size="11">${fmtN(v)}</text>`;
  }
  // 오늘 위치
  const ti = d.buckets.findIndex(b => d.today >= b.a && d.today <= b.z);
  if (ti >= 0) g += `<rect x="${(L + step * ti).toFixed(1)}" y="${T - 6}" width="${step.toFixed(1)}" height="${H - T - B + 6}" style="fill:var(--sun)" opacity=".14" rx="4"/>`;
  for (const k of keys) {
    const pts = d.cnts.map((o, i) => [X(i), Y(o[k])]);
    const path = pts.map(([x, y], i) => `${i ? 'L' : 'M'}${x.toFixed(1)},${y.toFixed(1)}`).join('');
    const main = k === 'n' || !multi;
    if (main && !multi) g += `<path d="${path}L${X(n - 1).toFixed(1)},${Y(0)}L${X(0).toFixed(1)},${Y(0)}Z" style="fill:${color(k)}" opacity=".12"/>`;
    g += `<path d="${path}" fill="none" style="stroke:${color(k)}" stroke-width="${main ? 3 : 2.2}" stroke-linejoin="round" stroke-linecap="round"${k === 'n' ? '' : ''}/>`;
    if (n <= 31) g += pts.map(([x, y]) => `<circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="${main ? (n > 14 ? 2.6 : 4) : (n > 14 ? 1.8 : 3)}" style="fill:${color(k)};stroke:var(--bg)" stroke-width="1.5"/>`).join('');
    if (main && n <= 13) g += d.cnts.map((o, i) => o[k] ? `<text x="${X(i).toFixed(1)}" y="${(Y(o[k]) - 9).toFixed(1)}" text-anchor="middle" font-size="11" font-weight="700" style="fill:var(--ink)">${fmtN(o[k])}</text>` : '').join('');
  }
  g += d.buckets.map((b, i) => b.l || i === ti ? `<text x="${X(i).toFixed(1)}" y="${H - 8}" text-anchor="middle" font-size="11" style="fill:${i === ti ? 'var(--red)' : 'var(--mute)'}" font-weight="${i === ti ? 800 : 400}">${esc(b.l || '•')}</text>` : '').join('');
  g += d.buckets.map((b, i) => {
    const o = d.cnts[i]; const tip = `${b.a === b.z ? fmtShort(b.a) : fmtShort(b.a) + '~' + fmtShort(b.z)}: ${multi ? `합계 ${o.n}${d.U} (` + d.TT.map(k => `${TYPES[k].label} ${o[k]}`).join(', ') + ')' : o[d.TT[0]] + d.U}`;
    return `<rect x="${(L + step * i).toFixed(1)}" y="0" width="${step.toFixed(1)}" height="${H}" fill="transparent" data-act="drill" data-p="${b.drill}" data-a="${b.a}" style="cursor:pointer"><title>${esc(tip)}</title></rect>`;
  }).join('');
  box.innerHTML = `<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" role="img" aria-label="꺾은선 그래프">${g}</svg>`;
}

// 영어책 AR 지수별 (AR 점대)
function levelHtml(rs, s) {
  if (s.type === 'ko') return '';
  if (s.type === 'video') return '';
  const en = rs.filter(r => typeOf(r) === 'en' || typeOf(r) === 'listen');
  if (!en.length) return '';
  const keyOf = b => b?.ar != null && b.ar !== '' ? String(Math.floor(b.ar)) : '';
  const rows = {};
  for (const r of en) {
    const b = state.books.get(r.bookId); const k = keyOf(b);
    const o = (rows[k] ||= { books: 0, pages: 0, read: 0, listen: 0, rp: 0, lp: 0 });
    const lis = typeOf(r) === 'listen';
    if (isDone(r)) { o.books++; o[lis ? 'listen' : 'read']++; }
    const pg = pagesOf(r); o.pages += pg; o[lis ? 'lp' : 'rp'] += pg;
  }
  let keys = Object.keys(rows).filter(k => k !== '').sort((a, b) => a - b);
  if (rows['']) keys.push('');
  const by = s.metric === 'pages' ? 'pages' : 'books';
  const max = Math.max(1, ...keys.map(k => rows[k]?.[by] || 0));
  const doneEn = en.filter(r => isDone(r)).map(r => state.books.get(r.bookId)?.ar).filter(v => v != null && v !== '');
  const avgAr = doneEn.length ? (doneEn.reduce((a, b) => a + +b, 0) / doneEn.length).toFixed(1) : null;
  const both = s.type === 'all';
  return `<div class="lvhead"><h3>영어책 AR 지수별</h3></div>
    ${avgAr ? `<p class="note">이 기간에 완료한 영어책 평균 AR <b>${avgAr}</b></p>` : ''}
    <div class="lvtable">${keys.map(k => {
    const o = rows[k] || { books: 0, pages: 0, read: 0, listen: 0, rp: 0, lp: 0 };
    const lab = k === '' ? 'AR 미입력' : `AR ${k}점대`;
    return `<div class="lvrow${o.books || o.pages ? '' : ' zero'}"><b>${lab}</b>
        <div class="lvbar"><i style="width:${(o[by] / max) * 100}%"></i></div>
        <span><b>${o.books}</b>권 · <b>${o.pages.toLocaleString()}</b>쪽</span>
        ${both && (o.read || o.listen || o.rp || o.lp) ? `<small>읽기 ${o.read}권·${o.rp.toLocaleString()}쪽 / 듣기 ${o.listen}권·${o.lp.toLocaleString()}쪽</small>` : ''}</div>`;
  }).join('')}</div>`;
}

/* ---------- 챌린지 ---------- */
const CH_UNIT = { day: '매일', week: '매주', month: '매월', quarter: '분기마다', custom: '기간 지정' };
const CH_PERIOD = { day: '오늘', week: '이번 주', month: '이번 달', quarter: '이번 분기' };
const CH_PREV = { day: '일', week: '주', month: '달', quarter: '분기' };
function chRange(c, ref = today()) {
  if (c.unit === 'custom') return { a: c.start, z: c.end };
  const pi = periodInfo(c.unit, ref);
  const a = ymd(pi.start);
  return { a: c.start && a < c.start ? c.start : a, z: c.end && ymd(pi.end) > c.end ? c.end : ymd(pi.end) };
}
/* 안 읽은 우리집 책 챌린지: shelf=true, steps=고른 단계들(비어 있으면 모든 단계, ''는 단계 없는 책), type은 책 언어(all|ko|en).
   책마다 '처음 완료한 날'에 한 번만 세므로, 전에 읽은 책을 다시 읽어도 더해지지 않음
   shelfAll=true면 우리집 책장의 모든 책: 전에 읽은 책도 세고, 같은 책은 한 기간(그날·그 주·그 달…)에 한 번만 셈 */
const inShelfCh = (c, b) => !!b.owned && (c.type === 'all' || bookLang(b) === c.type) && (!c.steps?.length || c.steps.includes(b.step || ''));
function firstDone(pid) {
  const m = new Map();
  for (const r of state.reads.values()) if (r.profileId === pid && isBookDone(r) && !(m.get(r.bookId) <= r.date)) m.set(r.bookId, r.date);
  return m;
}
function shelfAllRows(c, pid) { // 기간마다 완료한 책을 한 번씩: [책 id, 날짜]
  const m = new Map();
  for (const r of state.reads.values()) {
    if (r.profileId !== pid || !isBookDone(r) || (c.start && r.date < c.start) || (c.end && r.date > c.end)) continue;
    const b = state.books.get(r.bookId); if (!b || !inShelfCh(c, b)) continue;
    const k = chKey(c, r.date) + '|' + b.id, x = m.get(k);
    if (!x || r.date < x[1]) m.set(k, [b.id, r.date]);
  }
  return [...m.values()];
}
function chUnread(c, pid) { // 이 챌린지에서 아직 안 읽은 책 (shelfAll은 이번 기간에 안 읽은 책)
  const { a, z } = c.shelfAll ? chRange(c) : {};
  const done = c.shelfAll ? new Set(shelfAllRows(c, pid).filter(([, d]) => d >= a && d <= z).map(x => x[0])) : firstDone(pid);
  return [...state.books.values()].filter(b => inShelfCh(c, b) && !done.has(b.id));
}
function chRows(c, pid) { // 챌린지에 더해지는 [날짜, 값]
  if (c.shelfAll) return shelfAllRows(c, pid).map(([, date]) => [date, 1]);
  if (c.shelf) return [...firstDone(pid)].filter(([id]) => { const b = state.books.get(id); return b && inShelfCh(c, b); }).map(([, date]) => [date, 1]);
  const out = [];
  for (const r of state.reads.values()) if (r.profileId === pid && (c.type === 'all' || typeOf(r) === c.type)) out.push([r.date, valueOf(r, c.metric)]);
  return out;
}
const chValue = (c, pid, a, z, rows = chRows(c, pid)) => rows.reduce((s, [d, v]) => d >= a && d <= z ? s + v : s, 0);
const chActive = c => c.unit === 'custom' ? today() <= c.end : (!c.end || today() <= c.end);
const activeChallenges = () => [...state.challenges.values()].filter(chActive).sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
function chHistory(c, pid, n = 6) { // 지난 기간 달성 여부 (오래된 것 → 최근)
  const out = [], rows = chRows(c, pid); let ref = today();
  for (let i = 0; i < n; i++) {
    ref = shiftAnchor(c.unit, ref, -1);
    const { a, z } = chRange(c, ref);
    if (c.start && z < c.start) break;
    out.unshift(chValue(c, pid, a, z, rows) >= c.target);
  }
  return out;
}
function chStreak(c, pid) {
  const { a, z } = chRange(c); const nowOk = chValue(c, pid, a, z) >= c.target;
  const h = chHistory(c, pid, 60); let s = 0;
  for (let i = h.length - 1; i >= 0 && h[i]; i--) s++;
  return s + (nowOk ? 1 : 0);
}
function chPeriodText(c) {
  const t = today();
  if (c.unit === 'custom') {
    if (t < c.start) return `${fmtShort(c.start)} ~ ${fmtShort(c.end)} · 시작까지 ${daysBetween(t, c.start)}일`;
    if (t > c.end) return `${fmtShort(c.start)} ~ ${fmtShort(c.end)} · 끝남`;
    return `${fmtShort(c.start)} ~ ${fmtShort(c.end)} · ${daysBetween(t, c.end) + 1}일 남음`;
  }
  const { a, z } = chRange(c);
  return c.unit === 'day' ? `오늘 ${fmtShort(t)}` : `${CH_PERIOD[c.unit]} ${fmtShort(a)} ~ ${fmtShort(z)} · ${daysBetween(t, z) + 1}일 남음`;
}
const stepLabel = s => s || '단계 없음';
const chShelfText = c => [c.shelfAll ? '우리집 책 모두' : '안 읽은 우리집 책', c.type !== 'all' && LANG_LABEL[c.type], c.steps?.length && [...c.steps].sort(bySteps).map(stepLabel).join(', ')].filter(Boolean).join(' · ');
const chGoalText = c => `${c.unit === 'custom' ? '기간 동안' : CH_UNIT[c.unit]} ${c.target.toLocaleString()}${METRIC[c.metric].unit}${c.shelf ? ` · ${chShelfText(c)}` : c.type !== 'all' ? ` · ${TYPES[c.type].label}` : ''}`;

function chProgressRow(c, p, full = true) {
  const { a, z } = chRange(c);
  const started = today() >= a;
  const v = started ? chValue(c, p.id, a, z) : 0;
  const pct = Math.min(100, Math.round(v / c.target * 100));
  const ok = v >= c.target;
  let extra = '';
  if (full && started && !ok) {
    const left = c.target - v;
    if (c.unit === 'custom' || c.unit === 'month' || c.unit === 'quarter' || c.unit === 'week') {
      const days = Math.max(1, daysBetween(today(), z) + 1);
      extra = `<small>남은 ${left.toLocaleString()}${METRIC[c.metric].unit} · 하루 ${Math.ceil(left / days).toLocaleString()}${METRIC[c.metric].unit}씩</small>`;
    } else extra = `<small>남은 ${left.toLocaleString()}${METRIC[c.metric].unit}</small>`;
  }
  let hist = '';
  if (full && c.unit !== 'custom') {
    const h = chHistory(c, p.id, 6); const st = chStreak(c, p.id);
    hist = `<div class="hist">${h.map(x => `<i class="${x ? 'ok' : ''}"></i>`).join('')}<i class="cur ${ok ? 'ok' : ''}"></i>
      ${st >= 2 ? `<span>${st}${CH_PREV[c.unit]} 연속 달성</span>` : ''}</div>`;
  }
  return `<div class="chp">${avatar(p)}<div class="chbar"><div class="pbar big${ok ? ' ok' : ''}"><i style="width:${pct}%"></i></div>${extra}${hist}</div>
    <b class="${ok ? 'okt' : ''}">${ok ? '달성 ' : ''}${v.toLocaleString()}<small>/${c.target.toLocaleString()}${METRIC[c.metric].unit}</small></b></div>`;
}
const chLeftWord = c => !c.shelfAll ? '안 읽은 책' : c.unit === 'custom' ? '아직 안 읽은 책' : `${CH_PERIOD[c.unit]} 안 읽은 책`;
const chLeftBtn = (c, p) => { if (!c.shelf) return ''; const n = chUnread(c, p.id).length; return n ? `<button class="ghost full shch" data-act="chBooks" data-id="${esc(c.id)}" data-pid="${esc(p.id)}">${esc(p.name)} · ${chLeftWord(c)} ${n}권 보기</button>` : `<p class="note">${esc(p.name)}님은 이 책들을 모두 읽었어요.</p>`; };
// 챌린지에서 고를 수 있는 안 읽은 책 목록. 누르면 바로 기록할 수 있음
function openChBooks(c, pid, limit = 100) {
  const c2 = shelfCounts(pid), p = state.profiles.get(pid); if (!c || !p) return;
  const st = b => shelfState(c2[b.id]), ord = { reading: 0, unread: 1, read: 2 }; // 읽는 중인 책 먼저, 전에 읽은 책은 뒤에
  const list = chUnread(c, pid).sort((a, b) => ord[st(a)] - ord[st(b)] || bySteps(a.step, b.step) || bySteps(a.series, b.series) || byTitle(a, b));
  openSheet(`<h2>${esc(p.name)}님이 ${chLeftWord(c)} ${list.length}권</h2>
    <p class="note">${esc(c.name)} · ${esc(chShelfText(c))}<br>책을 누르고 '완료'로 기록하면 챌린지에 1권이 더해져요.</p>
    <ul class="list">${list.slice(0, limit).map(b => bookRow(b, { reading: '<span class="badge">읽는 중</span>', read: '<span class="badge re">전에 읽음</span>', unread: '' }[st(b)], pid)).join('')}</ul>
    ${list.length > limit ? `<button class="more" data-act="chBooks" data-id="${esc(c.id)}" data-pid="${esc(pid)}" data-n="${limit + 100}">더 보기 (${list.length - limit}권 남음)</button>` : ''}
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">닫기</button></div>`);
}
function challengeCard(c) {
  const ps = profilesSorted().filter(p => c.profileIds.includes(p.id));
  return `<div class="chcard">
    <div class="chtop"><div><b>${esc(c.name)}</b><small>${esc(chGoalText(c))}</small></div>
      <button class="ghost sm" data-act="chEdit" data-id="${esc(c.id)}">수정</button></div>
    <small class="chper">${esc(chPeriodText(c))}</small>${chRewardLine(c)}
    ${ps.map(p => chProgressRow(c, p) + chReady(c, p, p.name) + chLeftBtn(c, p)).join('') || '<p class="note">참여하는 가족이 없어요.</p>'}
  </div>`;
}
function miniChallenge(c, pid) {
  const { a, z } = chRange(c); const started = today() >= a;
  const v = started ? chValue(c, pid, a, z) : 0; const pct = Math.min(100, Math.round(v / c.target * 100)); const ok = v >= c.target;
  return `<button class="mch" data-act="goCh"><span><b>${esc(c.name)}</b><small>${started ? `${v.toLocaleString()} / ${c.target.toLocaleString()}${METRIC[c.metric].unit}` : '시작 전'}${ok ? ' · 달성!' : c.reward ? ` · 보상 ${esc(c.reward)}` : ''}</small></span>
    <span class="pbar${ok ? ' ok' : ''}"><i style="width:${pct}%"></i></span></button>`;
}
function renderChallenges() {
  const el = $('#statsBody');
  const all = [...state.challenges.values()];
  const act = activeChallenges(); const past = all.filter(c => !chActive(c)).sort((a, b) => (b.end || '').localeCompare(a.end || ''));
  el.innerHTML = `
    <div class="wishhead"><div><h2>독서 챌린지</h2><p class="note">매일·매주·매월·분기마다 반복하거나, 방학처럼 기간을 정해 목표를 세워요.</p></div>
      <button class="primary" data-act="chAdd">＋ 만들기</button></div>
    ${act.length ? act.map(challengeCard).join('') : `<div class="chempty"><p>아직 챌린지가 없어요. 예를 들면 이런 걸 해 볼 수 있어요.</p>
      <div class="chips">${[['매일 20쪽', 'day', 'pages', 20], ['매주 5권', 'week', 'books', 5], ['겨울방학 50권', 'custom', 'books', 50], ['매일 영어영상 30분', 'day', 'minutes', 30], ['분기마다 영어 30권', 'quarter', 'books', 30]].map(([l, u, m, n]) =>
      `<button data-act="chPreset" data-u="${u}" data-m="${m}" data-n="${n}" data-l="${esc(l)}">${esc(l)}</button>`).join('')}<button data-act="shelfCh" data-all="1">안 읽은 우리집 책 읽기</button></div></div>`}
    ${past.length ? `<details class="done"><summary>끝난 챌린지 · ${past.length}개</summary>${past.map(c => {
      const ps = profilesSorted().filter(p => c.profileIds.includes(p.id));
      return `<div class="chcard past"><div class="chtop"><div><b>${esc(c.name)}</b><small>${esc(chGoalText(c))} · ${fmtShort(c.start)}~${fmtShort(c.end)}</small></div>
        <button class="ghost sm" data-act="chEdit" data-id="${esc(c.id)}">수정</button></div>
        ${chRewardLine(c)}${ps.map(p => { const v = c.unit === 'custom' ? chValue(c, p.id, c.start, c.end) : 0; return c.unit === 'custom' ? `<div class="chres">${avatar(p)} ${esc(p.name)} <b>${v.toLocaleString()}${METRIC[c.metric].unit}</b> ${v >= c.target ? '<span class="okt">달성</span>' : ''}</div>` : ''; }).join('')}${ps.map(p => chReady(c, p, p.name)).join('')}
      </div>`;
    }).join('')}</details>` : ''}`;
}

function challengeForm(c) {
  const isNew = !c?.id;
  c = { name: '', unit: 'week', start: today(), end: '', metric: 'books', target: 5, type: 'all', profileIds: state.current ? [state.current] : [], ...c };
  return `<h2>${isNew ? '챌린지 만들기' : '챌린지 수정'}</h2>
  <form id="chForm" data-id="${esc(c.id || '')}">
    <label>이름 *<input id="chName" required maxlength="40" value="${esc(c.name)}" placeholder="예: 겨울방학 100권 읽기"></label>
    <label>어떤 챌린지인가요</label>
    ${radios('chKind', [['read', '읽은 만큼'], ['shelfAll', '우리집 책 모두'], ['shelf', '안 읽은 책']], c.shelfAll ? 'shelfAll' : c.shelf ? 'shelf' : 'read')}
    <label>기간</label>
    ${radios('chUnit', [['day', '매일'], ['week', '매주'], ['month', '매월'], ['quarter', '분기'], ['custom', '기간 지정']], c.unit)}
    <p class="note" id="chUnitNote"></p>
    <div class="two">
      <label>시작일<input type="date" id="chStart" value="${esc(c.start || today())}" required></label>
      <label id="chEndLab">끝나는 날<input type="date" id="chEnd" value="${esc(c.end || '')}"></label>
    </div>
    <label>목표</label>
    <div class="goal"><input type="number" id="chTarget" inputmode="numeric" min="1" value="${esc(c.target)}" required>
      <div id="chMetricBox">${radios('chMetric', [['books', '권'], ['pages', '쪽'], ['minutes', '분']], c.metric)}</div><b id="chUnitBooks">권</b></div>
    <div id="chReadBox"><p class="note">권은 '완료'로 기록한 책, 쪽은 읽은(들은) 쪽수, 분은 기록에 적은 시간(읽기·듣기·영상)을 더해요.</p>
    <label>무엇을</label>
    ${radios('chType', [['all', '전체'], ['ko', '한글책'], ['en', '영어책'], ['listen', '집중듣기'], ['video', '영어영상']], c.type)}</div>
    <div id="chShelfBox">
      <p class="note" id="chShelfNote"></p>
      <label>어느 책장</label>
      ${radios('chLang', [['all', '전체'], ['ko', '한글책'], ['en', '영어책']], c.shelf ? c.type : 'all')}
      <label>우리집 단계</label>
      <div id="chSteps" class="pchecks"></div>
      <div id="chLeft"></div>
    </div>
    <label>달성하면 받을 보상 (선택)<input id="chReward" maxlength="60" value="${esc(c.reward || '')}" placeholder="예: 놀이공원 가기, 용돈 5,000원" autocomplete="off"></label>
    <p class="note" id="chRewardNote"></p>
    <label>누가 참여하나요</label>
    <div class="pchecks">${profilesSorted().map(p => `<label class="check"><input type="checkbox" name="chWho" value="${esc(p.id)}"${c.profileIds.includes(p.id) ? ' checked' : ''}>${avatar(p)} ${esc(p.name)}</label>`).join('')}</div>
    <div class="btns">${isNew ? '' : `<button type="button" class="danger" data-act="chDel" data-id="${esc(c.id)}">삭제</button>`}
      <button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary">저장</button></div>
  </form>`;
}
function syncChForm() {
  const u = radioVal('chUnit'); if (!u || !$('#chUnitNote')) return;
  $('#chUnitNote').textContent = u === 'custom' ? '방학처럼 시작일과 끝나는 날을 정해요. 그 기간 전체의 목표예요.'
    : `${CH_UNIT[u]} 새로 시작해요. 끝나는 날은 비워 두면 계속 이어져요.`;
  $('#chEnd').required = u === 'custom';
  const kind = radioVal('chKind'), shelf = kind !== 'read';
  $('#chShelfNote').innerHTML = (kind === 'shelfAll' ? `우리집 책장에 있는 책을 완료하면 1권으로 세요. <b>전에 읽은 책을 다시 읽어도</b> 세고, 같은 책은 ${u === 'custom' ? '챌린지 기간에' : { day: '하루에', week: '한 주에', month: '한 달에', quarter: '한 분기에' }[u]} 한 번만 세요.`
    : '우리집 책장에 있는 책을 <b>처음으로 완료</b>하면 1권으로 세요. 전에 읽은 책을 다시 읽은 것은 세지 않아요.') + ' 영어책은 읽기와 집중듣기 중 하나만 완료해도 돼요.';
  $('#chShelfBox').hidden = $('#chUnitBooks').hidden = !shelf; $('#chReadBox').hidden = $('#chMetricBox').hidden = shelf;
  if (shelf) syncChShelf();
  $('#chRewardNote').textContent = u === 'custom' ? '기간 안에 목표를 채우면 참여한 사람마다 한 번 받아요.' : `${CH_UNIT[u]} 목표를 채울 때마다 참여한 사람마다 한 번씩 받아요.`;
}

let chSteps = []; // 챌린지 창에서 고른 단계들
function openChallenge(c) { chSteps = [...(c?.steps || [])]; openSheet(challengeForm(c)); syncChForm(); }
function syncChShelf() { // 고를 수 있는 단계와, 사람마다 안 읽은 책이 몇 권인지
  const type = radioVal('chLang'), start = $('#chStart').value || today(), custom = radioVal('chUnit') === 'custom';
  const cnt = {}; for (const b of state.books.values()) if (inShelfCh({ type }, b)) cnt[b.step || ''] = (cnt[b.step || ''] || 0) + 1;
  for (const s of chSteps) cnt[s] ||= 0; // 전에 골라 둔 단계는 책이 없어도 보여서 끌 수 있게
  const steps = Object.keys(cnt).sort(bySteps);
  $('#chSteps').innerHTML = steps.some(Boolean) ? steps.map(s => `<label class="check"><input type="checkbox" name="chStep" value="${esc(s)}"${chSteps.includes(s) ? ' checked' : ''}>${esc(stepLabel(s))} <small>${cnt[s]}권</small></label>`).join('')
    + '<p class="note">여러 단계를 함께 고를 수 있어요. 하나도 안 고르면 모든 단계예요.</p>'
    : '<p class="note">단계를 적은 책이 아직 없어요. 책 정보에 「우리집 단계」를 적으면 여기서 고를 수 있어요.</p>';
  const c = { shelf: true, type, steps: chSteps }, target = num($('#chTarget').value) || 0;
  if (radioVal('chKind') === 'shelfAll') { // 전에 읽은 책도 세므로 사람마다 다르지 않음
    const n = [...state.books.values()].filter(b => inShelfCh(c, b)).length;
    $('#chLeft').innerHTML = `<div class="chleft"><span>고른 책 <b>${n}권</b></span><span></span>${n && custom ? `<button type="button" class="ghost sm" data-act="chAllLeft" data-n="${n}">${n}권 모두 읽기</button>` : ''}</div>`
      + (n < target ? '<p class="note warn">고른 책이 목표보다 적어요. 목표를 줄이거나 단계를 더 골라 주세요.</p>' : '');
    return;
  }
  const rows = $$('[name=chWho]:checked').map(x => state.profiles.get(x.value)).filter(Boolean).map(p => {
    const left = chUnread(c, p.id).length; // 기간 지정이면 시작일 뒤에 이미 읽은 책도 목표에 들어감
    return { p, left, max: left + (custom ? chValue(c, p.id, start, $('#chEnd').value || '9999-12-31') : 0) };
  });
  const over = rows.filter(x => x.max < target);
  $('#chLeft').innerHTML = rows.map(({ p, left, max }) => `<div class="chleft">${avatar(p)}<span>${esc(p.name)} · 안 읽은 책 <b>${left}권</b></span>${max && custom ? `<button type="button" class="ghost sm" data-act="chAllLeft" data-n="${max}">${max}권 모두 읽기</button>` : ''}</div>`).join('')
    + (over.length ? `<p class="note warn">${esc(over.map(x => x.p.name).join(', '))}님은 남은 책이 목표보다 적어요. 목표를 줄이거나 단계를 더 골라 주세요.</p>` : '');
}

/* ---------- 보상 (프로필별, 독서량이 목표에 닿으면 받기) ---------- */
const GIFT = '<svg class="gift" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 8h18v4H3zM5 12v9h14v-9M12 8v13"/><path d="M12 8C9 8 7 6.8 7 5a2 2 0 0 1 2-2c2 0 3 2.5 3 5zM12 8c3 0 5-1.2 5-3a2 2 0 0 0-2-2c-2 0-3 2.5-3 5z"/></svg>';
const rewardsOf = p => Object.values(p?.rewards || {}).sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
// 보상 종류 'eng'은 영어책 전체(읽기와 집중듣기). 누적 쪽수 보상에서만 씀
const typeHit = (type, r) => type === 'all' || (type === 'eng' ? ['en', 'listen'].includes(typeOf(r)) : typeOf(r) === type);
const rwAmount = (rw, r) => r && r.date >= rw.start && typeHit(rw.type, r) ? valueOf(r, rw.metric) : 0;
const rwEarned = (rw, v) => rw.repeat === 'every' ? Math.floor(v / rw.target) : (v >= rw.target ? 1 : 0);
// 지금 상태: got(받은 횟수) · wait(받을 수 있는 횟수) · have(다음 보상까지 채운 양) · over(한 번짜리를 이미 받음)
function rwState(rw, pid) {
  let v = 0; for (const r of state.reads.values()) if (r.profileId === pid) v += rwAmount(rw, r);
  const got = (rw.claims || []).length, used = got + (rw.skip || 0), old = rw.fix != null, earned = old ? rw.fix : rwEarned(rw, v);
  const wait = rw.off ? 0 : Math.max(0, earned - used), over = !!rw.off || (old ? !wait : rw.repeat !== 'every' && used > 0);
  const base = rw.repeat === 'every' ? Math.max(earned, used) * rw.target : 0;
  return { v, got, wait, over, have: Math.max(0, v - base) };
}
const rwGoalText = rw => rw.src ? `챌린지 '${rw.src}'` : rw.ms ? `${rwLang(rw)}누적 ${fmtStep(rw.target, rw.metric)}${rw.repeat === 'every' ? '마다' : ' 달성'}` : `${rw.type === 'all' ? '모든 기록' : TYPES[rw.type].label} · ${fmtVal(rw.target, rw.metric)}${rw.repeat === 'every' ? '마다' : ' 채우면 한 번'} · ${fmtShort(rw.start)}부터`;
function saveReward(pid, rw) {
  const p = state.profiles.get(pid); if (!p) return;
  store.put('profiles', { ...p, rewards: { ...(p.rewards || {}), [rw.id]: rw } });
}
/* 누적 단계 보상: 한글책 1만 쪽 · 영어책 1만 쪽 · 100권 단위 (처음 기록부터 모두 더함) */
const PAGE_STEPS = [1, 2, 3, 5, 10, 20, 30, 50].map(n => n * 10000);
const MS = {
  'pages-ko': { metric: 'pages', type: 'ko', lang: '한글책', unit: 10000, label: '한글책 누적 쪽수', steps: PAGE_STEPS },
  'pages-en': { metric: 'pages', type: 'eng', lang: '영어책', unit: 10000, label: '영어책 누적 쪽수', steps: PAGE_STEPS },
  books: { metric: 'books', type: 'all', lang: '', unit: 100, label: '누적 권수', steps: [100, 200, 300, 500, 1000, 2000, 3000] }
};
const msKey = rw => Object.keys(MS).find(k => MS[k].metric === rw.metric && MS[k].type === rw.type); // 나누기 전의 쪽수 보상은 없음
const rwLang = rw => { const l = rw.ms && MS[msKey(rw)]?.lang; return l ? l + ' ' : ''; };
const fmtStep = (n, m) => m === 'pages' && n % 10000 === 0 ? `${(n / 10000).toLocaleString()}만 쪽` : `${n.toLocaleString()}${METRIC[m].unit}`;
const msId = (m, at) => `ms-${m}-${at}`;
const totalOf = (pid, m, type = 'all') => { let v = 0; for (const r of state.reads.values()) if (r.profileId === pid && typeHit(type, r)) v += valueOf(r, m); return v; };
const msTotal = (pid, k) => totalOf(pid, MS[k].metric, MS[k].type);
const msOf = (p, k) => rewardsOf(p).filter(rw => rw.ms && msKey(rw) === k && !rw.off).sort((a, b) => (b.repeat === 'every') - (a.repeat === 'every') || a.target - b.target);
/* v4.16까지는 한글책과 영어책 쪽수를 합쳐 1만 쪽마다 보상을 줬음. 적어 둔 보상을 한글책용·영어책용으로 나눔
   - 예전 보상은 그때까지 달성한 횟수(fix)에서 멈춤: 받은 내역과 아직 안 받은 보상은 그대로 남음
   - 새 보상은 이미 지난 1만 쪽은 건너뛰고(skip) 다음 1만 쪽부터. 합쳐서 이미 달성한 '한 번만' 단계는 다시 만들지 않음
   기록이 다 들어온 뒤에만 불러야 함 (덜 들어오면 지난 횟수를 적게 셈) */
function splitPages() {
  for (const p of state.profiles.values()) {
    const olds = rewardsOf(p).filter(rw => rw.ms && rw.metric === 'pages' && rw.type === 'all' && rw.fix == null && !rw.off);
    if (!olds.length) continue;
    const rewards = { ...p.rewards }, all = totalOf(p.id, 'pages');
    for (const rw of olds) {
      const fix = rwEarned(rw, all), every = rw.repeat === 'every';
      rewards[rw.id] = { ...rw, fix };
      if (every || !fix) for (const k of ['pages-ko', 'pages-en']) {
        const id = msId(k, every ? 'every' : rw.target);
        rewards[id] ||= { id, ms: true, metric: 'pages', type: MS[k].type, target: rw.target, repeat: rw.repeat, text: rw.text, start: '', claims: [], createdAt: rw.createdAt || 0, skip: every ? rwEarned(rw, msTotal(p.id, k)) : 0 };
      }
    }
    store.put('profiles', { ...p, rewards });
  }
}
function msTrack(p, k) {
  const M = MS[k], m = M.metric, v = msTotal(p.id, k), next = (Math.floor(v / M.unit) + 1) * M.unit, list = msOf(p, k);
  const soon = list.filter(rw => rw.repeat === 'every' || rw.target > v);
  return `<div class="mstrack"><div class="mstop"><div><small>${M.label}</small><b>${v.toLocaleString()}${METRIC[m].unit}</b></div>
      <button class="ghost sm" data-act="msEdit" data-pid="${esc(p.id)}" data-m="${k}" aria-label="${M.label} 단계 보상 ${list.length ? '수정' : '적기'}">${list.length ? '단계 보상 수정' : '단계 보상 적기'}</button></div>
    <div class="pbar big"><i style="width:${Math.floor((v % M.unit) / M.unit * 100)}%"></i></div>
    <small class="rwleft">${fmtStep(next, m)}까지 ${(next - v).toLocaleString()}${METRIC[m].unit} 남았어요</small>
    ${soon.length ? `<ul class="mslist">${soon.map(rw => `<li${rw.target === next || rw.repeat === 'every' ? ' class="next"' : ''}><b>${fmtStep(rw.target, m)}${rw.repeat === 'every' ? '마다' : ''}</b><span>${esc(rw.text)}</span></li>`).join('')}</ul>` : ''}</div>`;
}
function msRow(m, at, rw, v) {
  const got = rw?.claims?.length && !rw.off;
  return `<label class="msrow"><span>${fmtStep(at, m)}${got ? '<em>받음</em>' : v >= at ? '<em>달성함</em>' : ''}</span>
    <input name="ms" data-at="${at}" maxlength="60" value="${esc(rw?.off ? '' : rw?.text || '')}" placeholder="보상 (비워 두면 없음)" autocomplete="off"${got ? ' disabled' : ''}></label>`;
}
function msForm(p, k) {
  const M = MS[k], m = M.metric, v = msTotal(p.id, k), rws = p.rewards || {}, ev = rws[msId(k, 'every')], on = ev && !ev.off;
  const steps = [...new Set([...M.steps, ...msOf(p, k).filter(r => r.repeat !== 'every').map(r => r.target)])].sort((a, b) => a - b);
  const passed = Math.floor(v / M.unit);
  return `<h2>${esc(p.name)}의 ${M.label} 보상</h2>
  <form id="msForm" data-pid="${esc(p.id)}" data-m="${k}">
    <p class="note">지금까지 ${M.lang ? M.lang + '은 ' : ''}모두 <b>${v.toLocaleString()}${METRIC[m].unit}</b>이에요. 받고 싶은 단계에만 보상을 적으면 돼요.</p>
    <div class="msevery"><label>${fmtStep(M.unit, m)}마다 매번 받을 보상<input id="msEvery" maxlength="60" value="${esc(on ? ev.text : '')}" placeholder="예: 스티커 1장 (선택)" autocomplete="off"></label>
      ${!on && passed ? `<label class="check"><input type="checkbox" id="msPast">이미 지난 ${passed}번도 받을 수 있게 하기</label>` : ''}</div>
    <label>단계별 특별 보상</label>
    <div id="msRows">${steps.map(at => msRow(m, at, rws[msId(k, at)], v)).join('')}</div>
    <button type="button" class="addline" data-act="msMore">＋ 다른 단계 추가</button>
    <p class="note">매번 받는 보상과 단계별 보상을 둘 다 적으면 그 단계에서 함께 받아요.${m === 'books' ? " '완료'로 기록한 책을 세고, 다시 읽은 책도 1권이에요." : k === 'pages-en' ? ' 영어책은 직접 읽은 쪽수와 집중듣기 쪽수를 모두 더해요.' : ' 한글책 쪽수만 더해요.'}</p>
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary">저장</button></div>
  </form>`;
}
function saveMs(f) {
  const p = state.profiles.get(f.dataset.pid), k = f.dataset.m, { metric: m, type, unit: U } = MS[k]; if (!p) return;
  const rewards = { ...(p.rewards || {}) };
  const set = (key, at, text, repeat, skip = 0) => {
    const id = msId(k, key), old = rewards[id];
    if (!text) { if (old?.claims?.length) rewards[id] = { ...old, off: true }; else delete rewards[id]; return; } // 받은 내역은 남김
    const base = { id, ms: true, metric: m, type, target: at, repeat, start: '', claims: [], createdAt: Date.now(), skip };
    rewards[id] = old && !old.off ? { ...old, text } : old ? { ...old, text, off: false, skip: repeat === 'every' ? Math.max(0, skip - old.claims.length) : 0 } : { ...base, text };
  };
  const rows = $$('#msRows input[name=ms]:not(:disabled)').map(i => ({ at: +i.dataset.at, text: i.value.trim() }));
  for (const row of $$('#msRows .msnew')) {
    const n = num(row.querySelector('[name=msAt]').value), text = row.querySelector('[name=msText]').value.trim();
    if (!n && !text) continue;
    const at = m === 'pages' ? (n || 0) * U : (n || 0);
    if (!at || at % U) { toast(m === 'pages' ? '몇만 쪽인지 숫자로 적어 주세요' : '권수는 100권 단위로 적어 주세요 (예: 700)'); return; }
    if (!text) { toast(`${fmtStep(at, m)} 보상을 적어 주세요`); return; }
    if ($(`#msRows input[data-at="${at}"]`)?.value || rows.some(r => r.at === at && r.text)) { toast(`${fmtStep(at, m)} 보상은 이미 있어요`); return; }
    rows.push({ at, text });
  }
  for (const r of rows.filter(r => !r.text).concat(rows.filter(r => r.text))) set(r.at, r.at, r.text, 'once');
  set('every', U, $('#msEvery').value.trim(), 'every', $('#msPast')?.checked ? 0 : Math.floor(msTotal(p.id, k) / U));
  store.put('profiles', { ...p, rewards });
  closeSheet(); render(); toast('단계 보상을 저장했어요');
}

/* 챌린지 보상: 목표를 채운 기간마다 한 번 */
function chKey(c, date) {
  if (c.unit === 'custom') return c.start;
  const d = parseYmd(date);
  const a = c.unit === 'day' ? date : c.unit === 'week' ? ymd(addDays(d, -((d.getDay() + 6) % 7))) : c.unit === 'month' ? date.slice(0, 7) + '-01' : ymd(new Date(d.getFullYear(), Math.floor(d.getMonth() / 3) * 3, 1));
  return c.start && a < c.start ? c.start : a;
}
function chDoneKeys(c, pid) { // 목표를 채운 기간들의 시작일
  const sum = {};
  for (const [date, v] of chRows(c, pid)) {
    if (!v || (c.start && date < c.start) || (c.end && date > c.end)) continue;
    const k = chKey(c, date); sum[k] = (sum[k] || 0) + v;
  }
  return Object.keys(sum).filter(k => sum[k] >= c.target).sort();
}
function chWait(c, pid) { // 달성했지만 아직 안 받은 기간들 (보상을 적기 전에 끝난 기간은 빼고)
  if (!c.reward || !c.profileIds.includes(pid)) return [];
  const got = new Set((c.claims || []).filter(x => x.pid === pid).map(x => x.key));
  return chDoneKeys(c, pid).filter(k => !got.has(k) && (c.unit === 'custom' || chRange(c, k).z >= (c.rewardFrom || '')));
}
const chWaits = pid => [...state.challenges.values()].map(c => ({ c, keys: chWait(c, pid) })).filter(x => x.keys.length);
const readyBox = (n, act, ids, who = '') => `<div class="rwready"><span>${who ? `${esc(who)}님 ` : ''}목표 달성!${n > 1 ? ` 받을 보상이 ${n}번 있어요` : ' 보상을 받을 수 있어요'}</span>
  <button class="primary sm" data-act="${act}" ${ids}>받았어요</button></div>`;
const chReady = (c, p, who) => { const n = chWait(c, p.id).length; return n ? readyBox(n, 'chClaim', `data-id="${esc(c.id)}" data-pid="${esc(p.id)}"`, who) : ''; };
const chRewardLine = c => c.reward ? `<div class="chrw">${GIFT}<span>달성 보상 <b>${esc(c.reward)}</b></span></div>` : '';

/* 달성 확인: 기록을 저장하기 전·후를 비교해 새로 달성한 것을 찾음 */
function achSnap() {
  const out = {};
  for (const p of state.profiles.values()) out[p.id] = {
    pages: totalOf(p.id, 'pages'), books: totalOf(p.id, 'books'), minutes: totalOf(p.id, 'minutes'),
    ms: Object.fromEntries(Object.keys(MS).map(k => [k, msTotal(p.id, k)])),
    rw: Object.fromEntries(rewardsOf(p).map(rw => [rw.id, rwState(rw, p.id)])),
    ch: Object.fromEntries([...state.challenges.values()].filter(c => c.profileIds.includes(p.id)).map(c => [c.id, chDoneKeys(c, p.id)]))
  };
  return out;
}
function achDiff(before) {
  const now = achSnap(), out = [];
  for (const p of profilesSorted()) {
    const a = before[p.id], b = now[p.id]; if (!a) continue;
    const goals = [], gifts = [];
    for (const k in MS) {
      const { unit: U, metric, lang } = MS[k], n = Math.floor(b.ms[k] / U);
      if (n > Math.floor(a.ms[k] / U)) goals.push([`${lang ? lang + ' ' : ''}누적 ${fmtStep(n * U, metric)}`, '달성']);
    }
    for (const id in b.ch) if (b.ch[id].some(k => !a.ch[id]?.includes(k))) {
      const c = state.challenges.get(id); goals.push([c.name, '챌린지 달성']);
      if (chWait(c, p.id).some(k => !a.ch[id]?.includes(k))) gifts.push(c.reward);
    }
    for (const rw of rewardsOf(p)) if (a.rw[rw.id] && b.rw[rw.id].wait > a.rw[rw.id].wait) {
      gifts.push(rw.text); if (!rw.ms) goals.push([`${rw.type === 'all' ? '' : TYPES[rw.type].label + ' '}${fmtVal(rw.target, rw.metric)}`, '목표 달성']);
    }
    if (goals.length) out.push({ p, goals, gifts });
  }
  return out;
}

/* 축하 화면 + 폭죽 */
const party = { raf: 0, pushed: false };
function celebrate(list) {
  if (!list.length) return;
  // 기록 창이 닫히면서 생기는 '뒤로 가기'가 끝난 다음에 열기
  setTimeout(() => {
    let el = $('#party');
    if (!el) { el = document.createElement('div'); el.id = 'party'; el.className = 'party'; document.body.appendChild(el); }
    const gifts = list.some(x => x.gifts.length);
    el.innerHTML = `<div class="pcard" role="dialog" aria-modal="true" aria-label="축하해요">
      <p class="phi">축하해요!</p>
      ${list.map(({ p, goals, gifts }) => `<div class="pwho">${avatar(p)}<b>${esc(p.name)}</b></div>
        ${goals.map(([t, sub]) => `<p class="pgoal"><strong>${esc(t)}</strong><span>${esc(sub)}</span></p>`).join('')}
        ${gifts.length ? `<div class="pgift">${GIFT}<div><small>받을 보상</small>${gifts.map(g => `<b>${esc(g)}</b>`).join('')}</div></div>` : ''}`).join('')}
      <div class="btns">${gifts ? '<button class="ghost" data-act="partyGo">보상 보기</button>' : ''}<button class="primary" data-act="partyClose">좋아요</button></div></div>
      <canvas aria-hidden="true"></canvas>`;
    el.hidden = false; $('#toast').classList.remove('on');
    party.pushed = !history.state?.modal; if (party.pushed) pushModal();
    el.querySelector('[data-act=partyClose]').focus();
    navigator.vibrate?.([60, 60, 60, 60, 160]);
    fireworks(el.querySelector('canvas'));
  }, 350);
}
function closeParty(fromPop) {
  const el = $('#party'); if (!el || el.hidden) return;
  cancelAnimationFrame(party.raf); el.hidden = true; el.innerHTML = '';
  if (!fromPop && party.pushed) popModal();
}
function fireworks(cv) {
  if (matchMedia('(prefers-reduced-motion:reduce)').matches) return;
  const W = innerWidth, H = innerHeight, k = Math.min(2, devicePixelRatio || 1), g = cv.getContext('2d');
  cv.width = W * k; cv.height = H * k; g.scale(k, k);
  const COL = ['#ff5a45', '#f2b631', '#4f8bff', '#2fc48a', '#a98bff', '#ff8fc7', '#ffffff'], pick = () => COL[Math.floor(Math.random() * COL.length)], rnd = (a, b) => a + Math.random() * (b - a);
  let rockets = [], sparks = [], next = 0, last = performance.now(); const t0 = last;
  const paper = Array.from({ length: 70 }, () => ({ x: rnd(0, W), y: rnd(-H, 0), w: rnd(6, 11), h: rnd(8, 15), vy: rnd(110, 210), sw: rnd(1, 3), a: rnd(0, 6), c: pick() }));
  const burst = (x, y) => {
    const c = pick(), c2 = pick(), n = 46;
    for (let i = 0; i < n; i++) { const a = i / n * Math.PI * 2, v = rnd(.55, 1) * Math.min(W, 460) * .62; sparks.push({ x, y, vx: Math.cos(a) * v, vy: Math.sin(a) * v, life: 1, d: rnd(.65, .95), c: i % 3 ? c : c2 }); }
  };
  const frame = now => {
    const dt = Math.min(.05, (now - last) / 1000), t = (now - t0) / 1000; last = now;
    g.clearRect(0, 0, W, H);
    if (t < 5 && t >= next) { rockets.push({ x: rnd(W * .15, W * .85), y: H, to: rnd(H * .1, H * .38), c: pick() }); next = t + rnd(.25, .55); }
    rockets = rockets.filter(r => {
      r.y -= H * 1.15 * dt; g.strokeStyle = r.c; g.lineWidth = 3; g.lineCap = 'round'; g.beginPath(); g.moveTo(r.x, r.y); g.lineTo(r.x, r.y + 22); g.stroke();
      if (r.y <= r.to) { burst(r.x, r.y); return false; } return true;
    });
    sparks = sparks.filter(s => {
      const f = Math.pow(.18, dt); s.vx *= f; s.vy = s.vy * f + 130 * dt; const px = s.x, py = s.y; s.x += s.vx * dt; s.y += s.vy * dt; s.life -= s.d * dt; if (s.life <= 0) return false;
      g.globalAlpha = Math.min(1, s.life * 1.6); g.strokeStyle = s.c; g.lineWidth = 3; g.beginPath(); g.moveTo(px - s.vx * .03, py - s.vy * .03); g.lineTo(s.x, s.y); g.stroke(); return true;
    });
    g.globalAlpha = 1;
    let falling = false;
    for (const p of paper) {
      p.y += p.vy * dt; p.a += p.sw * 2 * dt; if (p.y > H + 20) { if (t < 4) { p.y = -20; p.x = rnd(0, W); } else continue; }
      falling = true; g.save(); g.translate(p.x + Math.sin(p.a) * 16, p.y); g.rotate(p.a); g.scale(1, Math.cos(p.a * 1.7)); g.fillStyle = p.c; g.fillRect(-p.w / 2, -p.h / 2, p.w, p.h); g.restore();
    }
    if (t < 5 || rockets.length || sparks.length || falling) party.raf = requestAnimationFrame(frame); else g.clearRect(0, 0, W, H);
  };
  party.raf = requestAnimationFrame(frame);
}
function homeRewards(p) {
  const ch = chWaits(p.id).map(({ c }) => ({ rw: { text: c.reward, target: 1, metric: 'books' }, st: { wait: 1, have: 1 } }));
  return ch.concat(rewardsOf(p).map(rw => ({ rw, st: rwState(rw, p.id) })).filter(x => !x.st.over))
    .sort((a, b) => (b.st.wait > 0) - (a.st.wait > 0) || b.st.have / b.rw.target - a.st.have / a.rw.target).slice(0, 3);
}
function miniReward({ rw, st }) {
  const pct = st.wait ? 100 : Math.min(100, Math.floor(st.have / rw.target * 100));
  return `<button class="mch rw${st.wait ? ' ready' : ''}" data-act="goRw"><span class="rwt">${GIFT}<span><b>${esc(rw.text)}</b><small>${st.wait ? '받을 수 있어요!' : `${rwLang(rw)}${fmtVal(st.have, rw.metric)} / ${fmtVal(rw.target, rw.metric)}`}</small></span></span>
    <span class="pbar${st.wait ? ' ok' : ''}"><i style="width:${pct}%"></i></span></button>`;
}
function rewardCard(rw, st, pid) {
  const ids = `data-id="${esc(rw.id)}" data-pid="${esc(pid)}"`;
  const pct = Math.min(100, Math.floor(st.have / rw.target * 100));
  const showBar = !rw.ms && (rw.repeat === 'every' || !st.wait);
  return `<div class="chcard rwcard${st.wait ? ' ready' : ''}">
    <div class="chtop"><div class="rwt">${GIFT}<div><b>${esc(rw.text)}</b><small>${esc(rwGoalText(rw))}</small></div></div>
      ${rw.ms && !msKey(rw) ? '' : `<button class="ghost sm" data-act="${rw.ms ? 'msEdit' : 'rwEdit'}" data-m="${esc(rw.ms ? msKey(rw) : rw.metric)}" ${ids}>수정</button>`}</div>
    ${st.wait ? readyBox(st.wait, 'rwClaim', ids) : ''}
    ${showBar ? `<div class="rwbar"><div class="pbar big"><i style="width:${pct}%"></i></div><b>${fmtVal(st.have, rw.metric)}<small> / ${fmtVal(rw.target, rw.metric)}</small></b></div>
      <small class="rwleft">${rw.start > today() ? `${fmtDate(rw.start)}부터 세기 시작해요` : `${st.wait || st.got ? '다음 보상' : '보상'}까지 ${fmtVal(rw.target - st.have, rw.metric)} 남았어요`}${st.got ? ` · 지금까지 ${st.got}번 받음` : ''}</small>` : ''}
  </div>`;
}
function renderRewards() {
  const ps = profilesSorted().sort((a, b) => (b.id === state.current) - (a.id === state.current));
  $('#statsBody').innerHTML = `
    <h2>독서 보상</h2><p class="note">가족마다 목표 독서량과 보상을 미리 적어 두세요. 기록이 쌓여 목표에 닿으면 폭죽과 함께 알려 줘요.</p>
    <button class="ghost sm" data-act="partyTest">축하 화면 미리 보기</button>
    ${ps.map(p => {
    const all = rewardsOf(p).map(rw => ({ rw, st: rwState(rw, p.id) }));
    const act = all.filter(x => !x.st.over && (!x.rw.ms || x.st.wait)).sort((a, b) => (b.st.wait > 0) - (a.st.wait > 0));
    const chs = chWaits(p.id);
    const n = gotList(p.id).length;
    return `<section class="rwsec"><div class="rwhead">${avatar(p)}<b>${esc(p.name)}</b><button class="ghost sm" data-act="rwAdd" data-pid="${esc(p.id)}">＋ 보상 추가</button></div>
      ${chs.map(({ c, keys }) => `<div class="chcard rwcard ready"><div class="rwt">${GIFT}<div class="chtop"><div><b>${esc(c.reward)}</b><small>챌린지 '${esc(c.name)}'</small></div></div></div>
        ${readyBox(keys.length, 'chClaim', `data-id="${esc(c.id)}" data-pid="${esc(p.id)}"`)}</div>`).join('')}
      ${act.map(({ rw, st }) => rewardCard(rw, st, p.id)).join('')}
      ${Object.keys(MS).map(k => msTrack(p, k)).join('')}
      ${n ? `<button class="gotlink" data-act="goGot" data-pid="${esc(p.id)}">지금까지 받은 보상 ${n}개 보기 ›</button>` : ''}
    </section>`;
  }).join('')}`;
}
/* 받은 보상 모아 보기 (최근 것부터) */
function gotList(pid) {
  const p = state.profiles.get(pid);
  return rewardsOf(p).flatMap(rw => (rw.claims || []).map(c => ({ p, c, sub: rwGoalText(rw), kind: rw.src ? 'ch' : rw.ms ? 'ms' : 'own', undo: 'rwUndo', id: rw.id })))
    .concat([...state.challenges.values()].flatMap(ch => (ch.claims || []).filter(c => c.pid === pid).map(c => ({ p, c, sub: `챌린지 '${ch.name}'`, kind: 'ch', undo: 'chUndo', id: ch.id }))));
}
function renderGot() {
  const s = state.stats; if (s.gotWho !== 'all' && !state.profiles.has(s.gotWho)) s.gotWho = 'all';
  const ps = profilesSorted().filter(p => s.gotWho === 'all' || p.id === s.gotWho);
  const list = ps.flatMap(p => gotList(p.id)).sort((a, b) => b.c.date.localeCompare(a.c.date) || String(b.c.id).localeCompare(String(a.c.id)));
  const wait = ps.reduce((n, p) => n + rewardsOf(p).reduce((x, rw) => x + rwState(rw, p.id).wait, 0) + chWaits(p.id).reduce((x, w) => x + w.keys.length, 0), 0);
  const n = k => list.filter(x => x.kind === k).length;
  const months = {}; for (const x of list) (months[x.c.date.slice(0, 7)] ||= []).push(x);
  $('#statsBody').innerHTML = `
    ${chips('gotWho', [['all', '가족 전체'], ...profilesSorted().map(p => [p.id, p.name, p.color])], s.gotWho)}
    <div class="big"><strong>${list.length}</strong><span>개 받았어요</span></div>
    ${list.length ? `<div class="tiles"><div><b>${n('ms')}</b><span>1만 쪽·100권</span></div><div><b>${n('ch')}</b><span>챌린지</span></div><div><b>${n('own')}</b><span>직접 정함</span></div></div>` : ''}
    ${wait ? `<button class="gotlink ready" data-act="goRw">아직 안 받은 보상이 ${wait}개 있어요 ›</button>` : ''}
    ${Object.entries(months).map(([m, xs]) => `<h3>${+m.slice(0, 4)}년 ${+m.slice(5)}월 · ${xs.length}개</h3><ul class="wlist">${xs.map(x => `<li class="gotrow">${avatar(x.p)}
      <div class="meta"><b>${esc(x.c.text)}</b><small>${s.gotWho === 'all' ? esc(x.p.name) + ' · ' : ''}${esc(x.sub)}</small><small>${fmtDate(x.c.date)}</small></div>
      <button class="ghost sm" data-act="${x.undo}" data-id="${esc(x.id)}" data-pid="${esc(x.p.id)}" data-cid="${esc(x.c.id)}" aria-label="${esc(x.c.text)} 받은 것 취소">취소</button></li>`).join('')}</ul>`).join('')
    || '<p class="empty">아직 받은 보상이 없어요.<br>목표를 달성하고 <b>보상</b>에서 「받았어요」를 누르면 여기에 모여요.</p>'}`;
}
function rewardForm(rw, pid) {
  const isNew = !rw; const p = state.profiles.get(pid);
  rw = rw || { text: '', target: 10, metric: 'books', type: 'all', repeat: 'once', start: today() };
  const lock = (rw.claims || []).length > 0; // 받은 뒤 조건을 바꾸면 횟수 계산이 어긋남
  return `<h2>${isNew ? '보상 추가' : `${esc(p.name)}의 보상 수정`}</h2>
  <form id="rwForm" data-id="${esc(rw.id || '')}" data-pid="${esc(pid)}">
    <label>보상 *<input id="rwText" required maxlength="60" value="${esc(rw.text)}" placeholder="예: 아이스크림, 주말 영화, 용돈 3,000원" autocomplete="off"></label>
    ${isNew ? `<label>누구의 보상인가요</label>
    <div class="pchecks">${profilesSorted().map(x => `<label class="check"><input type="checkbox" name="rwWho" value="${esc(x.id)}"${x.id === pid ? ' checked' : ''}>${avatar(x)} ${esc(x.name)}</label>`).join('')}</div>
    <p class="note">여러 명을 고르면 각자 따로 세요.</p>` : ''}
    ${lock ? '<p class="note"><b>이미 받은 적이 있는 보상이라 이름만 바꿀 수 있어요.</b> 목표를 바꾸고 싶으면 새 보상을 추가해 주세요.</p>' : ''}
    <fieldset class="plain"${lock ? ' disabled' : ''}>
    <label>목표 독서량</label>
    <div class="goal"><input type="number" id="rwTarget" inputmode="numeric" min="1" value="${esc(rw.target)}" required aria-label="목표 독서량">
      ${radios('rwMetric', [['books', '권'], ['pages', '쪽'], ['minutes', '분']], rw.metric)}</div>
    <p class="note">권은 '완료'로 기록한 책(다시 읽은 책도 1권), 쪽은 읽은(들은) 쪽수, 분은 기록에 적은 시간(읽기·듣기·영상)이에요.</p>
    <label>무엇을</label>
    ${radios('rwType', [['all', '전체'], ['ko', '한글책'], ['en', '영어책'], ['listen', '집중듣기'], ['video', '영어영상']], rw.type)}
    <label>몇 번 받나요</label>
    ${radios('rwRepeat', [['once', '한 번만'], ['every', '채울 때마다']], rw.repeat)}
    <label>언제부터 셀까요<input type="date" id="rwStart" value="${esc(rw.start)}" required></label>
    <p class="note">이 날짜부터의 기록만 세요. 예전 기록도 넣으려면 날짜를 앞으로 당겨 주세요.</p>
    </fieldset>
    <div class="btns">${isNew ? '' : `<button type="button" class="danger" data-act="rwDel" data-id="${esc(rw.id)}" data-pid="${esc(pid)}">삭제</button>`}
      <button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary">저장</button></div>
  </form>`;
}

/* ---------- settings ---------- */
function renderSettings() {
  const el = $('#view-settings');
  const counts = {}; for (const r of state.reads.values()) counts[r.profileId] = (counts[r.profileId] || 0) + 1;
  el.innerHTML = `
    <div class="set">
      <h2>프로필</h2>
      <ul class="plist">${profilesSorted().map(p => `<li class="${p.id === state.current ? 'on' : ''}">${avatar(p)}<b>${esc(p.name)}</b><small>${counts[p.id] || 0}회</small>
        <button data-act="editProfile" data-id="${esc(p.id)}">수정</button></li>`).join('') || '<li class="note">프로필이 없어요</li>'}</ul>
      <button class="ghost full" style="margin-top:12px" data-act="addProfile">＋ 프로필 추가</button>
    </div>
    <div class="set"><h2>가족 동기화</h2>${syncHtml()}</div>
    <div class="set">
      <h2>도서관 검색</h2>
      <p class="note">구리시·안성시·평택시 도서관의 소장 여부와 청구기호를 <a href="https://www.data4library.kr/apiUtilization" target="_blank" rel="noopener">도서관 정보나루</a>에서 찾아요. ${libKey() ? '<b>인증키가 저장돼 있어요.</b>' : '무료 인증키를 받아 넣어 주세요. 방법은 README에 있어요.'}</p>
      ${libKeyHtml()}
      ${libKey() ? '<button class="gotlink" data-act="libKeyDel">저장한 인증키 지우기</button>' : ''}
    </div>
    <div class="set">
      <h2>백업</h2>
      <p class="note">기록, 책장, 빌릴 책, 챌린지, 보상을 모두 파일로 저장하거나, 저장한 파일을 다시 불러와요.</p>
      <div class="btns"><button class="ghost" data-act="export">백업 파일 저장</button>
        <button class="ghost" data-act="import">백업 불러오기</button></div>
      <input type="file" id="importFile" accept="application/json,.json" hidden>
    </div>
    <div class="set">
      <h2>홈 화면에 설치</h2>
      ${installEvt ? '<button class="primary full" data-act="install">앱으로 설치하기</button>'
      : '<p class="note">크롬 오른쪽 위 ⋮ 메뉴 → <b>홈 화면에 추가</b>(또는 앱 설치)를 누르면 앱처럼 쓸 수 있어요.</p>'}
    </div>
    <p class="note" style="text-align:center">책발자국 v${APP_VER}</p>`;
}

function syncHtml() {
  if (!HAS_FB) return `<p class="note">지금은 이 폰에만 저장돼요. <code>config.js</code>에 Firebase 설정을 넣으면 가족 폰끼리 기록이 함께 보여요. 방법은 함께 드린 안내서(README)에 있어요.</p>`;
  if (state.mode === 'cloud') {
    const lab = { connecting: '연결 중…', online: '동기화됨', offline: '오프라인 (연결되면 자동으로 올라가요)', error: '오류' }[state.sync] || '';
    return `<p class="note">상태: <b>${lab}</b></p>
      <p class="note">가족 코드 — 다른 가족 폰에서 <b>가족 코드 입력</b>에 넣으세요.</p>
      <div class="code">${esc(fmtCode(store.family || ''))}</div>
      <div class="btns"><button class="ghost" data-act="copyCode">코드 복사</button><button class="danger" data-act="leave">이 폰 연결 끊기</button></div>`;
  }
  return `<p class="note">지금은 이 폰에만 저장돼요. 가족 저장소를 만들면 여러 폰에서 같은 기록을 함께 봐요.</p>
    <div class="btns"><button class="primary" data-act="createFamily">가족 저장소 만들기</button><button class="ghost" data-act="joinFamily">가족 코드 입력</button></div>`;
}

/* ---------- sheet ---------- */
let sheetRefresh = null;
function pushModal() { if (!history.state?.modal) history.pushState({ modal: 1 }, ''); }
function popModal() { if (history.state?.modal) history.back(); }
function openSheet(html, refresh = null) {
  sheetRefresh = refresh;
  $('#sheetBody').innerHTML = html;
  if ($('#sheet').hidden) { $('#sheet').hidden = false; document.body.classList.add('noscroll'); $('#sheetBody').scrollTop = 0; pushModal(); }
}
function closeSheet(fromPop) {
  if ($('#sheet').hidden) return;
  $('#sheet').hidden = true; sheetRefresh = null; document.body.classList.remove('noscroll');
  if (!fromPop) popModal();
}
addEventListener('popstate', () => { closeParty(true); closeScanner(true); closeSheet(true); });

/* ---------- 기록 입력칸 (읽는 중/완료 · 쪽수) ---------- */
// pfx: 'ad'(책 화면) | 'nb'(새 책)
function recFieldsHtml(pfx, { who, kind, status, lang, showDate = true, date = '', minutes = 0 }) {
  return `
    ${showDate ? `<div class="two">
      <label>날짜<input type="date" id="${pfx}Date" value="${esc(date || (pfx === 'nb' ? takePreset() : today()))}" max="${today()}"></label>
      <label>누가<select id="${pfx}Who">${profileOptions(who)}</select></label></div>` : ''}
    <div id="${pfx}KindBox"${lang === 'en' ? '' : ' hidden'}>${radios(pfx + 'Kind', [['read', '읽기'], ['listen', '집중듣기']], kind)}</div>
    ${radios(pfx + 'Status', [['reading', kind === 'listen' ? '듣는 중' : '읽는 중'], ['done', '완료']], status)}
    <label>쪽 <span class="phint" id="${pfx}Hint"></span></label>
    <div class="prange"><input id="${pfx}From" type="number" inputmode="numeric" min="1" placeholder="부터">
      <span>~</span><input id="${pfx}To" type="number" inputmode="numeric" min="1" placeholder="까지"><span>쪽</span><b id="${pfx}Sum"></b></div>
    <label>걸린 시간 (선택)</label>
    ${durHtml(pfx, minutes)}`;
}
// 누가·종류·상태가 바뀌면 쪽 칸을 다시 채움 (직접 고친 값은 그대로 두고 저장)
function prefillRec(pfx, bookId) {
  if (!$('#' + pfx + 'From')) return;
  const b = bookId ? state.books.get(bookId) : null;
  const lang = b ? bookLang(b) : (radioVal('nbLang') || 'ko');
  const kind = lang === 'en' ? (radioVal(pfx + 'Kind') || 'read') : 'read';
  const st = radioVal(pfx + 'Status') || 'done';
  const who = $('#' + pfx + 'Who')?.value || state.current;
  const total = num(b?.pages) || num($('#nbTotal')?.value) || num($('#adTotal')?.value);
  const pr = b ? progressOf(b.id, who, kind) : null;
  const ingLab = document.querySelector(`[data-for="${pfx}Status-reading"]`); if (ingLab) ingLab.textContent = kind === 'listen' ? '듣는 중' : '읽는 중';
  const verb = kind === 'listen' ? '들었어요' : '읽었어요';
  let from = '', to = '', hint = '';
  if (pr) { from = pr.lastPage + 1; to = st === 'done' && total ? total : ''; hint = `지난번 ${pr.lastPage}쪽까지 ${verb} (${fmtRec(pr.date, true)})`; }
  else if (st === 'done') { from = total ? 1 : ''; to = total || ''; hint = total ? '처음부터 끝까지' : '끝까지 다 봤다면 비워 둬도 돼요'; }
  else { from = 1; hint = '어디까지 봤는지 끝 쪽을 적어 주세요'; }
  $('#' + pfx + 'From').value = from; $('#' + pfx + 'To').value = to;
  $('#' + pfx + 'Hint').textContent = hint;
  sumRec(pfx);
}
function sumRec(pfx) {
  const f = num($('#' + pfx + 'From')?.value), t = num($('#' + pfx + 'To')?.value);
  const el = $('#' + pfx + 'Sum'); if (!el) return;
  el.textContent = f && t ? (t >= f ? `= ${t - f + 1}쪽` : '확인') : '';
  el.className = f && t && t < f ? 'bad' : '';
}
// 기록 저장. 성공하면 기록 객체, 아니면 null
function saveRecord(pfx, bookId) {
  const b = state.books.get(bookId);
  const who = $('#' + pfx + 'Who').value, date = $('#' + pfx + 'Date').value || today();
  const kind = bookLang(b) === 'en' ? (radioVal(pfx + 'Kind') || 'read') : 'read';
  const status = radioVal(pfx + 'Status') || 'done';
  let from = num($('#' + pfx + 'From').value), to = num($('#' + pfx + 'To').value);
  const pr = progressOf(bookId, who, kind);
  if (status === 'reading' && !to) { toast('어디까지 봤는지 끝 쪽을 적어 주세요'); $('#' + pfx + 'To').focus(); return null; }
  if (to && !from) from = pr ? pr.lastPage + 1 : 1;
  if (from && !to) { toast('끝 쪽도 적어 주세요'); $('#' + pfx + 'To').focus(); return null; }
  if (from && to && to < from) { toast('끝 쪽이 시작 쪽보다 작아요'); return null; }
  const minutes = durTotal(pfx);
  if (minutes > 24 * 60) { toast('하루 24시간을 넘을 수 없어요'); $('#' + pfx + 'H').focus(); return null; }
  const rec = { id: uid(), bookId, profileId: who, date, kind, status, createdAt: Date.now() };
  if (from && to) { rec.fromPage = from; rec.toPage = to; rec.pages = to - from + 1; }
  else if (!pr) rec.whole = true; // 처음부터 끝까지 한 번에
  else rec.pages = 0;
  if (minutes) rec.minutes = minutes;
  const dup = [...state.reads.values()].some(r => r.bookId === bookId && r.profileId === who && r.date === date && kindOf(r) === kind && (r.status || 'done') === status && (r.fromPage || 0) === (rec.fromPage || 0) && (r.toPage || 0) === (rec.toPage || 0));
  if (dup && !confirm('같은 날짜에 똑같은 기록이 있어요. 한 번 더 추가할까요?')) return null;
  if (bookLang(b) === 'en') LS.set('bf-kind', kind);
  state.cal.sel = date; state.cal.month = date.slice(0, 7);
  if (to && b.pages && to > b.pages) toast(`전체 ${b.pages}쪽보다 큰 쪽이에요. 책 정보의 전체 쪽수를 확인해 주세요.`);
  store.put('reads', rec);
  return rec;
}
/* 저장한 책 기록 고치기 */
const isWhole = r => !!r.whole || (r.status == null && r.pages == null && r.toPage == null); // 쪽 없이 '완료'한 기록
function readEditForm(r) {
  const b = state.books.get(r.bookId), lang = bookLang(b);
  return `<h2>기록 고치기</h2>
  <p class="note">${esc(b?.title || '(삭제된 책)')}</p>
  <form id="readForm" class="addread" data-id="${esc(r.id)}">
    ${recFieldsHtml('er', { who: r.profileId, kind: kindOf(r), status: isDone(r) ? 'done' : 'reading', lang, date: r.date, minutes: r.minutes })}
    ${r.date === NODATE ? '<p class="note">읽은 날짜를 모르는 기록이에요. 날짜를 비워 두면 그대로 있어요.</p>' : ''}
    <div class="btns"><button type="button" class="danger" data-act="delRead" data-id="${esc(r.id)}">삭제</button>
      <button type="button" class="ghost" data-act="book" data-id="${esc(r.bookId)}">취소</button><button class="primary">저장</button></div>
  </form>`;
}
function openReadEdit(id) {
  const r = state.reads.get(id); if (!r) return;
  openSheet(readEditForm(r)); $('#sheetBody').scrollTop = 0;
  if (r.date === NODATE) $('#erDate').value = '';
  $('#erFrom').value = r.fromPage || ''; $('#erTo').value = r.toPage || '';
  $('#erHint').textContent = r.toPage ? '' : pagesOf(r) ? `지금은 ${pagesOf(r)}쪽으로 세고 있어요. 그대로면 비워 두세요` : '모르면 비워 두세요';
  sumRec('er'); durTotal('er');
}
function saveReadEdit(id) {
  const old = state.reads.get(id); if (!old) { toast('이미 지워진 기록이에요'); closeSheet(); return; }
  const b = state.books.get(old.bookId), who = $('#erWho').value, date = $('#erDate').value || old.date;
  const kind = bookLang(b) === 'en' ? (radioVal('erKind') || 'read') : kindOf(old);
  const status = radioVal('erStatus') || 'done', minutes = durTotal('er');
  let from = num($('#erFrom').value), to = num($('#erTo').value);
  const pr = progressOf(old.bookId, who, kind, { ...old, date });
  if (status === 'reading' && !to) { toast('어디까지 봤는지 끝 쪽을 적어 주세요'); $('#erTo').focus(); return; }
  if (to && !from) from = pr ? pr.lastPage + 1 : 1;
  if (from && !to) { toast('끝 쪽도 적어 주세요'); $('#erTo').focus(); return; }
  if (from && to && to < from) { toast('끝 쪽이 시작 쪽보다 작아요'); return; }
  if (minutes > 24 * 60) { toast('하루 24시간을 넘을 수 없어요'); $('#erH').focus(); return; }
  const { fromPage, toPage, pages, whole, minutes: _, ...rest } = old;
  const rec = { ...rest, profileId: who, date, kind, status };
  if (to) { rec.fromPage = from; rec.toPage = to; rec.pages = to - from + 1; }
  else if (isWhole(old)) rec.whole = true;
  else if (!toPage) rec.pages = pages || 0; // 쪽 범위 없이 저장돼 있던 값은 그대로
  else if (!pr) rec.whole = true; // 쪽을 지우면 처음부터 끝까지 읽은 것으로
  else rec.pages = 0;
  if (minutes) rec.minutes = minutes;
  if (date !== NODATE) { state.cal.sel = date; state.cal.month = date.slice(0, 7); }
  store.put('reads', rec); openBook(old.bookId, { kind }); render(); toast('기록을 고쳤어요');
}
function recToast(rec) {
  const p = state.profiles.get(rec.profileId); const v = rec.kind === 'listen' ? '집중듣기' : '읽기', min = rec.minutes ? ` · ${fmtMin(rec.minutes)}` : '';
  if (rec.status === 'reading') return `${p?.name}님 ${v} ${rec.toPage}쪽까지 기록했어요${min}`;
  const n = [...state.reads.values()].filter(r => r.bookId === rec.bookId && r.profileId === rec.profileId && kindOf(r) === rec.kind && isDone(r)).length;
  return `${p?.name}님 ${v} 완료! (${n}번째)${min}`;
}

/* book detail */
function openBook(id, opts = {}) {
  let first = true;
  const draw = () => {
    const b = state.books.get(id); if (!b) { closeSheet(); return; }
    const keep = first ? {} : { date: $('#adDate')?.value, who: $('#adWho')?.value, kind: radioVal('adKind'), status: radioVal('adStatus'), from: $('#adFrom')?.value, to: $('#adTo')?.value, min: durTotal('ad') };
    const who = [keep.who, opts.who].find(x => state.profiles.has(x)) || state.current;
    const lang = bookLang(b);
    const kind = lang === 'en' ? (keep.kind || opts.kind || LS.get('bf-kind', 'read')) : 'read';
    const pr = progressOf(id, who, kind);
    const status = keep.status || (pr ? 'reading' : 'done');
    const rs = [...state.reads.values()].filter(r => r.bookId === id).sort((x, y) => -byDate(x, y));
    const mine = rs.filter(r => r.profileId === who);
    const nRead = mine.filter(r => kindOf(r) === 'read' && isDone(r)).length, nListen = mine.filter(r => kindOf(r) === 'listen' && isDone(r)).length;
    const wp = state.profiles.get(who);
    const groups = profilesSorted().map(p => ({ p, list: rs.filter(r => r.profileId === p.id) })).filter(x => x.list.length);
    const progs = [];
    for (const p of profilesSorted()) for (const k of ['read', 'listen']) { const x = progressOf(id, p.id, k); if (x) progs.push({ p, k, x }); }
    const counts = lang === 'en'
      ? `<div class="count two-c"><div><strong>${nRead}</strong><span>읽기 완료</span></div><div class="ls"><strong>${nListen}</strong><span>집중듣기 완료</span></div><p>${esc(wp?.name || '')}님 기록</p></div>`
      : `<div class="count"><strong>${nRead}</strong><span>번 완료 — ${esc(wp?.name || '')}님</span></div>`;
    const alike = similarBooks({ title: b.title, authors: b.authors, lang }, x => x.id !== id, 20).filter(x => x.score >= LIKELY), nSame = alike.filter(x => norm(x.b.title) === norm(b.title)).length;
    const undo = LS.get('bf-merge', null), canUndo = undo?.keep === id && !state.books.has(undo.gone.id);
    const rateLine = `<div class="rateline"><span>${esc(wp?.name || '')}님 별점</span>${starInput('bkRate', ratingOf(b, who))}</div>`;
    openSheet(`
      ${opts.scanned ? '<p class="found">이미 등록된 책이에요</p>' : ''}
      <div class="bk">${cover(b, 'cv lg')}<div>
        <h2>${esc(b.title)}</h2>${b.series ? `<p class="series">시리즈 · ${esc(b.series)}</p>` : ''}<p>${esc(b.authors || '저자 미입력')}</p>
        <small>${esc([b.publisher || '출판사 미입력', b.pages ? `${b.pages}쪽` : '', b.isbn ? 'ISBN ' + b.isbn : ''].filter(Boolean).join(' · '))}</small>
        <div class="tags">${langTag(lang)}${lvTags(b)}${b.owned ? '<span class="tag own">우리집 책장</span>' : ''}</div>
        </div></div>
      ${alike.length ? `<div class="alike"><span>${nSame ? `제목이 같은 다른 책이 ${nSame}권` : `제목이 비슷한 책이 ${alike.length}권`} 있어요. 같은 책이면 합칠 수 있어요.</span><button class="ghost" data-act="merge" data-id="${esc(id)}">확인하기</button></div>` : ''}
      ${progs.length ? `<div class="progs">${progs.map(({ p, k, x }) => {
      const pct = b.pages ? Math.min(100, Math.round(x.lastPage / b.pages * 100)) : 0;
      return `<div class="prog"><span class="dot" style="background:${esc(p.color)}"></span><b>${esc(p.name)}</b> ${k === 'listen' ? '듣는 중' : '읽는 중'} · ${x.lastPage}쪽까지${b.pages ? ` (${pct}%)` : ''}
          ${b.pages ? `<span class="pbar"><i style="width:${pct}%"></i></span>` : ''}</div>`;
    }).join('')}</div>` : ''}
      ${counts}
      ${rateLine}
      <form id="addRead" class="addread" data-id="${esc(id)}">
        ${recFieldsHtml('ad', { who, kind, status, lang })}
        ${b.pages ? '' : `<label>책 전체 쪽수 (알면 적어 두세요)<input id="adTotal" type="number" inputmode="numeric" min="1" placeholder="예: 120"></label>`}
        <button class="primary">기록하기</button>
      </form>
      <h3>기록 (전체 ${rs.length}건)</h3>
      ${rs.length ? '<p class="note">기록을 누르면 날짜·쪽수·시간을 고칠 수 있어요.</p>' : ''}
      ${groups.length ? groups.map(({ p, list }) => `
        <div class="who"><span class="dot" style="background:${esc(p.color)}"></span>${esc(p.name)} · ${list.length}건 ${starsMini(ratingOf(b, p.id))}</div>
        <ul class="dates">${list.map(r => `<li class="${kindOf(r) === 'listen' && lang === 'en' ? 'ls' : ''}${isDone(r) ? '' : ' ing'}"><button class="ed" data-act="editRead" data-id="${esc(r.id)}" aria-label="이 기록 고치기">${fmtRec(r.date, true)} · ${kindOf(r) === 'listen' && lang === 'en' && isDone(r) ? '듣기 ' : ''}${esc(recLabel(r))}</button><button data-act="delRead" data-id="${esc(r.id)}" aria-label="이 기록 지우기">×</button></li>`).join('')}</ul>`).join('')
        : '<p class="note">아직 기록이 없어요.</p>'}
      <div class="btns">
        <button class="ghost" data-act="toggleOwned" data-id="${esc(id)}">${b.owned ? '책장에서 빼기' : '우리집 책장에 넣기'}</button>
        ${lang === 'en' ? `<button class="ghost" data-act="toggleAudio" data-id="${esc(id)}">${b.audio ? '음원 없음으로 바꾸기' : '음원 있음으로 표시'}</button>` : ''}
        <button class="ghost" data-act="bookWish" data-id="${esc(id)}">빌릴 책에 추가</button>
        <button class="ghost" data-act="merge" data-id="${esc(id)}">다른 책과 합치기</button>
        ${canUndo ? `<button class="ghost" data-act="mergeUndo" data-id="${esc(id)}">합치기 되돌리기</button>` : ''}
      </div>
      <div class="btns" style="margin-top:8px">
        <button class="ghost" data-act="editBook" data-id="${esc(id)}">책 정보 수정</button>
        <button class="danger" data-act="delBook" data-id="${esc(id)}">책 삭제</button>
        <button class="ghost" data-act="closeSheet">닫기</button>
      </div>`, draw);
    if (keep.date) $('#adDate').value = keep.date;
    if (keep.min) setDur('ad', keep.min);
    if (first || keep.from == null) prefillRec('ad', id);
    else { $('#adFrom').value = keep.from; $('#adTo').value = keep.to; prefillHintOnly('ad', id); sumRec('ad'); }
    first = false;
  };
  draw();
}
function prefillHintOnly(pfx, bookId) {
  const f = $('#' + pfx + 'From').value, t = $('#' + pfx + 'To').value;
  prefillRec(pfx, bookId); $('#' + pfx + 'From').value = f; $('#' + pfx + 'To').value = t;
}

/* 두 번 등록된 책 합치기 */
const readsOfBook = id => [...state.reads.values()].filter(r => r.bookId === id);
function openMerge(id) {
  const b = state.books.get(id); if (!b) return;
  const list = similarBooks({ title: b.title, authors: b.authors, lang: bookLang(b) }, x => x.id !== id, 8).map(x => x.b);
  openSheet(`<h2>어떤 책과 합칠까요?</h2>
    <p class="note"><b>${esc(b.title)}</b>과(와) 같은 책을 골라 주세요. 다음 화면에서 확인한 뒤에 합쳐요.</p>
    <div id="mergeForm" data-id="${esc(id)}">
    ${list.length ? `<h3>제목이 비슷한 책</h3>${pickList(list, 'mergePick')}` : ''}
    <h3>직접 찾기</h3>
    <input type="search" id="mgQ" placeholder="제목, 시리즈, 저자" aria-label="합칠 책 찾기" autocomplete="off"><div id="mgHits"></div></div>
    <div class="btns"><button class="ghost" data-act="book" data-id="${esc(id)}">취소</button></div>`);
  $('#sheetBody').scrollTop = 0;
}
// 남길 책: 책장에 있고 단계·시리즈가 적힌 책을 먼저 (엑셀로 넣은 책)
const keepRank = b => (b.needsInfo ? 0 : 8) + (b.owned ? 4 : 0) + (b.step ? 2 : 0) + (b.series ? 1 : 0);
// 남길 책의 내용이 먼저고, 비어 있는 칸만 없어질 책의 내용으로 채움
function mergedBook(a, b) {
  const out = { ...b, ...a, ...pickAR(a, b), owned: !!(a.owned || b.owned), audio: !!(a.audio || b.audio), ratings: { ...(b.ratings || {}), ...(a.ratings || {}) },
    createdAt: Math.min(a.createdAt || Infinity, b.createdAt || Infinity) };
  if (!Number.isFinite(out.createdAt)) delete out.createdAt;
  for (const k of ['authors', 'publisher', 'pages', 'cover', 'pubdate', 'step', 'series', 'lex']) if (a[k] == null || a[k] === '') out[k] = b[k] ?? a[k] ?? null;
  const [isbn, ...rest] = [...new Set([...isbnsOf(a), ...isbnsOf(b)])];
  out.isbn = isbn || ''; if (rest.length) out.isbns = rest; else delete out.isbns;
  out.mergedIds = [...new Set([...(a.mergedIds || []), b.id, ...(b.mergedIds || [])])];
  return out;
}
function openMergeAsk(id1, id2, keepId) {
  const x = state.books.get(id1), y = state.books.get(id2); if (!x || !y || x === y) { toast('이미 지워졌거나 합쳐진 책이에요'); return; }
  const keep = keepId ? state.books.get(keepId) : keepRank(y) > keepRank(x) ? y : x, gone = keep === x ? y : x, m = mergedBook(keep, gone);
  const rk = readsOfBook(keep.id), rg = readsOfBook(gone.id), all = [...rk, ...rg];
  const who = profilesSorted().map(p => [p.name, all.filter(r => r.profileId === p.id).length]).filter(w => w[1]);
  const twice = rk.filter(r => rg.some(g => g.profileId === r.profileId && g.date === r.date && kindOf(g) === kindOf(r))).length;
  const warn = [];
  if (isbnsOf(keep).length && isbnsOf(gone).length) warn.push('두 책의 ISBN이 달라요. 다른 판이거나 다른 책일 수 있으니 확인해 주세요. 합치면 어느 바코드를 찍어도 이 책이 열려요.');
  if (bookLang(keep) !== bookLang(gone)) warn.push(`한글책과 영어책으로 다르게 등록돼 있어요. 합치면 모두 ${LANG_LABEL[bookLang(keep)]}으로 세요.`);
  if (keep.pages && gone.pages && keep.pages !== gone.pages) warn.push(`전체 쪽수는 ${keep.pages}쪽으로 남아요. (없어지는 책은 ${gone.pages}쪽) 쪽수 통계가 조금 달라질 수 있어요.`);
  if (profilesSorted().some(p => ratingOf(keep, p.id) && ratingOf(gone, p.id) && ratingOf(keep, p.id) !== ratingOf(gone, p.id))) warn.push('별점이 서로 다르면 남기는 책의 별점을 써요.');
  if (twice) warn.push(`같은 날 기록이 양쪽에 ${twice}건 있어요. 둘 다 남기니, 두 번 적은 기록이면 합친 뒤에 하나를 지워 주세요.`);
  const row = (k, v) => v ? `<div><dt>${k}</dt><dd>${esc(v)}</dd></div>` : '';
  openSheet(`<h2>이 두 권을 합칠까요?</h2>
    <form id="mergeAsk" data-a="${esc(id1)}" data-b="${esc(id2)}">
    <div class="samebox"><b>어느 책의 제목을 남길까요?</b>
      ${[x, y].map(b => `<label class="check"><input type="radio" name="mgKeep" value="${esc(b.id)}"${b === keep ? ' checked' : ''}><span>${esc(b.title)}<small>${bookLine(b)}</small><small>${b.isbn ? 'ISBN ' + esc(b.isbn) : 'ISBN 없음'} · 읽은 기록 ${readsOfBook(b.id).length}건</small></span></label>`).join('')}
      <p class="note">엑셀 목록을 다시 불러올 거라면 엑셀에 적힌 제목을 남겨 주세요.</p></div>
    <h3>합친 뒤</h3>
    <dl class="mgsum">${row('제목', m.title)}${row('저자', m.authors)}${row('출판사', m.publisher)}${row('시리즈', m.series)}${row('우리집 단계', m.step)}${row('전체 쪽수', m.pages && m.pages + '쪽')}${row('ISBN', isbnsOf(m).join(', '))}
      ${row('읽은 기록', `${all.length}건${who.length ? ` (${who.map(([n, c]) => `${n} ${c}건`).join(', ')})` : ''}`)}</dl>
    <p class="note"><b>읽은 기록은 하나도 지워지지 않아요.</b> 두 책의 기록이 한 책으로 모여요.</p>
    ${warn.length ? `<ul class="mgwarn">${warn.map(w => `<li>${esc(w)}</li>`).join('')}</ul>` : ''}
    <div class="btns"><button type="button" class="ghost" data-act="book" data-id="${esc(id1)}">취소</button><button class="primary">합치기</button></div></form>`);
}
function doMerge(keepId, goneId) {
  const keep = state.books.get(keepId), gone = state.books.get(goneId);
  if (!keep || !gone || keep === gone) { toast('이미 지워졌거나 합쳐진 책이에요'); closeSheet(); return; }
  const after = mergedBook(keep, gone), moved = readsOfBook(goneId);
  LS.set('bf-merge', { keep: keepId, before: keep, after, gone, reads: moved.map(r => r.id) }); // 이 폰에서 마지막으로 합친 것만 되돌릴 수 있음
  store.batch([['put', 'books', after], ...moved.map(r => ['put', 'reads', { ...r, bookId: keepId }]), ['del', 'books', goneId]]);
  openBook(keepId); $('#sheetBody').scrollTop = 0; render(); toast(`한 권으로 합쳤어요. 읽은 기록 ${readsOfBook(keepId).length}건이 모두 있어요`);
}
function undoMerge(id) {
  const u = LS.get('bf-merge', null), now = state.books.get(id);
  if (!now || u?.keep !== id || state.books.has(u.gone.id)) { toast('되돌릴 수 없어요'); return; }
  const back = u.reads.map(x => state.reads.get(x)).filter(r => r?.bookId === id);
  if (!confirm(`'${u.gone.title}'을(를) 다시 따로 둘까요? 그 책에 있던 기록 ${back.length}건도 돌아가요.`)) return;
  const b = { ...now }, same = (p, q) => JSON.stringify(p) === JSON.stringify(q);
  for (const k of Object.keys(u.after)) if (k !== 'updatedAt' && !same(u.before[k], u.after[k]) && same(now[k], u.after[k])) { if (u.before[k] === undefined) delete b[k]; else b[k] = u.before[k]; } // 합친 뒤에 고친 칸은 그대로
  store.batch([['put', 'books', u.gone], ['put', 'books', b], ...back.map(r => ['put', 'reads', { ...r, bookId: u.gone.id }])]);
  LS.del('bf-merge'); openBook(id); render(); toast('다시 두 권으로 나눴어요');
}

const AR_EST_MSG = 'AR은 렉사일로 계산한 추정값이에요. 정확한 AR을 알면 고쳐 주세요.';
const LEX_NONE = '렉사일과 AR을 자동으로 못 찾았어요. 아래에서 확인해 직접 적어 주세요.';
// 렉사일로 AR 추정값을 채움. 직접 적은 AR은 그대로 둠
function estAR(lex) {
  const i = $('#nbAr'), v = lexToAR(lex);
  if (i.value && !i.dataset.est) return v;
  i.value = v ?? ''; i.dataset.est = v == null ? '' : 1; $('#nbArMsg').textContent = v == null ? '' : AR_EST_MSG;
  return v;
}
// 찾은 렉사일 넣기. 직접 적었거나 저장돼 있던 렉사일은 그대로 둠
function fillLex(lex) {
  const i = $('#nbLex');
  if (i.value && !i.dataset.auto) return false;
  i.value = fmtLex(lex); i.dataset.auto = lex == null ? '' : 1; estAR(lex);
  return true;
}

/* new / edit book form. ctx: record(읽은 기록) | shelf(책장) */
function bookForm({ mode, b = {}, status = '', ctx = 'record' }) {
  const isNew = mode === 'new';
  const lang = b.lang || (b.title ? detectLang(b.title) : (ctx === 'shelf' ? state.lib.lang : 'ko'));
  const owned = isNew ? ctx === 'shelf' : !!b.owned;
  const rec = ctx === 'record';
  const kind = LS.get('bf-kind', 'read');
  return `<h2>${isNew ? (rec ? '새 책 기록' : '책장에 책 넣기') : '책 정보 수정'}</h2>
  <form id="bookForm" data-mode="${mode}" data-id="${esc(b.id || '')}">
    <div class="nbtop"><div id="nbCoverBox">${cover(b, 'cv lg')}</div><p id="nbStatus" class="note">${esc(status)}</p></div>
    <label for="nbIsbn">ISBN (바코드 아래 숫자)</label>
    <div class="inrow"><input id="nbIsbn" inputmode="numeric" value="${esc(b.isbn || '')}" ${isNew || !b.isbn ? '' : 'readonly'} placeholder="없으면 비워 두세요">
      ${isNew ? '<button type="button" class="ghost" data-act="lookup">조회</button>' : ''}</div>
    <label>제목 *<input id="nbTitle" required maxlength="200" value="${esc(b.title || '')}" autocomplete="off"></label>
    <div class="two">
      <label>저자<input id="nbAuthors" maxlength="200" value="${esc(b.authors || '')}" autocomplete="off"></label>
      <label>출판사<input id="nbPub" maxlength="100" value="${esc(b.publisher || '')}" autocomplete="off"></label>
    </div>
    <p class="note">같은 제목의 다른 책과 구분하려면 저자와 출판사를 꼭 적어 주세요.</p>
    ${isNew ? `<div id="sameBox"></div><div id="findBox"><button type="button" class="ghost full" data-act="nbFind">우리집 책장에서 직접 찾아 고르기</button></div>` : ''}
    <div class="two">
      <label>전체 쪽수<input id="nbTotal" type="number" inputmode="numeric" min="1" value="${esc(b.pages || '')}" placeholder="선택"></label>
      <div><label>구분</label>${radios('nbLang', [['ko', '한글'], ['en', '영어']], lang)}</div>
    </div>
    <div class="two">
      <label>시리즈 (선택)<input id="nbSeries" maxlength="60" list="nbSeriesList" value="${esc(b.series || '')}" autocomplete="off" placeholder="예: 마법의 시간여행"></label>
      <label>우리집 단계 (선택)<input id="nbStep" maxlength="20" list="nbSteps" value="${esc(b.step || '')}" autocomplete="off" placeholder="예: 1단계"></label>
    </div>
    <datalist id="nbSeriesList">${seriesNames().map(s => `<option value="${esc(s)}">`).join('')}</datalist>
    <datalist id="nbSteps">${stepNames().map(s => `<option value="${esc(s)}">`).join('')}</datalist>
    <div id="enBox" class="two"${lang === 'en' ? '' : ' hidden'}>
      <label>렉사일 지수<input id="nbLex" autocomplete="off" autocapitalize="characters" maxlength="8" value="${esc(fmtLex(b.lex))}" placeholder="예: 470L"></label>
      <label>AR 지수<input id="nbAr" type="number" inputmode="decimal" step="0.1" min="0" max="19.9" value="${esc(b.ar ?? '')}" data-est="${b.arEst ? 1 : ''}" placeholder="예: 2.5"></label>
      <button type="button" class="ghost arfind" data-act="arFind">렉사일·AR 자동 찾기</button>
      <p id="nbArMsg" class="note" role="status">${b.arEst ? AR_EST_MSG : ''}</p>
      <p class="note"><button type="button" class="linkb" data-act="arSite">AR BookFinder에서 정확한 지수 확인</button> (제목을 복사하고 열어요)</p>
      <label class="check au"><input type="checkbox" id="nbAudio"${b.audio ? ' checked' : ''}>음원(CD·MP3·세이펜 등) 있어요</label>
    </div>
    <input type="hidden" id="nbCover" value="${esc(b.cover || '')}">
    <label class="check"><input type="checkbox" id="nbOwned"${owned ? ' checked' : ''}>우리집 책장에 있는 책</label>
    ${isNew ? `<label>별점 (선택)</label>${starInput('nbRate', 0)}` : ''}
    ${isNew ? `<label class="check"><input type="checkbox" id="nbRec"${rec ? ' checked' : ''}>읽은 기록도 남기기</label>
    <div id="recFields" class="addread"${rec ? '' : ' hidden'}>${recFieldsHtml('nb', { who: state.current, kind, status: 'done', lang })}</div>` : ''}
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button>
      <button class="primary">${isNew ? '저장하기' : '저장'}</button></div>
  </form>`;
}

// 새 책 입력 중 제목이 같거나 비슷한 책이 있으면 고르게 함. 직접 찾아 고른 책(data-pick)도 함께 보여 줌
const nbPick = () => { const v = radioVal('nbSame'); return v && v !== 'new' && state.books.has(v) ? v : null; };
function updateSameBox() {
  const box = $('#sameBox'); if (!box) return;
  const title = $('#nbTitle').value.trim(), lang = radioVal('nbLang');
  const isbn = toIsbn13($('#nbIsbn').value), a = $('#nbAuthors').value.trim(), p = $('#nbPub').value.trim();
  const same = titleMatches(title, lang).filter(b => !isbn || !b.isbn);
  const near = similarBooks({ title, authors: a, lang }, b => (!isbn || !b.isbn) && !same.includes(b));
  const picked = state.books.get($('#bookForm').dataset.pick);
  const cands = [...new Set([...(picked ? [picked] : []), ...same, ...near.map(x => x.b)])];
  if (!cands.length) { box.innerHTML = ''; return; }
  // 직접 고른 답만 이어 감. '다른 책이에요'는 그 뒤에 새로운 후보가 나오면 다시 물어봄
  const prev = box.dataset.sel, seen = (box.dataset.seen || '').split('|');
  const kept = prev === 'new' ? cands.every(b => seen.includes(b.id)) : cands.some(b => b.id === prev);
  const must = same.length || near.some(x => x.score >= LIKELY); // 조금만 비슷한 책뿐이면 고르지 않아도 새 책으로 저장
  const sel = kept ? prev : same.find(b => exactSame(b, a, p))?.id || (must ? '' : 'new');
  if (!kept) delete box.dataset.sel;
  const ask = same.length ? `같은 제목의 책이 ${same.length}권 있어요. 어떤 책인가요?` : near.length ? '제목이 비슷한 책이 있어요. 혹시 이 책인가요?' : '이 책으로 저장할게요';
  box.innerHTML = `<div class="samebox"><b>${ask}</b>
    ${cands.map(b => `<label class="check"><input type="radio" name="nbSame" value="${esc(b.id)}"${sel === b.id ? ' checked' : ''}>
      <span>${esc(b.title)}<small>${bookLine(b)}${b.isbn ? ' · ISBN ' + esc(b.isbn) : ''}</small></span></label>`).join('')}
    <label class="check"><input type="radio" name="nbSame" value="new"${sel === 'new' ? ' checked' : ''}><span>다른 책이에요 (새로 등록)</span></label>
    <p class="note" id="sameNote"${sel && sel !== 'new' ? '' : ' hidden'}>고른 책으로 저장돼요. 제목·단계·시리즈는 그대로 두고, 비어 있던 ISBN·표지 같은 칸만 채워요.</p></div>`;
}
function chooseSame(v) {
  const box = $('#sameBox');
  box.dataset.sel = v; box.dataset.seen = $$('[name=nbSame]').map(x => x.value).join('|');
  $('#sameNote').hidden = v === 'new'; prefillRec('nb', nbPick());
}

// 이미 있는 책과 합칠 때: 직접 적은 AR이 추정값보다 먼저
function pickAR(ex, it) {
  const has = b => b.ar != null && b.ar !== '';
  const b = has(it) && !(it.arEst && has(ex)) ? it : ex;
  return { ar: has(b) ? b.ar : null, arEst: has(b) && !!b.arEst };
}

async function openNewBook(isbn = '', ctx = 'record') {
  openSheet(bookForm({ mode: 'new', b: { isbn }, status: isbn ? '책 정보를 찾는 중…' : '', ctx }));
  prefillRec('nb', nbPick());
  if (isbn) await fillLookup(isbn);
  else $('#nbIsbn')?.focus();
}

async function fillLookup(isbn) {
  const st = $('#nbStatus'); if (st) st.textContent = '책 정보를 찾는 중…';
  const info = await lookupIsbn(isbn);
  if (!$('#nbIsbn') || toIsbn13($('#nbIsbn').value) !== isbn) return;
  if (!info) { $('#nbStatus').textContent = '책 정보를 못 찾았어요. 제목·저자·출판사를 직접 입력해 주세요.'; $('#nbTitle')?.focus(); return; }
  $('#nbTitle').value = info.title || ''; $('#nbAuthors').value = info.authors || ''; $('#nbPub').value = info.publisher || '';
  if (info.pages && !$('#nbTotal').value) $('#nbTotal').value = info.pages;
  $('#nbCover').value = info.cover || '';
  $('#nbCoverBox').innerHTML = cover({ title: info.title, cover: info.cover }, 'cv lg');
  $('#nbCoverBox').dataset.pub = info.pubdate || '';
  delete $('#sameBox').dataset.sel;
  setRadio('nbLang', detectLang(info.title));
  $('#nbStatus').textContent = '책 정보를 찾았어요. 맞는지 확인해 주세요.' + (info.pages ? '' : ' 전체 쪽수는 직접 적어 주세요.');
  if (fillLex(info.lex ?? null) && info.lex == null && !$('#nbAr').value && detectLang(info.title) === 'en') $('#nbArMsg').textContent = LEX_NONE;
  updateSameBox(); prefillRec('nb', nbPick());
}

/* profile form */
function profileForm(p) {
  const isNew = !p; p = p || { name: '', color: COLORS[state.profiles.size % COLORS.length] };
  return `<h2>${isNew ? '프로필 추가' : '프로필 수정'}</h2>
  <form id="profileForm" data-id="${esc(p.id || '')}">
    <label>이름<input id="pfName" required maxlength="20" value="${esc(p.name)}" placeholder="예: 엄마, 지우"></label>
    <label>색깔</label>
    <div class="colors">${COLORS.map(c => `<label style="margin:0"><input type="radio" name="pfColor" value="${c}"${c === p.color ? ' checked' : ''}><span style="--c:${c}"></span></label>`).join('')}</div>
    <div class="btns">${isNew ? '' : '<button type="button" class="danger" data-act="delProfile" data-id="' + esc(p.id) + '">삭제</button>'}
      <button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary">저장</button></div>
  </form>`;
}

function pickProfileSheet() {
  openSheet(`<h2>누구의 기록을 볼까요?</h2>
    <ul class="plist">${profilesSorted().map(p => `<li class="${p.id === state.current ? 'on' : ''}">${avatar(p)}<b>${esc(p.name)}</b>
      <button data-act="setProfile" data-id="${esc(p.id)}">선택</button></li>`).join('')}</ul>
    <div class="btns"><button class="ghost" data-act="addProfile">＋ 프로필 추가</button><button class="ghost" data-act="closeSheet">닫기</button></div>`);
}

/* wish (빌릴 책) form */
function wishForm(w = {}) {
  const isNew = !w.id; wfReset(w);
  return `<h2>${isNew ? '빌릴 책 추가' : '빌릴 책 수정'}</h2>
  <form id="wishForm" data-id="${esc(w.id || '')}">
    <label for="wfIsbn">ISBN (알면 넣고 조회, 몰라도 괜찮아요)</label>
    <div class="inrow"><input id="wfIsbn" inputmode="numeric" value="${esc(w.isbn || '')}" placeholder="선택"><button type="button" class="ghost" data-act="wishLookup">조회</button></div>
    <label>제목 *<input id="wfTitle" required maxlength="200" value="${esc(w.title || '')}" data-cover="${esc(w.cover || '')}"></label>
    <div class="two">
      <label>저자<input id="wfAuthors" maxlength="200" value="${esc(w.authors || '')}"></label>
      <label>출판사<input id="wfPub" maxlength="100" value="${esc(w.publisher || '')}"></label>
    </div>
    <div id="wfLib" class="libbox"></div>
    <div class="two">
      <label>도서관<input id="wfLibName" maxlength="60" value="${esc(w.libName || '')}" placeholder="고르면 채워져요"></label>
      <label>청구기호<input id="wfCall" maxlength="200" value="${esc(w.callNo || '')}" placeholder="고르면 채워져요"></label>
    </div>
    <label>빌리는 방법</label>${radios('wfWay', Object.entries(WAYS), w.way || 'direct')}
    <label>구분</label>${radios('wfLang', [['ko', '한글책'], ['en', '영어책']], w.lang || 'ko')}
    <label>메모<input id="wfNote" maxlength="100" value="${esc(w.note || '')}" placeholder="예: 2권부터 빌리기"></label>
    <label>누구<select id="wfWho">${profileOptions(w.profileId || state.current)}</select></label>
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary">${isNew ? '추가' : '저장'}</button></div>
  </form>`;
}
function openWish(w) {
  openSheet(wishForm(w)); renderWF(); $('#sheetBody').scrollTop = 0;
  if (w && !WF.libs.length && WF.areas.length) wfFind();
}

function joinSheet() {
  openSheet(`<h2>가족 코드 입력</h2>
    <p class="note">먼저 쓰던 폰의 <b>가족</b> 탭 → 가족 동기화에 있는 12자리 코드를 넣으세요.${state.reads.size || state.books.size ? ' 이 폰의 기록도 가족 저장소로 합쳐져요.' : ''}</p>
    <form id="joinForm"><input id="joinCode" required autocomplete="off" autocapitalize="characters" placeholder="XXXX-XXXX-XXXX">
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary">연결하기</button></div></form>`);
  setTimeout(() => $('#joinCode')?.focus(), 50);
}

async function startFamily(code, upload) {
  LS.set('bf-family', code);
  try {
    await connectCloud(code, { upload });
    closeSheet(); state.view = 'settings'; render();
    toast('가족 저장소에 연결했어요');
  } catch (e) {
    console.error(e);
    LS.del('bf-family'); store.db = null; store.packs = {}; store.solo = {}; state.mode = 'local'; state.loaded = true; setSync('');
    store.loadLocal(); ensureCurrent(); render();
    toast('연결하지 못했어요: ' + (e.code || e.message || '인터넷 연결을 확인해 주세요'));
  }
}

/* ---------- 책 목록 불러오기 (엑셀 · CSV · PDF · 붙여넣기) ---------- */
const H = {
  title: /제목|도서명|서명|책\s*이름|책명|title|book/i,
  author: /저자|지은이|작가|글쓴이|author|writer/i,
  publisher: /출판사|출판|publisher/i,
  isbn: /isbn/i,
  series: /^(시리즈|총서|전집)(\s*(명|이름|제목))?$|^series(\s*(name|title))?$/i,
  pages: /쪽수|페이지|pages?/i,
  ar: /^(ar|ar\s*지수|ar\s*레벨|ar\s*level|atos|bl)$/i,
  lex: /렉사일|lexile/i,
  audio: /음원|^cd$|mp3|오디오|audio|세이펜/i,
  lang: /언어|구분|language|lang/i
};
const H_STEP = [/우리집\s*단계/, /단계|레벨|등급|level/i];
const cellLang = v => /영|eng|^en$|english/i.test(v) ? 'en' : /한|국|kor|^ko$|korean/i.test(v) ? 'ko' : null;
const langToken = v => /^(영어|영문|영어책|eng|en|english)$/i.test(v) ? 'en' : /^(한글|국문|한글책|국내|ko|kor|korean)$/i.test(v) ? 'ko' : null;
const isJunk = s => !s || /^[\d\s.,\-()/:]+$/.test(s) || /^(page|p\.)\s*\d+/i.test(s);
const findIsbnIn = cells => { for (const c of cells) { const m = String(c).match(/97[89][\d\- ]{10,16}/); if (m) { const v = toIsbn13(m[0]); if (v) return v; } } return ''; };

function rowsToItems(rows, sheetLang = null, loose = false, numTitle = false) { // numTitle: 제목 칸의 '1984' 같은 숫자 제목도 받음
  rows = rows.map(r => r.map(c => String(c ?? '').trim()));
  let hi = -1, stepAt = -1, rest = []; const map = {};
  // 첫 15줄 가운데 칸 이름(제목·저자·출판사 …)이 가장 많은 줄이 머리글. 'Book'이 든 책 제목이나 표 제목을 머리글로 잘못 보지 않게
  const at = (r, re) => r.findIndex(c => re.test(c) && c.length <= 12 && (re === H.series || !H.series.test(c))); // '시리즈 제목' 칸을 책 제목으로 보지 않게
  const score = r => Object.values(H).filter(re => at(r, re) >= 0).length;
  let best = 0;
  rows.slice(0, 15).forEach((r, i) => { if (at(r, H.title) >= 0 && score(r) > best) { best = score(r); hi = i; } });
  if (hi >= 0) {
    const r = rows[hi];
    for (const k in H) { const j = at(r, H[k]); if (j >= 0) map[k] = j; }
    // 음원 칸은 '우리집에 오디오 있는 책'처럼 긴 이름도 읽음. 음원 칸이 여럿이면 '우리집'이 든 칸이 먼저
    const au = r.map((c, j) => j).filter(j => H.audio.test(r[j]) && r[j].length <= 30 && !Object.entries(map).some(([k, v]) => k !== 'audio' && v === j));
    const home = au.find(j => /우리\s*집/.test(r[j])) ?? map.audio ?? au[0]; if (home != null) map.audio = home;
    // 앱이 따로 읽지 않는 칸들. 그중 '레벨·단계' 칸은 우리집 단계로 읽음
    const used = new Set(Object.values(map)); rest = r.map((c, j) => j).filter(j => r[j] && !used.has(j));
    stepAt = H_STEP.map(h => rest.find(j => h.test(r[j]) && r[j].length <= 12)).find(j => j != null) ?? -1;
  }
  const out = [];
  const body = hi >= 0 ? rows.slice(hi + 1) : rows;
  for (const r of body) {
    const nonEmpty = r.filter(Boolean); if (!nonEmpty.length) continue;
    if (hi >= 0 ? nonEmpty.join('|') === rows[hi].filter(Boolean).join('|') : score(r) > 1) continue; // 쪽마다 되풀이되는 머리글
    let title = '', authors = '', publisher = '', lang = sheetLang, isbn = '', pages = null, ar = null, lex = null, audio = null, noAudio = false, blankAudio = false, step = '', series = '', cols = null;
    if (hi >= 0 && !loose) {
      title = r[map.title] || ''; authors = map.author != null ? r[map.author] : ''; publisher = map.publisher != null ? r[map.publisher] : '';
      if (map.isbn != null) isbn = toIsbn13(r[map.isbn]) || '';
      if (map.pages != null) pages = num(String(r[map.pages]).replace(/\D/g, ''));
      if (map.lang != null) lang = cellLang(r[map.lang]) || lang;
      if (map.ar != null) ar = normAR(r[map.ar]);
      if (map.lex != null) lex = normLex(r[map.lex]);
      if (map.audio != null) { audio = yes(r[map.audio]); noAudio = !audio && !!r[map.audio]; blankAudio = !r[map.audio]; }
      if (map.series != null) series = normSeries(r[map.series]);
      if (stepAt >= 0) step = r[stepAt] || '';
      cols = Object.fromEntries(rest.filter(j => j !== stepAt).map(j => [rows[hi][j], r[j] || '']));
    } else {
      const lc = nonEmpty.find(c => langToken(c));
      if (lc) lang = langToken(lc);
      const arAt = nonEmpty.find(c => /^ar\s*\d{1,2}(\.\d)?$/i.test(c)); if (arAt) ar = normAR(arAt);
      const keep = nonEmpty.filter(c => !isJunk(c) && !toIsbn13(c.replace(/\s/g, '')) && !langToken(c) && c !== arAt);
      title = keep[0] || ''; authors = keep[1] && keep[1].length <= 40 ? keep[1] : ''; publisher = keep[2] && keep[2].length <= 30 ? keep[2] : '';
    }
    if (!isbn) isbn = findIsbnIn(r);
    title = title.replace(/^\s*\d+[.)]\s+/, '').trim();
    if ((numTitle && hi >= 0 ? !norm(title) : isJunk(title)) || title.length > 150) continue;
    out.push({ title, authors: authors || '', publisher: publisher || '', isbn, lang, pages, ar, lex, audio, noAudio, blankAudio, audioHead: map.audio != null ? rows[hi][map.audio].replace(/\s+/g, ' ') : '', step, series, stepHead: stepAt >= 0 ? rows[hi][stepAt] : '', cols, langRaw: map.lang != null && hi >= 0 ? r[map.lang] || '' : '' });
  }
  // 있는 책에만 O를 적고 나머지를 비워 둔 파일이면 빈칸은 '없음'. 칸이 통째로 비었거나 X도 섞어 적었으면 빈칸은 '안 적음'
  const marked = out.some(i => i.audio) && !out.some(i => i.noAudio);
  for (const i of out) if (!marked) i.blankAudio = false;
  return out;
}

function parseText(text) {
  // 엑셀에서 첫 줄(칸 이름)까지 복사해 붙였으면 엑셀 파일처럼 칸 이름으로 읽음
  const rows = text.split(/\r?\n/).filter(l => l.trim()).map(l => l.split('\t'));
  if (rows[0]?.length > 1 && rows[0].some(c => H.title.test(c) && c.trim().length <= 12)) return rowsToItems(rows);
  return text.split(/\r?\n/).map(l => l.trim()).filter(Boolean).map(l => {
    const parts = l.split(/\t|\s+\/\s+|\s\|\s/).map(s => s.trim());
    const isbn = findIsbnIn(parts);
    const keep = parts.filter(p => p && !toIsbn13(p.replace(/[\s-]/g, '')));
    return { title: (keep[0] || '').replace(/^\s*\d+[.)]\s+/, ''), authors: keep[1] || '', publisher: keep[2] || '', isbn, lang: null, pages: null };
  }).filter(i => !isJunk(i.title));
}

// 엑셀 파일 열기. 한글 엑셀에서 저장한 CSV(EUC-KR)도 글자가 깨지지 않게 읽음. text: CSV의 날짜를 바꾸지 않고 적힌 글자 그대로
async function openBookFile(file, text = false) {
  if (!window.XLSX) await loadScript(LIB.xlsx);
  const buf = await file.arrayBuffer();
  if (!/\.csv$/i.test(file.name)) return XLSX.read(buf, { type: 'array', cellNF: text });
  let s; try { s = new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch { s = new TextDecoder('euc-kr').decode(buf); }
  return XLSX.read(s, { type: 'string', raw: text });
}
async function parseSheet(file) {
  const wb = await openBookFile(file);
  let out = [];
  for (const sn of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: false });
    out = out.concat(rowsToItems(rows, /영어|영문|english|eng/i.test(sn) ? 'en' : /한글|국내|국문|korean/i.test(sn) ? 'ko' : null));
  }
  return out;
}

async function parsePdf(file) {
  if (!window.pdfjsLib) { await loadScript(LIB.pdf); pdfjsLib.GlobalWorkerOptions.workerSrc = LIB.pdfWorker; }
  const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
  const lines = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const tc = await (await pdf.getPage(p)).getTextContent();
    const rows = [];
    for (const it of tc.items) {
      if (!it.str || !it.str.trim()) continue;
      const x = it.transform[4], y = it.transform[5], h = Math.abs(it.transform[3]) || 10;
      let row = rows.find(r => Math.abs(r.y - y) < Math.max(2, h * 0.4));
      if (!row) { row = { y, items: [] }; rows.push(row); }
      row.items.push({ x, w: it.width || 0, s: it.str, h });
    }
    rows.sort((a, b) => b.y - a.y);
    for (const r of rows) {
      r.items.sort((a, b) => a.x - b.x);
      const cells = []; let cell = null, end = -1e9;
      for (const it of r.items) {
        const gap = it.x - end;
        if (cell && gap < it.h * 0.5) cell.s += (gap > it.h * 0.15 && !cell.s.endsWith(' ') ? ' ' : '') + it.s;
        else { cell = { s: it.s }; cells.push(cell); }
        end = it.x + it.w;
      }
      lines.push(cells.map(c => c.s.replace(/\s+/g, ' ').trim()).filter(Boolean));
    }
  }
  return rowsToItems(lines, null, true);
}

let imp = null;
async function importBooks(file) {
  const name = file.name.toLowerCase();
  toast('파일을 읽는 중…');
  let items;
  try {
    if (name.endsWith('.pdf')) items = await parsePdf(file);
    else if (name.endsWith('.txt')) items = parseText(await file.text());
    else items = await parseSheet(file);
  } catch (e) { console.error(e); toast('파일을 읽지 못했어요. 인터넷 연결과 파일 형식을 확인해 주세요.'); return; }
  previewImport(items, name.endsWith('.pdf') ? 'pdf' : name.endsWith('.txt') ? 'text' : 'sheet');
}

function previewImport(items, from = 'text') {
  const seen = new Set();
  items = items.filter(i => { const k = i.isbn || [norm(i.title), norm(i.authors), norm(i.publisher)].join('|'); if (!norm(i.title) || seen.has(k)) return false; seen.add(k); return true; });
  if (!items.length) { toast('책 제목을 찾지 못했어요'); return; }
  const heads = [...new Set(items.map(i => i.stepHead).filter(Boolean))], cols = [...new Set(items.flatMap(i => Object.keys(i.cols || {})))];
  imp = { items, col: heads.length ? AUTO_COL : '', names: {}, from, over: false, audioOff: true, keep: new Set(), drop: new Set() };
  const hasLang = items.some(i => i.lang);
  const def = hasLang ? 'auto' : state.lib.lang;
  openSheet(`<h2>책 ${items.length}권을 찾았어요</h2>
    <p class="note">넣지 않을 줄은 체크를 끄세요.${from === 'pdf' ? ' PDF는 표 모양에 따라 제목·저자가 섞일 수 있어요. 넣은 뒤 책을 눌러 고칠 수 있어요.' : ''} 제목·저자·출판사가 같은 책은 건너뛰고, 제목만 같고 저자나 출판사가 다르면 다른 책으로 넣어요.</p>
    <label for="imLang">어느 책장에 넣을까요?</label>
    <select id="imLang">
      <option value="ko"${def === 'ko' ? ' selected' : ''}>모두 한글책</option>
      <option value="en"${def === 'en' ? ' selected' : ''}>모두 영어책</option>
      <option value="auto"${def === 'auto' ? ' selected' : ''}>자동 (파일의 구분 칸, 없으면 한글이 있으면 한글책)</option>
    </select>
    ${heads.length || cols.length ? `<label for="imCol">우리집 단계로 읽을 칸</label>
    <select id="imCol"><option value="">읽지 않기</option>
      ${heads.length ? `<option value="${AUTO_COL}" selected>${esc(heads.join(', '))}</option>` : ''}
      ${cols.map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join('')}
    </select>
    <div id="imSteps"></div>` : ''}
    <div id="imDiff"></div>
    <div class="imtools"><span id="imCount"></span><button type="button" data-act="imAll" data-v="1">모두 선택</button><button type="button" data-act="imAll" data-v="0">모두 해제</button></div>
    <ul class="imlist">${items.map((it, i) => `<li><label><input type="checkbox" data-i="${i}" checked>
      <span><b>${esc(it.title)}</b><small>${esc([it.series, it.authors, it.publisher, it.pages ? it.pages + '쪽' : '', it.lex != null ? '렉사일 ' + fmtLex(it.lex) : '', it.ar != null ? 'AR ' + it.ar : '', it.audio ? '음원 있음' : '', it.isbn].filter(Boolean).join(' · '))}</small><small class="ist" data-i="${i}"></small></span>
      <em class="lt" data-i="${i}"></em></label></li>`).join('')}</ul>
    <div class="btns sticky"><button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary" data-act="imDo">책장에 넣기</button></div>`);
  renderImSteps();
}

/* 엑셀의 레벨 값 → 가족이 정한 단계 이름. 파일에 적힌 원래 값은 책에 저장하지 않음 */
const AUTO_COL = '*';
const MAX_STEPS = 60;
const rawStep = it => !imp.col ? '' : String((imp.col === AUTO_COL ? it.step : it.cols?.[imp.col]) ?? '').trim().replace(/\s+/g, ' ');
const importStep = it => { const v = rawStep(it); return v ? normStep(imp.names[v]) : ''; };
// 처음 보여 줄 이름: 지난번에 정한 이름 → 이미 쓰는 단계 이름 → 값에 든 숫자('3' → '3단계'). 겹치면 비워 두고 직접 적게 함
function suggestSteps(raws) {
  const saved = LS.get('bf-steps', {}), known = new Set(stepNames()), names = {}, taken = new Set();
  const own = v => Object.hasOwn(saved, v) ? saved[v] : known.has(normStep(v)) ? normStep(v) : null;
  for (const v of raws) { const n = own(v); if (n != null) { names[v] = n; taken.add(n); } }
  for (const v of raws) if (!Object.hasOwn(names, v)) {
    const ns = v.match(/\d+(\.\d+)?/g), n = ns ? ns.join('~') + '단계' : /[가-힣]/.test(v) ? normStep(v) : '';
    names[v] = taken.has(n) ? '' : n; taken.add(n);
  }
  return names;
}
function renderImSteps() {
  const box = $('#imSteps');
  if (box) {
    const cnt = {}; for (const it of imp.items) { const v = rawStep(it); if (v) cnt[v] = (cnt[v] || 0) + 1; }
    const raws = Object.keys(cnt).sort(bySteps);
    imp.names = raws.length > MAX_STEPS ? {} : suggestSteps(raws);
    box.innerHTML = !imp.col ? '' : raws.length > MAX_STEPS ? `<p class="note warn">이 칸에는 서로 다른 값이 ${raws.length}개나 있어서 단계로 읽지 않아요. 다른 칸을 골라 주세요.</p>`
      : !raws.length ? '<p class="note">이 칸은 모두 비어 있어요.</p>'
        : `<div class="stepbox"><b>단계 이름을 정해 주세요</b>
      <p class="note">왼쪽은 파일에 적힌 값, 오른쪽은 앱에 저장할 이름이에요. 왼쪽 값은 책에 저장하지 않아요. 비워 두면 단계 없이 넣어요.</p>
      <ul>${raws.map(v => `<li><label><span>${esc(v)} <small>${cnt[v]}권</small></span><input class="imname" data-v="${esc(v)}" maxlength="20" value="${esc(imp.names[v])}" placeholder="비어 있음" autocomplete="off"></label></li>`).join('')}</ul>
      <label class="check"><input type="checkbox" id="imOver">이미 단계가 있는 책도 이 파일대로 바꾸기</label></div>`;
  }
  renderImDiff();
}

/* 이미 있는 책과 견주기: 파일의 줄마다 앱의 어느 책인지 한 번에 정함.
   first: 그 책과 짝지어진 첫 줄, sure: 내용을 바꿔도 되는 짝(ISBN이 서로 다르면 다른 판일 수 있어 바꾸지 않음) */
const isbnDiff = (a, b) => !!(a.isbn && b.isbn && !isbnsOf(a).some(x => isbnsOf(b).includes(x)));
function matchImport(mode, over) {
  const byIsbn = new Map(), byTitle = new Map(), used = new Set(), hits = new Map();
  for (const b of state.books.values()) {
    for (const x of isbnsOf(b)) byIsbn.set(x, b);
    const k = norm(b.title); byTitle.has(k) ? byTitle.get(k).push(b) : byTitle.set(k, [b]);
  }
  const link = (i, b, how) => { hits.set(i, { id: b.id, how, first: !used.has(b.id), sure: !used.has(b.id) && !isbnDiff(b, imp.items[i]) }); used.add(b.id); };
  const same = it => (byTitle.get(norm(it.title)) || []).filter(b => bookLang(b) === importLang(it, mode));
  const each = f => imp.items.forEach((it, i) => { if (!hits.has(i)) f(it, i); });
  each((it, i) => { const b = it.isbn && (state.books.get(it.isbn) || byIsbn.get(it.isbn)); if (b) link(i, b, 'isbn'); });
  for (const test of [exactSame, looseSame]) each((it, i) => {
    const rank = b => (used.has(b.id) ? 4 : 0) + (isbnDiff(b, it) ? 2 : 0) + (b.owned ? 0 : 1);
    const b = same(it).filter(b => test(b, it.authors, it.publisher)).sort((a, b) => rank(a) - rank(b))[0];
    if (b) link(i, b, 'text');
  });
  // 엑셀대로 바꿀 때만: 제목이 같은 책이 양쪽에 딱 한 권씩 남았으면 저자나 출판사를 고친 같은 책으로 봄
  if (over) {
    const left = {}; each(it => { const k = importLang(it, mode) + norm(it.title); left[k] = (left[k] || 0) + 1; });
    each((it, i) => {
      const bs = same(it).filter(b => b.owned && !used.has(b.id));
      if (bs.length !== 1 || left[importLang(it, mode) + norm(it.title)] !== 1) return;
      const b = bs[0], differ = k => b[k] && it[k] && norm(b[k]) !== norm(it[k]);
      if (!isbnDiff(b, it) && !(differ('authors') && differ('publisher'))) link(i, b, 'title');
    });
  }
  return { hits, used };
}
// 앱에 적힌 값과 파일의 값이 다른 칸. 앱에서 비어 있는 칸은 원래 채워지고, 파일에서 비어 있는 칸은 그대로 두므로 빼고 봄
function importDiff(b, it, how) {
  const out = [], en = bookLang(b) === 'en', put = (k, name, a, v, f = x => x) => { if (v != null && v !== '' && a != null && a !== '' && a !== v) out.push({ k, v, text: `${name} ${f(a)} → ${f(v)}` }); };
  if (how === 'isbn') put('title', '제목', b.title, it.title);
  put('authors', '저자', b.authors, it.authors); put('publisher', '출판사', b.publisher, it.publisher);
  put('series', '시리즈', b.series, it.series); put('pages', '쪽수', b.pages, it.pages, x => x + '쪽');
  if (en) {
    put('lex', '렉사일', b.lex, it.lex, fmtLex); if (!b.arEst) put('ar', 'AR', b.ar, it.ar);
  }
  return out;
}
// 파일의 음원 칸이 뜻하는 것: true(있음) | false(없음) | null(안 적음). PDF는 빈칸 자리가 어긋날 수 있어 빈칸을 '없음'으로 보지 않음
const fileAudio = it => it.audio ? true : it.noAudio || (it.blankAudio && imp.from !== 'pdf') ? false : null;
function renderImDiff() {
  const box = $('#imDiff'); if (!box) return;
  const mode = $('#imLang').value, opened = !!$('#imGone')?.open;
  const wide = matchImport(mode, true), diffs = [];
  wide.hits.forEach((h, i) => { if (!h.sure) return; const d = importDiff(state.books.get(h.id), imp.items[i], h.how); if (d.length) diffs.push([i, h.id, d]); });
  if (!diffs.length) imp.over = false;
  imp.plan = imp.over ? wide : matchImport(mode, false);
  imp.diffs = new Map(diffs.map(([i, , d]) => [i, d]));
  // 파일에 없는 책: 파일에 들어 있는 언어의 책장만 봄. 불러오기가 읽지 못하는 제목(숫자뿐인 제목 등)은 있는지 알 수 없어 뺌
  let gone = [];
  if (imp.from === 'sheet') {
    const langs = new Set(imp.items.map(it => importLang(it, mode))), byTitle = new Map();
    for (const it of imp.items) { const k = norm(it.title); byTitle.has(k) ? byTitle.get(k).push(it) : byTitle.set(k, [it]); }
    gone = [...state.books.values()].filter(b => b.owned && langs.has(bookLang(b)) && !imp.plan.used.has(b.id) && !isJunk(b.title) && b.title.length <= 150
      && !(byTitle.get(norm(b.title)) || []).some(it => looseSame(b, it.authors, it.publisher) && !isbnDiff(b, it)))
      .sort((a, b) => a.title.localeCompare(b.title, 'ko'));
  }
  const ids = new Set(gone.map(b => b.id)); imp.drop.forEach(id => { if (!ids.has(id)) imp.drop.delete(id); });
  const nRead = {}; if (gone.length) for (const r of state.reads.values()) nRead[r.bookId] = (nRead[r.bookId] || 0) + 1;
  const had = imp.plan.hits.size;
  // 음원: 파일의 음원 칸대로. 있음 → 없음으로 바뀌는 책은 미리 보여 줌
  const au = imp.items.filter(it => it.audioHead && importLang(it, mode) === 'en'), auHeads = [...new Set(au.map(it => it.audioHead))];
  imp.off = new Set(); imp.plan.hits.forEach((h, i) => { const b = state.books.get(h.id); if (h.sure && b.audio && bookLang(b) === 'en' && fileAudio(imp.items[i]) === false) imp.off.add(i); });
  const nAu = v => au.filter(it => fileAudio(it) === v).length;
  box.innerHTML = `${had ? `<p class="note"><b>새 책 ${imp.items.length - had}권 · 이미 있는 책 ${had}권</b></p>` : ''}
    ${au.length ? `<div class="stepbox"><b>음원 칸: ${esc(auHeads.join(', '))}</b><p class="note">영어책 ${[['있음', nAu(true)], ['없음', nAu(false)], ['안 적음', nAu(null)]].filter(x => x[1]).map(([k, n]) => `${k} ${n}권`).join(' · ')}</p>
      ${imp.off.size ? `<label class="check"><input type="checkbox" id="imAudioOff"${imp.audioOff ? ' checked' : ''}><span>앱에는 음원 있음인데 파일에는 없는 ${imp.off.size}권을 음원 없음으로 바꾸기</span></label>
      <ul class="imsub">${[...imp.off].map(i => `<li><span>${esc(state.books.get(imp.plan.hits.get(i).id).title)}</span></li>`).join('')}</ul>` : ''}</div>` : ''}
    ${diffs.length ? `<div class="stepbox"><label class="check"><input type="checkbox" id="imFields"${imp.over ? ' checked' : ''}><span>저자·쪽수·시리즈 등도 이 파일대로 바꾸기 (${diffs.length}권)</span></label>
      <p class="note">앱과 파일에 다르게 적힌 책이에요. 앱에서 직접 고친 내용도 파일 내용으로 바뀌어요. 파일의 빈칸은 앱 내용을 지우지 않아요.</p>
      ${imp.over ? `<ul class="imsub">${diffs.map(([i, id, d]) => `<li><label><input type="checkbox" class="imkeep" data-i="${i}"${imp.keep.has(i) ? '' : ' checked'}>
        <span><b>${esc(state.books.get(id).title)}</b>${d.map(x => `<small>${esc(x.text)}</small>`).join('')}</span></label></li>`).join('')}</ul>
      <p class="note">앱 내용을 그대로 둘 책은 체크를 끄세요.</p>` : ''}</div>` : ''}
    ${gone.length ? `<details class="stepbox" id="imGone"${opened ? ' open' : ''}><summary>책장에 있는데 파일에는 없는 책 ${gone.length}권</summary>
      <p class="note">고른 책만 책장에서 빠지고, 읽은 기록은 남아요. 바코드로 넣은 책처럼 원래 파일에 없던 책도 보여요. 이 파일이 책장 전체 목록이 아니면 고르지 마세요.</p>
      ${['ko', 'en'].map(l => { const bs = gone.filter(b => bookLang(b) === l); return !bs.length ? '' : `<div class="imtools"><span>${LANG_LABEL[l]} ${bs.length}권</span><button type="button" data-act="imGoneAll" data-l="${l}" data-v="1">모두 선택</button><button type="button" data-act="imGoneAll" data-l="${l}" data-v="0">모두 해제</button></div>
      <ul class="imsub">${bs.map(b => `<li><label><input type="checkbox" class="imdrop" data-id="${esc(b.id)}" data-l="${l}"${imp.drop.has(b.id) ? ' checked' : ''}>
        <span><b>${esc(b.title)}</b><small>${esc([b.series, b.authors, b.publisher, b.step, nRead[b.id] ? `읽은 기록 ${nRead[b.id]}건` : ''].filter(Boolean).join(' · '))}</small></span></label></li>`).join('')}</ul>`; }).join('')}</details>` : ''}`;
  updateImport();
}
function importLang(it, mode) { return mode === 'auto' ? (it.lang || detectLang(it.title)) : mode; }
function updateImport() {
  if (!imp || !$('#imLang')) return;
  const mode = $('#imLang').value;
  $$('.imlist .lt').forEach(e => { const l = importLang(imp.items[+e.dataset.i], mode); e.textContent = l === 'en' ? '영어' : '한글'; e.className = 'lt tag ' + l; });
  $$('.imlist .ist').forEach(e => { e.textContent = importStep(imp.items[+e.dataset.i]); });
  $('#imCount').textContent = `넣을 책 ${$$('.imlist input:checked').length}권`;
  const n = imp.drop.size; $('[data-act=imDo]').textContent = n ? `넣고 ${n}권 빼기` : '책장에 넣기';
}
function doImport() {
  const drop = [...imp.drop].map(id => state.books.get(id)).filter(b => b?.owned);
  if (drop.length && !confirm(`고른 ${drop.length}권을 책장에서 뺄까요? 읽은 기록은 그대로 남아요.`)) return;
  $$('.imname').forEach(i => { imp.names[i.dataset.v] = normStep(i.value); });
  if (Object.keys(imp.names).length) LS.set('bf-steps', { ...LS.get('bf-steps', {}), ...imp.names }); // 이 폰에만 기억
  const over = !!$('#imOver')?.checked;
  const mode = $('#imLang').value; let add = 0, skip = 0, stepped = 0, changed = 0; const langs = { ko: 0, en: 0 };
  for (const cb of $$('.imlist input:checked')) {
    const i = +cb.dataset.i, it = imp.items[i]; const lang = importLang(it, mode), step = importStep(it) || null;
    const hit = imp.plan.hits.get(i), ex = state.books.get(hit?.id) || findLoose({ ...it, lang }); // 뒤쪽은 방금 넣은 책과 겹치는 줄
    if (ex) {
      const upd = { ...ex, authors: ex.authors || it.authors, publisher: ex.publisher || it.publisher, pages: ex.pages || it.pages || null, ...(ex.arEst ? pickAR(ex, it) : { ar: ex.ar ?? it.ar ?? null }), lex: ex.lex ?? it.lex ?? null, audio: !!(ex.audio || it.audio) && !(imp.audioOff && imp.off.has(i)), step: (over && hit?.first && step) || ex.step || step, series: ex.series || it.series || null };
      if (hit?.sure && !ex.isbn && it.isbn) upd.isbn = it.isbn;
      const diff = imp.over && hit?.sure && !imp.keep.has(i) && imp.diffs.get(i);
      if (diff) {
        for (const d of diff) upd[d.k] = d.v;
        if (upd.arEst && diff.some(d => d.k === 'lex')) { upd.ar = lexToAR(upd.lex); upd.arEst = upd.ar != null; } // 추정 AR은 새 렉사일로 다시 계산
        changed++;
      }
      if (upd.step !== (ex.step || null)) stepped++;
      if (ex.owned) { skip++; if (['title', 'isbn', 'authors', 'publisher', 'pages', 'ar', 'lex', 'audio', 'step', 'series'].some(k => (upd[k] ?? null) !== (ex[k] ?? null))) store.put('books', upd); continue; }
      store.put('books', { ...upd, owned: true });
    }
    else store.put('books', { id: it.isbn || 'm-' + uid(), isbn: it.isbn || '', title: it.title, authors: it.authors || '', publisher: it.publisher || '', pages: it.pages || null, ar: lang === 'en' ? it.ar ?? null : null, lex: lang === 'en' ? it.lex ?? null : null, audio: lang === 'en' && !!it.audio, cover: '', lang, step, series: it.series || null, owned: true, createdAt: Date.now() });
    if (!ex && step) stepped++;
    add++; langs[lang]++;
  }
  for (const b of drop) store.put('books', { ...state.books.get(b.id), owned: false });
  imp = null; closeSheet();
  state.lib.lang = langs.en > langs.ko ? 'en' : (langs.ko ? 'ko' : state.lib.lang);
  render();
  toast([add || !(changed || drop.length || stepped) ? `${add}권을 책장에 넣었어요${skip ? ` (이미 있던 ${skip}권 제외)` : ''}` : '', changed ? `${changed}권의 내용을 파일대로 바꿨어요` : '',
    stepped ? `${stepped}권에 단계를 적었어요` : '', drop.length ? `${drop.length}권을 책장에서 뺐어요` : ''].filter(Boolean).join(' · '));
}

function pasteSheet() {
  openSheet(`<h2>목록 붙여넣기</h2>
    <p class="note">한 줄에 한 권씩 적어요. <b>제목 / 저자 / 출판사</b>처럼 빗금으로 나누거나, 엑셀에서 칸째 복사해 붙여도 돼요.</p>
    <textarea id="pasteText" rows="10" placeholder="구름빵 / 백희나 / 한솔수북&#10;Frog and Toad Are Friends / Arnold Lobel&#10;어린 왕자 / 생텍쥐페리 / 문학동네"></textarea>
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary" data-act="pasteGo">목록 확인</button></div>`);
  setTimeout(() => $('#pasteText')?.focus(), 50);
}

/* ---------- 그동안 읽은 책과 본 영어영상을 엑셀로 넣기 (지난 기록) ----------
   책장 불러오기와 달리 책이 아니라 '읽은 기록'을 만듦. 처음 보는 책은 기록과 함께 등록함(책장에는 고른 때만).
   같은 파일을 다시 넣어도 기록이 두 번 생기지 않게, 이미 있는 완료 기록과 하나씩 짝지어 남는 것만 넣음 */
const RC = {
  date: [/(완독|완료|끝|종료|다읽은|읽은|본|시청).*(일|날|date)|^(end|finish)/i, /^(독서일|날짜|일자|date)/i, /날짜|일자|기간|date/i],
  who: [/^(읽은)?(사람|이|아이|자녀)$|^(이름|성명|독자|누가|누구|가족|학생|프로필|reader|who|name)/i],
  kind: [/^(종류|유형|방법|방식|활동|읽기방법|독서방법|읽기\/듣기|kind|type)/i],
  listen: [/집중듣기|^듣기/],
  done: [/^(읽음|읽었|완독|완료|독서여부|읽은여부|읽기여부|상태|진행)/],
  count: [/횟수|회독|번읽|^몇번|반복|^count/i],
  min: [/시간|minute|러닝타임|^분$/i],
  note: [/^(메모|비고|참고|note|memo)/i],
  rate: [/별점|평점|평가|rating/i],
  own: [/^우리집|^소장|^보유/]
};
// 책 제목 앞에 [글자+숫자]로 붙여 둔 단계 표시. '[세트]' 같은 말은 제목의 일부로 봄
// 뒤에 ' - 갈래'가 붙어도 됨: [글자+숫자 - 갈래]
const LEVEL_HEAD = /^\[\s*([a-z]{0,4}\s?-?\d{1,2}(?:[.\-]\d{1,2})?)\s*(?:[-–—:,\/]\s*([^\]]{1,20}?)\s*)?\]\s*/i;
const bareTitle = t => String(t || '').replace(LEVEL_HEAD, '') || String(t || '');
const NOT_MIN = /시작|끝|종료|시각/;
const NOT_READ_DATE = /시작|구입|구매|산날|대출|빌린|반납|출판|출간|발행|등록|생일|start/i;
const pickCol = (keys, list, not) => { for (const re of list) { const k = keys.find(k => { const h = k.replace(/\s/g, ''); return h.length <= 16 && re.test(h) && !not?.test(h); }); if (k) return k; } return ''; };
const realDay = (y, m, d) => { const x = new Date(y, m - 1, d); return x.getFullYear() === y && x.getMonth() === m - 1 && x.getDate() === d ? ymd(x) : null; };
// 엑셀에 적힌 날짜 읽기 → { date, rough(달·연도만 적힘) } | { md:[월, 일] }(연도 없음) | null(못 읽음)
function readDate(v, old1904 = false) {
  let s = String(v ?? '').trim(); if (!s) return null;
  const span = s.split(/\s*[~∼〜～]\s*/).filter(Boolean); // '3/1~3/5'는 다 읽은 날
  if (span.length > 1) { const z = readDate(span.at(-1).replace(/^(\d{1,2})\.(\d{1,2})\.?$/, '$1/$2'), old1904), a = readDate(span[0], old1904); return z?.md && a?.date ? pastDay(+a.date.slice(0, 4), z.md) : z; }
  const ok = (y, m, d, rough = false) => { const date = realDay(y, m, d); return date && date <= today() && y >= 1950 ? { date, rough } : null; };
  if (/^\d+(\.\d+)?$/.test(s)) {
    const n = +s; let m;
    if ((m = s.match(/^(\d{4})(\d\d)(\d\d)$/))) return ok(+m[1], +m[2], +m[3]);
    if ((m = s.match(/^(\d\d)(\d\d)(\d\d)$/))) return ok(2000 + +m[1], +m[2], +m[3]);
    if (/^(19|20)\d\d$/.test(s)) return ok(n, 1, 1, true);
    if (n >= 20000 && n < 80000) { const d = new Date(Date.UTC(1899, 11, 30) + (Math.floor(n) + (old1904 ? 1462 : 0)) * 864e5); return ok(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()); }
    return null;
  }
  let m = s.match(/(\d{4})\D{1,3}(\d{1,2})\D{1,3}(\d{1,2})(?!\d)/); if (m) return ok(+m[1], +m[2], +m[3]);
  if ((m = s.match(/^(\d{4})\D{1,3}(\d{1,2})\D{0,3}$/))) return ok(+m[1], +m[2], 1, true);
  if ((m = s.match(/^(\d{4})\s*년/))) return ok(+m[1], 1, 1, true);
  if ((m = s.match(/^['’]?(\d{1,2})\s*[.\/\-년]\s*(\d{1,2})\s*[.\/\-월]\s*(\d{1,2})(?!\d)/))) {
    const [a, b, c] = m.slice(1).map(Number); // 25/3/5 또는 3/5/25
    return (a >= 10 && ok(2000 + a, b, c)) || ok(2000 + c, a, b) || ok(2000 + a, b, c);
  }
  if ((m = s.match(/^(\d{1,2})\s*[.\/\-월]\s*(\d{1,2})(?!\d)/))) return +m[1] >= 1 && +m[1] <= 12 && +m[2] >= 1 && +m[2] <= 31 ? { md: [+m[1], +m[2]] } : null;
  return null;
}
// 연도가 없는 날짜. 그해로 하면 아직 오지 않은 날이면 지난해로
function pastDay(y, [m, d]) { let x = realDay(y, m, d); if (!x || x > today()) x = realDay(y - 1, m, d); return x && x <= today() ? { date: x } : null; }
// 걸린 시간 → 분. 단위 없이 숫자만 있으면 hour가 true일 때 시간, 아니면 분
function readMin(v, hour = false) {
  const s = String(v ?? '').trim(), cap = n => Math.round(n) || 0; let m;
  if ((m = s.match(/^(\d+):(\d\d)/))) return cap(+m[1] * 60 + +m[2]);
  if ((m = s.match(/(\d+(?:\.\d+)?)\s*(?:시간|h)/i))) return cap(+m[1] * 60 + (/시간\s*반/.test(s) ? 30 : +(s.match(/(\d+)\s*(?:분|m)/i)?.[1]) || 0));
  const n = parseFloat(s); return n > 0 ? cap(hour && !/분|m/i.test(s) ? n * 60 : n) : 0;
}
// 방법·구분 칸의 말 → 'read' | 'listen' | 'video' | ''(모르는 말)
const kindText = v => { v = String(v || ''); return /영상|video|dvd|영화/i.test(v) ? 'video' : /읽기|reading/i.test(v) ? 'read' : /집중\s*듣기|^\s*듣기|listen/i.test(v) ? 'listen' : ''; };
// 별점 칸: 숫자, ★, 또는 '재미있다' 같은 말
const readRate = v => {
  const s = String(v ?? '').trim(), w = s.replace(/\s/g, ''); if (!s) return 0;
  const very = /^(아주|매우|정말|너무|무척)/.test(w);
  if (/재미(가)?(없|업)/.test(w)) return very ? 1 : 2;
  if (/재미(가)?있|재밌/.test(w)) return very ? 5 : 4;
  if (/^보통|^그저/.test(w)) return 3;
  const stars = (s.match(/[★⭐]/g) || []).length, n = stars || Math.round(parseFloat(s)); return n >= 1 && n <= 5 ? n : 0;
};
const profileByName = v => { const n = norm(v); return n ? profilesSorted().find(p => norm(p.name) === n) || null : null; };

// 칸 이름이 없는 목록: 날짜와 가족 이름으로 보이는 칸을 먼저 떼어 냄
function looseReads(rows, lang) {
  return rows.flatMap(r => {
    const cols = {}, keep = [];
    for (const c of r.map(c => String(c ?? '').trim()).filter(Boolean)) {
      if (!cols['날짜'] && (/^\d{5}(\.\d+)?$|\d.*[.\/\-년월~].*\d/.test(c)) && c.length <= 30 && !toIsbn13(c) && !/[a-z]{2}/i.test(c) && readDate(c)) cols['날짜'] = c;
      else if (!cols['이름'] && profileByName(c)) cols['이름'] = c;
      else if (!cols['시간'] && /^(\d+(\.\d+)?\s*시간(\s*(반|\d+\s*분))?|\d+\s*분)$/.test(c)) cols['시간'] = c;
      else keep.push(c);
    }
    return rowsToItems([keep], lang).map(it => ({ ...it, cols }));
  });
}
const isHead = r => { const cs = r.map(c => String(c ?? '').trim()); return cs.filter(Boolean).length > 1 && cs.some(c => H.title.test(c) && c.length <= 12); };
function rowsToReads(rows, sheet = '', old1904 = false, name = '') {
  rows = rows.map(r => r.map(c => String(c ?? '').trim()));
  const lang = /영어|영문|english|eng/i.test(sheet) ? 'en' : /한글|국내|국문|korean/i.test(sheet) ? 'ko' : null;
  let top = rows.slice(0, 15);
  if (!top.some(isHead)) { // '읽은 책', '책'이라는 칸 이름도 제목 칸으로 봄
    const i = top.findIndex(r => r.filter(Boolean).length > 1 && r.some(c => /^(읽은\s*)?(책|도서)$/.test(c)));
    if (i >= 0) rows[i] = rows[i].map(c => /^(읽은\s*)?(책|도서)$/.test(c) ? '제목' : c);
  }
  if (!rows.slice(0, 15).some(isHead)) { // '영상', '프로그램' 같은 칸 이름
    const re = /^(본|시청한?)?\s*(영어)?\s*(영상|영화|dvd|프로그램|작품|콘텐츠|컨텐츠|video)\s*(이름|명)?$/i, i = rows.slice(0, 15).findIndex(r => r.filter(Boolean).length > 1 && r.some(c => re.test(c)));
    if (i >= 0) { const j = rows[i].findIndex(c => re.test(c)); rows[i][j] = '영상 제목'; }
  }
  const hi = rows.slice(0, 15).findIndex(isHead), tc = hi < 0 ? -1 : rows[hi].findIndex(c => H.title.test(c) && c.length <= 12);
  const video = /영상|video|dvd|영화/i.test([sheet, name, rows[hi]?.[tc] || ''].join(' '));
  if (video && tc >= 0) for (const r of rows.slice(hi + 1)) if (!r[tc] && r.filter(Boolean).length > 1) r[tc] = '영어영상'; // 영상은 제목이 없어도 됨
  const items = hi >= 0 ? rowsToItems(rows, lang, false, true) : looseReads(rows, lang);
  return items.map(it => {
    const m = !(video && /^\[\s*(s|e|ep)\s*\d/i.test(it.title)) && it.title.match(LEVEL_HEAD), bare = m && bareTitle(it.title);
    if (video && (m || /등급/.test(it.stepHead))) it.step = ''; // 영상의 '등급' 칸은 관람 등급이라 단계로 보지 않음
    return { ...it, ...(m && norm(bare) ? { title: bare, step: it.step || m[1].replace(/\s/g, ''), genre: m[2] || '' } : {}), cols: it.cols || {}, sheet, old1904, full: it.title, video };
  });
}
async function parseReadsFile(file) {
  const wb = await openBookFile(file, true), old = !!wb.Workbook?.WBProps?.date1904;
  return wb.SheetNames.flatMap(sn => {
    const ws = wb.Sheets[sn]; if (!ws['!ref']) return [];
    // 엑셀의 시간 서식(1:30)은 하루를 1로 센 숫자라 분으로 바꿔 둠
    for (const k in ws) { const x = ws[k]; if (k[0] !== '!' && x.t === 'n' && /h/i.test(x.z || '') && !/[yd]/i.test(x.z)) { x.v = Math.round(x.v * 1440) + '분'; x.t = 's'; } }
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true }), o = XLSX.utils.decode_range(ws['!ref']).s;
    // 여러 줄을 한 칸으로 합친 날짜·이름은 그 줄들에 모두 적힌 것으로 봄
    for (const { s, e } of ws['!merges'] || []) if (s.c === e.c) for (let r = s.r + 1; r <= e.r; r++) if (rows[r - o.r] && rows[s.r - o.r]) rows[r - o.r][s.c - o.c] = rows[s.r - o.r][s.c - o.c];
    return rowsToReads(rows, sn, old, file.name);
  });
}
function parseReadsText(text) {
  const tab = /\t/.test(text);
  return rowsToReads(text.split(/\r?\n/).filter(l => l.trim()).map(l => l.split(tab ? '\t' : /\s+\/\s+|\s\|\s/)));
}

let ri = null;
function openReadsImport() {
  const u = LS.get('bf-rimp', null), left = u ? u.reads.filter(id => state.reads.has(id)).length : 0;
  openSheet(`<h2>그동안 읽은 책·영상 넣기</h2>
    <p class="note">엑셀에 적어 둔 책이나 영어영상을 <b>기록</b>으로 한꺼번에 넣어요. 넣기 전에 확인하는 화면이 나와요.</p>
    <div class="stepbox"><b>첫 줄에 이런 칸 이름이 있으면 돼요</b>
      <p class="note"><b>제목</b>만 꼭 있으면 되고, 나머지는 있는 것만 적어요.<br>제목 · 저자 · 읽은 날짜 · 읽은 사람 · 구분(한글/영어) · 방법(읽기/집중듣기) · 횟수 · 쪽수 · 시간 · 별점</p>
      <p class="note"><b>영어영상</b>은 제목 · 본 날짜 · 시간 · 별점 · 메모를 읽어요.</p>
      <button type="button" class="gotlink" data-act="rdSample">빈 엑셀 양식 받기</button></div>
    <div class="btns"><button type="button" class="primary" data-act="rdFile">엑셀 파일 고르기</button></div>
    <input type="file" id="readsFile" accept=".xlsx,.xls,.csv" hidden>
    <label for="readsText">또는 목록 붙여넣기</label>
    <textarea id="readsText" rows="5" placeholder="구름빵 / 백희나 / 2025-03-02&#10;어린 왕자 / 생텍쥐페리"></textarea>
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button><button type="button" class="ghost" data-act="rdPaste">붙여넣은 목록 확인</button></div>
    ${left ? `<div class="stepbox"><b>마지막으로 넣은 기록 ${left}건</b><p class="note">${esc(u.name)} · 잘못 넣었으면 한꺼번에 지울 수 있어요. 이 폰에서 마지막에 넣은 것만 돼요.</p>
      <button type="button" class="danger" data-act="rdUndo">넣은 기록 되돌리기</button></div>` : ''}`);
  $('#sheetBody').scrollTop = 0;
}
async function readsSample() {
  try { if (!window.XLSX) await loadScript(LIB.xlsx); } catch { toast('인터넷 연결을 확인해 주세요'); return; }
  const who = cur()?.name || '';
  const ws = XLSX.utils.aoa_to_sheet([['제목', '저자', '출판사', '읽은 날짜', '읽은 사람', '구분', '방법', '횟수', '쪽수', '시간', '별점'],
    ['(예시) 구름빵', '백희나', '한솔수북', '2025-03-02', who, '한글', '읽기', 1, 40, 15, 5], ['(예시) Frog and Toad', 'Arnold Lobel', '', '', who, '영어', '집중듣기', 2, 64, '', ''], ['(예시) 영어영상 제목', '', '', '2025-03-03', who, '', '영어영상', 1, '', 25, 4]]);
  ws['!cols'] = [26, 16, 14, 13, 11, 8, 10, 7, 7, 7, 7].map(wch => ({ wch }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, '기록');
  XLSX.writeFile(wb, '책발자국-지난기록-양식.xlsx');
}
async function importReadsFile(file) {
  toast('파일을 읽는 중…');
  let items; try { items = await parseReadsFile(file); } catch (e) { console.error(e); toast('파일을 읽지 못했어요. 인터넷 연결과 파일 형식을 확인해 주세요.'); return; }
  previewReads(items, file.name);
}
// 파일의 단계 값마다 앱에 저장할 이름을 정함 (책장 불러오기와 같은 방식, 원래 값은 저장하지 않음)
const readStep = it => String(it.step || '').trim().replace(/\s+/g, ' ');
function previewReads(items, name) {
  items = items.filter(it => norm(it.title) && !/^\(예시\)/.test(it.title));
  if (!items.length) { toast('제목을 찾지 못했어요. 첫 줄에 「제목」 칸이 있는지 봐 주세요.'); return; }
  const cols = [...new Set(items.flatMap(it => Object.keys(it.cols)))];
  const byName = cols.filter(profileByName); // 가족 이름이 칸 이름인 표
  const c = Object.fromEntries(Object.keys(RC).map(k => [k, pickCol(cols.filter(x => !byName.includes(x)), RC[k], { date: NOT_READ_DATE, min: NOT_MIN }[k])]));
  if (c.done === c.date) c.done = '';
  ri = { items, name, cols, c, byName, who: state.current, map: {}, undated: 'none', day: today(), year: +today().slice(0, 4), lang: 'auto', kind: 'read', shelf: false, pay: false, off: new Set(), link: {}, open: new Set(), kinds: {}, vmin: 0 };
  for (const it of items) for (const v of [c.kind && it.cols[c.kind], ...[it.langRaw, it.sheet].filter(v => /듣/.test(v || ''))]) if (v && !kindText(v)) ri.kinds[v] = /듣/.test(v) ? 'ask' : ''; // 모르는 말은 무엇인지 고르게 함
  if (Object.keys(ri.kinds).length > 12) ri.kinds = {};
  ri.what = (items.every(it => it.video) || /영상|video|dvd/i.test(name)) && !items.some(it => ['read', 'listen'].includes(kindText(it.cols[c.kind]))) ? 'video' : 'book';
  // 시간 칸에 숫자만 있을 때: 5 이하뿐이면 시간, 아니면 분으로 봄
  const bare = s => String(s ?? '').replace(/\s/g, ''), mv = c.min ? items.map(it => bare(it.cols[c.min])).filter(v => /^\d+(\.\d+)?$/.test(v)).map(Number) : [];
  ri.min2 = c.min && /시간$/.test(bare(c.min)) ? cols.find(x => bare(x) === '분') || '' : ''; // '시간'과 '분'이 따로 있는 표
  ri.bareMin = mv.length > 0 && !ri.min2; ri.hour = !!ri.min2 || (ri.bareMin && !/분|min/i.test(c.min) && Math.max(...mv) <= 5);
  const vals = [...new Set(items.map(readStep).filter(Boolean))].sort(bySteps);
  ri.steps = vals.length > MAX_STEPS ? {} : suggestSteps(vals);
  // 새 기록이 위에 있는 파일이면 같은 날 읽은 순서도 맞게 거꾸로 저장
  const ds = c.date ? items.map(it => readDate(it.cols[c.date], it.old1904)?.date).filter(Boolean) : []; ri.desc = ds.length > 1 && ds[0] > ds.at(-1);
  mapReaders(); indexReads();
  openSheet('<div id="riBody"></div>'); renderReads(); $('#sheetBody').scrollTop = 0;
}
const whoParts = v => String(v || '').split(/\s*[,、·\/&+]\s*/).filter(Boolean);
function mapReaders() {
  const vals = ri.c.who ? [...new Set(ri.items.flatMap(it => whoParts(it.cols[ri.c.who])))] : [];
  ri.many = vals.length > 30;
  ri.map = Object.fromEntries((ri.many ? [] : vals).map(v => {
    const n = norm(v), near = profilesSorted().filter(p => { const x = norm(p.name); return x.length > 1 && n.length > 1 && (n.startsWith(x) || n.endsWith(x) || x.endsWith(n)); });
    return [v, ri.map[v] ?? profileByName(v)?.id ?? (/^(모두|다같이|가족|가족모두|함께|전체)$/.test(n) ? 'all' : near.length === 1 ? near[0].id : '')];
  }));
}
function indexReads() {
  const isbn = new Map(), title = new Map(), done = new Map();
  for (const b of state.books.values()) { for (const x of isbnsOf(b)) isbn.set(x, b); for (const k of new Set([norm(b.title), norm(bareTitle(b.title))])) title.has(k) ? title.get(k).push(b) : title.set(k, [b]); }
  for (const r of state.reads.values()) if (isDone(r)) { const k = (isVideo(r) ? ['v:' + norm(r.title), r.profileId, 'video'] : [r.bookId, r.profileId, kindOf(r)]).join('|'); done.has(k) ? done.get(k).push(r) : done.set(k, [r]); }
  ri.idx = { isbn, title, done, seen: new Map() };
}
const readLang = it => ri.lang !== 'auto' ? ri.lang : it.lang || (/[a-z]/i.test(it.title) ? detectLang(it.title) : 'ko'); // '1984'처럼 숫자뿐인 제목은 한글책으로
const askKey = (it, lang) => [lang, norm(it.title), norm(it.authors), norm(it.publisher), it.isbn].join('|');
// 파일의 책 → { b }(앱의 책) | { ask:[비슷한 책], def }(고르게 함) | {}(처음 보는 책)
function readBook(it, lang) {
  const X = ri.idx, key = askKey(it, lang), old = X.seen.get(key); if (old) return old;
  const byIsbn = it.isbn && (state.books.get(it.isbn) || X.isbn.get(it.isbn));
  const same = (X.title.get(norm(it.title)) || []).filter(b => bookLang(b) === lang && !isbnDiff(b, it)).sort((a, b) => !!b.owned - !!a.owned);
  const exact = same.filter(b => exactSame(b, it.authors, it.publisher)), loose = same.filter(b => looseSame(b, it.authors, it.publisher));
  let out;
  if (byIsbn) out = { b: byIsbn };
  else if (exact.length && (it.authors || loose.length === 1)) out = { b: exact[0] };
  else if (loose.length === 1) out = { b: loose[0] };
  else {
    const near = similarBooks({ title: it.title, authors: it.authors, lang }, () => true, 6).filter(x => x.score >= LIKELY), t = near[0];
    const aw = authorWords(it.authors), clash = t && aw.length && authorWords(t.b.authors).length && !authorWords(t.b.authors).some(w => aw.includes(w));
    out = near.length ? { ask: near.map(x => x.b), def: t.score >= .9 && !clash ? t.b.id : 'new' } : {};
  }
  out.key = key; X.seen.set(key, out); return out;
}
function planReads() {
  const { c } = ri, rows = [], fresh = [], freshBy = new Map(), n = { unread: 0, reading: 0, kind: 0, notime: 0, nowho: 0, undated: 0, blank: 0, bad: 0, rough: 0, md: 0 }, badText = new Set(), asks = new Map(), groups = new Map();
  let enNoKind = 0;
  const all = profilesSorted().map(p => p.id);
  ri.items.forEach((it, i) => {
    const cell = k => c[k] ? String(it.cols[c[k]] ?? '').trim() : '';
    if (ri.off.has(i)) return;
    const said = [cell('kind'), it.langRaw, it.sheet].map(v => kindText(v) || (v && ri.kinds[v]) || '').find(Boolean) || '';
    if (said === 'ask' || said === 'skip') { n.kind++; return; }
    const lis = !!cell('listen') && yes(cell('listen')), vid = ri.what === 'video' || said === 'video';
    const done = cell('done'), doneDay = done && readDate(done, it.old1904);
    if (c.done && !doneDay) {
      if (/읽는\s*중|듣는\s*중|진행\s*중|reading/i.test(done)) { n.reading++; return; }
      if (!done ? ri.items.some(x => x.cols[c.done]) && !cell('date') : /^(x|ｘ|×|n|no|0|false|-)$|안\s*읽|미독|미완|예정|아직|읽을/i.test(done)) { n.unread++; return; }
    }
    // 누가 읽었는지, 사람마다 날짜와 횟수
    let who = [];
    if (ri.byName.length && !c.who) {
      for (const h of ri.byName) {
        const v = String(it.cols[h] ?? '').trim(); if (!v || /^(x|ｘ|×|n|no|0|-)$/i.test(v)) continue;
        const d = readDate(v, it.old1904), k = /^\d{1,2}(회|번)?$/.test(v) ? parseInt(v, 10) : 1;
        who.push({ pid: profileByName(h).id, day: d, times: d ? 1 : k });
      }
      if (!who.length) { n.unread++; return; }
    } else {
      const names = ri.many ? [] : whoParts(cell('who'));
      const pids = names.length ? names.flatMap(v => ri.map[v] === 'all' ? all : ri.map[v] && ri.map[v] !== 'skip' ? [ri.map[v]] : [])
        : [profileByName(it.sheet)?.id || ri.who];
      if (!pids.length) { n.nowho++; return; }
      who = [...new Set(pids)].map(pid => ({ pid }));
    }
    const raw = cell('date'); let day = readDate(raw, it.old1904) || doneDay || null;
    const yr = +(String(it.sheet).match(/(19|20)\d\d/)?.[0] || 0) || ri.year;
    const fix = d => { if (!d?.md) return d; n.md++; return pastDay(yr, d.md); };
    day = fix(day); if (raw && !day) { n.bad++; badText.add(raw); }
    const times = Math.min(99, num(cell('count').replace(/[^\d]/g, '')) || 1);
    const lang = readLang(it), hit = vid ? {} : readBook(it, lang);
    let b = hit.b || null;
    if (hit.ask) { asks.set(hit.key, { it, hit }); const v = ri.link[hit.key] ?? hit.def; b = v === 'new' ? null : state.books.get(v) || null; }
    let bk = b;
    if (!vid && !b) {
      const k = lang + norm(it.title), list = freshBy.get(k) || [];
      bk = (it.isbn && freshBy.get(it.isbn)) || list.find(f => !(f.isbn && it.isbn) && looseSame(f, it.authors, it.publisher));
      if (!bk) { fresh.push(bk = { fresh: true, id: '', key: 'n' + fresh.length, isbn: it.isbn || '', title: it.title, authors: it.authors || '', publisher: it.publisher || '', pages: null, lang }); freshBy.set(k, [...list, bk]); if (it.isbn) freshBy.set(it.isbn, bk); }
    }
    const en = (b ? bookLang(b) : lang) === 'en', known = !!said || lis;
    if (!vid && en && !known) enNoKind++;
    const kind = vid ? 'video' : !en ? 'read' : lis || said === 'listen' ? 'listen' : known ? 'read' : ri.kind;
    const title = !vid ? '' : it.full === '영어영상' ? '' : /^\[\s*(s|e|ep)\s*\d/i.test(it.full) ? it.full : it.title; // '[S1]'은 시즌 번호라 그대로 둠
    const mins = ri.min2 ? readMin(cell('min'), true) + readMin(it.cols[ri.min2]) : readMin(cell('min'), ri.hour);
    if (vid && !mins) n.notime++;
    for (const w of who) {
      const d = fix(w.day) || day, total = w.times > 1 ? w.times : times;
      if (!d) n.blank++;
      if (d?.rough) n.rough++;
      if (!d && ri.undated === 'skip') { n.undated++; continue; }
      for (let k = 0; k < total; k++) {
        const real = (vid || k === 0) && d ? d.date : null; // 여러 번 읽은 책은 적힌 날짜를 한 번에만 씀. 영상은 시간이 모두 더한 값이라 같은 날짜에 나누어 넣음
        const row = { i, bk, pid: w.pid, kind, real, date: real || (ri.undated === 'day' ? ri.day : NODATE), title, note: vid ? [it.series, it.genre, cell('note')].filter(Boolean).join(' · ').slice(0, 100) : '', min: vid ? (mins ? Math.floor(mins / total) + (k < mins % total ? 1 : 0) : ri.vmin) : k ? 0 : Math.min(1440, mins), rate: readRate(cell('rate')), own: c.own ? yes(cell('own')) : false, st: 'new' };
        rows.push(row);
        if (vid || !bk.fresh) { const g = [vid ? 'v:' + norm(title) : bk.id, w.pid, kind].join('|'); groups.has(g) ? groups.get(g).push(row) : groups.set(g, [row]); }
      }
    }
  });
  // 이미 있는 완료 기록과 하나씩 짝짓기
  for (const [g, list] of groups) {
    const left = [...(ri.idx.done.get(g) || [])], open = () => list.filter(r => r.st === 'new');
    const take = (r, test, st) => { const j = left.findIndex(test); if (j < 0) return; r.st = st; r.old = left[j]; left.splice(j, 1); };
    for (const r of open()) if (r.real) take(r, x => x.date === r.real, 'dup');
    for (const r of open()) if (!r.real) take(r, x => x.date === NODATE, 'dup');
    for (const r of open()) if (r.real) take(r, x => x.date === NODATE, 'fill'); // 날짜 없이 넣었던 기록에 날짜를 채움
    for (const r of open()) if (!r.real) take(r, () => true, 'dup');
  }
  return { rows, fresh, n, badText, asks, enNoKind };
}
// 저장할 책과 기록 만들기
function buildReads(plan) {
  const books = new Map(), reads = [], fills = [], rates = [], added = [], owned = [], stepped = new Set(), now = Date.now(), N = plan.rows.length, stepOf = it => normStep(ri.steps[readStep(it)]) || null;
  for (const f of plan.fresh) if (!f.id) f.id = f.isbn && !state.books.has(f.isbn) ? f.isbn : 'm-' + uid();
  plan.rows.forEach((r, j) => {
    const createdAt = now + (ri.desc ? N - j : j);
    if (r.st === 'fill') fills.push({ ...r.old, date: r.real, ...(r.min && !r.old.minutes ? { minutes: r.min } : {}) });
    const it = ri.items[r.i];
    if (r.kind === 'video') {
      if (r.st === 'new') reads.push({ id: uid(), kind: 'video', status: 'done', profileId: r.pid, date: r.date, title: r.title, minutes: r.min, rating: r.rate || null, note: r.note, ...(stepOf(it) ? { step: stepOf(it) } : {}), createdAt });
      return;
    }
    const id = r.bk.id, en = bookLang(r.bk) === 'en', was = books.get(id) || state.books.get(id);
    const b = was ? { ...was } : { id, isbn: r.bk.isbn, title: r.bk.title, authors: '', publisher: '', cover: '', lang: r.bk.lang, owned: ri.shelf, audio: en && !!it.audio, createdAt: now };
    if (!was) added.push(id);
    // 비어 있는 칸만 채움
    for (const [k, v] of [['authors', it.authors], ['publisher', it.publisher], ['pages', it.pages], ['series', it.series], ['step', stepOf(it)], ...(en ? [['lex', it.lex], ['ar', it.ar]] : [])]) if ((b[k] == null || b[k] === '') && v != null && v !== '') { b[k] = v; if (k === 'step') stepped.add(id); }
    if (!b.isbn && it.isbn) b.isbn = it.isbn;
    if (r.own && !b.owned) { b.owned = true; owned.push(id); }
    if (r.rate && !b.ratings?.[r.pid]) { b.ratings = { ...(b.ratings || {}), [r.pid]: r.rate }; rates.push([id, r.pid]); }
    if (!was || JSON.stringify(b) !== JSON.stringify(was)) books.set(id, b);
    if (r.st === 'new') reads.push({ id: uid(), bookId: id, profileId: r.pid, date: r.date, kind: r.kind, status: 'done', whole: true, createdAt, ...(r.min ? { minutes: r.min } : {}) });
  });
  return { books: [...books.values()], reads, fills, rates, added, owned, stepped };
}
// 넣으면 누적 권수·쪽수·챌린지·보상이 어떻게 바뀌는지 미리 계산 (저장하지 않음)
function tryReads(out) {
  const ks = [state.books, state.reads], chs = activeChallenges();
  const look = () => ({ ach: achSnap(), ch: chs.map(c => { const { a, z } = chRange(c); return c.profileIds.map(pid => chValue(c, pid, a, z)); }) });
  const a = look(); let b;
  try {
    state.books = new Map(ks[0]); state.reads = new Map(ks[1]);
    for (const x of out.books) state.books.set(x.id, x);
    for (const x of [...out.reads, ...out.fills]) state.reads.set(x.id, x);
    b = look();
  } finally { [state.books, state.reads] = ks; }
  const who = [], ms = [], gifts = [], ch = [];
  for (const p of profilesSorted()) {
    const x = a.ach[p.id], y = b.ach[p.id];
    const n = out.reads.filter(r => r.profileId === p.id).length;
    if (n) who.push({ p, n, books: [x.books, y.books], pages: [x.pages, y.pages], minutes: [x.minutes, y.minutes], videos: out.reads.filter(r => r.profileId === p.id && isVideo(r)).length });
    for (const rw of rewardsOf(p)) { const d = y.rw[rw.id].wait - x.rw[rw.id].wait; if (d > 0) (rw.ms ? ms : gifts).push({ p, rw, n: d }); }
    for (const c of state.challenges.values()) if (c.reward && c.profileIds.includes(p.id)) {
      const got = new Set((c.claims || []).filter(q => q.pid === p.id).map(q => q.key));
      const d = y.ch[c.id].filter(k => !x.ch[c.id].includes(k) && !got.has(k) && (c.unit === 'custom' || chRange(c, k).z >= (c.rewardFrom || ''))).length;
      if (d) gifts.push({ p, rw: { text: c.reward }, n: d });
    }
  }
  chs.forEach((c, i) => c.profileIds.forEach((pid, j) => { const [v, w] = [a.ch[i][j], b.ch[i][j]], p = state.profiles.get(pid); if (p && v !== w) ch.push({ p, c, v, w }); }));
  return { who, ms, gifts, ch };
}
function renderReads() {
  const box = $('#riBody'); if (!box || !ri) return;
  const top = $('#riList')?.scrollTop || 0, { c } = ri;
  const opt = (v, l, sel) => `<option value="${esc(v)}"${v === sel ? ' selected' : ''}>${esc(l)}</option>`;
  const colSel = (id, k, label) => ri.cols.length ? `<label>${label}<select id="${id}">${opt('', '없음', c[k])}${ri.cols.map(x => opt(x, x.replace(/\s+/g, ' '), c[k])).join('')}</select></label>` : '';
  const vids = ri.what === 'video', names = Object.keys(ri.map), plan = ri.plan = planReads();
  const { n } = plan, cnt = {}; for (const it of ri.items) for (const v of whoParts(it.cols[c.who])) cnt[v] = (cnt[v] || 0) + 1;
  const needWho = !(ri.byName.length && !c.who) && (!names.length || ri.items.some(it => !whoParts(it.cols[c.who]).length));
  const rateSeen = new Map(ri.items.map(it => String(it.cols[c.rate] ?? '').trim()).filter(Boolean).map(w => [w, readRate(w)])), rateBad = [...rateSeen].filter(x => !x[1]).map(x => x[0]);
  const asks = [...plan.asks.values()], hasMd = n.md > 0 && ri.items.some(it => !/(19|20)\d\d/.test(it.sheet || ''));
  box.innerHTML = `<h2>${vids ? '영어영상' : '기록'} ${ri.items.length}줄을 찾았어요</h2>
    <p class="note">${esc(ri.name)}</p>
    <label for="riWhat">무엇을 넣을까요?</label><select id="riWhat">${opt('book', '읽은 책', ri.what)}${opt('video', '영어영상', ri.what)}</select>
    ${!vids && plan.rows.some(r => r.kind === 'video') ? '<p class="note">영어영상이라고 적힌 줄은 영어영상 기록으로 넣어요.</p>' : ''}
    ${!vids && Object.keys(ri.kinds).length ? `<div class="stepbox"><b>파일에 적힌 말이 무엇인지 골라 주세요</b><ul>${Object.keys(ri.kinds).map(v => `<li><label><span>${esc(v)}</span><select class="rikind" data-v="${esc(v)}">${ri.kinds[v] === 'ask' ? opt('ask', '골라 주세요', 'ask') : ''}${[['read', '읽기'], ['listen', '집중듣기'], ['video', '영어영상'], ['', '상관없는 말'], ['skip', '넣지 않기']].map(([k, l]) => opt(k, l, ri.kinds[v])).join('')}</select></label></li>`).join('')}</ul></div>` : ''}
    ${needWho ? `<label for="riWho">${names.length ? '이름이 비어 있는 줄은 누구의 기록인가요?' : vids ? '누가 봤나요?' : '누가 읽은 책인가요?'}</label><select id="riWho">${profileOptions(ri.who)}</select>` : ''}
    ${ri.cols.length ? `<div class="two">${colSel('riDateCol', 'date', vids ? '본 날짜 칸' : '읽은 날짜 칸')}${colSel('riWhoCol', 'who', vids ? '본 사람 칸' : '읽은 사람 칸')}</div>` : ''}
    ${ri.byName.length && !c.who ? `<p class="note">칸 이름이 가족 이름과 같아서 <b>${esc(ri.byName.join(', '))}</b> 칸에 표시된 책을 그 사람의 기록으로 넣어요.</p>` : ''}
    ${ri.many ? '<p class="note warn">읽은 사람 칸에 서로 다른 값이 너무 많아서 이름으로 읽지 않았어요. 다른 칸을 골라 주세요.</p>' : ''}
    ${names.length ? `<div class="stepbox"><b>파일의 이름을 가족과 연결해 주세요</b><ul>${names.map(v => `<li><label><span>${esc(v)} <small>${cnt[v] || 0}줄</small></span>
      <select class="riname" data-v="${esc(v)}">${opt('', '골라 주세요', ri.map[v])}${profilesSorted().map(p => opt(p.id, p.name, ri.map[v])).join('')}${opt('all', '가족 모두', ri.map[v])}${opt('skip', '넣지 않기', ri.map[v])}</select></label></li>`).join('')}</ul></div>` : ''}
    ${Object.keys(ri.steps).length ? `<div class="stepbox"><b>우리집 단계 이름을 정해 주세요</b>
      <p class="note">왼쪽은 파일에 적힌 값, 오른쪽은 앱에 저장할 이름이에요. 제목 앞의 [ ] 표시는 떼고 넣어요. 비워 두면 단계 없이 넣어요.${vids ? '' : ' 이미 단계가 적힌 책은 바꾸지 않아요.'}</p>
      <ul>${Object.keys(ri.steps).map(v => `<li><label><span>${esc(v)} <small>${ri.items.filter(it => readStep(it) === v).length}줄</small></span><input class="ristep" data-v="${esc(v)}" maxlength="20" value="${esc(ri.steps[v])}" placeholder="비어 있음" autocomplete="off"></label></li>`).join('')}</ul></div>` : ''}
    ${rateSeen.size ? `<p class="note">별점: ${[...rateSeen].filter(x => x[1]).sort((a, b) => b[1] - a[1]).map(([w, k]) => `${esc(w)} ${k}점`).join(' · ')}${rateBad.length ? `<br>별점으로 바꾸지 못한 말: ${esc(rateBad.slice(0, 4).join(', '))}` : ''}</p>` : ''}
    ${ri.bareMin ? `<label for="riHour">「${esc(c.min)}」 칸의 숫자는</label><select id="riHour">${opt('m', '분', ri.hour ? 'h' : 'm')}${opt('h', '시간', ri.hour ? 'h' : 'm')}</select>` : ''}
    ${n.notime ? `<label for="riVmin">시간이 없는 영상 ${n.notime}건은 몇 분으로 넣을까요?</label><input id="riVmin" type="number" inputmode="numeric" min="1" max="600" value="${ri.vmin || ''}" placeholder="비워 두면 시간 모름">` : ''}
    ${hasMd ? `<label for="riYear">연도가 없는 날짜는 몇 년인가요?</label><input id="riYear" type="number" inputmode="numeric" min="1990" max="${today().slice(0, 4)}" value="${ri.year}"><p class="note">아직 오지 않은 날이 되면 그 전해로 넣어요.</p>` : ''}
    ${n.blank ? `<label for="riUndated">날짜가 없는 기록 ${n.blank}건은 어떻게 넣을까요?</label>
      <select id="riUndated">${opt('none', '날짜 모름으로 넣기', ri.undated)}${opt('day', '한 날짜로 넣기', ri.undated)}${opt('skip', '넣지 않기', ri.undated)}</select>
      ${ri.undated === 'day' ? `<label>날짜<input type="date" id="riDay" value="${esc(ri.day)}" max="${today()}"></label>` : ''}
      <p class="note">${ri.undated === 'none' ? `전체 ${vids ? '시간' : '권수·쪽수'}에는 더해지고, 달력과 달별 통계, 기간이 있는 챌린지에는 들어가지 않아요. 날짜는 나중에 고칠 수 있어요.` : ri.undated === 'day' ? '모두 이날 기록으로 세서 그날의 통계와 챌린지 권수가 크게 늘 수 있어요.' : '날짜가 적힌 것만 넣어요.'}</p>` : ''}
    ${n.bad ? `<p class="note warn">날짜로 읽지 못한 칸이 ${n.bad}개 있어요: ${esc([...plan.badText].slice(0, 4).join(', '))}${plan.badText.size > 4 ? ' …' : ''}</p>` : ''}
    ${n.rough ? `<p class="note">연도나 달만 적힌 ${n.rough}건은 그해·그달 1일로 넣어요.</p>` : ''}
    ${vids ? '' : `<div class="two"><label>한글책·영어책<select id="riLang">${opt('auto', '자동으로 나누기', ri.lang)}${opt('ko', '모두 한글책', ri.lang)}${opt('en', '모두 영어책', ri.lang)}</select></label>
    ${plan.enNoKind ? `<label>영어책은<select id="riKind">${opt('read', '읽기', ri.kind)}${opt('listen', '집중듣기', ri.kind)}</select></label>` : ''}</div>`}
    ${asks.length ? `<details class="stepbox" id="riAsk"${ri.open.has('riAsk') ? ' open' : ''}><summary>비슷한 책이 이미 있어요 ${asks.length}권</summary>
      <p class="note">같은 책이면 그 책에 기록하고, 다른 책이면 새 책을 골라 주세요. 제목이 거의 같은 책은 미리 골라 뒀어요.</p>
      <ul class="riask">${asks.map(({ it, hit }) => { const v = ri.link[hit.key] ?? hit.def; return `<li><b>${esc(it.title)}</b>${it.authors ? `<small>${esc(it.authors)}</small>` : ''}
        <select class="rilink" data-k="${esc(hit.key)}" aria-label="${esc(it.title)}과 같은 책">${hit.ask.map(b => opt(b.id, `같은 책: ${[b.title, b.authors].filter(Boolean).join(' · ')}${b.owned ? ' (우리집)' : ''}`, v)).join('')}${opt('new', '다른 책 (새로 등록)', v)}</select></li>`; }).join('')}</ul></details>` : ''}
    <div id="riSum"></div>
    <div class="imtools"><span id="riCount"></span><button type="button" data-act="riAll" data-v="1">모두 선택</button><button type="button" data-act="riAll" data-v="0">모두 해제</button></div>
    <ul class="imlist" id="riList">${ri.items.map((it, i) => `<li><label><input type="checkbox" class="rirow" data-i="${i}"${ri.off.has(i) ? '' : ' checked'}>
      <span><b>${esc(it.title)}</b><small>${esc([it.series, it.authors, it.publisher].filter(Boolean).join(' · '))}</small><small class="ris" data-i="${i}"></small></span></label></li>`).join('')}</ul>
    <div class="btns sticky"><button type="button" class="ghost" data-act="rdOpen">뒤로</button><button type="button" class="primary" data-act="riDo">기록 넣기</button></div>`;
  $('#riList').scrollTop = top;
  $$('#riBody details').forEach(d => d.addEventListener('toggle', () => ri?.open[d.open ? 'add' : 'delete'](d.id)));
  updateReads(plan);
}
// 줄마다 어떻게 들어가는지와 요약만 다시 그림
function updateReads(plan = planReads()) {
  ri.plan = plan;
  const { rows, n } = plan, out = buildReads(plan), t = ri.effect = tryReads(out), by = {};
  for (const r of rows) (by[r.i] ||= []).push(r);
  $$('#riList .ris').forEach(e => {
    const rs = by[e.dataset.i]; e.classList.toggle('no', !rs?.some(r => r.st !== 'dup'));
    if (!rs) { e.textContent = ri.off.has(+e.dataset.i) ? '' : '넣지 않아요'; return; }
    const g = {}; for (const r of rs) { const k = `${state.profiles.get(r.pid)?.name || ''} · ${fmtRec(r.date)}${r.kind === 'listen' ? ' · 집중듣기' : r.kind === 'video' ? ` · 영어영상 ${r.min ? fmtMin(r.min) : '시간 모름'}` : ''}${{ dup: ' · 이미 있는 기록', fill: ' · 날짜 채우기', new: '' }[r.st]}`; g[k] = (g[k] || 0) + 1; }
    e.textContent = Object.entries(g).map(([k, v]) => k + (v > 1 ? ` × ${v}` : '')).join(' / ');
  });
  const dup = rows.filter(r => r.st === 'dup').length, skips = [[dup, '이미 있는 기록'], [n.unread, '읽었다는 표시가 없는 책'], [n.reading, '읽는 중인 책'], [n.kind, '종류를 고르지 않았거나 뺀 기록'], [n.nowho, '사람이 정해지지 않은 기록'], [n.undated, '날짜가 없는 기록']].filter(x => x[0]);
  const used = new Set(rows.filter(r => r.st === 'new' && r.bk).map(r => r.bk)), fresh = plan.fresh.filter(f => used.has(f) && !out.owned.includes(f.id)).length;
  const move = ([a, b], u) => `${a.toLocaleString()} → <b>${b.toLocaleString()}${u}</b>`;
  $('#riCount').textContent = `넣을 기록 ${out.reads.length}건`;
  $('#riSum').innerHTML = `<div class="stepbox"><b>이렇게 들어가요</b>
    ${t.who.map(w => `<p>${esc(w.p.name)} <b>${w.n}건</b><small>${[w.videos && `영어영상 <b>${w.videos}회</b>`, w.books[1] !== w.books[0] && `전체 권수 ${move(w.books, '권')}`, w.pages[1] !== w.pages[0] && `전체 쪽수 ${move(w.pages, '쪽')}`, w.minutes[1] !== w.minutes[0] && `전체 시간 ${fmtMin(w.minutes[0])} → <b>${fmtMin(w.minutes[1])}</b>`].filter(Boolean).join(' · ')}</small></p>`).join('') || (out.fills.length ? '' : '<p>새로 넣을 기록이 없어요.</p>')}
    ${out.fills.length ? `<p>날짜 없이 넣었던 기록 ${out.fills.length}건에 날짜를 채워요.</p>` : ''}
    ${out.owned.length ? `<p class="note">「${esc(ri.c.own)}」 칸에 표시된 ${out.owned.length}권은 우리집 책장에도 넣어요.</p>` : ''}
    ${out.stepped.size ? `<p class="note">책 ${out.stepped.size}권에 우리집 단계를 적어요.</p>` : ''}
    ${skips.length ? `<p class="note">넣지 않는 것: ${skips.map(([k, l]) => `${l} ${k}건`).join(', ')}</p>` : ''}
    ${t.ch.length ? `<p class="note">지금 챌린지: ${t.ch.map(x => `${esc(x.p.name)} 「${esc(x.c.name)}」 ${x.v.toLocaleString()} → ${x.w.toLocaleString()}${METRIC[x.c.metric].unit}`).join(', ')}</p>` : ''}
    ${t.gifts.length ? `<p class="note">읽은 날짜가 보상 기간 안에 있어서 받을 보상이 생겨요: ${t.gifts.map(g => `${esc(g.p.name)} 「${esc(g.rw.text)}」${g.n > 1 ? ` ${g.n}번` : ''}`).join(', ')}</p>` : ''}
    ${fresh ? `<label class="check"><input type="checkbox" id="riShelf"${ri.shelf ? ' checked' : ''}><span>처음 보는 책 ${fresh}권을 우리집 책장에도 넣기</span></label>` : ''}
    ${t.ms.length ? `<label class="check"><input type="checkbox" id="riPay"${ri.pay ? ' checked' : ''}><span>이 기록으로 지나간 누적 보상도 받기</span></label>
      <p class="note">${t.ms.map(g => `${esc(g.p.name)} ${rwLang(g.rw)}「${esc(g.rw.text)}」${g.n > 1 ? ` ${g.n}번` : ''}`).join(', ')}. 체크하지 않으면 다음 단계부터 받아요.</p>` : ''}</div>`;
  const btn = $('[data-act=riDo]'), total = out.reads.length + out.fills.length;
  btn.textContent = out.reads.length || !total ? `기록 ${out.reads.length}건 넣기` : `날짜 ${total}건 채우기`; btn.disabled = !total;
}
let riT = 0;
function changeReads(t) { // 불러오기 화면의 입력칸이 바뀌었을 때
  if (!ri) return;
  if (t.classList.contains('rirow')) { ri.off[t.checked ? 'delete' : 'add'](+t.dataset.i); clearTimeout(riT); riT = setTimeout(() => { if (ri && $('#riBody')) updateReads(); }, 150); return; }
  if (t.id === 'riShelf') { ri.shelf = t.checked; return; }
  if (t.classList.contains('ristep')) { t.value = ri.steps[t.dataset.v] = normStep(t.value); updateReads(); return; }
  if (t.id === 'riPay') { ri.pay = t.checked; return; }
  if (t.classList.contains('riname')) ri.map[t.dataset.v] = t.value;
  else if (t.classList.contains('rilink')) ri.link[t.dataset.k] = t.value;
  else if (t.id === 'riWho') ri.who = t.value;
  else if (t.id === 'riWhat') ri.what = t.value;
  else if (t.classList.contains('rikind')) ri.kinds[t.dataset.v] = t.value;
  else if (t.id === 'riHour') ri.hour = t.value === 'h';
  else if (t.id === 'riVmin') ri.vmin = Math.min(600, num(t.value) || 0);
  else if (t.id === 'riDateCol') { ri.c.date = t.value; if (ri.c.done === t.value) ri.c.done = ''; }
  else if (t.id === 'riWhoCol') { ri.c.who = t.value; mapReaders(); }
  else if (t.id === 'riUndated') ri.undated = t.value;
  else if (t.id === 'riDay') ri.day = t.value && t.value <= today() ? t.value : today();
  else if (t.id === 'riYear') ri.year = Math.min(+today().slice(0, 4), Math.max(1990, num(t.value) || +today().slice(0, 4)));
  else if (t.id === 'riLang') ri.lang = t.value;
  else if (t.id === 'riKind') ri.kind = t.value;
  else return;
  renderReads();
}
function doImportReads() {
  clearTimeout(riT);
  const miss = Object.keys(ri.map).filter(v => ri.map[v] === '');
  if (miss.length) { toast(`'${miss[0]}'님이 가족 중 누구인지 골라 주세요`); $('.riname')?.scrollIntoView({ block: 'center' }); return; }
  $$('.ristep').forEach(i => { ri.steps[i.dataset.v] = normStep(i.value); });
  if (Object.keys(ri.steps).length) LS.set('bf-steps', { ...LS.get('bf-steps', {}), ...ri.steps }); // 이 폰에만 기억
  const ask = ri.what === 'video' ? null : Object.keys(ri.kinds).find(v => ri.kinds[v] === 'ask');
  if (ask) { toast(`'${ask}'이(가) 무엇인지 골라 주세요`); $('.rikind')?.scrollIntoView({ block: 'center' }); return; }
  indexReads(); // 그사이 다른 폰에서 들어온 기록까지 보고 다시 계산
  const out = buildReads(planReads()), t = tryReads(out);
  if (!out.reads.length && !out.fills.length) { updateReads(); toast('새로 넣을 기록이 없어요'); return; }
  const olds = out.fills.map(f => state.reads.get(f.id)), skips = ri.pay ? [] : t.ms.map(g => [g.p.id, g.rw.id, g.n]);
  const ids = new Set([...out.reads.map(r => r.bookId), ...out.fills.map(r => r.bookId)].filter(Boolean));
  const books = out.books.filter(b => ids.has(b.id) || state.books.has(b.id));
  const profiles = [...new Set(skips.map(s => s[0]))].map(pid => {
    const p = state.profiles.get(pid), rewards = { ...p.rewards };
    for (const [q, id, k] of skips) if (q === pid) rewards[id] = { ...rewards[id], skip: (rewards[id].skip || 0) + k };
    return { ...p, rewards };
  });
  store.batch([...books.map(b => ['put', 'books', b]), ...out.reads.map(r => ['put', 'reads', r]), ...out.fills.map(r => ['put', 'reads', r]), ...profiles.map(p => ['put', 'profiles', p])], true);
  LS.set('bf-rimp', { name: ri.name, reads: out.reads.map(r => r.id), books: out.added.filter(id => ids.has(id)).map(id => [id, state.books.get(id).updatedAt]), fills: olds.map(o => [o.id, state.reads.get(o.id).date]), rates: out.rates, skips });
  const last = out.reads.filter(r => r.date !== NODATE).map(r => r.date).sort().at(-1);
  if (last) { state.cal.sel = last; state.cal.month = last.slice(0, 7); }
  const who = [...new Set(out.reads.map(r => r.profileId))]; if (who.length === 1 && who[0] !== state.current) { state.current = who[0]; LS.set('bf-current', who[0]); }
  if (!last) state.homeMode = 'books';
  ri = null; closeSheet(); state.view = 'home'; render();
  toast(out.reads.length ? `기록 ${out.reads.length}건을 넣었어요` : `기록 ${out.fills.length}건에 날짜를 채웠어요`);
}
function undoReads() {
  const u = LS.get('bf-rimp', null); if (!u) return;
  const ids = u.reads.filter(id => state.reads.has(id));
  if (!confirm(`마지막으로 넣은 기록 ${ids.length}건을 지울까요? 그 전에 있던 기록은 그대로 있어요.`)) return;
  const gone = new Set(ids), used = new Set(); for (const r of state.reads.values()) if (!gone.has(r.id)) used.add(r.bookId);
  // 함께 등록된 책은 다른 기록이 없고 그 뒤로 고치지 않았을 때만 지움
  const drop = u.books.filter(([id, at]) => { const b = state.books.get(id); return b && b.updatedAt === at && !used.has(id); }).map(x => x[0]);
  const books = new Map(), profiles = new Map();
  for (const [id, pid] of u.rates) { const b = books.get(id) || state.books.get(id); if (!b || drop.includes(id)) continue; const { [pid]: _, ...ratings } = b.ratings || {}; books.set(id, { ...b, ratings }); }
  for (const [pid, id, k] of u.skips) { const p = profiles.get(pid) || state.profiles.get(pid), rw = p?.rewards?.[id]; if (rw) profiles.set(pid, { ...p, rewards: { ...p.rewards, [id]: { ...rw, skip: Math.max(0, (rw.skip || 0) - k) } } }); }
  const back = u.fills.map(([id, date]) => [state.reads.get(id), date]).filter(([r, date]) => r?.date === date).map(([r]) => ({ ...r, date: NODATE }));
  store.batch([...[...books.values()].map(b => ['put', 'books', b]), ...[...profiles.values()].map(p => ['put', 'profiles', p]), ...back.map(r => ['put', 'reads', r]), ...ids.map(id => ['del', 'reads', id]), ...drop.map(id => ['del', 'books', id])]);
  LS.del('bf-rimp'); closeSheet(); render(); toast(`넣었던 기록 ${ids.length}건을 지웠어요`);
}

/* ---------- scanner ----------
   잘 읽히게 하려고:
   1) 주 카메라(초점 맞는 카메라)를 고르고 고해상도로 받음  2) 연속 초점 + 기본 2배 확대(가까이 대지 않아도 됨)
   3) 화면을 누르면 그 자리에 초점  4) 가운데 띠 영역을 잘라서 인식 (전체 화면과 번갈아)
   5) 그래도 안 되면 폰 기본 카메라로 사진을 찍어 읽기 */
const scan = { stream: null, track: null, caps: {}, timer: 0, tipT: 0, torch: false, bad: '', mode: 'record', seen: new Set(), last: 0, added: 0, detect: null, cams: [], flip: false, found: false, run: 0, loop: 0, starting: false, alike: [] };
const scv = document.createElement('canvas');
const scx = scv.getContext('2d', { willReadFrequently: true });

// 대답이 안 오는 일이 있어서 기다리는 시간을 정해 둠 (검은 화면에서 멈추지 않게)
const within = (p, ms) => Promise.race([p, new Promise((_, no) => setTimeout(() => no(Object.assign(new Error('시간 초과'), { name: 'TimeoutError' })), ms))]);
const wait = ms => new Promise(ok => setTimeout(ok, ms));
async function zxingDetector() {
  if (!window.ZXing) await within(loadScript(LIB.zxing), 15000);
  const hints = new Map();
  hints.set(ZXing.DecodeHintType.POSSIBLE_FORMATS, [ZXing.BarcodeFormat.EAN_13]);
  hints.set(ZXing.DecodeHintType.TRY_HARDER, true);
  const reader = new ZXing.MultiFormatReader(); reader.setHints(hints);
  return async canvas => {
    try { const bmp = new ZXing.BinaryBitmap(new ZXing.HybridBinarizer(new ZXing.HTMLCanvasElementLuminanceSource(canvas))); return [reader.decodeWithState(bmp).getText()]; }
    catch { return []; }
  };
}
async function makeDetector() {
  if ('BarcodeDetector' in window) {
    try {
      const f = await within(BarcodeDetector.getSupportedFormats(), 2500);
      if (f.includes('ean_13')) {
        const d = new BarcodeDetector({ formats: ['ean_13'] }); let bad = 0, other = null;
        return async src => {
          if (other) return other(src);
          try { const r = await within(d.detect(src), 3000); bad = 0; return r.map(x => x.rawValue); }
          catch { if (++bad >= 3) { bad = 0; other = await zxingDetector(); } return []; } // 폰의 인식 기능이 고장 나 있으면 다른 방법으로
        };
      }
    } catch { }
  }
  return zxingDetector();
}
let detP = null;
const getDetector = () => detP ||= makeDetector().then(d => scan.detect = d, e => { detP = null; throw e; });
// 영상 한 장면을 캔버스로 (full=false면 가운데 띠만)
function grabFrame(full) {
  const v = $('#video'); const vw = v.videoWidth, vh = v.videoHeight; if (!vw || !vh) return null;
  let sx = 0, sy = 0, cw = vw, ch = vh;
  if (!full) { cw = Math.round(vw * 0.9); ch = Math.round(Math.min(vh, Math.max(vw * 0.45, vh * 0.3))); sx = (vw - cw) / 2; sy = (vh - ch) / 2; }
  const k = Math.min(1, 1400 / cw);
  scv.width = Math.round(cw * k); scv.height = Math.round(ch * k);
  scx.drawImage(v, sx, sy, cw, ch, 0, 0, scv.width, scv.height);
  return scv;
}
function startLoop() { clearTimeout(scan.timer); scanLoop(++scan.loop); }
async function scanLoop(n) {
  if (n !== scan.loop || !scan.stream || !scan.detect) return;
  scan.flip = !scan.flip;
  const c = grabFrame(scan.flip);
  if (c) { try { for (const code of await scan.detect(c)) if (handleCode(code)) return; } catch { } }
  if (scan.stream && n === scan.loop) scan.timer = setTimeout(() => scanLoop(n), 110);
}
function stopStream() { scan.stream?.getTracks().forEach(t => t.stop()); scan.stream = null; scan.track = null; }
async function startCamera(deviceId) {
  stopStream();
  const size = { width: { ideal: 1920 }, height: { ideal: 1080 } };
  const video = deviceId ? { ...size, deviceId: { exact: deviceId } } : { ...size, facingMode: { ideal: 'environment' } };
  const run = scan.run, st = await navigator.mediaDevices.getUserMedia({ video, audio: false });
  if (run !== scan.run) { st.getTracks().forEach(t => t.stop()); throw Object.assign(new Error('닫힘'), { name: 'Stale' }); } // 기다리는 사이 닫았거나 다시 켬
  stopStream(); // 겹쳐 켜진 것이 있으면 정리
  scan.stream = st; scan.track = st.getVideoTracks()[0];
  const v = $('#video'); v.srcObject = st;
  await within(v.play(), 4000).catch(() => { });
  for (let i = 0; i < 30 && !v.videoWidth && run === scan.run; i++) await wait(100);
  if (!v.videoWidth && run === scan.run) throw Object.assign(new Error('화면이 안 나옴'), { name: 'NoFrame' });
  await within(tuneTrack(), 3000).catch(() => { });
}
async function backCams() {
  const devs = (await navigator.mediaDevices.enumerateDevices()).filter(d => d.kind === 'videoinput');
  const back = devs.filter(d => /back|rear|environment|후면/i.test(d.label));
  return back.length ? back : devs;
}
async function tuneTrack() {
  const t = scan.track; if (!t) return;
  const caps = scan.caps = t.getCapabilities?.() || {};
  if (caps.focusMode?.includes('continuous')) await t.applyConstraints({ advanced: [{ focusMode: 'continuous' }] }).catch(() => { });
  const zb = $('#zoomBox'), zr = $('#zoomRange');
  if (caps.zoom && caps.zoom.max > caps.zoom.min) {
    const min = caps.zoom.min, max = Math.min(caps.zoom.max, 6);
    zr.min = min; zr.max = max; zr.step = caps.zoom.step || 0.1;
    const want = Math.min(max, Math.max(min, LS.get('bf-zoom', 2)));
    zr.value = want; await setZoom(want); zb.hidden = false;
  } else zb.hidden = true;
  $('#torchBtn').hidden = !caps.torch;
}
async function setZoom(z) {
  if (!scan.track) return;
  await scan.track.applyConstraints({ advanced: [{ zoom: +z }] }).catch(() => { });
  $('#zoomVal').textContent = (+z).toFixed(1) + '배';
}
async function focusAt(e) {
  const t = scan.track, caps = scan.caps; if (!t) return;
  const v = $('#video'), r = v.getBoundingClientRect();
  const x = (e.clientX - r.left) / r.width, y = (e.clientY - r.top) / r.height;
  const ring = $('#focusRing'); ring.style.left = e.clientX + 'px'; ring.style.top = e.clientY + 'px'; ring.hidden = false;
  ring.classList.remove('go'); void ring.offsetWidth; ring.classList.add('go');
  setTimeout(() => { ring.hidden = true; }, 900);
  const adv = {};
  if (caps.pointsOfInterest || caps.focusMode) adv.pointsOfInterest = [{ x, y }];
  if (caps.focusMode?.includes('single-shot')) adv.focusMode = 'single-shot';
  if (!Object.keys(adv).length) return;
  await t.applyConstraints({ advanced: [adv] }).catch(() => { });
  if (adv.focusMode) setTimeout(() => { if (scan.track === t && caps.focusMode?.includes('continuous')) t.applyConstraints({ advanced: [{ focusMode: 'continuous' }] }).catch(() => { }); }, 1500);
}
function scanTip() {
  clearTimeout(scan.tipT);
  scan.tipT = setTimeout(() => {
    if ($('#scanner').hidden || scan.found) return;
    $('#scanHint').innerHTML = '잘 안 읽히나요?<br><small>책을 15~20cm 떨어뜨리고 <b>확대</b>를 올리거나 화면을 눌러 초점을 맞춰 보세요. 그래도 안 되면 <b>사진으로 찍기</b>를 눌러 주세요.</small>';
  }, 7000);
}
const RETRY = '<br><button type="button" class="retry" data-act="retryCam">카메라 다시 켜기</button>';
const camError = e => (({
  NotAllowedError: '카메라 권한이 필요해요. 주소창 왼쪽 아이콘(홈 화면 앱은 앱 아이콘을 길게 눌러 앱 정보) → 권한에서 카메라를 허용해 주세요.',
  NotFoundError: '카메라를 찾을 수 없어요.',
  NotReadableError: '다른 앱이 카메라를 쓰고 있는 것 같아요. 그 앱을 닫고 다시 켜 주세요.',
  NoFrame: '카메라는 켜졌는데 화면이 나오지 않아요.'
})[e.name] || '카메라를 열 수 없어요.') + '<br><small>안 되면 <b>사진으로 찍기</b>를 써 주세요.</small>' + RETRY;
async function openScanner(mode = 'record') {
  if (!cur()) { toast('먼저 프로필을 만들어 주세요'); return; }
  closeSheet(true);
  Object.assign(scan, { mode, seen: new Set(), last: 0, added: 0, bad: '', found: false, torch: false, alike: [] });
  $('#scanner').hidden = false; $('#scanner').classList.toggle('shelf', mode === 'shelf'); pushModal();
  await beginCamera();
}
// 카메라 켜기. 어디서 막히든 안내와 '다시 켜기' 버튼이 나오게 함. quiet: 안내 문구를 바꾸지 않음
async function beginCamera(quiet = false) {
  const run = ++scan.run, live = () => run === scan.run && !$('#scanner').hidden;
  const hint = $('#scanHint'), say = html => { if (live()) hint.innerHTML = html; };
  scan.starting = true; clearTimeout(scan.tipT);
  if (!quiet) say('카메라를 켜는 중…');
  const slow = setTimeout(() => { quiet = false; say('카메라가 아직 안 켜졌어요.<br><small>카메라 사용을 묻는 창이 떠 있으면 <b>허용</b>을 눌러 주세요.</small>' + RETRY); }, 7000);
  try {
    $('#torchBtn').hidden = true; $('#camBtn').hidden = true; $('#zoomBox').hidden = true;
    $('[data-act=typeIsbn]').hidden = scan.mode === 'shelf';
    if (!navigator.mediaDevices?.getUserMedia) throw new Error('nocam');
    const det = getDetector(); det.catch(() => { }); // 카메라를 먼저 켜고, 읽는 기능은 그동안 준비
    const saved = LS.get('bf-cam', null);
    try { await startCamera(saved); }
    catch (e) { if (!saved || e.name === 'Stale' || e.name === 'NotAllowedError') throw e; LS.del('bf-cam'); await startCamera(null); }
    // 카메라가 여러 개면 주 카메라(Android: "camera2 0")로 바꾸기. 초광각 카메라는 가까이 초점이 안 맞음
    scan.cams = await within(backCams(), 3000).catch(() => []);
    if (!live()) return;
    if (!LS.get('bf-cam', null) && scan.cams.length > 1) {
      const curId = scan.track?.getSettings?.().deviceId;
      const main = scan.cams.find(c => /camera2 0\b|camera 0\b/i.test(c.label));
      if (main && main.deviceId !== curId) await startCamera(main.deviceId).catch(e => { if (e.name === 'Stale') throw e; return startCamera(null); });
    }
    clearTimeout(slow); if (!live()) return;
    $('#camBtn').hidden = scan.cams.length < 2;
    if (!scan.detect) {
      say('바코드 읽기를 준비하는 중…');
      try { await det; } catch { say('바코드 읽는 기능을 불러오지 못했어요. 인터넷 연결을 확인해 주세요.<br><small><b>번호 입력</b>으로도 찾을 수 있어요.</small>' + RETRY); return; }
      if (!live()) return;
    }
    if (!quiet) say(scan.mode === 'shelf' ? '책 바코드를 차례로 비추세요. 찍히는 대로 책장에 담겨요.' : '바코드를 가운데 띠 안에 맞춰 주세요');
    scanTip(); startLoop(); checkDark(run);
  } catch (e) {
    clearTimeout(slow); if (e.name === 'Stale' || !live()) return;
    console.error(e); stopStream(); say(camError(e));
  } finally { clearTimeout(slow); if (run === scan.run) scan.starting = false; }
}
// 켜졌는데 화면이 새까마면 알려 줌 (다른 렌즈가 골라졌거나 가려진 경우)
async function checkDark(run) {
  await wait(2500);
  const v = $('#video'); if (run !== scan.run || !scan.stream || scan.found || !v.videoWidth) return;
  const c = document.createElement('canvas'); c.width = c.height = 16;
  const x = c.getContext('2d'); x.drawImage(v, 0, 0, 16, 16);
  const d = x.getImageData(0, 0, 16, 16).data; let top = 0;
  for (let i = 0; i < d.length; i += 4) top = Math.max(top, d[i], d[i + 1], d[i + 2]);
  if (top > 24) return;
  clearTimeout(scan.tipT);
  $('#scanHint').innerHTML = `화면이 너무 어두워요.<br><small>렌즈가 가려졌는지 보고, 그대로면 ${scan.cams.length > 1 ? '<b>카메라 바꾸기</b>나 ' : ''}아래 버튼을 눌러 주세요.</small>` + RETRY;
}
// 다른 앱이나 기본 카메라에 다녀오면 카메라가 꺼져 있을 수 있어 다시 켬
async function reviveCamera() {
  const run = scan.run;
  if (document.hidden || $('#scanner').hidden || scan.starting) return;
  if (scan.track?.readyState === 'live' && scan.track.muted) await wait(1500);
  if (run !== scan.run || document.hidden || $('#scanner').hidden || scan.starting || !scan.track) return;
  if (scan.track.readyState === 'ended' || scan.track.muted) await beginCamera(true);
}
async function switchCam() {
  if (scan.cams.length < 2 || scan.starting) return;
  const curId = scan.track?.getSettings?.().deviceId;
  const i = scan.cams.findIndex(c => c.deviceId === curId);
  const next = scan.cams[(i + 1) % scan.cams.length], run = ++scan.run; scan.starting = true;
  try { await startCamera(next.deviceId); LS.set('bf-cam', next.deviceId); toast(`카메라 ${scan.cams.indexOf(next) + 1} / ${scan.cams.length}`); }
  catch (e) {
    if (e.name === 'Stale') return;
    toast('이 카메라는 열 수 없어요'); await startCamera(curId).catch(x => { if (x.name !== 'Stale') $('#scanHint').innerHTML = camError(x); });
  } finally { if (run === scan.run) scan.starting = false; }
  if (run !== scan.run) return;
  startLoop(); checkDark(run);
}
// 폰 기본 카메라로 찍은 사진에서 읽기 (초점이 잘 맞음)
async function decodePhoto(file) {
  const hint = $('#scanHint'); hint.textContent = '사진에서 바코드를 찾는 중…';
  try {
    await getDetector();
    const bmp = await createImageBitmap(file, { imageOrientation: 'from-image' }).catch(() => createImageBitmap(file));
    const tries = [[0, 1600], [0, 1000], [90, 1600], [0, 2400]];
    for (const [rot, maxSide] of tries) {
      const k = Math.min(1, maxSide / Math.max(bmp.width, bmp.height));
      const w = Math.round(bmp.width * k), h = Math.round(bmp.height * k);
      if (rot) { scv.width = h; scv.height = w; scx.save(); scx.translate(h, 0); scx.rotate(Math.PI / 2); scx.drawImage(bmp, 0, 0, w, h); scx.restore(); }
      else { scv.width = w; scv.height = h; scx.drawImage(bmp, 0, 0, w, h); }
      const code = (await scan.detect(scv)).map(c => String(c).replace(/\D/g, '')).find(isIsbn13);
      if (code) {
        if (scan.mode === 'shelf') { scan.seen.delete(code); scan.last = 0; }
        handleCode(code);
        reviveCamera(); return;
      }
    }
    hint.innerHTML = '사진에서 책 바코드를 못 찾았어요.<br><small>바코드가 화면에 크고 선명하게 나오게 다시 찍어 주세요.</small>';
  } catch (e) { console.error(e); hint.textContent = '사진을 읽지 못했어요. 다시 찍어 주세요.'; }
  reviveCamera();
}
function handleCode(raw) {
  if ($('#scanner').hidden) return true;
  const code = String(raw).replace(/\D/g, '');
  if (!isIsbn13(code)) {
    if (code && code !== scan.bad) { scan.bad = code; $('#scanHint').textContent = '책 바코드가 아니에요. 978이나 979로 시작하는 바코드를 맞춰 주세요.'; }
    return false;
  }
  scan.found = true; clearTimeout(scan.tipT);
  if (scan.mode === 'shelf') {
    if (scan.seen.has(code) || Date.now() - scan.last < 1200) return false;
    scan.seen.add(code); scan.last = Date.now();
    navigator.vibrate?.(40);
    shelfAddIsbn(code);
    return false;
  }
  navigator.vibrate?.(60);
  closeScanner(false, true);
  onIsbn(code);
  return true;
}
async function shelfAddIsbn(isbn) {
  const msg = t => { if (!$('#scanner').hidden) $('#scanHint').textContent = t; };
  const ex = findByIsbn(isbn);
  if (ex) {
    if (ex.owned) msg(`이미 책장에 있어요: ${ex.title}`);
    else { store.put('books', { ...ex, owned: true }); scan.added++; msg(`담았어요 (${scan.added}권째): ${ex.title}`); }
    render(); return;
  }
  msg('책 정보를 찾는 중…');
  const info = await lookupIsbn(isbn);
  const lang = info?.title ? detectLang(info.title) : state.lib.lang;
  const same = info?.title && findLoose({ title: info.title, authors: info.authors, publisher: info.publisher, lang }, true);
  if (same) store.put('books', { ...same, isbn, owned: true, authors: same.authors || info.authors, publisher: same.publisher || info.publisher, pages: same.pages || info.pages || null, cover: same.cover || info.cover || '', ...(lang === 'en' ? { ...pickAR(same, { ar: lexToAR(info.lex), arEst: true }), lex: same.lex ?? info.lex ?? null } : {}) });
  else store.put('books', {
    id: isbn, isbn, title: info?.title || `제목 없음 (ISBN ${isbn})`, authors: info?.authors || '', publisher: info?.publisher || '', pages: info?.pages || null,
    cover: info?.cover || '', pubdate: info?.pubdate || '', lang, ...(lang === 'en' && info?.lex != null ? { lex: info.lex, ar: lexToAR(info.lex), arEst: lexToAR(info.lex) != null } : {}), owned: true, needsInfo: !info, createdAt: Date.now()
  });
  scan.added++;
  const near = info && !same && similarBooks({ title: info.title, authors: info.authors, lang }, b => b.id !== isbn && !b.isbn, 1).find(x => x.score >= LIKELY);
  if (near) scan.alike.push([isbn, near.b.id]);
  msg(near ? `담았어요 (${scan.added}권째): ${info.title}. 비슷한 책이 있어서 스캔을 마치면 확인할게요.` : info ? `담았어요 (${scan.added}권째): ${info.title}` : `정보를 못 찾아 번호로 담았어요 (${scan.added}권째). 나중에 제목을 고쳐 주세요.`);
  render();
}
function closeScanner(fromPop, keepHistory) {
  if ($('#scanner').hidden) return;
  clearTimeout(scan.timer); clearTimeout(scan.tipT); scan.timer = 0; scan.run++; scan.loop++; scan.starting = false;
  stopStream(); scan.torch = false;
  $('#video').srcObject = null; $('#scanner').hidden = true;
  if (scan.mode === 'shelf' && scan.added && !scan.alike.length) toast(`책장에 ${scan.added}권 담았어요`);
  const alike = scan.alike; scan.alike = [];
  if (alike.length) { const show = () => openAlike(alike); if (fromPop) setTimeout(show); else show(); return; }
  if (!fromPop && !keepHistory) popModal();
}
// 책장에 연속으로 담은 책 가운데 비슷한 책이 이미 있던 것들
function openAlike(pairs) {
  const list = pairs.map(p => p.map(id => state.books.get(id))).filter(([a, b]) => a && b);
  if (!list.length) { $('#sheet').hidden ? popModal() : closeSheet(); return; }
  openSheet(`<h2>같은 책인지 확인해 주세요</h2><p class="note">방금 담은 책과 제목이 비슷한 책이 이미 있어요. 같은 책이면 합치고, 다른 책이면 그대로 두세요.</p>
    ${list.map(([a, b]) => `<div class="alike"><span><b>${esc(a.title)}</b><small>이미 있는 책: ${esc(b.title)}</small></span><button class="ghost" data-act="mergePick" data-a="${esc(a.id)}" data-id="${esc(b.id)}">합치기</button></div>`).join('')}
    <div class="btns"><button class="ghost" data-act="closeSheet">닫기</button></div>`, () => openAlike(pairs));
}
function onIsbn(isbn) {
  const b = findByIsbn(isbn);
  if (b) openBook(b.id, { scanned: true });
  else openNewBook(isbn, 'record');
}

function ensureBookFromWish(w) {
  const lang = w.lang || detectLang(w.title);
  let b = findLoose({ isbn: w.isbn, title: w.title, authors: w.authors, publisher: w.publisher, lang });
  if (!b) { b = { id: w.isbn || 'm-' + uid(), isbn: w.isbn || '', title: w.title, authors: w.authors || '', publisher: w.publisher || '', cover: w.cover || '', lang, owned: false, createdAt: Date.now() }; store.put('books', b); }
  return b;
}

/* ---------- events ---------- */
let installEvt = null;
addEventListener('beforeinstallprompt', e => { e.preventDefault(); installEvt = e; if (state.view === 'settings') render(); });

document.addEventListener('click', async e => {
  const nav = e.target.closest('[data-view]');
  if (nav) { state.view = nav.dataset.view; render(); scrollTo(0, 0); return; }
  if (e.target.id === 'sheet') { closeSheet(); return; }
  if (e.target.id === 'video') { focusAt(e); return; }
  const btn = e.target.closest('[data-act]'); if (!btn) return;
  const id = btn.dataset.id;
  switch (btn.dataset.act) {
    case 'scan': openScanner('record'); break;
    case 'closeScan': closeScanner(); break;
    case 'typeIsbn': closeScanner(false, true); openNewBook('', 'record'); break;
    case 'torch': {
      const tr = scan.track; if (!tr) break;
      scan.torch = !scan.torch; tr.applyConstraints({ advanced: [{ torch: scan.torch }] }).catch(() => { });
      btn.classList.toggle('on', scan.torch); break;
    }
    case 'switchCam': switchCam(); break;
    case 'retryCam': beginCamera(); break;
    case 'photo': $('#photoIn').click(); break;
    case 'manual': openNewBook('', 'record'); break;
    // 영어영상
    case 'videoAdd': openVideo(null); break;
    case 'video': openVideo(id); break;
    case 'durAdd': { const n = +btn.dataset.m, pfx = btn.dataset.p; setDur(pfx, n ? durTotal(pfx) + n : 0); break; }
    // 별점
    case 'star': {
      const box = btn.closest('.stars'); const inp = $('#' + box.dataset.for); let n = +btn.dataset.n;
      if (+inp.value === n) n = 0;
      inp.value = n || '';
      box.querySelectorAll('button').forEach(b => b.classList.toggle('on', +b.dataset.n <= n));
      box.querySelector('.snum').textContent = n ? n + '점' : '선택 안 함';
      if (box.dataset.for === 'bkRate') {
        const b = state.books.get($('#addRead')?.dataset.id); const who = $('#adWho')?.value || state.current;
        if (b) {
          const ratings = { ...(b.ratings || {}) }; if (n) ratings[who] = n; else delete ratings[who];
          store.put('books', { ...b, ratings }); render();
          toast(n ? `${state.profiles.get(who)?.name}님 별점 ${n}점` : '별점을 지웠어요');
        }
      }
      break;
    }
    // 달력
    case 'calDay': state.cal.sel = btn.dataset.d; renderHomeList(); break;
    case 'calMove': {
      const [y, m] = state.cal.month.split('-').map(Number); const d = new Date(y, m - 1 + (+btn.dataset.d), 1);
      state.cal.month = ymd(d).slice(0, 7); renderHomeList(); break;
    }
    case 'calToday': state.cal = { month: today().slice(0, 7), sel: today() }; renderHomeList(); break;
    case 'dayBook': state.presetDate = state.cal.sel; openNewBook('', 'record'); break;
    case 'dayVideo': state.presetDate = state.cal.sel; openVideo(null); break;
    case 'arFind': {
      const f = $('#bookForm'), msg = $('#nbArMsg'); btn.disabled = true; msg.textContent = '렉사일을 찾는 중…';
      let v = null, err = false;
      try { v = await findLex(toIsbn13($('#nbIsbn').value), $('#nbTitle').value.trim(), $('#nbAuthors').value.trim()); } catch { err = true; }
      if ($('#bookForm') !== f) break;
      btn.disabled = false;
      if (v == null) { msg.textContent = err ? '불러오지 못했어요. 인터넷 연결을 확인하고 다시 눌러 주세요.' : LEX_NONE; break; }
      msg.textContent = $('#nbAr').dataset.est ? AR_EST_MSG : '';
      const kept = [];
      if (!fillLex(v) && normLex($('#nbLex').value) !== v) kept.push(`렉사일 ${fmtLex(v)}`);
      const est = estAR(normLex($('#nbLex').value));
      if (est != null && !$('#nbAr').dataset.est) kept.push(`AR 약 ${est}`);
      if (kept.length) msg.textContent = `찾은 값은 ${kept.join(', ')}이에요. 직접 적은 값은 그대로 뒀어요.`;
      break;
    }
    case 'arSite':
      navigator.clipboard?.writeText($('#nbTitle').value.trim()).catch(() => { });
      window.open('https://www.arbookfind.com/', '_blank', 'noopener'); break;
    case 'lookup': {
      const isbn = toIsbn13($('#nbIsbn').value);
      if (!isbn) { toast('ISBN 13자리(또는 10자리)를 확인해 주세요'); break; }
      $('#nbIsbn').value = isbn;
      const ex = findByIsbn(isbn);
      if (ex) { openBook(ex.id, { scanned: true }); break; }
      fillLookup(isbn); break;
    }
    case 'book': openBook(id, { kind: btn.dataset.kind, who: btn.dataset.who }); break;
    case 'closeSheet': closeSheet(); break;
    case 'more': state.homeLimit += 60; renderHomeList(); break;
    case 'homeMode': state.homeMode = btn.dataset.v; render(); break;
    case 'homeType': state.homeType = btn.dataset.v; state.homeLimit = 60; render(); break;
    case 'editRead': openReadEdit(id); break;
    case 'delRead': {
      const r = state.reads.get(id); if (!r) break;
      if (confirm(`${fmtRec(r.date)} ${isVideo(r) ? '영어영상 ' : ''}기록(${recLabel(r)})을 지울까요?`)) { store.del('reads', id); if ($('#videoForm')) closeSheet(); else if ($('#readForm')) openBook(r.bookId); render(); }
      break;
    }
    // 책장에서 찾아 고르기 · 합치기
    case 'nbFind':
      $('#findBox').innerHTML = `<label for="nbFindQ">우리집 책장에서 찾기</label><input type="search" id="nbFindQ" placeholder="제목, 시리즈, 저자" autocomplete="off"><div id="nbHits"></div>`;
      $('#nbFindQ').focus(); break;
    case 'nbTake':
      $('#bookForm').dataset.pick = id; $('#sameBox').dataset.sel = id; if (!$('#nbTitle').value.trim()) $('#nbTitle').value = state.books.get(id)?.title || '';
      updateSameBox(); chooseSame(id); $('#nbFindQ').value = ''; $('#nbHits').innerHTML = '';
      $('#sameBox').scrollIntoView({ block: 'center' }); break;
    case 'merge': openMerge(id); break;
    case 'mergePick': openMergeAsk(btn.dataset.a || $('#mergeForm').dataset.id, id); break;
    case 'mergeUndo': undoMerge(id); break;
    case 'editBook': openSheet(bookForm({ mode: 'edit', b: state.books.get(id) })); break;
    case 'delBook': {
      const rs = [...state.reads.values()].filter(r => r.bookId === id);
      if (!confirm(`이 책과 기록 ${rs.length}건을 모두 지울까요? 되돌릴 수 없어요.`)) break;
      rs.forEach(r => store.del('reads', r.id)); store.del('books', id); closeSheet(); render(); toast('지웠어요'); break;
    }
    case 'toggleOwned': {
      const b = state.books.get(id); if (!b) break;
      store.put('books', { ...b, owned: !b.owned }); render();
      toast(b.owned ? '책장에서 뺐어요' : `${LANG_LABEL[bookLang(b)]} 책장에 넣었어요`); break;
    }
    case 'toggleAudio': {
      const b = state.books.get(id); if (!b) break;
      store.put('books', { ...b, audio: !b.audio }); render();
      toast(b.audio ? '음원 없음으로 바꿨어요' : '음원 있음으로 표시했어요'); break;
    }
    case 'bookWish': {
      const b = state.books.get(id); const who = $('#adWho')?.value || state.current;
      const dup = [...state.wishes.values()].some(w => w.profileId === who && w.status !== 'done' && ((w.isbn && w.isbn === b.isbn) || (norm(w.title) === norm(b.title) && looseSame(b, w.authors, w.publisher))));
      if (dup) { toast('이미 빌릴 책 목록에 있어요'); break; }
      const nw = { id: uid(), profileId: who, title: b.title, authors: b.authors || '', publisher: b.publisher || '', isbn: b.isbn || '', cover: b.cover || '', lang: bookLang(b), note: '', status: 'want', createdAt: Date.now() };
      store.put('wishes', nw); openWish(nw);
      toast(`${state.profiles.get(who)?.name}님 빌릴 책에 넣었어요`); break;
    }
    case 'pickProfile': pickProfileSheet(); break;
    case 'setProfile': state.current = id; state.lib.who = ''; LS.set('bf-current', id); closeSheet(); render(); break;
    case 'addProfile': openSheet(profileForm(null)); setTimeout(() => $('#pfName')?.focus(), 50); break;
    case 'editProfile': openSheet(profileForm(state.profiles.get(id))); break;
    case 'delProfile': {
      const p = state.profiles.get(id); const rs = readsOf(id); const ws = [...state.wishes.values()].filter(w => w.profileId === id);
      if (!confirm(`'${p.name}' 프로필과 기록 ${rs.length}건, 빌릴 책 ${ws.length}권, 보상 ${rewardsOf(p).length}개를 모두 지울까요? 되돌릴 수 없어요.`)) break;
      rs.forEach(r => store.del('reads', r.id)); ws.forEach(w => store.del('wishes', w.id)); store.del('profiles', id);
      for (const c of state.challenges.values()) if (c.profileIds.includes(id)) store.put('challenges', { ...c, profileIds: c.profileIds.filter(x => x !== id) });
      ensureCurrent(); closeSheet(); render(); break;
    }
    // 책장
    case 'libTab': state.lib.tab = btn.dataset.v; render(); break;
    case 'libLang': state.lib.lang = btn.dataset.v; state.lib.step = 'all'; state.lib.limit = 100; render(); break;
    case 'libFilter': state.lib.filter = btn.dataset.v; state.lib.limit = 100; renderShelfList(); break;
    case 'libMore': state.lib.limit += 100; renderShelfList(); break;
    case 'shelfScan': openScanner('shelf'); break;
    case 'shelfAdd': openNewBook('', 'shelf'); break;
    case 'shelfFile': $('#shelfFile').click(); break;
    case 'shelfPaste': pasteSheet(); break;
    case 'pasteGo': {
      const items = parseText($('#pasteText').value);
      if (!items.length) { toast('책 제목을 한 줄에 하나씩 적어 주세요'); break; }
      previewImport(items); break;
    }
    case 'imAll': $$('.imlist input').forEach(c => c.checked = btn.dataset.v === '1'); updateImport(); break;
    case 'imGoneAll': $$(`.imdrop[data-l=${btn.dataset.l}]`).forEach(c => { c.checked = btn.dataset.v === '1'; imp.drop[c.checked ? 'add' : 'delete'](c.dataset.id); }); updateImport(); break;
    case 'imDo': doImport(); break;
    // 그동안 읽은 책
    case 'rdOpen': ri = null; openReadsImport(); break;
    case 'rdFile': $('#readsFile').click(); break;
    case 'rdSample': readsSample(); break;
    case 'rdUndo': undoReads(); break;
    case 'rdPaste': { const v = $('#readsText').value; if (!v.trim()) { toast('책 제목을 한 줄에 하나씩 적어 주세요'); break; } previewReads(parseReadsText(v), '붙여넣은 목록'); break; }
    case 'riAll': ri.off = new Set(btn.dataset.v === '1' ? [] : ri.items.keys()); $$('.rirow').forEach(c => { c.checked = btn.dataset.v === '1'; }); updateReads(); break;
    case 'riDo': doImportReads(); break;
    // 빌릴 책
    case 'wishAdd': openWish(); setTimeout(() => $('#wfTitle')?.focus(), 50); break;
    case 'wishLookup': {
      const isbn = toIsbn13($('#wfIsbn').value);
      if (!isbn) { toast('ISBN 13자리(또는 10자리)를 확인해 주세요'); break; }
      $('#wfIsbn').value = isbn;
      const ex = findByIsbn(isbn);
      const info = ex || await lookupIsbn(isbn);
      if (!info || !$('#wfTitle')) { toast('책 정보를 못 찾았어요. 제목을 직접 적어 주세요.'); break; }
      $('#wfTitle').value = info.title; $('#wfAuthors').value = info.authors || ''; $('#wfPub').value = info.publisher || '';
      setRadio('wfLang', ex ? bookLang(ex) : detectLang(info.title));
      $('#wfTitle').dataset.cover = info.cover || '';
      if (WF.areas.length) wfFind();
      break;
    }
    case 'wishEdit': { const w = state.wishes.get(id); if (w) openWish(w); break; }
    case 'wishTab': state.lib.wtab = btn.dataset.v; render(); break;
    case 'wishWay': { const w = state.wishes.get(id); if (w) { store.put('wishes', { ...w, way: w.way === btn.dataset.v ? '' : btn.dataset.v }); render(); } break; }
    case 'wfArea': {
      const v = btn.dataset.v; WF.areas = AREAS.map(a => a[0]).filter(c => c === v ? !WF.areas.includes(c) : WF.areas.includes(c));
      LS.set('bf-areas', WF.areas); WF.run++; Object.assign(WF, { busy: '', msg: '', libs: [], cands: [] }); renderWF();
      if (WF.areas.length && ($('#wfTitle').value.trim() || $('#wfIsbn').value.trim())) wfFind();
      break;
    }
    case 'wfFind': wfFind(); break;
    case 'wfCand': {
      const c = WF.cands[+btn.dataset.i]; if (!c) break;
      $('#wfIsbn').value = c.isbn; $('#wfTitle').value = c.title; $('#wfAuthors').value = c.authors; $('#wfPub').value = c.publisher; setRadio('wfLang', detectLang(c.title));
      wfFind(); break;
    }
    case 'libKeySave': {
      const k = $('#libKeyIn').value.trim(); if (!k) { toast('인증키를 붙여 넣어 주세요'); break; }
      saveLibKey(k); toast('인증키를 저장했어요');
      if ($('#wfLib')) { WF.keyOpen = false; WF.msg = ''; renderWF(); if (WF.areas.length && ($('#wfTitle').value.trim() || $('#wfIsbn').value.trim())) wfFind(); } else render();
      break;
    }
    case 'libKeyDel': if (confirm('저장한 인증키를 지울까요?')) { saveLibKey(''); render(); } break;
    case 'loanDays': $('#lnDue').value = ymd(addDays(parseYmd($('#lnFrom').value || today()), +btn.dataset.n)); break;
    case 'loanMore': $('#lnDue').value = ymd(addDays(parseYmd($('#lnDue').value || today()), +btn.dataset.n)); break;
    case 'wishDue': { const w = state.wishes.get(id); if (w) openSheet(loanForm(w)); break; }
    case 'goLoan': goLoan(id); break;
    case 'dueOn': {
      if (await Notification.requestPermission() !== 'granted') { toast('알림이 허용되지 않았어요'); render(); break; }
      LS.set('bf-due', true); render(); setupBg(); toast('반납 알림을 켰어요'); break;
    }
    case 'dueOff': LS.set('bf-due', false); render(); (await swReg())?.periodicSync?.unregister('due').catch(() => { }); toast('반납 알림을 껐어요'); break;
    case 'dueTest': {
      const reg = await swReg(); if (!reg) { toast('앱을 완전히 껐다 켠 뒤 다시 눌러 주세요'); break; }
      reg.showNotification('도서관 책 반납 알림', { body: '알림이 이렇게 와요.', icon: 'icons/icon-192.png', tag: 'due-test' }).catch(() => toast('알림을 보내지 못했어요')); break;
    }
    case 'wishBorrow': { const w = state.wishes.get(id); if (w) openSheet(loanForm(w)); break; }
    case 'wishDone': { const w = state.wishes.get(id); if (w) { store.put('wishes', { ...w, status: 'done', doneAt: today() }); render(); toast('반납 탭으로 옮겼어요'); } break; }
    case 'wishBack': { const w = state.wishes.get(id); if (w) { store.put('wishes', { ...w, status: 'want', borrowedAt: '', dueAt: '', doneAt: '' }); render(); toast('빌릴 책 탭으로 옮겼어요'); } break; }
    case 'wishRead': {
      const w = state.wishes.get(id); if (!w) break;
      const b = ensureBookFromWish(w);
      if (w.profileId !== state.current) { state.current = w.profileId; LS.set('bf-current', w.profileId); }
      render(); openBook(b.id);
      break;
    }
    case 'wishDel': {
      const w = state.wishes.get(id);
      if (w && confirm(`'${w.title}'을(를) 목록에서 지울까요?`)) { store.del('wishes', id); render(); }
      break;
    }
    // 통계
    case 'statsTab': state.stats.tab = btn.dataset.v; render(); break;
    case 'period': state.stats.period = btn.dataset.v; render(); break;
    case 'who': state.stats.who = btn.dataset.v; render(); break;
    case 'stype': state.stats.type = btn.dataset.v; render(); break;
    case 'metric': state.stats.metric = btn.dataset.v; state.stats.back = null; render(); break;
    case 'chartType': state.stats.chart = btn.dataset.v; LS.set('bf-chart', btn.dataset.v); render(); break;
    case 'shift': state.stats.anchor = shiftAnchor(state.stats.period, state.stats.anchor, +btn.dataset.d); render(); break;
    case 'toToday': state.stats.anchor = today(); render(); break;
    case 'drill': state.stats.period = btn.dataset.p; state.stats.anchor = btn.dataset.a; render(); scrollTo(0, 0); break;
    // 챌린지
    case 'goCh': state.view = 'stats'; state.stats.tab = 'ch'; render(); scrollTo(0, 0); break;
    case 'chAdd': openChallenge(null); setTimeout(() => $('#chName')?.focus(), 50); break;
    case 'chPreset': {
      openChallenge(null); const d = btn.dataset;
      $('#chName').value = d.l; setRadio('chUnit', d.u); setRadio('chMetric', d.m); $('#chTarget').value = d.n;
      if (d.l.includes('영상')) setRadio('chType', 'video'); else if (d.l.includes('영어')) setRadio('chType', 'en');
      if (d.u === 'custom') $('#chEnd').focus();
      syncChForm(); break;
    }
    case 'chEdit': openChallenge(state.challenges.get(id)); break;
    case 'shelfCh': { // 책장에서 보고 있던 책장·단계·사람 그대로
      const L = state.lib, on = !btn.dataset.all, step = on && L.step !== 'all' ? [L.step] : [];
      openChallenge({ shelf: true, type: on ? L.lang : 'all', steps: step, target: 3, name: step[0] ? `${step[0]} 안 읽은 책 읽기` : '안 읽은 우리집 책 읽기',
        profileIds: on && L.who === 'all' ? profilesSorted().map(p => p.id) : [(on && L.who) || state.current] });
      break;
    }
    case 'chAllLeft': $('#chTarget').value = btn.dataset.n; syncChShelf(); break;
    case 'chBooks': openChBooks(state.challenges.get(id), btn.dataset.pid, +btn.dataset.n || 100); break;
    case 'chDel': {
      const c = state.challenges.get(id);
      if (c && confirm(`'${c.name}' 챌린지를 지울까요?${c.claims?.length ? ` 이미 받은 보상 ${c.claims.length}번은 「받은 보상」에 남아요.` : ''} 읽은 기록은 그대로 남아요.`)) {
        for (const pid of new Set((c.claims || []).map(x => x.pid))) // 받은 내역은 프로필로 옮겨 남김
          saveReward(pid, { id: 'ch-' + id, src: c.name, text: c.reward || '', target: c.target, metric: c.metric, type: c.type, repeat: 'once', start: c.start || '', off: true, claims: c.claims.filter(x => x.pid === pid), createdAt: Date.now() });
        store.del('challenges', id); closeSheet(); render(); }
      break;
    }
    // 보상
    case 'msEdit': { const p = state.profiles.get(btn.dataset.pid); if (p && MS[btn.dataset.m]) openSheet(msForm(p, btn.dataset.m)); break; }
    case 'msMore': {
      const pg = MS[$('#msForm').dataset.m].metric === 'pages';
      $('#msRows').insertAdjacentHTML('beforeend', `<div class="msrow msnew"><span><input name="msAt" type="number" inputmode="numeric" min="1" placeholder="${pg ? '15' : '700'}" aria-label="단계">${pg ? '만 쪽' : '권'}</span>
        <input name="msText" maxlength="60" placeholder="보상" aria-label="보상" autocomplete="off"></div>`);
      $('#msRows').lastElementChild.querySelector('input').focus(); break;
    }
    case 'chClaim': {
      const c = state.challenges.get(id), pid = btn.dataset.pid, key = c && chWait(c, pid)[0]; if (!key) break;
      store.put('challenges', { ...c, claims: [...(c.claims || []), { id: uid(), pid, key, date: today(), text: c.reward }] });
      render(); toast(`${state.profiles.get(pid)?.name}님이 '${c.reward}' 보상을 받았어요`); break;
    }
    case 'chUndo': {
      const c = state.challenges.get(id); if (!c) break;
      store.put('challenges', { ...c, claims: (c.claims || []).filter(x => x.id !== btn.dataset.cid) });
      render(); toast('받기 전으로 되돌렸어요'); break;
    }
    case 'partyTest': { const p = cur(); if (p) celebrate([{ p, goals: [['한글책 누적 1만 쪽', '달성']], gifts: ['여기에 적어 둔 보상이 나와요'] }]); break; }
    case 'partyClose': closeParty(); break;
    case 'partyGo': closeParty(); closeSheet(); state.view = 'stats'; state.stats.tab = 'rw'; render(); scrollTo(0, 0); break;
    case 'goRw': state.view = 'stats'; state.stats.tab = 'rw'; render(); scrollTo(0, 0); break;
    case 'rwAdd': openSheet(rewardForm(null, btn.dataset.pid)); setTimeout(() => $('#rwText')?.focus(), 50); break;
    case 'rwEdit': { const rw = state.profiles.get(btn.dataset.pid)?.rewards?.[id]; if (rw) openSheet(rewardForm(rw, btn.dataset.pid)); break; }
    case 'rwClaim': {
      const pid = btn.dataset.pid, rw = state.profiles.get(pid)?.rewards?.[id]; if (!rw || !rwState(rw, pid).wait) break;
      saveReward(pid, { ...rw, claims: [...(rw.claims || []), { id: uid(), date: today(), text: rw.text }] });
      render(); toast(`${state.profiles.get(pid).name}님이 '${rw.text}' 보상을 받았어요`); break;
    }
    case 'rwUndo': {
      const pid = btn.dataset.pid, p = state.profiles.get(pid), rw = p?.rewards?.[id]; if (!rw) break;
      const claims = (rw.claims || []).filter(c => c.id !== btn.dataset.cid);
      if (rw.off && !confirm('이미 지운 보상이라 받은 내역에서 완전히 사라져요. 지울까요?')) break;
      if (rw.off && !claims.length) { const rewards = { ...p.rewards }; delete rewards[id]; store.put('profiles', { ...p, rewards }); }
      else saveReward(pid, { ...rw, claims });
      render(); toast(rw.off ? '받은 내역에서 지웠어요' : '받기 전으로 되돌렸어요'); break;
    }
    case 'goGot': state.stats.tab = 'got'; state.stats.gotWho = btn.dataset.pid; render(); scrollTo(0, 0); break;
    case 'gotWho': state.stats.gotWho = btn.dataset.v; render(); break;
    case 'rwDel': {
      const p = state.profiles.get(btn.dataset.pid), rw = p?.rewards?.[id]; if (!rw) break;
      const n = (rw.claims || []).length;
      if (!confirm(`'${rw.text}' 보상을 지울까요?${n ? ` 이미 받은 내역 ${n}번은 「받은 보상」에 남아요.` : ''} 읽은 기록은 그대로 남아요.`)) break;
      const rewards = { ...p.rewards }; if (n) rewards[id] = { ...rw, off: true }; else delete rewards[id];
      store.put('profiles', { ...p, rewards }); closeSheet(); render(); toast('보상을 지웠어요'); break;
    }
    // 가족 · 백업
    case 'createFamily':
      if (confirm('가족 저장소를 만들고 이 폰의 기록을 옮길까요?')) startFamily(genCode(), true);
      break;
    case 'joinFamily': joinSheet(); break;
    case 'copyCode':
      try { await navigator.clipboard.writeText(fmtCode(store.family)); toast('복사했어요'); } catch { toast('코드를 길게 눌러 복사해 주세요'); }
      break;
    case 'leave':
      if (!confirm('이 폰을 가족 저장소에서 끊을까요? 지금까지의 기록은 이 폰에 복사해 둬요.')) break;
      { const d = {}; for (const c of COLS) d[c] = [...state[c].values()]; LS.set('bf-data', d); }
      LS.del('bf-family'); location.reload(); break;
    case 'export': {
      const data = { app: 'bookfoot', version: 3, exportedAt: new Date().toISOString() };
      for (const c of COLS) data[c] = [...state[c].values()];
      data.profiles = data.profiles.map(({ libKey: _, ...p }) => p); // 인증키는 백업 파일에 넣지 않음
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([JSON.stringify(data, null, 1)], { type: 'application/json' }));
      a.download = `책발자국-백업-${today()}.json`; document.body.appendChild(a); a.click(); a.remove();
      break;
    }
    case 'import': $('#importFile').click(); break;
    case 'reload': location.reload(); break;
    case 'install': installEvt?.prompt(); installEvt = null; break;
  }
});

document.addEventListener('submit', e => {
  e.preventDefault();
  const before = ['bookForm', 'addRead', 'videoForm', 'readForm'].includes(e.target.id) ? achSnap() : null;
  onSubmit(e.target);
  if (before) celebrate(achDiff(before));
});
function onSubmit(f) {
  if (f.id === 'msForm') saveMs(f);
  if (f.id === 'onbForm') {
    const name = $('#onbName').value.trim(); if (!name) return;
    const p = { id: uid(), name, color: COLORS[0], createdAt: Date.now() };
    store.put('profiles', p); state.current = p.id; LS.set('bf-current', p.id); render();
  }
  if (f.id === 'profileForm') {
    const name = $('#pfName').value.trim(); if (!name) return;
    const color = f.querySelector('[name=pfColor]:checked')?.value || COLORS[0];
    const old = state.profiles.get(f.dataset.id);
    const p = old ? { ...old, name, color } : { id: uid(), name, color, createdAt: Date.now() };
    store.put('profiles', p);
    if (!state.current) { state.current = p.id; LS.set('bf-current', p.id); }
    closeSheet(); render(); toast('저장했어요');
  }
  if (f.id === 'bookForm') {
    const title = $('#nbTitle').value.trim(); if (!title) return;
    const rawIsbn = $('#nbIsbn').value.trim();
    const isbn = rawIsbn ? toIsbn13(rawIsbn) : '';
    if (rawIsbn && !isbn) { toast('ISBN 번호를 확인해 주세요 (13자리)'); return; }
    const lang = radioVal('nbLang') || detectLang(title);
    const owned = $('#nbOwned').checked;
    const fields = { title, authors: $('#nbAuthors').value.trim(), publisher: $('#nbPub').value.trim(), pages: num($('#nbTotal').value), cover: $('#nbCover').value, lang, owned, needsInfo: false, step: normStep($('#nbStep').value) || null, series: normSeries($('#nbSeries').value) || null,
      ar: lang === 'en' ? normAR($('#nbAr').value) : null, audio: lang === 'en' && $('#nbAudio').checked };
    const lexIn = $('#nbLex').value.trim();
    if (lang === 'en' && lexIn && normLex(lexIn) == null) { toast('렉사일은 470L이나 BR100L처럼 적어 주세요'); $('#nbLex').focus(); return; }
    fields.lex = lang === 'en' ? normLex(lexIn) : null;
    fields.arEst = fields.ar != null && !!$('#nbAr').dataset.est;
    if (f.dataset.mode === 'edit') {
      const b = state.books.get(f.dataset.id); if (!b) return;
      store.put('books', { ...b, ...fields, isbn: b.isbn || isbn || '' }); openBook(b.id); render(); toast('저장했어요'); return;
    }
    // 같은 제목의 책 선택
    updateSameBox();
    const pick = radioVal('nbSame');
    if ($('#sameBox')?.children.length && !pick) { toast('같은 책일 수 있는 책이 있어요. 어떤 책인지 골라 주세요.'); $('#sameBox').scrollIntoView({ block: 'center' }); return; }
    const byIsbn = isbn && findByIsbn(isbn), chosen = pick && pick !== 'new' ? state.books.get(pick) : null;
    if (byIsbn && chosen && byIsbn !== chosen) { toast(`이 ISBN은 이미 '${byIsbn.title}'에 있어요. 같은 책이면 책 화면에서 합쳐 주세요.`); return; }
    const ex = byIsbn || chosen;
    let id;
    if (ex) {
      id = ex.id;
      store.put('books', { ...ex, cover: ex.cover || fields.cover || '', isbn: ex.isbn || '', ...withIsbn(ex, isbn), authors: ex.authors || fields.authors, publisher: ex.publisher || fields.publisher, pages: ex.pages || fields.pages, ...pickAR(ex, fields), lex: ($('#nbLex').dataset.auto ? ex.lex ?? fields.lex : fields.lex ?? ex.lex) ?? null, audio: !!(ex.audio || fields.audio), step: ex.step || fields.step, series: ex.series || fields.series, owned: ex.owned || owned });
    } else {
      id = isbn || 'm-' + uid();
      store.put('books', { id, isbn: isbn || '', ...fields, pubdate: $('#nbCoverBox')?.dataset.pub || '', createdAt: Date.now() });
    }
    const rate = num($('#nbRate')?.value);
    if (rate) {
      const who = $('#nbRec')?.checked ? $('#nbWho').value : state.current; const bb = state.books.get(id);
      store.put('books', { ...bb, ratings: { ...(bb.ratings || {}), [who]: rate } });
    }
    let msg = owned ? `${LANG_LABEL[lang]} 책장에 넣었어요` : '저장했어요';
    if ($('#nbRec')?.checked) {
      const rec = saveRecord('nb', id);
      if (!rec) { openBook(id); render(); return; }
      msg = recToast(rec);
    }
    toast(msg); openBook(id); render();
  }
  if (f.id === 'addRead') {
    const b = state.books.get(f.dataset.id);
    const tot = num($('#adTotal')?.value);
    if (tot && !b.pages) store.put('books', { ...b, pages: tot });
    const rec = saveRecord('ad', f.dataset.id);
    if (rec) { setDur('ad', 0); toast(recToast(rec)); render(); prefillRec('ad', f.dataset.id); }
  }
  if (f.id === 'mergeAsk') { const k = radioVal('mgKeep'); doMerge(k, k === f.dataset.a ? f.dataset.b : f.dataset.a); }
  if (f.id === 'readForm') saveReadEdit(f.dataset.id);
  if (f.id === 'videoForm') {
    const minutes = durTotal('vf');
    if (!minutes) { toast('시청 시간을 적어 주세요'); $('#vfM').focus(); return; }
    if (minutes > 24 * 60) { toast('하루 24시간을 넘을 수 없어요'); return; }
    const old = state.reads.get(f.dataset.id);
    const rec = { ...(old || { id: uid(), createdAt: Date.now() }), kind: 'video', status: 'done', profileId: $('#vfWho').value, date: $('#vfDate').value || old?.date || today(),
      title: $('#vfTitle').value.trim(), minutes, rating: num($('#vfRate').value) || null, note: $('#vfNote').value.trim(), step: normStep($('#vfStep').value) || null };
    store.put('reads', rec);
    closeSheet(); if (rec.date !== NODATE) { state.cal.sel = rec.date; state.cal.month = rec.date.slice(0, 7); } render();
    toast(`${state.profiles.get(rec.profileId)?.name}님 영어영상 ${fmtMin(minutes)} ${old ? '고쳤어요' : '기록했어요'}`);
  }
  if (f.id === 'wishForm') {
    const title = $('#wfTitle').value.trim(); if (!title) return;
    const isbn = toIsbn13($('#wfIsbn').value) || '';
    const who = $('#wfWho').value;
    const old = state.wishes.get(f.dataset.id) || { id: uid(), status: 'want', createdAt: Date.now() };
    const libName = $('#wfLibName').value.trim(), lib = WF.libs.find(l => l.code === WF.sel && l.name === libName);
    store.put('wishes', {
      ...old, profileId: who, title, authors: $('#wfAuthors').value.trim(), publisher: $('#wfPub').value.trim(), isbn, cover: $('#wfTitle').dataset.cover || '',
      lang: radioVal('wfLang') || detectLang(title), note: $('#wfNote').value.trim(), way: radioVal('wfWay') || '',
      areas: WF.areas, libs: WF.libs.map(({ code, name, area, call, room, home }) => ({ code, name, area, call, room, home })),
      libCode: lib?.code || '', libName, callNo: $('#wfCall').value.trim(), room: lib?.room || ''
    });
    closeSheet(); state.view = 'library'; state.lib.tab = 'wish'; state.lib.wtab = old.status;
    if (who !== state.current) { state.current = who; LS.set('bf-current', who); }
    render(); toast(f.dataset.id ? '저장했어요' : '빌릴 책에 추가했어요');
  }
  if (f.id === 'loanForm') {
    const w = state.wishes.get(f.dataset.id); if (!w) return;
    const borrowedAt = $('#lnFrom').value, dueAt = $('#lnDue').value;
    if (!borrowedAt || !dueAt) return;
    if (dueAt < borrowedAt) { toast('반납 예정일이 빌린 날보다 빨라요'); return; }
    const isNew = w.status !== 'borrowed';
    store.put('wishes', { ...w, status: 'borrowed', borrowedAt, dueAt });
    closeSheet(); state.lib.wtab = 'borrowed'; render(); toast(isNew ? '대출 완료 탭으로 옮겼어요' : '반납일을 바꿨어요');
  }
  if (f.id === 'chForm') {
    const name = $('#chName').value.trim(); const unit = radioVal('chUnit');
    const start = $('#chStart').value || today(), end = $('#chEnd').value || '';
    const target = num($('#chTarget').value);
    const ids = $$('[name=chWho]:checked').map(x => x.value);
    if (!name || !target) return;
    if (unit === 'custom' && !end) { toast('끝나는 날을 정해 주세요'); return; }
    if (end && end < start) { toast('끝나는 날이 시작일보다 빨라요'); return; }
    if (!ids.length) { toast('참여할 가족을 한 명 이상 골라 주세요'); return; }
    const old = state.challenges.get(f.dataset.id), reward = $('#chReward').value.trim();
    store.put('challenges', { ...(old || { id: uid(), createdAt: Date.now() }), name, unit, start, end, target, ...(radioVal('chKind') !== 'read' ? { shelf: true, shelfAll: radioVal('chKind') === 'shelfAll', steps: chSteps, metric: 'books', type: radioVal('chLang') || 'all' } : { shelf: false, shelfAll: false, steps: [], metric: radioVal('chMetric') || 'books', type: radioVal('chType') || 'all' }), profileIds: ids, reward, rewardFrom: reward ? (old?.reward && old.rewardFrom) || today() : '' });
    closeSheet(); state.view = 'stats'; state.stats.tab = 'ch'; render(); toast('챌린지를 저장했어요');
  }
  if (f.id === 'rwForm') {
    const text = $('#rwText').value.trim(); if (!text) { toast('보상을 적어 주세요'); return; }
    const old = state.profiles.get(f.dataset.pid)?.rewards?.[f.dataset.id];
    const pids = f.dataset.id ? [f.dataset.pid] : $$('[name=rwWho]:checked').map(x => x.value);
    if (!pids.length) { toast('보상을 받을 가족을 골라 주세요'); return; }
    const target = num($('#rwTarget').value); if (!target) { toast('목표 독서량을 적어 주세요'); return; }
    const cond = old?.claims?.length ? {} : { target, metric: radioVal('rwMetric') || 'books', type: radioVal('rwType') || 'all', repeat: radioVal('rwRepeat') || 'once', start: $('#rwStart').value || today() };
    for (const pid of pids) saveReward(pid, { ...(old || { id: uid(), createdAt: Date.now(), claims: [] }), text, ...cond });
    closeSheet(); state.view = 'stats'; state.stats.tab = 'rw'; render(); toast('보상을 저장했어요');
  }
  if (f.id === 'joinForm') {
    const code = normCode($('#joinCode').value);
    if (code.length !== 12) { toast('12자리 코드를 확인해 주세요'); return; }
    startFamily(code, true);
  }
}

// 책 찾는 칸에서 엔터를 눌러도 책이 저장되지 않게
document.addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.id === 'nbFindQ') { e.preventDefault(); e.target.blur(); } });
let sameT = 0;
document.addEventListener('input', e => {
  const t = e.target;
  if (t.id === 'q') { state.query = t.value; state.homeLimit = 60; renderHomeList(); }
  if (t.id === 'lq') { state.lib.q = t.value; state.lib.limit = 100; renderShelfList(); }
  if (['nbTitle', 'nbAuthors', 'nbPub', 'nbIsbn'].includes(t.id)) { clearTimeout(sameT); sameT = setTimeout(updateSameBox, 250); }
  if (t.id === 'nbFindQ') $('#nbHits').innerHTML = searchHtml(t.value, 'nbTake');
  if (t.id === 'mgQ') $('#mgHits').innerHTML = searchHtml(t.value, 'mergePick', $('#mergeForm').dataset.id);
  if (/^(ad|nb|er)(From|To)$/.test(t.id)) sumRec(t.id.slice(0, 2));
  if (t.id === 'nbLex') { t.dataset.auto = ''; estAR(normLex(t.value)); }
  if (t.id === 'nbAr') { t.dataset.est = ''; $('#nbArMsg').textContent = ''; }
  if (t.id === 'wfIsbn' && WF && (WF.libs.length || WF.cands.length || WF.busy)) { WF.run++; Object.assign(WF, { libs: [], cands: [], busy: '', msg: '', sel: '' }); renderWF(); }
  if (/^(vf|ad|nb|er)[HM]$/.test(t.id)) durTotal(t.id.slice(0, 2));
  if (t.id === 'chTarget' && radioVal('chKind') !== 'read') syncChShelf();
  if (t.id === 'zoomRange') { setZoom(t.value); LS.set('bf-zoom', +t.value); }
  if (t.id === 'nbTotal' || t.id === 'adTotal') { const pfx = t.id.slice(0, 2); if (radioVal(pfx + 'Status') === 'done' && !progressOfForm(pfx)) prefillRec(pfx, pfx === 'ad' ? $('#addRead')?.dataset.id : nbPick()); }
});
function progressOfForm(pfx) {
  if (pfx !== 'ad') return null; const id = $('#addRead')?.dataset.id; const b = state.books.get(id);
  return b ? progressOf(id, $('#adWho').value, bookLang(b) === 'en' ? (radioVal('adKind') || 'read') : 'read') : null;
}
document.addEventListener('change', async e => {
  const t = e.target;
  if (t.id === 'adWho' && sheetRefresh) { $('#adFrom').value = ''; $('#adTo').value = ''; sheetRefresh(); prefillRec('ad', $('#addRead').dataset.id); }
  if (t.name === 'adKind' || t.name === 'adStatus') prefillRec('ad', $('#addRead')?.dataset.id);
  if (t.name === 'nbKind' || t.name === 'nbStatus' || t.id === 'nbWho') prefillRec('nb', nbPick());
  if (t.name === 'nbSame') chooseSame(t.value);
  if (t.name === 'mgKeep') { const f = $('#mergeAsk'); openMergeAsk(f.dataset.a, f.dataset.b, t.value); }
  if (t.name === 'erKind') { const l = document.querySelector('[data-for="erStatus-reading"]'); if (l) l.textContent = t.value === 'listen' ? '듣는 중' : '읽는 중'; }
  if (t.name === 'wfSel') wfPick(t.value);
  if (t.id === 'libAudio') { state.lib.audio = t.value; state.lib.limit = 100; renderShelfList(); }
  if (t.id === 'libWho') { state.lib.who = t.value; state.lib.limit = 100; renderShelfList(); }
  if (t.id === 'libStep') { state.lib.step = t.value; state.lib.limit = 100; renderShelfList(); }
  if (t.id === 'libSort') { state.lib.sort = t.value; LS.set('bf-libsort', t.value); state.lib.limit = 100; renderShelfList(); }
  if (t.name === 'nbLang') { if ($('#nbKindBox')) $('#nbKindBox').hidden = t.value !== 'en'; if ($('#enBox')) $('#enBox').hidden = t.value !== 'en'; updateSameBox(); prefillRec('nb', nbPick()); }
  if (t.id === 'nbRec') $('#recFields').hidden = !t.checked;
  if (['chUnit', 'chKind', 'chLang', 'chWho'].includes(t.name) || t.id === 'chStart' || t.id === 'chEnd') syncChForm();
  if (t.name === 'chStep') { chSteps = $$('[name=chStep]:checked').map(x => x.value); syncChShelf(); }
  // 챌린지·보상: 영어영상에는 '권·쪽'이 없으므로 서로 맞춰 줌
  const goal = /^(ch|rw)(Type|Metric)$/.exec(t.name || '');
  if (goal) {
    const [, pfx, part] = goal, type = radioVal(pfx + 'Type'), min = radioVal(pfx + 'Metric') === 'minutes';
    if (part === 'Type' && type === 'video' && !min) setRadio(pfx + 'Metric', 'minutes');
    if (part === 'Metric' && !min && type === 'video') setRadio(pfx + 'Type', 'all');
  }
  if (t.id === 'imCol') { imp.col = t.value; renderImSteps(); }
  if (t.classList?.contains('imname')) { t.value = imp.names[t.dataset.v] = normStep(t.value); updateImport(); }
  if (t.id === 'imLang') renderImDiff();
  if (t.closest?.('.imlist')) updateImport();
  if (t.id === 'imAudioOff') imp.audioOff = t.checked;
  if (t.id === 'imFields') { imp.over = t.checked; renderImDiff(); }
  if (t.classList?.contains('imkeep')) imp.keep[t.checked ? 'delete' : 'add'](+t.dataset.i);
  if (t.classList?.contains('imdrop')) { imp.drop[t.checked ? 'add' : 'delete'](t.dataset.id); updateImport(); }
  if (t.closest?.('#riBody')) changeReads(t);
  if (t.id === 'readsFile') { const file = t.files[0]; t.value = ''; if (file) importReadsFile(file); }
  if (t.id === 'photoIn') { const file = t.files[0]; t.value = ''; if (file) decodePhoto(file); }
  if (t.id === 'shelfFile') { const file = t.files[0]; t.value = ''; if (file) importBooks(file); }
  if (t.id === 'importFile') {
    const file = t.files[0]; if (!file) return;
    try {
      const d = JSON.parse(await file.text());
      if (!['profiles', 'books', 'reads'].every(c => Array.isArray(d[c]))) throw new Error('형식');
      if (!confirm(`프로필 ${d.profiles.length}개, 책 ${d.books.length}권, 기록 ${d.reads.length}건${d.wishes ? `, 빌릴 책 ${d.wishes.length}권` : ''}${d.challenges ? `, 챌린지 ${d.challenges.length}개` : ''}을 불러와 합칠까요?`)) return;
      for (const c of COLS) for (const o of (d[c] || [])) if (o && o.id) {
        // 쪽수 보상을 나누기 전의 백업이면, 이미 나눈 보상이 다시 쌓이지 않게 함
        if (c === 'profiles') for (const [k, rw] of Object.entries(o.rewards || {})) { const fix = state[c].get(o.id)?.rewards?.[k]?.fix; if (fix != null && rw && rw.fix == null) rw.fix = fix; }
        // 보상이 없던 예전 백업을 불러와도 지금 보상이 사라지지 않게 합침
        const now = state[c].get(o.id);
        if (c === 'profiles' && now) store.put(c, { ...o, ...(now.libKey ? { libKey: now.libKey } : {}), ...(now.rewards ? { rewards: { ...now.rewards, ...(o.rewards || {}) } } : {}) });
        else if (c === 'challenges' && now) store.put(c, { ...now, ...o });
        else store.put(c, o);
      }
      if (state.mode !== 'cloud' || state.sync === 'online') splitPages();
      ensureCurrent(); render(); toast('불러왔어요');
    } catch { toast('백업 파일을 읽을 수 없어요'); }
    t.value = '';
  }
});

document.addEventListener('visibilitychange', reviveCamera);

/* ---------- start ---------- */
store.loadLocal();
ensureCurrent();
const fam = LS.get('bf-family', null);
if (!(fam && HAS_FB)) splitPages();
if (fam && HAS_FB) {
  state.mode = 'cloud'; state.loaded = false;
  connectCloud(fam).catch(e => { console.error(e); setSync('error'); state.loaded = true; render(); toast('가족 저장소에 연결하지 못했어요'); });
}
state.stats.who = state.current || 'all';
// 반납 알림을 눌러 열었으면 대출 완료 탭으로
if (new URLSearchParams(location.search).get('go') === 'loan') { history.replaceState(history.state, '', location.pathname); state.view = 'library'; state.lib.tab = 'wish'; state.lib.wtab = 'borrowed'; }
render();
if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')) {
  navigator.serviceWorker.register('sw.js').catch(() => { });
  navigator.serviceWorker.addEventListener('message', e => { if (e.data?.type === 'goLoan') { closeSheet(); goLoan(e.data.pid); } });
  navigator.serviceWorker.addEventListener('controllerchange', onNewWorker);
  // 앱을 켜 둔 채 쓰거나 다른 앱에 갔다 돌아왔을 때도 새 버전을 확인
  document.addEventListener('visibilitychange', checkUpdate);
  setInterval(checkUpdate, 5 * 60e3);
  if (dueOn()) setupBg();
  // 앱을 켜 둔 채 날짜가 바뀌었을 때도 다시 확인
  document.addEventListener('visibilitychange', () => { if (!document.hidden) syncDue(); });
}
