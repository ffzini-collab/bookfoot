// 책발자국 v3 — 가족 독서기록 PWA
// 데이터
//   profiles   : 프로필
//   books      : 책 { id, isbn, title, authors, publisher, pages(전체 쪽수), cover, lang:'ko'|'en', owned }
//                같은 제목이라도 저자·출판사가 다르면 다른 책
//   reads      : 기록 { id, bookId, profileId, date, kind:'read'|'listen', status:'reading'|'done',
//                       fromPage, toPage, pages, whole }  (whole = 처음부터 끝까지 한 번에 완료)
//   wishes     : 도서관 빌릴 책
//   challenges : 독서 챌린지 { name, unit:'day'|'week'|'month'|'quarter'|'custom', start, end,
//                              metric:'books'|'pages', target, type:'all'|'ko'|'en'|'listen', profileIds[] }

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
const typeOf = r => bookLang(state.books.get(r.bookId)) === 'ko' ? 'ko' : (kindOf(r) === 'listen' ? 'listen' : 'en');
const TYPES = {
  ko: { label: '한글책', color: 'var(--red)' },
  en: { label: '영어 읽기', color: 'var(--blue)' },
  listen: { label: '집중듣기', color: 'var(--sun)' }
};
const LANG_LABEL = { ko: '한글책', en: '영어책' };
const METRIC = { books: { label: '권수', unit: '권' }, pages: { label: '쪽수', unit: '쪽' }, reads: { label: '기록 횟수', unit: '회' } };
const valueOf = (r, m) => m === 'pages' ? pagesOf(r) : m === 'books' ? (isDone(r) ? 1 : 0) : 1;
const bookSub = b => [b?.authors, b?.publisher].filter(Boolean).join(' · ');
// 영어책 레벨: AR 지수(0.0~13.9)
const normAR = v => { const n = parseFloat(String(v ?? '').replace(/^\s*ar\s*/i, '')); return Number.isFinite(n) && n >= 0 && n < 20 ? Math.round(n * 10) / 10 : null; };
const audioTag = b => bookLang(b) !== 'en' ? '' : (b?.audio ? '<span class="tag au">음원 있음</span>' : (b?.owned ? '<span class="tag au no">음원 없음</span>' : ''));
const lvTags = b => bookLang(b) !== 'en' ? '' : `${b?.ar != null && b.ar !== '' ? `<span class="tag lv">AR ${esc(b.ar)}</span>` : ''}${audioTag(b)}`;
const yes = v => /^(y|yes|o|○|◯|●|v|✓|✔|있음|있어요|보유|유|true|1|cd|mp3)$/i.test(String(v ?? '').trim());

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

/* ---------- state ---------- */
const COLS = ['profiles', 'books', 'reads', 'wishes', 'challenges'];
const state = {
  profiles: new Map(), books: new Map(), reads: new Map(), wishes: new Map(), challenges: new Map(),
  current: LS.get('bf-current', null),
  view: 'home', query: '', homeMode: 'dates', homeType: 'all', homeLimit: 60,
  lib: { tab: 'shelf', lang: 'ko', q: '', filter: 'all', audio: 'all', limit: 100 },
  stats: { tab: 'stats', period: 'month', anchor: today(), who: null, type: 'all', metric: 'books', chart: LS.get('bf-chart', 'bar') },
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
const findByIsbn = isbn => isbn ? (state.books.get(isbn) || [...state.books.values()].find(b => b.isbn === isbn)) : null;
const titleMatches = (title, lang) => { const n = norm(title); return n ? [...state.books.values()].filter(b => norm(b.title) === n && (!lang || bookLang(b) === lang)) : []; };
// 저자·출판사가 비어 있으면 같은 책일 수 있다고 봄. 둘 다 적혀 있는데 다르면 다른 책.
const looseSame = (b, a, p) => (!a || !b.authors || norm(b.authors) === norm(a)) && (!p || !b.publisher || norm(b.publisher) === norm(p));
const exactSame = (b, a, p) => norm(b.authors) === norm(a) && norm(b.publisher) === norm(p);
function findLoose({ isbn, title, authors, publisher, lang }, onlyNoIsbn = false) {
  return (isbn && findByIsbn(isbn)) || titleMatches(title, lang).find(b => looseSame(b, authors, publisher) && (!onlyNoIsbn || !b.isbn)) || null;
}

/* ---------- 진행 상황 (읽는 중 / 듣는 중) ---------- */
function progressOf(bookId, profileId, kind) {
  const rs = [...state.reads.values()].filter(r => r.bookId === bookId && r.profileId === profileId && kindOf(r) === kind).sort(byDate);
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
      const clean = JSON.parse(JSON.stringify(obj));
      this.fs.setDoc(this.fs.doc(this.db, 'families', this.family, col, obj.id), clean)
        .catch(e => toast('저장 실패: ' + (e.code || e.message)));
    } else this.saveLocal();
  },
  del(col, id) {
    state[col].delete(id);
    if (this.db) {
      this.fs.deleteDoc(this.fs.doc(this.db, 'families', this.family, col, id))
        .catch(e => toast('삭제 실패: ' + (e.code || e.message)));
    } else this.saveLocal();
  }
};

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

  const got = new Set();
  for (const col of COLS) {
    fsM.onSnapshot(fsM.collection(db, 'families', family, col), { includeMetadataChanges: true }, snap => {
      state[col] = new Map(snap.docs.map(d => [d.id, d.data()]));
      got.add(col);
      if (got.size === COLS.length) state.loaded = true;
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

async function lookupIsbn(isbn) {
  let out = null;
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
const typeChips = (act, sel) => chips(act, [['all', '전체'], ['ko', '한글책', TYPES.ko.color], ['en', '영어 읽기', TYPES.en.color], ['listen', '집중듣기', TYPES.listen.color]], sel);
function recLabel(r) {
  const verbIng = kindOf(r) === 'listen' ? '듣는 중' : '읽는 중';
  const range = r.fromPage && r.toPage ? `${r.fromPage}~${r.toPage}쪽` : '';
  if (!isDone(r)) return `${verbIng}${range ? ' · ' + range : ''}`;
  return `완료${range ? ' · ' + range : (pagesOf(r) ? ' · ' + pagesOf(r) + '쪽' : '')}`;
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
}

/* ---------- home (기록) ---------- */
function renderHome() {
  const el = $('#view-home');
  const p = cur();
  if (!p) { el.innerHTML = onboardingHtml(); return; }
  const mine = readsOf(p.id);
  const t = today();
  const month = mine.filter(r => r.date.startsWith(t.slice(0, 7)));
  const mBooks = month.filter(isDone).length, mPages = month.reduce((s, r) => s + pagesOf(r), 0);
  const yBooks = mine.filter(r => r.date.startsWith(t.slice(0, 4)) && isDone(r)).length;
  const by = { ko: 0, en: 0, listen: 0 }; for (const r of month) if (isDone(r)) by[typeOf(r)]++;
  const ing = inProgressList(p.id);
  const chs = activeChallenges().filter(c => c.profileIds.includes(p.id)).slice(0, 3);
  el.innerHTML = `
    <div class="hero" style="--pc:${esc(p.color)}">
      <div><small>${esc(p.name)}의 이번 달 완료</small><strong>${mBooks}<em>권</em></strong></div>
      <div class="hs"><b>${mPages.toLocaleString()}</b><span>이번 달 쪽수</span></div>
      <div class="hs"><b>${yBooks}</b><span>올해 완료</span></div>
      <div class="split">${Object.entries(TYPES).map(([k, v]) => `<span><i style="background:${k === 'ko' ? '#fff' : v.color}"></i>${v.label} <b>${by[k]}</b></span>`).join('')}</div>
    </div>
    ${chs.length ? `<div class="minich">${chs.map(c => miniChallenge(c, p.id)).join('')}</div>` : ''}
    ${ing.length ? `<h3>읽는 중 · 듣는 중</h3><div class="ing">${ing.map(r => {
    const b = state.books.get(r.bookId); const k = kindOf(r); const tot = +b.pages || 0; const pct = tot ? Math.min(100, Math.round(r.toPage / tot * 100)) : 0;
    return `<button class="ingcard" data-act="book" data-id="${esc(b.id)}" data-kind="${k}">${cover(b)}
        <span class="meta"><b>${esc(b.title)}</b><small>${k === 'listen' ? '<span class="tag ls">집중듣기</span>' : ''}${esc(r.toPage || 0)}쪽까지${tot ? ` · ${pct}%` : ''}</small>
        ${tot ? `<span class="pbar"><i style="width:${pct}%"></i></span>` : ''}<small class="go">이어서 기록 ›</small></span></button>`;
  }).join('')}</div>` : ''}
    <div class="tools">
      <input id="q" type="search" placeholder="제목, 저자, 출판사, ISBN 검색" value="${esc(state.query)}" autocomplete="off">
      <div class="seg">
        <button data-act="homeMode" data-v="dates" class="${state.homeMode === 'dates' ? 'on' : ''}">날짜별</button>
        <button data-act="homeMode" data-v="books" class="${state.homeMode === 'books' ? 'on' : ''}">책별</button>
      </div>
    </div>
    ${typeChips('homeType', state.homeType)}
    <button class="addline" data-act="manual">＋ 바코드 없이 직접 기록</button>
    <div id="homeList"></div>`;
  renderHomeList();
}

function renderHomeList() {
  const box = $('#homeList'); const p = cur(); if (!box || !p) return;
  const q = state.query.trim().toLowerCase();
  const match = r => {
    if (state.homeType !== 'all' && typeOf(r) !== state.homeType) return false;
    if (!q) return true;
    const b = state.books.get(r.bookId) || {};
    return [b.title, b.authors, b.publisher, b.isbn].some(v => String(v || '').toLowerCase().includes(q));
  };
  const sorted = readsOf(p.id).sort(byDate);
  if (!sorted.length) {
    box.innerHTML = `<p class="empty">아직 기록이 없어요.<br>아래 <b>스캔</b> 버튼으로 책 바코드를 찍어 보세요.</p>`;
    return;
  }
  const ord = {}, cnt = {};
  for (const r of sorted) if (isDone(r)) { const k = r.bookId + kindOf(r); cnt[k] = (cnt[k] || 0) + 1; ord[r.id] = cnt[k]; }

  if (state.homeMode === 'books') {
    const g = {};
    for (const r of sorted) if (match(r)) {
      const o = (g[r.bookId] ||= { read: 0, listen: 0, pages: 0, last: '' });
      if (isDone(r)) o[kindOf(r)]++; o.pages += pagesOf(r); o.last = r.date;
    }
    const arr = Object.entries(g).sort((a, b) => b[1].last.localeCompare(a[1].last));
    box.innerHTML = arr.length ? `<ul class="list">${arr.map(([id, v]) => {
      const b = state.books.get(id);
      return `<li><button class="row" data-act="book" data-id="${esc(id)}">${cover(b)}
        <span class="meta"><b>${esc(b?.title || '(삭제된 책)')}</b><small>${langTag(bookLang(b))}${lvTags(b)}${esc(bookSub(b))}</small><small>마지막 ${fmtDate(v.last)}${v.pages ? ` · 모두 ${v.pages.toLocaleString()}쪽` : ''}</small></span>
        <span class="badges">${v.read ? `<span class="badge${v.read > 1 ? ' re' : ''}">${bookLang(b) === 'en' ? '읽기 ' : ''}완료 ${v.read}</span>` : ''}${v.listen ? `<span class="badge ls">듣기 완료 ${v.listen}</span>` : ''}${!v.read && !v.listen ? '<span class="badge">진행 중</span>' : ''}</span></button></li>`;
    }).join('')}</ul>` : '<p class="empty">해당하는 기록이 없어요.</p>';
    return;
  }

  const list = sorted.reverse().filter(match);
  if (!list.length) { box.innerHTML = '<p class="empty">해당하는 기록이 없어요.</p>'; return; }
  let html = '', last = '';
  for (const r of list.slice(0, state.homeLimit)) {
    if (r.date !== last) { if (last) html += '</ul>'; html += `<h3 class="day">${fmtDate(r.date)}${r.date === today() ? ' · 오늘' : ''}</h3><ul class="list">`; last = r.date; }
    const b = state.books.get(r.bookId); const ty = typeOf(r);
    html += `<li><button class="row" data-act="book" data-id="${esc(r.bookId)}" data-kind="${kindOf(r)}">${cover(b)}
      <span class="meta"><b>${esc(b?.title || '(삭제된 책)')}</b><small>${esc(bookSub(b))}</small>
      <small>${ty !== 'ko' ? `<span class="tag ${ty === 'listen' ? 'ls' : 'en'}">${TYPES[ty].label}</span>${lvTags(b)}` : ''}<span class="st ${isDone(r) ? 'done' : 'ing'}">${esc(recLabel(r))}</span></small></span>
      ${ord[r.id] > 1 ? `<span class="badge ${ty === 'listen' ? 'ls' : 're'}">${ord[r.id]}번째</span>` : ''}</button></li>`;
  }
  html += '</ul>';
  if (list.length > state.homeLimit) html += `<button class="more" data-act="more">더 보기 (${list.length - state.homeLimit}개 남음)</button>`;
  box.innerHTML = html;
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
    ${chips('libFilter', [['all', '전체'], ['unread', `${p.name} · 아직 안 읽음`], ['read', `${p.name} · 읽음`]], L.filter)}
    ${L.lang === 'en' ? `<div class="filters">
      <label class="inl">음원<select id="libAudio"><option value="all">전체</option><option value="yes"${L.audio === 'yes' ? ' selected' : ''}>음원 있음</option><option value="no"${L.audio === 'no' ? ' selected' : ''}>음원 없음</option></select></label>
    </div>` : ''}
    <div id="shelfList"></div>`;
}

function renderShelfList() {
  const box = $('#shelfList'); const p = cur(); const L = state.lib; if (!box || !p) return;
  const q = L.q.trim().toLowerCase();
  const c = {};
  for (const r of state.reads.values()) if (r.profileId === p.id) { const o = (c[r.bookId] ||= { read: 0, listen: 0, any: 0 }); o.any++; if (isDone(r)) o[kindOf(r)]++; }
  const all = [...state.books.values()].filter(b => b.owned && bookLang(b) === L.lang);
  const list = all.filter(b => (!q || [b.title, b.authors, b.publisher, b.isbn].some(v => String(v || '').toLowerCase().includes(q)))
    && (L.filter === 'all' || (L.filter === 'unread' ? !c[b.id] : !!c[b.id]))
    && (L.lang !== 'en' || L.audio === 'all' || (L.audio === 'yes' ? !!b.audio : !b.audio)))
    .sort((a, b) => a.title.localeCompare(b.title, 'ko') || (a.authors || '').localeCompare(b.authors || '', 'ko'));
  if (!all.length) {
    box.innerHTML = `<p class="empty">${LANG_LABEL[L.lang]} 책장이 비어 있어요.<br>바코드로 찍거나 엑셀·PDF 목록을 불러와 보세요.</p>`;
    return;
  }
  const lim = list.slice(0, L.limit);
  const nAu = L.lang === 'en' ? list.filter(b => b.audio).length : 0;
  box.innerHTML = `<p class="note">${list.length}권${list.length !== all.length ? ` / 전체 ${all.length}권` : ''}${L.lang === 'en' ? ` · 음원 있음 ${nAu}권` : ''}</p>
    <ul class="list">${lim.map(b => {
    const k = c[b.id];
    return `<li><button class="row" data-act="book" data-id="${esc(b.id)}">${cover(b)}
      <span class="meta"><b>${esc(b.title)}</b><small>${esc(bookSub(b))}${b.pages ? ` · ${b.pages}쪽` : ''}</small>${lvTags(b) ? `<small>${lvTags(b)}</small>` : ''}${b.needsInfo ? '<small class="warn">책 정보를 채워 주세요</small>' : ''}</span>
      <span class="badges">${k ? `${k.read ? `<span class="badge re">읽기 ${k.read}</span>` : ''}${k.listen ? `<span class="badge ls">듣기 ${k.listen}</span>` : ''}${!k.read && !k.listen ? '<span class="badge">진행 중</span>' : ''}` : '<span class="badge">안 읽음</span>'}</span>
    </button></li>`;
  }).join('')}</ul>
    ${list.length > L.limit ? `<button class="more" data-act="libMore">더 보기 (${list.length - L.limit}권 남음)</button>` : ''}`;
}

function ownedMatch(w) {
  const lang = w.lang || detectLang(w.title);
  const b = findLoose({ isbn: w.isbn, title: w.title, authors: w.authors, publisher: w.publisher, lang });
  return b && b.owned ? b : null;
}
function wishHtml() {
  const p = cur();
  const ws = [...state.wishes.values()].filter(w => w.profileId === p.id);
  const want = ws.filter(w => w.status === 'want').sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
  const bor = ws.filter(w => w.status === 'borrowed').sort((a, b) => (a.borrowedAt || '').localeCompare(b.borrowedAt || ''));
  const done = ws.filter(w => w.status === 'done').sort((a, b) => (b.doneAt || '').localeCompare(a.doneAt || ''));
  const row = w => {
    const own = ownedMatch(w);
    let acts = '';
    if (w.status === 'want') acts = `<button class="primary sm" data-act="wishBorrow" data-id="${esc(w.id)}">빌려왔어요</button>`;
    if (w.status === 'borrowed') acts = `<button class="primary sm" data-act="wishRead" data-id="${esc(w.id)}">기록하기</button><button class="ghost sm" data-act="wishDone" data-id="${esc(w.id)}">반납했어요</button>`;
    if (w.status === 'done') acts = `<button class="ghost sm" data-act="wishBack" data-id="${esc(w.id)}">다시 빌릴 책으로</button>`;
    return `<li class="wrow">
      <div class="meta"><b>${esc(w.title)}</b>
        <small>${langTag(w.lang || detectLang(w.title))}${esc([w.authors, w.publisher].filter(Boolean).join(' · '))}</small>
        ${w.note ? `<small>${esc(w.note)}</small>` : ''}
        ${w.status === 'borrowed' && w.borrowedAt ? `<small class="${daysSince(w.borrowedAt) >= 14 ? 'warn' : ''}">${fmtDate(w.borrowedAt)}에 빌림 · ${daysSince(w.borrowedAt)}일째</small>` : ''}
        ${w.status === 'done' && w.doneAt ? `<small>${fmtDate(w.doneAt)} 반납</small>` : ''}
        ${own ? '<small class="own">우리집 책장에 있어요</small>' : ''}
      </div>
      <div class="wacts">${acts}<button class="x" data-act="wishDel" data-id="${esc(w.id)}" aria-label="목록에서 지우기">×</button></div>
    </li>`;
  };
  return `
    <div class="wishhead"><div><h2>${esc(p.name)}의 빌릴 책</h2><p class="note">다른 가족 목록은 위쪽 이름 버튼으로 바꿔 보세요.</p></div>
      <button class="primary" data-act="wishAdd">＋ 추가</button></div>
    <h3>빌릴 책 · ${want.length}권</h3>
    ${want.length ? `<ul class="wlist">${want.map(row).join('')}</ul>` : '<p class="note">도서관에서 빌리고 싶은 책을 추가해 두세요.</p>'}
    <h3>빌려온 책 · ${bor.length}권</h3>
    ${bor.length ? `<ul class="wlist">${bor.map(row).join('')}</ul>` : '<p class="note">지금 빌려온 책이 없어요.</p>'}
    ${done.length ? `<details class="done"><summary>반납한 책 · ${done.length}권</summary><ul class="wlist">${done.map(row).join('')}</ul></details>` : ''}`;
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
  el.innerHTML = `<div class="seg big2">
      <button data-act="statsTab" data-v="stats" class="${T === 'stats' ? 'on' : ''}">기록 통계</button>
      <button data-act="statsTab" data-v="ch" class="${T === 'ch' ? 'on' : ''}">독서 챌린지</button>
    </div><div id="statsBody"></div>`;
  if (T === 'stats') renderStats(); else renderChallenges();
}

function renderStats() {
  const el = $('#statsBody'); const s = state.stats;
  if (s.who !== 'all' && !state.profiles.has(s.who)) s.who = state.current || 'all';
  const { start, end, label, buckets } = periodInfo(s.period, s.anchor);
  const a = ymd(start), z = ymd(end), t = today();
  const rsAll = [...state.reads.values()].filter(r => r.date >= a && r.date <= z && (s.who === 'all' || r.profileId === s.who));
  const rs = s.type === 'all' ? rsAll : rsAll.filter(r => typeOf(r) === s.type);
  const M = s.metric, U = METRIC[M].unit;
  const total = rs.reduce((x, r) => x + valueOf(r, M), 0);
  const doneBooks = rs.filter(isDone);
  const uniqDone = new Set(doneBooks.map(r => r.bookId)).size;
  const pages = rs.reduce((x, r) => x + pagesOf(r), 0);
  const tEnd = parseYmd(t);
  const elapsed = tEnd < start ? 0 : Math.round((Math.min(end, tEnd) - start) / 864e5) + 1;
  const inPeriod = t >= a && t <= z;
  const P = { day: '일', week: '주', month: '월', quarter: '분기', year: '년' };
  const TT = s.type === 'all' ? ['ko', 'en', 'listen'] : [s.type];
  const by = { ko: 0, en: 0, listen: 0 }; for (const r of rs) by[typeOf(r)] += valueOf(r, M);

  const tiles = `<div class="tiles">
      ${s.type === 'all' ? TT.map(k => `<div class="tt" style="--tc:${TYPES[k].color}"><b>${by[k].toLocaleString()}</b><span>${TYPES[k].label} ${U}</span></div>`).join('') : ''}
      ${M !== 'books' ? `<div><b>${doneBooks.length}</b><span>완료 권수</span></div>` : ''}
      ${M !== 'pages' ? `<div><b>${pages.toLocaleString()}</b><span>읽은 쪽수</span></div>` : ''}
      <div><b>${uniqDone}</b><span>서로 다른 책</span></div>
      <div><b>${doneBooks.length - uniqDone}</b><span>${s.type === 'listen' ? '다시 들은' : '다시 읽은'} 횟수</span></div>
      ${s.period !== 'day' ? `<div><b>${elapsed ? (total / elapsed).toFixed(1) : '0'}</b><span>하루 평균 ${U}</span></div>` : ''}
    </div>`;

  let chart = '', lineData = null;
  if (buckets.length) {
    const cnts = buckets.map(b => { const o = { ko: 0, en: 0, listen: 0, n: 0 }; for (const r of rs) if (r.date >= b.a && r.date <= b.z) { const v = valueOf(r, M); o[typeOf(r)] += v; o.n += v; } return o; });
    const max = Math.max(1, ...cnts.map(o => o.n));
    const head = `<div class="charthead"><span>${{ week: '요일별', month: '날짜별', quarter: '주별', year: '월별' }[s.period]} ${METRIC[M].label}</span>
      <div class="seg mseg">${[['bar', '막대'], ['line', '꺾은선']].map(([k, l]) => `<button data-act="chartType" data-v="${k}" class="${s.chart === k ? 'on' : ''}">${l}</button>`).join('')}</div></div>`;
    const legend = s.type === 'all' ? `<div class="legend">${TT.map(k => `<span><i style="background:${TYPES[k].color}"></i>${TYPES[k].label}</span>`).join('')}${s.chart === 'line' ? '<span><i class="tot"></i>합계</span>' : ''}</div>` : '';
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
      `<div class="hbar"><span>${esc(p.name)}</span><div><i style="width:${c[p.id] / max * 100}%;background:${esc(p.color)}"></i></div><b>${c[p.id].toLocaleString()}${U}</b></div>`).join('');
  }

  const g = {}; for (const r of rs) { const k = r.bookId + '|' + typeOf(r); const o = (g[k] ||= { done: 0, pages: 0, n: 0 }); o.n++; if (isDone(r)) o.done++; o.pages += pagesOf(r); }
  const sortKey = o => M === 'pages' ? o.pages : M === 'books' ? o.done * 1e6 + o.n : o.n;
  const top = Object.entries(g).sort((x, y) => sortKey(y[1]) - sortKey(x[1])).slice(0, s.period === 'day' ? 50 : 10);
  const books = top.length ? `<h3>${s.period === 'day' ? '이날 기록한 책' : '많이 읽은 책'}</h3><ul class="list">${top.map(([k, o]) => {
    const [id, ty] = k.split('|'); const b = state.books.get(id);
    return `<li><button class="row" data-act="book" data-id="${esc(id)}">${cover(b)}<span class="meta"><b>${esc(b?.title || '(삭제된 책)')}</b><small><span class="tag ${ty === 'listen' ? 'ls' : ty}">${TYPES[ty].label}</span>${esc(bookSub(b))}</small></span>
      <span class="badges">${o.done ? `<span class="badge${o.done > 1 ? (ty === 'listen' ? ' ls' : ' re') : ''}">완료 ${o.done}</span>` : ''}${o.pages ? `<span class="badge">${o.pages}쪽</span>` : ''}</span></button></li>`;
  }).join('')}</ul>` : '<p class="empty">이 기간에는 기록이 없어요.</p>';

  const levels = levelHtml(rs, s);
  const verb = M === 'books' ? (s.type === 'listen' ? '권 집중듣기 완료' : '권 완료했어요') : M === 'pages' ? (s.type === 'listen' ? '쪽 들었어요' : '쪽 읽었어요') : '번 기록했어요';
  el.innerHTML = `
    <div class="seg periods">${Object.entries(P).map(([k, v]) => `<button data-act="period" data-v="${k}" class="${s.period === k ? 'on' : ''}">${v}</button>`).join('')}</div>
    ${chips('who', [['all', '가족 전체'], ...profilesSorted().map(p => [p.id, p.name, p.color])], s.who)}
    ${typeChips('stype', s.type)}
    <div class="pnav"><button data-act="shift" data-d="-1" aria-label="이전">‹</button><b>${label}</b><button data-act="shift" data-d="1" aria-label="다음">›</button></div>
    ${inPeriod ? '' : `<button class="today-link" data-act="toToday">오늘로 돌아가기</button>`}
    <div class="bigrow"><div class="big" style="--tc:${s.type === 'all' ? 'var(--ink)' : TYPES[s.type].color}"><strong>${total.toLocaleString()}</strong><span>${verb}</span></div>
      <div class="seg mseg">${Object.entries(METRIC).map(([k, v]) => `<button data-act="metric" data-v="${k}" class="${M === k ? 'on' : ''}">${v.label}</button>`).join('')}</div></div>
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
  const en = rs.filter(r => typeOf(r) !== 'ko');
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
function chValue(c, pid, a, z) {
  let v = 0;
  for (const r of state.reads.values()) if (r.profileId === pid && r.date >= a && r.date <= z && (c.type === 'all' || typeOf(r) === c.type)) v += valueOf(r, c.metric);
  return v;
}
const chActive = c => c.unit === 'custom' ? today() <= c.end : (!c.end || today() <= c.end);
const activeChallenges = () => [...state.challenges.values()].filter(chActive).sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
function chHistory(c, pid, n = 6) { // 지난 기간 달성 여부 (오래된 것 → 최근)
  const out = []; let ref = today();
  for (let i = 0; i < n; i++) {
    ref = shiftAnchor(c.unit, ref, -1);
    const { a, z } = chRange(c, ref);
    if (c.start && z < c.start) break;
    out.unshift(chValue(c, pid, a, z) >= c.target);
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
const chGoalText = c => `${c.unit === 'custom' ? '기간 동안' : CH_UNIT[c.unit]} ${c.target.toLocaleString()}${METRIC[c.metric].unit}${c.type !== 'all' ? ` · ${TYPES[c.type].label}` : ''}`;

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
function challengeCard(c) {
  const ps = profilesSorted().filter(p => c.profileIds.includes(p.id));
  return `<div class="chcard">
    <div class="chtop"><div><b>${esc(c.name)}</b><small>${esc(chGoalText(c))}</small></div>
      <button class="ghost sm" data-act="chEdit" data-id="${esc(c.id)}">수정</button></div>
    <small class="chper">${esc(chPeriodText(c))}</small>
    ${ps.map(p => chProgressRow(c, p)).join('') || '<p class="note">참여하는 가족이 없어요.</p>'}
  </div>`;
}
function miniChallenge(c, pid) {
  const { a, z } = chRange(c); const started = today() >= a;
  const v = started ? chValue(c, pid, a, z) : 0; const pct = Math.min(100, Math.round(v / c.target * 100)); const ok = v >= c.target;
  return `<button class="mch" data-act="goCh"><span><b>${esc(c.name)}</b><small>${started ? `${v.toLocaleString()} / ${c.target.toLocaleString()}${METRIC[c.metric].unit}` : '시작 전'}${ok ? ' · 달성!' : ''}</small></span>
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
      <div class="chips">${[['매일 20쪽', 'day', 'pages', 20], ['매주 5권', 'week', 'books', 5], ['겨울방학 50권', 'custom', 'books', 50], ['분기마다 영어 30권', 'quarter', 'books', 30]].map(([l, u, m, n]) =>
      `<button data-act="chPreset" data-u="${u}" data-m="${m}" data-n="${n}" data-l="${esc(l)}">${esc(l)}</button>`).join('')}</div></div>`}
    ${past.length ? `<details class="done"><summary>끝난 챌린지 · ${past.length}개</summary>${past.map(c => {
      const ps = profilesSorted().filter(p => c.profileIds.includes(p.id));
      return `<div class="chcard past"><div class="chtop"><div><b>${esc(c.name)}</b><small>${esc(chGoalText(c))} · ${fmtShort(c.start)}~${fmtShort(c.end)}</small></div>
        <button class="ghost sm" data-act="chEdit" data-id="${esc(c.id)}">수정</button></div>
        ${ps.map(p => { const v = c.unit === 'custom' ? chValue(c, p.id, c.start, c.end) : 0; return c.unit === 'custom' ? `<div class="chres">${avatar(p)} ${esc(p.name)} <b>${v.toLocaleString()}${METRIC[c.metric].unit}</b> ${v >= c.target ? '<span class="okt">달성</span>' : ''}</div>` : ''; }).join('')}
      </div>`;
    }).join('')}</details>` : ''}`;
}

function challengeForm(c) {
  const isNew = !c;
  c = c || { name: '', unit: 'week', start: today(), end: '', metric: 'books', target: 5, type: 'all', profileIds: state.current ? [state.current] : [] };
  return `<h2>${isNew ? '챌린지 만들기' : '챌린지 수정'}</h2>
  <form id="chForm" data-id="${esc(c.id || '')}">
    <label>이름 *<input id="chName" required maxlength="40" value="${esc(c.name)}" placeholder="예: 겨울방학 100권 읽기"></label>
    <label>기간</label>
    ${radios('chUnit', [['day', '매일'], ['week', '매주'], ['month', '매월'], ['quarter', '분기'], ['custom', '기간 지정']], c.unit)}
    <p class="note" id="chUnitNote"></p>
    <div class="two">
      <label>시작일<input type="date" id="chStart" value="${esc(c.start || today())}" required></label>
      <label id="chEndLab">끝나는 날<input type="date" id="chEnd" value="${esc(c.end || '')}"></label>
    </div>
    <label>목표</label>
    <div class="goal"><input type="number" id="chTarget" inputmode="numeric" min="1" value="${esc(c.target)}" required>
      ${radios('chMetric', [['books', '권'], ['pages', '쪽']], c.metric)}</div>
    <p class="note">권은 '완료'로 기록한 책, 쪽은 읽은(들은) 쪽수를 더해요.</p>
    <label>무엇을</label>
    ${radios('chType', [['all', '전체'], ['ko', '한글책'], ['en', '영어 읽기'], ['listen', '집중듣기']], c.type)}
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
      <h2>백업</h2>
      <p class="note">기록, 책장, 빌릴 책, 챌린지를 모두 파일로 저장하거나, 저장한 파일을 다시 불러와요.</p>
      <div class="btns"><button class="ghost" data-act="export">백업 파일 저장</button>
        <button class="ghost" data-act="import">백업 불러오기</button></div>
      <input type="file" id="importFile" accept="application/json,.json" hidden>
    </div>
    <div class="set">
      <h2>홈 화면에 설치</h2>
      ${installEvt ? '<button class="primary full" data-act="install">앱으로 설치하기</button>'
      : '<p class="note">크롬 오른쪽 위 ⋮ 메뉴 → <b>홈 화면에 추가</b>(또는 앱 설치)를 누르면 앱처럼 쓸 수 있어요.</p>'}
    </div>
    <p class="note" style="text-align:center">책발자국 v3.4</p>`;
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
addEventListener('popstate', () => { closeScanner(true); closeSheet(true); });

/* ---------- 기록 입력칸 (읽는 중/완료 · 쪽수) ---------- */
// pfx: 'ad'(책 화면) | 'nb'(새 책)
function recFieldsHtml(pfx, { who, kind, status, lang, showDate = true }) {
  return `
    ${showDate ? `<div class="two">
      <label>날짜<input type="date" id="${pfx}Date" value="${today()}" max="${today()}"></label>
      <label>누가<select id="${pfx}Who">${profileOptions(who)}</select></label></div>` : ''}
    <div id="${pfx}KindBox"${lang === 'en' ? '' : ' hidden'}>${radios(pfx + 'Kind', [['read', '읽기'], ['listen', '집중듣기']], kind)}</div>
    ${radios(pfx + 'Status', [['reading', kind === 'listen' ? '듣는 중' : '읽는 중'], ['done', '완료']], status)}
    <label>쪽 <span class="phint" id="${pfx}Hint"></span></label>
    <div class="prange"><input id="${pfx}From" type="number" inputmode="numeric" min="1" placeholder="부터">
      <span>~</span><input id="${pfx}To" type="number" inputmode="numeric" min="1" placeholder="까지"><span>쪽</span><b id="${pfx}Sum"></b></div>`;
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
  if (pr) { from = pr.lastPage + 1; to = st === 'done' && total ? total : ''; hint = `지난번 ${pr.lastPage}쪽까지 ${verb} (${fmtShort(pr.date)})`; }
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
  const rec = { id: uid(), bookId, profileId: who, date, kind, status, createdAt: Date.now() };
  if (from && to) { rec.fromPage = from; rec.toPage = to; rec.pages = to - from + 1; }
  else if (!pr) rec.whole = true; // 처음부터 끝까지 한 번에
  else rec.pages = 0;
  const dup = [...state.reads.values()].some(r => r.bookId === bookId && r.profileId === who && r.date === date && kindOf(r) === kind && (r.status || 'done') === status && (r.fromPage || 0) === (rec.fromPage || 0) && (r.toPage || 0) === (rec.toPage || 0));
  if (dup && !confirm('같은 날짜에 똑같은 기록이 있어요. 한 번 더 추가할까요?')) return null;
  if (bookLang(b) === 'en') LS.set('bf-kind', kind);
  if (to && b.pages && to > b.pages) toast(`전체 ${b.pages}쪽보다 큰 쪽이에요. 책 정보의 전체 쪽수를 확인해 주세요.`);
  store.put('reads', rec);
  return rec;
}
function recToast(rec) {
  const p = state.profiles.get(rec.profileId); const v = rec.kind === 'listen' ? '집중듣기' : '읽기';
  if (rec.status === 'reading') return `${p?.name}님 ${v} ${rec.toPage}쪽까지 기록했어요`;
  const n = [...state.reads.values()].filter(r => r.bookId === rec.bookId && r.profileId === rec.profileId && kindOf(r) === rec.kind && isDone(r)).length;
  return `${p?.name}님 ${v} 완료! (${n}번째)`;
}

/* book detail */
function openBook(id, opts = {}) {
  let first = true;
  const draw = () => {
    const b = state.books.get(id); if (!b) { closeSheet(); return; }
    const keep = first ? {} : { date: $('#adDate')?.value, who: $('#adWho')?.value, kind: radioVal('adKind'), status: radioVal('adStatus'), from: $('#adFrom')?.value, to: $('#adTo')?.value };
    const who = state.profiles.has(keep.who) ? keep.who : state.current;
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
    const sameTitle = titleMatches(b.title).filter(x => x.id !== id);
    openSheet(`
      ${opts.scanned ? '<p class="found">이미 등록된 책이에요</p>' : ''}
      <div class="bk">${cover(b, 'cv lg')}<div>
        <h2>${esc(b.title)}</h2><p>${esc(b.authors || '저자 미입력')}</p>
        <small>${esc([b.publisher || '출판사 미입력', b.pages ? `${b.pages}쪽` : '', b.isbn ? 'ISBN ' + b.isbn : ''].filter(Boolean).join(' · '))}</small>
        <div class="tags">${langTag(lang)}${lvTags(b)}${b.owned ? '<span class="tag own">우리집 책장</span>' : ''}</div>
        ${sameTitle.length ? `<small class="same">같은 제목의 다른 책 ${sameTitle.length}권이 있어요</small>` : ''}</div></div>
      ${progs.length ? `<div class="progs">${progs.map(({ p, k, x }) => {
      const pct = b.pages ? Math.min(100, Math.round(x.lastPage / b.pages * 100)) : 0;
      return `<div class="prog"><span class="dot" style="background:${esc(p.color)}"></span><b>${esc(p.name)}</b> ${k === 'listen' ? '듣는 중' : '읽는 중'} · ${x.lastPage}쪽까지${b.pages ? ` (${pct}%)` : ''}
          ${b.pages ? `<span class="pbar"><i style="width:${pct}%"></i></span>` : ''}</div>`;
    }).join('')}</div>` : ''}
      ${counts}
      <form id="addRead" class="addread" data-id="${esc(id)}">
        ${recFieldsHtml('ad', { who, kind, status, lang })}
        ${b.pages ? '' : `<label>책 전체 쪽수 (알면 적어 두세요)<input id="adTotal" type="number" inputmode="numeric" min="1" placeholder="예: 120"></label>`}
        <button class="primary">기록하기</button>
      </form>
      <h3>기록 (전체 ${rs.length}건)</h3>
      ${groups.length ? groups.map(({ p, list }) => `
        <div class="who"><span class="dot" style="background:${esc(p.color)}"></span>${esc(p.name)} · ${list.length}건</div>
        <ul class="dates">${list.map(r => `<li class="${kindOf(r) === 'listen' && lang === 'en' ? 'ls' : ''}${isDone(r) ? '' : ' ing'}">${fmtShort(r.date)} · ${kindOf(r) === 'listen' && lang === 'en' && isDone(r) ? '듣기 ' : ''}${esc(recLabel(r))}<button data-act="delRead" data-id="${esc(r.id)}" aria-label="이 기록 지우기">×</button></li>`).join('')}</ul>`).join('')
        : '<p class="note">아직 기록이 없어요.</p>'}
      <div class="btns">
        <button class="ghost" data-act="toggleOwned" data-id="${esc(id)}">${b.owned ? '책장에서 빼기' : '우리집 책장에 넣기'}</button>
        ${lang === 'en' ? `<button class="ghost" data-act="toggleAudio" data-id="${esc(id)}">${b.audio ? '음원 없음으로 바꾸기' : '음원 있음으로 표시'}</button>` : ''}
        <button class="ghost" data-act="bookWish" data-id="${esc(id)}">빌릴 책에 추가</button>
      </div>
      <div class="btns" style="margin-top:8px">
        <button class="ghost" data-act="editBook" data-id="${esc(id)}">책 정보 수정</button>
        <button class="danger" data-act="delBook" data-id="${esc(id)}">책 삭제</button>
        <button class="ghost" data-act="closeSheet">닫기</button>
      </div>`, draw);
    if (keep.date) $('#adDate').value = keep.date;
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
    ${isNew ? '<div id="sameBox"></div>' : ''}
    <div class="two">
      <label>전체 쪽수<input id="nbTotal" type="number" inputmode="numeric" min="1" value="${esc(b.pages || '')}" placeholder="선택"></label>
      <div><label>구분</label>${radios('nbLang', [['ko', '한글'], ['en', '영어']], lang)}</div>
    </div>
    <div id="enBox" class="two"${lang === 'en' ? '' : ' hidden'}>
      <label>AR 지수<input id="nbAr" type="number" inputmode="decimal" step="0.1" min="0" max="19.9" value="${esc(b.ar ?? '')}" placeholder="예: 2.5"></label>
      <label class="check au"><input type="checkbox" id="nbAudio"${b.audio ? ' checked' : ''}>음원(CD·MP3·세이펜 등) 있어요</label>
    </div>
    <input type="hidden" id="nbCover" value="${esc(b.cover || '')}">
    <label class="check"><input type="checkbox" id="nbOwned"${owned ? ' checked' : ''}>우리집 책장에 있는 책</label>
    ${isNew ? `<label class="check"><input type="checkbox" id="nbRec"${rec ? ' checked' : ''}>읽은 기록도 남기기</label>
    <div id="recFields" class="addread"${rec ? '' : ' hidden'}>${recFieldsHtml('nb', { who: state.current, kind, status: 'done', lang })}</div>` : ''}
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button>
      <button class="primary">${isNew ? '저장하기' : '저장'}</button></div>
  </form>`;
}

// 새 책 입력 중 같은 제목의 책이 있으면 고르게 함
function updateSameBox() {
  const box = $('#sameBox'); if (!box) return;
  const title = $('#nbTitle').value.trim(); const lang = radioVal('nbLang');
  const isbn = toIsbn13($('#nbIsbn').value);
  let cands = titleMatches(title, lang);
  if (isbn) cands = cands.filter(b => !b.isbn);
  const prev = radioVal('nbSame');
  if (!cands.length) { box.innerHTML = ''; return; }
  const a = $('#nbAuthors').value.trim(), p = $('#nbPub').value.trim();
  const exact = cands.find(b => exactSame(b, a, p));
  const sel = prev && (prev === 'new' || cands.some(b => b.id === prev)) ? prev : (exact ? exact.id : '');
  box.innerHTML = `<div class="samebox"><b>같은 제목의 책이 ${cands.length}권 있어요. 어떤 책인가요?</b>
    ${cands.map(b => `<label class="check"><input type="radio" name="nbSame" value="${esc(b.id)}"${sel === b.id ? ' checked' : ''}>
      <span>${esc(b.title)}<small>${esc(bookSub(b) || '저자·출판사 미입력')}${b.isbn ? ' · ISBN ' + esc(b.isbn) : ''}</small></span></label>`).join('')}
    <label class="check"><input type="radio" name="nbSame" value="new"${sel === 'new' ? ' checked' : ''}><span>다른 책이에요 (새로 등록)</span></label></div>`;
}

async function openNewBook(isbn = '', ctx = 'record') {
  openSheet(bookForm({ mode: 'new', b: { isbn }, status: isbn ? '책 정보를 찾는 중…' : '', ctx }));
  prefillRec('nb', null);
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
  setRadio('nbLang', detectLang(info.title));
  $('#nbStatus').textContent = '책 정보를 찾았어요. 맞는지 확인해 주세요.' + (info.pages ? '' : ' 전체 쪽수는 직접 적어 주세요.');
  updateSameBox(); prefillRec('nb', null);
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
function wishForm(pre = {}) {
  return `<h2>빌릴 책 추가</h2>
  <form id="wishForm">
    <label for="wfIsbn">ISBN (알면 넣고 조회, 몰라도 괜찮아요)</label>
    <div class="inrow"><input id="wfIsbn" inputmode="numeric" value="${esc(pre.isbn || '')}" placeholder="선택"><button type="button" class="ghost" data-act="wishLookup">조회</button></div>
    <label>제목 *<input id="wfTitle" required maxlength="200" value="${esc(pre.title || '')}"></label>
    <div class="two">
      <label>저자<input id="wfAuthors" maxlength="200" value="${esc(pre.authors || '')}"></label>
      <label>출판사<input id="wfPub" maxlength="100" value="${esc(pre.publisher || '')}"></label>
    </div>
    <label>구분</label>${radios('wfLang', [['ko', '한글책'], ['en', '영어책']], pre.lang || 'ko')}
    <label>메모<input id="wfNote" maxlength="100" value="${esc(pre.note || '')}" placeholder="예: 시립도서관, 청구기호 813.8-ㄱ123"></label>
    <label>누구<select id="wfWho">${profileOptions(state.current)}</select></label>
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary">추가</button></div>
  </form>`;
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
    LS.del('bf-family'); store.db = null; state.mode = 'local'; state.loaded = true; setSync('');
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
  pages: /쪽수|페이지|pages?/i,
  ar: /^(ar|ar\s*지수|ar\s*레벨|ar\s*level|atos|bl)$/i,
  audio: /음원|^cd$|mp3|오디오|audio|세이펜/i,
  lang: /언어|구분|language|lang/i
};
const cellLang = v => /영|eng|^en$|english/i.test(v) ? 'en' : /한|국|kor|^ko$|korean/i.test(v) ? 'ko' : null;
const langToken = v => /^(영어|영문|영어책|eng|en|english)$/i.test(v) ? 'en' : /^(한글|국문|한글책|국내|ko|kor|korean)$/i.test(v) ? 'ko' : null;
const isJunk = s => !s || /^[\d\s.,\-()/:]+$/.test(s) || /^(page|p\.)\s*\d+/i.test(s);
const findIsbnIn = cells => { for (const c of cells) { const m = String(c).match(/97[89][\d\- ]{10,16}/); if (m) { const v = toIsbn13(m[0]); if (v) return v; } } return ''; };

function rowsToItems(rows, sheetLang = null, loose = false) {
  rows = rows.map(r => r.map(c => String(c ?? '').trim()));
  let hi = -1; const map = {};
  for (let i = 0; i < Math.min(rows.length, 15); i++) {
    const r = rows[i]; const ti = r.findIndex(c => H.title.test(c) && c.length <= 12);
    if (ti >= 0) { hi = i; for (const k in H) { const j = r.findIndex(c => H[k].test(c) && c.length <= 12); if (j >= 0) map[k] = j; } map.title = ti; break; }
  }
  const out = [];
  const body = hi >= 0 ? rows.slice(hi + 1) : rows;
  for (const r of body) {
    const nonEmpty = r.filter(Boolean); if (!nonEmpty.length) continue;
    if (nonEmpty.some(c => H.title.test(c) && c.length <= 12) && nonEmpty.length <= 8) continue;
    let title = '', authors = '', publisher = '', lang = sheetLang, isbn = '', pages = null, ar = null, audio = null;
    if (hi >= 0 && !loose) {
      title = r[map.title] || ''; authors = map.author != null ? r[map.author] : ''; publisher = map.publisher != null ? r[map.publisher] : '';
      if (map.isbn != null) isbn = toIsbn13(r[map.isbn]) || '';
      if (map.pages != null) pages = num(String(r[map.pages]).replace(/\D/g, ''));
      if (map.lang != null) lang = cellLang(r[map.lang]) || lang;
      if (map.ar != null) ar = normAR(r[map.ar]);
      if (map.audio != null) audio = yes(r[map.audio]);
    } else {
      const lc = nonEmpty.find(c => langToken(c));
      if (lc) lang = langToken(lc);
      const at = nonEmpty.find(c => /^ar\s*\d{1,2}(\.\d)?$/i.test(c)); if (at) ar = normAR(at);
      const keep = nonEmpty.filter(c => !isJunk(c) && !toIsbn13(c.replace(/\s/g, '')) && !langToken(c) && c !== at);
      title = keep[0] || ''; authors = keep[1] && keep[1].length <= 40 ? keep[1] : ''; publisher = keep[2] && keep[2].length <= 30 ? keep[2] : '';
    }
    if (!isbn) isbn = findIsbnIn(r);
    title = title.replace(/^\s*\d+[.)]\s+/, '').trim();
    if (isJunk(title) || title.length > 150) continue;
    out.push({ title, authors: authors || '', publisher: publisher || '', isbn, lang, pages, ar, audio });
  }
  return out;
}

function parseText(text) {
  return text.split(/\r?\n/).map(l => l.trim()).filter(Boolean).map(l => {
    const parts = l.split(/\t|\s+\/\s+|\s\|\s/).map(s => s.trim());
    const isbn = findIsbnIn(parts);
    const keep = parts.filter(p => p && !toIsbn13(p.replace(/[\s-]/g, '')));
    return { title: (keep[0] || '').replace(/^\s*\d+[.)]\s+/, ''), authors: keep[1] || '', publisher: keep[2] || '', isbn, lang: null, pages: null };
  }).filter(i => !isJunk(i.title));
}

async function parseSheet(file) {
  if (!window.XLSX) await loadScript(LIB.xlsx);
  const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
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
  previewImport(items, name.endsWith('.pdf'));
}

function previewImport(items, fromPdf = false) {
  const seen = new Set();
  items = items.filter(i => { const k = i.isbn || [norm(i.title), norm(i.authors), norm(i.publisher)].join('|'); if (!norm(i.title) || seen.has(k)) return false; seen.add(k); return true; });
  if (!items.length) { toast('책 제목을 찾지 못했어요'); return; }
  imp = { items };
  const hasLang = items.some(i => i.lang);
  const def = hasLang ? 'auto' : state.lib.lang;
  openSheet(`<h2>책 ${items.length}권을 찾았어요</h2>
    <p class="note">넣지 않을 줄은 체크를 끄세요.${fromPdf ? ' PDF는 표 모양에 따라 제목·저자가 섞일 수 있어요. 넣은 뒤 책을 눌러 고칠 수 있어요.' : ''} 제목·저자·출판사가 같은 책은 건너뛰고, 제목만 같고 저자나 출판사가 다르면 다른 책으로 넣어요.</p>
    <label for="imLang">어느 책장에 넣을까요?</label>
    <select id="imLang">
      <option value="ko"${def === 'ko' ? ' selected' : ''}>모두 한글책</option>
      <option value="en"${def === 'en' ? ' selected' : ''}>모두 영어책</option>
      <option value="auto"${def === 'auto' ? ' selected' : ''}>자동 (파일의 구분 칸, 없으면 한글이 있으면 한글책)</option>
    </select>
    <div class="imtools"><span id="imCount"></span><button type="button" data-act="imAll" data-v="1">모두 선택</button><button type="button" data-act="imAll" data-v="0">모두 해제</button></div>
    <ul class="imlist">${items.map((it, i) => `<li><label><input type="checkbox" data-i="${i}" checked>
      <span><b>${esc(it.title)}</b><small>${esc([it.authors, it.publisher, it.pages ? it.pages + '쪽' : '', it.ar != null ? 'AR ' + it.ar : '', it.audio ? '음원 있음' : '', it.isbn].filter(Boolean).join(' · '))}</small></span>
      <em class="lt" data-i="${i}"></em></label></li>`).join('')}</ul>
    <div class="btns sticky"><button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary" data-act="imDo">책장에 넣기</button></div>`);
  updateImport();
}
function importLang(it, mode) { return mode === 'auto' ? (it.lang || detectLang(it.title)) : mode; }
function updateImport() {
  if (!imp || !$('#imLang')) return;
  const mode = $('#imLang').value;
  $$('.imlist .lt').forEach(e => { const l = importLang(imp.items[+e.dataset.i], mode); e.textContent = l === 'en' ? '영어' : '한글'; e.className = 'lt tag ' + l; });
  $('#imCount').textContent = `${$$('.imlist input:checked').length}권 선택`;
}
function doImport() {
  const mode = $('#imLang').value; let add = 0, skip = 0; const langs = { ko: 0, en: 0 };
  for (const cb of $$('.imlist input:checked')) {
    const it = imp.items[+cb.dataset.i]; const lang = importLang(it, mode);
    const ex = findLoose({ ...it, lang });
    if (ex) {
      const upd = { ...ex, authors: ex.authors || it.authors, publisher: ex.publisher || it.publisher, pages: ex.pages || it.pages || null, ar: ex.ar ?? it.ar ?? null, audio: it.audio == null ? !!ex.audio : !!(ex.audio || it.audio) };
      if (ex.owned) { skip++; if (['authors', 'publisher', 'pages', 'ar', 'audio'].some(k => upd[k] !== ex[k])) store.put('books', upd); continue; }
      store.put('books', { ...upd, owned: true });
    }
    else store.put('books', { id: it.isbn || 'm-' + uid(), isbn: it.isbn || '', title: it.title, authors: it.authors || '', publisher: it.publisher || '', pages: it.pages || null, ar: lang === 'en' ? it.ar ?? null : null, audio: lang === 'en' && !!it.audio, cover: '', lang, owned: true, createdAt: Date.now() });
    add++; langs[lang]++;
  }
  imp = null; closeSheet();
  state.lib.lang = langs.en > langs.ko ? 'en' : (langs.ko ? 'ko' : state.lib.lang);
  render();
  toast(`${add}권을 책장에 넣었어요${skip ? ` (이미 있던 ${skip}권 제외)` : ''}`);
}

function pasteSheet() {
  openSheet(`<h2>목록 붙여넣기</h2>
    <p class="note">한 줄에 한 권씩 적어요. <b>제목 / 저자 / 출판사</b>처럼 빗금으로 나누거나, 엑셀에서 칸째 복사해 붙여도 돼요.</p>
    <textarea id="pasteText" rows="10" placeholder="구름빵 / 백희나 / 한솔수북&#10;Frog and Toad Are Friends / Arnold Lobel&#10;어린 왕자 / 생텍쥐페리 / 문학동네"></textarea>
    <div class="btns"><button type="button" class="ghost" data-act="closeSheet">취소</button><button class="primary" data-act="pasteGo">목록 확인</button></div>`);
  setTimeout(() => $('#pasteText')?.focus(), 50);
}

/* ---------- scanner ---------- */
const scan = { stream: null, timer: 0, zx: null, torch: false, bad: '', mode: 'record', seen: new Set(), last: 0, added: 0 };
async function openScanner(mode = 'record') {
  if (!cur()) { toast('먼저 프로필을 만들어 주세요'); return; }
  closeSheet(true);
  Object.assign(scan, { mode, seen: new Set(), last: 0, added: 0, bad: '' });
  $('#scanner').hidden = false; $('#scanner').classList.toggle('shelf', mode === 'shelf'); pushModal();
  const hint = $('#scanHint'), video = $('#video');
  hint.textContent = '카메라를 켜는 중…'; $('#torchBtn').hidden = true;
  $('[data-act=typeIsbn]').hidden = mode === 'shelf';
  try {
    if (!navigator.mediaDevices?.getUserMedia) throw new Error('nocam');
    let detector = null;
    if ('BarcodeDetector' in window) {
      try { const f = await BarcodeDetector.getSupportedFormats(); if (f.includes('ean_13')) detector = new BarcodeDetector({ formats: ['ean_13'] }); } catch { }
    }
    if (detector) {
      scan.stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: 'environment' }, width: { ideal: 1280 }, height: { ideal: 720 } }, audio: false });
      if ($('#scanner').hidden) { scan.stream.getTracks().forEach(t => t.stop()); scan.stream = null; return; }
      video.srcObject = scan.stream; await video.play();
      const tick = async () => {
        if (!scan.stream) return;
        try { for (const c of await detector.detect(video)) if (handleCode(c.rawValue)) return; } catch { }
        scan.timer = setTimeout(tick, 150);
      };
      tick();
    } else {
      if (!window.ZXing) await loadScript(LIB.zxing);
      const hints = new Map(); hints.set(ZXing.DecodeHintType.POSSIBLE_FORMATS, [ZXing.BarcodeFormat.EAN_13]);
      scan.zx = new ZXing.BrowserMultiFormatReader(hints, 200);
      await scan.zx.decodeFromConstraints({ video: { facingMode: { ideal: 'environment' } } }, video, res => { if (res) handleCode(res.getText()); });
      scan.stream = video.srcObject;
    }
    hint.textContent = mode === 'shelf' ? '책 바코드를 차례로 비추세요. 찍히는 대로 책장에 담겨요.' : '책 뒷면 바코드를 네모 안에 맞춰 주세요';
    const track = scan.stream?.getVideoTracks?.()[0];
    if (track?.getCapabilities?.().torch) $('#torchBtn').hidden = false;
  } catch (e) {
    hint.textContent = e.name === 'NotAllowedError' ? '카메라 권한이 필요해요. 주소창 왼쪽 아이콘 → 권한에서 카메라를 허용해 주세요.'
      : '카메라를 열 수 없어요. "한 권 직접 입력"이나 목록 불러오기를 써 주세요.';
  }
}
function handleCode(raw) {
  if ($('#scanner').hidden) return true;
  const code = String(raw).replace(/\D/g, '');
  if (!isIsbn13(code)) {
    if (code !== scan.bad) { scan.bad = code; $('#scanHint').textContent = '책 바코드가 아니에요. 978이나 979로 시작하는 바코드를 맞춰 주세요.'; }
    return false;
  }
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
  if (same) store.put('books', { ...same, isbn, owned: true, authors: same.authors || info.authors, publisher: same.publisher || info.publisher, pages: same.pages || info.pages || null, cover: same.cover || info.cover || '' });
  else store.put('books', {
    id: isbn, isbn, title: info?.title || `제목 없음 (ISBN ${isbn})`, authors: info?.authors || '', publisher: info?.publisher || '', pages: info?.pages || null,
    cover: info?.cover || '', pubdate: info?.pubdate || '', lang, owned: true, needsInfo: !info, createdAt: Date.now()
  });
  scan.added++;
  msg(info ? `담았어요 (${scan.added}권째): ${info.title}` : `정보를 못 찾아 번호로 담았어요 (${scan.added}권째). 나중에 제목을 고쳐 주세요.`);
  render();
}
function closeScanner(fromPop, keepHistory) {
  if ($('#scanner').hidden) return;
  clearTimeout(scan.timer);
  try { scan.zx?.reset(); } catch { }
  scan.zx = null; scan.torch = false;
  scan.stream?.getTracks?.().forEach(t => t.stop()); scan.stream = null;
  $('#video').srcObject = null; $('#scanner').hidden = true;
  if (scan.mode === 'shelf' && scan.added) toast(`책장에 ${scan.added}권 담았어요`);
  if (!fromPop && !keepHistory) popModal();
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
  const btn = e.target.closest('[data-act]'); if (!btn) return;
  const id = btn.dataset.id;
  switch (btn.dataset.act) {
    case 'scan': openScanner('record'); break;
    case 'closeScan': closeScanner(); break;
    case 'typeIsbn': closeScanner(false, true); openNewBook('', 'record'); break;
    case 'torch': {
      const tr = scan.stream?.getVideoTracks()[0]; if (!tr) break;
      scan.torch = !scan.torch; tr.applyConstraints({ advanced: [{ torch: scan.torch }] }).catch(() => { }); break;
    }
    case 'manual': openNewBook('', 'record'); break;
    case 'lookup': {
      const isbn = toIsbn13($('#nbIsbn').value);
      if (!isbn) { toast('ISBN 13자리(또는 10자리)를 확인해 주세요'); break; }
      $('#nbIsbn').value = isbn;
      const ex = findByIsbn(isbn);
      if (ex) { openBook(ex.id, { scanned: true }); break; }
      fillLookup(isbn); break;
    }
    case 'book': openBook(id, { kind: btn.dataset.kind }); break;
    case 'closeSheet': closeSheet(); break;
    case 'more': state.homeLimit += 60; renderHomeList(); break;
    case 'homeMode': state.homeMode = btn.dataset.v; render(); break;
    case 'homeType': state.homeType = btn.dataset.v; state.homeLimit = 60; render(); break;
    case 'delRead': {
      const r = state.reads.get(id); if (!r) break;
      if (confirm(`${fmtDate(r.date)} 기록(${recLabel(r)})을 지울까요?`)) { store.del('reads', id); render(); }
      break;
    }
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
      store.put('wishes', { id: uid(), profileId: who, title: b.title, authors: b.authors || '', publisher: b.publisher || '', isbn: b.isbn || '', cover: b.cover || '', lang: bookLang(b), note: '', status: 'want', createdAt: Date.now() });
      toast(`${state.profiles.get(who)?.name}님 빌릴 책에 넣었어요`); break;
    }
    case 'pickProfile': pickProfileSheet(); break;
    case 'setProfile': state.current = id; LS.set('bf-current', id); closeSheet(); render(); break;
    case 'addProfile': openSheet(profileForm(null)); setTimeout(() => $('#pfName')?.focus(), 50); break;
    case 'editProfile': openSheet(profileForm(state.profiles.get(id))); break;
    case 'delProfile': {
      const p = state.profiles.get(id); const rs = readsOf(id); const ws = [...state.wishes.values()].filter(w => w.profileId === id);
      if (!confirm(`'${p.name}' 프로필과 기록 ${rs.length}건, 빌릴 책 ${ws.length}권을 모두 지울까요? 되돌릴 수 없어요.`)) break;
      rs.forEach(r => store.del('reads', r.id)); ws.forEach(w => store.del('wishes', w.id)); store.del('profiles', id);
      for (const c of state.challenges.values()) if (c.profileIds.includes(id)) store.put('challenges', { ...c, profileIds: c.profileIds.filter(x => x !== id) });
      ensureCurrent(); closeSheet(); render(); break;
    }
    // 책장
    case 'libTab': state.lib.tab = btn.dataset.v; render(); break;
    case 'libLang': state.lib.lang = btn.dataset.v; state.lib.limit = 100; render(); break;
    case 'libFilter': state.lib.filter = btn.dataset.v; renderLibrary(); break;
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
    case 'imDo': doImport(); break;
    // 빌릴 책
    case 'wishAdd': openSheet(wishForm()); setTimeout(() => $('#wfTitle')?.focus(), 50); break;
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
      break;
    }
    case 'wishBorrow': { const w = state.wishes.get(id); if (w) { store.put('wishes', { ...w, status: 'borrowed', borrowedAt: today() }); render(); } break; }
    case 'wishDone': { const w = state.wishes.get(id); if (w) { store.put('wishes', { ...w, status: 'done', doneAt: today() }); render(); toast('반납한 책으로 옮겼어요'); } break; }
    case 'wishBack': { const w = state.wishes.get(id); if (w) { store.put('wishes', { ...w, status: 'want', borrowedAt: '', doneAt: '' }); render(); } break; }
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
    case 'metric': state.stats.metric = btn.dataset.v; render(); break;
    case 'chartType': state.stats.chart = btn.dataset.v; LS.set('bf-chart', btn.dataset.v); render(); break;
    case 'shift': state.stats.anchor = shiftAnchor(state.stats.period, state.stats.anchor, +btn.dataset.d); render(); break;
    case 'toToday': state.stats.anchor = today(); render(); break;
    case 'drill': state.stats.period = btn.dataset.p; state.stats.anchor = btn.dataset.a; render(); scrollTo(0, 0); break;
    // 챌린지
    case 'goCh': state.view = 'stats'; state.stats.tab = 'ch'; render(); scrollTo(0, 0); break;
    case 'chAdd': openSheet(challengeForm(null)); syncChForm(); setTimeout(() => $('#chName')?.focus(), 50); break;
    case 'chPreset': {
      openSheet(challengeForm(null)); const d = btn.dataset;
      $('#chName').value = d.l; setRadio('chUnit', d.u); setRadio('chMetric', d.m); $('#chTarget').value = d.n;
      if (d.l.includes('영어')) setRadio('chType', 'en');
      if (d.u === 'custom') $('#chEnd').focus();
      syncChForm(); break;
    }
    case 'chEdit': openSheet(challengeForm(state.challenges.get(id))); syncChForm(); break;
    case 'chDel': {
      const c = state.challenges.get(id);
      if (c && confirm(`'${c.name}' 챌린지를 지울까요? 읽은 기록은 그대로 남아요.`)) { store.del('challenges', id); closeSheet(); render(); }
      break;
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
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([JSON.stringify(data, null, 1)], { type: 'application/json' }));
      a.download = `책발자국-백업-${today()}.json`; document.body.appendChild(a); a.click(); a.remove();
      break;
    }
    case 'import': $('#importFile').click(); break;
    case 'install': installEvt?.prompt(); installEvt = null; break;
  }
});

document.addEventListener('submit', e => {
  e.preventDefault();
  const f = e.target;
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
    const fields = { title, authors: $('#nbAuthors').value.trim(), publisher: $('#nbPub').value.trim(), pages: num($('#nbTotal').value), cover: $('#nbCover').value, lang, owned, needsInfo: false,
      ar: lang === 'en' ? normAR($('#nbAr').value) : null, audio: lang === 'en' && $('#nbAudio').checked };
    if (f.dataset.mode === 'edit') {
      const b = state.books.get(f.dataset.id); if (!b) return;
      store.put('books', { ...b, ...fields, isbn: b.isbn || isbn || '' }); openBook(b.id); render(); toast('저장했어요'); return;
    }
    // 같은 제목의 책 선택
    updateSameBox();
    const pick = radioVal('nbSame');
    if ($('#sameBox')?.children.length && !pick) { toast('같은 제목의 책이 있어요. 어떤 책인지 골라 주세요.'); $('#sameBox').scrollIntoView({ block: 'center' }); return; }
    let ex = (isbn && findByIsbn(isbn)) || (pick && pick !== 'new' ? state.books.get(pick) : null);
    let id;
    if (ex) {
      id = ex.id;
      store.put('books', { ...ex, cover: fields.cover || ex.cover || '', isbn: ex.isbn || isbn || '', authors: ex.authors || fields.authors, publisher: ex.publisher || fields.publisher, pages: ex.pages || fields.pages, ar: fields.ar ?? ex.ar ?? null, audio: !!(ex.audio || fields.audio), owned: ex.owned || owned });
    } else {
      id = isbn || 'm-' + uid();
      store.put('books', { id, isbn: isbn || '', ...fields, pubdate: $('#nbCoverBox')?.dataset.pub || '', createdAt: Date.now() });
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
    if (rec) { toast(recToast(rec)); render(); prefillRec('ad', f.dataset.id); }
  }
  if (f.id === 'wishForm') {
    const title = $('#wfTitle').value.trim(); if (!title) return;
    const isbn = toIsbn13($('#wfIsbn').value) || '';
    const who = $('#wfWho').value;
    store.put('wishes', {
      id: uid(), profileId: who, title, authors: $('#wfAuthors').value.trim(), publisher: $('#wfPub').value.trim(), isbn, cover: $('#wfTitle').dataset.cover || '',
      lang: radioVal('wfLang') || detectLang(title), note: $('#wfNote').value.trim(), status: 'want', createdAt: Date.now()
    });
    closeSheet(); state.lib.tab = 'wish';
    if (who !== state.current) { state.current = who; LS.set('bf-current', who); }
    render(); toast('빌릴 책에 추가했어요');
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
    const old = state.challenges.get(f.dataset.id);
    store.put('challenges', { ...(old || { id: uid(), createdAt: Date.now() }), name, unit, start, end, target, metric: radioVal('chMetric') || 'books', type: radioVal('chType') || 'all', profileIds: ids });
    closeSheet(); state.view = 'stats'; state.stats.tab = 'ch'; render(); toast('챌린지를 저장했어요');
  }
  if (f.id === 'joinForm') {
    const code = normCode($('#joinCode').value);
    if (code.length !== 12) { toast('12자리 코드를 확인해 주세요'); return; }
    startFamily(code, true);
  }
});

let sameT = 0;
document.addEventListener('input', e => {
  const t = e.target;
  if (t.id === 'q') { state.query = t.value; state.homeLimit = 60; renderHomeList(); }
  if (t.id === 'lq') { state.lib.q = t.value; state.lib.limit = 100; renderShelfList(); }
  if (['nbTitle', 'nbAuthors', 'nbPub', 'nbIsbn'].includes(t.id)) { clearTimeout(sameT); sameT = setTimeout(updateSameBox, 250); }
  if (/^(ad|nb)(From|To)$/.test(t.id)) sumRec(t.id.slice(0, 2));
  if (t.id === 'nbTotal' || t.id === 'adTotal') { const pfx = t.id.slice(0, 2); if (radioVal(pfx + 'Status') === 'done' && !progressOfForm(pfx)) prefillRec(pfx, pfx === 'ad' ? $('#addRead')?.dataset.id : null); }
});
function progressOfForm(pfx) {
  if (pfx !== 'ad') return null; const id = $('#addRead')?.dataset.id; const b = state.books.get(id);
  return b ? progressOf(id, $('#adWho').value, bookLang(b) === 'en' ? (radioVal('adKind') || 'read') : 'read') : null;
}
document.addEventListener('change', async e => {
  const t = e.target;
  if (t.id === 'adWho' && sheetRefresh) { $('#adFrom').value = ''; $('#adTo').value = ''; sheetRefresh(); prefillRec('ad', $('#addRead').dataset.id); }
  if (t.name === 'adKind' || t.name === 'adStatus') prefillRec('ad', $('#addRead')?.dataset.id);
  if (t.name === 'nbKind' || t.name === 'nbStatus' || t.id === 'nbWho') prefillRec('nb', null);
  if (t.id === 'libAudio') { state.lib.audio = t.value; state.lib.limit = 100; renderShelfList(); }
  if (t.name === 'nbLang') { if ($('#nbKindBox')) $('#nbKindBox').hidden = t.value !== 'en'; if ($('#enBox')) $('#enBox').hidden = t.value !== 'en'; updateSameBox(); prefillRec('nb', null); }
  if (t.id === 'nbRec') $('#recFields').hidden = !t.checked;
  if (t.name === 'chUnit') syncChForm();
  if (t.id === 'imLang' || t.closest?.('.imlist')) updateImport();
  if (t.id === 'shelfFile') { const file = t.files[0]; t.value = ''; if (file) importBooks(file); }
  if (t.id === 'importFile') {
    const file = t.files[0]; if (!file) return;
    try {
      const d = JSON.parse(await file.text());
      if (!['profiles', 'books', 'reads'].every(c => Array.isArray(d[c]))) throw new Error('형식');
      if (!confirm(`프로필 ${d.profiles.length}개, 책 ${d.books.length}권, 기록 ${d.reads.length}건${d.wishes ? `, 빌릴 책 ${d.wishes.length}권` : ''}${d.challenges ? `, 챌린지 ${d.challenges.length}개` : ''}을 불러와 합칠까요?`)) return;
      for (const c of COLS) for (const o of (d[c] || [])) if (o && o.id) store.put(c, o);
      ensureCurrent(); render(); toast('불러왔어요');
    } catch { toast('백업 파일을 읽을 수 없어요'); }
    t.value = '';
  }
});

/* ---------- start ---------- */
store.loadLocal();
ensureCurrent();
const fam = LS.get('bf-family', null);
if (fam && HAS_FB) {
  state.mode = 'cloud'; state.loaded = false;
  connectCloud(fam).catch(e => { console.error(e); setSync('error'); state.loaded = true; render(); toast('가족 저장소에 연결하지 못했어요'); });
}
state.stats.who = state.current || 'all';
render();
if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => { });
