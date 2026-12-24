// 오프라인에서도 앱이 열리도록 화면 파일을 저장해 둬요.
// 인터넷이 되면 항상 최신 파일을 먼저 받아요.
// 앱을 고칠 때마다 이 번호를 올리고, app.js의 BUILD도 똑같이 맞춰요.
const V = 'bookfoot-v11';
const KEEP = 'bookfoot-due'; // 반납 알림용 목록 (버전이 바뀌어도 지우지 않음)
const SHELL = ['./', 'index.html', 'style.css', 'app.js', 'config.js', 'manifest.webmanifest',
  'icons/icon-192.png', 'icons/icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(V).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'no-cache' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(ks => Promise.all(ks.filter(k => k !== V && k !== KEEP).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(
    // no-cache: 브라우저가 10분쯤 갖고 있는 예전 파일을 그냥 쓰지 않고, 바뀌었는지 서버에 꼭 물어봐요.
    fetch(e.request, { cache: 'no-cache' }).then(r => {
      if (r.ok) { const cp = r.clone(); caches.open(V).then(c => c.put(e.request, cp)); }
      return r;
    }).catch(() => caches.match(e.request).then(r => r || caches.match('index.html')))
  );
});

/* ---------- 반납 2일 전 알림 ---------- */
// 앱이 열릴 때마다 대출 중인 책 목록을 받아 두고, 앱이 열리거나 폰이 깨울 때(periodicsync) 날짜를 확인해요.
const load = async () => { const r = await (await caches.open(KEEP)).match('due.json'); return r ? r.json() : { items: [], sent: [], before: 2 }; };
const save = async d => (await caches.open(KEEP)).put('due.json', new Response(JSON.stringify(d)));
const dayNo = s => { const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d) / 864e5; };
const nowDay = () => { const n = new Date(); return Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()) / 864e5; };
let job = Promise.resolve();
const queue = f => (job = job.then(f).catch(() => { }));
async function checkDue(next) {
  const d = await load();
  if (next) { d.items = next.items; d.before = next.before; d.sent = d.sent.filter(k => d.items.some(i => i.key === k)); }
  const hit = d.items.filter(i => !d.sent.includes(i.key) && dayNo(i.due) - nowDay() <= d.before).sort((a, b) => a.due < b.due ? -1 : 1);
  if (hit.length) {
    const line = i => { const n = dayNo(i.due) - nowDay(); return `${n > 0 ? n + '일 뒤 반납' : n === 0 ? '오늘 반납' : -n + '일 지남'} · ${i.title} (${i.who})`; };
    const h = new Date().getHours();
    try {
      await self.registration.showNotification(`도서관 책 ${hit.length}권 반납할 때가 됐어요`, {
        body: hit.slice(0, 5).map(line).join('\n') + (hit.length > 5 ? `\n외 ${hit.length - 5}권` : ''),
        icon: 'icons/icon-192.png', tag: 'due-' + hit[0].key, silent: h < 8 || h >= 22 // 밤에는 소리 없이
      });
      d.sent.push(...hit.map(i => i.key));
    } catch { }
  }
  if (next || hit.length) await save(d);
}
// 화면이 "지금 새 버전이 몇 번이에요?" 하고 물으면 답해요.
self.addEventListener('message', e => { if (e.data?.type === 'ver') e.ports[0]?.postMessage(V); });
self.addEventListener('message', e => { if (e.data?.type === 'due') e.waitUntil(queue(() => checkDue(e.data))); });
self.addEventListener('periodicsync', e => { if (e.tag === 'due') e.waitUntil(queue(() => checkDue())); });
self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(async cs => {
    if (cs.length) { const c = await cs[0].focus(); (c || cs[0]).postMessage({ type: 'goLoan' }); }
    else await self.clients.openWindow('./?go=loan');
  }));
});
