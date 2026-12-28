// Service worker sederhana: cache-first supaya gim bisa dibuka tanpa internet.
// Naikkan VERSI setiap kali index.html diperbarui.
const VERSI = 'kampungcuan-v57';
const BERKAS = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png',
  './assets/logo.webp','./assets/sea.webp','./assets/boat.webp','./assets/bunting.webp','./assets/bush2.webp','./assets/bushA.webp','./assets/g1.webp','./assets/g2.webp','./assets/g3.webp','./assets/bg_1_langit.webp','./assets/bg_2_gunung.webp','./assets/bg_3_pulau.webp','./assets/bg_4b_lantai.webp','./assets/bg_4_dermaga.webp','./assets/bg_5_depan.webp','./assets/t_play.webp','./assets/t_play_h.webp','./assets/t_set.webp','./assets/t_set_h.webp','./assets/t_pan.webp','./assets/t_pan_h.webp','./assets/t_kre.webp','./assets/t_kre_h.webp'].concat(['kelapa','kapal1','kapal2','layar','sampan','jaring','jangkar','menara','dermaga','rumput','pasir','batu','air'].map(n=>'./assets/k_'+n+'.webp')).concat(['b_balai','b_pasar','b_toko','b_workshop','b_gudang','b_tim','b_bank','b_info','e_tree1','e_tree2','e_lamp','e_stall','w_kades','w_sari','w_joko','w_dina','p_d','p_l','p_u','e_bush1','e_bush2','e_flower','e_rock','e_bench','e_well','e_fence','w_tani','w_koki','w_guru','w_usaha','w_sesepuh','burung','h_boy','h_girl','hero'].map(n=>'./assets/m_'+n+'.webp'));
self.addEventListener('install', e => { e.waitUntil(caches.open(VERSI).then(c => c.addAll(BERKAS.filter(x=>!x.includes('/assets/')).map(x=>new Request(x,{cache:'reload'}))).then(()=>Promise.all(BERKAS.filter(x=>x.includes('/assets/')).map(x=>c.add(x).catch(()=>{}))))).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSI).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET' || new URL(r.url).origin !== location.origin) return;
  // Halaman gim diambil dari jaringan dulu supaya versi baru langsung dipakai; offline tetap dari cache.
  if (r.mode === 'navigate') { e.respondWith(fetch(r, { cache: 'no-store' }).then(res => { if (res.ok) { const cp = res.clone(); caches.open(VERSI).then(c => c.put(r, cp)); } return res; }).catch(() => caches.match(r).then(h => h || caches.match('./index.html')))); return; }
  e.respondWith(caches.match(r).then(hit => hit || fetch(r).then(res => { if (res.ok) { const cp = res.clone(); caches.open(VERSI).then(c => c.put(r, cp)); } return res; }).catch(() => r.mode === 'navigate' ? caches.match('./index.html') : Response.error())));
});
