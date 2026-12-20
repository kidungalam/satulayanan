(function () {
  'use strict';
  var D = window.LANDING_DEFAULT, API = String(window.SIMRAPAT_API_URL || ''), ASET = window.APP_ASET || [];
  var PV = /[?&]pratinjau=1/.test(location.search) && window.parent !== window;
  var RM = window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;
  var IC = {
    rapat: '<circle cx="9" cy="8" r="3.2"/><path d="M3 20c0-3.3 2.7-6 6-6s6 2.7 6 6"/><circle cx="17" cy="9" r="2.5"/><path d="M17 14c2.8 0 5 2.2 5 5"/>',
    surat: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5M9 13h6M9 17h4"/>',
    nomor: '<path d="M5 9h14M5 15h14M10 4L8 20M16 4l-2 16"/>',
    layanan: '<rect x="3" y="5" width="18" height="14" rx="3"/><path d="M3 8l9 6 9-6"/>',
    ruang: '<path d="M4 21V5a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2v16M2 21h20M8 8h4M8 12h4M8 16h4"/><path d="M16 9h2a2 2 0 0 1 2 2v10"/>',
    kalender: '<rect x="3" y="5" width="18" height="16" rx="3"/><path d="M8 3v4M16 3v4M3 10h18M8 14h2M14 14h2M8 18h2"/>',
    aset: '<path d="M21 8l-9-5-9 5 9 5z"/><path d="M3 8v8l9 5 9-5V8M12 13v8"/>',
    berkas: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
    notif: '<path d="M6 8a6 6 0 1 1 12 0c0 7 3 8 3 8H3s3-1 3-8M10 20a2 2 0 0 0 4 0"/>',
    aman: '<path d="M12 3l8 3v6c0 4.5-3.2 8-8 9-4.8-1-8-4.5-8-9V6z"/><path d="M9 12l2 2 4-4"/>',
    laporan: '<path d="M4 20V4M4 20h16M8 16v-4M12 16V8M16 16v-6"/>',
    ekspedisi: '<path d="M22 2L11 13M22 2l-7 20-4-9-9-4z"/>',
    user: '<circle cx="12" cy="8" r="4"/><path d="M4 21c0-4.4 3.6-8 8-8s8 3.6 8 8"/>',
    cek: '<circle cx="12" cy="12" r="9"/><path d="M8 12l3 3 5-6"/>',
    bintang: '<path d="M12 3l2.7 5.6 6.1.9-4.4 4.3 1 6.1L12 17l-5.4 2.9 1-6.1L3.2 9.5l6.1-.9z"/>',
    jam: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>'
  };
  var LOGO = '<svg viewBox="0 0 64 64"><circle cx="30" cy="34" r="11" fill="#1e7be8"/><ellipse cx="32" cy="32" rx="25" ry="8" fill="none" stroke="#14b8a6" stroke-width="4" transform="rotate(-20 32 32)"/><circle cx="48" cy="22" r="3.5" fill="#f5b942"/></svg>';
  var CAP = ['Pantau semua aktivitas dalam satu dashboard.', 'Isi agenda sekali, peserta dan berkas ikut terisi.', 'Ajukan dan pantau status surat secara daring.'];
  var SV = 'http://www.w3.org/2000/svg';
  function $(id) { return document.getElementById(id); }
  function el(tag, cls, txt) { var e = document.createElement(tag); if (cls) e.className = cls; if (txt != null) e.textContent = txt; return e; }
  function icon(k) { var s = document.createElementNS(SV, 'svg'); s.setAttribute('viewBox', '0 0 24 24'); s.setAttribute('fill', 'none'); s.setAttribute('stroke', 'currentColor'); s.setAttribute('stroke-width', '2'); s.setAttribute('stroke-linecap', 'round'); s.setAttribute('stroke-linejoin', 'round'); s.innerHTML = IC[k] || IC.bintang; return s; }
  function tulis(t) { try { return JSON.stringify(t); } catch (e) { return ''; } }

  // gabungkan isi kustom dengan bawaan (aturan sama seperti di server)
  function gabung(c) {
    c = c || {}; var o = {};
    Object.keys(D).forEach(function (k) {
      if (k === 'aktif') { o.aktif = c.aktif !== false; return; }
      if (k === 'tema') { o.tema = ['auto', 'terang', 'gelap'].indexOf(c.tema) !== -1 ? c.tema : 'auto'; return; }
      if (k === 'kontak') { var kk = c.kontak || {}, dk = D.kontak; o.kontak = { email: kk.email || dk.email, telp: kk.telp || dk.telp, alamat: kk.alamat || dk.alamat, jam: kk.jam || dk.jam }; return; }
      if (Array.isArray(D[k])) { o[k] = (Array.isArray(c[k]) && c[k].length) ? c[k] : D[k]; return; }
      o[k] = (c[k] && String(c[k]).trim()) || D[k];
    });
    return o;
  }
  var state = { cfg: gabung(D), brand: { judul: 'SIMRAPAT', tagline: '', logo: '', daftarAktif: true } };

  function terapkanTema() {
    var p = null; try { p = localStorage.getItem('lp_tema'); } catch (e) {}
    var t = p || state.cfg.tema || 'auto';
    var gelap = t === 'gelap' || (t === 'auto' && window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches);
    document.documentElement.setAttribute('data-t', gelap ? 'dark' : 'light');
  }

  function render(cfg, brand, animasi) {
    state.cfg = cfg; state.brand = brand;
    var nama = brand.judul || 'SIMRAPAT';
    document.title = nama + (brand.tagline ? ' — ' + brand.tagline : '');
    var md = document.querySelector('meta[name=description]'); if (md) md.content = cfg.heroSub;
    var ot = document.querySelector('meta[property="og:title"]'); if (ot) ot.content = document.title;
    var od = document.querySelector('meta[property="og:description"]'); if (od) od.content = cfg.heroSub;
    $('bn').textContent = nama;
    document.querySelectorAll('.mBn').forEach(function (e) { e.textContent = nama; });
    document.querySelectorAll('.mUrl').forEach(function (e) { e.textContent = nama.toLowerCase().replace(/\s+/g, '') + '.contoh.ac.id'; });
    var lg = $('logo'); lg.innerHTML = '';
    if (brand.logo && /^https:\/\//.test(brand.logo)) { var im = new Image(); im.alt = ''; im.referrerPolicy = 'no-referrer'; im.onerror = function () { lg.innerHTML = LOGO; }; im.src = brand.logo; lg.appendChild(im); } else lg.innerHTML = LOGO;
    $('hBadge').textContent = cfg.heroBadge; $('hJudul').textContent = cfg.heroJudul; $('hSub').textContent = cfg.heroSub;
    // sorot satu frasa terakhir pada judul agar hidup
    var j = cfg.heroJudul, h1 = $('hJudul'), ix = j.lastIndexOf(',');
    if (ix > 0 && ix < j.length - 6) { h1.textContent = j.slice(0, ix + 1) + ' '; var em = el('em', null, j.slice(ix + 1).trim()); h1.appendChild(em); }
    $('cMasuk').textContent = cfg.ctaMasuk; $('nMasuk').textContent = cfg.ctaMasuk; $('bMasuk').textContent = cfg.ctaMasuk;
    ['cDaftar', 'nDaftar', 'bDaftar'].forEach(function (id) { var e = $(id); e.textContent = cfg.ctaDaftar; e.style.display = brand.daftarAktif === false ? 'none' : ''; });
    $('fJudul').textContent = cfg.fiturJudul; $('fSub').textContent = cfg.fiturSub; $('lJudul').textContent = cfg.langkahJudul; $('qJudul').textContent = cfg.faqJudul;
    $('kJudul').textContent = cfg.kontakJudul; $('kSub').textContent = cfg.kontakSub;
    var rv = function (e, i) { e.className += ' rv' + (animasi === false ? ' in' : ''); e.style.setProperty('--d', (i % 3) * 0.08 + 's'); };
    var g = $('fitur-grid'); g.innerHTML = '';
    cfg.fitur.forEach(function (f, i) { var c = el('article', 'card'); var ic = el('div', 'ico'); ic.appendChild(icon(f.ikon)); c.appendChild(ic); c.appendChild(el('h3', null, f.judul)); c.appendChild(el('p', null, f.teks)); rv(c, i); g.appendChild(c); });
    var l = $('langkah'); l.innerHTML = '';
    cfg.langkah.forEach(function (s, i) { var c = el('div', 'stp'); c.appendChild(el('div', 'n', String(i + 1))); c.appendChild(el('h3', null, s.judul)); c.appendChild(el('p', null, s.teks)); rv(c, i); l.appendChild(c); });
    var q = $('faq-list'); q.innerHTML = '';
    cfg.faq.forEach(function (f, i) {
      var d = el('div', 'qa'); var b = el('button'); b.type = 'button'; b.setAttribute('aria-expanded', 'false');
      b.appendChild(el('span', null, f.q)); var sv = document.createElementNS(SV, 'svg'); sv.setAttribute('viewBox', '0 0 24 24'); sv.setAttribute('fill', 'none'); sv.setAttribute('stroke', 'currentColor'); sv.setAttribute('stroke-width', '2.4'); sv.setAttribute('stroke-linecap', 'round'); sv.setAttribute('stroke-linejoin', 'round'); sv.innerHTML = '<path d="M6 9l6 6 6-6"/>'; b.appendChild(sv);
      var a = el('div', 'ans'), w = el('div'); String(f.a || '').split(/\n+/).forEach(function (t) { if (t.trim()) w.appendChild(el('p', null, t.trim())); }); a.appendChild(w);
      b.onclick = function () { var o = !d.classList.contains('open'); d.classList.toggle('open', o); b.setAttribute('aria-expanded', o ? 'true' : 'false'); };
      d.appendChild(b); d.appendChild(a); rv(d, 0); q.appendChild(d);
    });
    var k = $('kon'); k.innerHTML = '';
    var add = function (lbl, val, href) { if (!val) return; var d = el('div'); d.appendChild(el('small', null, lbl)); var b = el(href ? 'a' : 'b', null, val); if (href) { b.href = href; b.style.fontWeight = '700'; } d.appendChild(b); k.appendChild(d); };
    add('Email', cfg.kontak.email, /^[^\s@]+@[^\s@]+$/.test(cfg.kontak.email) ? 'mailto:' + cfg.kontak.email : '');
    add('Telepon / WhatsApp', cfg.kontak.telp, /\d{5,}/.test(cfg.kontak.telp) ? 'tel:' + cfg.kontak.telp.replace(/[^\d+]/g, '') : '');
    add('Alamat', cfg.kontak.alamat, ''); add('Jam layanan', cfg.kontak.jam, '');
    $('fInst').textContent = cfg.instansi;
    $('fTeks').textContent = String(cfg.footer).replace(/\{tahun\}/g, new Date().getFullYear());
    document.querySelectorAll('.js-masuk').forEach(function (a) { if (a.id !== 'cMasuk') a.setAttribute('href', 'app/'); });
    terapkanTema(); amati(); efekKartu();
  }

  // ---- animasi muncul saat scroll ----
  var io = null;
  function amati() {
    var items = document.querySelectorAll('.rv:not(.in)');
    if (!('IntersectionObserver' in window) || RM) { items.forEach(function (e) { e.classList.add('in'); }); return; }
    if (!io) io = new IntersectionObserver(function (es) { es.forEach(function (x) { if (x.isIntersecting) { x.target.classList.add('in'); io.unobserve(x.target); } }); }, { threshold: .12, rootMargin: '0px 0px -6% 0px' });
    items.forEach(function (e) { io.observe(e); });
  }
  function efekKartu() {
    document.querySelectorAll('.card').forEach(function (c) { c.onpointermove = function (e) { var r = c.getBoundingClientRect(); c.style.setProperty('--mx', (e.clientX - r.left) + 'px'); c.style.setProperty('--my', (e.clientY - r.top) + 'px'); }; });
  }

  // ---- navbar, tema, menu ----
  var nav = $('nav'), tt = $('totop'), tick = false;
  function onScroll() { if (tick) return; tick = true; requestAnimationFrame(function () { var y = window.scrollY; nav.classList.toggle('sc', y > 12); tt.classList.toggle('on', y > 700); tick = false; }); }
  window.addEventListener('scroll', onScroll, { passive: true }); onScroll();
  tt.onclick = function () { window.scrollTo({ top: 0, behavior: RM ? 'auto' : 'smooth' }); };
  $('burger').onclick = function () { var o = !nav.classList.contains('open'); nav.classList.toggle('open', o); this.setAttribute('aria-expanded', o ? 'true' : 'false'); };
  $('menu').addEventListener('click', function (e) { if (e.target.tagName === 'A') { nav.classList.remove('open'); $('burger').setAttribute('aria-expanded', 'false'); } });
  $('tg').onclick = function () { var gelap = document.documentElement.getAttribute('data-t') === 'dark'; try { localStorage.setItem('lp_tema', gelap ? 'terang' : 'gelap'); } catch (e) {} terapkanTema(); };
  if (window.matchMedia) { try { matchMedia('(prefers-color-scheme: dark)').addEventListener('change', terapkanTema); } catch (e) {} }
  // sorot menu sesuai bagian yang terlihat
  if ('IntersectionObserver' in window) {
    var links = {}; document.querySelectorAll('#menu a').forEach(function (a) { links[a.getAttribute('href').slice(1)] = a; });
    var so = new IntersectionObserver(function (es) { es.forEach(function (x) { if (x.isIntersecting && links[x.target.id]) { Object.keys(links).forEach(function (k) { links[k].classList.toggle('on', k === x.target.id); }); } }); }, { rootMargin: '-45% 0px -50% 0px' });
    Object.keys(links).forEach(function (id) { var s = $(id); if (s) so.observe(s); });
  }

  // ---- kemiringan mockup mengikuti kursor ----
  var win = $('win'), stage = document.querySelector('.stage');
  if (win && stage && !RM && window.matchMedia && matchMedia('(hover:hover) and (min-width:941px)').matches) {
    stage.addEventListener('pointermove', function (e) { var r = stage.getBoundingClientRect(), x = (e.clientX - r.left) / r.width - .5, y = (e.clientY - r.top) / r.height - .5; win.style.transform = 'rotateY(' + (-9 + x * 10) + 'deg) rotateX(' + (4 - y * 8) + 'deg)'; });
    stage.addEventListener('pointerleave', function () { win.style.transform = ''; });
  }

  // ---- tab tampilan aplikasi ----
  var tabs = document.querySelectorAll('#tabs .tab'), scrs = document.querySelectorAll('.scr'), cur = 0, hold = false, vis = false;
  function pilih(i) { cur = i; tabs.forEach(function (t, k) { t.classList.toggle('on', k === i); t.setAttribute('aria-selected', k === i ? 'true' : 'false'); }); scrs.forEach(function (s, k) { s.classList.toggle('on', k === i); }); $('cap').textContent = CAP[i]; }
  tabs.forEach(function (t, i) { t.onclick = function () { hold = true; pilih(i); setTimeout(function () { hold = false; }, 15000); }; });
  pilih(0);
  var sh = document.querySelector('.show');
  if (sh && 'IntersectionObserver' in window) new IntersectionObserver(function (es) { vis = es[0].isIntersecting; }, { threshold: .3 }).observe(sh);
  if (!RM) setInterval(function () { if (!hold && vis && !document.hidden) pilih((cur + 1) % scrs.length); }, 5500);

  // ---- muat aplikasi lebih awal saat pengguna berniat masuk ----
  var pre = false;
  function prefetchApp() {
    if (pre || PV) return; pre = true;
    var c = navigator.connection; if (c && (c.saveData || /2g/.test(c.effectiveType || ''))) return;
    [['prefetch', 'app/', 'document']].concat(ASET.map(function (u) { return ['prefetch', 'app/' + u, /\.css$/.test(u) ? 'style' : 'script']; })).forEach(function (a) {
      var l = document.createElement('link'); l.rel = a[0]; l.href = a[1]; if (a[2]) l.as = a[2]; document.head.appendChild(l);
    });
    var p = document.createElement('link'); p.rel = 'preconnect'; p.href = 'https://script.googleusercontent.com'; p.crossOrigin = ''; document.head.appendChild(p);
  }
  document.querySelectorAll('.js-masuk,.js-daftar').forEach(function (a) { ['pointerenter', 'touchstart', 'focus'].forEach(function (ev) { a.addEventListener(ev, prefetchApp, { once: true, passive: true }); }); });
  if (!PV) (window.requestIdleCallback || function (f) { setTimeout(f, 3500); })(function () { setTimeout(prefetchApp, 2500); });

  // ---- mode pratinjau (dipakai editor di Pengaturan) ----
  if (PV) {
    document.documentElement.classList.add('pv');
    window.addEventListener('message', function (e) {
      if (e.origin !== location.origin || !e.data) return;
      if (e.data.type === 'landing-data') {
        var b = e.data.brand || {}; var cfg = gabung(e.data.landing);
        render(cfg, { judul: b.judul || 'SIMRAPAT', tagline: b.tagline || '', logo: b.logo || '', daftarAktif: b.daftarAktif !== false }, false);
      } else if (e.data.type === 'landing-tema') {
        document.documentElement.setAttribute('data-t', e.data.t === 'gelap' ? 'dark' : 'light');
      } else if (e.data.type === 'landing-ke') { var s = document.querySelector(e.data.id); if (s) s.scrollIntoView(); }
    });
    try { parent.postMessage({ type: 'landing-siap' }, location.origin); } catch (e) {}
  }

  // ---- awal: dari cache (jika ada) lalu perbarui dari server ----
  var cache = null; try { cache = JSON.parse(localStorage.getItem('lp_cache') || 'null'); } catch (e) {}
  if (!PV && cache && cache.landing) { state.cfg = gabung(cache.landing); state.brand = cache.brand || state.brand; }
  render(state.cfg, state.brand, true);
  if (!PV && state.cfg.aktif === false) { location.replace('app/' + location.hash); return; }
  if (!PV && API) {
    var ctl = window.AbortController ? new AbortController() : null, tm = ctl ? setTimeout(function () { ctl.abort(); }, 15000) : 0;
    fetch(API, { method: 'POST', redirect: 'follow', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ fn: 'getLandingPublik', args: [] }), signal: ctl ? ctl.signal : undefined })
      .then(function (r) { return r.json(); })
      .then(function (j) {
        clearTimeout(tm);
        if (!j || !j.ok || !j.data || !j.data.success) return;
        var baru = { landing: j.data.landing, brand: j.data.brand };
        try { localStorage.setItem('lp_cache', tulis(baru)); } catch (e) {}
        if (j.data.landing.aktif === false) { location.replace('app/' + location.hash); return; }
        if (tulis(baru) !== tulis(cache)) { var cfg = gabung(baru.landing); render(cfg, baru.brand, true); document.querySelectorAll('.hero .rv,#fitur-grid .rv').forEach(function (e) { e.classList.add('in'); }); }
      }).catch(function () {});
  }
})();
