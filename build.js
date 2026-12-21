// Merakit frontend/ menjadi situs statis di docs/ (untuk GitHub Pages).
//  - mengganti <?!= include('X') ?> dengan isi frontend/X.html
//  - memindahkan semua <style> dan <script> inline ke app.<hash>.css / app.<hash>.js (diperkecil, di-cache lama)
//  - menyuntikkan URL Web App dari config.json (atau variabel lingkungan APP_API_URL)
//  - memeriksa sintaks tiap potongan skrip; build GAGAL bila ada yang salah
const fs = require('fs'), path = require('path'), crypto = require('crypto'), esbuild = require('esbuild');
const SRC = path.join(__dirname, 'frontend'), OUT = path.join(__dirname, 'docs');
const cfg = JSON.parse(fs.readFileSync(path.join(__dirname, 'config.json'), 'utf8'));
const apiUrl = String(process.env.APP_API_URL || cfg.apiUrl || '').trim();
const gagal = (m) => { console.error('\n[BUILD GAGAL] ' + m); process.exit(1); };

if (!/^https:\/\/script\.google\.com\/macros\/s\/[^/]+\/exec$/.test(apiUrl) || /GANTI_DENGAN/.test(apiUrl))
  gagal('URL Web App belum diisi dengan benar. Isi "apiUrl" di config.json (berakhiran /exec) atau set APP_API_URL.');

const baca = (n) => { const f = path.join(SRC, n + '.html'); if (!fs.existsSync(f)) gagal('File tidak ditemukan untuk include: ' + n + '.html'); return fs.readFileSync(f, 'utf8'); };
const RE_INC = /<\?!=\s*include\(\s*['"]([A-Za-z0-9_\-]+)['"]\s*\)\s*\?>/g;
function rakit(txt, tumpukan) {
  return txt.replace(RE_INC, (_, n) => {
    if (tumpukan.includes(n)) gagal('Include berputar: ' + tumpukan.concat(n).join(' > '));
    return rakit(baca(n), tumpukan.concat(n));
  });
}
let html = rakit(baca('Index'), ['Index']);
if (/<\?/.test(html)) gagal('Masih ada scriptlet <? ... ?> yang tidak dikenal di hasil rakitan (cari "<?" di frontend/).');

// --- pisahkan <style> dan <script> inline ---
// PENTING: <script> diamankan lebih dulu (diganti penanda). Beberapa skrip berisi teks "<style>...</style>" di dalam string JavaScript
// (jendela cetak/pratinjau); itu BUKAN gaya halaman dan tidak boleh ikut terambil sebagai CSS aplikasi.
const css = [], js = [], skrip = [];
html = html.replace(/<script(\s[^>]*)?>([\s\S]*?)<\/script>/gi, (m) => { skrip.push(m); return '@@SKRIP' + (skrip.length - 1) + '@@'; });
html = html.replace(/<style(?:\s[^>]*)?>([\s\S]*?)<\/style>/gi, (_, c) => { css.push(c); return css.length === 1 ? '@@CSS@@' : ''; });
let nomor = 0;
html = html.replace(/@@SKRIP(\d+)@@/g, (_, n) => {
  const m = skrip[+n], mm = m.match(/^<script(\s[^>]*)?>([\s\S]*)<\/script>$/i), attr = mm[1] || '', isi = mm[2];
  if (/\ssrc\s*=/.test(' ' + attr)) return m;                              // skrip CDN: dibiarkan (diberi defer di bawah)
  if (/type\s*=\s*["'](?!text\/javascript|module)/i.test(attr)) return m;   // mis. application/json
  nomor++;
  try { new Function(isi); } catch (e) { gagal('Kesalahan sintaks pada skrip inline #' + nomor + ': ' + e.message + '\nAwal skrip: ' + isi.trim().slice(0, 120).replace(/\s+/g, ' ')); }
  js.push('/* ---- skrip ' + nomor + ' ---- */\n' + isi);
  return '';
});
// pemeriksaan: setiap "<style" yang ada di dalam skrip harus tetap berada di dalam JS (bukan terambil sebagai CSS)
{
  const dlmSkrip = skrip.reduce((t, x) => t + (x.match(/<style/gi) || []).length, 0), dlmJs = (js.join('').match(/<style/gi) || []).length;
  const luar = skrip.filter(x => !/^<script(\s[^>]*)?\ssrc=/i.test(x)).reduce((t, x) => t + (x.match(/<style/gi) || []).length, 0);
  if (dlmJs !== luar) gagal('Teks "<style" di dalam skrip hilang/berubah saat build (' + dlmJs + ' vs ' + luar + ').');
}
if (!js.length) gagal('Tidak ada skrip aplikasi yang ditemukan.');

// --- perkecil ---
const jsGabung = js.join('\n;\n');
const jsMin = process.env.NO_MIN ? jsGabung : esbuild.transformSync(jsGabung, { minify: true, target: 'es2019', legalComments: 'none' }).code;
const cssMin = process.env.NO_MIN_CSS ? css.join('\n') : esbuild.transformSync(css.join('\n'), { loader: 'css', minify: true }).code;
const h = (s) => crypto.createHash('sha1').update(s).digest('hex').slice(0, 10);
const nmJs = 'app.' + h(jsMin) + '.js', nmCss = 'app.' + h(cssMin) + '.css';

// --- skrip CDN: defer (urutan eksekusi tetap sama), lalu app.js paling akhir ---
html = html.replace(/<script(\s[^>]*)>\s*<\/script>/gi, (m, a) => !/\ssrc\s*=/.test(a) || /\sdefer(\s|=|$)/i.test(a + ' ') ? m : '<script defer' + a + '></script>');
const cdn = [...html.matchAll(/https:\/\/[a-z0-9.\-]+/gi)].map(x => x[0]).filter(u => /jsdelivr|jquery|googleapis|gstatic/.test(u));
const hosts = [...new Set(cdn)];
const kepala =
  '<meta charset="utf-8">\n<meta name="viewport" content="width=device-width, initial-scale=1">\n<title>' + (cfg.judul || 'SIMRAPAT') + '</title>\n' +
  '<link rel="preconnect" href="https://script.google.com" crossorigin>\n<link rel="preconnect" href="https://script.googleusercontent.com" crossorigin>\n' +
  hosts.map(u => '<link rel="preconnect" href="' + u + '" crossorigin>').join('\n') + '\n' +
  '<script>window.SIMRAPAT_API_URL=' + JSON.stringify(apiUrl) + ';</script>\n' +
  '';
html = html.replace(/<head[^>]*>/i, (m) => m + '\n' + kepala);
html = html.replace('@@CSS@@', '<link rel="stylesheet" href="' + nmCss + '">');   // tetap SESUDAH css CDN agar urutan penimpaan sama seperti semula
html = html.replace(/\n\s*\n(\s*\n)+/g, '\n');
html = html.replace(/<\/body>/i, '<script defer src="' + nmJs + '"></script>\n</body>');

// --- tulis: aplikasi di docs/app/ ---
const APPDIR = path.join(OUT, 'app');
fs.rmSync(OUT, { recursive: true, force: true }); fs.mkdirSync(APPDIR, { recursive: true });
fs.writeFileSync(path.join(APPDIR, 'index.html'), html);
fs.writeFileSync(path.join(APPDIR, nmJs), jsMin);
fs.writeFileSync(path.join(APPDIR, nmCss), cssMin);
const aset = path.join(SRC, 'assets');
if (fs.existsSync(aset)) fs.cpSync(aset, path.join(APPDIR, 'assets'), { recursive: true });

// --- landing page di docs/index.html (satu berkas, CSS & JS ditanam agar tampil instan) ---
const sinkron = require('child_process').spawnSync(process.execPath, [path.join(__dirname, 'scripts', 'sinkron.js'), '--periksa'], { encoding: 'utf8' });
if (sinkron.status !== 0) gagal((sinkron.stderr || sinkron.stdout || 'Isi bawaan landing tidak sinkron').trim());
const LD = path.join(SRC, 'landing');
const bacaL = (n) => fs.readFileSync(path.join(LD, n), 'utf8');
const defJson = JSON.stringify(JSON.parse(bacaL('default.json')));
const boot = bacaL('boot.js').replace('/*@DEFAULT*/', () => defJson).replace('/*@API*/', () => JSON.stringify(apiUrl)).replace('/*@ASET*/', () => JSON.stringify([nmJs, nmCss]));
try { new Function(bacaL('landing.js')); new Function(boot); } catch (e) { gagal('Sintaks landing: ' + e.message); }
const lJs = esbuild.transformSync(bacaL('landing.js'), { minify: true, target: 'es2019' }).code;
const lBoot = esbuild.transformSync(boot, { minify: true, target: 'es2019' }).code;
const lCss = esbuild.transformSync(bacaL('landing.css'), { loader: 'css', minify: true }).code;
const judulL = (cfg.judul || 'SIMRAPAT');
let landing = bacaL('index.html').replace('/*@BOOT*/', () => lBoot.replace(/<\/script/gi, '<\\/script')).replace('/*@CSS*/', () => lCss).replace('/*@JS*/', () => lJs.replace(/<\/script/gi, '<\\/script')).replace(/<title>[^<]*<\/title>/, '<title>' + judulL + '</title>');
fs.writeFileSync(path.join(OUT, 'index.html'), landing);
const dasar = String(cfg.basePath || '/').replace(/[^A-Za-z0-9\-_./]/g, '');
fs.writeFileSync(path.join(OUT, '404.html'), '<!DOCTYPE html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Halaman tidak ditemukan</title><style>body{font-family:system-ui,sans-serif;display:grid;place-items:center;min-height:100vh;margin:0;background:#f5f8ff;color:#0e1a33;text-align:center}a{display:inline-block;margin-top:1rem;padding:.7rem 1.4rem;border-radius:99px;background:#0a56c4;color:#fff;text-decoration:none;font-weight:700}</style></head><body><div><h1>404</h1><p>Halaman tidak ditemukan.</p><a href="' + dasar + '">Ke beranda</a></div></body></html>');
fs.writeFileSync(path.join(OUT, '.nojekyll'), '');
if (cfg.domain) fs.writeFileSync(path.join(OUT, 'CNAME'), String(cfg.domain).trim() + '\n');
const kb = (n) => (n / 1024).toFixed(0) + ' KB';
console.log('Build selesai -> docs/\n  index.html (landing) ' + kb(Buffer.byteLength(landing)) + '\n  app/index.html ' + kb(Buffer.byteLength(html)) + '\n  app/' + nmJs + ' ' + kb(jsMin.length) + ' (asli ' + kb(js.join('').length) + ')\n  app/' + nmCss + ' ' + kb(cssMin.length) + '\n  API: ' + apiUrl.replace(/\/s\/([^/]{6})[^/]*/, '/s/$1…'));
