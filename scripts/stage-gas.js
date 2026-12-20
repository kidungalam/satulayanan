// Menyiapkan folder .gas-stage/ yang berisi semua yang harus dikirim ke Apps Script oleh "clasp push":
//   code.gs, LaporanForm.html, appsscript.json (backend/) + seluruh frontend/*.html (agar aplikasi lama tetap bisa jalan sebagai cadangan).
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..'), stage = path.join(root, '.gas-stage');
fs.rmSync(stage, { recursive: true, force: true }); fs.mkdirSync(stage, { recursive: true });
for (const f of fs.readdirSync(path.join(root, 'frontend'))) if (f.endsWith('.html')) fs.copyFileSync(path.join(root, 'frontend', f), path.join(stage, f));
for (const f of fs.readdirSync(path.join(root, 'backend'))) fs.copyFileSync(path.join(root, 'backend', f), path.join(stage, f));
if (!fs.existsSync(path.join(stage, 'appsscript.json'))) { console.error('backend/appsscript.json belum ada. Ambil dari Apps Script: Project Settings > "Show appsscript.json" lalu salin ke backend/.'); process.exit(1); }
console.log('Siap di .gas-stage/: ' + fs.readdirSync(stage).length + ' file');
