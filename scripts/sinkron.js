// Menyalin frontend/landing/default.json ke blok LANDING_DEFAULT_ di backend/code.gs (sumber tunggal isi bawaan landing).
// Pemakaian: node scripts/sinkron.js          (menulis)    |   node scripts/sinkron.js --periksa   (hanya memeriksa)
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..'), f = path.join(root, 'backend', 'code.gs');
const def = JSON.parse(fs.readFileSync(path.join(root, 'frontend', 'landing', 'default.json'), 'utf8'));
const baru = '// <LANDING_DEFAULT>\nconst LANDING_DEFAULT_ = ' + JSON.stringify(def, null, 2) + ';\n// </LANDING_DEFAULT>';
const src = fs.readFileSync(f, 'utf8');
const re = /\/\/ <LANDING_DEFAULT>[\s\S]*?\/\/ <\/LANDING_DEFAULT>/;
if (!re.test(src)) { console.error('Penanda <LANDING_DEFAULT> tidak ditemukan di backend/code.gs'); process.exit(1); }
if (process.argv.includes('--periksa')) { if (src.match(re)[0] !== baru) { console.error('backend/code.gs tidak sinkron dengan frontend/landing/default.json. Jalankan: npm run sinkron'); process.exit(1); } console.log('Isi bawaan landing sinkron.'); process.exit(0); }
fs.writeFileSync(f, src.replace(re, () => baru)); console.log('Blok LANDING_DEFAULT_ diperbarui.');
