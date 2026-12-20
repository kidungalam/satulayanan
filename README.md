# SIMRAPAT di GitHub Pages

```
Alamat setelah terbit:   https://<akun>.github.io/<repo>/        -> halaman depan (landing)
                         https://<akun>.github.io/<repo>/app/    -> aplikasi (login)

frontend/    sumber tampilan (Index.html, Js*.html, View*.html, Css.html, Modals.html)  <- edit di sini
backend/     code.gs, LaporanForm.html, appsscript.json                                  <- server (Apps Script)
build.js     merakit frontend/ menjadi docs/ (situs statis)
docs/        hasil build (dibuat otomatis, tidak perlu di-commit)
config.json  URL Web App (apiUrl)
scripts/     stage-gas.js (menyiapkan berkas untuk clasp push), sinkron.js (isi bawaan landing -> code.gs)
.github/workflows/pages.yml   build + terbit otomatis ke GitHub Pages setiap push ke main
```

## A. Sekali saja

1. **Ambil `appsscript.json`** dari Apps Script (Project Settings > centang *Show "appsscript.json"*), salin isinya ke `backend/appsscript.json`.
2. **Deploy Web App** (setelah `code.gs` Tahap 2 terpasang): Deploy > Manage deployments > *Execute as: Me*, *Who has access: Anyone*. Catat URL `/exec`.
3. Isi `config.json` > `apiUrl` dengan URL tersebut.
4. Pasang alat: Node.js 20+, lalu `npm i -g @google/clasp`, `clasp login`.
5. `cp .clasp.json.contoh .clasp.json` lalu isi `scriptId`. (Script ID bukan kata sandi, tetapi jangan membagikan akses edit ke script.)
6. `npm install`

## B. Uji lokal

```
npm run build
npm run serve        # buka http://localhost:3000
```

## C. Terbitkan

```
git init && git add . && git commit -m "versi awal"
git branch -M main
git remote add origin https://github.com/<akun>/<repo>.git
git push -u origin main
```
Lalu di GitHub: **Settings > Pages > Build and deployment > Source = GitHub Actions**.
Setelah workflow *Terbitkan ke GitHub Pages* hijau (1-2 menit), situs ada di `https://<akun>.github.io/<repo>/`.

(Opsional) URL Web App bisa disimpan di *Settings > Secrets and variables > Actions > Variables* dengan nama `APP_API_URL` sehingga tidak perlu ada di `config.json`.

## D. Update harian

| Yang berubah | Perintah |
|---|---|
| Tampilan (`frontend/`) | `git add . && git commit -m "pesan" && git push` (terbit otomatis) |
| Server (`backend/code.gs`) | `npm run push:gas` lalu `clasp deploy -i <DEPLOYMENT_ID> -d "pesan"` |

Pakai `-i <DEPLOYMENT_ID>` agar URL Web App tidak berubah.
Urutan aman bila keduanya berubah: server dulu, tampilan sesudahnya.

## E. Kembali ke versi sebelumnya

- Tampilan: `git revert <commit>` lalu `git push`.
- Server: Apps Script > Deploy > Manage deployments > pilih versi lama.

## Catatan
- Aplikasi di Apps Script tetap bisa dipakai sebagai cadangan (`npm run push:gas` ikut mengirim `frontend/*.html`).
- Tautan lama yang mengarah ke Apps Script (form laporan `?lap=`, verifikasi `?v=`) tetap dilayani Apps Script.
- Jangan commit `.clasprc.json` (kredensial login Google).

## Halaman depan (landing page)

- Sumber: `frontend/landing/` (`index.html`, `landing.css`, `landing.js`, `default.json`). `build.js` menanamnya jadi satu berkas `docs/index.html`.
- **Isi dikelola dari aplikasi**: Pengaturan > Tampilan Aplikasi > *Halaman Depan (Landing Page)*. Nama aplikasi, tagline, logo, dan status pendaftaran mengikuti pengaturan Login. Ada tombol **Pratinjau** (komputer/tablet/HP, terang/gelap) yang langsung mengikuti isian sebelum disimpan.
- Kolom yang dikosongkan memakai teks bawaan di `frontend/landing/default.json`.
  Setelah mengubah `default.json`, jalankan **`npm run sinkron`** agar `backend/code.gs` ikut diperbarui (build akan gagal bila lupa), lalu `npm run push:gas`.
- Pengaturan *Halaman Depan = Nonaktif* membuat alamat utama langsung mengarah ke `/app/`.
- `config.json`: `basePath` (mis. `/simrapat/` bila tanpa domain sendiri, `/` bila memakai domain sendiri) dipakai halaman 404; `domain` (opsional) membuat berkas `CNAME` untuk domain sendiri.
- Tautan **Buat Akun** di landing membuka `app/#daftar` (langsung ke formulir pendaftaran).
