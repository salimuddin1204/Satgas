# SATGAS UNIGHA: Sistem Absensi Terpadu Petugas

## 1. Google Apps Script
1. Buka spreadsheet database > Extensions > Apps Script.
2. Ganti isi `Code.gs` dengan `apps-script/Code.gs`.
3. Jalankan `setupDatabase` sekali, lalu setujui izinnya.
4. Deploy > New deployment > Web app. Execute as: **Me**. Who has access: **Anyone**.
5. Salin URL yang berakhiran `/exec`.
6. **Ganti semua password `123`** di sheet Users.

Jika `Code.gs` diubah: Deploy > Manage deployments > Edit > Version: New version.

## 2. GitHub
Buat repository **Private**, lalu Add file > Upload files. Unggah seluruh isi folder ini
(bukan file ZIP-nya). `index.html` harus berada di akar repository, dan folder `api` ikut terunggah.

## 3. Vercel
1. Add New > Project > pilih repository. Framework Preset: **Other**. Build command dikosongkan.
2. Environment Variables: `APPS_SCRIPT_URL` = URL `/exec`.
3. Deploy. Jika variabel diisi setelah deploy, lakukan **Redeploy**.

## Uji
Buka `https://nama-proyek.vercel.app/api`. Hasilnya harus `{"siap":true}`.
Di HP: menu browser > Tambahkan ke layar utama.
