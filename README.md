# Family Hub

Aplikasi keluarga berbasis web (GitHub Pages) dengan sinkronisasi real-time ke Google Sheets melalui Google Apps Script (`Code.gs`).

## Fitur Tersinkronisasi Real-Time

Seluruh tab otomatis sinkron antar perangkat setiap **10 detik** (serta saat tab dibuka kembali atau koneksi pulih):

1. **Cashflow** (`Cashflow`):
   `Penulis | Tanggal | Pemasukan / Pengeluaran | Keterangan / Sumber | Debet | Kredit | Nominal`
2. **Tasks** (`Tasks`):
   `ID | Tugas | Status | Batas Waktu | Ditugaskan | Pengulangan | Dibuat Oleh | Diselesaikan Oleh | Diperbarui`
3. **Ibadah** (`Ibadah`):
   `Tanggal | Anggota | Subuh | Dzuhur | Ashar | Maghrib | Isya | Diperbarui`
4. **Targets** (`Targets`):
   `ID | Nama Target | Target Bintang | Bintang Saat Ini | Hadiah | Gambar Hadiah | Dibuat Oleh | Diperbarui`
   *(Hanya admin `Fiky` / `Tata` yang dapat membuat, memberi bintang, atau menghapus target. Gambar hadiah dikompres otomatis agar muat di sel Google Sheets.)*
5. **Users** (`Users`):
   `Nama | Peran | Terakhir Aktif`
   *(Setiap anggota yang masuk otomatis muncul di daftar pilih akun dan dropdown Assignee tugas.)*

## Cara Update `Code.gs` di Google Apps Script

1. Buka Google Spreadsheet **Family Hub**, lalu masuk ke **Extensions > Apps Script**.
2. Ganti seluruh isi file `Code.gs` dengan isi [`Code.gs`](./Code.gs) dari repositori ini, lalu klik **Save** (`Ctrl+S`).
3. Klik **Deploy > Manage deployments** > ikon pensil (**Edit**) pada deployment aktif.
4. Pada bagian **Version**, pilih **New version**, lalu klik **Deploy**.
   URL Web App (`.../exec`) tetap sama sehingga GitHub Pages langsung terhubung tanpa perlu mengganti URL.
5. (Opsional) Jika memiliki catatan lama yang tersimpan lokal di browser sebelum sinkronisasi diaktifkan, buka tombol **Sheets** di aplikasi lalu klik **Upload / Sinkronkan Semua Data Lokal ke Sheet**.

> **Catatan Token Keamanan:** Secara default token menggunakan nilai `FiTaFamilyHub` (sama di `index.html` dan `Code.gs`). Anda juga dapat mengatur token di Apps Script melalui **Project Settings > Script Properties** dengan key `API_TOKEN`.
