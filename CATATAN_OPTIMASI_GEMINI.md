# Laporan Optimasi Sistem & Jaringan
**Tanggal:** Rabu, 10 Juni 2026
**User:** Pujitsu
**Sistem:** Windows 10 (PUJITSU)

## 1. Diagnosa Awal
- **Masalah:** Koneksi sangat lambat (Latensi rata-rata 1321ms) dan penggunaan data latar belakang tinggi.
- **Temuan:**
    - Wi-Fi menggunakan enkripsi **TKIP** (Bottleneck maksimal 54 Mbps).
    - Proses **net_updater64.exe** (FormatFactory/BrightData) menyedot data secara masif sebagai proxy.
    - **OfficeClickToRun** dan **Chrome** menggunakan RAM/CPU tinggi.

## 2. Tindakan yang Telah Dilakukan

### A. Perbaikan Jaringan & Pembersihan Malware/Bloatware
- **Penghapusan net_updater64.exe:**
    - Menghentikan paksa proses `net_updater64.exe` (PID 4476).
    - Menghapus layanan: `luminati_net_updater_win_formatfactory_pcfreetime_com`.
    - Menghapus file di: `C:\Program Files\FormatFactory\net_updater64.exe`.
    - Menghapus folder data: `C:\ProgramData\BrightData`.
- **Reset Protokol:**
    - Melakukan `ipconfig /flushdns`.
    - Reset TCP/IP dan Winsock menggunakan `netsh int ip reset` dan `netsh winsock reset`.

### B. Optimasi Performa & Bandwidth
- **Windows Update:**
    - Menghentikan dan menonaktifkan layanan `wuauserv` dan `bits`.
    - Menambahkan Registry Key: `HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU` -> `NoAutoUpdate = 1`.
- **Microsoft Office Update:**
    - Menghentikan dan menonaktifkan layanan `ClickToRunSvc`.
- **TCP Auto-Tuning:**
    - Mengatur `autotuninglevel=normal` untuk memastikan Windows menggunakan jendela penerimaan data yang optimal.

## 3. Catatan Penting untuk Kedepannya
- **Wi-Fi:** Sangat disarankan untuk mengubah pengaturan Router dari **WPA2-TKIP** ke **WPA2-AES** untuk membuka limitasi kecepatan 54Mbps.
- **Risiko:** Karena Windows Update dinonaktifkan, patch keamanan tidak akan masuk otomatis. Jika ingin update manual, layanan `wuauserv` harus diaktifkan kembali (`StartupType: Manual`).
- **Office:** Jika aplikasi Word/Excel gagal dibuka karena masalah lisensi, aktifkan kembali layanan `ClickToRunSvc`.

---
*Dokumentasi ini dibuat secara otomatis oleh Gemini CLI.*
