# Generator Rekap Piket Pamulang — Web App

Aplikasi web untuk membuat rekap bulanan dari satu atau beberapa workbook Excel (.xlsx). Tampilan menyesuaikan HP/tablet/PC.

## Fitur
- Pilih bulan dan tahun.
- Membaca seluruh sheet pada semua file piket yang diunggah; tanggal yang tersebar pada dua sheet tetap dicari.
- Kategori status: SAKIT, CUTI, CUTI HAID, TRAINING, KULIAH, ASMIOTA.
- Menghapus duplikasi kejadian yang sama dan menandai konflik status.
- Hasil Excel: `Rekap Bulanan`, `Log Kejadian`, `Validasi`.
- Skema cuti opsional: menambahkan sheet `Rencana Cuti` dengan menyalin nilai mentah bulan terpilih. Nilai tersebut tidak dianggap sebagai cuti yang sudah diambil.
- File sumber diproses sementara selama pembuatan laporan; aplikasi tidak membuat arsip permanen file yang diunggah.

## Jalankan di komputer untuk uji coba

1. Instal Python 3.10 atau lebih baru.
2. Buka terminal/CMD di folder aplikasi.
3. Jalankan:

   ```bash
   python -m pip install -r requirements.txt
   streamlit run app.py
   ```

4. Browser akan membuka alamat lokal. Untuk menghentikan aplikasi, tekan `Ctrl+C` pada terminal.

## Deploy online dengan akses PRIVATE

Akses private dikelola oleh Streamlit Community Cloud, bukan dengan password bersama di dalam aplikasi.

1. Buat akun GitHub dan akun Streamlit Community Cloud di https://share.streamlit.io/.
2. Buat **repository GitHub PRIVATE**. Jangan unggah file Excel berisi data personel ke repository.
3. Unggah hanya file aplikasi: `app.py`, `generator_rekap_universal.py`, `requirements.txt`, `README.md`, `.gitignore`, dan folder `.streamlit`.
4. Di Streamlit Community Cloud pilih **Create app**, pilih repository private tadi, branch utama, dan file `app.py`.
5. Setelah aplikasi terbit, buka pengaturan **Sharing** dan pastikan pilihan akses adalah **Only specific people can view this app**.
6. Dari tombol **Share**, undang alamat email pengguna yang boleh membuka aplikasi. Mereka harus masuk dengan akun Google atau tautan masuk sekali pakai melalui email.
7. Jangan mengubah repository menjadi public. Jangan menaruh workbook sumber, password, token, atau data pribadi di GitHub.

Catatan: Community Cloud membatasi jumlah private app per akun/workspace (lihat ketentuan terbaru Streamlit). Private app hanya dapat dibuka oleh developer dan viewer yang diundang. Viewer tidak dapat mengundang orang lain.

## Perilaku dan batasan data

- Mode hari default mengikuti aturan generator lama: Selasa–Sabtu. Pilihan `Semua hari` juga tersedia. Pastikan aturan hari ini sesuai kebijakan rekap sebelum laporan dipakai.
- Format tanggal yang dapat dikenali mengikuti format tanggal Excel atau teks Indonesia seperti `Senin, 26 Nov 2026`.
- Sheet `Rencana Cuti` menyalin isi skema cuti apa adanya; tidak otomatis menghitung pemakaian/sisa cuti dan tidak menyamakan rencana dengan cuti aktual.
- Selalu periksa sheet `Validasi` dan cocokkan hasil dengan file sumber, terutama jika template Excel berubah.
