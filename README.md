# ProposalKu 📄

**ProposalKu** adalah aplikasi web berbasis **Python dan Streamlit** untuk menyusun proposal secara praktis melalui formulir dan template. Pengguna mengisi parameter, menyusun isi setiap bagian, memasukkan anggaran, melihat preview, lalu mengunduh dokumen dalam format Microsoft Word.

> ProposalKu dirancang tanpa AI: tidak menggunakan AI, LLM, chatbot, maupun API eksternal.

## ✨ Fitur

- **Template proposal** untuk berbagai kebutuhan:
  - Proposal Kegiatan
  - Proposal Usaha
  - Proposal Sponsorship
  - Proposal Penelitian
  - Proposal Pengajuan Dana
  - Proposal Pendidikan
  - Proposal Organisasi
  - Proposal Umum
- Formulir identitas proposal, penyusun, instansi, dan tanggal.
- Editor isi untuk setiap bagian proposal.
- **Kalkulator anggaran otomatis** berdasarkan volume dan harga satuan.
- Preview proposal sebelum diekspor.
- Simpan dan hapus draft menggunakan SQLite.
- Unduh proposal sebagai **Microsoft Word (.docx)**.
- Ekspor backup draft ke JSON.
- Tampilan responsif yang dapat digunakan melalui browser desktop maupun ponsel.

## 🧰 Teknologi

| Teknologi | Kegunaan |
|---|---|
| Python | Bahasa pemrograman |
| Streamlit | Antarmuka web |
| python-docx | Membuat dokumen Word |
| SQLite | Penyimpanan draft lokal |

## 🚀 Menjalankan di komputer

### Persyaratan
- Python 3.11 atau lebih baru
- Git (opsional, untuk clone repository)

### Instalasi

Clone repository:

```bash
git clone https://github.com/elsyarif2021/proposalku.git
cd proposalku
```

Buat dan aktifkan virtual environment.

**Windows:**

```bash
python -m venv .venv
.venv\\Scripts\\activate
```

**Linux / macOS:**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

Install dependensi dan jalankan aplikasi:

```bash
pip install -r requirements.txt
streamlit run app.py
```

Buka alamat lokal yang ditampilkan oleh Streamlit, biasanya:

```
http://localhost:8501
```

## ☁️ Deploy ke Streamlit Community Cloud

1. Buka [Streamlit Community Cloud](https://share.streamlit.io/).
2. Login dan hubungkan akun GitHub.
3. Pilih repository **elsyarif2021/proposalku**.
4. Pilih branch **main**.
5. Atur file utama menjadi **app.py**.
6. Klik **Deploy**.

Streamlit akan menginstal paket dari `requirements.txt` secara otomatis.

## 💾 Penyimpanan dan backup

Draft disimpan dalam database SQLite bernama `proposalku.db` di direktori aplikasi.

Perlu diperhatikan: penyimpanan lokal pada layanan hosting tertentu, termasuk lingkungan cloud gratis, dapat bersifat sementara atau ter-reset saat aplikasi di-redeploy. Untuk menjaga dokumen penting:

- Unduh file Word setelah proposal selesai.
- Gunakan fitur backup JSON untuk menyimpan data draft.
- Jangan jadikan database lokal pada hosting sebagai satu-satunya arsip permanen.

## 📁 Struktur repository

```
proposalku/
├── app.py
├── requirements.txt
├── README.md
└── .gitignore
```

## 🔒 Privasi dan keamanan

- Aplikasi tidak membutuhkan API key AI.
- Jangan menyimpan password, token, atau kredensial pribadi di source code.
- File database lokal dan konfigurasi rahasia dikecualikan melalui `.gitignore`.

## 🗺️ Pengembangan berikutnya

ProposalKu dapat dikembangkan dengan fitur tambahan seperti template yang dapat dikustomisasi, logo dan kop surat, impor draft JSON, pengaturan format dokumen, serta database persisten untuk deployment cloud.

## 📜 Lisensi

Lisensi belum ditentukan. Hubungi pemilik repository sebelum menggunakan atau mendistribusikan ulang kode untuk keperluan di luar penggunaan pribadi.

---

**ProposalKu — Buat Proposal Profesional, Cepat, Praktis, Tanpa AI.**
