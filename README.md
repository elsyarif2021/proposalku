# ProposalKu

Generator proposal berbasis Python dan Streamlit. Pengguna mengisi formulir dan template, menghitung anggaran, menyimpan draft lokal, lalu mengekspor dokumen Microsoft Word (.docx).

## Prinsip
- Tanpa AI, LLM, chatbot, atau API eksternal.
- Menggunakan template statis yang dapat dikembangkan.
- Draft tersimpan di SQLite lokal.
- Ekspor Word menggunakan python-docx.

## Menjalankan lokal
Python 3.11 atau lebih baru disarankan.

```bash
python -m venv .venv
# Windows:
.venv\\Scripts\\activate
# Linux/macOS:
source .venv/bin/activate

pip install -r requirements.txt
streamlit run app.py
```

## Deploy ke Streamlit Community Cloud
1. Hubungkan repository GitHub ini ke Streamlit Community Cloud.
2. Pilih branch `main` dan file `app.py`.
3. Deploy.

## Catatan penyimpanan
Database `proposalku.db` dibuat otomatis di folder aplikasi. Sistem file pada layanan hosting dapat bersifat sementara; unduh backup JSON secara berkala dan jangan mengandalkan penyimpanan lokal sebagai arsip permanen.

## Struktur
- `app.py` — antarmuka, template, penyimpanan draft, dan generator DOCX.
- `requirements.txt` — dependensi Python.
- `.gitignore` — mengecualikan file lokal dan rahasia.
