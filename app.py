import io, json, sqlite3
from datetime import datetime
from pathlib import Path

import streamlit as st
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT

APP_DIR = Path(__file__).parent
DB_PATH = APP_DIR / "proposalku.db"

TEMPLATES = {
    "Proposal Kegiatan": ["Latar Belakang", "Tujuan", "Nama dan Tema Kegiatan", "Waktu dan Tempat", "Sasaran Peserta", "Susunan Panitia", "Rencana Pelaksanaan", "Penutup"],
    "Proposal Usaha": ["Ringkasan Usaha", "Latar Belakang", "Produk atau Jasa", "Analisis Pasar", "Strategi Pemasaran", "Rencana Operasional", "Proyeksi Keuangan", "Penutup"],
    "Proposal Sponsorship": ["Latar Belakang", "Profil Kegiatan", "Tujuan", "Target Audiens", "Paket Sponsorship", "Benefit Sponsor", "Rencana Publikasi", "Penutup"],
    "Proposal Penelitian": ["Pendahuluan", "Rumusan Masalah", "Tujuan Penelitian", "Manfaat Penelitian", "Tinjauan Pustaka", "Metode Penelitian", "Jadwal Penelitian", "Penutup"],
    "Proposal Pengajuan Dana": ["Latar Belakang", "Maksud dan Tujuan", "Profil Pengajuan", "Rencana Kegiatan", "Rincian Anggaran", "Jadwal Pelaksanaan", "Manfaat dan Dampak", "Penutup"],
    "Proposal Pendidikan": ["Pendahuluan", "Dasar Pemikiran", "Tujuan", "Sasaran", "Program", "Jadwal", "Anggaran", "Penutup"],
    "Proposal Organisasi": ["Pendahuluan", "Landasan Kegiatan", "Tujuan", "Bentuk Kegiatan", "Pelaksana", "Jadwal", "Anggaran", "Penutup"],
    "Proposal Umum": ["Pendahuluan", "Latar Belakang", "Maksud dan Tujuan", "Gambaran Proposal", "Rencana Pelaksanaan", "Sasaran dan Manfaat", "Anggaran", "Penutup"],
}



BUDGET_PRESETS = {
    "Proposal Kegiatan": ["Konsumsi peserta", "Konsumsi panitia", "Perlengkapan kegiatan", "ATK dan dokumentasi", "Transportasi", "Publikasi", "Kebersihan dan keamanan", "Dana cadangan"],
    "Proposal Usaha": ["Bahan baku / stok awal", "Peralatan usaha", "Kemasan", "Sewa tempat", "Promosi dan pemasaran", "Transportasi / pengiriman", "Operasional", "Dana cadangan"],
    "Proposal Sponsorship": ["Produksi acara", "Perlengkapan dan dekorasi", "Publikasi dan media", "Konsumsi", "Dokumentasi", "Transportasi", "Administrasi", "Dana cadangan"],
    "Proposal Penelitian": ["Alat dan bahan penelitian", "Pengumpulan data", "Transportasi lapangan", "Instrumen penelitian", "Pengolahan data", "Referensi dan literatur", "Penyusunan laporan", "Dana cadangan"],
    "Proposal Pengajuan Dana": ["Kebutuhan utama program", "Perlengkapan", "Konsumsi", "Transportasi", "Publikasi", "Administrasi", "Pelaksanaan", "Dana cadangan"],
    "Proposal Pendidikan": ["Bahan pembelajaran", "Perlengkapan pendidikan", "Narasumber / pelatih", "Konsumsi", "Transportasi", "Media dan publikasi", "Administrasi", "Dana cadangan"],
    "Proposal Organisasi": ["Perlengkapan organisasi", "Konsumsi", "Transportasi", "Publikasi", "Sewa tempat", "Dokumentasi", "Administrasi", "Dana cadangan"],
    "Proposal Umum": ["Kebutuhan utama", "Perlengkapan", "Konsumsi", "Transportasi", "Publikasi", "Operasional", "Administrasi", "Dana cadangan"],
}

def generate_section_text(category, title, heading, index):
    """Menyusun draf awal dari pola teks lokal, tanpa AI/API."""
    subject = title.strip() or "kegiatan/program yang diusulkan"
    subject = subject[0].lower() + subject[1:] if subject else subject
    patterns = {
        "Latar Belakang": f"{subject.capitalize()} merupakan gagasan yang disusun sebagai respons terhadap kebutuhan dan peluang yang ada. Proposal ini menjadi dasar perencanaan agar pelaksanaan berjalan terarah, terukur, dan memberikan manfaat nyata bagi pihak terkait.",
        "Pendahuluan": f"Dokumen ini disusun untuk menguraikan rencana {subject} secara sistematis, mulai dari dasar pemikiran, tujuan, pelaksanaan, hingga kebutuhan pendukung.",
        "Tujuan": f"Tujuan utama {subject} adalah mencapai hasil yang telah direncanakan secara efektif. Tujuan khusus akan disesuaikan dengan kebutuhan, sasaran, dan indikator keberhasilan program.",
        "Maksud dan Tujuan": f"Pengajuan {subject} dimaksudkan sebagai landasan pelaksanaan dan koordinasi. Tujuannya adalah memastikan kegiatan atau program berjalan sesuai rencana serta menghasilkan manfaat yang dapat dievaluasi.",
        "Nama dan Tema Kegiatan": f"Nama kegiatan: {title or '................................'}. Tema kegiatan ditetapkan selaras dengan tujuan dan karakter kegiatan, yaitu {subject}.",
        "Waktu dan Tempat": "Pelaksanaan direncanakan pada tanggal dan waktu yang akan ditetapkan, bertempat di lokasi yang sesuai dengan kebutuhan kegiatan. Jadwal final akan dikonfirmasi oleh penyelenggara.",
        "Sasaran Peserta": f"Sasaran {subject} adalah kelompok atau pihak yang relevan dengan tujuan program. Jumlah, kriteria peserta, dan mekanisme keikutsertaan ditentukan oleh panitia atau pengelola.",
        "Susunan Panitia": "Susunan panitia disiapkan berdasarkan kebutuhan pelaksanaan, meliputi penanggung jawab, ketua, sekretaris, bendahara, dan seksi-seksi terkait. Nama personel serta tugas masing-masing akan dilengkapi sebelum kegiatan.",
        "Rencana Pelaksanaan": f"Pelaksanaan {subject} dilakukan melalui tahap persiapan, koordinasi, pelaksanaan inti, dan evaluasi. Setiap tahap dilengkapi penanggung jawab serta jadwal agar kegiatan berjalan tertib.",
        "Penutup": f"Demikian proposal {subject} disusun sebagai bahan pertimbangan dan acuan pelaksanaan. Dukungan serta kerja sama dari pihak terkait sangat diharapkan agar rencana ini dapat terlaksana dengan baik.",
        "Ringkasan Usaha": f"Proposal usaha ini memaparkan rencana {subject}, termasuk gambaran produk atau layanan, target pasar, operasional, dan perkiraan kebutuhan sumber daya.",
        "Produk atau Jasa": f"Produk atau jasa yang direncanakan dalam {subject} akan dikembangkan dengan memperhatikan kualitas, kebutuhan konsumen, nilai manfaat, dan daya saing.",
        "Analisis Pasar": "Analisis pasar mencakup identifikasi calon pelanggan, kebutuhan konsumen, kondisi pesaing, peluang, serta risiko. Data lapangan perlu ditambahkan untuk memperkuat kelayakan usaha.",
        "Strategi Pemasaran": f"Pemasaran {subject} direncanakan melalui promosi yang sesuai dengan target konsumen, pemanfaatan kanal digital maupun langsung, serta evaluasi efektivitas penjualan.",
        "Rencana Operasional": "Operasional meliputi proses kerja, sumber daya, peralatan, lokasi, jadwal, dan pembagian tanggung jawab. Rincian teknis disesuaikan dengan skala kegiatan atau usaha.",
        "Proyeksi Keuangan": "Proyeksi keuangan memuat estimasi modal awal, biaya operasional, pendapatan, arus kas, dan perkiraan titik impas. Angka harus disesuaikan dengan hasil perhitungan aktual.",
        "Profil Kegiatan": f"{subject.capitalize()} merupakan kegiatan yang dirancang dengan identitas, latar, dan rangkaian program yang akan dijelaskan lebih lanjut pada dokumen ini.",
        "Target Audiens": f"Audiens utama {subject} adalah kelompok yang memiliki keterkaitan dengan tema dan tujuan kegiatan. Profil serta estimasi jumlah audiens akan ditentukan berdasarkan data penyelenggara.",
        "Paket Sponsorship": "Paket sponsorship dapat disusun dalam beberapa tingkatan dengan nilai kontribusi dan fasilitas promosi yang jelas. Besaran paket akan disesuaikan dengan kebutuhan dan kesepakatan.",
        "Benefit Sponsor": "Manfaat bagi sponsor dapat berupa pencantuman logo, penyebutan nama, ruang promosi, publikasi media, atau bentuk apresiasi lain sesuai paket dan kesepakatan.",
        "Rencana Publikasi": f"Publikasi {subject} direncanakan melalui media informasi yang relevan sebelum, selama, dan setelah kegiatan, dengan memperhatikan jadwal serta identitas sponsor.",
        "Rumusan Masalah": f"Rumusan masalah dalam kajian {subject} disusun untuk mengidentifikasi persoalan utama, faktor yang memengaruhi, dan pertanyaan yang akan dijawab melalui penelitian.",
        "Tujuan Penelitian": f"Penelitian mengenai {subject} bertujuan memperoleh pemahaman yang sistematis berdasarkan data dan metode yang dapat dipertanggungjawabkan.",
        "Manfaat Penelitian": "Hasil penelitian diharapkan memberikan manfaat teoretis bagi pengembangan pengetahuan dan manfaat praktis bagi pihak yang berkaitan dengan topik penelitian.",
        "Tinjauan Pustaka": f"Tinjauan pustaka {subject} memuat teori, konsep, serta hasil penelitian terdahulu yang relevan. Sumber ilmiah yang valid perlu dicantumkan dan disitasi.",
        "Metode Penelitian": "Metode penelitian menjelaskan pendekatan, subjek atau objek, teknik pengumpulan data, instrumen, serta cara analisis yang digunakan untuk menjawab rumusan masalah.",
        "Jadwal Penelitian": "Jadwal penelitian disusun dalam tahapan persiapan, pengumpulan data, analisis, penyusunan laporan, dan revisi, dengan tanggal yang disesuaikan dengan kalender penelitian.",
        "Manfaat dan Dampak": f"Pelaksanaan {subject} diharapkan memberi manfaat kepada sasaran dan menghasilkan dampak positif yang dapat diamati serta dievaluasi.",
        "Rincian Anggaran": "Rincian anggaran disusun berdasarkan kebutuhan yang relevan, volume, harga satuan, dan jumlah biaya. Setiap pengeluaran harus memiliki dasar perhitungan yang jelas.",
        "Anggaran": "Anggaran mencakup kebutuhan utama dan pendukung pelaksanaan. Rincian biaya, sumber dana, serta total anggaran disesuaikan dengan perhitungan pada tabel anggaran.",
        "Jadwal": "Jadwal kegiatan mencantumkan tahapan, waktu pelaksanaan, dan penanggung jawab agar proses berjalan sesuai target.",
        "Sasaran": f"Sasaran program {subject} ditetapkan secara jelas berdasarkan kebutuhan dan karakteristik penerima manfaat.",
        "Program": f"Program {subject} dirancang dalam kegiatan-kegiatan terukur yang mendukung pencapaian tujuan, dilengkapi waktu, pelaksana, dan indikator hasil.",
        "Dasar Pemikiran": f"Dasar pemikiran penyusunan {subject} berangkat dari kebutuhan untuk merencanakan program secara terstruktur, efisien, dan sesuai tujuan organisasi.",
        "Landasan Kegiatan": "Landasan kegiatan mengacu pada kebutuhan, kebijakan, hasil musyawarah, atau ketentuan organisasi yang relevan. Dasar resmi dapat ditambahkan sesuai konteks.",
        "Bentuk Kegiatan": f"Bentuk kegiatan {subject} disesuaikan dengan tujuan, sasaran, sumber daya, dan kondisi pelaksanaan.",
        "Pelaksana": "Pelaksana program ditetapkan oleh pihak yang berwenang dengan pembagian tugas, koordinasi, dan tanggung jawab yang jelas.",
        "Gambaran Proposal": f"Proposal ini menjelaskan rencana {subject}, ruang lingkup, pihak yang terlibat, kebutuhan sumber daya, serta hasil yang diharapkan.",
    }
    return patterns.get(heading, f"Bagian {heading.lower()} menjelaskan hal-hal yang berkaitan dengan {subject}. Lengkapi uraian, data pendukung, langkah kerja, dan informasi spesifik sesuai kebutuhan proposal.")

def db():
    con = sqlite3.connect(DB_PATH)
    con.execute("""CREATE TABLE IF NOT EXISTS drafts (
        id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL,
        category TEXT NOT NULL, payload TEXT NOT NULL, updated TEXT NOT NULL)""")
    con.commit()
    return con

def money(n):
    return "Rp " + f"{int(n):,}".replace(",", ".")

def build_docx(data):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin, sec.bottom_margin = Cm(2.5), Cm(2.5)
    sec.left_margin, sec.right_margin = Cm(3), Cm(2.5)
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = "Times New Roman", Pt(12)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(110)
    r = p.add_run(data["title"].upper())
    r.bold, r.font.size, r.font.color.rgb = True, Pt(20), RGBColor(25, 58, 96)
    for line in [data.get("institution",""), "PROPOSAL", data.get("location_date","")]:
        p = doc.add_paragraph(line)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_page_break()

    doc.add_heading("IDENTITAS PROPOSAL", 1)
    for label, value in [("Jenis",data["category"]),("Penyusun",data.get("author","")),("Instansi",data.get("institution","")),("Tanggal",data.get("location_date",""))]:
        doc.add_paragraph(f"{label}: {value}")

    for i, (heading, body) in enumerate(data.get("sections", []), 1):
        doc.add_heading(f"{i}. {heading}", 1)
        doc.add_paragraph(body or "—")

    items = data.get("budget", [])
    if items:
        doc.add_heading("RINCIAN ANGGARAN", 1)
        table = doc.add_table(rows=1, cols=5)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        headers = ["No.", "Uraian", "Volume", "Harga Satuan", "Jumlah"]
        for cell, text in zip(table.rows[0].cells, headers):
            cell.text = text
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        total = 0
        for idx, item in enumerate(items, 1):
            amount = item["qty"] * item["price"]
            total += amount
            row = table.add_row().cells
            for cell, text in zip(row, [str(idx), item["name"], str(item["qty"]), money(item["price"]), money(amount)]):
                cell.text = text
        row = table.add_row().cells
        row[0].merge(row[3]).text = "TOTAL"
        row[4].text = money(total)

    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("ProposalKu • Dokumen dibuat secara otomatis")
    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output

st.set_page_config(page_title="ProposalKu", page_icon="📄", layout="wide")
st.markdown("""
<style>
.stApp{background:#f5f7fb}.block-container{max-width:1100px;padding-top:2rem}
[data-testid="stMetric"]{background:white;padding:16px;border-radius:14px;border:1px solid #e7ebf2}
div.stButton>button,div.stDownloadButton>button{border-radius:10px;font-weight:600}
</style>
""", unsafe_allow_html=True)
st.title("📄 ProposalKu")
st.caption("Proposal profesional, cepat, dan praktis — tanpa AI atau API eksternal.")
with st.sidebar:
    st.header("Navigasi")
    page = st.radio("Menu", ["Buat Proposal", "Draft Tersimpan", "Tentang"])
    st.divider()
    st.caption("Data draft tersimpan lokal pada SQLite. Pada hosting ephemeral, gunakan backup JSON secara berkala.")

if page == "Buat Proposal":
    c1,c2 = st.columns([2,1])
    with c1:
        category = st.selectbox("Template proposal", list(TEMPLATES), key="proposal_category")
        title = st.text_input("Judul proposal", placeholder="Contoh: Pengajuan Kegiatan Bakti Sosial", key="proposal_title")
    with c2:
        author = st.text_input("Nama penyusun")
        institution = st.text_input("Instansi / organisasi")
    location_date = st.text_input("Tempat dan tanggal", placeholder="Bogor, 5 Desember 2026")
    st.subheader("Isi proposal")
    section_data = []
    section_signature = f"{category}||{title.strip()}"
    if st.session_state.get("_autofill_signature") != section_signature and title.strip():
        for idx, heading in enumerate(TEMPLATES[category]):
            st.session_state[f"sec_{category}_{idx}"] = generate_section_text(category, title, heading, idx)
        st.session_state["_autofill_signature"] = section_signature
        st.toast("Draf 8 bagian proposal terisi otomatis. Silakan periksa dan sesuaikan.", icon="✨")
    for idx, heading in enumerate(TEMPLATES[category]):
        with st.expander(f"Bagian {idx+1} — {heading}", expanded=(idx==0)):
            body = st.text_area(heading, key=f"sec_{category}_{idx}", height=130, placeholder=f"Isi bagian {heading.lower()} akan terisi setelah judul ditulis...")
            section_data.append((heading, body))
    st.subheader("Rencana anggaran")
    st.caption("Uraian anggaran dibuat otomatis berdasarkan jenis proposal. Sesuaikan nama item, volume, dan harga satuan; total dihitung otomatis.")
    budget_signature = f"{category}||{title.strip()}"
    if st.session_state.get("_budget_signature") != budget_signature:
        default_items = BUDGET_PRESETS.get(category, BUDGET_PRESETS["Proposal Umum"])
        for i, item_name in enumerate(default_items):
            st.session_state[f"budget_name_{i}"] = item_name
            st.session_state[f"budget_qty_{i}"] = 1.0
            st.session_state[f"budget_price_{i}"] = 0
        st.session_state["budget_count"] = len(default_items)
        st.session_state["_budget_signature"] = budget_signature
    count = st.number_input("Jumlah item anggaran", min_value=0, max_value=40, value=int(st.session_state.get("budget_count", 8)), step=1, key="budget_count")
    budget = []
    total = 0
    for i in range(int(count)):
        a,b,c = st.columns([3,1,2])
        name = a.text_input(f"Uraian {i+1}", key=f"budget_name_{i}")
        qty = b.number_input(f"Volume {i+1}", min_value=0.0, value=1.0, key=f"budget_qty_{i}")
        price = c.number_input(f"Harga satuan {i+1} (Rp)", min_value=0, value=0, step=1000, key=f"budget_price_{i}")
        budget.append({"name":name or f"Item {i+1}", "qty":qty, "price":price})
        total += qty*price
    st.metric("Total anggaran", money(total))
    payload = {"category":category,"title":title or "Proposal","author":author,"institution":institution,
               "location_date":location_date,"sections":section_data,"budget":budget}
    left,right = st.columns(2)
    with left:
        if st.button("💾 Simpan Draft", use_container_width=True):
            con = db()
            con.execute("INSERT INTO drafts(title,category,payload,updated) VALUES(?,?,?,?)",
                        (payload["title"],category,json.dumps(payload,ensure_ascii=False),datetime.now().isoformat(timespec="minutes")))
            con.commit(); con.close()
            st.success("Draft tersimpan di database lokal.")
    with right:
        file = build_docx(payload)
        safe_name = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in payload["title"])[:70]
        st.download_button("⬇️ Export Word (.docx)", data=file,
                          file_name=f"{safe_name or 'proposal'}.docx",
                          mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                          use_container_width=True)
    with st.expander("Preview ringkas"):
        st.markdown(f"### {payload['title']}")
        st.caption(f"{category} · {institution} · {location_date}")
        for heading,body in section_data:
            st.markdown(f"**{heading}**")
            st.write(body or "_Belum diisi_")

elif page == "Draft Tersimpan":
    st.subheader("Draft proposal")
    con = db()
    rows = con.execute("SELECT id,title,category,updated,payload FROM drafts ORDER BY id DESC").fetchall()
    con.close()
    if not rows:
        st.info("Belum ada draft. Buat proposal lalu simpan.")
    for draft_id, draft_title, draft_category, updated, raw in rows:
        with st.container(border=True):
            col1,col2,col3 = st.columns([3,2,1])
            col1.markdown(f"**{draft_title}**")
            col2.caption(f"{draft_category} · {updated}")
            data = json.loads(raw)
            col3.download_button("Word", data=build_docx(data), file_name=f"proposal_{draft_id}.docx",
                                 mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                 key=f"download_{draft_id}")
            if st.button("Hapus draft", key=f"delete_{draft_id}"):
                con = db(); con.execute("DELETE FROM drafts WHERE id=?", (draft_id,)); con.commit(); con.close()
                st.rerun()
    st.divider()
    if st.button("Ekspor backup draft (JSON)"):
        con = db()
        backups = [{"id":r[0],"title":r[1],"category":r[2],"updated":r[3],"payload":json.loads(r[4])} for r in rows]
        con.close()
        st.download_button("Unduh JSON", json.dumps(backups,ensure_ascii=False,indent=2),
                           "proposalku_backup.json","application/json")

else:
    st.subheader("Tentang ProposalKu")
    st.write("ProposalKu adalah generator dokumen proposal berbasis formulir dan template statis.")
    st.write("Tidak menggunakan AI, LLM, chatbot, API eksternal, maupun layanan AI.")
    st.markdown("**Fitur:** template proposal, formulir isi, anggaran otomatis, draft SQLite, preview, dan ekspor DOCX.")
    st.caption("Catatan deployment: penyimpanan lokal Streamlit Community Cloud dapat bersifat sementara. Untuk arsip penting, unduh backup JSON secara rutin.")
