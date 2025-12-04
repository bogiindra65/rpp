import streamlit as st
import io
from google import genai
from google.genai.errors import APIError
from docx import Document
from docx.shared import Pt 
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
import re 

# =========================================================================
# ⚠️ PENTING: GANTI KUNCI API ANDA DI SINI
# =========================================================================
API_KEY_ANDA = "AIzaSyCV80AVf2cNSEYyIGwGIigPzS2dDeY5v0o" 
# =========================================================================


# --- Konfigurasi Halaman Streamlit ---
st.set_page_config(
    page_title="🧠 Modul Ajar Generator (Kurikulum Merdeka)",
    layout="wide"
)

st.title("💡 Modul Ajar Otomatis (Kurikulum Merdeka) dengan AI")
st.subheader("Struktur Final: Pemisahan Komponen Praktik Pedagogis")

# --- Inisialisasi Klien Gemini ---
try:
    if API_KEY_ANDA == "PASTE_KUNCI_API_ANDA_DI_SINI":
        st.error("❌ Peringatan: Mohon ganti 'PASTE_KUNCI_API_ANDA_DI_SINI' dengan Kunci API Gemini Anda.")
        st.stop()
        
    client = genai.Client(api_key=API_KEY_ANDA) 
    MODEL_NAME = "gemini-2.5-pro" 
    
except Exception as e:
    st.error(f"Gagal inisialisasi Gemini Client. Pastikan kunci API Anda sudah benar.")
    st.stop()


# --- FUNGSI Konversi Teks Generatif (Markdown) ke Word (Docx) ---
# Fungsi ini dipertahankan karena adanya tombol download
def convert_markdown_to_docx(markdown_text, title="Modul Ajar Otomatis"):
    """
    Mengkonversi teks Markdown hasil Gemini ke objek Word Document.
    """
    document = Document()
    
    style = document.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(12) 
    
    document.add_heading(title, level=0).alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    document.add_paragraph('\n') 

    in_table = False
    cleaned_text = markdown_text.replace('<br>', '\n') 
    
    for line in cleaned_text.split('\n'):
        line = line.strip()

        if not line: 
            if not in_table:
                document.add_paragraph('')
            continue

        if line.startswith('# '):
            document.add_heading(line.replace('# ', ''), level=1)
            in_table = False
        elif line.startswith('## '):
            document.add_heading(line.replace('## ', ''), level=2)
            in_table = False
        elif line.startswith('### '):
            document.add_heading(line.replace('### ', ''), level=3)
            in_table = False
        elif line.startswith('#### '):
            document.add_heading(line.replace('#### ', ''), level=4)
            in_table = False
        
        # Penanganan Tabel Markdown
        elif line.startswith('|'):
            cells = [c.strip() for c in line.split('|')[1:-1]]
            
            if not in_table:
                if all(re.match(r'^-+$', c) or re.match(r'^:?-+:?$', c) for c in cells):
                    continue
                
                document.add_paragraph('\n')
                table = document.add_table(rows=1, cols=len(cells))
                table.style = 'Table Grid'
                hdr_cells = table.rows[0].cells
                for i, text in enumerate(cells):
                    hdr_cells[i].paragraphs[0].add_run(text) 
                in_table = True
            
            elif in_table: 
                if all(re.match(r'^-+$', c) or re.match(r'^:?-+:?$', c) for c in cells):
                    continue
                    
                row_cells = table.add_row().cells
                for i, text in enumerate(cells):
                    if len(row_cells[i].paragraphs) > 0:
                        p = row_cells[i].paragraphs[0]
                        if not p.text.strip():
                            row_cells[i].paragraphs[0].clear()

                    for item in text.split('\n'):
                        item_stripped = item.strip()
                        if item_stripped:
                            if re.match(r'^\d+\.', item_stripped):
                                try:
                                    text_content = item_stripped.split('. ', 1)[-1]
                                except:
                                    text_content = item_stripped
                                row_cells[i].add_paragraph(text_content, style='List Number')
                            elif item_stripped.startswith(('-', '*')):
                                row_cells[i].add_paragraph(item_stripped[1:].strip(), style='List Bullet')
                            else:
                                row_cells[i].add_paragraph(item_stripped)
        
        elif in_table:
            in_table = False
            document.add_paragraph(line) 
            
        elif re.match(r'^\d+\.', line):
            document.add_paragraph(line.split('. ', 1)[-1], style='List Number')
        elif line.startswith(('-', '*')):
            document.add_paragraph(line[1:].strip(), style='List Bullet')

        else:
            processed_line = line.replace('**', '').replace('__', '')
            document.add_paragraph(processed_line)
            
    doc_io = io.BytesIO()
    document.save(doc_io)
    doc_io.seek(0)
    return doc_io

# --- Formulir Input Modul Ajar (Input tidak berubah, hanya pengelompokan di UI) ---
with st.form("modul_ajar_form"):
    
    st.write("### A. Informasi Umum Modul Ajar")
    
    col_identitas_1, col_identitas_2 = st.columns(2)
    with col_identitas_1:
        nama_penyusun = st.text_input("Nama Penyusun:", "Nama Guru Anda")
        institusi = st.text_input("Institusi / Sekolah:", "SMK/SMA Negeri X")
    with col_identitas_2:
        tahun_semester = st.text_input("Tahun & Semester Penyusunan:", "2024/2025 Genap")
    
    st.markdown("---")
    
    st.write("### B. Konten Modul dan Konteks")
    
    col1, col2, col3 = st.columns(3)
    with col1:
        mata_pelajaran = st.text_input("Mata Pelajaran:", "Informatika")
        fase_kelas = st.selectbox("Fase & Kelas:", ["Fase E / Kelas X", "Fase F / Kelas XI", "Fase F / Kelas XII"])
    with col2:
        materi_pokok = st.text_input("Topik/Materi Pokok:", "Etika Digital dan Pencegahan Cyberbullying")
        alokasi_waktu = st.text_input("Alokasi Waktu:", "4 x 45 Menit")
    with col3:
        profil_lulusan = st.multiselect(
            "8 Profil Lulusan (Pilih yang relevan):",
            ["Beriman, Bertakwa kepada Tuhan YME, dan Berakhlak Mulia", "Kepemimpinan", "Etika dan Integritas", "Kolaborasi", "Kreativitas dan Inovasi", "Keterampilan Digital", "Kewirausahaan", "Mandiri"],
            default=["Etika dan Integritas", "Keterampilan Digital"]
        )
        
    st.write("### C. Komponen Tambahan Praktik")
    
    col_pedagogis, col_kemitraan = st.columns(2)
    with col_pedagogis:
        metode_pembelajaran = st.selectbox(
            "Model Pembelajaran (Untuk Praktik Pedagogis):", 
            ["Problem Based Learning (PBL)", "Project Based Learning (PjBL)", "Discovery Learning", "Inquiry Learning"]
        )
        lingkungan_pembelajaran = st.text_area(
            "6. Lingkungan Pembelajaran:", 
            "Lingkungan fisik (ruangan kelas, lab komputer) dan Lingkungan psikososial yang aman dan inklusif.", 
            height=70
        )
    with col_kemitraan:
        kemitraan_pembelajaran = st.text_area(
            "5. Kemitraan Pembelajaran:", 
            "Kolaborasi dengan guru lain (BK), Orang Tua, dan Komunitas (Narasumber dari industri digital/IT).", 
            height=70
        )
        pemanfaatan_digital = st.text_area(
            "7. Pemanfaatan Digital:", 
            "Penggunaan LMS (Google Classroom), Internet untuk riset, dan alat presentasi digital.", 
            height=70
        )
        
    st.write("### D. Asesmen dan Inti Kurikulum")
    
    col_soal_1, col_soal_2 = st.columns(2)
    with col_soal_1:
        jumlah_pg = st.number_input("Jumlah Soal Pilihan Ganda (PG):", min_value=1, max_value=10, value=5, step=1)
    with col_soal_2:
        jumlah_esai = st.number_input("Jumlah Soal Uraian (Esai):", min_value=1, max_value=5, value=3, step=1)

    st.markdown("**1. Capaian Pembelajaran (CP) yang Relevan:**")
    cp_input = st.text_area(
        "CP (Input Langsung dari Kurikulum):",
        "Pada akhir fase E, peserta didik mampu memahami, menganalisis, dan bersikap bijak terhadap dampak teknologi, khususnya dalam konteks etika dan keamanan digital.",
        height=70
    )
    
    st.markdown("**2. Alur Tujuan Pembelajaran (ATP) / Tujuan Pembelajaran:**")
    atp_input = st.text_area(
        "ATP (Pisahkan dengan baris baru, minimal 2 poin):",
        "1. Peserta didik dapat mengidentifikasi bentuk-bentuk dan dampak cyberbullying.\n2. Peserta didik mampu menganalisis solusi pencegahan dan pelaporan cyberbullying.\n3. Peserta didik dapat membuat kampanye anti-cyberbullying.",
        height=100
    )
    
    submitted = st.form_submit_button("🚀 Generate Modul Ajar Lengkap!")

# --- Logika Generasi ---
if submitted:
    if API_KEY_ANDA == "PASTE_KUNCI_API_ANDA_DI_SINI":
        st.error("❌ Peringatan: Mohon ganti 'PASTE_KUNCI_API_ANDA_DI_SINI' dengan Kunci API Gemini Anda sebelum generate.")
        st.stop()
    if not cp_input or not atp_input or not materi_pokok:
        st.warning("Mohon lengkapi bagian Materi Pokok, CP, dan ATP.")
        st.stop()

    try:
        match = re.search(r'(\d+)\s*x\s*(\d+)', alokasi_waktu.lower().replace('menit', ''))
        total_jp = int(match.group(1)) if match else 2 
        jumlah_pertemuan = max(1, total_jp // 2)
    except:
        jumlah_pertemuan = 1 
        
    profil_lulusan_str = ", ".join(profil_lulusan)
    
    # 1. Konstruksi Prompt yang SANGAT KETAT (Penomoran dan Pemisahan Diperbaiki)
    prompt = f"""
    Anda adalah seorang ahli penyusun Modul Ajar Kurikulum Merdeka yang profesional. 
    OUTPUT Anda HARUS berupa TEKS MARKDOWN MURNI tanpa kalimat pembuka, pengantar, atau komentar AI.
    
    Pastikan kegiatan pembelajaran KONSISTEN dan SANGAT RELEVAN dengan Materi Pokok: '{materi_pokok}'.
    
    Struktur Wajib Modul Ajar:
    # MODUL AJAR (Kurikulum Merdeka)
    
    ## A. Informasi Umum
    (WAJIB menggunakan format tabel 2 kolom berikut)
    
    | Label | Nilai |
    | :--- | :--- |
    | Nama Penyusun | {nama_penyusun} |
    | Institusi | {institusi} |
    | Tahun Penyusunan/Semester | {tahun_semester} |
    | Mata Pelajaran | {mata_pelajaran} |
    | Fase/Kelas | {fase_kelas} |
    | Materi Pokok | {materi_pokok} |
    | Alokasi Waktu | {alokasi_waktu} ({jumlah_pertemuan} Pertemuan) |

    ## B. Komponen Inti
    ### 1. Capaian Pembelajaran (CP)
    (Gunakan teks dari input CP di bawah.)
    
    ### 2. Tujuan Pembelajaran (ATP)
    (Gunakan daftar poin dari input ATP di bawah.)
    
    ### 3. Profil Lulusan (8 Profil Lulusan)
    (Cantumkan Profil Lulusan berikut dan jelaskan ELEMEN yang relevan untuk materi ini):
    {profil_lulusan_str}
    
    ### 4. Praktik Pedagogis
    (Uraikan Model Pembelajaran dan justifikasinya, yaitu {metode_pembelajaran})
    
    ### 5. Kemitraan Pembelajaran
    (Gunakan teks dari input manual: {kemitraan_pembelajaran})
    
    ### 6. Lingkungan Pembelajaran
    (Gunakan teks dari input manual: {lingkungan_pembelajaran})
    
    ### 7. Pemanfaatan Digital
    (Gunakan teks dari input manual: {pemanfaatan_digital})
    
    ### 8. Kegiatan Pembelajaran (TIGA KOLOM WAJIB TABEL)
    (INI KRITIS: Uraikan secara detail dan sistematis berdasarkan SINTAKS Model Pembelajaran {metode_pembelajaran}. OUTPUT WAJIB BERUPA TABEL MARKDOWN 3 KOLOM. JANGAN PISAHKAN HEADER DENGAN KONTEN.)
    
    """
    
    # MODIFIKASI PROMPT KRITIS: Memaksa pertanyaan pemantik masuk ke Pendahuluan
    if jumlah_pertemuan >= 1:
        prompt += f"""
    #### Pertemuan 1: {metode_pembelajaran} (Total Inti 60-75 Menit)
    
    | Tahapan/Sintaks | Deskripsi Kegiatan | Alokasi Waktu |
    | :--- | :--- | :--- |
    | Pendahuluan | Guru menyapa, presensi. Apersepsi. **Wajib cantumkan 2-3 Pertanyaan Pemantik yang menarik** terkait {materi_pokok} di dalam deskripsi ini. | 15 Menit |
    | SINTAKS 1: (Judul Fase Pertama Model {metode_pembelajaran}) | Deskripsi detail kegiatan Guru dan Siswa. | XX Menit |
    | SINTAKS 2: (Judul Fase Kedua) | Deskripsi detail kegiatan Guru dan Siswa. | XX Menit |
    | SINTAKS 3: (Judul Fase Ketiga) | Deskripsi detail kegiatan Guru dan Siswa. | XX Menit |
    | Penutup | Refleksi singkat, umpan balik, dan tugas untuk pertemuan selanjutnya. | 15 Menit |
    """

    if jumlah_pertemuan >= 2:
        prompt += f"""
    #### Pertemuan 2: Lanjutan {metode_pembelajaran} dan Asesmen Sumatif
    
    | Tahapan/Sintaks | Deskripsi Kegiatan | Alokasi Waktu |
    | :--- | :--- | :--- |
    | Pendahuluan | Review singkat materi pertemuan 1 dan kaitan ke proyek/masalah lanjutan. | 15 Menit |
    | SINTAKS Lanjutan: (Judul Fase Berikutnya Model {metode_pembelajaran}) | Deskripsi detail kegiatan implementasi, presentasi, atau penyelesaian proyek. | XX Menit |
    | SINTAKS Akhir: (Judul Fase Penutup Model {metode_pembelajaran}) | Deskripsi detail kegiatan evaluasi dan penyimpulan. | XX Menit |
    | Penutup & Asesmen | Siswa mengerjakan Asesmen Sumatif. Guru melakukan kesimpulan total dan penutup. | 15 Menit |
    """
    
    # Melanjutkan komponen di luar loop pertemuan
    prompt += f"""
    
    ### 9. Refleksi Peserta Didik dan Guru
    (Sediakan 3-5 pertanyaan refleksi untuk masing-masing pihak.)
    
    ## C. Komponen Lampiran
    ### 1. Asesmen (Penilaian)
    (Buatkan 3 instrumen asesmen lengkap:
    a. Asesmen Diagnostik (Awal) - 3 Pertanyaan singkat, wajib terkait {materi_pokok}.
    b. Asesmen Formatif (Saat Kegiatan/Tugas Kelompok) - Beri contoh rubrik penilaian singkat dan kriteria penilaian.
    c. Asesmen Sumatif (Akhir) - Buatkan {jumlah_pg} Soal Pilihan Ganda dan {jumlah_esai} Soal Uraian (Esai). LENGKAP dengan KUNCI JAWABAN, SKORING, dan level kognitif.)

    ### 2. Bahan Bacaan Guru dan Peserta Didik
    
    ### 3. Glosarium & Daftar Pustaka

    ---
    DATA INPUT KUNCI:
    - Materi Pokok: {materi_pokok}
    - Model Pembelajaran: {metode_pembelajaran}
    ---
    Hasilkan Modul Ajar dalam Bahasa Indonesia.
    """

    # 2. Panggil API Gemini
    with st.spinner(f'🤖 AI ({MODEL_NAME}) sedang menyusun Modul Ajar Anda...'):
        try:
            response = client.models.generate_content(
                model=MODEL_NAME, 
                contents=prompt
            )
            
            st.success("✅ Modul Ajar Berhasil Dibuat!")
            
            # 3. Output Section: Copy Instructions, Preview, dan Download Button
            
            st.subheader("🎉 Hasil Modul Ajar: Salin Langsung ke Word!")
            
            col_copy_info, col_download = st.columns([2, 1])

            with col_copy_info:
                st.warning("""
                    **TINDAKAN ANDA (REKOMENDASI TERBAIK):**
                    1. **Blok/Sorot** seluruh teks di bawah ini (mulai dari judul **MODUL AJAR**).
                    2. Tekan **Ctrl + C** (Copy).
                    3. Buka Microsoft Word atau Google Docs, lalu tekan **Ctrl + V** (Paste).
                    
                    Word akan mem-parsing tampilan Streamlit yang rapi (HTML) menjadi tabel dan daftar poin yang terstruktur.
                """)
            
            with col_download:
                st.info("Opsi Cadangan: Unduh file DOCX.")
                # Konversi dan Sediakan Tombol Download .docx
                docx_file = convert_markdown_to_docx(
                    response.text, 
                    title=f"MODUL AJAR {mata_pelajaran.upper()} - {materi_pokok}"
                )
                
                st.download_button(
                    label="📥 Unduh Modul Ajar (.docx)", 
                    data=docx_file,             
                    file_name=f"Modul_Ajar_{materi_pokok.replace(' ', '_')}_{fase_kelas.split('/')[0]}.docx", 
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document" 
                )
                
            st.markdown("---")
            
            # *** FOKUS UTAMA: Tampilkan Preview Rapi Streamlit ***
            st.markdown(response.text)
            st.markdown("---")
            
        except APIError as e:
            st.error(f"Terjadi kesalahan pada API (Kode: {e.code}). Pastikan Kunci API Anda valid.")
        except Exception as e:
            st.error(f"Terjadi kesalahan tak terduga: {e}")