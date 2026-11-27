# Operation-Research_Assignment-Model_Mg11
Explore an interactive Operations Research learning platform designed to solve assignment problems through eight optimization methods and 100 engineering case studies. Customize decision matrices, examine algorithmic iterations, compare solutions, and generate PDF reports while developing practical analytical and decision-making skills.
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path

outdir = Path("/mnt/data")
md_path = outdir / "README_SOP_Aplikasi_Model_Penugasan.md"
docx_path = outdir / "README_SOP_Aplikasi_Model_Penugasan.docx"

title = "README DAN SOP PENGGUNAAN APLIKASI"
subtitle = "RISET OPERASI: MATERI MODEL PENUGASAN\nBy Johan Alfian Pradana"

sections = [
("1. Tujuan", [
"Aplikasi ini merupakan media pembelajaran interaktif untuk memahami dan menyelesaikan persoalan model penugasan (assignment problem). Mahasiswa dapat memilih studi kasus, mengubah data matriks, menjalankan metode penyelesaian, mempelajari tahapan/iterasi yang ditampilkan, serta mencetak hasil pekerjaan ke PDF.",
]),
("2. Ruang Lingkup", [
"Aplikasi menyediakan 100 studi kasus contoh yang terbagi ke dalam lima bidang: Manufaktur, Teknik Sipil, Teknik Industri, Teknik Mesin, serta Teknik dan Manajemen Operasional. Setiap bidang memuat 20 kasus.",
"Metode yang tersedia: Hungarian, LP/Simplex (relaksasi), IP/MIP (enumerasi eksak), Branch and Bound, Minimum-Cost Flow, Greedy, Local Search, dan Metaheuristik Simulated Annealing (SA).",
]),
("3. Persiapan Sebelum Praktikum", [
"1) Unduh berkas HTML aplikasi yang dibagikan oleh dosen.",
"2) Simpan berkas pada komputer/laptop. Aplikasi dapat dijalankan dengan membuka berkas HTML menggunakan peramban modern seperti Google Chrome, Microsoft Edge, atau Firefox.",
"3) Koneksi internet tidak diperlukan untuk fungsi inti setelah berkas HTML tersedia.",
"4) Siapkan data kasus yang akan dikerjakan: daftar sumber daya, daftar pekerjaan, nilai biaya/waktu/jarak/risiko/skor, satuan, serta tujuan optimasi.",
"5) Pastikan data yang dimasukkan konsisten. Nilai matriks harus berupa angka; jangan mencampur satuan atau jenis ukuran dalam satu matriks.",
]),
("4. Prosedur Operasional Standar (SOP)", []),
("4.1 Membuka Aplikasi dan Mengisi Identitas", [
"1) Buka berkas HTML aplikasi melalui peramban.",
"2) Pada bagian “Identitas Mahasiswa”, isi NIM, nama lengkap, dan program studi.",
"3) Periksa kembali ejaan nama dan nomor identitas. Data identitas akan digunakan pada laporan cetak/PDF.",
"4) Jika mengisi melalui menu “Identitas Mahasiswa”, tekan tombol “Simpan identitas”. Formulir identitas pada ruang kerja dan menu identitas saling terhubung.",
]),
("4.2 Memilih Studi Kasus", [
"1) Pada bagian “Pilih Studi Kasus”, pilih bidang pada daftar “Bidang”.",
"2) Pilih judul kasus pada daftar “Studi kasus”.",
"3) Tekan “Muat kasus terpilih” jika diperlukan. Memilih kasus dari daftar juga akan memuat kasus tersebut ke ruang kerja.",
"4) Baca “Deskripsi kasus” untuk memahami keputusan yang harus dibuat, sumber daya yang tersedia, pekerjaan yang harus ditangani, serta ukuran kinerja yang digunakan.",
"5) Tentukan “Jenis data”: pilih minimisasi untuk biaya, waktu, jarak, atau ukuran yang semakin kecil semakin baik; pilih maksimisasi untuk keuntungan atau skor yang semakin besar semakin baik.",
"6) Periksa apakah tujuan optimasi yang dipilih sesuai dengan narasi kasus. Kesalahan memilih minimisasi/maksimisasi akan mengubah interpretasi solusi.",
]),
("4.3 Memahami dan Mengisi Matriks Penugasan", [
"1) Baris matriks merepresentasikan sumber daya, misalnya operator, teknisi, mesin, tim, atau kendaraan.",
"2) Kolom matriks merepresentasikan pekerjaan, misalnya mesin/stasiun, proyek, work order, tugas, atau wilayah layanan.",
"3) Setiap sel berisi nilai penugasan antara sumber daya pada baris tertentu dan pekerjaan pada kolom tertentu. Contoh: biaya operator 1 untuk mengoperasikan mesin 2.",
"4) Isi nama kelompok baris, nama kelompok kolom, dan satuan nilai agar tabel mudah dibaca.",
"5) Ubah nilai langsung pada sel matriks. Perubahan nilai digunakan oleh proses optimasi ketika tombol penyelesaian dijalankan.",
"6) Gunakan “+ Tambah baris” atau “+ Tambah kolom” jika jumlah sumber daya atau pekerjaan bertambah. Gunakan tombol hapus untuk mengurangi dimensi matriks.",
"7) Tombol “Reset matriks” mengembalikan matriks ke data awal kasus yang sedang dimuat. Perubahan yang belum disimpan pada kasus dapat hilang ketika reset dilakukan.",
"8) Untuk kasus baru, pastikan seluruh sel matriks telah terisi dengan nilai yang benar sebelum menjalankan metode.",
"Catatan: pada masalah penugasan klasik, satu sumber daya ditugaskan kepada paling banyak satu pekerjaan dan satu pekerjaan menerima paling banyak satu sumber daya. Jika jumlah baris dan kolom berbeda, aplikasi dapat menggunakan dummy pada metode tertentu. Interpretasikan penugasan dummy sebagai kapasitas yang tidak terpakai atau pekerjaan yang tidak memperoleh pasangan, sesuai formulasi kasus.",
]),
("4.4 Membuat atau Menyimpan Kasus", [
"1) Tekan “+ Buat kasus baru” untuk membuat kasus yang disusun sendiri.",
"2) Masukkan atau sesuaikan deskripsi, label baris/kolom, satuan, tujuan optimasi, dan matriks.",
"3) Setelah perubahan selesai, tekan “Simpan perubahan kasus”.",
"4) Kasus khusus yang dibuat atau diubah disimpan dalam memori sesi aplikasi saat ini. Aplikasi versi ini tidak menggunakan basis data dan tidak menjamin perubahan tetap tersedia setelah halaman ditutup atau dimuat ulang. Simpan laporan/rekap data secara terpisah.",
]),
("4.5 Memilih dan Menjalankan Metode", [
"1) Pilih salah satu tab metode penyelesaian.",
"2) Baca catatan metode yang ditampilkan pada bagian “Panduan Metode dan Validitas” atau keterangan metode di ruang kerja.",
"3) Tekan “Selesaikan dan tampilkan iterasi”.",
"4) Tunggu sampai hasil muncul. Jangan mengubah matriks saat proses penyelesaian berlangsung.",
"5) Pelajari nilai fungsi tujuan, pasangan penugasan, dan log tahapan/iterasi. Catat hasil yang relevan untuk laporan praktikum.",
"6) Ulangi penyelesaian dengan metode lain menggunakan matriks dan tujuan optimasi yang sama untuk membandingkan hasil.",
]),
("5. Petunjuk Interpretasi Setiap Metode", [
"Hungarian: metode khusus untuk masalah penugasan. Tahap pembelajaran meliputi reduksi baris, reduksi kolom, penutupan elemen nol, penyesuaian matriks bila diperlukan, dan pemilihan penugasan independen. Untuk matriks tidak seimbang, metode menggunakan penambahan baris/kolom dummy.",
"LP/Simplex (relaksasi): aplikasi menyelesaikan formulasi penugasan linear melalui pendekatan jaringan aliran biaya minimum yang ekuivalen untuk struktur masalah penugasan. Label ini bukan tampilan tabel iterasi Simplex standar (tableau). Mahasiswa tidak boleh menyatakan bahwa aplikasi menampilkan pivoting tableau Simplex.",
"IP/MIP (enumerasi eksak): membandingkan kombinasi penugasan untuk memperoleh solusi terbaik pada ukuran masalah kecil. Metode ini bersifat eksak, tetapi jumlah kombinasi meningkat sangat cepat; gunakan hanya untuk matriks kecil.",
"Branch and Bound: mengeksplorasi cabang solusi dan memangkas cabang berdasarkan batas (bound). Log yang ditampilkan merupakan penyederhanaan pedagogis untuk menjelaskan konsep pencabangan dan pemangkasan, bukan pengganti solver MIP komersial untuk masalah besar.",
"Minimum-Cost Flow: memodelkan sumber daya dan pekerjaan sebagai jaringan aliran dengan biaya penugasan pada busur. Tahap augmentasi dan pembaruan residual digunakan untuk memperoleh aliran berbiaya minimum.",
"Greedy: memilih pasangan terbaik yang masih layak secara bertahap. Cepat, tetapi tidak menjamin solusi global optimal.",
"Local Search: memperbaiki solusi awal melalui pertukaran pasangan (swap) yang menghasilkan perbaikan. Hasilnya merupakan optimum lokal pada lingkungan pertukaran yang diuji, bukan jaminan optimum global.",
"Metaheuristik (Simulated Annealing): mengeksplorasi solusi melalui pertukaran acak dan mekanisme penerimaan berdasarkan temperatur. Metode dapat keluar dari optimum lokal, tetapi tidak menjamin optimum global. Hasil dapat berbeda antar-eksekusi bila proses menggunakan bilangan acak.",
]),
("6. Format Laporan Praktikum yang Harus Dikumpulkan", [
"Mahasiswa disarankan menyusun laporan dengan urutan berikut:",
"1) Identitas: NIM, nama, program studi, mata kuliah, dan tanggal pengerjaan.",
"2) Deskripsi masalah: tujuan keputusan, sumber daya, pekerjaan, asumsi, dan satuan.",
"3) Formulasi matematis: variabel keputusan xᵢⱼ, fungsi tujuan, kendala penugasan, dan kendala non-negativitas/biner yang relevan.",
"4) Data: matriks biaya/skor lengkap beserta label baris, kolom, dan satuan.",
"5) Metode penyelesaian: nama metode dan alasan pemilihan.",
"6) Tahapan komputasi: uraikan iterasi/log yang ditampilkan aplikasi. Untuk metode pembanding, jelaskan mekanisme algoritma dan batasannya.",
"7) Hasil: daftar pasangan penugasan, nilai fungsi tujuan, serta interpretasi solusi dalam satuan kasus.",
"8) Validasi: periksa apakah tidak ada sumber daya atau pekerjaan yang ditugaskan melebihi ketentuan; periksa kembali perhitungan total biaya/skor.",
"9) Diskusi: bandingkan hasil antar-metode dan jelaskan mengapa hasil heuristik mungkin berbeda dari metode eksak.",
"10) Kesimpulan dan rekomendasi operasional.",
]),
("7. Mencetak atau Menyimpan Laporan ke PDF", [
"1) Pastikan identitas mahasiswa telah lengkap.",
"2) Pastikan studi kasus, matriks, tujuan optimasi, metode, dan hasil penyelesaian yang akan dilaporkan sudah benar.",
"3) Tekan tombol “Cetak / Simpan PDF”.",
"4) Pada dialog cetak peramban, pilih tujuan/printer “Save as PDF” atau “Simpan sebagai PDF”.",
"5) Periksa pratinjau halaman, ukuran kertas, orientasi, dan margin. Gunakan pengaturan yang membuat tabel serta log terbaca.",
"6) Nama dokumen akan disiapkan dari NIM, nama mahasiswa, dan program studi sebagai judul dokumen. Peramban dapat tetap meminta pengguna menentukan nama file pada dialog penyimpanan.",
"7) Tentukan folder penyimpanan, lalu tekan “Save/Simpan”.",
"8) Buka kembali PDF untuk memastikan identitas, matriks, hasil, dan tahapan yang diperlukan tercetak dengan benar.",
]),
("8. Pemeriksaan Kualitas Hasil", [
"Sebelum mengumpulkan tugas, lakukan pemeriksaan berikut:",
"• Tujuan optimasi (min atau max) sesuai dengan deskripsi kasus.",
"• Satuan semua elemen matriks konsisten.",
"• Jumlah baris dan kolom sesuai jumlah sumber daya dan pekerjaan.",
"• Setiap pasangan penugasan valid dan tidak melanggar batas satu-ke-satu pada model penugasan klasik.",
"• Nilai fungsi tujuan dihitung ulang dari pasangan penugasan dan matriks asli.",
"• Jika matriks tidak seimbang, makna penugasan dummy dijelaskan.",
"• Metode yang digunakan dan batasannya dinyatakan secara benar.",
"• Hasil heuristik tidak langsung diklaim sebagai optimum global.",
"• File PDF dapat dibuka dan seluruh informasi penting terbaca.",
]),
("9. Batasan Aplikasi dan Tanggung Jawab Pengguna", [
"1) Seluruh 100 studi kasus bawaan merupakan data contoh untuk pembelajaran, bukan data empiris perusahaan atau proyek nyata.",
"2) Aplikasi ini merupakan media pembelajaran berbasis HTML, bukan pengganti perangkat lunak optimasi profesional untuk keputusan operasional berskala besar.",
"3) Enumerasi IP/MIP memiliki pertumbuhan komputasi yang sangat cepat sehingga tidak sesuai untuk matriks besar.",
"4) Greedy, Local Search, dan Simulated Annealing merupakan metode heuristik/metaheuristik dan tidak menjamin optimum global.",
"5) Modul LP/Simplex menggunakan pendekatan jaringan aliran biaya minimum untuk struktur assignment; aplikasi tidak menyajikan tableau Simplex standar.",
"6) Perubahan kasus pada versi ini bersifat sementara dalam sesi browser. Simpan data dan hasil penting secara terpisah.",
"7) Pengguna bertanggung jawab memeriksa kewajaran data, asumsi, satuan, kelayakan solusi, serta kesesuaian hasil dengan kondisi nyata.",
]),
("10. Pemecahan Masalah Umum", [
"Jika hasil belum muncul: pastikan matriks berisi angka, tujuan optimasi telah dipilih, dan tombol “Selesaikan dan tampilkan iterasi” ditekan.",
"Jika hasil tidak sesuai harapan: periksa apakah tujuan seharusnya minimisasi atau maksimisasi, apakah nilai matriks benar, dan apakah label baris/kolom sudah sesuai.",
"Jika matriks perlu disesuaikan: gunakan tombol tambah/hapus baris atau kolom, kemudian periksa kembali seluruh nilai.",
"Jika PDF tidak langsung tersimpan: pilih “Save as PDF” pada dialog cetak peramban dan tentukan nama serta folder penyimpanan secara manual.",
"Jika perubahan kasus hilang setelah halaman dimuat ulang: hal tersebut sesuai batasan versi aplikasi yang belum memiliki penyimpanan permanen. Buat kembali kasus atau gunakan salinan data yang telah disimpan.",
]),
("11. Etika dan Ketentuan Praktikum", [
"Mahasiswa wajib memahami formulasi dan logika metode, bukan hanya menyalin nilai hasil akhir. Setiap laporan harus menjelaskan sumber data, asumsi, satuan, proses komputasi, dan interpretasi hasil. Dilarang mengubah hasil secara manual tanpa mencatat perubahan atau menyajikan data contoh sebagai data penelitian aktual.",
]),
]

# Build Markdown
md_lines = [f"# {title}", "", f"## {subtitle.replace(chr(10), ' · ')}", "",
"Dokumen panduan operasional mahasiswa untuk aplikasi pembelajaran model penugasan.", ""]
for heading, paras in sections:
    md_lines += [f"## {heading}", ""]
    for p in paras:
        md_lines += [p, ""]
md_lines += ["---", "", "**Pengembang materi:** Johan Alfian Pradana  ", "**Aplikasi:** Riset Operasi – Materi Model Penugasan", ""]
md_path.write_text("\n".join(md_lines), encoding="utf-8")

# Build DOCX
doc = Document()
sec = doc.sections[0]
sec.top_margin = Cm(2.2)
sec.bottom_margin = Cm(2.2)
sec.left_margin = Cm(2.5)
sec.right_margin = Cm(2.2)

styles = doc.styles
styles['Normal'].font.name = 'Arial'
styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
styles['Normal'].font.size = Pt(10.5)
styles['Normal'].paragraph_format.line_spacing = 1.15
styles['Normal'].paragraph_format.space_after = Pt(5)
for stylename, size, color in [('Title', 18, 'C66A13'), ('Heading 1', 14, 'C66A13'), ('Heading 2', 12, '9A570D')]:
    st = styles[stylename]
    st.font.name = 'Arial'
    st._element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = RGBColor.from_string(color)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run(title)
r.bold = True
r.font.name = 'Arial'
r.font.size = Pt(18)
r.font.color.rgb = RGBColor(198,106,19)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("RISET OPERASI: MATERI MODEL PENUGASAN\nBy Johan Alfian Pradana")
r.bold = True
r.font.name = 'Arial'
r.font.size = Pt(12)
r.font.color.rgb = RGBColor(80,65,40)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("STANDAR OPERASIONAL PROSEDUR (SOP) PRAKTIKUM")
r.bold = True
r.font.size = Pt(10)
r.font.color.rgb = RGBColor(130,90,30)

doc.add_paragraph("Dokumen panduan operasional mahasiswa untuk menggunakan aplikasi pembelajaran model penugasan.")

for heading, paras in sections:
    if heading == "4. Prosedur Operasional Standar (SOP)":
        doc.add_heading(heading, level=1)
        continue
    level = 2 if heading.startswith("4.") else 1
    doc.add_heading(heading, level=level)
    for para in paras:
        # Convert bullet-like lines to actual bullets; numbered SOP text stays as numbered prose for exact sequence.
        if para.startswith("• "):
            pp = doc.add_paragraph(style='List Bullet')
            pp.add_run(para[2:])
        else:
            pp = doc.add_paragraph(para)
            pp.paragraph_format.keep_together = True

# Footer with page number
for section in doc.sections:
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run("SOP Aplikasi Model Penugasan | Johan Alfian Pradana")
    run.font.name = 'Arial'
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(120,120,120)

doc.save(docx_path)

print(f"Berhasil membuat:\n{docx_path} ({docx_path.stat().st_size:,} bytes)\n{md_path} ({md_path.stat().st_size:,} bytes)")
