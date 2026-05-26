"""
Generator makalah .docx:
"Penerapan Teknik Fotogrametri Bawah Air Berbasis SfM
 untuk Pemetaan Objek Permukaan Bawah Air"

Struktur:
- BAB I  PENDAHULUAN  (latar belakang, rumusan masalah [3], tujuan [3])
- BAB II PEMBAHASAN   (mengacu pada 5 jurnal inti)
- BAB III PENUTUP     (kesimpulan sesuai 3 tujuan, saran)
- DAFTAR PUSTAKA
"""

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# ---------- Page setup ----------
for section in doc.sections:
    section.top_margin = Cm(3)
    section.bottom_margin = Cm(3)
    section.left_margin = Cm(4)
    section.right_margin = Cm(3)

# ---------- Default style ----------
style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style.font.size = Pt(12)
pf = style.paragraph_format
pf.line_spacing = 1.5
pf.space_after = Pt(0)
pf.first_line_indent = Cm(1.25)


def add_paragraph_justify(text, indent=True, bold=False, italic=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)
    run.bold = bold
    run.italic = italic
    return p


def add_heading_center(text, size=14, bold=True, space_after=12):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    return p


def add_heading_left(text, size=12, bold=True, italic=False,
                     space_before=12, space_after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    return p


def add_bullet(text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(1.25)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)
    return p


def add_numbered(text, idx):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(1.25)
    run = p.add_run(f"{idx}. {text}")
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)
    return p


def add_page_break():
    doc.add_page_break()


# ============================================================
# COVER
# ============================================================
for _ in range(3):
    doc.add_paragraph()

add_heading_center("MAKALAH", size=16)
add_heading_center(
    "PENERAPAN TEKNIK FOTOGRAMETRI BAWAH AIR BERBASIS SfM",
    size=16,
)
add_heading_center(
    "UNTUK PEMETAAN OBJEK PERMUKAAN BAWAH AIR",
    size=16, space_after=24,
)

for _ in range(2):
    doc.add_paragraph()

add_heading_center("Disusun oleh:", size=12, bold=False)
add_heading_center("[Nama Mahasiswa]", size=12)
add_heading_center("[NIM]", size=12, space_after=24)

for _ in range(6):
    doc.add_paragraph()

add_heading_center("PROGRAM STUDI TEKNIK GEODESI", size=14)
add_heading_center("FAKULTAS TEKNIK", size=14)
add_heading_center("[NAMA UNIVERSITAS]", size=14)
add_heading_center("2026", size=14)

add_page_break()

# ============================================================
# KATA PENGANTAR
# ============================================================
add_heading_center("KATA PENGANTAR", size=14)
doc.add_paragraph()

add_paragraph_justify(
    "Puji syukur penulis panjatkan kepada Tuhan Yang Maha Esa atas rahmat dan "
    "karunia-Nya sehingga makalah berjudul \"Penerapan Teknik Fotogrametri "
    "Bawah Air Berbasis SfM untuk Pemetaan Objek Permukaan Bawah Air\" ini "
    "dapat diselesaikan dengan baik. Makalah ini disusun sebagai kajian "
    "literatur terhadap perkembangan metode Structure-from-Motion (SfM) untuk "
    "fotogrametri bawah air, yang banyak dimanfaatkan dalam pemetaan palung "
    "dasar laut, terumbu karang, bangkai kapal dan harta karun, hingga "
    "patung-patung peninggalan sejarah di bawah permukaan air."
)
add_paragraph_justify(
    "Pembahasan dalam makalah ini disusun dengan mengacu pada lima jurnal inti "
    "yang menjadi rujukan utama, yaitu Westoby et al. (2012), Skarlatos et al. "
    "(2012), McCarthy & Benjamin (2014), Burns et al. (2015), serta Yamafune "
    "et al. (2017). Penulis menyadari bahwa makalah ini masih jauh dari "
    "sempurna, sehingga kritik dan saran yang bersifat membangun sangat "
    "diharapkan. Semoga makalah ini bermanfaat bagi pembaca, khususnya bagi "
    "mereka yang tertarik mendalami fotogrametri bawah air berbasis SfM."
)

doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p.paragraph_format.first_line_indent = Cm(0)
p.add_run("[Kota], 2026\n\nPenulis").font.size = Pt(12)

add_page_break()

# ============================================================
# DAFTAR ISI
# ============================================================
add_heading_center("DAFTAR ISI", size=14)
doc.add_paragraph()

toc_items = [
    ("KATA PENGANTAR", "i"),
    ("DAFTAR ISI", "ii"),
    ("BAB I PENDAHULUAN", "1"),
    ("    1.1 Latar Belakang Masalah", "1"),
    ("    1.2 Rumusan Masalah", "2"),
    ("    1.3 Tujuan Pembahasan", "2"),
    ("BAB II PEMBAHASAN", "3"),
    ("    2.1 Pengertian Fotogrametri Bawah Air (Underwater Photogrammetry)", "3"),
    ("    2.2 Pengertian SfM dan Fungsinya untuk Pemetaan Objek Permukaan Bawah Air", "4"),
    ("    2.3 Spesifikasi dan Tipe Peralatan/Kamera/Hardware", "6"),
    ("    2.4 Algoritma yang Dibandingkan dengan Metode SfM", "8"),
    ("    2.5 Aplikasi/Software yang Digunakan dan Tahapan Pengolahannya", "10"),
    ("    2.6 Hasil Pengolahan dan Perbandingannya", "12"),
    ("    2.7 Kelebihan dan Kekurangan dari Setiap Pendekatan", "14"),
    ("BAB III PENUTUP", "16"),
    ("    3.1 Kesimpulan", "16"),
    ("    3.2 Saran", "17"),
    ("DAFTAR PUSTAKA", "18"),
]
for txt, page in toc_items:
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    tab_stops = p.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Cm(15), WD_ALIGN_PARAGRAPH.RIGHT)
    run = p.add_run(f"{txt}\t{page}")
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)

add_page_break()

# ============================================================
# BAB I PENDAHULUAN
# ============================================================
add_heading_center("BAB I", size=14)
add_heading_center("PENDAHULUAN", size=14, space_after=18)

# ---- 1.1 Latar Belakang ----
add_heading_left("1.1 Latar Belakang Masalah")
add_paragraph_justify(
    "Lingkungan bawah air menyimpan kekayaan informasi yang sangat besar, mulai "
    "dari morfologi palung dan dasar laut, ekosistem terumbu karang, peninggalan "
    "arkeologi maritim seperti bangkai kapal dan harta karun, hingga "
    "patung-patung bawah air yang banyak dijumpai pada situs cagar budaya dan "
    "kawasan wisata bahari. Pemetaan dan dokumentasi tiga dimensi terhadap "
    "objek-objek di permukaan bawah air tersebut merupakan kebutuhan penting "
    "bagi berbagai bidang seperti hidrografi, geodesi, biologi laut, arkeologi, "
    "hingga konservasi sumber daya maritim. Akan tetapi, akuisisi data secara "
    "langsung di bawah air memiliki banyak tantangan teknis: keterbatasan waktu "
    "menyelam, jarak pandang yang rendah, distorsi warna akibat penyerapan "
    "cahaya, serta efek pembiasan (refraksi) ketika cahaya melewati antarmuka "
    "air–housing kamera–udara."
)
add_paragraph_justify(
    "Salah satu pendekatan yang berkembang pesat untuk mengatasi tantangan "
    "tersebut adalah teknik fotogrametri bawah air berbasis Structure-from-"
    "Motion (SfM). Westoby et al. (2012) memperkenalkan SfM sebagai pendekatan "
    "fotogrametri berbiaya rendah namun efektif untuk berbagai aplikasi "
    "geosains, yang memungkinkan rekonstruksi geometri tiga dimensi suatu objek "
    "hanya dari serangkaian foto dua dimensi yang saling tumpang tindih, tanpa "
    "memerlukan instrumentasi mahal seperti multibeam echosounder atau LiDAR "
    "bawah air. Pendekatan ini kemudian diadopsi luas pada lingkungan bawah "
    "air, antara lain oleh Skarlatos et al. (2012) untuk pemetaan situs "
    "arkeologi bawah air, McCarthy & Benjamin (2014) untuk perekaman situs "
    "kapal karam pada kondisi visibilitas rendah, Burns et al. (2015) untuk "
    "kuantifikasi karakteristik tiga dimensi terumbu karang, serta Yamafune "
    "et al. (2017) untuk dokumentasi situs bangkai kapal."
)
add_paragraph_justify(
    "Perkembangan kamera aksi (action camera), housing tahan air, drone "
    "berkamera RTK, ROV/AUV, serta perangkat lunak fotogrametri seperti "
    "Agisoft Metashape, RealityCapture, Pix4D, dan COLMAP, semakin mempermudah "
    "penerapan SfM untuk lingkungan bawah air. Meskipun demikian, masih "
    "terdapat tantangan terkait kalibrasi kamera bawah air, koreksi refraksi, "
    "manajemen kualitas citra, validasi akurasi hasil model, serta pemilihan "
    "algoritma dan perangkat keras yang tepat untuk objek tertentu. Oleh "
    "karena itu, kajian terhadap penerapan teknik fotogrametri bawah air "
    "berbasis SfM untuk pemetaan objek permukaan bawah air menjadi topik yang "
    "relevan dan menarik untuk dibahas secara komprehensif."
)

# ---- 1.2 Rumusan Masalah (3) ----
add_heading_left("1.2 Rumusan Masalah")
add_paragraph_justify(
    "Berdasarkan latar belakang di atas, rumusan masalah pada makalah ini "
    "dibatasi pada tiga hal pokok sebagai berikut:",
    indent=False,
)
rumusan = [
    "Apa yang dimaksud dengan fotogrametri bawah air dan metode "
    "Structure-from-Motion (SfM), serta bagaimana fungsinya untuk pemetaan "
    "objek permukaan bawah air seperti palung, terumbu karang, bangkai kapal "
    "atau harta karun, dan patung-patung bawah air?",
    "Spesifikasi peralatan/kamera/hardware, algoritma, serta perangkat lunak "
    "apa saja yang dapat digunakan untuk menerapkan metode SfM pada pemetaan "
    "objek permukaan bawah air dan bagaimana tahapan pengolahannya?",
    "Bagaimana hasil pengolahan beserta kelebihan dan kekurangan dari setiap "
    "kombinasi algoritma, perangkat lunak, dan perangkat keras yang digunakan "
    "untuk pemetaan objek permukaan bawah air berbasis SfM?",
]
for i, r in enumerate(rumusan, 1):
    add_numbered(r, i)

# ---- 1.3 Tujuan Pembahasan (3) ----
add_heading_left("1.3 Tujuan Pembahasan")
add_paragraph_justify(
    "Sejalan dengan rumusan masalah di atas, makalah ini disusun dengan tiga "
    "tujuan pembahasan sebagai berikut:",
    indent=False,
)
tujuan = [
    "Menjelaskan pengertian fotogrametri bawah air dan metode "
    "Structure-from-Motion (SfM) beserta fungsinya untuk pemetaan objek "
    "permukaan bawah air seperti palung, terumbu karang, bangkai kapal atau "
    "harta karun, dan patung-patung bawah air.",
    "Memaparkan spesifikasi peralatan/kamera/hardware, algoritma yang dapat "
    "dibandingkan dengan SfM, serta perangkat lunak yang digunakan beserta "
    "tahapan pengolahannya pada pemetaan objek permukaan bawah air.",
    "Menganalisis hasil pengolahan beserta kelebihan dan kekurangan dari "
    "setiap kombinasi algoritma, perangkat lunak, dan perangkat keras yang "
    "digunakan dalam pemetaan objek permukaan bawah air berbasis SfM.",
]
for i, t in enumerate(tujuan, 1):
    add_numbered(t, i)

add_page_break()

# ============================================================
# BAB II PEMBAHASAN
# ============================================================
add_heading_center("BAB II", size=14)
add_heading_center("PEMBAHASAN", size=14, space_after=18)

add_paragraph_justify(
    "Pembahasan dalam bab ini disusun dengan mengacu pada lima jurnal inti "
    "(core references) yang menjadi patokan isi, yaitu: (1) Westoby et al. "
    "(2012) sebagai dasar konsep SfM, (2) Skarlatos et al. (2012) untuk "
    "metode terbuka pemodelan 3D situs bawah air, (3) McCarthy & Benjamin "
    "(2014) untuk perekaman situs arkeologi bawah air pada kondisi "
    "visibilitas rendah, (4) Burns et al. (2015) untuk integrasi SfM dengan "
    "perangkat lunak geospasial pada pemetaan terumbu karang, dan "
    "(5) Yamafune et al. (2017) untuk fotogrametri multi-citra pada bangkai "
    "kapal. Kelima jurnal inti tersebut didukung oleh literatur tambahan "
    "untuk memperkaya pembahasan."
)

# ---- 2.1 ----
add_heading_left("2.1 Pengertian Fotogrametri Bawah Air "
                 "(Underwater Photogrammetry)")
add_paragraph_justify(
    "Fotogrametri (photogrammetry) didefinisikan sebagai ilmu dan teknik "
    "untuk memperoleh informasi geometri (bentuk, ukuran, dan posisi) suatu "
    "objek melalui pengukuran pada citra fotografis. Apabila objek yang "
    "dipetakan berada di dalam air, maka teknik ini disebut sebagai "
    "fotogrametri bawah air (underwater photogrammetry). Pada dasarnya, "
    "fotogrametri bawah air merupakan perluasan dari fotogrametri close-range, "
    "namun dengan tantangan tambahan akibat sifat fisik media air."
)
add_paragraph_justify(
    "McCarthy & Benjamin (2014) menjelaskan bahwa fotogrametri bawah air "
    "merupakan metode dokumentasi metrik yang relatif murah, non-destruktif, "
    "dan dapat menghasilkan model 3D resolusi tinggi serta ortofoto bawah air "
    "untuk berbagai keperluan. Skarlatos et al. (2012) menambahkan bahwa "
    "fotogrametri bawah air sangat sesuai untuk pemodelan objek arkeologi "
    "yang sensitif terhadap gangguan fisik, karena akuisisinya dilakukan "
    "tanpa menyentuh objek. Sementara itu, Burns et al. (2015) menggunakan "
    "fotogrametri bawah air untuk mengukur kompleksitas struktural terumbu "
    "karang secara kuantitatif, dan Yamafune et al. (2017) menerapkannya "
    "untuk merekonstruksi situs bangkai kapal."
)
add_paragraph_justify(
    "Karakteristik utama yang membedakan fotogrametri bawah air dari "
    "fotogrametri konvensional di darat adalah:"
)
karakteristik = [
    "Adanya media perambatan ganda (udara–housing kamera–air) yang "
    "menimbulkan refraksi sehingga panjang fokus efektif dan distorsi lensa "
    "berubah saat kamera dimasukkan ke dalam air.",
    "Penyerapan cahaya yang bergantung pada panjang gelombang sehingga warna "
    "mengalami distorsi (kanal merah hilang lebih dulu, diikuti oranye dan "
    "kuning, sehingga citra cenderung kehijauan/kebiruan).",
    "Hamburan cahaya (scattering) akibat partikel tersuspensi yang menurunkan "
    "kontras dan ketajaman citra.",
    "Keterbatasan jarak pandang (visibility) dan keterbatasan waktu "
    "penyelaman akibat batas keamanan penyelam.",
    "Kesulitan dalam menempatkan Ground Control Point (GCP) dan referensi "
    "geodetik karena tidak dapat menggunakan GNSS secara langsung di bawah "
    "air.",
]
for k in karakteristik:
    add_bullet(k)

# ---- 2.2 ----
add_heading_left("2.2 Pengertian SfM dan Fungsinya untuk Pemetaan Objek "
                 "Permukaan Bawah Air")
add_paragraph_justify(
    "Structure-from-Motion (SfM) adalah teknik computer vision dan "
    "fotogrametri yang merekonstruksi struktur 3D suatu scene serta "
    "posisi/orientasi kamera secara simultan dari serangkaian citra 2D yang "
    "diambil dari sudut pandang berbeda. Westoby et al. (2012) menyatakan "
    "bahwa keunggulan utama SfM dibanding fotogrametri klasik adalah "
    "kemampuan self-calibration dan estimasi pose kamera secara otomatis "
    "menggunakan feature matching, sehingga tidak memerlukan kamera "
    "ter-kalibrasi penuh maupun posisi pemotretan yang diketahui sebelumnya."
)
add_paragraph_justify(
    "Pada konteks pemetaan objek permukaan bawah air, metode SfM memberikan "
    "fungsi-fungsi penting yang dapat dirinci berdasarkan jenis objeknya:"
)

add_heading_left("a. Palung dan Morfologi Dasar Laut", bold=True,
                 space_before=6)
add_paragraph_justify(
    "Untuk palung dangkal dan morfologi dasar laut pada perairan yang dapat "
    "dijangkau penyelam atau ROV, SfM digunakan untuk menghasilkan Digital "
    "Elevation Model (DEM)/Digital Bathymetric Model (DBM) dengan resolusi "
    "milimeter–sentimeter. Hasil ini melengkapi survei multibeam echosounder "
    "yang umumnya memiliki resolusi puluhan sentimeter hingga meter."
)

add_heading_left("b. Terumbu Karang", bold=True, space_before=6)
add_paragraph_justify(
    "Burns et al. (2015) menerapkan SfM untuk merekonstruksi struktur 3D "
    "terumbu karang dan menghitung indikator kompleksitas habitat seperti "
    "rugosity, surface complexity, dan vector dispersion. Pemetaan SfM "
    "memungkinkan monitoring perubahan terumbu karang secara temporal dengan "
    "presisi tinggi, yang sangat penting untuk konservasi ekosistem laut."
)

add_heading_left("c. Bangkai Kapal dan Harta Karun (Arkeologi Maritim)",
                 bold=True, space_before=6)
add_paragraph_justify(
    "Yamafune et al. (2017) dan Skarlatos et al. (2012) menunjukkan bahwa "
    "SfM efektif untuk dokumentasi non-destruktif situs bangkai kapal "
    "(shipwreck) dan artefak arkeologi bawah air. McCarthy & Benjamin (2014) "
    "membuktikan SfM masih memberikan hasil baik bahkan pada kondisi "
    "visibilitas rendah, asalkan strategi pemotretan dan pencahayaan diatur "
    "dengan tepat. Hasil rekonstruksi 3D dapat digunakan untuk analisis "
    "konstruksi kapal, identifikasi muatan/harta karun, hingga pembuatan "
    "replika digital untuk publikasi dan museum virtual."
)

add_heading_left("d. Patung-Patung Bawah Air", bold=True, space_before=6)
add_paragraph_justify(
    "Patung bawah air, baik berupa peninggalan sejarah (seperti situs "
    "Heracleion di Mesir) maupun instalasi modern (seperti Underwater "
    "Sculpture Park di Grenada atau MUSAN di Cyprus), dapat direkonstruksi "
    "secara presisi menggunakan SfM. Karakteristik patung yang umumnya kaya "
    "tekstur sangat sesuai dengan algoritma SfM yang berbasis pencocokan "
    "fitur (feature matching). Hasilnya berupa model 3D bertekstur yang "
    "dapat digunakan untuk dokumentasi konservasi, pengukuran dimensi, dan "
    "kebutuhan pariwisata virtual."
)

add_paragraph_justify(
    "Secara umum, fungsi SfM untuk pemetaan objek permukaan bawah air "
    "meliputi: (1) pembuatan model 3D bertekstur, (2) pembuatan ortomosaik "
    "untuk pemetaan area luas, (3) pembuatan DEM/DBM untuk batimetri "
    "perairan dangkal, (4) ekstraksi indikator morfometrik kuantitatif "
    "(luas, volume, rugosity), serta (5) monitoring perubahan objek dari "
    "waktu ke waktu (multi-temporal monitoring)."
)

# ---- 2.3 ----
add_heading_left("2.3 Spesifikasi dan Tipe Peralatan/Kamera/Hardware")
add_paragraph_justify(
    "Pemilihan peralatan akuisisi sangat menentukan kualitas hasil "
    "rekonstruksi SfM. Berdasarkan kelima jurnal inti dan literatur "
    "pendukung, tipe perangkat keras yang umum digunakan untuk pemetaan "
    "objek permukaan bawah air berbasis SfM adalah sebagai berikut."
)

add_heading_left("a. Kamera DSLR/Mirrorless dengan Underwater Housing",
                 bold=True, space_before=6)
add_paragraph_justify(
    "Kamera profesional seperti Nikon D7000/D850, Canon EOS 5D Mark IV, "
    "atau Sony A7 series dipasangkan dengan housing aluminium/akrilik "
    "(merek Nauticam, Ikelite, Aquatica). Skarlatos et al. (2012) "
    "menggunakan DSLR Nikon dengan housing untuk pemodelan kapal karam, "
    "menghasilkan akurasi sub-sentimeter. Lensa wide-angle (16–35 mm) "
    "umumnya dipakai bersama dome port untuk meminimalkan distorsi "
    "refraksi. Sensor full-frame atau APS-C dengan resolusi 24–45 MP "
    "memberikan dynamic range tinggi dan noise rendah pada ISO menengah."
)

add_heading_left("b. Kamera Aksi (Action Camera)", bold=True, space_before=6)
add_paragraph_justify(
    "GoPro HERO series (HERO4 hingga HERO12) merupakan pilihan populer "
    "karena ukurannya kecil, harga relatif terjangkau, dan housing tahan "
    "air bawaan. Yamafune et al. (2017) memanfaatkan rig multi-kamera "
    "GoPro untuk akuisisi cepat pada situs bangkai kapal. Studi pendukung "
    "(2019) pada underwater 3D reconstruction dengan GoPro HERO4 "
    "menunjukkan model 3D yang memadai dapat dihasilkan apabila workflow "
    "akuisisi diatur dengan baik (overlap ≥ 70%, mode foto bukan video, "
    "pengaturan lensa linear/wide tanpa distorsi fisheye)."
)

add_heading_left("c. Kamera 360° (Spherical Camera)", bold=True,
                 space_before=6)
add_paragraph_justify(
    "Insta360 X3/X4, GoPro MAX, atau Ricoh Theta efektif untuk pemetaan "
    "ruang tertutup seperti gua bawah air dan interior kapal karam, karena "
    "satu kali pengambilan dapat mencakup seluruh sudut pandang. "
    "Pendekatan ini sangat membantu pada situs sempit seperti palung dan "
    "lorong kapal."
)

add_heading_left("d. UAV/Drone dengan RTK GNSS", bold=True, space_before=6)
add_paragraph_justify(
    "Untuk perairan dangkal dan jernih, UAV seperti DJI Phantom 4 RTK, "
    "Mavic 3 Enterprise, atau Matrice 300 RTK digunakan untuk through-water "
    "photogrammetry, yaitu memetakan objek bawah air dari atas permukaan. "
    "Akurasi posisi sentimeter dari RTK memungkinkan pemetaan tanpa GCP "
    "bawah air, terutama untuk pemetaan terumbu karang dangkal dan situs "
    "arkeologi pantai."
)

add_heading_left("e. ROV/AUV", bold=True, space_before=6)
add_paragraph_justify(
    "Remotely Operated Vehicle (ROV) seperti BlueROV2 dan Autonomous "
    "Underwater Vehicle (AUV) digunakan untuk akuisisi pada kedalaman "
    "besar (lebih dari batas penyelaman penyelam SCUBA), atau pada area "
    "yang luas. Biasanya ROV/AUV dilengkapi dual kamera (stereo) dan "
    "lampu LED untuk pencahayaan tambahan."
)

add_heading_left("f. Peralatan Pendukung", bold=True, space_before=6)
pendukung = [
    "Lampu strobe/LED bawah air untuk meningkatkan intensitas dan "
    "mengurangi color cast.",
    "Color calibration chart (X-Rite ColorChecker, DGK Macbeth) untuk "
    "koreksi warna pra-pengolahan.",
    "Scale bar dengan coded targets (Agisoft scale bar, CHI scale bar) "
    "untuk pemberian skala metrik.",
    "Ground Control Point (GCP) bawah air berbahan tahan korosi.",
    "Workstation pengolahan dengan GPU minimal RTX 3060 dan RAM 32 GB ke "
    "atas untuk pemrosesan dataset besar.",
]
for p_ in pendukung:
    add_bullet(p_)

# ---- 2.4 ----
add_heading_left("2.4 Algoritma yang Dibandingkan dengan Metode SfM")
add_paragraph_justify(
    "Pipeline SfM secara umum terdiri dari tahapan feature detection, "
    "feature matching, robust estimation, bundle adjustment, dan multi-view "
    "stereo (MVS). Untuk pemetaan objek permukaan bawah air, terdapat "
    "beberapa algoritma alternatif maupun pelengkap yang relevan untuk "
    "dibandingkan dengan SfM."
)

add_heading_left("a. Algoritma Inti pada Pipeline SfM", bold=True,
                 space_before=6)
algoritma_fd = [
    "SIFT (Scale-Invariant Feature Transform) — paling banyak dipakai, "
    "robust terhadap perubahan skala dan rotasi; menjadi default pada "
    "Agisoft Metashape dan COLMAP.",
    "SURF (Speeded-Up Robust Features) — versi lebih cepat dari SIFT.",
    "ORB (Oriented FAST and Rotated BRIEF) — ringan, cocok untuk "
    "real-time pada ROV.",
    "AKAZE — bekerja baik pada citra blur dan low-contrast, sering "
    "memberi hasil lebih baik di lingkungan bawah air.",
    "Learned features (SuperPoint, DISK, R2D2) — pendekatan deep learning "
    "yang lebih tahan terhadap hamburan cahaya.",
    "RANSAC untuk eliminasi outlier dan bundle adjustment untuk "
    "optimisasi parameter kamera dan titik 3D secara simultan.",
]
for a in algoritma_fd:
    add_bullet(a)

add_heading_left("b. Algoritma Pembanding terhadap SfM", bold=True,
                 space_before=6)
add_paragraph_justify(
    "Beberapa metode rekonstruksi 3D bawah air lain yang dapat "
    "dibandingkan dengan SfM antara lain:"
)
pembanding = [
    "Stereo Photogrammetry Klasik (Stereo Vision) — menggunakan dua kamera "
    "ter-kalibrasi penuh dengan baseline tetap, akurasi metrik tinggi "
    "tetapi kurang fleksibel dibanding SfM.",
    "Multibeam Echosounder (MBES) — pemetaan batimetri akustik berbasis "
    "gelombang suara, jangkauan luas namun resolusi tipikal puluhan "
    "sentimeter hingga meter, kurang detail untuk objek kecil.",
    "Side-Scan Sonar — menghasilkan citra akustik dasar laut yang luas, "
    "tetapi tanpa informasi 3D presisi.",
    "Underwater Laser Scanning (LiDAR Bawah Air) — akurasi sangat tinggi "
    "(milimeter), namun harga perangkat sangat mahal dan terbatas pada "
    "operator profesional.",
    "Structured Light Scanning (Fringe Projection) — akurasi sub-milimeter "
    "untuk objek kecil, namun jangkauan terbatas dan sensitif terhadap "
    "turbiditas air.",
    "Refractive Bundle Adjustment / Refractive SfM — varian SfM yang "
    "memodelkan refraksi pada antarmuka air–housing secara eksplisit, "
    "memberikan akurasi metrik lebih baik dibanding SfM standar.",
    "Pendekatan Deep Learning (NeRF, 3D Gaussian Splatting) — pendekatan "
    "neural rendering yang menghasilkan visual sangat halus, tetapi belum "
    "sepenuhnya metrik dan masih dalam tahap riset.",
]
for p_ in pembanding:
    add_bullet(p_)

add_paragraph_justify(
    "Dibandingkan dengan algoritma di atas, SfM memiliki keunggulan pada "
    "fleksibilitas akuisisi (kamera tunggal, bebas posisi), self-calibration, "
    "biaya rendah, serta mampu menghasilkan output beragam (model 3D, "
    "ortomosaik, DEM). Namun SfM lebih sensitif terhadap kondisi citra "
    "(tekstur, kontras, pencahayaan) dan refraksi pada antarmuka media."
)

# ---- 2.5 ----
add_heading_left("2.5 Aplikasi/Software yang Digunakan dan Tahapan "
                 "Pengolahannya")
add_paragraph_justify(
    "Beberapa perangkat lunak yang umum digunakan untuk pipeline SfM bawah "
    "air, baik komersial maupun open-source, antara lain:"
)

add_heading_left("a. Agisoft Metashape (sebelumnya PhotoScan)", bold=True,
                 space_before=6)
add_paragraph_justify(
    "Software komersial paling populer untuk fotogrametri bawah air, "
    "digunakan oleh Burns et al. (2015), Yamafune et al. (2017), dan "
    "McCarthy & Benjamin (2014). Memiliki antarmuka user-friendly, "
    "dukungan kamera fisheye/spherical, serta fitur lens calibration "
    "internal."
)

add_heading_left("b. RealityCapture", bold=True, space_before=6)
add_paragraph_justify(
    "Dikenal sangat cepat berkat akselerasi GPU, mendukung pencampuran "
    "citra dan laser scan. Cocok untuk dataset besar pada pemetaan terumbu "
    "karang dan situs arkeologi skala luas."
)

add_heading_left("c. Pix4Dmapper / Pix4Dmatic", bold=True, space_before=6)
add_paragraph_justify(
    "Banyak digunakan untuk through-water photogrammetry dengan UAV RTK, "
    "menghasilkan ortomosaik dan DEM perairan dangkal."
)

add_heading_left("d. COLMAP (open-source)", bold=True, space_before=6)
add_paragraph_justify(
    "Pipeline SfM + MVS gratis dan modular. Banyak dipakai untuk eksperimen "
    "ilmiah karena mendukung kustomisasi feature extractor (mengganti SIFT "
    "dengan SuperPoint, misalnya)."
)

add_heading_left("e. MicMac dan OpenMVG + OpenMVS (open-source)", bold=True,
                 space_before=6)
add_paragraph_justify(
    "Alternatif open-source. MicMac dikembangkan oleh IGN Prancis dan "
    "banyak digunakan dalam riset arkeologi bawah air, termasuk pada studi "
    "Skarlatos et al. (2012)."
)

add_heading_left("f. Tahapan Pengolahan Umum", bold=True, space_before=6)
tahapan = [
    "Akuisisi citra dengan overlap 60–80% dan multi-arah (linear + cross "
    "strips), serta pengambilan dari beberapa ketinggian/sudut.",
    "Pra-pemrosesan citra: dehazing, white balance, color restoration, "
    "denoising untuk memperbaiki kualitas citra bawah air.",
    "Kalibrasi kamera (in-air calibration) yang kemudian disesuaikan untuk "
    "lingkungan underwater, atau self-calibration di software.",
    "Image alignment (tahap SfM): feature detection (SIFT/AKAZE), "
    "matching, dan bundle adjustment menghasilkan sparse cloud dan pose "
    "kamera.",
    "Penambahan GCP/scale bar untuk pemberian skala dan georeferensi.",
    "Build dense point cloud (MVS) dengan parameter kualitas medium–ultra "
    "sesuai kebutuhan.",
    "Pembentukan mesh (Poisson, Delaunay) dan tekstur dari foto asli.",
    "Pembuatan output: ortomosaik, DEM/DTM/DBM, model 3D (OBJ, PLY, FBX).",
    "Validasi akurasi melalui RMSE pada checkpoint atau perbandingan "
    "dengan pengukuran independen (misal pita ukur, tape measure, atau "
    "trilateration bawah air).",
]
for i, t in enumerate(tahapan, 1):
    add_numbered(t, i)

# ---- 2.6 ----
add_heading_left("2.6 Hasil Pengolahan dan Perbandingannya")
add_paragraph_justify(
    "Berdasarkan kajian terhadap kelima jurnal inti dan literatur "
    "pendukung, hasil pengolahan SfM bawah air bervariasi tergantung pada "
    "kombinasi hardware, software, dan kondisi lingkungan. Tabel 2.1 "
    "menunjukkan rangkuman perbandingan dari beberapa studi inti dan "
    "pendukung."
)

add_heading_left("Tabel 2.1 Perbandingan Hasil Studi Pemetaan Objek "
                 "Permukaan Bawah Air Berbasis SfM", bold=True,
                 space_before=12, space_after=6)

table = doc.add_table(rows=1, cols=6)
table.style = "Light Grid Accent 1"
table.alignment = WD_ALIGN_PARAGRAPH.CENTER
hdr = table.rows[0].cells
headers = ["Studi/Penulis", "Objek", "Hardware", "Software/Algoritma",
           "Hasil/Akurasi", "Aplikasi"]
for i, h in enumerate(headers):
    hdr[i].text = ""
    p = hdr[i].paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(h)
    run.bold = True
    run.font.size = Pt(10)
    run.font.name = "Times New Roman"

rows = [
    [
        "Westoby et al. (2012)",
        "Lanskap geomorfologi (acuan dasar SfM)",
        "DSLR konsumen",
        "SfM klasik + SIFT + Bundle Adjustment",
        "Akurasi cm; sebanding dengan TLS pada area kecil",
        "Acuan dasar SfM untuk geosains",
    ],
    [
        "Skarlatos et al. (2012)",
        "Bangkai kapal & artefak arkeologi",
        "DSLR + housing + tape trilateration",
        "PhotoModeler/PhotoScan, Bundle Adjustment",
        "RMSE ±2 cm",
        "Pemodelan 3D situs arkeologi bawah air",
    ],
    [
        "McCarthy & Benjamin (2014)",
        "Situs arkeologi bawah air (low visibility)",
        "DSLR Nikon + housing",
        "Agisoft PhotoScan, SIFT + BA",
        "Akurasi sub-cm pada artefak",
        "Arkeologi maritim visibilitas rendah",
    ],
    [
        "Burns et al. (2015)",
        "Terumbu karang",
        "DSLR + housing dome port",
        "Agisoft PhotoScan + GIS",
        "Resolusi mm–cm; kuantifikasi rugosity & 3D complexity",
        "Monitoring ekosistem terumbu karang",
    ],
    [
        "Yamafune et al. (2017)",
        "Bangkai kapal (shipwreck)",
        "GoPro HERO4 multi-camera rig + DSLR",
        "Agisoft PhotoScan, SIFT + RANSAC + Dense MVS",
        "Model 3D situs arkeologi; RMSE 5–10 cm",
        "Dokumentasi shipwreck & harta karun",
    ],
    [
        "Studi pendukung — UAS RTK (2023)",
        "Situs arkeologi Romawi (perairan dangkal)",
        "DJI Phantom 4 RTK",
        "Pix4Dmapper, SfM + koreksi refraksi",
        "Akurasi vertikal 10–20 cm",
        "Batimetri arkeologi pantai",
    ],
    [
        "Studi pendukung — Refractive SfM (2024)",
        "Objek metrologi bawah air",
        "Stereo camera + flat port",
        "COLMAP modifikasi, Refractive Bundle Adjustment",
        "Reduksi error refraksi hingga 60%",
        "Pengukuran metrik presisi tinggi",
    ],
    [
        "Studi pendukung — DL Coral Reef (2025)",
        "Terumbu karang low-texture",
        "Underwater video",
        "COLMAP + NeRF / 3D Gaussian Splatting",
        "PSNR > 30 dB; visual halus",
        "Monitoring terumbu karang lanjutan",
    ],
]

for row_data in rows:
    row = table.add_row()
    for i, val in enumerate(row_data):
        cell = row.cells[i]
        cell.text = ""
        para = cell.paragraphs[0]
        para.paragraph_format.first_line_indent = Cm(0)
        para.paragraph_format.line_spacing = 1.15
        para.paragraph_format.space_after = Pt(0)
        run = para.add_run(val)
        run.font.size = Pt(9)
        run.font.name = "Times New Roman"

widths = [Cm(2.6), Cm(2.6), Cm(2.4), Cm(3.0), Cm(3.0), Cm(2.8)]
for row in table.rows:
    for i, cell in enumerate(row.cells):
        cell.width = widths[i]

doc.add_paragraph()
add_paragraph_justify(
    "Dari tabel di atas terlihat bahwa kombinasi DSLR + housing dome port + "
    "Agisoft Metashape masih menjadi standar emas (gold standard) dengan "
    "akurasi sub-sentimeter, sebagaimana ditunjukkan oleh Skarlatos et al. "
    "(2012), McCarthy & Benjamin (2014), dan Burns et al. (2015). Kamera "
    "aksi seperti GoPro yang digunakan oleh Yamafune et al. (2017) "
    "memberikan kompromi yang baik antara biaya dan kualitas, dengan akurasi "
    "tipikal beberapa sentimeter. Pendekatan refractive SfM dan deep "
    "learning menjadi tren yang menjanjikan untuk meningkatkan akurasi pada "
    "kondisi ekstrem dan low-texture."
)

# ---- 2.7 ----
add_heading_left("2.7 Kelebihan dan Kekurangan dari Setiap Pendekatan")
add_paragraph_justify(
    "Setiap kombinasi perangkat keras, perangkat lunak, dan algoritma "
    "memiliki kelebihan dan kekurangan yang perlu dipertimbangkan dalam "
    "pemilihan workflow pemetaan objek permukaan bawah air."
)

# --- Hardware ---
add_heading_left("a. Hardware", bold=True, space_before=6)

table2 = doc.add_table(rows=1, cols=3)
table2.style = "Light Grid Accent 1"
hdr2 = table2.rows[0].cells
for i, h in enumerate(["Tipe Hardware", "Kelebihan", "Kekurangan"]):
    hdr2[i].text = ""
    p = hdr2[i].paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(h)
    run.bold = True
    run.font.size = Pt(10)
    run.font.name = "Times New Roman"

hw_rows = [
    ["DSLR/Mirrorless + housing",
     "Resolusi tinggi, dynamic range besar, lensa interchangeable, "
     "akurasi sub-cm.",
     "Mahal, berat, butuh keahlian fotografi bawah air."],
    ["Action camera (GoPro)",
     "Murah, ringkas, mudah digunakan, housing built-in.",
     "Distorsi fisheye, sensor kecil, noise tinggi pada low-light."],
    ["Kamera 360°",
     "Cepat, satu pass meliputi seluruh sudut, ideal untuk gua.",
     "Resolusi per sudut rendah, kualitas stitching terbatas."],
    ["UAV RTK",
     "Akurasi geodetik tinggi, area luas dalam waktu singkat.",
     "Hanya untuk perairan dangkal & jernih, terbatas oleh angin/cuaca."],
    ["ROV/AUV",
     "Mampu menjangkau kedalaman besar, akuisisi otomatis.",
     "Investasi tinggi, butuh operator ahli."],
]
for row_data in hw_rows:
    row = table2.add_row()
    for i, val in enumerate(row_data):
        cell = row.cells[i]
        cell.text = ""
        para = cell.paragraphs[0]
        para.paragraph_format.first_line_indent = Cm(0)
        para.paragraph_format.line_spacing = 1.15
        run = para.add_run(val)
        run.font.size = Pt(10)
        run.font.name = "Times New Roman"

doc.add_paragraph()

# --- Software ---
add_heading_left("b. Software", bold=True, space_before=6)
table3 = doc.add_table(rows=1, cols=3)
table3.style = "Light Grid Accent 1"
hdr3 = table3.rows[0].cells
for i, h in enumerate(["Software", "Kelebihan", "Kekurangan"]):
    hdr3[i].text = ""
    p = hdr3[i].paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(h)
    run.bold = True
    run.font.size = Pt(10)
    run.font.name = "Times New Roman"

sw_rows = [
    ["Agisoft Metashape",
     "User-friendly, dokumentasi luas, support fisheye/spherical.",
     "Berbayar, kurang transparan dalam parameter algoritma."],
    ["RealityCapture",
     "Sangat cepat, GPU-based, integrasi laser scan.",
     "Lisensi mahal, kebutuhan GPU tinggi."],
    ["Pix4D",
     "Terintegrasi UAV workflow, dukungan RTK.",
     "Kurang fleksibel untuk close-range bawah air."],
    ["COLMAP",
     "Open-source, modular, dapat dikustomisasi.",
     "Antarmuka teknis, kurva belajar curam."],
    ["MicMac / OpenMVG+OpenMVS",
     "Open-source, banyak pilihan algoritma.",
     "Konfigurasi rumit, dokumentasi tersebar."],
]
for row_data in sw_rows:
    row = table3.add_row()
    for i, val in enumerate(row_data):
        cell = row.cells[i]
        cell.text = ""
        para = cell.paragraphs[0]
        para.paragraph_format.first_line_indent = Cm(0)
        para.paragraph_format.line_spacing = 1.15
        run = para.add_run(val)
        run.font.size = Pt(10)
        run.font.name = "Times New Roman"

doc.add_paragraph()

# --- Algoritma ---
add_heading_left("c. Algoritma", bold=True, space_before=6)
table4 = doc.add_table(rows=1, cols=3)
table4.style = "Light Grid Accent 1"
hdr4 = table4.rows[0].cells
for i, h in enumerate(["Algoritma", "Kelebihan", "Kekurangan"]):
    hdr4[i].text = ""
    p = hdr4[i].paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(h)
    run.bold = True
    run.font.size = Pt(10)
    run.font.name = "Times New Roman"

alg_rows = [
    ["SIFT", "Robust, scale & rotation invariant.",
     "Lambat pada citra besar."],
    ["ORB", "Cepat, ringan, cocok real-time.",
     "Kurang robust pada perubahan iluminasi besar."],
    ["AKAZE", "Baik untuk citra blur dan low-contrast bawah air.",
     "Lebih lambat dari ORB."],
    ["SuperPoint/LightGlue", "Akurasi tinggi pada kondisi sulit.",
     "Butuh GPU, model besar."],
    ["RANSAC", "Efektif menghilangkan outlier.",
     "Sensitif terhadap parameter threshold."],
    ["SGM (MVS)", "Kualitas dense cloud baik.",
     "Konsumsi memori tinggi."],
    ["Refractive Bundle Adjustment",
     "Akurasi metrik tinggi pada bawah air.",
     "Implementasi rumit, butuh kalibrasi housing."],
    ["NeRF / 3D Gaussian Splatting",
     "Rekonstruksi visual sangat halus.",
     "Belum metrik, butuh GPU besar, baru tahap riset."],
]
for row_data in alg_rows:
    row = table4.add_row()
    for i, val in enumerate(row_data):
        cell = row.cells[i]
        cell.text = ""
        para = cell.paragraphs[0]
        para.paragraph_format.first_line_indent = Cm(0)
        para.paragraph_format.line_spacing = 1.15
        run = para.add_run(val)
        run.font.size = Pt(10)
        run.font.name = "Times New Roman"

doc.add_paragraph()

# --- Ringkasan kelebihan/kekurangan SfM ---
add_heading_left("d. Ringkasan Kelebihan dan Kekurangan Metode SfM",
                 bold=True, space_before=6)
add_paragraph_justify(
    "Kelebihan metode SfM untuk pemetaan objek permukaan bawah air:"
)
kelebihan = [
    "Biaya akuisisi relatif rendah dibanding multibeam echosounder atau "
    "LiDAR bawah air.",
    "Fleksibel: dapat menggunakan berbagai jenis kamera (DSLR, GoPro, "
    "drone, 360°).",
    "Self-calibration sehingga tidak selalu butuh kamera ter-kalibrasi "
    "penuh.",
    "Menghasilkan beragam output: model 3D, ortomosaik, DEM/DBM, mesh "
    "tertekstur.",
    "Non-destruktif, ideal untuk situs arkeologi (bangkai kapal, harta "
    "karun, patung) dan ekosistem sensitif (terumbu karang).",
    "Resolusi spasial tinggi (mm–cm) pada area lokal.",
    "Mudah diintegrasikan dengan GIS untuk analisis spasial lanjutan.",
]
for k in kelebihan:
    add_bullet(k)

add_paragraph_justify(
    "Kekurangan metode SfM untuk pemetaan objek permukaan bawah air:"
)
kekurangan = [
    "Sangat bergantung pada kualitas citra (kontras, tekstur, "
    "pencahayaan).",
    "Refraksi pada antarmuka air-housing-udara dapat menyebabkan distorsi "
    "geometris bila tidak dikoreksi.",
    "Performa menurun pada perairan keruh (turbid) dengan jarak pandang "
    "rendah.",
    "Daerah low-texture (pasir, dinding karang halus, lumpur) sulit "
    "di-match feature-nya.",
    "Pemberian skala dan georeferensi membutuhkan GCP atau scale bar "
    "fisik di bawah air.",
    "Kebutuhan komputasi tinggi (RAM besar, GPU) untuk dataset masif.",
    "Hasil dapat bervariasi tergantung pengaturan akuisisi dan parameter "
    "software.",
    "Belum ada standar baku akurasi yang seragam antar studi.",
]
for k in kekurangan:
    add_bullet(k)

add_page_break()

# ============================================================
# BAB III PENUTUP
# ============================================================
add_heading_center("BAB III", size=14)
add_heading_center("PENUTUP", size=14, space_after=18)

# ---- 3.1 Kesimpulan (sesuai 3 tujuan) ----
add_heading_left("3.1 Kesimpulan")
add_paragraph_justify(
    "Berdasarkan pembahasan pada bab sebelumnya, dapat ditarik kesimpulan "
    "yang menjawab ketiga tujuan pembahasan sebagai berikut:"
)
kesimpulan = [
    "Fotogrametri bawah air adalah teknik perolehan informasi geometri "
    "objek dari citra fotografis pada lingkungan akuatik, yang "
    "menghadapi tantangan refraksi, hamburan cahaya, dan visibilitas "
    "rendah. Structure-from-Motion (SfM) merupakan metode yang "
    "merekonstruksi struktur 3D dan posisi kamera secara simultan dari "
    "serangkaian citra 2D dengan kemampuan self-calibration. Pada "
    "pemetaan objek permukaan bawah air, SfM berfungsi untuk menghasilkan "
    "model 3D bertekstur, ortomosaik, dan DEM/DBM untuk berbagai objek "
    "seperti palung dan morfologi dasar laut, terumbu karang (Burns et "
    "al., 2015), bangkai kapal dan harta karun (Skarlatos et al., 2012; "
    "McCarthy & Benjamin, 2014; Yamafune et al., 2017), serta "
    "patung-patung bawah air.",

    "Hardware yang dapat digunakan beragam, mulai dari DSLR/mirrorless "
    "dengan housing dome port, kamera aksi (GoPro), kamera 360°, UAV RTK "
    "untuk through-water photogrammetry, hingga ROV/AUV. Algoritma inti "
    "pada pipeline SfM meliputi feature detection (SIFT, AKAZE, "
    "SuperPoint), matching, RANSAC, bundle adjustment (termasuk varian "
    "refractive), serta MVS (SGM, MVSNet) untuk dense reconstruction, "
    "yang dapat dibandingkan dengan stereo photogrammetry, multibeam "
    "echosounder, side-scan sonar, underwater LiDAR, dan structured "
    "light scanning. Perangkat lunak yang umum digunakan adalah Agisoft "
    "Metashape, RealityCapture, Pix4D, COLMAP, dan MicMac, dengan "
    "tahapan pengolahan meliputi akuisisi, pra-pemrosesan citra, "
    "alignment, dense matching, mesh & texture, hingga pembuatan "
    "ortomosaik/DEM dan validasi akurasi.",

    "Hasil studi menunjukkan akurasi SfM bawah air berkisar dari "
    "sub-sentimeter (DSLR + Metashape pada Skarlatos et al., 2012, "
    "McCarthy & Benjamin, 2014, dan Burns et al., 2015) hingga "
    "5–10 cm (GoPro pada Yamafune et al., 2017) dan 10–20 cm pada UAS "
    "RTK untuk perairan dangkal. Setiap kombinasi hardware-software-"
    "algoritma memiliki trade-off antara biaya, kemudahan penggunaan, "
    "akurasi, dan robustness. Tidak ada solusi tunggal yang ideal untuk "
    "semua kasus pemetaan objek permukaan bawah air; pemilihan workflow "
    "harus disesuaikan dengan jenis objek (palung, terumbu karang, "
    "bangkai kapal, atau patung), kondisi perairan, target akurasi, dan "
    "anggaran.",
]
for i, k in enumerate(kesimpulan, 1):
    add_numbered(k, i)

# ---- 3.2 Saran ----
add_heading_left("3.2 Saran")
saran = [
    "Untuk penelitian/tugas akhir tingkat sarjana, kombinasi GoPro/action "
    "camera dengan Agisoft Metashape atau COLMAP sudah memadai sebagai "
    "entry point dengan biaya rendah, mengikuti pendekatan Yamafune et "
    "al. (2017).",
    "Untuk akurasi sub-sentimeter pada objek bernilai tinggi seperti "
    "harta karun atau patung bawah air bersejarah, disarankan menggunakan "
    "DSLR/mirrorless dengan dome port serta kalibrasi kamera in-air dan "
    "in-water, sebagaimana praktik Skarlatos et al. (2012) dan "
    "McCarthy & Benjamin (2014).",
    "Pemberian skala dan georeferensi perlu didukung oleh scale bar "
    "berkode atau GCP bawah air dengan koordinat yang diukur menggunakan "
    "total station/GNSS pada permukaan air.",
    "Untuk perairan keruh, perlu dilakukan pra-pemrosesan citra "
    "(dehazing, white balance, denoising) sebelum masuk ke pipeline SfM.",
    "Studi lanjutan disarankan mengeksplorasi pendekatan refractive SfM "
    "dan deep learning (SuperPoint, NeRF, 3D Gaussian Splatting) untuk "
    "mengatasi keterbatasan SfM klasik pada kondisi ekstrem dan "
    "low-texture.",
    "Pengembangan standar akurasi dan validasi yang seragam pada "
    "fotogrametri bawah air masih menjadi kebutuhan akademik dan industri.",
]
for i, s in enumerate(saran, 1):
    add_numbered(s, i)

add_page_break()

# ============================================================
# DAFTAR PUSTAKA
# ============================================================
add_heading_center("DAFTAR PUSTAKA", size=14, space_after=18)

pustaka = [
    # ===== 5 jurnal acuan inti =====
    "Burns, J. H. R., Delparte, D., Gates, R. D., & Takabayashi, M. (2015). "
    "Integrating structure-from-motion photogrammetry with geospatial software "
    "as a novel technique for quantifying 3D ecological characteristics of "
    "coral reefs. PeerJ, 3, e1077. https://doi.org/10.7717/peerj.1077",

    "McCarthy, J., & Benjamin, J. (2014). Multi-image Photogrammetry for "
    "Underwater Archaeological Site Recording: An Accessible, Diver-Based "
    "Approach. Journal of Maritime Archaeology, 9(1), 95–114. "
    "https://doi.org/10.1007/s11457-014-9127-7",

    "Skarlatos, D., Demestiha, S., & Kiparissi, S. (2012). An 'Open' Method "
    "for 3D Modelling and Mapping in Underwater Archaeological Sites. "
    "International Journal of Heritage in the Digital Era, 1(1), 1–24. "
    "https://doi.org/10.1260/2047-4970.1.1.1",

    "Westoby, M. J., Brasington, J., Glasser, N. F., Hambrey, M. J., & "
    "Reynolds, J. M. (2012). 'Structure-from-Motion' photogrammetry: A "
    "low-cost, effective tool for geoscience applications. Geomorphology, "
    "179, 300–314. https://doi.org/10.1016/j.geomorph.2012.08.021",

    "Yamafune, K., Torres, R., & Castro, F. (2017). Multi-Image "
    "Photogrammetry to Record and Reconstruct Underwater Shipwreck Sites. "
    "Journal of Archaeological Method and Theory, 24(3), 703–725. "
    "https://doi.org/10.1007/s10816-016-9283-1",

    # ===== Pustaka pendukung =====
    "Agisoft. (2024). How to Process Underwater or Low-Light Images in "
    "Agisoft Metashape. Diakses dari "
    "https://www.agisoftmetashape.com/how-to-process-underwater-or-low-light-images-in-agisoft-metashape/",

    "Encyclopedia.pub. (2023). Drone Photogrammetry for Underwater Cultural "
    "Heritage Documentation. Diakses dari "
    "https://encyclopedia.pub/entry/history/show/126113",

    "Figueira, W., Ferrari, R., Weatherby, E., Porter, A., Hawes, S., & "
    "Byrne, M. (2015). Accuracy and Precision of Habitat Structural "
    "Complexity Metrics Derived from Underwater Photogrammetry. Remote "
    "Sensing, 7(12), 16883–16900. https://doi.org/10.3390/rs71215859",

    "Frontiers in Earth Science. (2023). Quick bathymetry mapping of a "
    "Roman archaeological site using RTK UAS-based photogrammetry. Diakses "
    "dari https://www.frontiersin.org/articles/10.3389/feart.2023.1183982",

    "Frontiers in Marine Science. (2020). Accurate Bathymetric Maps From "
    "Underwater Digital Imagery Without Ground Control. Diakses dari "
    "https://www.frontiersin.org/journals/marine-science/articles/10.3389/fmars.2020.00525/full",

    "Hydro-International. (2021). Underwater Metrology — Close Range "
    "Photogrammetry. Diakses dari "
    "https://www.hydro-international.com/content/article/underwater-metrology",

    "JoVE. (2021). A Field Primer for Monitoring Benthic Ecosystems Using "
    "Structure-From-Motion Photogrammetry. Journal of Visualized "
    "Experiments, 170, e61815. Diakses dari https://www.jove.com/t/61815",

    "Łuczyński, T., Pfingsthorn, M., & Birk, A. (2017). The Pinax-model for "
    "accurate and efficient refraction correction of underwater cameras in "
    "flat-pane housings. Ocean Engineering, 133, 9–22. "
    "https://doi.org/10.1016/j.oceaneng.2017.01.029",

    "Mantis Sub. (2024). Advances in photogrammetry reduce cost of "
    "underwater 3D modelling. InDepth Magazine. Diakses dari "
    "https://indepthmag.com/photogrammetry-underwater-3d-modelling/",

    "MDPI Sensors. (2023). A Combined Physical and Mathematical Calibration "
    "Method for Low-Cost Cameras in the Air and Underwater Environment. "
    "Sensors, 23(4), 2041. Diakses dari "
    "https://www.mdpi.com/1424-8220/23/4/2041",

    "ResearchGate. (2019). Underwater 3D Reconstruction Using SfM "
    "Photogrammetry With GoPro HERO4. Diakses dari "
    "https://www.researchgate.net/publication/339200450",

    "arXiv:1909.03583. (2019). Unified Underwater Structure-from-Motion. "
    "Diakses dari https://arxiv.org/abs/1909.03583",

    "arXiv:2403.08640. (2024). Refractive Structure-from-Motion Revisited. "
    "Diakses dari https://arxiv.org/html/2403.08640v3",

    "arXiv:2502.20154. (2025). Cutting-edge 3D reconstruction solutions for "
    "underwater coral reef images. Diakses dari "
    "https://arxiv.org/html/2502.20154v1",
]

# Daftar pustaka APA-style: hanging indent
for ref in pustaka:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(-1)
    p.paragraph_format.left_indent = Cm(1)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(ref)
    run.font.size = Pt(12)
    run.font.name = "Times New Roman"

# ---------- Save ----------
output_path = "/projects/sandbox/hqww/Makalah_SfM_Fotogrametri_Bawah_Air.docx"
doc.save(output_path)
print(f"Saved: {output_path}")
