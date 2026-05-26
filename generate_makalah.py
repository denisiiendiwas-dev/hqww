"""
Generator makalah .docx:
"Penerapan Teknik Fotogrametri Bawah Air Berbasis SfM
 untuk Pemetaan Objek Permukaan Bawah Air"
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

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


def add_heading_left(text, size=12, bold=True, italic=False, space_before=12, space_after=6):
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


def add_page_break():
    doc.add_page_break()


# ============================================================
# COVER
# ============================================================
for _ in range(3):
    doc.add_paragraph()

add_heading_center("MAKALAH", size=16)
add_heading_center("PENERAPAN TEKNIK FOTOGRAMETRI BAWAH AIR BERBASIS SfM", size=16)
add_heading_center("UNTUK PEMETAAN OBJEK PERMUKAAN BAWAH AIR", size=16, space_after=24)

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
    "karunia-Nya sehingga makalah berjudul \"Penerapan Teknik Fotogrametri Bawah "
    "Air Berbasis SfM untuk Pemetaan Objek Permukaan Bawah Air\" ini dapat "
    "diselesaikan tepat waktu. Makalah ini disusun sebagai kajian literatur "
    "terhadap perkembangan teknik fotogrametri, khususnya pada lingkungan bawah "
    "air dengan pendekatan Structure-from-Motion (SfM), yang saat ini menjadi "
    "salah satu topik penting dalam bidang geomatika, hidrografi, arkeologi "
    "maritim, ekologi laut, dan inspeksi struktur bawah air."
)
add_paragraph_justify(
    "Penulis menyadari bahwa makalah ini masih jauh dari sempurna. Oleh karena itu, "
    "kritik dan saran yang bersifat membangun sangat diharapkan untuk perbaikan di "
    "masa mendatang. Semoga makalah ini dapat bermanfaat bagi pembaca, terutama "
    "bagi mereka yang tertarik untuk mendalami fotogrametri bawah air."
)

doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p.paragraph_format.first_line_indent = Cm(0)
p.add_run("[Kota], 2026\n\nPenulis").font.size = Pt(12)

add_page_break()

# ============================================================
# DAFTAR ISI (manual)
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
    ("    2.1 Pengertian Fotogrametri Bawah Air", "3"),
    ("    2.2 Pengertian SfM dan Fungsinya pada Fotogrametri Bawah Air", "4"),
    ("    2.3 Spesifikasi dan Tipe Peralatan/Kamera/Hardware", "6"),
    ("    2.4 Algoritma yang Cocok untuk Metode SfM", "8"),
    ("    2.5 Aplikasi/Software dan Tahapan Pengolahan", "10"),
    ("    2.6 Hasil Pengolahan dan Perbandingan", "12"),
    ("    2.7 Kelebihan dan Kekurangan", "14"),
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

add_heading_left("1.1 Latar Belakang Masalah")
add_paragraph_justify(
    "Lingkungan bawah air menyimpan kekayaan informasi yang sangat besar, mulai "
    "dari ekosistem terumbu karang, padang lamun, biota laut, hingga peninggalan "
    "arkeologi maritim seperti kapal karam dan struktur kuno. Pemetaan dan "
    "dokumentasi 3D terhadap objek-objek tersebut menjadi kebutuhan penting bagi "
    "berbagai bidang seperti hidrografi, geodesi, biologi laut, arkeologi, hingga "
    "inspeksi struktur lepas pantai. Namun, akuisisi data secara langsung di bawah "
    "air memiliki banyak kendala teknis: keterbatasan waktu menyelam, jarak pandang "
    "yang rendah, distorsi warna akibat penyerapan cahaya, serta efek pembiasan "
    "(refraksi) ketika cahaya melewati antarmuka air–housing kamera–udara."
)
add_paragraph_justify(
    "Salah satu pendekatan yang berkembang pesat untuk mengatasi tantangan tersebut "
    "adalah fotogrametri bawah air berbasis Structure-from-Motion (SfM). Metode ini "
    "memungkinkan rekonstruksi geometri 3D objek hanya dari serangkaian foto 2D "
    "yang saling tumpang-tindih, tanpa memerlukan instrumentasi mahal seperti "
    "multi-beam echosounder atau LiDAR bawah air. Beberapa penelitian telah "
    "menunjukkan bahwa SfM mampu menghasilkan model 3D dan ortomosaik dengan "
    "resolusi milimeter hingga sentimeter, dengan biaya yang relatif rendah "
    "(Frontiers in Marine Science, 2020)."
)
add_paragraph_justify(
    "Perkembangan kamera aksi (action camera), housing tahan air, drone berkamera "
    "RTK, serta perangkat lunak fotogrametri seperti Agisoft Metashape, "
    "RealityCapture, dan Pix4D, semakin mempermudah penerapan SfM untuk "
    "lingkungan bawah air. Meskipun demikian, masih terdapat tantangan terkait "
    "kalibrasi kamera bawah air, koreksi refraksi, manajemen kualitas citra, serta "
    "validasi akurasi hasil model. Oleh karena itu, kajian terhadap penggunaan "
    "metode SfM untuk fotogrametri bawah air menjadi topik yang relevan dan "
    "menarik untuk dibahas secara komprehensif."
)

add_heading_left("1.2 Rumusan Masalah")
add_paragraph_justify(
    "Berdasarkan latar belakang di atas, dirumuskan tiga permasalahan pokok "
    "sebagai berikut:", indent=False
)
rumusan = [
    "Apa yang dimaksud dengan fotogrametri bawah air dan metode Structure-from-Motion (SfM) serta bagaimana fungsinya dalam pemetaan objek permukaan bawah air?",
    "Bagaimana spesifikasi peralatan/hardware, algoritma, dan perangkat lunak yang dapat digunakan dalam penerapan teknik fotogrametri bawah air berbasis SfM?",
    "Bagaimana hasil pemetaan yang dihasilkan serta kelebihan dan kekurangan dari setiap kombinasi hardware, algoritma, dan perangkat lunak yang digunakan?",
]
for i, r in enumerate(rumusan, 1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(1.25)
    run = p.add_run(f"{i}. {r}")
    run.font.size = Pt(12)
    run.font.name = "Times New Roman"

add_heading_left("1.3 Tujuan Pembahasan")
add_paragraph_justify(
    "Sejalan dengan rumusan masalah di atas, tujuan dari penulisan makalah ini "
    "adalah:", indent=False
)
tujuan = [
    "Menjelaskan pengertian fotogrametri bawah air dan metode Structure-from-Motion (SfM) beserta fungsinya dalam pemetaan objek permukaan bawah air.",
    "Menguraikan spesifikasi peralatan/hardware, algoritma, dan perangkat lunak yang digunakan dalam penerapan teknik fotogrametri bawah air berbasis SfM.",
    "Menganalisis hasil pemetaan beserta kelebihan dan kekurangan dari setiap kombinasi hardware, algoritma, dan perangkat lunak yang digunakan.",
]
for i, t in enumerate(tujuan, 1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(1.25)
    run = p.add_run(f"{i}. {t}")
    run.font.size = Pt(12)
    run.font.name = "Times New Roman"

add_page_break()

# ============================================================
# BAB II PEMBAHASAN
# ============================================================
add_heading_center("BAB II", size=14)
add_heading_center("PEMBAHASAN", size=14, space_after=18)

# ---- 2.1 ----
add_heading_left("2.1 Pengertian Fotogrametri Bawah Air")
add_paragraph_justify(
    "Fotogrametri (photogrammetry) adalah ilmu dan teknik untuk memperoleh "
    "informasi geometri (bentuk, ukuran, posisi) suatu objek melalui pengukuran "
    "pada citra fotografis. Apabila objek yang dipetakan berada di dalam air, "
    "maka teknik ini disebut sebagai fotogrametri bawah air (underwater "
    "photogrammetry). Hydro-International (2021) mendefinisikan close-range "
    "photogrammetry sebagai teknik untuk menentukan data spasial seperti "
    "ukuran dan posisi objek dari citra dua dimensi, termasuk pada objek yang "
    "berada di lingkungan bawah air."
)
add_paragraph_justify(
    "Fotogrametri bawah air banyak digunakan untuk dokumentasi situs arkeologi "
    "maritim, pemetaan terumbu karang, monitoring ekosistem benthic, inspeksi "
    "struktur lepas pantai, hingga pemetaan batimetri perairan dangkal. "
    "Encyclopedia.pub (2023) menyebutkan bahwa fotogrametri bawah air merupakan "
    "salah satu metode dokumentasi metrik yang paling banyak digunakan untuk "
    "Underwater Cultural Heritage karena bersifat non-destruktif, relatif murah, "
    "dan dapat menghasilkan model 3D resolusi tinggi serta ortomosaik 2D."
)
add_paragraph_justify(
    "Karakteristik utama yang membedakan fotogrametri bawah air dari fotogrametri "
    "konvensional adalah:"
)
karakteristik = [
    "Adanya media perambatan ganda (udara–housing–air) yang menimbulkan refraksi.",
    "Penyerapan cahaya yang bergantung panjang gelombang sehingga warna mengalami distorsi (umumnya kemerahan hilang lebih dulu).",
    "Hamburan cahaya (scattering) akibat partikel tersuspensi yang menurunkan kontras dan ketajaman citra.",
    "Keterbatasan jarak pandang (visibility) dan waktu penyelaman.",
    "Kesulitan dalam menempatkan Ground Control Point (GCP) dan referensi geodetik.",
]
for k in karakteristik:
    add_bullet(k)

# ---- 2.2 ----
add_heading_left("2.2 Pengertian SfM dan Fungsinya pada Fotogrametri Bawah Air")
add_paragraph_justify(
    "Structure-from-Motion (SfM) adalah teknik computer vision dan fotogrametri "
    "yang merekonstruksi struktur 3D suatu scene serta posisi/orientasi kamera "
    "secara bersamaan dari serangkaian citra 2D yang diambil dari sudut pandang "
    "berbeda. Berbeda dengan fotogrametri klasik yang mensyaratkan kamera "
    "terkalibrasi penuh dan posisi kamera yang diketahui, SfM mampu melakukan "
    "self-calibration dan estimasi pose kamera secara otomatis menggunakan "
    "feature matching (Westoby et al., 2012; Frontiers in Marine Science, 2020)."
)
add_paragraph_justify(
    "Pada konteks bawah air, SfM memberikan beberapa fungsi penting, antara lain:"
)
fungsi_sfm = [
    "Rekonstruksi 3D objek/site bawah air dengan resolusi milimeter–sentimeter dari kamera konsumen.",
    "Pembuatan ortomosaik untuk pemetaan terumbu karang, padang lamun, atau sebaran biota.",
    "Pemetaan batimetri perairan dangkal melalui Digital Elevation Model (DEM) hasil dense matching.",
    "Dokumentasi non-destruktif situs arkeologi maritim dan kapal karam.",
    "Monitoring perubahan struktur fisik terumbu (rugosity, kompleksitas) secara temporal.",
    "Inspeksi kondisi struktur lepas pantai (pipa, pondasi, dermaga).",
]
for f in fungsi_sfm:
    add_bullet(f)

add_paragraph_justify(
    "Studi oleh Burns et al. (2015), McCarthy & Benjamin (2014), dan Figueira et al. "
    "(2015) menunjukkan bahwa SfM menjadi pilihan populer dalam riset biologi laut "
    "karena fleksibel dan biayanya relatif rendah. SfM photogrammetry meregistrasi "
    "citra 2D untuk merekonstruksi posisi kamera sebagai dasar pemodelan 3D dan "
    "texturing (Coral Reef Monitoring by Scuba Divers, 2020)."
)

# ---- 2.3 ----
add_heading_left("2.3 Spesifikasi dan Tipe Peralatan/Kamera/Hardware")
add_paragraph_justify(
    "Pemilihan peralatan akuisisi data sangat menentukan kualitas hasil rekonstruksi. "
    "Berikut adalah tipe perangkat keras yang umum digunakan pada SfM bawah air:"
)

add_heading_left("a. Kamera DSLR/Mirrorless dengan Underwater Housing", bold=True, italic=False, space_before=6)
add_paragraph_justify(
    "Kamera profesional seperti Nikon D7000/D850, Canon EOS R, atau Sony A7 series "
    "dipasangkan dengan housing aluminium/akrilik (Nauticam, Ikelite, Aquatica). "
    "Lensa wide-angle (16–35 mm) dipakai bersama dome port untuk mengurangi "
    "distorsi refraksi. Sensor full-frame atau APS-C dengan resolusi 24–45 MP "
    "memberikan dynamic range tinggi dan noise rendah pada ISO menengah."
)

add_heading_left("b. Kamera Aksi (Action Camera)", bold=True, space_before=6)
add_paragraph_justify(
    "GoPro HERO series (HERO4–HERO12) adalah pilihan populer karena ukurannya "
    "kecil, harga relatif terjangkau, dan housing tahan air bawaan. Penelitian "
    "Yamafune et al. (2017) dan studi Underwater 3D Reconstruction Using SfM "
    "Photogrammetry With GoPro HERO4 (2019) menunjukkan GoPro mampu menghasilkan "
    "model 3D yang memadai bila workflow akuisisi diatur dengan baik (overlap "
    "≥70%, foto, bukan video lossy, mode linear/wide tanpa distorsi fisheye)."
)

add_heading_left("c. Kamera 360° (Spherical Camera)", bold=True, space_before=6)
add_paragraph_justify(
    "Insta360 X3/X4, GoPro MAX, atau Ricoh Theta efektif untuk pemetaan ruang "
    "tertutup seperti gua bawah air dan kapal karam karena sekali pengambilan "
    "menutup seluruh sudut pandang. Mantis Sub (2024) berhasil membuat model "
    "3D gua bawah air dari satu kali penyelaman dengan video 360°."
)

add_heading_left("d. Drone/UAV dengan RTK GNSS", bold=True, space_before=6)
add_paragraph_justify(
    "Untuk perairan dangkal dan jernih, UAV seperti DJI Phantom 4 RTK, Mavic 3 "
    "Enterprise, atau Matrice 300 RTK digunakan untuk through-water photogrammetry. "
    "Akurasi posisi sentimeter dari RTK memungkinkan pemetaan batimetri tanpa "
    "GCP bawah air, seperti studi Frontiers in Earth Science (2023) pada situs "
    "arkeologi Romawi."
)

add_heading_left("e. ROV/AUV", bold=True, space_before=6)
add_paragraph_justify(
    "Remotely Operated Vehicle (ROV) seperti BlueROV2 dan Autonomous Underwater "
    "Vehicle (AUV) digunakan untuk akuisisi pada kedalaman besar atau area luas. "
    "Biasanya dilengkapi dual kamera (stereo) dan lampu LED untuk pencahayaan."
)

add_heading_left("f. Peralatan Pendukung", bold=True, space_before=6)
pendukung = [
    "Lampu strobe/LED bawah air untuk meningkatkan intensitas dan mengurangi color cast.",
    "Color calibration chart (X-Rite ColorChecker, DGK Macbeth) untuk koreksi warna.",
    "Scale bar dengan coded targets (Agisoft, CHI scale bar) untuk pemberian skala.",
    "Ground Control Point (GCP) bawah air berbahan tahan korosi.",
    "Workstation pengolahan dengan GPU minimal RTX 3060 dan RAM 32 GB ke atas.",
]
for p_ in pendukung:
    add_bullet(p_)

# ---- 2.4 ----
add_heading_left("2.4 Algoritma yang Cocok untuk Metode SfM")
add_paragraph_justify(
    "Pipeline SfM secara umum terdiri dari beberapa tahapan algoritmik. Pada "
    "lingkungan bawah air, beberapa algoritma terbukti lebih robust dibandingkan "
    "yang lain karena tantangan low-texture, low-contrast, dan refraksi."
)

add_heading_left("a. Feature Detection & Description", bold=True, space_before=6)
algoritma_fd = [
    "SIFT (Scale-Invariant Feature Transform) — paling banyak dipakai, robust terhadap perubahan skala dan rotasi; menjadi default pada Agisoft Metashape dan COLMAP.",
    "SURF (Speeded-Up Robust Features) — versi lebih cepat dari SIFT.",
    "ORB (Oriented FAST and Rotated BRIEF) — ringan, cocok untuk real-time pada ROV.",
    "AKAZE — bekerja baik pada citra blur dan low-contrast, sering memberi hasil lebih baik di lingkungan bawah air.",
    "Learned features (SuperPoint, DISK, R2D2) — pendekatan deep learning yang lebih tahan terhadap hamburan cahaya.",
]
for a in algoritma_fd:
    add_bullet(a)

add_heading_left("b. Feature Matching", bold=True, space_before=6)
matching = [
    "Brute-force matching dengan ratio test (Lowe's ratio, default 0.7–0.8).",
    "FLANN (Fast Library for Approximate Nearest Neighbors) untuk efisiensi.",
    "SuperGlue / LightGlue — graph neural network untuk matching feature pada kondisi sulit.",
]
for m in matching:
    add_bullet(m)

add_heading_left("c. Robust Estimation & Geometric Verification", bold=True, space_before=6)
robust_alg = [
    "RANSAC (Random Sample Consensus) untuk eliminasi outlier.",
    "Estimasi essential/fundamental matrix dengan 5-point atau 8-point algorithm.",
]
for r in robust_alg:
    add_bullet(r)

add_heading_left("d. Bundle Adjustment", bold=True, space_before=6)
add_paragraph_justify(
    "Bundle adjustment (BA) merupakan inti dari SfM, mengoptimalkan parameter "
    "kamera (intrinsik & ekstrinsik) dan posisi titik 3D secara simultan untuk "
    "meminimalkan reprojection error. Pada konteks bawah air, dikembangkan "
    "varian Refractive Bundle Adjustment yang memodelkan refraksi pada interface "
    "secara eksplisit (arXiv 2403.08640, 2024; Unified Underwater SfM, 2019)."
)

add_heading_left("e. Multi-View Stereo (MVS) / Dense Matching", bold=True, space_before=6)
mvs = [
    "PMVS/CMVS — patch-based multi-view stereo klasik.",
    "SGM (Semi-Global Matching) — robust dan banyak diadopsi pada software komersial.",
    "MVSNet, CasMVSNet, PatchmatchNet — pendekatan berbasis deep learning.",
]
for m in mvs:
    add_bullet(m)

add_heading_left("f. Algoritma Koreksi Refraksi", bold=True, space_before=6)
refrak = [
    "Pinax model (Łuczyński et al., 2017) untuk housing flat-port.",
    "Pendekatan empiris dengan mengalikan focal length udara dengan indeks refraksi air (~1,33).",
    "Refractive SfM yang memodelkan multi-media ray tracing.",
]
for r in refrak:
    add_bullet(r)

# ---- 2.5 ----
add_heading_left("2.5 Aplikasi/Software dan Tahapan Pengolahan")
add_paragraph_justify(
    "Beberapa perangkat lunak yang umum digunakan untuk pipeline SfM bawah air, "
    "baik komersial maupun open-source:"
)

add_heading_left("a. Agisoft Metashape (sebelumnya PhotoScan)", bold=True, space_before=6)
add_paragraph_justify(
    "Software komersial paling populer untuk fotogrametri bawah air karena "
    "antarmuka yang user-friendly, dukungan kamera fisheye/spherical, serta "
    "fitur lens calibration internal. Workflow utama: Add Photos → Align Photos "
    "(SfM) → Build Dense Cloud (MVS) → Build Mesh → Build Texture → Build "
    "Orthomosaic / DEM. Untuk citra bawah air, panduan resmi Agisoft (2024) "
    "merekomendasikan pre-processing white balance, peningkatan kontras, dan "
    "penggunaan parameter Generic preselection daripada Reference."
)

add_heading_left("b. RealityCapture", bold=True, space_before=6)
add_paragraph_justify(
    "Dikenal cepat berkat GPU acceleration, mendukung pencampuran citra dan "
    "laser scan. Cocok untuk dataset besar hasil pemetaan terumbu karang skala "
    "luas."
)

add_heading_left("c. Pix4Dmapper / Pix4Dmatic", bold=True, space_before=6)
add_paragraph_justify(
    "Banyak digunakan untuk through-water photogrammetry dengan UAV RTK, "
    "menghasilkan ortomosaik dan DEM."
)

add_heading_left("d. COLMAP (open-source)", bold=True, space_before=6)
add_paragraph_justify(
    "Pipeline SfM + MVS gratis dan modular. Memungkinkan kustomisasi feature "
    "extractor (mis. mengganti SIFT dengan SuperPoint) sehingga banyak digunakan "
    "untuk eksperimen ilmiah dan penelitian."
)

add_heading_left("e. MicMac / OpenMVG + OpenMVS (open-source)", bold=True, space_before=6)
add_paragraph_justify(
    "Alternatif open-source dengan dokumentasi yang lengkap. MicMac dikembangkan "
    "oleh IGN Prancis dan banyak dipakai dalam riset arkeologi bawah air."
)

add_heading_left("f. Tahapan Pengolahan Umum", bold=True, space_before=6)
tahapan = [
    "Akuisisi citra dengan overlap 60–80% dan multi-arah (linear + cross strips).",
    "Pra-pemrosesan: dehazing, white balance, color restoration, denoising.",
    "Kalibrasi kamera (in-air calibration kemudian disesuaikan untuk underwater) atau self-calibration di software.",
    "Image alignment (SfM): feature detection, matching, dan bundle adjustment menghasilkan sparse cloud + pose kamera.",
    "Penambahan GCP/scale bar untuk skala dan georeferensi (jika ada).",
    "Build dense point cloud (MVS) dengan parameter quality medium–ultra.",
    "Pembuatan mesh (Poisson, Delaunay) dan tekstur dari foto asli.",
    "Pembuatan output: ortomosaik, DEM/DTM, model 3D (OBJ, PLY, FBX).",
    "Validasi akurasi melalui RMSE pada checkpoint atau perbandingan dengan pengukuran independen.",
]
for i, t in enumerate(tahapan, 1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(1.25)
    run = p.add_run(f"{i}. {t}")
    run.font.size = Pt(12)
    run.font.name = "Times New Roman"

# ---- 2.6 ----
add_heading_left("2.6 Hasil Pengolahan dan Perbandingan")
add_paragraph_justify(
    "Berdasarkan kajian terhadap beberapa jurnal, hasil SfM bawah air bervariasi "
    "tergantung pada kombinasi hardware, software, dan kondisi lingkungan. "
    "Tabel 2.1 menunjukkan rangkuman perbandingan dari beberapa studi."
)

# Tabel perbandingan
add_heading_left("Tabel 2.1 Perbandingan Hasil Studi SfM Bawah Air", bold=True, space_before=12, space_after=6)

table = doc.add_table(rows=1, cols=6)
table.style = "Light Grid Accent 1"
table.alignment = WD_ALIGN_PARAGRAPH.CENTER
hdr = table.rows[0].cells
headers = ["Studi/Penulis", "Hardware", "Software", "Algoritma", "Hasil/Akurasi", "Aplikasi"]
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
        "Burns et al. (2015) / Frontiers Marine Sci. 2020",
        "DSLR + housing, dome port",
        "Agisoft PhotoScan",
        "SIFT + Bundle Adjustment + MVS",
        "Resolusi mm–cm; RMSE < 5 cm",
        "Pemetaan terumbu karang & batimetri tanpa GCP",
    ],
    [
        "Yamafune et al. (2017) / GoPro HERO4 (2019)",
        "GoPro HERO4 (multi-camera rig)",
        "Agisoft PhotoScan",
        "SIFT + RANSAC + Dense MVS",
        "Model 3D situs arkeologi; RMSE 5–10 cm",
        "Dokumentasi kapal karam",
    ],
    [
        "McCarthy & Benjamin (2014)",
        "DSLR Nikon + housing",
        "Agisoft PhotoScan",
        "SIFT + BA",
        "Akurasi sub-cm pada artefak",
        "Arkeologi maritim low-visibility",
    ],
    [
        "Skarlatos et al. (2012) — Geometric Documentation",
        "DSLR + housing + tape measure trilateration",
        "PhotoModeler / PhotoScan",
        "Camera calibration + bundle adjustment",
        "RMSE ±2 cm",
        "Kapal karam pada kedalaman terbatas",
    ],
    [
        "Frontiers Earth Sci. (2023) — UAS RTK",
        "DJI Phantom 4 RTK",
        "Pix4Dmapper",
        "SfM + koreksi refraksi melalui permukaan air",
        "Akurasi vertikal 10–20 cm di perairan dangkal",
        "Batimetri situs Romawi",
    ],
    [
        "Mantis Sub (2024)",
        "Kamera 360° (Insta360)",
        "Agisoft Metashape (spherical)",
        "SfM 360 + SIFT",
        "Model 3D gua bawah air dalam < 1 jam",
        "Eksplorasi gua",
    ],
    [
        "arXiv 2403.08640 (2024) — Refractive SfM",
        "Stereo camera + flat port",
        "COLMAP (modifikasi)",
        "Refractive bundle adjustment + ray tracing",
        "Reduksi error refraksi hingga 60% vs SfM standar",
        "Pengukuran metrik presisi tinggi",
    ],
    [
        "arXiv 2502.20154 (2025) — Coral Reef DL",
        "Underwater video",
        "COLMAP + NeRF / 3D Gaussian Splatting",
        "Learned features + neural rendering",
        "PSNR > 30 dB; rekonstruksi area low-texture lebih baik",
        "Monitoring terumbu karang",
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

# atur lebar kolom kira-kira
widths = [Cm(3.4), Cm(2.6), Cm(2.4), Cm(3.0), Cm(3.0), Cm(2.8)]
for row in table.rows:
    for i, cell in enumerate(row.cells):
        cell.width = widths[i]

doc.add_paragraph()
add_paragraph_justify(
    "Dari tabel di atas terlihat bahwa kombinasi DSLR + housing dome port + "
    "Agisoft Metashape masih menjadi standar emas (gold standard) dengan akurasi "
    "sub-sentimeter, sedangkan kamera aksi seperti GoPro memberikan kompromi "
    "yang baik antara biaya dan kualitas. Pendekatan deep learning dan refractive "
    "SfM menjadi tren yang menjanjikan untuk meningkatkan akurasi pada kondisi "
    "ekstrem."
)

# ---- 2.7 ----
add_heading_left("2.7 Kelebihan dan Kekurangan")
add_paragraph_justify(
    "Setiap kombinasi algoritma, perangkat lunak, dan perangkat keras memiliki "
    "kelebihan dan kekurangan yang perlu dipertimbangkan dalam pemilihan workflow."
)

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
    ["DSLR/Mirrorless + housing", "Resolusi tinggi, dynamic range besar, lensa interchangeable, akurasi sub-cm.", "Mahal, berat, butuh keahlian fotografi bawah air."],
    ["Action camera (GoPro)", "Murah, ringkas, mudah digunakan, housing built-in.", "Distorsi fisheye, sensor kecil, noise tinggi pada low-light."],
    ["Kamera 360°", "Cepat, satu pass meliputi seluruh sudut, ideal untuk gua.", "Resolusi per sudut rendah, kualitas stitching terbatas."],
    ["UAV RTK", "Akurasi geodetik tinggi, area luas dalam waktu singkat.", "Hanya untuk perairan dangkal & jernih, terbatas oleh angin/cuaca."],
    ["ROV/AUV", "Kedalaman besar, akuisisi otomatis.", "Investasi tinggi, butuh operator ahli."],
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
    ["Agisoft Metashape", "User-friendly, dokumentasi luas, support fisheye/spherical.", "Berbayar, kurang transparan dalam parameter algoritma."],
    ["RealityCapture", "Sangat cepat, GPU-based, integrasi laser scan.", "Lisensi mahal, kebutuhan GPU tinggi."],
    ["Pix4D", "Terintegrasi UAV workflow, dukungan RTK.", "Kurang fleksibel untuk close-range bawah air."],
    ["COLMAP", "Open-source, modular, dapat dikustomisasi.", "Antarmuka teknis, kurva belajar curam."],
    ["MicMac / OpenMVG+OpenMVS", "Open-source, banyak pilihan algoritma.", "Konfigurasi rumit, dokumentasi tersebar."],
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
    ["SIFT", "Robust, scale & rotation invariant.", "Lambat pada citra besar."],
    ["ORB", "Cepat, ringan, cocok real-time.", "Kurang robust pada perubahan iluminasi besar."],
    ["AKAZE", "Baik untuk citra blur dan low-contrast bawah air.", "Lebih lambat dari ORB."],
    ["SuperPoint/LightGlue", "Akurasi tinggi pada kondisi sulit.", "Butuh GPU, model besar."],
    ["RANSAC", "Efektif menghilangkan outlier.", "Sensitif terhadap parameter threshold."],
    ["SGM (MVS)", "Kualitas dense cloud baik.", "Konsumsi memori tinggi."],
    ["Refractive Bundle Adjustment", "Akurasi metrik tinggi pada bawah air.", "Implementasi rumit, butuh kalibrasi housing."],
    ["NeRF / 3D Gaussian Splatting", "Rekonstruksi visual sangat halus.", "Belum metrik, butuh GPU besar, baru tahap riset."],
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

add_heading_left("d. Kelebihan dan Kekurangan Metode SfM Secara Umum", bold=True, space_before=6)
add_paragraph_justify(
    "Kelebihan metode SfM untuk fotogrametri bawah air:"
)
kelebihan = [
    "Biaya akuisisi relatif rendah dibanding multibeam echosounder atau LiDAR bawah air.",
    "Fleksibel: dapat menggunakan berbagai jenis kamera (DSLR, GoPro, drone, 360°).",
    "Self-calibration sehingga tidak selalu butuh kamera ter-kalibrasi penuh.",
    "Menghasilkan beragam output: model 3D, ortomosaik, DEM, mesh tertekstur.",
    "Non-destruktif, ideal untuk situs arkeologi dan ekosistem sensitif.",
    "Resolusi spasial tinggi (mm–cm) pada area lokal.",
    "Mudah diintegrasikan dengan GIS.",
]
for k in kelebihan:
    add_bullet(k)

add_paragraph_justify(
    "Kekurangan metode SfM untuk fotogrametri bawah air:"
)
kekurangan = [
    "Sangat bergantung pada kualitas citra (kontras, tekstur, pencahayaan).",
    "Refraksi pada antarmuka air-housing-udara dapat menyebabkan distorsi geometris bila tidak dikoreksi.",
    "Performa menurun pada perairan keruh (turbid) dengan jarak pandang rendah.",
    "Daerah low-texture (pasir, dinding karang halus) sulit di-match feature-nya.",
    "Pemberian skala dan georeferensi membutuhkan GCP atau scale bar fisik di bawah air.",
    "Kebutuhan komputasi tinggi (RAM besar, GPU) untuk dataset masif.",
    "Hasil dapat bervariasi tergantung pengaturan akuisisi dan parameter software.",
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

add_heading_left("3.1 Kesimpulan")
add_paragraph_justify(
    "Berdasarkan pembahasan pada bab sebelumnya, dapat ditarik kesimpulan yang "
    "menjawab tiga tujuan pembahasan dari makalah ini, yaitu:"
)
kesimpulan = [
    "Fotogrametri bawah air merupakan teknik perolehan informasi geometri (bentuk, ukuran, dan posisi) suatu objek dari citra fotografis yang diakuisisi pada lingkungan akuatik. Metode Structure-from-Motion (SfM) adalah pendekatan fotogrametri-computer vision yang merekonstruksi struktur 3D objek sekaligus menghitung posisi dan orientasi kamera secara simultan dari serangkaian citra 2D yang saling tumpang-tindih. Dalam pemetaan objek permukaan bawah air, SfM berfungsi untuk menghasilkan model 3D, ortomosaik, serta Digital Elevation Model (DEM) bagi situs arkeologi, terumbu karang, dan struktur bawah air dengan biaya rendah dan bersifat non-destruktif.",
    "Penerapan teknik fotogrametri bawah air berbasis SfM didukung oleh beragam kombinasi peralatan, algoritma, dan perangkat lunak. Hardware yang umum digunakan meliputi kamera DSLR/mirrorless dengan underwater housing dan dome port, kamera aksi seperti GoPro, kamera 360°, UAV ber-RTK untuk through-water photogrammetry pada perairan dangkal, hingga ROV/AUV untuk kedalaman besar. Algoritma kunci pada pipeline SfM mencakup feature detection (SIFT, AKAZE, SuperPoint), feature matching, RANSAC untuk geometric verification, bundle adjustment (termasuk varian refractive bundle adjustment), serta Multi-View Stereo seperti SGM dan MVSNet untuk dense reconstruction. Perangkat lunak yang umum digunakan adalah Agisoft Metashape, RealityCapture, Pix4D, COLMAP, dan MicMac dengan tahapan pengolahan baku: akuisisi citra, pra-pemrosesan, image alignment, pembentukan dense cloud, mesh, tekstur, hingga ortomosaik dan DEM.",
    "Hasil pemetaan SfM bawah air menunjukkan akurasi yang bervariasi, mulai dari sub-sentimeter pada kombinasi DSLR + dome port + Agisoft Metashape, sekitar 5–10 cm pada kamera aksi seperti GoPro, hingga 10–20 cm pada UAV RTK untuk perairan dangkal. Setiap kombinasi memiliki kelebihan dan kekurangan: DSLR memberikan akurasi terbaik namun mahal dan sulit dioperasikan; kamera aksi murah dan praktis namun memiliki distorsi fisheye dan noise tinggi; UAV RTK efisien untuk area luas namun terbatas pada perairan dangkal yang jernih. Software komersial seperti Metashape unggul dalam kemudahan penggunaan, sedangkan COLMAP unggul dalam fleksibilitas riset. Tidak ada solusi tunggal yang ideal untuk semua kasus; pemilihan kombinasi harus mempertimbangkan kondisi perairan, jenis objek, anggaran, serta tingkat akurasi yang dibutuhkan.",
]
for i, k in enumerate(kesimpulan, 1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(1.25)
    run = p.add_run(f"{i}. {k}")
    run.font.size = Pt(12)
    run.font.name = "Times New Roman"

add_heading_left("3.2 Saran")
saran = [
    "Untuk penelitian/tugas akhir tingkat sarjana, kombinasi GoPro/action camera dengan Agisoft Metashape atau COLMAP sudah memadai sebagai entry point dengan biaya rendah.",
    "Akurasi sub-sentimeter membutuhkan kalibrasi kamera yang tepat (in-air dan in-water) serta penggunaan dome port untuk meminimalkan refraksi.",
    "Pemberian skala dan georeferensi perlu didukung oleh scale bar berkode atau GCP bawah air dengan koordinat yang diukur dengan total station/GNSS pada permukaan air.",
    "Untuk perairan keruh, perlu dilakukan pra-pemrosesan citra (dehazing, white balance, denoising) sebelum masuk ke pipeline SfM.",
    "Studi lanjutan disarankan mengeksplorasi pendekatan refractive SfM dan deep learning (SuperPoint, NeRF, 3D Gaussian Splatting) untuk mengatasi keterbatasan SfM klasik pada lingkungan ekstrem.",
    "Pengembangan standar akurasi dan validasi yang seragam pada fotogrametri bawah air masih menjadi kebutuhan akademik dan industri.",
]
for i, s in enumerate(saran, 1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(1.25)
    run = p.add_run(f"{i}. {s}")
    run.font.size = Pt(12)
    run.font.name = "Times New Roman"

add_page_break()

# ============================================================
# DAFTAR PUSTAKA
# ============================================================
add_heading_center("DAFTAR PUSTAKA", size=14, space_after=18)

pustaka = [
    "Agisoft. (2024). How to Process Underwater or Low-Light Images in Agisoft Metashape. Diakses dari https://www.agisoftmetashape.com/how-to-process-underwater-or-low-light-images-in-agisoft-metashape/",
    "Agisoft. (2024). How to Create 3D Models from 360° Cameras in Agisoft Metashape. Diakses dari https://www.agisoftmetashape.com/how-to-create-3d-models-from-360-cameras-in-agisoft-metashape-complete-photogrammetry-workflow/",
    "Burns, J. H. R., et al. (2015). Integrating structure-from-motion photogrammetry with geospatial software as a novel technique for quantifying 3D ecological characteristics of coral reefs. PeerJ, 3, e1077.",
    "Encyclopedia.pub. (2023). Drone Photogrammetry for Underwater Cultural Heritage Documentation. Diakses dari https://encyclopedia.pub/entry/history/show/126113",
    "Figueira, W., et al. (2015). Accuracy and Precision of Habitat Structural Complexity Metrics Derived from Underwater Photogrammetry. Remote Sensing, 7(12), 16883–16900.",
    "Frontiers in Earth Science. (2023). Quick bathymetry mapping of a Roman archaeological site using RTK UAS-based photogrammetry. Diakses dari https://www.frontiersin.org/articles/10.3389/feart.2023.1183982",
    "Frontiers in Marine Science. (2020). Accurate Bathymetric Maps From Underwater Digital Imagery Without Ground Control. Diakses dari https://www.frontiersin.org/journals/marine-science/articles/10.3389/fmars.2020.00525/full",
    "Hydro-International. (2021). Underwater Metrology — Close Range Photogrammetry. Diakses dari https://www.hydro-international.com/content/article/underwater-metrology",
    "International Hydrographic Review. (2023). Photogrammetric techniques in hydrographic environmental monitoring. Diakses dari https://ihr.iho.int/articles/photogrammetric-techniques-in-hydrographic-environmental-monitoring/",
    "JoVE. (2021). A Field Primer for Monitoring Benthic Ecosystems Using Structure-From-Motion Photogrammetry. Journal of Visualized Experiments, 170, e61815. Diakses dari https://www.jove.com/t/61815",
    "Łuczyński, T., Pfingsthorn, M., & Birk, A. (2017). The Pinax-model for accurate and efficient refraction correction of underwater cameras in flat-pane housings. Ocean Engineering, 133, 9–22.",
    "Mantis Sub. (2024). Advances in photogrammetry reduce cost of underwater 3D modelling. InDepth Magazine. Diakses dari https://indepthmag.com/photogrammetry-underwater-3d-modelling/",
    "McCarthy, J., & Benjamin, J. (2014). Multi-image Photogrammetry for Underwater Archaeological Site Recording: An Accessible, Diver-Based Approach. Journal of Maritime Archaeology, 9, 95–114.",
    "MDPI Sensors. (2023). A Combined Physical and Mathematical Calibration Method for Low-Cost Cameras in the Air and Underwater Environment. Sensors, 23(4), 2041. Diakses dari https://www.mdpi.com/1424-8220/23/4/2041",
    "PFG – Journal of Photogrammetry, Remote Sensing and Geoinformation Science. (2021). Multimedia Stereo-Photogrammetry for Bathymetric Mapping. Diakses dari https://link.springer.com/article/10.1007/s41064-021-00153-0",
    "ResearchGate. (2014). Geometric documentation of underwater archaeological sites. Diakses dari https://www.researchgate.net/publication/268302522",
    "ResearchGate. (2015). Computer Vision Photogrammetry for underwater archaeological site recording in a low-visibility environment. Diakses dari https://www.researchgate.net/publication/276121842",
    "ResearchGate. (2019). Underwater 3D Reconstruction Using SfM Photogrammetry With GoPro HERO4. Diakses dari https://www.researchgate.net/publication/339200450",
    "Skarlatos, D., Demestiha, S., & Kiparissi, S. (2012). An 'Open' Method for 3D Modelling and Mapping in Underwater Archaeological Sites. International Journal of Heritage in the Digital Era, 1(1), 1–24.",
    "Springer. (2019). Camera Calibration Techniques for Accurate Measurement Underwater. In: 3D Recording and Interpretation for Maritime Archaeology. Diakses dari https://link.springer.com/doi/10.1007/978-3-030-03635-5_2",
    "Springer. (2015). Combination of Air- and Water-Calibration for a Fringe Projection Based Underwater 3D-Scanner. Diakses dari https://link.springer.com/chapter/10.1007/978-3-319-23117-4_5",
    "Westoby, M. J., Brasington, J., Glasser, N. F., Hambrey, M. J., & Reynolds, J. M. (2012). Structure-from-Motion photogrammetry: A low-cost, effective tool for geoscience applications. Geomorphology, 179, 300–314.",
    "Yamafune, K., Torres, R., & Castro, F. (2017). Multi-Image Photogrammetry to Record and Reconstruct Underwater Shipwreck Sites. Journal of Archaeological Method and Theory, 24(3), 703–725.",
    "arXiv:1909.03583. (2019). Unified Underwater Structure-from-Motion. Diakses dari https://arxiv.org/abs/1909.03583",
    "arXiv:2403.08640. (2024). Refractive Structure-from-Motion Revisited. Diakses dari https://arxiv.org/html/2403.08640v3",
    "arXiv:2405.18018. (2024). A Calibration Tool for Refractive Underwater Vision. Diakses dari https://arxiv.org/abs/2405.18018",
    "arXiv:2502.20154. (2025). Cutting-edge 3D reconstruction solutions for underwater coral reef images. Diakses dari https://arxiv.org/html/2502.20154v1",
]
# format daftar pustaka APA-style: hanging indent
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
