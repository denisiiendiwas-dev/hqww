"""
Generator dokumen Word berisi dua tabel terpisah:
- Tabel GCP (Ground Control Point)
- Tabel ICP (Independent Check Point)

Format kolom: No | X (m) | Y (m) | Z (m)
"""

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL

# ---------- Data ----------
gcp_data = [
    ("GCP1",  690412.837, 9186956.417, 5.173),
    ("GCP2",  690919.526, 9187043.078, 5.142),
    ("GCP3",  691889.044, 9185944.772, 4.311),
    ("GCP4",  692185.238, 9186991.494, 4.969),
    ("GCP5",  693308.028, 9186656.885, 4.161),
    ("GCP6",  695097.139, 9185977.710, 1.875),
    ("GCP7",  695092.158, 9187677.497, 3.734),
    ("GCP8",  696509.378, 9186293.238, 1.963),
    ("GCP9",  697203.476, 9187507.477, 2.357),
    ("GCP10", 699143.129, 9187402.321, 2.310),
    ("GCP11", 700044.511, 9186441.344, 1.637),
    ("GCP12", 699491.512, 9185940.121, 2.373),
]

icp_data = [
    ("ICP1",  689106.804, 9187244.098, 8.100),
    ("ICP2",  689793.917, 9187021.129, 6.144),
    ("ICP3",  691484.277, 9186245.661, 5.170),
    ("ICP4",  693071.493, 9186256.280, 3.561),
    ("ICP5",  693095.355, 9187496.530, 4.383),
    ("ICP6",  694074.597, 9186069.962, 2.847),
    ("ICP7",  694876.239, 9186838.985, 2.858),
    ("ICP8",  695953.737, 9186030.510, 2.574),
    ("ICP9",  696380.712, 9187066.873, 2.201),
    ("ICP10", 697496.472, 9186596.971, 2.009),
    ("ICP11", 699367.316, 9186730.459, 2.219),
    ("ICP12", 700278.385, 9186870.528, 1.828),
]

# ---------- Setup dokumen ----------
doc = Document()

for section in doc.sections:
    section.top_margin = Cm(3)
    section.bottom_margin = Cm(3)
    section.left_margin = Cm(3)
    section.right_margin = Cm(3)

style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style.font.size = Pt(11)
pf = style.paragraph_format
pf.line_spacing = 1.15
pf.space_after = Pt(0)


def set_cell(cell, text, bold=False, align_center=True, size=11):
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_after = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if align_center else WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold


def add_caption(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)
    run.bold = True


def build_table(data, title):
    add_caption(title)

    table = doc.add_table(rows=1, cols=4)
    table.style = "Light Grid Accent 1"
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Header
    hdr = table.rows[0].cells
    set_cell(hdr[0], "No", bold=True)
    set_cell(hdr[1], "X (m)", bold=True)
    set_cell(hdr[2], "Y (m)", bold=True)
    set_cell(hdr[3], "Z (m)", bold=True)

    # Rows
    for name, x, y, z in data:
        row = table.add_row().cells
        set_cell(row[0], name)
        set_cell(row[1], f"{x:,.3f}".replace(",", "."))
        set_cell(row[2], f"{y:,.3f}".replace(",", "."))
        set_cell(row[3], f"{z:,.3f}".replace(",", "."))

    # Lebar kolom
    widths = [Cm(2.0), Cm(3.5), Cm(3.5), Cm(2.5)]
    for r in table.rows:
        for i, c in enumerate(r.cells):
            c.width = widths[i]


# ---------- Judul dokumen ----------
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.paragraph_format.first_line_indent = Cm(0)
run = title.add_run("DAFTAR KOORDINAT TITIK GCP DAN ICP")
run.bold = True
run.font.size = Pt(14)
run.font.name = "Times New Roman"

doc.add_paragraph()

# ---------- Tabel GCP ----------
build_table(gcp_data, "Tabel 1. Koordinat Ground Control Point (GCP)")

doc.add_paragraph()

# ---------- Tabel ICP ----------
build_table(icp_data, "Tabel 2. Koordinat Independent Check Point (ICP)")

# ---------- Simpan ----------
output = "Tabel_GCP_ICP.docx"
doc.save(output)
print(f"Dokumen tersimpan: {output}")
