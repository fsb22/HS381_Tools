from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# --- Konfiguration ---
ZEILEN_PRO_FOLIO = 45
AUSGABE = "Hs381_Transkription.docx"
UNI_BLAU = RGBColor(0x34, 0x4A, 0x9A)

# Folios generieren: 34r, 34v, 35r, ... 48v
folios = []
for n in range(34, 49):
    folios.append(f"{n}r")
    folios.append(f"{n}v")

# --- Dokument erstellen ---
doc = Document()

# Seitenränder
for section in doc.sections:
    section.page_width  = Cm(21)
    section.page_height = Cm(29.7)
    section.left_margin   = Cm(2.0)
    section.right_margin  = Cm(2.0)
    section.top_margin    = Cm(2.5)
    section.bottom_margin = Cm(2.0)

def set_cell_color(cell, hex_color):
    """Hintergrundfarbe einer Zelle setzen."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def set_row_height(row, height_cm):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    trHeight = OxmlElement('w:trHeight')
    trHeight.set(qn('w:val'), str(int(height_cm * 567)))  # 1 cm = 567 twips
    trHeight.set(qn('w:hRule'), 'exact')
    trPr.append(trHeight)

for i, folio in enumerate(folios):
    # Überschrift pro Folio
    heading = doc.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = heading.add_run(f"Hs. 381 — fol. {folio}")
    run.bold = True
    run.font.size = Pt(11)
    run.font.color.rgb = UNI_BLAU
    run.font.name = "Calibri"

    # Tabelle: 3 Spalten
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"

    # Spaltenbreiten: Folio 1.5cm, Zeile 1.5cm, Transkription Rest
    table.columns[0].width = Cm(1.8)
    table.columns[1].width = Cm(1.5)
    table.columns[2].width = Cm(12.7)  # ~17cm Textbreite minus 3.3cm

    # Kopfzeile
    header = table.rows[0]
    header_texts = ["Fol.", "Z.", "Transkription"]
    for j, text in enumerate(header_texts):
        cell = header.cells[j]
        cell.text = text
        set_cell_color(cell, "344A9A")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.runs[0]
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.size = Pt(9)
        run.font.name = "Calibri"
    set_row_height(header, 0.7)

    # Datenzeilen
    for zeile in range(1, ZEILEN_PRO_FOLIO + 1):
        row = table.add_row()
        set_row_height(row, 0.75)

        # Folio-Zelle (nur in erster Zeile befüllt, dann leer lassen)
        fol_cell = row.cells[0]
        if zeile == 1:
            fol_cell.text = folio
            p = fol_cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.runs[0]
            run.font.size = Pt(9)
            run.font.name = "Calibri"
            run.font.color.rgb = UNI_BLAU
            run.bold = True
        
        # Zeilennummer
        zl_cell = row.cells[1]
        zl_cell.text = str(zeile)
        p = zl_cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.runs[0]
        run.font.size = Pt(9)
        run.font.name = "Calibri"

        # Transkription (leer)
        tr_cell = row.cells[2]
        p = tr_cell.paragraphs[0]
        run = p.add_run("")
        run.font.size = Pt(10)
        run.font.name = "Calibri"

        # Alternierende Zeilenfarbe (leichtes Grau für gerade Zeilen)
        if zeile % 2 == 0:
            set_cell_color(fol_cell, "F0F2F8")
            set_cell_color(zl_cell, "F0F2F8")
            set_cell_color(tr_cell, "F0F2F8")

    # Seitenumbruch nach jedem Folio (außer dem letzten)
    if i < len(folios) - 1:
        doc.add_page_break()

doc.save(AUSGABE)
print(f"Fertig: {AUSGABE}")
print(f"  {len(folios)} Folios × {ZEILEN_PRO_FOLIO} Zeilen = {len(folios) * ZEILEN_PRO_FOLIO} Zeilen gesamt")