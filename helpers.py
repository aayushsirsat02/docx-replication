from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches,Pt
from docx.enum.table import WD_TABLE_ALIGNMENT

PAGE_WIDTH = Inches(7.2)
ROW_HEIGHT = Pt(27)
COL_WIDTHS = [Inches(0.3), Inches(1.3), Inches(5.5)]
FONT_NAME = "Times New Roman"
FONT_SIZE = Pt(10.5)


def create_table(doc , rows, cols):
    table = doc.add_table(rows=rows, cols=cols)
    table.style = "Table Grid"
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.width = PAGE_WIDTH

    

    for row in table.rows:
        row.height = ROW_HEIGHT
        for i, cell in enumerate(row.cells):
            cell.width = COL_WIDTHS[i]
    return table

def setcell(cell, text, bold=True):
    para = cell.paragraphs[0]
    para.clear()
    run = para.add_run(text)
    run.bold = bold
    run.font.name = FONT_NAME
    run.font.size = FONT_SIZE

    

