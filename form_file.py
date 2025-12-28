from helpers import *
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches,Pt
from docx.enum.table import WD_TABLE_ALIGNMENT

doc = Document()

for section in doc.sections:
    section.header_distance = Pt(0)
    section.top_margin = Pt(0)

center_heading = doc.add_paragraph()
center_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = center_heading.add_run("FORM ‘A’\nMEDIATION APPLICATION FORM\n[REFER RULE 3(1)]")
run.bold = True
run.font.name = "Times New Roman"

sub_center_heading3 = doc.add_paragraph()
sub_center_heading3.alignment = WD_ALIGN_PARAGRAPH.CENTER
run2 = sub_center_heading3.add_run("Mumbai District Legal Services Authority\nCity Civil Court, Mumbai")
run2.font.name = "Times New Roman"


table1 = create_table(doc, 1, 1)
setcell(table1.cell(0,0), "DETAILS OF PARTIES:" , bold=True)



table2 = create_table(doc, 1, 3)
setcell(table2.cell(0,0), "1")
setcell(table2.cell(0,1), "Name of Applicant")
setcell(table2.cell(0,2), "{{client_name}}" )



table3 = create_table(doc, 1, 2)
setcell(table3.cell(0,1), "Address and contact details of Applicant")



table4 = create_table(doc, 4, 3)
setcell(table4.cell(0,0), "1")
setcell(table4.cell(0,1), "Address")
setcell(table4.cell(0,2), """REGISTERED ADDRESS:\n{{branch_address}}\r\nCORRESPONDENCE BRANCH ADDRESS:\n{{branch_address}}""" )

setcell(table4.cell(1,1), "Telephone No.")
setcell(table4.cell(1,2), "{{mobile}}")
setcell(table4.cell(2,1), "Mobile No.")
setcell(table4.cell(3,1), "Email ID")
cell =  table4.cell(3,2)
para = cell.add_paragraph()
run = para.add_run("info@kslegal.co.in")
run.underline = True




table5 = create_table(doc, 2, 2)
setcell(table5.cell(0,0), "2")
setcell(table5.cell(0,1), "Name, Address and Contact details of Opposite Party:")
setcell(table5.cell(1,1), "Address and contact details of Defendant/s")


table6 = create_table(doc, 5, 3)
setcell(table6.cell(0,1), "Name")
setcell(table6.cell(0,2), "{{customer_name}}")
setcell(table6.cell(1,1), "Address")
setcell(table6.cell(1,2), """REGISTERED ADDRESS:
{% if address1 and address1 != "" %}{{address1}} {% else %}________________{%
endif %}\r\n
CORRESPONDENCE ADDRESS:
{% if address1 and address1 != "" %}{{address1}} {% else %} ________________ {%
endif %}""", bold=False)

setcell(table6.cell(2,1), "Telephone No.")
setcell(table6.cell(2,2), "")
setcell(table6.cell(3,1), "Mobile No.")
setcell(table6.cell(3,2), "")
setcell(table6.cell(4,1), "Email ID")
setcell(table6.cell(4,2), "")




table7 = create_table(doc, 2, 1)
setcell(table7.cell(0,0), "DETAILS OF DISPUTE:" )
cell_of_table7 =table7.cell(1,0)
para = cell_of_table7.add_paragraph()
run_of_7 = para.add_run("THE COMM. COURTS (PRE-INSTITUTION………SETTLEMENT) RULES,2018")
run_of_7.font.name = "Times New Roman"
run_of_7.font.size = Pt(10.5)
run_of_7.underline = True
run_of_7.bold = True



table8 = create_table(doc, 1, 2)
setcell(table8.cell(0,1), "Nature of disputes as per section 2(1)(c) of the Commercial Courts Act, 2015 (4 of 2016):")



doc.save("output.docx")
