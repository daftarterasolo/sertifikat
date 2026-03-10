import json
import math
import statistics as stat
from datetime import datetime

# import library utk membuat file doc 
import docx
#from docx.enum.text import WD_ALIGN_PARAGRAPH
#from docx.shared import Pt
#from docx.shared import Inches


doc = docx.Document('master_sertifikat.docx')

for index, baris in enumerate(doc.tables[0].rows):
	
	if index == 1 or index == 2 or index == 3:
		print(baris.cells[1].text)
	else :
		if index == 0:
			baris.cells[5].paragraphs[0].runs[0].text = '110/TUK/III/2024'
			#print(baris.cells[5].paragraphs[0].runs[0].text)
		else :
			print(baris.cells[0].text)
	
	#print(baris.cells[0].text)



for idx, brs in enumerate(doc.tables[1].rows):
	
	if idx == 0:
		brs.cells[0].paragraphs[1].runs[1].text = "Desember 2027"
	print(brs.cells[0].text)	


doc.save('sertifikat_folder/sertifikat.docx')	

