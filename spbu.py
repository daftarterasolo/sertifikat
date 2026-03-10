from flask import Flask, request, send_file, render_template, Response
from flask_restful import Resource, Api
from flask_cors import CORS
import json
import docx

data = {
"bukti_daftar" : [[
  "2024-03-01T06:59:55.518Z",
  13,
  "SPBU 44.571.30 BANJARSARI",
  "Jl. Sumpah Pemuda No. 37 Banjarsari, Surakarta",
  "Banjarsari",
  "62",
  "PUBBM",
  "60 liter/min",
  "6 liter/min",
  "TATSUNO",
  "AA298738",
  "SSB3662",
  1,
  "Jepang",
  "he-vI",
  ".18",
  "Pertamax ",
  "13/PUBBM/TULK/III/2024",
  147
],[
  "2024-03-01T06:59:55.518Z",
  13,
  "SPBU 44.571.30 BANJARSARI",
  "Jl. Sumpah Pemuda No. 37 Banjarsari, Surakarta",
  "Banjarsari",
  "62",
  "PUBBM",
  "60 liter/min",
  "6 liter/min",
  "TATSUNO",
  "AA298738",
  "SSB3662",
  2,
  "Jepang",
  "he-vI",
  ".18",
  "Pertamax ",
  "13/PUBBM/TULK/III/2024",
  147
],[
  "2024-03-01T06:59:55.518Z",
  13,
  "SPBU 44.571.30 BANJARSARI",
  "Jl. Sumpah Pemuda No. 37 Banjarsari, Surakarta",
  "Banjarsari",
  "62",
  "PUBBM",
  "60 liter/min",
  "6 liter/min",
  "TATSUNO",
  "AA298738",
  "SSB3662",
  3,
  "Jepang",
  "he-vI",
  ".18",
  "Pertamax ",
  "13/PUBBM/TULK/III/2024",
  147
],[
  "2024-03-01T06:59:55.518Z",
  13,
  "SPBU 44.571.30 BANJARSARI",
  "Jl. Sumpah Pemuda No. 37 Banjarsari, Surakarta",
  "Banjarsari",
  "62",
  "PUBBM",
  "60 liter/min",
  "6 liter/min",
  "TATSUNO",
  "AA298738",
  "SSB3662",
  4,
  "Jepang",
  "he-vI",
  ".18",
  "Pertamax ",
  "13/PUBBM/TULK/III/2024",
  147
],[
  "2024-03-01T06:59:55.518Z",
  13,
  "SPBU 44.571.30 BANJARSARI",
  "Jl. Sumpah Pemuda No. 37 Banjarsari, Surakarta",
  "Banjarsari",
  "62",
  "PUBBM",
  "60 liter/min",
  "6 liter/min",
  "TATSUNO",
  "AA298738",
  "SSB3662",
  5,
  "Jepang",
  "he-vI",
  ".18",
  "Pertamax ",
  "13/PUBBM/TULK/III/2024",
  147
],[
  "2024-03-01T06:59:55.518Z",
  13,
  "SPBU 44.571.30 BANJARSARI",
  "Jl. Sumpah Pemuda No. 37 Banjarsari, Surakarta",
  "Banjarsari",
  "62",
  "PUBBM",
  "60 liter/min",
  "6 liter/min",
  "TATSUNO",
  "AA298738",
  "SSB3662",
  6,
  "Jepang",
  "he-vI",
  ".18",
  "Pertamax ",
  "13/PUBBM/TULK/III/2024",
  147
]]
}


isian = [data["bukti_daftar"][0][17],data["bukti_daftar"][0][2],data["bukti_daftar"][0][3]]

dataTabel = []
for i, itemData in enumerate(data["bukti_daftar"]):
	dataTabel.append([itemData[6],f"{itemData[7]} / {itemData[8]}",itemData[9], itemData[11], itemData[10], itemData[12]]) 



def extractDocument():
	doc = docx.Document('bukti_daftar_terbaru_spbu.docx')

	for idx, tabel in enumerate(doc.tables):
		if idx % 2 == 0 :
			 extractTable(tabel, idx)
       #print(idx)

def extractTable(tabel, idx):
	for index, baris in enumerate(tabel.rows):
		if index == 0:
			baris.cells[2].paragraphs[0].text = isian[index]
			print(f"{index} : {baris.cells[2].paragraphs[0].text}")
		elif index == 3:
			#print(f"{index} : {baris.cells[1].tables[0]}")
			extractSubTable(baris.cells[1].tables[0], 2*idx)
		else :
			baris.cells[1].paragraphs[0].text = isian[index].replace("\n", " ")
			print(f"{index} : {baris.cells[1].paragraphs[0].text}")
	
def extractSubTable(subTable, id_dataTabel):
	
	#for idRow, row in enumerate(subTable.rows):
	for idItem in range(len(dataTabel) - id_dataTabel):
		#if 0 < idRow < 5 :
		if idItem < 4 : 
			data = []
			#for idCell, cell in enumerate(row.cells):
			for idCell, cell in enumerate(subTable.rows[idItem+1].cells):
				if idCell < len(dataTabel[id_dataTabel]):
					cell.paragraphs[0].text = str(dataTabel[id_dataTabel][idCell])
					data.append(cell.text)
			
			id_dataTabel += 1
			print(f"{data}")



if __name__ == "__main__":

	extractDocument()

#isian = [data["bukti_daftar"][0][16],data["bukti_daftar"][0][2],data["bukti_daftar"][0][3]]

#dataTabel = []
#for i, itemData in enumerate(data["bukti_daftar"]):
#	dataTabel.append([itemData[6],f"{itemData[7]} / {itemData[8]}",itemData[9], itemData[11], itemData[10], itemData[12]]) 

"""
for index, baris in enumerate(doc.tables[0].rows):
	if index == 0:
		baris.cells[2].paragraphs[0].text = isian[index]

	else: 
		if index == 3:
			#for idxRow, row in enumerate(baris.cells[1].tables[0].rows):
			for idItem, item in enumerate(data["bukti_daftar"]):
				
				barisTabel = baris.cells[1].tables[0].rows[idItem+1]
				for idxCell, cell in enumerate(barisTabel.cells):
					if idxCell < len(dataTabel[idItem]):
						cell.paragraphs[0].text = str(dataTabel[idItem][idxCell])
						cell.paragraphs[0].runs[0].font.size = Pt(8)
		else:	
			baris.cells[2].paragraphs[0].text = isian[index].replace("\n", " ")	


x = datetime.datetime.now().strftime("%d %B %Y").split()
x[1] = self.monthToBln(x[1])

doc.tables[1].rows[0].cells[0].paragraphs[0].text = 'Surakarta, '+"{} {} {}".format(*x)

doc.save('bukti_daftar_folder/bukti_daftar_terbaru_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx')
"""