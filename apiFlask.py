from flask import Flask, request
from flask_restful import Resource, Api
from flask_cors import CORS

app = Flask(__name__)
api = Api(app)
CORS(app)

class BuktiDaftar(Resource):
	respon = []
	def buatBuktiDaftar(self, data):
		import docx
		from docx.shared import Pt
		import datetime
		import subprocess
		
		doc = docx.Document('bukti_daftar_terbaru.docx')
		isian = [data["bukti_daftar"][0][16],data["bukti_daftar"][0][2],data["bukti_daftar"][0][3]]
		
		dataTabel = []
		for i, itemData in enumerate(data["bukti_daftar"]):
			dataTabel.append([itemData[6],f"{itemData[7]} / {itemData[8]}",itemData[9], itemData[11], itemData[10], itemData[12]]) 

		"""
		dataTabel = [data["bukti_daftar"][0][6],f"{data['bukti_daftar'][0][7]} / {data['bukti_daftar'][0][8]}",data['bukti_daftar'][0][9], data['bukti_daftar'][0][11], data['bukti_daftar'][0][10], data['bukti_daftar'][0][12]]
		"""
		"""
		for index, baris in enumerate(doc.tables[0].rows):
			if index == 0:
				baris.cells[2].paragraphs[0].text = isian[index]

			else: 
				if index == 3:
					for idxRow, row in enumerate(baris.cells[1].tables[0].rows):
						if idxRow > 0:
							for idxCell, cell in enumerate(row.cells):
								if idxCell < len(dataTabel):
									cell.paragraphs[0].text = str(dataTabel[idxCell])
									cell.paragraphs[0].runs[0].font.size = Pt(8)
				else:	
					baris.cells[2].paragraphs[0].text = isian[index].replace("\n", " ")	
		
		"""

		for index, baris in enumerate(doc.tables[0].rows):
			if index == 0:
				baris.cells[2].paragraphs[0].text = isian[index]

			else: 
				if index == 3:
					#for idxRow, row in enumerate(baris.cells[1].tables[0].rows):
					for idItem, item in enumerate(data["bukti_daftar"]):
						#if idxRow > 0:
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
		
		subprocess.call(['soffice',
                 #'--headless',
                 '--convert-to',
                 'pdf',
                 '--outdir',
                 'bukti_daftar_folder/',
                 'bukti_daftar_folder/bukti_daftar_terbaru_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx'])

		#return data, 201
		return "Bukti Pendaftaran Telah Berhasil Dibuat", 201
			
	def post(self):
		data = request.get_json(force=True)
		buatBuktiDaftar.respon = [1,2,3]
		return buatBuktiDaftar.respon
		#return self.buatBuktiDaftar(data), 201

	def get(self):
		return buatBuktiDaftar.respon
		
	def monthToBln(self, bln):
		a = {"January" : "Januari","February" : "Februari","March" : "Maret","April" : "April","May" : "Mei","June" : "Juni","July" : "Juli","August" : "Agustus","September" : "September","October" : "Oktober","November" : "Nopember","December" : "Desember"}
		
		return a[bln];
	
	
	
api.add_resource(BuktiDaftar, "/buktidaftar", methods=["GET","POST"])

if __name__ == "__main__":
	app.run(debug=True, host= '192.168.100.28', port=5005)
