from flask import Flask, request, send_file, render_template, Response
from flask_restful import Resource, Api
from flask_cors import CORS
import json

app = Flask(__name__)
api = Api(app)
CORS(app, resources={r"/buktidaftar":{"origins": ["https://redapp.metrologi.ska", "http://localhost"]}})
CORS(app, resources={r"/buktidaftartera":{"origins": ["https://redapp.metrologi.ska", "http://localhost"]}})
CORS(app, resources={r"/buktidaftarspbu":{"origins": ["https://redapp.metrologi.ska", "http://localhost"]}})
CORS(app, resources={r"/buktidaftarloko":{"origins": ["https://redapp.metrologi.ska", "http://localhost"]}})
CORS(app, resources={r"/buktidaftarmassal":{"origins": ["https://redapp.metrologi.ska", "http://localhost"]}})
CORS(app, resources={r"/sertifikat_tuk":{"origins": ["https://redapp.metrologi.ska", "http://localhost"]}})
#CORS(app, origins=["http://localhost:80","http://localhost:80/sertifikat/ujiApi.html", "https://redapp.metrologi.ska/", "https://192.168.100.106:443/", "https://192.168.100.31:443/", "*"])
#CORS(app)

@api.representation('application/octet-stream')
def output_file(data,code,headers):
	response = send_file(
		f"{data['directory']}/{data['filename']}",
		mimetype = "application/octet-stream",
		as_attachment = True
	)

	return response


class BuktiDaftar(Resource):
	namaFile = "" 
	status = False

	def genarateDataTabel(self, data):
		dataTabel = []
		
		for i, itemData in enumerate(data):
			dataTabel.append([itemData[6],f"{itemData[7]} / {itemData[8]}",itemData[9], itemData[11], itemData[10], itemData[12], 'SAH / BATAL'])

		return dataTabel 

	def getDate(self, data):
		x = data[0][0][:10].split("-")[::-1]
		x[1] = self.monthToBln(x[1]) 
		return x

	def getMasterDoc(self):
		return 'bukti_daftar_terbaru.docx'
	
	def jenisTera(self):
		return 'tuk'

	def obyek(self):
		return 'TERA ULANG'

	def buatBuktiDaftar(self, data):
		import docx
		from docx.shared import Pt
		import datetime
		import subprocess

		try :
			#doc = docx.Document('bukti_daftar_terbaru.docx')
			doc = docx.Document(self.getMasterDoc())

			isian = [data["bukti_daftar"][0][16],data["bukti_daftar"][0][2],data["bukti_daftar"][0][3], self.obyek()]
			
			dataTabel = self.genarateDataTabel(data["bukti_daftar"])
			
			for index, baris in enumerate(doc.tables[0].rows):
				if index == 0:
					baris.cells[3].paragraphs[0].text = isian[index]
					baris.cells[3].paragraphs[0].runs[0].font.bold = True

				else: 
					"""
					if index == 3:
						#for idxRow, row in enumerate(baris.cells[1].tables[0].rows):
						for idItem, item in enumerate(data["bukti_daftar"]):
							
							barisTabel = baris.cells[1].tables[0].rows[idItem+1]
							for idxCell, cell in enumerate(barisTabel.cells):
								if idxCell < len(dataTabel[idItem]):
									cell.paragraphs[0].text = str(dataTabel[idItem][idxCell])
									cell.paragraphs[0].runs[0].font.size = Pt(10)
					"""
					if index == 4:
						for idItem, item in enumerate(data["bukti_daftar"]):
							
							barisTabel = baris.cells[0].tables[0].rows[idItem+1]
							for idxCell, cell in enumerate(barisTabel.cells):
								if idxCell < len(dataTabel[idItem]):
									cell.paragraphs[0].text = str(dataTabel[idItem][idxCell])
									cell.paragraphs[0].runs[0].font.size = Pt(10)

					else:	
						baris.cells[2].paragraphs[0].text = ': '+isian[index].replace("\n", " ")	
						if index == 1:
							baris.cells[2].paragraphs[0].runs[0].font.bold = True	
			
			
			#x = datetime.datetime.now().strftime("%d %B %Y").split()
			#x[1] = self.monthToBln(x[1])
			x = self.getDate(data["bukti_daftar"])
			
			doc.tables[1].rows[0].cells[0].paragraphs[0].text = 'Surakarta, '+"{} {} {}".format(*x)
			

			doc.save('bukti_daftar_folder/bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx')
			
			subprocess.call(['soffice',
	                 #'--headless',
	                 '--convert-to',
	                 'pdf',
	                 '--outdir',
	                 'bukti_daftar_folder/',
	                 'bukti_daftar_folder/bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx'])

			BuktiDaftar.namaFile = 'bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.pdf'
			BuktiDaftar.status = True
			#return {"status" : "success", "msg" : "Bukti Pendaftaran Telah Berhasil Dibuat", "file" : BuktiDaftar.namaFile}

		except Exception as e :
			BuktiDaftar.status = False
			return e;
			#return {"status" : "failed", "msg" : e}


	
	def post(self):
		data = request.get_json(force = True)
		#return Response(json.dumps({'file' : self.getDate(data["bukti_daftar"])}),status = 201,mimetype = 'application/json',headers = {'Access-Control-Allow-Origin' : request.headers['Origin']})

		allowedOrigins = ["https://redapp.metrologi.ska","https://sert.metrologi.ska","http://localhost"]

		if request.headers['Origin'] in allowedOrigins:
			self.buatBuktiDaftar(data)

			
			if BuktiDaftar.status == True:
				return Response(json.dumps({'file' : BuktiDaftar.namaFile}),status = 201,mimetype = 'application/json',headers = {'Access-Control-Allow-Origin' : request.headers['Origin']})
			else:
				#return "Internal Server Error", 500
				return BuktiDaftar, 500
		

	def get(self):
		return {
			"directory" : "bukti_daftar_folder/",
			"filename" : BuktiDaftar.namaFile
		}

	
	def monthToBln(self, bln):
		a = {"01" : "Januari","02" : "Februari","03" : "Maret","04" : "April","05" : "Mei","06" : "Juni","07" : "Juli","08" : "Agustus","09" : "September","10" : "Oktober","11" : "Nopember","12" : "Desember"}
		
		return a[bln];


class BuktiDaftarTUKMassal(BuktiDaftar):
	def getMasterDoc(self):
		return 'bukti_daftar_terbaru_massal.docx'

	def genarateDataTabel(self, data):
		dataTabel = []
		
		for i, itemData in enumerate(data):
			dataTabel.append([itemData[2].split(" / ")[0],itemData[6],f"{itemData[7]} / {itemData[8]}",itemData[9], itemData[11], itemData[10], itemData[12], 'SAH / BATAL'])

		return dataTabel 

	def buatNoUrutTabel(self):
		return [0,3,5,8,10,13,15,18]


	def buatBuktiDaftar(self, data):
		import docx
		import math
		from docx.shared import Pt
		import datetime
		import subprocess

		try :
			#doc = docx.Document('bukti_daftar_terbaru.docx')
			doc = docx.Document(self.getMasterDoc())

			isian = ["/".join(data["bukti_daftar"][0][16].split("/")[0:5]),data["bukti_daftar"][0][2].split(" / ")[1],data["bukti_daftar"][0][3], self.obyek()]
			
			dataTabel = self.genarateDataTabel(data["bukti_daftar"])
			
			deretTabel = self.buatNoUrutTabel()
			
			x = self.getDate(data["bukti_daftar"])

			for j in range(math.ceil(len(data["bukti_daftar"])/6)):
				no_urut_tbl = self.buatNoUrutTabel()[j]
				for index, baris in enumerate(doc.tables[no_urut_tbl].rows):
					if index == 0:
						baris.cells[3].paragraphs[0].text = isian[index]
						baris.cells[3].paragraphs[0].runs[0].font.bold = True
					else:
						if index != 4:
							baris.cells[2].paragraphs[0].text = ': '+isian[index].replace("\n", " ")	
							if index == 1:
								baris.cells[2].paragraphs[0].runs[0].font.bold = True	

				
				doc.tables[no_urut_tbl+1].rows[0].cells[0].paragraphs[0].text = 'Surakarta, '+"{} {} {}".format(*x)			
			
			
			for j in range(math.ceil(len(data["bukti_daftar"])/6)):
				no_urut_tbl = self.buatNoUrutTabel()[j]
				tabelUttp = doc.tables[no_urut_tbl].rows[4].cells[0].tables[0].rows
				for id_baris, baris in enumerate(tabelUttp):
					if id_baris != 0:
						dt_idx = 6*j+(id_baris-1)
						for id_cell, cell in enumerate(baris.cells):
							try:
								cell.paragraphs[0].text = str(dataTabel[dt_idx][id_cell])
								cell.paragraphs[0].runs[0].font.size = Pt(9)
							except:
								pass
						#baris.cells[0].paragraphs[0].text = "test"
				#doc.tables[no_urut_tbl].rows[4].cells[0].tables[0].rows[1].cells[0].paragraphs[0].text = "test"

			
			"""
			for j in range(math.ceil(len(data["bukti_daftar"])/6)):
				no_urut_tbl = self.buatNoUrutTabel()[j]
				
				for index, baris in enumerate(doc.tables[no_urut_tbl].rows):
					if index == 0:
						baris.cells[3].paragraphs[0].text = isian[index]
						baris.cells[3].paragraphs[0].runs[0].font.bold = True
						
					else: 
						if index == 4:
							#for idItem, item in enumerate(data["bukti_daftar"]):
							for idItem in range(6):
								c = 6*j+idItem	
								barisTabel = baris.cells[0].tables[0].rows[idItem+1]
								for idxCell, cell in enumerate(barisTabel.cells):
									#if idxCell < len(dataTabel[idItem]):
									if idxCell < len(dataTabel[c]):
										#cell.paragraphs[0].text = str(dataTabel[idItem][idxCell])
										cell.paragraphs[0].text = str(dataTabel[c][idxCell])
										cell.paragraphs[0].runs[0].font.size = Pt(10)

						else:	
							baris.cells[2].paragraphs[0].text = ': '+isian[index].replace("\n", " ")	
							if index == 1:
								baris.cells[2].paragraphs[0].runs[0].font.bold = True	
	
			"""

			
			#x = self.getDate(data["bukti_daftar"])
			
			#doc.tables[no_urut_tbl+1].rows[0].cells[0].paragraphs[0].text = 'Surakarta, '+"{} {} {}".format(*x)
			

			doc.save('bukti_daftar_folder/bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx')
			
			subprocess.call(['soffice',
	                 #'--headless',
	                 '--convert-to',
	                 'pdf',
	                 '--outdir',
	                 'bukti_daftar_folder/',
	                 'bukti_daftar_folder/bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx'])

			BuktiDaftar.namaFile = 'bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.pdf'
			BuktiDaftar.status = True
			#return {"status" : "success", "msg" : "Bukti Pendaftaran Telah Berhasil Dibuat", "file" : BuktiDaftar.namaFile}

		except Exception as e :
			BuktiDaftar.status = False
			return e;
			#return {"status" : "failed", "msg" : e}
	
	
	"""
	def post(self):
		data = request.get_json(force = True)
		#return Response(json.dumps({'file' : self.getDate(data["bukti_daftar"])}),status = 201,mimetype = 'application/json',headers = {'Access-Control-Allow-Origin' : request.headers['Origin']})

		allowedOrigins = ["https://redapp.metrologi.ska","https://sert.metrologi.ska","http://localhost"]
		#return Response(json.dumps({'file' : len(data["bukti_daftar"])}),status = 201,mimetype = 'application/json',headers = {'Access-Control-Allow-Origin' : request.headers['Origin']})

		
		if request.headers['Origin'] in allowedOrigins:
			self.buatBuktiDaftar(data)

			
			if BuktiDaftar.status == True:
				return Response(json.dumps({'file' : BuktiDaftar.namaFile}),status = 201,mimetype = 'application/json',headers = {'Access-Control-Allow-Origin' : request.headers['Origin']})
			else:
				#return "Internal Server Error", 500
				return BuktiDaftar, 500
	"""



class BuktiDaftarTera(BuktiDaftar):
	def genarateDataTabel(self, data):
		dataTabel = []
		
		for i, itemData in enumerate(data):
			if itemData[6] == 'DL' or itemData[6] == 'TAK':
				dataTabel.append([itemData[6],f"{itemData[7]} / {itemData[8]}",itemData[9], itemData[11], f" - ", itemData[13],'SAH / BATAL'])
			else:
				dataTabel.append([itemData[6],f"{itemData[7]} / {itemData[8]}",itemData[9], itemData[11], f"{itemData[10]} - {itemData[10]+itemData[13]-1}", itemData[13],'SAH / BATAL'])

		return dataTabel 

	def jenisTera(self):
		return 'tera'

	def obyek(self):
		return 'TERA'



class BuktiDaftarSpbu(BuktiDaftar):
#class BuktiDaftarSpbu(Resource):

	def genarateDataTabel(self, data):
		dataTabel = []
		
		for i, itemData in enumerate(data):
			#dataTabel.append([itemData[6],f"{itemData[7]} / {itemData[8]}",itemData[9], itemData[11], itemData[10], itemData[12], 'SAH/BATAL'])
			dataTabel.append([f"{itemData[6]} {itemData[16]} {itemData[15]}", itemData[7],itemData[9], itemData[11], itemData[10], itemData[12], 'SAH/BATAL'])

		return dataTabel
	
	def getMasterDoc(self):
		return 'bukti_daftar_terbaru_spbu.docx'

	def jenisTera(self):
		return 'spbu'

	def obyek(self):
		return 'SPBU'

	def buatBuktiDaftar(self, data):
		import docx
		from docx.shared import Pt
		import datetime
		import subprocess
		import math


		try :
			doc = docx.Document(self.getMasterDoc())
			isian = [data["bukti_daftar"][0][17],data["bukti_daftar"][0][2],data["bukti_daftar"][0][3]]
			
			dataTabel = self.genarateDataTabel(data["bukti_daftar"])
			
			x = self.getDate(data["bukti_daftar"])


			for idx, tabel in enumerate(doc.tables):
				if idx % 2 == 0:
					if len(dataTabel) - idx*2 > 0 :
						for index, baris in enumerate(tabel.rows):
							if index == 0:
								baris.cells[3].paragraphs[0].text = isian[index]
								baris.cells[3].paragraphs[0].runs[0].font.bold = True
							elif index == 3:
								baris.cells[1].paragraphs[0].text = ': Tera / Tera Ulang PUBBM'
							elif index == 4:
								id_dataTabel = 2*idx
								subTable = baris.cells[1].tables[0]
								
								for idItem in range(len(dataTabel) - id_dataTabel):
									if idItem < 4 :
										
										
										for idCell, cell in enumerate(subTable.rows[idItem+1].cells):
											if idCell < len(dataTabel[id_dataTabel]):
												cell.paragraphs[0].text = str(dataTabel[id_dataTabel][idCell])
												cell.paragraphs[0].runs[0].font.size = Pt(9)
												
										id_dataTabel += 1
							else :
								baris.cells[1].paragraphs[0].text = ': '+isian[index].replace("\n", " ")
								
								if index == 1:
									baris.cells[1].paragraphs[0].runs[0].font.bold = True
										
				else : 
					tabel.rows[0].cells[0].paragraphs[0].text = 'Surakarta, '+"{} {} {}".format(*x)


			doc.save('bukti_daftar_folder/bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx')
			
			
			subprocess.call(['soffice',
	                 #'--headless',
	                 '--convert-to',
	                 'pdf',
	                 '--outdir',
	                 'bukti_daftar_folder/',
	                 'bukti_daftar_folder/bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx'])
			BuktiDaftar.namaFile = 'bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.pdf'
			
			BuktiDaftar.status = True
			return self.getMasterDoc();

		except Exception as e :
			BuktiDaftar.status = False
			#return e

	def post(self):
		data = request.get_json(force = True)
		allowedOrigins = ["https://redapp.metrologi.ska","https://sert.metrologi.ska","http://localhost"]

		if request.headers['Origin'] in allowedOrigins:
			hasil = self.buatBuktiDaftar(data)
			
			if BuktiDaftar.status == True:
				return Response(json.dumps({'file' : BuktiDaftar.namaFile}),status = 201,mimetype = 'application/json',headers = {'Access-Control-Allow-Origin' : request.headers['Origin']})
			else:
				return "Internal Server Error", 500
				#return BuktiDaftar, 500
			
	def get(self):
		return {
			"directory" : "bukti_daftar_folder/",
			"filename" : BuktiDaftar.namaFile
		}



class BuktiDaftarLoko(BuktiDaftar):
	def jenisTera(self):
		return 'loko'

	def obyek(self):
		return 'LOKO (TERA / TERA ULANG LUAR KANTOR)'
		
	def getMasterDoc(self):
		return 'bukti_daftar_terbaru_loko.docx'
	

	def buatBuktiDaftar(self, data):
		import docx
		from docx.shared import Pt
		import datetime
		import subprocess
		import math

		try :
			#doc = docx.Document('bukti_daftar_terbaru.docx')
			doc = docx.Document(self.getMasterDoc())

			#isian = [data["bukti_daftar"][0][16],data["bukti_daftar"][0][2],data["bukti_daftar"][0][3], self.obyek()]
			
			dataTabel = self.genarateDataTabel(data["bukti_daftar"])
			
			panjangData = len(data["bukti_daftar"])
			loopLength = 4
			indeks = 0

			for i in range(math.ceil(len(data["bukti_daftar"])/4)):
				
				isian = [data["bukti_daftar"][i][16],data["bukti_daftar"][i][2],data["bukti_daftar"][i][3], self.obyek()]
				for index, baris in enumerate(doc.tables[i+i].rows):
					if index == 0:
						baris.cells[3].paragraphs[0].text = isian[index]
						baris.cells[3].paragraphs[0].runs[0].font.bold = True

					else: 
						if index == 4:

							for k in range(loopLength):
								barisTabel = baris.cells[0].tables[0].rows[k+1]
								for idxCell, cell in enumerate(barisTabel.cells):
									if idxCell < len(dataTabel[indeks]):
										cell.paragraphs[0].text = str(dataTabel[indeks][idxCell])
										cell.paragraphs[0].runs[0].font.size = Pt(9)
								
								indeks = indeks + 1
							"""
							for idItem, item in enumerate(data["bukti_daftar"]):
								
								barisTabel = baris.cells[0].tables[0].rows[idItem+1]
								for idxCell, cell in enumerate(barisTabel.cells):
									if idxCell < len(dataTabel[idItem]):
										cell.paragraphs[0].text = str(dataTabel[idItem][idxCell])
										cell.paragraphs[0].runs[0].font.size = Pt(10)
							"""
							panjangData = panjangData - 4
							if panjangData > 4 or panjangData == 4 :
								loopLength = 4
							else:
								loopLength = panjangData % 4

						else:	
							baris.cells[2].paragraphs[0].text = ': '+isian[index].replace("\n", " ")	
							if index == 1:
								baris.cells[2].paragraphs[0].runs[0].font.bold = True	
			
			
				#x = datetime.datetime.now().strftime("%d %B %Y").split()
				#x[1] = self.monthToBln(x[1])
				x = self.getDate(data["bukti_daftar"])
				
				doc.tables[i+i+1].rows[0].cells[0].paragraphs[0].text = 'Surakarta, '+"{} {} {}".format(*x)
			

			doc.save('bukti_daftar_folder/bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx')
			
			subprocess.call(['soffice',
	                 #'--headless',
	                 '--convert-to',
	                 'pdf',
	                 '--outdir',
	                 'bukti_daftar_folder/',
	                 'bukti_daftar_folder/bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.docx'])

			BuktiDaftar.namaFile = 'bukti_daftar_'+self.jenisTera()+'_'+str(data["bukti_daftar"][0][1])+'_'+"{}_{}_{}".format(*x)+'.pdf'
			BuktiDaftar.status = True
			#return {"status" : "success", "msg" : "Bukti Pendaftaran Telah Berhasil Dibuat", "file" : BuktiDaftar.namaFile}

		except Exception as e :
			BuktiDaftar.status = False
			return e;
			#return {"status" : "failed", "msg" : e}




####################################################### Bagian Sertifikat ###################################################
#############################################################################################################################

class SertifikatTuk(Resource):
	nama_file = "test"
	status = False

	def post(self):
		data = request.get_json(force=True)
		self.buatSertifikat(data)

		return Response(json.dumps({'file' : SertifikatTuk.nama_file}), status = 201, mimetype = 'application/json', headers = {'Access-Control-Allow-Origin' : request.headers['Origin']})

	def get(self):
		return {
			"directory" : "sertifikat_folder/",
			"filename" : SertifikatTuk.nama_file
		}

	def monthEnglishToBhs(self, bln):
		a = {"January" : "Januari","February" : "Februari","March" : "Maret","April" : "April","May" : "Mei","June" : "Juni","July" : "Juli","August" : "Agustus","September" : "September","October" : "Oktober","November" : "Nopember","December" : "Desember"}
		
		return a[bln];
	
	def buatSertifikat(self, data):
		import docx
		from docx.shared import Pt
		import datetime
		import subprocess
		import math

		if "PUBBM" in data['norder']:
			doc = docx.Document('master_sertifikat_spbu_revisi.docx')
		else:
			doc = docx.Document('master_sertifikat.docx')

		doc.paragraphs[1].runs[0].text = 'Nomor : DG.02.14 / '+data["nurut"]+' / '+data["norder"].split("/")[3]+' / '+data["norder"].split("/")[4]
		
		isian = [data["mrk"]+' / '+data["mdl"]+' / '+data["srlnum"], data["kapDayabaca"], data["buatan"], data["wtu"], data["almt"], data["pb"], data["tglTera"]]

		i = 0
		for index, baris in enumerate(doc.tables[0].rows):
			
			if index > 2 and index == 3:
				baris.cells[3].paragraphs[0].runs[0].text = data['utp']
			else :
				if index == 0:
					baris.cells[5].paragraphs[0].runs[0].text = 'Nomor Order : '+data["norder"].replace("/", " / ")
					baris.cells[5].paragraphs[0].runs[0].bold = True
					#print(baris.cells[5].paragraphs[0].runs[0].text)
				elif index > 2 and index < 11:
					baris.cells[3].paragraphs[0].runs[0].text = isian[i]
					baris.cells[3].paragraphs[0].runs[0].bold = False
					if index == 7:
						baris.cells[3].paragraphs[0].runs[0].bold = True
					if index == 9 and len(isian[i].split(" - ")) > 1:
						baris.cells[3].paragraphs[0].runs[0].text = isian[i].split(" - ")[0]
						baris.cells[3].add_paragraph(isian[i].split(" - ")[1]).runs[0].font.name = 'Arial Narrow'
						baris.cells[3].paragraphs[1].runs[0].font.size = Pt(12)
						baris.cells[3].paragraphs[1].paragraph_format.line_spacing = 1
						baris.cells[3].paragraphs[0].paragraph_format.line_spacing = 1

					i += 1
					#print(baris.cells[0].text)
				elif index == 12:
					baris.cells[3].paragraphs[0].runs[1].text = 'Tera/Tera Ulang Tahun '+isian[6].split(" ")[2]
				elif index == 14:
					x = datetime.datetime.now().strftime("%d %B %Y").split()
					x[1] = self.monthEnglishToBhs(x[1])

					baris.cells[4].paragraphs[0].runs[0].text = 'Surakarta, '+"{} {} {}".format(*x)
			
			#print(baris.cells[0].text)

		
		for idx, brs in enumerate(doc.tables[1].rows):
			
			if idx == 0:
				brs.cells[0].paragraphs[0].runs[1].text = isian[6].split(" ")[1]+' '+str(int(isian[6].split(" ")[2])+1)
			#print(brs.cells[0].text)	
		
		namaBerkas = 'sertifikat_['+data['wtu'].replace('/','|')+']_['+data['tglTera']+']_['+data['norder'].replace('/','-')+']'

		doc.save('sertifikat_folder/'+namaBerkas+'.docx')

		subprocess.call(['soffice',
                 #'--headless',
                 '--convert-to',
                 'pdf',
                 '--outdir',
                 'sertifikat_folder/',
                 'sertifikat_folder/'+namaBerkas+'.docx'])			

		SertifikatTuk.nama_file = namaBerkas+'.pdf'

api.add_resource(BuktiDaftar, "/buktidaftar", methods=["GET","POST"])
api.add_resource(BuktiDaftarTera, "/buktidaftartera", methods=["GET","POST"])
api.add_resource(BuktiDaftarSpbu, "/buktidaftarspbu", methods=["GET","POST"])
api.add_resource(BuktiDaftarLoko, "/buktidaftarloko", methods=["GET","POST"])
api.add_resource(BuktiDaftarTUKMassal, "/buktidaftarmassal", methods=["GET","POST"])
api.add_resource(SertifikatTuk, "/sertifikat_tuk", methods=["GET","POST"])


if __name__ == "__main__":
	app.run(debug=True, host= 'sert.metrologi.ska', port=5005, ssl_context=('/home/metrologi-solo/ssl/sert.metrologi.ska/sert.metrologi.ska.crt','/home/metrologi-solo/ssl/sert.metrologi.ska/sert.metrologi.ska.private.key'))
