from flask import Flask, send_file, render_template
#from flask_restful import Api, Resource
#from flask_cors import CORS


#app = Flask(__name__)
#api = Api(app)
#CORS(app)

app = Flask(__name__)

@app.route('/')
def home():
	return render_template("down.html")

"""
@app.route('/download')
def download_file():
	berkas = "master.docx"
	return send_file(berkas, as_attachment = True)
"""
"""
class BuktiDaftar(Resource):
	def home():
		return render_template("download.html")


class DownloadFile(Resource):
	def download_file():
		berkas = "master.docx"
		return send_file(berkas, as_attachment = True)


api.add_resource(BuktiDaftar, "/downloadpage/")
api.add_resource(DownloadFile, "/download/")
"""

if __name__ == "__main__":
	#app.run(debug=True, host= '192.168.100.106', port=5005)
	app.run(debug=True, port=5006)

