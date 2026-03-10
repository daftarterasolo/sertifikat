from flask import Flask, request, send_file, render_template
from flask_restful import Resource, Api
from flask_cors import CORS

app = Flask(__name__)
api = Api(app)
CORS(app)

@api.representation('application/octet-stream')
def file_keluaran(data, code, headers):
	response = send_file(
		data["filename"],
		mimetype = "application/octet-stream",
		as_attachment = True,
		download_name = "coba.pdf"
	)

	return response


class SumberDaya(Resource):
	deret = []
	#nama = ""
	

	def post(self):
		"""
		data = {}
		data = request.get_json(force=True)
		self.deret.append(data)
		"""
		#self.deret.append([1,2,3])
		SumberDaya.deret = [1,2,2]

		response = {
			"msg" : "success",
			"data" : SumberDaya.deret
		}
		return response, 201

	def get(self):
		#return self.deret, 200
		return SumberDaya.deret, 200


class GetFile(Resource):
	def get(self):
		return {
			"filename" : "img/test.pdf"
		}

api.add_resource(SumberDaya, "/biodata", methods=["GET","POST"])
api.add_resource(GetFile, "/download", methods=["GET"])

if __name__ == "__main__":
	app.run(debug=True,host='192.168.100.28',port=5005)