#!/var/www/html/sertifikat/sertifikat-env/bin/python3
import cgi
import cgitb
import json
import math
import statistics as stat
from datetime import datetime
import os

from docx import Document
"""
# import library utk membuat file doc 
import docx

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.shared import Inches


# Import doc to pdf converter
# from docx2pdf import convert
"""

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

class Item(BaseModel):
	bukti_daftar : list

app = FastAPI()

origins = [
    "http://localhost",		
]

app.add_middleware(
    CORSMiddleware,
    allow_origins=origins,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.post("/buktidaftar/")

async def create_item(item: Item):	
	"""
	cgitb.enable()

	print("Content-Type: text/html\n")
	#doc = docx.Document('master_sertifikat.docx')
	doc = docx.Document('bukti_daftar_terbaru.docx')
	"""
	return item



