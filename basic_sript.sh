#!/bin/bash
source /var/www/html/sertifikat/sertifikat-env/bin/activate
cd /var/www/html/sertifikat
#python3 printBuktiDaftar.py &
nohup python3 printBuktiDaftar.py > log.txt 2>&1 &
sleep 5s

if [[ $(lsof -i:5005) ]]; then
	echo "Proses sdh berjalan"
else
	echo "Error : Proses error/gagal running"
fi

