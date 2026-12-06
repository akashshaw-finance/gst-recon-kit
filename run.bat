@echo off
cd /d "%~dp0"
python -m pip install -q -r requirements.txt
if not exist sample_data\gstr2b.xlsx python make_sample_data.py
python gst_recon.py
pause
