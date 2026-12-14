@echo off
cd /d "%~dp0"
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean --onefile --windowed --name MisraRatingTool_v3 --add-data "BannerBosch.jpg;." --add-data "Logo_Bosch_B&W.png;." misra_rating_tool_v3.py
if errorlevel 1 pause
