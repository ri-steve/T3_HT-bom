@echo off
REM Activate virtual environment
call .venv\Scripts\activate

REM Run the Python script with arguments
python csv_to_xlsx.py ..\bom.csv ..\bom.xlsx

REM Keep window open if run from Explorer
pause
