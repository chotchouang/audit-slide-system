@echo off
chcp 65001 >nul
echo ====================================================
echo   Audit Monthly Report System (Auto-PPTX Dashboard)
echo ====================================================
if not exist ".venv" (
    echo [1/2] กำลังสร้างสภาพแวดล้อม Python และติดตั้งไลบรารีครั้งแรก...
    python -m venv .venv
    call .venv\Scripts\activate.bat
    pip install -r requirements.txt
) else (
    call .venv\Scripts\activate.bat
)
echo [2/2] กำลังเปิดหน้าเว็บ Dashboard...
streamlit run app.py
pause
