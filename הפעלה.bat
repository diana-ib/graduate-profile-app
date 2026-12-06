@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo.
echo  פרופיל הבוגר — הפעלה בלי Cursor
echo  --------------------------------
echo.

where py >nul 2>&1
if errorlevel 1 (
  echo  לא נמצא Python במחשב.
  echo  התקיני Python מאתר python.org וסמני "Add python.exe to PATH".
  echo.
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo  יוצר סביבה וירטואלית...
  py -3 -m venv .venv
  if errorlevel 1 (
    echo  יצירת הסביבה נכשלה.
    pause
    exit /b 1
  )
)

call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip >nul
echo  מתקין חבילות בסביבה הווירטואלית...
python -m pip install -r requirements.txt
if errorlevel 1 (
  echo  ההתקנה נכשלה.
  pause
  exit /b 1
)

echo.
echo  האפליקציה נפתחת בדפדפן.
echo  במחשב הזה:  http://localhost:8501
echo  ממחשב אחר באותה רשת: כתובת המחשב הזה, פורט 8501
echo  לעצירה: סגרי את החלון הזה.
echo.

python -m streamlit run streamlit_app.py --server.address 0.0.0.0 --server.port 8501 --server.headless false --browser.serverAddress localhost
if errorlevel 1 (
  echo.
  echo  ההפעלה נכשלה.
  pause
)
