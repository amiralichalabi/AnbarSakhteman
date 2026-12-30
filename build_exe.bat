@echo off
chcp 65001 >nul
call .venv\Scripts\activate
pip install pyinstaller --quiet
pyinstaller --noconfirm --onefile --name "AnbarSakhteman" --add-data "static;static" --hidden-import "uvicorn.logging" --hidden-import "uvicorn.loops" --hidden-import "uvicorn.loops.auto" --hidden-import "uvicorn.protocols" --hidden-import "uvicorn.protocols.http" --hidden-import "uvicorn.protocols.http.auto" --hidden-import "uvicorn.lifespan" --hidden-import "uvicorn.lifespan.on" app.py
echo.
echo فایل اجرایی در پوشه dist\AnbarSakhteman.exe ساخته شد!
pause
