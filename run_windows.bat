@echo off
chcp 65001 >nul
echo ============================================
echo   راه اندازی سامانه انبارداری صنعت ساختمان
echo ============================================
if not exist ".venv" (
    echo در حال ساخت محیط مجازی پایتون...
    python -m venv .venv
)
call .venv\Scripts\activate
echo در حال بررسی و نصب کتابخانه های مورد نیاز...
pip install -r requirements.txt --quiet
echo در حال اجرا روی http://127.0.0.1:8080 ...
python app.py
pause
