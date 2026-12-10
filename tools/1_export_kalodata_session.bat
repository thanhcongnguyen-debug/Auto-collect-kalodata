@echo off
chcp 65001 >nul
echo === BUOC 1: Mo Chrome de dang nhap Kalodata (dong Chrome sau khi dang nhap xong) ===
call "C:\Users\ASUS\.gemini\config\sidecars\kalodata-daily-health-beauty\open_kalodata_login.bat"
echo.
echo Sau khi ban da dang nhap vao han trang Kalodata va DONG CUA SO CHROME do lai:
pause
echo.
echo === BUOC 2: Xuat chuoi Secret cho GitHub Actions ===
python "%~dp0export_kalodata_session.py"
if %ERRORLEVEL% EQU 0 (
    echo.
    echo Dang mo file KALODATA_STORAGE_STATE_B64.txt de ban copy...
    notepad "%~dp0..\out\KALODATA_STORAGE_STATE_B64.txt"
)
pause
