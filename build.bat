@echo off
rem Builds release\print_recibos.exe (single file, no console window).
cd /d "%~dp0"
python -m pip install -r requirements.txt pyinstaller || goto :error
python -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name print_recibos --hidden-import win32timezone ^
    --distpath release --workpath build --specpath build ^
    print_recibos.pyw || goto :error
echo.
echo Done: release\print_recibos.exe
goto :eof
:error
echo Build failed.
exit /b 1
