@echo off
chcp 65001 > nul
rem 윈도우에서 HarnessCheck.exe 직접 만들기 (파이썬 3.10 이상 필요)
rem   build_exe.bat  ->  dist\HarnessCheck.exe
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm --clean HarnessCheck.spec
echo.
echo Done: dist\HarnessCheck.exe
pause
