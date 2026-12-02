@echo off
rem Stiahne vsetky obchody (Alza, modivo, ...) a publikuje na web (GitHub Pages).
rem Spusta sa z Planovaca uloh. Log: out\log.txt

cd /d "%~dp0"
if not exist out mkdir out

echo ===== %date% %time% ===== >> out\log.txt
py run_all.py --push >> out\log.txt 2>&1
echo Navratovy kod: %errorlevel% >> out\log.txt
exit /b %errorlevel%
