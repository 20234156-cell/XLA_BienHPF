@echo off
rem De tai 22 - Nhom 16: chay kiem thu ham loi va toan bo thuc nghiem.
rem So lieu ghi vao results\, hinh ghi vao figures\. Bao cao Word va PDF khong bi thay doi.
chcp 65001 >nul
setlocal
cd /d "%~dp0src"

set "PY="
python --version >nul 2>nul
if not errorlevel 1 set "PY=python"
if not defined PY (
    py -3 --version >nul 2>nul
    if not errorlevel 1 set "PY=py -3"
)
if not defined PY (
    echo Khong tim thay Python. Hay cai Python 3.10 tro len tu https://www.python.org
    echo va tick chon "Add python.exe to PATH" khi cai dat.
    goto :ket_thuc
)

%PY% -c "import numpy, cv2, scipy, matplotlib" >nul 2>nul
if errorlevel 1 (
    echo Dang cai cac thu vien can thiet...
    %PY% -m pip install -r ..\requirements.txt
    if errorlevel 1 goto :loi
)

echo.
echo [1/3] Kiem thu ham loi
%PY% test_edge_hpf.py || goto :loi

echo.
echo [2/3] Chay thuc nghiem, mat khoang 30 giay...
if not exist ..\results mkdir ..\results
%PY% experiments.py > ..\results\console.txt || goto :loi
type ..\results\console.txt

echo.
echo [3/3] Ve cac hinh bo sung...
%PY% plot_extra.py || goto :loi
%PY% plot_extra2.py || goto :loi

echo.
echo Hoan thanh. So lieu trong thu muc results, hinh trong thu muc figures.
start "" "%~dp0figures"
goto :ket_thuc

:loi
echo.
echo Co loi khi chay chuong trinh, xem thong bao phia tren.

:ket_thuc
echo.
pause
