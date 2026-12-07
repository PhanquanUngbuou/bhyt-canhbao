@echo off
REM Bam dup de cap nhat phan mem len ban moi nhat tren GitHub (can mang, may da cai Git).
REM Du lieu noi bo (dulieu, ketqua, nhan_vien.xlsx, bhxh_ky_truoc.json, hoc_tu_bhxh.json...) giu nguyen.
cd /d "%~dp0"
set /p VB=<VERSION
echo Phien ban dang dung: %VB%
where git >nul 2>nul || (echo May chua cai Git: tai tai git-scm.com, hoac cap nhat bang Cach 2 trong HUONG_DAN.md & pause & exit /b 1)
if not exist ".git" (echo Thu muc nay khong tai bang Git: cap nhat bang Cach 2 ^(tai ZIP, chep de^) trong HUONG_DAN.md & pause & exit /b 1)
echo Dang tai ban moi...
git pull --ff-only || (echo Cap nhat loi. Thuong do may nay da tu sua file cua phan mem ^(danhmuc\chuyen_de.xlsx, cau_hinh.json^). Bao phong KHTH. & pause & exit /b 1)
if exist ".venv\Scripts\pip.exe" (echo Kiem tra thu vien... & ".venv\Scripts\pip" install -q -r requirements.txt)
set /p VB=<VERSION
echo.
echo Xong. Phien ban hien tai: %VB%
pause
