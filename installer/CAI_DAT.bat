@echo off
chcp 65001 >nul
echo ==============================================
echo  Cai dat Tao diem nhan dien thong minh V20
echo ==============================================
echo.
echo Hay DONG CorelDRAW truoc khi cai. Bam phim bat ky de tiep tuc...
pause >nul
set FOUND=0
for /d %%V in ("%APPDATA%\Corel\CorelDRAW Graphics Suite *") do (
  if exist "%%V\Draw\GMS" (
    echo Cai vao: %%V\Draw\GMS
    copy /Y "%~dp0OngVietQR4Marks.gms" "%%V\Draw\GMS\" >nul
    copy /Y "%~dp0ovqr_*.ico" "%%V\Draw\GMS\" >nul
    set FOUND=1
  )
)
if "%FOUND%"=="0" (
  echo KHONG tim thay thu muc GMS cua CorelDRAW trong %APPDATA%\Corel
  echo Hay chep tay 2 loai file vao thu muc GMS ^(xem HUONG_DAN.txt^).
) else (
  echo.
  echo XONG. Mo CorelDRAW va lam theo HUONG_DAN.txt buoc 2.
)
echo.
pause
