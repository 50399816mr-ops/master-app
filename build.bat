@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem ============================================================
rem  Master-Leader-Schedule - بناء النسختين (Portable + Setup)
rem  ملاحظة ملف المشروع المضغوط: إن كان هذا الملف باسم build-bat.txt
rem  فأعد تسميته إلى build.bat أولاً (وكذلك gitignore.txt إلى .gitignore)
rem  Zip note: rename build-bat.txt to build.bat (gitignore.txt to .gitignore)
rem
rem  Setup تُبنى فقط بسكربت NSIS المخصص build\installer.nsi (makensis)
rem  وليس بمثبّت electron-builder - انظر README-EXE.md
rem ============================================================
echo ============================================
echo  Master-Leader-Schedule - بناء ملفات EXE — مواعيد استلام الشركات
echo ============================================
where node >nul 2>nul
if errorlevel 1 (
  echo لم يتم العثور على Node.js
  echo ثبّت نسخة LTS من https://nodejs.org ثم شغّل هذا الملف مرة أخرى
  pause
  exit /b 1
)
set "MAKENSIS="
where makensis >nul 2>nul
if not errorlevel 1 set "MAKENSIS=makensis"
if not defined MAKENSIS if exist "%ProgramFiles(x86)%\NSIS\makensis.exe" set "MAKENSIS=%ProgramFiles(x86)%\NSIS\makensis.exe"
if not defined MAKENSIS if exist "%ProgramFiles%\NSIS\makensis.exe" set "MAKENSIS=%ProgramFiles%\NSIS\makensis.exe"
if not defined MAKENSIS (
  echo لم يتم العثور على NSIS ^(makensis.exe^) وهو مطلوب لبناء نسخة Setup
  echo ثبّت NSIS 3.x من https://nsis.sourceforge.io/Download ثم شغّل هذا الملف مرة أخرى
  pause
  exit /b 1
)
echo [1/3] تثبيت الحزم...
call npm install
if errorlevel 1 (
  echo فشل تثبيت الحزم - تحقق من الاتصال بالإنترنت
  pause
  exit /b 1
)
echo [2/3] بناء النسخة المحمولة Portable + مجلد win-unpacked...
call npm run dist:payload
if errorlevel 1 (
  echo فشل بناء Portable
  pause
  exit /b 1
)
echo [3/3] بناء نسخة التنصيب Setup بسكربت NSIS المخصص...
pushd build
"%MAKENSIS%" installer.nsi
set "NSIS_EXIT=%errorlevel%"
popd
if not "%NSIS_EXIT%"=="0" (
  echo فشل بناء Setup بسكربت build\installer.nsi
  pause
  exit /b 1
)
if not exist "dist\Master-Leader-Schedule-Portable-1.0.0.exe" (
  echo تحذير: لم يتم العثور على dist\Master-Leader-Schedule-Portable-1.0.0.exe
  pause
  exit /b 1
)
if not exist "dist\Master-Leader-Schedule-Setup-1.0.0.exe" (
  echo تحذير: لم يتم العثور على dist\Master-Leader-Schedule-Setup-1.0.0.exe
  pause
  exit /b 1
)
echo.
echo تم بنجاح! ستجد الملفين داخل مجلد dist:
echo   Master-Leader-Schedule-Portable-1.0.0.exe  - النسخة المحمولة
echo   Master-Leader-Schedule-Setup-1.0.0.exe     - نسخة التنصيب
echo ضع النسخة المحمولة Portable مع ملف Excel في مجلد واحد
pause
