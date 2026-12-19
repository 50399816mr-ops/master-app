@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ===============================================
echo   بناء برنامج "مواعيد استلام الشركات"
echo ===============================================
echo.

where node >nul 2>nul
if errorlevel 1 (
  echo [خطأ] تعذر العثور على Node.js على جهازك.
  echo ثبّت Node.js أولاً من الموقع: https://nodejs.org
  echo ثم أعد تشغيل هذا الملف.
  echo.
  pause
  exit /b 1
)

echo تم العثور على Node.js بنجاح.
echo.
echo [1/2] جارٍ تثبيت مكوّنات البرنامج ...
echo (يحتاج اتصالاً بالإنترنت، وقد يستغرق عدة دقائق، فضلًا انتظر)
echo.
call npm install
if errorlevel 1 (
  echo.
  echo [خطأ] حدث خطأ أثناء تثبيت المكوّنات. راجع الرسائل أعلاه.
  pause
  exit /b 1
)

echo.
echo [2/2] جارٍ بناء ملف التثبيت ...
echo.
call npm run dist
if errorlevel 1 (
  echo.
  echo [خطأ] حدث خطأ أثناء بناء ملف التثبيت. راجع الرسائل أعلاه.
  pause
  exit /b 1
)

echo.
echo ===============================================
echo تم بناء البرنامج بنجاح.
echo ستجد ملف التثبيت (Setup .exe) داخل مجلد "dist"
echo بجانب هذا الملف. سيُفتح المجلد تلقائيًا الآن.
echo ===============================================
echo.
if exist "dist" start "" explorer "dist"
pause
