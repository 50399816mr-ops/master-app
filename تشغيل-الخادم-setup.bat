@echo off
chcp 65001 >nul
rem تشغيل خادم مواعيد استلام الشركات من النسخة المثبتة — انسخ هذا الملف إلى مجلد السيرفر مع ملف Excel ثم اضغطه
set "APP=%LOCALAPPDATA%\Programs\Master-Leader-Schedule\Master-Leader-Schedule.exe"
if not exist "%APP%" (
  echo لم يتم العثور على البرنامج المثبت. ثبّت Setup أولاً أو استخدم نسخة Portable مع ملف تشغيلها.
  pause
  exit /b 1
)
start "" "%APP%" --ml-server
