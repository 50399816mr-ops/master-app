@echo off
chcp 65001 >nul
rem تشغيل خادم مواعيد استلام الشركات — ضع هذا الملف بجانب البرنامج وملف Excel على السيرفر ثم اضغطه
start "" "%~dp0Master-Leader-Schedule-Portable-1.0.0.exe" --ml-server
