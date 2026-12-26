; Master-Leader-Schedule — Windows installer (NSIS, per-user, no admin needed)
; This custom script is the ONLY Setup builder (QA A1): compile it with
; makensis AFTER electron-builder produced dist\win-unpacked + the Portable
; exe (`npm run dist:payload`). Do NOT use electron-builder's nsis target —
; it produces a different installer without these guarantees.
;   cd build && makensis installer.nsi   (paths below are relative to the
;                                        build folder; build.bat does this)
; Payload files are listed EXACTLY (QA A2) — no wildcards on install or
; uninstall, so installing into a non-dedicated folder can never delete
; unrelated files, and the Excel data file + .bak are always preserved.
; When upgrading Electron, refresh the exact lists from dist\win-unpacked;
; makensis fails loudly if a listed file is missing.
Unicode True
!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "x64.nsh"
!include "FileFunc.nsh"

Name "مواعيد استلام الشركات - MASTER LEADER"
OutFile "..\dist\Master-Leader-Schedule-Setup-1.0.0.exe"
InstallDir "$LOCALAPPDATA\Programs\Master-Leader-Schedule"
InstallDirRegKey HKCU "Software\Master-Leader-Schedule" "InstallDir"
RequestExecutionLevel user
SetCompressor /SOLID lzma
BrandingText "مواعيد استلام الشركات - MASTER LEADER"

VIProductVersion "1.0.0.0"
VIAddVersionKey "ProductName" "مواعيد استلام الشركات - MASTER LEADER"
VIAddVersionKey "FileDescription" "مواعيد استلام الشركات - MASTER LEADER Setup"
VIAddVersionKey "FileVersion" "1.0.0.0"
VIAddVersionKey "CompanyName" "Master-Leader-Schedule"
VIAddVersionKey "LegalCopyright" "Master-Leader-Schedule"

!define MUI_ICON "icon.ico"
!define MUI_UNICON "icon.ico"
!define MUI_ABORTWARNING
!define MUI_FINISHPAGE_RUN "$INSTDIR\Master-Leader-Schedule.exe"
!define MUI_FINISHPAGE_RUN_TEXT "تشغيل مواعيد استلام الشركات الآن"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_UNPAGE_FINISH

!insertmacro MUI_LANGUAGE "Arabic"
!insertmacro MUI_LANGUAGE "English"

; The payload is x64-only: refuse to install on 32-bit Windows (QA A5)
; instead of installing an app that cannot start.
Function .onInit
  ${IfNot} ${RunningX64}
    MessageBox MB_OK|MB_ICONSTOP "مواعيد استلام الشركات يتطلب ويندوز 64-بت، ولا يعمل على ويندوز 32-بت.$\r$\nMaster-Leader-Schedule (Company Schedule) requires 64-bit Windows and cannot run on 32-bit Windows."
    Abort
  ${EndIf}
FunctionEnd

; Refuse obviously wrong target folders (QA A2): drive root, Windows and
; Program Files themselves, or a folder that looks like another Electron
; app (has resources\app.asar but is not a Master-Leader-Schedule install).
Function .onVerifyInstDir
  StrLen $0 $INSTDIR
  ${If} $0 <= 3
    Abort
  ${EndIf}
  ${If} $INSTDIR == $WINDIR
  ${OrIf} $INSTDIR == $SYSDIR
  ${OrIf} $INSTDIR == $PROGRAMFILES
  ${OrIf} $INSTDIR == $PROGRAMFILES64
    Abort
  ${EndIf}
  ${If} ${FileExists} "$INSTDIR\resources\app.asar"
    ${IfNot} ${FileExists} "$INSTDIR\Master-Leader-Schedule.exe"
      Abort
    ${EndIf}
  ${EndIf}
FunctionEnd

; Close ONLY a Master-Leader-Schedule process running from $INSTDIR (QA A6), after
; asking (except silent mode). A Portable copy running from elsewhere is
; never killed. Sets $0 = "cancel" if the user cancels.
; Note: an install path containing an apostrophe breaks the PowerShell
; single-quoted comparison; then nothing is killed and locked files make
; the installer offer Retry/Abort as usual.
Function CloseInstalledApp
  StrCpy $0 ""
  IfSilent +4
  MessageBox MB_OKCANCEL|MB_ICONEXCLAMATION "إن كان التطبيق يعمل من مجلد التثبيت فسيُغلق الآن لإكمال التثبيت. احفظ عملك أولاً.$\r$\nIf the app is running from the install folder it will be closed now. Save your work first." IDOK +3
  StrCpy $0 "cancel"
  Return
  nsExec::ExecToLog "powershell -NoProfile -ExecutionPolicy Bypass -Command $\"Get-CimInstance Win32_Process | Where-Object { $$_.Name -eq $\'Master-Leader-Schedule.exe$\' -and $$_.ExecutablePath -eq $\'$INSTDIR\Master-Leader-Schedule.exe$\' } | ForEach-Object { Stop-Process -Id $$_.ProcessId -Force }$\""
  Sleep 600
FunctionEnd

Function un.CloseInstalledApp
  StrCpy $0 ""
  IfSilent +4
  MessageBox MB_OKCANCEL|MB_ICONEXCLAMATION "إن كان التطبيق يعمل من مجلد التثبيت فسيُغلق الآن لإكمال إلغاء التثبيت. احفظ عملك أولاً.$\r$\nIf the app is running from the install folder it will be closed now. Save your work first." IDOK +3
  StrCpy $0 "cancel"
  Return
  nsExec::ExecToLog "powershell -NoProfile -ExecutionPolicy Bypass -Command $\"Get-CimInstance Win32_Process | Where-Object { $$_.Name -eq $\'Master-Leader-Schedule.exe$\' -and $$_.ExecutablePath -eq $\'$INSTDIR\Master-Leader-Schedule.exe$\' } | ForEach-Object { Stop-Process -Id $$_.ProcessId -Force }$\""
  Sleep 600
FunctionEnd

Section "مواعيد استلام الشركات" SecMain
  Call CloseInstalledApp
  ${If} $0 == "cancel"
    Abort "أُلغي التثبيت. / Installation cancelled."
  ${EndIf}
  ; Exact payload files only (no recursive copy, no wildcards).
  SetOutPath "$INSTDIR"
  File "..\dist\win-unpacked\chrome_100_percent.pak"
  File "..\dist\win-unpacked\chrome_200_percent.pak"
  File "..\dist\win-unpacked\d3dcompiler_47.dll"
  File "..\dist\win-unpacked\ffmpeg.dll"
  File "..\dist\win-unpacked\icudtl.dat"
  File "..\dist\win-unpacked\libEGL.dll"
  File "..\dist\win-unpacked\libGLESv2.dll"
  File "..\dist\win-unpacked\LICENSE.electron.txt"
  File "..\dist\win-unpacked\LICENSES.chromium.html"
  File "..\dist\win-unpacked\Master-Leader-Schedule.exe"
  File "..\dist\win-unpacked\resources.pak"
  File "..\dist\win-unpacked\snapshot_blob.bin"
  File "..\dist\win-unpacked\v8_context_snapshot.bin"
  File "..\dist\win-unpacked\vk_swiftshader.dll"
  File "..\dist\win-unpacked\vk_swiftshader_icd.json"
  File "..\dist\win-unpacked\vulkan-1.dll"
  SetOutPath "$INSTDIR\locales"
  File "..\dist\win-unpacked\locales\af.pak"
  File "..\dist\win-unpacked\locales\am.pak"
  File "..\dist\win-unpacked\locales\ar.pak"
  File "..\dist\win-unpacked\locales\bg.pak"
  File "..\dist\win-unpacked\locales\bn.pak"
  File "..\dist\win-unpacked\locales\ca.pak"
  File "..\dist\win-unpacked\locales\cs.pak"
  File "..\dist\win-unpacked\locales\da.pak"
  File "..\dist\win-unpacked\locales\de.pak"
  File "..\dist\win-unpacked\locales\el.pak"
  File "..\dist\win-unpacked\locales\en-GB.pak"
  File "..\dist\win-unpacked\locales\en-US.pak"
  File "..\dist\win-unpacked\locales\es-419.pak"
  File "..\dist\win-unpacked\locales\es.pak"
  File "..\dist\win-unpacked\locales\et.pak"
  File "..\dist\win-unpacked\locales\fa.pak"
  File "..\dist\win-unpacked\locales\fi.pak"
  File "..\dist\win-unpacked\locales\fil.pak"
  File "..\dist\win-unpacked\locales\fr.pak"
  File "..\dist\win-unpacked\locales\gu.pak"
  File "..\dist\win-unpacked\locales\he.pak"
  File "..\dist\win-unpacked\locales\hi.pak"
  File "..\dist\win-unpacked\locales\hr.pak"
  File "..\dist\win-unpacked\locales\hu.pak"
  File "..\dist\win-unpacked\locales\id.pak"
  File "..\dist\win-unpacked\locales\it.pak"
  File "..\dist\win-unpacked\locales\ja.pak"
  File "..\dist\win-unpacked\locales\kn.pak"
  File "..\dist\win-unpacked\locales\ko.pak"
  File "..\dist\win-unpacked\locales\lt.pak"
  File "..\dist\win-unpacked\locales\lv.pak"
  File "..\dist\win-unpacked\locales\ml.pak"
  File "..\dist\win-unpacked\locales\mr.pak"
  File "..\dist\win-unpacked\locales\ms.pak"
  File "..\dist\win-unpacked\locales\nb.pak"
  File "..\dist\win-unpacked\locales\nl.pak"
  File "..\dist\win-unpacked\locales\pl.pak"
  File "..\dist\win-unpacked\locales\pt-BR.pak"
  File "..\dist\win-unpacked\locales\pt-PT.pak"
  File "..\dist\win-unpacked\locales\ro.pak"
  File "..\dist\win-unpacked\locales\ru.pak"
  File "..\dist\win-unpacked\locales\sk.pak"
  File "..\dist\win-unpacked\locales\sl.pak"
  File "..\dist\win-unpacked\locales\sr.pak"
  File "..\dist\win-unpacked\locales\sv.pak"
  File "..\dist\win-unpacked\locales\sw.pak"
  File "..\dist\win-unpacked\locales\ta.pak"
  File "..\dist\win-unpacked\locales\te.pak"
  File "..\dist\win-unpacked\locales\th.pak"
  File "..\dist\win-unpacked\locales\tr.pak"
  File "..\dist\win-unpacked\locales\uk.pak"
  File "..\dist\win-unpacked\locales\ur.pak"
  File "..\dist\win-unpacked\locales\vi.pak"
  File "..\dist\win-unpacked\locales\zh-CN.pak"
  File "..\dist\win-unpacked\locales\zh-TW.pak"
  SetOutPath "$INSTDIR\resources"
  File "..\dist\win-unpacked\resources\app.asar"
  File "..\dist\win-unpacked\resources\elevate.exe"
  SetOutPath "$INSTDIR"
  WriteUninstaller "$INSTDIR\Uninstall.exe"
  CreateShortcut "$DESKTOP\مواعيد استلام الشركات.lnk" "$INSTDIR\Master-Leader-Schedule.exe" "" "$INSTDIR\Master-Leader-Schedule.exe" 0
  CreateDirectory "$SMPROGRAMS\مواعيد استلام الشركات"
  CreateShortcut "$SMPROGRAMS\مواعيد استلام الشركات\مواعيد استلام الشركات.lnk" "$INSTDIR\Master-Leader-Schedule.exe" "" "$INSTDIR\Master-Leader-Schedule.exe" 0
  CreateShortcut "$SMPROGRAMS\مواعيد استلام الشركات\إلغاء تثبيت مواعيد استلام الشركات.lnk" "$INSTDIR\Uninstall.exe"
  WriteRegStr HKCU "Software\Master-Leader-Schedule" "InstallDir" "$INSTDIR"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "DisplayName" "مواعيد استلام الشركات - MASTER LEADER"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "QuietUninstallString" '"$INSTDIR\Uninstall.exe" /S'
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "DisplayIcon" "$INSTDIR\Master-Leader-Schedule.exe,0"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "Publisher" "Master-Leader-Schedule"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "DisplayVersion" "1.0.0"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "InstallLocation" "$INSTDIR"
  ${GetSize} "$INSTDIR" "/S=0K" $1 $2 $3
  ${If} $1 == 0
    StrCpy $1 275876 ; fallback: payload size in KiB at 1.0.0
  ${EndIf}
  WriteRegDWORD HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "EstimatedSize" $1
  WriteRegDWORD HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "NoModify" 1
  WriteRegDWORD HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule" "NoRepair" 1
SectionEnd

Section "Uninstall"
  Call un.CloseInstalledApp
  ${If} $0 == "cancel"
    Abort "أُلغي إلغاء التثبيت. / Uninstall cancelled."
  ${EndIf}
  Delete "$DESKTOP\مواعيد استلام الشركات.lnk"
  Delete "$SMPROGRAMS\مواعيد استلام الشركات\مواعيد استلام الشركات.lnk"
  Delete "$SMPROGRAMS\مواعيد استلام الشركات\إلغاء تثبيت مواعيد استلام الشركات.lnk"
  RMDir "$SMPROGRAMS\مواعيد استلام الشركات"
  ; Exact known program files only — NO wildcards, NO recursive deletes.
  ; The Excel data file (بيانات_مواعيد_استلام_الشركات.xlsx), its .bak, any
  ; user-chosen data file and anything else in the folder are preserved;
  ; the folders below are removed only if they end up empty.
  Delete "$INSTDIR\locales\af.pak"
  Delete "$INSTDIR\locales\am.pak"
  Delete "$INSTDIR\locales\ar.pak"
  Delete "$INSTDIR\locales\bg.pak"
  Delete "$INSTDIR\locales\bn.pak"
  Delete "$INSTDIR\locales\ca.pak"
  Delete "$INSTDIR\locales\cs.pak"
  Delete "$INSTDIR\locales\da.pak"
  Delete "$INSTDIR\locales\de.pak"
  Delete "$INSTDIR\locales\el.pak"
  Delete "$INSTDIR\locales\en-GB.pak"
  Delete "$INSTDIR\locales\en-US.pak"
  Delete "$INSTDIR\locales\es-419.pak"
  Delete "$INSTDIR\locales\es.pak"
  Delete "$INSTDIR\locales\et.pak"
  Delete "$INSTDIR\locales\fa.pak"
  Delete "$INSTDIR\locales\fi.pak"
  Delete "$INSTDIR\locales\fil.pak"
  Delete "$INSTDIR\locales\fr.pak"
  Delete "$INSTDIR\locales\gu.pak"
  Delete "$INSTDIR\locales\he.pak"
  Delete "$INSTDIR\locales\hi.pak"
  Delete "$INSTDIR\locales\hr.pak"
  Delete "$INSTDIR\locales\hu.pak"
  Delete "$INSTDIR\locales\id.pak"
  Delete "$INSTDIR\locales\it.pak"
  Delete "$INSTDIR\locales\ja.pak"
  Delete "$INSTDIR\locales\kn.pak"
  Delete "$INSTDIR\locales\ko.pak"
  Delete "$INSTDIR\locales\lt.pak"
  Delete "$INSTDIR\locales\lv.pak"
  Delete "$INSTDIR\locales\ml.pak"
  Delete "$INSTDIR\locales\mr.pak"
  Delete "$INSTDIR\locales\ms.pak"
  Delete "$INSTDIR\locales\nb.pak"
  Delete "$INSTDIR\locales\nl.pak"
  Delete "$INSTDIR\locales\pl.pak"
  Delete "$INSTDIR\locales\pt-BR.pak"
  Delete "$INSTDIR\locales\pt-PT.pak"
  Delete "$INSTDIR\locales\ro.pak"
  Delete "$INSTDIR\locales\ru.pak"
  Delete "$INSTDIR\locales\sk.pak"
  Delete "$INSTDIR\locales\sl.pak"
  Delete "$INSTDIR\locales\sr.pak"
  Delete "$INSTDIR\locales\sv.pak"
  Delete "$INSTDIR\locales\sw.pak"
  Delete "$INSTDIR\locales\ta.pak"
  Delete "$INSTDIR\locales\te.pak"
  Delete "$INSTDIR\locales\th.pak"
  Delete "$INSTDIR\locales\tr.pak"
  Delete "$INSTDIR\locales\uk.pak"
  Delete "$INSTDIR\locales\ur.pak"
  Delete "$INSTDIR\locales\vi.pak"
  Delete "$INSTDIR\locales\zh-CN.pak"
  Delete "$INSTDIR\locales\zh-TW.pak"
  RMDir "$INSTDIR\locales"
  Delete "$INSTDIR\resources\app.asar"
  Delete "$INSTDIR\resources\elevate.exe"
  RMDir "$INSTDIR\resources"
  Delete "$INSTDIR\chrome_100_percent.pak"
  Delete "$INSTDIR\chrome_200_percent.pak"
  Delete "$INSTDIR\d3dcompiler_47.dll"
  Delete "$INSTDIR\ffmpeg.dll"
  Delete "$INSTDIR\icudtl.dat"
  Delete "$INSTDIR\libEGL.dll"
  Delete "$INSTDIR\libGLESv2.dll"
  Delete "$INSTDIR\LICENSE.electron.txt"
  Delete "$INSTDIR\LICENSES.chromium.html"
  Delete "$INSTDIR\Master-Leader-Schedule.exe"
  Delete "$INSTDIR\resources.pak"
  Delete "$INSTDIR\snapshot_blob.bin"
  Delete "$INSTDIR\v8_context_snapshot.bin"
  Delete "$INSTDIR\vk_swiftshader.dll"
  Delete "$INSTDIR\vk_swiftshader_icd.json"
  Delete "$INSTDIR\vulkan-1.dll"
  Delete "$INSTDIR\Uninstall.exe"
  RMDir "$INSTDIR" ; succeeds only if no data/other files remain
  DeleteRegKey HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Master-Leader-Schedule"
  DeleteRegKey HKCU "Software\Master-Leader-Schedule"
  ; Deliberately kept: %APPDATA%\master-leader-schedule (config.json with the linked
  ; Excel path + local app data), so reinstalling finds the same data file.
SectionEnd
