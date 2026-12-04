
Unicode true
!include "MUI2.nsh"
Name "Daily Cash Entry"
OutFile "DailyCashEntry-Setup.exe"
InstallDir "$LOCALAPPDATA\Programs\Daily Cash Entry"
InstallDirRegKey HKCU "Software\Daily Cash Entry" "InstallDir"
RequestExecutionLevel user
Icon "assets\app.ico"
!define MUI_ICON "assets\app.ico"
!define MUI_UNICON "assets\app.ico"
!define MUI_WELCOMEFINISHPAGE_BITMAP "assets\welcome.bmp"
!define MUI_HEADERIMAGE
!define MUI_HEADERIMAGE_BITMAP "assets\header.bmp"
!define MUI_FINISHPAGE_RUN "$INSTDIR\DailyCashEntry.exe"
!define MUI_FINISHPAGE_RUN_TEXT "Launch Daily Cash Entry"
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "English"

Section "Install"
  SetOutPath "$INSTDIR"
  File "build\DailyCashEntry.exe"
  File "build\WebView2Loader.dll"
  File "README.md"
  WriteRegStr HKCU "Software\Daily Cash Entry" "InstallDir" "$INSTDIR"
  WriteUninstaller "$INSTDIR\Uninstall.exe"
  CreateDirectory "$SMPROGRAMS\Daily Cash Entry"
  CreateShortCut "$SMPROGRAMS\Daily Cash Entry\Daily Cash Entry.lnk" "$INSTDIR\DailyCashEntry.exe"
  CreateShortCut "$DESKTOP\Daily Cash Entry.lnk" "$INSTDIR\DailyCashEntry.exe"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\DailyCashEntry" "DisplayName" "Daily Cash Entry"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\DailyCashEntry" "DisplayVersion" "1.0.0"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\DailyCashEntry" "Publisher" "Daily Cash Entry"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\DailyCashEntry" "DisplayIcon" "$INSTDIR\DailyCashEntry.exe"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\DailyCashEntry" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\DailyCashEntry" "InstallLocation" "$INSTDIR"
  WriteRegDWORD HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\DailyCashEntry" "NoModify" 1
  WriteRegDWORD HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\DailyCashEntry" "NoRepair" 1
SectionEnd

Section "Uninstall"
  Delete "$INSTDIR\DailyCashEntry.exe"
  Delete "$INSTDIR\WebView2Loader.dll"
  Delete "$INSTDIR\README.md"
  Delete "$INSTDIR\Uninstall.exe"
  Delete "$SMPROGRAMS\Daily Cash Entry\Daily Cash Entry.lnk"
  RMDir "$SMPROGRAMS\Daily Cash Entry"
  Delete "$DESKTOP\Daily Cash Entry.lnk"
  DeleteRegKey HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\DailyCashEntry"
  DeleteRegKey HKCU "Software\Daily Cash Entry"
  ; Your DailyCashEntry.xlsx data file is intentionally KEPT.
  RMDir "$INSTDIR"
SectionEnd
