Unicode True
Name "薪酬助手"
OutFile "dist\PayrollAssistant-Setup-x64.exe"
InstallDir "$LOCALAPPDATA\Programs\PayrollAssistant"
RequestExecutionLevel user
SetCompressor zlib
Icon "build\logo.ico"
UninstallIcon "build\logo.ico"
!include MUI2.nsh
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "SimpChinese"
Section
  SetOutPath "$INSTDIR"
  File /r "build\win\*"
  WriteUninstaller "$INSTDIR\Uninstall.exe"
  CreateShortcut "$DESKTOP\薪酬助手.lnk" "$INSTDIR\pythonw.exe" '"$INSTDIR\app.py"' "$INSTDIR\logo.ico"
  CreateShortcut "$SMPROGRAMS\薪酬助手.lnk" "$INSTDIR\pythonw.exe" '"$INSTDIR\app.py"' "$INSTDIR\logo.ico"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\PayrollAssistant" "DisplayVersion" "${APPVERSION}"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\PayrollAssistant" "DisplayName" "薪酬助手"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\PayrollAssistant" "UninstallString" '"$INSTDIR\Uninstall.exe"'
SectionEnd
Section "Uninstall"
  Delete "$DESKTOP\薪酬助手.lnk"
  Delete "$SMPROGRAMS\薪酬助手.lnk"
  DeleteRegKey HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\PayrollAssistant"
  !include "build\remove-files.nsh"
  Delete "$INSTDIR\Uninstall.exe"
  RMDir "$INSTDIR"
SectionEnd
