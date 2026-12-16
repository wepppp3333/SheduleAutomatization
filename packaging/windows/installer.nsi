Unicode true
!include "MUI2.nsh"
!include "x64.nsh"
!include "WinVer.nsh"
Name "Barco Automation - pilot"
OutFile "${OUTPUT}"
InstallDir "$LOCALAPPDATA\BarcoAutomation"
InstallDirRegKey HKCU "Software\BarcoAutomation" "InstallRoot"
VIProductVersion "${NUMERIC_VERSION}"
VIAddVersionKey "ProductName" "Barco Automation pilot"
VIAddVersionKey "FileDescription" "Offline Windows cinema API installer"
VIAddVersionKey "ProductVersion" "${VERSION}"
VIAddVersionKey "FileVersion" "${NUMERIC_VERSION}"
VIAddVersionKey "LegalCopyright" "Private pilot build"
RequestExecutionLevel admin
SetCompressor /SOLID lzma
ShowInstDetails show
!define MUI_ABORTWARNING
!define MUI_WELCOMEPAGE_TEXT "Pilot installer for Windows 10/11 x64.$\r$\nIncludes Python and API dependencies.$\r$\nTailscale must be installed and signed in; Chrome must be installed.$\r$\nNo projector commands are sent. Updates require confirmation and an idle API."
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!define MUI_FINISHPAGE_TEXT "Installation finished. The guardian runs in the logged-in cinema user session.$\r$\nUse Start Menu > Barco Automation > Connection details to enter a pairing code from the Mac admin.$\r$\nNo manual token transfer is required. Pilot: do not press projector controls."
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_LANGUAGE "English"
Function .onInit
  SetRegView 64
  ${IfNot} ${RunningX64}
    MessageBox MB_ICONSTOP "Windows x64 is required."
    Abort
  ${EndIf}
  ${IfNot} ${AtLeastWin10}
    MessageBox MB_ICONSTOP "Windows 10 or later is required."
    Abort
  ${EndIf}
FunctionEnd
Section "Install / update"
  InitPluginsDir
  SetOutPath "$PLUGINSDIR\payload"
  File /r "${PAYLOAD}/*"
  DetailPrint "Verifying and configuring offline payload. Follow the configuration window."
  ${DisableX64FSRedirection}
  ExecWait '"$SYSDIR\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "$PLUGINSDIR\payload\setup\install.ps1" -PayloadRoot "$PLUGINSDIR\payload" -InstallRoot "$INSTDIR"' $0
  ${EnableX64FSRedirection}
  ${If} $0 != 0
    MessageBox MB_ICONSTOP "Installation did not complete (code $0). See %LOCALAPPDATA%\BarcoAutomationSetup\setup.log. Do not retry hardware commands."
    SetErrorLevel $0
    Abort
  ${EndIf}
SectionEnd
