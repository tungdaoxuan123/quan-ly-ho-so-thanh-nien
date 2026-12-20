; NSIS Production Installer for Quản lý hồ sơ thanh niên
; Supports fresh installs and in-place upgrades (interactive or silent /S):
; - Detects existing installation & running process
; - Stops QuanLyHoSoThanhNien.exe gracefully (with force fallback)
; - Cleanly overwrites binaries in Program Files while preserving %PROGRAMDATA%\QuanLyHoSoThanhNien
; - Configures %PROGRAMDATA% permissions & Windows Firewall (TCP 3000)
; - Restarts the application automatically after install/upgrade

Unicode true
SetCompressor /SOLID lzma

!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "x64.nsh"
!include "FileFunc.nsh"

!ifndef APP_VERSION
  !define APP_VERSION "1.0.0"
!endif

!define APP_NAME "QuanLyHoSoThanhNien"
!define APP_DISPLAY_NAME "Quản lý hồ sơ thanh niên"
!define APP_PUBLISHER "Quản lý hồ sơ thanh niên"
!define APP_EXE "QuanLyHoSoThanhNien.exe"
!define APP_PORT "3000"
!define FIREWALL_RULE_NAME "Quan Ly Ho So Thanh Nien"
!define UNINST_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\${APP_NAME}"
!define DIST_DIR "..\dist\${APP_NAME}"
!define ICON_FILE "..\src\quan_ly_ho_so\static\img\favicon.ico"

!ifndef OUT_FILE
  !define OUT_FILE "..\dist\${APP_NAME}-Setup-${APP_VERSION}.exe"
!endif

Name "${APP_DISPLAY_NAME} ${APP_VERSION}"
OutFile "${OUT_FILE}"
InstallDir "$PROGRAMFILES64\${APP_NAME}"
InstallDirRegKey HKLM "${UNINST_KEY}" "InstallLocation"
RequestExecutionLevel admin
ShowInstDetails show
ShowUninstDetails show

; Modern UI configuration
!define MUI_ABORTWARNING
!define MUI_ICON "${ICON_FILE}"
!define MUI_UNICON "${ICON_FILE}"
!define MUI_FINISHPAGE_RUN "$INSTDIR\${APP_EXE}"
!define MUI_FINISHPAGE_RUN_TEXT "Khởi chạy ${APP_DISPLAY_NAME}"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "Vietnamese"
!insertmacro MUI_LANGUAGE "English"

; Global state variables
Var IsUpgrade
Var PrevVersion
Var WasRunning
Var DataRoot

; Macro to detect and stop running QuanLyHoSoThanhNien.exe cleanly
!macro StopRunningApp UN
Function ${UN}CheckAppRunning
  nsExec::ExecToStack 'cmd.exe /C tasklist.exe /FI "IMAGENAME eq ${APP_EXE}" /NH | find.exe /I "${APP_EXE}"'
  Pop $0
  Pop $1
  ${If} $0 == 0
    StrCpy $0 1
  ${Else}
    StrCpy $0 0
  ${EndIf}
  Push $0
FunctionEnd

Function ${UN}StopRunningApp
  Call ${UN}CheckAppRunning
  Pop $0
  ${If} $0 == 0
    Return
  ${EndIf}

  DetailPrint "Đang dừng tiến trình ${APP_EXE} đang chạy..."
  nsExec::ExecToLog 'taskkill.exe /IM "${APP_EXE}" /T'

  ; Wait up to 5 seconds (10 x 500ms) for graceful shutdown
  StrCpy $2 0
  ${DoWhile} $2 < 10
    Sleep 500
    Call ${UN}CheckAppRunning
    Pop $0
    ${If} $0 == 0
      DetailPrint "${APP_EXE} đã dừng an toàn."
      Return
    ${EndIf}
    IntOp $2 $2 + 1
  ${Loop}

  ; Force terminate if still running so file locks are released
  DetailPrint "Đang buộc dừng ${APP_EXE}..."
  nsExec::ExecToLog 'taskkill.exe /F /IM "${APP_EXE}" /T'
  Sleep 1500
FunctionEnd
!macroend

!insertmacro StopRunningApp ""
!insertmacro StopRunningApp "un."

Function .onInit
  ${If} ${RunningX64}
    SetRegView 64
  ${EndIf}
  SetShellVarContext all

  StrCpy $IsUpgrade 0
  StrCpy $PrevVersion ""
  StrCpy $WasRunning 0
  ; With SetShellVarContext all, $APPDATA resolves to C:\ProgramData
  StrCpy $DataRoot "$APPDATA\${APP_NAME}"

  ; Detect existing installation in registry
  ReadRegStr $PrevVersion HKLM "${UNINST_KEY}" "DisplayVersion"
  ${If} $PrevVersion != ""
    StrCpy $IsUpgrade 1
  ${EndIf}

  ; Detect if application is currently running
  Call CheckAppRunning
  Pop $WasRunning

  ${IfNot} ${Silent}
    ${If} $IsUpgrade == 1
      MessageBox MB_OKCANCEL|MB_ICONINFORMATION \
        "Phát hiện phiên bản ${APP_DISPLAY_NAME} ($PrevVersion) đã cài đặt.$\r$\n$\r$\nTrình cài đặt sẽ tự động dừng ứng dụng (nếu đang chạy), cập nhật lên phiên bản ${APP_VERSION} và khởi chạy lại.$\r$\n$\r$\nToàn bộ dữ liệu tại $DataRoot sẽ được giữ nguyên." \
        IDOK +2
      Abort
    ${ElseIf} $WasRunning == 1
      MessageBox MB_OKCANCEL|MB_ICONINFORMATION \
        "Phát hiện ${APP_EXE} đang chạy. Trình cài đặt sẽ dừng ứng dụng trước khi cài đặt và giữ nguyên dữ liệu tại $DataRoot." \
        IDOK +2
      Abort
    ${EndIf}
  ${EndIf}
FunctionEnd

Section "Install" SecInstall
  ; 1. Stop any running instance before touching files
  Call StopRunningApp

  ; 2. Cleanly remove old binaries from $INSTDIR if upgrading an existing install
  ${If} ${FileExists} "$INSTDIR\${APP_EXE}"
    DetailPrint "Đang dọn dẹp tệp phiên bản cũ tại $INSTDIR..."
    RMDir /r "$INSTDIR"
  ${EndIf}

  ; 3. Copy new application files to $INSTDIR
  SetOutPath "$INSTDIR"
  DetailPrint "Đang cài đặt phiên bản ${APP_VERSION} vào $INSTDIR..."
  File /r "${DIST_DIR}\*.*"

  ; 4. Ensure persistent data directories in %PROGRAMDATA%\QuanLyHoSoThanhNien
  DetailPrint "Đang thiết lập thư mục dữ liệu bền vững tại $DataRoot..."
  CreateDirectory "$DataRoot"
  CreateDirectory "$DataRoot\data"
  CreateDirectory "$DataRoot\uploads"
  CreateDirectory "$DataRoot\Tài liệu liên quan"
  ; Grant BUILTIN\Users (*S-1-5-32-545) Modify permissions so standard accounts can run the app
  nsExec::ExecToLog 'icacls.exe "$DataRoot" /grant *S-1-5-32-545:(OI)(CI)M /T /C /Q'

  ; 5. Configure Windows Firewall inbound rule for LAN access
  DetailPrint "Đang mở cổng ${APP_PORT} trên Windows Firewall..."
  nsExec::ExecToLog 'netsh.exe advfirewall firewall delete rule name="${FIREWALL_RULE_NAME}"'
  nsExec::ExecToLog 'netsh.exe advfirewall firewall add rule name="${FIREWALL_RULE_NAME}" dir=in action=allow protocol=TCP localport=${APP_PORT} profile=any'

  ; 6. Create shortcuts
  CreateDirectory "$SMPROGRAMS\${APP_DISPLAY_NAME}"
  CreateShortcut "$SMPROGRAMS\${APP_DISPLAY_NAME}\${APP_DISPLAY_NAME}.lnk" "$INSTDIR\${APP_EXE}" "" "$INSTDIR\${APP_EXE}" 0
  CreateShortcut "$SMPROGRAMS\${APP_DISPLAY_NAME}\Thư mục dữ liệu.lnk" "$DataRoot"
  CreateShortcut "$SMPROGRAMS\${APP_DISPLAY_NAME}\Gỡ cài đặt.lnk" "$INSTDIR\Uninstall.exe"
  CreateShortcut "$DESKTOP\${APP_DISPLAY_NAME}.lnk" "$INSTDIR\${APP_EXE}" "" "$INSTDIR\${APP_EXE}" 0

  ; 7. Write uninstaller and Add/Remove Programs metadata
  WriteUninstaller "$INSTDIR\Uninstall.exe"
  ${GetSize} "$INSTDIR" "/S=0K" $0 $1 $2
  IntFmt $0 "0x%08X" $0

  WriteRegStr HKLM "${UNINST_KEY}" "DisplayName" "${APP_DISPLAY_NAME}"
  WriteRegStr HKLM "${UNINST_KEY}" "DisplayVersion" "${APP_VERSION}"
  WriteRegStr HKLM "${UNINST_KEY}" "Publisher" "${APP_PUBLISHER}"
  WriteRegStr HKLM "${UNINST_KEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKLM "${UNINST_KEY}" "DisplayIcon" "$INSTDIR\${APP_EXE}"
  WriteRegStr HKLM "${UNINST_KEY}" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegStr HKLM "${UNINST_KEY}" "QuietUninstallString" '"$INSTDIR\Uninstall.exe" /S'
  WriteRegDWORD HKLM "${UNINST_KEY}" "NoModify" 1
  WriteRegDWORD HKLM "${UNINST_KEY}" "NoRepair" 1
  WriteRegDWORD HKLM "${UNINST_KEY}" "EstimatedSize" "$0"
SectionEnd

Function .onInstSuccess
  ; In silent mode (/S), MUI_PAGE_FINISH is skipped, so auto-restart the app here.
  ; In interactive mode, MUI_FINISHPAGE_RUN launches it when the user clicks Finish.
  ${If} ${Silent}
    SetOutPath "$INSTDIR"
    Exec '"$INSTDIR\${APP_EXE}"'
  ${EndIf}
FunctionEnd

Function un.onInit
  ${If} ${RunningX64}
    SetRegView 64
  ${EndIf}
  SetShellVarContext all
  StrCpy $DataRoot "$APPDATA\${APP_NAME}"
FunctionEnd

Section "Uninstall"
  ; Stop running instance before removing files
  Call un.StopRunningApp

  ; Remove firewall rule
  nsExec::ExecToLog 'netsh.exe advfirewall firewall delete rule name="${FIREWALL_RULE_NAME}"'

  ; Remove shortcuts
  Delete "$DESKTOP\${APP_DISPLAY_NAME}.lnk"
  RMDir /r "$SMPROGRAMS\${APP_DISPLAY_NAME}"

  ; Remove application binaries (leaves $DataRoot untouched by default)
  Delete "$INSTDIR\Uninstall.exe"
  RMDir /r "$INSTDIR"

  ; Remove uninstall registry entry
  DeleteRegKey HKLM "${UNINST_KEY}"

  ; Preserve %PROGRAMDATA%\QuanLyHoSoThanhNien unless the user explicitly chooses to delete it
  ${IfNot} ${Silent}
    ${If} ${FileExists} "$DataRoot\*.*"
      MessageBox MB_YESNO|MB_ICONQUESTION|MB_DEFBUTTON2 \
        "Bạn có muốn xóa toàn bộ dữ liệu ứng dụng tại $DataRoot (cơ sở dữ liệu, tệp đã tải lên, tài liệu liên quan)?$\r$\n$\r$\nChọn 'No' để giữ lại dữ liệu cho lần cài đặt sau." \
        IDNO KeepData
      RMDir /r "$DataRoot"
      KeepData:
    ${EndIf}
  ${EndIf}
SectionEnd
