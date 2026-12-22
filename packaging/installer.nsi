Unicode true
SetCompressor /SOLID lzma
!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "x64.nsh"
!include "FileFunc.nsh"
!include "nsDialogs.nsh"
!include "WinMessages.nsh"

!ifndef APP_VERSION
  !define APP_VERSION "1.0.1"
!endif
!define APP_NAME "QuanLyHoSoThanhNien"
!define APP_DISPLAY_NAME "Quản lý hồ sơ thanh niên"
!define APP_EXE "${APP_NAME}.exe"
!define UNINSTALL_EXE "Uninstall-QuanLyHoSoThanhNien.exe"
!define FIREWALL_RULE "Quan Ly Ho So Thanh Nien LAN"
!define ICON_FILE "..\src\quan_ly_ho_so\static\img\favicon.ico"
!ifndef DIST_DIR
  !define DIST_DIR "..\dist\${APP_NAME}"
!endif
!ifndef DEPLOY_HELPER_DIR
  !define DEPLOY_HELPER_DIR "..\build\installer-helper\deploy-program"
!endif
!ifndef OUT_FILE
  !define OUT_FILE "..\dist\${APP_NAME}-Setup-${APP_VERSION}.exe"
!endif
!ifdef QLHS_TEST_ROOT
  !define PRODUCT_HIVE HKCU
  !define UNINST_KEY "Software\${APP_NAME}\InstallerTest-${QLHS_TEST_ID}"
  !define INSTALL_ROOT "${QLHS_TEST_ROOT}\program"
  !define DATA_ROOT "${QLHS_TEST_ROOT}\storage"
  !define MUTEX_NAME "${APP_NAME}_SetupTest-${QLHS_TEST_ID}"
  RequestExecutionLevel user
!else
  !define PRODUCT_HIVE HKLM
  !define UNINST_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\${APP_NAME}"
  !define INSTALL_ROOT "$PROGRAMFILES64\${APP_NAME}"
  !define DATA_ROOT "$APPDATA\${APP_NAME}"
  !define MUTEX_NAME "Global\${APP_NAME}_Setup"
  RequestExecutionLevel admin
!endif

Name "${APP_DISPLAY_NAME} ${APP_VERSION}"
OutFile "${OUT_FILE}"
InstallDir "${INSTALL_ROOT}"
ShowInstDetails show
ShowUninstDetails show
!define MUI_ABORTWARNING
!define MUI_ICON "${ICON_FILE}"
!define MUI_UNICON "${ICON_FILE}"
!define MUI_FINISHPAGE_TEXT "Đã cài đặt. Hãy mở ứng dụng từ Start Menu hoặc lối tắt trên Desktop."
!insertmacro MUI_PAGE_WELCOME
Page custom LegacyPage LegacyPageLeave
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "Vietnamese"

Var DataRoot
Var LegacySource
Var SourceInput
Var AppUserSid
Var OldInstall
Var OldProgram
Var OldVersion
Var OldUninstaller
Var LegacyDisabled
Var MigrationDone
Var ActivationError
Var FailureStage
Var NewUninstaller
Var RegistryStarted
Var RetiredProgram
Var NewProgram

!macro InitProduct
  StrCpy $FailureStage 10
  ${If} ${RunningX64}
    SetRegView 64
  ${EndIf}
!ifdef QLHS_TEST_ROOT
  SetShellVarContext current
!else
  SetShellVarContext all
!endif
  StrCpy $INSTDIR "${INSTALL_ROOT}"
  StrCpy $DataRoot "${DATA_ROOT}"
  System::Call 'kernel32::CreateMutexW(p 0, i 0, w "${MUTEX_NAME}") p .r0 ?e'
  Pop $1
  ${If} $0 == 0
  ${OrIf} $1 == 183
    IfSilent +2
      MessageBox MB_OK|MB_ICONSTOP "Một bộ cài hoặc gỡ cài đặt khác đang chạy."
    SetErrorLevel $FailureStage
    Abort
  ${EndIf}
!macroend

!macro RequireSuccess RESULT MESSAGE
  ${If} ${RESULT} != 0
    DetailPrint "${MESSAGE}"
!ifdef QLHS_TEST_ROOT
    FileOpen $R9 "${QLHS_TEST_ROOT}\setup-error.log" a
    FileWrite $R9 "${MESSAGE} ($0)$\r$\n"
    FileClose $R9
!endif
    IfSilent +2
      MessageBox MB_OK|MB_ICONSTOP "${MESSAGE}"
    SetErrorLevel $FailureStage
    Abort
  ${EndIf}
!macroend

Function .onInit
  ; A test runner must be able to reject a production installer before it writes anything.
  ${GetParameters} $0
  ${GetOptions} $0 "/REQUIRETEST=" $1
  ${If} $1 != ""
!ifdef QLHS_TEST_ROOT
    ${If} $1 != "${QLHS_TEST_ROOT}"
      SetErrorLevel 1
      Abort
    ${EndIf}
!else
    SetErrorLevel 1
    Abort
!endif
  ${EndIf}
  !insertmacro InitProduct
  ReadRegStr $OldInstall ${PRODUCT_HIVE} "${UNINST_KEY}" "InstallLocation"
  ReadRegStr $OldProgram ${PRODUCT_HIVE} "${UNINST_KEY}" "ProgramDir"
  ReadRegStr $OldVersion ${PRODUCT_HIVE} "${UNINST_KEY}" "DisplayVersion"
  ReadRegStr $OldUninstaller ${PRODUCT_HIVE} "${UNINST_KEY}" "UninstallString"
  ReadRegStr $RetiredProgram ${PRODUCT_HIVE} "${UNINST_KEY}" "PreviousProgramDir"
  ${GetParameters} $0
  ${GetOptions} $0 "/LEGACY=" $LegacySource
  ${GetOptions} $0 "/APPUSER=" $AppUserSid
  IfSilent done
  ${If} $LegacySource == ""
  ${AndIf} $OldInstall == ""
  ${AndIf} ${FileExists} "$EXEDIR\${APP_EXE}"
  ${AndIf} ${FileExists} "$EXEDIR\settings.json"
    StrCpy $LegacySource $EXEDIR
  ${EndIf}
  done:
FunctionEnd

Function LegacyPage
  !insertmacro MUI_HEADER_TEXT "Dữ liệu từ bản portable" "Chọn thư mục bản portable để chuyển dữ liệu hoặc để trống khi cài mới hay nâng cấp bản đã cài."
  nsDialogs::Create 1018
  Pop $0
  ${If} $0 == error
    Abort
  ${EndIf}
  ${NSD_CreateLabel} 0 0 100% 24u "Chọn thư mục chứa ứng dụng portable cũ. Bộ cài giữ nguyên các tệp gốc và đường dẫn Excel."
  Pop $0
  ${NSD_CreateText} 0 32u 75% 14u "$LegacySource"
  Pop $SourceInput
  ${NSD_CreateButton} 77% 31u 23% 16u "Chọn thư mục"
  Pop $0
  ${NSD_OnClick} $0 LegacyBrowse
  nsDialogs::Show
FunctionEnd

Function LegacyBrowse
  Pop $0
  ${NSD_GetText} $SourceInput $0
  nsDialogs::SelectFolderDialog "Chọn thư mục portable cũ" $0
  Pop $0
  ${If} $0 != error
    ${NSD_SetText} $SourceInput $0
  ${EndIf}
FunctionEnd

Function LegacyPageLeave
  ${NSD_GetText} $SourceInput $LegacySource
  ${If} $LegacySource != ""
  ${AndIfNot} ${FileExists} "$LegacySource\*.*"
    MessageBox MB_OK|MB_ICONEXCLAMATION "Thư mục đã chọn không tồn tại hoặc không có dữ liệu."
    Abort
  ${EndIf}
FunctionEnd

!macro CheckInstalledProgram REQUEST_STOP
  nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" verify "$INSTDIR" "$OldProgram"'
  Pop $0
  !insertmacro RequireSuccess $0 "Không xác minh được chương trình đang cài."
!if "${REQUEST_STOP}" == "yes"
  nsExec::ExecToLog '"$PLUGINSDIR\payload\${APP_EXE}" --stop-running --data-root "$DataRoot" --expected-exe "$OldProgram\${APP_EXE}"'
  Pop $0
  !insertmacro RequireSuccess $0 "Hãy đóng ứng dụng đang dùng rồi thử lại."
!endif
  nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" check-stopped "$OldProgram\${APP_EXE}"'
  Pop $0
  !insertmacro RequireSuccess $0 "Hãy đóng ứng dụng đang dùng rồi thử lại."
!macroend

!macro LockApplicationStarts
!ifndef QLHS_TEST_ROOT
  ; Keep same-session startup locked between the process check and data migration.
  System::Call 'kernel32::CreateMutexW(p 0, i 0, w "Local\${APP_NAME}_SingleInstance") p .r1 ?e'
  Pop $0
  ${If} $1 == 0
  ${OrIf} $0 == 183
    !insertmacro RequireSuccess 1 "Ứng dụng vừa được mở. Hãy đóng ứng dụng và thử lại."
  ${EndIf}
  ; The global mutex also covers startups from a different interactive session.
  System::Call 'kernel32::CreateMutexW(p 0, i 0, w "Global\${APP_NAME}_SingleInstance") p .r1 ?e'
  Pop $0
  ${If} $1 == 0
  ${OrIf} $0 == 183
    !insertmacro RequireSuccess 1 "Ứng dụng đang được mở ở phiên Windows khác."
  ${EndIf}
!endif
!macroend

Section "Cài đặt"
  StrCpy $FailureStage 20
  InitPluginsDir
  SetOutPath "$PLUGINSDIR\helper"
  File /r "${DEPLOY_HELPER_DIR}\*.*"
  SetOutPath "$PLUGINSDIR\payload"
  File /r "${DIST_DIR}\*.*"

  ${If} $OldProgram != ""
    !insertmacro CheckInstalledProgram yes
  ${ElseIf} $OldInstall != ""
    ${If} $OldVersion != "1.0.0"
    ${OrIf} $OldInstall != $INSTDIR
    ${OrIf} $OldUninstaller != '"$OldInstall\Uninstall.exe"'
      !insertmacro RequireSuccess 1 "Không xác minh được vị trí cài bản cũ. Bản cũ và dữ liệu được giữ nguyên."
    ${EndIf}
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" check-stopped "$OldInstall\${APP_EXE}"'
    Pop $0
    !insertmacro RequireSuccess $0 "Hãy đóng phiên bản đang dùng rồi chạy lại bộ cài."
  ${EndIf}
  ${If} $LegacySource != ""
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" check-stopped "$LegacySource\${APP_EXE}"'
    Pop $0
    !insertmacro RequireSuccess $0 "Hãy đóng bản portable trước khi chuyển dữ liệu."
  ${EndIf}
  StrCpy $FailureStage 30
  !insertmacro LockApplicationStarts

!ifdef QLHS_TEST_ROOT
  CreateDirectory "$DataRoot"
!else
  StrCpy $FailureStage 40
  ${If} $AppUserSid == ""
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" grant-storage "$DataRoot"'
  ${Else}
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" grant-storage "$DataRoot" "$AppUserSid"'
  ${EndIf}
  Pop $0
  !insertmacro RequireSuccess $0 "Không thiết lập được quyền ghi cho thư mục dữ liệu."
!endif

  ; Verify that the new program and uninstaller fit on disk before changing the data layout.
  StrCpy $FailureStage 50
  nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" publish "$PLUGINSDIR\payload" "$INSTDIR" "${APP_VERSION}" "$PLUGINSDIR\program.txt"'
  Pop $0
  !insertmacro RequireSuccess $0 "Không ghi được phiên bản mới. Bản hiện tại được giữ nguyên."
  ClearErrors
  FileOpen $0 "$PLUGINSDIR\program.txt" r
  IfErrors failed
  FileRead $0 $NewProgram
  FileClose $0
  ${If} $NewProgram == ""
    Goto failed
  ${EndIf}
  StrCpy $NewProgram "$INSTDIR\$NewProgram"

  ${IfNot} ${FileExists} "$INSTDIR\${UNINSTALL_EXE}"
    StrCpy $NewUninstaller 1
  ${EndIf}
  ClearErrors
  WriteUninstaller "$PLUGINSDIR\uninstall-build.exe"
  IfErrors failed
  ${If} $OldProgram != ""
  ${AndIf} $OldUninstaller == '"$INSTDIR\${UNINSTALL_EXE}"'
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" publish-uninstaller "$PLUGINSDIR\uninstall-build.exe" "$INSTDIR" --replace-registered'
  ${Else}
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" publish-uninstaller "$PLUGINSDIR\uninstall-build.exe" "$INSTDIR"'
  ${EndIf}
  Pop $0
  ${If} $0 != 0
    StrCpy $ActivationError "Không tạo được trình gỡ cài đặt. Bản hiện tại được giữ nguyên."
    Goto failed
  ${EndIf}
  ${If} $OldInstall != ""
  ${AndIf} $OldProgram == ""
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" archive-flat "$INSTDIR"'
    Pop $0
    ${If} $0 != 0
      StrCpy $ActivationError "Không chuyển được hai tệp chạy của bản 1.0.0 sang thư mục phục hồi."
      Goto failed
    ${EndIf}
    StrCpy $LegacyDisabled 1
  ${EndIf}
  StrCpy $FailureStage 60
  ${If} $LegacySource != ""
    nsExec::ExecToLog '"$PLUGINSDIR\payload\${APP_EXE}" --migrate-legacy "$LegacySource" --data-root "$DataRoot"'
    Pop $0
    ${If} $0 != 0
      StrCpy $ActivationError "Không chuyển được dữ liệu portable. Kiểm tra chi tiết và thử lại."
      Goto failed
    ${EndIf}
    StrCpy $MigrationDone 1
  ${Else}
    nsExec::ExecToLog '"$PLUGINSDIR\payload\${APP_EXE}" --backup-data --data-root "$DataRoot"'
    Pop $0
    ${If} $0 != 0
      StrCpy $ActivationError "Không tạo được bản sao trước khi nâng cấp. Bản hiện tại được giữ nguyên."
      Goto failed
    ${EndIf}
  ${EndIf}
  ; Register the new program after the required data operation has succeeded.
  StrCpy $FailureStage 70
  ClearErrors
  StrCpy $RegistryStarted 1
  WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "DisplayName" "${APP_DISPLAY_NAME}"
  WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "Publisher" "${APP_DISPLAY_NAME}"
  WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "DisplayIcon" "$NewProgram\${APP_EXE}"
  WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "UninstallString" '"$INSTDIR\${UNINSTALL_EXE}"'
  WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "QuietUninstallString" '"$INSTDIR\${UNINSTALL_EXE}" /S'
  WriteRegDWORD ${PRODUCT_HIVE} "${UNINST_KEY}" "NoModify" 1
  WriteRegDWORD ${PRODUCT_HIVE} "${UNINST_KEY}" "NoRepair" 1
  WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "PreviousProgramDir" "$OldProgram"
  WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "DisplayVersion" "${APP_VERSION}"
  IfErrors failed
  WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "ProgramDir" "$NewProgram"
  IfErrors failed

!ifndef QLHS_TEST_ROOT
  CreateDirectory "$SMPROGRAMS\${APP_DISPLAY_NAME}"
  CreateShortcut "$SMPROGRAMS\${APP_DISPLAY_NAME}\${APP_DISPLAY_NAME}.lnk" "$NewProgram\${APP_EXE}" "" "$NewProgram\${APP_EXE}" 0
  CreateShortcut "$SMPROGRAMS\${APP_DISPLAY_NAME}\Thư mục dữ liệu.lnk" "$DataRoot"
  CreateShortcut "$SMPROGRAMS\${APP_DISPLAY_NAME}\Gỡ cài đặt.lnk" "$INSTDIR\${UNINSTALL_EXE}"
  CreateShortcut "$DESKTOP\${APP_DISPLAY_NAME}.lnk" "$NewProgram\${APP_EXE}" "" "$NewProgram\${APP_EXE}" 0
  nsExec::ExecToLog 'netsh.exe advfirewall firewall delete rule name="${FIREWALL_RULE}"'
  Pop $0
  nsExec::ExecToLog 'netsh.exe advfirewall firewall add rule name="${FIREWALL_RULE}" dir=in action=allow protocol=TCP localport=3000 profile=private,domain remoteip=localsubnet program="$NewProgram\${APP_EXE}"'
  Pop $0
  ${If} $0 == 0
    nsExec::ExecToLog 'netsh.exe advfirewall firewall delete rule name="Quan Ly Ho So Thanh Nien"'
    Pop $0
  ${Else}
    DetailPrint "Không mở được cổng HTTPS LAN trong Windows Firewall."
  ${EndIf}
!endif

  ${If} $RetiredProgram != ""
  ${AndIf} $RetiredProgram != $OldProgram
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" retire "$INSTDIR" "$RetiredProgram"'
    Pop $0
    ${If} $0 != 0
      DetailPrint "Phiên bản cũ hơn được giữ lại vì có tệp đang sử dụng hoặc không xác minh được."
    ${EndIf}
  ${EndIf}
  Goto finished

  failed:
  ${If} $LegacyDisabled == 1
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" restore-flat "$INSTDIR"'
    Pop $0
    WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "DisplayVersion" "$OldVersion"
    WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "DisplayIcon" "$OldInstall\${APP_EXE}"
    WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "UninstallString" "$OldUninstaller"
    WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "QuietUninstallString" '$OldUninstaller /S'
    DeleteRegValue ${PRODUCT_HIVE} "${UNINST_KEY}" "ProgramDir"
    DeleteRegValue ${PRODUCT_HIVE} "${UNINST_KEY}" "PreviousProgramDir"
  ${ElseIf} $RegistryStarted == 1
    ${If} $OldInstall == ""
      DeleteRegKey ${PRODUCT_HIVE} "${UNINST_KEY}"
    ${Else}
      WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "DisplayVersion" "$OldVersion"
      WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "DisplayIcon" "$OldProgram\${APP_EXE}"
      WriteRegStr ${PRODUCT_HIVE} "${UNINST_KEY}" "PreviousProgramDir" "$RetiredProgram"
    ${EndIf}
  ${EndIf}
  ${If} $NewProgram != ""
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" retire "$INSTDIR" "$NewProgram"'
    Pop $0
  ${EndIf}
  ${If} $NewUninstaller == 1
    Delete "$INSTDIR\${UNINSTALL_EXE}"
  ${EndIf}
  ${If} $MigrationDone == 1
    StrCpy $ActivationError "Dữ liệu đã được chuyển và giữ nguyên. Hãy chạy lại bộ cài và để trống đường dẫn portable để tiếp tục."
  ${ElseIf} $ActivationError == ""
    StrCpy $ActivationError "Không hoàn tất được đăng ký phiên bản mới. Tệp chương trình cũ và dữ liệu được giữ lại."
  ${EndIf}
  !insertmacro RequireSuccess 1 "$ActivationError"
  finished:
SectionEnd

Function un.onInit
  !insertmacro InitProduct
  ReadRegStr $OldProgram ${PRODUCT_HIVE} "${UNINST_KEY}" "ProgramDir"
  ReadRegStr $RetiredProgram ${PRODUCT_HIVE} "${UNINST_KEY}" "PreviousProgramDir"
FunctionEnd

Section "Uninstall"
  StrCpy $FailureStage 20
  InitPluginsDir
  SetOutPath "$PLUGINSDIR\helper"
  File /r "${DEPLOY_HELPER_DIR}\*.*"
  ${If} $OldProgram != ""
    !insertmacro CheckInstalledProgram no
  ${EndIf}
  !insertmacro LockApplicationStarts
  ${If} $RetiredProgram != ""
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" check-stopped "$RetiredProgram\${APP_EXE}"'
    Pop $0
    !insertmacro RequireSuccess $0 "Hãy đóng phiên bản trước của ứng dụng trước khi gỡ."
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" retire "$INSTDIR" "$RetiredProgram"'
    Pop $0
    !insertmacro RequireSuccess $0 "Không gỡ được phiên bản trước. Kiểm tra tệp đang được sử dụng."
  ${EndIf}
  ${If} $OldProgram != ""
    nsExec::ExecToLog '"$PLUGINSDIR\helper\deploy-program.exe" retire "$INSTDIR" "$OldProgram"'
    Pop $0
    !insertmacro RequireSuccess $0 "Không gỡ được chương trình. Kiểm tra tệp đang được sử dụng."
  ${EndIf}
!ifndef QLHS_TEST_ROOT
  nsExec::ExecToLog 'netsh.exe advfirewall firewall delete rule name="${FIREWALL_RULE}"'
  Pop $0
  Delete "$DESKTOP\${APP_DISPLAY_NAME}.lnk"
  Delete "$SMPROGRAMS\${APP_DISPLAY_NAME}\${APP_DISPLAY_NAME}.lnk"
  Delete "$SMPROGRAMS\${APP_DISPLAY_NAME}\Thư mục dữ liệu.lnk"
  Delete "$SMPROGRAMS\${APP_DISPLAY_NAME}\Gỡ cài đặt.lnk"
  RMDir "$SMPROGRAMS\${APP_DISPLAY_NAME}"
!endif
  DeleteRegKey ${PRODUCT_HIVE} "${UNINST_KEY}"
  Delete "$INSTDIR\${UNINSTALL_EXE}"
  RMDir "$INSTDIR"
SectionEnd
