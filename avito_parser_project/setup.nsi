Unicode true
Name "Avito Parser"
OutFile "AvitoParser_Setup.exe"
InstallDir "$PROGRAMFILES\AvitoParser"
RequestExecutionLevel admin

!include "MUI2.nsh"

!define APP_EXE "AvitoParser.exe"

; Interface settings
!define MUI_ABORTWARNING

; Installer pages
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_LICENSE "license_en.txt"
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH

; Uninstaller pages
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

; Languages
!insertmacro MUI_LANGUAGE "English"

Section "Main"
    SetOutPath "$INSTDIR"
    
    ; Копируем файлы программы
    File "${APP_EXE}"
    File "AvitoParser2.0.py"
    File "main_launcher.py"
    File "run_parser.bat"
    File "requirements.txt"
    
    ; Создаем папку в меню Пуск
    CreateDirectory "$SMPROGRAMS\Avito Parser"
    
    ; Ярлык для EXE в меню Пуск
    CreateShortCut "$SMPROGRAMS\Avito Parser\Avito Parser.lnk" "$INSTDIR\${APP_EXE}"
    
    ; Ярлык для EXE на рабочем столе
    CreateShortCut "$DESKTOP\Avito Parser.lnk" "$INSTDIR\${APP_EXE}"
    
    ; Ярлык для удаления в меню Пуск
    WriteUninstaller "$INSTDIR\uninstall.exe"
    CreateShortCut "$SMPROGRAMS\Avito Parser\Удалить Avito Parser.lnk" "$INSTDIR\uninstall.exe"
    
    ; Запись в реестр для удаления через Панель управления
    WriteRegStr HKLM "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AvitoParser" \
        "DisplayName" "Avito Parser"
    WriteRegStr HKLM "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AvitoParser" \
        "DisplayVersion" "2.0"
    WriteRegStr HKLM "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AvitoParser" \
        "Publisher" "Алекс Мор"
    WriteRegStr HKLM "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AvitoParser" \
        "UninstallString" "$\"$INSTDIR\uninstall.exe$\""
    WriteRegStr HKLM "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AvitoParser" \
        "DisplayIcon" "$\"$INSTDIR\${APP_EXE}$\""
    WriteRegDWORD HKLM "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AvitoParser" \
        "NoModify" 1
    WriteRegDWORD HKLM "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AvitoParser" \
        "NoRepair" 1

SectionEnd

Section "Uninstall"
    ; Удаляем файлы
    Delete "$INSTDIR\${APP_EXE}"
    Delete "$INSTDIR\AvitoParser2.0.py"
    Delete "$INSTDIR\main_launcher.py"
    Delete "$INSTDIR\run_parser.bat"
    Delete "$INSTDIR\requirements.txt"
    Delete "$INSTDIR\uninstall.exe"
    
    ; Удаляем папку, если пустая
    RMDir "$INSTDIR"
    
    ; Удаляем ярлыки
    Delete "$SMPROGRAMS\Avito Parser\Avito Parser.lnk"
    Delete "$SMPROGRAMS\Avito Parser\Удалить Avito Parser.lnk"
    Delete "$DESKTOP\Avito Parser.lnk"
    
    ; Удаляем папку в меню Пуск
    RMDir "$SMPROGRAMS\Avito Parser"
    
    ; Удаляем запись из реестра
    DeleteRegKey HKLM "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AvitoParser"

SectionEnd