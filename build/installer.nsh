; Дополнения к установщику «Перестановщика таблиц» (подключается electron-builder: nsis.include).
; Файл в UTF-8 с BOM — так NSIS правильно читает русский текст.

; Только для текущего пользователя, без прав администратора: страницу «Для кого установить» не показываем.
!macro customInstallMode
  StrCpy $isForceCurrentInstall "1"
!macroend

; Страница после выбора папки: ассоциация с .xlsx — только по галочке, по умолчанию выключена.
!macro customPageAfterChangeDir
  !include nsDialogs.nsh
  Var PerestAssocBox
  Var PerestAssoc

  Page custom PerestAssocPageShow PerestAssocPageLeave

  Function PerestAssocPageShow
    !insertmacro MUI_HEADER_TEXT "Файлы Excel" "Открывать ли файлы .xlsx в этой программе"
    nsDialogs::Create 1018
    Pop $0
    ${NSD_CreateLabel} 0 0 100% 40u "Если поставить галочку, файлы .xlsx будут открываться в «Перестановщике таблиц» двойным щелчком. Excel при этом не удаляется. Если Windows всё равно откроет файл в другой программе, нажмите на файле правой кнопкой мыши → «Открыть с помощью» → «Перестановщик таблиц»."
    Pop $0
    ${NSD_CreateCheckbox} 0 48u 100% 12u "Открывать файлы .xlsx в «Перестановщике таблиц»"
    Pop $PerestAssocBox
    ${If} $PerestAssoc == ${BST_CHECKED}
      ${NSD_Check} $PerestAssocBox
    ${EndIf}
    nsDialogs::Show
  FunctionEnd

  Function PerestAssocPageLeave
    ${NSD_GetState} $PerestAssocBox $PerestAssoc
  FunctionEnd
!macroend

; Регистрация в разделе текущего пользователя (HKCU) — права администратора не нужны.
!macro customInstall
  ${If} $PerestAssoc == ${BST_CHECKED}
    WriteRegStr HKCU "Software\Classes\Perestanovshchik.xlsx" "" "Книга Excel"
    WriteRegStr HKCU "Software\Classes\Perestanovshchik.xlsx\DefaultIcon" "" "$appExe,0"
    WriteRegStr HKCU "Software\Classes\Perestanovshchik.xlsx\shell\open\command" "" '"$appExe" "%1"'
    WriteRegStr HKCU "Software\Classes\.xlsx\OpenWithProgids" "Perestanovshchik.xlsx" ""
    ReadRegStr $0 HKCU "Software\Classes\.xlsx" ""
    ${If} $0 != "Perestanovshchik.xlsx"
      WriteRegStr HKCU "Software\Classes\Perestanovshchik.xlsx" "PrevDefault" "$0"
    ${EndIf}
    WriteRegStr HKCU "Software\Classes\.xlsx" "" "Perestanovshchik.xlsx"
    System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
  ${EndIf}
!macroend

; При удалении возвращаем прежнюю программу для .xlsx и убираем свои записи.
!macro customUnInstall
  ${ifNot} ${isUpdated}
    ReadRegStr $1 HKCU "Software\Classes\.xlsx" ""
    ${If} $1 == "Perestanovshchik.xlsx"
      ReadRegStr $0 HKCU "Software\Classes\Perestanovshchik.xlsx" "PrevDefault"
      ${If} $0 == ""
        DeleteRegValue HKCU "Software\Classes\.xlsx" ""
      ${Else}
        WriteRegStr HKCU "Software\Classes\.xlsx" "" "$0"
      ${EndIf}
    ${EndIf}
    DeleteRegValue HKCU "Software\Classes\.xlsx\OpenWithProgids" "Perestanovshchik.xlsx"
    DeleteRegKey HKCU "Software\Classes\Perestanovshchik.xlsx"
    System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
  ${endIf}
!macroend
