; installer.iss — скрипт для Inno Setup.
;
; Что делать с этим файлом:
; 1) Установите бесплатную программу Inno Setup (см. инструкцию).
; 2) Откройте этот файл (installer.iss) в Inno Setup.
; 3) Нажмите "Compile" (или клавишу F9).
; 4) В папке "Output" появится готовый установщик, например:
;    "Сравнение выбросов ЗВ - Установка.exe"
;
; Именно этот .exe и нужно передавать другим людям — он не требует
; никакого предварительно установленного Python.

#define MyAppName "Сравнение выбросов ЗВ"
#define MyAppVersion "1.0"
#define MyAppPublisher "Abulkhair"
#define MyAppExeDescription "Сравнение выбросов ЗВ"

[Setup]
AppId={{B4B36F4E-1B6C-4E9B-9B3E-3E5E0F1F1A11}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=Output
OutputBaseFilename={#MyAppName} - Установка
SetupIconFile=icon.ico
Compression=lzma2
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=lowest
; lowest — установка без прав администратора, чтобы установщик можно было
; запустить на рабочем компьютере без обращения к IT-отделу.

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"

[Files]
; Портативный Python со всеми установленными библиотеками
Source: "python\*"; DestDir: "{app}\python"; Flags: recursesubdirs createallsubdirs
; Файлы самой программы
Source: "app.py"; DestDir: "{app}"
Source: "comparison.py"; DestDir: "{app}"
Source: "run_app.py"; DestDir: "{app}"
Source: "Запустить программу.vbs"; DestDir: "{app}"
Source: "icon.ico"; DestDir: "{app}"

[Icons]
; Ярлык в меню Пуск
Name: "{group}\{#MyAppName}"; Filename: "{app}\Запустить программу.vbs"; \
    IconFilename: "{app}\icon.ico"; WorkingDir: "{app}"; \
    Comment: "{#MyAppExeDescription}"
; Ярлык на Рабочем столе
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\Запустить программу.vbs"; \
    IconFilename: "{app}\icon.ico"; WorkingDir: "{app}"; \
    Comment: "{#MyAppExeDescription}"; Tasks: desktopicon
; Кнопка "Удалить программу" в меню Пуск
Name: "{group}\Удалить {#MyAppName}"; Filename: "{uninstallexe}"

[Tasks]
Name: "desktopicon"; Description: "Создать значок на Рабочем столе"; GroupDescription: "Дополнительно:"

[Run]
Filename: "{app}\Запустить программу.vbs"; Description: "Запустить {#MyAppName} сейчас"; Flags: nowait postinstall skipifsilent shellexec
