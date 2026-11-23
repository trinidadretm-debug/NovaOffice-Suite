; ───────────────────────────────────────────────────────────────────────────
;  NovaOffice Suite — instalador (Inno Setup 6.3 o superior)
;  1) Ejecuta installer\build-installer.ps1 (publica la app y compila este script)
;     o manualmente:  dotnet publish ... -o installer\publish  y luego  ISCC NovaOffice.iss
;  2) El resultado queda en installer\output\NovaOffice-Setup-<versión>.exe
;
;  La app se publica "self-contained": incluye .NET 8 y se instala SIN internet.
; ───────────────────────────────────────────────────────────────────────────

#define AppName      "NovaOffice Suite"
#define AppVersion   "0.6.0"
#define AppPublisher "NovaOffice"
#define AppExe       "NovaOffice.exe"
#define PublishDir   "publish"

[Setup]
AppId={{6E2B3C55-8F0A-4F7B-9B8E-2C1D4A9E7F10}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppPublisher}
DefaultDirName={autopf}\NovaOffice
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
; Instalación por usuario sin permisos de administrador; el usuario puede elegir "para todos".
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0.17763
OutputDir=output
OutputBaseFilename=NovaOffice-Setup-{#AppVersion}
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\{#AppExe}
ChangesAssociations=yes
CloseApplications=yes
RestartApplications=no

[Languages]
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"
Name: "assoc_docx"; Description: "Abrir documentos de Word (.docx) con NovaOffice"; GroupDescription: "Asociar archivos:"
Name: "assoc_xlsx"; Description: "Abrir libros de Excel (.xlsx) con NovaOffice"; GroupDescription: "Asociar archivos:"
Name: "assoc_pptx"; Description: "Abrir presentaciones de PowerPoint (.pptx) con NovaOffice"; GroupDescription: "Asociar archivos:"
Name: "assoc_pdf";  Description: "Abrir documentos PDF (.pdf) con NovaOffice"; GroupDescription: "Asociar archivos:"

[Files]
Source: "{#PublishDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Registry]
; Registro de la aplicación (aparece en "Abrir con" y en Aplicaciones predeterminadas de Windows).
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}"; ValueType: string; ValueName: "FriendlyAppName"; ValueData: "{#AppName}"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".docx"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".xlsx"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".pptx"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".pdf";  ValueData: ""

; ProgIDs por tipo de documento
Root: HKA; Subkey: "Software\Classes\NovaOffice.Document"; ValueType: string; ValueName: ""; ValueData: "Documento de NovaWriter"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\NovaOffice.Document\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"
Root: HKA; Subkey: "Software\Classes\NovaOffice.Document\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""
Root: HKA; Subkey: "Software\Classes\NovaOffice.Workbook"; ValueType: string; ValueName: ""; ValueData: "Libro de NovaCalc"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\NovaOffice.Workbook\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"
Root: HKA; Subkey: "Software\Classes\NovaOffice.Workbook\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""
Root: HKA; Subkey: "Software\Classes\NovaOffice.Presentation"; ValueType: string; ValueName: ""; ValueData: "Presentación de NovaSlides"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\NovaOffice.Presentation\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"
Root: HKA; Subkey: "Software\Classes\NovaOffice.Presentation\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""
Root: HKA; Subkey: "Software\Classes\NovaOffice.Pdf"; ValueType: string; ValueName: ""; ValueData: "Documento PDF (NovaPDF)"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\NovaOffice.Pdf\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"
Root: HKA; Subkey: "Software\Classes\NovaOffice.Pdf\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""

; Asociaciones elegidas por el usuario. Windows 10/11 no permite imponer el programa
; predeterminado: NovaOffice queda en "Abrir con" y el usuario lo confirma una vez.
Root: HKA; Subkey: "Software\Classes\.docx\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Document"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_docx
Root: HKA; Subkey: "Software\Classes\.xlsx\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Workbook"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_xlsx
Root: HKA; Subkey: "Software\Classes\.pptx\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Presentation"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_pptx
Root: HKA; Subkey: "Software\Classes\.pdf\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Pdf"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_pdf

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent

; Nota: al desinstalar NO se borra %LOCALAPPDATA%\NovaOffice (configuración, recuperación
; e historial de versiones), para que nunca se pierda trabajo del usuario.
