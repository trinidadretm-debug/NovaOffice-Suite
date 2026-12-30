; ───────────────────────────────────────────────────────────────────────────
;  NovaOffice Suite — instalador (Inno Setup 6.3 o superior)
;  1) Ejecuta installer\build-installer.ps1 (publica la app y compila este script)
;     o manualmente:  dotnet publish ... -o installer\publish  y luego  ISCC NovaOffice.iss
;  2) El resultado queda en installer\output\NovaOffice-Setup-<versión>.exe
;
;  La app se publica "self-contained": incluye .NET 10 y se instala SIN internet.
; ───────────────────────────────────────────────────────────────────────────

#define AppName      "NovaOffice Suite"
; build-installer.ps1 pasa la versión de Directory.Build.props
#ifndef AppVersion
  #define AppVersion "0.7.0"
#endif
#define AppPublisher "NovaOffice"
#define AppExe       "NovaOffice.exe"
#define PublishDir   "publish"
#define AppKey       "NovaOffice.Suite"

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
SetupIconFile=..\src\NovaOffice.App\Assets\NovaOffice.ico
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
ChangesAssociations=yes
CloseApplications=yes
RestartApplications=no
#ifdef Firmar
; La herramienta «firma» la define build-installer.ps1 cuando se le da un certificado.
SignTool=firma
SignedUninstaller=yes
#endif

[Languages]
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"
Name: "assoc_docx"; Description: "Documentos de Word (.docx, .dotx, .rtf, .odt) con NovaWriter"; GroupDescription: "Abrir estos archivos con NovaOffice:"
Name: "assoc_xlsx"; Description: "Libros de Excel (.xlsx, .xltx, .csv, .ods) con NovaCalc"; GroupDescription: "Abrir estos archivos con NovaOffice:"
Name: "assoc_pptx"; Description: "Presentaciones de PowerPoint (.pptx, .potx, .odp) con NovaSlides"; GroupDescription: "Abrir estos archivos con NovaOffice:"
Name: "assoc_pdf";  Description: "Documentos PDF (.pdf) con NovaPDF"; GroupDescription: "Abrir estos archivos con NovaOffice:"

[Files]
Source: "{#PublishDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"; Comment: "Procesador de textos, hoja de cálculo, presentaciones y PDF"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Registry]
; ── Registro de la aplicación: aparece en "Abrir con" y en Configuración > Aplicaciones > Aplicaciones predeterminadas ──
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}"; ValueType: string; ValueName: "FriendlyAppName"; ValueData: "{#AppName}"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".docx"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".dotx"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".rtf";  ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".odt";  ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".txt";  ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".xlsx"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".xltx"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".csv";  ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".ods";  ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".pptx"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".potx"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".odp"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".pdf";  ValueData: ""

; Capacidades (Windows las muestra en "Aplicaciones predeterminadas" para elegir NovaOffice tipo por tipo)
Root: HKA; Subkey: "Software\{#AppKey}"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities"; ValueType: string; ValueName: "ApplicationName"; ValueData: "{#AppName}"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Suite ofimática sin conexión: documentos, hojas de cálculo, presentaciones y PDF, compatibles con Microsoft Office y Google."
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities"; ValueType: string; ValueName: "ApplicationIcon"; ValueData: "{app}\{#AppExe},0"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".docx"; ValueData: "NovaOffice.Document"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".dotx"; ValueData: "NovaOffice.Document"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".rtf";  ValueData: "NovaOffice.Document"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".odt";  ValueData: "NovaOffice.Document"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".txt";  ValueData: "NovaOffice.Document"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".xlsx"; ValueData: "NovaOffice.Workbook"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".xltx"; ValueData: "NovaOffice.Workbook"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".csv";  ValueData: "NovaOffice.Workbook"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".ods";  ValueData: "NovaOffice.Workbook"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".pptx"; ValueData: "NovaOffice.Presentation"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".potx"; ValueData: "NovaOffice.Presentation"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".odp"; ValueData: "NovaOffice.Presentation"
Root: HKA; Subkey: "Software\{#AppKey}\Capabilities\FileAssociations"; ValueType: string; ValueName: ".pdf";  ValueData: "NovaOffice.Pdf"
Root: HKA; Subkey: "Software\RegisteredApplications"; ValueType: string; ValueName: "{#AppName}"; ValueData: "Software\{#AppKey}\Capabilities"; Flags: uninsdeletevalue

; ── Tipos de documento (ProgID) con su propio icono ──
Root: HKA; Subkey: "Software\Classes\NovaOffice.Document"; ValueType: string; ValueName: ""; ValueData: "Documento de NovaWriter"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\NovaOffice.Document\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\Icons\NovaWriter.ico"
Root: HKA; Subkey: "Software\Classes\NovaOffice.Document\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""
Root: HKA; Subkey: "Software\Classes\NovaOffice.Workbook"; ValueType: string; ValueName: ""; ValueData: "Libro de NovaCalc"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\NovaOffice.Workbook\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\Icons\NovaCalc.ico"
Root: HKA; Subkey: "Software\Classes\NovaOffice.Workbook\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""
Root: HKA; Subkey: "Software\Classes\NovaOffice.Presentation"; ValueType: string; ValueName: ""; ValueData: "Presentación de NovaSlides"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\NovaOffice.Presentation\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\Icons\NovaSlides.ico"
Root: HKA; Subkey: "Software\Classes\NovaOffice.Presentation\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""
Root: HKA; Subkey: "Software\Classes\NovaOffice.Pdf"; ValueType: string; ValueName: ""; ValueData: "Documento PDF (NovaPDF)"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\NovaOffice.Pdf\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\Icons\NovaPdf.ico"
Root: HKA; Subkey: "Software\Classes\NovaOffice.Pdf\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""

; ── Asociaciones elegidas en el asistente ──
; Si la extensión no tiene programa (no hay Office instalado), NovaOffice queda como predeterminado.
; Si ya hay otro, Windows 10/11 no deja imponerlo: NovaOffice queda en "Abrir con" y el usuario lo
; confirma una vez (al final del asistente se ofrece abrir "Aplicaciones predeterminadas").
Root: HKA; Subkey: "Software\Classes\.docx\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Document"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_docx
Root: HKA; Subkey: "Software\Classes\.dotx\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Document"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_docx
Root: HKA; Subkey: "Software\Classes\.rtf\OpenWithProgids";  ValueType: string; ValueName: "NovaOffice.Document"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_docx
Root: HKA; Subkey: "Software\Classes\.odt\OpenWithProgids";  ValueType: string; ValueName: "NovaOffice.Document"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_docx
Root: HKA; Subkey: "Software\Classes\.xlsx\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Workbook"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_xlsx
Root: HKA; Subkey: "Software\Classes\.xltx\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Workbook"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_xlsx
Root: HKA; Subkey: "Software\Classes\.csv\OpenWithProgids";  ValueType: string; ValueName: "NovaOffice.Workbook"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_xlsx
Root: HKA; Subkey: "Software\Classes\.ods\OpenWithProgids";  ValueType: string; ValueName: "NovaOffice.Workbook"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_xlsx
Root: HKA; Subkey: "Software\Classes\.pptx\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Presentation"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_pptx
Root: HKA; Subkey: "Software\Classes\.potx\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Presentation"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_pptx
Root: HKA; Subkey: "Software\Classes\.odp\OpenWithProgids"; ValueType: string; ValueName: "NovaOffice.Presentation"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_pptx
Root: HKA; Subkey: "Software\Classes\.pdf\OpenWithProgids";  ValueType: string; ValueName: "NovaOffice.Pdf"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assoc_pdf
; Predeterminado cuando la extensión no tiene ningún programa asignado todavía
Root: HKA; Subkey: "Software\Classes\.docx"; ValueType: string; ValueName: ""; ValueData: "NovaOffice.Document"; Flags: createvalueifdoesntexist uninsclearvalue; Tasks: assoc_docx; Check: NoDefault('.docx')
Root: HKA; Subkey: "Software\Classes\.xlsx"; ValueType: string; ValueName: ""; ValueData: "NovaOffice.Workbook"; Flags: createvalueifdoesntexist uninsclearvalue; Tasks: assoc_xlsx; Check: NoDefault('.xlsx')
Root: HKA; Subkey: "Software\Classes\.pptx"; ValueType: string; ValueName: ""; ValueData: "NovaOffice.Presentation"; Flags: createvalueifdoesntexist uninsclearvalue; Tasks: assoc_pptx; Check: NoDefault('.pptx')
Root: HKA; Subkey: "Software\Classes\.pdf";  ValueType: string; ValueName: ""; ValueData: "NovaOffice.Pdf"; Flags: createvalueifdoesntexist uninsclearvalue; Tasks: assoc_pdf; Check: NoDefault('.pdf')

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent
Filename: "ms-settings:defaultapps?registeredAppUser={#AppName}"; Description: "Elegir NovaOffice como aplicación predeterminada (abre la Configuración de Windows)"; Flags: shellexec nowait postinstall skipifsilent unchecked

; Nota: al desinstalar NO se borra %LOCALAPPDATA%\NovaOffice (configuración, recuperación
; e historial de versiones), para que nunca se pierda trabajo del usuario.

[Code]
// Verdadero si ningún programa está asignado todavía a la extensión (ni por el usuario ni por el sistema).
function NoDefault(Ext: String): Boolean;
var
  Value: String;
begin
  Result := True;
  if RegQueryStringValue(HKCU, 'Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\' + Ext + '\UserChoice', 'ProgId', Value) and (Value <> '') then
    Result := False
  else if RegQueryStringValue(HKCR, Ext, '', Value) and (Value <> '') then
    Result := False;
end;
