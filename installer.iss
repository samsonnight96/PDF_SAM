; Crea "PDF Sam Setup.exe". Si lancia da crea_installer.ps1
[Setup]
AppId={{6B0C5B0E-3B2B-4C55-9C0A-7D7C0C7E5A11}
AppName=PDF Sam
AppVersion=1.1
AppPublisher=Sam
DefaultDirName={localappdata}\Programs\PDF Sam
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyPage=yes
OutputDir=dist
OutputBaseFilename=PDF Sam Setup
SetupIconFile=ui\icona.ico
UninstallDisplayIcon={app}\PDF Sam.exe
WizardStyle=modern
Compression=lzma2/max
SolidCompression=yes

[Languages]
Name: "it"; MessagesFile: "compiler:Languages\Italian.isl"

[InstallDelete]
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "dist\PDF Sam\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion
Source: "LICENSE"; DestDir: "{app}"

[Icons]
Name: "{autodesktop}\PDF Sam"; Filename: "{app}\PDF Sam.exe"; AppUserModelID: "PDFSam"
Name: "{autoprograms}\PDF Sam"; Filename: "{app}\PDF Sam.exe"; AppUserModelID: "PDFSam"

[Run]
Filename: "{app}\PDF Sam.exe"; Parameters: "--registra --zitto"
Filename: "{app}\PDF Sam.exe"; Parameters: "--registra"; Description: "Scegli PDF Sam come programma predefinito per i PDF"; Flags: postinstall nowait skipifsilent
Filename: "{app}\PDF Sam.exe"; Description: "Apri PDF Sam"; Flags: postinstall nowait skipifsilent unchecked

[UninstallRun]
Filename: "{app}\PDF Sam.exe"; Parameters: "--rimuovi"; RunOnceId: "Rimuovi"

[Code]
function HasWebView2: Boolean;
var V: String;
begin
  Result := (RegQueryStringValue(HKLM, 'SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', V)
    or RegQueryStringValue(HKCU, 'Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', V))
    and (V <> '') and (V <> '0.0.0.0');
end;

function InitializeSetup: Boolean;
var Code: Integer;
begin
  Result := HasWebView2;
  if not Result then begin
    MsgBox('Manca un componente gratuito di Microsoft (WebView2).' + #13#10 +
      'Si apre ora la pagina da cui scaricarlo: installalo e poi riapri questo file.', mbInformation, MB_OK);
    ShellExec('open', 'https://go.microsoft.com/fwlink/p/?LinkId=2124703', '', '', SW_SHOW, ewNoWait, Code);
  end;
end;
