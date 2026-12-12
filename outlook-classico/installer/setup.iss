; Installazione di "Allega File Grandi" per Outlook classico (Windows).
; Si installa solo per l'utente corrente: non servono diritti di amministratore.
; La compila GitHub Actions (vedi .github/workflows/outlook-classico.yml).

#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif
#define ClsId "{{ED8DCF29-203B-4DC6-B5C5-91E60B0140EB}"
#define ProgId "AllegaFileGrandi.Connect"

[Setup]
AppId={{383CBB05-230F-476F-AEF7-7EC69A539FF3}
AppName=Allega File Grandi per Outlook
AppVersion={#AppVersion}
AppVerName=Allega File Grandi per Outlook {#AppVersion}
AppPublisher=Allega File Grandi
DefaultDirName={localappdata}\AllegaFileGrandi
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=Output
OutputBaseFilename=AllegaFileGrandi-Setup
SetupIconFile=icon.ico
UninstallDisplayIcon={app}\icon.ico
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes
RestartApplications=no

[Languages]
Name: "it"; MessagesFile: "compiler:Languages\Italian.isl"

[Messages]
it.WelcomeLabel2=Verrà installato il componente aggiuntivo [name/ver] per Outlook classico.%n%nDopo l'installazione apri Outlook: in una nuova mail troverai il pulsante «Ottimizza allegati».%n%nSe Outlook è aperto, chiudilo prima di continuare.

[Files]
Source: "..\build\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs; Excludes: "*.pdb"
Source: "icon.ico"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
; --- registrazione COM (vista a 64 bit, per Outlook a 64 bit) ---
Root: HKCU64; Subkey: "Software\Classes\CLSID\{#ClsId}"; ValueType: string; ValueName: ""; ValueData: "{#ProgId}"; Flags: uninsdeletekey; Check: IsWin64
Root: HKCU64; Subkey: "Software\Classes\CLSID\{#ClsId}\ProgId"; ValueType: string; ValueName: ""; ValueData: "{#ProgId}"; Check: IsWin64
Root: HKCU64; Subkey: "Software\Classes\CLSID\{#ClsId}\Implemented Categories\{{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}"; Check: IsWin64
Root: HKCU64; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: ""; ValueData: "mscoree.dll"; Check: IsWin64
Root: HKCU64; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"; Check: IsWin64
Root: HKCU64; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "Class"; ValueData: "{#ProgId}"; Check: IsWin64
Root: HKCU64; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "Assembly"; ValueData: "AllegaFileGrandi, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"; Check: IsWin64
Root: HKCU64; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"; Check: IsWin64
Root: HKCU64; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "CodeBase"; ValueData: "file:///{app}\AllegaFileGrandi.dll"; Check: IsWin64

; --- registrazione COM (vista a 32 bit, per Outlook a 32 bit) ---
Root: HKCU32; Subkey: "Software\Classes\CLSID\{#ClsId}"; ValueType: string; ValueName: ""; ValueData: "{#ProgId}"; Flags: uninsdeletekey
Root: HKCU32; Subkey: "Software\Classes\CLSID\{#ClsId}\ProgId"; ValueType: string; ValueName: ""; ValueData: "{#ProgId}"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{#ClsId}\Implemented Categories\{{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: ""; ValueData: "mscoree.dll"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "Class"; ValueData: "{#ProgId}"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "Assembly"; ValueData: "AllegaFileGrandi, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "CodeBase"; ValueData: "file:///{app}\AllegaFileGrandi.dll"

; --- ProgId ---
Root: HKCU; Subkey: "Software\Classes\{#ProgId}"; ValueType: string; ValueName: ""; ValueData: "{#ProgId}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\{#ProgId}\CLSID"; ValueType: string; ValueName: ""; ValueData: "{#ClsId}"

; --- dice a Outlook di caricare il componente all'avvio ---
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#ProgId}"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Allega File Grandi"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#ProgId}"; ValueType: string; ValueName: "Description"; ValueData: "Comprime gli allegati e divide i PDF grandi su più mail"
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#ProgId}"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"
; evita che Outlook lo disattivi da solo se un avvio e' lento
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"; ValueType: dword; ValueName: "{#ProgId}"; ValueData: "1"; Flags: uninsdeletevalue

[Code]
function IsOutlookRunning(): Boolean;
var
  ResultCode: Integer;
begin
  Result := False;
  if Exec(ExpandConstant('{sys}\cmd.exe'), '/C tasklist /FI "IMAGENAME eq outlook.exe" | find /I "outlook.exe" >nul', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
    Result := (ResultCode = 0);
end;

function NextButtonClick(CurPageID: Integer): Boolean;
begin
  Result := True;
  if (CurPageID = wpReady) then
    while IsOutlookRunning() do
    begin
      if MsgBox('Outlook è aperto: chiudilo e premi OK per continuare.', mbInformation, MB_OKCANCEL) = IDCANCEL then
      begin
        Result := False;
        Exit;
      end;
    end;
end;
