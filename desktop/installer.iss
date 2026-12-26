; Inno Setup: installs for the current user only, so no admin rights are needed.
; Build: iscc /DAppVersion=0.1.0 desktop\installer.iss
[Setup]
AppId={{6E0B7B52-5C0B-4B0E-9C64-3B1E7A2F9D41}
AppName=Imagen Batch
AppVersion={#AppVersion}
AppPublisher=Imagen Batch
DefaultDirName={localappdata}\Programs\ImagenBatch
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
SourceDir=..
OutputDir=dist
OutputBaseFilename=ImagenBatch-Setup-{#AppVersion}
UninstallDisplayIcon={app}\ImagenBatch.exe
Compression=lzma2
SolidCompression=yes
CloseApplications=yes

[InstallDelete]
; A new version starts clean, without files of the old one.
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "dist\ImagenBatch\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion

[Icons]
Name: "{userprograms}\Imagen Batch"; Filename: "{app}\ImagenBatch.exe"
Name: "{userdesktop}\Imagen Batch"; Filename: "{app}\ImagenBatch.exe"

[Run]
Filename: "{app}\ImagenBatch.exe"; Description: "Open Imagen Batch"; Flags: nowait postinstall skipifsilent
