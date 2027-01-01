; Inno Setup: installs for the current user only, so no admin rights are needed.
; Build: iscc /DAppVersion=0.1.0 /DAppKey=ImagenBatch desktop\installer.iss
; AppKey is ImagenBatch or NHDental. AppId tells Windows which app an installer
; updates, so each app has its own and it must never change.
#if AppKey == "ImagenBatch"
  #define AppTitle "Imagen Batch"
  #define AppGuid "{{6E0B7B52-5C0B-4B0E-9C64-3B1E7A2F9D41}"
#elif AppKey == "NHDental"
  #define AppTitle "NH Dental"
  #define AppGuid "{{AE1B1215-BAC7-440F-95A6-224001EE41FB}"
#else
  #error Unknown AppKey
#endif
[Setup]
AppId={#AppGuid}
AppName={#AppTitle}
AppVersion={#AppVersion}
AppPublisher={#AppTitle}
DefaultDirName={localappdata}\Programs\{#AppKey}
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
SourceDir=..
OutputDir=dist
OutputBaseFilename={#AppKey}-Setup-{#AppVersion}
UninstallDisplayIcon={app}\{#AppKey}.exe
Compression=lzma2
SolidCompression=yes
CloseApplications=yes

[InstallDelete]
; A new version starts clean, without files of the old one.
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "dist\{#AppKey}\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion

[Icons]
Name: "{userprograms}\{#AppTitle}"; Filename: "{app}\{#AppKey}.exe"
Name: "{userdesktop}\{#AppTitle}"; Filename: "{app}\{#AppKey}.exe"

[Run]
Filename: "{app}\{#AppKey}.exe"; Description: "Open {#AppTitle}"; Flags: nowait postinstall skipifsilent
