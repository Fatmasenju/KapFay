; Installateur de KapFay (Inno Setup 6) : iscc /DVersionKapFay=1.0.0 packaging\installateur.iss
; Installation pour l'utilisateur seul, sans droits administrateur, dans %LOCALAPPDATA%\Programs\KapFay.
; Les données du cabinet (dossier de travail) ne sont jamais copiées ni supprimées par l'installateur.

#ifndef VersionKapFay
  #define VersionKapFay "1.0.0"
#endif

[Setup]
AppId={{6F1B6C1E-3D7A-4E59-9B7C-2A8F5D4C1E01}
AppName=KapFay
AppVersion={#VersionKapFay}
AppVerName=KapFay {#VersionKapFay}
AppPublisher=KAP Expertise
AppComments=Recouvrement des créances clients - KAP Expertise
DefaultDirName={localappdata}\Programs\KapFay
DefaultGroupName=KapFay
DisableProgramGroupPage=yes
DisableDirPage=yes
PrivilegesRequired=lowest
OutputDir=..\dist
OutputBaseFilename=KapFay-Setup-{#VersionKapFay}
SetupIconFile=..\assets\kfay27.ico
UninstallDisplayIcon={app}\KapFay.exe
UninstallDisplayName=KapFay
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
CloseApplications=force
RestartApplications=no
VersionInfoVersion={#VersionKapFay}
VersionInfoCompany=KAP Expertise
VersionInfoDescription=Installateur de KapFay

[Languages]
Name: "french"; MessagesFile: "compiler:Languages\French.isl"

[Tasks]
Name: "bureau"; Description: "Mettre une icône KapFay sur le Bureau"; Flags: checkedonce

[InstallDelete]
; une mise à jour remplace entièrement l'ancienne version du programme (jamais les données)
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "..\dist\KapFay\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion

[Icons]
Name: "{autoprograms}\KapFay"; Filename: "{app}\KapFay.exe"; Comment: "Recouvrement KAP Expertise"
Name: "{autodesktop}\KapFay"; Filename: "{app}\KapFay.exe"; Tasks: bureau; Comment: "Recouvrement KAP Expertise"

[Run]
Filename: "{app}\KapFay.exe"; Description: "Ouvrir KapFay maintenant"; Flags: nowait postinstall skipifsilent

[UninstallRun]
; KapFay ouvert : on l'arrête avant de le désinstaller
Filename: "{sys}\taskkill.exe"; Parameters: "/IM KapFay.exe /F"; Flags: runhidden; RunOnceId: "ArretKapFay"

[UninstallDelete]
Type: filesandordirs; Name: "{app}\_internal"
Type: filesandordirs; Name: "{localappdata}\KapFay\pycache"

[Messages]
french.FinishedLabel=KapFay est installé. Vos données restent dans votre dossier de travail habituel : rien n'a été déplacé.
