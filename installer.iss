[Setup]
AppId={{B6E0B7C2-5D1B-4C0E-9E55-7A3C2F1D9A41}
AppName=PDF Toolbox
AppVersion=1.3
AppPublisher=sediii12
AppPublisherURL=https://github.com/sediii12/pdf-toolbox
DefaultDirName={autopf}\PDF Toolbox
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=installer
OutputBaseFilename=PDFToolbox-Setup-1.3
SetupIconFile=icon.ico
UninstallDisplayIcon={app}\PDF Toolbox.exe
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"

; Clears out the old version first, so its files don't take up space
[InstallDelete]
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "dist\PDF Toolbox\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion

[Icons]
Name: "{autoprograms}\PDF Toolbox"; Filename: "{app}\PDF Toolbox.exe"
Name: "{autodesktop}\PDF Toolbox"; Filename: "{app}\PDF Toolbox.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\PDF Toolbox.exe"; Description: "Open PDF Toolbox"; Flags: nowait postinstall skipifsilent
