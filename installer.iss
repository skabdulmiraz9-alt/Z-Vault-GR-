; Inno Setup script — Z-Vault (GR) ইনস্টলার
#ifndef AppVersion
  #define AppVersion "2.0"
#endif
[Setup]
AppId={{B7C1F6A2-5D3E-4F0A-9C71-0A1B2C3D4E5F}
AppName=Z-Vault (GR)
AppVersion={#AppVersion}
AppPublisher=Z-Vault
DefaultDirName={autopf}\Z-Vault GR
DefaultGroupName=Z-Vault (GR)
DisableProgramGroupPage=yes
OutputDir=installer_out
OutputBaseFilename=ZVault-GR-Setup
SetupIconFile=assets\icon.ico
UninstallDisplayIcon={app}\ZVault.exe
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesInstallIn64BitMode=x64compatible

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional:"; Flags: checkedonce

[Files]
Source: "dist\ZVault\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\Z-Vault (GR)"; Filename: "{app}\ZVault.exe"
Name: "{autodesktop}\Z-Vault (GR)"; Filename: "{app}\ZVault.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\ZVault.exe"; Description: "Launch Z-Vault (GR)"; Flags: nowait postinstall skipifsilent
