#define MyAppName "Verhinderungspflege Desktop"
#define MyAppVersion "2.0.11"
#define MyAppVersionInfo "2.0.11.0"
#define MyAppPublisher "Christian Payns"
#define MyAppExeName "VerhinderungspflegeDesktop.exe"
#ifndef MyAppSourceDir
  #define MyAppSourceDir "dist\\VerhinderungspflegeDesktop"
#endif

[Setup]
AppId={{A8D447E5-53FC-4F52-A88C-8AF6C0654B59}}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppCopyright=Copyright (C) Christian Payns
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
OutputDir=installer_output
OutputBaseFilename=VerhinderungspflegeDesktopSetup
Compression=lzma
SolidCompression=yes
WizardStyle=modern
SetupIconFile=assets\app_icon.ico
LicenseFile=LICENSE_DE.txt
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription={#MyAppName} Setup
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion={#MyAppVersionInfo}
VersionInfoVersion={#MyAppVersionInfo}

[Languages]
Name: "german"; MessagesFile: "compiler:Languages\German.isl"

[Files]
Source: "{#MyAppSourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent
