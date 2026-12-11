#ifndef MyAppName
  #define MyAppName "SCTCCD"
#endif
#ifndef MyAppShortCode
  #define MyAppShortCode "SCTCCD"
#endif
#ifndef MyAppVersion
  #define MyAppVersion "1.0.0"
#endif
#ifndef MyAppPublisher
  #define MyAppPublisher "SCTCCD Tools"
#endif
#ifndef MyAppURL
  #define MyAppURL "https://github.com/laandayo/SCTCCD"
#endif
#ifndef PublishDir
  #define PublishDir "..\dist\publish-single"
#endif
#ifndef OutputDir
  #define OutputDir "..\dist\release-assets"
#endif

[Setup]
AppId={{8F3A12B4-9C6E-4A21-BD10-5E7F8A9C1001}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}
AppUpdatesURL={#MyAppURL}/releases
DefaultDirName={autopf}\{#MyAppShortCode}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir={#OutputDir}
OutputBaseFilename={#MyAppShortCode}-Setup-v{#MyAppVersion}
SetupIconFile=..\assets\icon.ico
UninstallDisplayIcon={app}\{#MyAppShortCode}.exe
Compression=lzma2/fast
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Tạo biểu tượng ngoài màn hình nền (Desktop)"; GroupDescription: "Biểu tượng truy cập nhanh:"

[Files]
Source: "{#PublishDir}\{#MyAppShortCode}.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\natie.gif"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppShortCode}.exe"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppShortCode}.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppShortCode}.exe"; Description: "Mở phần mềm {#MyAppName} ngay"; Flags: nowait postinstall skipifsilent
