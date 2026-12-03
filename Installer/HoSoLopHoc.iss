#ifndef SourceDir
  #define SourceDir "..\publish\MTPC"
#endif
#ifndef ReleaseDir
  #define ReleaseDir "..\publish\Setup"
#endif
#ifndef ReleaseVersion
  #define ReleaseVersion "1.0.1"
#endif

[Setup]
AppId={{D0D1AE3D-D75A-46B2-9BD5-BB31DB0B6136}
AppName=MTPC
AppVersion={#ReleaseVersion}
AppPublisher=Trường Trung cấp Miền Tây
DefaultDirName={localappdata}\Programs\HoSoLopHoc
DefaultGroupName=MTPC
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0.19045
OutputDir={#ReleaseDir}
OutputBaseFilename=MTPC-Setup-Windows-x64
SetupIconFile=..\Assets\mtpc.ico
UninstallDisplayIcon={app}\CmeDesktop.exe
Compression=lzma2/fast
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes
RestartApplications=no
VersionInfoDescription=Bộ cài MTPC
VersionInfoProductName=MTPC

[Tasks]
Name: "desktopicon"; Description: "Tạo lối tắt trên Desktop"

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\MTPC"; Filename: "{app}\CmeDesktop.exe"; WorkingDir: "{app}"
Name: "{autodesktop}\MTPC"; Filename: "{app}\CmeDesktop.exe"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\CmeDesktop.exe"; Description: "Mở MTPC"; Flags: nowait postinstall skipifsilent
