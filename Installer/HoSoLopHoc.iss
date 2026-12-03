#ifndef SourceDir
  #define SourceDir "..\publish\CME-mot-mau"
#endif
#ifndef ReleaseDir
  #define ReleaseDir "..\publish\Setup"
#endif
#ifndef ReleaseVersion
  #define ReleaseVersion "1.0.1"
#endif

[Setup]
AppId={{D0D1AE3D-D75A-46B2-9BD5-BB31DB0B6136}
AppName=Hồ sơ lớp học
AppVersion={#ReleaseVersion}
AppPublisher=Trường Trung cấp Miền Tây
DefaultDirName={localappdata}\Programs\HoSoLopHoc
DefaultGroupName=Hồ sơ lớp học
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0.19045
OutputDir={#ReleaseDir}
OutputBaseFilename=Ho-So-Lop-Hoc-Setup-Windows-x64
SetupIconFile=..\Assets\mtpc.ico
UninstallDisplayIcon={app}\CmeDesktop.exe
Compression=lzma2/fast
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes
RestartApplications=no
VersionInfoDescription=Bộ cài Hồ sơ lớp học
VersionInfoProductName=Hồ sơ lớp học

[Tasks]
Name: "desktopicon"; Description: "Tạo lối tắt trên Desktop"

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\Hồ sơ lớp học"; Filename: "{app}\CmeDesktop.exe"; WorkingDir: "{app}"
Name: "{autodesktop}\Hồ sơ lớp học"; Filename: "{app}\CmeDesktop.exe"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\CmeDesktop.exe"; Description: "Mở Hồ sơ lớp học"; Flags: nowait postinstall skipifsilent