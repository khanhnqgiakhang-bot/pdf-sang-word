#define AppName "PDF sang Word"
#define AppVersion "1.1.0"
#define ExeName "PDF_to_Word.exe"

[Setup]
AppId={{8B3F7A2E-6C41-4D9A-9F1B-2D5E8A7C4B30}}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher=Khanhnq
AppCopyright=© 2026 Khanhnq - Máy tính gia khang - SDT 0362102648
VersionInfoCompany=Máy tính gia khang
VersionInfoDescription=Chuyển PDF sang Word (Khanhnq)
VersionInfoCopyright=© 2026 Khanhnq - Máy tính gia khang - SDT 0362102648
VersionInfoProductName=PDF sang Word
VersionInfoProductVersion=1.1.0.0
VersionInfoVersion=1.1.0.0
DefaultDirName={localappdata}\Programs\PDF sang Word
DefaultGroupName={#AppName}
OutputDir={#OutputDir}
OutputBaseFilename=PDF_sang_Word_setup
SetupIconFile={#StageDir}\app.ico
UninstallDisplayIcon={app}\{#ExeName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
CloseApplications=yes
RestartApplications=yes

[Tasks]
Name: desktopicon; Description: "Tạo biểu tượng trên màn hình"; Flags: unchecked

[Files]
Source: "{#StageDir}\dist\PDF_to_Word\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#ExeName}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#ExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#ExeName}"; Description: "Chạy PDF sang Word ngay"; Flags: nowait postinstall skipifsilent
