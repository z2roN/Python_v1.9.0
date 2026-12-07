; Inno Setup script: one-file installer (per-user install, no administrator rights needed)
[Setup]
AppName=StockManager
AppVersion=1.8.5
AppPublisher=z2ro
DefaultDirName={localappdata}\StockManager
DefaultGroupName=재고관리
PrivilegesRequired=lowest
OutputBaseFilename=StockManager_Setup
Compression=lzma2
SolidCompression=yes
DisableProgramGroupPage=yes
UninstallDisplayName=재고관리 프로그램
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "바탕화면에 바로가기 만들기"; Flags: checkedonce

[Files]
Source: "dist\StockManager.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "README.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "재고관리_Python_사용설명서.pdf"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist

[Icons]
Name: "{group}\재고관리"; Filename: "{app}\StockManager.exe"
Name: "{userdesktop}\재고관리"; Filename: "{app}\StockManager.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\StockManager.exe"; Description: "지금 실행"; Flags: nowait postinstall skipifsilent

; 자료(DB)는 {app}\데이터 폴더에 저장되며, 삭제(제거) 시에도 지우지 않습니다.
