; Inno Setup 6 Script cho PPT Motion Bank
; Cài đặt không cần quyền Administrator, tự tích hợp nút Ribbon vào PowerPoint

#define MyAppName "PPT Motion Bank"
; Phiên bản thật do scripts/build_release.ps1 truyền vào từ backend/version.py
; qua tham số /DMyAppVersion=x.y.z khi gọi ISCC.
#ifndef MyAppVersion
  #define MyAppVersion "0.0.0"
#endif
#define MyAppPublisher "PPT Motion Bank Studio"
#define MyAppExeName "MotionBank.exe"

[Setup]
AppId={{8D4F6A2E-5C31-4B9E-9A77-2E1F4C8B9012}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={localappdata}\PPTMotionBank
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=..\dist_installer
OutputBaseFilename=PPTMotionBank_Setup_{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Tạo biểu tượng trên màn hình Desktop"; GroupDescription: "Tùy chọn bổ sung:"; Flags: unchecked

[Files]
; Toàn bộ thư mục ứng dụng đã đóng gói bởi PyInstaller (--onedir)
Source: "..\release\MotionBank\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

; Add-in PowerPoint (.ppam) tự chép vào thư mục AddIns mặc định của Office
Source: "ppt_ribbon\MotionBank.ppam"; DestDir: "{userappdata}\Microsoft\AddIns"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\Gỡ cài đặt {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Registry]
; Tự động kích hoạt Add-in trong PowerPoint (Office 2016 / 2019 / 2021 / 2024 / Microsoft 365 đều dùng nhánh 16.0)
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\PowerPoint\AddIns\MotionBank"; ValueType: string; ValueName: "Path"; ValueData: "{userappdata}\Microsoft\AddIns\MotionBank.ppam"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\PowerPoint\AddIns\MotionBank"; ValueType: dword; ValueName: "AutoLoad"; ValueData: "1"; Flags: uninsdeletekey

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Khởi chạy {#MyAppName} ngay sau khi cài đặt"; Flags: nowait postinstall skipifsilent
