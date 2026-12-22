; LXC VIET EXCEL offline installer. The official LibreOffice MSI is embedded
; unmodified and installed silently as the Calc spreadsheet engine.
#define MyAppName "LXC VIET EXCEL"
#define MyAppVersion "0.3.12"
#define CalcMsi "LibreOffice_26.8.3_Win_x86-64.msi"
[Setup]
AppId={{A6A9D7E8-3A4C-4C0B-90E1-1F2D70B8A6C1}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher=LXC
DefaultDirName={autopf}\LXC VIET EXCEL
DefaultGroupName={#MyAppName}
OutputDir=installer
OutputBaseFilename=LXC_VIET_EXCEL_Complete_Setup_x64
SetupIconFile=assets\lxc.ico
UninstallDisplayIcon={app}\LXC VIET EXCEL.exe
Compression=lzma2/normal
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=admin
WizardStyle=modern
DisableProgramGroupPage=yes
[Files]
Source: "dist\LXC VIET EXCEL.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "dist\{#CalcMsi}"; DestDir: "{tmp}"; Flags: ignoreversion
Source: "README_VI.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "LICENSE.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "THIRD_PARTY_NOTICES.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "dist\LIBREOFFICE_SHA256.txt"; DestDir: "{app}"; Flags: ignoreversion
[Icons]
Name: "{autoprograms}\LXC VIET EXCEL"; Filename: "{app}\LXC VIET EXCEL.exe"; IconFilename: "{app}\LXC VIET EXCEL.exe"
Name: "{autodesktop}\LXC VIET EXCEL"; Filename: "{app}\LXC VIET EXCEL.exe"; IconFilename: "{app}\LXC VIET EXCEL.exe"
[Code]
function IsCalcInstalled: Boolean;
var
  CalcPath: String;
begin
  CalcPath := ExpandConstant('{pf}\LibreOffice\program\scalc.exe');
  if not FileExists(CalcPath) then
    CalcPath := ExpandConstant('{pf32}\LibreOffice\program\scalc.exe');
  Result := FileExists(CalcPath);
end;

[Run]
Filename: "msiexec.exe"; Parameters: "/i ""{tmp}\{#CalcMsi}"" /qn /norestart"; StatusMsg: "Installing the offline Calc spreadsheet engine..."; Flags: runhidden waituntilterminated; Check: not IsCalcInstalled
Filename: "{app}\LXC VIET EXCEL.exe"; Description: "Launch LXC VIET EXCEL"; Flags: postinstall nowait skipifsilent
