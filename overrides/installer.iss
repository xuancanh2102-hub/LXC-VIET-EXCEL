; LXC VIET EXCEL offline installer with the official LibreOffice Calc MSI.
#define MyAppName "LXC VIET EXCEL"
#define MyAppVersion "0.5.4"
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
Source: "README_VI.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "LICENSE.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "THIRD_PARTY_NOTICES.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "runtime\LibreOffice_26.8.4_Win_x86-64.msi"; DestDir: "{tmp}"; Flags: nocompression; Check: not IsCalcInstalled
[Icons]
Name: "{autoprograms}\LXC VIET EXCEL"; Filename: "{app}\LXC VIET EXCEL.exe"; IconFilename: "{app}\LXC VIET EXCEL.exe"
Name: "{autodesktop}\LXC VIET EXCEL"; Filename: "{app}\LXC VIET EXCEL.exe"; IconFilename: "{app}\LXC VIET EXCEL.exe"
[Run]
Filename: "msiexec.exe"; Parameters: "/i ""{tmp}\LibreOffice_26.8.4_Win_x86-64.msi"" /qn /norestart"; StatusMsg: "Installing LibreOffice Calc..."; Flags: waituntilterminated; Check: not IsCalcInstalled
Filename: "{app}\LXC VIET EXCEL.exe"; Description: "Launch LXC VIET EXCEL"; Flags: postinstall nowait skipifsilent

[Code]
function IsCalcInstalled: Boolean;
begin
  Result := FileExists(ExpandConstant('{autopf}\LibreOffice\program\soffice.exe')) or
            FileExists(ExpandConstant('{autopf32}\LibreOffice\program\soffice.exe'));
end;
