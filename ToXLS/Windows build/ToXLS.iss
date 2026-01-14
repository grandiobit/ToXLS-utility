[Setup]
AppName=ToXLS
AppVersion=1.0
WizardStyle=modern
DefaultDirName={autopf}\ToXLS
DefaultGroupName=ToXLS
UninstallDisplayIcon={app}\ToXLS.exe
Compression=lzma2
SolidCompression=yes
OutputDir=Setup
ChangesAssociations=yes
UserInfoPage=yes
PrivilegesRequiredOverridesAllowed=dialog

[Files]
Source: "ToXLS.exe"; DestDir: "{app}"
Source: "minizip.dll"; DestDir: "{app}"
Source: "xlsxwriter.dll"; DestDir: "{app}"
Source: "zlib1.dll"; DestDir: "{app}"

[Registry]
; Create "Software\IAZ\ToXLS" keys under CURRENT_USER or
; LOCAL_MACHINE depending on administrative or non administrative install
; mode. The flags tell it to always delete the "ToXLS" key upon
; uninstall, and delete the "ToXLS" key if there is nothing left in it.
Root: HKA; Subkey: "Software\IAZ"; Flags: uninsdeletekeyifempty
Root: HKA; Subkey: "Software\IAZ\ToXLS"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\IAZ\ToXLS\Settings"; ValueType: string; ValueName: "Language"; ValueData: "{language}"
Root: HKA; Subkey: "Software\Classes\.2xl\OpenWithProgids"; ValueType: string; ValueName: "ToXLS.2xl"; ValueData: ""; Flags: uninsdeletevalue
Root: HKA; Subkey: "Software\Classes\ToXLS.2xl"; ValueType: string; ValueName: ""; ValueData: "ToXLS"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\ToXLS.2xl\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\ToXLS.exe,0"
Root: HKA; Subkey: "Software\Classes\ToXLS.2xl\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\ToXLS.exe"" ""%1"""
Root: HKA; Subkey: "Software\Classes\Applications\ToXLS.exe\SupportedTypes"; ValueType: string; ValueName: ".2xl"; ValueData: ""
; HKA (and HKCU) should only be used for settings which are compatible with
; roaming profiles so settings like paths should be written to HKLM, which
; is only possible in administrative install mode.
Root: HKLM; Subkey: "Software\IAZ"; Flags: uninsdeletekeyifempty; Check: IsAdminInstallMode
Root: HKLM; Subkey: "Software\IAZ\ToXLS"; Flags: uninsdeletekey; Check: IsAdminInstallMode
Root: HKLM; Subkey: "Software\IAZ\ToXLS\Settings"; ValueType: string; ValueName: "InstallPath"; ValueData: "{app}"; Check: IsAdminInstallMode
[Code]
function ShouldSkipPage(PageID: Integer): Boolean;
begin
  Result := IsAdminInstallMode and (PageID = wpUserInfo);
end;

[Run]
Filename: "{app}\ToXLS.exe"; Flags: runhidden
