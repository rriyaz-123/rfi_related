

[Setup]
; General application information
AppName=RFI_DOWNLOAD
AppVersion=0.0
DefaultDirName={userappdata}\RFI_DOWNLOAD
DefaultGroupName=RFI_DOWNLOAD
OutputDir=SetupOutput_RFI_DOWNLOAD
OutputBaseFilename=main_RFI_DOWNLOAD
Compression=lzma
SolidCompression=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest

[Files]
; Include all files from PyInstaller COLLECT output folder
Source: "D:\Datacenter_stargate\rfi_related\dist\rfi_desktop_app_stargate\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
; Create shortcuts for your application
Name: "{userprograms}\rfi_desktop_app_stargate"; Filename: "{app}\rfi_desktop_app_stargate.exe"
Name: "{userdesktop}\rfi_desktop_app_stargate"; Filename: "{app}\rfi_desktop_app_stargate.exe"; Tasks: desktopicon

[Tasks]
; Define additional installation tasks
Name: "desktopicon"; Description: "Create a desktop icon"; GroupDescription: "Additional icons:"; Flags: checkedonce

[Run]
; Optionally launch the app after installation
Filename: "{app}\rfi_desktop_app_stargate.exe"; Description: "Launch rfi_desktop_app_stargate"; Flags: nowait postinstall skipifsilent
