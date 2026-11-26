; Inno Setup script for TIS OCR Pro
; Built automatically by .github/workflows/release.yml
;   iscc /DAppVersion=3.0.0 /DSrcDir=<portable folder> installer\TIS_OCR_Pro.iss

#ifndef AppVersion
  #define AppVersion "3.0.0"
#endif
#ifndef SrcDir
  #define SrcDir "..\TIS_OCR_Pro_Portable"
#endif

[Setup]
AppId={{7C2E4B9A-3F51-4C7E-9D0B-5A8E2B6F1C42}
AppName=TIS OCR Pro
AppVersion={#AppVersion}
AppVerName=TIS OCR Pro {#AppVersion}
AppPublisher=TIS Academy (Tariqul Islam)
AppPublisherURL=https://www.youtube.com/@tis.academy24
AppSupportURL=https://github.com/tariqulislam4015/TIS-OCR-Pro/issues
AppUpdatesURL=https://github.com/tariqulislam4015/TIS-OCR-Pro/releases
DefaultDirName={autopf}\TIS OCR Pro
DefaultGroupName=TIS OCR Pro
DisableProgramGroupPage=yes
; per-user install: no admin rights needed (user can still choose "all users")
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\release
OutputBaseFilename=TIS_OCR_Pro_Setup
SetupIconFile=..\app\assets\app.ico
UninstallDisplayIcon={app}\TIS_OCR_Pro.exe
UninstallDisplayName=TIS OCR Pro
Compression=lzma2/ultra64
SolidCompression=yes
LZMANumBlockThreads=4
WizardStyle=modern
LicenseFile=..\LICENSE
VersionInfoVersion={#AppVersion}
VersionInfoCompany=TIS Academy
VersionInfoDescription=TIS OCR Pro - Offline Bangla and English OCR and PDF tools

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "{#SrcDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs; Excludes: "Create_Desktop_Shortcut.bat"

[Icons]
Name: "{group}\TIS OCR Pro"; Filename: "{app}\TIS_OCR_Pro.exe"
Name: "{group}\README (Bangla)"; Filename: "{app}\README_Bangla.txt"
Name: "{group}\{cm:UninstallProgram,TIS OCR Pro}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\TIS OCR Pro"; Filename: "{app}\TIS_OCR_Pro.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\TIS_OCR_Pro.exe"; Description: "{cm:LaunchProgram,TIS OCR Pro}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
Type: filesandordirs; Name: "{app}"
