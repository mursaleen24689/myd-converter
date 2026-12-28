[Setup]
AppId={{FC1892F3-1237-414F-8504-96D44808D682}
AppName=MyD Converter
AppVersion=1.2.1
AppPublisher=MyD Converter
VersionInfoCompany=MyD Converter
AppVerName=MyD Converter 1.2.1
VersionInfoDescription=MyD Converter setup
VersionInfoVersion=1.2.1.0
DefaultDirName={localappdata}\Programs\MyD Converter
DefaultGroupName=MyD Converter
PrivilegesRequired=lowest
MinVersion=6.1
OutputDir=release
OutputBaseFilename=MyD-Converter-Setup
SetupIconFile=src\app.ico
WizardSmallImageFile=src\setup-logo-small.bmp
WizardImageFile=src\setup-logo-panel.bmp
UninstallDisplayIcon={app}\MyD Converter.exe
Compression=lzma2
SolidCompression=yes
DisableProgramGroupPage=yes
DisableWelcomePage=no
WizardStyle=modern
[Files]
Source: "build\MyD Converter.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "build\MyD Converter.exe.config"; DestDir: "{app}"; Flags: ignoreversion
Source: "build\ZIP tools\*"; DestDir: "{app}\ZIP tools"; Flags: ignoreversion
[Messages]
WelcomeLabel2=Install MyD Converter to create PDFs locally with Microsoft Word and Excel.
[Tasks]
Name: desktopicon; Description: "Create a desktop shortcut"; Flags: unchecked
[Icons]
Name: "{userprograms}\MyD Converter"; Filename: "{app}\MyD Converter.exe"
Name: "{userdesktop}\MyD Converter"; Filename: "{app}\MyD Converter.exe"; Tasks: desktopicon
[Run]
Filename: "{app}\MyD Converter.exe"; Description: "Open MyD Converter"; Flags: nowait postinstall skipifsilent
