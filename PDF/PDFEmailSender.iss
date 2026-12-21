[Setup]
AppName=PDF Email Sender
AppVersion=1.0.0
AppPublisher=File Transfer
DefaultDirName={autopf}\PDF Email Sender
DefaultGroupName=PDF Email Sender
OutputDir=C:\repository\File_Transfer\dist
OutputBaseFilename=PDF-Email-Sender-Setup
Compression=lzma
SolidCompression=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
DisableProgramGroupPage=yes

[Files]
Source: "C:\repository\File_Transfer\PDF\dist\PDFEmailSender.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\PDF Email Sender"; Filename: "{app}\PDFEmailSender.exe"
Name: "{autodesktop}\PDF Email Sender"; Filename: "{app}\PDFEmailSender.exe"

[Run]
Filename: "{app}\PDFEmailSender.exe"; Description: "Launch PDF Email Sender"; Flags: nowait postinstall skipifsilent
