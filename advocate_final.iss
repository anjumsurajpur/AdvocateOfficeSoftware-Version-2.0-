[Setup]
AppName=Advocate Office Software
AppVersion=2.0.0.0
VersionInfoVersion=2.0.0.0
VersionInfoCompany=ATTAULLAH ADVOCATE (9926147732)
VersionInfoDescription=Advocate Office Management Software
VersionInfoCopyright=Copyright © 2026 ATTAULLAH ADVOCATE
; यहाँ हमने रास्ता बदल दिया ताकि विंडोज कोई पासवर्ड (Key) न मांगे
DefaultDirName=C:\AdvocateOfficeSoftware
DefaultGroupName=Advocate Office Software
OutputBaseFilename=Advocate_Software_Setup
Compression=lzma
SolidCompression=yes
SetupIconFile=C:\Users\HP\Desktop\AdvocateOfficeSoftware (Version 2.0)\logo_lady.ico
; यह लाइन बिना एडमिनिस्ट्रेटर पासवर्ड के इंस्टॉल होने देगी
PrivilegesRequired=lowest

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "C:\Users\HP\Desktop\AdvocateOfficeSoftware (Version 2.0)\dist\ATTAULLAH_ADVOCATE\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Advocate Office Software"; Filename: "{app}\ATTAULLAH_ADVOCATE.exe"; WorkingDir: "{app}"
Name: "{autodesktop}\Advocate Office Software"; Filename: "{app}\ATTAULLAH_ADVOCATE.exe"; WorkingDir: "{app}"; IconFilename: "{app}\logo_lady.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\ATTAULLAH_ADVOCATE.exe"; WorkingDir: "{app}"; Description: "{cm:LaunchProgram,Advocate Office Software}"; Flags: nowait postinstall skipifsilent