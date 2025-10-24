[Setup]
AppName=TimeClock
AppVersion=1.0
DefaultDirName={pf}\TimeClock
DefaultGroupName=TimeClock
OutputBaseFilename=TimeClockInstaller
Compression=lzma
SolidCompression=yes

[Files]
Source: "dist\timeclock.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "dist\some_data_dir\*"; DestDir: "{app}\some_data_dir"; Flags: recursesubdirs createallsubdirs

[Icons]
Name: "{group}\TimeClock"; Filename: "{app}\timeclock.exe"
Name: "{commondesktop}\TimeClock"; Filename: "{app}\timeclock.exe"
