[Setup]
AppName=tagmkv
SetupIconFile={#Icon}
AppVersion={#Version}
DefaultDirName={localappdata}\Programs\tagmkv
PrivilegesRequired=lowest
AllowNoIcons=yes
OutputBaseFilename=tagmkv-{#Version}-setup
UninstallDisplayIcon={app}\tagmkv.exe
Compression=lzma2
[Files]
Source: "{#Bundle}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
[Icons]
Name: "{userprograms}\tagmkv"; Filename: "{app}\tagmkv.exe"
