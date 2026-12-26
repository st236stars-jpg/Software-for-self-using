#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif

[Setup]
AppId={{8E31714F-4F03-4A77-987D-DA0DE1F7D6E1}
AppName=文档页管家
AppVersion={#AppVersion}
AppPublisher=文档页管家
DefaultDirName={autopf}\文档页管家
DefaultGroupName=文档页管家
DisableProgramGroupPage=yes
OutputDir=output
OutputBaseFilename=DocPageManager-Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=lowest
UninstallDisplayIcon={app}\DocPageManager.exe

[Languages]
Name: "chinesesimp"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加快捷方式："; Flags: unchecked

[Files]
Source: "..\publish\DocPageManager.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\文档页管家"; Filename: "{app}\DocPageManager.exe"
Name: "{autodesktop}\文档页管家"; Filename: "{app}\DocPageManager.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\DocPageManager.exe"; Description: "启动文档页管家"; Flags: postinstall nowait skipifsilent