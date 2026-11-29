; Inno Setup script for WinConverter-Setup.exe. Built by build.py, which passes
; AppVersion and expects the PyInstaller output in dist\WinConverter.
;   ISCC /DAppVersion=1.3.0 installer\WinConverter.iss

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif

[Setup]
; never change AppId: Windows uses it to recognise updates of the same app
AppId={{69F66245-63D7-4661-A71C-7C76D35E39D0}
AppName=WinConverter
AppVersion={#AppVersion}
AppVerName=WinConverter {#AppVersion}
AppPublisher=ciocan-ionut
AppPublisherURL=https://github.com/ciocan-ionut/WinConverter
AppSupportURL=https://github.com/ciocan-ionut/WinConverter/issues
AppUpdatesURL=https://github.com/ciocan-ionut/WinConverter/releases
; per-user install in %LOCALAPPDATA%\Programs: no admin rights needed
PrivilegesRequired=lowest
DefaultDirName={autopf}\WinConverter
DisableProgramGroupPage=yes
DisableDirPage=auto
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\dist
OutputBaseFilename=WinConverter-Setup
SetupIconFile=..\build\icon.ico
UninstallDisplayIcon={app}\WinConverter.exe
UninstallDisplayName=WinConverter
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
CloseApplications=no

[Tasks]
Name: ffmpeg; Description: "FFmpeg: audio and video conversions (about 90 MB download)"; Check: NeedFFmpeg
Name: libreoffice; Description: "LibreOffice: Word, Excel and PowerPoint files (about 350 MB download, asks for admin rights)"; Check: NeedLibreOffice

[Files]
Source: "..\dist\WinConverter\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion

[Icons]
; after installing Office, LibreOffice or FFmpeg later, this adds their conversions to the menu
Name: "{autoprograms}\WinConverter\Update the right-click menu"; Filename: "{app}\WinConverter.exe"; Parameters: "--register"
Name: "{autoprograms}\WinConverter\WinConverter on GitHub"; Filename: "https://github.com/ciocan-ionut/WinConverter"

[Run]
Filename: "{code:WingetPath}"; Parameters: "install -e --id Gyan.FFmpeg --source winget --silent --accept-package-agreements --accept-source-agreements"; StatusMsg: "Installing FFmpeg..."; Flags: runhidden waituntilterminated; Tasks: ffmpeg
Filename: "{code:WingetPath}"; Parameters: "install -e --id TheDocumentFoundation.LibreOffice --source winget --silent --accept-package-agreements --accept-source-agreements"; StatusMsg: "Installing LibreOffice (this can take a few minutes)..."; Flags: runhidden waituntilterminated; Tasks: libreoffice
Filename: "{app}\WinConverter.exe"; Parameters: "--register"; StatusMsg: "Adding the right-click menu..."; Flags: runhidden waituntilterminated

[UninstallRun]
Filename: "{app}\WinConverter.exe"; Parameters: "--unregister"; Flags: runhidden waituntilterminated; RunOnceId: "Unregister"

[UninstallDelete]
; logs, locks and the private LibreOffice profile
Type: filesandordirs; Name: "{localappdata}\WinConverter"

[Messages]
FinishedLabel=WinConverter is installed. Right-click a file and choose "Convert to" (on Windows 11: "Show more options" first, or Shift + right-click).

[Code]
function WingetPath(Param: String): String;
begin
  Result := FileSearch('winget.exe', GetEnv('PATH'));
  if Result = '' then
    Result := ExpandConstant('{localappdata}\Microsoft\WindowsApps\winget.exe');
end;

function HasWinget: Boolean;
begin
  Result := FileExists(WingetPath(''));
end;

function NeedFFmpeg: Boolean;
var
  Found: TFindRec;
begin
  Result := HasWinget and (FileSearch('ffmpeg.exe', GetEnv('PATH')) = '');
  if Result and FindFirst(ExpandConstant('{localappdata}\Microsoft\WinGet\Packages\Gyan.FFmpeg*'), Found) then
  begin
    FindClose(Found);
    Result := False;
  end;
end;

function NeedLibreOffice: Boolean;
begin
  Result := HasWinget
    and not RegKeyExists(HKCR, 'Word.Application\CLSID')
    and not FileExists(ExpandConstant('{commonpf64}\LibreOffice\program\soffice.exe'))
    and not FileExists(ExpandConstant('{commonpf32}\LibreOffice\program\soffice.exe'));
end;
