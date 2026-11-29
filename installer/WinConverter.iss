; Inno Setup script for WinConverter-Setup.exe. Built by build.py, which passes
; AppVersion and expects the PyInstaller output in dist\WinConverter.
;   ISCC /DAppVersion=1.3.0 installer\WinConverter.iss

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif
; "latest release" links from gyan.dev (the same builds as winget's Gyan.FFmpeg)
#define FFmpegUrl "https://www.gyan.dev/ffmpeg/builds/ffmpeg-release-essentials.zip"
#define LibreOfficePage "https://www.libreoffice.org/download/download-libreoffice/"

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
Name: ffmpeg; Description: "FFmpeg: audio and video conversions (about 115 MB download)"; Check: NeedFFmpeg
Name: libreoffice; Description: "LibreOffice: Word, Excel and PowerPoint files (about 350 MB download, asks for admin rights)"; Check: NeedLibreOfficeAuto

[Files]
Source: "..\dist\WinConverter\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion

[Icons]
; after installing Office, LibreOffice or FFmpeg later, this adds their conversions to the menu
Name: "{autoprograms}\WinConverter\Update the right-click menu"; Filename: "{app}\WinConverter.exe"; Parameters: "--register"
Name: "{autoprograms}\WinConverter\WinConverter on GitHub"; Filename: "https://github.com/ciocan-ionut/WinConverter"

[Run]
; without winget LibreOffice can't be installed for you: offer its download page instead
Filename: "{#LibreOfficePage}"; Description: "Open the LibreOffice download page (free; for Word, Excel and PowerPoint files). After installing it, run ""Update the right-click menu"" from the Start menu."; Flags: shellexec postinstall skipifsilent nowait; Check: NeedLibreOfficeManual

[UninstallRun]
Filename: "{app}\WinConverter.exe"; Parameters: "--unregister"; Flags: runhidden waituntilterminated; RunOnceId: "Unregister"

[UninstallDelete]
Type: filesandordirs; Name: "{app}\ffmpeg"
; logs, locks and the private LibreOffice profile
Type: filesandordirs; Name: "{localappdata}\WinConverter"

[Messages]
FinishedLabel=WinConverter is installed. Right-click a file and choose "Convert to" (on Windows 11: "Show more options" first, or Shift + right-click).

[Code]
function WingetPath: String;
begin
  Result := FileSearch('winget.exe', GetEnv('PATH'));
  if Result = '' then
    Result := ExpandConstant('{localappdata}\Microsoft\WindowsApps\winget.exe');
end;

function HasWinget: Boolean;
begin
  Result := FileExists(WingetPath);
end;

function NeedFFmpeg: Boolean;
var
  Found: TFindRec;
begin
  { /FORCEFFMPEG=1 is for testing the download on a PC that already has FFmpeg }
  if ExpandConstant('{param:FORCEFFMPEG|0}') = '1' then begin
    Result := True;
    Exit;
  end;
  Result := (FileSearch('ffmpeg.exe', GetEnv('PATH')) = '')
    and not FileExists(AddBackslash(WizardDirValue) + 'ffmpeg\ffmpeg.exe');
  if Result and FindFirst(ExpandConstant('{localappdata}\Microsoft\WinGet\Packages\Gyan.FFmpeg*'), Found) then begin
    FindClose(Found);
    Result := False;
  end;
end;

function NeedLibreOffice: Boolean;
begin
  Result := not RegKeyExists(HKCR, 'Word.Application\CLSID')
    and not FileExists(ExpandConstant('{commonpf64}\LibreOffice\program\soffice.exe'))
    and not FileExists(ExpandConstant('{commonpf32}\LibreOffice\program\soffice.exe'));
end;

function NeedLibreOfficeAuto: Boolean;
begin
  Result := NeedLibreOffice and HasWinget;
end;

function NeedLibreOfficeManual: Boolean;
begin
  Result := NeedLibreOffice and not HasWinget;
end;

procedure SetStatus(const Text: String);
begin
  WizardForm.StatusLabel.Caption := Text;
  WizardForm.Refresh;
end;

function OnDownloadProgress(const Url, FileName: String; const Progress, ProgressMax: Int64): Boolean;
begin
  if ProgressMax > 0 then begin
    WizardForm.ProgressGauge.Max := 1000;
    WizardForm.ProgressGauge.Position := Progress * 1000 div ProgressMax;
    SetStatus(Format('Downloading FFmpeg... %d of %d MB', [Progress div 1048576, ProgressMax div 1048576]));
  end;
  Result := True;
end;

// Downloads FFmpeg, checks its SHA-256 and copies ffmpeg.exe / ffprobe.exe to <app>\ffmpeg
function InstallFFmpeg: Boolean;
var
  Zip, Expected, Actual, Dir, Bin: String;
  HashFile: AnsiString;
  Found: TFindRec;
  Code: Integer;
begin
  Result := False;
  try
    DownloadTemporaryFile('{#FFmpegUrl}.sha256', 'ffmpeg.zip.sha256', '', nil);
    LoadStringFromFile(ExpandConstant('{tmp}\ffmpeg.zip.sha256'), HashFile);
    Expected := Lowercase(Trim(Copy(String(HashFile), 1, 64)));
    DownloadTemporaryFile('{#FFmpegUrl}', 'ffmpeg.zip', '', @OnDownloadProgress);
  except
    Log('FFmpeg download failed: ' + GetExceptionMessage);
    Exit;
  end;
  Zip := ExpandConstant('{tmp}\ffmpeg.zip');
  Actual := Lowercase(GetSHA256OfFile(Zip));
  if Actual <> Expected then begin
    Log('FFmpeg checksum mismatch: expected ' + Expected + ', got ' + Actual);
    Exit;
  end;

  SetStatus('Unpacking FFmpeg...');
  Dir := ExpandConstant('{tmp}\ffmpeg');
  ForceDirectories(Dir);
  if not Exec(ExpandConstant('{sys}\tar.exe'), '-xf "' + Zip + '" -C "' + Dir + '"', '', SW_HIDE,
              ewWaitUntilTerminated, Code) or (Code <> 0) then begin
    Log('FFmpeg unpack failed, code ' + IntToStr(Code));
    Exit;
  end;
  if FindFirst(Dir + '\ffmpeg-*', Found) then begin
    Bin := Dir + '\' + Found.Name + '\bin\';
    FindClose(Found);
  end;
  ForceDirectories(ExpandConstant('{app}\ffmpeg'));
  Result := FileCopy(Bin + 'ffmpeg.exe', ExpandConstant('{app}\ffmpeg\ffmpeg.exe'), False)
        and FileCopy(Bin + 'ffprobe.exe', ExpandConstant('{app}\ffmpeg\ffprobe.exe'), False);
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  Code: Integer;
begin
  if CurStep <> ssPostInstall then
    Exit;

  if WizardIsTaskSelected('ffmpeg') and not InstallFFmpeg then
    SuppressibleMsgBox('FFmpeg could not be downloaded, so audio and video conversions will not be ' +
      'available. Check your internet connection and run the installer again to add them.',
      mbError, MB_OK, IDOK);

  if WizardIsTaskSelected('libreoffice') then begin
    SetStatus('Installing LibreOffice (this can take a few minutes)...');
    Exec(WingetPath, 'install -e --id TheDocumentFoundation.LibreOffice --source winget --silent ' +
         '--accept-package-agreements --accept-source-agreements', '', SW_HIDE, ewWaitUntilTerminated, Code);
  end;

  { last, so the menu includes whatever was just installed }
  SetStatus('Adding the right-click menu...');
  Exec(ExpandConstant('{app}\WinConverter.exe'), '--register', '', SW_HIDE, ewWaitUntilTerminated, Code);
end;
