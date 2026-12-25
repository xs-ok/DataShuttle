#define MyAppName "数据穿梭"
#define MyAppPublisher "DataShuttle"
#ifndef MyAppVersion
  #define MyAppVersion "2.0.0"
#endif

[Setup]
AppId={{7C4A5E4F-56A4-4E47-9F2E-64E3B1D3B2A7}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={localappdata}\DataShuttleSetup
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableWelcomePage=no
OutputDir=..\dist
OutputBaseFilename=DataShuttle-Setup-v{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
MinVersion=10.0
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayName={#MyAppName}
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription={#MyAppName}安装程序

[Languages]
Name: "chinesesimplified"; MessagesFile: "languages\ChineseSimplified.isl"

[Files]
Source: "..\dist\DataShuttle-Windows-v{#MyAppVersion}.zip"; DestDir: "{tmp}"; Flags: dontcopy
Source: "inno-payload-install.ps1"; DestDir: "{tmp}"; Flags: dontcopy
Source: "uninstall.ps1"; DestDir: "{app}"; Flags: ignoreversion

[UninstallRun]
Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\uninstall.ps1"""; Flags: runhidden waituntilterminated; RunOnceId: "DataShuttleAddinCleanup"

[Code]
function AppsBusy(): Boolean;
var
  ResultCode: Integer;
  Command: String;
begin
  Result := True;
  Command := '-NoProfile -WindowStyle Hidden -Command "if (Get-Process WINWORD -ErrorAction SilentlyContinue) { exit 1 }; if (Get-Process wps,et,wpp -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -or $_.MainWindowHandle -ne 0 }) { exit 1 }; exit 0"';
  if Exec(ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe'), Command, '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
    Result := ResultCode <> 0;
end;

function InitializeSetup(): Boolean;
begin
  if AppsBusy() then
  begin
    MsgBox('请先保存并关闭所有 Word 和 WPS 文字窗口，然后再运行安装程序。', mbError, MB_OK);
    Result := False;
  end
  else
    Result := True;
end;

function InitializeUninstall(): Boolean;
begin
  if AppsBusy() then
  begin
    MsgBox('请先保存并关闭所有 Word 和 WPS 文字窗口，然后再运行卸载程序。', mbError, MB_OK);
    Result := False;
  end
  else
    Result := True;
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  ResultCode: Integer;
  LogPath: String;
  LogText: String;
  Lines: TArrayOfString;
  I: Integer;
  Params: String;
begin
  Result := '';
  NeedsRestart := False;
  try
    ExtractTemporaryFile('DataShuttle-Windows-v{#MyAppVersion}.zip');
    ExtractTemporaryFile('inno-payload-install.ps1');
  except
    Result := '无法释放安装文件：' + GetExceptionMessage;
    exit;
  end;
  LogPath := ExpandConstant('{tmp}\datashuttle-install.log');
  Params := Format('-NoProfile -ExecutionPolicy Bypass -File "%s" -ZipPath "%s" -LogPath "%s"', [ExpandConstant('{tmp}\inno-payload-install.ps1'), ExpandConstant('{tmp}\DataShuttle-Windows-v{#MyAppVersion}.zip'), LogPath]);
  if not Exec(ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe'), Params,
              ExpandConstant('{tmp}'), SW_HIDE, ewWaitUntilTerminated, ResultCode) then
  begin
    Result := '无法启动安装程序。';
    exit;
  end;
  if ResultCode <> 0 then
  begin
    LogText := '';
    if FileExists(LogPath) then
      if LoadStringsFromFile(LogPath, Lines) then
        for I := 0 to GetArrayLength(Lines) - 1 do
          LogText := LogText + Lines[I] + #13#10;
    if Length(LogText) > 2200 then
      LogText := Copy(LogText, Length(LogText) - 2199, 2200);
    Result := '安装未能完成：' + #13#10 + Trim(LogText);
  end;
end;

procedure CurPageChanged(CurPageID: Integer);
begin
  if CurPageID = wpFinished then
  begin
    WizardForm.FinishedHeadingLabel.Caption := '数据穿梭安装完成';
    WizardForm.FinishedLabel.Height := ScaleY(160);
    WizardForm.FinishedLabel.Caption :=
      '数据穿梭已安装完成。' + #13#10 + #13#10 +
      'WPS 文字首次加载时，请在弹出的“是否信任”提示中点击“确定”，然后重启 WPS。';
  end;
end;
