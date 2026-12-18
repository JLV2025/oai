; Outlook AI 助手本机服务 —— Inno Setup 安装脚本（生成单个 Setup.exe）
; 说明：用 UTF-8 BOM 保存；构建入口为 scripts/build-installer.mjs

#define MyAppName "Outlook AI 助手"
#define MyAppVersion "0.1.0"
#define MyAppPublisher "JLV2025"

[Setup]
AppId={{B4C7D867-D4F6-4D54-9CDC-DAA2160646E7}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={localappdata}\Programs\OAI
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=output
OutputBaseFilename=OAI-Setup-{#MyAppVersion}
SetupIconFile=oai.ico
UninstallDisplayIcon={app}\oai.ico
UninstallDisplayName={#MyAppName}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UsePreviousAppDir=yes
MinVersion=10.0
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "chinesesimplified"; MessagesFile: "ChineseSimplified.isl"

[Tasks]
Name: "autostart"; Description: "开机自动启动本机 AI 助手服务"; GroupDescription: "附加选项："; Flags: checkedonce

[Files]
; 运行时文件由 scripts/build-installer.mjs 预先放到 .build\install
Source: "..\.build\install\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
; 首次安装时由示例复制出 providers.json；已存在则不覆盖，卸载时保留（API Key 不丢失）
Source: "..\.build\install\config\providers.example.json"; DestDir: "{app}\config"; DestName: "providers.json"; Flags: onlyifdoesntexist uninsneveruninstall

[Icons]
Name: "{group}\启动 AI 助手服务"; Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; IconFilename: "{app}\oai.ico"
Name: "{group}\使用说明"; Filename: "{app}\docs\使用说明.md"
Name: "{group}\卸载 {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{userdesktop}\AI 助手服务"; Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; IconFilename: "{app}\oai.ico"
Name: "{userstartup}\AI 助手服务"; Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; IconFilename: "{app}\oai.ico"; Tasks: autostart

[Run]
Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; Description: "立即启动本机 AI 助手服务"; Flags: nowait postinstall skipifsilent

[UninstallRun]
Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\scripts\stop-service.ps1"""; Flags: runhidden; RunOnceId: "StopService"

[UninstallDelete]
Type: filesandordirs; Name: "{app}\logs"

[Code]
function ParseNodeMajor(Value: string): Integer;
var
  S: string;
  DotPos: Integer;
begin
  Result := -1;
  S := Trim(Value);
  if (Length(S) > 0) and ((S[1] = 'v') or (S[1] = 'V')) then
    Delete(S, 1, 1);
  DotPos := Pos('.', S);
  if DotPos > 0 then
    S := Copy(S, 1, DotPos - 1);
  Result := StrToIntDef(S, -1);
end;

function InitializeSetup(): Boolean;
var
  TempFile: string;
  ExecCode: Integer;
  Lines: TArrayOfString;
  Major: Integer;
begin
  Result := True;
  TempFile := ExpandConstant('{%TEMP}\oai-node-version.txt');
  DeleteFile(TempFile);
  Exec('cmd.exe', '/c node -v > "' + TempFile + '" 2>&1', '', SW_HIDE, ewWaitUntilTerminated, ExecCode);
  Major := -1;
  if FileExists(TempFile) then
  begin
    if LoadStringsFromFile(TempFile, Lines) and (GetArrayLength(Lines) > 0) then
      Major := ParseNodeMajor(Lines[0]);
    DeleteFile(TempFile);
  end;
  if Major < 24 then
  begin
    if Major < 0 then
      MsgBox('未检测到 Node.js。' + #13#10#13#10 +
        '本程序需要 Node.js 24 或更高版本在本机运行服务。' + #13#10 +
        '请先访问 https://nodejs.org/ 下载并安装 Node.js，安装完成后重新运行本安装包。', mbError, MB_OK)
    else
      MsgBox('检测到 Node.js 版本过低（主版本 ' + IntToStr(Major) + '）。' + #13#10#13#10 +
        '本程序需要 Node.js 24 或更高版本。' + #13#10 +
        '请先访问 https://nodejs.org/ 下载并安装新版本，完成后重新运行本安装包。', mbError, MB_OK);
    Result := False;
  end;
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  ExecCode: Integer;
  ScriptPath: string;
begin
  Result := '';
  // 升级覆盖前先停止旧版本服务（首次安装时脚本不存在，自动跳过）
  ScriptPath := ExpandConstant('{app}\scripts\stop-service.ps1');
  if FileExists(ScriptPath) then
    Exec('powershell.exe', '-NoProfile -ExecutionPolicy Bypass -File "' + ScriptPath + '"', ExpandConstant('{app}'), SW_HIDE, ewWaitUntilTerminated, ExecCode);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if (CurStep = ssPostInstall) and (not WizardSilent) then
  begin
    MsgBox('安装完成！' + #13#10#13#10 +
      '1. 本机服务已启动，并且已设置为登录 Windows 后自动启动（日志在安装目录 logs\server.log）。' + #13#10 +
      '2. 首次使用请在 Outlook 里加载插件：打开「文件 → 管理加载项 → 我的加载项 → 自定义加载项 → 从文件添加」，选择：' + #13#10 +
      ExpandConstant('{app}\manifest.xml') + #13#10 +
      '3. 在任务窗格「设置」里填写模型 API Key（或配置本地 Ollama）。详细步骤见开始菜单里的「使用说明」。', mbInformation, MB_OK);
  end;
end;
