; 本机 Office AI 助手服务 —— Inno Setup 安装脚本（生成单个 Setup.exe）
; 说明：用 UTF-8 BOM 保存；构建入口为 scripts/build-installer.mjs

#define MyAppName "本机 AI 助手"
#define MyAppVersion "0.3.0"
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
UsePreviousGroup=no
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

[InstallDelete]
; 0.2.x 的旧开始菜单目录名为“Outlook AI 助手”，改名后清理旧快捷方式避免重复
Type: filesandordirs; Name: "{userprograms}\Outlook AI 助手"

[Icons]
Name: "{group}\启动 AI 助手服务"; Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; IconFilename: "{app}\oai.ico"
Name: "{group}\① 打开 Outlook 加载项页面（添加 manifest.xml）"; Filename: "https://aka.ms/olksideload"; IconFilename: "{app}\oai.ico"
Name: "{group}\使用与加载说明"; Filename: "{app}\docs\使用说明.md"
Name: "{group}\卸载 {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{userdesktop}\AI 助手服务"; Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; IconFilename: "{app}\oai.ico"
Name: "{userstartup}\AI 助手服务"; Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; IconFilename: "{app}\oai.ico"; Tasks: autostart

[Run]
Filename: "https://aka.ms/olksideload"; Description: "打开 Outlook 加载项页面（下一步：My add-ins → Add from File 选择 manifest.xml）"; Flags: shellexec nowait postinstall skipifsilent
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
      '1. 本机服务已启动，并设置为登录 Windows 后自动启动（日志：安装目录 logs\server.log）。' + #13#10 +
      '2. 添加 Outlook 插件（只需一次）：在浏览器打开 https://aka.ms/olksideload 并登录 Outlook 邮箱，' +
      '点击 My add-ins → Custom Add-ins → Add a custom add-in → Add from File…，选择：' + #13#10 +
      ExpandConstant('{app}\manifest.xml') + #13#10 +
      '   也可以在 Outlook 网页版任意邮件的 … → Get Add-ins 打开同一窗口；添加后重启桌面版 Outlook。' + #13#10 +
      '   注意：不要走“文件 → 选项 → 加载项 → COM 加载项”，那会报 not a valid Office add-in。' + #13#10 +
      '3. 添加 Word / Excel / PowerPoint 插件（每个应用一次）：' + #13#10 +
      '   先按「使用说明」配置受信任的加载项目录（清单在 ' + ExpandConstant('{app}\addin-catalog') + '），' + #13#10 +
      '   再在对应应用的「开始 → 最右侧 加载项 → 高级... → 共享文件夹」里选择「AI 助手（本机）」点「添加」。' + #13#10 +
      '4. 点功能区「AI 助手」打开任务窗格 →「设置」→ 填写模型 API Key → 测试连接 → 保存设置。', mbInformation, MB_OK);
  end;
end;
