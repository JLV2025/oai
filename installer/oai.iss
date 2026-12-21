; 本机 Office AI 助手服务 —— Inno Setup 安装脚本（生成单个 Setup.exe）
; 说明：用 UTF-8 BOM 保存；构建入口为 scripts/build-installer.mjs
; 0.4.0 起安装包内置 Node 运行时，并自动登记 Word / Excel / PowerPoint 的受信任加载项目录

#define MyAppName "本机 AI 助手"
#define MyAppVersion "0.4.0"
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
; 运行时文件由 scripts/build-installer.mjs 预先放到 .build\install（含 runtime\node.exe 与 addin-catalog）
Source: "..\.build\install\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
; 首次安装时由示例复制出 providers.json；已存在则不覆盖，卸载时保留（API Key 不丢失）
Source: "..\.build\install\config\providers.example.json"; DestDir: "{app}\config"; DestName: "providers.json"; Flags: onlyifdoesntexist uninsneveruninstall

[InstallDelete]
; 0.2.x 的旧开始菜单目录名为“Outlook AI 助手”，改名后清理旧快捷方式避免重复
Type: filesandordirs; Name: "{userprograms}\Outlook AI 助手"

[Icons]
Name: "{group}\启动 AI 助手服务"; Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; IconFilename: "{app}\oai.ico"
Name: "{group}\① 安装向导（把 AI 助手加到 Office）"; Filename: "https://localhost:3000/setup.html"; IconFilename: "{app}\oai.ico"
Name: "{group}\② 打开 Outlook 加载项页面（添加 manifest.xml）"; Filename: "https://aka.ms/olksideload"; IconFilename: "{app}\oai.ico"
Name: "{group}\使用与加载说明"; Filename: "{app}\docs\使用说明.md"
Name: "{group}\AI 安装说明"; Filename: "{app}\docs\AI安装说明.md"
Name: "{group}\卸载 {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{userdesktop}\AI 助手服务"; Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; IconFilename: "{app}\oai.ico"
Name: "{userstartup}\AI 助手服务"; Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; IconFilename: "{app}\oai.ico"; Tasks: autostart

[Run]
Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\launch-hidden.vbs"""; WorkingDir: "{app}"; Description: "立即启动本机 AI 助手服务"; Flags: nowait postinstall skipifsilent
Filename: "{sys}\wscript.exe"; Parameters: """{app}\scripts\open-setup.vbs"""; WorkingDir: "{app}"; Description: "打开安装向导（按提示把 AI 助手添加到 Office）"; Flags: nowait postinstall skipifsilent

[UninstallRun]
Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\scripts\stop-service.ps1"""; Flags: runhidden; RunOnceId: "StopService"

[UninstallDelete]
Type: filesandordirs; Name: "{app}\logs"

[Code]
const
  CatalogGuid = '{4069fdaf-fadb-4c47-810c-1a48bf57a4bf}';

function GetTrustedCatalogKey(): String;
begin
  Result := 'Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\' + CatalogGuid;
end;

{ 把安装目录下的 addin-catalog 转成 Office 可访问的网络路径（使用本机管理共享） }
function GetCatalogUrl(): String;
var
  AppDir, Drive, RestPath: String;
begin
  AppDir := ExpandConstant('{app}');
  while (Length(AppDir) > 3) and (AppDir[Length(AppDir)] = '\') do
    Delete(AppDir, Length(AppDir), 1);
  if (Length(AppDir) >= 3) and (AppDir[2] = ':') then
  begin
    Drive := Uppercase(Copy(AppDir, 1, 1));
    RestPath := Copy(AppDir, 4, Length(AppDir) - 3);
    Result := '\\localhost\' + Drive + '$\' + RestPath + '\addin-catalog';
  end
  else
    Result := AppDir + '\addin-catalog';
end;

{ 登记受信任的共享加载项目录；Word/Excel/PowerPoint 据此在“共享文件夹”中看到“AI 助手（本机）” }
procedure RegisterTrustedCatalog();
var
  Key, Url: String;
begin
  Key := GetTrustedCatalogKey();
  Url := GetCatalogUrl();
  RegWriteStringValue(HKCU, Key, 'Id', CatalogGuid);
  RegWriteStringValue(HKCU, Key, 'Url', Url);
  RegWriteDWordValue(HKCU, Key, 'Flags', 1);
end;

{ 升级前停止旧版本服务：用完整路径调用 PowerShell，避免 Setup 进程找不到 powershell.exe }
procedure StopRunningService();
var
  ExecCode: Integer;
  ScriptPath, PowerShell: String;
begin
  ScriptPath := ExpandConstant('{app}\scripts\stop-service.ps1');
  if not FileExists(ScriptPath) then Exit;
  PowerShell := ExpandConstant('{win}\System32\WindowsPowerShell\v1.0\powershell.exe');
  Exec(PowerShell, '-NoProfile -ExecutionPolicy Bypass -File "' + ScriptPath + '"', ExpandConstant('{app}'), SW_HIDE, ewWaitUntilTerminated, ExecCode);
  Sleep(600);
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  Result := '';
  StopRunningService();
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    RegisterTrustedCatalog();
    if not WizardSilent then
    begin
      MsgBox('安装完成！' + #13#10#13#10 +
        '1. 本机服务已启动并加入开机自启（日志：安装目录 logs\server.log）。' + #13#10 +
        '2. 已自动配置 Word / Excel / PowerPoint 的受信任加载项目录，并正在打开安装向导。' + #13#10 +
        '3. 在向导里点「一键自动添加」或按提示手动添加 Word / Excel / PowerPoint 加载项，' + #13#10 +
        '   再按提示添加 Outlook 加载项并填写模型 API Key 即可使用。' + #13#10#13#10 +
        '以后随时可从开始菜单「① 安装向导（把 AI 助手加到 Office）」再次打开向导。', mbInformation, MB_OK);
    end;
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
  begin
    RegDeleteKeyIncludingSubkeys(HKCU, GetTrustedCatalogKey());
  end;
end;
