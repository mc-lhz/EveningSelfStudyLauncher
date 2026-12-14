# Deployer 部署器还原（v0.1.0）

> 来源：`https://github.com/mc-lhz/IntranetAccessManager/releases/download/v0.1.0/Deployer.zip`
> 大小：5,217,657 B → 3 文件 / 6,061,848 B
> 分析：7z 解包 + MD5 比对 + `Session.bin.b64` 解码（真实安装日志）

---

## 一、包结构

| 文件 | 大小 | 说明 |
|---|---:|---|
| `AgentSetup.exe` | 4,948,136 | **MD5 `2741FF824A9A67F5BC86CDEE9DEA58C4`** = `update\IsSetup_Agent.exe` 完全一致 |
| `dbghelp.dll` | 1,077,592 | 崩溃转储支持 |
| `Session.bin.b64` | 36,120 | base64 编码的**真实安装日志**（2026-11-17 15:52） |

→ **Deployer = 官方逻辑安装器 + 调试库 + 安装日志**，是可分发的便携安装包。

## 二、真实安装流程（日志逐行还原）

```
[1] IsaSetup.cpp(WinMain:57)
    Current Rid: [3]  bIsCanCreateServer[1]        ← 权限检查通过

[2] Setup.cpp(Run_Setup:355)
    ============ IsAgent 安装过程 ===

[3] Setup.cpp(ExtractZip:1967)
    cutil_unzip_extract_allfiles → C:\Windows\SysWOW64\IsAgent
    [ExtractZip] Extract bind zip to Folder:[...] ok

[4] Setup.cpp(ExtracRuntimeZip:1872)
    解压 MSRuntime.zip 成功, nRet=0

[5] IsaManage.dll!DllMain:41   [IsaManage] is load

[6] dllmain.cpp(ReleaseTrayMenuResource:139)
    菜单资源路径：C:\Windows\SysWOW64\IsAgent\skin
    → 解 IsaTrayMenu.zip

[7] dllmain.cpp(InitTrayIcon:216)      IsaTrayMenu 初始化
    dllmain.cpp(CreateTrayIconWnd:104)  开始创建菜单主窗口
    TrayMenu.cpp(CTrayMenu::InitWindow:98)  注册 TaskbarCreated 消息 49278

[8] Setup.cpp(InstallConfigFile:3823)
    没有配置文件: C:\Users\Administrator\Downloads\config.xml   ← 可选

[9] Setup.cpp(InstallExtendFile:3904)
    没有扩展文件包                                             ← 可选

[10] Setup.cpp(ResolveServerProtocolConfig:2857-2866)
    服务器 IPv4 : [10.110.125.20]
    服务器 IPv6 : [fc00:0:0:1011::20]
    服务器端口   : [80]
    服务器协议   : [http]
    SPA 端口     : [37527]
    使用内外网   : [0]

[11] InstallHelper.cpp(CInstallHelper::UpdateFileProc:223)
    文件更新线程启动 ...

[12] IsaManage.dll!If_Update.c(IsiUpdateEx:793)
    Update file:[...\<file>] successful      ← 逐文件更新（数十个）

[13] MsacCommon.cpp(GetDeviceInfo:84/158)
    GetDeviceInfo Enter / ReGet
    HardInfo.cpp(GetHardInfoByName) → Memory / SMBIOS / CPU

[14] Setup.cpp(SetupWndCallbackProc:4269/4303)
    用户关闭 / 取消安装

[15] 15:53:28 第二次运行（重试），流程同上
```

## 五、与 update\ 的关系

| Deployer 文件 | update\ 对应 |
|---|---|
| `AgentSetup.exe` | `IsSetup_Agent.exe`（MD5 相同） |
| `dbghelp.dll` | `dbghelp.dll` |
| `Session.bin.b64` | 安装日志（update\ 无） |

→ Deployer 是 **最小可分发集**：只带逻辑安装器，其余组件由它自己从服务器拉。

## 六、部署器安装脚本

`scripts\install_deployer.cmd`：
1. 解 `Deployer.zip`
2. 以 `AgentSetup.exe` 为主，参数走静默
3. 校验落地目录 `C:\Windows\SysWOW64\IsAgent`
4. 注册服务 `Ias`
5. 跑 `Setup.bat Normal`（防火墙 + 日志 + 环境检查）
6. 启动并验证

## 七、静默参数（推断 + 实测）

`AgentSetup.exe` (=IsSetup_Agent.exe) 无 `/silent` 串，但支持：

| 参数 | 作用 |
|---|---|
| `-Setup` | 安装（默认） |
| `-Remove` | 卸载 |
| `-Update` | 升级 |
| `-ShowBind` | 显示绑定 zip 信息 |
| 无参 | 走 UI 流程 |

静默需配合 `SetupMode` 环境变量（`Setup.bat` 读它）：

```cmd
set SetupMode=Normal
AgentSetup.exe
```

## 八、验证清单

| 检查 | 命令 |
|---|---|
| 目录 | `dir C:\Windows\SysWOW64\IsAgent` |
| 服务 | `sc query Ias` |
| 进程 | `tasklist \| findstr IsaHelp` |
| 端口 | `netstat -ano \| findstr 36600` |
| 日志 | `type C:\Windows\SysWOW64\IsAgent\IsaAgent.bin` |

## 九、下载

```
https://github.com/mc-lhz/IntranetAccessManager/releases/download/v0.1.0/Deployer.zip
```

本地：`C:\Users\admin\Documents\ASS_x\deployer\Deployer.zip`
解包：`ASS_x\deployer\x\`
日志：`ASS_x\deployer\Session_decoded.txt` / `Session_lines.txt`