# D:\desktop 的 bundle 与 update —— 结构与新发现

> 分析时间：2026-11-28
> 分析对象：`D:\desktop\bundle`（客户端安装目录，1439 文件 / 784 MB）与 `D:\desktop\update`（安装包载荷，309 文件 / 1101 MB）
> 方法：目录枚举 + PE 字符串扫描 + 7z/zip 解包 + 源映射(source map)还原 + GBK 文本解析
> 约束：不校验数字签名，仅依版本资源 / 字符串 / 日志 / 结构

---

## 0. 一句话结论

`bundle` 是**已部署运行态**（含真机指纹、真实认证结果、实时日志）；
`update` 是**完整安装源**（含 207 MB 全量安装器、三架构 Electron 运行时、17 万条软件指纹库、1.7 万条硬件库、360 漏洞库与补丁表结构）。
两者合起来 = **一套可离线重建整个 ASM 服务端 + 客户端 的完整物料**，比 VM 快照更完整。

---

## 1. `update\` —— 安装源（309 文件 / 1,101.4 MB）

### 1.1 安装器主体

| 文件 | 大小 | 说明 |
|---|---|---|
| `IsSetup_Full_Agent.exe` | 207,479,896 | 全量安装器（纯 PE，无 NSIS/Inno/7z 标记 → 自研 IsaSetup 封装） |
| `IsSetup_802.1x_Agent.exe` | 149,382,600 | 802.1x 专用安装器 |
| `IsSetup_Agent_Engine.exe` | 5,074,632 | 引擎子安装器 |
| `IsSetup_Agent.exe` | 4,948,136 | 逻辑安装器（MD5 `2741ff824a9a67f5bc86cdee9dea58c4`） |
| `IsSetup_Widget.exe` | 5,001,024 | Widget 组件 |
| `IsaSetup.exe` / `IsaSetupNoSign.exe` / `IsaSetupNoUACNoSign.exe` | 417,240 / 389,632 / 389,632 | 安装器本体 + **无签名 / 无 UAC 变体** |

### 1.2 运行时依赖包

| 文件 | 大小 | 说明 |
|---|---|---|
| `ElecDependFiles.zip` | 90,873,847 | Electron 运行时（x86 默认） |
| `ElecDependFiles_aarch64.zip` | 89,575,432 | Electron ARM64 |
| `ElecDependFiles_x86_64.zip` | 88,809,855 | Electron x64 |
| `QtDependFiles_515.zip` | 76,404,545 | Qt 5.15 运行时 |
| `QtDependFiles.zip` | 67,197,015 | Qt 默认 |
| `QtDependFiles_WebKit.zip` | 39,338,050 | Qt WebKit |
| `wke.dll` | 12,619,856 | **WebKit 内核**（AssUI_WebKit 用） |
| `MSRuntime.zip` / `DependFile.zip` / `Extend.zip` | 1.47 MB / 15.6 KB / 674 KB | 通用运行库 / 依赖清单 / 扩展（WinPcap + IsaSetup） |
| `NPcap.zip` / `Win10Pcap.zip` | 1.57 MB / 894 KB | 抓包驱动 |
| `TapIns.zip` | 322,445 | **tap0901.sys TAP 虚拟网卡**（ZTP proxy/VPN 通道） |

### 1.3 数据与特征库（新增重点）

| 文件 | 大小 | 内容 |
|---|---|---|
| `SoftwareList.dat` | 25,931,318 | **176,635 条软件指纹**，ID 1..176635，`<SoftID>/<SoftName>/<SoftVersion>`；名称留空（由服务端映射） |
| `HardwareList.dat` | 3,800,410 | **17,074 条硬件特征**，含 `HardType` = CPU / Memory / Disk / … |
| `leakcheck1.dat` | 6,689,792 | 漏洞库（加密） |
| `leakcheck2.win{7,8.1,10,11}.dat` / `leakcheck2.winxp.dat` | 9.4–17.6 MB | 分 OS 版本漏洞库 |
| `leakcheck3.dat` | 6,906,645 | 漏洞库 v3 |
| `VirusDataBase.xml` / `VirusDataBaseEx.xml` | 89,682 / 21,598 | 病毒库（加密，与 bundle 内 93,517 版本不同 → 版本已更新） |
| `SecCheckConfig.db` / `UsbKeyId.db` / `IpMac.db` / `AssUIConfig.db` / `Personality_Config.db` | 3 KB / 1.4 KB / 94 B / 85 B / 12 B | 本地配置库 |

### 1.4 组件与工具（值得单独跟）

`AsmFuncView2.exe`(5.5 MB) · `IFRDS_Manager.exe`(4.5 MB) · `IsaDiagToolU.exe`+`IsaDiagCoreU.dll`(4.1 MB+475 KB) · `DownSvrLogs.exe`(916 KB) · `LcRemoteActive.exe`(3.4 MB) · `LcFileManager.exe`(2.4 MB) · `WinVncExecute.exe`+`WinVncExecDll.dll`(1.7 MB+1.9 MB，**VNC 远程协助**) · `tvnviewer.exe`(3.3 MB，TightVNC 查看器) · `AsmRequestRemoteScreen.dll` · `RDCInvoker.dll` · `RemoteAppModuleU.dll` · `UMGR.exe`/`UMGR64.exe` · `lcdebug.exe` · `ViewConfig.exe` · `ProduKey.exe` · `UpLoadFile.exe` · `TemplateSFXFile.exe`(286 KB，SFX 自解压模板) · `hxocxsetup.exe`+`hxsign.ocx`+`newkeycsp.dll`+`zcusbkeyio.dll`+`hxfeitiankey.dll`(**飞天诚信 USB Key / CSP**)

### 1.5 `report.json` / `report.csv`（116 KB / 47 KB）

不是产品文件，是**下载重建清单**：把每个别名映射到规范名 + MD5 + 依赖。
即：有人已经用 `http://10.110.125.20:80/download/<name>` 把整包抓全了。
→ 直接证明 `/download/*` 未授权可读（此前只有理论，现在有全量实证）。

---

## 2. `bundle\update\` —— 更新清单目录

### 2.1 60 字节描述符

每个文件一个同名 `.xml`，内容固定：

```xml
<MSAC>
	<Md5>2741ff824a9a67f5bc86cdee9dea58c4</Md5>
</MSAC>
```

带依赖的会追加 `<DependFile>`，例如 `AssUI_515.exe.xml` 列出 7 个 `AssUI_Main\*_515.dll`。
→ **更新协议 = 清单驱动**：客户端拉 `.xml` 比对本地 MD5，不等则下载。

### 2.2 文件名即服务器拓扑（重要）

```
10.110.125.20_80_http_IsSetup_Agent.exe.xml
10.110.125.20_443_https_IsSetup_Agent.exe.xml
10.110.125.20_8443_https_IsSetup_Agent.exe.xml
10.110.125.20_17441_https_IsSetup_Agent.exe.xml
10.110.125.20_17441_https_1_IsSetup_Agent.exe.xml      ← _1 索引
10.110.125.20_80_http_0_IsSetup_Agent.exe.xml          ← _0 索引
10.110.125.20_fc00-0-0-1011--20_80_http_IsSetup_Agent.exe.xml   ← IPv6
10.110.125.45_80_http_IsSetup_Agent.exe.xml            ← ★ 新服务器 10.110.125.45
_80_http_IsSetup_Agent.exe.xml                         ← 空 IP（本地/相对）
127.0.0.1_IsSetup_Agent.exe.xml
10.110.125.20_IsaHelpLinuxAgent_Kylin_aarch64.deb.xml  ← Linux 麒麟
10.110.125.20_IsaHelpLinuxAgent_Kylin_x86_64.deb.xml
10.110.125.20_IsaHelpLinuxAgent_uos_aarch64.deb.xml    ← Linux UOS
10.110.125.20_IsaHelpLinuxAgent_uos_x86_64.deb.xml
360EPP644723310[10.110.82.229-8080]-W.exe.xml          ← ★ 360 EPP 服务器
Ent_360EPP691416284[10.110.82.229-8080]-W.exe.xml
```

**命名规则**：`<ip>_<port>_<proto>[_<idx>]_<filename>`

**服务器清单（去重）**

| IP | 端口 | 协议 | 角色 |
|---|---|---|---|
| `10.110.125.20` | 80 / 443 / 8443 / 17441 | http / https | 主 ASM 控制器 |
| `10.110.125.45` | 80 | http | **备 ASM 控制器（本次新发现）** |
| `10.110.82.229` | 8080 | http | **360 EPP 企业管理服务器（新）** |
| `fc00:0:0:1011::20` | 80/443/8443/17441 | http/https | 主控制器 IPv6 |
| `127.0.0.1` / 空 | 80 | http | 本地回环 / 相对路径 |

### 2.3 `appupdate.xml` —— Sparkle 更新源（macOS）

```xml
<title>MSUpdate测试</title>
<link>feed://10.110.125.20/download/appupdate.xml</link>
<item>
  <title>5.2.6039.1698.001.011版本上线了</title>
  <enclosure url="http://10.110.125.20/download/asm_mac.dmg"
      sparkle:version="6039.1698.001.011"
      sparkle:dsaSignature="MEYCIQC2IuOBS/k0Z6ipodrjzPN2tht8RiyeVp+NOi+EsRgkMgIhAI5HjVlCKeOiGWkDDTJ/w4fOJIbp5TT2KHmR79EYpMew"
      sparkle:edSignature="cU+LWEdctI2awR6uVcsX0dlKYa0AgrK4SYKO+XtT71yeuB9j8pKwnLxaFpC0VY6J7jewMH+WsMBiHZQea2o1Bw=="
      length="3501636" />
  <automaticUpdate>YES</automaticUpdate>
</item>
```

→ macOS 走 Sparkle，**DSA + Ed25519 双签名**（这是产品里唯一做对的完整性校验）；
Windows 侧只有 MD5 → 形成鲜明对比。

### 2.4 `RuleLib.xml` —— 内嵌 Lua 脚本引擎

```xml
<script Name="GetDateOfNo20" Encode="" Type="Lua">
  function GetDateOfNo20(str) if not str then return "" end return "20"..str end
</script>
<script Name="GetDateOfDMY" Type="Lua"> ... </script>
<script Name="GetDateOftime" Type="Lua"> ... os.date("%Y%m%d", str) ... </script>
<script Name="GetDateOfDWORD_WBB" Type="Lua"> ... </script>
```

→ 检查项可被服务端下发 **Lua 脚本**并在客户端执行。`Encode=""` 表示未加密。
→ 攻击面：Lua 沙箱逃逸 / 服务端脚本注入；也是**绕过检查的天然入口**（改脚本即可让任意项返回 pass）。

### 2.5 `leakcheck1.xml`（2.2 MB 明文）+ `NeedScanUpdateList.xml`（205 KB）

- `leakcheck1.xml`：`<?xml version=1.0 encoding=gbk?><updates><update><msid>360-001</msid>…`
  → **360 漏洞库**（`kbid`、`impact`、`rating`、`recommendation`、`cnurl`/`enurl`、
  `downloads` → `qh.dlservice.microsoft.com`）。
- `NeedScanUpdateList.xml`：`RevisionId / Product / Level / KB / Title / Date`，
  2014 年前后的 Flash Player / Lync 2013 / Adobe AIR 条目。
- `ASMTable_7602.zip`：**补丁库表结构**
  `Tpatch360` `TUpdateBundle` `TUpdateDetail`(3 MB) `TUpdateFile`(1 MB) `TUpdateInclude` `TUpdateProd` `TUpdateProduct` `TUpdateSuperseded`
  `TUpdateFile` 行格式：`序号 补丁ID 下载URL -- 参数 0`，URL 全部指向 `dlleak6.360safe.com/leak/...`。
  → **补丁修复走 360 CDN，不走 ASM 服务器**。

### 2.6 `LinuxVirusDataBase.xml`（12.5 KB 明文）

Linux 侧杀软探测是 **shell 命令模板**：

```xml
<is_install type="findFile"><param>/usr/local/linux_client/bin/main_daemon</param></is_install>
<product_version type="selfCmd">
  <param><cmd>antivirus --version | grep -a -w ScanEngine | awk '{print$3}'</cmd></param>
</product_version>
<virus_database_version type="Json" VerWay="Version">
  <param><file_path>/usr/local/linux_client/etc/antiv.json</file_path>
  <key_value>ANTIV|version</key_value>
</virus_database_version>
```

→ 命令注入面（`selfCmd` 直接执行）；也是伪造 Linux 检查结果的入口。

### 2.7 `Internal_Config.xml` / `config.xml`（模块加载顺序）

```xml
<LoadBeforeNetwork>
  LcfGatwayMacBind.dll → LcfVRVIntegrate.dll → LcfRunTimeCheck.dll → AsmAuthClient.dll
</LoadBeforeNetwork>
<LoadAfterNetwork>
  LcfProbeAgent.dll → LcfProcessWarden.dll → LcfUpdateDot1xModule.dll
</LoadAfterNetwork>
```

`config.xml`（bundle 根，11,603 B 的运行态）把 `LcfHostFirewall.dll` 放在最前且**重复两次**。

---

## 3. `bundle\` —— 运行态（真机数据）

### 3.1 `DeviceInfo.xml` —— 真机指纹（非 VM）

| 字段 | 值 |
|---|---|
| DeviceName | `WORKGROUP\HITEVISION-02`（**希沃交互平板**） |
| OS | Windows 10 Enterprise 64-bit，安装于 2022-12-19 14:36:55 |
| CPU | 11th Gen Intel Core i7-11390H @ 3.40GHz |
| 内存 / 磁盘 | 16384 MB / 500 GB |
| SMBIOS | `D6039FEB-4750-4948-AA45-A417912C8A45` |
| CPUID | `BFEBFBFF000806C2` |
| 真实磁盘序列号 | `KINGSTON OM8P0S3512Q-A0-50026B738227CB7F-1000206900` |
| 网卡 | `AIC88DC USB WiFi` |
| IP / 掩码 / 网关 | `10.128.225.157` / `255.255.252.0` / `10.128.224.1` |
| MAC | `68:8F:C9:63:81:98` |
| IPv6 | `fe80::ac6f:5765:9e91:292` |
| 用户 | 管理员 `Administrator`、`HiteVision`；当前用户 `HiteVision` |
| 开机时间 | 2026-11-24 07:41:22 |
| AgentVersion | `V6.0.6039.3746.LTS02` |

> 与 VM 的 `490496 / 13606006285 / Offline` 完全不同 → 这是**学校现场那台机器**。

### 3.2 `SecurityCheckResult.xml` —— 真实认证快照

```
ServerID   8ec5d6b7-7082-11f0-98c6-08357117bdfe
UserID     48201
Token      e67c2b054bee17e2f1b14178deb099ed
AgentID    78709
SceneID    29      PolicyId 5
AuthType   WebAuth
AuthTime   2026-11-22 20:40:45
UserName   13859903791
CheckResult success   CheckScore 100   IsSafeCheck 1
RemainRepairDays 7
ItemID 68 CheckAntiVirusSoft → 360杀软 10.0.0.7586 / 库 20261112 / IsRuning Yes / 主动防御 Yes
```

→ 与 `SPolicy_SecurityCheckPolicy_39` 的「只查 360」完全吻合，**闭环验证**。

### 3.3 `config.xml` —— 主机防火墙实际配置

```xml
<HostFirewall>
  <IsOpen>0</IsOpen>
  <IsOfflineOpen>0</IsOfflineOpen>
  <CutWay>tcp,udp</CutWay>
  <IsOpenIsolate>0</IsOpenIsolate>
  <SecurityDomain>
    <NewAccessDomains>|0.0.0.0-255.255.255.255#*#IPv4|::-ffff:...#*#IPv6|10.110.82.229-...|10.110.68.93-...|10.110.68.225-...|<约 150 个公网 IP>#*#IPv4|...</NewAccessDomains>
```

- 三个开关全 0 → **主机防火墙从未真正启用**
- 白名单首项 `0.0.0.0-255.255.255.255` → 即便启用也是全放通（配置陷阱）
- 公网 IP 段：`120.39.197.x`、`117.27.148.x`、`123.182.174.x`、`114.230.92.x`、`115.231.29.x`、`61.160.237.x`、`121.32.254.x`、`110.80.150.x`、`42.240.x`、`47.x`（阿里云）、`8.140.32.140`、`104.21.25.196`/`172.67.134.130`（Cloudflare）
  → 学校出口 NAT 池 + 常用业务地址

### 3.4 `isaproxy.log`（423 KB）—— 本地代理链路

```
[IsaProxy] connect: http://127.0.0.1:36666 error: dial tcp 127.0.0.1:36666: i/o timeout
[IsaProxy] Reset Resolver
exec out ! Windows IP 配置 ... 已成功刷新 DNS 解析缓存。
```

→ **isaproxy 是 HTTP 客户端，上游是 `127.0.0.1:36666`**（不是它自己监听）。
失败即 `ipconfig /flushdns`。
→ 36666 的服务端在 `IsaWebSocketServer.dll` / `IsaSvc` 侧；`isaproxy.exe` 只是转发层。
→ 时间跨度 2026-11-23 12:16 → 2026-11-24 07:59，说明 36666 **长期不可用**（服务未起）。

### 3.5 `app_server_list.dat`（728 B）—— 污染实证

```html
<meta http-equiv="refresh" content="0;url=http://10.110.125.20/?index_redirec=1&ascid=11:11:11:11:11:11">
<title>loading...</title>
```

`LcfBusinessServerProtection.dll` 拉 `/download/serverProtect/app_server_list.dat`，
把 **404 重定向页原样写入**。→ 未校验下载写入 + 服务器列表可被投毒。

### 3.6 `EPLiteHelper` 日志

```
EPLiteHelper进程启动  版本信息: V5.0.43 - 2026/11/24
缺少命令参数!(CmdLine="C:\Users\Administrator\AppData\Local\Temp\update_download\EPLiteHelper.exe")
{"Result":"NG","ErrMsg":"缺少命令参数!(...)"}
```

→ 从 `%TEMP%\update_download\` 运行，参数缺失即输出 JSON。
→ `%TEMP%\update_download` 是**攻击者可控目录**（若权限允许），是本地提权/劫持点。

### 3.7 `AsmAssLog.txt`（236 KB，GBK）

关键行（2026-11-23 16:28）：
```
用户点击了注销按钮之后进行网络断开
启动的对话框已经关闭
关闭对话框成功的发送成功
```
→ 注销 = 主动断网，走 `AssUIPluginAuth` → `WebCall_AssUserLogout`。

### 3.8 `Qrc\` —— 前端（含完整 source map）

291 文件 / 25.6 MB。关键：`main.js.map`(6.2 MB) + 各视图 `.map`。
**550 个源文件可完整还原**，已提取到 `ASS_x\asar_extract\`：

| 文件 | 大小 | 价值 |
|---|---|---|
| `agentApi.js` | 12,813 | **60+ 个 `WebCall_*` IPC 方法全表** |
| `proxyApi.js` | 11,825 | Web 侧代理接口 |
| `token.js` | 2,156 | token 存取 |
| `G_VARIABLE.js` | 248 | 全局变量 |
| `securityUtil.js` | 3,019 | 安检前置/结果轮询 |
| `agentListening.js` | 6,629 | 服务端推送监听 |
| `menuUtil.js` / `gateWayUtils.js` | 5,069 / 2,545 | 菜单与网关状态 |

`agentApi.js` 暴露的完整能力（节选）：

```
AssUIPluginBase:        WebCall_GetClientBaseInfo / UpdateAgentInfo / CallOneFunc /
                        IsiGetLangue / IsiSetLangue / AssShellOpen / NetIsolate /
                        GetPolicy / OpenRDC / RefreshDeviceStatus
AssUIPluginAuth:        WebCall_GetNetworkList / SwitchAgentMode / AuthEnd /
                        GetAuthBaseInfo / Dot1xAuth / SetUIContext / GetAllUsbKeyCert /
                        AssUserLogout / IsDomainNoFake / SetDevAccessInfo
AssUIPluginSecurityCheck: GetSecurityCheckPolicy / DoSecurityCheckItem /
                        DoSecurityCheckEnd / GetNeetInstallPatchList / RepairSecCheckItem /
                        GetPersistantSecCheckResult / GetInstalledPatchList /
                        GetPatchRepairDetailInfo / DoRepairPatch / NotifyAssUIExcuteResult
AssUIPluginZTPModule:   SPAToAuthServer(443) / SetLoginRet(37527) /
                        GetGatewayInfos / SwitchToInAndEx / ChangeNetMode / RefreshVPNPolicy
AssUIPluginTools:       RequestRemoteScreen / CheckRemoteCtrlState /
                        GetThirdLinkageMenu / OperateThirdLinkageMenu /
                        CheckSDCClientInstalled / OperateSDCLinkage
UIPlatform_Window:      ToRequestWeb / DebugOut / ShowWnd / SetTitleDimension /
                        TerminateWnd / NormalnizeWnd / MaximizeWnd / MinimizeWnd / HideWnd
MsacFileApi.dll:        GetDir / ReadStrFromFile / GetFileList / DeleteOneFile / SaveStrToFile
```

→ **任意文件读写**：`SaveStrToFile` 的 `RequestParam` 是 `路径|内容`，
路径由 `GetDir('ASM')` 拼接，但 `ReadStrFromFile`/`DeleteOneFile` 直接吃绝对路径。
→ 这是「客户端本地文件操作原语」，配合 `WebCall_AssShellOpen(File, Params, ResType)` 即为命令执行原语。

### 3.9 其他

- `skin\` 25 个 DuiLib 布局：`AuthAndCheck.xml`(34 KB)、`IsaMainMenu.xml`、`Uninstall.xml`、`BreakNetworkWnd.xml`、`NetIsolateWnd.xml`、`TwoFactorAuth.xml`、`RequestRemoteScreenWnd.xml`、`AutoUninstallPrompt.xml` …
- `AsmHtmlDlg\` = CEF 内嵌浏览器（`libcef.dll` 48.9 MB、`AsmHtmlDlgOld.exe`）
- `AssGrayUpdate\` / `Qrc_New\` / `dumpbak\` / `P2PCache\` 全空
- `bundle\Logs\*.7z` 19 个归档（2025-12-15 → 2026-11-23，每个 1.0–1.25 MB）

---

## 4. `AdAutoAuth.zip` —— AD 域自动认证组件

```
AdLogin.exe      216,656
AdLogoff.exe     216,656
AdLogin.ini           32   →  [Config] AsmIp=192.168.50.254
AsmFunctionMgr.dll 142,928
IsaManage.dll      413,264
MsacActivex.dll    175,696
MsacAssLog.dll     118,352
MsacCheckDomain.dll 130,640
MsacCommon.dll     208,464
```

→ 装机目录里没有该组件（`bundle\` 无 AdLogin.exe），属**可选组件**。
→ `AsmIp=192.168.50.254` 是**出厂默认 ASM 地址**（又一个新 IP）。
→ 认证前先校验域成员身份（`MsacCheckDomain.dll`），配合 `WebCall_IsDomainNoFake`（AD 域防伪造）。

---

## 5. 本次新增的「面」

| # | 新发现 | 意义 |
|---|---|---|
| 1 | `10.110.125.45` 备用控制器 | 主控制器故障时的第二入口，可对比策略差异 |
| 2 | `10.110.82.229:8080` 360 EPP | 杀软由 360 企业版管控；`Ent_360EPP*.exe` 是推送包 |
| 3 | `192.168.50.254`（AdLogin.ini） | 出厂默认服务器 |
| 4 | 更新清单命名规则 `<ip>_<port>_<proto>[_idx]_<file>` | 可直接伪造任意服务器的更新源 |
| 5 | Windows 侧仅 MD5 校验；macOS 侧 DSA+Ed25519 | 完整性缺口明确 |
| 6 | `RuleLib.xml` Lua 引擎 | 服务端可下发脚本；改脚本即绕过任意检查 |
| 7 | `LinuxVirusDataBase.xml` `selfCmd` | Linux 侧命令执行面 |
| 8 | `SoftwareList.dat` 176,635 条 / `HardwareList.dat` 17,074 条 | 资产与软件管控指纹库（可离线重建） |
| 9 | `TUpdateFile` → `dlleak6.360safe.com` | 补丁修复依赖 360 CDN |
| 10 | `tap0901.sys` TAP 虚拟网卡 | ZTP proxy/VPN 通道实现 |
| 11 | 前端 550 源文件 + `agentApi.js` 60+ IPC | 完整客户端控制面已还原 |
| 12 | `MsacFileApi.dll` 任意路径读写 + `AssShellOpen` | 本地文件/命令原语 |
| 13 | `%TEMP%\update_download\` 执行链 | 本地劫持点 |
| 14 | `isaproxy → 127.0.0.1:36666`，失败 flushdns | 36666 服务端定位 + 断网副作用 |
| 15 | `app_server_list.dat` = 404 页 | 服务器列表投毒实证 |
| 16 | `DeviceInfo.xml` 真机指纹（希沃） | 与 VM 样本互补，可做双环境对照 |
| 17 | `SecurityCheckResult.xml` 真实成功快照 | 认证状态机 Golden Sample |
| 18 | `HostFirewall` 三开关全 0 + 全段放通 | 主机防火墙从未生效 |

---

## 6. 与既有结论的关系

- **不推翻**：36600/36610/36611 端口、SPA 37527、RSA-1024 服务端公钥、通用卸载码、AV 检测三层、四重看门狗 —— 均未被本次数据否证。
- **补强**：
  - 「只查 360」由 `SecurityCheckResult.xml` 的 ItemID 68 实测结果闭环确认。
  - 「`/download/*` 未校验」由 `report.json` 全量抓取 + `app_server_list.dat` 404 污染双重实证。
  - 「ZTP 端口」由 `agentApi.js` 注释 `敲端口-443` / `敲端口-37527` 直接确认。
- **新增**：备用服务器、360 EPP、Lua 引擎、Linux selfCmd、软件/硬件指纹库、tap0901、AD 组件默认 IP。

---

## 7. 下一步（按性价比排序）

| 优先级 | 任务 | 产出 | 耗时 |
|---|---|---|---|
| **P0** | 用 `bundle\7z.exe` 解 `Logs\*.7z`（19 个）并按时间排序比对 `config.xml` / `SecurityCheckPolicy` / `app_server_list.dat` 变更 | 《策略变更时间线.md》 | 40 min |
| **P0** | 还原 `proxyApi.js` + `token.js` + `G_VARIABLE.js` 全量前端源码（550 文件）出索引 | `asar_extract\SRC_INDEX.md` | 30 min |
| **P1** | 用 `report.json` 直接驱动 `fake_asm_server.py` 的 `/download/*` 全量 200 响应（含正确 MD5） | 假服务器可过更新校验 | 45 min |
| **P1** | 逆向 `RuleLib.xml` Lua 执行宿主（`MsacCustomCheck.dll` / `IsaManage.dll`）定位 `luaL_loadbuffer` | Lua 绕过 PoC | 1.5 h |
| **P1** | 解 `leakcheck*.dat` 加密（与 `VirusDataBase.xml` 同一算法，密钥在 `MsacCheckPatchNew.dll`） | 明文漏洞库 | 2 h |
| **P2** | `IsSetup_Full_Agent.exe` 内部结构测绘（自研 SFX）→ 提取 `IsdTdi.sys` 等驱动 | 驱动样本补全 | 1 h |
| **P2** | `AdLogin.exe` 逆向（域自动登录 + `AsmIp` 使用方式） | AD 组件分析 | 1 h |
| **P2** | `360EPP` 推送链分析（`Ent_360EPP*.exe` 参数 + `10.110.82.229:8080` 协议） | AV 部署链 | 1 h |
| **P3** | 真机指纹 vs VM 指纹差异表（双环境对照） | 反虚拟机/反沙箱检测点 | 40 min |