# IsaAgent 日志全量分析（20 份 / 760 MB / 2024-06 → 2026-11）

> 分析时间：2026-11-28
> 素材：`D:\desktop\bundle\Logs\*.7z`（19 份）+ `D:\desktop\bundle\IsaAgent.bin`（实时）
> 解压：`bundle\7z.exe`（7-Zip 9.30 alpha）
> 输出目录：`ASS_x\vm\desktop_logs\<时间戳>\IsaAgent.bin.bak`

---

## 0. 先纠正一个误判

`bundle\Logs\*.7z` **不是日志归档**，里面每份只有一个文件 `IsaAgent.bin.bak`。
而 `IsaAgent.bin` / `IsaAgent.bin.bak` **不是二进制，是纯文本运行日志**（GBK）。

日志行格式：

```
级别 时间戳 pid(tid) [模块] 源文件(函数:行号) 消息
DBG 2026-11-23 09:39:10.408 5828(10056) [ConnOut.dll] ConnOut.cpp(ControlPacketFilter:863) stop ping firewall failed
```

四级：`DBG`(126.9 万) / `TRA`(32.6 万) / `MON`(28.0 万) / `ERR`(22.9 万)，共 **210 万行**。
时间跨度 **2024-06-22 12:30:51 → 2026-11-24 12:01:18**（约 890 天）。

> 价值：日志带**精确源文件+行号**，可直接与 IDA 反编译结果交叉定位；
> `MON` 级打印**完整 XML 报文**，等于 36600 协议的明文全量录屏。

---

## 1. 规模

| 快照 | 行数 | ERR | 首条 | 末条 |
|---|---:|---:|---|---|
| 2025-12-15 22-05-56 | 456,907 | 6,883 | 2025-08-12 14:44:03 | 2025-12-15 16:36:32 |
| 2025-12-24 13-56-54 | 464,916 | 8,511 | 2025-12-15 16:36:32 | 2025-12-24 11:52:46 |
| 2026-01-06 19-25-45 | 464,398 | 7,488 | 2025-12-24 11:53:11 | 2026-01-06 19:25:02 |
| 2026-01-16 15-45-38 | 474,131 | 10,315 | 2026-01-06 19:25:14 | 2026-01-16 15:44:18 |
| 2026-01-27 14-37-46 | 481,252 | 8,601 | 2026-01-16 15:44:18 | 2026-01-27 14:30:24 |
| 2026-09-03 07-56-38 | 472,606 | 8,237 | 2026-01-27 14:30:24 | 2026-09-03 07:55:14 |
| 2026-09-09 21-45-16 | 484,196 | 15,163 | 2026-09-03 07:55:14 | 2026-09-09 21:27:19 |
| 2026-09-17 21-57-30 | 515,442 | 9,639 | 2026-09-09 21:27:30 | 2026-09-17 21:56:04 |
| 2026-09-24 09-59-05 | 484,767 | 7,379 | 2026-09-17 21:56:04 | 2026-09-24 09:59:03 |
| 2026-10-08 14-46-01 | 460,743 | 11,100 | 2026-09-24 09:59:03 | 2026-10-08 14:44:39 |
| 2026-10-15 14-44-27 | 471,291 | 19,004 | 2026-10-08 14:44:39 | 2026-10-15 14:24:58 |
| 2026-10-23 12-29-09 | 443,299 | **32,572** | 2026-10-15 14:24:59 | 2026-10-23 12:10:06 |
| 2026-10-28 11-50-11 | 486,571 | 7,851 | 2026-10-23 12:10:06 | 2026-10-28 11:48:43 |
| 2026-11-02 22-32-59 | 437,841 | 6,217 | 2026-10-28 11:48:43 | 2026-11-02 22:19:29 |
| 2026-11-06 15-49-23 | 463,768 | 6,915 | 2026-11-02 22:19:29 | 2026-11-06 15:48:31 |
| 2026-11-11 21-59-59 | 508,312 | 8,294 | 2026-11-06 15:48:31 | 2026-11-11 21:58:34 |
| 2026-11-16 14-53-43 | 507,983 | 7,867 | 2026-11-11 21:58:38 | 2026-11-16 14:52:36 |
| 2026-11-19 12-49-35 | 422,221 | **30,822** | 2026-11-16 14:52:36 | 2026-11-19 12:42:18 |
| 2026-11-23 09-40-34 | 473,283 | 6,326 | 2026-11-19 12:42:19 | 2026-11-23 09:39:10 |
| **LIVE** `IsaAgent.bin` | 160,264 | 9,989 | 2026-11-23 09:39:10 | 2026-11-24 12:01:18 |

两个 ERR 尖峰：**2026-10-23（32,572）**、**2026-11-19（30,822）** → 需要单独看这两天的上下文。

---

## 2. 模块分布（35 个）

| 调用次数 | 模块 |
|---:|---|
| 677,053 | `IsaManage.dll` |
| 435,338 | `ZtpModuleFunc.dll` |
| 369,056 | `IsaHelp.exe` |
| 205,318 | `LcfTerminalVist.dll` |
| 60,222 | `IsaSvcProtectServer.exe` |
| 59,304 | `LcfDebugHelp.dll` |
| 43,799 | `AsmDot1xClient.dll` |
| 39,696 | `IsaDriver.dll` |
| 32,231 | `LcfAssetMangage.dll` |
| 26,102 | `LcfCriticalResourceProtect.dll` |
| 25,949 | `LcfAssistant.dll` |
| 22,639 | `ThirdLinkageModule.dll` |
| 22,453 | `ConnOut.dll` |
| 17,229 | `UAM.dll` |
| 15,704 | `LcfBusinessServerProtection.dll` |
| 13,011 | `LcfHostFirewall.dll` |
| 6,010 | `SecurityProtection.dll` |
| 4,733 | `LcfSoftAccessControlGateway.dll` |
| 4,683 | `LcfRunTimeCheck.dll` |
| 3,155 | `AsmAuthClient.dll` |
| 2,806 | `LcfProcessWarden.dll` |
| 2,525 | `MsacCheckWiFi.dll` |
| 2,402 | `LcfFirewallPolicy.dll` |
| 1,956 | `LcfProbeAgent.dll` |
| 1,953 | `LcfPersistentSecurityCheck.dll` |
| 1,894 | `LcfSoftMsgDistribute.dll` |
| 1,836 | `LcfGrayUpdate.dll` |
| 1,619 | `LcfRemoteTerminal.dll` |
| 1,320 | `LcfUpdateDot1xModule.dll` |
| 1,018 | `MsacFileApi.dll` |
| 968 | `LcfGatwayMacBind.dll` |
| 527 | `LcfP2PSeedTask.exe` |
| 39 / 24 / 5 | `AsmAnalyzeTool.exe` / `AsmUnzip.exe` / `IsaSetup.exe` |

> `LcfDebugHelp.dll` 59,304 次 → 调试日志组件是常驻开启的（生产环境带调试日志 = 信息泄露）。

---

## 3. 协议动词全表（TradeCode，40 个）

| 次数 | TradeCode | 方向 |
|---:|---|---|
| 201,034 | `HeartTest` | 心跳 |
| 7,123 | `GetServerState` | 服务器状态 |
| 6,777 | `GetHostFirewallPolicy` | 取主机防火墙策略 |
| 2,745 | `GetAgentPolicyList` | 取策略列表 |
| 1,985 | `ReportTracertRouteInfo` | 上报路由追踪 |
| 1,438 | `UpdateAgentInfo` | 上报设备信息 |
| 1,081 | `GetAgentOption` | 取客户端选项 |
| 943 | `GetDeviceStateOfNet` | 取网络设备状态 |
| 883 | `GetWebProtocolConfig` | 取 Web 协议配置 |
| 878 | `GetDeviceProperty` | 取设备属性 |
| 677 | `GetIdentityAuthPolicy` | 取身份认证策略 |
| 551 | `GetAgentAuditOutTime` | 取审核超时 |
| 490 | `GetUsbInfo` | 取 USB 信息 |
| 292 | `ReportHardware` | 上报硬件 |
| 150 | `RoleChanged` | 角色变更 |
| 92 | `GetPolicyItem` | 取单条策略 |
| 89 | `SvrMsgToAss` | 服务器→UI 消息 |
| 80 | `ReportSoftInstalled` | 上报已装软件 |
| 63 | `SvrNoticeToAgent` | 服务器通知 |
| 32 | `GetSecurityCheckPolicy` | 取安检策略 |
| 30 | `ReportCheckResult` | 上报安检结果 |
| 25 | `ControlInstallSetting` | 控制安装设置 |
| 17 | `ComputerWakeup` | 计算机唤醒 |
| 16 | `GetSecurityCheckItem` | 取安检项 |
| 79 | `SvrReqstAgt` | 服务器请求 |
| 32 | `CslReqstAgt` | CSL 请求 |

**信封 Type 全表**：
`AgtReqstSvr` / `SvrReplyAgt` / `AgtReplyAui` / `AuiReqstAgt` / `AgtReqstAui` /
`AgtReplySys` / `SysReqstAgt` / `WebReqstAgt` / `AgtReplyWeb` / `SvrReqstAgt` /
`AgtReplySvr` / `CslReqstAgt` / `AgtReplyCsl` / `_IsaCtrlCmd`

**驱动控制通道（出现在 Type 位）**：
`[BreakNetworkCtrl]` 3,867 · `[ConnOutCtrl]` 2,237 · `[UsbException]` 1,711 ·
`[DhcpGuard]` 992 · `[DnsGuardCtrl]` 980 · `[UsbCtrl]` 725 · `[TerminalExchangeVisitCtrl]` 356 ·
`[UsbClassReg]` 352 · `[guestCode]` 3

→ 与 `IsdTdi.sys` 的 11 个 IOCTL / 5 个模块**完全对应**（BreakNetwork / ConnOut / DhcpGuard / DnsGuard / TerminalExchangeVisit）。

---

## 4. 源码结构索引（982 个位置，可校准 IDA）

完整表见 [SRC_INDEX_日志反推.md](SRC_INDEX_日志反推.md)。Top 源文件：

| 调用次数 | 源文件 |
|---:|---|
| 428,425 | `dllmain.cpp`（ZtpModuleFunc.dll） |
| 318,394 | `IsaNetwork.c` |
| 205,318 | `LcfTerminalVist.cpp` |
| 140,497 | `If_WebCall.c` |
| 78,090 | `MsacCommon.cpp` |
| 56,642 | `IsaSvcProtectServer.cpp` |
| 51,537 | `MoniterNetworkState.cpp` |
| 50,896 | `If_PolicyMgr.c` |
| 50,727 | `IsaFuncLoad.c` |
| 49,868 | `If_Tray.c` |
| 40,260 | `HardInfo.cpp` |
| 37,749 | `MsacAssAutoCheck.cpp` |
| 28,939 | `f:\git\cutil-win\src\cutil_network.c` |
| 28,762 | `IsaDriver.c` |
| 28,387 | `ToolFuns.cpp` |
| 25,837 | `MsacAssRuntimeCheck.cpp` |
| 25,672 | `.\UsbEnum.cpp` |
| 25,516 | `SoftwareAssets.cpp` |
| 25,157 | `SystemWork.cpp` |
| 23,017 | `AsmAssLoader.cpp` |
| 21,026 | `UserWork.cpp` |
| 20,829 | `ConnOut.cpp` |
| 19,274 | `g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\cutil_network.c` |
| 19,080 | `InsPcapAndLoadDot1x.cpp` |
| 17,558 | `f:\git\cutil-win\src\cutil_socket.c` |
| 17,482 | `UploadFile.cpp` |
| 17,432 | `Update.cpp` |
| 14,733 | `.\SystemMode.cpp` |
| 11,326 | `HostFirewall.cpp` |
| 10,871 | `ZtpSPAFunc.cpp` |

**泄露的构建机路径**（3 套）：
- `f:\git\cutil-win\src\*.c`
- `g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\*.c`
- `f:\git\ASM-Client\windows_driver\IsdTdi\Driver\bin\chk\IsdTdi.pdb`（此前已知）

**关键函数（可直接去 IDA 定位）**：

| 函数 | 作用 |
|---|---|
| `IsaNetwork.c(SendSvrPacket:711)` | 发服务器包 |
| `IsaNetwork.c(PacketDispatch:1089)` | 收包分发 |
| `IsaNetwork.c(StartSvrConnect:353)` | 取默认连接地址 |
| `IsaNetwork.c(ConnectSvrAndRedir:399)` | 连接+重定向 |
| `IsaNetwork.c(HeartTestThread:1524/1530)` | 心跳 |
| `IsaNetwork.c(TalkToReply:959)` / `WaitForReply:897` | 请求-应答匹配 |
| `IsaNetwork.c(WebReqstAgtThread:1191)` | Web 调用线程 |
| `If_WebCall.c(IsiWebCall:659/770)` | IPC 总入口 |
| `If_WebCall.c(CallOneModuleFunc:149)` | 模块函数调用 |
| `If_Packet.c(IsiSendEx:68)` | 发包（离线拦截） |
| `IsaDriver.c(SetDriverPolicy:228/256)` | 驱动策略下发 |
| `IsaDriver.c(UnNeedDriver:125)` / `UnNeed_IsdTdi:540` | 驱动卸载 |
| `ZtpLoginRetFunc.cpp(SetLoginRet::lambda:257)` | 登录回传 |
| `dllmain.cpp(GetAdaptersAddr:325)` | 网卡地址枚举 |
| `dllmain.cpp(DealAdapterAddrChangeEvent:370/375/426/449/477)` | 网卡变化 |
| `cutil_network_AsmUdpRequest_IPv4:594` / `_IPv6:673` | UDP 探测（36533） |
| `cutil_socket_connect_timeout_IPv4Ex:484` | TCP 连接超时 |
| `cutil_download_gmssl_CurlDownloadFileEx:1740/1762/1812` | **国密下载通道** |
| `cutil_download_CurlDownloadEx:1729` / `HttpDownloadEx:452/482/501` | 普通下载 |
| `IsaSvcProtectServer.cpp(IsAssignServiceInstalled:553)` | 服务存在性检查 |
| `IsaSvcProtectServer.cpp(ProtectWorkThread:432)` | 守护线程 |
| `AutoRepair.c(ThreadAutoRepair:187)` | 自动修复 |
| `MsacAssAutoCheck.cpp(WorkingThread:1326/1419/1557)` | 自动认证主循环 |
| `MsacAssAutoAuthCheckStateMachine.cpp(::Run:201)` | 认证状态机 |
| `MsacAssIdentityAuth.cpp(CheckIsCanAutoAuthAndCheck:2776/2822)` | 是否可自动认证 |
| `MsacCommon.cpp(GetHardwareID:415)` | 硬件 ID（读 `C:\Windows\system32\ID.txt`） |
| `ToolFuns.cpp(GetClientIpAddrFromSocket:1694)` / `IsConnectServerOkEx:1333` | IP/连通性 |
| `PcapCapturePacket.cpp(MonitorVistingServerIpTimeOutThread:460)` | 服务器 IP 超时监控 |
| `UpdateSecurityProtectPolicy.cpp(UpdateServerIpListThread:72)` | 服务器列表更新 |

---

## 5. 网络拓扑（日志实证）

### 5.1 服务器

| IP | 角色 | 证据 |
|---|---|---|
| **`10.110.125.20`** | 主 ASM 控制器 | `Get Server Default Connect Address: [10.110.125.20:37527]` |
| `fc00:0:0:1011::20` | 主控制器 IPv6 | `IcmpSendEcho:[fc00:0:0:1011::20]` |
| `10.110.82.229` | 360 EPP | 40,806 次 |
| `10.110.68.93` | 业务地址 | 37,908 次 |

### 5.2 端口

| 端口 | 次数 | 用途 |
|---|---:|---|
| **37527** | 195 | **主连接端口**（`StartSvrConnect` → `ConnectSvrAndRedir successful`）；SPA 请求体 `<Request><IP>…</IP><Port>37527</Port></Request>` |
| **36533** | 46,143 | UDP 探测（`cutil_network_AsmUdpRequest_IPv4/6`） |
| **80** | 33,587 | HTTP 下载 / Web 认证 |

### 5.3 客户端自身 IP（历史）

| 时期 | IP | 网卡 |
|---|---|---|
| 2024-06 → 2025-08 | `10.110.138.5`（MAC `A4:17:91:2C:8A:45`） | Realtek PCIe GbE |
| 同期第二网卡 | `192.168.5.10` | — |
| 2026-10-25 前后 | `10.128.224.18` | — |
| 2026-11-19 前后 | `10.128.224.130` | — |
| 2026-11-24 | `10.128.225.157` | AIC88DC USB WiFi（希沃） |

> 之前把 `10.110.138.5` / `192.168.5.10` 当服务器是**误读**——它们是客户端自己的网卡地址。

### 5.4 客户端拉取的服务器文件（56 个）

`getip.php`(25,065) · `IsaAutoRepair.exe.xml`(2,041) · `serverProtect/app_server_list.dat`(854) ·
`IsaManage.dll` · `MsacFileApi.dll` · `AssGrayUpdates/Config.xml` · `dot1xclient/baseconfig.xml` ·
`PreAuthCheckNonsupportConfig.xml` · `SoftwareList.dat.xml` · `HardwareList.dat.xml` ·
`update.zip.xml` · `UAMSpecialConfig.xml` · `Personality_Config.db.xml` ·
`MsacCheckSoftInfo.dll` · `MsacCheckAntiVirusSoft.dll` · `MsacAssRuntimeCheck.dll` · `MsacAssAutoCheck.dll` ·
`LcRemoteActive.exe`

→ 这份清单 = **假服务器必须实现的最小文件集**。

---

## 6. 驱动生命周期（IsdTdi 真相）

```
TRA IsaDriver.c(UnNeedDriver:125)      [IsaDriver] UnNeedDriver [IsdTdi] Policy:[BreakNetwork]
TRA IsaDriver.c(SetDriverPolicy:228)   [IsaDriver] SetDriverPolicy [IsdTdi] Type:[BreakNetworkCtrl] is Modify
TRA IsaDriver.c(UnNeed_IsdTdi:540)     [IsaDriver] Uninstall IsdTdi successful
```

- `IsdTdi` = **断网驱动**，仅在 `BreakNetwork` 策略需要时加载
- 策略不需要时**主动卸载**（`Uninstall IsdTdi successful`）
- `IsdUsb` 6,507 次：`SetDriverPolicy [IsdUsb] Type:[UsbException] is Modify` → USB 管控驱动常驻
- `npf.sys` → `C:\Windows\system32\drivers\npf.sys`（WinPcap）

→ 解释了为什么 VM 与宿主机都查不到 `IsdTdi`：**它是按需装卸的**，不是漏装。

---

## 7. 国密下载通道（新）

```
cutil_download_gmssl_CurlDownloadFileEx:1740  Url: ... Exec failed, gmssl:[0] CurleCode=...
cutil_download_gmssl_CurlDownloadFileEx:1762  Response Code：416  gmssl:[0], Local cache file size equal to server.
cutil_download_gmssl_CurlDownloadFileEx:1812  rename:[...LcRemoteActive.exe.tmp.bak] to [...tmp] failed, error:[13]
```

→ 存在 **GM/TLS（国密）下载通道**，`gmssl:[0]` 为状态位；带 `.tmp.bak` 断点续传与 416 处理。
→ 与 `ZtpSchannelU.dll` / `newkeycsp.dll` / `zcusbkeyio.dll` 配套。

---

## 8. 认证状态机（日志还原）

```
AsmAuthClient.cpp(LoadAssAuthClient:83)        小助手网络认证关闭，上次未打开 AssUI
MsacAssAutoCheck.cpp(Start:1369)               强制启动 AssUI 自动认证
MsacAssAutoCheck.cpp(AutoAuthAndCheckThread:5798/5807/5829)  新线程 / SessionID / 开始自动认证
MsacAssIdentityAuth.cpp(CheckIsCanAutoAuthAndCheck:2776)      LastAuthType:[User] AllowAuthType:[User|Guest]
MsacAssIdentityAuth.cpp(CheckIsCanAutoAuthAndCheck:2822)      用户没有选择自动认证
MsacAssAutoAuthCheckStateMachine.cpp(::Run:201)               自动认证检查状态机
  └ AssAutoAuthCheckState_EnvironmentCheck::Handle:512        环境检查
  └ AssAutoAuthCheckState_AuthCheck::Handle:589               认证检查
  └ AssAutoAuthCheckState_UnAuthCheck::OutEvent:369           系统内切换 → 未认证
MsacAssPolicyManager.cpp(UpdateIdentityAuthPolicyThread:886)  需要重新获取认证
AuthControl.cpp(CAuthControl::NetCardSwitchMoniterThread:1134/1139)  网卡变动通知
ZtpLoginRetFunc.cpp(SetLoginRet::lambda:257)  认证完成通知-nLoginRet:1, bNeedSPA:0, bUseOpenVPN:0, bIsZtpUser:0
                                               认证完成通知-nLoginRet:0, bNeedSPA:1, bUseOpenVPN:0, bIsZtpUser:0
LcfCriticalResourceProtect.cpp(SystemWork:294) enumFireWallOp:-1, nNextAuthTime:300
```

→ `nLoginRet` / `bNeedSPA` 是认证结果的**两个关键布尔**，可伪造。
→ `AuthTime:300` 认证超时 300 秒。

---

## 9. 场景与身份

| 项 | 值 |
|---|---|
| `SceneID` | **29**（211,663 次，主场景）· **39**（2,075 次，2026-10-08 起）· 1（1 次） |
| `PolicyId` | **5**（26 次）· 7（1 次） |
| `AgentID` | **78709**（232,839 次） |
| 认证用户（base64） | `MTM2MjU5NDgxMzk:`=136259481339 · `MTU5ODA4ODIyNTc:`=159808822157 · `MTM4NTk5MDM3OTE:`=13859903791 · `MTM4NTAwNTQzMDc:`=138500543077 · `R3Vlc3RfMTg5Mzk3`=Guest_189397 |

→ 日志里出现 **5 个不同账号**（4 手机号 + 1 Guest），说明这台设备被多人使用/测试过。

---

## 10. 错误聚类（189 个错误点，Top 20）

| 次数 | 位置 | 含义 |
|---:|---|---|
| 51,164 | `IsaSvcProtectServer.cpp(IsAssignServiceInstalled:553)` | `OpenService:[IsaSvc_Exe] failed, error:[2]` — 服务不存在 |
| 13,566 | `cutil_socket.c(cutil_socket_connect_timeout_IPv4Ex:484)` | `socket select error:[0], ServerIp:[10.110.125.20] Port:[80]` |
| 10,700 | `ThirdLinkageModule.dll(UserWork.cpp:88)` | 第三方联动收超时 `error[2]` |
| 10,571 | `ConnOut.cpp(NetworkConnDetection:2759)` | 没有外网连接探测 |
| 9,669 | `MsacAssAutoCheck.cpp(WorkingThread:1557)` | 心跳发送失败 |
| 9,646 / 9,628 | `cutil_network.c(AsmUdpRequest_IPv6:673 / IPv4:594)` | UDP ping `Port:[36533]` failed |
| 6,116 | `PcapCapturePacket.cpp:460` | 当前未访问任何服务器 |
| 5,552 | `UpdateSecurityProtectPolicy.cpp:72` | 服务器没有指定或备份列表信息 |
| 5,261 | `IsaNetwork.c(HeartTestThread:1524)` | 心跳包发送失败 |
| 4,990 | `If_Packet.c(IsiSendEx:68)` | `TradeCode:[GetPolicyItem] error, it's Offline now` |
| 4,497 | `If_DASC_Detect.cpp(ThreadDASCDetect:161)` | 未获得合法授权，不进行 DASC 探测 |
| 4,479 | `IsaSvcProtectServer.cpp(ProtectWorkThread:432)` | `QueryAssignServiceStatus:[Ias] ServiceStatus:[4]` |
| 3,394 | `MsacCommon.cpp(GetHardwareID:415)` | `C:\Windows\system32\ID.txt` 打开失败 |
| 3,384 | `ToolFuns.cpp(GetClientIpAddrFromSocket:1694)` | socket failed error:[2] |
| 3,381 | `cutil_socket.c(connect_timeout_IPv6Ex:568)` | IPv6 `fc00:0:0:1011::20` Port:[80] 失败 |
| 2,866 | `IsaNetwork.c(WebReqstAgtThread:1191)` | `IsiWebCall is called failed` |
| 1,668 | `UserWork.cpp(GetThirdLinkageMenu:266)` | `GetThirdLinkageMenuFromPolicy 失败` |
| 1,501 | `UserWork.cpp(SetSDCMsg:607)` | 没有获取到 `SPolicy_ThirdLinkagePolicy` |
| 1,296 | `ToolFuns.cpp(IsConnectServerOkEx:1333)` | 连接超时 `Ip:[192.168.5.10] to server:[10.110.125.20] port:[80]` |
| 1,023 | `IsaNetwork.c(TalkToReply:959)` | `Cannot find Serial:[146515] in Recv Queue` |

**注册表**：`If_Database.c(OpenRootKey:36)` → `打开 HKEY_LOCAL_MACHINE\SOFTWARE\ISA\DB 失败`（623 次）

---

## 11. 前端源码（source map 还原）

`Qrc\dist\**\*.map` 共 **69 个 map**，**1,235 个唯一源文件**可完整还原。
索引见 [SRC_INDEX_前端.md](SRC_INDEX_前端.md)。

值得注意：

| 源文件 | 大小 | 说明 |
|---|---:|---|
| `element-ui.common.js` | 1,221,089 | Element UI |
| `lodash.js` | 544,096 | |
| **`src/render/utils/debugger/eruda.js`** | **499,011** | **生产包内嵌 eruda 移动端调试控制台** |
| `jquery.js` | 284,996 | |
| `vue.runtime.esm.js` | 211,990 | |
| `jsencrypt/lib/lib/jsrsasign/asn1-1.0.js` | 56,489 | 浏览器 RSA |
| `jsencrypt/lib/lib/jsbn/jsbn.js` | 52,809 | |
| `src/render/utils/um.js` | 41,822 | |
| `views/accessNetwork/auth/index.vue` | 34,994 | 认证页 |
| `views/accessNetwork/register/index.vue` | 33,000 | 注册页 |
| `views/accessNetwork/securityCheck/index.vue` | 32,648 | 安检页 |
| `utils/bussiness/commonUtil.js` | 32,727 | |

已单独提取到 `ASS_x\asar_extract\`：`agentApi.js`(60+ IPC) / `proxyApi.js` / `token.js` / `G_VARIABLE.js`。

---

## 12. 新增结论

1. **`IsaAgent.bin` 是文本日志**，不是二进制 → 此前"扫描 13.5 MB IsaAgent.bin"的方向要改为日志挖掘。
2. **37527 是主连接端口**（`StartSvrConnect` → `ConnectSvrAndRedir`），同时承载 SPA 敲端口。
3. **`IsdTdi` 按需装卸**（`UnNeedDriver` / `UnNeed_IsdTdi`），不是漏装。
4. **`10.110.138.5` / `192.168.5.10` 是客户端自身网卡**，不是服务器。
5. **存在国密下载通道** `cutil_download_gmssl_CurlDownloadFileEx`。
6. **`/download/` 最小文件集 56 个**，可直接驱动假服务器。
7. **`LcfDebugHelp.dll` 常驻 59,304 次** → 生产环境带调试日志。
8. **eruda 打包进生产前端** → 前端调试入口。
9. **SceneID 39** 为第二场景（2026-10-08 起）。
10. **5 个账号**共用一台设备。
11. **982 个源码位置 + 行号** → 可精确校准 IDA 反编译。
12. **3 套构建机路径**泄露（`f:\git\cutil-win`、`g:\chen_workdir\...`、`f:\git\ASM-Client`）。

---

## 13. 下一步

| 优先级 | 任务 | 产出 |
|---|---|---|
| **P0** | 用 `SRC_INDEX_日志反推.md` 的 `文件(函数:行)` 校准 IDA：对 `IsaNetwork.c` / `If_WebCall.c` / `IsaDriver.c` 建函数名→地址映射表 | `ida\symbol_map.json` |
| **P0** | 分析 2026-10-23 / 2026-11-19 两个 ERR 尖峰（各 3 万条） | 事件复盘 |
| **P1** | 从 `MON` 行提取**完整 36600 报文样本**（按 TradeCode 分类） | 协议样本库 |
| **P1** | 还原 `eruda` 启用条件（是否可远程开） | 前端调试面 |
| **P1** | 用 56 个 `/download/` 文件清单补全 `fake_asm_server.py` | 假服务器 v2 |
| **P2** | `cutil_download_gmssl_*` 国密通道逆向（`ZtpSchannelU.dll`） | 国密栈 |
| **P2** | `LcfDebugHelp.dll` 日志等级/开关机制（能否远程提权到更详细日志） | 信息泄露面 |