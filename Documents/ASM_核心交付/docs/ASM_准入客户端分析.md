# 盈高 ASM 终端网络准入 8.0 客户端 —— 协议与准入判定链分析

> 样本：`ASS.zip`（70,177,090 B / sha256 334b4f7b…）
> 解包目录：`C:\Users\admin\Documents\ASS_x\ASS\`
> 分析方式：静态（版本资源、Go buildinfo、字符串、XML 策略、日志）。**未做任何数字签名校验**。

---

## 1. 样本定位

| 项 | 值 |
|---|---|
| 产品 | ASM 入网规范管理系统（终端网络准入）8.0 |
| 客户端名 | `终端网络准入8.0.0` |
| 引擎版本 | `5.2.6038.7602`（`zh.langue`） |
| Agent 版本 | `V6.0.6039.3746.LTS02`（`DeviceInfo.xml`） |
| 厂商 | 杭州盈高科技有限公司（`PRODUCTINFO` 内嵌 / `AsmEapTtls_*.dll` 版本资源 `Hangzhou Infogo Tech`） |
| 内部命名 | `infogo`（`leakcheck*.dat` 魔数）、`MSAC`/`ASM`/`ISA`/`Lc`/`Asm` 前缀 |
| 源路径泄漏 | `e:\work\gitcode\windows_src\base\isasvc\isasvc_exe\isasvc_exe.cpp`、`E:\work\GitCode\windows_src\Out\*.pdb`、`E:/code/isaproxylib_redirect/restapi/*.go` |

---

## 2. 组件分层

```
AssUI.exe / IsaTrayMenu.zip(界面 XML)      ← 托盘与登录 UI
   │  (本地 WebSocket: StartWebSocketAccept / <AssUIConn> / <AssUIWebSocketConn>)
IsaCtrl.dll ── IsaManage.dll ── IsaWebSocketServer.dll (WssSocketServer.cpp)
   │                                    ← UI / 二维码页 / 被管端之间的 WS 服务
IsaSvc.exe（服务）── IsaSvc.dll ── MsacAssAutoCheck.dll（状态机）
   │        ├─ LcfHostFirewall / LcfGatwayMacBind（网络前加载）
   │        └─ AsmAuthClient / ZtpModuleFunc（认证与隧道）
   ├─ 检查插件族 MsacCheck*.dll  (13 个 check 模块)
   ├─ 准入驱动   IsaDriver.dll / npf_*.sys / wintun.dll
   └─ isaproxy.exe  ← 本地代理引擎（Go），127.0.0.1:36666
```

`Internal_Config.xml` 明确了两阶段模块加载：

- **LoadBeforeNetwork**：`LcfGatwayMacBind.dll`、`LcfRunTimeCheck.dll`、`AsmAuthClient.dll`、`ZtpModuleFunc.dll`
- **LoadAfterNetwork**：`LcfProbeAgent.dll`、`LcfProcessWarden.dll`、`LcfUpdateDot1xModule.dll`、`LcfGrayUpdate.dll`、`ThirdLinkageModule.dll`

---

## 3. 本地控制面：`isaproxy.exe`（重点）

### 3.1 二进制属性（Go buildinfo）

```
mod  git.infogo.tech/isaproxylib  (devel)
go   1.20.14   GOOS=windows GOARCH=amd64  CGO_ENABLED=1  -ldflags="-s -w"
vcs  revision ea2b5bdb5a6553a037fa8d10f0d49b133c9a1e6a   time 2025-06-09T01:22:18Z  modified=true
dep  go-chi/chi v5.0.10, go-chi/cors v1.2.1, go-chi/render v1.0.3
     gorilla/websocket v1.5.0, miekg/dns v1.1.56, sirupsen/logrus v1.9.3
     golang.zx2c4.com/wireguard v0.0.0-20231010133717, wintun v0.0.0-20230126152724
     gvisor.dev/gvisor v0.0.0-20230927004350（自建 netstack）
```

内核结构与 mihomo/clash 同源：`core/adapter`、`core/device/{tun,virt,iobased,fdbased}`、`tunnel`、`transport/socks5`、`route`、`resolve`、`engine`、`guard`、`manager`、`restapi`。即 **盈高自研的“轻量 Clash”**：本机 TUN + gVisor 协议栈 + WireGuard/ICMP 隧道 + DNS Guard + 路由注入。

### 3.2 端口

| 端口 | 证据 | 语义 |
|---|---|---|
| `127.0.0.1:36666` | `isaproxy.log`：`connect: http://127.0.0.1:36666 … i/o timeout` | REST/WS 控制面（chi） |
| `TCP 36600` | `Setup.bat` 防火墙规则 `ASM 6000 Ass Server` | ASM 客户端本地服务端口 |
| `127.0.0.1:36600` | 字符串 `https://127.0.0.1:36600` | 本地 HTTPS 服务（客户端自签） |
| `37527 / 17441 / 17442` | `ZtpConfig.ControllerPortEx/WebPortEx/SPAPortIn` | ZTP 控制器 / Web / SPA 端口 |
| `1812` | `ADMINISTRATORINFO.RadiusPort` | RADIUS 认证 |

### 3.3 路由表（`restapi` 包内字符串，chi 注册）

| 路由 | 处理器（符号） | 说明 |
|---|---|---|
| `/control` | `restapi.controlChannel` | WebSocket 控制通道 |
| `/logs` | `restapi.getLogs` | 日志流 |
| `/log` | — | 单条日志 |
| `/info` | `restapi.version` / `info/version.Info` | 版本与运行信息 |
| `/version` | `restapi.version` | 版本 |
| `/flushdns` | `restapi.gatewayChannel` 系 | 刷新 DNS 缓存（日志中出现过 `exec out ! /flushdns`） |
| `/isaproxy/gw/state/brief` | `restapi.gatewayBriefChannel` | 网关状态（简） |
| `/isaproxy/gw/state/detail` | `restapi.gatewayChannel` | 网关状态（详） |

### 3.4 控制通道消息

WebSocket 文本帧，JSON：

```json
{"action":"heart"}            // 心跳
{"action":"traffic"}          // 流量统计
{"action":"onlineuser"}       // 在线用户数
```

统一应答结构（struct tag 已确认）：

```json
{"errcode":0, "ErrCode":0, "ErrMsg":"", "message":"", "data":{...}, "action":"..."}
```

### 3.5 网关/资源下发 schema（全部来自 `json:"…"` tag）

```jsonc
{
  "GatewayList": [{
    "gatewayID":"", "gwname":"", "gateway":"",
    "virtualIP":"", "ipIn":"", "ipEx":"", "portIn":0, "portEx":0,
    "controlIpIn":"", "controlIpEx":"", "controlPortIn":0, "controlPortEx":0,
    "AsmAddrIn":"", "AsmAddrEx":"", "AsmDomainIn":"", "AsmDomainEx":"",
    "AsmPortIn":0, "AsmPortEx":0, "Token":"", "Spoof":false, "SpoofCIDR":[],
    "CtrlMode":0, "FlowMode":0, "RouteMode":0, "selectMode":0, "controlMode":0,
    "priority":0, "NetFlag":0, "netFlag":0, "latency":0,
    "upspeed":0,"downspeed":0,"uptraffic":0,"downtraffic":0,
    "inAccess":"", "exAccess":"", "DomainAccess":"", "IPAccess":"",
    "appPolicy":"", "gwConfig":{...}, "usable":true, "Normal":true
  }],
  "ResourceList": [{"resID":"","domain":"","sub_domain":"","parseDomain":"",
                    "resIpContent":"","resDomainContent":"","netFlag":0,"priority":0}],
  "CmdType":"", "CmdProxy":"", "CmdSerial":0, "CmdContent":"",
  "sourceIP":"","sourcePort":0, "destinationIP":"","destinationPort":0,
  "client_ip":"", "clientAddr":"", "process_name":"",
  "fakeIpEnable":false, "fakeIPv4":"", "external_server":""
}
```

### 3.6 鉴权与信任边界（已本机实跑验证，见第 8 节）

- `restapi.authenticator` + `manager.GetToken` + 字符串 `token invaild`（原文拼写）→ REST/WS 需要 token。
- `Token` 随 `GatewayList` 由服务端下发，说明 token 既用于“客户端→网关”也用于“本机 UI→isaproxy”。
- **边界结论**：36666 绑定回环，但**回环对本机任意进程开放**。`Setup.bat` 还给 `isaproxy.exe`、`curl.exe`、`IsaHelp.exe` 批量加了防火墙放行。任何本地用户态进程（不要求管理员）只要拿到/猜到 token，即可：

  1. `GET /isaproxy/gw/state/detail` 读取全部网关、虚拟 IP、内网资源路由（=内部资产地图）；
  2. `WS /control` 订阅 `traffic` / `onlineuser`（=侧信道）；
  3. 若服务端对 `CmdProxy`/`ResourceList` 无二次校验，注入自定义资源条目即可把指定域名/IP 引流到攻击者代理。

下一步要落地验证的是 token 的生成方式（`manager.GetToken` 的入参来自启动参数还是 `Update` 报文），需要在 `IsaCtrl.dll` 侧定位启动 isaproxy 的命令行。

---

## 4. 准入判定链

### 4.1 时序

```
① 注册/取证   DeviceInfo.xml + ReportAsset.exe + GetFingerInfoProcess.exe
              （SMBIOS/CPUID/磁盘序列/网卡 MAC/管理员账号 → AgentID/DeviceId）
② 策略拉取    TradeCode=GetSecurityCheckPolicy  → SecurityCheckPolicy.xml
              TradeCode=GetPolicyItem           → SPolicy_SecurityCheckPolicy_39.txt
                                                  SPolicy_IdentityAuthPolicy_19.txt
③ 本地检查    CheckItems → MsacCheck*.dll!DLLFunc(Option/BaseCheckItem)
④ 上报        TradeCode=ReportCheckResult → SecurityCheckResult.xml
              （CheckScore / Result / IsSafeCheck / RemainRepairDays）
⑤ 判定        读 ASM/CheckScore、ASM/IsSafeCheck
              未通过 → CutNetworkUrl / IsaBreakNetwork / DrvIsBreakNetwork（内核驱动断网）
⑥ 状态落地    BreakNetworkFlagFile.txt / HFLogonFlagFile.txt /
              SetAsmAgentModeFlagFile.txt（内容均 "Started"）
```

### 4.2 关键实现点

- 状态机在 `MsacAssAutoCheck.dll`：读 `ASM/SecurityCheckPolicy/CheckParam/IsSafeCheck`、`ASM/CheckScore`、`ASM/IsNeedReportCheckResult`，并触发 `IsaBreakNetwork*`、`IsaBreakNetworkControlIPv6`、`IPSecBreakNetwork`、`CutNetworkUrl`。
- 全局事件 `Global/Event_Admin_Force_CutNet`：管理员“强制断网”通道。
- 进程间：`IsaEnvironmentCheck.exe` 用 `Global\LCMS_Single_ShareMemory` / `…_EventRead` / `…_EventWrite` + `Global\ProcLock_%s_Mutex` 与主服务通信；文件式接口为 `InPut.txt` → `OutPut.txt`：

```json
// InPut.txt
{}
// OutPut.txt
{"Result":"NG","ErrMsg":"客户端服务不在运行中(Error=1060)","SvcStarted":0,"ClientAdmittance":0}
```

`ClientAdmittance` 就是“是否已准入”的布尔量，任何本机程序都能写 `InPut.txt`、跑 `IsaEnvironmentCheck.exe`、读结果——无需管理员，即可探测/枚举准入状态。

- 驱动侧：`IsaDriver.dll` + `IsaDriver` 服务；`npf_x64.sys`（WinPcap）、`wintun.dll`（WireGuard 虚拟网卡）用于 802.1X 抓包与隧道。

### 4.3 判定权重

`SecurityCheckPolicy.xml` 的策略参数（PolicyID=5，2026-01-13 下发）：

| 参数 | 值 | 含义 |
|---|---|---|
| `IsSafeCheck` | 1 | 做安全检查 |
| `IsAutoRepair` | 1 | 自动修复 |
| **`NoPassCutNet`** | **0** | **检查不通过不断网** |
| `CheckIntervalDay` | 365 | 复检周期 |
| `ReCheck` / `ReCheckTime` | 0 / 30 | 不强制复检 |
| `AuthInterval` | 600 | 认证间隔 |
| `Disturb` | 1 | 允许打扰式提示 |
| `HideAssistant` / `AssExitBtnShow` | 0 / 0 | 小助手可见、退出按钮隐藏 |

检查项只有 **1 条**：

| ItemID | InsideName | Rate | Key | 周期 | DLL!Func |
|---|---|---|---|---|---|
| 68 | `CheckAntiVirusSoft` | 20 | **Yes** | 43200s | `MsacCheckAntiVirusSoft.dll!CheckAntiVirusSoft` |

**结论（可直接落地的判断）**：这套策略本身是“软策略”。`Key=Yes` 意味着该项失败会判为关键项失败，但 `NoPassCutNet=0` + 只有 20 分 + `AuthInterval=600`，实际效果是**不通过也不断网**，只扣分并弹提示。也就是说，不动客户端任何文件、不改任何策略，只要“杀软在场”，就能拿到 `CheckScore=100` 正常通行（样例机正是 100 分 / 360杀毒 10.0.0.8325）。

---

## 5. 检查项全景与绕过面

### 5.1 检查模块目录（`MsacCheck*.dll`，共 13 类）

| 模块 | 检查内容 | 绕过面（若策略收紧） |
|---|---|---|
| `MsacCheckAntiVirusSoft` | 杀软是否安装/运行/特征库新旧/主动防御 | 依赖 `AntiVirusSoftInfoGet.dll` 取列表（WSC + 注册表）。伪造 `SecurityCenter2` 产品条目或对同名进程/服务做影子，可满足 `IsRuning=Yes` |
| `MsacCheckSoftInfo` | 软件黑白名单（`SoftInfo.inf` 黑名单含 BT/eMule/迅雷/NetFairy 等 P2P） | 进程名/窗口名匹配（规则形如 `BitComet*.*`），改名/改窗口标题即绕过 |
| `MsacCheckPatchNew` | 补丁装没装 | 仅比对 KB 列表，可伪造 `Win32_QuickFixEngineering` 返回 |
| `MsacCheckWeakPasswds` | 弱口令 | 本地采样，字典在 `VirusDataBase*.xml`/`RuleLib.xml`；强口令 + 检查时改回即可 |
| `MsacCheckSecuritySet` | 系统安全设置（UAC/防火墙/共享等） | 检查时临时改注册表，检查后改回（`AsmGpedit.exe` 现成工具） |
| `MsacCheckIsFirewallEnable` | 防火墙开没开 | 同上 |
| `MsacCheckDomain` | 是否入域 | 伪造 `DomainName`/`DomainLoginUser`（`DomainFake.IsDomainFake` 服务端已有“假域”开关） |
| `MsacCheckCert` / `CASMVerifyCert` | 证书/CA | `ca.crt` + `public_key.pem` 硬编码在目录里，可离线复现校验 |
| `MsacCheckIPManage` | IP 是否合规 | 直接读网卡表，配合 `LcfGatwayMacBind` 做 MAC 绑定 |
| `MsacCheckWiFi` | 无线状态 | `WifiManager.dll` |
| `MsacCheckSoftAssets` / `ReportAsset` | 资产上报 | 只上报，不判定 |
| `MsacCustomCheck` | 自定义外部模块 | **读 `MsacCustomCheck_ExtModule.db` 里的 `AsmFileDownload.exe`、`AsmGpedit.exe` 并执行**，扩展点即执行点 |
| `AsmPatchAutoRepair` | 自动修复 | 装补丁的动作，可被替换/劫持 |

### 5.2 硬编码与外置凭据

- RADIUS 共享密钥默认值：`ADMINISTRATORINFO.RadiusKeys = "msackey"`（端口 1812）——**服务端下发的默认值，未改即为弱配置**。
- 客户端公钥：`public_key.pem` / `ServerInfoConfig.pubKey`（RSA-1024，`MIGfMA0GCSqGSIb3DQEBAQUAA4GNADCBiQKBgQ…`）。
- 服务端地址：`RE_URL = http://10.110.125.20/`、`ControlUrl = http://10.110.125.20`（**纯 HTTP，无 TLS**）。
- 认证对接：`customlink` 指向 `https://www.xmedu.cn/oauthapi/edu_identitySelect`（厦门大学统一身份），`ClientUser/Password` 明文写在策略里（`i牙膏综合服务平台登录账号/密码`）。
- ZTP：`VpnType = proxy`，控制器 `10.110.125.20:37527`，SPA 端口 `17442`。
- 设备指纹：`SMBIOS:AD724D56-…`、`CPUID 078BFBFF00A40F41`、`MAC 00:0C:29:7E:49:1C`、`AgentID 490496`、`UserID 45031`、`Token 22781abf9b05d573212a6b4c9a40b138`。

### 5.3 客户端自我豁免（安装即生效）

`AddExcept.bat`（`Setup.bat` 自动调用）：

```powershell
Add-MpPreference -ExclusionPath    "%windir%\SysWOW64\IsAgent"      # 整目录进 Defender 白名单
Add-MpPreference -ExclusionProcess "IsaHelp.exe"
Add-MpPreference -ExclusionProcess "svchost.exe"                    # 连 svchost 一起豁免
Add-MpPreference -ExclusionProcess "AsmAnalyzeTool.exe"
CheckNetIsolation LoopbackExempt -a -n=Microsoft.MicrosoftEdge_8wekyb3d8bbwe
```

`Setup.bat` 还会 `AsmGpedit.exe Set HKLM\…\AppCompat DisablePCA 1`（关闭 Windows 兼容性助手），并给 9 个 exe / 2 个端口批量加防火墙 allow 规则。

---

## 6. 复现命令

```powershell
# 提取全部字符串（ASCII + UTF-16）
strings.exe -n 6 -a  ASS\isaproxy.exe > isaproxy.asc.txt
strings.exe -n 5 -a -el ASS\IsaWebSocketServer.dll > ws.uni.txt

# Go 构建信息 / 依赖
Select-String isaproxy.asc.txt -Pattern '^(mod|dep|build)\s'

# HTTP 路由（实测：业务路由全部带 /v1 前缀）
curl.exe -s http://127.0.0.1:36666/version        # 200，吐依赖清单
curl.exe -s http://127.0.0.1:36666/v1/control     # 503 ws upgrade failed -> 是 WS

# WS 控制通道（ws://127.0.0.1:36666/v1/control）
#   {"CmdType":"update","CmdSerial":"1","CmdContent":"<base64 JSON>","CmdProxy":{"virtualIp":""}}
#   {"CmdType":"exit",  "CmdSerial":"1","CmdContent":"","CmdProxy":{"virtualIp":""}}

# 准入状态查询（无需管理员）
'{}' | Set-Content InPut.txt
.\IsaEnvironmentCheck.exe
Get-Content OutPut.txt          # {"Result":..,"SvcStarted":..,"ClientAdmittance":..}

# 策略解包（含隐藏的 ServerInfoConfig）
python -c "import xml.etree.ElementTree as ET,base64;r=ET.fromstring(open(r'ASS\DB\Policy\SPolicy_IdentityAuthPolicy_19.txt','rb').read().decode('gbk').replace(chr(0),''));b=r.find('.//ServerInfoConfig').text.strip().replace(',','/');print(base64.b64decode(b+'='*(-len(b)%4)).decode())"
```

---

## 7. 动态验证：本机实跑（关键结论）

把 `isaproxy.exe` 单独拉到 `C:\Users\admin\Documents\ASS_x\iso\` 起在测试端口上——它不依赖 ASM 服务即可运行：

```powershell
.\isaproxy.exe -restapi http://127.0.0.1:36677
# 立刻 Listen 127.0.0.1:36677
```

### 7.1 CLI 全参数（`-h` 实测）

| 参数 | 默认值 | 说明 |
|---|---|---|
| `-device` | `utun9` | TUN 设备名 |
| `-loglevel` | `info` | debug/info/warning/error/silent |
| `-logpath` | `./isaproxy.log` | 日志路径 |
| `-notify` | `https://127.0.0.1:36600` | **回连 ASM 客户端的回调地址** |
| `-reset` | — | 重置 resolver（`ZtpModuleFunc` 的 `InvokeIsaProxy` 就带这个） |
| `-restapi` | `http://127.0.0.1:8888` | 控制面监听地址 |

**没有 token / secret 参数** —— 所谓 `token invaild` 只针对配置里的 `WebConfig.token`，且没有落到 `/v1/*` 的鉴权中间件上。

### 7.2 路由实测（`curl.exe`）

| 请求 | 结果 |
|---|---|
| `GET /version` | **200**，返回 `commit`/`debug`/`modules[]`（完整依赖清单 + go.sum 哈希，指纹级信息） |
| `GET /v1/control` | **503** `{"message":"ws upgrade failed"}` → 真实路径带 `/v1` 前缀 |
| `GET /v1/isaproxy/gw/state/brief` | 同上（是 WS，不是 GET） |
| `GET /v1/isaproxy/gw/state/detail` | 同上 |
| `GET /info` `/logs` `/flushdns` `/v1/info` `/v1/log` | 404 |

`/v1/control` 带 WS 头握手 → **`101 Switching Protocols`，无任何 token**。

### 7.3 控制通道协议（已打通）

请求是 `CmdType`（**string**，不是 `action`），应答结构：

```json
{"ErrCode":30000004,"ErrMsg":"unknown cmd","CmdSerial":"","CmdProxy":{"virtualIp":""}}
```

- 发数字 `CmdType` → 服务端直接报结构名：`json: cannot unmarshal number into Go struct field ClientRequest.CmdType of type string`
- `ErrCode` 枚举：`0` 成功 / `30000001` 参数错误 / `30000003` JSON 类型错误 / `30000004` 未知命令

**已确认可用的命令（枚举爆破 + 逐条验证）**：

| CmdType | CmdContent | 实际返回 | 影响 |
|---|---|---|---|
| `exit` | 空 | `{"ErrCode":0,"ErrMsg":"stop server success"}` | 停掉内部 server（REST 监听仍在，属半失效状态） |
| `update` | `base64(JSON)` | `{"ErrCode":0,"ErrMsg":"update server success"}` | **整份引擎配置被替换** |

`update` 的载荷必须是 **base64 编码的 JSON**（策略里的 `ServerInfoConfig` 用的就是同一套编码习惯）；直接传明文 JSON 会报 `illegal base64 data at input byte 0`。

单帧只接受 **一个** `common.ClientRequest` 对象：发 JSON 数组会直接报

```
json: cannot unmarshal array into Go value of type common.ClientRequest
```

即**不是批量协议**，`CmdSerial` 只是回显用的关联 ID。

运行日志同时暴露：进程以 `[IsaProxy] Service Mode !` 自认服务模式（因此不建 TUN），每条入站帧原样落盘 `ws recv: [{...}]` —— 这也是取证/审计的抓手。

### 7.4 `common.WebConfig` 字段表（用 Go 反序列化报错逐字段测出）

| 字段 | 类型 |
|---|---|
| `token` | string |
| `netFlag` | string |
| `virtualIP` | string |
| `controlIpIn` / `controlIpEx` | string |
| `controlPortIn` / `controlPortEx` | string |
| `inAccess` / `exAccess` | string |
| `routeMode` / `controlMode` | string |
| `fakeIPv4` | string |
| `gwConfig` | `common.WebGatewayConfigItem`（含 `selectMode` string） |
| `appPolicy` | `[]common.WebPolicyItem` |

`common.WebPolicyItem`：`resID` / `fakeIpEnable` / `resIpContent` / `resDomainContent`，**全部 string**（布尔量也用 `"0"`/`"1"` 字符串表达，便于伪造）。

可用的最小注入样本：

```json
{"virtualIP":"10.0.0.1","token":"x","controlIpIn":"127.0.0.1",
 "controlPortIn":"36666","routeMode":"1","controlMode":"1",
 "appPolicy":[{"resID":"1","resIpContent":"0.0.0.0-255.255.255.255",
               "resDomainContent":"","fakeIpEnable":"1"}]}
```

→ base64 后塞进 `CmdContent` 发 `update`，服务端回 `update server success`。

### 7.5 结论

`127.0.0.1:36666` 的整套控制面在本机是**完全无鉴权**的：任意进程（不需要管理员、不需要 token）可以

1. `GET /version` 拉指纹；
2. WS 连 `/v1/control` 收发命令；
3. `update` 把网关地址 / 虚拟 IP / 资源路由整份改成自己的 → 控制 `mock 网关` 后，客户端 TUN 里的流量就会按攻击者的 `appPolicy` 引流；
4. `exit` 让控制面失效（配合 ASM 客户端的 `/flushdns` 重连逻辑可制造状态竞争）。

---

## 8. 完整检查项目录（从 `AsmAnalyzeTool.exe` + `MsacAssInterface.dll` 还原）

服务端策略里只下发 1 项，但客户端**内置了整套 38 项**检查能力，`AsmAnalyzeTool.exe`（终端故障诊断工具 1.9）会把它们全列出来。

| 实现 DLL | 检查项 |
|---|---|
| **MsacCheckSecuritySet.dll**（系统配置，22 项） | `CheckArea` `CheckComputerName` `CheckDiskInfo` `CheckGuestUser` `CheckIEActiveX` `CheckIEHomePage` `CheckIpMacBind` `CheckNetPort` `CheckNicBind` `CheckOSVersion` `CheckPasswordPolicy` `CheckRemoteDesktopCon` `CheckRubbishFile` `CheckScreenProtection` `CheckShutdown` `CheckSoftLicense` `CheckSystemTime` `CheckVulnerablePassword` `CheckVulnerablePasswordDict` `CheckWindowsShare` `CheckWindowsShareEx` `CheckWSUSConfig` |
| **MsacCheckSoftInfo.dll**（软件/进程，14 项） | `CheckAgentInfo` `CheckDllInProcess` `CheckDeviceSymbolicLink` `CheckP2PSoft` `CheckProcess` `CheckProcessMustRun` `CheckService` `CheckSoftAllowToInstall` `CheckSoftInfo` `CheckSoftInstallStat` `CheckSoftUse` `CheckSystemProcess` `CheckSystemServices` `CheckZFAgent` |
| **MsacCheckPatchNew.dll** | `CheckPatch` `CheckPatchBackground` `CheckAgtDb` `CheckWinRegCache` |
| **MsacCheckCert.dll** | `CheckCert` `CheckCertConfig` `CheckDeviceCert` `CheckUsbKeyCertPin` |
| **MsacCheckWiFi.dll** | `CheckWiFi` |
| **MsacCheckAntiVirusSoft.dll** | `CheckAntiVirusSoft` |
| **MsacAssRuntimeCheck.dll**（运行时） | `CheckCanUseWWW` `CheckDial` `CheckDoubleNetCard` `CheckWirelessNetCard` `CheckUnlawfulConnectOut` |
| **MsacAssAutoCheck.dll**（判定引擎） | `CheckPass` `CheckFailRecheckTime` `CheckIntervalDay` `CheckIsCanUseWWW` `CheckIsDeviceWillExpire` `CheckLocalSecurityCheckPolicy` + 所有 `Check*_IsTimeOut` 包装 |
| **MsacCustomCheck.dll**（扩展） | 执行 `MsacCustomCheck_ExtModule.db` 里登记的 `AsmFileDownload.exe` / `AsmGpedit.exe` |

### 8.1 判定状态全部落在注册表 `ASM\` 键

```
ASM/CheckPass            <ASM><CheckPass>%d</CheckPass></ASM>
ASM/CheckScore           当前得分
ASM/IsSafeCheck          是否做安全检查
ASM/TimeOut              检查超时
ASM/Password / UserInfo/Password
ASM/SecurityCheckPolicy/CheckItems/Item[%d]/CheckType/Option/...
ASM/SecurityCheckPolicy/CheckParam/IsSafeCheck
```

`ASM/CheckPass` 就是“是否通过”的权威布尔量 —— **一个 HKCU/HKLM 值决定准入结论**。

### 8.2 值得优先试的四个点

1. **`Check*_IsTimeOut` 语义**：`CheckCDRom` `CheckGuestUser` `CheckNicBind` `CheckPasswordPolicy` `CheckScreenProtection` `CheckVulnerablePassword` `CheckWindowsShare` `CheckWSUS` 都带独立超时分支。若超时被判为“通过/跳过”，让对应检查挂起（如符号链接/驱动层卡住 WMI、`net share` 等）即可整体过检。
2. **`CheckDllInProcess` / `CheckDeviceSymbolicLink`（`MsacCheckSoftInfo.dll`）**：这俩是**反注入 / 反符号链接伪装**检测，专门针对我们这种宿主进程注入。要做注入必须先过这两项，对策是无模块注入（manual map + 断 PEB 链）或直接换掉这两条检查的 DLL。
3. **`CheckAgtDb` / `CheckWinRegCache`（`MsacCheckPatchNew.dll`）**：补丁数据取自**本地缓存库**，改缓存比改系统快。
4. **`CheckFailRecheckTime` + `CheckIntervalDay=365`**：一次通过后一年内不再查 —— 时间窗足够大，动态“检查时合规、平时不合规”的可行性在这套策略下成立。

### 8.3 与判定链的衔接

```
CheckItems[i] → <DLL>!DLLFunc(Option/BaseCheckItem)
      ↓ 每项结果
CheckType/Info/Result + IsTimeOut + CheckFailRecheckTime
      ↓ 汇总
ASM/CheckScore  +  ASM/CheckPass  +  ASM/IsSafeCheck
      ↓
NoPassCutNet ? IsaBreakNetwork(驱动断网) : 仅提示
```

本机策略 `NoPassCutNet=0`，所以链尾的驱动断网分支**不会被触发**。

---

## 9. 下一步可选动作

1. **token 生成点**：在 `IsaCtrl.dll` 中定位启动 `isaproxy.exe` 的参数（`CreateProcess` + 命令行拼接），确定 token 是常量、随机还是从服务端 `GatewayList` 取回。
2. **WS 协议逆向**：`IsaWebSocketServer.dll`（`WssSocketServer.cpp`）的帧格式，配合 `IsaCtrl.dll` 的 `StartWebSocketAccept` / `<AssUIConn>` 标签，还原 UI↔服务命令集（其中包含“手动触发检查/修复”入口，正是绕过点）。
3. **判定函数定位**：`MsacAssAutoCheck.dll` 中 `CheckScore` 比较分支与 `IsaBreakNetwork` 调用点，确认是“分数阈值”还是“关键项任一失败”。
4. **服务端面**：`RE_URL` 为纯 HTTP，`/tp/mod/networkinfo/checkinfomore.html` 的 `key` 参数是客户端自拼的 `token:'…',login:'admin',sysflag:'1'`——服务端侧的身份信任问题值得单独验证。

---

## 10. 本轮补充：UI 通道与遗留项

### 10.1 `assui-token`（安装目录明文）

```json
{"token":"22781abf9b05d573212a6b4c9a40b138","tokenTimestamp":1784785999064,"UserID":"45031"}
```

UI 与服务的会话 token 就躺在安装目录里，**与 `SecurityCheckResult.xml` 的 `<Token>` 完全一致**。谁读到这个文件谁就能冒充 AssUI 连本机 `36600`。

### 10.2 36600 的性质

- `isaproxy.exe -notify` 默认值就是 `https://127.0.0.1:36600` —— 代理引擎把状态回调打进客户端服务的 HTTPS 端口。
- `IsaCtrl.dll` 里有注册表开关：`HKLM\Software\ISA : Log36600Recv=1`（日志前缀 `Log36600Recv` / `[WebConn] 36600`），打开即可记录全部 36600 收包 —— **做协议逆向时先开这个开关，比硬逆快十倍**。
- `IsaWebSocketServer.dll` 是 Boost.Beast/OpenSSL 的通用 WSS 服务（`WssSocketServer.cpp`），业务层没有可读的字面量；`IsaCtrl.dll` 只暴露 `<AssUIConn>%d</AssUIConn>` / `<AssUIWebSocketConn>%d</AssUIWebSocketConn>` 这类连接计数标签。

### 10.3 遗留

`AssUI.exe` 与 `AssUI_WebKit.exe` 不在本目录（只有 `AssUIPlugin*.dll` 6 个插件与 `IsaTrayMenu.zip` 的 137 个界面 XML）。UI→服务的 `section/cmd/arg` 业务命令集**无法从这份样本完整还原**，需要从安装包（`update.zip`/`Setup.zip` 里的 `IsSetup_Agent.exe`）或运行中的实机抓 36600 流量补齐。

---

## 11. 服务端协议全文（从 `IsaAgent.bin` 3.68 MB 安装/运行日志还原）

`IsaAgent.bin` 不是二进制，是**安装期 + 运行期的全量日志**（GBK）。它把每条 HTTP 报文原样落盘，等于白送一份完整协议规范。

### 11.1 请求信封

```json
{"ASM":{
  "strMethod":"post",
  "strURL":"/access/1.0/windows/json/auth/index?local_lguage_set=zh&cache=1784785986151",
  "strTimeOut":"30",
  "strBody":{"Argument":[{"Name":"user_name","Value":"MTM2MDYwMDYyODU%3A"}, …]},
  "id":"280002056",
  "strHead":{"Argument":[{"Name":"Session-Num","Value":"803e3c4793261b2216dfcf857df23c2e"},
                         {"Name":"Web-Token","Value":"22781abf9b05d573212a6b4c9a40b138"}]}
}}
```

- 头字段只有三个：**`Session-Num`**（每请求随机 32 hex）、**`Web-Token`**（会话 token，与 `assui-token` 同值）、**`Sign`**（32 hex，签名，`Referer: http://10.110.125.20/windows/asm`）
- `id` = 接口流水号，形如 `280002056`（前 3 位随接口变化，后 4 位 2056 固定 = 进程/会话标识）
- 全部走 `http://`（明文），无 TLS

### 11.2 接口目录（14 个信封接口）

| 方法 | 路径（省略 `/access/1.0/windows/json/`） | 用途 |
|---|---|---|
| POST | `auth/index` | **登录认证**（带用户名/密码） |
| POST | `auth/config` | 认证配置 |
| POST | `auth/sceneinfo` | 场景信息 |
| POST | `device/info` | 设备信息上报 |
| POST | `device/netStatus` | 网络状态 |
| POST | `device/reginfo` | 设备注册信息 |
| POST | `register/submit` | 提交注册 |
| POST | `scene/getDeviceScene` | 取设备场景（决定策略集） |
| POST | `depart/default` | 部门树 |
| POST | `server/authorization` | 授权 |
| POST | `ztpResource/ztpUserExceed` | 零信任用户超限 |
| GET | `server/info` | 服务器信息（`version=6039.3746`） |
| GET | `server/lang` | 语言包 |
| GET | `server/parameter` | 服务端参数 |

另有 4 个**不走信封**的直连 URL：

```
PUT  /access/1.0/windows/json/ztpUser/userinfo?deviceid=490496&cache=…   → 是否零信任用户
POST /access/1.0/windows/json/device/envStatus
POST /access/1.0/windows/json/patch/deviceRepairPatch
GET  /access/1.0/windows/json/check/success?deviceid=490496&sceneid=29&roleid=28&policyid=5
GET  /a/ajax.php?tradecode=get_server_time
GET  /a/ajax.php?tradecode=getdeviceinfoprocess&gettype=control&deviceid=…
```

### 11.3 凭据编码（已解出）

用户名/认证源是 **`base64(明文) + ":"`**：

| 字段 | 原值 | 解码 |
|---|---|---|
| `user_name` | `MTM2MDYwMDYyODU%3A` | `13606006285` |
| `authserver` | `T3RoZXI%3A` | `Other` |
| `fakeIsInDomain` | `WWVz` | `Yes` |

密码是 **`base64(RSA-1024 加密后的密文)`**（约 128 字节 → 172 字符 b64），公钥就是 `public_key.pem` / `ServerInfoConfig.pubKey`。**每次登录密文不同**（有填充/时间因子），即用公钥加密、服务端私钥解。

Body 参数全集（30 个）：

```
authserver autoAuth basIP cache depart_id device_id deviceId devip email
fakeIsInDomain form from hintOver idp IsGuest isRecord password remark
remoteIp requireexpand1 roleid sceneId tel tokenId type UrlAscid
user_name username userType verify_code
```

### 11.4 零信任（ZTP）判定链

```
ZtpModuleFunc!StartWorkThread
   → 非零信任用户 → 直接 Kill isaproxy.exe + 删除 TUN 网卡（CleanFlags:ffffffff）
   → 需要判定 → PUT /access/1.0/windows/json/ztpUser/userinfo?deviceid=<AgentID>&cache=<ts>
        ← {"errcode":"21120054","errmsg":"未登录！","data":[]}
   → 登录成功 → SetLoginRet(nLoginRet, bNeedSPA, bUseOpenVPN, bIsZtpUser)
   → 零信任用户 → InvokeIsaProxy → isaproxy.exe -restapi http://127.0.0.1:36666 -reset
```

`ZtpUserByServer` 缓存在本地，值为 `0`/`-1`；`-1` 表示“需要联网问服务端”。

### 11.5 功能模块与策略（日志去重）

加载的功能模块（25 个）：

```
[LcfHostFirewall] [LcfGatwayMacBind] [LcfRunTimeCheck] [AsmAuthClient] [ZtpModuleFunc]
[LcfProbeAgent] [LcfProcessWarden] [LcfUpdateDot1xModule] [LcfGrayUpdate] [ThirdLinkageModule]
[LcfDebugHelp] [LcfAssistant] [LcfPersistentSecurityCheck] [UAM] [LcfTerminalVist]
[LcfAssetMangage] [LcfSoftAccessControlGateway] [LcfRemoteTerminal] [ConnOut]
[LcfFirewallPolicy] [LcfCriticalResourceProtect] [LcfBusinessServerProtection]
[LcfSoftMsgDistribute] [SecurityProtection] [MsacCheckWiFi]
```

注册的策略（18 个）：

```
Policy_ConnectOut  Policy_Dhcp  Policy_Firewall  Policy_GatwayMacBind
Policy_HardAssetMangage  Policy_SetWiFiWhiteSsIDList  Policy_SoftAssetMangage
Policy_SoftwareAccessControlGateway  Policy_TerminalVisit  Policy_UsbDeviceCtrl
Policy_UsbPlugAudit
SPolicy_CriticalResourceProtect  SPolicy_IdentityAuthPolicy  SPolicy_SecurityCheckPolicy
SPolicy_ThirdLinkagePolicy  SPolicy_UsbClassCtrl  SPolicy_UsbException  SPolicy_ZtpSafeCheck
```

日志同时给出了各模块的源码路径与行号（`g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\*`、`f:\git\cutil-win\src\*`），可直接对上函数。

### 11.6 运行期行为（对本机攻击面的意义）

- `CZtpVPNHelper::InvokeIsaProxy:551 启动进程isaproxy.exe去除残留信息成功` —— `-reset` 分支会先清网卡/路由/DNS。
- `UpdateTun2Socks:507 TUN2Socks-isaproxy.exe存在文件更新，将杀掉该进程并完成更新` —— 热更新会无条件 Kill，可用来制造重启窗口。
- `ClearIsaProxyThread:1256 非零信任用户，杀掉IsaProxy并删除网卡` —— 生命周期完全由 `ZtpUserByServer` 单值控制。
- `CurlClient::CurlHttpPost:214 [Header Params] Session-Num:… Web-Token:… Sign:… Referer:http://10.110.125.20/windows/asm`

---

## 12. `Sign` 头真相：不是签名，是本地随机数

这是本轮最反直觉的结论。做法是**三组对照 + 排除法**，全部基于日志实测样本（84 个唯一 Sign、32 个唯一 Session-Num）。

### 12.1 对照组

| 组 | Session-Num | URL | Sign |
|---|---|---|---|
| A | `f041a74b…` | `…/scene/getDeviceScene` | `33379d17ea6e5a0e19be30461bb2d9d6` |
| A′ | `f041a74b…`（同） | 同上 | `51111f502902f43c947b2be0e02184ce`（**不同**） |
| B | `aa58b93c…` | `http://10.110.125.20:80/download/getip.php` | `f20890c0c9188d6aec9885d650e4e92d` |
| B′ | `aa58b93c…`（同） | 同上（同） | `bf98eb58745d21997acad16175b0f51a`（**不同**） |
| B″ | `aa58b93c…`（同） | 同上（同） | `b4c19aa1086d24f6ea25b198d80eb834`（**又不同**） |

同一 Session、同一 URL、同一 body，Sign 各不相同 → **Sign 与这三者都无函数关系**，必然含随机量。

反向验证：`Sign:41730c…` 在 14:57:43.564 与 14:57:46.579 两次出现且完全相同 —— 那是 `curl_easy_perform` 失败后**重试复用了已构造好的 header 结构**，不是重新计算。

### 12.2 排除法

| 检验 | 结果 |
|---|---|
| MD5 IV（`0123456789abcdef…`）、MD5 K 表、SHA1/SHA256 IV、CRC32 多项式 | `MsacHttpClient.dll` 中**全部 0 命中**（仅 CRC32 一处，属 zlib） |
| 导入表 crypto API | 无 `CRYPT32`、无 `BCrypt*`、无 `SystemFunction036`；`ADVAPI32` 只用于注册表/权限 |
| 值分布 | 32 hex 均匀分布；`pos12=='4'` 仅 11%（非 UUID v4），`Session-Num` 为 6% |
| 组合爆破 | `md5/sha1/sha256` × {session, url, path, token, deviceId, body} 的 1~3 元全排列 × 10 种盐，**0 命中**；再叠加 ±300s 秒级时间戳，**仍 0 命中** |
| 服务端行为 | 98 次响应里 `errcode` 只有 `0`(98) 与 `21120054`(2，未登录)，**无任何签名/校验失败记录** |
| 服务端回显 | 某接口把 `$_SERVER` 反射回来，`"HTTP_SIGN":""`、`"HTTP_SESSION_NUM":""` —— 至少在该链路上这两个头是**空的** |

### 12.3 结论

- **`Sign`**：客户端在 `CHTTPClient::InitParams`（`MsacHttpClient.dll`，日志行号 206 附近）本地生成的 **32 位十六进制随机串**，无密钥、无哈希实现、不参与任何可验证运算。它在本机是装饰性的，服务端最多做格式/存在性检查。
- **`Session-Num`**：同样是 32 hex，但是**会话级**（同进程跨 20 秒复用），在“源请求没有 Session-Num”时补入。

### 12.4 对攻击面的直接影响

因为 `Sign` 不存在可验证的算法：

1. **任意本机程序都可以构造合法请求**——不需要复现签名，随便填 32 hex 即可过格式检查；
2. 配合明文 HTTP + 客户端已解出的凭据编码（`base64(x)+":"`、`base64(RSA-1024(密码))`），可以完整重放/伪造 `auth/index`、`register/submit`、`check/success` 等全部 14 个接口；
3. 唯一真正需要“算”的东西是**密码的 RSA 加密**，而公钥就在 `public_key.pem` 里 —— 加密方向完全可复现。

### 12.5 未完成

`MsacHttpClient.dll` 的 `InitParams` 精确实现（随机源是 `CoCreateGuid` 还是 `GetTickCount`+`rand`）需要 IDA/Ghidra 级别反汇编确认。但**这不影响上述结论**——无论是哪种随机源，都不构成签名校验。

样本与脚本：`scripts/sign_pairs.csv`（67 组 URL↔Sign 配对）、`scripts/sign_brute.py`（爆破器）、`scripts/sig2.py`（分布统计）。
