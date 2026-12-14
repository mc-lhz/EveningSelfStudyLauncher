# D:\desktop 新样本分析

> 分析对象：`D:\desktop`（2026-11-28 10:51~10:58 放入）
> 核心价值：**解开了「登录密码 RSA-1024 密钥从哪来」这个悬了 5 天的疑问**

---

## 一、文件夹里有什么

```
D:\desktop\
├── bundle\                    完整客户端树（含 DB 策略、Logs 历史日志）
│   ├── DB\                    ★ 三个策略实体文件
│   │   ├── AsmAssistant\HostFirewallPolicy.txt      11,357 B
│   │   └── Policy\SPolicy_IdentityAuthPolicy_19.txt  35,295 B
│   │       Policy\SPolicy_SecurityCheckPolicy_39.txt 34,590 B
│   ├── Logs\                  ★ 20+ 个历史日志 7z（2025-12 ~ 2026-11-23）
│   ├── IsaAgent.bin           13.5 MB（比之前那份 10.26 MB 更全）
│   ├── AsmAssLog.txt          230 KB
│   ├── Qrc\                   291 文件 / 25.6 MB
│   ├── AssUI / AssUI_Elec / AssUI_Main / AsmHtmlDlg …
│   └── app_server_list.dat    0.7 KB（服务端 404 重定向页）
├── update\                    309 文件 / 1,101 MB —— 完整安装包（同版本）
├── ZBK.zip                    增霸卡（还原卡）软件，与 ASM 无关
├── bundle.zip.001~006         分卷（约 550 MB）
└── update.7z.001~010          分卷（约 997 MB）
```

---

## 二、★ 关键突破：RSA-1024 公钥找到了

### 2.1 之前的疑问

5 天前的结论：

> `public_key.pem` 是 **RSA-2048**
> 登录密码密文是 **128 字节 = RSA-1024**
> **两者不匹配 → 1024 位密钥不在磁盘上**

### 2.2 答案

**密钥不在 dll 里，在策略文件里。**

`SPolicy_IdentityAuthPolicy_19.txt` 的 `<ServerInfoConfig>` 是一个 **base64 编码的 JSON**，里面有个 `pubKey` 字段：

```
-----BEGIN PUBLIC KEY-----
MIGfMA0GCSqGSIb3DQEBAQUAA4GNADCBiQKBgQDFPqW24ExYPn+bu7ahAp6s/Q8e
os9xPfgDkXanJmXy/tCBiinZ/Yven6aMuuPh1ljCp85z1szjoFOas73JeZNFGHof
TPGK8IwL0Qs6xui6M4cEiFjom3gj3EHl3CvznH7cTtR+CKCjzLc5yMXFOcHn0XaY
Kdf6EKiamRHnJYEFOQIDAQAB
-----END PUBLIC KEY-----
```

**`MIGfMA0GCSqGSIb3DQEBAQUAA4GNADCBiQKBgQ` = RSA-1024**

验证结果：

```
key_size       : 1024 bit
e              : 65537
期望密文长度    : 128 字节
学校 password  : base64 172 字符 → 128 字节   ✓ 完全匹配
```

### 2.3 结论

**登录密码的加密链路终于闭合：**

```
服务端 ──下发──► SPolicy_IdentityAuthPolicy (ItemID=19)
                  └─ ServerInfoConfig (base64 JSON)
                      └─ pubKey  ← RSA-1024 公钥（每家部署不同！）
                                    ↓
客户端用这把公钥 RSA/PKCS#1 加密密码 → 128 字节
                                    ↓
POST /access/1.0/windows/json/auth/index  password=<base64>
```

**每台服务端的 pubKey 是不同的**（学校的是 `C9/tLZaAC54VgI...` 开头，本机测试环境是 `DFPqW24ExYPn+bu7...` 开头）——所以密钥必须由服务端下发，不可能硬编码。

**`public_key.pem`（2048 位）是另一条链路的密钥**（ZTP/SPA 或其它），与登录密码无关。

---

## 三、★ 学校真实策略（三份文件全解）

### 3.1 `SPolicy_SecurityCheckPolicy_39.txt` — 安全检查策略

```
ItemID    : 39
ItemTime  : 2026-09-10 12:40:45
PolicyId  : 5
SafetyMonitor : 0     （不强制安全监控）
IsPrompt      : 0
FastCheck     : 0
```

**只有 3 个检查项：**

| ItemID | InsideName | Key | IsAutoRepair | CheckPeriod |
|---|---|---|---|---|
| **68** | **`CheckAntiVirusSoft`** | **Yes** | **1** | **43200s（12h）** |
| 42 | `CheckSoftInstallStat_linux` | No | — | — |
| 49 | `CheckProcessMustRun_linux` | No | — | — |

后两个带 `_linux` 后缀，**只在 Linux 终端上生效**，Windows 端实际只有一项：**杀软检查**。

### 3.2 ★ 杀软检查的真实配置（31 个候选项）

`CheckAntiVirusSoft` 里配了 **31 个杀软**，但 `IsCheck` 只有一个是 `Yes`：

| # | IsCheck | 杀软 | 版本要求 | 病毒库 |
|---|---|---|---|---|
| **21** | **Yes** | **360杀毒** | > 1.0 | **< 1999 天** |
| 1 | No | 景云杀毒 | > 1.0 | < 15 天 |
| 2 | No | 腾讯御点 | > 1.0 | < 15 天 |
| 3 | No | 安恒主机卫士 | > 1.0 | < 15 天 |
| 4 | No | 深信服EDR | > 1.0 | < 15 天 |
| 5 | No | 腾讯电脑管家 | > 1.0 | < 15 天 |
| 6 | No | Sophos | > 1.0 | < 15 天 |
| 7 | No | 火绒安全 | > 1.0 | < 15 天 |
| 8~20 | No | 安天/天融信/百度/赛门铁克/瑞星/瑞星ESM/McAfee/卡巴/金山/江民/Kill/NOD32/MSE | > 1.0 | < 15 天 |
| 22~30 | No | 天擎/亚信/小红伞/可牛/Avast/AVG/微点/LANDesk/**Windows Defender** | > 1.0 | < 15 天 |
| 31 | No | 通用杀毒软件 | — | `IsRuning=No`（不检查是否运行）|

**两个关键点：**

1. **只认「360杀毒」** —— 火绒、卡巴、Defender、深信服 EDR 全都不算
2. **病毒库容忍 1999 天**（约 5.5 年）—— 而其它项都是 15 天。**等于不查病毒库**

**这解释了之前的发现**：日志里 ASM 反复下载 `Ent_360EPP644723310`（360 企业版 EPP），因为策略就要求 360。

### 3.3 `SPolicy_IdentityAuthPolicy_19.txt` — 身份认证策略

```
ItemID     : 19
ItemTime   : 2026-11-14 00:25:52
AllowAuthType  : User|Guest        （允许账户认证 + 访客）
DefaultAuthType: User
EffTime        : 15                （认证有效期 15 分钟？）
ClientSaveName : 1                 （客户端记住用户名）
ClientSavePass : 0                 （不记住密码）
IsClientAuth   : 1
```

**认证方式别名**（`AuthServer.AliasName`）：

```xml
<InsideName>Other</InsideName>
<AliasName>厦门I教育平台认证</AliasName>
<IsPrefer>1</IsPrefer>
```

**改密入口**：`/a/changePass.php`（`IsChangePassword=0`，未启用）

**UKey 配置**：

```
Ukey_VID : 096e      （FIDO/U2F 厂商 ID）
Ukey_PID : 0703
HowLongNotInsert : 9999999999999   （几乎等于永不要求插入）
IsUkey / PIN / CertValid / SyncOU / Onsoftauth : 全部 0
```

**访客配置**：

```
NetCode=1   （允许网络码）
QrCode=1    （允许扫码）
SmsState=0  （不允许短信）
GuestApplySelf=0
```

**★ ZTP / SPA 端点（完整）**：

| 项 | 内网 | 外网 |
|---|---|---|
| ControllerAddr | **10.110.125.20** | **10.110.125.20** |
| ControllerAddrIPv6 | **fc00:0:0:1011::20** | **fc00:0:0:1011::20** |
| **ControllerPort** | **37527** | **37527** |
| WebAddr | 10.110.125.20 | 10.110.125.20 |
| **WebPort** | **80** | **17441** |
| **WebProtocol** | **http** | **https** |
| **SPAPort** | **17442** | **17442** |
| UseCtrlEx / UseWebEx | 0 | 0 |

**这彻底确认了 5 天前的 pcap 结论**：

- `37527` = ZTP Controller（SPA 通道）✓
- `17441` = 外网 HTTPS ✓
- `17442` = SPA 端口（注册表 `SPAPort=dword:0x4422` 就是它）✓
- `fc00:0:0:1011::20` = 服务端 IPv6 ✓

### 3.4 `HostFirewallPolicy.txt` — 主机防火墙策略

```
TradeCode      : GetHostFirewallPolicy
AgentID        : 78709
IsOpen         : 0      ← 策略本身关闭
IsOfflineOpen  : 0
IsOpenIsolate  : 0      ← 不启用网络隔离
AccessDomains  : 169 条（去重 127 条）
```

**AccessDomains 里包含**：

```
0.0.0.0-255.255.255.255      ← ★ 全放行
10.110.82.229-10.110.82.229  （360 分发节点）
10.110.68.93 / 10.110.68.225
120.39.197.148~155 / 179~180 （福建电信段）
……共 127 条去重后
```

**新增的 `NewAccessDomains` 字段支持 IPv6**：

```
|0.0.0.0-255.255.255.255#*#IPv4|::-ffff:ffff:...:ffff#*#IPv6|...
```

**虽然 `IsOpen=0`（此策略未启用），但只要开启，白名单里第一条就是「全网放行」** —— 这是一个配置陷阱：开启隔离后实际什么都不会拦。

---

## 四、`ServerInfoConfig` 完整解码（23730 字节 JSON）

这是策略里最深的一层，等于**服务端下发给客户端的全部运行时配置**。

### 4.1 组织与产品信息

```json
"ADMINISTRATORINFO": {
  "Title": "厦门市教育城域网入网认证",
  "CompanyName": "厦门市教育局",
  "LoginType": "General",
  "RadiusPort": "1812",
  "RadiusKeys": "msackey",
  "SetTimeOut": "20",
  "PasswordLength": "8",
  "PasswordOverdueDays": "90",
  "NumsLimit": "5", "TimesLimit": "15", "TimesUnit": "5", "LimitYN": "1"
},
"PRODUCTINFO": {
  "name": "盈高入网规范管理系统",
  "companyname": "杭州盈高科技有限公司",
  "tel": "0571-88271902",
  "site": "http://www.infogo.com.cn",
  "supportMial": "support@infogo.com.cn"
}
```

**注意 `PRODUCTINFO.companyname` = 杭州盈高科技有限公司**（不是厦门本地厂商，是产品原厂）。

### 4.2 网络与外部链接

```json
"RE_URL":      "http://10.110.125.20/",
"ControlUrl":  "http://10.110.125.20",
"protocol":    "http:",
"BRIDGE_TYPE": "rbridge",
"OPENNAT":     "1",
"NATIP":       "10.112.0.23, 10.111.210.134, 10.111.210.140,
                10.110.250.51/101/105/115/129/173, 10.111.135.5, 10.112.165.254",
"iOS_URL":     "itms-services://?action=download-manifest&url=
                https://mdm.infogo.com.cn/asm_ios_ipas/6_0_6039_3746_LTS02_SP5/asm.plist
"customlink": {
  "registerAccount":  "https://www.xmedu.cn/oauthapi/edu_identitySelect",
  "forgotpassword":   "https://www.xmedu.cn/oauthapi/edu_personalGetPwd"
},
"mobile.IosApp_Address": "https://apps.apple.com/cn/app/nac-client/id1089804682"
```

**`NATIP` 这 11 个地址就是学校的 NAT 出口池** —— 客户端据此判断自己是不是从外网接入（决定用 17441/https 还是 80/http）。

### 4.3 认证参数

```json
"AUTHPARAM": { "AllowAuthType": ["User"], "DefaultAuthType": "User", "verifyCode": "0" }
"mobile":    { "AuthIP": "10.112.234.200-10.112.234.205", "verifyCode": "0" }
"ZTP":       { "VpnType": "proxy" }
"SSO":       { "State": "0" }
"User":      { "AuthServer": "Other", "MFAServer": "Close" }
```

**注意**：`AUTHPARAM.AllowAuthType` 只有 `["User"]`，**但策略 XML 的 `BaseConfig` 是 `User|Guest`** —— 两处不一致，说明 `ServerInfoConfig` 是**更新的一次快照**（访客认证已被关掉）。

### 4.4 客户端提示语（`CLIENTCHECK`，94 个字段）

包含全部 UI 文案，例如：

```
"PromptWords1": "您的设备完全符合检查规则，可以正常使用网络了！"
"PromptWords3": "您的设备存在严重的安全问题，根据我单位的安全管理规范，
                 已经限制您使用网络，请立即进行修复以便正常使用网络。"
"RequireUser":  "1|使用人|请填真实姓名，16个字符|Default"
"RequireDep":   "1|所属部门|请点击输入或选择部门|||"
"RegisterAudit": "1"      ← 注册需审核
```

**`RequireExpand_1` = "0|学校名称|text||例如，集美中学|Default"** —— 这是为教学场景定制的字段。

---

## 五、`bundle\Logs\` —— 20+ 个历史日志

按时间倒序（7z 压缩，每个约 1.1~1.2 MB）：

```
2026-11-23  2026-11-19  2026-11-16  2026-11-11  2026-11-06
2026-11-02  2026-10-28  2026-10-23  2026-10-15  2026-10-08
2026-09-24  2026-09-17  2026-09-09  2026-09-03
2026-01-27  2026-01-16  2026-01-06
2025-12-24  2025-12-15 …
```

**这是客户端的自动日志轮转**（每 5~10 天打包一次），**跨度接近一年**。

**价值**：每一份都是当时完整的运行日志，可以做**时间序列分析**：
- 策略变更历史
- 服务端地址变更
- 升级记录
- 故障时间点

---

## 六、`update\` —— 完整安装包（309 文件 / 1.1 GB）

**版本与已安装的一致**：

```
AsmAssistant.exe   5, 2, 0, 103
IsaSvc.dll         5, 2, 0, 48
AssUI_515.exe      6039.3746.0.4   ProductName = 入网小助手
AsmConsole.exe     1, 0, 0, 11     CompanyName = infogo
```

**比已安装目录多出来的东西**：

| 文件 | 说明 |
|---|---|
| `AdAutoAuth.zip` 792 KB | AD 自动认证组件（已安装目录没有） |
| `AsmFuncView2.exe` 5,450 KB | 功能视图 v2（新） |
| `AsmEapTtlsUI_x86.dll` 4,366 KB | 802.1x EAP-TTLS UI（x86） |
| `AsmCDROMOpt.exe` 138 KB | 光驱控制（防刻录） |
| `7zn.exe` 462 KB | 另一个 7z 变体 |
| `public_key.pem` 0.4 KB | 2048 位公钥 |

**`update\` 里没有 `IsdTdi.sys`** —— 驱动是单独分发的（在 `drv\` 目录或安装包另一处）。

---

## 七、`ZBK.zip` —— 另一个产品（增霸卡）

```
ZBK\
├── Iccdrv.sys            54.3 KB   ← 硬盘还原卡驱动
├── DrvInstall.dll        85.0 KB
├── LoginMan.exe         331 KB     ← 登录管理
├── ModifyIPService.exe  478 KB     ← 改 IP 服务
├── LocalSet.exe         342 KB     ← 本地设置
├── UpdateImage.exe      361 KB     ← 镜像更新
├── ShowBuffer.exe       368 KB
├── Uninstall.exe         63 KB
├── LangChs/Cht/Eng.dll
└── Install.log
```

**`Iccdrv.sys` + `UpdateImage.exe` + `ShowBuffer.exe` 是典型的硬盘还原卡（增霸卡）**——机房管理软件，与 ASM 准入是**两套独立产品**，只是都装在学校的机器上。

**价值有限**，除非要研究机房还原卡。

---

## 八、与之前结论的对照

| 项 | 之前结论 | 本文件夹验证 |
|---|---|---|
| 登录密码 RSA 密钥来源 | ❓ 不明（dll 里找不到） | ✅ **策略 `pubKey` 下发，RSA-1024** |
| `public_key.pem` 用途 | ❓ 2048 位不匹配 | 确认与登录密码**无关** |
| 37527 端口 | ZTP Controller | ✅ 确认（`ControllerPortEx/In=37527`） |
| 17442 SPA 端口 | 注册表推断 | ✅ 确认（`SPAPortIn/Ex=17442`） |
| 17441 | 外网 HTTPS | ✅ 确认（`WebPortEx=17441`） |
| 服务端 IPv6 | `fc00:0:0:1011::20` | ✅ 确认 |
| 杀软检查 | 5 层来源 | ✅ **策略只勾 360，病毒库 1999 天** |
| 策略项数量 | 学校 5 项 | 本次拿到 3 份实体（19/39 + HostFirewall） |
| 断网驱动 | IsdTdi 11 个 IOCTL | 本文件夹无驱动文件 |

---

## 九、这份样本的剩余价值

### 已榨干的部分

| 项 | 完成度 |
|---|---|
| **RSA-1024 密钥来源** | **100%（本次解决）** |
| 策略结构（认证/安检/防火墙） | 95% |
| ZTP/SPA 端点参数 | 100% |
| 杀软检查配置 | 100% |

### 还能挖的

| 项 | 价值 | 成本 |
|---|---|---|
| **20+ 个历史日志 7z** | 中高（近一年行为时间线） | 解压 + grep，1~2 小时 |
| `bundle\IsaAgent.bin` 13.5 MB | 中（比 10.26 MB 那份更全） | 已有分析脚本，30 分钟 |
| `update\AdAutoAuth.zip` | 中（AD 自动认证，新组件） | 解压分析，1 小时 |
| `update\AsmFuncView2.exe` | 低 | — |
| `ZBK.zip`（增霸卡） | 低（另一个产品） | — |
| `update` 分卷 vs `update\` 一致性 | 低 | — |

### 结论

**这份样本最大的贡献是把「密码加密密钥」这条链彻底闭合。**

至此，ASM 客户端的**认证全链路**已经 100% 可复现：

```
1. 客户端启动 → GET server/info、server/parameter
2. 服务端下发 SPolicy_IdentityAuthPolicy(19)
   └─ ServerInfoConfig → pubKey (RSA-1024) + 全部端点/文案
3. GET device/netStatus → Token
4. POST auth/index: user_name=base64(手机号)+":"  password=RSA1024(明文)
5. 服务端返回新 Token + 用户信息
6. POST check/success → 安检通过
7. 入网
```

**有了 `pubKey` 和目标机器的密文，理论上可以用私钥解出明文密码** —— 私钥在服务端（`10.110.125.20`）。

---

## 十、产出文件

```
C:\Users\admin\Documents\ASS_x\school_data\
├── SPolicy_SecurityCheckPolicy_39.xml   （GBK→UTF-8，34,316 字符）
├── SPolicy_IdentityAuthPolicy_19.xml    （GBK→UTF-8）
├── HostFirewallPolicy.xml               （GBK→UTF-8）
├── ServerInfoConfig.json                （base64 解码后的完整 JSON）
└── server_pubkey.pem                    （本机测试环境的 RSA-1024 公钥）
```