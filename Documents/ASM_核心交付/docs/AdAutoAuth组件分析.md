# AdAutoAuth 组件分析（AD 域自动登录）

> 来源：`D:\desktop\update\AdAutoAuth.zip`（811,859 B，9 个文件）
> 解包：`ASS_x\vm\AdAutoAuth\`

---

## 一、包内容

| 文件 | 大小 | 说明 |
|---|---:|---|
| `AdLogin.exe` | 216,656 | AD 域自动登录（MD5 `28a46b31856bce3d13e6d3e76bc9b2a4`） |
| `AdLogoff.exe` | 216,656 | AD 域注销（MD5 `1d9f5dead01d5ab0e232eca9d79b08e1`） |
| `AdLogin.ini` | 32 | `[Config] AsmIp=192.168.50.254` |
| `AsmFunctionMgr.dll` | 142,928 | |
| `IsaManage.dll` | 413,264 | 协议栈 |
| `MsacActivex.dll` | 175,696 | |
| `MsacAssLog.dll` | 118,352 | 日志 |
| `MsacCheckDomain.dll` | 130,640 | 域成员校验 |
| `MsacCommon.dll` | 208,464 | |

`AdLogin.exe` 与 `AdLogoff.exe` **大小相同、159,303 字节不同**（0x100 起即分叉）→ 同一份代码编译两个目标，行为由文件名/参数区分。

## 二、导入表（关键）

```
IsaManage.dll        ! IsiGetMainDir            ← 取安装目录
MsacCheckDomain.dll  ! CheckDomainUser         ← 域用户校验
WININET.dll          ! InternetOpenA / HttpOpenRequestA / HttpAddRequestHeadersA
ADVAPI32.dll         ! RegOpenKeyExA / RegQueryValueExA
SHLWAPI.dll          ! StrStrIA
```

自实现 `CheckIsLoginAdDomain` / `AdDomainAuth`（本文件内）。

## 三、HTTP 接口（明文 URL 模板）

```
# 主认证（AD 自动登录）
%s/a/ajax.php?tradecode=net_auth&type=ADAutoLogin&user_name=%s&domain_name=%s&deviceid=%s

# 设备信息
http://%s:%d/a/ajax.php?tradecode=getdeviceinfoprocess&gettype=control&depart_id=0&username=%s&tel=&remark=&po...

# 设备注册
http://%s:%d//a/ajax.php?tradecode=regdevsubmit&depart_id=0&username=%s&tel=&remark=

# 提交（跳过安检）
%s/a/submit.php?is_safecheck=0&deviceid=%s&roleid=%s
```

→ **`is_safecheck=0` 是 AD 自动登录的既定行为**：AD 场景默认跳过安检。

## 四、配置与日志

```
AdLogin.ini  →  [Config] AsmIp=192.168.50.254     ← 出厂默认服务器
日志格式     →  AsmIp:%s,AsmPort%d, g_szServerDownPath:%s, g_szWebUrl:%s
日志文件     →  %s\AsmAssLog.txt   （AsmLogToFile / Call_AsmLogToFile）
域校验       →  %sMsacCheckDomain.dll  →  CheckDomainUser
XML 字段     →  <DomainName>…</DomainName>
```

## 五、PDB 路径泄露

```
e:\lcms\is\4530\asm_14_agent\func\asm\adautoauth\release\AdLogin.pdb
e:\lcms\is\4530\asm_14_agent\func\asm\adautoauth\release\AdLogoff.pdb
..\AsmAssistant\AsmAssistant\Interface.cpp
.\AdAutoAuth.cpp
```

→ 产品内部代号 **`lcms`**，版本分支 `is/4530`，模块路径 `asm_14_agent/func/asm/adautoauth`。

## 六、攻击面

| # | 问题 | 说明 |
|---|---|---|
| 1 | `AsmIp` 明文可改 | `AdLogin.ini` 是本地文件，改 `AsmIp` 即可把 AD 认证指向任意服务器 |
| 2 | `is_safecheck=0` | AD 自动登录路径**默认跳过安检**，是绕过安检的合法入口 |
| 3 | `user_name` / `domain_name` 走 GET | 凭据与域名出现在 URL，可被日志/代理记录 |
| 4 | `deviceid` 由客户端自报 | 可伪造 |
| 5 | 无签名校验 | 整个 zip 走 HTTP `/download/AdAutoAuth.zip`，仅 MD5 |
| 6 | `CheckDomainUser` 结果可绕 | 域校验失败时的分支可被 patch |

## 七、复现

```powershell
Expand-Archive D:\desktop\update\AdAutoAuth.zip -DestinationPath .\AdAutoAuth
# 看 ini
Get-Content .\AdAutoAuth\AdLogin.ini
# 抓 URL
strings .\AdAutoAuth\AdLogin.exe | findstr /i "ajax.php"
```