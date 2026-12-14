# 假 ASM 服务端（协议还原 / 客户端联调）

用 Python + Flask 复刻盈高 ASM 准入服务端的最小可运行实现。

**核心思路：不猜格式，让客户端自己讲。** 所有请求原样落盘到 `requests.jsonl`，以实际收到为准。

---

## 文件

| 文件 | 作用 |
|---|---|
| `fake_asm_server.py` | 服务端本体（Flask，单文件） |
| `start_fake_server.ps1` | 一键启动，可选把 `10.110.125.20` 绑到回环 |
| `stop_fake_server.ps1` | 停止（`-RemoveAlias` 顺带摘掉回环别名） |
| `requests.jsonl` | 抓到的请求（运行后生成） |
| `server.out.log` / `.err` | 进程输出 |

---

## 快速开始

```powershell
# 简单跑（8080，不用管理员）
cd C:\Users\admin\Documents\ASS_x\server
.\start_fake_server.ps1 -Port 8080

# 健康检查
curl.exe http://127.0.0.1:8080/__check

# 看抓到的请求
curl.exe http://127.0.0.1:8080/__log

# 停止
.\stop_fake_server.ps1
```

### 让客户端"无感"连过来（推荐）

客户端配的服务端是 `10.110.125.20`。与其改它的注册表，不如把这个 IP 绑到本机回环：

```powershell
# 管理员 PowerShell
.\start_fake_server.ps1 -BindAlias -Reset

# 等价于
netsh interface ipv4 add address "Loopback Pseudo-Interface 1" 10.110.125.20 255.255.255.255
```

之后客户端一行配置都不用改，它访问 `10.110.125.20:80` 就是打到本机。

收工时：

```powershell
.\stop_fake_server.ps1 -RemoveAlias
```

---

## 三阶段推进

### 阶段 1：采集（先跑通这个）

```powershell
.\start_fake_server.ps1 -BindAlias -Reset
# 然后重建 Ias 服务、启动 AssUI_515（见 本机修复方案.md）
# 客户端一起来就会打一串请求
Get-Content requests.jsonl | ForEach-Object { $_ | ConvertFrom-Json } | Select-Object ts,method,path,body_len
```

这一步要回答的问题：

1. 请求是 **form** 还是 **JSON**？（`Content-Type` 决定）
2. 信封字段的真实拼法（`ASM={...}` 里是 JSON 还是去掉了引号）
3. 有哪些接口是我没枚举到的
4. 心跳频率、并发数

### 阶段 2：补响应（半天）

按 `requests.jsonl` 里出现的顺序，逐个把 `ROUTES` 换成真实结构。结构来源优先级：

```
真实日志  >  客户端解析代码  >  推测
```

已实证的响应样本（在 `IsaAgent.bin` 里）：

```json
// scene/getDeviceScene
{"SceneID":39,"SceneName":"来宾接入场景","Priority":101,"IsAccess":1,
 "IsRegistered":1,"IsAudit":0,"PolicyID":7,"IsInstallClient":0,"IsSafeCheck":0,
 "checkPolicyConfigId":299,"agentInstallConfigId":2,"IsAuth":1,"DeviceID":490496}

// device/envStatus
{"IsInternal":1}

// server/lang
{"Global_lang":"zh","PCLang":"auto","MobileLang":"auto"}
```

### 阶段 3：跑通状态机（1~2 天）

目标是让客户端从「未注册」走到「已认证」：

```
device/info           → 设备已登记
scene/getDeviceScene  → 可接入场景
auth/index            → 返回 Token（客户端会用 RSA 加密密码发来，服务端不解密也能过）
check/success         → 检查通过
```

---

## 已实现的接口

| 路径（省略 `/access/1.0/windows/json/`） | 返回 |
|---|---|
| `scene/getDeviceScene` | 完整场景对象 |
| `device/envStatus` | `{"IsInternal":1}` |
| `device/info` / `netStatus` / `reginfo` | `{"Result":0}` |
| `server/info` / `lang` / `parameter` / `authorization` | 基础信息 |
| `register/submit` | `{"Result":0,"DeviceID":490496}` |
| `depart/default` / `auth/config` / `auth/sceneinfo` | `{"Result":0}` |
| `ztpResource/ztpUserExceed` | `{"Result":0}` |
| `auth/index` | 完整 AuthResponse（含 Token/RoleID/DepartName） |
| `ztpUser/userinfo` | `{"ZtpUser":0}` |
| `check/success` | `{"Result":0}` |
| `/a/ajax.php` | 空成功 |
| `/download/*` | `errcode 21120054 未登录`（复刻真实行为） |
| 其他任意路径 | 空成功（兜底，防止流程卡死） |

---

## 四个必须知道的坑

### ① `threaded=True` 不能省

客户端是**多线程并发**（worker + 心跳）。Flask 默认单线程，一个请求住住，心跳就断，客户端立刻判定"服务器不通"并进入重试风暴。

### ② `errcode` 必须是字符串

```json
{"errcode":"0"}      ✅
{"errcode":0}        ❌
```

真实服务端返回的是字符串，客户端按字符串比较。

### ③ PowerShell 脚本必须带 BOM

`start_fake_server.ps1` / `stop_fake_server.ps1` 含中文，**保存为 UTF-8 with BOM**。PS 5.1 会把无 BOM 的 UTF-8 当 ANSI 读，中文变乱码后引号配对失败，报 `Array index expression is missing`。

### ④ 错误也用 200 返回

```python
@app.errorhandler(Exception)
def _err(e):
    return jresp({}, errcode="500", errmsg=str(e), status=200)
```

用 5xx 会让客户端把服务端判为"不可达"进入重试风暴；用 200 + `errcode!=0` 才是它的正常错误通道。

---

## 观察与调试

```powershell
# 实时看抓包
Get-Content requests.jsonl -Wait -Tail 10

# 只看接口分布
Get-Content requests.jsonl | ForEach-Object { ($_ | ConvertFrom-Json).path } |
    Group-Object | Sort-Object Count -Descending

# 浏览器里看最近 50 条
start http://127.0.0.1:8080/__log
```

---

## 需不需要去内网采集？

| 目标 | 内网 |
|---|---|
| 客户端连上、认证、显示"已认证" | ❌ 不需要，客户端会主动把格式讲出来 |
| 复刻真实策略内容 | ⚠️ 可选，也可以自己编 |
| 拿到服务端 RSA 私钥（解密客户端发来的密码） | ❌ 不需要，服务端可不校验 |
| 验证是否校验服务端证书 | ❌ 已确认纯 HTTP，无证书 |

**内网只影响"内容像不像"，不影响"能不能跑通"。**

---

## 安全提醒

这个服务端会把客户端发来的**明文凭据**（`base64(admin:xxx)`、`base64(RSA(密码))`、`Session-Num`、`Token`）全部写进 `requests.jsonl`。

- 用完删掉 `requests.jsonl`
- 别把它提交到任何仓库
- 抓到的 Token 与真实环境同构，属于敏感数据
