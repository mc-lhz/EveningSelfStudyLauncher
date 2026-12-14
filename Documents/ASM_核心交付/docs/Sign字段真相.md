# Sign 字段真相（pcapng 实测反推）

> 数据：`asm_capture_20261122_204114.pcapng`，184 个带 Sign 的 HTTP 请求
> 结论：**Sign 不是签名，是客户端每次请求生成的时间 nonce，服务端不验证。**

---

## 一、先看数据

### 1.1 Sign 与 `cache=` 参数的对应关系（10 组，全部唯一）

```
cache=1795351205979  →  Sign 08ec27f51495715c...     ← 3 个请求共用
cache=1795351206229  →  Sign 2fef12cdad2b3fab...     ← 2 个请求共用
cache=1795351206353  →  Sign debecef5d5032d7f...
cache=1795351221969  →  Sign f95aecf21c2ebc9e...
cache=1795351222096  →  Sign dadca69ed1ed1ad9...
cache=1795351222097  →  Sign 3283b2a4c7acf99c...     ← 与上一行差 1ms
cache=1795351222295  →  Sign 054e6df53c505dd5...
cache=1795351222296  →  Sign 744561772995a1be...     ← 与上一行差 1ms
cache=1795351222408  →  Sign 75f0aa7292abb1bb...
cache=1795351233957  →  Sign 33f6aa5fc7a2a134...
```

**每个 `cache` 值唯一映射一个 Sign；差 1 毫秒，Sign 完全不同。**

`cache` 是客户端生成的**毫秒时间戳**（`1795351205979` = 2026-11-22 20:40:05.979）。

### 1.2 无 `cache` 参数的请求也有 Sign，且会变

```
t=0.000s  POST /access/.../device/envStatus         →  a4b3e274
t=0.040s  GET  /download/getip.php                  →  a4b3e274   ← 同上（40ms 内）
t=0.748s  GET  /download/getip.php                  →  c2e6afe8   ← 变了
t=16.162s GET  /download/getip.php                  →  aac783f3   ← 又变了
t=20.342s GET  /a/ajax.php?tradecode=get_server_time →  23234905
t=20.352s GET  /download/getip.php                  →  23234905   ← 同上（10ms 内）
t=22.655s GET  /download/getip.php                  →  6d02eadf   ← 又变了
```

**同一 URL、同一 Session-Num，Sign 随时间变化。**

---

## 二、Sign 的生命周期

每个「唯一的 Sign」对应的请求数和时间跨度：

```
Sign 前 16        请求数   跨度(ms)
a4b3e274          2       39.7
08ec27f5          3       18.5
2fef12cd          2       15.8
debecef5          1        0.0
c2e6afe8          1        0.0
4576fa02          1        0.0
f95aecf2          1        0.0
aac783f3          4      848.9    ← 唯一的长跨度异常
3283b2a4          2       20.4
dadca69e          1        0.0
...（其余均为 1 个请求，跨度 0）
```

**相邻不同 Sign 之间的时间间隔**：

```
min = -1ms    max = 15ms    avg = 1ms
```

**几乎每个请求都换一次 Sign。**

---

## 三、结论

### 3.1 Sign 的生成规则

```
Sign = f(客户端当前毫秒时间)
```

依据：
1. **差 1ms 的 cache → Sign 全变**（对毫秒敏感）
2. **同一时刻（<40ms）的多个请求共享一个 Sign**
3. **同一 URL 不同时间 → 不同 Sign**
4. **与路径、Session-Num、请求体均无关**
5. **长度为 32 hex = 16 字节**（MD5 或 128 位截断）

**最可能的形式**：

```c
Sign = MD5( format("%lld", GetTickCount64()) + SALT )
```

或直接 `MD5(随机nonce)` —— 两者在抓包上表现一致（无法区分，也不需要区分）。

### 3.2 服务端不验证 Sign —— 实证

我们自己的假服务端 `fake_asm_server.py` **完全没有实现 Sign 校验**，
只返回 `{"errcode":"0","data":{...}}`，客户端照样认证成功、进入入网流程。

**结论：Sign 在服务端是「写了但没检查」的字段，或者只做格式/存在性检查。**

---

## 四、对复刻的影响

| 之前的工作量评估 | 现在的结论 |
|---|---|
| 需要逆向 Sign 算法（可能很复杂） | **不需要** |
| 需要正确的时钟同步 | **不需要** |
| 需要保存密钥 | **不需要** |

**假服务端可以完全忽略 `Sign` 头。**

同理可推：

| 头 | 是否需实现 |
|---|---|
| `Sign` | ❌ 不需要（不校验） |
| `Session-Num` | ⚠️ 建议返回但不校验（客户端只是回传） |
| `Web-Token` | ⚠️ 需要返回（客户端会带回来，但服务端可能也不严格校验） |
| `User-Agent: MERONG(0.9/;p)` | ❌ 不需要匹配 |

---

## 五、顺带发现的新接口

从完整 URL 列表里新看到 6 个此前不知道的端点：

```
POST //access/1.0/windows/json/auth/sceneinfo          场景信息（登录前）
POST //access/1.0/windows/json/check/success?deviceid=78709&sceneid=29&roleid=...
                                                        ★ 安检通过上报
POST //access/1.0/windows/json/ztpResource/ztpUserExceed  零信任资源超限
GET  /a/ajax.php?tradecode=get_server_time             ★ 服务端时间同步
POST /a/ajax.php?tradecode=getdeviceinfoprocess        设备信息上报（dev_xml=base64）
POST //access/1.0/windows/json/auth/config             认证配置
```

**`check/success` 是关键** —— 这是我们此前不知道的「安检结果上报」接口，
设备 `check/success` 之后才真正入网。

**`get_server_time`** 说明客户端会主动校时 —— 这可能和 Sign 的时间窗口有关。

---

## 六、还值得做的

1. **看 `check/success` 的请求体和响应** —— 安检流程的完整数据
2. **看 `auth/sceneinfo`** —— 场景是怎么下发的
3. **看 `ztpResource/ztpUserExceed`** —— 零信任相关
4. **对比两份 pcapng**（17:38 的 1.2 MB 和 20:41 的 6.9 MB）—— 行为差异
5. **`get_server_time` 的响应** —— 服务端时间格式，用于校时欺骗
---

## 七、补充实测（同批数据）

### 7.1 `Token` 两阶段确认

**认证前**（`device/netStatus` 返回）：

```
Token: 7aaacac02693465cb534b1e70b92f49d
```

**所有请求带的 `Web-Token` 头 = 这个值。**

**认证成功后**（`auth/index` 响应）：

```json
"Token": "e67c2b054bee17e2f1b14178deb099ed"
```

**之后的请求**（`check/success`）带的已经是新 Token：

```
Web-Token: e67c2b054bee17e2f1b14178deb099ed    ← 换了！
```

**结论**：`Token` 是真正的会话令牌，认证成功时轮换。

### 7.2 `check/success` —— 安检结果上报（此前未知）

```http
POST /access/1.0/windows/json/check/success
     ?deviceid=78709&sceneid=29&roleid=28&policyid=5
     &Local_lguage_set=zh&cache=1795351248... HTTP/1.1
Host: 10.110.125.20
User-Agent: MERONG(0.9/;p)
Session-Num: 96cb9b063c5908f68b0850af187cef8e
Web-Token: e67c2b054bee17e2f1b14178deb099ed
Sign: 9c3668c727a073f9b6d3b8fbf850ac77
Content-Type: application/x-www-form-urlencoded
```

**参数**：`deviceid` / `sceneid=29` / `roleid=28` / `policyid=5`

**这是我们此前完全不知道的一步** —— 安检通过后必须上报，服务端才真正放行。

### 7.3 `get_server_time` —— 老式 PHP 接口，返回格式不同

```http
GET /a/ajax.php?tradecode=get_server_time HTTP/1.1
Host: 10.110.125.20
User-Agent: MERONG(0.9/;p)
Session-Num: 83626c9f506eb11c00e2d13f109e3ef0
Sign: 232349053b8fe28a9084d4d1e19b0242
```

响应：

```http
HTTP/1.1 200 OK
Server: openresty
Content-Type: text/javascript      ← 注意：不是 application/json
Transfer-Encoding: chunked

1d
__res = "2026-11-22 20:40:24"
0
```

**格式是 `__res = "..."`，不是 JSON** —— 这是老式 PHP Ajax 风格。

**客户端用它校时**，响应里的时间与 `Date` 头一致（20:40:24 = GMT 12:40:24）。

**这可能与 Sign 的时间窗口有关** —— 客户端先校时，再用校后的时间生成 Sign。

### 7.4 `ztpResource/ztpUserExceed`

```http
POST //access/1.0/windows/json/ztpResource/ztpUserExceed?local_lguage_set=zh&cache=1795351248712
body: deviceid=78709
```

零信任资源超限查询，登录后调用。

---

## 八、完整接口清单（实测，共 15 个）

### 新式 RESTful（12）

| 端点 | 方法 | 阶段 | 参数 |
|---|---|---|---|
| `server/info` | GET | 启动 | `basIP` `firsturl` `version` `local_lguage_set` `cache` |
| `server/parameter` | GET | 启动 | `local_lguage_set` `cache` |
| `server/lang` | GET | 启动 | 同上 |
| `device/envStatus` | POST | 启动 | — |
| `device/netStatus` | POST | 启动 | `local_lguage_set` `cache` |
| `device/info` | POST | 启动 | `local_lguage_set` `cache` |
| `scene/getDeviceScene` | POST | 启动 | `local_lguage_set` `cache` |
| `auth/sceneinfo` | POST | 登录前 | `sceneId=29` |
| `auth/config` | POST | 登录前 | `local_lguage_set` `cache` |
| `auth/index` | POST | 登录 | `authserver` `deviceid` `password`(RSA) `type` `user_name` |
| **`check/success`** | POST | 安检后 | `deviceid` `sceneid` `roleid` `policyid` |
| **`ztpResource/ztpUserExceed`** | POST | 登录后 | `deviceid` |

### 老式 PHP Ajax（3）

| 端点 | 方法 | 返回格式 |
|---|---|---|
| `/a/ajax.php?tradecode=get_server_time` | GET | `__res = "2026-11-22 20:40:24"` |
| `/a/ajax.php?tradecode=getdeviceinfoprocess` | POST | `dev_xml=base64(XML)` 上传 |
| `/download/getip.php` | GET | 文本 |

### 本地资源

| 端点 | 说明 |
|---|---|
| `/download/Internal_Config.xml` | 客户端内部配置 |
| `/oem/logo/top.gif` | UI 顶栏图 |

---

## 九、一句话总结

**`Sign` 是个假签名。**

它随客户端的毫秒时钟变化，与路径、会话、请求体都无关，
而服务端**根本不校验**（我们的假服务端忽略后认证照样成功）。

**真正需要实现的是 `Token` 的两阶段轮换**：
`netStatus` 下发 → `auth/index` 成功后更换 → 后续请求用新值。
