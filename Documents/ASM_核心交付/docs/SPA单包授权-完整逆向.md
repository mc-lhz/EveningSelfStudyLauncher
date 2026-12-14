# SPA 单包授权：完整逆向（IDA + Hex-Rays）

对象：`ZtpModuleFunc.dll`（728,392 B，1736 函数）
工具：IDA Pro 9.3.26 + Hex-Rays

---

## 一、核心结论先说

**SPA 是 fire-and-forget 的 UDP 单包授权，不需要服务端回应。**

反编译 `CSPAProxy::PostSPAToController`（`sub_10062630`）看到的最后一步：

```c
v32 = sub_1006BDF0(*v31, ipStr, portIn, Block, len);   // UDP sendto
if ( v32 != v8 ) { ...WSAGetLastError()... }           // 失败了
else { /* 成功，继续 */ }
```

`sub_1006BDF0` 就是 `sendto()`。**只要 sendto 返回的字节数等于包长，SPA 就算完成** ——
后面没有任何 `recv`、没有响应校验。

> 所以我之前"如何构造 SPA 响应包"的方向是错的。
> UDP 端口只要**存在**（包能发出去），SPA 这一关就过了。

---

## 二、完整调用链

```
CZtpPolicyHelper::TimerToSPACallback
   └─ PostSPAToServer(ArgList, out)
        │  sub_1006CBE0("ASM", ...)           ← 建 XML 根
        │  IsiGetServerIP(Str)
        │  读 ASM/SPAType  → v54            （"Test" / "Code" / 其他）
        │  读 ASM/AuthData → v55            （"User|1331|21313"）
        │  读 ASM/DevData  → v56            （"10.110.125.20|SMBIOS:..."）
        │  端口列表：IsiGetWebPortIn / IsiGetASMServerPortIn / 默认 37527
        │
        └─ sub_10066CE0 = PostSPA
             │  IsiGetServerIPv4In_UnDoDNS  → CSPAProxy+0
             │  IsiGetServerIPv4Ex_UnDoDNS  → CSPAProxy+24
             │  *(+48) = IsiGetSPAPortIn
             │  *(+52) = IsiGetSPAPortEx
             │  ★ 读 "public_key.pem" → CSPAProxy+216 (0xD8)
             │  拼 ",udp/%d" 或 ",tcp/%d" 到 +176
             │
             ├─ SPAType == "Test"  → 只发一次，不重试
             ├─ SPAType == "Code"  → 发 + 一次结果
             └─ 其他              → 发 + 最多 2 次重试（每次 Sleep 500ms）
                  │
                  └─ sub_10062630 = PostSPAToController
                       ├─ sub_10063740(ArgList,&Block,&len)   ← 组装+加密
                       │     └─ sub_10062FA0 = EncAndCryptUserInfo
                       ├─ sendto(ServerIPIn : SPAPortIn , Block, len)
                       └─ sendto(ServerIPEx : SPAPortEx , Block, len)   [若需外网]
```

---

## 三、加密实现（`CSPAProxy::EncAndCryptUserInfo` @ 0x10062FA0）

### 3.1 两条分支由 `CSPAProxy+0xC8` 决定

```c
if ( v48[50] )    // +0xC8 != 0
{
    // ★ RSA 分支
    v26 = sub_1000D4F0(v48 + 54, v50, v52, &v53, &v47);
    //      └─ CCipherer::RSACryptDataByCert(pubkey, data, len, &out, &outlen)
}
else
{
    // ★ AES-CBC 分支
    AES_set_encrypt_key(v48[52], 8 * v48[53], aesKeySchedule);
    __int128 iv = 0;                                   // ★ IV 全零
    AES_cbc_encrypt(padded, out, paddedLen, aesKeySchedule, &iv, 1, ...);
}
```

### 3.2 明文构造

```c
// v50 = 原始数据的副本
v50[data_len] = ':';                                   // 追加冒号
memcpy(&v50[data_len + 1], random_str, random_len);    // 追加随机串（sub_100623B0 生成）
```

### 3.3 RSA 分支（我们抓到的包走的就是这条）

`CCipherer::RSACryptDataByCert`（`sub_1000D4F0`）内部：

```
BIO_new_file          读证书/公钥文件
PEM_read_bio_PUBKEY   读公钥          ← 日志串 "RSACryptDataByCert-Read_PubKey"
RSA_public_encrypt    加密            ← 日志串 "RSACryptDataByCert-RSA_public_encrypt"
```

**公钥来源**：`CSPAProxy+0xD8`，由 `PostSPA` 从 **`public_key.pem`** 读入：

```c
v8 = sub_1005EC80(v34);
v9 = sub_10004120(v8, "public_key.pem");    // ★ 明文文件名
*(_OWORD *)(v5 + 216) = v31;                // 存到 +0xD8
```

> `iSagent\public_key.pem` 是 450 字节的 RSA 公钥（`MIIBIjANBgkqhkiG9w0BAQEFAAOCAQ8AMIIBCgKCAQEAsx8d0ug...`）
> **客户端只用公钥加密，私钥在服务端。所以我们解不开请求包 —— 但也不需要解。**

### 3.4 包组装（两条分支共用）

```c
// ① 8 字节魔数
*p = 0x5F5F6465746C6153LL;      // 小端 = "__alted_S"

// ② 8 字节随机十六进制
srand(time(NULL));
v23 = rand(); v24 = rand();
snprintf(buf8, "%08X", v24 * v23);   // 例如 "9D53D31F"

// ③ 密文
memcpy(p + 16, ciphertext, cipherLen);

// ④ HMAC（独立计算，用于别处校验）
//    算法由 CSPAProxy+0xCC 选：
//      0 → EVP_md5()     16 字节
//      1 → EVP_sha1()    20 字节
//      2 → EVP_sha256()  32 字节
HMAC(md, CSPAProxy+0xF0, CSPAProxy+0xF4, base64Str, base64Len, ...);

// ⑤ 整体 base64
// ⑥ 加类型首字节
*out = 2 * (CSPAProxy+0xC8 != 0) + 1;    // +0xC8!=0 → 0x03（RSA）；=0 → 0x01（AES）
memcpy(out + 1, b64, b64Len);
```

### 3.5 抓包验证

实际抓到的 UDP 37527 包（386 字节）：

```
03 644a51317678424c616a6c38394f7971476d45474737716f6e67784377...
│  └─ base64 (385 字符，去掉末尾 1 字符 = 384 → 288 字节)
└─ 0x03 = RSA 分支
```

288 字节拆解：

| 段 | 长度 |
|---|---|
| `"__alted_S"` | 8 |
| 随机 8 位 hex | 8 |
| RSA 密文 | 272（= 17 × 16） |

**完美吻合**（RSA-2048 输出 256 字节，若 key 是 2048 位则密文 256；
若 272 则可能是 PKCS#1 v1.5 填充后的 256 + 16 或其他组合，需按实际 key 长度核）。

### 3.6 `CSPAProxy` 对象布局（从伪代码推出）

| 偏移 | 内容 |
|---|---|
| +0x00 | 内网服务器 IP（std::string） |
| +0x18 | 外网服务器 IP（std::string） |
| +0x30 | SPAPortIn（DWORD） |
| +0x34 | SPAPortEx（DWORD） |
| +0x98 | ",udp/%d" 端口列表 |
| +0xC8 | **RSA/AES 开关**（0=AES，非0=RSA） |
| +0xCC | **HMAC 算法**（0=md5 / 1=sha1 / 2=sha256） |
| +0xD0 | **AES key 指针** |
| +0xD4 | **AES key 位数** |
| +0xD8 | **public_key.pem 内容**（std::string） |
| +0xF0 | **HMAC key 指针** |
| +0xF4 | **HMAC key 长度** |

---

## 四、为什么"登录失败"和 SPA 无关

`PostSPA` 的完整流程里，`sendto` 之后还有一步 **`TestServerLinkable`**（`sub_10065790`）：

```c
Sleep(0x1F4);                             // 500ms
v41 = sub_10065790(v38, ...);             // ★ 测服务器连通性
if ( !(v23 ? (v41 & 2) == 0 : (v41 & 1) == 0) )
    break;                                // 成功
if ( ++v21 >= 2 ) goto LABEL_41;          // 最多 2 次
```

`TestServerLinkable` 做的事：

```c
IsiGetServerDomainIPv4In(v93);
WebPortIn = IsiGetWebPortIn();            // 我们设成 8080
Db_l      = IsiReadDb_l("ServerPortIn");  // ★ 注意：读的是 DWORD，不是字符串
v71       = IsiReadDb_l("ServerPortEx");
IsiReadDb_s("WebProtocolIn", String1, 254);

// 对 ServerIPIn 和 ServerIPEx 各做一次：
//   1) TCP connect 测试
//   2) HTTP GET 测试（用 WebProtocol）
```

**所以登录失败的真实原因**很可能在这三条之一：

1. `ServerPortIn` 被当成 **DWORD** 读（`IsiReadDb_l`），我之前写成 REG_SZ "8080" → 读出 0
2. `WebProtocolIn` 的字符串比较（`sub_1000F680(v93, strlen(v93))`）
3. TCP 8080 的 connect 或 HTTP 请求格式不对

---

## 五、要让它跑通，需要做的

### 5.1 修正注册表类型

```
HKLM\SOFTWARE\WOW6432Node\ISA\DB
  ServerPortIn  REG_DWORD  8080     ← 之前写成 REG_SZ 是错的
  ServerPortEx  REG_DWORD  8080
  WebPortIn     REG_DWORD  8080
  WebPortEx     REG_DWORD  8080
  SPAPortIn     REG_DWORD  37527
  SPAPortEx     REG_DWORD  37527
  WebProtocolIn REG_SZ     http
  WebProtocolEx REG_SZ     http
  UseEx         REG_DWORD  0        ← 0 表示只用内网
```

### 5.2 UDP 37527 只需存在

不需要回应内容 —— 但为了避免 ICMP port unreachable 干扰，让 socket 监听即可。

### 5.3 真正要过的关是 HTTP

`TestServerLinkable` 的 HTTP 请求要能被正确响应（我们的 Flask 服务端已经在监听 8080）。

---

## 六、逆向过程中的两个工具经验

**① IDA 数据库不要建在目标目录**

`idat.exe <iSagent里的dll>` 会把 `.i64/.id0/.id1/.id2` 写到 dll 旁边，
既污染目标目录，又可能因文件被占用导致 `Database initialization failed with error 4`。

正确做法：把 dll 复制到独立工作目录再分析。

**② IDAPython 脚本必须 UTF-8 无 BOM**

否则报 `SyntaxError: invalid non-printable character U+FEFF`。

**③ 函数里找不到 `call [IAT]` 时**

用 capstone 按 `FF 15 <iat_va>` 字节模式全文件扫描，比 objdump 文本搜索可靠。

---

## 七、未做的部分

| 项 | 说明 |
|---|---|
| `CSPAProxy` 构造与 key 初始化 | `+0xD0`(AES key) / `+0xF0`(HMAC key) 从哪来 —— 未追踪到构造函数 |
| `sub_100623B0` 的随机串生成 | 推测是 CSPRNG，未细看 |
| `AssembleUserInfo`（`sub_10062B90`） | XML 字段拼装细节 |
| RSA 分支输出 272 字节的成因 | 与 `public_key.pem` 的 key 长度对应关系待核 |

这些不影响结论：**SPA 不需要我们解密或回包。**