# ASM5 二进制帧（36600 握手层）与假服务器进度

> 时间：2026-11-28 15:20–15:45
> 环境：宿主 `10.110.125.20`（VMnet8 别名）+ VM `192.168.142.129`（标准小助手）
> 目标：假服务器让 VM 小助手入网；360 已卸载，用假 360 过本地安检

---

## 一、已完成

| # | 项 | 状态 |
|---|---|---|
| 1 | VMnet8 加别名 `10.110.125.20/24` | ✅（顺带修回 `192.168.142.1/24`） |
| 2 | 假服务器监听 `10.110.125.20:80` | ✅ |
| 3 | 假 360（目录 + 进程 + 注册表） | ✅ `360safe.exe` / `360sd.exe` 常驻，`360SD\ver=10.0.0.8325`，`App Paths` 已指 |
| 4 | `get_server_time` | ✅ 返回 `__res = "YYYY-MM-DD HH:MM:SS"`（**必须带前缀和引号**） |
| 5 | `device/accessToken`（2.0 也是） | ✅ `{"errcode":0,...}` 数字 0 + GBK |
| 6 | 客户端连上假服务器 | ✅ `IsaAgent.bin` 里出现 `curl response: 2026-11-28 15:24:52` |
| 7 | 客户端发起 36600 | ✅ TCP 37527 已连，二进制帧已收到 |
| 8 | **ASM5 帧格式** | ✅ 已测绘（见下） |

## 二、ASM5 帧格式（新）

```
<len:4 小端> <payload>
payload  = "ASM5" + 01 00 00 00 + 01 00 00 00 + 01 00 00 00
           + <10 字节> + <混淆的 "infogo"×N> + <2 字节> + <00 00> + <4 字节>
           + <0x11 4b ...> + <密文>
```

实测样本：

```
1e010000 41534d35 01000000 01000000 01000000 e2b021c320c0c1c1f0b1e1c210b0504073005070506
176f696e666f676f696e62 8640 0000 114bb2ff6a12aae567b28ab3b817cc3b4e28bba48ebda2a3cdc748fe3e7209e640024eafdb82f...
```

| 字段 | 值 |
|---|---|
| 长度 | `0x011e` = 286（整个 payload） |
| Magic | **`ASM5`**（不是 `ASM\x01`） |
| 固定 | `01 00 00 00` ×3 |
| 混淆串 | `infogo` 的每个字符被 ±1 处理（`6f 69 6e 66 6f 67` = "oinfog"） |
| 随机/会话 | 变长，每次不同 |
| 尾部 | 高熵密文（RSA/会话密钥） |

帧大小谱：180 / 253 / 286 / 331 / 1088 / 1187 …（`Handshake` / `Policy` / `HeartTest`）

## 三、当前卡点（已定位到行）

客户端日志：

```
MON IsaNetwork.c(SendSvrPacket:711)  Send Svr Packet: TradeCode: GetSecurityCheckPolicy ...
TRA IsaManage.dll IsaNetwork.c(PacketDispatch:1129) [Network] Unknown IS Packet type: [AgtReqstSvr]
ERR IsaManage.dll IsaNetwork.c(WaitForReply:897) TransferToPipe Serial:[1561524], wait for reply error...
```

- 客户端**能解析**我们回的文本帧头（`TYPE` 读到了）
- 但 **`Serial` 对不上**：真实 Serial 在 ASM5 加密头里，我们回 `SERIAL:0` → `WaitForReply` 超时
- 因此 `GetSecurityCheckPolicy` 拿不到 → `没有找到安全检测项 c:\windows\SysWOW64\isagent\SecurityCheckPolicy.xml`

**结论**：HTTP 侧已全部打通；**唯一缺口是 ASM5 头里的 Serial/TYPE 加密**。

## 四、下一步（要么做完，要么绕开）

| 方案 | 做法 | 成本 |
|---|---|---|
| **A. 逆 ASM5 头** | IDA 反编译 `IsaManage.dll!IsaNetwork.c(SendSvrPacket:711)` / `PacketDispatch:1089/1129`，找 header 组装与 Serial 位置 | 1–2 h |
| **B. 服务器主动推送** | 用 `TYPE:SvrReqstAgt` 主动下发（不需 Serial 匹配），把 `SecurityCheckPolicy.xml` 直接推给客户端 | 30 min |
| **C. 本地放策略** | 直接把 `SPolicy_SecurityCheckPolicy_39.txt` 写成 `C:\Windows\SysWOW64\iSagent\SecurityCheckPolicy.xml`，跳过服务端 | 5 min |
| **D. 换 1.0 接口** | 确认 1.0 路径是否可绕过 36600（`device/netStatus` 已给 `deviceStatus=1`） | 20 min |

**最快见效：C + B 组合** —— 先放本地策略让安检跑起来，再用 `SvrReqstAgt` 补服务端推送。

## 五、复现用文件

| 文件 | 说明 |
|---|---|
| `server/fake_asm_server.py` | 假服务器（含 ASM5 帧解析、TCPBIN 日志） |
| `server/download_manifest.json` | 312 文件 MD5 |
| `scripts/fake360.cmd` | 造 360（目录/进程/注册表/App Paths） |
| `scripts/fake360b.cmd` | 追加 360sd + 重启 Ias |
| `scripts/st3.cmd` | 取客户端日志副本 |
| `vm/agentcopy*.bin` | 客户端日志快照（35 MB 级） |