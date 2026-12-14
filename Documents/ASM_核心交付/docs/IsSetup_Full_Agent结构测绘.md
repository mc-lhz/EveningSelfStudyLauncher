# IsSetup_Full_Agent.exe 结构测绘（BindZip 自解压）

> 结论：207 MB 安装器 = **389,632 B 的 IsaSetup 存根 + `BindZipFlag` 头 + 加密的 `IsSetup_Full_Agent_13563_Pack.zip`**
> 驱动已另行提取完毕（`ASS_x\drv\` 8 个 + `ida\work\IsdTdi.sys`）

---

## 一、PE 结构

```
文件：D:\desktop\update\IsSetup_Full_Agent.exe   207,479,896 B
Machine 0x14C（x86）  Subsystem 2（GUI）

.text    va=0x1000  vsz=0x413d6  raw=0x400   rsz=0x41400
.rdata   va=0x43000 vsz=0x142e0  raw=0x41800 rsz=0x14400
.data    va=0x58000 vsz=0xa23c   raw=0x55c00 rsz=0x3200
.rsrc    va=0x63000 vsz=0x2de0   raw=0x58e00 rsz=0x2e00
.reloc   va=0x66000 vsz=0x35c8   raw=0x5bc00 rsz=0x3600
overlay  offset = 0x5F200   ← 载荷起点
```

`0x5F200 = 389,632` —— **与 `IsaSetupNoSign.exe` 大小完全一致**。
即：`IsSetup_Full_Agent.exe = IsaSetupNoSign.exe + overlay`。

## 二、Overlay 头（明文）

```
00000000  42 69 6e 64 5a 69 70 46 6c 61 67 00 00 00 00 00  BindZipFlag\x00\x00\x00\x00\x00
00000010  49 73 53 65 74 75 70 5f 46 75 6c 6c 5f 41 67 65  IsSetup_Full_Agent
00000020  6e 74 5f 31 33 35 36 33 5f 50 61 63 6b 2e 7a  nt_13563_Pack.zip
00000030  69 70 00 00 00 00 00 00 00 00 00 00 00 00 00 00  ip\x00...
```

| 字段 | 值 |
|---|---|
| Magic | `BindZipFlag`（12 B，含结尾 0） |
| 载荷名 | `IsSetup_Full_Agent_13563_Pack.zip` |
| 加密数据起点 | `0x5F200 + 0x40 = 0x5F240` |
| 加密数据长度 | 207,090,264 B |
| 熵 | **7.999**（密文/压缩后数据） |

周期检测（4/8/16/…/1024）匹配率均 ≈0.004 → **无重复周期**，非简单 XOR。

## 三、存根里的 BindZip 机制（`IsaSetupNoSign.exe` 字符串）

```
IsBindZip
[IsBindZip] Current exe file is not exsit
[IsBindZip] Create Exe file map fail
Run_ShowBindZip
[ShowBindZip] Start to show bind zip information...
[ShowBindZip] Cannot find zip stub in current exe
[UnbindZip]
UnZipFile
UnZip begin waitting[%s]->[%s]
UnZip start[%s]->[%s]
UnZip end[%d][%s]->[%s]
Decrypt        ← 0x52F98
Decode         ← 0x55A2E
cutil_reg_DeleteKey / OpenKey HKEY_LOCAL_MACHINE\%s
-ShowBind      ← CLI 参数
```

CLI（已知）：`-Setup` / `-Remove` / `-Update` / **`-ShowBind`**（新增：显示绑定 zip 信息）

流程：
```
IsBindZip(exe) → 映射文件 → 找 BindZipFlag 头 → 读载荷名
  → Decrypt/Decode（0x52F98 / 0x55A2E）→ UnZipFile → 释放到目标目录
```

## 四、驱动提取状态（已完成）

`ASS_x\drv\` 已有全部 8 个：

| 文件 | 大小 | 架构 |
|---|---:|---|
| `x86_0_014c.sys` | 140,800 | x86 |
| `x86_2_014c.sys` | **145,920** | x86 ← `IsdTdi.sys` |
| `x86_4_014c.sys` | 52,224 | x86 ← `IsdFile_ASM.SYS` |
| `x86_6_014c.sys` | 133,120 | x86 ← `IsdNet.sys` |
| `x64_1_8664.sys` | 168,448 | x64 ← `IsdUsb.sys` |
| `x64_3_8664.sys` | 179,712 | x64 ← `IsdTdi.sys` |
| `x64_5_8664.sys` | 68,608 | x64 |
| `x64_7_8664.sys` | 164,864 | x64 |

`ida\work\IsdTdi.sys`（145,920）已建 IDB（`IsdTdi.sys.i64`），`isdtdi.txt` 有 319 个函数的枚举。

## 五、要在 207 MB 里找文件的办法

| 目标 | 方法 |
|---|---|
| 看绑定信息 | `IsSetup_Full_Agent.exe -ShowBind` |
| 解包 | 需先逆 `Decrypt`(0x52F98) / `Decode`(0x55A2E)；或运行时抓 `UnZipFile` 的落地文件 |
| 运行时抓取 | 在 `%TEMP%\update_download\` 监控落地（EPLiteHelper 就是从那里跑的） |
| 直接取驱动 | 已从 `bundle\drv\`（安装后目录）拿到，无需解包 |

## 六、结论

- 安装器是**自研 BindZip 容器**，不是 NSIS/Inno/7z SFX。
- 载荷 207 MB 加密，密钥在 389 KB 存根里（`Decrypt` @ `0x52F98`）。
- **驱动无需解包即可获得**（`ASS_x\drv\` 8 个齐全）。
- 若需完整载荷，优先走"运行时抓 `%TEMP%\update_download\`"而不是静态解密。