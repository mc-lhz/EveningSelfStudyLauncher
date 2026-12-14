# Ent_360EPP 引导安装器分析

> 样本：`%TEMP%\7ZipSfx.001\Ent_360EPP1395383479[epp.mss.360.net-8080]-W.exe`
> 大小：3,845,600 B；PE32 GUI；**stub 2,581,052 B + CAB 1,264,548 B**
> 分析：7-Zip 9.30 解包 + 字符串扫描（不校验签名）

---

## 一、结构

```
偏移 0x00000    PE 头 / stub 代码（2.58 MB）
偏移 0x27623C   CAB（MSCF，LZX 压缩，1.26 MB）
```

CAB 内容（只有 6 个文件，全是 UI 与协议）：

| 文件 | 大小 |
|---|---:|
| `siteui\sites.dll` | 1,468,472 |
| `res\360CrossVersionToolUI.ui` | 509,706 |
| `siteui\360Common.dll` | 455,016 |
| `siteui\SiteUIProxy.dll` | 354,400 |
| `userdata\UserLicenseAgreement.txt` | 14,389 |
| `userdata\Privacypolicy.txt` | 0 |

→ **不含 360 主体**。真正的 EPP 包是安装时从网络拉的。

## 二、下载逻辑（stub 字符串）

```
360EntClientDownloader.ini          ← 下载配置
\360EntDownloader                   ← 工作目录
http://down.360safe.com/setup.exe   ← 默认下载源
360CrossVer.cab                     ← 跨版本包
CCrossVersionImpl::MainProcess      ← 主流程
Download & Check Pack OK
DownloadIni Failed, out
```

流程：

```
1. 读 360EntClientDownloader.ini（或下载它）
2. 从 down.360safe.com / epp.mss.360.net:8080 拉包
3. 校验（Download & Check Pack OK）
4. 静默安装 + 接入控制台
```

## 八、静默模式与密码（重要）

stub 里存在：

```
CCrossVersionImpl::MainProcess Silent Mode with Pwd Verify, Out
/uninstall /silent
/silent
```

→ 安装器**支持 `/silent`**，且静默模式有「Pwd Verify」分支。
→ 这是**安装器**的密码（防静默安装），不是卸载密码；但证明这套代码里有静默+密码校验的成对逻辑。

## 三、与「卸载密码」的关系

| 项 | 结论 |
|---|---|
| 这个包里有卸载密码吗 | **没有**。CAB 只有 UI；stub 不含 `xstatus` / `UnPass` |
| 密码从哪来 | 装完后**控制台策略下发**（`epp.mss.360.net:8080` → `eppservice` → `360EntSecurity`） |
| 为什么自己装的不需要 | 自己装 = 不接控制台 = `UnPassFix=0` = 不弹密码 |
| 为什么学校那台需要 | 学校用 `Ent_360EPP*.exe` 引导安装 → 接控制台 → 被下发 `UnPassFix=1` + `xstatus` |

## 四、结论

`Ent_360EPP1395383479[epp.mss.360.net-8080]-W.exe` 是**企业版在线引导器**：
- 自身 3.8 MB（stub + UI CAB）
- 主体从 `down.360safe.com` / `epp.mss.360.net:8080` 下载
- 装完接入控制台，**卸载密码由控制台下发**，不在安装包里

→ 想「装完就没密码」，用同一安装包但**不接控制台**（或装完把 `NewSrvIP` 改掉）即可。