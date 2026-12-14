# 交付索引

> 最后更新：2026-11-28
> 对象：盈高 Infogo ASM 8.0.0 终端网络准入客户端
> 约束：不校验数字签名；结论均来自日志 / 二进制字符串 / 反编译 / 实测

---

## 一、快速入口

| 你想知道 | 看这份 |
|---|---|
| 产品全貌与架构 | [ASM_准入客户端分析.md](ASM_准入客户端分析.md) |
| 本地协议 36600 | [36600协议分析.md](36600协议分析.md) · [36600报文样本库.md](36600报文样本库.md) |
| SPA 单包授权 | [SPA单包授权-完整逆向.md](SPA单包授权-完整逆向.md) |
| 认证流程与联调 | [联调成果-完整认证流程.md](联调成果-完整认证流程.md) |
| 卸载机制 / 通用码 | [卸载确认与校验机制.md](卸载确认与校验机制.md) · [卸载链路还原.md](卸载链路还原.md) |
| 卸载前备份什么 | [卸载前状态备份清单.md](卸载前状态备份清单.md) |
| 安装链路 | [安装链路还原.md](安装链路还原.md) |
| 杀软检测 | [杀软检测逻辑逆向.md](杀软检测逻辑逆向.md) · [杀软检测-IDA反编译结论.md](杀软检测-IDA反编译结论.md) |
| 断网驱动 IsdTdi | [断网驱动IsdTdi分析.md](断网驱动IsdTdi分析.md) |
| D 盘 bundle / update | [D盘bundle与update分析.md](D盘bundle与update分析.md) |
| 890 天运行日志 | [IsaAgent日志分析.md](IsaAgent日志分析.md) |
| IDA 符号表 | [SYMBOL_MAP.md](SYMBOL_MAP.md) · [symbol_map.json](symbol_map.json) |
| 带真名伪代码 | [DECOMP_NAMED.md](DECOMP_NAMED.md) |
| Lua 规则引擎 | [RuleLib-Lua宿主分析.md](RuleLib-Lua宿主分析.md) |
| eruda 调试面板 | [eruda生产启用条件.md](eruda生产启用条件.md) |
| 漏洞总表 | [产品级漏洞清单v2.md](产品级漏洞清单v2.md) |

---

## 二、文档清单（按主题）

### 协议与通信
| 文件 | 内容 |
|---|---|
| `36600协议分析.md` | 36600 信封、Type 表、TradeCode 表 |
| `36600报文样本库.md` | 226,366 条真实报文，51 类 |
| `36600报文样本/` | 51 个 `.txt`，每类最多 40 条完整 XML |
| `SPA单包授权-完整逆向.md` | SPA 单包授权、37527 敲端口 |
| `Sign字段真相.md` | Sign 是时间戳 nonce，服务端不校验 |
| `ElectronUI与36610协议.md` | 36610 WebSocket、Electron 启动参数 |
| `国密下载通道分析.md` | `cutil_download_gmssl_*`、`gmssl:[%d]` |

### 认证与策略
| 文件 | 内容 |
|---|---|
| `联调成果-完整认证流程.md` | 15 个 API、状态机、10 个卡点 |
| `D盘desktop样本分析.md` | RSA-1024 服务端公钥、SecurityCheckPolicy |
| `真机与VM指纹差异表.md` | 希沃真机 vs VMware 逐字段对照 |

### 卸载 / 安装 / 备份
| 文件 | 内容 |
|---|---|
| `卸载确认与校验机制.md` | `sub_408150`、MD5 比对、通用码 |
| `卸载链路还原.md` | 四层看门狗、执行链 |
| `卸载前状态备份清单.md` | 12 类必备份、一键脚本、还原顺序 |
| `安装链路还原.md` | BindZip、`-Setup/-Remove/-Update/-ShowBind` |
| `IsSetup_Full_Agent结构测绘.md` | 389 KB 存根 + `BindZipFlag` + 加密载荷 |

### 检测与对抗
| 文件 | 内容 |
|---|---|
| `杀软检测逻辑逆向.md` | 三层检测、37 厂商特征表、Lua 规则 |
| `杀软检测-IDA反编译结论.md` | WSC/WMI 调用链、勒索加密真相 |
| `断网驱动IsdTdi分析.md` | 11 IOCTL / 5 模块、TDI 架构 |
| `RuleLib-Lua宿主分析.md` | `MsacCustomCheck.dll`、AsmLib 原语 |
| `eruda生产启用条件.md` | Qt 构建默认加载、`showDebuger` 开关 |
| `leakcheck解密结论.md` | CAB 非加密、WSUS OfflineSyncPackage |
| `360EPP推送链分析.md` | `10.110.82.229:8080`、企业 ID 命名 |
| `AdAutoAuth组件分析.md` | AD 自动登录、`is_safecheck=0` |

### 数据与样本
| 文件 | 内容 |
|---|---|
| `IsaAgent日志分析.md` | 210 万行日志、982 源码位置、40 TradeCode |
| `IsaAgent日志分析/SRC_INDEX_日志反推.md` | 982 个 `文件(函数:行)` |
| `IsaAgent日志分析/SRC_INDEX_前端.md` | 1,235 个前端源文件 |
| `ERR尖峰复盘.md` | 2026-10-23 / 11-19 异常日拆解 |
| `D盘bundle与update分析.md` | 安装源 309 文件 / 312 清单 |
| `样本价值评估.md` | 剩余价值判断 |
| `崩溃分析_AsmAssDump_21.md` | dump 分析 |

### 汇总
| 文件 | 内容 |
|---|---|
| `产品级漏洞清单v2.md` | 40 项 + 攻击链 + 修复优先级 |
| `本机修复方案.md` | 本机跑通步骤 |
| `逆向工具现状.md` | 工具链与限制 |

---

## 三、脚本与数据

| 路径 | 说明 |
|---|---|
| `scripts/fake_asm_server.py` | 假服务器，15 端点 + `/download/*` 312 文件 |
| `server/download_manifest.json` | 312 文件 MD5/字节数 |
| `scripts/backup_asm_state.cmd` | 卸载前一键备份 → `ASS_x\asm_state_backup\` |
| `scripts/mkmsgs.py` | 报文样本提取 |
| `scripts/logscan.py` / `logtimeline.py` / `logkey.py` | 日志统计 |
| `scripts/errspike.py` | ERR 尖峰复盘 |
| `scripts/mkplan.py` + `ida/symmap/rsv.py` / `rsv2.py` | 符号映射流水线 |
| `ida/symmap/decomp_named.py` | 带真名反编译 |
| `ida/symmap/lua_host.py` | Lua 宿主分析 |
| `vm/desktop_logs/` | 19 份日志快照（742 MB） |
| `vm/leakcheck/` | 解出的 `index.xml` |
| `vm/AdAutoAuth/` | 解出的 AD 组件 |
| `drv/` | 8 个驱动（4 x86 + 4 x64） |
| `ida/work/IsdTdi.sys` + `.i64` | 断网驱动 IDB |

---

## 四、关键常量速查

| 项 | 值 |
|---|---|
| 通用卸载码 | `83d912c3cbb5c42b0fd8875d06d337d4` |
| `CryptKey` / `RadiusKeys` | `asmkey` / `msackey` |
| 主控制器 | `10.110.125.20`（80/443/8443/17441/37527，IPv6 `fc00::20`） |
| 备用控制器 | `10.110.125.45:80` |
| 360 EPP | `10.110.82.229:8080` |
| 出厂默认 | `192.168.50.254`（AdLogin.ini） |
| AgentID / SceneID / PolicyId | `78709` / `29`（次场景 `39`）/ `5` |
| 端口 | 80 443 8443 17441 17442 37527 36533 36600 36610 36611 36666 |

---

## 五、环境状态

- 宿主：运行中，`Ias` 服务 Running
- 虚拟机 `192.168.142.129`：已关机
- 本机小助手：**已卸载**（备份在 `ASS_x\asm_state_backup\`）
- 样本源：`D:\desktop\bundle` + `D:\desktop\update`