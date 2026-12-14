# 真机（学校）vs 虚拟机 指纹差异表

> 左：学校现场机 `D:\desktop\bundle\DeviceInfo.xml`（希沃交互平板）
> 右：VMware 虚拟机 `ASS_x\vm\vm_collect\`（DESKTOP-0GI56C7）
> 用途：识别产品的反虚拟机/反沙箱检测点，以及伪造指纹的优先级

---

## 一、逐字段对照

| 字段 | 学校真机 | 虚拟机 | 差异性质 |
|---|---|---|---|
| DeviceName | `WORKGROUP\HITEVISION-02` | `DESKTOP-0GI56C7` | 命名习惯（厂商 vs 自动生成） |
| OS | Win10 **Enterprise** 64-bit | Win10/11 22621 | 版本 |
| OSInstallTime | 2022-12-19 14:36:55 | — | 真机有明确装机时间 |
| CPU | 11th Gen i7-**11390H** @3.40GHz | 无（`GetFingerInfoProcess` 采集） | **真机有具体型号** |
| CPUID | `BFEBFBFF000806C2` | — | 真机可采集 |
| DiskSize | 500 (GB) | — | |
| Memory | 16384 (MB) | — | |
| SMBIOS | `D6039FEB-4750-4948-AA45-A417912C8A45` | — | **UUID 格式有效** |
| RealDiskId | `KINGSTON OM8P0S3512Q-A0-50026B738227CB7F-1000206900` | — | **真实厂商+序列号** |
| DiskId | `SMBIOS:D6039FEB-...` | — | 回退到 SMBIOS |
| 网卡 Desc | `AIC88DC USB WiFi` | `Intel(R) 82574L Gigabit Network Connection` | **USB 无线网卡 vs 82574L（VMware 经典网卡）** |
| MAC | `68:8F:C9:63:81:98` | `00:0C:29:7E:49-1C` | **00:0C:29 是 VMware OUI** |
| IP | `10.128.225.157` | `192.168.142.129` | |
| 掩码 | `255.255.252.0` | `255.255.255.0` | |
| 网关 | `10.128.224.1` | `192.168.142.2` | **VMware NAT 网关 .2** |
| IPv6 | `fe80::ac6f:5765:9e91:292` | `fe80::7e72:734f:58f0:928e%3` | |
| 用户 | `Administrator`、`HiteVision`；当前 `HiteVision` | `Administrator` | **真机有第二个业务账号** |
| DomainName | 空 | 空 | |
| IsInNAT | 0 | 0 | |
| AgentID | `78709` | `490496` | |
| DeviceId | — | `490496` | VM 把 AgentID 当 DeviceId |
| AgentVersion | `V6.0.6039.3746.LTS02` | 同 | |
| DevBootTime | 2026-11-24 07:41:22 | — | |
| ServerPort | 37527 (`0x9297`) | 37527 (`0x9297`) | 一致 |
| SPAPort | 17442 (`0x4422`) | 17442 (`0x4422`) | 一致 |
| WebPort | 80 | 80 | 一致 |

## 二、可直接用于反虚拟机的检测点（产品已采集或可采集）

| # | 检测点 | 真机值 | VM 值 | 判定方法 |
|---|---|---|---|---|
| 1 | **网卡 MAC OUI** | `68:8F:C9`（真实厂商） | `00:0C:29`（VMware） | 查 OUI 表 |
| 2 | **网卡描述** | `AIC88DC USB WiFi` | `Intel 82574L` | 82574L = VMware 默认 |
| 3 | **网关** | `10.128.224.1` | `192.168.142.2` | VMware NAT 固定 .2 |
| 4 | **SMBIOS UUID** | 有效随机 UUID | 无/全零 | `GetSystemFirmwareTable` |
| 5 | **RealDiskId** | `KINGSTON ...` | 无 | 需 IOCTL 读盘 |
| 6 | **CPU 型号** | i7-11390H | 无/共享 | `GetNativeSystemInfo` |
| 7 | **用户名** | 含 `HiteVision` | 仅 `Administrator` | `NetUserEnum` |
| 8 | **OS 版本** | Enterprise | Pro/22621 | `GetVersionEx` |
| 9 | **装机时间** | 2022-12-19 | 近期 | 注册表 `InstallDate` |
| 10 | **显示器/分辨率** | 希沃 4K 面板 | 虚拟 | `EnumDisplayMonitors` |

> 产品 `MsacFingerPrint.dll` / `GetFingerInfoProcess.exe` / `HardInfo.cpp` 已在采集 1/2/4/5/6。
> 日志里 `ToolFuns.cpp(GetNetAdapterInfoFromIpEx:733) Not find IPv4:[10.128.225.126] ... in local network`
> 说明它会**校验网卡与 IP 的对应关系** → 伪造 IP 时网卡也要一起改。

## 三、伪造优先级（若要在一台机器上同时满足两边）

1. **MAC + 网卡描述**（改注册表 `NetworkAddress` + 驱动描述）
2. **网关 + IP + 掩码**（改 `Tcpip\Parameters\Interfaces`）
3. **SMBIOS UUID / RealDiskId**（需硬件级，VM 可改 `.vmx` 的 `board-id` / 磁盘序列号）
4. **用户名**（建 `HiteVision` 账号并设为当前用户）
5. **CPU 型号**（VM 可改 `cpuid` 掩码）

## 四、结论

- 产品的指纹采集**以硬件为主**（SMBIOS / 磁盘序列号 / CPUID / MAC），软件层易改的（用户名、OS 版本）权重低。
- **MAC OUI + 网卡描述 + 网关** 是性价比最高的三个检测点，也是伪造时最先要处理的。
- `DeviceInfo.xml` 的 `<AllIp>` / `<AllMac>` 允许**多网卡列表**，说明产品支持多网卡环境（真机 USB WiFi + 板载）。
- VM 侧 `AgentID=490496` 与 `DeviceId=490496` 相同 → VM 上 **DeviceId 直接取 AgentID**，真机 `DeviceInfo.xml` 无 `DeviceId` 字段 → 可作为"是否被降级/离线"的旁证。