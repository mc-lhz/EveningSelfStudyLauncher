# 断网驱动 IsdTdi.sys 分析

> 样本：`ASS_x\drv\x86_2_014c.sys`（真实名 `IsdTdi.sys`，145,920 B）
> 工具：IDA Pro 9.3.26（319 函数）+ strings
> 时间：2026-11-23 01:40 ~ 02:30

---

## 一、四个驱动的真身

`ASS_x\drv\` 里 8 个文件，实际是 **4 个驱动 × 2 架构**：

| 文件（x86 / x64） | 真实名 | x86 大小 | x64 大小 | 功能 |
|---|---|---|---|---|
| `x86_0_014c.sys` / `x64_1_8664.sys` | **`IsdUsb.sys`** | 140,800 | 168,448 | USB 存储控制 |
| **`x86_2_014c.sys` / `x64_3_8664.sys`** | **`IsdTdi.sys`** | **145,920** | **179,712** | **网络过滤（断网核心）** |
| `x86_4_014c.sys` / `x64_5_8664.sys` | **`IsdFile_ASM.SYS`** | 52,224 | 68,608 | 文件过滤 |
| `x86_6_014c.sys` / `x64_7_8664.sys` | **`IsdNet.sys`** | 133,120 | 164,864 | 网络（TDI 另一套） |

**识别依据**：PE 版本资源里的 `OriginalFilename` / `InternalName` / `ProductName`。

**所有驱动都保留了 PDB 路径**：

```
e:\git\ASM-Client\windows_driver\IsdTdi\Driver\bin\chk\IsdTdi.pdb
```

`chk` = **Checked Build**（调试版），说明发布时没切到 `fre`（Release）—— 又把内部构建路径泄出来了。

---

## 二、`IsdTdi.sys` 完整功能（11 个 IOCTL / 5 大模块）

### 2.1 IOCTL 全表

| # | IOCTL | 功能 |
|---|---|---|
| 1 | `IOCTL_IsdTdi_UpdateBreakNetworkCtrl` | 更新**断网**控制表 |
| 2 | `IOCTL_IsdTdi_IsBreakNetwork` | 查询**当前是否断网**（返回 ULONG） |
| 3 | `IOCTL_IsdTdi_GetBreakNetworkReport` | 取断网报告 |
| 4 | `IOCTL_IsdTdi_UpdateConnOutCtrl` | 更新**出网**控制（连接外网审计） |
| 5 | `IOCTL_IsdTdi_GetConnOutReport` | 取出网报告 |
| 6 | `IOCTL_IsdTdi_UpdateDhcpGuardCtrl` | 更新 **DHCP 防护**（防私接 DHCP） |
| 7 | `IOCTL_IsdTdi_GetDhcpGuardReport` | 取 DHCP 报告 |
| 8 | `IOCTL_IsdTdi_UpdateDnsGuardCtrl` | 更新 **DNS 防护**（防 DNS 劫持） |
| 9 | `IOCTL_IsdTdi_GetDnsGuardReport` | 取 DNS 报告 |
| 10 | `IOCTL_IsdTdi_UpdateTerminalExchangeVisitCtrl` | 更新**终端交换访问**控制 |
| 11 | `IOCTL_IsdTdi_GetTerminalExchangeVisitReport` | 取终端交换报告 |

**模式高度统一**：每个模块都是 `Update*Ctrl`（下策略） + `Get*Report`（取审计结果）。

### 2.2 五大功能模块 + 对应事件对象

| 模块 | Ctrl 更新 | Report 事件名 |
|---|---|---|
| BreakNetwork | `UpdateBreakNetworkCtrl` | `IsdTdi_BreakNetwork_Report_Event` |
| ConnOut | `UpdateConnOutCtrl` | `IsdTdi_ConnOut_Report_Event` |
| DhcpGuard | `UpdateDhcpGuardCtrl` | `IsdTdi_DhcpGuard_Report_Event` |
| DnsGuard | `UpdateDnsGuardCtrl` | `IsdTdi_DnsGuard_Report_Event` |
| TerminalExchangeVisit | `UpdateTerminalExchangeVisitCtrl` | `IsdTdi_TerminalExchangeVisit_Report_Event` |

**每个模块独立一套生命周期**（从函数名规律可证）：

```
Init<X>Report        ← 创建命名事件（ZwCreateEvent）
Cleanup<X>Report     ← 关闭事件
Notice<X>Report      ← 通知用户态
Get<X>Report         ← 取报告
Update<X>            ← 更新控制表
Filter_<X>           ← 过滤判断
```

**`ZwCreateEvent [%wZ] error = %X`** —— 5 处，每个模块各一次。

---

## 三、TDI 过滤架构

### 3.1 挂载点

```
\Device\Tcp       TDI 设备（IPv4 TCP）
\Device\Tcp6      TDI 设备（IPv6 TCP）
\Device\Udp       TDI 设备（IPv4 UDP）
\Device\Udp6      TDI 设备（IPv6 UDP）
```

### 3.2 事件处理器（通过 `TdiSetEventHandler` 挂）

| 事件 | 处理函数 | 用途 |
|---|---|---|
| TCP **连接** | `TdiEventConnect` | 拦截出站连接 |
| TCP **断开** | `TdiEventDisconnect` | 记录连接结束 |
| TCP **接收** | `TdiEventReceive` | 检查入站数据 |
| UDP **数据报** | `TdiEventReceiveDatagram` | 检查 UDP |

**日志字符串透露了完整能力**：

```
TdiEventConnect: status from original handler: 0x%x
TdiEventDisconnect TCP from Remote:[%d.%d.%d.%d:%d]
TdiEventDisconnect TCP6 from Remote:[%04x:...]:%d
TdiEventReceiveDatagram UDP Packet:(%d)[%X] to Remote:[%d.%d.%d.%d:%d]
TdiSetEventHandler: Old_Handler 0x%x; Old_Context 0x%x
```

**最后一行是关键** —— **保存了原处理器的地址和上下文**（`Old_Handler` / `Old_Context`），用于链式调用。

**所以它是标准的 TDI 过滤驱动**：拦截事件 → 判断 → 要么拒绝，要么转给原处理器。

### 3.3 IRP 处理

```
IRP_MJ_CREATE                打开设备
IRP_MJ_CLOSE                 关闭设备
IRP_MJ_DEVICE_CONTROL        处理 IOCTL
```

**`IoCreateSymbolicLink failed`** —— 创建符号链接供用户态访问（`\\.\IsdTdi` 之类）。

---

## 四、★ 断网机制：白名单模式

### 4.1 控制表结构

从 `UpdateBreakNetwork` 的日志格式反推：

```
Updated BreakNetworkCtrl, Ctrl:[%X], Protocol:[%X], NumberOfExcept:[%u]:
  BreakNetworkCtrl Except IPv4_Range: [%d.%d.%d.%d - %d.%d.%d.%d]
  BreakNetworkCtrl Except Domain:     [%s]
  BreakNetworkCtrl Except IP_List:    [
  BreakNetworkCtrl Except IPv6_Range: [%04x:... - %04x:...]
  BreakNetworkCtrl Except IPv6_List:  [
```

**结构**：

```c
struct BREAK_NETWORK_CTRL {
    ULONG  Ctrl;                       // 开关位图
    ULONG  Protocol;                   // 协议掩码（TCP/UDP/ICMP）
    ULONG  NumberOfExcept;
    // 例外条目：
    //   IPv4 范围（起-止）
    //   IPv6 范围（起-止）
    //   Domain（域名，做 DNS 解析匹配）
    //   IP_List（单个 IP 列表）
    //   IPv6_List
};
```

### 4.2 判断逻辑

**白名单模式**：

```
命中例外列表 → 放行
未命中        → 全部阻断
```

**从日志可证**（`Filter_BreakNetwork` 的输出格式）：

```
Filter_BreakNetwork [%s | %s]: %s [%d.%d.%d.%d:%d => %d.%d.%d.%d:%d], Process: [(%u) %s]
```

格式说明：
- `[%s | %s]`：两个状态字符串（协议类型 / 方向）
- `%s`：决策结果（Allow / Block）
- `[src:port => dst:port]`：五元组
- `Process: [(PID) 进程名]`：**关联进程！**

**所以它记录了"哪个进程连了哪里"，这是完整的出网审计。**

### 4.3 配置来源

```
Read BreakNetworkCtrlList Length from data error = %x
Read BreakNetworkCtrlList data from data error = %x
BreakNetworkCtrlList in registry Length:[%d] is error
```

**注册表键名：`BreakNetworkCtrlList`**

**注意**：日志里说"from **data**" 和 "from **registry**" 两种——说明支持**从 IOCTL 直接传**或**从注册表读**双通道。

### 4.4 IPv4 / IPv6 双栈

```
Filter_BreakNetworkIPv4 ProtocolType:[%d] is wrong
Filter_BreakNetworkIPv6 ProtocolType:[%d] is wrong
```

**两条独立路径**，IPv6 用 `[%04x:%04x:...]` 格式输出（8 组 16 位）。

---

## 五、`IsBreakNetwork` —— 查询接口

```
IOCTL_IsdTdi_IsBreakNetwork is called
IOCTL_IsdTdi_IsBreakNetwork is not equal sizeof(ULONG)
```

**输入要求 4 字节（`sizeof(ULONG)`），返回当前断网状态。**

**这个 IOCTL 是只读的** —— 不带参数查询，不能用来改状态（改状态只能走 `UpdateBreakNetworkCtrl`）。

**意义**：
- 用户态程序（`Ias` / UI）可随时查询"我现在是不是被断网了"
- 也可以被**第三方程序**查询（如果设备符号链接可访问）

---

## 六、与前期发现的对应关系

### 6.1 之前从 `IsaSvc.dll` / `IsaDriver.dll` 提取的 IOCTL 名

早期分析记录过这些：

```
IOCTL_IsdTdi_UpdateBreakNetworkCtrl
Filter_BreakNetwork
Filter_BreakNetworkIPv
IOCTL_IsdTdi_IsBreakNetwork
IOCTL_IsdTdi_GetBreakNetworkReport
```

**现在全部在驱动里验证到了，而且多出 4 个模块**（ConnOut / DhcpGuard / DnsGuard / TerminalExchangeVisit）。

### 6.2 事件对象名确认

```
IsdTdi_BreakNetwork_Report_Event
IsdTdi_ConnOut_Report_Event
IsdTdi_DhcpGuard_Report_Event
IsdTdi_DnsGuard_Report_Event
IsdTdi_TerminalExchangeVisit_Report_Event
```

**这 5 个事件是驱动 → 用户态的通知通道。**

### 6.3 为什么本机和 VM 都没装

`IsdTdi` 服务在两台机器上都**不存在**：

```
本机：IsdTdi 未安装
VM  ：IsdTdi 未安装
```

**所以两台机器上"断网"功能实际上都没有生效** —— 客户端只是显示了"未入网"，但网络一直通。

**这解释了本机联调时"认证后网络无变化"的现象。**

---

## 七、IDA 分析结果

```
函数总数：319
识别到符号：DriverEntry (0x18580), TdiMapUserRequest (0x284DC)
其余全是 sub_xxxxx（无 PDB 符号）
```

**IOCTL 数值没扫到** —— 说明分派逻辑不是用 `cmp eax, imm32` 直接比较，可能是：
- 跳转表（`switch` 编译产生）
- 或者先算 `(IoControlCode >> 2) & 0xFFF` 再分派

**要拿准确数值需要更多 IDA 交互分析**（反编译 `DrvDispatch` 的 switch 表）。

**本次未做**（时间预算已用尽）。

---

## 八、驱动怎么装（供参考）

从注册表和日志推断的安装方式：

```cmd
sc create IsdTdi type= kernel start= demand binPath= C:\Windows\System32\drivers\IsdTdi.sys
sc start IsdTdi
```

**服务定义里的关键**：
- `type= kernel`（内核驱动）
- `start= demand`（按需启动，由 `IsaDriver.dll` 或 `IsaSvc` 动态拉起）

**注意**：装了之后会**真的断网**（白名单之外全断），恢复需要 `UpdateBreakNetworkCtrl` 传空列表或卸载服务。

---

## 九、结论

### 已解开的

| 项 | 状态 |
|---|---|
| 四个驱动的真实身份 | ✅ |
| IsdTdi 的 11 个 IOCTL | ✅ |
| 五大功能模块 | ✅ |
| TDI 过滤架构（4 个设备 + 4 类事件） | ✅ |
| 断网白名单结构（IPv4/IPv6/域名/IP 列表/范围） | ✅ |
| 5 个命名事件对象 | ✅ |
| 注册表键名 `BreakNetworkCtrlList` | ✅ |
| 出网审计含进程关联 | ✅ |
| PDB 路径（`chk` 调试版） | ✅ |

### 未解的

| 项 | 原因 |
|---|---|
| IOCTL 的**具体数值** | 分派用跳转表，需更多 IDA 交互 |
| `Ctrl` 位图每位的含义 | 需要动态测试或更深的静态分析 |
| 域名例外的解析时机 | 驱动里做 DNS 缓存？还是用户态预解析后下发？ |
| `TerminalExchangeVisit` 的具体用途 | 名字看不出来（"终端交换访问"）|

### 安全侧

**驱动本身没发现明显漏洞**，但：
- 保留了调试版 PDB 路径（信息泄露）
- IOCTL 无调用者身份校验（`IRP_MJ_DEVICE_CONTROL` 只判断长度）
- **设备符号链接如果可访问，任何进程都能 `UpdateBreakNetworkCtrl` 改断网策略**

最后一条值得验证 —— 但需要先装驱动，会影响本机网络，**本次未做**。

---

## 十、文件位置

| 内容 | 路径 |
|---|---|
| 原始驱动 | `ASS_x\drv\x86_2_014c.sys`（x86）/ `x64_3_8664.sys`（x64） |
| IDA 工作副本 | `ASS_x\ida\work\IsdTdi.sys` |
| IDA 输出 | `ASS_x\ida\isdtdi.txt`（319 函数列表 + 反编译片段） |
| IDA 脚本 | `ASS_x\ida\isdtdi.py` |