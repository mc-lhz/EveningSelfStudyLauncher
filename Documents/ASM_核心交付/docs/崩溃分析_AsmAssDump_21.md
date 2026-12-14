# AsmAssDump_21.dmp 崩溃分析

样本：`C:\Users\admin\AppData\Local\Temp\bundle\AsmAssDump_21.dmp`（4,190,908 B / MDMP）
时间：2026-11-21 14:11:44
进程：`IsaHelp.exe`（32 位，基址 0x130000）

## 1. 崩溃现场

| 项 | 值 |
|---|---|
| 异常码 | `0xC0000005` ACCESS_VIOLATION |
| 读/写 | **读**（Params[0]=0） |
| 访问地址 | **0x00000000**（Params[1]=0） |
| 出错地址 | `0x6977AA88` |
| 所属模块 | `DuiLib.dll` base `0x69760000`，**RVA 0x1AA88** |
| 线程 | TID 4984 |
| 寄存器 | EAX=0x6A9 ECX=0x0321BA2C **EDX=0x0** EBX=0x697AFBE0 ESI=0x00130542 EDI=1 EBP=0x0321BACC ESP=0x0321BA1C |

## 2. 出错的指令

```
1101aa0d:  call   0x1105f580        ; getter: return this->[0x1e8]
1101aa12:  mov    %eax,-0x78(%ebp)  ; 返回值入栈，此时为 NULL
...
1101aa85:  mov    -0x78(%ebp),%edx  ; edx = NULL
1101aa88:  mov    (%edx),%eax       ; ★ 读 [NULL] -> AV
1101aa8d:  mov    0x140(%eax),%edx  ; 本来要去取虚表第 0x140 项
1101aa93:  call   *%edx
```

`0x1105f580` 本身只有三条有效指令：

```asm
1105f580: push %ebp
1101f583: mov  %esp,%ebp
1105f58a: mov  0x1e8(%eax),%eax    ; 取成员
1105f593: ret
```

**即：`(obj+0x30)->field_0x1e8` 为 NULL，代码未判空直接解引用。**

## 3. 调用栈（EBP 链还原）

```
DuiLib.dll+0x1a223     ← 崩溃函数（0x1101A223 处返回点）
DuiLib.dll+0x19860
DuiLib.dll+0x4fcf0     ← 窗口过程 WndProc
user32.dll+0x323e3     ← 消息分发
user32.dll+0x23176
user32.dll+0x22bea
user32.dll+0x2ec45
ntdll.dll+0x78b5d
user32.dll+0x2603a
user32.dll+0x264a8
DuiLib.dll+0x4ec20     ← 消息循环
DuiLib.dll+0x4ec79
DuiLib.dll+0x19b2f
IsaTrayMenu.dll+0x5a9d ← 托盘菜单模块（真正的驱动方）
```

崩溃发生在 **user32 派发窗口消息 → DuiLib 窗口过程 → 布局/绘制** 这段，由 `IsaTrayMenu.dll` 的消息循环驱动。

## 4. 版本核对

`bundle\DuiLib.dll` 的 TimeDateStamp = `0x6613B9C3`，与 dump 中加载的 DuiLib 完全一致 → 偏移可信，反汇编对得上。

## 5. 前置异常（崩溃前 8 分钟就在报）

```
14:03:58  [IsiUpdate] 加载配置文件失败: ...\Update\MsacHttpClient.dll.xml
14:05:45  配置文件太大: ...\Update\MsacHttpClient.dll.xml, -1     ← GetFileSize 返回 -1
14:11:02  MsacAssRuntimeCheck.cpp(GetCheckItemPeriod:1721) pCheckXml is NULL
14:11:08  IsiGetInstallConfig: 没有安装配置文件: ...\config.xml
14:11:0x  MsacAssAutoCheck.cpp(WorkingThread:1557) 和服务器不通   ← 每秒刷
14:11:32  HttpSendRequest 返回失败: ErrId = 12029（无法连接）
14:11:44  ★ 崩溃，产生 DUMP
14:20:06  AsmAnalyzeTool: connect 127.0.0.1:36600 failed, 10061   ← 服务已死
```

## 6. 结论

**不是勒索加密，是离线状态下的 UI 空指针崩溃。**

因果链：

```
内网不可达（10.110.125.20 全端口超时）
   → 策略/配置/更新清单全部拉不到（Update\*.xml 缺失、config.xml 缺失）
   → pCheckXml == NULL，界面进入"离线/异常"分支
   → 托盘菜单持续刷新界面（IsaTrayMenu.dll 消息循环）
   → DuiLib 某个成员对象未创建成功（this+0x30 的 0x1e8 成员 = NULL）
   → WndProc 里未判空直接解引用
   → ACCESS_VIOLATION
```

**厂商缺陷点**：`DuiLib.dll+0x1AA88` 缺少对 `(obj+0x30)->[0x1e8]` 的 NULL 检查。正常联网时该成员会被初始化，一旦处于离线/半初始化状态就必然崩。

## 7. 建议

1. 崩溃本身无需修复：联网后对象正常初始化即不再触发。
2. 需要补的是**数据**：`Update\` 下 367 个 xml（可从 `update.zip` 解包恢复）、`config.xml`、两个 `SPolicy_*.txt`。
3. 若要彻底规避：升级到修复了该空指针判断的客户端版本（本机 `IsaHelp.exe` 时间戳 2024-08-02）。
