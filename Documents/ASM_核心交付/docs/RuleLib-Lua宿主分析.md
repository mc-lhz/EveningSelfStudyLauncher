# RuleLib Lua 执行宿主分析

> 目标：定位 `RuleLib.xml` 里 `<script Type="Lua">` 由谁执行、能做什么
> 结论：**`MsacCustomCheck.dll`**（Lua 5.1.5 宿主，导出 `AsmRuleEngine` / `CustomCheck` / `CustomRepair`）

---

## 一、宿主确认

```
文件：D:\desktop\bundle\MsacCustomCheck.dll   716,232 B
版本串：Lua 5.1.5 Copyright (C) 1994-2012 Lua.org, PUC-Rio
        Lua 5.1
源文件名（字符串残留）：LuaScript.cpp / RuleFunction.cpp / AsmRule.cpp
导出：
  0x10003BE0  AsmRuleEngine
  0x10006A30  CustomCheck
  0x100070C0  CustomRepair
  0x1004AABB  DllEntryPoint
```

全库扫描 `luaL_loadbuffer` / `luaL_newstate` / `lua_pcall` 的 ASCII 串**均为 0 命中** → Lua 是**静态链接**进 DLL 的，符号被 strip，只能靠行为定位。

## 二、调用链（Hex-Rays 实证）

```c
// 0x10003BE0
int __stdcall AsmRuleEngine(int a1, int a2)
{
  if ( !sub_1002A410("AsmRuleEngine", 0x7530, &hMutex) )   // 30s 互斥量
      sub_1002BEF0(1, "AsmRule.cpp", "AsmRuleEngine", 858, ...);  // 超时告警
  v2 = sub_100032D0(v5);                                    // ★ 真正干活的
  ...
}

// 0x100032D0  sub_100032D0(int a1, char **a2)
//   局部变量里出现：CHAR Filename[260]、v58[24]、Src[5]、Block、v60
//   → 典型「读文件 → 取内容 → 建 Lua 状态 → 加载 → 调用」结构
```

`AsmRule.cpp:858` 的日志行号可直接与 `IsaAgent.bin` 日志对齐（该产品日志带 `文件(函数:行)`）。

## 三、AsmLib 暴露给 Lua 的原语（从字符串表还原）

| Lua 名 | 作用 |
|---|---|
| `AsmLib.IsRegValueExist(hive, path, value)` | 注册表值存在性 |
| `AsmLib.RegReadValue(hive, path, value)` | 读注册表值 |
| `AsmLib.IsProcessExist(exe)` | 进程是否在跑 |
| `AsmLib.StringFind(haystack, needle)` | 字符串查找 |
| `AsmLib.cutil_string_VersionStrCmp(a, b)` | 版本号比较 |
| `AsmLib.GetParamOfTypeString(...)` | 取字符串参数 |
| `AsmLib.GetParamOfTypeMultiString(...)` | 取多字符串参数 |
| **`AsmLib.<DllName>.<FuncName>(FuncPara)`** | **★ 任意 DLL 函数调用** |

支持的 hive 常量：`HKEY_CLASSES_ROOT` / `HKEY_CURRENT_USER` / `HKEY_LOCAL_MACHINE` / `HKEY_USERS` / `HKEY_CURRENT_CONFIG`。

另有 `IsDomainUser`、`IsGuestUser` 一类（`CheckDomainUser` / `CheckGuestUser` 视图存在）。

## 四、为什么这是攻击面

`RuleLib.xml` 是**明文**、由服务器下发、客户端直接执行：

1. **任意 DLL 调用原语**
   `DllName` + `FuncName` + `FuncPara` 三参数即可调用**本机任意导出函数**。
   若规则可控 → 直接 `DllName=rundll32.dll` 或自定义 DLL 的导出，等于代码执行。

2. **注册表/进程原语可伪造检测结果**
   `IsRegValueExist` / `IsProcessExist` 只按名字判断 → 建一个同名键/进程即可让任意检查项通过。

3. **无沙箱**
   静态链接的 Lua 5.1.5 未加载任何安全扩展（无 `luaL_loadbufferx` 的 mode 限制迹象），
   `os` / `io` 库是否开放需进一步确认，但 `AsmLib` 已足够。

4. **规则来源无校验**
   `RuleLib.xml` 走 `/download/RuleLib.xml`（HTTP 80，仅 MD5），可被中间人替换。

## 五、绕过 / 利用路径

| 目标 | 做法 |
|---|---|
| 让任意安检项通过 | 改 `RuleLib.xml` 里对应函数，直接 `return "1"` |
| 让 360 检测通过 | `IsRegValueExist` 建 `SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\360safe.exe` + `Software\360SD` 版本键 |
| 让"进程必须运行"通过 | 起一个同名空壳进程 |
| 代码执行 | `DllName`/`FuncName`/`FuncPara` 调 `LoadLibrary`+`GetProcAddress` 类导出，或 `rundll32` |
| 拒绝服务 | 规则里写死循环 → `AsmRuleEngine` 30s 超时只是告警，不阻断 |

## 六、复现步骤

```powershell
# 1) 确认宿主
strings MsacCustomCheck.dll | findstr /i "Lua 5."
# 2) 导出
dumpbin /exports MsacCustomCheck.dll
# 3) 反编译
idat.exe -A -S"lua_host.py" MsacCustomCheck.dll
# 4) 动态验证：把 RuleLib.xml 换成只含 print 的脚本，看日志
```

## 七、待补

- `sub_100032D0` 中 `Filename[260]` 的来源（RuleLib 路径是硬编码还是可配）
- `os` / `io` 库是否 `luaL_openlibs` 全开（决定能否直接读写文件）
- `AsmLib.<DllName>.<FuncName>` 的解析实现（`RuleFunction.cpp` 里 `DllName`/`FuncName`/`FuncPara` 的读取顺序）