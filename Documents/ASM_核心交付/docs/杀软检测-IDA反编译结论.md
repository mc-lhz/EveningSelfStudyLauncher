# 杀软检测：IDA 反编译最终结论

> **本文更正前一版《杀软检测逻辑逆向.md》第六章的错误结论。**
> 之前判断 "`VirusDataBase*.xml` 是厂商加密的规则库" —— **错的**。
> 实际是**被勒索软件加密**的残留文件，厂商从不加密这个库。

工具：IDA Pro 9.3.26 + Hex-Rays（已授权），`idat.exe -A -S` 脚本化反编译
样本：`AntiVirusSoftInfoGet.dll`（1016 个函数，Hex-Rays 可用）

---

## 一、完整调用链（反编译实证）

```
MsacCheckAntiVirusSoft.dll!CheckAntiVirusSoft
        │
        ├─(A) GetAntiVirusCommon(&list)                          ★ 主力
        │       │
        │       ├── 1. LoadLibrary("GetAntiVirusByWSC.dll")
        │       │      └─ ?GetAntiVirusByWSC@@YGHPAPAU_AntivirusSoft@@@Z
        │       │         Windows 安全中心（WSC）COM 接口
        │       │
        │       └── 2. 上一步失败 → sub_1000C0C0 = GetAntiVirusByWMI
        │              CoInitializeEx(NULL, 0)
        │              CoInitializeSecurity(NULL,-1,NULL,NULL,0,3,NULL,0,NULL)
        │              CoCreateInstance(CLSID_WbemLocator, ..., IID_IWbemLocator)
        │              SysAllocString(L"ROOT\\SecurityCenter2")
        │              ExecQuery: "Select * from AntiVirusProduct"
        │
        └─(B) GetAntiVirus(path, RuleDB_Type, &list)              ★ 兜底
                │
                ├── type=0 → sub_10003510 (GetAntiVirusByOldDB)
                └── type=1 → sub_10002000 (GetAntiVirusByNewDB)
                        │
                        └── sub_10011110(path, ...)   ← 读文件
                                sub_1000EC70(...)      ← CreateFileMapping + MapViewOfFile
                                sub_10011710(...)      ← ★ XML 解析器（不是解密！）
                                sub_10011970(...)
                                sub_1000EC20(...)      ← UnmapViewOfFile
```

## 二、`sub_10011710` 根本不是解密函数

Hex-Rays 反编译后看得清清楚楚，它是 **XML 结构解析器**：

```c
// sub_10011710 —— 解析 <?xml?> / <!-- --> / <![CDATA[ ]]>
for ( i = sub_1000EAD0(a1, a2, 60); ;      // 找 '<'
      i = sub_1000EAD0(v6 + 3, v7 - (v6 + 3), 60) )
{
    while ( 1 )
    {
        v9 = i;
        if ( *(_WORD *)i != 16188 )         // 0x3F3C = "<?"
            break;
        v10 = sub_1000EB70(i + 2, v7 - i - 2, "?>");
        ...
    }
    if ( *(_DWORD *)i == 757932348 )        // 0x2D2D213C = "<!--"
    {
        v6 = sub_1000EB70(i + 4, v7 - i - 4, "-->");
        continue;
    }
    if ( *(_DWORD *)i != 1130045756 ||      // "<![C"
         *(_DWORD *)(i + 4) != 1096040772 || // "DATA"
         *(_BYTE *)(i + 8) != 91 )           // '['
        break;
    v6 = sub_1000EB70(i + 9, v7 - i - 9, "]]>");
}
```

`sub_10010650` 同样只是跳过 XML 声明/注释/DOCTYPE。

**整条链里没有任何解密。这个 dll 直接按明文 XML 解析。**

## 三、`VirusDataBase*.xml` 到底是什么

### 证明它是勒索加密

| 证据 | 数据 |
|---|---|
| 两文件公共前缀 | **37 字节**，`17 c6 93 e2 12 37 73 62 f3 02 82 c2 32 e6 36 27 ...` |
| 37 字节正好等于 | `<?xml version="1.0" encoding="gbk"?>\r\n` 的长度 |
| 同位置字节相同率 | **3.9%**（随机数据期望 0.4%，高约 10 倍）|
| 最长同位置相同段 | **37 字节**（正好是头部），其余全是 1~5 字节的随机碰撞 |
| 文件长度 % 16 | 93517 → 13；21598 → 14（**都不是 16 的倍数** → 流密码，非 CBC/ECB）|

**CTR / 流密码 + 固定 nonce** 的铁证：

> 同位置密钥流相同 → 两文件明文相同的地方，密文必然相同。
> 而唯一连续相同的就是开头那 37 字节的 XML 声明。

这与"勒索软件用固定 nonce 的 ChaCha20/AES-CTR 逐文件加密"完全吻合。

### 与事件时间线吻合

用户此前确认：**"有一些 xml、zip 被勒索了，我删了"**。

`VirusDataBase.xml`（93 KB）和 `VirusDataBaseEx.xml`（21 KB）就是没被清理干净的两个受害者。

**厂商从不加密这个库** —— 因为读它的代码就在同一个 dll 里，且不做解密。

## 四、对检测能力的实际影响

```
         ┌─────────────────────────────────────────┐
         │  AV 检测数据源                            │
         ├─────────────────────────────────────────┤
  可用 ✅│ A) GetAntiVirusByWSC.dll   (安全中心 COM)  │
  可用 ✅│ B) GetAntiVirusByWMI       (ROOT\SecurityCenter2) │
  失效 ❌│ C) GetAntiVirus(本地 XML 库) ← 文件已被勒索加密 │
         └─────────────────────────────────────────┘
```

**结论：本地规则库这条路径在当前这台机器上永久失效**（文件解不开），
但 A、B 两条仍然工作，所以本机实测仍能检出 `360杀毒 10.0.0.8325 / 库 20240824`。

### 这对攻防意味着什么

| 想绕过 AV 检测 | 难度 |
|---|---|
| 挡掉 SecurityCenter2 的 COM/WMI 查询 | 中（需改 WMI 命名空间或限制 DCOM） |
| 让本地库失效 | **已被勒索"代劳"** —— 无需操作 |
| **两条路都断** | 那就是检测完全失效 |

本机现状：**只要搞掉 WSC/WMI，AV 检测就彻底瞎了**，因为兜底库已经不存在明文。

## 五、恢复本地库的办法

不需要破解勒索加密 —— **自己造一份明文库**即可：

```ini
[LCMS/virus_database/virus_company_database[0]]
ServerName=360
company_name=奇虎360
MainEXEFileName=360sd.exe
process_name=360sd.exe

[LCMS/virus_database/virus_company_database[0]/all_product/product[0]/product_install_directory]
key_root=SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\360safe.exe
key_name=
value_name=

[LCMS/virus_database/virus_company_database[0]/all_product/product[0]/product_version]
key_root=Software\360SD
...
```

字段名全部来自 `AntiVirusSoftInfoGet.dll` 的 15 条 XPath 常量（见前一份文档）。

不过既然 A/B 两条路够用，**恢复 C 只是为了研究完整性**。

## 六、这次 IDA 反编译的其他收获

| 函数 | 作用 |
|---|---|
| `sub_100097D0` | 读 `%svbase%03d.vdf`，串搜 `"VDF date: "` 解析库日期 —— 某厂商的库版本探测 |
| `sub_10003510` | `GetAntiVirusByOldDB`：读文件 → 数 `virus_company_database` 节点数 → 逐条取字段 → 串成链表 |
| `sub_1000B3E0` | 按索引取一个厂商的 10 个字段（ServerName / company_name / MainEXEFileName / process_name / 各 product 的 key_root、key_name、value_name …）|
| `sub_1000C0C0` | `GetAntiVirusByWMI` 完整实现（COM 初始化 → WbemLocator → ConnectServer → ExecQuery）|
| `sub_10011110` | 文件映射 + 解析 + 释放的封装 |
| `_AntivirusSoft` 结构 | **0x41C = 1052 字节/条**，末尾 `+0x418` 是链表 next 指针 |

## 七、如何复现这套 IDA 分析

```powershell
# 1. 导出全部函数
idat.exe -A -S"dump_funcs.py" -L"t.log" <dll>

# 2. 反编译指定函数（decomp.py 里改 TARGETS 地址列表）
idat.exe -A -S"decomp.py" -L"t.log" <dll>
```

脚本内置 `ida_auto.auto_wait()` 等分析完成，`ida_hexrays.init_hexrays_plugin()` 启伪代码。

**踩过的坑**：脚本必须存成 **UTF-8 无 BOM**，否则 IDAPython 报
`SyntaxError: invalid non-printable character U+FEFF`。