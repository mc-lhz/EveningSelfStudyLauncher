# 360 终端安全管理系统 —— 「卸载退出密码」校验逻辑还原

> 分析对象：`360Safe_uninst.exe` 及其配套 EPP 组件
> 工具：IDA 9.3.26 批处理反编译 + pefile 偏移换算
> 结论先行：**卸载器 `360Safe_uninst.exe` 本身不做密码校验**。它里面的 `Password` 是 7-Zip 解压回调 `ICryptoGetTextPassword`、`Verify` 是 `WinVerifyTrust`（签名校验），均为干扰项。真正的「退出/卸载密码」校验在 **`360Safe_360epp.exe`（EPP 托盘主程序）** 的 `CQuitPwd` 对话框里完成。

---

## 1. 关键结论速查

| 项目 | 值 |
|---|---|
| 校验函数 | `CQuitPwd::OnPwdOK` @ **0x490B50**（360Safe_360epp.exe） |
| 校验器工厂 | `sub_491200` @ 0x491200（按 type 取 checker 并调 vtable+4） |
| 算法 | **MD5 / SM3 / BCrypt / TOTP** 四选一（由 type 决定），全部由 `business\util\cryptdll.dll` 导出 |
| 密码来源 | **服务端下发**：`TUBClientProxy::SyncGetQuitPWD`（缓存于 `this+0x8C`）；type==3 时用硬编码 MD5 兜底 |
| 命令行参数 | **无** `/pwd=` / `/password`（全 PE 扫描无命中） |
| 绕过点 | 0x490E6B `75 54`→`90 90`；0x490FFD `75 48`→`90 90`（或把 checker Check 改成 `mov al,1;ret`） |

---

## 2. 为什么卸载器里没有密码逻辑（排除干扰）

对 `360Safe_uninst.exe` 全量字符串 + 导入表 + 反编译核对：

- `.?AUICryptoGetTextPassword@@`（0x4edde0）—— 是 **7-Zip 解压回调接口**，`sub_481BB0/sub_481C80` 是 `CArchiveOpenCallback/CArchiveExtractCallback` 构造，与卸载密码无关。
- `WinVerifyTrust`（0x4a30c0）—— 数字签名校验，题目已要求不校验。
- `CryptStringToBinaryA/CryptBinaryToStringW`（0x45D6EF / 0x45FE44）—— 7-Zip 资源/证书 Base64 编解码。
- 扫描全部 PE 后，`TOTPGeneratePassword / MD5GenerateHash / BCryptvalidatePassword / CQuitPwd / CheckQuitPwd` 全部只出现在 **`360Safe_360epp.exe`**。

---

## 3. 密码校验函数（IDA 地址 + 伪代码）

### 3.1 入口 `CQuitPwd::OnPwdOK` @ 0x490B50
反编译要点（`this` 为 CQuitPwd 对话框对象）：

```c
// 0x490C6C~0x490C94：输入框为空则报错
if ( IsWindow(this->hParent) && this->bInputOk ) {
    // 取输入框文本 -> v38（宽字符）
    GetDlgItemText(...);                       // sub_493790 / sub_41DD00

    // 0x490DB3：type==3 时把“已存哈希”替换成硬编码 MD5
    if ( this->dwPwdType == 3 )                 // this+0xA8
        lstrcpy(v38, L"2eccabc1e5674b88a4d3bf5290f62514");

    // 0x490E0A：动态密码分支（EnableDynPwd = this+0xAC）
    if ( this->EnableDynPwd ) {
        type = 4;                               // 动态 = type 4
        checker = sub_491200(this+0xB4, &type); // 工厂
        if ( checker->Check(v38, &v37) == 1 )   // vtable+4
            goto SUCCESS;                       // PostMessage(WM_CLOSE)
        else
            ShowError(IDS_STRING_TEXT_PWD_ERROR);
    }

    // 0x490F11：固定密码分支（EnableFixPwd = this+0xAD）
    if ( this->EnableFixPwd ) {
        type = this->dwPwdType;                 // 1 / 2 / 3
        if ( type==1||2||3 ) {
            checker = sub_491200(this+0xB4, &type);
            if ( checker->Check(v38, this+0x8C) == 1 )  // 与缓存哈希比对
                goto SUCCESS;                   // PostMessage(WM_CLOSE, 0xE0010002)
            else
                ShowError(IDS_STRING_TEXT_PWD_ERROR);
        }
    }
}
```

- 成功动作：`PostMessageW(hParent, WM_CLOSE, ...)`（0x490E90 / 0x491025）。
- 失败动作：弹 `IDS_STRING_TEXT_PWD_ERROR`。

### 3.2 校验器工厂 `sub_491200` @ 0x491200
```c
int __thiscall sub_491200(this, int *pType) {
    v2 = sub_4915E0(&v10, *pType);      // 由 type 查注册表
    if ( sub_472500(...) ) {
        v6 = sub_491780(v12, this);     // 取 checker 单例
        return (*(int(**)(void))(v6+4))();  // 调 IChecker::Check
    }
    return 0;
}
```

### 3.3 四种校验器（`IChecker` 派生，Check = vtable+4）

| type | 类 | vtable | Check 地址 | 算法 |
|---|---|---|---|---|
| 1 | `CMD5Checker` | 0x5cec08 | **0x4940E0** | MD5 |
| 2 | `CSM3Checker` | 0x5cec14 | **0x493D00** | SM3 |
| 3 | `CBCryptChecker` | 0x5cec20 | **0x493F60** | BCrypt |
| 4 | `CDynPwdChecker` | 0x5cec2c | **0x493A30** | TOTP（按日期） |

RTTI 证据（IDA Names）：`??:7CMD5Checker@@6B@` @0x5cec08、`??:7CSM3Checker@@6B@` @0x5cec14、`??:7CBCryptChecker@@6B@` @0x5cec20、`??:7CDynPwdChecker@@6B@` @0x5cec2c。

---

## 4. 校验算法细节（每个都有地址）

### 4.1 MD5（type 1）— `CMD5Checker::Check` @ 0x4940E0
```c
sub_48EB80(a1, v25);          // MD5GenerateHash(输入) -> v25(32字节)
... tolower 归一化 ...
return sub_4940C0(v25, v27);  // std::string::compare == 0
```
`sub_48EB80` @ 0x48EB80：`GetProcAddress(cryptdll, "MD5GenerateHash")`，对输入做 MD5，`sub_4CFFB0` 把摘要转成大写 hex 字符串。

### 4.2 SM3（type 2）— `CSM3Checker::Check` @ 0x493D00
`sub_48E260` @ 0x48E260：`GetProcAddress(cryptdll, "SM3GenerateHash")` → 国密 SM3，再 hex 比对。

### 4.3 BCrypt（type 3）— `CBCryptChecker::Check` @ 0x493F60
`sub_48E590` @ 0x48E590：`GetProcAddress(cryptdll, "BCryptvalidatePassword")`，`v11 = BCryptvalidatePassword(input, stored)`，`return v11==0`。

### 4.4 TOTP 动态（type 4）— `CDynPwdChecker::Check` @ 0x493A30
```c
_time64(&t); tm = localtime(&t);
sprintf(buf, L"%s%04d%02d%02d", prefix, year+1900, mon+1, mday); // 前缀+日期
sub_48E800(buf, v6);          // TOTPGeneratePassword(buf, 64, ...) -> v6
return sub_4940C0(v6, a1);    // 与用户输入比对
```
`sub_48E800` @ 0x48E800：`GetProcAddress(cryptdll, "TOTPGeneratePassword")`，种子 `unk_557E88`（64 字节），对 `前缀+YYYYMMDD` 生成 6 位 TOTP。

### 4.5 算法导出模块
`sub_48EEB0` @ 0x48EEB0：路径固定为 **`business\util\cryptdll.dll`**（相对 EPP 安装目录），四个算法函数全部由它导出。样本目录中未包含该 dll（运行时释放）。

---

## 5. 密码读取来源

1. **服务端下发（主）**：`CMainDlg::CheckQuitPwd` @ 0x46AC50 调 `sub_4A4D40`（= `TUBClientProxy::SyncGetQuitPWD` @ 0x4A4D40），通过 360 统一业务代理 TUB 向服务端取退出密码，结果缓存在 `this+0x8C`。日志串证据：
   - `[EppUI][CMainDlg][CheckQuitPwd] GetQuitPWD Error:%x iRetReply:%x!`
   - `[TUBClientProxy][SyncGetQuitPWD] Begin!/End!`
2. **本地兜底（type==3）**：0x490DBC 处硬编码 MD5 `2eccabc1e5674b88a4d3bf5290f62514`，当 `dwPwdType==3` 时用它替换期望值（即 type 3 的“密码”是固定值，其 MD5 已知，可离线爆破/彩虹表反查）。
3. **配置开关**：`this+0xAC = EnableDynPwd`、`this+0xAD = EnableFixPwd`、`this+0xA8 = dwPwdType(1/2/3)`，由 `CQuitPwd::InitWindow` @ 0x4902D0 从 `MainFrame\MainFrameTrayPwdWnd.xml` 加载。
4. **注册表**：`uninst.exe` 侧 `RegOpenKeyExA/RegEnumKeyExA` 仅用于枚举已安装软件，与密码无关；密码不走注册表明文。

---

## 6. 命令行参数

对全部 PE（uninst.exe / uninstEPP.exe / 360epp.exe / 各 dll）做 ASCII+UTF-16 扫描：
- **不存在** `/pwd=`、`/password`、`--pwd`、`pwd=` 之类参数。
- 卸载器相关命令行仅有：`/uninstall`、`/uninstsp`、`/NotStartProccess /S /src=uninst /pid=uninst`、`/flag=uninst`、`/gettrashscanrst` 等，均与密码无关。
- 结论：**退出密码只能通过 GUI 输入，无命令行旁路**。

---

## 7. 绕过点（地址 + 字节）

`360Safe_360epp.exe`（ImageBase 0x400000，.text VA 0x401000）。两处判定 `cmp eax,1; jnz fail`：

| VA | 文件偏移 | 现字节 | 改成 | 作用 |
|---|---|---|---|---|
| **0x490E6B** | 0x9026B | `75 54` | `90 90` | 动态密码校验失败跳转 → NOP，直接走成功 |
| **0x490FFD** | 0x903FD | `75 48` | `90 90` | 固定密码校验失败跳转 → NOP，直接走成功 |

> 原理：`call checker->Check` 后 `movzx eax,al; cmp eax,1; jnz fail`。把 `jnz`（0x75）NOP 掉即无视 Check 返回值，永远进入 `PostMessage(WM_CLOSE)` 成功分支。注意输入框仍需非空（0x490C7D 的空值判定），随便填几个字符即可。

**替代（更彻底）**：把四个 Check 函数首字节改成 `B0 01 C3`（`mov al,1; ret`）：
- 0x4940E0（MD5）、0x493D00（SM3）、0x493F60（BCrypt）、0x493A30（TOTP），文件偏移分别 0x934E0 / 0x93100 / 0x93360 / 0x92E30。

**type==3 离线直通**：该模式期望哈希固定为 `2eccabc1e5674b88a4d3bf5290f62514`，无需 patch，直接输入其 MD5 原像即可（可离线爆破/查表）。

---

## 8. 密码相关字符串全量（含 UTF-16）

### ASCII（360Safe_360epp.exe）
```
.?AVCDynPwdChecker@@
.?AVCMD5Checker@@            (CSM3Checker / CBCryptChecker 同族)
.?AVCQuitPwd@@
.?AV?$CWindowImpl@VCQuitPwd@@...
.\Tray\QuitPwd.cpp
CMainDlg::CheckQuitPwd
CQuitPwd::InitEvent / InitHandle / InitWindow / OnCreate / OnPwdOK
BCryptvalidatePassword
TOTPGeneratePassword
MD5GenerateHash
SM3GenerateHash
CommProxy::TUBClientProxy<...>::SyncGetQuitPWD
CommProxy::TUBClientProxy<...>::GetQuitPWDComplete
2eccabc1e5674b88a4d3bf5290f62514   (硬编码 type3 期望 MD5)
```

### UTF-16（360Safe_360epp.exe）
```
IDS_STRING_TEXT_PWD_ERROR
IDS_STRING_TEXT_EXIT_CLIENT / EXIT_ERROR / EXIT_LOSTSAFE
MainFrame\MainFrameTrayPwdWnd.xml
[EppUI][CMainDlg][CheckQuitPwd] GetQuitPWD Error:%x iRetReply:%x!
[EppUI][CMainDlg][CheckQuitPwd] BusinessProxy Is NULL
[EppUI][CMainDlg][CheckQuitPwd] Is Busy !
[EppUI][CQuitPwd][OnPwdOK] Input Pwd Error!
[EppUI][CQuitPwd][OnPwdOK] Pwd States: EnableDynPwd %d EnableFixPwd %d!
[EppUI][CQuitPwd][OnPwdOK] QuitPwd Is NULL!
[EppUI][CQuitPwd][OnPwdOK] pwd type is error!
[EppUI][CQuitPwd][OnPwdOK] Some Ctrl Is NULL!
[TUBClientProxy][SyncGetQuitPWD] Begin!/End!/Invalid param!
[TUBClientProxy][GetQuitPWDComplete] ... (回调日志)
business\util\cryptdll.dll
```

### 360Safe_uninst.exe（干扰项，非密码）
```
.?AUICryptoGetTextPassword@@   (7-Zip 解压回调)
WinVerifyTrust                (签名校验)
W360verify.dll
```

---

## 9. 复现实验步骤

1. 用 IDA 打开 `360Safe_360epp.exe`，跳 0x490B50 看 `CQuitPwd::OnPwdOK`。
2. 跟 `sub_491200`(0x491200) → `sub_491780`(0x491780) 确认 type→checker。
3. 逐个反编译 0x4940E0/0x493D00/0x493F60/0x493A30 看四种算法。
4. 偏移换算：`file_off = VA - 0x400000`（.text 段 file_off 与 VA 差恒为 0x400000，已用 pefile 校验）。
5. 打补丁：复制一份 360epp.exe，把 0x9026B、0x903FD 的 `75` 改 `90`，运行后在退出密码框随便输入即可退出/卸载。

---

### 一句话汇总
- 函数地址：`CQuitPwd::OnPwdOK` @ **0x490B50**（校验器 MD5=0x4940E0 / SM3=0x493D00 / BCrypt=0x493F60 / TOTP=0x493A30）
- 算法：**MD5 / SM3 / BCrypt / TOTP**（cryptdll.dll 导出，type 1/2/3/4）
- 储存位置：**服务端 SyncGetQuitPWD 下发**（缓存 this+0x8C），type3 硬编码 MD5 `2eccabc1e5674b88a4d3bf5290f62514`
- 绕过字节：0x490E6B `75 54`→`90 90`，0x490FFD `75 48`→`90 90`