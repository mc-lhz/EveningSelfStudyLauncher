# leakcheck*.dat 解密结论

> 结论：**没有加密**。`leakcheck2.*.dat` / `leakcheck3.dat` 是标准 **CAB (LZX)** 压缩包；
> `leakcheck1.dat` 是 360 私有编译格式，但其**明文源文件 `leakcheck1.xml` 已随包提供**。

---

## 一、文件头判定

| 文件 | 大小 | 头 8 字节 | 判定 | 熵 |
|---|---:|---|---|---|
| `leakcheck1.dat` | 6,689,792 | `69 6e 66 6f 67 6f 00…` = `"infoo"` | 360 私有容器 | 6.330 |
| `leakcheck2.win7.dat` | 9,457,783 | `4d 53 43 46 00…` = **`MSCF`** | **CAB** | 7.999 |
| `leakcheck2.win10.dat` | 17,637,963 | `MSCF` | **CAB** | 7.999 |
| `leakcheck2.win11.dat` | 17,251,897 | `MSCF` | **CAB** | 7.999 |
| `leakcheck2.winxp.dat` | 2,727,476 | `MSCF` | **CAB** | 7.999 |
| `leakcheck3.dat` | 6,906,645 | `MSCF` | **CAB** | 7.999 |

`MSCF` = Microsoft Cabinet 魔数。7.999 的熵是 LZX 压缩的正常表现，**不是加密**。

## 二、CAB 内容

```
leakcheck2.win10.dat  →  Type=Cab  Method=LZX  Blocks=12
  2026-06-10  index.xml        326,546
  2026-06-10  package0.cab      11,782
  2026-06-10  package1.cab       7,896
  2026-06-10  package12.cab     43,572

leakcheck3.dat        →  Type=Cab  Method=LZX  Blocks=7
  2026-06-10  index.xml      4,550,803
  2026-06-10  package0.cab      96,554
  2026-06-10  package1.cab      63,987
  2026-06-10  package10.cab    167,266
```

解包命令（用产品自带 7z）：

```
D:\desktop\bundle\7z.exe x -o<out> D:\desktop\update\leakcheck3.dat index.xml
```

## 三、`index.xml` 结构（WSUS OfflineSyncPackage）

```xml
<OfflineSyncPackage>
  <FileLocations>
    <FileLocation Id="m4+sC7b+nT21EM60A9kn4Vn5f7A="
      Url="http://download.windowsupdate.com/d/msdownload/update/software/secu/2018/03/windows10.0-kb4093109-x64-express_....cab"/>
    ...
    <FileLocation Id="Mjzd8qqnNp7Oj3nDHrAMlBMTYn8="
      Url="http://dlleak.360safe.com/32/intcaudiobusremove_....exe" Build360="true"/>
  </FileLocations>
</OfflineSyncPackage>
```

统计（`index.win10.xml`，1,191,961 B）：

| 项 | 数量 |
|---|---:|
| `<FileLocation>` | 2,849 |
| `download.windowsupdate.com` | 2,849 |
| `wsus.ds.download.windowsupdate.com` | 2,506 |
| `Build360="true"`（360 自有补丁） | 1 |

`leakcheck3.dat` 的 `index.xml`（4.5 MB）条目更多，含 `dlleak.360safe.com` 的 360 专用 exe。

## 四、各文件用途

| 文件 | 用途 |
|---|---|
| `leakcheck1.xml`（2.2 MB，**明文**） | 360 漏洞库（`<msid>360-001</msid>`、`kbid`、`impact`、`rating`、`recommendation`、`downloads`） |
| `leakcheck1.dat` | 上者的编译/打包形式（`infoo` 容器） |
| `leakcheck2.<os>.dat` | 分 OS 的 **WSUS 离线扫描包**（补丁检测） |
| `leakcheck3.dat` | 合并版离线扫描包（含 360 自有补丁） |
| `NeedScanUpdateList.xml`（205 KB） | 待扫描补丁清单（`RevisionId/KB/Title/Date`） |
| `ASMTable_7602.zip` → `TUpdateFile.txt` | 补丁 ID → 下载 URL（`dlleak6.360safe.com`） |

## 五、对检测/绕过的影响

1. **补丁检查的数据源是微软 WSUS + 360 CDN**，不依赖 ASM 服务器 → 断网也能判断补丁缺失。
2. 判定逻辑在 `MsacCheckPatch.dll` / `MsacCheckPatchNew.dll` / `WinUpdateCheck.dll`。
3. **绕过**：`leakcheck*.dat` 是本地文件，删除/替换即可让"补丁检查"失效；或让 `WinUpdateCheck.dll` 返回空列表。
4. `index.xml` 里的 `Id` 是 base64 随机串，客户端不校验签名 → 可自建 CAB 投喂任意"补丁"。

## 六、复现

```powershell
$sz = "D:\desktop\bundle\7z.exe"
& $sz l D:\desktop\update\leakcheck3.dat          # 列 CAB
& $sz x -o.\out D:\desktop\update\leakcheck3.dat index.xml
# 或系统自带
expand -F:index.xml D:\desktop\update\leakcheck3.dat .\out\
```

## 七、结论修正

- 之前把 `leakcheck*.dat` 列为"待解密"是**误判**：它们是 CAB，不是密文。
- 真正被加密的只有 `VirusDataBase.xml` / `VirusDataBaseEx.xml`（勒索软件加密，前 37 字节相同，流密码固定 nonce）。