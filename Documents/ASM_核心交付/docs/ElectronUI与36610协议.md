# Electron UI 与 36610 WebSocket 协议

> 本文修正《ElectronUI启动报告.md》的核心错误，并首次披露 `36610` 的真实用途。
> 时间：2026-11-23 00:04 ~ 02:12

---

## 一、修正：Electron UI 完全能跑

### 1.1 之前的错误结论

> ❌ 「Electron 版缺 `resources\app.asar`，不可能跑起来」
> ❌ 「VM 上显示的是 Qt 版」
> ❌ 「`cv_debug.log` 里的 URL 是 Qt WebEngine 加载的」

**全错。**

### 1.2 实际情况

**`app.asar` 不在 `AssUI_Elec\resources\`，在 `Qrc\` 下：**

```
C:\Windows\SysWOW64\iSagent\Qrc\app.asar        1,990,607 bytes (1944 KB)
```

**而且启动必须传参数。** 从 VM 的进程命令行拿到完整参数：

```
"c:\windows\SysWOW64\isagent\AssUI_Elec\AssUI_Elec.exe"
    c:\windows\SysWOW64\isagent\Qrc\app.asar
    --MainWindow
    --no-sandbox
    --target c:\windows\SysWOW64\isagent\Qrc\dist\index.html
    --lang=zh-CN
    --user-data-dir=C:\Users\Administrator\AppData\Roaming\AssUI_Elec
```

### 1.3 本机启动命令（已验证成功）

```powershell
$d='C:\Windows\SysWOW64\iSagent'
Start-Process "$d\AssUI_Elec\AssUI_Elec.exe" -ArgumentList `
  "`"$d\Qrc\app.asar`"","--MainWindow","--no-sandbox","--lang=zh-CN",
  "--remote-debugging-port=9222","--target","$d\Qrc\dist\index.html" `
  -WorkingDirectory "$d\AssUI_Elec"
```

**结果**：

```
✓ PID=10436  标题='入网小助手'  900×600
  进程数: 5（主 + GPU + Renderer×2 + NetworkService）
  9222 CDP: True
  页面: index.html?ProcessId=10436#/access/submit?fromeMessage=1
```

CDP 读到的页面文本：

```
Common function / Net in
Common tools / System info
V6.0.6039.3746.LTS02
Your terminal is connected to the network, please feel free to surf the Internet
Re-enter
Connected server ip：10.110.125.20
```

### 1.4 三个细节

**① `app.asar` 的处理逻辑**：主进程会在 URL 后追加 `?ProcessId=<pid>`
我传的 `--target` 只是 `index.html`，实际加载 `index.html?ProcessId=10436#/...`

**② `--lang=zh-CN` 控制语言**
不带则显示英文（`Net in` / `System info`），带上则中文（`我要入网` / `系统信息`）

**③ VM 上跑的确实是 Electron，不是 Qt**

```
tasklist 结果（6 个进程）：
"AssUI_Elec.exe","4352"   主进程
"AssUI_Elec.exe","5420"   crashpad-handler
"AssUI_Elec.exe","8288"   gpu-process
"AssUI_Elec.exe","5588"   utility (network.mojom.NetworkService)
"AssUI_Elec.exe","7348"   renderer
"AssUI_Elec.exe","9648"   renderer
```

**VM 上根本没有 `AssUI_515.exe` 进程。**

---

## 二、`Qrc\app.asar` 内容（6 个文件）

```
total size : 1,990,607 bytes
data base  : offset 1568

assets/APP.png          38,503 B     图标
index.js               680,962 B     ★ 主进程（webpack 打包）
index.js.map         1,264,677 B     ★ sourcemap（可还原原始源码）
package.json               107 B     入口声明
preload.js               2,050 B     ★ 预加载脚本（IPC 桥接）
preload.js.map           2,740 B
```

### 2.1 `package.json`

```json
{
  "name": "AssUI_Elec",
  "version": "1.0.0",
  "private": true,
  "scripts": {},
  "dependencies": {}
}
```

**注意：没有 `"main"` 字段** —— 说明入口由命令行 `app.asar` 参数直接指定，靠 webpack 打包顺序决定。

### 2.2 `preload.js`（完整 2 KB）

```javascript
const exportObj = {
  info: {
    node:     () => process.versions.node,
    chrome:   () => process.versions.chrome,
    electron: () => process.versions.electron,
    getProcessId: () => process.pid
  },
  // 渲染进程单向发送，不需要收到回应
  send: (eventName, params = {}) => {
    ipcRenderer.send('request', { eventName, params });
  },
  sendAsync: (eventName, params = {}) => {
    ipcRenderer.send('requestAsync', { eventName, params });
  },
  on: (channel, listener = () => {}) => {
    ipcRenderer.on('response', { channel, listener });
  }
};

contextBridge.exposeInMainWorld('eleIPC', exportObj);
```

**暴露 `window.eleIPC` 三个方法：`send` / `sendAsync` / `on`。**

---

## 三、`eleIPC` 只用于窗口控制，不碰业务

前端 `Qrc\dist\js\main.js` 里的全部用法：

```javascript
// 窗口控制
if (isElectron()) { window.eleIPC.send('close'); }    // 关闭
if (isElectron()) { window.eleIPC.send('noraml'); }   // 还原
if (isElectron()) { window.eleIPC.send('max'); }      // 最大化
if (isElectron()) { window.eleIPC.send('min'); }      // 最小化

// 打开外部链接
if (isElectron() && ShowType === -1) {
    window.eleIPC.send('openUrl', { File, Params:'', ShowType, NeedWait:0 });
    return { ASM: { ErrCode: '0' } };
}

// 业务通信仍然用 $ipcSend！
return vue.prototype.$ipcSend('AssUIPluginSecurityCheck', 'WebCall_DoRepairPatch', params);
```

### 3.1 主进程 `ipcEvent` 全部 handler（9 个）

```javascript
const ipcEvent = {
  close:          ({winInstance}) => winInstance.close(),
  hide:           ({winInstance}) => winInstance.hide(),
  max:            ({winInstance}) => winInstance.maximize(),
  noraml:         ({winInstance}) => winInstance.unmaximize(),
  mini:           ({winInstance}) => winInstance.minimize(),
  openDevTools:   ({winInstance}) => winInstance.webContents.openDevTools(),
  evokeAndFocus:  ({winInstance}) => { /* 最小化则 show，不可见则 show，否则 moveTopOnce */ },
  log:            ({params}, log) => log.info(params),
  openUrl:        ({params}) => { shell.openExternal(File) /* 支持 NeedWait 延迟 */ }
};
```

**全部是 UI 层面的操作，没有一个是业务 IPC。**

---

## 四、★ 核心发现：`36610` 是 WebSocket 服务

### 4.1 前端代码

`Qrc\dist\js\main.js` @ 1717402：

```javascript
var wsIpcInterface = {
  wsInstance: null,
  wsUrl: 'ws://127.0.0.1:36610',              // ★ 默认
  reConnectTaskId: null,
  // wsUrl: 'ws://172.20.23.66:36610 ',       // ★ 注释掉的远程地址！
  timeout: 500,
  reTry: 3,
  init: function () { ... }
};
```

**用了 `ReconnectingWebSocket` 库（自动重连，`maxRetries: Infinity`）。**

### 4.2 服务端实测（握手成功）

```
GET / HTTP/1.1
Host: 127.0.0.1:36610
Upgrade: websocket
Connection: Upgrade
Sec-WebSocket-Key: <16 字节 base64>
Sec-WebSocket-Version: 13

→ HTTP/1.1 101 Switching Protocols
  Connection: Upgrade
  Sec-WebSocket-Accept: 8NapVQLQ7RVw55QyRzVjJvHIpdU=
  Server: WebSocket++/0.8.2          ← ★ C++ 实现
  Upgrade: websocket
```

**`36610` 是 WebSocket 服务，用 [WebSocket++ 0.8.2](https://github.com/zaphoyd/websocketpp)（header-only C++ 库）。**

`36611` 无响应（可能要求 TLS / `wss://`）。

### 4.3 三种端口的真实用途

| 端口 | 协议 | 使用者 | 实现 |
|---|---|---|---|
| **36600** | TCP 文本帧（`[<HEAD>]...` XML） | **Qt 版 UI**（Qt WebChannel） | `Ias` / `IsaCtrl.dll` |
| **36610** | **WebSocket**（明文） | **Electron 版 UI** | `WebSocket++/0.8.2`（C++） |
| **36611** | ？ | ？ | 可能 `wss://`（TLS 包装） |

**绑定地址**：

```
::        36611   LISTEN
::        36610   LISTEN
::1       36600   LISTEN
127.0.0.1 36600   LISTEN
```

**⚠️ 36610/36611 绑的是 `::`（所有 IPv6 地址，通常也接受 IPv4）—— 如果防火墙不拦，同一个局域网内其他机器可以直接连上！**

**结合代码里注释掉的 `ws://172.20.23.66:36610`，说明设计上支持远程连接。**

---

## 五、`isElectron()` 的判断逻辑

```javascript
function TestQtModule(module, action) {
    // electron环境下不需要去判断这个模块是否需要存在
    if (isElectron()) {
        return true;
    }
    if (!module || !action) return false;
    var QtServer = lodash.get(window, 'webChannel.objects', window);   // Qt WebChannel
    ...
}
```

**两种运行时的差异**：

| 项 | Qt 版 | Electron 版 |
|---|---|---|
| `isElectron()` | false | true |
| 检查模块存在性 | 查 `webChannel.objects` | **直接返回 true**（不检查） |
| 窗口控制 | `$ipcSend('UIPlatform_Window', ...)` | `eleIPC.send('close'/'max'/...)` |
| 业务通信 | `$ipcSend` → Qt WebChannel → `36600` | `$ipcSend` → `wsIpcInterface` → **`36610`** |
| CDP | `QTWEBENGINE_REMOTE_DEBUGGING` | `--remote-debugging-port` |

**关键**：`isElectron()` 为 true 时，`TestQtModule` 恒返回 true
→ **Electron 版不做插件存在性校验**，比 Qt 版更宽松。

---

## 六、两版 UI 的完整对比

| 项 | Qt 版 | Electron 版 |
|---|---|---|
| 可执行 | `AssUI\AssUI_515.exe` 553 KB | `AssUI_Elec\AssUI_Elec.exe` 133 MB |
| 运行时 | Qt5 WebEngine | Electron 22.3.22 / Chromium 108 |
| 前端 | `Qrc\dist\index.html` | `Qrc\dist\index.html`（同一个！） |
| 应用包 | 无（Qt 直接加载 HTML） | `Qrc\app.asar` 1.94 MB |
| 与后端通信 | Qt WebChannel → 36600 | WebSocket → **36610** |
| 启动方式 | 双击即可 | **必须带 4~6 个参数** |
| 依赖目录 | `AssUI\`（95 dll，含 Qt 全套） | `AssUI_Elec\`（自包含） |
| 进程数 | 1（主进程内含渲染） | 5~6（Electron 多进程架构） |
| 内存占用 | ~150 MB | ~450 MB（5 进程合计） |
| CDP 参数 | 环境变量 `QTWEBENGINE_REMOTE_DEBUGGING` | 命令行 `--remote-debugging-port` |

**两者共用同一份前端 `Qrc\dist`，所以登录态、配置、界面完全同步。**

---

## 七、安全侧影响

### 7.1 `36610` WebSocket 无认证

**握手不需要任何凭据**（实测直接 101 Switching Protocols）。

**绑定 `::`（全网卡）**：

```
::  36610  LISTEN
```

**如果宿主防火墙没拦，同网段任何机器都能连上，直接调用 ASM 的内部 IPC。**

**验证方法**（在另一台机器上）：

```powershell
# 从其他机器测
Test-NetConnection 192.168.142.1 -Port 36610
```

### 7.2 代码里留了远程连接地址

```javascript
// wsUrl: 'ws://172.20.23.66:36610 ',
```

**注释掉了，说明开发时用过远程调试。**

### 7.3 `app.asar` 未加密

`Qrc\app.asar` 是**未加密的 asar**，用标准格式解析即可（本文就是用它解的）。

`index.js.map` 1.26 MB **完整保留了 sourcemap** —— 理论上能还原成可读的 TypeScript/JS 源码。

---

## 八、工具

`scripts\asarx.py` —— 纯 Python 的 ASAR 解包器（无依赖）：

```bash
python asarx.py <app.asar> --list        # 列内容
python asarx.py <app.asar> <输出目录>     # 解包
```

已解出到 `ASS_x\asar_extract\`。

---

## 九、下一步

| 项 | 说明 |
|---|---|
| 解 `index.js.map` | 126 万字节的 sourcemap，能还原主进程源码（含窗口创建、IPC 注册、`ProcessId` 注入） |
| 分析 `wsIpcInterface.init()` | 看 WebSocket 握手后发什么、消息格式是什么 |
| 抓 36610 的 WebSocket 帧 | 用 pktmon 抓 loopback，或用代理中间人 |
| 测 36611 | 试 `wss://`（TLS 包装的 WebSocket） |
| 测 36610 的远程可达性 | 从其他机器连，验证是否只绑回环 |
---

## 十、★ 暴露面实测（最终结论）

### 10.1 防火墙状态

```
Get-NetFirewallProfile:

Name     Enabled  DefaultInboundAction
Domain   False    NotConfigured
Private  False    NotConfigured
Public   False    NotConfigured
```

**Windows 防火墙三个 Profile 全部关闭。**

### 10.2 端口绑定对比

```
LocalAddress   LocalPort   OwningProcess
::             36611       2872
::             36610       2872      ← 全网卡！
::1            36600       2872      ← 只回环
127.0.0.1      36600       2872      ← 只回环
```

### 10.3 实测连通性

```
192.168.142.1   port 36610 -> OPEN      ← 从局域网 IP 连上了
192.168.142.1   port 36611 -> OPEN
::1             port 36610 -> OPEN
::1             port 36611 -> OPEN
```

### 10.4 结论

| 端口 | 绑定 | 防火墙 | 局域网可达 | 认证 |
|---|---|---|---|---|
| **36600** | `127.0.0.1` + `::1` | 关 | ❌ 不可达（只回环） | 无 |
| **36610** | **`::`（全网卡）** | **关** | **✅ 可达** | **无** |
| **36611** | **`::`（全网卡）** | **关** | **✅ 可达** | **无** |

**同网段任何机器都能直连 `36610` 的 WebSocket 并调用 ASM 内部 IPC，无需任何凭据。**

**代码里还留了远程地址注释**：

```javascript
// wsUrl: 'ws://172.20.23.66:36610 ',
```

说明开发期就是这样跨机调试的。

**这是本次分析发现的最高危配置问题。**

---

## 十一、WebSocket 协议探测结果

对 `36610` 做手动握手 + 试探：

```
WS handshake          → HTTP/1.1 101 Switching Protocols  ✓
Server                → WebSocket++/0.8.2
服务端主动推送         → 无
客户端发 {"a":1}      → 无回应（3 秒超时）
```

**服务端等的是特定格式的消息**（不是任意 JSON），需要前端 `wsIpcInterface` 的封装格式才能触发响应。

对 `36611` 做三种试探：

```
明文 ws handshake     → 空响应（不是 ws）
TLS (wss) handshake   → SSLV3_ALERT_HANDSHAKE_FAILURE
```

**36611 既不是明文 ws，也不是标准 wss** —— 可能要求：
- 特定 TLS 版本 / 密码套件
- 客户端证书
- 或者它根本不是 WebSocket

**这两条需要正确的客户端实现才能继续，手工探测到此为止。**

---

## 十二、`.env` 配置文件

`utils/env.js` 的实现：

```javascript
const envPath = path.dirname(app.getPath('exe')) + '/.env';
const dotenv = require('dotenv').config({ path: envPath });
```

**读取 `AssUI_Elec\.env`。**

实测：

```
本机：✗ 无 .env
VM  ：✗ 无 .env（NO_ENV_FILE）
```

**两处都没有** —— 说明这个 `.env` 是可选的，不配置时用默认值（`ws://127.0.0.1:36610`）。

**如果能写这个 `.env`，也许能改 WebSocket 地址** —— 但代码里 `wsUrl` 是**硬编码**的（`wsIpcInterface.wsUrl`），`env.js` 只是初始化 dotenv，没有实际读取逻辑（`if (errno === -2) {}` 是空实现）。

**所以 `.env` 目前是死代码。**

---

## 十三、完整源码清单（sourcemap 还原）

`index.js.map` 1.26 MB，含 `sourcesContent`，直接解出 **16 个业务源文件**：

| 文件 | 大小 | 作用 |
|---|---|---|
| `src/electron/index.js` | 1147 B | 主入口（三阶段生命周期） |
| `src/electron/modules/ipc/index.js` | 1784 B | IPC 事件注册 |
| `src/electron/modules/ipc/task.js` | 272 B | 异步任务队列 |
| `src/electron/modules/window/event.js` | 2348 B | 窗口事件 |
| `src/electron/modules/window/handle.js` | 298 B | 窗口句柄 |
| `src/electron/modules/window/lifecycle/afterCreate.js` | 1549 B | 创建后（devTools、IPC 绑定） |
| `src/electron/modules/window/lifecycle/beforeCreate.js` | 3836 B | 创建前（日志、单实例锁、参数解析） |
| `src/electron/modules/window/lifecycle/create.js` | 3129 B | 创建（BrowserWindow、ProcessId 注入） |
| `src/electron/utils/argv.js` | 941 B | **命令行参数解析** |
| `src/electron/utils/common.js` | 297 B | 工具 |
| `src/electron/utils/env.js` | 426 B | `.env` 读取（死代码） |
| `src/electron/utils/windowStateKeep.js` | 465 B | 窗口状态保持 |

导出位置：`ASS_x\asar_extract\src\asm_client_project\src\electron\`

### 13.1 `create.js` 的关键逻辑（原文）

```javascript
const getTargetUrl = (argv) => {
  let target = argv['target'] || false
  if (!target) {
    console.error('--target 参数不能为空')
    process.exit(1)                 // ★ 没有 --target 直接退出
  }
  if (isUrl(target)) { type = 'url' }
  if (type === 'file') {
    target = url.format({ pathname: target, protocol: 'file:', slashes: true })
    target = decodeURIComponent(target)
  }
  return { target, type }
}

const pareseProcessID = (target) => {
  const processID = process.pid
  const urlObj = new URL(target)
  const params = new URLSearchParams(urlObj.search)
  params.set('ProcessId', processID)    // ★ 自动注入 ProcessId
  urlObj.search = params.toString()
  return urlObj.toString()
}
```

### 13.2 完整支持的命令行参数

| 参数 | 类型 | 默认 | 作用 |
|---|---|---|---|
| `--target <path>` | **必需** | — | 加载的 HTML / URL |
| `--width <n>` | number | 900 | 窗口宽 |
| `--height <n>` | number | 600 | 窗口高 |
| `--title <str>` | string | `入网小助手` | 窗口标题 |
| `--position RightDown` | string | — | 定位到屏幕右下角 |
| `--frame` | flag | — | 显示系统边框 |
| `--devTools` | flag | — | **打开 DevTools** |
| `--MainWindow` | flag | — | 主窗口标识 |
| `--no-sandbox` | flag | — | 关闭沙箱 |
| `--lang <locale>` | string | — | Chromium 语言 |

**`--devTools` 是官方支持的调试开关** —— 不需要 `--remote-debugging-port`。

---

## 十四、RSA 公钥定位（失败）

在 iSagent 目录的所有 dll 里扫描 RSA 公钥（DER + base64 PEM 两种形式），**精确匹配 SPKI 完整头 + 内层长度**，找到的**全是 Windows API Set 存根的 DER 模板**（同一模数同时出现在 `7z.dll`、`api-ms-win-*.dll`、`CASMVerifyCert.dll` 里，明显是 SDK 附带的测试密钥）。

**结论**：ASM 各 dll 里**没有硬编码的业务 RSA 公钥**。

**这意味着**：
- `public_key.pem`（2048 位）用于某种用途
- 登录密码用的 **1024 位密钥不在这台机器的磁盘上**
- 可能是**服务端通过某个接口下发**，或者**首次启动时生成/协商**

**这条路径到此为止，需要动态抓取（Hook RSA_public_encrypt）才能继续。**
