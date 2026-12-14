# eruda 生产启用条件

> 对象：`Qrc\dist\js\main.js.map` → `src/render/utils/bootstrap.js` / `components/layout/devTools.vue`
> 结论：**Qt WebChannel 构建（AssUI_515.exe / AssUI.exe）默认初始化 eruda，仅 `display:none`；`localStorage.showDebuger` 为真即显示**

---

## 一、初始化条件

```js
// src/render/utils/bootstrap.js
initEruda() {
  // xp 下的 qtWebKit 需要这个调试工具，否则会影响直接按 f12 打开的调试工具
  if (!isQtWebChannel()) {
    return false          // ← 非 Qt WebChannel（如 Electron）直接跳过
  }
  eruda.init()
  document.getElementById('eruda').style = 'display:none'   // ← 只是隐藏
}
```

- `eruda` 版本：**v2.11.2**（`src/render/utils/debugger/eruda.js`，499,011 B）
- 触发条件：`isQtWebChannel() === true`
  → `AssUI_515.exe`（Qt5 WebEngine）与 `AssUI.exe`（Qt WebKit）**都满足**
  → `AssUI_Elec.exe`（Electron）**不满足**，不加载

## 二、显示开关

```js
// src/render/components/layout/devTools.vue
data() { return { showDebbuger: false, maxOrMin: 'mini' } },
watch: {
  showDebbuger(val) {
    document.getElementById('eruda').style = val ? 'display:block' : 'display:none'
  }
},
created() { this.initState() },
methods: {
  initState() { this.showDebbuger = localStorage.getItem('showDebuger') || false },
  close() { this.showDebbuger = false; localStorage.removeItem('showDebuger') }
}
```

→ **开关就是 `localStorage['showDebuger']`**（注意拼写 `Debuger`，少一个 g）。

## 三、实际影响

| 场景 | 结果 |
|---|---|
| Qt 构建 + `showDebuger` 未设 | eruda 已 `init()`，DOM 存在但 `display:none` |
| Qt 构建 + `localStorage.showDebuger = true` | **全屏调试面板**（Console / Elements / Network / Resources / Sources） |
| Electron 构建 | 不加载 eruda；需 `--remote-debugging-port=9222` 走 CDP |

## 四、利用路径

1. **任意 XSS / 前端注入** → `localStorage.setItem('showDebuger', true)` → 拿到完整调试器
2. **`WebCall_AssShellOpen(File, Params, ResType)`** 打开 `http://127.0.0.1:36610/...` 页面后注入
3. **本地写 Qt WebEngine 的 LocalStorage 数据库**（`%LOCALAPPDATA%\iSagent\QtWebEngine\Default\Local Storage`）→ 直接置位
4. 拿到 eruda 后可：
   - 读 `window` 上的 `eleIPC` / `$ipcSend` → 调任意 `WebCall_*`
   - 看 Network 面板 → 拿到 36600/36610 明文报文
   - 执行 `agentApi.fileTools.SaveStrToFile(...)` 写任意文件

## 五、修复建议（产品侧）

```js
initEruda() {
  if (!isQtWebChannel()) return false
  if (process.env.NODE_ENV === 'production') return false   // ← 应加这一行
  ...
}
```

并把 `showDebuger` 开关改为服务端下发的编译期常量，而非 `localStorage`。

## 六、复现

```powershell
# 1. 找到 Qt WebEngine 的 Local Storage
dir "$env:LOCALAPPDATA\iSagent\QtWebEngine\Default\Local Storage"
# 2. 用 sqlite3 写入 showDebuger=true（leveldb 需同法）
# 3. 重启 AssUI_515.exe，观察右下角 eruda 图标出现
```