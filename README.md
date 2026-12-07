# FlClash 分应用代理管理器 (Windows)

一个轻量级 Windows 桌面可视化工具，用于管理 **FlClash (Mihomo)** 的**分应用白名单代理**。无需手动编辑 YAML 配置文件，勾选需要走代理的应用并点击「保存并热更新」即可秒生效，其余所有软件默认直连。

## 界面预览

| 深色主题 | 浅色主题 |
| :---: | :---: |
| ![深色主题界面](docs/screenshot-dark.png) | ![浅色主题界面](docs/screenshot-light.png) |

## 核心功能

- **自动扫描本机应用**：通过原生 Win32 / COM 快速扫描开始菜单、桌面快捷方式、已安装软件、运行中进程与当前联网进程，并提取真实应用图标。
- **白名单分应用代理 / 一键切换模式**：支持「白名单代理（仅勾选应用走代理）」与「全部应用代理」一键切换；内联写入 `PROCESS-NAME` 规则，避免 FlClash 的 `SAFE_PATHS` 沙盒路径限制。
- **同目录子进程扫描**：针对 Electron、游戏启动器、IDE 后台服务（如 `language_server.exe`）等通过子进程联网的应用，支持右键一键查看并勾选同目录其他 `.exe`。
- **防回环保护**：自动屏蔽 FlClash / Mihomo 内核进程被误加入白名单，防止流量回环死锁。
- **多主配置文件与链式代理支持**：支持在设置中选择任意主配置文件（默认 `flclash-per-app.yaml`，也支持链式落地配置如 `flclash-native-per-app.yaml`），自动识别 `# --- APP_PROXY_START/END ---` 与 `# --- NATIVE_APP_PROXY_START/END ---` 标记对，仅原地更新规则段，不触碰代理组、节点、`dialer-proxy`、`dns` 与 `tun`；手动指定主配置时缺标记将拒绝写入，保护原文件不被误改。
- **一键热更新与结构预检保护**：通过 FlClash (Mihomo) External Controller RESTful API（默认 `127.0.0.1:9090`）热加载配置；热更新前自动通过 `GET /proxies` 校验代理组、节点、`Proxy` 成员列表及 `dialer-proxy` 链式结构（支持 block-style、flow-style 与 `proxy-providers`），不一致或 API 无法确认时自动拦截，防止误覆盖运行中配置；写入前自动在 `backups/` 目录生成带时间戳备份（按原文件名保留最近 5 份），并仅同步同标记且同结构的 FlClash `profiles/*.yaml` 副本。
- **系统托盘与单实例守护**：
  - 点击右上角 `×` 隐藏到系统托盘后台运行（首次弹窗提示），最小化 `—` 正常缩入任务栏（也可勾选「最小化隐藏任务栏图标」）；
  - 托盘单击/双击恢复主窗口，右键菜单支持「显示主窗口 / 立即热更新到 FlClash / 退出」；
  - 内置 Win32 命名互斥锁单实例检测，重复打开时自动唤起已有窗口到前台。
- **深色 / 浅色双主题 & 高分屏适配**：支持 100% / 125% / 150% DPI 缩放、自定义细滚动条与快捷键（`Ctrl+F` 搜索、`Space` 勾选、`F5` 刷新、`Esc` 清空搜索、`Ctrl+S` 保存热更新）。

## 依赖环境与 FlClash 配置要求

1. **操作系统**：Windows 10 / 11
2. **Python 环境**（源码运行）：Python 3.10+
3. **FlClash 基础设置**：
   - 在 FlClash 左侧「配置 → + → 从文件导入」导入你的 `flclash-per-app.yaml` 并启用；
   - 仪表盘开启 **「虚拟网卡 (TUN)」**（分应用进程识别必需）；
   - 仪表盘关闭 **「系统代理」**（避免浏览器等软件绕过进程分流）；
   - 出站模式选择 **「规则 (Rule)」**；
   - 开启热更新 API：进入 FlClash **「设置 → 基本配置 → 外部控制」**，填入 `127.0.0.1:9090`（若设置了 Secret，请在本工具右上角「API 设置」中同步填写）。

## 配置说明

仓库仅提供脱敏示例配置，不含任何真实节点或密钥：

1. 将 [flclash-per-app.example.yaml](flclash-per-app.example.yaml) 复制为 `flclash-per-app.yaml`（如需使用链式落地配置，可参考 [flclash-native-per-app.example.yaml](flclash-native-per-app.example.yaml)），将 `example.com`、`YOUR_UUID`、`YOUR_PASSWORD` 等占位符替换为你的实际节点信息。
2. （可选）将 [app_proxy_settings.example.json](app_proxy_settings.example.json) 复制为 `app_proxy_settings.json` 自定义界面设置：
   - `api_url`：FlClash 外部控制地址，默认 `http://127.0.0.1:9090`
   - `secret`：外部控制鉴权密钥，未设置时留空 `""`
   - `default_proxy_node`：热更新后默认选中的出口节点名（留空则自动优先选择 `Fallback` 或第一个可用非直连节点）
   - `main_config_path`：自定义主配置文件路径（留空则沿用默认 `flclash-per-app.yaml`；手动指定时启用缺标记拒绝写入保护）
   - `auto_apply`：是否开启「勾选即热更新」（预检不通过时静默拦截，仅保存本地文件）
   - `hide_on_minimize`：是否开启「最小化隐藏任务栏图标」（默认 `false`）

## 运行方式（源码运行）

```powershell
# 1. 安装第三方依赖（仅 Pillow 与 pywin32）
pip install -r requirements.txt

# 2. 启动图形界面
python app_proxy_manager.py
```

## 自行打包为独立 EXE

本项目**全部源码公开，仅依赖 `Pillow` 与 `pywin32`**。由于 PyInstaller 单文件可执行程序偶发会被部分杀毒软件误报，**强烈建议自行审阅源码后本地一键打包**：

```powershell
# 安装 PyInstaller
pip install pyinstaller

# 运行一键打包脚本（沿用仓库内 app_icon.ico，自动打入 --icon 与 --add-data）
.\build.bat
```

打包完成后生成文件位于 `dist\FlClash应用代理管理.exe`，将该 `.exe` 与你的 `flclash-per-app.yaml` 放在同一目录即可双击运行（目标电脑无需安装 Python）。

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。
