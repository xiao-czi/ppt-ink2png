# AGENTS.md — 给接手这个项目的 AI 的说明

> 任何人（或任何 AI 编程工具：Codex / Claude Code / Cursor / Trae 等）接手本项目前请先读完本文件。

## 项目是什么

Windows 桌面工具 **PPT 笔迹转 PNG（PPT Ink2PNG）**：读取带手写批注的 `.pptx`，把笔迹（PowerPoint/WPS 的「墨迹」`contentPart` + InkML、以及自由曲线 `p:sp` + `custGeom`）导出成透明底 PNG，并可生成一份把笔迹替换为 PNG 的新 PPT，观感与原稿一致。支持批量。

## 文件结构

| 文件 | 作用 |
| --- | --- |
| `ppt_ink2png.py` | 核心库 + 命令行：解析 pptx（zip + lxml）、找笔迹、生成只含笔迹的临时 PPT、PowerPoint COM / LibreOffice 渲染、双背景解方程抠透明 PNG、裁切、替换回 pptx、批量与汇总 |
| `ppt_ink2png_gui.py` | 图形界面（CustomTkinter）+ exe 入口：只开 GUI（不解析命令行参数，界面上没有指令输入区）；含胶囊三按钮的浅色/深色外观、批量线程、日志队列 |
| `build.py` / `build.bat` | PyInstaller 一键打包（`--collect-all customtkinter`，嵌入 `assets/icon.ico`） |
| `assets/icon.ico`、`docs/*.png` | 图标与 README 截图 |
| `README.md` / `CHANGELOG.md` / `LICENSE` | 文档、更新日志、许可（MITNC-1.1，SPDX: LicenseRef-MITNC-1.1，source-available） |
| `PPT笔迹转PNG.exe` | 打包好的成品（根目录这份即当前版本） |

## 本机环境（重要）

- 系统：Windows 11，PowerShell 7；**没有 Bash**。屏幕 2880×1800，缩放 200%（逻辑 1440×900）。
- **Python 必须用完整路径**：`C:\Users\austi\AppData\Local\Programs\Python\Python312\python.exe`
  - 直接敲 `python` 会命中沙箱 runtime（缺 lxml），`py` 不在 PATH。
  - 该 Python 已装：lxml、Pillow、numpy、pywin32、customtkinter、pyinstaller。
- 本机装有 Microsoft PowerPoint（可用 COM，`win32com.client.Dispatch("PowerPoint.Application")`），**没有 LibreOffice**。
- 测试样本在 `E:\数学\`（U 盘/移动盘，可能临时断开）：
  - `基础练习(21).pptx` 6 页全有墨迹；`27.4二次函数与一元二次方程.pptx` 8 页 6 页有；`校本31.2(4).pptx` 4 页 2 页有；`基础练习(22).pptx` 0 页（对照组，纯图片）。

## 常用命令

```powershell
$py = "C:\Users\austi\AppData\Local\Programs\Python\Python312\python.exe"
cd "C:\Users\austi\Doubao\chats\2026-12-09\new-chat-2"

# 语法检查
& $py -c "import ast; [ast.parse(open(f,encoding='utf-8').read()) for f in ('ppt_ink2png.py','ppt_ink2png_gui.py')]"

# CLI（只有 ppt_ink2png.py 支持；exe 只开界面）：检查 / 转换 / 批量
& $py -u ppt_ink2png.py "E:\数学\校本31.2(4).pptx" --list
& $py -u ppt_ink2png.py "E:\数学\校本31.2(4).pptx" -o "_out" --mode both   # 默认 400 dpi

# 打包（产物 dist\PPT笔迹转PNG.exe，再复制到根目录）
& $py build.py --clean
Copy-Item dist\PPT笔迹转PNG.exe . -Force
```

## 设计约束（用户明确要求，改代码时不要破坏）

1. **输出**：批量平铺到输出目录，不再套子文件夹；PPT 文件名保持原名，**不带 `_png` 后缀**；笔迹 PNG 在平铺时加 `<文件名>_` 前缀防重名；没有笔迹的 PPT 原样复制到输出目录。
2. **保真**：PNG 是双背景（白/黑）渲染后按 `alpha = 1 - (W-B)/255`、`color = B/alpha` 解出来的真正透明底；替换时按原 xfrm 外接框、原层级贴回。
3. **可打开**：替换后要清理动画时间轴里指向已删节点的悬挂引用（`drop_timing`），否则 PowerPoint 报文件损坏。
4. **速度**：整批复用同一个 PowerPoint 实例（`_get_ppt()` / `close_renderer()`），只导出有笔迹的页；批量默认跳过已完成文件（`--overwrite` 强制重做）。
5. **界面**：高 DPI 下字要清晰（`SetProcessDpiAwareness(2)` + 按 `winfo_fpixels('1i')/96` 缩放 ttk 行高/列宽）；窗口不能跑出屏幕（`_place_window` 按工作区居中）；浅色/深色切换（`PALETTES` 两套配色 + `self._reg(widget, fg_color="CARD", ...)` 注册；`set_appearance()` 切换；偏好存 `%APPDATA%\ppt-ink2png\settings.json`；system 模式在 `pump()` 里每 5 个周期读一次注册表跟随）；切换时**不要**再调用 `ctk.set_appearance_mode()`（会触发 CTk 全量重绘，用户反馈卡），也不要 `refresh_tree()`，只改颜色/样式。
6. 默认清晰度 **400 dpi**（GUI 下拉默认项与 CLI `--dpi` 默认值保持一致）；用户偏好：直接给能跑的结果，少折腾环境；改完自己实测样本并核对输出。

## 踩过的坑

- 早期 `.bat` 写成 UTF-8 BOM + LF，导致 cmd 把内容当命令逐行执行报错——如果要写 bat，必须 **GBK/ANSI + CRLF + 无 BOM**。
- exe 是 `--windowed` 且**只开图形界面**（用户要求，不要再往 exe 里加命令行参数解析）；CLI 一律用 `python -u ppt_ink2png.py ...`，stdout 编码为 GBK。
- 测试 GUI 截图：`PrintWindow` 只能截到屏幕内的区域，窗口必须先摆进屏幕；或者用 `PIL.ImageGrab.grab()`（先设 DPI 感知）。
- 自动化测试 bat/脚本时末尾 `pause` 会挂住，注意 `< nul` 或直接调 Python。
- 本地 git 仓库已初始化（`.git`），但**不要自动 push / 建远程仓库 / 发布 Release**；用户未明确要求时，任何对外上传都不要做。

## 想改什么时的入口

- CLI 参数与批处理：`ppt_ink2png.py` 的 `main()` / `_run()` / `gather_targets()` / `out_dir_for()` / `has_result()` / `inspect_deck()`。
- 抠像与替换：`ppt_ink2png.py` 的 `render()`、`compose_embedded()`、`crop_rendered_page()`、`replace_ink_with_picture()`、`process()`。
- 界面：`ppt_ink2png_gui.py` 的 `App`（`_build_*`、`set_appearance()`、`run_batch()`）。
- 版本号在 `ppt_ink2png.py` 的 `__version__`；发版改动请同步 `CHANGELOG.md`。