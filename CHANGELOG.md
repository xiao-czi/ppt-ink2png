# 更新日志

## v2.0.0 — 2026-12-28

### 界面
- 用 CustomTkinter 重做界面：卡片式布局、圆角、统一配色、状态色区分（完成 / 无笔迹 / 跳过 / 失败 / 转换中）
- 修复高分屏文字发糊：启动时开启 Per-Monitor V2 DPI 感知，并按真实 DPI 缩放字体、行高与列宽
- 窗口按工作区居中，不再跑出屏幕
- 文件列表直接显示每个课件的「X 页 · 笔迹 Y 页」，新增「检查笔迹」按钮
- 新增指令栏（`add` / `mode` / `dpi` / `out` / `list` / `start` / `stop` / `open` / `clear` / `help`）
- 新增「停止」按钮：当前文件完成后中止剩余任务

### 命令行
- exe 直接支持命令行（`PPT笔迹转PNG.exe [选项] 路径…`），双击仍是图形界面
- 新增 `--list`（只检查笔迹页数）、`--json`（机器可读结果）、`--version`
- DPI 上限从 400 提高到 600

### 开源
- 新增 MIT LICENSE、README、CHANGELOG、requirements.txt、build.py / build.bat
- 新增 GitHub Actions 工作流：推送自动构建 exe，打 `v*` 标签自动发布 Release

## v1.x — 2026-12-09 ~ 2026-12-12

- 支持 PowerPoint / WPS 的「墨迹」对象（`mc:AlternateContent` → `p:contentPart` → InkML + fallback 图）
- 支持自由曲线形状（`p:sp` + `custGeom`）
- 双背景渲染解方程：还原真实颜色与透明度，输出真正的透明底 PNG
- 替换版 PPT：按原位置、原尺寸贴回 PNG，处理动画时间轴悬挂引用，生成文件可正常打开
- 批量转换：文件夹 / 多文件 / 子目录；平铺输出、重名自动编号、无笔迹文件原样复制
- 输出 PPT 文件名保持原名，不带 `_png` 后缀；输出目录与源目录相同时自动改名避免覆盖
- 性能：整批复用同一个 PowerPoint 实例，只导出有笔迹的页面