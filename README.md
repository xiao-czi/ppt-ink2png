# PPT 笔迹转 PNG（PPT Ink2PNG）

把带手写批注的 PowerPoint / WPS 课件里的**笔迹**提取成**透明背景 PNG**，并生成一份「笔迹已替换为图片、外观与原稿一致」的新 PPT。
自带现代化图形界面（浅色 / 深色外观）、命令行接口，可批量处理整个课件文件夹。

![界面预览（浅色）](docs/preview.png)

![界面预览（深色）](docs/preview_dark.png)

> 左边是原稿，右边是替换后的 PPT：圈画、勾、批注的位置和颜色完全一致，只是从「墨迹对象」变成了普通图片，任何设备 / 软件 / 投屏都能正常显示。

![原稿 vs 替换版](docs/compare.png)

## 特性

- **支持两类笔迹**
  - PowerPoint / WPS 的「墨迹」：`mc:AlternateContent` → `p:contentPart`（InkML）+ 兼容图片
  - 自由曲线形状：`p:sp` + `custGeom`（无填充的自由曲线）
- **真正的透明底 PNG**：把整页只保留笔迹，分别铺白底、黑底各渲染一次，再按像素解方程还原真实颜色与透明度 —— 贴到深色背景上也不发白、不带底色块
- **观感不变**：PNG 按原外接框、原尺寸、原层级贴回，其余元素一律不动；自动清理指向已替换图形的动画时间轴悬挂引用，生成的文件可正常用 PowerPoint / WPS 打开编辑
- **高清输出**：调用本机 PowerPoint COM，以 150–600 dpi 重新渲染；未安装 PowerPoint 时自动退回文件自带的兼容图片
- **批量转换**：整个文件夹 / 多个文件 / 含子文件夹；平铺输出不套子目录，重名自动编号；没有笔迹的课件原样复制；默认跳过已转换过的文件
- **文件名保持原样**：输出的 PPT 就叫 `<原文件名>.pptx`，不带 `_png` 后缀；输出目录与源目录相同时会自动改名避免覆盖原稿
- **快**：整批复用同一个 PowerPoint 实例（不再每个文件开关两次），并且只导出真正有笔迹的页面
- **浅色 / 深色外观**：右上角胶囊形三按钮 ◐ 跟随系统 / ☀ 浅色 / ☾ 深色，直接点选、记住上次选择；深色下标题栏也一起变深
- **图形界面 + 命令行**：exe 双击打开界面；命令行入口在 `ppt_ink2png.py`（支持 `--list`、`--json`、`--version` 等，主要面向开发与自动化）

![透明底笔迹效果](docs/demo.png)

## 快速开始

### 方式一：下载 exe（推荐）

到 Releases 下载 `PPT笔迹转PNG.exe`，双击即可使用，不需要安装 Python。

> 需要转换「自由曲线」类笔迹时请确保本机装有 Microsoft PowerPoint（程序会在后台自动调用，不会弹窗）。

### 方式二：从源码运行

```bash
pip install -r requirements.txt
python ppt_ink2png_gui.py      # 图形界面
# 或
python ppt_ink2png.py --help   # 命令行
```

## 图形界面用法

1. 点「＋ 添加文件」选 PPT，或「添加文件夹」一次加整个目录（可勾选「文件夹含子文件夹」）。列表会直接显示每份课件的页数和笔迹页数。
2. 选择**输出内容**：
   - **笔迹 PNG + 替换 PPT**（默认）
   - **只要笔迹 PNG**
   - **只要替换 PPT**
   - **整页 PNG**（整页导出，不做抠图）
3. 选择**清晰度**（150 / 240 / 300 / 400 / 600 dpi，默认 400）。
4. 选**输出位置**（留空则在每个 PPT 旁边生成 `<文件名>_ink` 或 `<文件名>_png` 文件夹）。
5. 点「开始转换」。列表实时显示状态（完成 / 无笔迹(已复制) / 已跳过 / 失败 / 已取消），底部显示进度和日志；转换中可以点「停止」，当前文件完成后中止。
6. 右上角「关于」左边的胶囊里是外观切换：◐ 跟随系统 / ☀ 浅色 / ☾ 深色，点哪个用哪个，下次启动记住上次选择。

## 命令行用法

> exe 只打开图形界面，不接受命令行参数；下面的命令行用 `python ppt_ink2png.py` 调用（适合开发和自动化脚本，AI 测试也用它）。

```bat
:: 整个文件夹批量，结果平铺到 D:\导出
python ppt_ink2png.py "E:\数学" -o "D:\导出"

:: 只要透明 PNG
python ppt_ink2png.py "E:\数学" -o "D:\导出" --mode extract

:: 只要替换版 PPT，含子文件夹，跳过已转换
python ppt_ink2png.py "E:\数学" -o "D:\导出" --mode replace -r --skip-existing

:: 只检查每份课件有几页笔迹，不转换
python ppt_ink2png.py "E:\数学" --list

:: 机器可读输出（日志走 stderr，stdout 是 JSON）
python ppt_ink2png.py "E:\数学" -o "D:\导出" --json
```

| 参数 | 说明 |
| --- | --- |
| `paths…` | 一个或多个 pptx / pptm 文件，或文件夹 |
| `-o, --out DIR` | 输出目录（结果平铺在这里；留空则在每个 PPT 旁边建文件夹） |
| `--mode extract\|replace\|both\|slide` | 只导出 PNG / 只生成替换版 PPT / 两者都要（默认）/ 整页导出 |
| `--dpi N` | 渲染精度，默认 400（范围 96–600） |
| `-r, --recursive` | 文件夹模式下包含子文件夹 |
| `--skip-existing` | 已经转换过的文件跳过 |
| `--overwrite` | 批量时强制重做已经转换过的文件 |
| `--backend auto\|powerpoint\|libreoffice` | 渲染器，默认自动（Windows 优先 PowerPoint） |
| `--list` | 只列出页数和有笔迹的页码 |
| `--json` | 输出机器可读 JSON 结果 |
| `--version` / `-h, --help` | 版本 / 帮助 |

### 输出规则

- **指定了 `-o/--out`**：所有结果平铺进该文件夹，不再套一层子文件夹。
  - 替换版 PPT 文件名与原名相同：`<文件名>.pptx`（不带 `_png`）
  - 笔迹 PNG 加文件名前缀避免重名：`<文件名>_slide03_ink.png`
  - 没有笔迹的课件原样复制过去：`<文件名>.pptx`
- **未指定输出位置**：在源文件旁边生成 `<文件名>_ink/`（或 `--mode replace` 时 `<文件名>_png/`）。
- 如果输出目录就是源目录，文件会存为 `<文件名> (转换版).pptx`，绝不覆盖原稿。

## 工作原理

1. **识别笔迹**：解析 `ppt/slides/slideN.xml` 及其关系，找出「墨迹」`contentPart` 和自由曲线 `p:sp`（含组合变换换算外接框）。
2. **渲染**：生成两份只保留笔迹的临时 PPT（其余元素全部剥掉、删掉动画时间轴），分别铺纯白底与纯黑底，由 PowerPoint 导出页面图片。
3. **抠像**：对白底图 `W` 和黑底图 `B` 逐像素解方程：
   - `alpha = 1 - (W - B) / 255`（每通道取最大）
   - `color = B / alpha`（alpha 很低时取 0）

   得到真正保留笔迹颜色与笔压透明度的 RGBA 图片，按笔迹外接框裁切。
4. **替换（可选）**：把 PNG 以原外接框尺寸写回 `ppt/media/`，将原墨迹节点/自由曲线替换成 `p:pic`，并修补关系与时间轴引用。

## 已知限制

- 只处理「墨迹」与「自由曲线」两类笔迹对象；用「插入 → 图片」贴进去的截图不算笔迹，会按「无笔迹」处理并原样复制。
- 自由曲线类笔迹的高清转换需要本机有 PowerPoint（Windows）或 LibreOffice；两者都没有时只能用文件自带的兼容图片（墨迹类）。
- 仅支持 `.pptx` / `.pptm`（不支持旧版 `.ppt`）。
- `--mode slide` 整页导出时，平铺到同一输出目录会使用 `<文件名>_slideNN.png` 前缀。

## 开发与构建

```bash
pip install -r requirements.txt pyinstaller
python build.py --clean        # 生成 dist/PPT笔迹转PNG.exe
```

仓库结构：

```
ppt_ink2png.py        # 核心：解析 / 渲染 / 抠像 / 替换 / 命令行
ppt_ink2png_gui.py    # 图形界面（CustomTkinter）与 exe 入口
assets/icon.ico       # 图标
docs/                 # 截图
build.py / build.bat  # 一键打包
AGENTS.md             # 给接手项目的 AI 编程工具的说明
.github/workflows/    # CI：推送构建，v* 标签自动发 Release
```

## 许可证

本项目采用 **MIT + No Capture License (MITNC-1.1)**，全文见 [LICENSE](LICENSE)（SPDX：`LicenseRef-MITNC-1.1`，属于 source-available，不是 OSI 批准的开源许可）。

- 对普通个人与公司授予 MIT 级别的使用、修改、分发权利
- 仅按**行为**排除触发「不对称研究限制」或「不对称 VIP 门控」的机构（详见 LICENSE 第 2 条），停止相关行为满 30 天后权利自动恢复
- 转载或分发时需保留版权声明、完整许可文本与 SPDX 标识
- 许可模板来自 [the-shop/mitnc](https://github.com/the-shop/mitnc)