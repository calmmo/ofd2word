# OFD 转 Word 本地化工具

一个带图形界面的本地小工具：**OFD → PDF（easyofd）→ Word/.docx（pdf2docx）**，全程本地处理，不联网、不上传文件。

## 一、目录内容

| 文件 | 说明 |
|---|---|
| `ofd2word.py` | 主程序（含 tkinter 界面 + 转换逻辑） |
| `requirements.txt` | 依赖清单 |
| `README.md` | 本说明 |
| `打包exe.bat` | Windows 一键打包脚本（双击运行） |

## 二、快速开始（Windows）

### 1. 准备 Python
安装 Python 3.10（勾选 "Add Python to PATH"）。

### 2. 安装依赖
在本目录打开命令行（地址栏输入 `cmd` 回车）：

```bat
pip install -r requirements.txt
```

国内网络慢可加镜像源：

```bat
pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
```

### 3. 运行
双击 `ofd2word.py`；或在命令行执行：

```bat
python ofd2word.py
```

### 4. 使用
1. 点「选择源文件」选 `.ofd`（也支持直接选 `.pdf`）。
2. 选择输出 Word 路径（默认同名同目录 `.docx`）。
3. 点「开始转换」，日志区会实时显示进度。
4. 完成后弹出**人工核对提醒**——请检查印章、字体、版式。

## 三、转换流程与降级策略

```
OFD 文件
  │
  ├─ 第一步：easyofd 解析 OFD（XML 压缩包）→ 渲染为 PDF
  │     └─ 失败则降级：调用本机 LibreOffice 命令行转 PDF
  │
  └─ 第二步：pdf2docx 读取 PDF → 重构为流式 Word（.docx）
```

- **降级策略**：easyofd 转换失败时，工具会自动查找本机 LibreOffice（`soffice.exe`）命令行转换作为兜底。LibreOffice 转换 OFD 通常需要额外安装 OFD 插件，程序会在日志里明确提示。
- **poppler 检测**：程序启动时会检测 PATH 中的 `pdftoppm/pdftotext` 并写入日志。easyofd 0.4.x 是纯 Python 实现，一般**不再强依赖 poppler**；若你用的是老版本且报错，安装 poppler 并加入 PATH 即可。

## 四、Windows 避坑指南

### 1. 字体缺失导致乱码 / 方块
红头文件、发票常包含 `仿宋_GB2312`、`方正小标宋简体` 等特殊字体。

- 程序在转换前会尝试把系统已有中文字体补进 easyofd 的字体目录做**自动映射替换**，并在日志里列出缺失字体。
- 若仍有方块/乱码：安装对应的系统字体（把字体文件复制到 `C:\Windows\Fonts`），或向文件提供方索取原字体。
- 常见字体映射见源码顶部的 `FONT_MAP`。

### 2. 电子印章 / 签名丢失
若 OFD 内含**国密算法加密的电子印章**，纯代码解析可能丢失印章图层。工具在转换完成后强制弹出**人工核对**提示，请检查印章是否完整；对印章保留要求极高的场景，建议人工比对原件。

### 3. 表格 / 版式错位
pdf2docx 对复杂版式是"尽力还原"，个别复杂表格可能需要手工微调。这属于 PDF→Word 的通用限制。

## 五、打包成独立 exe（内网无 Python 环境使用）

### 方式一：双击 `打包exe.bat`
编辑该 bat 确认路径无误后双击，生成的 exe 在 `dist/` 目录。

### 方式二：手动命令
```bat
pip install pyinstaller
pyinstaller -F -w -i none --name "OFD转Word工具" ofd2word.py
```
参数说明：
- `-F`：打包成单个 exe 文件
- `-w`：运行时不显示控制台黑窗口
- `--name`：exe 名称

把 `dist/OFD转Word工具.exe` 拷到内网电脑即可**零安装、双击使用**。

> 注意：exe 首次启动会解压到临时目录，可能稍慢；杀毒软件偶尔误报，加白名单即可。

## 六、常见问题

| 问题 | 处理 |
|---|---|
| 提示缺少 easyofd / pdf2docx | 执行 `pip install -r requirements.txt` |
| easyofd 转换失败 | 安装 LibreOffice 作为降级；或把出错的 OFD 发给 easyofd 作者 |
| 输出 Word 乱码 | 安装缺失字体（见四.1） |
| 找不到源文件 | 路径中不要有中文引号，重新选择 |
| 想处理扫描件 OFD | 需 OCR，本工具不含 OCR；可先用带 OCR 的 PDF 工具处理 |

## 七、依赖版本（已实测验证）

| 库 | 版本 | 说明 |
|---|---|---|
| Python | 3.8+（推荐 3.10） | 3.8/3.9 也可运行 |
| easyofd | >= 0.4.2 | 实测 20260427 版可用 |
| pdf2docx | >= 0.5.8 | 实测 0.5.8 可用 |
| reportlab | **== 4.2.5** | 锁定：5.x 要求 Python 3.10+，3.8/3.9 会报错 |
| PyMuPDF | **== 1.23.26** | 锁定：1.24+ 移除 `Rect.get_area()`，pdf2docx 会转换失败 |
| pillow | >= 10.0.0 | 图像处理 |

> 上述两个"锁定版本"是实测踩坑后的结论：若直接 `pip install` 最新版，
> 会出现 `reportlab requires 3.10+` 或 `AttributeError: 'Rect' object has no
> attribute 'get_area'` 报错。`requirements.txt` 已固定，按它安装即可避免。
