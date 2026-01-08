# PPT 截屏软件

桌面小工具：把 PPT/PPTX 转成 Markdown 笔记 + 每页 PNG 图片。

## 功能

- 选择或拖拽 PPT/PPTX 文件
- 自动导出每页 PNG 图片（slide_01.png…）
- 提取标题和正文，生成 README.md 图文笔记
- 进度条 + 日志输出

旧版 `.ppt` 会先自动转换成 `.pptx` 再处理。

## 安装依赖

```bash
pip install -r requirements.txt
```

如需拖拽支持（可选）：

```bash
pip install tkinterdnd2
```

### 图片导出说明

- Windows：使用 PowerPoint COM，需安装 Office。
- macOS/Linux：使用 LibreOffice 先转 PDF，再用 `pdf2image` 转 PNG。

macOS 还需要安装 poppler（供 pdf2image 调用）：

```bash
brew install poppler
```

macOS 打包应用在 Finder 启动时没有终端 PATH，建议安装 LibreOffice 到 `/Applications`，
或确保 `soffice` 在 `/opt/homebrew/bin` 或 `/usr/local/bin`。
poppler 的 `pdftoppm` 也需要在 `/opt/homebrew/bin` 或 `/usr/local/bin`。

## 运行

```bash
python main.py
```

## 打包为可执行文件

安装打包工具：

```bash
pip install pyinstaller
```

打包：

```bash
python build.py
```

输出文件在 `dist/` 目录。

macOS 使用 `onedir` 方式生成 `.app`（更符合系统规范）。

### 双击脚本（可选）

- Windows: `build.bat`
- macOS/Linux: `build.sh`

### 图标（可选）

- Windows/Linux: 放置 `icon.ico` 到项目根目录。
- macOS: 放置 `icon.icns` 到项目根目录。

脚本会自动识别并打包图标。
