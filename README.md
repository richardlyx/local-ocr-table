# Local OCR Table - 本地 OCR 表格整理工具

从图片中提取表格数据并导出为 Excel 文件。

## 功能特性

- **本地 OCR 识别**：使用 macOS Vision 框架进行文字识别，数据不上传云端
- **智能表格整理**：自动识别表格结构，整理为规范的 Excel 格式
- **批量处理**：支持多张图片同时处理
- **macOS 原生窗口**：独立窗口应用，无需打开浏览器

## 系统要求

- macOS 12.0 或更高版本
- Apple Silicon (M1/M2/M3/M4) / Intel Mac

## 安装方法

1. 从 [Releases](../../releases) 页面下载最新的 `LocalOCRTable.dmg`
2. 打开 .dmg 文件
3. 将 `Local OCR Table.app` 拖拽到 `Applications` 文件夹
4. **首次打开**：右键点击应用 → 选择「打开」→ 确认（因未经过 Apple 公证）

## 技术架构

- **Swift Wrapper**：原生 macOS 窗口 (WKWebView)
- **Python Server**：HTTP 服务器 + OCR 处理逻辑 (PyInstaller 打包)
- **OCR Engine**：macOS Vision 框架 (Swift 预编译二进制)
- **依赖**：openpyxl (Excel 生成), Pillow (图片处理)
