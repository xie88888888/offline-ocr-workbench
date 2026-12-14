# 本地离线 OCR 办公工作台 v2.0（PDF 转 Word + 批量发票转 Excel）

> 100% 纯本地离线运行 · 基于 **ONNX Runtime**（Intel / AMD 全平台通用）· 文件绝不上传云端 · 保护合同与财务报销隐私

---

## 核心功能

### 1. 扫描版 / 图片版 PDF 一键转可编辑 Word (`.docx`)
- 支持多页纯图片 PDF、扫描件、手机拍照文档
- **智能双通道极速解析**：电子版 PDF 毫秒直读原生文字层；扫描版自动走本地离线 RapidOCR
- **左右分栏实时对照**：左侧原件、右侧可直接改字校对，支持大文件真实逐页进度条，一键导出排版工整的 `.docx`

![PDF 转 Word 界面](docs/ui_pdf_word.png)

### 2. 批量电子发票 / 照片一键汇总 Excel 报销表 (`.xlsx`)
- 支持一次多选拖入多张电子发票 PDF / JPG / PNG
- 自动提取：**开票日期、发票号码、销售方名称、费用项目、不含税金额、税额、价税合计**
- 网页表格支持行内直接修改并实时重算总金额，导出的 `.xlsx` 自带标准样式与 **`=SUM(...)` 合计公式**

![批量发票转 Excel 界面](docs/ui_invoice_excel.png)

---

## 快速开始（Windows 仅需 3 步）

### 第 1 步：安装 Python（如电脑已有请跳过）
- 前往 [Python 官网](https://www.python.org/downloads/) 下载安装 **Python 3.9 ~ 3.12**（安装界面务必勾选 **`Add Python to PATH`**）。

### 第 2 步：首次安装离线依赖（仅首次需联网约 30 秒）
- 点击本仓库右上角绿色按钮 **`Code` → `Download ZIP`** 下载解压；
- 双击文件夹里的 **`首次安装依赖.bat`**，等待自动安装完成（使用清华镜像源加速）。

### 第 3 步：一键启动（以后断网也能用！）
- 双击 **`一键启动.bat`**，浏览器会自动打开 `http://127.0.0.1:8795/`；
- 可直接拖入自带的 `测试样例/` 文件夹里的扫描版 PDF 和 3 张电子发票体验完整功能！

---

## 技术栈
- 离线 OCR 推理：`rapidocr-onnxruntime`（ONNX Runtime，Intel / AMD / 无独显电脑全兼容）
- PDF 解析渲染：`PyMuPDF (fitz)`
- 文档导出：`python-docx`（Word）、`openpyxl`（Excel）
- 前端界面：纯原生 HTML5 + CSS3 玻璃拟态（支持暗色 / 亮色一键切换，零前端构建依赖）

## License
MIT License
