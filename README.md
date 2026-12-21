# 票汇通 (PiaoHuiTong) — Local Offline Chinese Electronic Invoice (Fapiao) Batch Parser & Excel Exporter

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Privacy: 100% Offline](https://img.shields.io/badge/Privacy-100%25%20Local%20Offline-emerald.svg)](#隐私与离线保证)
[![Formats: PDF / OFD / XML](https://img.shields.io/badge/Formats-PDF%20%7C%20OFD%20%7C%20XML-blue.svg)](#核心特性)

> **100% Local, Zero-Upload Chinese Electronic Invoice (VAT PDF, 数电/Full-Digital PDF & XML, OFD) Batch Parser, Duplicate Detector, Auto-Renamer, A4 Multi-Up Print Imposition & Reimbursement Excel Generator.**
> 专为个人年底报销与中小微企业财务打造的纯本地电子发票处理工具——**零服务器上传、不收集任何财务隐私、断网也能秒速汇总！**

### English Overview (For Global & Overseas Chinese Finance Teams)

Processing China electronic invoices (*Fapiao* / 发票) for expense reimbursement is notoriously tedious across mixed formats (legacy VAT PDFs, State Taxation Administration 20-digit digital *Shudian* PDFs & `<EInvoice>` XML, and ZIP-based OFD archives). **PiaoHuiTong (票汇通)** extracts all **15 standard Fapiao fields** 100% offline on your own device (zero cloud upload), flags duplicate invoice numbers automatically, exports an HR/Finance-ready 3-sheet formatted `.xlsx` workbook with live `=SUM` / `=SUMIF` formulas, batch-renames files to standardized names, and imposes invoices 2-up or 4-up on A4 sheets with dashed cut lines.

- **Web App (Zero-Install, 100% Browser Local)**: Runs via bundled `PDF.js`, `JSZip`, and `pdf-lib` with zero external CDN dependencies. Includes a 1-click synthetic demo dataset.
- **Python CLI (MIT)**: Batch parse directories of PDF/OFD/XML invoices into styled Excel, standardized renamed folders, and A4 2-up / 4-up print PDFs.
- **Windows Standalone Pro EXE**: Zero-setup single-file offline desktop app for non-technical finance/HR staff — [Get PiaoHuiTong Pro (Lifetime Offline License)](https://jungal.live/buy?sku=INV).


![票汇通 PiaoHuiTong Cover](assets/cover-invoice.png)

🌐 **Live Zero-Upload Browser Demo (1-Click Synthetic Chinese Invoices)**: **[https://jungal.live/invoice/](https://jungal.live/invoice/)**

| Batch Parse + Red Duplicate Alert | Expense Category Breakdown | A4 2-Up / 4-Up Print Imposition |
| :---: | :---: | :---: |
| ![Parsed Demo](assets/ui-parsed-demo.png) | ![Categories](assets/ui-categories.png) | ![A4 Print](assets/a4-imposition-preview.png) |

---

## 核心特性 / Key Features

- **全格式电子发票支持**：
  - 增值税电子普通发票（PDF）
  - 增值税专用发票（PDF）
  - 全面数字化电子发票 / 数电发票（PDF & 官方 `<EInvoice>` XML）
  - OFD 电子发票（完整三层解析：内嵌 `original_invoice.xml` → `OFD.xml` 元数据 → `Content.xml` 空间版面）
- **15 项标准字段高精度提取**：发票类型、发票代码、发票号码、开票日期、购买方名称、购买方税号、销售方名称、销售方税号、项目/货物名称、金额(不含税)、税率、税额、价税合计、备注、源文件名称 + 自动费用分类。
- **智能防重复报销警示**：自动比对 `发票代码 + 发票号码`，标红重复发票并在实报总额中自动剔除，彻底杜绝重复贴票。
- **财务级 3 表 Excel 汇总导出 (`.xlsx`)**：
  1. `报销明细汇总`：深蓝表头、斑马纹、货币格式、重复行标红、真实 `=SUM()` 与 `=SUMIF()` 实报公式、A4 横向打印自适应。
  2. `费用分类汇总`：按交通差旅 / 住宿费 / 餐饮招待 / 办公用品 / 技术服务 / 快递物流自动统计占比。
  3. `重复发票核查`：清晰列明重复冲突文件与原文件对照。
- **批量规范重命名 & A4 2合1 / 4合1 拼版打印**：一键规范命名如 `{日期}_{销售方}_{价税合计}元_{发票号}.pdf`，并支持带虚线裁剪线的 A4 多合一拼版 PDF！

---

## 快速开始 / Quick Start

### 1. Python 命令行模式 (CLI)

```bash
pip install -r requirements.txt

# 批量解析文件夹内全部 PDF / OFD / XML 发票，导出 Excel、规范重命名并生成 A4 二合一打印 PDF
python cli/invoice_cli.py ./fixtures \
  --excel ./报销汇总表.xlsx \
  --rename-dir ./已规范重命名 \
  --a4 ./A4二合一打印.pdf --layout 2
```

### 2. 纯浏览器离线网页版 (Web Core)

```bash
# 启动任意本地静态服务器打开 web/ 目录（所有解析 100% 在浏览器本机完成）
python -m http.server 8080 --directory web
# 浏览器访问 http://127.0.0.1:8080 并点击「✨ 加载演示发票一键体验」
```

### 3. 运行内置自动化测试（含 8 份仿真中国电子发票）

```bash
python tests/test_py_engine.py
```

---

## 版本对比：开源免费版 vs 桌面专业版 / Edition Comparison

| 功能特性 | MIT 开源核心版 / 在线体验版 | 票汇通专业版 / Windows 独立桌面 EXE |
| --- | :---: | :---: |
| 100% 本地离线运行（零文件上传） | ✅ | ✅ |
| 增值税普票 / 专票 PDF / 数电 PDF & XML / OFD 解析 | ✅ | ✅ |
| 15 项字段提取 + 智能防重复报销标红 | ✅ | ✅ |
| 3 表财务级格式化 Excel 导出（含公式） | ✅ | ✅ |
| 在线网页版单批处理张数 | 单批限 5 张 | **不限张数（百张秒级汇总）** |
| 可视化界面一键规范重命名导出（ZIP / 文件夹直出） | CLI 支持 | **GUI 一键完成（支持自定义模板）** |
| 可视化界面 A4 2合1 / 4合1 矢量拼版打印（含裁剪虚线） | CLI 支持 | **GUI 一键生成（兼容 OFD/XML 自动转凭证）** |
| Windows 免环境单文件 `.exe`（双击即用、无黑框） | ❌ 需配置 Python | **✅ 开箱即用，附赠离线网页专业版 + 说明书** |

> 🚀 **不想折腾 Python 环境？需要开箱即用的 Windows 独立离线专业版 EXE + 无限批量激活密钥？**
> 👉 [立即获取「票汇通专业版」（一次买断 · 永久离线 · 自动发货）](https://jungal.live/buy?sku=INV)

---

## 隐私与离线保证 / Privacy Guarantee

所有发票解析均在用户本机执行：
- Web 版使用本地打包的 `PDF.js`、`JSZip` 与 `pdf-lib`，**无任何外部 CDN 依赖**，解析过程零网络请求。
- CLI / 桌面版使用本地 `pdfplumber`、`pypdf`、`openpyxl` 与 `reportlab`（全部为宽松 MIT/BSD 许可）。
- 内置测试夹具均为程序生成的虚构企业仿真数据，不含任何真实个人或企业隐私信息。

## License

MIT License © 2026 轻舟效率工坊 (QingZhou Tools)

---

## ⛵ QingZhou Studio Offline Productivity Suite / 轻舟效率工坊开源矩阵

Explore all 4 privacy-first, zero-upload tools at **[https://jungal.live](https://jungal.live)** — or grab the **[All-Access Offline Lifetime Bundle ($29 — includes CineShot Pro + all 3 utilities)](https://jungal.live/buy?sku=ALL)** (includes all 3 Windows offline `.exe` editions + 1 universal Ed25519 Pro key).

| Tool | What It Solves Locally | Free Online Demo | Open-Source Repo |
| :--- | :--- | :---: | :---: |
| 🎬 **CineShot Studio / 录屏工坊** *(Flagship)* | 100% Local Windows & Browser Screen Studio Alternative — Spring Auto-Zoom, OBS MP4 Motion Scan & 48kHz AAC WebCodecs MP4/GIF | [Live Studio](https://jungal.live/studio/) | [GitHub](https://github.com/ylty1516/cineshot-studio) |
| 🎉 **StarAura 3D Raffle / 星耀年会 3D** | Offline 60fps 3D Big-Screen Party & Event Lucky Draw (Excel Import/Export, Zero Wi-Fi) | [Live Demo](https://jungal.live/lottery/) | [GitHub](https://github.com/ylty1516/xingyao-lottery-3d) |
| 🧾 **PiaoHuiTong / 票汇通** *(this repo)* | 100% Local Chinese e-Invoice (PDF / OFD / XML) Batch Parser to Excel + Duplicate Check + A4 Print | [Live Demo](https://jungal.live/invoice/) | [GitHub](https://github.com/ylty1516/piaohuitong-invoice-excel) |
| 🧰 **LocalBox Studio / 极速离线办公箱** | 100% Local Zero-Upload PDF (Merge/Split/Watermark/Compress) & Excel (Merge/Split/2-Table Diff) | [Live Demo](https://jungal.live/office/) | [GitHub](https://github.com/ylty1516/local-office-toolbox) |
