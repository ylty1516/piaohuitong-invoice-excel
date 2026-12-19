#!/usr/bin/env python3
"""
票汇通 (PiaoHuiTong) — Core 100% Local Offline Chinese Electronic Invoice Engine.

Supports:
- 增值税电子普通发票 (PDF)
- 增值税专用发票 (PDF)
- 全电/数电发票 (PDF & XML)
- OFD 电子发票 (ZIP containing OFD.xml / original_invoice.xml / Content.xml)

Features:
- Spatial layout-aware extraction for all 15 standard invoice fields
- Duplicate invoice detection (防重复报销警示)
- Formatted 3-sheet reimbursement Excel (.xlsx) export with real formulas
- Batch standardized auto-renaming (folder copy/rename or ZIP archive)
- A4 2-up / 4-up PDF print imposition (with cut-lines & OFD/XML voucher fallback)

License: MIT (100% permissive dependencies: pdfplumber, pypdf, openpyxl, reportlab)
"""

from __future__ import annotations

import io
import os
import re
import shutil
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pdfplumber
from pypdf import PageObject, PdfReader, PdfWriter, Transformation
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas


SUPPORTED_EXTENSIONS = {".pdf", ".ofd", ".xml"}


@dataclass
class InvoiceRecord:
    invoiceType: str = ""
    invoiceCode: str = ""
    invoiceNumber: str = ""
    issueDate: str = ""
    buyerName: str = ""
    buyerTaxId: str = ""
    sellerName: str = ""
    sellerTaxId: str = ""
    itemName: str = ""
    amountExclTax: float = 0.0
    taxRate: str = ""
    taxAmount: float = 0.0
    totalAmount: float = 0.0
    remark: str = ""
    sourceFile: str = ""
    # Derived / QA fields
    category: str = "其他费用"
    fileFormat: str = ""
    isDuplicate: bool = False
    duplicateOf: int | None = None
    duplicateStatus: str = "正常"
    parseMethod: str = ""
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _strip_ns(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _clean_text(s: str | None) -> str:
    if not s:
        return ""
    s = s.replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()


def _normalize_date(raw: str) -> str:
    if not raw:
        return ""
    raw = raw.strip()
    m = re.search(r"(\d{4})\s*[年\-/\.]\s*(\d{1,2})\s*[月\-/\.]\s*(\d{1,2})", raw)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m2 = re.search(r"\b(\d{4})(\d{2})(\d{2})\b", raw)
    if m2:
        return f"{m2.group(1)}-{m2.group(2)}-{m2.group(3)}"
    return raw


def _parse_money(raw: str | float | int | None) -> float:
    if raw is None:
        return 0.0
    if isinstance(raw, (int, float)):
        return round(float(raw), 2)
    s = str(raw).strip()
    if not s or "***" in s or "免税" in s:
        return 0.0
    s = s.replace("¥", "").replace("￥", "").replace(",", "").replace(" ", "")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return 0.0
    return round(float(m.group(0)), 2)


def _normalize_tax_rate(raw: str) -> str:
    s = _clean_text(raw)
    if not s:
        return ""
    if "免税" in s:
        return "免税"
    if "不征税" in s:
        return "不征税"
    if "***" in s:
        return "***"
    if s.endswith("%"):
        m = re.search(r"(\d+(?:\.\d+)?)%", s)
        if m:
            val = float(m.group(1))
            return f"{int(val)}%" if val.is_integer() else f"{val}%"
        return s
    try:
        val = float(s)
        if 0 < val < 1:
            pct = round(val * 100, 2)
            return f"{int(pct)}%" if pct.is_integer() else f"{pct}%"
        if val == 0:
            return "0%"
        return f"{int(val)}%" if val.is_integer() else f"{val}%"
    except ValueError:
        return s


def classify_category(item_name: str, seller_name: str = "") -> str:
    """Auto-classify Chinese invoice expense category for HR/Finance summaries."""
    text = f"{item_name} {seller_name}"
    rules = [
        ("交通差旅", ["运输服务", "客运", "高铁", "铁路", "航空", "机票", "滴滴", "打车", "出租车", "网约车", "通行费", "过路费", "停车", "地铁", "公交"]),
        ("住宿费", ["住宿服务", "住宿费", "酒店", "宾馆", "旅馆", "民宿", "汉庭", "全季", "如家", "亚朵", "华住"]),
        ("餐饮招待", ["餐饮服务", "餐饮", "餐费", "咖啡", "食品", "饮食", "瑞幸", "星巴克", "美团餐饮", "外卖"]),
        ("办公用品", ["办公用品", "纸制品", "打印纸", "文具", "耗材", "墨盒", "硒鼓", "签字笔", "文件夹", "京东"]),
        ("技术服务", ["信息技术", "软件", "云服务", "云服务器", "技术服务", "研发", "域名", "托管", "阿里云", "腾讯云", "华为云"]),
        ("快递物流", ["物流辅助", "快递", "速运", "收派服务", "顺丰", "圆通", "中通", "申通", "邮政"]),
        ("通讯网络", ["电信服务", "通信", "话费", "宽带", "流量", "移动", "联通", "电信"]),
        ("会议培训", ["会议", "会务", "培训", "咨询", "展览", "教育"]),
        ("油费车补", ["成品油", "汽油", "柴油", "充电", "汽车维修", "保养"]),
    ]
    for cat, keywords in rules:
        if any(k in text for k in keywords):
            return cat
    return "其他费用"


def _finalize_amounts(rec: InvoiceRecord) -> None:
    """Cross-check and derive missing amount components when 2 of 3 are present."""
    if rec.totalAmount == 0.0 and (rec.amountExclTax != 0.0 or rec.taxAmount != 0.0):
        rec.totalAmount = round(rec.amountExclTax + rec.taxAmount, 2)
    elif rec.amountExclTax == 0.0 and rec.totalAmount != 0.0 and rec.taxAmount != 0.0:
        rec.amountExclTax = round(rec.totalAmount - rec.taxAmount, 2)
    elif rec.taxAmount == 0.0 and rec.totalAmount != 0.0 and rec.amountExclTax != 0.0:
        diff = round(rec.totalAmount - rec.amountExclTax, 2)
        if diff >= 0:
            rec.taxAmount = diff

    rec.category = classify_category(rec.itemName, rec.sellerName)
    if not rec.invoiceNumber:
        rec.warnings.append("未能提取发票号码，请人工核对")
    if rec.totalAmount == 0.0:
        rec.warnings.append("价税合计为0，请人工核对")


# ---------------------------------------------------------------------------
# 1. XML Invoice Parser (数电 XML + OFD original_invoice.xml)
# ---------------------------------------------------------------------------

def _find_first_text(root: ET.Element, tag_names: Iterable[str]) -> str:
    wanted = set(tag_names)
    for elem in root.iter():
        if _strip_ns(elem.tag) in wanted and elem.text and elem.text.strip():
            return _clean_text(elem.text)
    return ""


def _find_all_elements(root: ET.Element, tag_names: Iterable[str]) -> list[ET.Element]:
    wanted = set(tag_names)
    return [e for e in root.iter() if _strip_ns(e.tag) in wanted]


def parse_xml_bytes(data: bytes, source_file: str = "", fmt: str = "XML", method: str = "xml") -> InvoiceRecord:
    rec = InvoiceRecord(sourceFile=source_file, fileFormat=fmt, parseMethod=method)
    text_xml = None
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            text_xml = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text_xml is None:
        text_xml = data.decode("utf-8", errors="replace")

    root = ET.fromstring(text_xml)

    # Invoice Type
    inv_type = _find_first_text(root, ["InvoiceTypeName", "InvTypeName", "InvoiceType"])
    if not inv_type:
        # STA 数电 <GeneralOrSpecialVAT><LabelName> or <EInvoiceType><LabelName>
        for parent_name in ("GeneralOrSpecialVAT", "EInvoiceType"):
            parents = _find_all_elements(root, [parent_name])
            if parents:
                lbl = _find_first_text(parents[0], ["LabelName"])
                if lbl:
                    inv_type = lbl
                    break
    if not inv_type:
        tag_val = _find_first_text(root, ["EInvoiceTag"])
        if tag_val and re.search(r"[\u4e00-\u9fa5]", tag_val):
            inv_type = tag_val
    if not inv_type:
        inv_type = _find_first_text(root, ["Title"]) or "电子发票"
    rec.invoiceType = inv_type

    # Code & Number
    rec.invoiceCode = _find_first_text(root, ["InvoiceCode", "Fpdm", "Code"])
    rec.invoiceNumber = _find_first_text(
        root, ["InvoiceNumber", "InvoiceNo", "EIid", "Fphm", "Number"]
    )

    # Issue Date
    raw_date = _find_first_text(
        root, ["IssueTime", "IssueDate", "RequestTime", "Kprq", "CreationDate"]
    )
    rec.issueDate = _normalize_date(raw_date)

    # Buyer
    buyer_blocks = _find_all_elements(root, ["BuyerInformation", "Buyer"])
    if buyer_blocks:
        b = buyer_blocks[0]
        rec.buyerName = _find_first_text(b, ["BuyerName", "Name", "GmfMc"])
        rec.buyerTaxId = _find_first_text(b, ["BuyerIdNum", "BuyerTaxID", "TaxID", "GmfNsrsbh"])
    else:
        rec.buyerName = _find_first_text(root, ["BuyerName", "GmfMc"])
        rec.buyerTaxId = _find_first_text(root, ["BuyerIdNum", "BuyerTaxID", "GmfNsrsbh"])

    # Seller
    seller_blocks = _find_all_elements(root, ["SellerInformation", "Seller"])
    if seller_blocks:
        s = seller_blocks[0]
        rec.sellerName = _find_first_text(s, ["SellerName", "Name", "XsfMc"])
        rec.sellerTaxId = _find_first_text(s, ["SellerIdNum", "SellerTaxID", "TaxID", "XsfNsrsbh"])
    else:
        rec.sellerName = _find_first_text(root, ["SellerName", "XsfMc"])
        rec.sellerTaxId = _find_first_text(root, ["SellerIdNum", "SellerTaxID", "XsfNsrsbh"])

    # Line items
    item_elems = _find_all_elements(root, ["IssuItemInformation", "GoodsInfo", "ItemInfo"])
    item_names: list[str] = []
    rates: list[str] = []
    sum_amt = 0.0
    sum_tax = 0.0
    for it in item_elems:
        name = _find_first_text(it, ["ItemName", "Item", "GoodsName", "Spmc"])
        if name:
            item_names.append(name)
        rate = _normalize_tax_rate(_find_first_text(it, ["TaxRate", "TaxScheme", "Sl"]))
        if rate and rate not in rates:
            rates.append(rate)
        sum_amt += _parse_money(_find_first_text(it, ["Amount", "Je"]))
        sum_tax += _parse_money(_find_first_text(it, ["ComTaxAm", "TaxAmount", "Tax", "Se"]))

    rec.itemName = "；".join(item_names)
    if len(rates) == 1:
        rec.taxRate = rates[0]
    elif len(rates) > 1:
        rec.taxRate = "/".join(rates)

    # Totals
    rec.amountExclTax = _parse_money(
        _find_first_text(root, ["TotalAmWithoutTax", "TaxExclusiveTotalAmount", "Hjje"])
    ) or round(sum_amt, 2)
    rec.taxAmount = _parse_money(
        _find_first_text(root, ["TotalTaxAm", "TaxTotalAmount", "Hjse"])
    ) or round(sum_tax, 2)
    rec.totalAmount = _parse_money(
        _find_first_text(root, ["TotalTax-includedAmount", "TaxInclusiveTotalAmount", "Jshj"])
    )

    # Remark
    rec.remark = _find_first_text(root, ["Remark", "Note", "Bz"])

    _finalize_amounts(rec)
    return rec


# ---------------------------------------------------------------------------
# 2. Spatial Layout Parser (Shared by PDF & OFD Content.xml)
# ---------------------------------------------------------------------------

@dataclass
class TextToken:
    x0: float
    y0: float
    x1: float
    y1: float
    text: str


def _group_tokens_into_lines(
    tokens: list[TextToken], y_tol: float = 3.5, space_gap: float = 2.2
) -> list[tuple[float, str, list[TextToken]]]:
    """Group positioned tokens into visual horizontal lines sorted top-to-bottom."""
    if not tokens:
        return []
    sorted_toks = sorted(tokens, key=lambda t: (t.y0, t.x0))
    lines: list[list[TextToken]] = []
    for tok in sorted_toks:
        placed = False
        for line in lines:
            avg_y = sum(t.y0 for t in line) / len(line)
            if abs(tok.y0 - avg_y) <= y_tol:
                line.append(tok)
                placed = True
                break
        if not placed:
            lines.append([tok])

    result: list[tuple[float, str, list[TextToken]]] = []
    for line in lines:
        line.sort(key=lambda t: t.x0)
        avg_y = sum(t.y0 for t in line) / len(line)
        joined = ""
        prev_x1 = None
        for t in line:
            if prev_x1 is not None and (t.x0 - prev_x1) > space_gap:
                joined += " "
            joined += t.text
            prev_x1 = t.x1
        result.append((avg_y, _clean_text(joined), line))
    result.sort(key=lambda r: r[0])
    return result


def _extract_party_from_lines(lines: list[str]) -> tuple[str, str]:
    """Extract (companyName, taxId) from a cropped party region."""
    full = "\n".join(lines)
    name = ""
    tax_id = ""

    # Try explicit label match first
    for ln in lines:
        m_name = re.search(r"(?:购买方|销售方)?\s*名\s*称\s*[:：]\s*(.+)", ln)
        if m_name and not name:
            cand = m_name.group(1).strip()
            # Cut off if a second label leaked onto the same line
            cand = re.split(r"\s+(?:销售方|购买方|纳税人|统一社会|名称|名\s*称|地址|开户行|密码)", cand)[0].strip()
            name = cand
        m_tax = re.search(
            r"(?:统一社会信用代码[/／]?纳税人识别号|纳税人识别号|统一社会信用代码)\s*[:：]\s*([0-9A-Za-z]{15,20})",
            ln,
        )
        if m_tax and not tax_id:
            tax_id = m_tax.group(1).strip().upper()

    if not tax_id:
        m_any = re.search(r"\b([0-9A-Z]{18}|[0-9A-Z]{15}|[0-9A-Z]{20})\b", full)
        if m_any:
            tax_id = m_any.group(1)

    return _clean_text(name), _clean_text(tax_id)


def parse_spatial_tokens(
    tokens: list[TextToken],
    page_w: float,
    page_h: float,
    source_file: str = "",
    fmt: str = "PDF",
    method: str = "spatial",
) -> InvoiceRecord:
    rec = InvoiceRecord(sourceFile=source_file, fileFormat=fmt, parseMethod=method)
    if not tokens:
        rec.warnings.append("页面中未检测到可选中文本（可能是扫描图片型发票）")
        return rec

    y_tol = max(2.2, page_h * 0.012)
    space_gap = max(0.8, page_w * 0.0025)
    all_lines = _group_tokens_into_lines(tokens, y_tol=y_tol, space_gap=space_gap)
    full_text = "\n".join(ln for _, ln, _ in all_lines)
    compact_text = re.sub(r"\s+", "", full_text)
    # Strip red tax stamp noise if stamp overlapped title on real-world VAT PDFs
    title_clean = re.sub(
        r"全国统一发票监制章|国家税务总局[一-龥]*税务局|电子发票监制章", "", compact_text
    )

    # 1. Invoice Type
    type_patterns = [
        r"(电子发票[（(]增值税专用发票[）)])",
        r"(电子发票[（(]普通发票[）)])",
        r"(电子发票[（(]铁路电子客票[）)])",
        r"(增值税电子专用发票)",
        r"(增值税电子普通发票)",
        r"(增值税专用发票)",
        r"(增值税普通发票)",
    ]
    for pat in type_patterns:
        m = re.search(pat, title_clean)
        if m:
            rec.invoiceType = m.group(1).replace("(", "（").replace(")", "）")
            break
    if not rec.invoiceType:
        rec.invoiceType = "电子发票"

    # 2. Invoice Code (10 or 12 digits, absent on 数电发票)
    m_code = re.search(r"发票代码\s*[:：]\s*(\d{10,12})", full_text)
    if m_code:
        rec.invoiceCode = m_code.group(1)

    # 3. Invoice Number (20 digits for 数电, 8 digits for traditional VAT)
    m_num = re.search(r"发票号码\s*[:：]\s*(\d{8,20})", full_text)
    if m_num:
        rec.invoiceNumber = m_num.group(1)
    else:
        m_20 = re.search(r"\b(\d{20})\b", full_text)
        if m_20:
            rec.invoiceNumber = m_20.group(1)

    # 4. Issue Date
    m_date = re.search(
        r"开票日期\s*[:：]\s*(\d{4}\s*[年\-/\.]\s*\d{1,2}\s*[月\-/\.]\s*\d{1,2}\s*日?)",
        full_text,
    )
    if m_date:
        rec.issueDate = _normalize_date(m_date.group(1))

    # Determine key vertical band landmarks
    y_items_header = None
    y_heji = None
    y_jiashui = None
    y_footer = None

    for y, ln, _ in all_lines:
        ns = re.sub(r"\s+", "", ln)
        if y_items_header is None and (
            "货物或应税劳务" in ns or ("项目名称" in ns and ("金额" in ns or "税率" in ns))
        ):
            y_items_header = y
        if y_heji is None and re.search(r"合\s*计", ln) and "价税" not in ln:
            y_heji = y
        if y_jiashui is None and "价税合计" in ns:
            y_jiashui = y
        if y_footer is None and ("开票人" in ns or "收款人" in ns) and y > page_h * 0.78:
            y_footer = y

    # 5. Detect side-by-side Buyer & Seller layout (both 数电 & 2-column VAT PDFs)
    top_band_bottom = (y_items_header - y_tol) if y_items_header else (page_h * 0.42)
    top_band_top = page_h * 0.14

    top_seller_x = None
    for t in tokens:
        if (
            top_band_top <= t.y0 <= top_band_bottom
            and t.x0 >= page_w * 0.42
            and ("销售方" in t.text or t.text.startswith("销"))
        ):
            if top_seller_x is None or t.x0 < top_seller_x:
                top_seller_x = t.x0

    is_side_by_side = (
        "购买方信息" in compact_text
        or "销售方信息" in compact_text
        or top_seller_x is not None
        or (len(rec.invoiceNumber) == 20 and not rec.invoiceCode)
    )

    if is_side_by_side:
        mid_x = min(top_seller_x - 2.0, page_w * 0.50) if top_seller_x is not None else (page_w * 0.50)
        buyer_tokens = [
            t for t in tokens if top_band_top <= t.y0 <= top_band_bottom and t.x0 < mid_x
        ]
        seller_tokens = [
            t for t in tokens if top_band_top <= t.y0 <= top_band_bottom and t.x0 >= mid_x
        ]
        buyer_lines = [ln for _, ln, _ in _group_tokens_into_lines(buyer_tokens, y_tol=y_tol, space_gap=space_gap)]
        seller_lines = [ln for _, ln, _ in _group_tokens_into_lines(seller_tokens, y_tol=y_tol, space_gap=space_gap)]
        rec.buyerName, rec.buyerTaxId = _extract_party_from_lines(buyer_lines)
        rec.sellerName, rec.sellerTaxId = _extract_party_from_lines(seller_lines)

        # Remark: below 价税合计 and above 开票人
        rem_top = (y_jiashui + y_tol) if y_jiashui else (page_h * 0.72)
        rem_bottom = (y_footer - y_tol) if y_footer else (page_h * 0.94)
        rem_tokens = [
            t for t in tokens if rem_top <= t.y0 <= rem_bottom
        ]
        rem_lines = []
        for _, ln, _ in _group_tokens_into_lines(rem_tokens, y_tol=y_tol, space_gap=space_gap):
            cleaned_ln = _clean_text(re.sub(r"^备\s*注\s*[:：]?\s*", "", ln))
            if cleaned_ln and re.sub(r"\s+", "", cleaned_ln) not in ("备注", "备", "注"):
                rem_lines.append(cleaned_ln)
        rec.remark = _clean_text(" ".join(rem_lines))
    else:
        # Traditional VAT: Buyer top-left, Seller bottom-left, Remark bottom-right
        split_x = page_w * 0.58
        buyer_tokens = [
            t for t in tokens if top_band_top <= t.y0 <= top_band_bottom and t.x0 < split_x
        ]
        buyer_lines = [ln for _, ln, _ in _group_tokens_into_lines(buyer_tokens, y_tol=y_tol, space_gap=space_gap)]
        rec.buyerName, rec.buyerTaxId = _extract_party_from_lines(buyer_lines)

        bot_top = (y_jiashui + y_tol) if y_jiashui else (page_h * 0.70)
        bot_bottom = (y_footer - y_tol) if y_footer else (page_h * 0.94)
        seller_tokens = [
            t for t in tokens if bot_top <= t.y0 <= bot_bottom and t.x0 < split_x
        ]
        seller_lines = [ln for _, ln, _ in _group_tokens_into_lines(seller_tokens, y_tol=y_tol, space_gap=space_gap)]
        rec.sellerName, rec.sellerTaxId = _extract_party_from_lines(seller_lines)

        rem_tokens = [
            t
            for t in tokens
            if bot_top <= t.y0 <= bot_bottom and t.x0 >= page_w * 0.62
        ]
        rem_lines = []
        for _, ln, _ in _group_tokens_into_lines(rem_tokens, y_tol=y_tol, space_gap=space_gap):
            cleaned_ln = _clean_text(re.sub(r"^备\s*注\s*[:：]?\s*", "", ln))
            if cleaned_ln and re.sub(r"\s+", "", cleaned_ln) not in ("备注", "备", "注"):
                rem_lines.append(cleaned_ln)
        rec.remark = _clean_text(" ".join(rem_lines))

    # Fallback for single-line "备注：..." anywhere in document
    if not rec.remark:
        m_rem = re.search(r"备\s*注\s*[:：]\s*([^\n]+)", full_text)
        if m_rem:
            rec.remark = _clean_text(m_rem.group(1))

    # 6. Line items & tax rate
    item_top = (y_items_header + y_tol) if y_items_header else (page_h * 0.42)
    item_bottom = (y_heji - y_tol) if y_heji else (page_h * 0.66)
    item_tokens = [t for t in tokens if item_top <= t.y0 <= item_bottom]
    item_lines = _group_tokens_into_lines(item_tokens, y_tol=y_tol, space_gap=space_gap)

    # Dynamically locate 规格型号 column boundary to avoid column bleed
    spec_col_x = page_w * 0.315
    if y_items_header is not None:
        for t in tokens:
            if abs(t.y0 - y_items_header) <= y_tol * 1.5 and ("规格" in t.text or "型号" in t.text):
                spec_col_x = t.x0 - page_w * 0.01
                break

    item_names: list[str] = []
    rates: list[str] = []
    for _, ln, line_toks in item_lines:
        left_part = "".join(
            t.text for t in line_toks if t.x0 < spec_col_x
        ).strip()
        if left_part and "*" in left_part:
            item_names.append(_clean_text(left_part))
        elif left_part and not re.fullmatch(r"[\d\.\-¥￥%\s]+", left_part) and "合计" not in left_part:
            if not item_names:
                item_names.append(_clean_text(left_part))

        # Match tax rate cleanly (note: '%' is non-word so NEVER put trailing \b after '%'!)
        m_rate = re.search(r"(?<![\d.])(\d{1,2}(?:\.\d+)?%|免税|不征税|\*{3})", ln)
        if m_rate:
            r_norm = _normalize_tax_rate(m_rate.group(1))
            if r_norm and r_norm not in rates:
                rates.append(r_norm)

    if not item_names:
        item_names = re.findall(r"\*[^*\s]+\*[^\s]+", full_text)

    rec.itemName = "；".join(dict.fromkeys(item_names))
    if len(rates) == 1:
        rec.taxRate = rates[0]
    elif len(rates) > 1:
        rec.taxRate = "/".join(rates)

    # 7. Totals: 合 计 line -> amountExclTax & taxAmount; 价税合计 line -> totalAmount
    # Note: Real Chinese PDFs sometimes draw ￥ as vector art or emit \x00 before numbers,
    # so accept optional [¥￥\x00] prefix!
    if y_heji is not None:
        heji_toks = [t for t in tokens if abs(t.y0 - y_heji) <= y_tol * 1.6 and t.x0 > page_w * 0.45]
        heji_str = " ".join(t.text for t in sorted(heji_toks, key=lambda x: x.x0))
        nums = re.findall(r"(?:[¥￥\x00]\s*)?(-?\d+(?:,\d{3})*\.\d{2})\b", heji_str)
        if len(nums) >= 2:
            rec.amountExclTax = _parse_money(nums[0])
            rec.taxAmount = _parse_money(nums[-1])
        elif len(nums) == 1:
            rec.amountExclTax = _parse_money(nums[0])

    if y_jiashui is not None:
        js_toks = [t for t in tokens if abs(t.y0 - y_jiashui) <= y_tol * 1.6]
        js_str = " ".join(t.text for t in sorted(js_toks, key=lambda x: x.x0))
        m_tot = re.search(
            r"(?:[（(]小写[）)]|[¥￥\x00])\s*[¥￥\x00]?\s*(-?\d+(?:,\d{3})*(?:\.\d{1,2})?)",
            js_str,
        )
        if m_tot:
            rec.totalAmount = _parse_money(m_tot.group(1))
        else:
            nums_js = re.findall(r"(-?\d+(?:,\d{3})*\.\d{2})\b", js_str)
            if nums_js:
                rec.totalAmount = _parse_money(nums_js[-1])

    if rec.totalAmount == 0.0:
        m_tot = re.search(
            r"[（(]小写[）)]\s*[¥￥\x00]?\s*(-?\d+(?:,\d{3})*(?:\.\d{1,2})?)",
            full_text,
        )
        if m_tot:
            rec.totalAmount = _parse_money(m_tot.group(1))

    _finalize_amounts(rec)
    return rec


# ---------------------------------------------------------------------------
# 3. PDF & OFD Drivers
# ---------------------------------------------------------------------------

def parse_pdf_bytes(data: bytes, source_file: str = "") -> InvoiceRecord:
    tokens: list[TextToken] = []
    page_w, page_h = 595.0, 397.0
    try:
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            if pdf.pages:
                page = pdf.pages[0]
                page_w = float(page.width)
                page_h = float(page.height)
                words = page.extract_words(
                    x_tolerance=2.0,
                    y_tolerance=2.5,
                    keep_blank_chars=False,
                    use_text_flow=False,
                )
                for w in words:
                    tokens.append(
                        TextToken(
                            x0=float(w["x0"]),
                            y0=float(w["top"]),
                            x1=float(w["x1"]),
                            y1=float(w["bottom"]),
                            text=w["text"],
                        )
                    )
    except Exception as exc:
        rec = InvoiceRecord(sourceFile=source_file, fileFormat="PDF", parseMethod="pdf_error")
        rec.warnings.append(f"PDF读取异常: {exc}")
        return rec

    return parse_spatial_tokens(
        tokens, page_w, page_h, source_file=source_file, fmt="PDF", method="pdf_spatial"
    )


def parse_ofd_bytes(data: bytes, source_file: str = "") -> InvoiceRecord:
    """3-tier Chinese OFD parser: (1) attached invoice XML -> (2) OFD.xml CustomDatas -> (3) Content.xml spatial layout."""
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except Exception as exc:
        rec = InvoiceRecord(sourceFile=source_file, fileFormat="OFD", parseMethod="ofd_error")
        rec.warnings.append(f"OFD文件不是有效的ZIP容器: {exc}")
        return rec

    with zf:
        names = zf.namelist()
        lower_map = {n.lower(): n for n in names}

        # Read OFD.xml Title & CustomDatas first so Tier 1 attachments can inherit Title
        custom_meta: dict[str, str] = {}
        ofd_title = ""
        ofd_xml_name = lower_map.get("ofd.xml")
        if ofd_xml_name:
            try:
                root = ET.fromstring(zf.read(ofd_xml_name))
                ofd_title = _find_first_text(root, ["Title"])
                for elem in root.iter():
                    if _strip_ns(elem.tag) == "CustomData":
                        k = elem.attrib.get("Name", "").strip()
                        v = _clean_text(elem.text)
                        if k and v:
                            custom_meta[k] = v
            except Exception:
                pass

        # Tier 1: Look for attached structured invoice XML (original_invoice.xml / eInvoice.xml / Attachs/*.xml)
        attach_candidates: list[str] = []
        for n in names:
            nl = n.lower()
            if nl.endswith(".xml") and (
                "original_invoice" in nl
                or "einvoice" in nl
                or "/attachs/" in nl
                or "\\attachs\\" in nl
            ):
                attach_candidates.append(n)

        for cand in attach_candidates:
            try:
                rec = parse_xml_bytes(
                    zf.read(cand), source_file=source_file, fmt="OFD", method=f"ofd_attach:{cand}"
                )
                if rec.invoiceNumber or rec.sellerName:
                    if (not rec.invoiceType or rec.invoiceType == "电子发票") and (
                        custom_meta.get("发票类型") or ofd_title
                    ):
                        rec.invoiceType = custom_meta.get("发票类型") or ofd_title
                    return rec
            except Exception:
                continue

        # Tier 3: Parse Page Content.xml visual TextObjects spatially
        page_w, page_h = 210.0, 140.0
        for n in names:
            if n.lower().endswith("document.xml"):
                try:
                    droot = ET.fromstring(zf.read(n))
                    pb = _find_first_text(droot, ["PhysicalBox"])
                    parts = [float(p) for p in pb.split()]
                    if len(parts) == 4:
                        page_w, page_h = parts[2], parts[3]
                except Exception:
                    pass

        content_files = sorted(
            n for n in names if n.lower().endswith("content.xml") and "page" in n.lower()
        )
        tokens: list[TextToken] = []
        for cf in content_files[:1]:
            try:
                croot = ET.fromstring(zf.read(cf))
                for elem in croot.iter():
                    if _strip_ns(elem.tag) == "TextObject":
                        boundary = elem.attrib.get("Boundary", "")
                        parts = [float(p) for p in boundary.split()]
                        if len(parts) == 4:
                            bx, by, bw, bh = parts
                            txt_parts = [
                                _clean_text(sub.text)
                                for sub in elem.iter()
                                if _strip_ns(sub.tag) == "TextCode" and sub.text
                            ]
                            txt = "".join(txt_parts).strip()
                            if txt:
                                tokens.append(TextToken(bx, by, bx + bw, by + bh, txt))
            except Exception:
                continue

        rec = parse_spatial_tokens(
            tokens, page_w, page_h, source_file=source_file, fmt="OFD", method="ofd_content_spatial"
        )
        # Enrich with CustomDatas if anything missing
        if custom_meta:
            rec.invoiceType = rec.invoiceType or custom_meta.get("发票类型", "")
            rec.invoiceCode = rec.invoiceCode or custom_meta.get("发票代码", "")
            rec.invoiceNumber = rec.invoiceNumber or custom_meta.get("发票号码", "")
            if not rec.issueDate and custom_meta.get("开票日期"):
                rec.issueDate = _normalize_date(custom_meta["开票日期"])
        return rec


def parse_invoice_file(file_path: Path | str) -> InvoiceRecord:
    p = Path(file_path)
    ext = p.suffix.lower()
    data = p.read_bytes()
    if ext == ".pdf":
        return parse_pdf_bytes(data, source_file=p.name)
    if ext == ".ofd":
        return parse_ofd_bytes(data, source_file=p.name)
    if ext == ".xml":
        return parse_xml_bytes(data, source_file=p.name, fmt="XML", method="xml")
    rec = InvoiceRecord(sourceFile=p.name, fileFormat=ext.upper().lstrip("."), parseMethod="unsupported")
    rec.warnings.append(f"不支持的文件格式: {ext}")
    return rec


def parse_invoice_bytes(data: bytes, filename: str) -> InvoiceRecord:
    ext = Path(filename).suffix.lower()
    if ext == ".pdf":
        return parse_pdf_bytes(data, source_file=filename)
    if ext == ".ofd":
        return parse_ofd_bytes(data, source_file=filename)
    if ext == ".xml":
        return parse_xml_bytes(data, source_file=filename, fmt="XML", method="xml")
    rec = InvoiceRecord(sourceFile=filename, fileFormat=ext.upper().lstrip("."), parseMethod="unsupported")
    rec.warnings.append(f"不支持的文件格式: {ext}")
    return rec


# ---------------------------------------------------------------------------
# 4. Smart Duplicate Detection
# ---------------------------------------------------------------------------

def detect_duplicates(records: list[InvoiceRecord]) -> list[InvoiceRecord]:
    """Flag duplicate invoice numbers (防重复报销警示)."""
    seen: dict[str, int] = {}
    for idx, rec in enumerate(records, start=1):
        rec.isDuplicate = False
        rec.duplicateOf = None
        rec.duplicateStatus = "正常"
        num = rec.invoiceNumber.strip()
        if not num:
            continue
        key = f"{rec.invoiceCode.strip()}_{num}" if rec.invoiceCode.strip() else num
        if key in seen:
            first_idx = seen[key]
            rec.isDuplicate = True
            rec.duplicateOf = first_idx
            rec.duplicateStatus = f"重复发票 (同第{first_idx}条)"
        else:
            seen[key] = idx
    return records


# ---------------------------------------------------------------------------
# 5. Formatted Reimbursement Excel (.xlsx) Export
# ---------------------------------------------------------------------------

def _display_width(text: str) -> int:
    width = 0
    for ch in str(text or ""):
        width += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
    return width


def export_reimbursement_excel(records: list[InvoiceRecord], out_path: Path | str | None = None) -> bytes:
    """Create a polished 3-sheet HR/Finance-ready Reimbursement Excel workbook."""
    detect_duplicates(records)
    wb = openpyxl.Workbook()

    # Palette (Executive Navy + Crisp Gray + Duplicate Alert Red)
    navy_fill = PatternFill("solid", fgColor="1E3A5F")
    sub_fill = PatternFill("solid", fgColor="EBF2FA")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    dup_fill = PatternFill("solid", fgColor="FEE2E2")
    total_fill = PatternFill("solid", fgColor="E2E8F0")
    net_fill = PatternFill("solid", fgColor="DCFCE7")
    ok_fill = PatternFill("solid", fgColor="ECFDF5")

    title_font = Font(name="Microsoft YaHei", size=14, bold=True, color="FFFFFF")
    sub_font = Font(name="Microsoft YaHei", size=9.5, color="1E3A5F")
    hdr_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Microsoft YaHei", size=9.5, color="0F172A")
    dup_font = Font(name="Microsoft YaHei", size=9.5, bold=True, color="B91C1C")
    bold_font = Font(name="Microsoft YaHei", size=10, bold=True, color="0F172A")
    net_font = Font(name="Microsoft YaHei", size=10.5, bold=True, color="166534")

    thin = Side(border_style="thin", color="CBD5E1")
    med_navy = Side(border_style="medium", color="1E3A5F")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    total_border = Border(left=thin, right=thin, top=med_navy, bottom=med_navy)

    # ---------------- Sheet 1: 报销明细汇总 ----------------
    ws = wb.active
    ws.title = "报销明细汇总"
    ws.views.sheetView[0].showGridLines = True

    headers = [
        "序号",
        "查重状态",
        "发票类型",
        "费用分类",
        "开票日期",
        "发票代码",
        "发票号码",
        "销售方名称",
        "销售方税号",
        "购买方名称",
        "购买方税号",
        "项目/货物名称",
        "金额(不含税)",
        "税率",
        "税额",
        "价税合计",
        "备注",
        "源文件名称",
    ]
    col_count = len(headers)
    last_col_letter = get_column_letter(col_count)

    # Row 1: Title Banner
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = "电子发票报销汇总明细表（票汇通 · 本地离线生成）"
    ws["A1"].font = title_font
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # Row 2: Summary Meta Bar
    total_cnt = len(records)
    dup_cnt = sum(1 for r in records if r.isDuplicate)
    valid_cnt = total_cnt - dup_cnt
    net_total = sum(r.totalAmount for r in records if not r.isDuplicate)
    ws.merge_cells(f"A2:{last_col_letter}2")
    ws["A2"] = (
        f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}    |    "
        f"共识别：{total_cnt} 张    |    有效报销：{valid_cnt} 张    |    "
        f"重复预警：{dup_cnt} 张    |    有效报销总额：¥{net_total:,.2f}"
    )
    ws["A2"].font = sub_font
    ws["A2"].fill = sub_fill
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22

    # Row 3: Table Header
    ws.row_dimensions[3].height = 26
    for c_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=c_idx, value=h_text)
        cell.font = hdr_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border

    # Data rows start at row 4
    start_row = 4
    for idx, rec in enumerate(records, start=1):
        r = start_row + idx - 1
        ws.row_dimensions[r].height = 22
        row_vals = [
            idx,
            rec.duplicateStatus,
            rec.invoiceType,
            rec.category,
            rec.issueDate,
            rec.invoiceCode,
            rec.invoiceNumber,
            rec.sellerName,
            rec.sellerTaxId,
            rec.buyerName,
            rec.buyerTaxId,
            rec.itemName,
            rec.amountExclTax,
            rec.taxRate,
            rec.taxAmount,
            rec.totalAmount,
            rec.remark,
            rec.sourceFile,
        ]
        row_fill = dup_fill if rec.isDuplicate else (zebra_fill if idx % 2 == 0 else None)
        row_font = dup_font if rec.isDuplicate else body_font
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.font = row_font
            cell.border = cell_border
            if row_fill:
                cell.fill = row_fill
            if c_idx in (1, 2, 4, 5, 14):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (6, 7, 9, 11):
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (13, 15, 16):
                cell.number_format = "¥#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    end_row = start_row + len(records) - 1

    # Totals Row 1: All files SUM
    tot_row = end_row + 1 if records else start_row
    ws.row_dimensions[tot_row].height = 24
    ws.cell(row=tot_row, column=1, value="合计（全部文件）").font = bold_font
    ws.merge_cells(start_row=tot_row, start_column=1, end_row=tot_row, end_column=12)
    ws.cell(row=tot_row, column=1).alignment = Alignment(horizontal="right", vertical="center")
    for c_idx in range(1, col_count + 1):
        c = ws.cell(row=tot_row, column=c_idx)
        c.fill = total_fill
        c.border = total_border
    if records:
        for col_i, col_l in ((13, "M"), (15, "O"), (16, "P")):
            c = ws.cell(row=tot_row, column=col_i, value=f"=SUM({col_l}{start_row}:{col_l}{end_row})")
            c.font = bold_font
            c.number_format = "¥#,##0.00"
            c.alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=tot_row, column=17, value=f"共 {total_cnt} 张").font = bold_font

    # Totals Row 2: Valid Unique Reimbursement SUMIF (excludes duplicates!)
    net_row = tot_row + 1
    ws.row_dimensions[net_row].height = 25
    ws.cell(row=net_row, column=1, value="有效报销合计（已自动剔除重复发票）").font = net_font
    ws.merge_cells(start_row=net_row, start_column=1, end_row=net_row, end_column=12)
    ws.cell(row=net_row, column=1).alignment = Alignment(horizontal="right", vertical="center")
    for c_idx in range(1, col_count + 1):
        c = ws.cell(row=net_row, column=c_idx)
        c.fill = net_fill
        c.border = total_border
    if records:
        for col_i, col_l in ((13, "M"), (15, "O"), (16, "P")):
            c = ws.cell(
                row=net_row,
                column=col_i,
                value=f'=SUMIF($B${start_row}:$B${end_row},"正常",{col_l}{start_row}:{col_l}{end_row})',
            )
            c.font = net_font
            c.number_format = "¥#,##0.00"
            c.alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=net_row, column=17, value=f"有效 {valid_cnt} 张 / 剔除重复 {dup_cnt} 张").font = net_font

    # Auto-fit column widths with CJK awareness
    min_widths = {1: 7, 2: 18, 3: 20, 4: 12, 5: 13, 6: 15, 7: 23, 8: 26, 9: 21, 10: 22, 11: 21, 12: 28, 13: 15, 14: 9, 15: 13, 16: 15, 17: 26, 18: 26}
    for c_idx in range(1, col_count + 1):
        max_w = min_widths.get(c_idx, 12)
        for r in range(3, end_row + 1):
            v = ws.cell(row=r, column=c_idx).value
            if v is not None:
                max_w = max(max_w, min(_display_width(str(v)) + 3, 44))
        ws.column_dimensions[get_column_letter(c_idx)].width = max_w

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{last_col_letter}{max(end_row, 3)}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    # ---------------- Sheet 2: 费用分类汇总 ----------------
    ws2 = wb.create_sheet("费用分类汇总")
    ws2.merge_cells("A1:F1")
    ws2["A1"] = "按费用类别汇总统计（已自动剔除重复发票）"
    ws2["A1"].font = title_font
    ws2["A1"].fill = navy_fill
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 28

    cat_headers = ["费用分类", "有效发票张数", "金额合计(不含税)", "税额合计", "价税合计", "金额占比"]
    ws2.row_dimensions[2].height = 24
    for c_idx, h_text in enumerate(cat_headers, start=1):
        c = ws2.cell(row=2, column=c_idx, value=h_text)
        c.font = hdr_font
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = cell_border

    cat_stats: dict[str, list[float]] = {}
    for rec in records:
        if rec.isDuplicate:
            continue
        bucket = cat_stats.setdefault(rec.category, [0, 0.0, 0.0, 0.0])
        bucket[0] += 1
        bucket[1] = round(bucket[1] + rec.amountExclTax, 2)
        bucket[2] = round(bucket[2] + rec.taxAmount, 2)
        bucket[3] = round(bucket[3] + rec.totalAmount, 2)

    sorted_cats = sorted(cat_stats.items(), key=lambda kv: kv[1][3], reverse=True)
    c_start = 3
    c_end = c_start + len(sorted_cats) - 1
    c_tot_row = c_end + 1 if sorted_cats else c_start

    for idx, (cat_name, vals) in enumerate(sorted_cats):
        r = c_start + idx
        ws2.row_dimensions[r].height = 22
        pct_formula = f"=IF(E{c_tot_row}>0,E{r}/E{c_tot_row},0)"
        row_data = [cat_name, int(vals[0]), vals[1], vals[2], vals[3], pct_formula]
        for c_idx, val in enumerate(row_data, start=1):
            c = ws2.cell(row=r, column=c_idx, value=val)
            c.font = body_font
            c.border = cell_border
            if idx % 2 == 1:
                c.fill = zebra_fill
            if c_idx == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 2:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (3, 4, 5):
                c.number_format = "¥#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right", vertical="center")

    ws2.row_dimensions[c_tot_row].height = 24
    ws2.cell(row=c_tot_row, column=1, value="总计").font = net_font
    for c_idx in range(1, 7):
        c = ws2.cell(row=c_tot_row, column=c_idx)
        c.fill = net_fill
        c.border = total_border
    if sorted_cats:
        ws2.cell(row=c_tot_row, column=2, value=f"=SUM(B{c_start}:B{c_end})").alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(row=c_tot_row, column=2).font = net_font
        for col_i, col_l in ((3, "C"), (4, "D"), (5, "E")):
            c = ws2.cell(row=c_tot_row, column=col_i, value=f"=SUM({col_l}{c_start}:{col_l}{c_end})")
            c.font = net_font
            c.number_format = "¥#,##0.00"
            c.alignment = Alignment(horizontal="right", vertical="center")
        c6 = ws2.cell(row=c_tot_row, column=6, value=1.0)
        c6.font = net_font
        c6.number_format = "0.0%"
        c6.alignment = Alignment(horizontal="right", vertical="center")

    for col_l, w in (("A", 18), ("B", 15), ("C", 19), ("D", 16), ("E", 18), ("F", 14)):
        ws2.column_dimensions[col_l].width = w

    # ---------------- Sheet 3: 重复发票核查 ----------------
    ws3 = wb.create_sheet("重复发票核查")
    ws3.merge_cells("A1:G1")
    ws3["A1"] = "防重复报销智能核查报告"
    ws3["A1"].font = title_font
    ws3["A1"].fill = navy_fill
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 28

    dup_headers = ["重复序号", "发票号码", "销售方名称", "价税合计", "重复文件名称", "首次出现文件", "建议操作"]
    ws3.row_dimensions[2].height = 24
    for c_idx, h_text in enumerate(dup_headers, start=1):
        c = ws3.cell(row=2, column=c_idx, value=h_text)
        c.font = hdr_font
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = cell_border

    dups = [r for r in records if r.isDuplicate]
    if not dups:
        ws3.merge_cells("A3:G3")
        ws3["A3"] = "核查通过：本次批次未发现重复发票号码，所有报销凭证唯一有效。"
        ws3["A3"].font = net_font
        ws3["A3"].fill = ok_fill
        ws3["A3"].alignment = Alignment(horizontal="center", vertical="center")
        ws3.row_dimensions[3].height = 28
    else:
        for idx, rec in enumerate(dups, start=1):
            r = 2 + idx
            ws3.row_dimensions[r].height = 22
            orig_file = records[rec.duplicateOf - 1].sourceFile if rec.duplicateOf else ""
            vals = [
                idx,
                rec.invoiceNumber,
                rec.sellerName,
                rec.totalAmount,
                rec.sourceFile,
                orig_file,
                "已从有效报销合计中剔除，请勿重复贴票",
            ]
            for c_idx, val in enumerate(vals, start=1):
                c = ws3.cell(row=r, column=c_idx, value=val)
                c.font = dup_font
                c.fill = dup_fill
                c.border = cell_border
                if c_idx in (1, 2):
                    c.number_format = "@" if c_idx == 2 else "0"
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx == 4:
                    c.number_format = "¥#,##0.00"
                    c.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    c.alignment = Alignment(horizontal="left", vertical="center")

    for col_l, w in (("A", 11), ("B", 23), ("C", 28), ("D", 15), ("E", 30), ("F", 30), ("G", 34)):
        ws3.column_dimensions[col_l].width = w

    buf = io.BytesIO()
    wb.save(buf)
    xlsx_bytes = buf.getvalue()
    if out_path is not None:
        Path(out_path).write_bytes(xlsx_bytes)
    return xlsx_bytes


# ---------------------------------------------------------------------------
# 6. Batch Standardized Auto-Renaming
# ---------------------------------------------------------------------------

def _sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", name).strip(" .")
    return cleaned or "未命名发票"


def build_standardized_filename(
    rec: InvoiceRecord,
    template: str = "{日期}_{销售方}_{价税合计}元_{发票号}",
) -> str:
    ext = Path(rec.sourceFile).suffix.lower() or f".{rec.fileFormat.lower() or 'pdf'}"
    seller_short = (rec.sellerName or "未知销售方")[:24]
    buyer_short = (rec.buyerName or "未知购买方")[:20]
    item_short = re.sub(r"\*[^*]+\*", "", rec.itemName or "未命名项目")[:18] or "项目"
    mapping = {
        "{日期}": rec.issueDate or "无日期",
        "{销售方}": seller_short,
        "{购买方}": buyer_short,
        "{项目}": item_short,
        "{分类}": rec.category or "其他",
        "{价税合计}": f"{rec.totalAmount:.2f}",
        "{不含税}": f"{rec.amountExclTax:.2f}",
        "{税额}": f"{rec.taxAmount:.2f}",
        "{发票号}": rec.invoiceNumber or "无号码",
        "{发票代码}": rec.invoiceCode or "数电",
    }
    stem = template
    for k, v in mapping.items():
        stem = stem.replace(k, v)
    stem = _sanitize_filename(stem)
    return f"{stem}{ext}"


def batch_rename_to_folder(
    file_items: list[tuple[Path, InvoiceRecord]],
    dest_dir: Path | str,
    template: str = "{日期}_{销售方}_{价税合计}元_{发票号}",
    move: bool = False,
) -> list[dict[str, str]]:
    """Copy or move invoices into dest_dir using standardized filenames without collisions."""
    out = Path(dest_dir)
    out.mkdir(parents=True, exist_ok=True)
    used_names: dict[str, int] = {}
    manifest: list[dict[str, str]] = []

    for src_path, rec in file_items:
        target_name = build_standardized_filename(rec, template=template)
        key = target_name.lower()
        if key in used_names:
            used_names[key] += 1
            p = Path(target_name)
            suffix_tag = f"_重复{used_names[key]}" if rec.isDuplicate else f"_{used_names[key]}"
            target_name = f"{p.stem}{suffix_tag}{p.suffix}"
        else:
            used_names[key] = 1

        dest_path = out / target_name
        if move:
            shutil.move(str(src_path), str(dest_path))
        else:
            shutil.copy2(str(src_path), str(dest_path))
        manifest.append({"source": src_path.name, "renamed": target_name, "path": str(dest_path)})
    return manifest


def batch_rename_to_zip(
    byte_items: list[tuple[str, bytes, InvoiceRecord]],
    template: str = "{日期}_{销售方}_{价税合计}元_{发票号}",
) -> tuple[bytes, list[dict[str, str]]]:
    """Package renamed invoices into an in-memory ZIP archive."""
    used_names: dict[str, int] = {}
    manifest: list[dict[str, str]] = []
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for orig_name, raw_bytes, rec in byte_items:
            target_name = build_standardized_filename(rec, template=template)
            key = target_name.lower()
            if key in used_names:
                used_names[key] += 1
                p = Path(target_name)
                suffix_tag = f"_重复{used_names[key]}" if rec.isDuplicate else f"_{used_names[key]}"
                target_name = f"{p.stem}{suffix_tag}{p.suffix}"
            else:
                used_names[key] = 1
            zf.writestr(target_name, raw_bytes)
            manifest.append({"source": orig_name, "renamed": target_name})
    return buf.getvalue(), manifest


# ---------------------------------------------------------------------------
# 7. Killer Bonus: A4 Multi-Invoice Print Layout Imposition (2-up / 4-up)
# ---------------------------------------------------------------------------

_VOUCHER_FONT = None


def _ensure_voucher_font() -> str:
    global _VOUCHER_FONT
    if _VOUCHER_FONT:
        return _VOUCHER_FONT
    for path, sub_idx in (
        (r"C:\Windows\Fonts\msyh.ttc", 0),
        (r"C:\Windows\Fonts\simhei.ttf", None),
        (r"C:\Windows\Fonts\simsun.ttc", 0),
    ):
        if os.path.exists(path):
            if sub_idx is not None:
                pdfmetrics.registerFont(TTFont("PHTVoucherCN", path, subfontIndex=sub_idx))
            else:
                pdfmetrics.registerFont(TTFont("PHTVoucherCN", path))
            _VOUCHER_FONT = "PHTVoucherCN"
            return _VOUCHER_FONT
    _VOUCHER_FONT = "Helvetica"
    return _VOUCHER_FONT


def _render_record_voucher_pdf(rec: InvoiceRecord) -> bytes:
    """Render OFD / XML invoice into a clean 210x140mm electronic voucher PDF page for A4 printing."""
    font = _ensure_voucher_font()
    w, h = 210 * mm, 140 * mm
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(w, h))
    c.setFillColor(colors.white)
    c.rect(0, 0, w, h, stroke=0, fill=1)

    accent = colors.Color(0.12, 0.25, 0.42)
    c.setStrokeColor(accent)
    c.setLineWidth(1.2)
    c.rect(8 * mm, 8 * mm, w - 16 * mm, h - 16 * mm, stroke=1, fill=0)

    c.setFillColor(accent)
    c.setFont(font, 14)
    c.drawCentredString(w / 2, h - 20 * mm, f"{rec.invoiceType or '电子发票'}（{rec.fileFormat}打印凭证）")
    c.setFont(font, 8.5)
    c.setFillColor(colors.Color(0.2, 0.24, 0.3))
    c.drawString(14 * mm, h - 30 * mm, f"发票号码：{rec.invoiceNumber}    发票代码：{rec.invoiceCode or '—（数电发票）'}    开票日期：{rec.issueDate}")

    c.setStrokeColor(colors.Color(0.75, 0.8, 0.86))
    c.setLineWidth(0.7)
    c.line(12 * mm, h - 34 * mm, w - 12 * mm, h - 34 * mm)

    y = h - 44 * mm
    rows = [
        ("购买方名称：", f"{rec.buyerName}   税号：{rec.buyerTaxId}"),
        ("销售方名称：", f"{rec.sellerName}   税号：{rec.sellerTaxId}"),
        ("项目/货物：", rec.itemName[:65]),
        ("金额明细：", f"不含税金额 ￥{rec.amountExclTax:.2f}    税率 {rec.taxRate or '-'}    税额 ￥{rec.taxAmount:.2f}"),
        ("价税合计：", f"￥{rec.totalAmount:.2f}"),
        ("备    注：", (rec.remark or "无")[:70]),
        ("原始文件：", rec.sourceFile),
    ]
    for label, val in rows:
        c.setFont(font, 9.5)
        c.setFillColor(accent)
        c.drawString(14 * mm, y, label)
        c.setFillColor(colors.Color(0.08, 0.1, 0.14))
        if label == "价税合计：":
            c.setFont(font, 11.5)
        c.drawString(38 * mm, y, val)
        y -= 11.5 * mm

    c.setFont(font, 7.5)
    c.setFillColor(colors.Color(0.45, 0.5, 0.56))
    c.drawString(14 * mm, 12 * mm, "由「票汇通」本地离线工具依据原始电子发票数据结构化排版生成，仅供报销贴票辅助核对。")
    c.showPage()
    c.save()
    return buf.getvalue()


def _make_cutline_overlay(page_w: float, page_h: float, layout: int, labels: list[str]) -> PageObject:
    """Create a transparent overlay page with dashed cut lines and small invoice headers."""
    font = _ensure_voucher_font()
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(page_w, page_h))
    c.setStrokeColor(colors.Color(0.55, 0.6, 0.68))
    c.setLineWidth(0.7)
    c.setDash(4, 3)

    if layout == 2:
        # Horizontal center cut line on A4 Portrait
        mid_y = page_h / 2
        c.line(10 * mm, mid_y, page_w - 10 * mm, mid_y)
        c.setDash()
        # Clean white pill behind cut-line label so dashed line never crosses text
        c.setFillColor(colors.white)
        c.rect(page_w / 2 - 46 * mm, mid_y - 3.5, 92 * mm, 11, stroke=0, fill=1)
        c.setFont(font, 7.5)
        c.setFillColor(colors.Color(0.38, 0.44, 0.52))
        c.drawCentredString(page_w / 2, mid_y - 1.5, "沿虚线裁剪粘贴报销单（票汇通 A4 二合一）")
        slot_tops = [page_h - 8 * mm, mid_y - 7.5 * mm]
        for idx, lbl in enumerate(labels[:2]):
            c.drawString(10 * mm, slot_tops[idx], lbl)
    else:
        # Crosshair cut lines on A4 Landscape (2x2)
        mid_x = page_w / 2
        mid_y = page_h / 2
        c.line(8 * mm, mid_y, page_w - 8 * mm, mid_y)
        c.line(mid_x, 8 * mm, mid_x, page_h - 8 * mm)
        c.setDash()
        c.setFillColor(colors.white)
        c.rect(page_w / 2 - 32 * mm, mid_y - 3.5, 64 * mm, 10, stroke=0, fill=1)
        c.setFont(font, 7.0)
        c.setFillColor(colors.Color(0.38, 0.44, 0.52))
        c.drawCentredString(page_w / 2, mid_y - 1.5, "沿虚线裁剪（票汇通 A4 四合一）")
        coords = [
            (10 * mm, page_h - 7 * mm),
            (mid_x + 6 * mm, page_h - 7 * mm),
            (10 * mm, mid_y - 7 * mm),
            (mid_x + 6 * mm, mid_y - 7 * mm),
        ]
        for idx, lbl in enumerate(labels[:4]):
            c.drawString(coords[idx][0], coords[idx][1], lbl[:46])

    c.showPage()
    c.save()
    return PdfReader(io.BytesIO(buf.getvalue())).pages[0]


def generate_a4_imposition_pdf(
    byte_items: list[tuple[str, bytes, InvoiceRecord]],
    layout: int = 2,
    exclude_duplicates: bool = True,
    out_path: Path | str | None = None,
) -> bytes:
    """
    Generate A4 multi-invoice print PDF:
    - layout=2: 2 invoices per A4 Portrait page (top + bottom)
    - layout=4: 4 invoices per A4 Landscape page (2x2 grid)
    Preserves crisp vector PDF pages; renders OFD/XML as clean voucher slips.
    """
    if layout not in (2, 4):
        raise ValueError("layout must be 2 or 4")

    filtered = [
        item for item in byte_items if not (exclude_duplicates and item[2].isDuplicate)
    ]
    if not filtered:
        filtered = list(byte_items)

    # Collect (pypdf PageObject, label)
    source_pages: list[tuple[PageObject, str]] = []
    for idx, (fname, raw_bytes, rec) in enumerate(filtered, start=1):
        lbl = f"#{idx} | {rec.issueDate or '-'} | {(rec.sellerName or fname)[:18]} | ￥{rec.totalAmount:.2f} | {rec.invoiceNumber}"
        ext = Path(fname).suffix.lower()
        if ext == ".pdf":
            reader = PdfReader(io.BytesIO(raw_bytes))
            for p_idx, pg in enumerate(reader.pages):
                sub_lbl = lbl if p_idx == 0 else f"{lbl} (第{p_idx + 1}页)"
                source_pages.append((pg, sub_lbl))
        else:
            voucher_pdf = _render_record_voucher_pdf(rec)
            pg = PdfReader(io.BytesIO(voucher_pdf)).pages[0]
            source_pages.append((pg, lbl))

    page_w, page_h = A4 if layout == 2 else landscape(A4)
    writer = PdfWriter()

    if layout == 2:
        margin_x = 10 * mm
        margin_top = 12 * mm
        margin_bot = 8 * mm
        half_h = page_h / 2
        slots = [
            (margin_x, half_h + 6 * mm, page_w - 2 * margin_x, half_h - margin_top - 6 * mm),
            (margin_x, margin_bot, page_w - 2 * margin_x, half_h - margin_bot - 10 * mm),
        ]
    else:
        margin_x = 8 * mm
        margin_y = 8 * mm
        half_w = page_w / 2
        half_h = page_h / 2
        cell_w = half_w - margin_x - 4 * mm
        cell_h = half_h - margin_y - 10 * mm
        slots = [
            (margin_x, half_h + 5 * mm, cell_w, cell_h),
            (half_w + 4 * mm, half_h + 5 * mm, cell_w, cell_h),
            (margin_x, margin_y, cell_w, cell_h),
            (half_w + 4 * mm, margin_y, cell_w, cell_h),
        ]

    for batch_start in range(0, len(source_pages), layout):
        chunk = source_pages[batch_start : batch_start + layout]
        sheet = PageObject.create_blank_page(width=page_w, height=page_h)
        labels: list[str] = []

        for slot_idx, (src_page, lbl) in enumerate(chunk):
            labels.append(lbl)
            sx, sy, sw, sh = slots[slot_idx]
            mb = src_page.mediabox
            src_w = float(mb.width)
            src_h = float(mb.height)
            src_llx = float(mb.left)
            src_lly = float(mb.bottom)
            scale = min(sw / src_w, sh / src_h)
            draw_w = src_w * scale
            draw_h = src_h * scale
            tx = sx + (sw - draw_w) / 2 - src_llx * scale
            ty = sy + (sh - draw_h) / 2 - src_lly * scale
            transform = Transformation().scale(scale, scale).translate(tx, ty)
            sheet.merge_transformed_page(src_page, transform)

        overlay = _make_cutline_overlay(page_w, page_h, layout, labels)
        sheet.merge_page(overlay)
        writer.add_page(sheet)

    out_buf = io.BytesIO()
    writer.write(out_buf)
    pdf_bytes = out_buf.getvalue()
    if out_path is not None:
        Path(out_path).write_bytes(pdf_bytes)
    return pdf_bytes


# ---------------------------------------------------------------------------
# 8. CLI Entry Point (also used in MIT Open-Source Repo!)
# ---------------------------------------------------------------------------

def scan_invoice_files(paths: list[str | Path]) -> list[Path]:
    found: list[Path] = []
    for raw in paths:
        p = Path(raw)
        if p.is_dir():
            for child in sorted(p.rglob("*")):
                if child.is_file() and child.suffix.lower() in SUPPORTED_EXTENSIONS:
                    found.append(child)
        elif p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS:
            found.append(p)
    return found


if __name__ == "__main__":
    import argparse
    import json

    parser = argparse.ArgumentParser(description="票汇通 — 本地离线电子发票批量解析汇总 CLI")
    parser.add_argument("inputs", nargs="+", help="发票文件或包含 PDF/OFD/XML 的文件夹路径")
    parser.add_argument("--excel", "-o", help="导出报销汇总 Excel (.xlsx) 路径")
    parser.add_argument("--rename-dir", help="规范化批量重命名输出文件夹路径")
    parser.add_argument("--template", default="{日期}_{销售方}_{价税合计}元_{发票号}", help="重命名模板")
    parser.add_argument("--a4", help="导出 A4 拼版打印 PDF 路径")
    parser.add_argument("--layout", type=int, choices=(2, 4), default=2, help="A4 每页发票数 (2 或 4)")
    parser.add_argument("--json", dest="json_out", help="导出 JSON 解析结果路径")
    args = parser.parse_args()

    files = scan_invoice_files(args.inputs)
    records = [parse_invoice_file(f) for f in files]
    detect_duplicates(records)
    print(f"成功解析 {len(records)} 份发票（重复预警 {sum(r.isDuplicate for r in records)} 份）")

    if args.excel:
        export_reimbursement_excel(records, args.excel)
        print(f"已导出 Excel: {args.excel}")
    if args.rename_dir:
        manifest = batch_rename_to_folder(list(zip(files, records)), args.rename_dir, template=args.template)
        print(f"已规范重命名 {len(manifest)} 份文件至: {args.rename_dir}")
    if args.a4:
        byte_items = [(f.name, f.read_bytes(), r) for f, r in zip(files, records)]
        generate_a4_imposition_pdf(byte_items, layout=args.layout, out_path=args.a4)
        print(f"已生成 A4 {args.layout}合1 打印 PDF: {args.a4}")
    if args.json_out:
        Path(args.json_out).write_text(
            json.dumps([r.to_dict() for r in records], ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
