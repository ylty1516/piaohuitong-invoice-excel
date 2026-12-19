#!/usr/bin/env python3
"""
Generate realistic synthetic Chinese electronic invoices for testing & demo:
- 增值税电子普通发票 (PDF)
- 增值税专用发票 (PDF)
- 数电发票 / 电子发票（普通发票） (PDF)
- 数电发票 XML (<EInvoice> standard schema)
- OFD 电子发票 (ZIP containing OFD.xml + original_invoice.xml + Content.xml)
- OFD 纯版面发票 (ZIP without original_invoice.xml, testing visual Content.xml fallback)
- Duplicate invoice PDF (same invoice number under a different filename)

100% synthetic company & transaction data. Uses Windows Chinese TrueType fonts
(SimHei / Microsoft YaHei) embedded via ReportLab so zero garbled glyphs.
"""

from __future__ import annotations

import json
import os
import zipfile
from pathlib import Path
from typing import Any

from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas


# Canonical ground truth for automated verification
FIXTURE_SPECS: list[dict[str, Any]] = [
    {
        "filename": "01_增值税电子普通发票_滴滴出行.pdf",
        "kind": "vat_pdf",
        "invoiceType": "增值税电子普通发票",
        "invoiceCode": "011002300111",
        "invoiceNumber": "48291035",
        "issueDate": "2026-12-05",
        "buyerName": "北京轻舟科技有限公司",
        "buyerTaxId": "91110108MA01QZ882X",
        "sellerName": "滴滴出行科技有限公司",
        "sellerTaxId": "911201163409833307",
        "items": [
            {
                "name": "*运输服务*客运服务费",
                "spec": "",
                "unit": "次",
                "qty": "1",
                "price": "188.68",
                "amount": 188.68,
                "taxRate": "6%",
                "taxAmount": 11.32,
            }
        ],
        "itemName": "*运输服务*客运服务费",
        "amountExclTax": 188.68,
        "taxRate": "6%",
        "taxAmount": 11.32,
        "totalAmount": 200.00,
        "totalUpper": "贰佰元整",
        "remark": "行程：北京西站-中关村软件园 订单DD2026120501",
        "checkCode": "84920 18374 62910 38472",
        "issuer": "王芳",
    },
    {
        "filename": "02_增值税专用发票_阿里云计算.pdf",
        "kind": "vat_pdf",
        "invoiceType": "增值税专用发票",
        "invoiceCode": "3300234130",
        "invoiceNumber": "19482761",
        "issueDate": "2026-12-08",
        "buyerName": "北京轻舟科技有限公司",
        "buyerTaxId": "91110108MA01QZ882X",
        "sellerName": "阿里云计算有限公司",
        "sellerTaxId": "91330106673959654P",
        "items": [
            {
                "name": "*信息技术服务*云服务器ECS包年服务",
                "spec": "4C8G",
                "unit": "套",
                "qty": "1",
                "price": "2830.19",
                "amount": 2830.19,
                "taxRate": "6%",
                "taxAmount": 169.81,
            }
        ],
        "itemName": "*信息技术服务*云服务器ECS包年服务",
        "amountExclTax": 2830.19,
        "taxRate": "6%",
        "taxAmount": 169.81,
        "totalAmount": 3000.00,
        "totalUpper": "叁仟元整",
        "remark": "订单号：2026120899812 合同HT-2026-089",
        "checkCode": "",
        "issuer": "李明",
    },
    {
        "filename": "03_全电普通发票_华住酒店.pdf",
        "kind": "shudian_pdf",
        "invoiceType": "电子发票（普通发票）",
        "invoiceCode": "",
        "invoiceNumber": "26112000000184920315",
        "issueDate": "2026-12-10",
        "buyerName": "北京轻舟科技有限公司",
        "buyerTaxId": "91110108MA01QZ882X",
        "sellerName": "汉庭星空（上海）酒店管理有限公司北京中关村分公司",
        "sellerTaxId": "91110108556841293M",
        "items": [
            {
                "name": "*住宿服务*住宿费",
                "spec": "大床房",
                "unit": "间夜",
                "qty": "2",
                "price": "305.825",
                "amount": 611.65,
                "taxRate": "3%",
                "taxAmount": 18.35,
            }
        ],
        "itemName": "*住宿服务*住宿费",
        "amountExclTax": 611.65,
        "taxRate": "3%",
        "taxAmount": 18.35,
        "totalAmount": 630.00,
        "totalUpper": "陆佰叁拾元整",
        "remark": "入住2026-12-08至2026-12-10 房号802",
        "issuer": "陈静",
    },
    {
        "filename": "04_全电专用发票_京东办公.xml",
        "kind": "shudian_xml",
        "invoiceType": "电子发票（增值税专用发票）",
        "invoiceCode": "",
        "invoiceNumber": "26112000000295831426",
        "issueDate": "2026-12-11",
        "buyerName": "北京轻舟科技有限公司",
        "buyerTaxId": "91110108MA01QZ882X",
        "sellerName": "北京京东世纪信息技术有限公司",
        "sellerTaxId": "91110302562134916R",
        "items": [
            {
                "name": "*纸制品*得力A4打印纸5箱",
                "spec": "70g 500张/包",
                "unit": "箱",
                "qty": "5",
                "price": "160.00",
                "amount": 800.00,
                "taxRate": "13%",
                "taxAmount": 104.00,
            },
            {
                "name": "*办公用品*签字笔套装",
                "spec": "0.5mm黑色",
                "unit": "盒",
                "qty": "4",
                "price": "50.00",
                "amount": 200.00,
                "taxRate": "13%",
                "taxAmount": 26.00,
            },
        ],
        "itemName": "*纸制品*得力A4打印纸5箱；*办公用品*签字笔套装",
        "amountExclTax": 1000.00,
        "taxRate": "13%",
        "taxAmount": 130.00,
        "totalAmount": 1130.00,
        "totalUpper": "壹仟壹佰叁拾元整",
        "remark": "京东企业购单号JD202612118832",
        "issuer": "周伟",
    },
    {
        "filename": "05_OFD电子发票_瑞幸餐饮.ofd",
        "kind": "ofd_with_attach",
        "invoiceType": "增值税电子普通发票",
        "invoiceCode": "031002300211",
        "invoiceNumber": "76543218",
        "issueDate": "2026-12-12",
        "buyerName": "北京轻舟科技有限公司",
        "buyerTaxId": "91110108MA01QZ882X",
        "sellerName": "瑞幸咖啡（北京）有限公司",
        "sellerTaxId": "91110105MA019X221K",
        "items": [
            {
                "name": "*餐饮服务*团队加班餐饮费",
                "spec": "",
                "unit": "批",
                "qty": "1",
                "price": "320.75",
                "amount": 320.75,
                "taxRate": "6%",
                "taxAmount": 19.25,
            }
        ],
        "itemName": "*餐饮服务*团队加班餐饮费",
        "amountExclTax": 320.75,
        "taxRate": "6%",
        "taxAmount": 19.25,
        "totalAmount": 340.00,
        "totalUpper": "叁佰肆拾元整",
        "remark": "门店：中关村壹号店 报销人：张明",
        "issuer": "赵敏",
    },
    {
        "filename": "06_OFD纯版面发票_顺丰快递.ofd",
        "kind": "ofd_content_only",
        "invoiceType": "电子发票（普通发票）",
        "invoiceCode": "",
        "invoiceNumber": "26442000000377129044",
        "issueDate": "2026-12-14",
        "buyerName": "北京轻舟科技有限公司",
        "buyerTaxId": "91110108MA01QZ882X",
        "sellerName": "深圳顺丰泰森控股（集团）有限公司",
        "sellerTaxId": "91440300678554921G",
        "items": [
            {
                "name": "*物流辅助服务*标快快递费",
                "spec": "",
                "unit": "票",
                "qty": "2",
                "price": "41.51",
                "amount": 83.02,
                "taxRate": "6%",
                "taxAmount": 4.98,
            }
        ],
        "itemName": "*物流辅助服务*标快快递费",
        "amountExclTax": 83.02,
        "taxRate": "6%",
        "taxAmount": 4.98,
        "totalAmount": 88.00,
        "totalUpper": "捌拾捌元整",
        "remark": "运单号：SF1498273645120",
        "issuer": "孙浩",
    },
    {
        "filename": "07_重复发票测试_滴滴出行副本.pdf",
        "kind": "vat_pdf",
        "isDuplicate": True,
        "invoiceType": "增值税电子普通发票",
        "invoiceCode": "011002300111",
        "invoiceNumber": "48291035",
        "issueDate": "2026-12-05",
        "buyerName": "北京轻舟科技有限公司",
        "buyerTaxId": "91110108MA01QZ882X",
        "sellerName": "滴滴出行科技有限公司",
        "sellerTaxId": "911201163409833307",
        "items": [
            {
                "name": "*运输服务*客运服务费",
                "spec": "",
                "unit": "次",
                "qty": "1",
                "price": "188.68",
                "amount": 188.68,
                "taxRate": "6%",
                "taxAmount": 11.32,
            }
        ],
        "itemName": "*运输服务*客运服务费",
        "amountExclTax": 188.68,
        "taxRate": "6%",
        "taxAmount": 11.32,
        "totalAmount": 200.00,
        "totalUpper": "贰佰元整",
        "remark": "行程：北京西站-中关村软件园 订单DD2026120501",
        "checkCode": "84920 18374 62910 38472",
        "issuer": "王芳",
    },
    {
        "filename": "08_全电普通发票_中国铁路客票.pdf",
        "kind": "shudian_pdf",
        "invoiceType": "电子发票（普通发票）",
        "invoiceCode": "",
        "invoiceNumber": "26112000000466198201",
        "issueDate": "2026-12-15",
        "buyerName": "北京轻舟科技有限公司",
        "buyerTaxId": "91110108MA01QZ882X",
        "sellerName": "中国铁路北京局集团有限公司",
        "sellerTaxId": "91110000101122334K",
        "items": [
            {
                "name": "*运输服务*高铁客运服务费",
                "spec": "G1次二等座",
                "unit": "张",
                "qty": "1",
                "price": "507.34",
                "amount": 507.34,
                "taxRate": "9%",
                "taxAmount": 45.66,
            }
        ],
        "itemName": "*运输服务*高铁客运服务费",
        "amountExclTax": 507.34,
        "taxRate": "9%",
        "taxAmount": 45.66,
        "totalAmount": 553.00,
        "totalUpper": "伍佰伍拾叁元整",
        "remark": "G1次 北京南-上海虹桥 乘车人：李华",
        "issuer": "系统自动开具",
    },
]

_FONT_REGISTERED = False
FONT_NAME = "ChineseSans"


def _register_chinese_font() -> str:
    global _FONT_REGISTERED
    if _FONT_REGISTERED:
        return FONT_NAME
    candidates = [
        (r"C:\Windows\Fonts\msyh.ttc", 0),
        (r"C:\Windows\Fonts\simhei.ttf", None),
        (r"C:\Windows\Fonts\simsun.ttc", 0),
    ]
    for path, subfont_idx in candidates:
        if os.path.exists(path):
            if subfont_idx is not None:
                pdfmetrics.registerFont(TTFont(FONT_NAME, path, subfontIndex=subfont_idx))
            else:
                pdfmetrics.registerFont(TTFont(FONT_NAME, path))
            _FONT_REGISTERED = True
            return FONT_NAME
    raise RuntimeError("No Chinese TrueType font found in C:\\Windows\\Fonts")


def _format_cn_date(iso_date: str) -> str:
    y, m, d = iso_date.split("-")
    return f"{y}年{m}月{d}日"


def _draw_tax_stamp(c: canvas.Canvas, cx: float, cy: float, label: str = "国家税务总局\n电子发票监制章") -> None:
    c.saveState()
    c.setStrokeColor(colors.Color(0.78, 0.16, 0.16, alpha=0.82))
    c.setFillColor(colors.Color(0.78, 0.16, 0.16, alpha=0.82))
    c.setLineWidth(1.1)
    c.ellipse(cx - 17 * mm, cy - 8.5 * mm, cx + 17 * mm, cy + 8.5 * mm, stroke=1, fill=0)
    c.setLineWidth(0.5)
    c.ellipse(cx - 15.5 * mm, cy - 7.2 * mm, cx + 15.5 * mm, cy + 7.2 * mm, stroke=1, fill=0)
    c.setFont(FONT_NAME, 5.8)
    lines = label.split("\n")
    c.drawCentredString(cx, cy + 1.8 * mm, lines[0])
    if len(lines) > 1:
        c.drawCentredString(cx, cy - 3.6 * mm, lines[1])
    c.restoreState()


def _draw_circle_x(c: canvas.Canvas, cx: float, cy: float, r: float = 2.0 * mm) -> None:
    c.saveState()
    c.setStrokeColor(colors.Color(0.10, 0.12, 0.16))
    c.setLineWidth(0.7)
    c.circle(cx, cy, r, stroke=1, fill=0)
    d = r * 0.65
    c.line(cx - d, cy - d, cx + d, cy + d)
    c.line(cx - d, cy + d, cx + d, cy - d)
    c.restoreState()


def generate_vat_pdf(spec: dict[str, Any], out_path: Path) -> None:
    """Traditional Chinese VAT Electronic Invoice (210mm x 140mm)."""
    _register_chinese_font()
    w, h = 210 * mm, 140 * mm
    c = canvas.Canvas(str(out_path), pagesize=(w, h))
    c.setTitle(f"{spec['invoiceType']} - {spec['invoiceNumber']}")

    brown = colors.Color(0.62, 0.34, 0.18)
    ink = colors.Color(0.10, 0.12, 0.16)

    # Background cream tint
    c.setFillColor(colors.Color(0.998, 0.994, 0.985))
    c.rect(0, 0, w, h, stroke=0, fill=1)

    # Title & double underline (kept cleanly centered without colliding with right metadata)
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 14.5)
    c.drawCentredString(w / 2 - 4 * mm, h - 22 * mm, f"北京{spec['invoiceType']}")
    c.setStrokeColor(brown)
    c.setLineWidth(1.0)
    c.line(w / 2 - 36 * mm, h - 25 * mm, w / 2 + 28 * mm, h - 25 * mm)
    c.setLineWidth(0.5)
    c.line(w / 2 - 36 * mm, h - 26.2 * mm, w / 2 + 28 * mm, h - 26.2 * mm)

    _draw_tax_stamp(c, w / 2 - 4 * mm, h - 9.5 * mm, "全国统一发票监制章\n国家税务总局北京市税务局")

    # Top right metadata
    rx = 142 * mm
    c.setFont(FONT_NAME, 8.5)
    c.setFillColor(brown)
    c.drawString(rx, h - 11 * mm, "发票代码：")
    c.drawString(rx, h - 16.5 * mm, "发票号码：")
    c.drawString(rx, h - 22 * mm, "开票日期：")
    if spec.get("checkCode"):
        c.drawString(rx, h - 27.5 * mm, "校 验 码：")

    c.setFillColor(ink)
    c.drawString(rx + 18 * mm, h - 11 * mm, spec["invoiceCode"])
    c.drawString(rx + 18 * mm, h - 16.5 * mm, spec["invoiceNumber"])
    c.drawString(rx + 18 * mm, h - 22 * mm, _format_cn_date(spec["issueDate"]))
    if spec.get("checkCode"):
        c.setFont(FONT_NAME, 7.5)
        c.drawString(rx + 18 * mm, h - 27.5 * mm, spec["checkCode"])

    # Main outer box
    bx, by, bw, bh = 10 * mm, 16 * mm, 190 * mm, 92 * mm
    c.setStrokeColor(brown)
    c.setLineWidth(1.0)
    c.rect(bx, by, bw, bh, stroke=1, fill=0)

    # Row heights from top of main box
    top_y = by + bh  # 108mm
    buyer_h = 20 * mm
    items_h = 40 * mm
    total_h = 10 * mm
    seller_h = 22 * mm

    y_after_buyer = top_y - buyer_h
    y_after_items = y_after_buyer - items_h
    y_after_total = y_after_items - total_h

    c.setLineWidth(0.7)
    c.line(bx, y_after_buyer, bx + bw, y_after_buyer)
    c.line(bx, y_after_items, bx + bw, y_after_items)
    c.line(bx, y_after_total, bx + bw, y_after_total)

    # Vertical split for Buyer | Password Area and Seller | Remark
    mid_x = bx + 114 * mm
    c.line(bx + 8 * mm, y_after_buyer, bx + 8 * mm, top_y)
    c.line(mid_x, y_after_buyer, mid_x, top_y)
    c.line(mid_x + 8 * mm, y_after_buyer, mid_x + 8 * mm, top_y)

    c.line(bx + 8 * mm, by, bx + 8 * mm, y_after_total)
    c.line(mid_x, by, mid_x, y_after_total)
    c.line(mid_x + 8 * mm, by, mid_x + 8 * mm, y_after_total)

    # Buyer section
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8)
    for i, ch in enumerate("购买方"):
        c.drawCentredString(bx + 4 * mm, top_y - (5.5 + i * 5) * mm, ch)
    for i, ch in enumerate("密码区"):
        c.drawCentredString(mid_x + 4 * mm, top_y - (5.5 + i * 5) * mm, ch)

    c.drawString(bx + 10 * mm, top_y - 6 * mm, "名        称：")
    c.drawString(bx + 10 * mm, top_y - 12 * mm, "纳税人识别号：")
    c.drawString(bx + 10 * mm, top_y - 17.5 * mm, "地址、电话：")

    c.setFillColor(ink)
    c.drawString(bx + 32 * mm, top_y - 6 * mm, spec["buyerName"])
    c.drawString(bx + 32 * mm, top_y - 12 * mm, spec["buyerTaxId"])
    c.setFont(FONT_NAME, 7.2)
    c.drawString(bx + 32 * mm, top_y - 17.5 * mm, "北京市海淀区中关村软件园二期 010-82001122")

    # Password area cipher text
    c.setFont(FONT_NAME, 7.5)
    c.drawString(mid_x + 11 * mm, top_y - 6.5 * mm, "03<8192+*-/482716<9023+1*72")
    c.drawString(mid_x + 11 * mm, top_y - 11.5 * mm, "94>-0182*+652398/17420-83<5")
    c.drawString(mid_x + 11 * mm, top_y - 16.5 * mm, "*7281-4903>+1267/88412*90<1")

    # Line items header & vertical dividers
    cols = [
        ("货物或应税劳务、服务名称", 56 * mm),
        ("规格型号", 20 * mm),
        ("单位", 12 * mm),
        ("数量", 14 * mm),
        ("单价", 22 * mm),
        ("金额", 26 * mm),
        ("税率", 14 * mm),
        ("税额", 26 * mm),
    ]
    cx = bx
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 7.5)
    for idx, (col_title, col_w) in enumerate(cols):
        c.drawCentredString(cx + col_w / 2, y_after_buyer - 5 * mm, col_title)
        cx += col_w
        if idx < len(cols) - 1:
            c.line(cx, y_after_items, cx, y_after_buyer)

    # Line items rows
    c.setFillColor(ink)
    c.setFont(FONT_NAME, 7.8)
    row_y = y_after_buyer - 12 * mm
    for item in spec["items"]:
        x0 = bx
        c.drawString(x0 + 1.5 * mm, row_y, item["name"])
        x0 += cols[0][1]
        c.drawCentredString(x0 + cols[1][1] / 2, row_y, item.get("spec", ""))
        x0 += cols[1][1]
        c.drawCentredString(x0 + cols[2][1] / 2, row_y, item.get("unit", ""))
        x0 += cols[2][1]
        c.drawRightString(x0 + cols[3][1] - 1.5 * mm, row_y, str(item.get("qty", "")))
        x0 += cols[3][1]
        c.drawRightString(x0 + cols[4][1] - 1.5 * mm, row_y, str(item.get("price", "")))
        x0 += cols[4][1]
        c.drawRightString(x0 + cols[5][1] - 1.5 * mm, row_y, f"{item['amount']:.2f}")
        x0 += cols[5][1]
        c.drawCentredString(x0 + cols[6][1] / 2, row_y, item["taxRate"])
        x0 += cols[6][1]
        c.drawRightString(x0 + cols[7][1] - 1.5 * mm, row_y, f"{item['taxAmount']:.2f}")
        row_y -= 6.5 * mm

    # 合 计 row at bottom of items box
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8.2)
    c.drawCentredString(bx + cols[0][1] / 2, y_after_items + 2.5 * mm, "合  计")
    c.setFillColor(ink)
    amt_col_right = bx + sum(w_ for _, w_ in cols[:6]) - 1.5 * mm
    tax_col_right = bx + bw - 1.5 * mm
    c.drawRightString(amt_col_right, y_after_items + 2.5 * mm, f"￥{spec['amountExclTax']:.2f}")
    c.drawRightString(tax_col_right, y_after_items + 2.5 * mm, f"￥{spec['taxAmount']:.2f}")

    # 价税合计 row
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8.2)
    c.drawString(bx + 3 * mm, y_after_total + 3.5 * mm, "价税合计（大写）")
    c.line(bx + 56 * mm, y_after_total, bx + 56 * mm, y_after_items)
    _draw_circle_x(c, bx + 61 * mm, y_after_total + 4.8 * mm)
    c.setFillColor(ink)
    c.setFont(FONT_NAME, 9)
    c.drawString(bx + 65 * mm, y_after_total + 3.5 * mm, spec["totalUpper"])
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8.2)
    c.drawString(bx + 132 * mm, y_after_total + 3.5 * mm, "（小写）")
    c.setFillColor(ink)
    c.setFont(FONT_NAME, 9.5)
    c.drawString(bx + 148 * mm, y_after_total + 3.5 * mm, f"￥{spec['totalAmount']:.2f}")

    # Seller & Remark section
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8)
    for i, ch in enumerate("销售方"):
        c.drawCentredString(bx + 4 * mm, y_after_total - (6 + i * 5) * mm, ch)
    for i, ch in enumerate("备注"):
        c.drawCentredString(mid_x + 4 * mm, y_after_total - (8 + i * 7) * mm, ch)

    c.drawString(bx + 10 * mm, y_after_total - 6 * mm, "名        称：")
    c.drawString(bx + 10 * mm, y_after_total - 12 * mm, "纳税人识别号：")
    c.drawString(bx + 10 * mm, y_after_total - 18 * mm, "开户行及账号：")

    c.setFillColor(ink)
    c.drawString(bx + 32 * mm, y_after_total - 6 * mm, spec["sellerName"])
    c.drawString(bx + 32 * mm, y_after_total - 12 * mm, spec["sellerTaxId"])
    c.setFont(FONT_NAME, 7.2)
    c.drawString(bx + 32 * mm, y_after_total - 18 * mm, "招商银行北京分行 110908827110801")

    # Remark
    c.setFont(FONT_NAME, 7.8)
    c.drawString(mid_x + 11 * mm, y_after_total - 8 * mm, spec["remark"])

    # Footer
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8)
    c.drawString(bx + 2 * mm, 10 * mm, "收款人：李丽")
    c.drawString(bx + 52 * mm, 10 * mm, "复核：赵强")
    c.drawString(bx + 102 * mm, 10 * mm, f"开票人：{spec['issuer']}")
    c.drawString(bx + 150 * mm, 10 * mm, "销售方：（章）")

    c.showPage()
    c.save()


def generate_shudian_pdf(spec: dict[str, Any], out_path: Path) -> None:
    """Modern Chinese 数电发票 / 全电发票 (side-by-side Buyer & Seller at top)."""
    _register_chinese_font()
    w, h = 210 * mm, 140 * mm
    c = canvas.Canvas(str(out_path), pagesize=(w, h))
    c.setTitle(f"{spec['invoiceType']} - {spec['invoiceNumber']}")

    brown = colors.Color(0.58, 0.30, 0.16)
    ink = colors.Color(0.08, 0.10, 0.14)

    c.setFillColor(colors.white)
    c.rect(0, 0, w, h, stroke=0, fill=1)

    # Title
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 14.5)
    c.drawCentredString(w / 2 - 6 * mm, h - 22 * mm, spec["invoiceType"])
    c.setStrokeColor(brown)
    c.setLineWidth(1.0)
    c.line(w / 2 - 36 * mm, h - 25 * mm, w / 2 + 24 * mm, h - 25 * mm)
    c.setLineWidth(0.5)
    c.line(w / 2 - 36 * mm, h - 26.2 * mm, w / 2 + 24 * mm, h - 26.2 * mm)

    _draw_tax_stamp(c, w / 2 - 6 * mm, h - 9.5 * mm, "国家税务总局\n电子发票监制章")

    # Top right: 20-digit 发票号码 + 开票日期 (NO 发票代码!)
    rx = 136 * mm
    c.setFont(FONT_NAME, 8.5)
    c.setFillColor(brown)
    c.drawString(rx, h - 13 * mm, "发票号码：")
    c.drawString(rx, h - 20 * mm, "开票日期：")
    c.setFillColor(ink)
    c.drawString(rx + 18 * mm, h - 13 * mm, spec["invoiceNumber"])
    c.drawString(rx + 18 * mm, h - 20 * mm, _format_cn_date(spec["issueDate"]))

    # Main box
    bx, by, bw, bh = 10 * mm, 18 * mm, 190 * mm, 92 * mm
    c.setStrokeColor(brown)
    c.setLineWidth(1.0)
    c.rect(bx, by, bw, bh, stroke=1, fill=0)

    top_y = by + bh
    party_h = 22 * mm
    items_h = 44 * mm
    total_h = 10 * mm
    remark_h = 16 * mm

    y_after_party = top_y - party_h
    y_after_items = y_after_party - items_h
    y_after_total = y_after_items - total_h

    c.setLineWidth(0.7)
    c.line(bx, y_after_party, bx + bw, y_after_party)
    c.line(bx, y_after_items, bx + bw, y_after_items)
    c.line(bx, y_after_total, bx + bw, y_after_total)

    # Side-by-side Buyer (left half) and Seller (right half)
    half_x = bx + bw / 2
    c.line(bx + 8 * mm, y_after_party, bx + 8 * mm, top_y)
    c.line(half_x, y_after_party, half_x, top_y)
    c.line(half_x + 8 * mm, y_after_party, half_x + 8 * mm, top_y)

    c.setFillColor(brown)
    c.setFont(FONT_NAME, 7.5)
    for i, ch in enumerate("购买方信息"):
        c.drawCentredString(bx + 4 * mm, top_y - (4 + i * 3.8) * mm, ch)
    for i, ch in enumerate("销售方信息"):
        c.drawCentredString(half_x + 4 * mm, top_y - (4 + i * 3.8) * mm, ch)

    c.setFont(FONT_NAME, 8)
    # Left = Buyer
    c.drawString(bx + 10 * mm, top_y - 7 * mm, "名称：")
    c.drawString(bx + 10 * mm, top_y - 16 * mm, "统一社会信用代码/纳税人识别号：")
    c.setFillColor(ink)
    c.drawString(bx + 21 * mm, top_y - 7 * mm, spec["buyerName"])
    c.drawString(bx + 56 * mm, top_y - 16 * mm, spec["buyerTaxId"])

    # Right = Seller
    c.setFillColor(brown)
    c.drawString(half_x + 10 * mm, top_y - 7 * mm, "名称：")
    c.drawString(half_x + 10 * mm, top_y - 16 * mm, "统一社会信用代码/纳税人识别号：")
    c.setFillColor(ink)
    seller_name = spec["sellerName"]
    if len(seller_name) > 20:
        c.setFont(FONT_NAME, 7.2)
    c.drawString(half_x + 21 * mm, top_y - 7 * mm, seller_name)
    c.setFont(FONT_NAME, 8)
    c.drawString(half_x + 56 * mm, top_y - 16 * mm, spec["sellerTaxId"])

    # Items table
    cols = [
        ("项目名称", 56 * mm),
        ("规格型号", 22 * mm),
        ("单位", 12 * mm),
        ("数量", 14 * mm),
        ("单价", 22 * mm),
        ("金额", 24 * mm),
        ("税率/征收率", 16 * mm),
        ("税额", 24 * mm),
    ]
    cx = bx
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 7.5)
    for col_title, col_w in cols:
        c.drawCentredString(cx + col_w / 2, y_after_party - 5 * mm, col_title)
        cx += col_w

    c.setFillColor(ink)
    c.setFont(FONT_NAME, 7.8)
    row_y = y_after_party - 12 * mm
    for item in spec["items"]:
        x0 = bx
        c.drawString(x0 + 2 * mm, row_y, item["name"])
        x0 += cols[0][1]
        c.drawCentredString(x0 + cols[1][1] / 2, row_y, item.get("spec", ""))
        x0 += cols[1][1]
        c.drawCentredString(x0 + cols[2][1] / 2, row_y, item.get("unit", ""))
        x0 += cols[2][1]
        c.drawRightString(x0 + cols[3][1] - 1.5 * mm, row_y, str(item.get("qty", "")))
        x0 += cols[3][1]
        c.drawRightString(x0 + cols[4][1] - 1.5 * mm, row_y, str(item.get("price", "")))
        x0 += cols[4][1]
        c.drawRightString(x0 + cols[5][1] - 1.5 * mm, row_y, f"{item['amount']:.2f}")
        x0 += cols[5][1]
        c.drawCentredString(x0 + cols[6][1] / 2, row_y, item["taxRate"])
        x0 += cols[6][1]
        c.drawRightString(x0 + cols[7][1] - 1.5 * mm, row_y, f"{item['taxAmount']:.2f}")
        row_y -= 6.5 * mm

    # 合 计 row
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8.2)
    c.drawCentredString(bx + 20 * mm, y_after_items + 3 * mm, "合  计")
    c.setFillColor(ink)
    amt_col_right = bx + sum(w_ for _, w_ in cols[:6]) - 1.5 * mm
    tax_col_right = bx + bw - 1.5 * mm
    c.drawRightString(amt_col_right, y_after_items + 3 * mm, f"￥{spec['amountExclTax']:.2f}")
    c.drawRightString(tax_col_right, y_after_items + 3 * mm, f"￥{spec['taxAmount']:.2f}")

    # 价税合计 row
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8.2)
    c.drawString(bx + 3 * mm, y_after_total + 3.5 * mm, "价税合计（大写）")
    c.line(bx + 46 * mm, y_after_total, bx + 46 * mm, y_after_items)
    _draw_circle_x(c, bx + 53 * mm, y_after_total + 4.8 * mm)
    c.setFillColor(ink)
    c.setFont(FONT_NAME, 9)
    c.drawString(bx + 57 * mm, y_after_total + 3.5 * mm, spec["totalUpper"])
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8.2)
    c.drawString(bx + 130 * mm, y_after_total + 3.5 * mm, "（小写）")
    c.setFillColor(ink)
    c.setFont(FONT_NAME, 9.5)
    c.drawString(bx + 146 * mm, y_after_total + 3.5 * mm, f"￥{spec['totalAmount']:.2f}")

    # Remark box
    c.line(bx + 8 * mm, by, bx + 8 * mm, y_after_total)
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8)
    for i, ch in enumerate("备注"):
        c.drawCentredString(bx + 4 * mm, y_after_total - (5.5 + i * 5.5) * mm, ch)
    c.setFillColor(ink)
    c.setFont(FONT_NAME, 8)
    c.drawString(bx + 12 * mm, y_after_total - 8 * mm, spec["remark"])

    # Footer
    c.setFillColor(brown)
    c.setFont(FONT_NAME, 8.2)
    c.drawString(bx + 4 * mm, 11 * mm, f"开票人：{spec['issuer']}")

    c.showPage()
    c.save()


def generate_shudian_xml(spec: dict[str, Any], out_path: Path) -> None:
    """Official State Taxation Administration 数电发票 <EInvoice> XML."""
    items_xml = []
    for idx, item in enumerate(spec["items"], start=1):
        rate_float = (
            str(float(item["taxRate"].replace("%", "")) / 100.0)
            if item["taxRate"].endswith("%")
            else "0"
        )
        items_xml.append(
            f"""    <IssuItemInformation>
      <ItemName>{item['name']}</ItemName>
      <SpecMod>{item.get('spec', '')}</SpecMod>
      <MeaUnits>{item.get('unit', '')}</MeaUnits>
      <Quantity>{item.get('qty', '1')}</Quantity>
      <UnPrice>{item.get('price', '')}</UnPrice>
      <Amount>{item['amount']:.2f}</Amount>
      <TaxRate>{rate_float}</TaxRate>
      <ComTaxAm>{item['taxAmount']:.2f}</ComTaxAm>
      <TotaltaxIncludedAmount>{item['amount'] + item['taxAmount']:.2f}</TotaltaxIncludedAmount>
    </IssuItemInformation>"""
        )

    xml_text = f"""<?xml version="1.0" encoding="UTF-8"?>
<EInvoice>
  <Header>
    <EIid>{spec['invoiceNumber']}</EIid>
    <EInvoiceTag>SWEI1100</EInvoiceTag>
    <Version>0.2</Version>
    <InherentLabel>
      <InIssuType>
        <LabelCode>Y</LabelCode>
        <LabelName>数字化电子发票</LabelName>
      </InIssuType>
      <EInvoiceType>
        <LabelCode>01</LabelCode>
        <LabelName>{spec['invoiceType']}</LabelName>
      </EInvoiceType>
      <GeneralOrSpecialVAT>
        <LabelCode>01</LabelCode>
        <LabelName>{spec['invoiceType']}</LabelName>
      </GeneralOrSpecialVAT>
    </InherentLabel>
  </Header>
  <EInvoiceData>
    <SellerInformation>
      <SellerIdNum>{spec['sellerTaxId']}</SellerIdNum>
      <SellerName>{spec['sellerName']}</SellerName>
      <SellerAddr>北京市北京经济技术开发区科创十一街18号</SellerAddr>
    </SellerInformation>
    <BuyerInformation>
      <BuyerIdNum>{spec['buyerTaxId']}</BuyerIdNum>
      <BuyerName>{spec['buyerName']}</BuyerName>
    </BuyerInformation>
    <BasicInformation>
      <TotalAmWithoutTax>{spec['amountExclTax']:.2f}</TotalAmWithoutTax>
      <TotalTaxAm>{spec['taxAmount']:.2f}</TotalTaxAm>
      <TotalTax-includedAmount>{spec['totalAmount']:.2f}</TotalTax-includedAmount>
      <TotalTax-includedAmountInChinese>{spec['totalUpper']}</TotalTax-includedAmountInChinese>
      <Drawer>{spec['issuer']}</Drawer>
      <RequestTime>{spec['issueDate']} 14:28:16</RequestTime>
    </BasicInformation>
{chr(10).join(items_xml)}
    <AdditionalInformation>
      <Remark>{spec['remark']}</Remark>
    </AdditionalInformation>
  </EInvoiceData>
  <TaxSupervisionInfo>
    <InvoiceNumber>{spec['invoiceNumber']}</InvoiceNumber>
    <IssueTime>{spec['issueDate']}</IssueTime>
    <TaxBureauCode>11100000000</TaxBureauCode>
    <TaxBureauName>国家税务总局北京市税务局</TaxBureauName>
  </TaxSupervisionInfo>
</EInvoice>
"""
    out_path.write_text(xml_text, encoding="utf-8")


def generate_ofd(spec: dict[str, Any], out_path: Path, include_attachment: bool = True) -> None:
    """Real ZIP-based Chinese OFD invoice archive."""
    cn_date = _format_cn_date(spec["issueDate"])
    ofd_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" DocType="OFD" Version="1.0">
  <ofd:DocBody>
    <ofd:DocInfo>
      <ofd:DocID>{spec['invoiceNumber']}</ofd:DocID>
      <ofd:Title>{spec['invoiceType']}</ofd:Title>
      <ofd:Creator>国家税务总局电子发票服务平台</ofd:Creator>
      <ofd:CreationDate>{spec['issueDate']}</ofd:CreationDate>
      <ofd:CustomDatas>
        <ofd:CustomData Name="发票类型">{spec['invoiceType']}</ofd:CustomData>
        <ofd:CustomData Name="发票代码">{spec['invoiceCode']}</ofd:CustomData>
        <ofd:CustomData Name="发票号码">{spec['invoiceNumber']}</ofd:CustomData>
        <ofd:CustomData Name="开票日期">{cn_date}</ofd:CustomData>
      </ofd:CustomDatas>
    </ofd:DocInfo>
    <ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot>
  </ofd:DocBody>
</ofd:OFD>
"""
    if not include_attachment:
        # Strip CustomDatas too so Tier 3 visual Content.xml parsing is genuinely exercised!
        ofd_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" DocType="OFD" Version="1.0">
  <ofd:DocBody>
    <ofd:DocInfo>
      <ofd:DocID>OFD-{spec['invoiceNumber']}</ofd:DocID>
      <ofd:Creator>OFD Layout Producer</ofd:Creator>
    </ofd:DocInfo>
    <ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot>
  </ofd:DocBody>
</ofd:OFD>
"""

    doc_xml = """<?xml version="1.0" encoding="UTF-8"?>
<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">
  <ofd:CommonData>
    <ofd:PageArea><ofd:PhysicalBox>0 0 210 140</ofd:PhysicalBox></ofd:PageArea>
  </ofd:CommonData>
  <ofd:Pages>
    <ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/>
  </ofd:Pages>
  <ofd:Attachments>Attachments.xml</ofd:Attachments>
</ofd:Document>
"""

    attachments_xml = """<?xml version="1.0" encoding="UTF-8"?>
<ofd:Attachments xmlns:ofd="http://www.ofdspec.org/2016">
  <ofd:Attachment ID="1" Name="original_invoice" Format="xml">
    <ofd:FileLoc>Attachs/original_invoice.xml</ofd:FileLoc>
  </ofd:Attachment>
</ofd:Attachments>
"""

    goods_nodes = []
    for item in spec["items"]:
        goods_nodes.append(
            f"""    <fp:GoodsInfo>
      <fp:Item>{item['name']}</fp:Item>
      <fp:Specification>{item.get('spec', '')}</fp:Specification>
      <fp:MeasurementDimension>{item.get('unit', '')}</fp:MeasurementDimension>
      <fp:Quantity>{item.get('qty', '1')}</fp:Quantity>
      <fp:Price>{item.get('price', '')}</fp:Price>
      <fp:Amount>{item['amount']:.2f}</fp:Amount>
      <fp:TaxScheme>{item['taxRate']}</fp:TaxScheme>
      <fp:TaxAmount>{item['taxAmount']:.2f}</fp:TaxAmount>
    </fp:GoodsInfo>"""
        )

    original_invoice_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<fp:eInvoice xmlns:fp="http://www.chinatax.gov.cn/eInvoice">
  <fp:DocID>{spec['invoiceNumber']}</fp:DocID>
  <fp:InvoiceTypeName>{spec['invoiceType']}</fp:InvoiceTypeName>
  <fp:InvoiceCode>{spec['invoiceCode']}</fp:InvoiceCode>
  <fp:InvoiceNo>{spec['invoiceNumber']}</fp:InvoiceNo>
  <fp:IssueDate>{cn_date}</fp:IssueDate>
  <fp:Buyer>
    <fp:BuyerName>{spec['buyerName']}</fp:BuyerName>
    <fp:BuyerTaxID>{spec['buyerTaxId']}</fp:BuyerTaxID>
  </fp:Buyer>
  <fp:TaxInclusiveTotalAmount>{spec['totalAmount']:.2f}</fp:TaxInclusiveTotalAmount>
  <fp:Note>{spec['remark']}</fp:Note>
  <fp:InvoiceClerk>{spec['issuer']}</fp:InvoiceClerk>
  <fp:Seller>
    <fp:SellerName>{spec['sellerName']}</fp:SellerName>
    <fp:SellerTaxID>{spec['sellerTaxId']}</fp:SellerTaxID>
  </fp:Seller>
  <fp:TaxExclusiveTotalAmount>{spec['amountExclTax']:.2f}</fp:TaxExclusiveTotalAmount>
  <fp:TaxTotalAmount>{spec['taxAmount']:.2f}</fp:TaxTotalAmount>
  <fp:GoodsInfos>
{chr(10).join(goods_nodes)}
  </fp:GoodsInfos>
</fp:eInvoice>
"""

    # Realistic OFD Page Content.xml using <ofd:TextObject Boundary="x y w h">
    item0 = spec["items"][0]
    text_objects = [
        (65, 10, 80, 10, spec["invoiceType"]),
        (140, 10, 22, 5, "发票号码："),
        (162, 10, 42, 5, spec["invoiceNumber"]),
        (140, 17, 22, 5, "开票日期："),
        (162, 17, 40, 5, cn_date),
        (12, 30, 16, 5, "购买方信息"),
        (22, 32, 14, 5, "名称："),
        (36, 32, 62, 5, spec["buyerName"]),
        (22, 40, 42, 5, "统一社会信用代码/纳税人识别号："),
        (64, 40, 38, 5, spec["buyerTaxId"]),
        (108, 30, 16, 5, "销售方信息"),
        (118, 32, 14, 5, "名称："),
        (132, 32, 68, 5, spec["sellerName"]),
        (118, 40, 42, 5, "统一社会信用代码/纳税人识别号："),
        (160, 40, 42, 5, spec["sellerTaxId"]),
        (15, 56, 48, 5, "项目名称"),
        (132, 56, 20, 5, "金额"),
        (155, 56, 18, 5, "税率/征收率"),
        (178, 56, 20, 5, "税额"),
        (15, 65, 65, 5, item0["name"]),
        (132, 65, 22, 5, f"{item0['amount']:.2f}"),
        (158, 65, 14, 5, item0["taxRate"]),
        (178, 65, 22, 5, f"{item0['taxAmount']:.2f}"),
        (18, 86, 24, 5, "合 计"),
        (132, 86, 24, 5, f"¥{spec['amountExclTax']:.2f}"),
        (178, 86, 24, 5, f"¥{spec['taxAmount']:.2f}"),
        (14, 96, 35, 5, "价税合计（大写）"),
        (56, 96, 55, 5, f"⊗ {spec['totalUpper']}"),
        (135, 96, 18, 5, "（小写）"),
        (154, 96, 32, 5, f"¥{spec['totalAmount']:.2f}"),
        (14, 110, 14, 5, "备注"),
        (30, 110, 150, 5, spec["remark"]),
        (14, 128, 40, 5, f"开票人：{spec['issuer']}"),
    ]
    if spec["invoiceCode"]:
        text_objects.insert(1, (140, 5, 22, 5, "发票代码："))
        text_objects.insert(2, (162, 5, 42, 5, spec["invoiceCode"]))

    obj_xml = []
    for idx, (x, y, w_, h_, txt) in enumerate(text_objects, start=10):
        obj_xml.append(
            f'      <ofd:TextObject ID="{idx}" Boundary="{x} {y} {w_} {h_}" Font="1" Size="3.2">\n'
            f'        <ofd:TextCode X="0" Y="3">{txt}</ofd:TextCode>\n'
            f"      </ofd:TextObject>"
        )

    content_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">
  <ofd:Content>
    <ofd:Layer ID="1">
{chr(10).join(obj_xml)}
    </ofd:Layer>
  </ofd:Content>
</ofd:Page>
"""

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("OFD.xml", ofd_xml)
        zf.writestr("Doc_0/Document.xml", doc_xml)
        zf.writestr("Doc_0/Pages/Page_0/Content.xml", content_xml)
        if include_attachment:
            zf.writestr("Doc_0/Attachments.xml", attachments_xml)
            zf.writestr("Doc_0/Attachs/original_invoice.xml", original_invoice_xml)


def generate_all_fixtures(out_dir: Path) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    generated: list[Path] = []
    for spec in FIXTURE_SPECS:
        dest = out_dir / spec["filename"]
        kind = spec["kind"]
        if kind == "vat_pdf":
            generate_vat_pdf(spec, dest)
        elif kind == "shudian_pdf":
            generate_shudian_pdf(spec, dest)
        elif kind == "shudian_xml":
            generate_shudian_xml(spec, dest)
        elif kind == "ofd_with_attach":
            generate_ofd(spec, dest, include_attachment=True)
        elif kind == "ofd_content_only":
            generate_ofd(spec, dest, include_attachment=False)
        else:
            raise ValueError(f"Unknown fixture kind: {kind}")
        generated.append(dest)

    # Write expected ground truth JSON for both Python & JS test suites
    expected_path = out_dir / "expected_ground_truth.json"
    expected_path.write_text(
        json.dumps(FIXTURE_SPECS, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return generated


if __name__ == "__main__":
    base = Path(__file__).resolve().parent.parent
    files = generate_all_fixtures(base / "fixtures")
    print(f"Generated {len(files)} synthetic Chinese invoice fixtures in {base / 'fixtures'}:")
    for f in files:
        print(f"  - {f.name} ({f.stat().st_size:,} bytes)")
