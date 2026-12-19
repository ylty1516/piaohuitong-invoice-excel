/**
 * 票汇通 (PiaoHuiTong) — Pure-JS Styled Reimbursement Excel (.xlsx) Generator
 *
 * Uses JSZip directly to generate standards-compliant OpenXML (.xlsx) workbooks:
 * - Zero heavy 1.5MB spreadsheet bloat (< 12KB!)
 * - 3 polished sheets: 报销明细汇总, 费用分类汇总, 重复发票核查
 * - Executive Navy header styling, zebra stripes, red duplicate warning highlight
 * - Currency number formats (¥#,##0.00), percentage formats (0.0%), text format (@) for tax IDs & 20-digit invoice numbers
 * - Real Excel formulas (=SUM, =SUMIF, =IF) WITH pre-computed cached <v> values so Excel, WPS, QuickLook & openpyxl all read exact sums
 * - CJK-aware column widths, frozen header rows, autoFilter, A4 landscape fit-to-1-page-wide print layout
 *
 * License: MIT
 */
(function (root, factory) {
  var api = factory(root);
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.PHTExcel = api;
  }
})(typeof globalThis !== "undefined" ? globalThis : (typeof window !== "undefined" ? window : this), function (root) {
  "use strict";

  function xmlEsc(v) {
    return String(v === null || v === undefined ? "" : v)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function colLetter(n) {
    var s = "";
    while (n > 0) {
      var m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function cjkWidth(str) {
    var s = String(str || "");
    var w = 0;
    for (var i = 0; i < s.length; i++) {
      var code = s.charCodeAt(i);
      w += code > 0x2e7f ? 2 : 1;
    }
    return w;
  }

  function cellStr(ref, text, styleIdx) {
    return (
      '<c r="' +
      ref +
      '" s="' +
      styleIdx +
      '" t="inlineStr"><is><t xml:space="preserve">' +
      xmlEsc(text) +
      "</t></is></c>"
    );
  }

  function cellNum(ref, num, styleIdx) {
    var val = Number.isFinite(Number(num)) ? Number(num) : 0;
    return '<c r="' + ref + '" s="' + styleIdx + '"><v>' + val + "</v></c>";
  }

  function cellFormula(ref, formula, cachedVal, styleIdx) {
    var val = Number.isFinite(Number(cachedVal)) ? Number(cachedVal) : 0;
    return (
      '<c r="' +
      ref +
      '" s="' +
      styleIdx +
      '"><f>' +
      xmlEsc(formula) +
      "</f><v>" +
      val +
      "</v></c>"
    );
  }

  function formatNow() {
    var d = new Date();
    var pad = function (n) {
      return String(n).padStart(2, "0");
    };
    return (
      d.getFullYear() +
      "-" +
      pad(d.getMonth() + 1) +
      "-" +
      pad(d.getDate()) +
      " " +
      pad(d.getHours()) +
      ":" +
      pad(d.getMinutes())
    );
  }

  function formatMoneyLabel(n) {
    return (Number(n) || 0).toLocaleString("zh-CN", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    });
  }

  /*
   * Style Indices (cellXfs in xl/styles.xml):
   *  0: Default body left
   *  1: Title banner (Navy bg, white bold 14pt, center)
   *  2: Subtitle KPI bar (Light blue bg, navy 9.5pt, left)
   *  3: Table Header (Navy bg, white bold 10pt, center, wrap, thin border)
   *  4: Body left (normal, thin border)
   *  5: Body center (normal, thin border)
   *  6: Body text-@ center (for tax IDs & invoice numbers, thin border)
   *  7: Body currency right (¥#,##0.00, thin border)
   *  8: Zebra left
   *  9: Zebra center
   * 10: Zebra text-@ center
   * 11: Zebra currency right
   * 12: Duplicate alert left (Red fill #FEE2E2, bold crimson #B91C1C)
   * 13: Duplicate alert center
   * 14: Duplicate alert text-@ center
   * 15: Duplicate alert currency right
   * 16: Total row label right (Gray fill #E2E8F0, bold, medium top/bottom navy border)
   * 17: Total row currency right
   * 18: Total row left
   * 19: Net valid total label right (Green fill #DCFCE7, bold dark green #166534)
   * 20: Net valid total currency right
   * 21: Net valid total center (integer / text)
   * 22: Net valid total percent (0.0%)
   * 23: Body percent right (0.0%)
   * 24: Zebra percent right (0.0%)
   * 25: OK green banner center (#ECFDF5, bold green)
   */
  function buildStylesXml() {
    return [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      '<numFmts count="2">',
      '  <numFmt numFmtId="164" formatCode="&quot;¥&quot;#,##0.00"/>',
      '  <numFmt numFmtId="165" formatCode="0.0%"/>',
      "</numFmts>",
      '<fonts count="7">',
      '  <font><sz val="9.5"/><color rgb="FF0F172A"/><name val="Microsoft YaHei"/></font>',
      '  <font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Microsoft YaHei"/></font>',
      '  <font><sz val="9.5"/><color rgb="FF1E3A5F"/><name val="Microsoft YaHei"/></font>',
      '  <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Microsoft YaHei"/></font>',
      '  <font><b/><sz val="9.5"/><color rgb="FFB91C1C"/><name val="Microsoft YaHei"/></font>',
      '  <font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Microsoft YaHei"/></font>',
      '  <font><b/><sz val="10.5"/><color rgb="FF166534"/><name val="Microsoft YaHei"/></font>',
      "</fonts>",
      '<fills count="9">',
      '  <fill><patternFill patternType="none"/></fill>',
      '  <fill><patternFill patternType="gray125"/></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/><bgColor indexed="64"/></patternFill></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FFEBF2FA"/><bgColor indexed="64"/></patternFill></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/><bgColor indexed="64"/></patternFill></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>',
      '  <fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/><bgColor indexed="64"/></patternFill></fill>',
      "</fills>",
      '<borders count="3">',
      "  <border><left/><right/><top/><bottom/><diagonal/></border>",
      '  <border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>',
      '  <border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="medium"><color rgb="FF1E3A5F"/></top><bottom style="medium"><color rgb="FF1E3A5F"/></bottom><diagonal/></border>',
      "</borders>",
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
      '<cellXfs count="26">',
      '  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
      '  <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>',
      '  <xf numFmtId="0" fontId="3" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>',
      '  <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '  <xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '  <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '  <xf numFmtId="49" fontId="0" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '  <xf numFmtId="164" fontId="0" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '  <xf numFmtId="49" fontId="4" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '  <xf numFmtId="164" fontId="4" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="5" fillId="6" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="164" fontId="5" fillId="6" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="5" fillId="6" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="6" fillId="7" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="164" fontId="6" fillId="7" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="6" fillId="7" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '  <xf numFmtId="165" fontId="6" fillId="7" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="165" fontId="0" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
      '  <xf numFmtId="0" fontId="6" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      "</cellXfs>",
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>',
      "</styleSheet>"
    ].join("\n");
  }

  function buildSheet1Xml(records, summary) {
    var headers = [
      "序号", "查重状态", "发票类型", "费用分类", "开票日期", "发票代码", "发票号码",
      "销售方名称", "销售方税号", "购买方名称", "购买方税号", "项目/货物名称",
      "金额(不含税)", "税率", "税额", "价税合计", "备注", "源文件名称"
    ];
    var colCount = headers.length;
    var lastCol = colLetter(colCount);
    var minWidths = [7, 18, 20, 12, 13, 15, 23, 26, 21, 22, 21, 28, 15, 9, 13, 15, 26, 26];
    var widths = minWidths.slice();

    var rowsXml = [];
    // Row 1: Title
    rowsXml.push(
      '<row r="1" ht="30" customHeight="1">' +
        cellStr("A1", "电子发票报销汇总明细表（票汇通 · 100% 本地离线生成）", 1) +
        "</row>"
    );
    // Row 2: Meta KPI
    var metaText =
      "生成时间：" +
      formatNow() +
      "    |    共识别：" +
      summary.totalCount +
      " 张    |    有效报销：" +
      summary.validCount +
      " 张    |    重复预警：" +
      summary.duplicateCount +
      " 张    |    有效报销总额：¥" +
      formatMoneyLabel(summary.netTotal);
    rowsXml.push('<row r="2" ht="22" customHeight="1">' + cellStr("A2", metaText, 2) + "</row>");

    // Row 3: Header
    var hdrCells = [];
    for (var h = 0; h < colCount; h++) {
      hdrCells.push(cellStr(colLetter(h + 1) + "3", headers[h], 3));
    }
    rowsXml.push('<row r="3" ht="26" customHeight="1">' + hdrCells.join("") + "</row>");

    // Data rows starting at row 4
    var startRow = 4;
    for (var i = 0; i < records.length; i++) {
      var rec = records[i];
      var r = startRow + i;
      var isDup = Boolean(rec.isDuplicate);
      var isZebra = !isDup && i % 2 === 1;
      var sLeft = isDup ? 12 : isZebra ? 8 : 4;
      var sCenter = isDup ? 13 : isZebra ? 9 : 5;
      var sText = isDup ? 14 : isZebra ? 10 : 6;
      var sCurr = isDup ? 15 : isZebra ? 11 : 7;

      var vals = [
        i + 1,
        rec.duplicateStatus || "正常",
        rec.invoiceType || "",
        rec.category || "其他费用",
        rec.issueDate || "",
        rec.invoiceCode || "",
        rec.invoiceNumber || "",
        rec.sellerName || "",
        rec.sellerTaxId || "",
        rec.buyerName || "",
        rec.buyerTaxId || "",
        rec.itemName || "",
        Number(rec.amountExclTax) || 0,
        rec.taxRate || "",
        Number(rec.taxAmount) || 0,
        Number(rec.totalAmount) || 0,
        rec.remark || "",
        rec.sourceFile || ""
      ];

      var cells = [];
      for (var c = 0; c < colCount; c++) {
        var ref = colLetter(c + 1) + r;
        var val = vals[c];
        widths[c] = Math.max(widths[c], Math.min(cjkWidth(String(val)) + 3, 44));
        if (c === 0) {
          cells.push(cellNum(ref, val, sCenter));
        } else if (c === 12 || c === 14 || c === 15) {
          cells.push(cellNum(ref, val, sCurr));
        } else if (c === 5 || c === 6 || c === 8 || c === 10) {
          cells.push(cellStr(ref, val, sText));
        } else if (c === 1 || c === 3 || c === 4 || c === 13) {
          cells.push(cellStr(ref, val, sCenter));
        } else {
          cells.push(cellStr(ref, val, sLeft));
        }
      }
      rowsXml.push('<row r="' + r + '" ht="22" customHeight="1">' + cells.join("") + "</row>");
    }

    var endRow = records.length > 0 ? startRow + records.length - 1 : startRow;
    var totRow = records.length > 0 ? endRow + 1 : startRow;
    var netRow = totRow + 1;

    // Total row (All files)
    var totCells = [cellStr("A" + totRow, "合计（全部文件）", 16)];
    for (var tc = 2; tc <= 12; tc++) totCells.push('<c r="' + colLetter(tc) + totRow + '" s="16"/>');
    if (records.length > 0) {
      totCells.push(cellFormula("M" + totRow, "SUM(M" + startRow + ":M" + endRow + ")", summary.grossExcl, 17));
      totCells.push('<c r="N' + totRow + '" s="16"/>');
      totCells.push(cellFormula("O" + totRow, "SUM(O" + startRow + ":O" + endRow + ")", summary.grossTax, 17));
      totCells.push(cellFormula("P" + totRow, "SUM(P" + startRow + ":P" + endRow + ")", summary.grossTotal, 17));
    } else {
      totCells.push(cellNum("M" + totRow, 0, 17));
      totCells.push('<c r="N' + totRow + '" s="16"/>');
      totCells.push(cellNum("O" + totRow, 0, 17));
      totCells.push(cellNum("P" + totRow, 0, 17));
    }
    totCells.push(cellStr("Q" + totRow, "共 " + summary.totalCount + " 张", 18));
    totCells.push('<c r="R' + totRow + '" s="18"/>');
    rowsXml.push('<row r="' + totRow + '" ht="24" customHeight="1">' + totCells.join("") + "</row>");

    // Net Unique Reimbursement row (SUMIF excluding duplicates)
    var netCells = [cellStr("A" + netRow, "有效报销合计（已自动剔除重复发票）", 19)];
    for (var nc = 2; nc <= 12; nc++) netCells.push('<c r="' + colLetter(nc) + netRow + '" s="19"/>');
    if (records.length > 0) {
      netCells.push(
        cellFormula(
          "M" + netRow,
          'SUMIF($B$' + startRow + ":$B$" + endRow + ',"正常",M' + startRow + ":M" + endRow + ")",
          summary.netExcl,
          20
        )
      );
      netCells.push('<c r="N' + netRow + '" s="19"/>');
      netCells.push(
        cellFormula(
          "O" + netRow,
          'SUMIF($B$' + startRow + ":$B$" + endRow + ',"正常",O' + startRow + ":O" + endRow + ")",
          summary.netTax,
          20
        )
      );
      netCells.push(
        cellFormula(
          "P" + netRow,
          'SUMIF($B$' + startRow + ":$B$" + endRow + ',"正常",P' + startRow + ":P" + endRow + ")",
          summary.netTotal,
          20
        )
      );
    } else {
      netCells.push(cellNum("M" + netRow, 0, 20));
      netCells.push('<c r="N' + netRow + '" s="19"/>');
      netCells.push(cellNum("O" + netRow, 0, 20));
      netCells.push(cellNum("P" + netRow, 0, 20));
    }
    netCells.push(
      cellStr("Q" + netRow, "有效 " + summary.validCount + " 张 / 剔除重复 " + summary.duplicateCount + " 张", 19)
    );
    netCells.push('<c r="R' + netRow + '" s="19"/>');
    rowsXml.push('<row r="' + netRow + '" ht="25" customHeight="1">' + netCells.join("") + "</row>");

    var colsXml = widths
      .map(function (w, idx) {
        return '<col min="' + (idx + 1) + '" max="' + (idx + 1) + '" width="' + w + '" customWidth="1"/>';
      })
      .join("");

    var merges = [
      "A1:" + lastCol + "1",
      "A2:" + lastCol + "2",
      "A" + totRow + ":L" + totRow,
      "A" + netRow + ":L" + netRow
    ];

    return [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      '  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>',
      '  <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>',
      '  <sheetFormatPr defaultRowHeight="20"/>',
      "  <cols>" + colsXml + "</cols>",
      "  <sheetData>" + rowsXml.join("") + "</sheetData>",
      '  <autoFilter ref="A3:' + lastCol + Math.max(endRow, 3) + '"/>',
      '  <mergeCells count="' + merges.length + '">' + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join("") + "</mergeCells>",
      '  <pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>',
      "</worksheet>"
    ].join("\n");
  }

  function buildSheet2Xml(summary) {
    var rowsXml = [];
    rowsXml.push(
      '<row r="1" ht="28" customHeight="1">' +
        cellStr("A1", "按费用类别汇总统计（已自动剔除重复发票）", 1) +
        "</row>"
    );
    var hdrs = ["费用分类", "有效发票张数", "金额合计(不含税)", "税额合计", "价税合计", "金额占比"];
    rowsXml.push(
      '<row r="2" ht="24" customHeight="1">' +
        hdrs
          .map(function (h, i) {
            return cellStr(colLetter(i + 1) + "2", h, 3);
          })
          .join("") +
        "</row>"
    );

    var cats = summary.categories || [];
    var cStart = 3;
    var cEnd = cats.length > 0 ? cStart + cats.length - 1 : cStart;
    var cTot = cats.length > 0 ? cEnd + 1 : cStart;

    for (var i = 0; i < cats.length; i++) {
      var cat = cats[i];
      var r = cStart + i;
      var z = i % 2 === 1;
      var ratio = summary.netTotal > 0 ? cat.totalAmount / summary.netTotal : 0;
      rowsXml.push(
        '<row r="' +
          r +
          '" ht="22" customHeight="1">' +
          cellStr("A" + r, cat.category, z ? 8 : 4) +
          cellNum("B" + r, cat.count, z ? 9 : 5) +
          cellNum("C" + r, cat.amountExclTax, z ? 11 : 7) +
          cellNum("D" + r, cat.taxAmount, z ? 11 : 7) +
          cellNum("E" + r, cat.totalAmount, z ? 11 : 7) +
          cellFormula("F" + r, "IF(E" + cTot + ">0,E" + r + "/E" + cTot + ",0)", ratio, z ? 24 : 23) +
          "</row>"
      );
    }

    if (cats.length > 0) {
      rowsXml.push(
        '<row r="' +
          cTot +
          '" ht="24" customHeight="1">' +
          cellStr("A" + cTot, "总计", 19) +
          cellFormula("B" + cTot, "SUM(B" + cStart + ":B" + cEnd + ")", summary.validCount, 21) +
          cellFormula("C" + cTot, "SUM(C" + cStart + ":C" + cEnd + ")", summary.netExcl, 20) +
          cellFormula("D" + cTot, "SUM(D" + cStart + ":D" + cEnd + ")", summary.netTax, 20) +
          cellFormula("E" + cTot, "SUM(E" + cStart + ":E" + cEnd + ")", summary.netTotal, 20) +
          cellNum("F" + cTot, 1, 22) +
          "</row>"
      );
    }

    return [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      '  <sheetViews><sheetView workbookViewId="0"/></sheetViews>',
      '  <cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="15" customWidth="1"/><col min="3" max="3" width="19" customWidth="1"/><col min="4" max="4" width="16" customWidth="1"/><col min="5" max="5" width="18" customWidth="1"/><col min="6" max="6" width="14" customWidth="1"/></cols>',
      "  <sheetData>" + rowsXml.join("") + "</sheetData>",
      '  <mergeCells count="1"><mergeCell ref="A1:F1"/></mergeCells>',
      "</worksheet>"
    ].join("\n");
  }

  function buildSheet3Xml(records) {
    var rowsXml = [];
    rowsXml.push(
      '<row r="1" ht="28" customHeight="1">' + cellStr("A1", "防重复报销智能核查报告", 1) + "</row>"
    );
    var hdrs = ["重复序号", "发票号码", "销售方名称", "价税合计", "重复文件名称", "首次出现文件", "建议操作"];
    rowsXml.push(
      '<row r="2" ht="24" customHeight="1">' +
        hdrs
          .map(function (h, i) {
            return cellStr(colLetter(i + 1) + "2", h, 3);
          })
          .join("") +
        "</row>"
    );

    var dups = records.filter(function (r) {
      return r.isDuplicate;
    });
    var merges = ["A1:G1"];

    if (dups.length === 0) {
      merges.push("A3:G3");
      rowsXml.push(
        '<row r="3" ht="28" customHeight="1">' +
          cellStr("A3", "核查通过：本次批次未发现重复发票号码，所有报销凭证唯一有效。", 25) +
          "</row>"
      );
    } else {
      for (var i = 0; i < dups.length; i++) {
        var d = dups[i];
        var r = 3 + i;
        var origFile =
          d.duplicateOf && records[d.duplicateOf - 1] ? records[d.duplicateOf - 1].sourceFile : "";
        rowsXml.push(
          '<row r="' +
            r +
            '" ht="22" customHeight="1">' +
            cellNum("A" + r, i + 1, 13) +
            cellStr("B" + r, d.invoiceNumber || "", 14) +
            cellStr("C" + r, d.sellerName || "", 12) +
            cellNum("D" + r, Number(d.totalAmount) || 0, 15) +
            cellStr("E" + r, d.sourceFile || "", 12) +
            cellStr("F" + r, origFile, 12) +
            cellStr("G" + r, "已从有效报销合计中剔除，请勿重复贴票", 12) +
            "</row>"
        );
      }
    }

    return [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      '  <sheetViews><sheetView workbookViewId="0"/></sheetViews>',
      '  <cols><col min="1" max="1" width="11" customWidth="1"/><col min="2" max="2" width="23" customWidth="1"/><col min="3" max="3" width="28" customWidth="1"/><col min="4" max="4" width="15" customWidth="1"/><col min="5" max="5" width="30" customWidth="1"/><col min="6" max="6" width="30" customWidth="1"/><col min="7" max="7" width="34" customWidth="1"/></cols>',
      "  <sheetData>" + rowsXml.join("") + "</sheetData>",
      '  <mergeCells count="' + merges.length + '">' + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join("") + "</mergeCells>",
      "</worksheet>"
    ].join("\n");
  }

  async function generateWorkbookUint8Array(records, deps) {
    var JSZipLib = (deps && deps.JSZip) || (root && root.JSZip);
    var Parser = (deps && deps.PHTParser) || (root && root.PHTParser);
    if (!JSZipLib) throw new Error("JSZip is required to export Excel");

    if (Parser) {
      Parser.detectDuplicates(records);
    }
    var summary = Parser
      ? Parser.summarizeRecords(records)
      : {
          totalCount: records.length,
          validCount: records.length,
          duplicateCount: 0,
          grossExcl: 0,
          grossTax: 0,
          grossTotal: 0,
          netExcl: 0,
          netTax: 0,
          netTotal: 0,
          categories: []
        };

    var zip = new JSZipLib();

    zip.file(
      "[Content_Types].xml",
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        "</Types>"
    );

    zip.file(
      "_rels/.rels",
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        "</Relationships>"
    );

    zip.file(
      "xl/workbook.xml",
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        "<sheets>" +
        '<sheet name="报销明细汇总" sheetId="1" r:id="rId1"/>' +
        '<sheet name="费用分类汇总" sheetId="2" r:id="rId2"/>' +
        '<sheet name="重复发票核查" sheetId="3" r:id="rId3"/>' +
        "</sheets>" +
        "</workbook>"
    );

    zip.file(
      "xl/_rels/workbook.xml.rels",
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>' +
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        "</Relationships>"
    );

    zip.file("xl/styles.xml", buildStylesXml());
    zip.file("xl/worksheets/sheet1.xml", buildSheet1Xml(records, summary));
    zip.file("xl/worksheets/sheet2.xml", buildSheet2Xml(summary));
    zip.file("xl/worksheets/sheet3.xml", buildSheet3Xml(records));

    return await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  }

  return {
    generateWorkbookUint8Array: generateWorkbookUint8Array
  };
});
