/**
 * 票汇通 (PiaoHuiTong) — Client-Side Batch Auto-Renamer (ZIP) & A4 Multi-Invoice PDF Imposition
 *
 * 100% local offline execution in browser or Node.js:
 * - Batch Standardized Renaming: e.g. {日期}_{销售方}_{价税合计}元_{发票号}.{ext} -> ZIP
 * - A4 2-up (Portrait) & 4-up (Landscape) PDF Imposition via pdf-lib
 *   - Vector-quality embedding for PDF invoices
 *   - Crisp Chinese canvas voucher fallback for OFD/XML invoices in browser (safe ASCII fallback in Node)
 *   - Dashed scissor cut-lines for effortless pasting onto reimbursement forms
 *
 * License: MIT
 */
(function (root, factory) {
  var api = factory(root);
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.PHTProTools = api;
  }
})(typeof globalThis !== "undefined" ? globalThis : (typeof window !== "undefined" ? window : this), function (root) {
  "use strict";

  var DEFAULT_TEMPLATE = "{日期}_{销售方}_{价税合计}元_{发票号}";

  function sanitizeFilename(name) {
    return String(name || "未命名发票")
      .replace(/[\\/:*?"<>|\r\n\t]+/g, "_")
      .replace(/^[\s.]+|[\s.]+$/g, "") || "未命名发票";
  }

  function getExt(filename, fallbackFormat) {
    var m = String(filename || "").match(/(\.[A-Za-z0-9]+)$/);
    if (m) return m[1].toLowerCase();
    return "." + String(fallbackFormat || "pdf").toLowerCase();
  }

  function buildStandardizedFilename(rec, template) {
    var tpl = template || DEFAULT_TEMPLATE;
    var ext = getExt(rec.sourceFile, rec.fileFormat);
    var sellerShort = (rec.sellerName || "未知销售方").slice(0, 24);
    var buyerShort = (rec.buyerName || "未知购买方").slice(0, 20);
    var itemShort = String(rec.itemName || "项目").replace(/\*[^*]+\*/g, "").slice(0, 18) || "项目";
    var map = {
      "{日期}": rec.issueDate || "无日期",
      "{销售方}": sellerShort,
      "{购买方}": buyerShort,
      "{项目}": itemShort,
      "{分类}": rec.category || "其他",
      "{价税合计}": (Number(rec.totalAmount) || 0).toFixed(2),
      "{不含税}": (Number(rec.amountExclTax) || 0).toFixed(2),
      "{税额}": (Number(rec.taxAmount) || 0).toFixed(2),
      "{发票号}": rec.invoiceNumber || "无号码",
      "{发票代码}": rec.invoiceCode || "数电"
    };
    var stem = tpl;
    var keys = Object.keys(map);
    for (var i = 0; i < keys.length; i++) {
      stem = stem.split(keys[i]).join(map[keys[i]]);
    }
    return sanitizeFilename(stem) + ext;
  }

  /**
   * Package renamed files into a downloadable ZIP Uint8Array.
   * items: Array<{ name: string, bytes: Uint8Array, record: InvoiceRecord }>
   */
  async function generateRenamedZip(items, options, deps) {
    var JSZipLib = (deps && deps.JSZip) || (root && root.JSZip);
    if (!JSZipLib) throw new Error("JSZip is required");

    var opts = options || {};
    var template = opts.template || DEFAULT_TEMPLATE;
    var excludeDuplicates = Boolean(opts.excludeDuplicates);
    var zip = new JSZipLib();
    var used = Object.create(null);
    var manifest = [];

    for (var i = 0; i < items.length; i++) {
      var item = items[i];
      if (excludeDuplicates && item.record && item.record.isDuplicate) continue;
      var target = buildStandardizedFilename(item.record, template);
      var key = target.toLowerCase();
      if (used[key]) {
        used[key] += 1;
        var dot = target.lastIndexOf(".");
        var stem = dot > 0 ? target.slice(0, dot) : target;
        var ext = dot > 0 ? target.slice(dot) : "";
        var suffix = item.record && item.record.isDuplicate ? "_重复" + used[key] : "_" + used[key];
        target = stem + suffix + ext;
      } else {
        used[key] = 1;
      }
      zip.file(target, item.bytes);
      manifest.push({ source: item.name, renamed: target });
    }

    var zipBytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    return { bytes: zipBytes, manifest: manifest };
  }

  /**
   * Browser-only high-DPI Canvas Chinese Voucher PNG renderer for OFD/XML invoices
   * so mixed batches print cleanly on A4 sheets with zero tofu glyphs!
   */
  function renderVoucherPngBytesInBrowser(rec, indexNum) {
    if (typeof document === "undefined") return null;
    var canvas = document.createElement("canvas");
    canvas.width = 1260;
    canvas.height = 840;
    var ctx = canvas.getContext("2d");
    if (!ctx) return null;

    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    ctx.strokeStyle = "#1E3A5F";
    ctx.lineWidth = 6;
    ctx.strokeRect(36, 36, canvas.width - 72, canvas.height - 72);

    ctx.fillStyle = "#1E3A5F";
    ctx.font = 'bold 42px "Microsoft YaHei", "PingFang SC", "SimHei", sans-serif';
    ctx.textAlign = "center";
    ctx.fillText((rec.invoiceType || "电子发票") + "（" + (rec.fileFormat || "电子") + "打印凭证）", canvas.width / 2, 118);

    ctx.textAlign = "left";
    ctx.fillStyle = "#334155";
    ctx.font = '26px "Microsoft YaHei", "PingFang SC", sans-serif';
    ctx.fillText(
      "#" + indexNum + "  发票号码：" + (rec.invoiceNumber || "-") + "   发票代码：" + (rec.invoiceCode || "数电") + "   开票日期：" + (rec.issueDate || "-"),
      70,
      180
    );

    ctx.strokeStyle = "#CBD5E1";
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(64, 206);
    ctx.lineTo(canvas.width - 64, 206);
    ctx.stroke();

    var rows = [
      ["购买方：", (rec.buyerName || "-") + "   税号：" + (rec.buyerTaxId || "-")],
      ["销售方：", (rec.sellerName || "-") + "   税号：" + (rec.sellerTaxId || "-")],
      ["项目名称：", (rec.itemName || "-").slice(0, 48)],
      ["金额税额：", "不含税 ¥" + (Number(rec.amountExclTax) || 0).toFixed(2) + "   税率 " + (rec.taxRate || "-") + "   税额 ¥" + (Number(rec.taxAmount) || 0).toFixed(2)],
      ["价税合计：", "¥" + (Number(rec.totalAmount) || 0).toFixed(2)],
      ["备注信息：", (rec.remark || "无").slice(0, 52)],
      ["原始文件：", (rec.sourceFile || "-").slice(0, 52)]
    ];

    var y = 272;
    for (var i = 0; i < rows.length; i++) {
      ctx.fillStyle = "#1E3A5F";
      ctx.font = 'bold 28px "Microsoft YaHei", "PingFang SC", sans-serif';
      ctx.fillText(rows[i][0], 70, y);

      ctx.fillStyle = i === 4 ? "#B91C1C" : "#0F172A";
      ctx.font = (i === 4 ? "bold 36px " : "28px ") + '"Microsoft YaHei", "PingFang SC", sans-serif';
      ctx.fillText(rows[i][1], 228, y);
      y += 74;
    }

    ctx.fillStyle = "#64748B";
    ctx.font = '22px "Microsoft YaHei", sans-serif';
    ctx.fillText("由「票汇通」100% 本地离线引擎依据原始电子发票数据结构化排版生成", 70, canvas.height - 62);

    var dataUrl = canvas.toDataURL("image/png");
    var bin = atob(dataUrl.split(",")[1]);
    var out = new Uint8Array(bin.length);
    for (var k = 0; k < bin.length; k++) out[k] = bin.charCodeAt(k);
    return out;
  }

  /**
   * Generate A4 Multi-Invoice Imposition PDF (2-up Portrait or 4-up Landscape).
   * items: Array<{ name: string, bytes: Uint8Array, record: InvoiceRecord }>
   */
  async function generateA4ImpositionPdf(items, options, deps) {
    var PDFLibObj = (deps && deps.PDFLib) || (root && root.PDFLib);
    if (!PDFLibObj) throw new Error("PDFLib is required for A4 imposition");

    var opts = options || {};
    var layout = opts.layout === 4 ? 4 : 2;
    var excludeDuplicates = opts.excludeDuplicates !== false;

    var filtered = items.filter(function (it) {
      return !(excludeDuplicates && it.record && it.record.isDuplicate);
    });
    if (filtered.length === 0) filtered = items.slice();

    var outDoc = await PDFLibObj.PDFDocument.create();
    var stdFont = await outDoc.embedFont(PDFLibObj.StandardFonts.Helvetica);

    // Build list of drawable units: either embedded PDF page or embedded PNG voucher or ASCII fallback box
    var drawUnits = [];
    for (var i = 0; i < filtered.length; i++) {
      var it = filtered[i];
      var rec = it.record || {};
      var asciiLabel =
        "#" +
        (i + 1) +
        " | " +
        (rec.issueDate || "-") +
        " | RMB " +
        (Number(rec.totalAmount) || 0).toFixed(2) +
        " | No." +
        (rec.invoiceNumber || "N/A");
      var isPdf = String(it.name || "").toLowerCase().endsWith(".pdf");

      if (isPdf) {
        var srcDoc = await PDFLibObj.PDFDocument.load(it.bytes, { ignoreEncryption: true });
        var srcPages = srcDoc.getPages();
        for (var p = 0; p < srcPages.length; p++) {
          var embeddedPage = await outDoc.embedPage(srcPages[p]);
          drawUnits.push({
            kind: "pdfPage",
            embedded: embeddedPage,
            w: embeddedPage.width,
            h: embeddedPage.height,
            label: asciiLabel
          });
        }
      } else {
        var pngBytes = renderVoucherPngBytesInBrowser(rec, i + 1);
        if (pngBytes) {
          var embeddedImg = await outDoc.embedPng(pngBytes);
          drawUnits.push({
            kind: "image",
            embedded: embeddedImg,
            w: embeddedImg.width,
            h: embeddedImg.height,
            label: asciiLabel
          });
        } else {
          drawUnits.push({
            kind: "fallbackCard",
            record: rec,
            label: asciiLabel
          });
        }
      }
    }

    // A4 points (1 mm = 2.83464567 pt)
    var MM = 2.83464567;
    var pageW = layout === 2 ? 595.28 : 841.89;
    var pageH = layout === 2 ? 841.89 : 595.28;

    var slots;
    if (layout === 2) {
      var mx = 10 * MM;
      var halfH = pageH / 2;
      slots = [
        { x: mx, y: halfH + 7 * MM, w: pageW - 2 * mx, h: halfH - 19 * MM, labelX: mx, labelY: pageH - 8.5 * MM },
        { x: mx, y: 8 * MM, w: pageW - 2 * mx, h: halfH - 19 * MM, labelX: mx, labelY: halfH - 6.5 * MM }
      ];
    } else {
      var mx4 = 8 * MM;
      var my4 = 8 * MM;
      var halfW4 = pageW / 2;
      var halfH4 = pageH / 2;
      var cw = halfW4 - mx4 - 4 * MM;
      var ch = halfH4 - my4 - 10 * MM;
      slots = [
        { x: mx4, y: halfH4 + 5 * MM, w: cw, h: ch, labelX: mx4, labelY: pageH - 7 * MM },
        { x: halfW4 + 4 * MM, y: halfH4 + 5 * MM, w: cw, h: ch, labelX: halfW4 + 4 * MM, labelY: pageH - 7 * MM },
        { x: mx4, y: my4, w: cw, h: ch, labelX: mx4, labelY: halfH4 - 6 * MM },
        { x: halfW4 + 4 * MM, y: my4, w: cw, h: ch, labelX: halfW4 + 4 * MM, labelY: halfH4 - 6 * MM }
      ];
    }

    var gray = PDFLibObj.rgb(0.55, 0.6, 0.68);
    var labelColor = PDFLibObj.rgb(0.35, 0.42, 0.5);
    var navy = PDFLibObj.rgb(0.12, 0.23, 0.37);

    for (var start = 0; start < drawUnits.length; start += layout) {
      var sheet = outDoc.addPage([pageW, pageH]);
      var chunk = drawUnits.slice(start, start + layout);

      // Draw dashed cut-lines
      if (layout === 2) {
        sheet.drawLine({
          start: { x: 10 * MM, y: pageH / 2 },
          end: { x: pageW - 10 * MM, y: pageH / 2 },
          thickness: 0.8,
          color: gray,
          dashArray: [5, 4]
        });
      } else {
        sheet.drawLine({
          start: { x: 8 * MM, y: pageH / 2 },
          end: { x: pageW - 8 * MM, y: pageH / 2 },
          thickness: 0.8,
          color: gray,
          dashArray: [5, 4]
        });
        sheet.drawLine({
          start: { x: pageW / 2, y: 8 * MM },
          end: { x: pageW / 2, y: pageH - 8 * MM },
          thickness: 0.8,
          color: gray,
          dashArray: [5, 4]
        });
      }

      for (var s = 0; s < chunk.length; s++) {
        var unit = chunk[s];
        var slot = slots[s];

        sheet.drawText(unit.label, {
          x: slot.labelX,
          y: slot.labelY,
          size: 8,
          font: stdFont,
          color: labelColor
        });

        if (unit.kind === "pdfPage") {
          var scale = Math.min(slot.w / unit.w, slot.h / unit.h);
          var dw = unit.w * scale;
          var dh = unit.h * scale;
          sheet.drawPage(unit.embedded, {
            x: slot.x + (slot.w - dw) / 2,
            y: slot.y + (slot.h - dh) / 2,
            width: dw,
            height: dh
          });
        } else if (unit.kind === "image") {
          var iscale = Math.min(slot.w / unit.w, slot.h / unit.h);
          var idw = unit.w * iscale;
          var idh = unit.h * iscale;
          sheet.drawImage(unit.embedded, {
            x: slot.x + (slot.w - idw) / 2,
            y: slot.y + (slot.h - idh) / 2,
            width: idw,
            height: idh
          });
        } else {
          // Headless Node fallback card (ASCII safe)
          sheet.drawRectangle({
            x: slot.x + 12,
            y: slot.y + 12,
            width: slot.w - 24,
            height: slot.h - 24,
            borderColor: navy,
            borderWidth: 1.2
          });
          var r = unit.record || {};
          sheet.drawText("E-INVOICE VOUCHER (" + (r.fileFormat || "XML/OFD") + ")", {
            x: slot.x + 28,
            y: slot.y + slot.h - 46,
            size: 11,
            font: stdFont,
            color: navy
          });
          sheet.drawText("Invoice No: " + (r.invoiceNumber || "-"), {
            x: slot.x + 28,
            y: slot.y + slot.h - 72,
            size: 9.5,
            font: stdFont,
            color: labelColor
          });
          sheet.drawText("Issue Date: " + (r.issueDate || "-") + "   Total: RMB " + (Number(r.totalAmount) || 0).toFixed(2), {
            x: slot.x + 28,
            y: slot.y + slot.h - 94,
            size: 9.5,
            font: stdFont,
            color: labelColor
          });
        }
      }
    }

    var pdfBytes = await outDoc.save();
    return {
      bytes: pdfBytes,
      pageCount: outDoc.getPageCount(),
      invoiceCount: drawUnits.length
    };
  }

  return {
    DEFAULT_TEMPLATE: DEFAULT_TEMPLATE,
    buildStandardizedFilename: buildStandardizedFilename,
    generateRenamedZip: generateRenamedZip,
    generateA4ImpositionPdf: generateA4ImpositionPdf
  };
});
