/**
 * 票汇通 (PiaoHuiTong) — Unified UI Controller
 * Supports:
 *  - Web Demo (client-side, Free 5-invoice limit, Ed25519 Pro activation)
 *  - Offline Web Pro (window.PHT_EDITION = "pro", 100% unlimited)
 *  - Windows Desktop EXE (window.PHT_EDITION = "desktop", native local Python API on 127.0.0.1)
 */
(function () {
  "use strict";

  var isDesktop = window.PHT_EDITION === "desktop";

  // Configure local bundled PDF.js worker (ZERO external CDN)
  if (window.pdfjsLib && window.pdfjsLib.GlobalWorkerOptions) {
    if (window.location && window.location.protocol === "file:") {
      // Avoid browser file:// Worker CORS restriction; PDF.js runs cleanly in main thread
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = "";
    } else {
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = "libs/pdf.worker.min.js";
    }
  }

  // State: Array<{ id, name, bytes, record }>
  var items = [];
  var nextId = 1;
  var activeFilter = "all";
  var searchQuery = "";

  // DOM refs
  var $ = function (id) { return document.getElementById(id); };
  var els = {
    dropZone: $("dropZone"),
    fileInput: $("fileInput"),
    folderInput: $("folderInput"),
    btnLoadDemo: $("btnLoadDemo"),
    btnEmptyDemo: $("btnEmptyDemo"),
    btnPickFiles: $("btnPickFiles"),
    btnPickFolder: $("btnPickFolder"),
    editionBadge: $("editionBadge"),
    btnOpenUpgrade: $("btnOpenUpgrade"),
    limitBanner: $("limitBanner"),
    limitBannerText: $("limitBannerText"),
    btnBannerUpgrade: $("btnBannerUpgrade"),
    kpiCount: $("kpiCount"),
    kpiFmtBreak: $("kpiFmtBreak"),
    kpiValidSub: $("kpiValidSub"),
    kpiNetTotal: $("kpiNetTotal"),
    kpiGrossSub: $("kpiGrossSub"),
    kpiExclTax: $("kpiExclTax"),
    kpiTaxSub: $("kpiTaxSub"),
    kpiDupCard: $("kpiDupCard"),
    kpiDupTag: $("kpiDupTag"),
    kpiDupVal: $("kpiDupVal"),
    kpiDupSub: $("kpiDupSub"),
    btnExportExcel: $("btnExportExcel"),
    btnExportRenameZip: $("btnExportRenameZip"),
    proTagRename: $("proTagRename"),
    a4LayoutSelect: $("a4LayoutSelect"),
    btnExportA4: $("btnExportA4"),
    proTagA4: $("proTagA4"),
    searchInput: $("searchInput"),
    btnClearAll: $("btnClearAll"),
    emptyState: $("emptyState"),
    tableWrap: $("tableWrap"),
    invoiceTbody: $("invoiceTbody"),
    invoiceTfoot: $("invoiceTfoot"),
    catPanel: $("catPanel"),
    renameTemplateInput: $("renameTemplateInput"),
    renamePresetSelect: $("renamePresetSelect"),
    chkExcludeDupRename: $("chkExcludeDupRename"),
    renamePreviewBody: $("renamePreviewBody"),
    upgradeModal: $("upgradeModal"),
    btnCloseModal: $("btnCloseModal"),
    licenseKeyInput: $("licenseKeyInput"),
    btnActivateKey: $("btnActivateKey"),
    licenseMsg: $("licenseMsg"),
    storeUpgradeLink: $("storeUpgradeLink"),
    toast: $("toast")
  };

  function showToast(msg, durationMs) {
    els.toast.textContent = msg;
    els.toast.classList.add("show");
    clearTimeout(showToast._t);
    showToast._t = setTimeout(function () {
      els.toast.classList.remove("show");
    }, durationMs || 3200);
  }

  function escHtml(s) {
    return String(s === null || s === undefined ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function fmtMoney(n) {
    return (
      "¥" +
      (Number(n) || 0).toLocaleString("zh-CN", {
        minimumFractionDigits: 2,
        maximumFractionDigits: 2
      })
    );
  }

  function base64ToUint8Array(b64) {
    var bin = atob(b64);
    var arr = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
    return arr;
  }

  function triggerDownload(bytes, filename, mimeType) {
    var blob = new Blob([bytes], { type: mimeType });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 1000);
  }

  function todayStamp() {
    var d = new Date();
    var p = function (v) { return String(v).padStart(2, "0"); };
    return d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate());
  }

  // -------------------------------------------------------------------------
  // License & Edition UI State
  // -------------------------------------------------------------------------

  function refreshEditionUI() {
    var st = window.PHTLicense.getStatus();
    if (st.isPro) {
      els.editionBadge.textContent = "👑 " + st.edition;
      els.editionBadge.classList.add("is-pro");
      els.proTagRename.style.display = "none";
      els.proTagA4.style.display = "none";
      els.limitBanner.classList.add("hidden");
      if (isDesktop) {
        els.btnOpenUpgrade.style.display = "none";
        els.btnExportRenameZip.textContent = "🏷️ 批量规范重命名导出（文件夹 / ZIP）";
      } else if (window.PHT_EDITION === "pro") {
        els.btnOpenUpgrade.style.display = "none";
      } else {
        els.btnOpenUpgrade.textContent = "授权信息";
      }
    } else {
      els.editionBadge.textContent = st.edition;
      els.editionBadge.classList.remove("is-pro");
      els.proTagRename.style.display = "inline-block";
      els.proTagA4.style.display = "inline-block";
      els.btnOpenUpgrade.textContent = "激活专业版 / 桌面 EXE";
    }
    if (els.storeUpgradeLink) {
      els.storeUpgradeLink.href = window.PHTLicense.getStoreUrl();
    }
  }

  function openUpgradeModal(reasonText) {
    els.upgradeModal.classList.add("open");
    if (reasonText) {
      els.licenseMsg.textContent = reasonText;
      els.licenseMsg.className = "license-msg";
    } else {
      els.licenseMsg.textContent = "";
    }
  }

  function closeUpgradeModal() {
    els.upgradeModal.classList.remove("open");
  }

  // -------------------------------------------------------------------------
  // File Ingestion (Browser Local Engine + Optional Desktop Native Engine)
  // -------------------------------------------------------------------------

  function isSupportedFile(name) {
    var lower = String(name || "").toLowerCase();
    return lower.endsWith(".pdf") || lower.endsWith(".ofd") || lower.endsWith(".xml");
  }

  async function ingestRawEntries(entries) {
    var supported = entries.filter(function (e) { return isSupportedFile(e.name); });
    if (supported.length === 0) {
      showToast("未检测到 PDF / OFD / XML 格式的电子发票文件");
      return;
    }

    var lic = window.PHTLicense.getStatus();
    var skippedByLimit = 0;
    if (!lic.isPro) {
      var remaining = Math.max(0, lic.freeLimit - items.length);
      if (remaining === 0) {
        els.limitBanner.classList.remove("hidden");
        els.limitBannerText.textContent =
          "免费体验版单批最多处理 " + lic.freeLimit + " 张发票（当前已满）。输入专业版密钥或下载 Windows 独立桌面 EXE，即可不限张数秒级汇总！";
        openUpgradeModal("单批已达免费版 5 张上限，激活专业版可不限张数批量处理");
        return;
      }
      if (supported.length > remaining) {
        skippedByLimit = supported.length - remaining;
        supported = supported.slice(0, remaining);
      }
    }

    showToast("正在本地离线解析 " + supported.length + " 份发票...");

    var parsedCount = 0;
    for (var i = 0; i < supported.length; i++) {
      var ent = supported[i];
      try {
        var rec;
        if (isDesktop && ent.desktopPath) {
          // Already parsed by desktop backend
          rec = ent.record;
        } else {
          rec = await window.PHTParser.parseInvoiceBuffer(ent.bytes, ent.name);
        }
        items.push({
          id: nextId++,
          name: ent.name,
          bytes: ent.bytes,
          desktopPath: ent.desktopPath || null,
          record: rec
        });
        parsedCount++;
      } catch (err) {
        console.error("Parse error:", ent.name, err);
        showToast("解析失败：" + ent.name + " (" + (err && err.message ? err.message : err) + ")");
      }
    }

    recomputeAndRender();

    if (skippedByLimit > 0) {
      els.limitBanner.classList.remove("hidden");
      els.limitBannerText.textContent =
        "免费版单批最多 5 张，已解析前 " + parsedCount + " 张，另有 " + skippedByLimit + " 张待处理。激活专业版立即解除上限！";
    } else {
      var dups = items.filter(function (x) { return x.record.isDuplicate; }).length;
      showToast(
        "本地解析完成：" + parsedCount + " 张发票" + (dups > 0 ? "（⚠️ 发现 " + dups + " 张重复发票已标红！）" : "，全部唯一正常")
      );
    }
  }

  async function handleFileList(fileList) {
    var entries = [];
    for (var i = 0; i < fileList.length; i++) {
      var f = fileList[i];
      if (!isSupportedFile(f.name)) continue;
      var buf = await f.arrayBuffer();
      entries.push({ name: f.name, bytes: new Uint8Array(buf) });
    }
    await ingestRawEntries(entries);
  }

  async function loadDemoInvoices() {
    var demos = window.PHT_DEMO_INVOICES || [];
    if (!demos.length) {
      showToast("未找到内置演示发票数据");
      return;
    }
    items = [];
    els.limitBanner.classList.add("hidden");
    var entries = demos.map(function (d) {
      return {
        name: d.filename,
        bytes: base64ToUint8Array(d.base64)
      };
    });
    await ingestRawEntries(entries);
  }

  // Desktop Native Folder Picker via local Python API
  async function desktopPickFolder() {
    try {
      var resp = await fetch("/api/pick-folder", { method: "POST" });
      var data = await resp.json();
      if (data.cancelled) return;
      if (data.error) {
        showToast("导入失败：" + data.error);
        return;
      }
      if (!data.records || !data.records.length) {
        showToast("所选文件夹中未找到 PDF / OFD / XML 发票文件");
        return;
      }
      for (var i = 0; i < data.records.length; i++) {
        var r = data.records[i];
        items.push({
          id: nextId++,
          name: r.sourceFile,
          bytes: null,
          desktopPath: r._path,
          record: r
        });
      }
      recomputeAndRender();
      showToast("已从本地文件夹高速导入 " + data.records.length + " 份电子发票！");
    } catch (e) {
      showToast("调用桌面目录导入异常：" + e.message);
    }
  }

  // -------------------------------------------------------------------------
  // Rendering
  // -------------------------------------------------------------------------

  function recomputeAndRender() {
    var records = items.map(function (x) { return x.record; });
    window.PHTParser.detectDuplicates(records);
    var summary = window.PHTParser.summarizeRecords(records);

    // Format breakdown
    var pdfCnt = 0, ofdCnt = 0, xmlCnt = 0;
    for (var i = 0; i < records.length; i++) {
      if (records[i].fileFormat === "PDF") pdfCnt++;
      else if (records[i].fileFormat === "OFD") ofdCnt++;
      else if (records[i].fileFormat === "XML") xmlCnt++;
    }

    // KPI Cards
    els.kpiCount.textContent = summary.totalCount + " 张";
    els.kpiFmtBreak.textContent = "PDF " + pdfCnt + " · OFD " + ofdCnt + " · XML " + xmlCnt;
    els.kpiValidSub.textContent =
      summary.totalCount > 0
        ? "有效唯一发票 " + summary.validCount + " 张，可一键导出财务报表"
        : "等待导入电子发票或点击一键演示";

    els.kpiNetTotal.textContent = fmtMoney(summary.netTotal);
    els.kpiGrossSub.textContent = "含重复全部文件总额：" + fmtMoney(summary.grossTotal);
    els.kpiExclTax.textContent = fmtMoney(summary.netExcl);
    els.kpiTaxSub.textContent = "有效合计税额：" + fmtMoney(summary.netTax);

    els.kpiDupCard.classList.remove("alert-danger", "alert-ok");
    if (summary.totalCount === 0) {
      els.kpiDupVal.textContent = "待核查";
      els.kpiDupTag.textContent = "自动检测";
      els.kpiDupSub.textContent = "自动比对发票代码 + 发票号码";
    } else if (summary.duplicateCount > 0) {
      els.kpiDupCard.classList.add("alert-danger");
      els.kpiDupVal.textContent = "发现 " + summary.duplicateCount + " 张重复！";
      els.kpiDupTag.textContent = "防重预警";
      els.kpiDupSub.textContent = "已自动标红并从实报总额中剔除";
    } else {
      els.kpiDupCard.classList.add("alert-ok");
      els.kpiDupVal.textContent = "0 重复 · 全部通过";
      els.kpiDupTag.textContent = "核查通过";
      els.kpiDupSub.textContent = "全部 " + summary.validCount + " 份发票号码唯一有效";
    }

    // Buttons state
    var hasItems = items.length > 0;
    els.btnExportExcel.disabled = !hasItems;
    els.btnExportRenameZip.disabled = !hasItems;
    els.btnExportA4.disabled = !hasItems;
    els.btnClearAll.disabled = !hasItems;

    els.emptyState.style.display = hasItems ? "none" : "block";
    els.tableWrap.style.display = hasItems ? "block" : "none";

    renderDetailsTable(summary);
    renderCategoryPanel(summary);
    renderRenamePreview();
  }

  function getFilteredItems() {
    var q = searchQuery.trim().toLowerCase();
    return items.filter(function (it) {
      var r = it.record;
      if (activeFilter === "valid" && r.isDuplicate) return false;
      if (activeFilter === "dup" && !r.isDuplicate) return false;
      if (!q) return true;
      var hay = [
        r.sellerName, r.buyerName, r.itemName, r.invoiceNumber,
        r.invoiceCode, r.remark, r.category, r.sourceFile, r.issueDate
      ].join(" ").toLowerCase();
      return hay.indexOf(q) >= 0;
    });
  }

  function renderDetailsTable(summary) {
    var list = getFilteredItems();
    var html = [];
    for (var i = 0; i < list.length; i++) {
      var it = list[i];
      var r = it.record;
      var globalIdx = items.indexOf(it) + 1;
      var fmtCls = r.fileFormat === "OFD" ? "ofd" : r.fileFormat === "XML" ? "xml" : "";
      var statusBadge = r.isDuplicate
        ? '<span class="status-badge status-dup">⚠️ ' + escHtml(r.duplicateStatus) + "</span>"
        : '<span class="status-badge status-ok">✓ 正常</span>';

      html.push(
        '<tr class="' + (r.isDuplicate ? "row-duplicate" : "") + '">' +
          '<td class="text-center num">' + globalIdx + "</td>" +
          '<td class="text-center">' + statusBadge + "</td>" +
          '<td><span class="fmt-chip ' + fmtCls + '">' + escHtml(r.fileFormat) + "</span></td>" +
          "<td>" + escHtml(r.invoiceType) + "</td>" +
          '<td><span class="cat-chip">' + escHtml(r.category) + "</span></td>" +
          '<td class="num nowrap">' + escHtml(r.issueDate) + "</td>" +
          '<td class="num nowrap"><div>' + escHtml(r.invoiceNumber || "—") + "</div>" +
            (r.invoiceCode ? '<div style="font-size:11px;color:#64748b;">代码:' + escHtml(r.invoiceCode) + "</div>" : "") +
          "</td>" +
          '<td title="' + escHtml(r.sellerTaxId) + '">' + escHtml(r.sellerName) + "</td>" +
          "<td>" + escHtml(r.itemName) + "</td>" +
          '<td class="text-right num">' + fmtMoney(r.amountExclTax) + "</td>" +
          '<td class="text-center num">' + escHtml(r.taxRate || "—") + "</td>" +
          '<td class="text-right num">' + fmtMoney(r.taxAmount) + "</td>" +
          '<td class="text-right num" style="font-weight:700;">' + fmtMoney(r.totalAmount) + "</td>" +
          '<td title="' + escHtml(r.buyerTaxId) + '">' + escHtml(r.buyerName) + "</td>" +
          '<td style="max-width:220px;">' + escHtml(r.remark) + "</td>" +
          '<td style="font-size:12px;color:#475569;">' + escHtml(r.sourceFile) + "</td>" +
          '<td class="text-center"><button class="btn-row-del" data-del-id="' + it.id + '" title="移除此条">✕</button></td>' +
        "</tr>"
      );
    }

    if (list.length === 0 && items.length > 0) {
      html.push('<tr><td colspan="17" class="text-center" style="padding:28px;color:#64748b;">没有符合筛选条件的发票记录</td></tr>');
    }
    els.invoiceTbody.innerHTML = html.join("");

    if (items.length > 0) {
      els.invoiceTfoot.innerHTML =
        '<tr class="tfoot-gross">' +
          '<td colspan="9" class="text-right">合计（全部 ' + summary.totalCount + " 份文件）：</td>" +
          '<td class="text-right num">' + fmtMoney(summary.grossExcl) + "</td>" +
          "<td></td>" +
          '<td class="text-right num">' + fmtMoney(summary.grossTax) + "</td>" +
          '<td class="text-right num">' + fmtMoney(summary.grossTotal) + "</td>" +
          '<td colspan="4"></td>' +
        "</tr>" +
        '<tr class="tfoot-net">' +
          '<td colspan="9" class="text-right">有效实报合计（已自动剔除 ' + summary.duplicateCount + " 份重复发票）：</td>" +
          '<td class="text-right num">' + fmtMoney(summary.netExcl) + "</td>" +
          "<td></td>" +
          '<td class="text-right num">' + fmtMoney(summary.netTax) + "</td>" +
          '<td class="text-right num">' + fmtMoney(summary.netTotal) + "</td>" +
          '<td colspan="4">有效报销 ' + summary.validCount + " 张</td>" +
        "</tr>";
    } else {
      els.invoiceTfoot.innerHTML = "";
    }
  }

  function renderCategoryPanel(summary) {
    var cats = summary.categories || [];
    if (!cats.length) {
      els.catPanel.innerHTML = '<p style="color: var(--text-muted);">导入发票后将自动按费用类别生成财务统计报表。</p>';
      return;
    }
    var bars = cats.map(function (c) {
      var pct = summary.netTotal > 0 ? (c.totalAmount / summary.netTotal) * 100 : 0;
      return (
        '<div class="cat-bar-row">' +
          '<div><strong>' + escHtml(c.category) + "</strong> <span style='font-size:12px;color:#64748b;'>(" + c.count + "张)</span></div>" +
          '<div class="cat-bar-track"><div class="cat-bar-fill" style="width:' + Math.max(2, pct).toFixed(1) + '%"></div></div>' +
          '<div class="text-right num" style="font-weight:700;color:#1e3a5f;">' + fmtMoney(c.totalAmount) + "</div>" +
          '<div class="text-right num" style="color:#475569;">' + pct.toFixed(1) + "%</div>" +
        "</div>"
      );
    });

    var rows = cats.map(function (c) {
      var pct = summary.netTotal > 0 ? (c.totalAmount / summary.netTotal) * 100 : 0;
      return (
        "<tr>" +
          "<td><strong>" + escHtml(c.category) + "</strong></td>" +
          '<td class="text-center num">' + c.count + "</td>" +
          '<td class="text-right num">' + fmtMoney(c.amountExclTax) + "</td>" +
          '<td class="text-right num">' + fmtMoney(c.taxAmount) + "</td>" +
          '<td class="text-right num" style="font-weight:700;">' + fmtMoney(c.totalAmount) + "</td>" +
          '<td class="text-right num">' + pct.toFixed(1) + "%</td>" +
        "</tr>"
      );
    });

    els.catPanel.innerHTML =
      '<div style="margin-bottom:20px;">' + bars.join("") + "</div>" +
      '<table class="invoice-table" style="min-width:640px;">' +
        '<thead><tr><th>费用分类</th><th class="text-center">有效张数</th><th class="text-right">不含税金额</th><th class="text-right">税额合计</th><th class="text-right">价税合计</th><th class="text-right">占比</th></tr></thead>' +
        "<tbody>" + rows.join("") + "</tbody>" +
        '<tfoot><tr class="tfoot-net"><td>总计（已去重）</td><td class="text-center num">' + summary.validCount + '</td><td class="text-right num">' + fmtMoney(summary.netExcl) + '</td><td class="text-right num">' + fmtMoney(summary.netTax) + '</td><td class="text-right num">' + fmtMoney(summary.netTotal) + '</td><td class="text-right num">100.0%</td></tr></tfoot>' +
      "</table>";
  }

  function renderRenamePreview() {
    var tpl = els.renameTemplateInput.value || window.PHTProTools.DEFAULT_TEMPLATE;
    var skipDup = els.chkExcludeDupRename.checked;
    var html = [];
    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      var r = it.record;
      var target = window.PHTProTools.buildStandardizedFilename(r, tpl);
      var skipped = skipDup && r.isDuplicate;
      html.push(
        '<tr class="' + (r.isDuplicate ? "row-duplicate" : "") + '">' +
          '<td class="text-center num">' + (i + 1) + "</td>" +
          "<td>" + (r.isDuplicate ? '<span class="status-badge status-dup">⚠️ 重复</span>' : '<span class="status-badge status-ok">✓ 正常</span>') + "</td>" +
          '<td style="color:#64748b;">' + escHtml(it.name) + "</td>" +
          '<td style="font-weight:600;">' + (skipped ? '<span style="color:#94a3b8;text-decoration:line-through;">已跳过重复文件</span>' : escHtml(target)) + "</td>" +
        "</tr>"
      );
    }
    if (!items.length) {
      html.push('<tr><td colspan="4" class="text-center" style="padding:24px;color:#64748b;">请先导入发票以预览规范重命名效果</td></tr>');
    }
    els.renamePreviewBody.innerHTML = html.join("");
  }

  // -------------------------------------------------------------------------
  // Export Handlers
  // -------------------------------------------------------------------------

  async function handleExportExcel() {
    if (!items.length) return;
    try {
      var records = items.map(function (x) { return x.record; });
      if (isDesktop && items.every(function (x) { return Boolean(x.desktopPath); })) {
        var resp = await fetch("/api/export-excel", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ records: records })
        });
        var blobBuf = new Uint8Array(await resp.arrayBuffer());
        triggerDownload(blobBuf, "票汇通_报销发票汇总_" + todayStamp() + ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      } else {
        var xlsxBytes = await window.PHTExcel.generateWorkbookUint8Array(records);
        triggerDownload(xlsxBytes, "票汇通_报销发票汇总_" + todayStamp() + ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      }
      showToast("报销汇总 Excel (.xlsx) 已生成！含明细表、分类汇总与查重报告");
    } catch (e) {
      console.error(e);
      showToast("导出 Excel 失败：" + e.message);
    }
  }

  async function handleExportRename() {
    if (!items.length) return;
    if (!window.PHTLicense.canUseFeature("rename")) {
      openUpgradeModal("「批量规范重命名」为专业版功能，输入密钥或下载桌面版 EXE 即可解锁！");
      return;
    }
    var tpl = els.renameTemplateInput.value || window.PHTProTools.DEFAULT_TEMPLATE;
    var excludeDup = els.chkExcludeDupRename.checked;

    try {
      if (isDesktop && items.every(function (x) { return Boolean(x.desktopPath); })) {
        var resp = await fetch("/api/rename-to-folder", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            items: items.map(function (x) { return { path: x.desktopPath, record: x.record }; }),
            template: tpl,
            excludeDuplicates: excludeDup
          })
        });
        var res = await resp.json();
        if (res.cancelled) return;
        if (res.error) throw new Error(res.error);
        showToast("已将 " + res.count + " 份发票规范重命名输出至：" + res.outputDir, 4500);
      } else {
        showToast("正在打包规范重命名 ZIP...");
        var zipRes = await window.PHTProTools.generateRenamedZip(items, {
          template: tpl,
          excludeDuplicates: excludeDup
        });
        triggerDownload(zipRes.bytes, "票汇通_规范重命名发票_" + todayStamp() + ".zip", "application/zip");
        showToast("规范重命名 ZIP 导出完成（共 " + zipRes.manifest.length + " 份文件）！");
      }
    } catch (e) {
      console.error(e);
      showToast("批量重命名失败：" + e.message);
    }
  }

  async function handleExportA4() {
    if (!items.length) return;
    if (!window.PHTLicense.canUseFeature("a4")) {
      openUpgradeModal("「A4 二合一 / 四合一拼版打印 PDF」为专业版功能，输入密钥即可立即解锁！");
      return;
    }
    var layout = parseInt(els.a4LayoutSelect.value, 10) === 4 ? 4 : 2;
    try {
      showToast("正在生成 A4 " + layout + "合1 拼版打印 PDF...");
      if (isDesktop && items.every(function (x) { return Boolean(x.desktopPath); })) {
        var resp = await fetch("/api/export-a4", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            items: items.map(function (x) { return { path: x.desktopPath, record: x.record }; }),
            layout: layout,
            excludeDuplicates: true
          })
        });
        var pdfBuf = new Uint8Array(await resp.arrayBuffer());
        triggerDownload(pdfBuf, "票汇通_A4_" + layout + "合1拼版打印_" + todayStamp() + ".pdf", "application/pdf");
        showToast("A4 " + layout + "合1 拼版打印 PDF 已生成，可直接打印贴票！");
      } else {
        var res = await window.PHTProTools.generateA4ImpositionPdf(items, {
          layout: layout,
          excludeDuplicates: true
        });
        triggerDownload(res.bytes, "票汇通_A4_" + layout + "合1拼版打印_" + todayStamp() + ".pdf", "application/pdf");
        showToast("已生成 A4 " + layout + "合1 拼版 PDF（共 " + res.pageCount + " 页，含 " + res.invoiceCount + " 张有效发票）！");
      }
    } catch (e) {
      console.error(e);
      showToast("生成 A4 拼版 PDF 失败：" + e.message);
    }
  }

  // -------------------------------------------------------------------------
  // Event Binding
  // -------------------------------------------------------------------------

  els.btnPickFiles.addEventListener("click", function () { els.fileInput.click(); });
  els.btnPickFolder.addEventListener("click", function () {
    if (isDesktop) {
      desktopPickFolder();
    } else {
      els.folderInput.click();
    }
  });
  els.fileInput.addEventListener("change", function (e) {
    if (e.target.files && e.target.files.length) {
      var files = Array.from(e.target.files);
      e.target.value = "";
      handleFileList(files);
    }
  });
  els.folderInput.addEventListener("change", function (e) {
    if (e.target.files && e.target.files.length) {
      var files = Array.from(e.target.files);
      e.target.value = "";
      handleFileList(files);
    }
  });

  // Drag & Drop
  ["dragenter", "dragover"].forEach(function (ev) {
    els.dropZone.addEventListener(ev, function (e) {
      e.preventDefault();
      e.stopPropagation();
      els.dropZone.classList.add("drag-over");
    });
  });
  ["dragleave", "drop"].forEach(function (ev) {
    els.dropZone.addEventListener(ev, function (e) {
      e.preventDefault();
      e.stopPropagation();
      els.dropZone.classList.remove("drag-over");
    });
  });
  els.dropZone.addEventListener("drop", function (e) {
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
      handleFileList(Array.from(e.dataTransfer.files));
    }
  });

  els.btnLoadDemo.addEventListener("click", loadDemoInvoices);
  els.btnEmptyDemo.addEventListener("click", loadDemoInvoices);

  els.btnExportExcel.addEventListener("click", handleExportExcel);
  els.btnExportRenameZip.addEventListener("click", handleExportRename);
  els.btnExportA4.addEventListener("click", handleExportA4);

  els.btnClearAll.addEventListener("click", function () {
    items = [];
    els.limitBanner.classList.add("hidden");
    recomputeAndRender();
    showToast("已清空当前列表");
  });

  els.searchInput.addEventListener("input", function (e) {
    searchQuery = e.target.value || "";
    recomputeAndRender();
  });

  els.invoiceTbody.addEventListener("click", function (e) {
    var btn = e.target.closest("[data-del-id]");
    if (!btn) return;
    var id = parseInt(btn.getAttribute("data-del-id"), 10);
    items = items.filter(function (x) { return x.id !== id; });
    recomputeAndRender();
    showToast("已移除该发票记录并重新计算合计");
  });

  // Tabs
  document.querySelectorAll(".tab-btn").forEach(function (btn) {
    btn.addEventListener("click", function () {
      document.querySelectorAll(".tab-btn").forEach(function (b) { b.classList.remove("active"); });
      document.querySelectorAll(".tab-pane").forEach(function (p) { p.classList.remove("active"); });
      btn.classList.add("active");
      var pane = $("pane-" + btn.getAttribute("data-tab"));
      if (pane) pane.classList.add("active");
    });
  });

  // Filters
  document.querySelectorAll(".pill-filter").forEach(function (btn) {
    btn.addEventListener("click", function () {
      document.querySelectorAll(".pill-filter").forEach(function (b) { b.classList.remove("active"); });
      btn.classList.add("active");
      activeFilter = btn.getAttribute("data-filter");
      recomputeAndRender();
    });
  });

  // Rename controls
  els.renameTemplateInput.addEventListener("input", renderRenamePreview);
  els.renamePresetSelect.addEventListener("change", function () {
    els.renameTemplateInput.value = els.renamePresetSelect.value;
    renderRenamePreview();
  });
  els.chkExcludeDupRename.addEventListener("change", renderRenamePreview);

  // Modal & License activation
  els.btnOpenUpgrade.addEventListener("click", function () { openUpgradeModal(); });
  els.btnBannerUpgrade.addEventListener("click", function () { openUpgradeModal(); });
  els.btnCloseModal.addEventListener("click", closeUpgradeModal);
  els.upgradeModal.addEventListener("click", function (e) {
    if (e.target === els.upgradeModal) closeUpgradeModal();
  });

  els.btnActivateKey.addEventListener("click", function () {
    var key = els.licenseKeyInput.value;
    var res = window.PHTLicense.activateKey(key);
    els.licenseMsg.textContent = res.message || "";
    els.licenseMsg.className = "license-msg " + (res.valid ? "ok" : "err");
    if (res.valid) {
      refreshEditionUI();
      showToast("👑 专业版离线激活成功！已解锁全部功能", 4000);
      setTimeout(closeUpgradeModal, 900);
    }
  });

  // Desktop heartbeat so EXE exits cleanly when app window closes
  if (isDesktop) {
    setInterval(function () {
      fetch("/api/heartbeat", { method: "POST" }).catch(function () {});
    }, 3000);
    window.addEventListener("beforeunload", function () {
      if (navigator.sendBeacon) navigator.sendBeacon("/api/shutdown", "");
    });
  }

  // Expose debug/test hook cleanly
  window.PHTApp = {
    loadDemo: loadDemoInvoices,
    getItems: function () { return items; },
    recompute: recomputeAndRender
  };

  refreshEditionUI();
  recomputeAndRender();
})();
