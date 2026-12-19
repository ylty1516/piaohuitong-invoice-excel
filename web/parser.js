/**
 * 票汇通 (PiaoHuiTong) — 100% Client-Side Chinese Electronic Invoice Parsing Engine
 *
 * Parses locally in browser or Node.js (ZERO server upload!):
 * - 增值税电子普通发票 (PDF)
 * - 增值税专用发票 (PDF)
 * - 全电/数电发票 (PDF & XML)
 * - OFD 电子发票 (ZIP containing OFD.xml / original_invoice.xml / Content.xml)
 *
 * License: MIT
 */
(function (root, factory) {
  var api = factory(root);
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.PHTParser = api;
  }
})(typeof globalThis !== "undefined" ? globalThis : (typeof window !== "undefined" ? window : this), function (root) {
  "use strict";

  function cleanText(s) {
    if (s === null || s === undefined) return "";
    return String(s)
      .replace(/\u3000/g, " ")
      .replace(/\u00a0/g, " ")
      .replace(/[ \t]+/g, " ")
      .trim();
  }

  function decodeXmlEntities(str) {
    return String(str || "")
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&#(\d+);/g, function (_, dec) {
        return String.fromCharCode(parseInt(dec, 10));
      })
      .replace(/&#x([0-9a-fA-F]+);/g, function (_, hex) {
        return String.fromCharCode(parseInt(hex, 16));
      })
      .replace(/&amp;/g, "&");
  }

  function normalizeDate(raw) {
    if (!raw) return "";
    var s = String(raw).trim();
    var m = s.match(/(\d{4})\s*[年\-/.]\s*(\d{1,2})\s*[月\-/.]\s*(\d{1,2})/);
    if (m) {
      return (
        m[1].padStart(4, "0") +
        "-" +
        String(parseInt(m[2], 10)).padStart(2, "0") +
        "-" +
        String(parseInt(m[3], 10)).padStart(2, "0")
      );
    }
    var m2 = s.match(/\b(\d{4})(\d{2})(\d{2})\b/);
    if (m2) return m2[1] + "-" + m2[2] + "-" + m2[3];
    return s;
  }

  function parseMoney(raw) {
    if (raw === null || raw === undefined) return 0;
    if (typeof raw === "number") return Math.round(raw * 100) / 100;
    var s = String(raw).trim();
    if (!s || s.indexOf("***") >= 0 || s.indexOf("免税") >= 0) return 0;
    s = s.replace(/[¥￥,\s]/g, "");
    var m = s.match(/-?\d+(?:\.\d+)?/);
    if (!m) return 0;
    return Math.round(parseFloat(m[0]) * 100) / 100;
  }

  function normalizeTaxRate(raw) {
    var s = cleanText(raw);
    if (!s) return "";
    if (s.indexOf("免税") >= 0) return "免税";
    if (s.indexOf("不征税") >= 0) return "不征税";
    if (s.indexOf("***") >= 0) return "***";
    var mp = s.match(/(\d+(?:\.\d+)?)%/);
    if (mp) {
      var pv = parseFloat(mp[1]);
      return (Number.isInteger(pv) ? String(pv) : String(pv)) + "%";
    }
    var fv = parseFloat(s);
    if (!isNaN(fv)) {
      if (fv > 0 && fv < 1) {
        var pct = Math.round(fv * 10000) / 100;
        return String(pct) + "%";
      }
      if (fv === 0) return "0%";
      return String(fv) + "%";
    }
    return s;
  }

  function classifyCategory(itemName, sellerName) {
    var text = (itemName || "") + " " + (sellerName || "");
    var rules = [
      ["交通差旅", ["运输服务", "客运", "高铁", "铁路", "航空", "机票", "滴滴", "打车", "出租车", "网约车", "通行费", "过路费", "停车", "地铁", "公交"]],
      ["住宿费", ["住宿服务", "住宿费", "酒店", "宾馆", "旅馆", "民宿", "汉庭", "全季", "如家", "亚朵", "华住"]],
      ["餐饮招待", ["餐饮服务", "餐饮", "餐费", "咖啡", "食品", "饮食", "瑞幸", "星巴克", "美团餐饮", "外卖"]],
      ["办公用品", ["办公用品", "纸制品", "打印纸", "文具", "耗材", "墨盒", "硒鼓", "签字笔", "文件夹", "京东"]],
      ["技术服务", ["信息技术", "软件", "云服务", "云服务器", "技术服务", "研发", "域名", "托管", "阿里云", "腾讯云", "华为云"]],
      ["快递物流", ["物流辅助", "快递", "速运", "收派服务", "顺丰", "圆通", "中通", "申通", "邮政"]],
      ["通讯网络", ["电信服务", "通信", "话费", "宽带", "流量", "移动", "联通", "电信"]],
      ["会议培训", ["会议", "会务", "培训", "咨询", "展览", "教育"]],
      ["油费车补", ["成品油", "汽油", "柴油", "充电", "汽车维修", "保养"]]
    ];
    for (var i = 0; i < rules.length; i++) {
      var kws = rules[i][1];
      for (var j = 0; j < kws.length; j++) {
        if (text.indexOf(kws[j]) >= 0) return rules[i][0];
      }
    }
    return "其他费用";
  }

  function createEmptyRecord(sourceFile, fileFormat, parseMethod) {
    return {
      invoiceType: "",
      invoiceCode: "",
      invoiceNumber: "",
      issueDate: "",
      buyerName: "",
      buyerTaxId: "",
      sellerName: "",
      sellerTaxId: "",
      itemName: "",
      amountExclTax: 0,
      taxRate: "",
      taxAmount: 0,
      totalAmount: 0,
      remark: "",
      sourceFile: sourceFile || "",
      category: "其他费用",
      fileFormat: fileFormat || "",
      isDuplicate: false,
      duplicateOf: null,
      duplicateStatus: "正常",
      parseMethod: parseMethod || "",
      warnings: []
    };
  }

  function finalizeRecord(rec) {
    if (rec.totalAmount === 0 && (rec.amountExclTax !== 0 || rec.taxAmount !== 0)) {
      rec.totalAmount = Math.round((rec.amountExclTax + rec.taxAmount) * 100) / 100;
    } else if (rec.amountExclTax === 0 && rec.totalAmount !== 0 && rec.taxAmount !== 0) {
      rec.amountExclTax = Math.round((rec.totalAmount - rec.taxAmount) * 100) / 100;
    } else if (rec.taxAmount === 0 && rec.totalAmount !== 0 && rec.amountExclTax !== 0) {
      var diff = Math.round((rec.totalAmount - rec.amountExclTax) * 100) / 100;
      if (diff >= 0) rec.taxAmount = diff;
    }
    rec.category = classifyCategory(rec.itemName, rec.sellerName);
    if (!rec.invoiceNumber) rec.warnings.push("未能提取发票号码，请人工核对");
    if (rec.totalAmount === 0) rec.warnings.push("价税合计为0，请人工核对");
    return rec;
  }

  // -------------------------------------------------------------------------
  // Lightweight Pure-JS XML Tree Parser (Zero Dependencies; Browser + Node)
  // -------------------------------------------------------------------------

  function parseXmlTree(xmlStr) {
    var s = String(xmlStr || "")
      .replace(/^\uFEFF/, "")
      .replace(/<\?[\s\S]*?\?>/g, "")
      .replace(/<!--[\s\S]*?-->/g, "")
      .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, function (_, cdata) {
        return cdata.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
      });

    var rootNode = { tag: "#root", localName: "#root", attrs: {}, text: "", children: [] };
    var stack = [rootNode];
    var tokenRe = /<(\/?)([^\s/>]+)([^>]*?)(\/?)>|([^<]+)/g;
    var match;

    while ((match = tokenRe.exec(s)) !== null) {
      if (match[5] !== undefined) {
        var txt = decodeXmlEntities(match[5]);
        stack[stack.length - 1].text += txt;
      } else {
        var isClosing = match[1] === "/";
        var rawTag = match[2];
        var attrStr = match[3] || "";
        var isSelfClosing = match[4] === "/";
        var localName = rawTag.indexOf(":") >= 0 ? rawTag.split(":").pop() : rawTag;

        if (isClosing) {
          for (var k = stack.length - 1; k >= 1; k--) {
            if (stack[k].localName === localName) {
              stack.length = k;
              break;
            }
          }
        } else {
          var attrs = {};
          var attrRe = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
          var am;
          while ((am = attrRe.exec(attrStr)) !== null) {
            var ak = am[1].indexOf(":") >= 0 ? am[1].split(":").pop() : am[1];
            attrs[ak] = decodeXmlEntities(am[2] !== undefined ? am[2] : am[3]);
          }
          var node = {
            tag: rawTag,
            localName: localName,
            attrs: attrs,
            text: "",
            children: []
          };
          stack[stack.length - 1].children.push(node);
          if (!isSelfClosing) {
            stack.push(node);
          }
        }
      }
    }
    return rootNode;
  }

  function findAllNodes(node, names) {
    var wanted = {};
    for (var i = 0; i < names.length; i++) wanted[names[i]] = true;
    var found = [];
    function walk(n) {
      if (wanted[n.localName]) found.push(n);
      for (var c = 0; c < n.children.length; c++) walk(n.children[c]);
    }
    walk(node);
    return found;
  }

  function findFirstText(node, names) {
    var wanted = {};
    for (var i = 0; i < names.length; i++) wanted[names[i]] = true;
    var result = "";
    function walk(n) {
      if (result) return;
      if (wanted[n.localName]) {
        var t = cleanText(n.text);
        if (t) {
          result = t;
          return;
        }
      }
      for (var c = 0; c < n.children.length; c++) {
        walk(n.children[c]);
        if (result) return;
      }
    }
    walk(node);
    return result;
  }

  // -------------------------------------------------------------------------
  // 1. XML Invoice Parser (数电 XML & OFD original_invoice.xml)
  // -------------------------------------------------------------------------

  function parseXmlString(xmlText, sourceFile, fileFormat, parseMethod) {
    var rec = createEmptyRecord(sourceFile, fileFormat || "XML", parseMethod || "xml");
    var tree = parseXmlTree(xmlText);

    // Invoice Type
    var invType = findFirstText(tree, ["InvoiceTypeName", "InvTypeName", "InvoiceType"]);
    if (!invType) {
      var vatBlocks = findAllNodes(tree, ["GeneralOrSpecialVAT", "EInvoiceType"]);
      for (var i = 0; i < vatBlocks.length; i++) {
        var lbl = findFirstText(vatBlocks[i], ["LabelName"]);
        if (lbl) {
          invType = lbl;
          break;
        }
      }
    }
    if (!invType) {
      var tagVal = findFirstText(tree, ["EInvoiceTag"]);
      if (tagVal && /[\u4e00-\u9fa5]/.test(tagVal)) invType = tagVal;
    }
    rec.invoiceType = invType || findFirstText(tree, ["Title"]) || "电子发票";

    // Code & Number
    rec.invoiceCode = findFirstText(tree, ["InvoiceCode", "Fpdm", "Code"]);
    rec.invoiceNumber = findFirstText(tree, ["InvoiceNumber", "InvoiceNo", "EIid", "Fphm", "Number"]);

    // Issue Date
    var rawDate = findFirstText(tree, ["IssueTime", "IssueDate", "RequestTime", "Kprq", "CreationDate"]);
    rec.issueDate = normalizeDate(rawDate);

    // Buyer
    var buyerNodes = findAllNodes(tree, ["BuyerInformation", "Buyer"]);
    if (buyerNodes.length > 0) {
      rec.buyerName = findFirstText(buyerNodes[0], ["BuyerName", "Name", "GmfMc"]);
      rec.buyerTaxId = findFirstText(buyerNodes[0], ["BuyerIdNum", "BuyerTaxID", "TaxID", "GmfNsrsbh"]);
    } else {
      rec.buyerName = findFirstText(tree, ["BuyerName", "GmfMc"]);
      rec.buyerTaxId = findFirstText(tree, ["BuyerIdNum", "BuyerTaxID", "GmfNsrsbh"]);
    }

    // Seller
    var sellerNodes = findAllNodes(tree, ["SellerInformation", "Seller"]);
    if (sellerNodes.length > 0) {
      rec.sellerName = findFirstText(sellerNodes[0], ["SellerName", "Name", "XsfMc"]);
      rec.sellerTaxId = findFirstText(sellerNodes[0], ["SellerIdNum", "SellerTaxID", "TaxID", "XsfNsrsbh"]);
    } else {
      rec.sellerName = findFirstText(tree, ["SellerName", "XsfMc"]);
      rec.sellerTaxId = findFirstText(tree, ["SellerIdNum", "SellerTaxID", "XsfNsrsbh"]);
    }

    // Items
    var itemNodes = findAllNodes(tree, ["IssuItemInformation", "GoodsInfo", "ItemInfo"]);
    var itemNames = [];
    var rates = [];
    var sumAmt = 0;
    var sumTax = 0;
    for (var j = 0; j < itemNodes.length; j++) {
      var it = itemNodes[j];
      var name = findFirstText(it, ["ItemName", "Item", "GoodsName", "Spmc"]);
      if (name) itemNames.push(name);
      var rate = normalizeTaxRate(findFirstText(it, ["TaxRate", "TaxScheme", "Sl"]));
      if (rate && rates.indexOf(rate) === -1) rates.push(rate);
      sumAmt += parseMoney(findFirstText(it, ["Amount", "Je"]));
      sumTax += parseMoney(findFirstText(it, ["ComTaxAm", "TaxAmount", "Tax", "Se"]));
    }
    rec.itemName = itemNames.join("；");
    rec.taxRate = rates.length === 1 ? rates[0] : rates.join("/");

    // Totals
    rec.amountExclTax =
      parseMoney(findFirstText(tree, ["TotalAmWithoutTax", "TaxExclusiveTotalAmount", "Hjje"])) ||
      Math.round(sumAmt * 100) / 100;
    rec.taxAmount =
      parseMoney(findFirstText(tree, ["TotalTaxAm", "TaxTotalAmount", "Hjse"])) ||
      Math.round(sumTax * 100) / 100;
    rec.totalAmount = parseMoney(
      findFirstText(tree, ["TotalTax-includedAmount", "TaxInclusiveTotalAmount", "Jshj"])
    );

    // Remark
    rec.remark = findFirstText(tree, ["Remark", "Note", "Bz"]);

    return finalizeRecord(rec);
  }

  // -------------------------------------------------------------------------
  // 2. Spatial Layout Parser (Shared by PDF & OFD Content.xml)
  // -------------------------------------------------------------------------

  function groupTokensIntoLines(tokens, yTol, spaceGap) {
    if (!tokens || !tokens.length) return [];
    var gap = spaceGap !== undefined ? spaceGap : 2.2;
    var sorted = tokens.slice().sort(function (a, b) {
      return a.y0 - b.y0 || a.x0 - b.x0;
    });
    var groups = [];
    for (var i = 0; i < sorted.length; i++) {
      var tok = sorted[i];
      var placed = false;
      for (var g = 0; g < groups.length; g++) {
        var grp = groups[g];
        var avgY = grp.ySum / grp.items.length;
        if (Math.abs(tok.y0 - avgY) <= yTol) {
          grp.items.push(tok);
          grp.ySum += tok.y0;
          placed = true;
          break;
        }
      }
      if (!placed) {
        groups.push({ ySum: tok.y0, items: [tok] });
      }
    }

    var lines = groups.map(function (grp) {
      grp.items.sort(function (a, b) {
        return a.x0 - b.x0;
      });
      var avgY = grp.ySum / grp.items.length;
      var joined = "";
      var prevX1 = null;
      for (var k = 0; k < grp.items.length; k++) {
        var it = grp.items[k];
        if (prevX1 !== null && it.x0 - prevX1 > gap) {
          joined += " ";
        }
        joined += it.text;
        prevX1 = it.x1;
      }
      return { y: avgY, text: cleanText(joined), tokens: grp.items };
    });
    lines.sort(function (a, b) {
      return a.y - b.y;
    });
    return lines;
  }

  function extractPartyFromLines(lines) {
    var name = "";
    var taxId = "";
    var full = lines.join("\n");

    for (var i = 0; i < lines.length; i++) {
      var ln = lines[i];
      var mName = ln.match(/(?:购买方|销售方)?\s*名\s*称\s*[:：]\s*(.+)/);
      if (mName && !name) {
        var cand = mName[1].trim();
        cand = cand.split(/\s+(?:销售方|购买方|纳税人|统一社会|名称|名\s*称|地址|开户行|密码)/)[0].trim();
        name = cand;
      }
      var mTax = ln.match(
        /(?:统一社会信用代码[/／]?纳税人识别号|纳税人识别号|统一社会信用代码)\s*[:：]\s*([0-9A-Za-z]{15,20})/
      );
      if (mTax && !taxId) {
        taxId = mTax[1].trim().toUpperCase();
      }
    }
    if (!taxId) {
      var mAny = full.match(/\b([0-9A-Z]{18}|[0-9A-Z]{15}|[0-9A-Z]{20})\b/);
      if (mAny) taxId = mAny[1];
    }
    return { name: cleanText(name), taxId: cleanText(taxId) };
  }

  function parseSpatialTokens(tokens, pageW, pageH, sourceFile, fileFormat, parseMethod) {
    var rec = createEmptyRecord(sourceFile, fileFormat || "PDF", parseMethod || "spatial");
    if (!tokens || !tokens.length) {
      rec.warnings.push("页面中未检测到可选中文本（可能是扫描图片型发票）");
      return rec;
    }

    var yTol = Math.max(2.2, pageH * 0.012);
    var spaceGap = Math.max(0.8, pageW * 0.004);
    var allLines = groupTokensIntoLines(tokens, yTol, spaceGap);
    var fullText = allLines
      .map(function (l) {
        return l.text;
      })
      .join("\n");
    var compactText = fullText.replace(/\s+/g, "");
    var titleClean = compactText.replace(/全国统一发票监制章|国家税务总局[\u4e00-\u9fa5]*税务局|电子发票监制章/g, "");

    // 1. Invoice Type
    var typePats = [
      /(电子发票[（(]增值税专用发票[）)])/,
      /(电子发票[（(]普通发票[）)])/,
      /(电子发票[（(]铁路电子客票[）)])/,
      /(增值税电子专用发票)/,
      /(增值税电子普通发票)/,
      /(增值税专用发票)/,
      /(增值税普通发票)/
    ];
    for (var i = 0; i < typePats.length; i++) {
      var mt = titleClean.match(typePats[i]);
      if (mt) {
        rec.invoiceType = mt[1].replace(/\(/g, "（").replace(/\)/g, "）");
        break;
      }
    }
    if (!rec.invoiceType) rec.invoiceType = "电子发票";

    // 2. Invoice Code
    var mCode = fullText.match(/发票代码\s*[:：]\s*(\d{10,12})/);
    if (mCode) rec.invoiceCode = mCode[1];

    // 3. Invoice Number
    var mNum = fullText.match(/发票号码\s*[:：]\s*(\d{8,20})/);
    if (mNum) {
      rec.invoiceNumber = mNum[1];
    } else {
      var m20 = fullText.match(/\b(\d{20})\b/);
      if (m20) rec.invoiceNumber = m20[1];
    }

    // 4. Issue Date
    var mDate = fullText.match(/开票日期\s*[:：]\s*(\d{4}\s*[年\-/.]\s*\d{1,2}\s*[月\-/.]\s*\d{1,2}\s*日?)/);
    if (mDate) rec.issueDate = normalizeDate(mDate[1]);

    // Landmarks
    var yItemsHeader = null;
    var yHeji = null;
    var yJiashui = null;
    var yFooter = null;

    for (var j = 0; j < allLines.length; j++) {
      var lnObj = allLines[j];
      var ns = lnObj.text.replace(/\s+/g, "");
      if (
        yItemsHeader === null &&
        (ns.indexOf("货物或应税劳务") >= 0 ||
          (ns.indexOf("项目名称") >= 0 && (ns.indexOf("金额") >= 0 || ns.indexOf("税率") >= 0)))
      ) {
        yItemsHeader = lnObj.y;
      }
      if (yHeji === null && /合\s*计/.test(lnObj.text) && lnObj.text.indexOf("价税") === -1) {
        yHeji = lnObj.y;
      }
      if (yJiashui === null && ns.indexOf("价税合计") >= 0) {
        yJiashui = lnObj.y;
      }
      if (
        yFooter === null &&
        (ns.indexOf("开票人") >= 0 || ns.indexOf("收款人") >= 0) &&
        lnObj.y > pageH * 0.78
      ) {
        yFooter = lnObj.y;
      }
    }

    var topBandTop = pageH * 0.14;
    var topBandBottom = yItemsHeader !== null ? yItemsHeader - yTol : pageH * 0.42;

    // Detect if Seller block sits side-by-side with Buyer in top band (both 数电 & 2-column VAT PDFs)
    var topSellerX = null;
    for (var ts = 0; ts < tokens.length; ts++) {
      var tObj = tokens[ts];
      if (
        tObj.y0 >= topBandTop &&
        tObj.y0 <= topBandBottom &&
        tObj.x0 >= pageW * 0.42 &&
        (tObj.text.indexOf("销售方") >= 0 || tObj.text.indexOf("销") === 0)
      ) {
        if (topSellerX === null || tObj.x0 < topSellerX) topSellerX = tObj.x0;
      }
    }

    var isSideBySideLayout =
      compactText.indexOf("购买方信息") >= 0 ||
      compactText.indexOf("销售方信息") >= 0 ||
      topSellerX !== null ||
      (rec.invoiceNumber.length === 20 && !rec.invoiceCode);

    if (isSideBySideLayout) {
      var midX = topSellerX !== null ? Math.min(topSellerX - 2, pageW * 0.5) : pageW * 0.5;
      var buyerToks = tokens.filter(function (t) {
        return t.y0 >= topBandTop && t.y0 <= topBandBottom && t.x0 < midX;
      });
      var sellerToks = tokens.filter(function (t) {
        return t.y0 >= topBandTop && t.y0 <= topBandBottom && t.x0 >= midX;
      });
      var buyerInfo = extractPartyFromLines(
        groupTokensIntoLines(buyerToks, yTol, spaceGap).map(function (l) {
          return l.text;
        })
      );
      var sellerInfo = extractPartyFromLines(
        groupTokensIntoLines(sellerToks, yTol, spaceGap).map(function (l) {
          return l.text;
        })
      );
      rec.buyerName = buyerInfo.name;
      rec.buyerTaxId = buyerInfo.taxId;
      rec.sellerName = sellerInfo.name;
      rec.sellerTaxId = sellerInfo.taxId;

      var remTop = yJiashui !== null ? yJiashui + yTol : pageH * 0.72;
      var remBot = yFooter !== null ? yFooter - yTol : pageH * 0.94;
      var remToks = tokens.filter(function (t) {
        return t.y0 >= remTop && t.y0 <= remBot;
      });
      var remLines = groupTokensIntoLines(remToks, yTol, spaceGap)
        .map(function (l) {
          return cleanText(l.text.replace(/^备\s*注\s*[:：]?\s*/, ""));
        })
        .filter(function (s) {
          var c = s.replace(/\s+/g, "");
          return c !== "" && c !== "备注" && c !== "备" && c !== "注";
        });
      rec.remark = cleanText(remLines.join(" "));
    } else {
      var splitX = pageW * 0.58;
      var vBuyerToks = tokens.filter(function (t) {
        return t.y0 >= topBandTop && t.y0 <= topBandBottom && t.x0 < splitX;
      });
      var vBuyerInfo = extractPartyFromLines(
        groupTokensIntoLines(vBuyerToks, yTol, spaceGap).map(function (l) {
          return l.text;
        })
      );
      rec.buyerName = vBuyerInfo.name;
      rec.buyerTaxId = vBuyerInfo.taxId;

      var botTop = yJiashui !== null ? yJiashui + yTol : pageH * 0.7;
      var botBot = yFooter !== null ? yFooter - yTol : pageH * 0.94;
      var vSellerToks = tokens.filter(function (t) {
        return t.y0 >= botTop && t.y0 <= botBot && t.x0 < splitX;
      });
      var vSellerInfo = extractPartyFromLines(
        groupTokensIntoLines(vSellerToks, yTol, spaceGap).map(function (l) {
          return l.text;
        })
      );
      rec.sellerName = vSellerInfo.name;
      rec.sellerTaxId = vSellerInfo.taxId;

      var vRemToks = tokens.filter(function (t) {
        return t.y0 >= botTop && t.y0 <= botBot && t.x0 >= pageW * 0.62;
      });
      var vRemLines = groupTokensIntoLines(vRemToks, yTol, spaceGap)
        .map(function (l) {
          return cleanText(l.text.replace(/^备\s*注\s*[:：]?\s*/, ""));
        })
        .filter(function (s) {
          var c = s.replace(/\s+/g, "");
          return c !== "" && c !== "备注" && c !== "备" && c !== "注";
        });
      rec.remark = cleanText(vRemLines.join(" "));
    }

    // Fallback for single-line "备注：..." anywhere below 价税合计
    if (!rec.remark) {
      var mRem = fullText.match(/备\s*注\s*[:：]\s*([^\n]+)/);
      if (mRem) rec.remark = cleanText(mRem[1]);
    }

    // 6. Items & Tax Rate
    var itemTop = yItemsHeader !== null ? yItemsHeader + yTol : pageH * 0.42;
    var itemBot = yHeji !== null ? yHeji - yTol : pageH * 0.66;
    var itemToks = tokens.filter(function (t) {
      return t.y0 >= itemTop && t.y0 <= itemBot;
    });
    var itemLines = groupTokensIntoLines(itemToks, yTol, spaceGap);

    var specColX = pageW * 0.315;
    if (yItemsHeader !== null) {
      for (var st = 0; st < tokens.length; st++) {
        var tk = tokens[st];
        if (Math.abs(tk.y0 - yItemsHeader) <= yTol * 1.5 && (tk.text.indexOf("规格") >= 0 || tk.text.indexOf("型号") >= 0)) {
          specColX = tk.x0 - pageW * 0.01;
          break;
        }
      }
    }

    var itemNames = [];
    var rates = [];
    for (var m = 0; m < itemLines.length; m++) {
      var iLine = itemLines[m];
      var leftPart = cleanText(
        iLine.tokens
          .filter(function (t) {
            return t.x0 < specColX;
          })
          .map(function (t) {
            return t.text;
          })
          .join("")
      );
      if (leftPart && leftPart.indexOf("*") >= 0) {
        if (itemNames.indexOf(leftPart) === -1) itemNames.push(leftPart);
      } else if (
        leftPart &&
        !/^[\d.\-¥￥%\s]+$/.test(leftPart) &&
        leftPart.indexOf("合计") === -1 &&
        itemNames.length === 0
      ) {
        itemNames.push(leftPart);
      }

      var mRate = iLine.text.match(/(?:^|\s)(\d{1,2}(?:\.\d+)?%|免税|不征税|\*{3})/);
      if (mRate) {
        var rNorm = normalizeTaxRate(mRate[1]);
        if (rNorm && rates.indexOf(rNorm) === -1) rates.push(rNorm);
      }
    }
    if (itemNames.length === 0) {
      var stars = fullText.match(/\*[^*\s]+\*[^\s]+/g);
      if (stars) itemNames = stars;
    }
    rec.itemName = itemNames.join("；");
    rec.taxRate = rates.length === 1 ? rates[0] : rates.join("/");

    // 7. Totals (supports optional ¥/￥/\u0000 prefix for real-world Chinese PDFs)
    if (yHeji !== null) {
      var hejiStr = tokens
        .filter(function (t) {
          return Math.abs(t.y0 - yHeji) <= yTol * 1.6 && t.x0 > pageW * 0.45;
        })
        .sort(function (a, b) {
          return a.x0 - b.x0;
        })
        .map(function (t) {
          return t.text;
        })
        .join(" ");
      var nums = [];
      var numRe = /(?:[¥￥\u0000]\s*)?(-?\d+(?:,\d{3})*\.\d{2})\b/g;
      var nm;
      while ((nm = numRe.exec(hejiStr)) !== null) nums.push(nm[1]);
      if (nums.length >= 2) {
        rec.amountExclTax = parseMoney(nums[0]);
        rec.taxAmount = parseMoney(nums[nums.length - 1]);
      } else if (nums.length === 1) {
        rec.amountExclTax = parseMoney(nums[0]);
      }
    }

    if (yJiashui !== null) {
      var jsStr = tokens
        .filter(function (t) {
          return Math.abs(t.y0 - yJiashui) <= yTol * 1.6;
        })
        .sort(function (a, b) {
          return a.x0 - b.x0;
        })
        .map(function (t) {
          return t.text;
        })
        .join(" ");
      var mTot = jsStr.match(/(?:[（(]小写[）)]|[¥￥\u0000])\s*[¥￥\u0000]?\s*(-?\d+(?:,\d{3})*(?:\.\d{1,2})?)/);
      if (mTot) {
        rec.totalAmount = parseMoney(mTot[1]);
      } else {
        var jsNums = jsStr.match(/-?\d+(?:,\d{3})*\.\d{2}\b/g);
        if (jsNums && jsNums.length) rec.totalAmount = parseMoney(jsNums[jsNums.length - 1]);
      }
    }
    if (rec.totalAmount === 0) {
      var mTotG = fullText.match(/[（(]小写[）)]\s*[¥￥\u0000]?\s*(-?\d+(?:,\d{3})*(?:\.\d{1,2})?)/);
      if (mTotG) rec.totalAmount = parseMoney(mTotG[1]);
    }

    return finalizeRecord(rec);
  }

  // -------------------------------------------------------------------------
  // 3. PDF & OFD Drivers
  // -------------------------------------------------------------------------

  async function parsePdfBuffer(arrayBuffer, sourceFile, deps) {
    var pdfjsLib = (deps && deps.pdfjsLib) || (root && root.pdfjsLib);
    if (!pdfjsLib) {
      throw new Error("PDF.js library (pdfjsLib) is not loaded");
    }
    // IMPORTANT: Pass defensive copy bytes.slice() so PDF.js Web Worker
    // postMessage transfer NEVER detaches/neuters the caller's Uint8Array!
    var bytes = arrayBuffer instanceof Uint8Array ? arrayBuffer.slice() : new Uint8Array(arrayBuffer).slice();
    var loadingTask = pdfjsLib.getDocument({
      data: bytes,
      useWorkerFetch: false,
      isEvalSupported: false,
      disableFontFace: true,
      verbosity: 0
    });
    var pdf = await loadingTask.promise;
    var page = await pdf.getPage(1);
    var viewport = page.getViewport({ scale: 1.0 });
    var pageW = viewport.width;
    var pageH = viewport.height;
    var textContent = await page.getTextContent();

    var tokens = [];
    for (var i = 0; i < textContent.items.length; i++) {
      var item = textContent.items[i];
      var str = cleanText(item.str);
      if (!str) continue;
      var tx = item.transform; // [a, b, c, d, x, y]
      var x0 = tx[4];
      var h = Math.abs(tx[3]) || item.height || 10;
      var y0 = pageH - tx[5] - h * 0.2;
      var w = item.width || str.length * h * 0.6;
      tokens.push({ x0: x0, y0: y0, x1: x0 + w, y1: y0 + h, text: str });
    }
    if (pdf.destroy) {
      try {
        await pdf.destroy();
      } catch (_e) {}
    }
    return parseSpatialTokens(tokens, pageW, pageH, sourceFile, "PDF", "pdfjs_spatial");
  }

  async function parseOfdBuffer(arrayBuffer, sourceFile, deps) {
    var JSZipLib = (deps && deps.JSZip) || (root && root.JSZip);
    if (!JSZipLib) {
      throw new Error("JSZip library is not loaded");
    }
    var zip = await JSZipLib.loadAsync(arrayBuffer);
    var names = Object.keys(zip.files);

    // Read OFD.xml Title & CustomDatas first so Tier 1 attachments can also inherit Title
    var customMeta = {};
    var ofdTitle = "";
    var ofdKey = names.find(function (n) {
      return n.toLowerCase() === "ofd.xml";
    });
    if (ofdKey) {
      try {
        var ofdStr = await zip.files[ofdKey].async("string");
        var ofdTree = parseXmlTree(ofdStr);
        ofdTitle = findFirstText(ofdTree, ["Title"]);
        var cNodes = findAllNodes(ofdTree, ["CustomData"]);
        for (var c = 0; c < cNodes.length; c++) {
          var k = cleanText(cNodes[c].attrs.Name);
          var v = cleanText(cNodes[c].text);
          if (k && v) customMeta[k] = v;
        }
      } catch (_e) {}
    }

    // Tier 1: Attached structured invoice XML
    var attachCandidates = names.filter(function (n) {
      var nl = n.toLowerCase();
      return (
        nl.endsWith(".xml") &&
        (nl.indexOf("original_invoice") >= 0 ||
          nl.indexOf("einvoice") >= 0 ||
          nl.indexOf("/attachs/") >= 0 ||
          nl.indexOf("\\attachs\\") >= 0)
      );
    });
    for (var i = 0; i < attachCandidates.length; i++) {
      try {
        var xmlStr = await zip.files[attachCandidates[i]].async("string");
        var rec = parseXmlString(xmlStr, sourceFile, "OFD", "ofd_attach:" + attachCandidates[i]);
        if (rec.invoiceNumber || rec.sellerName) {
          if ((!rec.invoiceType || rec.invoiceType === "电子发票") && (customMeta["发票类型"] || ofdTitle)) {
            rec.invoiceType = customMeta["发票类型"] || ofdTitle;
          }
          return rec;
        }
      } catch (_e) {}
    }

    // Tier 3: Page Content.xml spatial TextObjects
    var pageW = 210;
    var pageH = 140;
    var docKey = names.find(function (n) {
      return n.toLowerCase().endsWith("document.xml");
    });
    if (docKey) {
      try {
        var docTree = parseXmlTree(await zip.files[docKey].async("string"));
        var pb = findFirstText(docTree, ["PhysicalBox"]);
        var parts = pb.split(/\s+/).map(parseFloat);
        if (parts.length === 4 && !isNaN(parts[2]) && !isNaN(parts[3])) {
          pageW = parts[2];
          pageH = parts[3];
        }
      } catch (_e) {}
    }

    var contentKeys = names
      .filter(function (n) {
        var nl = n.toLowerCase();
        return nl.endsWith("content.xml") && nl.indexOf("page") >= 0;
      })
      .sort();

    var tokens = [];
    if (contentKeys.length > 0) {
      var cStr = await zip.files[contentKeys[0]].async("string");
      var cTree = parseXmlTree(cStr);
      var textObjs = findAllNodes(cTree, ["TextObject"]);
      for (var t = 0; t < textObjs.length; t++) {
        var bStr = textObjs[t].attrs.Boundary || "";
        var bp = bStr.split(/\s+/).map(parseFloat);
        if (bp.length === 4 && !isNaN(bp[0])) {
          var codes = findAllNodes(textObjs[t], ["TextCode"]);
          var txt = cleanText(
            codes
              .map(function (cd) {
                return cd.text;
              })
              .join("")
          );
          if (txt) {
            tokens.push({
              x0: bp[0],
              y0: bp[1],
              x1: bp[0] + bp[2],
              y1: bp[1] + bp[3],
              text: txt
            });
          }
        }
      }
    }

    var rec3 = parseSpatialTokens(tokens, pageW, pageH, sourceFile, "OFD", "ofd_content_spatial");
    if (customMeta["发票类型"] && !rec3.invoiceType) rec3.invoiceType = customMeta["发票类型"];
    if (customMeta["发票代码"] && !rec3.invoiceCode) rec3.invoiceCode = customMeta["发票代码"];
    if (customMeta["发票号码"] && !rec3.invoiceNumber) rec3.invoiceNumber = customMeta["发票号码"];
    if (customMeta["开票日期"] && !rec3.issueDate) rec3.issueDate = normalizeDate(customMeta["开票日期"]);
    return rec3;
  }

  async function parseInvoiceBuffer(arrayBuffer, filename, deps) {
    var lower = String(filename || "").toLowerCase();
    if (lower.endsWith(".pdf")) {
      return await parsePdfBuffer(arrayBuffer, filename, deps);
    }
    if (lower.endsWith(".ofd")) {
      return await parseOfdBuffer(arrayBuffer, filename, deps);
    }
    if (lower.endsWith(".xml")) {
      var bytes = arrayBuffer instanceof Uint8Array ? arrayBuffer : new Uint8Array(arrayBuffer);
      var xmlStr = new TextDecoder("utf-8").decode(bytes);
      return parseXmlString(xmlStr, filename, "XML", "xml");
    }
    var bad = createEmptyRecord(filename, lower.split(".").pop().toUpperCase(), "unsupported");
    bad.warnings.push("不支持的文件格式，请上传 PDF / OFD / XML 电子发票");
    return bad;
  }

  function detectDuplicates(records) {
    var seen = Object.create(null);
    for (var i = 0; i < records.length; i++) {
      var rec = records[i];
      rec.isDuplicate = false;
      rec.duplicateOf = null;
      rec.duplicateStatus = "正常";
      var num = cleanText(rec.invoiceNumber);
      if (!num) continue;
      var code = cleanText(rec.invoiceCode);
      var key = code ? code + "_" + num : num;
      if (seen[key] !== undefined) {
        rec.isDuplicate = true;
        rec.duplicateOf = seen[key];
        rec.duplicateStatus = "重复发票 (同第" + seen[key] + "条)";
      } else {
        seen[key] = i + 1;
      }
    }
    return records;
  }

  function summarizeRecords(records) {
    var totalCount = records.length;
    var dupCount = 0;
    var grossExcl = 0;
    var grossTax = 0;
    var grossTotal = 0;
    var netExcl = 0;
    var netTax = 0;
    var netTotal = 0;
    var catMap = Object.create(null);

    for (var i = 0; i < records.length; i++) {
      var r = records[i];
      grossExcl += Number(r.amountExclTax) || 0;
      grossTax += Number(r.taxAmount) || 0;
      grossTotal += Number(r.totalAmount) || 0;
      if (r.isDuplicate) {
        dupCount++;
      } else {
        netExcl += Number(r.amountExclTax) || 0;
        netTax += Number(r.taxAmount) || 0;
        netTotal += Number(r.totalAmount) || 0;
        var cat = r.category || "其他费用";
        if (!catMap[cat]) {
          catMap[cat] = { category: cat, count: 0, amountExclTax: 0, taxAmount: 0, totalAmount: 0 };
        }
        catMap[cat].count += 1;
        catMap[cat].amountExclTax = Math.round((catMap[cat].amountExclTax + (Number(r.amountExclTax) || 0)) * 100) / 100;
        catMap[cat].taxAmount = Math.round((catMap[cat].taxAmount + (Number(r.taxAmount) || 0)) * 100) / 100;
        catMap[cat].totalAmount = Math.round((catMap[cat].totalAmount + (Number(r.totalAmount) || 0)) * 100) / 100;
      }
    }

    var categories = Object.keys(catMap)
      .map(function (k) {
        return catMap[k];
      })
      .sort(function (a, b) {
        return b.totalAmount - a.totalAmount;
      });

    return {
      totalCount: totalCount,
      validCount: totalCount - dupCount,
      duplicateCount: dupCount,
      grossExcl: Math.round(grossExcl * 100) / 100,
      grossTax: Math.round(grossTax * 100) / 100,
      grossTotal: Math.round(grossTotal * 100) / 100,
      netExcl: Math.round(netExcl * 100) / 100,
      netTax: Math.round(netTax * 100) / 100,
      netTotal: Math.round(netTotal * 100) / 100,
      categories: categories
    };
  }

  return {
    parseInvoiceBuffer: parseInvoiceBuffer,
    parsePdfBuffer: parsePdfBuffer,
    parseOfdBuffer: parseOfdBuffer,
    parseXmlString: parseXmlString,
    parseSpatialTokens: parseSpatialTokens,
    detectDuplicates: detectDuplicates,
    summarizeRecords: summarizeRecords,
    classifyCategory: classifyCategory,
    normalizeDate: normalizeDate,
    normalizeTaxRate: normalizeTaxRate,
    parseMoney: parseMoney
  };
});
