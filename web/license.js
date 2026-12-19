/**
 * 票汇通 (PiaoHuiTong) — Isolated License & Edition Controller
 *
 * Cleanly isolates:
 * - Free Web Demo limits (up to 5 invoices per batch; Excel + duplicate check unlocked)
 * - Pro features (Unlimited batch, Auto-Renamer ZIP, A4 2-up/4-up PDF imposition)
 * - Cryptographic Ed25519 offline license verification via window.QZ_VERIFY_KEY / window.QZLicense
 * - Store upgrade CTA placeholder: https://qingzhou-tools.moyushe.workers.dev/buy?sku=INV
 */
(function (root, factory) {
  var api = factory(root);
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.PHTLicense = api;
  }
})(typeof globalThis !== "undefined" ? globalThis : (typeof window !== "undefined" ? window : this), function (root) {
  "use strict";

  var PRODUCT_SKU = "INV";
  var FREE_BATCH_LIMIT = 5;
  var STORE_URL = "https://qingzhou-tools.moyushe.workers.dev/buy?sku=INV";

  function isDesktopOrOfflinePro() {
    if (!root) return false;
    return root.PHT_EDITION === "pro" || root.PHT_EDITION === "desktop";
  }

  function getVerifier() {
    if (root && typeof root.QZ_VERIFY_KEY === "function") {
      return {
        verify: function (key) {
          return root.QZ_VERIFY_KEY(key, PRODUCT_SKU);
        },
        activate: function (key) {
          if (root.QZLicense && typeof root.QZLicense.activate === "function") {
            return root.QZLicense.activate(key, PRODUCT_SKU);
          }
          var res = root.QZ_VERIFY_KEY(key, PRODUCT_SKU);
          if (res && res.valid && typeof localStorage !== "undefined") {
            try {
              localStorage.setItem("qz_license_v1_" + PRODUCT_SKU, res.normalizedKey || key.trim());
            } catch (_e) {}
          }
          return res;
        },
        loadSaved: function () {
          if (root.QZLicense && typeof root.QZLicense.loadSaved === "function") {
            return root.QZLicense.loadSaved(PRODUCT_SKU);
          }
          try {
            if (typeof localStorage !== "undefined") {
              var k = localStorage.getItem("qz_license_v1_" + PRODUCT_SKU) || localStorage.getItem("qz_license_v1_ALL");
              if (k) return root.QZ_VERIFY_KEY(k, PRODUCT_SKU);
            }
          } catch (_e) {}
          return { valid: false, reason: "empty" };
        },
        clear: function () {
          if (root.QZLicense && typeof root.QZLicense.clear === "function") {
            root.QZLicense.clear(PRODUCT_SKU);
            root.QZLicense.clear("ALL");
          } else if (typeof localStorage !== "undefined") {
            try {
              localStorage.removeItem("qz_license_v1_" + PRODUCT_SKU);
              localStorage.removeItem("qz_license_v1_ALL");
            } catch (_e) {}
          }
        }
      };
    }
    return null;
  }

  function getStatus() {
    if (isDesktopOrOfflinePro()) {
      return {
        isPro: true,
        edition: root.PHT_EDITION === "desktop" ? "桌面专业版 EXE" : "离线专业版",
        sku: PRODUCT_SKU,
        keyId: "OFFLINE-PRO",
        isBundle: false,
        freeLimit: Infinity,
        storeUrl: STORE_URL
      };
    }
    var verifier = getVerifier();
    if (verifier) {
      var saved = verifier.loadSaved();
      if (saved && saved.valid) {
        return {
          isPro: true,
          edition: saved.isBundle ? "全家桶专业版已激活" : "票汇通专业版已激活",
          sku: saved.sku,
          keyId: saved.keyId,
          isBundle: Boolean(saved.isBundle),
          freeLimit: Infinity,
          storeUrl: STORE_URL
        };
      }
    }
    return {
      isPro: false,
      edition: "免费在线体验版（单批限 5 张）",
      sku: null,
      keyId: null,
      isBundle: false,
      freeLimit: FREE_BATCH_LIMIT,
      storeUrl: STORE_URL
    };
  }

  function verifyKey(rawKey) {
    var verifier = getVerifier();
    if (!verifier) {
      return { valid: false, reason: "verifier_missing", message: "未加载离线授权验证模块" };
    }
    var res = verifier.verify(rawKey);
    res.message = mapReasonMessage(res.reason, res.productName);
    return res;
  }

  function activateKey(rawKey) {
    var verifier = getVerifier();
    if (!verifier) {
      return { valid: false, reason: "verifier_missing", message: "未加载离线授权验证模块" };
    }
    var res = verifier.activate(rawKey);
    res.message = mapReasonMessage(res.reason, res.productName);
    return res;
  }

  function deactivate() {
    var verifier = getVerifier();
    if (verifier) verifier.clear();
  }

  function mapReasonMessage(reason, productName) {
    switch (reason) {
      case "ok":
        return "激活成功！已解锁 " + (productName || "票汇通专业版") + " 全部功能";
      case "empty":
        return "请输入授权密钥（格式：QZ-INV-XXXXXXXX-... 或 QZ-ALL-...）";
      case "invalid_format":
        return "密钥格式不正确，请完整复制购买后获得的授权密钥";
      case "invalid_sku":
      case "sku_mismatch":
        return "该密钥不适用于「票汇通」，请确认使用 QZ-INV 或 QZ-ALL 全家桶密钥";
      case "invalid_signature":
        return "密钥签名校验失败，请检查是否多复制了空格或漏掉字符";
      default:
        return "密钥验证未通过（" + (reason || "unknown") + "）";
    }
  }

  function canUseFeature(feature) {
    var status = getStatus();
    if (status.isPro) return true;
    // Free tier includes parsing up to 5 invoices, duplicate check, and full formatted Excel export!
    if (feature === "parse" || feature === "excel" || feature === "duplicate") return true;
    // Pro features: unlimited batch, auto-renamer ZIP, A4 2-up/4-up PDF imposition
    return false;
  }

  function getStoreUrl() {
    return STORE_URL;
  }

  return {
    PRODUCT_SKU: PRODUCT_SKU,
    FREE_BATCH_LIMIT: FREE_BATCH_LIMIT,
    getStatus: getStatus,
    verifyKey: verifyKey,
    activateKey: activateKey,
    deactivate: deactivate,
    canUseFeature: canUseFeature,
    getStoreUrl: getStoreUrl
  };
});
