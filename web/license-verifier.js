/*!
 * 轻舟效率工坊 (QingZhou Tools) — Offline Ed25519 License Key Verifier v1
 * Public-key verification only (ZERO private key embedded).
 * Works 100% offline in file://, http://, https://, Node.js, and Cloudflare Workers.
 */
(function (root, factory) {
  var api = factory();
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.QZLicense = api;
    root.QZ_VERIFY_KEY = api.verify;
    root.QZ_PUBLIC_KEY_HEX = api.PUBLIC_KEY_HEX;
  }
})(typeof globalThis !== "undefined" ? globalThis : (typeof window !== "undefined" ? window : this), function () {
  "use strict";
  var PUBLIC_KEY_HEX = "7b146193768cb52fc54336fdd2398f703710e4d1e87b7a1e2f2bf6344cfad5d9";
  var VALID_SKUS = {
    LOT: "星耀年会 3D 专业版",
    INV: "票汇通专业版",
    OFF: "极速离线办公箱专业版",
    ALL: "轻舟效率工坊 全家桶专业版"
  };

  var B32_ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";
  var B32_MAP = Object.create(null);
  for (var _i = 0; _i < B32_ALPHABET.length; _i++) {
    B32_MAP[B32_ALPHABET[_i]] = _i;
  }

  // ---- Pure-JS SHA-512 (FIPS 180-4) using native BigInt ----
  var MASK64 = 0xffffffffffffffffn;
  var SHA512_K = [
    0x428a2f98d728ae22n, 0x7137449123ef65cdn, 0xb5c0fbcfec4d3b2fn, 0xe9b5dba58189dbbcn,
    0x3956c25bf348b538n, 0x59f111f1b605d019n, 0x923f82a4af194f9bn, 0xab1c5ed5da6d8118n,
    0xd807aa98a3030242n, 0x12835b0145706fben, 0x243185be4ee4b28cn, 0x550c7dc3d5ffb4e2n,
    0x72be5d74f27b896fn, 0x80deb1fe3b1696b1n, 0x9bdc06a725c71235n, 0xc19bf174cf692694n,
    0xe49b69c19ef14ad2n, 0xefbe4786384f25e3n, 0x0fc19dc68b8cd5b5n, 0x240ca1cc77ac9c65n,
    0x2de92c6f592b0275n, 0x4a7484aa6ea6e483n, 0x5cb0a9dcbd41fbd4n, 0x76f988da831153b5n,
    0x983e5152ee66dfabn, 0xa831c66d2db43210n, 0xb00327c898fb213fn, 0xbf597fc7beef0ee4n,
    0xc6e00bf33da88fc2n, 0xd5a79147930aa725n, 0x06ca6351e003826fn, 0x142929670a0e6e70n,
    0x27b70a8546d22ffcn, 0x2e1b21385c26c926n, 0x4d2c6dfc5ac42aedn, 0x53380d139d95b3dfn,
    0x650a73548baf63den, 0x766a0abb3c77b2a8n, 0x81c2c92e47edaee6n, 0x92722c851482353bn,
    0xa2bfe8a14cf10364n, 0xa81a664bbc423001n, 0xc24b8b70d0f89791n, 0xc76c51a30654be30n,
    0xd192e819d6ef5218n, 0xd69906245565a910n, 0xf40e35855771202an, 0x106aa07032bbd1b8n,
    0x19a4c116b8d2d0c8n, 0x1e376c085141ab53n, 0x2748774cdf8eeb99n, 0x34b0bcb5e19b48a8n,
    0x391c0cb3c5c95a63n, 0x4ed8aa4ae3418acbn, 0x5b9cca4f7763e373n, 0x682e6ff3d6b2b8a3n,
    0x748f82ee5defb2fcn, 0x78a5636f43172f60n, 0x84c87814a1f0ab72n, 0x8cc702081a6439ecn,
    0x90befffa23631e28n, 0xa4506cebde82bde9n, 0xbef9a3f7b2c67915n, 0xc67178f2e372532bn,
    0xca273eceea26619cn, 0xd186b8c721c0c207n, 0xeada7dd6cde0eb1en, 0xf57d4f7fee6ed178n,
    0x06f067aa72176fban, 0x0a637dc5a2c898a6n, 0x113f9804bef90daen, 0x1b710b35131c471bn,
    0x28db77f523047d84n, 0x32caab7b40c72493n, 0x3c9ebe0a15c9bebcn, 0x431d67c49c100d4cn,
    0x4cc5d4becb3e42b6n, 0x597f299cfc657e2an, 0x5fcb6fab3ad6faecn, 0x6c44198c4a475817n
  ];
  var SHA512_IV = [
    0x6a09e667f3bcc908n, 0xbb67ae8584caa73bn, 0x3c6ef372fe94f82bn, 0xa54ff53a5f1d36f1n,
    0x510e527fade682d1n, 0x9b05688c2b3e6c1fn, 0x1f83d9abfb41bd6bn, 0x5be0cd19137e2179n
  ];

  function rotr64(x, n) {
    return ((x >> BigInt(n)) | (x << BigInt(64 - n))) & MASK64;
  }

  function sha512(msg) {
    var len = msg.length;
    var bitLen = BigInt(len) * 8n;
    var paddedLen = ((len + 17 + 127) >> 7) << 7;
    var padded = new Uint8Array(paddedLen);
    padded.set(msg);
    padded[len] = 0x80;
    for (var i = 0; i < 8; i++) {
      padded[paddedLen - 1 - i] = Number((bitLen >> BigInt(i * 8)) & 0xffn);
    }

    var H = SHA512_IV.slice();
    var W = new Array(80);

    for (var off = 0; off < paddedLen; off += 128) {
      for (var t = 0; t < 16; t++) {
        var j = off + t * 8;
        W[t] =
          (BigInt(padded[j]) << 56n) | (BigInt(padded[j + 1]) << 48n) |
          (BigInt(padded[j + 2]) << 40n) | (BigInt(padded[j + 3]) << 32n) |
          (BigInt(padded[j + 4]) << 24n) | (BigInt(padded[j + 5]) << 16n) |
          (BigInt(padded[j + 6]) << 8n) | BigInt(padded[j + 7]);
      }
      for (var t2 = 16; t2 < 80; t2++) {
        var s0 = rotr64(W[t2 - 15], 1) ^ rotr64(W[t2 - 15], 8) ^ (W[t2 - 15] >> 7n);
        var s1 = rotr64(W[t2 - 2], 19) ^ rotr64(W[t2 - 2], 61) ^ (W[t2 - 2] >> 6n);
        W[t2] = (W[t2 - 16] + s0 + W[t2 - 7] + s1) & MASK64;
      }
      var a = H[0], b = H[1], c = H[2], d = H[3], e = H[4], f = H[5], g = H[6], h = H[7];
      for (var r = 0; r < 80; r++) {
        var S1 = rotr64(e, 14) ^ rotr64(e, 18) ^ rotr64(e, 41);
        var ch = (e & f) ^ ((~e & MASK64) & g);
        var temp1 = (h + S1 + ch + SHA512_K[r] + W[r]) & MASK64;
        var S0 = rotr64(a, 28) ^ rotr64(a, 34) ^ rotr64(a, 39);
        var maj = (a & b) ^ (a & c) ^ (b & c);
        var temp2 = (S0 + maj) & MASK64;
        h = g; g = f; f = e; e = (d + temp1) & MASK64;
        d = c; c = b; b = a; a = (temp1 + temp2) & MASK64;
      }
      H[0] = (H[0] + a) & MASK64; H[1] = (H[1] + b) & MASK64;
      H[2] = (H[2] + c) & MASK64; H[3] = (H[3] + d) & MASK64;
      H[4] = (H[4] + e) & MASK64; H[5] = (H[5] + f) & MASK64;
      H[6] = (H[6] + g) & MASK64; H[7] = (H[7] + h) & MASK64;
    }

    var out = new Uint8Array(64);
    for (var k = 0; k < 8; k++) {
      for (var bIdx = 0; bIdx < 8; bIdx++) {
        out[k * 8 + bIdx] = Number((H[k] >> BigInt((7 - bIdx) * 8)) & 0xffn);
      }
    }
    return out;
  }

  // ---- Pure-JS Ed25519 Verification (RFC 8032) using BigInt ----
  var P = (1n << 255n) - 19n;
  var L = (1n << 252n) + 27742317777372353535851937790883648493n;
  var D = 37095705934669439343138083508754565189542113879843219016388785533085940283555n;
  var D2 = (D * 2n) % P;
  var SQRT_M1 = 19681161376707505956807079304988542015446066515923890162744021073123829784752n;
  var BX = 15112221349535400772501151409588531511454012693041857206046113283949847762202n;
  var BY = 46316835694926478169428394003475163141307993866256225615783033603165251855960n;
  var BASE_POINT = [BX, BY, 1n, (BX * BY) % P];
  var ZERO_POINT = [0n, 1n, 1n, 0n];

  function mod(a) {
    var r = a % P;
    return r >= 0n ? r : r + P;
  }

  function modPow(base, exp) {
    var result = 1n;
    var b = mod(base);
    var e = exp;
    while (e > 0n) {
      if (e & 1n) result = (result * b) % P;
      b = (b * b) % P;
      e >>= 1n;
    }
    return result;
  }

  function pointAdd(p1, p2) {
    var A = mod((p1[1] - p1[0]) * (p2[1] - p2[0]));
    var B = mod((p1[1] + p1[0]) * (p2[1] + p2[0]));
    var C = mod(p1[3] * D2 * p2[3]);
    var DD = mod(p1[2] * 2n * p2[2]);
    var E = mod(B - A);
    var F = mod(DD - C);
    var G = mod(DD + C);
    var H = mod(B + A);
    return [mod(E * F), mod(G * H), mod(F * G), mod(E * H)];
  }

  function pointMul(point, scalar) {
    var acc = ZERO_POINT;
    var addend = point;
    var k = scalar;
    while (k > 0n) {
      if (k & 1n) acc = pointAdd(acc, addend);
      addend = pointAdd(addend, addend);
      k >>= 1n;
    }
    return acc;
  }

  function pointEqual(p1, p2) {
    return mod(p1[0] * p2[2] - p2[0] * p1[2]) === 0n &&
           mod(p1[1] * p2[2] - p2[1] * p1[2]) === 0n;
  }

  function leBytesToBigInt(bytes) {
    var res = 0n;
    for (var i = bytes.length - 1; i >= 0; i--) {
      res = (res << 8n) | BigInt(bytes[i]);
    }
    return res;
  }

  function decodePoint(bytes) {
    if (!bytes || bytes.length !== 32) return null;
    var copy = new Uint8Array(bytes);
    var xSign = (copy[31] >> 7) & 1;
    copy[31] &= 0x7f;
    var y = leBytesToBigInt(copy);
    if (y >= P) return null;
    var y2 = (y * y) % P;
    var u = mod(y2 - 1n);
    var v = mod(D * y2 + 1n);
    var v3 = mod(v * v * v);
    var v7 = mod(v3 * v3 * v);
    var x = mod(u * v3 * modPow(mod(u * v7), (P - 5n) >> 3n));
    var vx2 = mod(v * x * x);
    if (vx2 !== u) {
      if (vx2 === mod(-u)) {
        x = mod(x * SQRT_M1);
      } else {
        return null;
      }
    }
    if (x === 0n && xSign === 1) return null;
    if ((x & 1n) !== BigInt(xSign)) x = P - x;
    return [x, y, 1n, (x * y) % P];
  }

  function hexToBytes(hex) {
    if (typeof hex !== "string" || hex.length % 2 !== 0) return null;
    var out = new Uint8Array(hex.length / 2);
    for (var i = 0; i < out.length; i++) {
      out[i] = parseInt(hex.slice(i * 2, i * 2 + 2), 16);
    }
    return out;
  }

  function utf8ToBytes(str) {
    if (typeof TextEncoder !== "undefined") {
      return new TextEncoder().encode(str);
    }
    var out = [];
    for (var i = 0; i < str.length; i++) {
      var c = str.charCodeAt(i);
      if (c < 0x80) out.push(c);
      else if (c < 0x800) out.push(0xc0 | (c >> 6), 0x80 | (c & 0x3f));
      else out.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 0x3f), 0x80 | (c & 0x3f));
    }
    return new Uint8Array(out);
  }

  function ed25519Verify(signature, message, publicKeyBytes) {
    if (!signature || signature.length !== 64 || !publicKeyBytes || publicKeyBytes.length !== 32) {
      return false;
    }
    var A = decodePoint(publicKeyBytes);
    if (!A) return false;
    var Rbytes = signature.subarray(0, 32);
    var Sbytes = signature.subarray(32, 64);
    var R = decodePoint(Rbytes);
    if (!R) return false;
    var S = leBytesToBigInt(Sbytes);
    if (S >= L) return false;

    var buf = new Uint8Array(64 + message.length);
    buf.set(Rbytes, 0);
    buf.set(publicKeyBytes, 32);
    buf.set(message, 64);
    var h = sha512(buf);
    var k = leBytesToBigInt(h) % L;

    var lhs = pointMul(BASE_POINT, S);
    var rhs = pointAdd(R, pointMul(A, k));
    return pointEqual(lhs, rhs);
  }

  function decodeBase32(str) {
    var bits = 0;
    var value = 0;
    var out = [];
    for (var i = 0; i < str.length; i++) {
      var idx = B32_MAP[str[i]];
      if (idx === undefined) return null;
      value = (value << 5) | idx;
      bits += 5;
      if (bits >= 8) {
        out.push((value >>> (bits - 8)) & 0xff);
        bits -= 8;
      }
    }
    if (bits > 0 && (value & ((1 << bits) - 1)) !== 0) {
      return null;
    }
    return new Uint8Array(out);
  }

  var DEFAULT_PUBKEY_BYTES = hexToBytes(PUBLIC_KEY_HEX);

  function parseLicenseKey(rawKey) {
    if (typeof rawKey !== "string") return null;
    var compact = rawKey.trim().replace(/\s+/g, "").toUpperCase();
    if (!compact) return null;
    var parts = compact.split("-");
    if (parts.length < 4) return null;
    if (parts[0] !== "QZ") return null;
    var sku = parts[1];
    var keyId = parts[2];
    var sigB32 = parts.slice(3).join("");
    if (!VALID_SKUS[sku]) return { error: "invalid_sku", sku: sku };
    if (!/^[A-Z0-9]{8}$/.test(keyId)) return { error: "invalid_format" };
    if (sigB32.length !== 103 || !/^[A-Z2-7]{103}$/.test(sigB32)) {
      return { error: "invalid_format" };
    }
    return {
      sku: sku,
      keyId: keyId,
      sigB32: sigB32,
      normalizedKey: "QZ-" + sku + "-" + keyId + "-" + sigB32
    };
  }

  function verifyLicenseKey(rawKey, expectedSku, overridePubKeyHex) {
    var fail = function (reason, sku, keyId) {
      return {
        valid: false,
        sku: sku || null,
        keyId: keyId || null,
        isBundle: sku === "ALL",
        productName: (sku && VALID_SKUS[sku]) || null,
        normalizedKey: null,
        reason: reason
      };
    };

    if (typeof rawKey !== "string" || !rawKey.trim()) {
      return fail("empty");
    }

    var parsed = parseLicenseKey(rawKey);
    if (!parsed) return fail("invalid_format");
    if (parsed.error) return fail(parsed.error, parsed.sku);

    var expected = expectedSku ? String(expectedSku).trim().toUpperCase() : null;
    if (expected && parsed.sku !== expected && parsed.sku !== "ALL") {
      return fail("sku_mismatch", parsed.sku, parsed.keyId);
    }

    var sigBytes = decodeBase32(parsed.sigB32);
    if (!sigBytes || sigBytes.length !== 64) {
      return fail("invalid_format", parsed.sku, parsed.keyId);
    }

    var pubBytes = overridePubKeyHex ? hexToBytes(overridePubKeyHex) : DEFAULT_PUBKEY_BYTES;
    if (!pubBytes || pubBytes.length !== 32) {
      return fail("invalid_public_key", parsed.sku, parsed.keyId);
    }

    var message = utf8ToBytes("QINGZHOU:LICENSE:V1:" + parsed.sku + ":" + parsed.keyId);
    var ok = ed25519Verify(sigBytes, message, pubBytes);
    if (!ok) {
      return fail("invalid_signature", parsed.sku, parsed.keyId);
    }

    return {
      valid: true,
      sku: parsed.sku,
      keyId: parsed.keyId,
      isBundle: parsed.sku === "ALL",
      productName: VALID_SKUS[parsed.sku],
      normalizedKey: parsed.normalizedKey,
      reason: "ok"
    };
  }

  function verifyLicenseKeyAsync(rawKey, expectedSku, overridePubKeyHex) {
    return Promise.resolve(verifyLicenseKey(rawKey, expectedSku, overridePubKeyHex));
  }

  function storageKeyFor(sku) {
    return "qz_license_v1_" + String(sku || "ALL").toUpperCase();
  }

  function loadSavedLicense(expectedSku) {
    try {
      if (typeof localStorage === "undefined") return verifyLicenseKey("", expectedSku);
      var specific = localStorage.getItem(storageKeyFor(expectedSku));
      if (specific) {
        var r1 = verifyLicenseKey(specific, expectedSku);
        if (r1.valid) return r1;
      }
      var bundle = localStorage.getItem(storageKeyFor("ALL"));
      if (bundle) {
        var r2 = verifyLicenseKey(bundle, expectedSku);
        if (r2.valid) return r2;
      }
    } catch (_e) {}
    return verifyLicenseKey("", expectedSku);
  }

  function activateAndSave(rawKey, expectedSku) {
    var result = verifyLicenseKey(rawKey, expectedSku);
    if (result.valid) {
      try {
        if (typeof localStorage !== "undefined") {
          localStorage.setItem(storageKeyFor(result.sku === "ALL" ? "ALL" : (expectedSku || result.sku)), result.normalizedKey);
        }
      } catch (_e) {}
    }
    return result;
  }

  function clearSavedLicense(expectedSku) {
    try {
      if (typeof localStorage !== "undefined") {
        localStorage.removeItem(storageKeyFor(expectedSku));
        if (!expectedSku || expectedSku === "ALL") {
          localStorage.removeItem(storageKeyFor("ALL"));
        }
      }
    } catch (_e) {}
  }

  var api = {
    PUBLIC_KEY_HEX: PUBLIC_KEY_HEX,
    SKUS: VALID_SKUS,
    parseKey: parseLicenseKey,
    verify: verifyLicenseKey,
    verifySync: verifyLicenseKey,
    verifyAsync: verifyLicenseKeyAsync,
    loadSaved: loadSavedLicense,
    activate: activateAndSave,
    clear: clearSavedLicense,
    _ed25519Verify: ed25519Verify,
    _sha512: sha512
  };
  return api;
});
