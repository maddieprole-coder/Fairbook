/*
 * Opens password-protected .xlsx files in the browser (Excel 2010+ "Encrypt with Password",
 * ECMA-376 Agile Encryption). Nothing leaves the machine: the password and the file stay in memory.
 * Usage: await OfficeDecrypt.decrypt(XLSX.CFB, uint8array, password) -> Uint8Array (a normal .xlsx zip)
 */
(function (root) {
  'use strict';
  var subtle = (typeof crypto !== 'undefined' && crypto.subtle) ? crypto.subtle : null;

  // ---------- SHA-512 (synchronous, so 100,000 key-stretching rounds take ~0.1 s) ----------
  var K = [
    0x428a2f98, 0xd728ae22, 0x71374491, 0x23ef65cd, 0xb5c0fbcf, 0xec4d3b2f, 0xe9b5dba5, 0x8189dbbc, 0x3956c25b, 0xf348b538, 0x59f111f1, 0xb605d019, 0x923f82a4, 0xaf194f9b, 0xab1c5ed5, 0xda6d8118,
    0xd807aa98, 0xa3030242, 0x12835b01, 0x45706fbe, 0x243185be, 0x4ee4b28c, 0x550c7dc3, 0xd5ffb4e2, 0x72be5d74, 0xf27b896f, 0x80deb1fe, 0x3b1696b1, 0x9bdc06a7, 0x25c71235, 0xc19bf174, 0xcf692694,
    0xe49b69c1, 0x9ef14ad2, 0xefbe4786, 0x384f25e3, 0x0fc19dc6, 0x8b8cd5b5, 0x240ca1cc, 0x77ac9c65, 0x2de92c6f, 0x592b0275, 0x4a7484aa, 0x6ea6e483, 0x5cb0a9dc, 0xbd41fbd4, 0x76f988da, 0x831153b5,
    0x983e5152, 0xee66dfab, 0xa831c66d, 0x2db43210, 0xb00327c8, 0x98fb213f, 0xbf597fc7, 0xbeef0ee4, 0xc6e00bf3, 0x3da88fc2, 0xd5a79147, 0x930aa725, 0x06ca6351, 0xe003826f, 0x14292967, 0x0a0e6e70,
    0x27b70a85, 0x46d22ffc, 0x2e1b2138, 0x5c26c926, 0x4d2c6dfc, 0x5ac42aed, 0x53380d13, 0x9d95b3df, 0x650a7354, 0x8baf63de, 0x766a0abb, 0x3c77b2a8, 0x81c2c92e, 0x47edaee6, 0x92722c85, 0x1482353b,
    0xa2bfe8a1, 0x4cf10364, 0xa81a664b, 0xbc423001, 0xc24b8b70, 0xd0f89791, 0xc76c51a3, 0x0654be30, 0xd192e819, 0xd6ef5218, 0xd6990624, 0x5565a910, 0xf40e3585, 0x5771202a, 0x106aa070, 0x32bbd1b8,
    0x19a4c116, 0xb8d2d0c8, 0x1e376c08, 0x5141ab53, 0x2748774c, 0xdf8eeb99, 0x34b0bcb5, 0xe19b48a8, 0x391c0cb3, 0xc5c95a63, 0x4ed8aa4a, 0xe3418acb, 0x5b9cca4f, 0x7763e373, 0x682e6ff3, 0xd6b2b8a3,
    0x748f82ee, 0x5defb2fc, 0x78a5636f, 0x43172f60, 0x84c87814, 0xa1f0ab72, 0x8cc70208, 0x1a6439ec, 0x90befffa, 0x23631e28, 0xa4506ceb, 0xde82bde9, 0xbef9a3f7, 0xb2c67915, 0xc67178f2, 0xe372532b,
    0xca273ece, 0xea26619c, 0xd186b8c7, 0x21c0c207, 0xeada7dd6, 0xcde0eb1e, 0xf57d4f7f, 0xee6ed178, 0x06f067aa, 0x72176fba, 0x0a637dc5, 0xa2c898a6, 0x113f9804, 0xbef90dae, 0x1b710b35, 0x131c471b,
    0x28db77f5, 0x23047d84, 0x32caab7b, 0x40c72493, 0x3c9ebe0a, 0x15c9bebc, 0x431d67c4, 0x9c100d4c, 0x4cc5d4be, 0xcb3e42b6, 0x597f299c, 0xfc657e2a, 0x5fcb6fab, 0x3ad6faec, 0x6c44198c, 0x4a475817
  ];
  var W = new Int32Array(160);
  function sha512(msg) {
    var h = [0x6a09e667, 0xf3bcc908, 0xbb67ae85, 0x84caa73b, 0x3c6ef372, 0xfe94f82b, 0xa54ff53a, 0x5f1d36f1,
      0x510e527f, 0xade682d1, 0x9b05688c, 0x2b3e6c1f, 0x1f83d9ab, 0xfb41bd6b, 0x5be0cd19, 0x137e2179];
    var len = msg.length, padLen = ((len + 17 + 127) >> 7) << 7;
    var m = new Uint8Array(padLen);
    m.set(msg); m[len] = 0x80;
    var bits = len * 8;
    m[padLen - 1] = bits & 0xff; m[padLen - 2] = (bits >>> 8) & 0xff; m[padLen - 3] = (bits >>> 16) & 0xff; m[padLen - 4] = (bits >>> 24) & 0xff;
    m[padLen - 5] = Math.floor(bits / 0x100000000) & 0xff;
    for (var off = 0; off < padLen; off += 128) {
      for (var i = 0; i < 32; i++) { var j = off + i * 4; W[i] = (m[j] << 24) | (m[j + 1] << 16) | (m[j + 2] << 8) | m[j + 3]; }
      for (i = 16; i < 80; i++) {
        var xh = W[(i - 15) * 2], xl = W[(i - 15) * 2 + 1];
        var s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7);
        var s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));
        xh = W[(i - 2) * 2]; xl = W[(i - 2) * 2 + 1];
        var s1h = ((xh >>> 19) | (xl << 13)) ^ ((xl >>> 29) | (xh << 3)) ^ (xh >>> 6);
        var s1l = ((xl >>> 19) | (xh << 13)) ^ ((xh >>> 29) | (xl << 3)) ^ ((xl >>> 6) | (xh << 26));
        var l = (s0l >>> 0) + (s1l >>> 0) + (W[(i - 7) * 2 + 1] >>> 0) + (W[(i - 16) * 2 + 1] >>> 0);
        var hh = s0h + s1h + W[(i - 7) * 2] + W[(i - 16) * 2] + Math.floor(l / 0x100000000);
        W[i * 2] = hh | 0; W[i * 2 + 1] = l | 0;
      }
      var ah = h[0], al = h[1], bh = h[2], bl = h[3], ch = h[4], cl = h[5], dh = h[6], dl = h[7];
      var eh = h[8], el = h[9], fh = h[10], fl = h[11], gh = h[12], gl = h[13], hh2 = h[14], hl = h[15];
      for (i = 0; i < 80; i++) {
        var S1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
        var S1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
        var chh = (eh & fh) ^ (~eh & gh), chl = (el & fl) ^ (~el & gl);
        var t1l = (hl >>> 0) + (S1l >>> 0) + (chl >>> 0) + (K[i * 2 + 1] >>> 0) + (W[i * 2 + 1] >>> 0);
        var t1h = hh2 + S1h + chh + K[i * 2] + W[i * 2] + Math.floor(t1l / 0x100000000);
        var S0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
        var S0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
        var mjh = (ah & bh) ^ (ah & ch) ^ (bh & ch), mjl = (al & bl) ^ (al & cl) ^ (bl & cl);
        var t2l = (S0l >>> 0) + (mjl >>> 0);
        var t2h = S0h + mjh + Math.floor(t2l / 0x100000000);
        hh2 = gh; hl = gl; gh = fh; gl = fl; fh = eh; fl = el;
        var nel = (dl >>> 0) + (t1l >>> 0); eh = (dh + t1h + Math.floor(nel / 0x100000000)) | 0; el = nel | 0;
        dh = ch; dl = cl; ch = bh; cl = bl; bh = ah; bl = al;
        var nal = (t1l >>> 0) + (t2l >>> 0); ah = (t1h + t2h + Math.floor(nal / 0x100000000)) | 0; al = nal | 0;
      }
      var add = [ah, al, bh, bl, ch, cl, dh, dl, eh, el, fh, fl, gh, gl, hh2, hl];
      for (i = 0; i < 16; i += 2) {
        var lo = (h[i + 1] >>> 0) + (add[i + 1] >>> 0);
        h[i] = (h[i] + add[i] + Math.floor(lo / 0x100000000)) | 0; h[i + 1] = lo | 0;
      }
    }
    var out = new Uint8Array(64);
    for (i = 0; i < 16; i++) { out[i * 4] = (h[i] >>> 24) & 0xff; out[i * 4 + 1] = (h[i] >>> 16) & 0xff; out[i * 4 + 2] = (h[i] >>> 8) & 0xff; out[i * 4 + 3] = h[i] & 0xff; }
    return out;
  }

  function concat(a, b) { var o = new Uint8Array(a.length + b.length); o.set(a); o.set(b, a.length); return o; }
  function u32le(n) { return new Uint8Array([n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff]); }
  function b64(s) { var bin = atob(s), o = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) o[i] = bin.charCodeAt(i); return o; }
  function utf16le(s) { var o = new Uint8Array(s.length * 2); for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i); o[i * 2] = c & 0xff; o[i * 2 + 1] = c >>> 8; } return o; }
  function fit(buf, n, padByte) { if (buf.length >= n) return buf.slice(0, n); var o = new Uint8Array(n); o.fill(padByte); o.set(buf); return o; }
  function eq(a, b) { if (a.length !== b.length) return false; for (var i = 0; i < a.length; i++) if (a[i] !== b[i]) return false; return true; }

  // AES-CBC without padding (WebCrypto only does PKCS#7, so add a synthetic padding block)
  async function aesCbcDecryptNoPad(keyBytes, iv, data) {
    var key = await subtle.importKey('raw', keyBytes, { name: 'AES-CBC' }, false, ['encrypt', 'decrypt']);
    var last = data.slice(data.length - 16);
    var pad = new Uint8Array(16).fill(16);
    var extra = new Uint8Array(await subtle.encrypt({ name: 'AES-CBC', iv: last }, key, pad)).slice(0, 16);
    var plain = await subtle.decrypt({ name: 'AES-CBC', iv: iv }, key, concat(data, extra));
    return new Uint8Array(plain);
  }

  function parseInfo(info) {
    var major = info[0] | (info[1] << 8), minor = info[2] | (info[3] << 8);
    if (!(major === 4 && minor === 4)) {
      throw new Error('This workbook uses an older Excel encryption type (' + major + '.' + minor + '). Open it in Excel, remove the password (File › Info › Protect Workbook › Encrypt with Password) and drop it in again.');
    }
    var xml = new TextDecoder('utf-8').decode(info.slice(8));
    function attrs(tag) {
      var m = xml.match(new RegExp('<(?:\\w+:)?' + tag + '\\b([^>]*)>'));
      if (!m) return null;
      var o = {}; m[1].replace(/(\w+)="([^"]*)"/g, function (_, k, v) { o[k] = v; }); return o;
    }
    var kd = attrs('keyData'), ek = attrs('encryptedKey');
    if (!kd || !ek) throw new Error('Unrecognised encryption header.');
    return { keyData: kd, encKey: ek };
  }

  async function decrypt(CFB, bytes, password) {
    if (!subtle) throw new Error('This browser cannot decrypt files here. Open the page over https (e.g. GitHub Pages) or remove the password in Excel.');
    var cfb = CFB.read(bytes, { type: 'array' });
    var infoE = CFB.find(cfb, 'EncryptionInfo'), pkgE = CFB.find(cfb, 'EncryptedPackage');
    if (!infoE || !pkgE) throw new Error('This file is not a password-protected Excel workbook.');
    var info = parseInfo(Uint8Array.from(infoE.content));
    var kd = info.keyData, ek = info.encKey;
    var hashName = String(ek.hashAlgorithm || 'SHA512').toUpperCase().replace('-', '');
    var H;
    if (hashName === 'SHA512') H = function (x) { return Promise.resolve(sha512(x)); };
    else {
      var algo = { SHA1: 'SHA-1', SHA256: 'SHA-256', SHA384: 'SHA-384' }[hashName];
      if (!algo) throw new Error('Unsupported hash ' + hashName);
      H = async function (x) { return new Uint8Array(await subtle.digest(algo, x)); };
    }
    var salt = b64(ek.saltValue), spin = parseInt(ek.spinCount, 10) || 100000;
    var keyBytes = (parseInt(ek.keyBits, 10) || 256) / 8, hashSize = parseInt(ek.hashSize, 10) || 64;
    var h = await H(concat(salt, utf16le(password)));
    if (hashName === 'SHA512') { for (var i = 0; i < spin; i++) h = sha512(concat(u32le(i), h)); }
    else { for (var j = 0; j < spin; j++) h = await H(concat(u32le(j), h)); }
    async function derive(block) { return fit(await H(concat(h, new Uint8Array(block))), keyBytes, 0x36); }

    // password check
    var vIn = await aesCbcDecryptNoPad(await derive([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]), salt, b64(ek.encryptedVerifierHashInput));
    var vHash = await aesCbcDecryptNoPad(await derive([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]), salt, b64(ek.encryptedVerifierHashValue));
    var calc = await H(vIn.slice(0, parseInt(ek.saltSize, 10) || 16));
    if (!eq(calc.slice(0, hashSize), vHash.slice(0, hashSize))) { var e = new Error('Wrong password'); e.code = 'BAD_PASSWORD'; throw e; }

    var secret = (await aesCbcDecryptNoPad(await derive([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]), salt, b64(ek.encryptedKeyValue))).slice(0, (parseInt(kd.keyBits, 10) || 256) / 8);
    var pkg = Uint8Array.from(pkgE.content);
    var size = pkg[0] + pkg[1] * 256 + pkg[2] * 65536 + pkg[3] * 16777216 + (pkg[4] + pkg[5] * 256) * 4294967296;
    var dataSalt = b64(kd.saltValue), blockSize = parseInt(kd.blockSize, 10) || 16;
    var out = new Uint8Array(size), pos = 0;
    for (var seg = 0, off = 8; off < pkg.length && pos < size; seg++, off += 4096) {
      var chunk = pkg.slice(off, Math.min(off + 4096, pkg.length));
      if (chunk.length % 16) chunk = chunk.slice(0, chunk.length - (chunk.length % 16));
      var iv = fit(await H(concat(dataSalt, u32le(seg))), blockSize, 0x36);
      var plain = await aesCbcDecryptNoPad(secret, iv, chunk);
      var take = Math.min(plain.length, size - pos);
      out.set(plain.slice(0, take), pos); pos += take;
    }
    return out;
  }

  // ---------- putting the password back on ----------
  // Agile encryption (AES-256, SHA-512), as Excel does it. The new file reuses the container of the
  // password-protected original, so everything Excel keeps around the encrypted workbook stays the same.
  function rnd(n) { var o = new Uint8Array(n); crypto.getRandomValues(o); return o; }
  function b64e(u8) { var s = ''; for (var i = 0; i < u8.length; i++) s += String.fromCharCode(u8[i]); return btoa(s); }
  async function aesCbcEncryptNoPad(keyBytes, iv, data) {
    var key = await subtle.importKey('raw', keyBytes, { name: 'AES-CBC' }, false, ['encrypt']);
    var padded = data.length % 16 ? concat(data, new Uint8Array(16 - data.length % 16)) : data;
    return new Uint8Array(await subtle.encrypt({ name: 'AES-CBC', iv: iv }, key, padded)).slice(0, padded.length);
  }
  async function encrypt(CFB, plain, password, original) {
    if (!subtle) throw new Error('This browser cannot put the password back on here. Open the page over https (e.g. GitHub Pages).');
    var H = function (x) { return sha512(x); };
    var keySalt = rnd(16), pwSalt = rnd(16), secret = rnd(32), verifier = rnd(16), hmacKey = rnd(64);
    var h = H(concat(pwSalt, utf16le(password)));
    for (var i = 0; i < 100000; i++) h = H(concat(u32le(i), h));
    var derive = function (block) { return fit(H(concat(h, new Uint8Array(block))), 32, 0x36); };
    var ivFor = function (block) { return fit(H(concat(keySalt, new Uint8Array(block))), 16, 0x36); };
    // the workbook, in 4096-byte pieces
    var size = plain.length, parts = [new Uint8Array([size & 0xff, (size >>> 8) & 0xff, (size >>> 16) & 0xff, (size >>> 24) & 0xff, 0, 0, 0, 0])];
    for (var seg = 0, off = 0; off < size; seg++, off += 4096) {
      parts.push(await aesCbcEncryptNoPad(secret, fit(H(concat(keySalt, u32le(seg))), 16, 0x36), plain.slice(off, Math.min(off + 4096, size))));
    }
    var total = parts.reduce(function (t, p) { return t + p.length; }, 0), pkg = new Uint8Array(total), pos = 0;
    parts.forEach(function (p) { pkg.set(p, pos); pos += p.length; });
    var hk = await subtle.importKey('raw', hmacKey, { name: 'HMAC', hash: 'SHA-512' }, false, ['sign']);
    var hmac = new Uint8Array(await subtle.sign('HMAC', hk, pkg));
    var encHmacKey = await aesCbcEncryptNoPad(secret, ivFor([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6]), hmacKey);
    var encHmacVal = await aesCbcEncryptNoPad(secret, ivFor([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33]), hmac);
    var encVerIn = await aesCbcEncryptNoPad(derive([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]), pwSalt, verifier);
    var encVerHash = await aesCbcEncryptNoPad(derive([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]), pwSalt, H(verifier));
    var encKey = await aesCbcEncryptNoPad(derive([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]), pwSalt, secret);
    var common = 'blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"';
    var xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">' +
      '<keyData saltSize="16" ' + common + ' saltValue="' + b64e(keySalt) + '"/>' +
      '<dataIntegrity encryptedHmacKey="' + b64e(encHmacKey) + '" encryptedHmacValue="' + b64e(encHmacVal) + '"/>' +
      '<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="100000" saltSize="16" ' + common +
      ' saltValue="' + b64e(pwSalt) + '" encryptedVerifierHashInput="' + b64e(encVerIn) + '" encryptedVerifierHashValue="' + b64e(encVerHash) + '" encryptedKeyValue="' + b64e(encKey) + '"/></keyEncryptor></keyEncryptors></encryption>';
    var info = concat(new Uint8Array([4, 0, 4, 0, 0x40, 0, 0, 0]), new TextEncoder().encode(xml));
    var cfb = CFB.read(original, { type: 'array' });
    var infoE = CFB.find(cfb, 'EncryptionInfo'), pkgE = CFB.find(cfb, 'EncryptedPackage');
    if (!infoE || !pkgE) throw new Error('The original is not a password-protected workbook.');
    infoE.content = info; infoE.size = info.length;
    pkgE.content = pkg; pkgE.size = pkg.length;
    return new Uint8Array(CFB.write(cfb, { type: 'array', fileType: 'cfb' }));
  }

  function isEncrypted(CFB, bytes) {
    if (!(bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0)) return false;
    try { var c = CFB.read(bytes, { type: 'array' }); return !!CFB.find(c, 'EncryptedPackage'); } catch (e) { return false; }
  }

  var api = { decrypt: decrypt, encrypt: encrypt, isEncrypted: isEncrypted, sha512: sha512 };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.OfficeDecrypt = api;
})(typeof window !== 'undefined' ? window : this);
