/*
 * Offline check of the digital signatures inside a Vietnamese e-invoice XML (TT78 / ND123).
 * Source of app/invoice_check/xml-sig.js (that file = this + xml-crypto, @xmldom/xmldom, xpath, bundled
 * with esbuild so it ships with the code update, which skips node_modules).
 *
 * Why: the tax portal's "Đọc hóa đơn XML" and hoadon.online both print "Signature Valid" even when the
 * invoice was edited after signing (tested 16/12/2026: total +1đ, seller tax ID changed). Here the content
 * is hashed again and compared with what the seller signed.
 *
 * verifyXml(text) -> { state: 'VALID'|'INVALID'|'?', note, signers: [{ role, ok, who, mst, issuer, time }] }
 * Bundled packages, all MIT licence: xml-crypto 6.4.0, @xmldom/xmldom 0.8.15, xpath 0.0.33.
 * Does NOT check revocation or the chain up to the national root CA (needs the network / the CA lists).
 */
const { SignedXml } = require('xml-crypto');
const { DOMParser } = require('@xmldom/xmldom');
const xpath = require('xpath');
const { X509Certificate } = require('crypto');
const crypto = require("crypto");

const DS = 'http://www.w3.org/2000/09/xmldsig#';
const sel = (q, n) => xpath.select(q, n);
const one = (q, n) => xpath.select1(q, n);
const base10 = (m) => String(m || '').replace(/\D/g, '').slice(0, 10);

// Some signing tools (e.g. EASYCA) write the hash name inside the RSA signature without the empty
// "parameters" field. RFC 8017 9.2 allows both forms and Windows accepts both; OpenSSL, which
// xml-crypto uses, only the long one, so a correct invoice came out "chữ ký không khớp" (21/12/2026).
// When the normal check fails, open the signature with the public key and accept it only if it
// holds exactly the SHA hash of what was signed, in the short form.
const OID = { sha1: "06052b0e03021a", sha256: "0609608648016503040201", sha512: "0609608648016503040203" };
const RSA = {
  "http://www.w3.org/2000/09/xmldsig#rsa-sha1": "sha1",
  "http://www.w3.org/2001/04/xmldsig-more#rsa-sha256": "sha256",
  "http://www.w3.org/2001/04/xmldsig-more#rsa-sha512": "sha512",
};
function shortFormMatch(hash, material, key, sigB64) {
  let raw;
  try { raw = crypto.publicDecrypt({ key: crypto.createPublicKey(key), padding: crypto.constants.RSA_PKCS1_PADDING }, Buffer.from(String(sigB64), "base64")); }
  catch { return false; }
  const tlv = (tag, body) => Buffer.concat([Buffer.from([tag, body.length]), body]);
  const digest = crypto.createHash(hash).update(material).digest();
  return raw.equals(tlv(0x30, Buffer.concat([tlv(0x30, Buffer.from(OID[hash], "hex")), tlv(0x04, digest)])));
}
function acceptShortForm(sx) {
  for (const [uri, hash] of Object.entries(RSA)) {
    const Base = sx.SignatureAlgorithms[uri];
    if (!Base) continue;
    // xml-crypto sets verifySignature in the constructor, so it is wrapped there, not overridden
    sx.SignatureAlgorithms[uri] = class extends Base {
      constructor() {
        super();
        const verify = this.verifySignature;
        this.verifySignature = (material, key, sig, ...rest) => {
          if (typeof rest[0] === "function") return verify(material, key, sig, ...rest);
          return verify(material, key, sig) === true || shortFormMatch(hash, material, key, sig);
        };
      }
    };
  }
  return sx;
}

function roleOf(sig) {
  for (let n = sig.parentNode; n && n.nodeName; n = n.parentNode) {
    if (n.localName === 'NBan') return 'seller';
    if (n.localName === 'CQT') return 'tax';
    if (n.localName === 'NMua') return 'buyer';
  }
  return 'other';
}

function certOf(sig) {
  const b64 = one(".//*[local-name()='X509Certificate']", sig)?.textContent.replace(/\s/g, '');
  if (!b64) return null;
  try { return { pem: `-----BEGIN CERTIFICATE-----\n${b64.match(/.{1,64}/g).join('\n')}\n-----END CERTIFICATE-----`, x: new X509Certificate(Buffer.from(b64, 'base64')) }; }
  catch { return null; }
}

function verifyXml(text) {
  let doc;
  const errors = [];
  try {
    // xmldom 0.8: errors go to errorHandler (default prints to the console)
    const push = (m) => errors.push(m);
    doc = new DOMParser({ errorHandler: { warning: () => {}, error: push, fatalError: push } }).parseFromString(text, 'text/xml');
  } catch (e) { return { state: 'INVALID', note: 'file XML hỏng: ' + e.message, signers: [] }; }
  if (!doc?.documentElement || errors.length) return { state: 'INVALID', note: 'file XML hỏng' + (errors[0] ? ': ' + String(errors[0]).slice(0, 80) : ''), signers: [] };

  const root = doc.documentElement;
  const dl = sel("/*/*[local-name()='DLHDon']", doc)[0];
  const sellerMst = one("string(/*/*[local-name()='DLHDon']/*[local-name()='NDHDon']/*[local-name()='NBan']/*[local-name()='MST'])", doc);
  const sigs = sel(`//*[local-name()='Signature' and namespace-uri()='${DS}']`, doc);
  if (!sigs.length) return { state: '?', note: 'hóa đơn không có chữ ký số', signers: [] };

  const signers = [], problems = [], unsure = [];
  for (const s of sigs) {
    const role = roleOf(s);
    const who = role === 'seller' ? 'người bán' : role === 'tax' ? 'cơ quan thuế' : role === 'buyer' ? 'người mua' : 'chữ ký';
    const c = certOf(s);
    const info = { role, ok: false, who: '', mst: '', issuer: '', time: '' };
    signers.push(info);
    if (!c) { problems.push(`${who}: không có chứng thư số`); continue; }
    info.who = (c.x.subject.match(/CN=([^\n]*)/) || [])[1] || '';
    info.mst = (c.x.subject.match(/MST:([0-9-]+)/) || [])[1] || '';
    info.issuer = (c.x.issuer.match(/CN=([^\n]*)/) || [])[1] || '';
    info.time = one(`string(.//*[local-name()='SigningTime'])`, s).trim();

    // content hash + signature value
    const sx = acceptShortForm(new SignedXml({ publicCert: c.pem, getCertFromKeyInfo: () => null }));
    let ok = false, why = '';
    try {
      sx.loadSignature(s);
      ok = sx.checkSignature(text);
    } catch (e) { why = e.message; }
    // an algorithm this check does not know says nothing about the invoice: not INVALID, just not checked
    if (!ok && /not supported/i.test(why)) { unsure.push(`${who}: kiểu chữ ký tool chưa kiểm tra được (${why.slice(0, 100)})`); continue; }
    if (!ok) {
      const refErr = (sx.getReferences?.() || []).some(r => r.validationError);
      problems.push(`${who}: ` + (refErr || /digest/i.test(why) ? 'nội dung đã bị sửa sau khi ký' : 'chữ ký không khớp' + (why ? ` (${why.slice(0, 80)})` : '')));
      continue;
    }
    // the seller's signature must cover the invoice itself (DLHDon), not some other element
    if (role === 'seller' && root.localName === 'HDon') {
      const id = dl?.getAttribute('Id');
      const uris = sx.getReferences().map(r => r.uri);
      // URI="" signs the whole file, DLHDon included (only when no transform, e.g. XPath, can leave a part out)
      const whole = sx.getReferences().some((r) => r.uri === "" && r.transforms.every((a) => /enveloped-signature$|c14n/i.test(a)));
      if (!dl || !whole && (!id || !uris.includes("#" + id) && !uris.includes(id))) { problems.push('người bán: chữ ký không bao phần nội dung hóa đơn'); continue; }
      if (!whole && sel(`//*[@Id='${id.replace(/'/g, '')}']`, doc).length !== 1) { problems.push('người bán: trùng Id phần nội dung (file bị chèn)'); continue; }
    }
    // the certificate was valid when it signed
    const t = info.time ? new Date(info.time.replace(/(\+\d\d:\d\d|Z)?$/, m => m || '+07:00')) : null;
    if (t && !isNaN(t) && (t < new Date(c.x.validFrom) || t > new Date(c.x.validTo))) {
      problems.push(`${who}: chứng thư số hết hạn / chưa hiệu lực lúc ký (${c.x.validFrom} - ${c.x.validTo})`); continue;
    }
    // the seller's certificate belongs to the seller on the invoice
    if (role === 'seller' && info.mst && sellerMst && base10(info.mst) !== base10(sellerMst)) {
      problems.push(`người bán: chứng thư số của MST ${info.mst}, hóa đơn ghi MST ${sellerMst}`); continue;
    }
    info.ok = true;
  }

  if (root.localName === 'HDon' && !signers.some(x => x.role === 'seller')) problems.push('không có chữ ký số của người bán');
  if (problems.length) return { state: 'INVALID', note: problems.join('; '), signers };
  if (unsure.length) return { state: "?", note: unsure.join("; "), signers };
  const parts = signers.map(x => x.role === 'tax' ? 'cơ quan thuế' : x.role === 'seller' ? 'người bán' : x.role === 'buyer' ? 'người mua' : 'khác');
  return { state: 'VALID', note: 'chữ ký số đúng, nội dung không bị sửa (' + parts.join(' + ') + ')', signers };
}

module.exports = { verifyXml };

// node xml-sig.js a.xml b.xml ...  -> one line per file
if (require.main === module) {
  const fs = require('fs');
  for (const f of process.argv.slice(2)) {
    const r = verifyXml(fs.readFileSync(f, 'utf8'));
    console.log(`${r.state.padEnd(7)} ${f.split(/[\\/]/).pop()}  ${r.note}`);
  }
}
