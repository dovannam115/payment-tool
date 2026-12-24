// The second check site: kiemtrahoadon.vn (M-invoice), no CAPTCHA for an XML upload.
// Upload the XML -> the site gives the result an id -> open the result page -> one A4 PDF of it.
// The site was behind a login from 12/2026 and open again on 24/12/2026: if the login comes back,
// the note says so and the user switches to hoadon.online.
const { PDFDocument } = require('pdf-lib');
const path = require('path');
const fs = require('fs');

const SITE = 'https://kiemtrahoadon.vn/';
const LOGIN = 'trang đòi đăng nhập, chuyển sang hoadon.online rồi Kiểm tra lại';

// Upload one XML, return the id of its result
async function upload(ctx, file) {
  const page = await ctx.newPage();
  try {
    for (let attempt = 1; ; attempt++) {                     // the site can be briefly slow or throttled
      try {
        await page.goto(SITE, { waitUntil: 'domcontentloaded', timeout: 60000 });
        if (/\/login/i.test(page.url())) throw new Error(LOGIN);
        await page.locator('input[type=file][accept=".xml"]').setInputFiles(file, { timeout: 30000 });
        await page.waitForSelector('iframe[src*="xml-info?id="]', { state: 'attached', timeout: 30000 });
        const m = (await page.getAttribute('iframe[src*="xml-info?id="]', 'src') || '').match(/id=([0-9a-zA-Z]+)/);
        if (!m) throw new Error('no invoice id');
        return m[1];
      } catch (e) {
        if (/\/login/i.test(page.url())) throw new Error(LOGIN);
        if (attempt >= 3) throw e;
        await page.waitForTimeout(1000 * attempt);
      }
    }
  } finally { await page.close().catch(() => {}); }
}

// "TÌNH TRẠNG HOẠT ĐỘNG CỦA MST" -> "Người bán:" block -> "Trạng thái: ..." ('' while not loaded yet).
// Only the SELLER line: the buyer (PVI) line often fills in first, so the whole page saying
// "đang hoạt động" does not mean the seller has been read.
function sellerStatus() {
  const sec = document.body.innerText.split(/TÌNH TRẠNG HOẠT ĐỘNG CỦA MST/i)[1] || '';
  const seller = (sec.split(/Người mua:/i)[0].split(/Người bán:/i)[1]) || '';
  const m = seller.match(/Trạng thái:[ \t]*([^\n]*)/i);      // blank on the site -> '' -> Unknown, never the next line
  return m ? m[1].trim() : '';
}

// The support chat draws itself again after being removed: hide it with a style rule as well
const WIDGETS = '[sbz-plugin-type],.widget-layout,.widget-container,.chat-button--white-bg,' +
  'iframe[src*="subiz"],iframe[src*="tawk"],[id*="tawk"],.tawk-min-container';
async function hideWidgets(rp) {
  await rp.addStyleTag({ content: WIDGETS + '{display:none !important;visibility:hidden !important}' }).catch(() => {});
  await rp.evaluate(sel => document.querySelectorAll(sel).forEach(e => e.remove()), WIDGETS).catch(() => {});
}

// The site's grey loading veil comes back for late requests; printed while it is up, the PDF is greyed out
function loadingUp() {
  if (document.body.classList.contains('loading')) return true;
  return [...document.querySelectorAll('.app-loading,.loader')].some(e => {
    const s = getComputedStyle(e), r = e.getBoundingClientRect();
    return s.display !== 'none' && s.visibility !== 'hidden' && parseFloat(s.opacity) > 0 && r.width > 0 && r.height > 0;
  });
}
async function waitLoaded(rp) {
  const t0 = Date.now();
  for (let clear = 0; Date.now() - t0 < 30000;) {            // gone 1s in a row: the veil blinks between requests
    clear = await rp.evaluate(loadingUp).catch(() => false) ? 0 : clear + 1;
    if (clear >= 4) return;
    await rp.waitForTimeout(250);
  }
  // still spinning after 30s: hide the veil so the result underneath is readable
  await rp.addStyleTag({ content: '.app-loading,.loader{display:none !important}' }).catch(() => {});
}

async function openResult(rp, id) {
  await rp.goto(`${SITE}#/xml-info?id=${id}&excludeTawk=Y`, { waitUntil: 'domcontentloaded', timeout: 60000 });
  // up to 3 loads: the tax-code section says "couldn't fetch" when the tax office is throttling
  for (let attempt = 1; ; attempt++) {
    await rp.waitForFunction(() => /\/login/i.test(location.href) || /KẾT QUẢ KIỂM TRA/i.test(document.body.innerText),
      null, { timeout: 30000 });
    if (/\/login/i.test(rp.url())) throw new Error(LOGIN);
    await rp.evaluate(() => document.fonts.ready).catch(() => {});             // the check marks are an icon font
    await rp.waitForFunction(`(${sellerStatus})() !== '' || /Không lấy được thông tin mã số thuế/i.test(document.body.innerText)`,
      null, { timeout: 15000 }).catch(() => {});
    if (attempt >= 3 || !await rp.evaluate(() => /Không lấy được thông tin mã số thuế/i.test(document.body.innerText))) break;
    await rp.waitForTimeout(1200 * attempt);
    await rp.reload({ waitUntil: 'domcontentloaded', timeout: 60000 });
  }
  await waitLoaded(rp);
  await hideWidgets(rp);
  await rp.addStyleTag({ content: '@media print{html,body,*{-webkit-print-color-adjust:exact !important;print-color-adjust:exact !important;}}' }).catch(() => {});
}

// ALWAYS one A4 page: shrink the scale until the PDF has a single page
async function onePage(ctx, rp) {
  const client = await ctx.newCDPSession(rp);
  try {
    for (let scale = 0.9; ; scale = Math.round((scale - (scale > 0.5 ? 0.05 : 0.1)) * 100) / 100) {
      const { data } = await client.send('Page.printToPDF', {
        printBackground: true, scale, paperWidth: 8.27, paperHeight: 11.69,
        marginTop: 0.3, marginBottom: 0.3, marginLeft: 0.3, marginRight: 0.3,
      });
      const buf = Buffer.from(data, 'base64');
      if (scale <= 0.1 || (await PDFDocument.load(buf)).getPageCount() <= 1) return buf;
    }
  } finally { await client.detach().catch(() => {}); }
}

// valid or not = what the site says; the signature result from this PC only goes into the note
function verdict(text, local) {
  const status = /Không hợp lệ/i.test(text) ? 'INVALID' : /Hợp lệ/i.test(text) ? 'VALID' : '?';
  const notes = local.state !== 'VALID' ? ['chữ ký số (máy): ' + local.note] : [];
  notes.push('M-invoice: ' + (status === 'VALID' ? 'hợp lệ' : status === 'INVALID' ? 'KHÔNG hợp lệ' : 'không rõ'));
  return { status, note: notes.join('; ') };
}

async function checkMinvoice(ctx, rec, printer, outDir, companyState) {
  try {
    const id = await upload(ctx, rec.path);
    for (let attempt = 1; ; attempt++) {
      const rp = await ctx.newPage();
      try {
        await openResult(rp, id);
        const v = verdict(await rp.evaluate(() => document.body.innerText), rec.local);
        if (printer.mode === 'pdf') {
          const out = path.join(outDir, `${path.basename(rec.file, path.extname(rec.file))}.pdf`);
          fs.writeFileSync(out, await onePage(ctx, rp)); rec.out = out;
        } else { await rp.evaluate(() => window.print()); await rp.waitForTimeout(2500); rec.out = 'printed'; }
        rec.status = v.status; rec.note = v.note;
        // read last: the seller line can fill in while the PDF is made, so log and PDF agree
        rec.taxStatus = await rp.evaluate(sellerStatus).catch(() => ''); rec.company = companyState(rec.taxStatus);
        return rec;
      } catch (e) { if (attempt >= 2 || e.message === LOGIN) throw e; }
      finally { await rp.close().catch(() => {}); }
    }
  } catch (e) {
    rec.status = 'ERROR';
    rec.note = `M-invoice: ${e.message.split('\n')[0]} | chữ ký số: ${rec.local.state} - ${rec.local.note}`;
  }
  return rec;
}

module.exports = { checkMinvoice, verdict };
