/*
 * BATCH INVOICE CHECK & PRINT  —  hoadon.online (Mắt Bão), or kiemtrahoadon.vn (M-invoice) with --site minvoice
 * -----------------------------------------------------------------
 * For each XML in a folder: check its digital signature ON THIS PC (xml-sig.js) -> upload it to
 * hoadon.online (no CAPTCHA, fully automatic) -> PDF of the result block, printed the way the site's
 * own "In" button prints it, 4 pages per A4 sheet, nothing added -> log.csv.
 * The site says "HÓA ĐƠN HỢP LỆ" even for an XML edited after signing (tested 16/12/2026), so the
 * signature result from this PC has the last word in log.csv.
 * kiemtrahoadon.vn (minvoice.js) was behind a login in 12/2026, open again since 24/12/2026. The tax portal
 * hoadondientu.gdt.gov.vn needs a typed CAPTCHA per invoice and was dropped in 3.4.2.
 *
 * Usage:
 *   node check-print.js                              (ask printer + folder)
 *   node check-print.js "D:\\Invoices"               (folder given)
 *   node check-print.js "D:\\Invoices" --pdf         (print to PDF, no prompt)
 *   node check-print.js "D:\\Invoices" --jobs 8      (8 files in parallel)
 *   node check-print.js "D:\\Invoices" --printer "HPB3812A.lan (HP LaserJet Pro MFP 4103)"
 *   node check-print.js "D:\\Invoices" --simplex     (1-sided; default is 2-sided)
 */
const { chromium } = require('playwright-core'); // core = no browser download; uses system Edge
const { execFileSync } = require('child_process');
const { PDFDocument } = require('pdf-lib');
const { verifyXml } = require('./xml-sig');       // offline signature check (bundled, no install)
const { checkMinvoice } = require('./minvoice');  // the other site, --site minvoice
const readline = require('readline');
const path = require('path');
const os = require('os');
const fs = require('fs');

const PDF_PRINTER = 'Microsoft Print to PDF';

// ---------- PowerShell helpers ----------
function ps(cmd) {
  return execFileSync('powershell', ['-NoProfile', '-NonInteractive', '-Command', cmd], { encoding: 'utf8', windowsHide: true }).trim();
}
const getDefaultPrinter = () => ps("(Get-CimInstance Win32_Printer | Where-Object {$_.Default}).Name");
const setDefaultPrinter = (name) => ps(`(New-Object -ComObject WScript.Network).SetDefaultPrinter('${name.replace(/'/g, "''")}')`);
// folder picker via wscript.exe (GUI host = NO black console window ever); path returned through a temp file
function pickFolderDialog() {
  try {
    const outFile = path.join(os.tmpdir(), `ic_folder_${process.pid}.txt`);
    const vbs = path.join(os.tmpdir(), `ic_pick_${process.pid}.vbs`);
    fs.writeFileSync(vbs,
      'Set fso=CreateObject("Scripting.FileSystemObject")\r\n' +
      'Set sh=CreateObject("Shell.Application")\r\n' +
      'Set f=sh.BrowseForFolder(0,"Select the folder with invoice XML files",&H10&,"")\r\n' +
      'p=""\r\n' +
      'If Not (f Is Nothing) Then p=f.Self.Path\r\n' +
      // 3rd arg True = write the file as Unicode (UTF-16), so Vietnamese paths survive
      'Set ts=fso.CreateTextFile("' + outFile.replace(/\\/g, '\\\\') + '",True,True)\r\n' +
      'ts.Write p\r\nts.Close\r\n');
    execFileSync('wscript.exe', ['//nologo', vbs]); // wscript = GUI host (no console); no windowsHide or the dialog gets hidden
    const p = fs.existsSync(outFile) ? fs.readFileSync(outFile, 'utf16le').replace(/^﻿/, '').trim() : '';
    try { fs.unlinkSync(vbs); fs.unlinkSync(outFile); } catch {}
    return p || null;
  } catch { return null; }
}
function ask(q) {
  const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
  return new Promise(r => rl.question(q, a => { rl.close(); r(a.trim()); }));
}

// ---------- parallel pool, keeps result order ----------
async function runPool(items, worker, concurrency) {
  const results = new Array(items.length);
  let idx = 0;
  const run = async (slot) => {
    while (idx < items.length) {
      const i = idx++;
      results[i] = await worker(items[i], i, slot);
    }
  };
  await Promise.all(Array.from({ length: Math.min(concurrency, items.length) }, (_, s) => run(s)));
  return results;
}

// in-place progress bar (one line, redrawn). label is 6 chars for alignment.
function drawBar(label, done, total) {
  const w = 24;
  const filled = total ? Math.round(w * done / total) : w;
  const pct = total ? Math.round(100 * done / total) : 100;
  const bar = '\x1b[36m' + '█'.repeat(filled) + '\x1b[90m' + '░'.repeat(w - filled) + '\x1b[0m';
  const cnt = `${String(done).padStart(String(total).length)}/${total}`;
  process.stdout.write(`\r  ${label} ${bar} ${cnt} ${String(pct).padStart(3)}%`);
  if (done >= total) process.stdout.write('\n');
}

function parseArgs() {
  const a = process.argv.slice(2), o = { folder: null, printer: null, pdf: false, jobs: 5, jobsSet: false, simplex: false, site: 'hoadon' };
  for (let i = 0; i < a.length; i++) {
    if (a[i] === '--pdf') o.pdf = true;
    else if (a[i] === '--simplex') o.simplex = true;           // 1-sided (default is 2-sided)
    else if (a[i] === '--printer') o.printer = a[++i];
    else if (a[i] === '--site') o.site = a[++i] === 'minvoice' ? 'minvoice' : 'hoadon';
    else if (a[i] === '--jobs') { o.jobs = parseInt(a[++i], 10) || 5; o.jobsSet = true; }
    else if (!a[i].startsWith('--')) o.folder = a[i];
  }
  return o;
}

function choosePrinter(opt) {
  // Default = export PDF. Direct printing only when --printer "name" is given.
  if (opt.printer && !/print to pdf/i.test(opt.printer)) return { name: opt.printer, mode: 'physical' };
  return { name: PDF_PRINTER, mode: 'pdf' };
}

// merge the per-invoice PDFs (in file order) into one _All.pdf for one-shot printing.
// Each invoice is normally 1 page. If one still spills to an odd count > 1, pad it
// with a blank page so, when printed 2-sided, the next invoice starts on a fresh sheet.
async function mergePdfs(outFiles, outPath) {
  const merged = await PDFDocument.create();
  for (const f of outFiles) {
    const src = await PDFDocument.load(fs.readFileSync(f));
    const pages = await merged.copyPages(src, src.getPageIndices());
    pages.forEach(p => merged.addPage(p));
    if (pages.length > 1 && pages.length % 2 === 1) { // odd multi-page -> add a blank page
      const last = pages[pages.length - 1];
      merged.addPage([last.getWidth(), last.getHeight()]);
    }
  }
  fs.writeFileSync(outPath, await merged.save());
}

// seller (NBan) name + tax ID and the invoice number straight from the XML; the 2nd <NBan> is the signature block
function infoFromXml(file) {
  const o = { name: '', mst: '', shdon: '' };
  try {
    const x = fs.readFileSync(file, 'utf8');
    for (const m of x.matchAll(/<NBan>([\s\S]*?)<\/NBan>/g)) {
      const ten = m[1].match(/<Ten>([^<]*)<\/Ten>/), mst = m[1].match(/<MST>([^<]*)<\/MST>/);
      if (ten || mst) { o.name = ten ? ten[1].trim() : ''; o.mst = mst ? mst[1].trim() : ''; break; }
    }
    const s = x.match(/<SHDon>\s*0*(\d+)\s*<\/SHDon>/);
    if (s) o.shdon = s[1];
  } catch {}
  return o;
}

// "Trạng thái" of the seller -> Active / Inactive / Unknown.
// Active = "NNT đang hoạt động (...)" or "NNT đã chuyển cơ quan thuế quản lý"; every other status
// (closed tax ID, stopped, suspended, not at registered address, pending bankruptcy) = Inactive.
function companyState(status) {
  if (!status) return 'Unknown';
  return /đang hoạt động|chuyển cơ quan thuế/i.test(status) ? 'Active' : 'Inactive';
}

// ---------- hoadon.online (Mắt Bão): automatic, no CAPTCHA ----------
// Upload the XML, wait for the result block #ViewHoaDonDauVao, print it the way the site's own
// "In" link does (its printView(): the same block alone in a blank page) -> same look as printing by hand.
const ONLINE = 'https://hoadon.online/';
const TRACKERS = /google-analytics|googletagmanager|doubleclick|facebook|fbcdn|hotjar|clarity\.ms|tiktok|zalo|lottie|youtube|chatbot|tawk|subiz/i;
async function onlineCheck(page, rec) {
  if (!page._icLight) {
    // the page only has to read the XML: skip pictures, fonts and trackers (~140 files a load);
    // the print page loads its own pictures
    page._icLight = true;
    await page.route('**/*', r => {
      const q = r.request();
      return ['image', 'font', 'media'].includes(q.resourceType()) || TRACKERS.test(q.url()) ? r.abort() : r.continue();
    });
  }
  const view = () => page.evaluate(() => document.getElementById('ViewHoaDonDauVao')?.innerText || '');
  // the page stays open between invoices: clear the last result, then upload the next file
  if (!page.url().startsWith(ONLINE) || !(await page.locator('#file').count()))
    await page.goto(ONLINE, { waitUntil: 'domcontentloaded', timeout: 60000 });
  await page.evaluate(() => { const v = document.getElementById('ViewHoaDonDauVao'); if (v) v.innerHTML = ''; const f = document.getElementById('file'); if (f) f.value = ''; });
  await page.locator('#file').setInputFiles(rec.path, { timeout: 30000 });
  await page.waitForFunction(() => /Tại thời điểm kiểm tra/i.test(document.getElementById('ViewHoaDonDauVao')?.innerText || ''),
    null, { timeout: 60000 });
  // some lines (company status, signature info) fill in a moment later: wait until the text stops changing
  let last = '', same = 0;
  for (let k = 0; k < 40 && same < 2; k++) {
    await page.waitForTimeout(250);
    const t = await view();
    same = t === last ? same + 1 : 0; last = t;
  }
  return page.evaluate(() => {
    const v = document.getElementById('ViewHoaDonDauVao');
    let html = v.innerHTML;                                  // same edits as the site's printView()
    html = html.replace('width: 100%; display: flex;', '');
    html = html.replace('id="inv-view" style="width: 50%;"', 'id="inv-view" style="width: 100%;"');
    html = html.replace('id="inv-check" style="width: 50%;"', 'id="inv-check" style="width: 100%;"');
    return { html, text: v.innerText };
  });
}

// read the site's verdict = the status. The signature result from this PC (xml-sig.js) is only noted:
// the site says "HÓA ĐƠN HỢP LỆ" even for an XML edited after signing (tested 16/12/2026), but Nam
// chose (21/12/2026) that the check PDF alone decides, so the tool never contradicts the printed sheet.
function onlineVerdict(text, local) {
  const line = re => (text.match(re) || [])[1]?.trim() || '';
  const site = /HÓA ĐƠN KHÔNG HỢP LỆ/i.test(text) ? 'INVALID' : /HÓA ĐƠN HỢP LỆ/i.test(text) ? 'VALID' : '?';
  const misses = [...new Set((text.match(/Không trùng [^\n\t|]+/gi) || []).map(x => x.trim()))];
  const diffs = (text.match(/^[ \t]*Có sự chênh lệch/gm) || []).length;   // not the "Không có sự chênh lệch" lines
  const taxStatus = line(/Tình trạng Doanh nghiệp:[ \t]*([^\n]*)/i);
  // Nam 21/12/2026: valid or not = what the check PDF (the site) says, nothing else.
  // The signature result from this PC only goes into the note (log.csv), it does not change the status.
  const status = site;
  const notes = [];
  if (local.state !== 'VALID') notes.push('chữ ký số (máy): ' + local.note);
  notes.push('hoadon.online: ' + (site === 'VALID' ? 'hợp lệ' : site === 'INVALID' ? 'KHÔNG hợp lệ' : 'không rõ'));
  if (misses.length) notes.push(misses.join(', '));
  if (diffs) notes.push(`${diffs} dòng tiền có chênh lệch`);
  return { status, note: notes.join('; '), taxStatus };
}

// "Pages per sheet: 4": the pages of one PDF go 2 x 2 on A4 sheets, left to right, top to bottom
async function fourUp(buf) {
  const src = await PDFDocument.load(buf);
  const out = await PDFDocument.create();
  const pages = await out.embedPages(src.getPages());
  const W = 595.28, H = 841.89, M = 14, G = 8;               // A4 in points, sheet margin, gap
  const cw = (W - 2 * M - G) / 2, ch = (H - 2 * M - G) / 2;
  for (let k = 0; k < pages.length; k += 4) {
    const sheet = out.addPage([W, H]);
    pages.slice(k, k + 4).forEach((pg, n) => {
      const sc = Math.min(cw / pg.width, ch / pg.height), w = pg.width * sc, h = pg.height * sc;
      const x = M + (n % 2) * (cw + G) + (cw - w) / 2;
      const y = H - M - (Math.floor(n / 2) + 1) * ch - Math.floor(n / 2) * G + (ch - h) / 2;
      sheet.drawPage(pg, { x, y, width: w, height: h });
    });
  }
  return Buffer.from(await out.save());
}

// the PDF holds only what the site returned: nothing added or changed on it
// (the signature result from this PC goes to log.csv / Check_Log only)
async function printOnline(ctx, rec, html, printer, outDir) {
  const pp = await ctx.newPage();
  try {
    await pp.setContent(`<html><head><base href="${ONLINE}"><title></title></head><body>${html}</body></html>`,
      { waitUntil: 'load', timeout: 30000 }).catch(() => {});
    if (printer.mode === 'pdf') {
      const out = path.join(outDir, `${path.basename(rec.file, path.extname(rec.file))}.pdf`);
      const client = await ctx.newCDPSession(pp);
      // as the site's "In" button prints it: background graphics off (no watermark, no icons)
      const { data } = await client.send('Page.printToPDF', {
        printBackground: false, scale: 1, paperWidth: 8.27, paperHeight: 11.69,
        marginTop: 0.4, marginBottom: 0.4, marginLeft: 0.4, marginRight: 0.4,
      });
      await client.detach().catch(() => {});
      fs.writeFileSync(out, await fourUp(Buffer.from(data, 'base64')));
      rec.out = out;
    } else {
      await pp.evaluate(() => window.print()); await pp.waitForTimeout(2500); rec.out = 'printed';
    }
  } finally { await pp.close().catch(() => {}); }
}

async function checkOnline(ctx, page, rec, printer, outDir) {
  try {
    let res;
    for (let attempt = 1; ; attempt++) {
      try { res = await onlineCheck(page, rec); break; }
      catch (e) { if (attempt >= 2) throw e; await page.goto('about:blank').catch(() => {}); }
    }
    const v = onlineVerdict(res.text, rec.local);
    rec.status = v.status; rec.note = v.note;
    rec.taxStatus = v.taxStatus; rec.company = companyState(v.taxStatus);
    await printOnline(ctx, rec, res.html, printer, outDir);
  } catch (e) {
    rec.status = 'ERROR';
    rec.note = `hoadon.online: ${e.message.split('\n')[0]} | chữ ký số: ${rec.local.state} - ${rec.local.note}`;
  }
  return rec;
}

async function main() {
  const opt = parseArgs();
  const printer = choosePrinter(opt);
  console.log(`> Mode: ${printer.mode === 'pdf' ? 'export PDF' : 'print -> ' + printer.name}`);
  const minvoice = opt.site === 'minvoice';
  console.log(`> Kiểm tra qua ${minvoice ? 'kiemtrahoadon.vn (M-invoice)' : 'hoadon.online'} + chữ ký số trên máy: chạy tự động, không captcha`);

  // 1) pick folder first
  let folder = opt.folder;
  if (!folder) folder = pickFolderDialog() || await ask('XML folder path: ');
  folder = folder.replace(/^"|"$/g, '');
  if (!fs.existsSync(folder)) { console.error('Folder not found:', folder); process.exit(1); }
  const files = fs.readdirSync(folder).filter(f => f.toLowerCase().endsWith('.xml')).map(f => path.join(folder, f));
  if (!files.length) { console.error('No .xml files here.'); process.exit(1); }
  console.log(`> Folder: ${folder} (${files.length} XML)`);

  // 2) parallel. Printer: 1. Otherwise as asked.
  if (printer.mode === 'physical') opt.jobs = 1;
  else if (!opt.jobsSet && process.stdin.isTTY) {
    const n = parseInt(await ask('Files in parallel? (5-10 recommended, Enter=5): '), 10);
    if (n >= 1) opt.jobs = n;
  }
  opt.jobs = Math.max(1, Math.min(opt.jobs, minvoice ? 3 : 10, files.length));   // M-invoice throttles its tax lookup above 3
  console.log(`> Parallel: ${opt.jobs}`);

  const outDir = path.join(folder, 'CheckResults');
  if (printer.mode === 'pdf' && !fs.existsSync(outDir)) fs.mkdirSync(outDir);

  let prevDefault = null, prevDuplex = null;
  const pn = printer.name.replace(/'/g, "''");
  if (printer.mode === 'physical') {
    prevDefault = getDefaultPrinter(); setDefaultPrinter(printer.name);
    if (!opt.simplex) { // enable 2-sided (each invoice = 2 pages = 1 sheet)
      try {
        prevDuplex = ps(`(Get-PrintConfiguration -PrinterName '${pn}').DuplexingMode`);
        ps(`Set-PrintConfiguration -PrinterName '${pn}' -DuplexingMode TwoSidedLongEdge`);
        console.log('> Duplex (2-sided): ON');
      } catch { console.log('  Duplex not available - printing 1-sided.'); prevDuplex = null; }
    }
  }

  // a visible window only to confirm printing
  const visible = printer.mode === 'physical';
  const browser = await chromium.launch({
    channel: 'msedge', headless: !visible,
    args: ['--window-size=1300,950'].concat(printer.mode === 'physical' ? ['--kiosk-printing'] : []),
  });
  const ctx = await browser.newContext({ locale: 'vi-VN', viewport: visible ? null : { width: 1300, height: 950 } });
  const pages = [];
  const t0 = Date.now();

  const results = files.map(f => {
    const x = infoFromXml(f);
    let local;
    try { local = verifyXml(fs.readFileSync(f, 'utf8')); } catch (e) { local = { state: '?', note: 'không đọc được chữ ký: ' + e.message.split('\n')[0] }; }
    return { file: path.basename(f), path: f, shdon: x.shdon, status: '?', note: '', local,
             seller: x.name, sellerMst: x.mst, taxStatus: '', company: 'Unknown' };
  });
  let done = 0;
  drawBar('Check ', 0, files.length);
  await runPool(results, async (rec, i, slot) => {
    if (minvoice) await checkMinvoice(ctx, rec, printer, outDir, companyState);
    else {
      if (!pages[slot]) pages[slot] = await ctx.newPage();
      await checkOnline(ctx, pages[slot], rec, printer, outDir);
    }
    done++;
    drawBar('Check ', done, files.length);
  }, opt.jobs);

  if (printer.mode === 'pdf') {
    // merge all PDFs (in order) into one file for one-shot printing later
    const outs = results.filter(r => r.out && fs.existsSync(r.out)).map(r => r.out);
    if (outs.length > 1) {
      try { await mergePdfs(outs, path.join(outDir, '_All.pdf')); console.log('  Merged -> _All.pdf'); }
      catch (e) { console.log('  merge skipped:', e.message.split('\n')[0]); }
    }
  }

  await browser.close();
  if (prevDefault) setDefaultPrinter(prevDefault);
  if (prevDuplex) { try { ps(`Set-PrintConfiguration -PrinterName '${pn}' -DuplexingMode ${prevDuplex}`); } catch {} }

  const secs = ((Date.now() - t0) / 1000).toFixed(1);
  const ok = results.filter(r => r.status === 'VALID').length;
  console.log(`\n= DONE ${secs}s | Valid ${ok}/${results.length} =`);
  results.filter(r => r.status !== 'VALID').forEach(r => console.log(`  ! ${r.file}: ${r.status} ${r.note}`));
  results.filter(r => r.company === 'Inactive').forEach(r =>
    console.log(`  ! ${r.file}: Inactive - ${r.seller || '?'} (${r.sellerMst || '?'}) - ${r.taxStatus}`));
  const q = v => `"${String(v ?? '').replace(/"/g, '""')}"`;
  const csv = '﻿File,Status,Seller,Seller tax ID,Company,Tax status,Output,Note\n' +
    results.map(r => [r.file, r.status, r.seller, r.sellerMst, r.company, r.taxStatus, r.out || '', r.note].map(q).join(','))
      .join('\n');
  fs.writeFileSync(path.join(printer.mode === 'pdf' ? outDir : folder, 'log.csv'), csv);
  if (printer.mode === 'pdf') console.log(`PDF + log: ${outDir}`);
}

if (require.main === module) main().catch(e => { console.error('ERROR:', e); process.exit(1); });
// for tests: the browser steps, without running the batch
module.exports = { onlineCheck, printOnline, fourUp, infoFromXml, onlineVerdict };
