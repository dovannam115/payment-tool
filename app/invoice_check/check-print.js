/*
 * BATCH INVOICE CHECK & PRINT  —  hoadondientu.gdt.gov.vn (cổng HĐĐT của cơ quan thuế)
 * -----------------------------------------------------------------
 * For each XML in a folder: check its digital signature ON THIS PC (xml-sig.js) -> tab "Đọc hóa đơn XML"
 * of the tax portal draws the invoice -> optionally "Kiểm tra thông tin hóa đơn" against the tax
 * authority's data -> print the invoice + result (PDF or printer) -> log.csv.
 * The portal's own "Signature Valid" label is NOT used: it stays "Valid" after the XML was edited
 * (tested 16/12/2026), so the signature is checked here instead.
 *
 * The tax-authority lookup asks for a CAPTCHA on every invoice. That CAPTCHA is how the portal
 * keeps lookups to people, so this tool never reads or solves it: it opens the dialog with the
 * cursor in the box, the user types it + Enter, the tool does everything else (keyboard only:
 * Enter = confirm, Enter on an empty box = new code, Esc = skip; a wrong code reopens the dialog by
 * itself; the next invoice is already loaded in a 2nd tab, results/PDF are done in the background).
 * Checked 16/12/2026: the CAPTCHA comes from GET /api/captcha (svg-captcha style SVG, key + content),
 * the check is POST /api/sco-query/guest-invoices/validate-xml; the portal offers no API or key for
 * guest lookups without it.
 * (kiemtrahoadon.vn, used before 2026-12, put its result page behind an M-invoice login.)
 *
 * Usage:
 *   node check-print.js                              (ask printer + folder)
 *   node check-print.js "D:\\Invoices"               (folder given)
 *   node check-print.js "D:\\Invoices" --pdf         (print to PDF, no prompt)
 *   node check-print.js "D:\\Invoices" --jobs 8      (8 files in parallel; signature-only mode)
 *   node check-print.js "D:\\Invoices" --printer "HPB3812A.lan (HP LaserJet Pro MFP 4103)"
 *   node check-print.js "D:\\Invoices" --simplex     (1-sided; default is 2-sided)
 *   node check-print.js "D:\\Invoices" --no-tax      (hoadon.online instead of the tax portal: no CAPTCHA, fully automatic,
 *                                                    PDF = the site's own print; signature still checked on this PC)
 */
const { chromium } = require('playwright-core'); // core = no browser download; uses system Edge
const { execFileSync } = require('child_process');
const { PDFDocument } = require('pdf-lib');
const { verifyXml } = require('./xml-sig');       // offline signature check (bundled, no install)
const readline = require('readline');
const path = require('path');
const os = require('os');
const fs = require('fs');

const SITE = 'https://hoadondientu.gdt.gov.vn/';
const READER_TAB = 'Đọc hóa đơn XML';
const CHECK_BTN = 'Kiểm tra thông tin hóa đơn';
const CAPTCHA_WAIT = 5 * 60000;          // how long one invoice waits for the user to type the CAPTCHA
const PDF_PRINTER = 'Microsoft Print to PDF';
// last lookup result page of each invoice, to read it again later if the wording needs tuning
const DEBUG_DIR = path.join(os.tmpdir(), 'ic_gdt_debug');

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
  const a = process.argv.slice(2), o = { folder: null, printer: null, pdf: false, jobs: 5, jobsSet: false, simplex: false, tax: true };
  for (let i = 0; i < a.length; i++) {
    if (a[i] === '--pdf') o.pdf = true;
    else if (a[i] === '--no-tax') o.tax = false;               // no tax-authority lookup (no CAPTCHA), signature only
    else if (a[i] === '--simplex') o.simplex = true;           // 1-sided (default is 2-sided)
    else if (a[i] === '--printer') o.printer = a[++i];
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

// ---------- tax portal: "Đọc hóa đơn XML" ----------
// Every visit opens the "CỤC THUẾ THÔNG BÁO" notice first; it sits over the tabs until closed.
async function closeModals(page) {
  for (let i = 0; i < 3; i++) {
    const open = page.locator('.ant-modal:visible');
    if (!await open.count()) return;
    await page.keyboard.press('Escape').catch(() => {});
    await open.locator('.ant-modal-close').first().click({ timeout: 1500 }).catch(() => {});
    await page.waitForTimeout(300);
  }
}

async function openReader(page) {
  await page.goto(SITE, { waitUntil: 'domcontentloaded', timeout: 60000 });
  await page.waitForFunction(t => [...document.querySelectorAll('[role=tab],.ant-tabs-tab')].some(e => e.innerText.trim() === t),
    READER_TAB, { timeout: 30000 });
  await page.locator('.ant-modal:visible').first().waitFor({ timeout: 5000 }).catch(() => {});
  await closeModals(page);
  // the tab sits off-screen to the right of the tab strip: scroll it in and click it from the page
  await page.evaluate(t => {
    const tab = [...document.querySelectorAll('[role=tab],.ant-tabs-tab')].find(e => e.innerText.trim() === t);
    tab.scrollIntoView(); tab.click();
  }, READER_TAB);
  await page.locator('.ant-tabs-tabpane-active input[type=file]').first().waitFor({ state: 'attached', timeout: 15000 });
  page._reader = true;
}

// the invoice view the portal draws from the XML
const SECTION = '.ant-tabs-tabpane-active .printSection';

// upload one XML and wait until ITS invoice is drawn (the page is reused, so the old one may still be there)
async function loadInvoice(page, rec) {
  for (let attempt = 1; attempt <= 3; attempt++) {
    try {
      if (!page._reader) await openReader(page);
      await closeModals(page);
      const before = await page.evaluate(s => document.querySelector(s)?.innerText || '', SECTION);
      await page.locator('.ant-tabs-tabpane-active input[type=file]').first().setInputFiles(rec.path, { timeout: 15000 });
      await page.waitForFunction(([s, before, no]) => {
        const t = document.querySelector(s)?.innerText || '';
        return t && t !== before && (!no || t.includes(no)) && /Signature|Chữ ký|NGƯỜI BÁN/i.test(t);
      }, [SECTION, before, rec.shdon], { timeout: 30000 });
      // the signature box is filled in after the invoice itself
      await page.waitForFunction(s => /Signature|Ký bởi/i.test(document.querySelector(s)?.querySelector('.sign-box')?.innerText || ''),
        SECTION, { timeout: 8000 }).catch(() => {});
      return;
    } catch (e) {
      if (attempt === 3) throw e;
      page._reader = false;          // start the tab over
      await page.waitForTimeout(1000 * attempt);
    }
  }
}

// texts that are only part of the CAPTCHA dialog / the form, never a result
const NOISE = /^(Nhập mã captcha|Mã captcha|Xác nhận|Hủy|Kiểm tra thông tin hóa đơn|\(\*\)|\*)$/i;
const visibleLines = (page) => page.evaluate(() => document.body.innerText.split('\n').map(s => s.trim()).filter(Boolean));

// Result wording of the lookup. Negative first: "không hợp lệ" also contains "hợp lệ".
function lookupState(text) {
  if (/captcha/i.test(text) && /(sai|không đúng|không chính xác|hết hạn|invalid)/i.test(text)) return 'CAPTCHA';
  if (/không hợp lệ|không tồn tại|không tìm thấy|không khớp|không trùng|không đúng|đã bị hủy|đã hủy|bị thay thế|bị điều chỉnh|sai thông tin/i.test(text)) return 'INVALID';
  if (/hợp lệ|tồn tại|trùng khớp|khớp|đã cấp mã|đã được cấp mã/i.test(text)) return 'VALID';
  return '?';
}

// One CAPTCHA on screen at a time, in file order: invoice i may ask only once 0..i-1 are past their
// CAPTCHA (or did not need one). Lets the next invoice load in a second tab while the person types.
function makeTurns() {
  const passed = new Set(), waiters = new Map();
  let next = 0;
  return {
    wait(i) { return next >= i ? Promise.resolve() : new Promise(r => waiters.set(i, r)); },
    pass(i) {
      if (passed.has(i)) return;
      passed.add(i);
      while (passed.has(next)) next++;
      const w = waiters.get(next);
      if (w) { waiters.delete(next); w(); }
    },
  };
}

// the portal's own answer to "Kiểm tra thông tin hóa đơn": POST .../guest-invoices/validate-xml
// (401 "Mã captcha không đúng." when the CAPTCHA was wrong). Kept per page, read by taxLookup.
const CHECK_API = /\/guest-invoices\/validate-xml/;
function hookResponses(page) {
  if (page._icHooked) return;
  page._icHooked = true;
  page._icResp = [];
  page.on('response', async r => {
    if (!CHECK_API.test(r.url()) || r.request().method() !== 'POST') return;
    let body = '';
    try { body = await r.text(); } catch {}
    page._icResp.push({ status: r.status(), body, wrong: /captcha/i.test(body) && /không đúng|sai|hết hạn/i.test(body) });
  });
}

// the "Nhập mã captcha" dialog, made keyboard-only: bigger picture, which invoice it is, and keys
//   Enter = Xác nhận   |   Enter on an empty box = new code   |   Esc = skip this invoice
async function decorateCaptcha(cap, label, note) {
  await cap.evaluate((m, [label, note]) => {
    window.__icKey = '';
    // bigger CAPTCHA picture (a style rule: the picture arrives after the dialog opens)
    if (!document.getElementById('ic-cap-style')) {
      const st = document.createElement('style');
      st.id = 'ic-cap-style';
      st.textContent = '.ant-modal-body [class*="Captcha__ImageWrapper"] img{zoom:1.7;background:#fff}' +
        '.ant-modal-body:has(#ic-cap-info) .ant-col-12{flex:0 0 100%;max-width:100%}';
      document.head.appendChild(st);
    }
    let info = m.querySelector('#ic-cap-info');
    if (!info) {
      info = document.createElement('div');
      info.id = 'ic-cap-info';
      info.style.cssText = 'font:13px Arial,sans-serif;margin:0 0 10px;padding:6px 8px;background:#f0f5ff;border:1px solid #adc6ff';
      m.querySelector('.ant-modal-body').prepend(info);
    }
    info.innerHTML = '<b></b><div style="color:#c62828"></div><div style="color:#555;margin-top:3px">Enter: xác nhận &nbsp;|&nbsp; Enter khi ô trống: đổi mã khác &nbsp;|&nbsp; Esc: bỏ qua hóa đơn này</div>';
    info.children[0].textContent = label; info.children[1].textContent = note || '';
    // keys handled for the whole page (wherever the cursor is), only while the CAPTCHA dialog is open
    if (!window.__icKeys) {
      window.__icKeys = true;
      document.addEventListener('keydown', e => {
        const dlg = [...document.querySelectorAll('.ant-modal')].find(x => x.offsetWidth && /Nhập mã captcha/.test(x.innerText));
        if (!dlg) return;
        const box = dlg.querySelector('#cvalue') || dlg.querySelector('input');
        const btn = re => [...dlg.querySelectorAll('button')].find(x => re.test(x.innerText));
        if (e.key === 'Enter') {
          e.preventDefault(); e.stopPropagation();
          if (!box || !box.value.trim()) { window.__icKey = 'new'; btn(/Hủy/i)?.click(); }
          else { window.__icKey = 'ok'; btn(/Xác nhận/i)?.click(); }
        } else if (e.key === 'Escape') {
          e.preventDefault(); e.stopPropagation();
          window.__icKey = 'skip'; btn(/Hủy/i)?.click();
        } else if (box && document.activeElement !== box && e.key.length === 1 && !e.ctrlKey && !e.altKey) {
          box.focus();                       // typing goes into the box even if the cursor was elsewhere
        }
      }, true);
    }
  }, [label, note]).catch(() => {});
}

// "Kiểm tra thông tin hóa đơn": the portal asks for a CAPTCHA, the PERSON types it.
// The tool never reads or solves it. Everything around it is automatic: open the dialog with the
// cursor in the box, take the portal's answer, reopen on a wrong code, hand the screen to the next
// invoice right away (turns), then read the result and print while the person types the next one.
async function taxLookup(page, rec, label, turns, idx) {
  const debugBase = path.join(DEBUG_DIR, path.basename(rec.file, path.extname(rec.file)));
  hookResponses(page);
  await turns.wait(idx);
  let note = '', wrong = 0;
  try {
    for (let round = 1; round <= 30; round++) {
      const before = new Set(await visibleLines(page));
      page._icResp.length = 0;
      await closeModals(page);
      await page.getByRole('button', { name: CHECK_BTN }).last().click({ timeout: 15000 });
      const cap = page.locator('.ant-modal:visible', { hasText: 'Nhập mã captcha' });
      // the portal may answer without asking (no dialog): take that answer as is
      const t1 = Date.now();
      while (Date.now() - t1 < 20000 && !page._icResp.length && !await cap.isVisible().catch(() => false)) await page.waitForTimeout(200);
      let resp = page._icResp.find(r => !r.wrong);
      if (!resp && await cap.isVisible().catch(() => false)) {
        await page.bringToFront().catch(() => {});
        await decorateCaptcha(cap, label, note);
        for (let k = 0; k < 8; k++) {
          const ok = await cap.locator('input').last().evaluate(el => { el.focus(); return document.activeElement === el; }).catch(() => false);
          if (ok) break;
          await page.waitForTimeout(150);
        }
        if (round === 1) process.stdout.write(`\n  >> ${label}: gõ mã captcha trong cửa sổ Edge rồi Enter (Esc = bỏ qua)\n`);
        // wait for: the portal's answer, or the dialog closing without one (Hủy / Esc / new code)
        const t0 = Date.now();
        let closedAt = 0;
        while (Date.now() - t0 < CAPTCHA_WAIT) {
          await page.waitForTimeout(250);
          if (page._icResp.length) break;
          if (await cap.isVisible().catch(() => false)) { closedAt = 0; continue; }
          if (!closedAt) closedAt = Date.now();
          else if (Date.now() - closedAt > 3000) break;         // closed and nothing sent
        }
        if (!page._icResp.length && Date.now() - t0 >= CAPTCHA_WAIT) return { state: '?', text: 'không ai nhập captcha trong 5 phút' };
        resp = page._icResp.find(r => !r.wrong);
        if (!resp) {
          if (page._icResp.some(r => r.wrong)) {
            wrong++;
            note = `Mã vừa gõ chưa đúng (lần ${wrong}), gõ lại mã mới.`;
            console.log(`     captcha sai, mở lại (lần ${wrong})`);
            if (wrong >= 10) return { state: '?', text: 'nhập sai captcha 10 lần' };
            continue;
          }
          const key = await page.evaluate(() => window.__icKey).catch(() => '');
          if (key === 'new') { note = 'Mã mới.'; continue; }
          return { state: '?', text: key === 'skip' ? 'bỏ qua đối chiếu (Esc)' : 'không có kết quả (bấm Hủy)' };
        }
      }
      if (!resp) return { state: '?', text: 'cổng không mở hộp captcha cũng không trả lời' };

      // answer in: the next invoice may take the screen now; this one reads its result in the background
      turns.pass(idx);
      let text = '', state = '?';
      const t2 = Date.now();
      while (Date.now() - t2 < 8000) {
        await page.waitForTimeout(400);
        text = (await visibleLines(page)).filter(l => !before.has(l) && !NOISE.test(l)).join(' | ');
        state = lookupState(text);
        if (state !== '?' && Date.now() - t2 > 1200) break;
      }
      let api = '';
      try { const j = JSON.parse(resp.body); api = j.message || j.msg || j.description || ''; } catch { api = resp.body.slice(0, 300); }
      if (state === '?') state = lookupState(api);
      if (resp.status >= 400 && state === 'VALID') state = '?';
      try {
        fs.mkdirSync(DEBUG_DIR, { recursive: true });
        fs.writeFileSync(debugBase + '.txt', `HTTP ${resp.status}\n${resp.body}\n\n${text}`);
        fs.writeFileSync(debugBase + '.html', await page.content());
      } catch {}
      return { state, text: text || api || `cổng trả HTTP ${resp.status}` };
    }
    return { state: '?', text: 'không lấy được kết quả' };
  } finally { turns.pass(idx); }
}

// Show only the drawn invoice + the result for printing: everything else is hidden, the invoice's
// scroll box (.scroll-data, 600px high) is opened up so nothing is cut. Undone right after printing.
async function printView(page, rec, mode) {
  const head = mode === 'tax'
    ? `Đối chiếu trên ${SITE} (${CHECK_BTN}) lúc ${new Date().toLocaleString('vi-VN')}`
    : `Kiểm tra chữ ký số trên máy lúc ${new Date().toLocaleString('vi-VN')} (hóa đơn hiển thị bằng "${READER_TAB}" của ${SITE}) - CHƯA đối chiếu dữ liệu cơ quan thuế`;
  await page.evaluate(([s, head, body, ok, sig]) => {
    const sec = document.querySelector(s);
    const box = document.createElement('div');
    box.id = 'ic-print';
    box.style.cssText = 'background:#fff;padding:8px 12px;font:13px Arial,sans-serif;color:#000';
    const r = document.createElement('div');
    r.style.cssText = `border:2px solid ${ok ? '#2e7d32' : '#c62828'};padding:6px 10px;margin:0 0 10px`;
    r.innerHTML = '<div style="font-size:11px;color:#555"></div><div style="font-weight:bold;margin-top:3px;white-space:pre-wrap"></div>';
    r.children[0].textContent = head; r.children[1].textContent = body;
    box.appendChild(r);
    // clone the styled wrapper around .printSection: the portal's styles hang on its class
    const copy = (sec.parentElement || sec).cloneNode(true);
    // the portal stamps "Signature Valid" (green tick) whatever the content: show the check done on this PC
    for (const sb of copy.querySelectorAll('.sign-box')) {
      const first = sb.querySelector('span') || sb;
      first.textContent = sig === 'VALID' ? 'Chữ ký số hợp lệ (kiểm tra trên máy)' : sig === 'INVALID' ? 'CHỮ KÝ SỐ KHÔNG HỢP LỆ' : 'Chữ ký số: chưa xác định';
      if (sig !== 'VALID') {
        sb.style.setProperty('background-image', 'none', 'important');
        sb.style.setProperty('border-color', '#c62828', 'important');
        sb.style.setProperty('color', '#c62828', 'important');
        first.style.setProperty('font-weight', 'bold', 'important');
      }
    }
    box.appendChild(copy);
    document.body.appendChild(box);
    const st = document.createElement('style');
    st.id = 'ic-print-style';
    st.textContent = '#__next{display:none !important} body{background:#fff !important;overflow:visible !important}' +
      '#ic-print .printSection{height:auto !important;overflow:visible !important}' +
      '.ant-modal-root,.ant-message,.ant-notification{display:none !important}' +
      // the portal's own print CSS hides everything but .printSection and pins it to the top: undo that for our box
      '@media print{html,body,*{-webkit-print-color-adjust:exact !important;print-color-adjust:exact !important}' +
      '#ic-print,#ic-print *{visibility:visible !important}#ic-print .printSection{position:static !important;top:auto !important;left:auto !important}}';
    document.head.appendChild(st);
  }, [SECTION, head, rec.printText, rec.status === 'VALID', rec.local.state]);
}
async function endPrintView(page) {
  await page.evaluate(() => { document.getElementById('ic-print')?.remove(); document.getElementById('ic-print-style')?.remove(); }).catch(() => {});
}

async function savePdf(ctx, page, outFile) {
  const client = await ctx.newCDPSession(page);
  // ALWAYS one A4 page: shrink the scale until the PDF has a single page
  // (0.05 steps down to 0.5, then 0.1 steps down to 0.1 = Chrome's minimum)
  let buf;
  for (let scale = 0.9; ; scale = Math.round((scale - (scale > 0.5 ? 0.05 : 0.1)) * 100) / 100) {
    const { data } = await client.send('Page.printToPDF', {
      printBackground: true, scale,
      marginTop: 0.3, marginBottom: 0.3, marginLeft: 0.3, marginRight: 0.3,
      paperWidth: 8.27, paperHeight: 11.69,
    });
    buf = Buffer.from(data, 'base64');
    const pages = (await PDFDocument.load(buf)).getPageCount();
    if (pages <= 1 || scale <= 0.1) break;
  }
  await client.detach().catch(() => {});
  fs.writeFileSync(outFile, buf);
}

// one invoice, start to end: upload -> signature -> (tax lookup) -> print -> record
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

// read the site's verdict; the signature result from this PC (xml-sig.js) has the last word,
// because the site says "HÓA ĐƠN HỢP LỆ" even for an XML edited after signing (tested 16/12/2026)
function onlineVerdict(text, local) {
  const line = re => (text.match(re) || [])[1]?.trim() || '';
  const site = /HÓA ĐƠN KHÔNG HỢP LỆ/i.test(text) ? 'INVALID' : /HÓA ĐƠN HỢP LỆ/i.test(text) ? 'VALID' : '?';
  const misses = [...new Set((text.match(/Không trùng [^\n\t|]+/gi) || []).map(x => x.trim()))];
  const diffs = (text.match(/^[ \t]*Có sự chênh lệch/gm) || []).length;   // not the "Không có sự chênh lệch" lines
  const taxStatus = line(/Tình trạng Doanh nghiệp:[ \t]*([^\n]*)/i);
  let status = site;
  if (local.state === 'INVALID' || misses.some(m => /mã số thuế người bán/i.test(m))) status = 'INVALID';
  else if (status === 'VALID' && local.state !== 'VALID') status = '?';
  const notes = [];
  if (local.state !== 'VALID') notes.push('chữ ký số (máy): ' + local.note);
  notes.push('hoadon.online: ' + (site === 'VALID' ? 'hợp lệ' : site === 'INVALID' ? 'KHÔNG hợp lệ' : 'không rõ'));
  if (misses.length) notes.push(misses.join(', '));
  if (diffs) notes.push(`${diffs} dòng tiền có chênh lệch`);
  return { status, note: notes.join('; '), taxStatus };
}

async function printOnline(ctx, rec, html, printer, outDir) {
  const pp = await ctx.newPage();
  try {
    await pp.setContent(`<html><head><base href="${ONLINE}"><title></title></head><body>${html}</body></html>`,
      { waitUntil: 'load', timeout: 30000 }).catch(() => {});
    if (rec.local.state !== 'VALID') {
      // the signature check on this PC disagrees with the green labels: say so on the paper itself
      await pp.evaluate(([bad, note]) => {
        const red = '#c62828';
        const b = document.createElement('div');
        b.style.cssText = `border:2px solid ${bad ? red : '#e65100'};color:${bad ? red : '#e65100'};padding:6px 10px;margin:0 0 10px;font:bold 13px Arial,sans-serif`;
        b.textContent = (bad ? 'CHỮ KÝ SỐ KHÔNG HỢP LỆ' : 'Chữ ký số: chưa xác định') + ' (kiểm tra trên máy): ' + note;
        document.body.prepend(b);
        if (!bad) return;
        for (const el of document.querySelectorAll('body *')) {
          if (el.children.length) continue;
          const t = el.textContent.trim();
          if (/^HÓA ĐƠN HỢP LỆ$/i.test(t)) { el.textContent = 'HÓA ĐƠN KHÔNG HỢP LỆ'; el.style.setProperty('color', red, 'important'); }
          else if (/^Signature Valid$/i.test(t)) {
            el.textContent = 'Signature INVALID - nội dung bị sửa sau khi ký';
            const box = el.parentElement;
            box.style.setProperty('border-color', red, 'important');
            box.style.setProperty('color', red, 'important');
            for (const c of box.querySelectorAll('*')) c.style.setProperty('color', red, 'important');
          }
        }
      }, [rec.local.state === 'INVALID', rec.local.note]);
    }
    if (printer.mode === 'pdf') {
      const out = path.join(outDir, `${path.basename(rec.file, path.extname(rec.file))}.pdf`);
      const client = await ctx.newCDPSession(pp);
      const { data } = await client.send('Page.printToPDF', {
        printBackground: true, scale: 1, paperWidth: 8.27, paperHeight: 11.69,
        marginTop: 0.4, marginBottom: 0.4, marginLeft: 0.4, marginRight: 0.4,
      });
      await client.detach().catch(() => {});
      fs.writeFileSync(out, Buffer.from(data, 'base64'));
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

async function checkOne(ctx, page, rec, opt, printer, outDir, label, turns, idx) {
  try {
    await loadInvoice(page, rec);
    const sig = rec.local.state;                       // VALID / INVALID / ? from xml-sig.js
    const sigText = `Chữ ký số: ${sig === 'VALID' ? 'HỢP LỆ' : sig === 'INVALID' ? 'KHÔNG HỢP LỆ' : 'chưa xác định'} - ${rec.local.note}`;
    if (!opt.tax) {
      rec.status = sig;
      rec.note = rec.local.note + '; chưa đối chiếu cơ quan thuế';
      rec.printText = sigText;
    } else if (sig === 'INVALID') {
      // already invalid: no point asking the person for a CAPTCHA
      rec.status = 'INVALID';
      rec.note = rec.local.note + '; không tra cơ quan thuế vì chữ ký đã sai';
      rec.printText = sigText;
    } else {
      const res = await taxLookup(page, rec, label, turns, idx);
      // valid only when both agree: signature valid AND the tax authority's data match
      rec.status = res.state === 'INVALID' ? 'INVALID' : res.state === 'VALID' && sig === 'VALID' ? 'VALID' : '?';
      rec.note = (sig !== 'VALID' ? rec.local.note + '; ' : '') + res.text.slice(0, 300);
      rec.printText = `${sigText}\nCơ quan thuế: ${res.text || '(không có kết quả)'}`;
      const m = res.text.match(/(NNT[^|]*?(đang hoạt động|ngừng|tạm ngừng|đóng mã|không hoạt động|chuyển cơ quan thuế)[^|]*)/i);
      if (m) { rec.taxStatus = m[1].trim(); rec.company = companyState(rec.taxStatus); }
    }
    if (printer.mode === 'pdf') {
      await printView(page, rec, opt.tax ? 'tax' : 'sig');
      const out = path.join(outDir, `${path.basename(rec.file, path.extname(rec.file))}.pdf`);
      try { await savePdf(ctx, page, out); rec.out = out; } finally { await endPrintView(page); }
    } else {
      await printView(page, rec, opt.tax ? 'tax' : 'sig');
      try { await page.evaluate(() => window.print()); await page.waitForTimeout(2500); rec.out = 'printed'; }
      finally { await endPrintView(page); }
    }
  } catch (e) {
    rec.status = 'ERROR'; rec.note = `${e.message.split('\n')[0]} | chữ ký số: ${rec.local.state} - ${rec.local.note}`;
    page._reader = false;
  } finally { turns?.pass(idx); }      // never hold up the next invoice's CAPTCHA
  await closeModals(page).catch(() => {});
  return rec;
}

async function main() {
  const opt = parseArgs();
  const printer = choosePrinter(opt);
  console.log(`> Mode: ${printer.mode === 'pdf' ? 'export PDF' : 'print -> ' + printer.name}`);
  console.log(opt.tax
    ? '> Đối chiếu dữ liệu cơ quan thuế: CÓ - mỗi hóa đơn gõ 1 mã captcha trong cửa sổ Edge'
    : '> Kiểm tra qua hoadon.online + chữ ký số trên máy: chạy tự động, không captcha');

  // 1) pick folder first
  let folder = opt.folder;
  if (!folder) folder = pickFolderDialog() || await ask('XML folder path: ');
  folder = folder.replace(/^"|"$/g, '');
  if (!fs.existsSync(folder)) { console.error('Folder not found:', folder); process.exit(1); }
  const files = fs.readdirSync(folder).filter(f => f.toLowerCase().endsWith('.xml')).map(f => path.join(folder, f));
  if (!files.length) { console.error('No .xml files here.'); process.exit(1); }
  console.log(`> Folder: ${folder} (${files.length} XML)`);

  // 2) parallel. Printer: 1. CAPTCHA mode: 2 tabs, so the next invoice is loaded and the last one is
  // printed while the person types (one CAPTCHA on screen at a time, in order). Otherwise as asked.
  if (printer.mode === 'physical') opt.jobs = 1;
  else if (opt.tax) opt.jobs = 2;
  else if (!opt.jobsSet && process.stdin.isTTY) {
    const n = parseInt(await ask('Files in parallel? (5-10 recommended, Enter=5): '), 10);
    if (n >= 1) opt.jobs = n;
  }
  opt.jobs = Math.max(1, Math.min(opt.jobs, 10, files.length));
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

  // a visible window whenever a person has to type the CAPTCHA or confirm printing
  const visible = opt.tax || printer.mode === 'physical';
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
  const turns = makeTurns();
  if (!opt.tax) drawBar('Check ', 0, files.length);
  await runPool(results, async (rec, i, slot) => {
    if (!pages[slot]) pages[slot] = await ctx.newPage();
    if (opt.tax) await checkOne(ctx, pages[slot], rec, opt, printer, outDir, `HĐ ${i + 1}/${files.length}: ${rec.file}`, turns, i);
    else await checkOnline(ctx, pages[slot], rec, printer, outDir);
    // the lookup gives no seller status line? then it is simply not checked (no false alarm)
    if (opt.tax && rec.company === 'Unknown' && rec.status !== 'ERROR') rec.company = 'Skipped';
    done++;
    if (opt.tax) console.log(`     ${rec.status === 'VALID' ? 'OK ' : '!! '} ${rec.file}: ${rec.status}${rec.note ? ' - ' + rec.note : ''}`);
    else drawBar('Check ', done, files.length);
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
module.exports = { onlineCheck, printOnline, infoFromXml, openReader, loadInvoice, taxLookup, makeTurns, closeModals, lookupState };
