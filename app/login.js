// Log in to thanhtoannew.pvi.com.vn once. The session is kept in the account's Edge profile so the
// filler (fill_don.js) works later without logging in again.
// Opens Edge, waits until the payment-request form loads, then closes.
const { chromium } = require("playwright-core");
const fs = require("fs");
const path = require("path");

const ROOT    = path.join(__dirname, "..");
// TB_PROFILE = the Edge profile of the portal account picked in the app (one login per account)
const PROFILE = process.env.TB_PROFILE || path.join(ROOT, ".edge-profile");
// TB_SOLO=1 = an account other than the first. Edge signs every new profile in to the Windows account
// (implicit sign-in) and the portal's Microsoft login then went straight into that email: turned off.
// Single sign-on (SSO) stays ON: PVI's Conditional Access checks the PC through it; with SSO off
// (3.0/3.1) Microsoft only showed "Switch Edge profile". So Microsoft lists the work accounts on
// Windows and the user picks this account's email (added to Windows once: Settings > Accounts >
// Email & accounts > Add a work or school account). checkLogin() stops a login that lands on the
// user of another account in the list.
const SOLO    = process.env.TB_SOLO === "1";
// Chromium keeps only the LAST --disable-features, so this one repeats playwright-core's own list
// (node_modules\playwright-core 1.61.1, chromiumSwitches) plus msImplicitSignin: a second switch with
// only ours turned msForceBrowserSignIn, Translate... back on.
const PW_DISABLED = ["AvoidUnnecessaryBeforeUnloadCheckSync", "BoundaryEventDispatchTracksNodeRemoval",
  "DestroyProfileOnBrowserClose", "DialMediaRouteProvider", "GlobalMediaControls", "HttpsUpgrades", "LensOverlay",
  "MediaRouter", "PaintHolding", "ThirdPartyStoragePartitioning", "Translate", "AutoDeElevate", "RenderDocument",
  "OptimizationHints", "msForceBrowserSignIn", "msEdgeUpdateLaunchServicesPreferredVersion"];
const SOLO_FEATURES = "--disable-features=" + PW_DISABLED.concat(["msImplicitSignin"]).join(",");
// in the profile folder: made the 3.2 way. Older ones may hold another person's login, SSO turned off
// (3.0/3.1) or a second Edge profile left by "Switch Edge profile": started again once.
const SOLO_MARK = "pt_profile_32.txt";
// TB_OTHER_USERS = the portal users (USERNAME_KEY) the other accounts logged in as, ";" between them
const OTHER_USERS = (process.env.TB_OTHER_USERS || "").split(";").map((x) => x.trim().toUpperCase()).filter(Boolean);
// TB_UNIT = the Đơn vị set for that account in the app ("PVI Digital", "PVI Connect"); empty = user picks
const UNIT    = (process.env.TB_UNIT || "").trim();
const COMPANY = "PVI Insurance";                       // both units sit under it on the login screen
// unit name -> the code the portal keeps in localStorage UNIT_KEY once logged in (learned on login)
const UNITS_FILE = process.env.TB_UNITS_FILE || path.join(__dirname, "dump", "units.json");
const HOME    = "https://thanhtoannew.pvi.com.vn/#/";
const LOGIN   = "https://thanhtoannew.pvi.com.vn/#/login";
const FORM    = "https://thanhtoannew.pvi.com.vn/#/payment-requests/create?loai_ttoan=01";
const WAIT_MIN = 10;

// The portal sends a stale session straight to #/login (pick Đơn vị + Năm, then "Đăng nhập Email"
// -> company SSO), so the URL is what tells logged in from logged out, not the page contents.
const LOGIN_URL = /[#/](login|signin|dang-nhap)/i;
const PORTAL = /thanhtoannew\.pvi\.com\.vn/i;

// The app raises the Edge window to the front on this marker, so the user sees what is filled.
function front() { console.log("[[FRONT]]"); }

// Wait for the create form, but give up at once when the portal bounced us to the login page.
async function formLoaded(page, ms) {
  const until = Date.now() + ms;
  while (Date.now() < until) {
    if (LOGIN_URL.test(page.url() || "")) return false;
    if (await page.waitForSelector("#dien_giai, #ngay_ctu", { timeout: 1200 }).then(() => true).catch(() => false)) return true;
  }
  return false;
}

// True when the user is through the login screen. Read-only (never navigates), so nobody
// gets interrupted while logging in.
async function pastLogin(page) {
  const url = page.url() || "";
  return PORTAL.test(url) && !LOGIN_URL.test(url);     // on SSO pages the host is not the portal
}

// ---------------------------------------------------------------- unit (Đơn vị)
function readUnits() {
  const d = { "PVI Digital": "45", "PVI Connect": "56" };   // read off the login screen 03/11/2026
  try { Object.assign(d, JSON.parse(fs.readFileSync(UNITS_FILE, "utf8"))); } catch (e) {}
  return d;
}
function learnUnit(name, code) {
  if (!name || !code || code === "undefined") return;
  const d = readUnits();
  if (d[name] === code) return;
  if (Object.entries(d).some(([k, v]) => k !== name && v === code)) return;   // never two names on one code
  d[name] = code;
  try { fs.mkdirSync(path.dirname(UNITS_FILE), { recursive: true });
        fs.writeFileSync(UNITS_FILE, JSON.stringify(d, null, 1)); } catch (e) {}
}
async function unitCode(page) {
  const v = await page.evaluate(() => localStorage.getItem("UNIT_KEY")).catch(() => null);
  return v ? String(v).replace(/^"|"$/g, "") : "";
}
// Logged in, but to the unit set for this account? Unknown = assume yes (nothing to compare with).
async function rightUnit(page) {
  if (!UNIT) return true;
  const got = await unitCode(page);
  if (!got || got === "undefined") return true;
  const units = readUnits();
  if (units[UNIT]) return units[UNIT] === got;
  return !Object.entries(units).some(([k, v]) => k !== UNIT && v === got);   // logged in to another known unit
}

// On the login screen: pick PVI Insurance + the account's unit + this year, then "Đăng nhập Email".
// Only the visible controls, like a user would. Returns a short note for the log.
async function pickUnit(page) {
  if (!UNIT) return "no unit set for this account, pick it on the screen";
  try {
    await page.waitForSelector("#server", { timeout: 15000 });
    await page.selectOption("#server", { label: COMPANY });
    await page.waitForTimeout(600);
    const box = page.locator(".ant-select").first();
    await box.click();
    await page.keyboard.type(UNIT, { delay: 20 });
    const opt = page.locator(`.ant-select-dropdown:visible .ant-select-item-option[title="${UNIT}"]`);
    await opt.first().waitFor({ timeout: 6000 });
    await opt.first().click();
    await page.waitForTimeout(300);
    const shown = ((await box.locator(".ant-select-selection-item").first()
                         .getAttribute("title", { timeout: 2000 }).catch(() => "")) || "").trim();
    if (shown !== UNIT) return `could not pick '${UNIT}' (screen shows '${shown}'), pick it by hand`;
    const year = String(new Date().getFullYear());
    if (await page.locator(`#year option[value="${year}"]`).count()) await page.selectOption("#year", year);
    await page.locator("button", { hasText: "Đăng nhập Email" }).first().click();
    return `picked ${COMPANY} / ${UNIT} / ${year}`;
  } catch (e) {
    return `could not pick '${UNIT}' (${String(e && e.message).split("\n")[0]}), pick it by hand`;
  }
}

// Leave the current portal session so the next login can pick another unit. Opens the login
// screen; when the portal sends a live session away from it, its saved token is dropped first
// (the same as the session running out, the SSO login itself stays).
async function leaveSession(page) {
  await page.goto(LOGIN, { waitUntil: "domcontentloaded" }).catch(() => {});
  await page.waitForTimeout(2500);
  if (LOGIN_URL.test(page.url() || "")) return;
  await page.evaluate(() => localStorage.removeItem("TOKEN_KEY")).catch(() => {});
  await page.goto(LOGIN, { waitUntil: "domcontentloaded" }).catch(() => {});
  await page.reload({ waitUntil: "domcontentloaded" }).catch(() => {});
}

// TB_EMAIL = the email this account picked on the Microsoft list last time (learned, see watchPicks)
let EMAIL = (process.env.TB_EMAIL || "").trim().toLowerCase();
const MS_LOGIN = /^https:\/\/login\.microsoftonline\.com\//i;
const autoPicked = new Set();
let pickedEmail = "";                            // the email clicked / typed on the Microsoft page this run

// "host/path#route" of a page, for the log: no query string, no hash parameters (codes, tokens)
function where(url) {
  try {
    const u = new URL(url);
    if (u.protocol === "about:") return "";
    return u.host + u.pathname.replace(/\/[0-9a-f]{8}-[0-9a-f-]{27,}\//i, "/<tenant>/") + (u.hash ? u.hash.split("?")[0] : "");
  } catch (e) { return ""; }
}

// Remember which email the user picks (account tile) or types (email box) on Microsoft's sign-in page.
// Only the email: nothing else on the page is read. Saved for the account once the login checks out.
let watching = false;
async function watchPicks(ctx) {
  if (watching) return;
  watching = true;
  await ctx.exposeBinding("__ptPicked", (src, email) => {
    const e = String(email || "").trim().toLowerCase();
    if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) pickedEmail = e;
  }).catch(() => {});
  await ctx.addInitScript(() => {
    if (location.hostname !== "login.microsoftonline.com") return;
    document.addEventListener("click", (ev) => {
      const t = ev.target && ev.target.closest && ev.target.closest("[data-test-id]");
      const id = t && t.getAttribute("data-test-id");
      if (id && id.includes("@") && window.__ptPicked) window.__ptPicked(id);
      const box = document.querySelector("input[name=loginfmt]");
      if (box && box.value && box.value.includes("@") && window.__ptPicked) window.__ptPicked(box.value);
    }, true);
    document.addEventListener("keydown", (ev) => {
      if (ev.key !== "Enter") return;
      const box = document.querySelector("input[name=loginfmt]");
      if (box && box.value && box.value.includes("@") && window.__ptPicked) window.__ptPicked(box.value);
    }, true);
  }).catch(() => {});
  ctx.on("page", (p) => console.log("  (a new Edge window opened)"));
}

// Wait for the user to log in, then open the form. Returns the page with the form up, or null.
async function waitForLogin(ctx, page, minutes) {
  const until = Date.now() + minutes * 60000;
  let streak = 0, picks = 0, lastUrl = "", lastWhere = "", reopened = 0;
  await watchPicks(ctx);
  while (Date.now() < until) {
    if (page.isClosed()) {                       // SSO can move the user to another window
      const open = ctx.pages().filter((p) => !p.isClosed());
      if (open.length) page = open[open.length - 1];
      else {
        // the login page was closed under us (seen right after picking the email, 01/12/2026): the login
        // may well be done, so open the form again in a new page instead of giving up (twice at most)
        if (++reopened > 2) return null;
        console.log("  The Edge page closed during the login, opening the portal again.");
        try { page = await ctx.newPage(); } catch (e) { return null; }
        await page.goto(FORM, { waitUntil: "domcontentloaded" }).catch(() => {});
      }
    }
    const url = page.url() || "";
    const at = where(url);                       // short trace of the login steps: host + path, never a query
    if (at && at !== lastWhere) { console.log("  > " + at); lastWhere = at; }
    // fill the login screen once each time it comes up (at most 3 times, then the user picks)
    if (LOGIN_URL.test(url) && PORTAL.test(url) && url !== lastUrl && picks < 3) {
      picks++;
      console.log("  Login screen: " + (await pickUnit(page)));
    }
    // Microsoft "Pick an account": click the email this account used last time (once per page)
    if (EMAIL && MS_LOGIN.test(url) && url !== lastUrl && !autoPicked.has(url)) {
      const tile = page.locator(`div[role=button][data-test-id="${EMAIL}"]`).first();
      if (await tile.isVisible({ timeout: 4000 }).catch(() => false)) {
        autoPicked.add(url);
        await tile.click().catch(() => {});
        console.log("  Picked " + EMAIL + " on the Microsoft list.");
      }
    }
    lastUrl = url;
    await new Promise((r) => setTimeout(r, 2500));
    streak = (await pastLogin(page)) ? streak + 1 : 0;
    if (streak < 2) continue;                    // two checks in a row, so a half-loaded page does not count
    await page.goto(FORM, { waitUntil: "domcontentloaded" }).catch(() => {});
    if (await formLoaded(page, 8000)) {
      if (UNIT) learnUnit(UNIT, await unitCode(page));
      return page;
    }
    streak = 0; lastUrl = "";
  }
  return null;
}

// The form is up: is the portal really logged in (its form route shows without a login), and as whom?
// "ok" | "none" (no login: log in) | "other" (the user of another account: stopped, that login dropped).
async function checkLogin(page) {
  let info = {};
  for (let i = 0; i < 8; i++) {
    info = await page.evaluate(() => ({ user: localStorage.getItem("USERNAME_KEY"), token: !!localStorage.getItem("TOKEN_KEY") }))
                     .catch(() => ({}));
    if (info.token) break;
    await page.waitForTimeout(1000).catch(() => {});
  }
  if (!info.token) return "none";
  const user = String(info.user || "").replace(/^"|"$/g, "").trim().toUpperCase();
  if (user && OTHER_USERS.includes(user)) {
    console.log(`  !! Logged in as ${user}: that is the login of another account in the list, not this one.`);
    console.log("     On the Microsoft list, pick this account's email. Not on the list? Add it to Windows once:");
    console.log("     Settings > Accounts > Email & accounts > Add a work or school account.");
    // drop that login everywhere in this profile: the portal token, and the Microsoft / PVI sign-in pages'
    // own sessions, else the next login goes straight back into the same person
    await page.context().clearCookies({ domain: /(^|\.)(login\.microsoftonline\.com|microsoftonline\.com|auth\.pvi\.com\.vn)$/ }).catch(() => {});
    await leaveSession(page);
    await page.evaluate(() => localStorage.removeItem("TOKEN_KEY")).catch(() => {});   // also when the login screen stayed put
    if (EMAIL) { console.log("[[EMAIL]] -"); EMAIL = ""; }   // a saved email that led here is forgotten
    pickedEmail = "";
    return "other";
  }
  if (user) console.log("[[USER]] " + user);
  if (pickedEmail) { console.log("[[EMAIL]] " + pickedEmail); EMAIL = pickedEmail; pickedEmail = ""; }
  return "ok";
}

// Open the create form logged in to the right unit (and as the right person), logging in (or switching
// unit) when needed. Returns the page with the form up, or null when that did not happen in `minutes`.
async function ensureForm(ctx, page, minutes) {
  await page.goto(FORM, { waitUntil: "domcontentloaded" }).catch(() => {});
  front();
  let goLogin = true;
  if (await formLoaded(page, 30000)) {
    if (await rightUnit(page)) {
      const c = await checkLogin(page);
      if (c === "ok") return page;
      if (c === "other") {                             // wrong person logged out: one more login, then checked again
        console.log("[[LOGIN]] Log in again in the Edge window and pick this account's email, the tool goes on by itself.");
        goLogin = false;
      }
      // "none": the form showed without a login, log in below
    } else {
      console.log(`[[LOGIN]] Portal is logged in to another unit, switching to ${UNIT}. Finish the login in the Edge window if asked.`);
      await leaveSession(page);
      goLogin = false;
    }
  }
  if (goLogin) {
    console.log("[[LOGIN]] Portal not logged in. " + (UNIT ? `The tool picks ${UNIT}, ` : "") + "log in in the Edge window" +
                (SOLO ? " (on the Microsoft list pick this account's email)" : "") + ", the tool goes on by itself.");
    if (!LOGIN_URL.test(page.url() || "")) await page.goto(HOME, { waitUntil: "domcontentloaded" }).catch(() => {});
  }
  await page.bringToFront().catch(() => {});
  front();
  // a login that lands on another account's user is logged out (checkLogin) and tried once more
  for (let tries = 1; ; tries++) {
    const p = await waitForLogin(ctx, page, minutes);
    if (!p) return null;
    if (!(await rightUnit(p))) {
      console.log(`  !! Logged in, but not to ${UNIT}. Pick ${UNIT} on the login screen.`);
      return null;
    }
    const c = await checkLogin(p);
    if (c === "ok") return p;
    if (c === "none") { console.log("  !! The portal shows the form but did not keep the login. Log in again."); return null; }
    if (tries >= 2) return null;
    console.log("[[LOGIN]] Log in again in the Edge window and pick this account's email, the tool goes on by itself.");
    page = p;
  }
}

// Open Edge on the current account's profile. Returns { ctx, page }.
async function openPortal(headless = false) {
  const args = ["--start-maximized"];
  if (SOLO) {
    args.push(SOLO_FEATURES);
    // made by an older version: start it again once (only the portal login lives there, the user logs
    // in once more and picks this account's email)
    if (!fs.existsSync(path.join(PROFILE, SOLO_MARK)) && fs.existsSync(PROFILE)) {
      try { fs.rmSync(PROFILE, { recursive: true, force: true }); console.log("  Reset the Edge profile of this account, log in to it once more."); }
      catch (e) { console.log("  !! Could not reset the Edge profile of this account (" + e.code + "). Close Edge windows of the tool and try again."); }
    }
    try {
      fs.mkdirSync(PROFILE, { recursive: true });
      fs.writeFileSync(path.join(PROFILE, SOLO_MARK), "Edge profile of a Payment Tool portal account (3.2 setup).\n");
    } catch (e) { console.log("  !! Could not set up the Edge profile of this account (" + e.code + ")."); }
  }
  const ctx = await chromium.launchPersistentContext(PROFILE, { headless, channel: "msedge", viewport: null, args });
  const page = ctx.pages()[0] || (await ctx.newPage());
  for (const p of ctx.pages()) if (p !== page && (p.url() === "about:blank" || p.url() === "")) await p.close().catch(() => {});
  return { ctx, page };
}

module.exports = { formLoaded, pastLogin, waitForLogin, ensureForm, checkLogin, pickUnit, front, openPortal, HOME, FORM, UNIT };

if (require.main === module) (async () => {
  const { ctx, page } = await openPortal(false);
  console.log("Opening the portal in Edge..." + (UNIT ? " (unit: " + UNIT + ")" : ""));
  const ok = await ensureForm(ctx, page, WAIT_MIN);
  console.log(ok ? "Logged in" + (UNIT ? " to " + UNIT : "") + ". Session saved, requests can be filled now."
                 : "Still not logged in after " + WAIT_MIN + " minutes. Open it again when ready.");
  await ctx.close();
  process.exit(0);
})().catch((e) => { console.log("ERROR: " + (e && e.message)); process.exit(1); });
