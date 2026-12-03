/* =====================================================================
   CG HUBS - shared core library, used by every app in this repository.

   Load order in each app's page:
     1. MSAL Browser 3.x   <script src="https://cdn.jsdelivr.net/npm/@azure/msal-browser@3.28.1/lib/msal-browser.min.js"></script>
     2. shared/cg-config.js
     3. shared/cg-core.js
     4. the app's own script

   Everything lives under ONE global name, `CG`, so this file can be added
   to an existing Hub without clashing with that Hub's own functions.

   THIS REPOSITORY IS PUBLIC - no secrets, staff data or customer data here.

   Brings together what was proven in production:
     - CG-Time (Oct 2026): redirect-only sign-in (the popup loop fix),
       inline Microsoft endpoints (so browser blockers can't silently stop
       sign-in), token keep-alive, one silent retry after a 401, and a
       "session expired" banner instead of raw errors.
     - CG Training HUB / PSP HUB: saveWithFieldFallback (skip columns the
       list doesn't have, and retry).
     - New: one shared file for every Hub, on / off / preview app switches,
       local-date helpers, and automatic wait-and-retry when SharePoint is
       busy (429 / 503).
   ===================================================================== */
(function (global) {
  "use strict";

  const LOGIN_HOST = "https://login.microsoftonline.com";
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const DEFAULT_SCOPES = ["Sites.ReadWrite.All", "User.Read"];
  const KEEPALIVE_MS = 10 * 60 * 1000;          // refresh the token every 10 minutes
  const REDIRECT_GUARD_MS = 2 * 60 * 1000;      // at most one automatic sign-in redirect per 2 minutes
  const MAX_BUSY_RETRIES = 3;                   // 429 / 503 retries

  const CG = {};

  /* -----------------------------------------------------------------
     Small helpers
     ----------------------------------------------------------------- */
  CG.esc = v => String(v ?? "").replace(/[&<>"']/g,
    c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  const pad = n => String(n).padStart(2, "0");
  // Dates are built from LOCAL calendar parts - never toISOString(),
  // which shifts the date by a day in PNG (UTC+10).
  CG.date = {
    ymd:  d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`,
    hhmm: d => `${pad(d.getHours())}:${pad(d.getMinutes())}`,
    today: () => CG.date.ymd(new Date()),
    addDays:   (s, n) => { const [y, m, d] = s.split("-").map(Number); return CG.date.ymd(new Date(y, m - 1, d + n)); },
    addMonths: (s, n) => { const [y, m, d] = s.split("-").map(Number); return CG.date.ymd(new Date(y, m - 1 + n, d)); },
    // "2026-10-16" -> "16/10/2026"
    display: s => { if (!s) return ""; const [y, m, d] = String(s).slice(0, 10).split("-"); return `${d}/${m}/${y}`; }
  };

  /* -----------------------------------------------------------------
     Time & Attendance Method - how each Employee's time is recorded.
     Stored on CG_Employees.AttendanceMethod. Blank or anything
     unrecognised counts as the default, Biometric.
       Biometric  - ZKTeco scanner (via the bridge)
       Mobile     - CG Time Attendance phone app
       Manual     - a supervisor enters it in CG Time
       NA         - not on time & attendance at all
     ----------------------------------------------------------------- */
  CG.ATTENDANCE_METHODS = ["Biometric", "Mobile", "Manual", "NA"];
  CG.ATTENDANCE_METHOD_DEFAULT = "Biometric";
  // Accepts an Employee's fields object or the raw value.
  CG.attendanceMethod = v => {
    const raw = (v && typeof v === "object") ? v.AttendanceMethod : v;
    const s = String(raw ?? "").trim().toLowerCase().replace(/[^a-z]/g, "");
    return CG.ATTENDANCE_METHODS.find(m => m.toLowerCase() === s) || CG.ATTENDANCE_METHOD_DEFAULT;
  };

  /* -----------------------------------------------------------------
     What a Time Entry Save should do with one grid row (one Employee,
     one day). Every save stamps EntrySource "Manual", and the ZKTeco
     bridge never touches a Manual row - so writing a row nobody changed
     silently stops that person's later device punches being recorded.
       changed     - the user altered something on this row
       hasExisting - a CG_EmployeeTimeRecords row is already on file
       hasAnyData  - the row has any time/shift/override in it
       method      - the Employee's T&A method (see attendanceMethod)
     Returns "update", "create" or "skip".
     An untouched blank day that only shows the Default Shift is still
     created for Manual employees (supervisors accept the defaults by
     saving), but never for Biometric/Mobile ones, whose punches fill it.
     ----------------------------------------------------------------- */
  /* -----------------------------------------------------------------
     Pay Periods (CG_PayPeriods). Pay numbers restart at 1 each year,
     so a Pay # alone is not unique: a period is identified by its Pay #
     plus the year its PPE End falls in (e.g. 21-12-2026 to 03-01-2027
     is 2027 Pay #1). Order is always by date, never by Pay #.
     Each helper accepts a list item or its fields.
     ----------------------------------------------------------------- */
  const ppFields = p => (p && p.fields) ? p.fields : (p || {});
  const ppDay = v => String(v || "").slice(0, 10);
  CG.payPeriod = {
    number: p => parseFloat(ppFields(p).PayNumber) || 0,
    year: p => parseInt(ppDay(ppFields(p).PPEEnd).slice(0, 4), 10) || 0,
    key: p => `${CG.payPeriod.year(p)}-${CG.payPeriod.number(p)}`,
    label: p => `Pay #${CG.payPeriod.number(p)} (${CG.payPeriod.year(p)})`,
    // Oldest first; pass true for newest first.
    sortByDate: (items, newestFirst) => items.slice().sort((a, b) => {
      const c = ppDay(ppFields(a).PPEEnd).localeCompare(ppDay(ppFields(b).PPEEnd));
      return newestFirst ? -c : c;
    }),
    // Pay # for a new period ending on newEnd, following `prev`:
    // restarts at 1 when the PPE End moves into a new year.
    nextNumber: (prev, newEnd) => {
      const newYear = parseInt(ppDay(newEnd).slice(0, 4), 10);
      return newYear > CG.payPeriod.year(prev) ? 1 : CG.payPeriod.number(prev) + 1;
    },
    // True when two periods share any day.
    overlaps: (a, b) => {
      const A = ppFields(a), B = ppFields(b);
      return ppDay(A.PPEStart) <= ppDay(B.PPEEnd) && ppDay(B.PPEStart) <= ppDay(A.PPEEnd);
    },
  };

  CG.timeEntryRowAction =({ changed, hasExisting, hasAnyData, method }) => {
    if (changed) {
      if (hasExisting) return "update";
      return hasAnyData ? "create" : "skip";
    }
    if (hasExisting) return "skip";
    return (hasAnyData && CG.attendanceMethod(method) === "Manual") ? "create" : "skip";
  };

  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const store = {
    get(k) { try { return global.sessionStorage.getItem(k); } catch (e) { return null; } },
    set(k, v) { try { global.sessionStorage.setItem(k, v); } catch (e) { /* storage blocked */ } },
    del(k) { try { global.sessionStorage.removeItem(k); } catch (e) { /* storage blocked */ } }
  };

  /* -----------------------------------------------------------------
     Apps and switches (from cg-config.js)
     ----------------------------------------------------------------- */
  const SHARED_URL = (global.document && document.currentScript)
    ? new URL(".", document.currentScript.src).href : "";
  CG.SHARED_URL = SHARED_URL;                                   // .../CG_HUBS/shared/
  CG.ROOT_URL = SHARED_URL ? new URL("..", SHARED_URL).href : ""; // .../CG_HUBS/

  CG.apps = () => (typeof CG_APPS !== "undefined" ? CG_APPS : []);
  CG.app = key => CG.apps().find(a => a.key === key) || null;
  CG.appUrl = key => { const a = CG.app(key); return a ? CG.ROOT_URL + a.folder : CG.ROOT_URL; };

  CG.appState = key => {
    const v = String((CG.app(key) || {}).status || "off").trim().toLowerCase();
    return v === "on" || v === "preview" ? v : "off";
  };
  /* Can this person use the app?
       1. status "off"     -> nobody
          status "preview" -> only the emails in CG_PREVIEW
          status "on"      -> everyone, subject to 2.
       2. If the app has a `group` (a Microsoft 365 security group's
          Object ID) the person must also be a member of it. Membership
          comes from the "groups" claim in their Microsoft sign-in, which
          is switched on per app registration in Entra (Token
          configuration -> Add groups claim -> Security groups).
          If the sign-in carries no group information, access is refused
          with a clear message rather than guessed.
     SharePoint permissions still decide what data a person can read or
     change; this decides which Hubs they can open.
     Returns { ok: true } or { ok: false, reason: "off" | "preview" | "group" | "groups-unknown" }. */
  CG.appAccess = (key, email, groups) => {
    const app = CG.app(key);
    const st = CG.appState(key);
    if (st === "off") return { ok: false, reason: "off" };
    if (st === "preview") {
      const me = String(email || "").trim().toLowerCase();
      const list = typeof CG_PREVIEW !== "undefined" ? CG_PREVIEW : [];
      if (!me || !list.some(e => String(e).trim().toLowerCase() === me)) return { ok: false, reason: "preview" };
    }
    const need = String((app && app.group) || "").trim().toLowerCase();
    if (!need) return { ok: true };
    const mine = groups === undefined ? CG.auth.groups() : groups;
    if (!Array.isArray(mine)) return { ok: false, reason: "groups-unknown" };
    return mine.some(g => String(g).toLowerCase() === need) ? { ok: true } : { ok: false, reason: "group" };
  };
  CG.appAllowed = (key, email, groups) => CG.appAccess(key, email, groups).ok;

  // The message to show when CG.appAllowed() says no.
  CG.appDeniedMessage = (key, email, groups) => {
    const app = CG.app(key) || { name: "This app" };
    const who = typeof CG_ACCESS_CONTACT !== "undefined" ? CG_ACCESS_CONTACT : "your administrator";
    switch (CG.appAccess(key, email, groups).reason) {
      case "group":
        return `You don't have access to ${app.name}. If you need it, please ask ${who} to add you.`;
      case "groups-unknown":
        return `${app.name} couldn't check your access - your Microsoft sign-in didn't include your group memberships. ` +
               `Please send a screenshot of this message to ${who}.`;
      default:
        return `${app.name} isn't available here yet. Please keep using your usual link.`;
    }
  };

  /* -----------------------------------------------------------------
     "Mobile view coming soon" - for apps marked phone: "coming-soon"
     in cg-config.js. Shown automatically on a phone; nothing to add to
     the app itself. "Continue anyway" hides it for the rest of the visit.
     ----------------------------------------------------------------- */
  // The app whose folder this page is in (null on the launcher).
  CG.currentApp = () => {
    if (!global.location || !CG.ROOT_URL) return null;
    const here = global.location.href.split(/[?#]/)[0];
    return CG.apps().find(a => a.folder && here.startsWith(CG.ROOT_URL + a.folder)) || null;
  };
  // A phone: mainly a touch screen, not a mouse (so never a computer, even with
  // Windows display scaling making the screen look small), whose short
  // side is under 600px (so not a tablet).
  CG.isPhone = () => {
    if (!global.screen || !global.matchMedia) return false;
    const touchOnly = global.matchMedia("(hover: none) and (pointer: coarse)").matches;
    return touchOnly && Math.min(global.screen.width, global.screen.height) < 600;
  };

  CG.showPhoneNotice = app => {
    if (!global.document || document.getElementById("cg-phone-notice")) return;
    const box = document.createElement("div");
    box.id = "cg-phone-notice";
    box.setAttribute("role", "dialog");
    box.setAttribute("aria-modal", "true");
    box.style.cssText = "position:fixed;top:0;left:0;width:100%;height:100%;z-index:2147483646;box-sizing:border-box;background:#1F3864;color:#fff;display:flex;" +
      "flex-direction:column;align-items:center;justify-content:center;text-align:center;padding:32px 24px;" +
      "font:16px 'Segoe UI',Calibri,Arial,sans-serif;overflow:auto";
    box.innerHTML =
      '<img src="' + CG.esc(SHARED_URL + "img/concept-logo-gold.png") + '" alt="Concept Group" style="width:180px;max-width:70%;height:auto;margin-bottom:28px">' +
      '<div style="width:56px;height:4px;background:#C9A227;border-radius:2px;margin:0 auto 24px"></div>' +
      '<div style="color:#C9A227;font-weight:700;letter-spacing:.5px;margin-bottom:8px">' + CG.esc(app.name) + "</div>" +
      '<h1 style="font-size:24px;margin:0 0 14px;color:#fff">Mobile view coming soon</h1>' +
      '<p style="margin:0 0 28px;line-height:1.5;color:#DDE6F5;max-width:340px">' + CG.esc(app.name) +
      " is designed for a computer screen. A phone version is on its way &mdash; for now, please use a computer or laptop.</p>" +
      '<a href="' + CG.esc(CG.ROOT_URL) + '" style="background:#C9A227;color:#1F3864;font-weight:700;text-decoration:none;' +
      'border-radius:8px;padding:12px 28px;margin-bottom:20px">Back to CG HUBS</a>' +
      '<button type="button" style="background:none;border:0;color:#DDE6F5;text-decoration:underline;font:inherit;' +
      'font-size:14px;cursor:pointer;padding:8px">Continue to the desktop version anyway</button>';
    // While the message shows, the desktop page underneath is hidden
    // completely. Otherwise its full width makes the phone zoom out to
    // fit it, and the message ends up off-screen.
    if (!document.getElementById("cg-phone-notice-style")) {
      const st = document.createElement("style");
      st.id = "cg-phone-notice-style";
      st.textContent =
        "html.cg-phone-notice-on body > *:not(#cg-phone-notice){display:none !important}" +
        "html.cg-phone-notice-on, html.cg-phone-notice-on body{overflow:hidden !important;width:100% !important;" +
        "min-width:0 !important;max-width:100% !important;height:100% !important;margin:0 !important;padding:0 !important}";
      document.head.appendChild(st);
    }
    box.querySelector("button").onclick = () => {
      store.set("cg-phone-continue-" + app.key, "1");
      box.remove();
      document.documentElement.classList.remove("cg-phone-notice-on");
    };
    document.documentElement.classList.add("cg-phone-notice-on");
    document.body.appendChild(box);
    global.scrollTo(0, 0);
  };

  CG.phoneCheck = () => {
    const app = CG.currentApp();
    if (!app || app.phone !== "coming-soon" || !CG.isPhone()) return;
    if (CG.isAuthReturnInChildWindow()) return;
    if (store.get("cg-phone-continue-" + app.key)) return;
    CG.showPhoneNotice(app);
  };

  /* -----------------------------------------------------------------
     The Hubs' own pop-ups, used instead of the browser's alert(),
     confirm() and prompt() - those are headed "conceptgrouppng.github.io
     says" and can't be styled.
       await CG.alert("Saved.")                    -> resolves when closed
       if (!(await CG.confirm("Delete it?"))) ...  -> true = OK
       const v = await CG.prompt("Invoice #", "INV-1") -> text, or null
     Options (second argument): title (default: the Hub's name), okLabel,
     cancelLabel, danger (red OK button). The message is plain text; line
     breaks show as line breaks. Enter = OK, Esc / click outside = Cancel.
     Colour: a Hub sets --cg-dlg-accent in its CSS (default Concept navy).
     ----------------------------------------------------------------- */
  const DLG_CSS =
    ".cg-dlg-overlay{position:fixed;inset:0;z-index:2147483000;background:rgba(15,23,42,.45);display:flex;align-items:center;justify-content:center;padding:20px}" +
    ".cg-dlg{background:#fff;color:#1a2744;border-top:4px solid var(--cg-dlg-accent,#1a2744);border-radius:12px;box-shadow:0 18px 50px rgba(15,23,42,.3);" +
    "width:min(480px,100%);max-height:85vh;overflow:auto;padding:20px 22px 16px;box-sizing:border-box;font:14px/1.5 -apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Arial,sans-serif;text-align:left}" +
    ".cg-dlg-title{font-size:15px;font-weight:700;margin:0 0 10px}" +
    ".cg-dlg-body{font-size:13.5px;line-height:1.55;white-space:pre-line;color:#334155}" +
    ".cg-dlg-input{display:block;width:100%;box-sizing:border-box;margin-top:12px;border:1px solid #cbd5e1;border-radius:7px;padding:8px 10px;font:inherit;font-size:13.5px;color:#1a2744}" +
    ".cg-dlg-input:focus{outline:2px solid var(--cg-dlg-accent,#1a2744);outline-offset:0;border-color:transparent}" +
    ".cg-dlg-btns{display:flex;justify-content:flex-end;gap:10px;margin-top:18px}" +
    ".cg-dlg-btns button{font:inherit;font-size:13px;font-weight:600;border-radius:8px;padding:8px 18px;cursor:pointer}" +
    ".cg-dlg-cancel{background:#fff;border:1px solid #cbd5e1;color:#475569}.cg-dlg-cancel:hover{border-color:#94a3b8;color:#1a2744}" +
    ".cg-dlg-ok{background:var(--cg-dlg-accent,#1a2744);border:1px solid var(--cg-dlg-accent,#1a2744);color:#fff}.cg-dlg-ok:hover{filter:brightness(1.1)}" +
    ".cg-dlg-ok.danger{background:#dc2626;border-color:#dc2626}";

  CG.dialog = (opts = {}) => new Promise(resolve => {
    if (!global.document || !document.body) { resolve(opts.input != null ? null : !opts.cancelLabel); return; }
    if (!document.getElementById("cg-dlg-style")) {
      const st = document.createElement("style");
      st.id = "cg-dlg-style";
      st.textContent = DLG_CSS;
      document.head.appendChild(st);
    }
    const app = CG.currentApp();
    const title = opts.title || (app ? app.name : "CG HUBS");
    const hasInput = opts.input != null;
    const prevFocus = document.activeElement;
    const overlay = document.createElement("div");
    overlay.className = "cg-dlg-overlay";
    overlay.innerHTML =
      '<div class="cg-dlg" role="' + (opts.cancelLabel ? "alertdialog" : "dialog") + '" aria-modal="true" aria-label="' + CG.esc(title) + '">' +
      '<div class="cg-dlg-title">' + CG.esc(title) + "</div>" +
      '<div class="cg-dlg-body">' + CG.esc(opts.message) + "</div>" +
      (hasInput ? '<input type="text" class="cg-dlg-input">' : "") +
      '<div class="cg-dlg-btns">' +
      (opts.cancelLabel ? '<button type="button" class="cg-dlg-cancel">' + CG.esc(opts.cancelLabel) + "</button>" : "") +
      '<button type="button" class="cg-dlg-ok' + (opts.danger ? " danger" : "") + '">' + CG.esc(opts.okLabel || "OK") + "</button>" +
      "</div></div>";
    const input = overlay.querySelector(".cg-dlg-input");
    if (input) input.value = String(opts.input);
    const close = ok => {
      document.removeEventListener("keydown", onKey, true);
      overlay.remove();
      try { if (prevFocus && prevFocus.focus) prevFocus.focus(); } catch (e) { /* gone */ }
      resolve(hasInput ? (ok ? input.value : null) : (opts.cancelLabel ? ok : true));
    };
    const onKey = e => {
      if (e.key === "Escape") { e.preventDefault(); close(false); }
      else if (e.key === "Enter") {
        e.preventDefault();
        close(!(document.activeElement && document.activeElement.classList.contains("cg-dlg-cancel")));
      } else if (e.key === "Tab") { // keep focus inside the pop-up
        const els = Array.from(overlay.querySelectorAll("input,button"));
        const i = els.indexOf(document.activeElement);
        e.preventDefault();
        els[(i + (e.shiftKey ? els.length - 1 : 1)) % els.length].focus();
      }
    };
    overlay.querySelector(".cg-dlg-ok").addEventListener("click", () => close(true));
    const cancel = overlay.querySelector(".cg-dlg-cancel");
    if (cancel) cancel.addEventListener("click", () => close(false));
    overlay.addEventListener("mousedown", e => { if (e.target === overlay) close(false); });
    document.addEventListener("keydown", onKey, true);
    document.body.appendChild(overlay);
    if (input) { input.focus(); input.select(); } else overlay.querySelector(".cg-dlg-ok").focus();
  });
  CG.alert = (message, opts) => CG.dialog(Object.assign({ message }, opts));
  CG.confirm = (message, opts) => CG.dialog(Object.assign({ message, cancelLabel: "Cancel" }, opts));
  CG.prompt = (message, value, opts) => CG.dialog(Object.assign({ message, input: value == null ? "" : value, cancelLabel: "Cancel" }, opts));

  /* -----------------------------------------------------------------
     Sign-in (MSAL Browser 3.x, PKCE, full-page redirects only)
     ----------------------------------------------------------------- */
  let msalApp = null, scopes = DEFAULT_SCOPES, appKey = "", keepAliveTimer = null;
  let cacheLocation = "sessionStorage";
  const markerKey = () => `cg.authRedirectAt.${appKey}`;
  const markRedirect = () => store.set(markerKey(), String(Date.now()));
  const clearRedirect = () => store.del(markerKey());
  const redirectRecentlyTried = () => {
    const t = parseInt(store.get(markerKey()) || "0", 10);
    return !!t && (Date.now() - t) < REDIRECT_GUARD_MS;
  };

  // True when this page has only been loaded as Microsoft's return page inside
  // a popup or hidden iframe. The app must then do nothing - this is what
  // caused the Oct 2026 "sign-in window keeps opening" loop in CG Time.
  CG.isAuthReturnInChildWindow = () => {
    const frag = "&" + String(global.location.hash || "").replace(/^#/, "");
    if (!/&(code|error)=/.test(frag)) return false;
    let inFrame = false;
    try { inFrame = global.self !== global.top; } catch (e) { inFrame = true; }
    const inPopup = !!global.opener && global.opener !== global;
    return inFrame || inPopup;
  };

  // The return address is always the app's folder (…/psp/), even if the page
  // was opened as …/psp/index.html - it must match what is registered in Entra.
  CG.redirectUri = () => global.location.origin + global.location.pathname.replace(/index\.html$/i, "");

  function msalConfig(clientId, tenantId) {
    return {
      auth: {
        clientId,
        authority: `${LOGIN_HOST}/${tenantId}`,
        redirectUri: CG.redirectUri(),
        navigateToLoginRequestUrl: true,
        // Microsoft's fixed endpoints for this tenant, supplied inline so that
        // browser blockers can't stop sign-in by blocking the discovery lookups.
        knownAuthorities: ["login.microsoftonline.com"],
        cloudDiscoveryMetadata: JSON.stringify({
          tenant_discovery_endpoint: `${LOGIN_HOST}/${tenantId}/v2.0/.well-known/openid-configuration`,
          "api-version": "1.1",
          metadata: [{
            preferred_network: "login.microsoftonline.com",
            preferred_cache: "login.windows.net",
            aliases: ["login.microsoftonline.com", "login.windows.net", "login.microsoft.com", "sts.windows.net"]
          }]
        }),
        authorityMetadata: JSON.stringify({
          authorization_endpoint: `${LOGIN_HOST}/${tenantId}/oauth2/v2.0/authorize`,
          token_endpoint: `${LOGIN_HOST}/${tenantId}/oauth2/v2.0/token`,
          end_session_endpoint: `${LOGIN_HOST}/${tenantId}/oauth2/v2.0/logout`,
          issuer: `${LOGIN_HOST}/${tenantId}/v2.0`,
          jwks_uri: `${LOGIN_HOST}/${tenantId}/discovery/v2.0/keys`
        })
      },
      // sessionStorage (default): signed out when the browser closes.
      // Phone apps pass cacheLocation: "localStorage" to stay signed in.
      cache: { cacheLocation, storeAuthStateInCookie: false }
    };
  }

  // Turns a sign-in failure into something a person can act on.
  CG.describeAuthError = e => {
    const raw = e ? `${e.errorCode || ""} ${e.message || e}`.trim() : "unknown error";
    if (/endpoints_resolution_error|untrusted_authority|network_error|no_network_connectivity|post_request_failed|get_request_failed|Failed to fetch|ERR_BLOCKED/i.test(raw)) {
      return "Couldn't sign in — your browser blocked this page from reaching Microsoft sign-in " +
        "(login.microsoftonline.com). In Microsoft Edge this is usually Tracking prevention set to Strict: " +
        "Settings → Privacy, search, and services → Tracking prevention → choose Balanced, or add " +
        global.location.hostname + " under Exceptions. Otherwise an ad/tracker-blocking extension is " +
        "blocking it - switch it off for this site. Then refresh and sign in again. Technical detail: " + raw;
    }
    return "Couldn't sign in — " + raw;
  };

  CG.auth = {
    /* Call once when the page loads.
         await CG.auth.init({ app: "psp" })
       Options: scopes, clientId (if not in cg-config.js), and
       cacheLocation: "localStorage" for phone apps that should stay signed in.
       Returns the signed-in account, or null if the person needs to click
       Sign in (show your sign-in screen). Throws only with a message that
       can be shown on screen as it is (use CG.describeAuthError). */
    async init(opts = {}) {
      appKey = opts.app || "";
      const app = CG.app(appKey);
      const clientId = opts.clientId || (app && app.clientId);
      if (!clientId) throw new Error(`CG.auth.init: no client ID for app "${appKey}" in cg-config.js`);
      if (opts.scopes) scopes = opts.scopes;
      if (opts.cacheLocation === "localStorage") cacheLocation = "localStorage";
      if (CG.isAuthReturnInChildWindow()) return null;   // leave the response for the parent window
      if (!global.msal || !global.msal.PublicClientApplication) {
        throw new Error("Microsoft sign-in library (MSAL) didn't load - check the internet connection or a browser blocker, then refresh.");
      }
      msalApp = new global.msal.PublicClientApplication(msalConfig(clientId, CG_TENANT.TENANT_ID));
      await msalApp.initialize();

      let result;
      try { result = await msalApp.handleRedirectPromise(); }
      catch (e) { clearRedirect(); throw new Error(CG.describeAuthError(e)); }

      const accounts = msalApp.getAllAccounts();
      if (result && result.account) msalApp.setActiveAccount(result.account);
      else if (accounts.length) msalApp.setActiveAccount(msalApp.getActiveAccount() || accounts[0]);
      else return null;

      // Make sure a token can actually be obtained before the app starts.
      const t = await CG.auth.token({ interactive: true });
      if (!t) return null;            // navigating away to Microsoft sign-in
      clearRedirect();
      CG.auth.startKeepAlive();
      // Usage telemetry for Mission Control (only apps that can write to
      // SharePoint; never blocks or breaks the app). opts.telemetry: false skips it.
      if (opts.telemetry !== false) CG.telemetry.start(appKey);
      // "A new version is available - Refresh" after future updates.
      CG.updates.start();
      return msalApp.getActiveAccount();
    },

    account: () => (msalApp ? msalApp.getActiveAccount() : null),
    // Group Object IDs from the sign-in ("groups" claim), lower-case, or
    // null if the sign-in didn't include them (claim not switched on for
    // this app registration, or the person is in more than 200 groups).
    groups: () => {
      const claims = (CG.auth.account() || {}).idTokenClaims || {};
      return Array.isArray(claims.groups) ? claims.groups.map(g => String(g).toLowerCase()) : null;
    },
    email: () => String((CG.auth.account() || {}).username || "").toLowerCase(),

    /* interactive:false (default) never leaves the page - it throws.
       interactive:true (page load only) falls back to ONE same-window
       redirect at most every 2 minutes, then shows the real error. */
    async token({ interactive = false, forceRefresh = false } = {}) {
      if (!msalApp) throw new Error("Not signed in yet.");
      const account = msalApp.getActiveAccount();
      const request = { scopes, account, forceRefresh };
      try {
        return (await msalApp.acquireTokenSilent(request)).accessToken;
      } catch (e) {
        if (!interactive) throw e;
        if (redirectRecentlyTried()) {
          clearRedirect();
          const who = account && account.username ? account.username : "this account";
          const code = e && (e.errorCode || e.name) ? (e.errorCode || e.name) : "unknown_error";
          const detail = e && (e.errorMessage || e.message) ? (e.errorMessage || e.message) : String(e);
          throw new Error(`Microsoft sign-in worked for ${who}, but this app still couldn't get permission to read SharePoint (${code}). ${detail} — please send a screenshot of this message to IT.`);
        }
        markRedirect();
        await msalApp.acquireTokenRedirect(request);
        return null;
      }
    },

    /* The sign-in (ID) token, for our own services that need to know who is
       signed in - e.g. the CG Time Attendance face check, which checks this
       token itself. Renewed quietly if it has less than 5 minutes left.
       Never redirects; throws if it can't be obtained. */
    async idToken() {
      if (!msalApp) throw new Error("Not signed in yet.");
      const account = msalApp.getActiveAccount();
      let r = await msalApp.acquireTokenSilent({ scopes, account });
      const exp = r && r.idTokenClaims ? Number(r.idTokenClaims.exp) || 0 : 0;
      if (!r || !r.idToken || exp - Date.now() / 1000 < 300) {
        r = await msalApp.acquireTokenSilent({ scopes, account, forceRefresh: true });
      }
      if (!r || !r.idToken) throw new Error("Couldn't confirm your sign-in - please sign out and in again.");
      return r.idToken;
    },

    /* A quiet token for an OPTIONAL extra permission (e.g. reading staff
       photos). Never redirects; returns null if the permission isn't
       granted, so the feature can simply switch itself off. */
    async tokenFor(extraScopes) {
      if (!msalApp || !msalApp.getActiveAccount()) return null;
      try { return (await msalApp.acquireTokenSilent({ scopes: extraScopes, account: msalApp.getActiveAccount() })).accessToken; }
      catch (e) { return null; }
    },

    signIn() {
      clearRedirect(); markRedirect();
      return msalApp.loginRedirect({ scopes }).catch(e => { clearRedirect(); throw new Error(CG.describeAuthError(e)); });
    },
    signOut() {
      return msalApp.logoutRedirect({ account: msalApp.getActiveAccount() });
    },

    // Keeps the token fresh so a tab left open over lunch can still save.
    startKeepAlive() {
      if (keepAliveTimer) return;
      keepAliveTimer = setInterval(() => {
        CG.auth.token().catch(err => console.warn("Background token refresh failed - will retry on next request.", err));
      }, KEEPALIVE_MS);
    }
  };

  /* -----------------------------------------------------------------
     "Session expired" banner - shown instead of raw errors
     ----------------------------------------------------------------- */
  let bannerShown = false;
  // An app with its own "session expired" banner can set
  //   CG.onSessionExpired = { show: fn, hide: fn }
  // and the core will call those instead of showing its own.
  CG.onSessionExpired = null;
  CG.showSessionExpired = () => {
    if (bannerShown) return;
    bannerShown = true;
    if (CG.onSessionExpired && CG.onSessionExpired.show) { CG.onSessionExpired.show(); return; }
    if (!global.document) return;
    let b = document.getElementById("cg-session-banner");
    if (!b) {
      b = document.createElement("div");
      b.id = "cg-session-banner";
      b.setAttribute("role", "alert");
      b.style.cssText = "position:fixed;top:0;left:0;right:0;z-index:99999;display:flex;gap:12px;align-items:center;" +
        "justify-content:center;padding:10px 16px;background:#B03030;color:#fff;font:14px 'Segoe UI',Calibri,Arial,sans-serif";
      b.innerHTML = 'Your session has expired - please sign in again to continue. ' +
        '<button type="button" style="background:#fff;color:#B03030;border:0;border-radius:4px;padding:6px 14px;font-weight:600;cursor:pointer">Sign in</button>';
      b.querySelector("button").onclick = () => CG.auth.signIn().catch(e => CG.alert(e.message));
      document.body.appendChild(b);
    }
    b.style.display = "flex";
  };
  const hideSessionExpired = () => {
    if (!bannerShown) return;
    bannerShown = false;
    if (CG.onSessionExpired && CG.onSessionExpired.hide) { CG.onSessionExpired.hide(); return; }
    const b = global.document && document.getElementById("cg-session-banner");
    if (b) b.style.display = "none";
  };

  /* -----------------------------------------------------------------
     Microsoft Graph requests
     ----------------------------------------------------------------- */
  // Readable message from a Graph error response. The error also carries
  // err.status (e.g. 404), err.code (Graph's code, e.g. "itemNotFound") and
  // err.body (the raw response text) for apps that need the detail.
  async function graphError(res) {
    let msg = `${res.status} ${res.statusText || ""}`.trim(), code = "", body = "";
    try { body = await res.text(); } catch (e) { /* no body */ }
    try { const j = JSON.parse(body); if (j && j.error) { if (j.error.message) msg = j.error.message; code = j.error.code || ""; } } catch (e) { /* not JSON */ }
    const err = new Error(msg);
    err.status = res.status;
    err.code = code;
    err.body = body;
    return err;
  }

  /* CG.graph(method, url, body?, headers?, opts?)
     url may be a full URL or a path like "/sites/…".
     opts.quiet: true - don't report problems to telemetry (telemetry's own calls).
     - 401: one silent token refresh and replay; if that fails, the session
       banner is shown and a plain "session expired" error is thrown.
     - 429 / 503: waits (Retry-After, else 2s, 4s, 8s) and retries.
     - Other errors throw with Graph's own message and err.status set. */
  CG.graph = async function (method, url, body, headers, opts) {
    const quiet = !!(opts && opts.quiet);
    const full = /^https?:/i.test(url) ? url : GRAPH + url;
    // Objects are sent as JSON; a string is taken to be JSON already and sent
    // as it is; a Blob/File is sent as raw content.
    const isBlob = !!(global.Blob && body instanceof global.Blob);
    const isJson = body !== undefined && body !== null && !isBlob;
    // If the sign-in can't be renewed quietly, show the banner and a plain
    // message - never Microsoft's technical error text.
    const tokenOrExpired = async forceRefresh => {
      try { return await CG.auth.token({ forceRefresh }); }
      catch (e) {
        console.warn("Silent token renewal failed.", e);
        CG.showSessionExpired();
        const err = new Error("Your session has expired. Please sign in again to continue.");
        err.status = 401;
        throw err;
      }
    };
    const send = async (forceRefresh = false) => fetch(full, {
      method,
      headers: Object.assign({ Authorization: "Bearer " + await tokenOrExpired(forceRefresh) },
        isJson ? { "Content-Type": "application/json" } : {}, headers || {}),
      body: body === undefined || body === null ? undefined : (isJson && typeof body !== "string" ? JSON.stringify(body) : body)
    });

    let res, busy = 0;
    for (;;) {
      res = await send();
      if ((res.status === 429 || res.status === 503) && busy < MAX_BUSY_RETRIES) {
        if (!quiet) CG.telemetry.throttled();
        const after = parseInt(res.headers && res.headers.get ? res.headers.get("Retry-After") || "" : "", 10);
        await sleep((after > 0 ? Math.min(after, 30) : 2 ** (busy + 1)) * 1000);
        busy++;
        continue;
      }
      break;
    }

    if (res.status === 401) {
      try { res = await send(true); } catch (e) { console.warn("Token refresh after 401 failed.", e); }
      if (res.status === 401) {
        CG.showSessionExpired();
        const err = new Error("Your session has expired. Please sign in again to continue.");
        err.status = 401;
        throw err;
      }
    }
    if (!res.ok) {
      const err = await graphError(res);
      // SharePoint busy or broken (not "not found" etc., which apps often expect)
      if (!quiet && (res.status === 429 || res.status >= 500)) {
        CG.telemetry.error("graph", `${res.status} ${err.message}`, `${method} ${String(full).split("?")[0].replace(GRAPH, "")}`);
      }
      throw err;
    }
    hideSessionExpired();
    if (res.status === 204) return null;
    return res.json().catch(() => null);
  };

  /* -----------------------------------------------------------------
     SharePoint lists
     ----------------------------------------------------------------- */
  const siteIds = {};
  // "/sites/PSP_Test" -> Graph site id (looked up once, then remembered)
  async function siteId(sitePath) {
    if (!siteIds[sitePath]) siteIds[sitePath] = (await CG.graph("GET", `/sites/${CG_TENANT.SP_HOST}:${sitePath}`)).id;
    return siteIds[sitePath];
  }
  const listUrl = async (sitePath, list) => `/sites/${await siteId(sitePath)}/lists/${encodeURIComponent(list)}/items`;

  CG.sp = {
    siteId,

    // Every item of a list, page by page. Returns [{ id, ...fields }].
    // query: extra OData, e.g. "&$filter=fields/IsActive eq 1"
    async items(sitePath, list, query = "") {
      let url = `${await listUrl(sitePath, list)}?expand=fields&$top=999${query}`;
      const out = [];
      while (url) {
        const page = await CG.graph("GET", url);
        (page.value || []).forEach(i => out.push(Object.assign({ id: i.id }, i.fields)));
        url = page["@odata.nextLink"] || null;
      }
      return out;
    },

    async create(sitePath, list, fields) {
      const r = await CG.graph("POST", await listUrl(sitePath, list), { fields });
      return Object.assign({ id: r.id }, r.fields);
    },
    async update(sitePath, list, id, fields) {
      return CG.graph("PATCH", `${await listUrl(sitePath, list)}/${id}/fields`, fields);
    },
    async remove(sitePath, list, id) {
      return CG.graph("DELETE", `${await listUrl(sitePath, list)}/${id}`);
    },

    /* Create (id empty) or update (id given). Any column SharePoint says it
       doesn't recognise is dropped and the save retried - the proven
       saveWithFieldFallback behaviour. Returns { id, ...fields, skipped: [] }. */
    async save(sitePath, list, id, fields) {
      const f = Object.assign({}, fields), skipped = [];
      for (let attempt = 0; attempt < 10; attempt++) {
        try {
          const r = id ? await CG.sp.update(sitePath, list, id, f) : await CG.sp.create(sitePath, list, f);
          if (skipped.length) console.warn(`${list}: columns not on the list, skipped:`, skipped);
          return Object.assign({ id: id || r.id }, r, { skipped });
        } catch (e) {
          const m = /Field '([^']+)' is not recognized/i.exec(e.message || "");
          if (m && Object.prototype.hasOwnProperty.call(f, m[1])) { skipped.push(m[1]); delete f[m[1]]; continue; }
          throw e;
        }
      }
      throw new Error(`${list}: too many unrecognised columns - save abandoned.`);
    },

    isMissingList: e => e && (e.status === 404 || /not (be )?found|does not exist/i.test(e.message || "")),
    isForbidden:   e => e && (e.status === 403 || /access denied|forbidden|not authorized/i.test(e.message || ""))
  };

  /* -----------------------------------------------------------------
     Public holidays - ONE source of truth for every Hub: PSP HUB's
     PSP_Public_Holidays list (on PSP HUB's site). Read only; add each
     year's holidays in PSP HUB as usual.
       Title = country (Papua New Guinea), Abbreviation = code (PNG),
       Holiday / PH_Date (Graph may expose them as field_1 / field_2).
     Never allowed to stop an app opening: if the list can't be read
     (e.g. no access to PSP HUB's site), status() is "unavailable" and
     every lookup simply finds no holidays.

       await CG.holidays.load()            - once per visit (load(true) re-reads)
       CG.holidays.on("2026-12-25", "PNG") - [{ date, name, code, country }]
       CG.holidays.inRange(from, to, "PNG")
     ----------------------------------------------------------------- */
  const H = { list: [], status: "not-loaded", loading: null };
  // PH_Date may arrive as "2026-12-25T00:00:00Z" (stored as local midnight
  // PNG = 14:00 the day before in UTC), a plain "2026-12-25", or an Excel
  // serial number. Always resolve to the PNG calendar date.
  function holidayDate(raw) {
    if (raw == null || raw === "") return "";
    if (typeof raw === "number" || /^\d+(\.\d+)?$/.test(String(raw))) {
      const d = new Date(Math.round((Number(raw) - 25569) * 86400000));
      return isNaN(d) ? "" : `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
    }
    const s = String(raw);
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    const d = new Date(s);
    return isNaN(d) ? "" : CG.date.ymd(d);
  }
  CG.holidays = {
    LIST: "PSP_Public_Holidays",
    DEFAULT_COUNTRY: "PNG",
    parse(items) {
      return (items || []).map(f => ({
        date: holidayDate(f.PH_Date != null ? f.PH_Date : f.field_2),
        name: String(f.Holiday || f.field_1 || "Public Holiday").trim(),
        code: String(f.Abbreviation || "").trim().toUpperCase(),
        country: String(f.Title || "").trim()
      })).filter(h => h.date);
    },
    async load(force) {
      if (H.status === "ok" && !force) return H.list;
      if (H.loading && !force) return H.loading;
      H.loading = (async () => {
        try {
          const psp = CG.app("psp");
          const items = await CG.sp.items((psp && psp.site) || "/sites/PSP_Test", CG.holidays.LIST);
          H.list = CG.holidays.parse(items);
          H.status = "ok";
        } catch (e) {
          if (global.console) console.warn("PSP HUB public holidays not available - carrying on without them.", e);
          H.list = []; H.status = "unavailable";
        }
        H.loading = null;
        return H.list;
      })();
      return H.loading;
    },
    status: () => H.status,
    all: () => H.list.slice(),
    _set(list) { H.list = list || []; H.status = "ok"; },
    matches(h, code) {
      const c = String(code || CG.holidays.DEFAULT_COUNTRY).toUpperCase();
      return h.code === c || (!h.code && c === CG.holidays.DEFAULT_COUNTRY);
    },
    on(dateStr, code) {
      const d = String(dateStr || "").slice(0, 10);
      return H.list.filter(h => h.date === d && CG.holidays.matches(h, code));
    },
    inRange(from, to, code) {
      return H.list.filter(h => h.date >= from && h.date <= to && CG.holidays.matches(h, code))
                   .sort((a, b) => a.date.localeCompare(b.date));
    },
    label: hs => (hs || []).map(h => h.name).join(" / ")
  };

  /* -----------------------------------------------------------------
     Telemetry for Mission Control
     -----------------------------------------------------------------
     One row per visit in CG_HubSessions (created when the app starts,
     refreshed every few minutes while the page is on screen), and one
     row per error in CG_HubErrors. Settings: CG_TELEMETRY in cg-config.js.

     Rules:
       - It must never break or slow an app: everything is caught, and
         it switches itself off for the visit if the lists are missing,
         access is refused, or SharePoint fails 3 times in a row.
       - Only apps that can write to SharePoint take part (not the
         launcher, not Mission Control itself).
       - Each browser removes its own person's rows older than keepDays,
         at most once a day.
     Times sent to SharePoint are moments (toISOString is right for those);
     calendar dates elsewhere still use CG.date.

     Apps may also call:
       CG.telemetry.screen("Invoices")            - a screen was opened
       CG.telemetry.error("save", message, detail) - an error worth seeing
     ----------------------------------------------------------------- */
  const T = { on: false, sid: "", app: "", item: null, started: null, views: 0, screens: [], errors: 0, lastActive: 0, drop: new Set(),
              errorsSent: 0, throttles: 0, fails: 0, last: 0, timer: null, recent: {}, queue: Promise.resolve() };
  const tcfg = () => (typeof CG_TELEMETRY !== "undefined" && CG_TELEMETRY && CG_TELEMETRY.enabled !== false) ? CG_TELEMETRY : null;
  const canWrite = () => scopes.some(sc => /^Sites\.(ReadWrite|Manage|FullControl)\.All$/i.test(sc));
  const cut = (v, n) => { const t = String(v ?? ""); return t.length > n ? t.slice(0, n - 1) + "…" : t; };
  const tg = (method, url, body, headers) => CG.graph(method, url, body, headers, { quiet: true });
  const tUrl = async list => `/sites/${await siteId(tcfg().site)}/lists/${encodeURIComponent(list)}/items`;

  function browserName() {
    const ua = String((global.navigator && global.navigator.userAgent) || "");
    const m = /Edg\/(\d+)/.exec(ua) || /OPR\/(\d+)/.exec(ua);
    if (m) return (ua.includes("Edg/") ? "Edge " : "Opera ") + m[1];
    const c = /Chrome\/(\d+)/.exec(ua); if (c) return "Chrome " + c[1];
    const f = /Firefox\/(\d+)/.exec(ua); if (f) return "Firefox " + f[1];
    const s = /Version\/(\d+).*Safari/.exec(ua); if (s) return "Safari " + s[1];
    return cut(ua, 60) || "Unknown";
  }
  // Which copy of the app is running: core version + when the page was published
  // (GitHub Pages' Last-Modified). Spots people still on an old, cached build.
  function buildText() {
    const lm = global.document && document.lastModified ? new Date(document.lastModified) : null;
    const page = lm && !isNaN(lm) ? `${CG.date.ymd(lm)} ${CG.date.hhmm(lm)}` : "?";
    return `core ${CG.VERSION} · page ${page}`;
  }
  function loadMs() {
    try {
      const n = global.performance && performance.getEntriesByType && performance.getEntriesByType("navigation")[0];
      const v = n ? (n.loadEventEnd || n.domComplete || 0) : 0;
      return v > 0 ? Math.round(v) : null;
    } catch (e) { return null; }
  }
  function noteScreen(name) {
    const n = cut(String(name || "").replace(/^#\/?/, "").trim(), 40);
    if (n && !T.screens.includes(n) && T.screens.length < 30) T.screens.push(n);
  }
  // Run telemetry work one job at a time, never throwing into the app.
  function tq(job) {
    T.queue = T.queue.then(() => (T.on ? job() : null)).then(() => { T.fails = 0; }, e => {
      T.fails++;
      if (CG.sp.isMissingList(e) || CG.sp.isForbidden(e) || T.fails >= 3) {
        console.warn("CG telemetry switched off for this visit:", e && e.message);
        CG.telemetry.stop();
      }
    });
    return T.queue;
  }
  // Save to a telemetry list; a column the list doesn't have yet (e.g. a new
  // one before its set-up step has been run) is left out instead of failing.
  async function tsave(method, url, fields, wrap) {
    for (let i = 0; i < 5; i++) {
      const f = Object.assign({}, fields);
      T.drop.forEach(k => delete f[k]);
      try { return await tg(method, url, wrap ? { fields: f } : f); }
      catch (e) {
        const m = /Field '([^']+)' is not recognized/i.exec((e && e.message) || "");
        if (m && !T.drop.has(m[1])) { T.drop.add(m[1]); continue; }
        throw e;
      }
    }
    throw new Error("Telemetry: too many unknown columns");
  }
  // Every few minutes while the Hub is OPEN (on screen or not), so Mission
  // Control knows who has it open. LastActive says when the person last
  // clicked, typed or scrolled in it, so "open" and "active" can be told apart.
  function beat() {
    if (!T.on || !T.item) return;
    T.last = Date.now();
    return tq(async () => tsave("PATCH", `${await tUrl(tcfg().sessions)}/${T.item}/fields`, {
      LastSeen: new Date().toISOString(), LastActive: new Date(T.lastActive || Date.now()).toISOString(),
      PageViews: T.views, Screens: T.screens.join(", "), ErrorCount: T.errors, Throttles: T.throttles, LoadMs: loadMs()
    }));
  }
  function cleanup() {
    const c = tcfg(), days = Number(c.keepDays) || 90;
    const key = "cg.telemetry.cleanup", today = CG.date.today();
    try { if (global.localStorage && localStorage.getItem(key) === today) return; } catch (e) { /* storage blocked */ }
    try { if (global.localStorage) localStorage.setItem(key, today); } catch (e) { /* storage blocked */ }
    const before = new Date(Date.now() - days * 86400000).toISOString();
    const prefer = { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" };
    [[c.sessions, "LastSeen"], [c.errors, "Created"]].forEach(([list, col]) => tq(async () => {
      const base = await tUrl(list);
      const page = await tg("GET", `${base}?$select=id&$expand=fields($select=${col})&$filter=fields/${col} lt '${before}'&$top=50`, undefined, prefer);
      for (const i of (page && page.value) || []) await tg("DELETE", `${base}/${i.id}`);
    }));
  }

  CG.telemetry = {
    enabled: () => T.on,
    sessionId: () => T.sid,

    start(app) {
      try {
        if (T.on || !global.document || !tcfg() || !canWrite()) return;
        T.on = true; T.app = app || "unknown"; T.started = new Date(); T.views = 1; T.lastActive = Date.now();
        T.sid = Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 8);
        noteScreen(global.location && global.location.hash);
        const acct = CG.auth.account() || {};
        tq(async () => {
          const now = new Date().toISOString();
          const r = await tsave("POST", await tUrl(tcfg().sessions), {
            Title: T.sid, App: T.app, UserName: cut(acct.name || acct.username, 255), UserEmail: CG.auth.email(),
            StartedAt: now, LastSeen: now, LastActive: new Date(T.lastActive).toISOString(), PageViews: 1, Screens: T.screens.join(", "), ErrorCount: T.errors,
            Throttles: T.throttles, Build: cut(buildText(), 255), LoadMs: loadMs(),
            Device: CG.isPhone() ? "Phone" : "Desktop", Browser: cut(browserName(), 255)
          }, true);
          T.item = r && r.id;
          T.last = Date.now();
        });
        cleanup();
        const every = Math.max(1, Number(tcfg().heartbeatMinutes) || 2) * 60000;
        T.timer = setInterval(beat, every);
        global.addEventListener("hashchange", () => { T.views++; noteScreen(global.location.hash); });
        // Using the Hub: a click, key, scroll or touch makes the person "active".
        const touched = () => { T.lastActive = Date.now(); };
        ["pointerdown", "keydown", "wheel", "touchstart"].forEach(t =>
          global.addEventListener(t, touched, { capture: true, passive: true }));
        // Back on screen after a while away: active again, and say so straight away.
        document.addEventListener("visibilitychange", () => {
          if (document.visibilityState !== "visible") return;
          touched();
          if (Date.now() - T.last > 60000) beat();
        });
        global.addEventListener("error", e => {
          const msg = e && e.message ? e.message : "";
          if (!msg || /^Script error\.?$/i.test(msg) || /ResizeObserver loop/i.test(msg)) return;   // other sites' scripts / harmless
          CG.telemetry.error("script", msg, `${e.filename || ""}:${e.lineno || ""}\n${(e.error && e.error.stack) || ""}`);
        });
        global.addEventListener("unhandledrejection", e => {
          const r = e && e.reason;
          if (r && r.status === 401) return;              // the session banner handles these
          CG.telemetry.error("unhandled", (r && r.message) || String(r), (r && r.stack) || "");
        });
      } catch (e) {
        console.warn("CG telemetry couldn't start:", e && e.message);
        T.on = false;
      }
    },

    screen(name) { if (T.on) { T.views++; noteScreen(name); } },
    throttled() { if (T.on) T.throttles++; },

    error(kind, message, detail) {
      try {
        if (!T.on) return;
        T.errors++;
        const max = Number(tcfg().maxErrorsPerSession) || 20;
        const sig = `${kind}|${message}`;
        if (T.recent[sig] && Date.now() - T.recent[sig] < 60000) return;   // same error again within a minute
        T.recent[sig] = Date.now();
        if (T.errorsSent >= max) return;
        T.errorsSent++;
        const acct = CG.auth.account() || {};
        const page = global.location ? `${global.location.pathname}${global.location.hash || ""}` : "";
        tq(async () => tg("POST", await tUrl(tcfg().errors), { fields: {
          Title: cut(kind || "error", 255), App: T.app, UserName: cut(acct.name || acct.username, 255),
          Message: cut(message, 2000), Detail: cut(detail, 4000), SessionId: T.sid, Page: cut(page, 255)
        } }));
      } catch (e) { /* never let error reporting cause an error */ }
    },

    stop() {
      T.on = false;
      if (T.timer) clearInterval(T.timer);
      T.timer = null;
    },

    // For tests: wait for queued telemetry work to finish; send a heartbeat now.
    _flush: () => T.queue,
    _beat: () => beat(),
    _state: () => Object.assign({}, T)
  };

  /* -----------------------------------------------------------------
     "A new version is available" bar
     -----------------------------------------------------------------
     A page left open keeps running the code it loaded with - laptops that
     sleep overnight keep a Hub open for days, so people can miss an update
     (and, before Nov 2026, telemetry) entirely. Every 15 minutes, and when
     the page comes back on screen, the core asks GitHub Pages whether this
     page or the shared files have changed since it loaded. If so it shows a
     small bar with a Refresh button. It never reloads by itself - there may
     be unsaved work. "Later" hides it for 2 hours.
     Two steps, so the bar only appears for a real change: the cheap check
     is the ETag/Last-Modified headers, but GitHub Pages' servers can hand
     out different header values for the very same file. So when the
     headers differ, the core downloads the three files and compares their
     contents with a copy taken a minute after the page opened; the bar
     shows only if the contents differ. (Before core 1.9.1 the headers
     alone decided, and the bar came up with nothing new published.)
     Only on the real site (https), so tests and local copies never ask.
     ----------------------------------------------------------------- */
  const UPD_EVERY_MS = 15 * 60 * 1000, UPD_SNOOZE_MS = 2 * 60 * 60 * 1000;
  const U = { on: false, base: null, content: null, last: 0, shown: false, snoozeUntil: 0, timer: null };
  const versionUrls = () => [String(global.location.href).split(/[?#]/)[0], SHARED_URL + "cg-core.js", SHARED_URL + "cg-config.js"];

  // FNV-1a: a quick fingerprint of a file's text (change detection only).
  function fingerprint(text) {
    let h = 0x811c9dc5;
    for (let i = 0; i < text.length; i++) { h ^= text.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
    return text.length + ":" + h.toString(16);
  }

  async function contentTag() {
    const parts = await Promise.all(versionUrls().map(async u => {
      const r = await global.fetch(u, { method: "GET", cache: "no-store" });
      if (!r.ok) throw new Error(`GET ${r.status}`);
      return fingerprint(await r.text());
    }));
    return parts.join("|");
  }

  async function versionTag() {
    const urls = versionUrls();
    const tags = await Promise.all(urls.map(async u => {
      const r = await global.fetch(u, { method: "HEAD", cache: "no-store" });
      if (!r.ok) throw new Error(`HEAD ${r.status}`);
      return (r.headers && r.headers.get && (r.headers.get("ETag") || r.headers.get("Last-Modified"))) || "";
    }));
    return tags.join("|");
  }

  function showUpdateBar() {
    U.shown = true;
    if (!global.document || !document.createElement || !document.body) return;
    let b = document.getElementById("cg-update-bar");
    if (!b) {
      const app = CG.currentApp();
      b = document.createElement("div");
      b.id = "cg-update-bar";
      b.setAttribute("role", "status");
      b.style.cssText = "position:fixed;left:50%;bottom:16px;transform:translateX(-50%);z-index:99998;display:flex;gap:12px;" +
        "align-items:center;flex-wrap:wrap;justify-content:center;max-width:calc(100vw - 32px);padding:10px 16px;border-radius:8px;" +
        "background:#1F3864;color:#fff;box-shadow:0 6px 24px rgba(0,0,0,.25);font:14px 'Segoe UI',Calibri,Arial,sans-serif";
      b.innerHTML = `<span>A new version of ${CG.esc(app ? app.name : "CG HUBS")} is available.</span>` +
        '<button type="button" data-a="refresh" style="background:#C9A227;color:#1F3864;border:0;border-radius:4px;padding:6px 14px;font-weight:600;cursor:pointer">Refresh</button>' +
        '<button type="button" data-a="later" style="background:transparent;color:#DDE6F5;border:1px solid rgba(255,255,255,.4);border-radius:4px;padding:5px 12px;cursor:pointer">Later</button>';
      b.querySelector('[data-a="refresh"]').onclick = () => global.location.reload();
      b.querySelector('[data-a="later"]').onclick = () => {
        b.style.display = "none"; U.shown = false; U.snoozeUntil = Date.now() + UPD_SNOOZE_MS;
      };
      document.body.appendChild(b);
    }
    b.style.display = "flex";
  }

  CG.updates = {
    start() {
      try {
        if (U.on || !global.document || !global.fetch || !global.location || global.location.protocol !== "https:") return;
        U.on = true;
        U.last = Date.now();
        versionTag().then(t => { U.base = t; }, () => { U.on = false; });
        // The contents to compare against - a minute in, so it doesn't compete with the page loading.
        global.setTimeout(() => { contentTag().then(c => { U.content = c; }, () => { /* try again at the next check */ }); }, 60 * 1000);
        U.timer = setInterval(CG.updates.check, UPD_EVERY_MS);
        document.addEventListener("visibilitychange", () => {
          if (document.visibilityState === "visible" && Date.now() - U.last > UPD_EVERY_MS) CG.updates.check();
        });
      } catch (e) { U.on = false; }
    },
    // Returns true when a newer version was found (and the bar shown).
    async check() {
      if (!U.on || !U.base || U.shown || Date.now() < U.snoozeUntil) return false;
      U.last = Date.now();
      try {
        const t = await versionTag();
        if (!t || t === U.base) return false;
        // Headers differ - only a change in the files themselves counts.
        if (!U.content) { U.content = await contentTag(); return false; }   // no copy yet: take one now
        if (await contentTag() !== U.content) { showUpdateBar(); return true; }
        U.base = t;                                                          // same files, new headers: stay quiet
      } catch (e) { /* offline or busy - try again next time */ }
      return false;
    },
    _state: () => Object.assign({}, U)
  };

  CG.VERSION = "1.10.0";
  global.CG = CG;
  // Run the phone check as soon as the page has a body.
  if (global.document && global.location) {
    if (document.body) CG.phoneCheck();
    else document.addEventListener("DOMContentLoaded", CG.phoneCheck);
  }
})(typeof window !== "undefined" ? window : globalThis);
