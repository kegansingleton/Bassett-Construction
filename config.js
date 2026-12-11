/* ===== Bassett Construction — portal settings =====
   This is the ONLY file that ties the portal to Bassett's Microsoft 365.
   Fill in the three values marked PASTE once the Azure app and SharePoint site exist,
   upload this file to GitHub, and every page picks them up. */
window.APP = {
  company: "Bassett Construction",
  emailDomain: "bassettconstruction.net",

  /* Azure → App registrations → Bassett Portal → Overview */
  tenantId: "7643d540-d645-4db3-8fa0-2b7cda58f1c3",
  clientId: "e3424491-7641-49c5-b45f-0bc0b697f082",

  /* SharePoint site that holds the portal lists (bassettconstruction.sharepoint.com/sites/Portal) */
  site: "bassettconstruction.sharepoint.com,e5756065-b3f7-4e7d-9c91-d6a9141ede40,2b596060-eb59-42eb-9644-1b09905d012c",

  /* Mailbox the report emails come from / go to */
  reportsTo: "reports@bassettconstruction.net",

  /* Sub safety & QC forms: a separate SharePoint site holding only the drop-box list.
     Subs (guests) get rights to that one list and can only see the items they created. */
  subSite: "bassettconstruction.sharepoint.com,f3e34f01-d713-4549-812d-e64faba8f5c8,79a3b861-4774-4815-92dc-5ccf0b966746",
  subDropList: "422f3cc6-03f7-497b-afd3-2484c6f14406",
  subPunchList: "5833c967-36ef-47a3-a18c-fb92374d70b6",

  /* Starting roles (the Employee Setup page takes over once people are loaded) */
  owners: ["rosss@bassettconstruction.net", "kegan@bassettconstruction.net"],
  pms: [],
  svc: [],

  /* Portal menu: Vision-built tools that ship with Bassett */
  tools: ["timecard", "mysubs", "curjobs", "jobsetup", "tcadmin", "phasecodes", "actions", "mytasks",
          "lookahead", "lareview", "toolbox", "incident", "closecall", "training", "certs", "fuel", "fleetfuel",
          "rentals", "transmittal", "files", "sds", "sop", "writeup", "bids", "absence"],

  /* CM/GC tools (gc.html). gc.html also checks each person's role itself. */
  extraTools: {
    gcdaily:   { h: "/gc.html#gcdaily",    i: "&#128221;", n: "GC Daily Report",    s: "Subs, crew, delays, directives" },
    punch:     { h: "/gc.html#punch",      i: "&#9989;",   n: "Punch List",         s: "Shared with subs, photos to close" },
    schedule:  { h: "/gc.html#schedule",   i: "&#128197;", n: "Schedule & Progress", s: "% complete by trade, Gantt" },
    gate:      { h: "/gc.html#gate",       i: "&#128682;", n: "Gate Sign-In",       s: "Kiosk for everyone on site" },
    rfis:      { h: "/gc.html#rfis",       i: "&#10067;",  n: "RFI Log",            s: "Ball in court, days open" },
    submittals:{ h: "/gc.html#submittals", i: "&#128230;", n: "Submittal Log",      s: "Spec section, turnaround" },
    changes:   { h: "/gc.html#changes",    i: "&#128178;", n: "Change Tracking",    s: "PCO → owner CO → sub CO" },
    meetings:  { h: "/gc.html#meetings",   i: "&#128101;", n: "OAC Meetings",       s: "Minutes and action items" },
    dashboard: { h: "/gc.html#dashboard",  i: "&#128200;", n: "Owner Dashboard",    s: "Every job at a glance", w: "owner" },
    compliance:{ h: "/gc.html#compliance", i: "&#128737;", n: "Compliance Report",  s: "COIs, fleet, certs, dailies" },
    subs:      { h: "/gc.html#subs",       i: "&#127959;", n: "Subcontractors",     s: "Directory and insurance" },
    employees: { h: "/employees.html",     i: "&#128100;", n: "Employee Setup",     s: "Drop the Vista CSV, set roles" },
    mytasks:   { h: "/mytasks.html",       i: "&#128204;", n: "My Items",           s: "Everything assigned to you" },
    forecast:  { h: "/gc.html#forecast",   i: "&#128200;", n: "Revenue Forecast",   s: "FY Apr–Mar: revenue, cost, margin", w: "owner" },
    subaccess: { h: "/gc.html#subaccess",  i: "&#128273;", n: "Sub Forms Access",   s: "Add / remove sub emails per job" },
    subforms:  { h: "/gc.html#subforms",   i: "&#128203;", n: "Sub Safety & QC Forms", s: "Hot work, firestop, permits, JHAs" },
    review:    { h: "/review.html",        i: "&#128269;", n: "Admin Review",       s: "Problem reports; review and correct reports (logged)", w: "admin" },
    webjobs:   { h: "/gc.html#jobs",       i: "&#127760;", n: "Jobs & Website",     s: "Publish projects to the site" }
  },
  sections: [
    ["Field", ["timecard", "gcdaily", "punch", "schedule", "gate", "subaccess", "lookahead", "rentals", "fuel", "mysubs"]],
    ["Project", ["actions", "mytasks", "rfis", "submittals", "changes", "meetings", "transmittal", "files", "curjobs"]],
    ["Safety & training", ["subforms", "toolbox", "incident", "closecall", "training", "certs", "sds"]],
    ["HR & documents", ["absence", "writeup", "sop"]],
    ["Management", ["review", "dashboard", "forecast", "compliance", "lareview", "bids", "fleetfuel"]],
    ["Office setup", ["employees", "tcadmin", "jobsetup", "phasecodes", "subs", "webjobs"]]
  ],
  myday: {
    owner:   { t: "Owner",   k: ["dashboard", "review", "mytasks", "compliance", "changes", "schedule"] },
    office:  { t: "Office",  k: ["tcadmin", "review", "mytasks", "employees", "subs", "compliance"] },
    pm:      { t: "PM",      k: ["mytasks", "actions", "schedule", "rfis", "changes", "meetings"] },
    foreman: { t: "Super",   k: ["gcdaily", "timecard", "mytasks", "gate", "punch", "schedule"] }
  },

  /* SharePoint list names (create the lists with exactly these names) */
  lists: {
    employees: "Employee Master",
    jobs: "Jobs",
    jobtasks: "Job Tasks",
    timecards: "Timecard Entries",
    dailylogs: "Daily Field Logs",
    lookaheads: "Weekly 2-Week Look Ahead",
    actions: "Action Items",
    service: "Service Reports",
    drafts: "Form Drafts",
    gcdaily: "GC Daily Reports", punch: "Punch Items", schedule: "Schedule Activities", rfis: "RFIs",
    submittals: "Submittals", changes: "Change Events", meetings: "OAC Meetings", gate: "Gate Log",
    subs: "Subcontractors", fleet: "Fleet", feedback: "Portal Feedback", absence: "Absence Requests", payrollsheet: "Payroll Sheet",
    bids: "Bid Log", certs: "Certifications", closecall: "Close Call Reports", safetystats: "Safety Stats", incident: "Incident Reports",
    rentals: "Equipment Rentals", toolboxsign: "Toolbox Talk Sign-Ins", toolboxtalks: "Toolbox Talks", training: "Training Sessions",
    transmittal: "Transmittals", fuel: "Vehicle Fuel Reports", writeup: "Employee Write-Ups", writeuptally: "Write-Up Tally",
    budget: "Job Budget", subaccess: "Sub Form Access", subforms: "Sub Form Records"
  }
};
APP.emailRe = new RegExp("@" + APP.emailDomain.replace(/\./g, "\\.") + "$", "i");
APP.list = function (k) { return encodeURIComponent(APP.lists[k] || k); };
/* ===== Account handling for staff pages =====
   People are often signed in to Microsoft with another company's account (e.g. Vision) in the same browser.
   On staff pages the portal only ever uses an @bassettconstruction.net account:
   - other accounts are ignored (never picked automatically),
   - sign-in asks which account to use, or goes straight to the last Bassett account used here,
   - "Switch account" signs out of the portal only (the browser's other Microsoft sign-ins stay put).
   Subs only belong on /subforms.html; a sub who lands here gets a link there. Data is locked down in SharePoint regardless. */
(function () {
  if (/\/subforms\.html$/.test(location.pathname)) return;
  var KEY = "bassett.user", isB = function (u) { return APP.emailRe.test(String(u || "")); };
  var remembered = function () { try { return localStorage.getItem(KEY) || ""; } catch (e) { return ""; } };
  var remember = function (u) { try { if (isB(u)) localStorage.setItem(KEY, String(u).toLowerCase()); } catch (e) {} };
  var other = "";
  function patch(m) {
    if (!m || !m.PublicClientApplication || m.__bassett) return; m.__bassett = 1;
    var P = m.PublicClientApplication.prototype, all = P.getAllAccounts, act = P.getActiveAccount, hr = P.handleRedirectPromise;
    P.getAllAccounts = function () { var a = all.apply(this, arguments) || [], b = a.filter(function (x) { return isB(x.username); }); if (!b.length && a.length) other = a[0].username; if (b[0]) remember(b[0].username); return b; };
    P.getActiveAccount = function () { var a = act.apply(this, arguments); return a && isB(a.username) ? a : null; };
    P.handleRedirectPromise = function () { return hr.apply(this, arguments).then(function (r) { if (r && r.account && !isB(r.account.username)) { other = r.account.username; showBanner(); return null; } if (r && r.account) remember(r.account.username); return r; }); };
    ["loginRedirect", "loginPopup", "acquireTokenRedirect", "acquireTokenPopup"].forEach(function (k) {
      var f = P[k]; if (!f) return;
      P[k] = function (req) {
        req = Object.assign({}, req || {});
        if (req.account && !isB(req.account.username)) delete req.account;
        var u = remembered();
        if (!req.prompt && !req.loginHint && !req.account) { if (u) req.loginHint = u; else req.prompt = "select_account"; }
        return f.call(this, req);
      };
    });
  }
  /* msal-browser loads after this file: catch it as soon as its script has run */
  try {
    var cur;
    Object.defineProperty(window, "msal", { configurable: true, get: function () { return cur; }, set: function (v) {
      cur = v; var sc = document.currentScript;
      if (sc) sc.addEventListener("load", function () { patch(cur); }); else setTimeout(function () { patch(cur); }, 0);
    } });
  } catch (e) {}
  APP.otherAccount = function () { return other; };
  APP.switchAccount = function () {
    try {
      [localStorage, sessionStorage].forEach(function (st) { Object.keys(st).forEach(function (k) { if (k === KEY || k.indexOf(APP.clientId) >= 0 || /msal/i.test(k) || /login\.windows\.net|login\.microsoftonline/.test(k)) st.removeItem(k); }); });
    } catch (e) {}
    var pca = new cur.PublicClientApplication({ auth: { clientId: APP.clientId, authority: "https://login.microsoftonline.com/" + APP.tenantId, redirectUri: location.origin + location.pathname }, cache: { cacheLocation: "localStorage" } });
    (pca.initialize ? pca.initialize() : Promise.resolve()).then(function () { pca.loginRedirect({ scopes: ["openid", "profile", "User.Read"], prompt: "select_account", redirectStartPage: location.href }); });
  };
  function showBanner() {
    if (!other || document.getElementById("bassett-acct")) return;
    var b = document.createElement("div"); b.id = "bassett-acct";
    b.style.cssText = "position:fixed;left:0;right:0;top:0;z-index:99999;background:#fff8e6;border-bottom:2px solid #f2b705;padding:10px 14px;font:15px/1.4 system-ui,sans-serif;color:#1f2430;box-shadow:0 2px 8px rgba(0,0,0,.12)";
    b.innerHTML = "This browser is signed in to Microsoft as <b>" + String(other).replace(/[<>&]/g, "") + "</b>, which isn't a Bassett account. " +
      '<button id="bassett-acct-go" style="margin:4px 6px;padding:6px 12px;border:0;border-radius:6px;background:#b3121b;color:#fff;font-weight:700;cursor:pointer">Sign in with your Bassett account</button>' +
      '<a href="/subforms.html" style="color:#8f1016">Subcontractor? Go to the sub forms page</a>';
    document.body.appendChild(b);
    document.getElementById("bassett-acct-go").onclick = function () { APP.switchAccount(); };
  }
  function addSwitch() {
    if (other) showBanner();
    var who = document.getElementById("who");
    if (who && !document.getElementById("bassett-switch")) {
      var a = document.createElement("a"); a.id = "bassett-switch"; a.href = "#"; a.textContent = "Switch account";
      a.style.cssText = "display:inline-block;margin-left:8px;color:inherit;opacity:.85;text-decoration:underline;font-size:12px";
      a.onclick = function (e) { e.preventDefault(); APP.switchAccount(); }; who.parentNode.insertBefore(a, who.nextSibling);
    }
  }
  document.addEventListener("DOMContentLoaded", function () { setTimeout(addSwitch, 50); setTimeout(addSwitch, 1500); });
  window.addEventListener("load", function () { setTimeout(addSwitch, 300); });
})();
