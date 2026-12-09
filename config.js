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
    budgets:   { h: "/gc.html#budget",     i: "&#128181;", n: "Job Budgets",        s: "Load Viewpoint estimate; sets timecard phases", w: "pm" },
    forecast:  { h: "/gc.html#forecast",   i: "&#128200;", n: "Revenue Forecast",   s: "FY Apr–Mar: revenue, cost, margin", w: "owner" },
    subaccess: { h: "/gc.html#subaccess",  i: "&#128273;", n: "Sub Forms Access",   s: "Add / remove sub emails per job" },
    subforms:  { h: "/gc.html#subforms",   i: "&#128203;", n: "Sub Safety & QC Forms", s: "Hot work, firestop, permits, JHAs" },
    webjobs:   { h: "/gc.html#jobs",       i: "&#127760;", n: "Jobs & Website",     s: "Publish projects to the site" }
  },
  sections: [
    ["Field", ["timecard", "gcdaily", "punch", "schedule", "gate", "subaccess", "lookahead", "rentals", "fuel", "mysubs"]],
    ["Project", ["actions", "mytasks", "rfis", "submittals", "changes", "meetings", "transmittal", "files", "curjobs"]],
    ["Safety & training", ["subforms", "toolbox", "incident", "closecall", "training", "certs", "sds"]],
    ["HR & documents", ["absence", "writeup", "sop"]],
    ["Management", ["dashboard", "forecast", "compliance", "lareview", "bids", "fleetfuel"]],
    ["Office setup", ["employees", "tcadmin", "jobsetup", "budgets", "phasecodes", "subs", "webjobs"]]
  ],
  myday: {
    owner:   { t: "Owner",   k: ["dashboard", "mytasks", "actions", "compliance", "changes", "schedule"] },
    office:  { t: "Office",  k: ["tcadmin", "mytasks", "employees", "subs", "compliance", "actions"] },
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
/* Outside (guest) sign-ins only belong on the sub forms page. Data is locked down in SharePoint regardless;
   this just keeps a sub from landing on staff pages that would show them nothing but errors. */
(function () {
  try {
    if (/\/subforms\.html$/.test(location.pathname)) return;
    var names = [];
    for (var i = 0; i < localStorage.length; i++) { var v = localStorage.getItem(localStorage.key(i)) || ""; if (v.indexOf('"authorityType"') > 0 && v.indexOf('"username"') > 0) { var u = (JSON.parse(v).username || "").toLowerCase(); if (u) names.push(u); } }
    if (names.length && !names.some(function (u) { return APP.emailRe.test(u); })) location.replace("/subforms.html");
  } catch (e) {}
})();
