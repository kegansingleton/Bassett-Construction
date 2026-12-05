/* ===== Bassett Construction — portal settings =====
   This is the ONLY file that ties the portal to Bassett's Microsoft 365.
   Fill in the three values marked PASTE once the Azure app and SharePoint site exist,
   upload this file to GitHub, and every page picks them up. */
window.APP = {
  company: "Bassett Construction",
  emailDomain: "bassettconstruction.net",

  /* Azure → App registrations → Bassett Portal → Overview */
  tenantId: "PASTE-DIRECTORY-TENANT-ID",
  clientId: "PASTE-APPLICATION-CLIENT-ID",

  /* SharePoint site that holds the portal lists, written as  host:/sites/SiteName:  */
  site: "bassettconstruction.sharepoint.com:/sites/Portal:",

  /* Mailbox the report emails come from / go to */
  reportsTo: "reports@bassettconstruction.net",

  /* Starting roles (the Employee Setup page takes over once people are loaded) */
  owners: ["rosss@bassettconstruction.net", "kegan@bassettconstruction.net"],
  pms: [],
  svc: [],

  /* Portal menu: only these tools show */
  tools: ["timecard", "dailylog", "mysubs", "curjobs", "jobsetup", "employees"],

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
    drafts: "Form Drafts"
  }
};
APP.emailRe = new RegExp("@" + APP.emailDomain.replace(/\./g, "\\.") + "$", "i");
APP.list = function (k) { return encodeURIComponent(APP.lists[k] || k); };
