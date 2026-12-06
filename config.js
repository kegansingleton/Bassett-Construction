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
