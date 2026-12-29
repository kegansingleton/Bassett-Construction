/* Bassett Construction — GC portal modules (gc.js)
   One engine for every CM/GC tool. Each module below is a SharePoint list plus how to show it.
   Real mode: signs in with Microsoft (MSAL) and reads/writes the lists named in config.js.
   Demo mode (?demo, or no config.js): sample Bassett data kept in this browser, nothing leaves it. */
(function () {
"use strict";
var GC = window.GC = {};
var APP = window.APP || {};
var G = "https://graph.microsoft.com/v1.0/";
var DAY = 864e5;

/* ---------- small helpers ---------- */
function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
function pad(n) { return (n < 10 ? "0" : "") + n; }
function iso(d) { return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); }
function today() { return iso(new Date()); }
function addDays(s, n) { var d = pd(s); d.setDate(d.getDate() + n); return iso(d); }
function pd(s) { if (!s) return null; var p = String(s).slice(0, 10).split("-"); return new Date(+p[0], +p[1] - 1, +p[2]); }
function days(a, b) { return Math.round((pd(b) - pd(a)) / DAY); }
function fd(s) { var d = pd(s); return d ? (d.getMonth() + 1) + "/" + d.getDate() + "/" + String(d.getFullYear()).slice(2) : ""; }
function money(n) { n = +n || 0; return (n < 0 ? "-$" : "$") + Math.abs(Math.round(n)).toLocaleString("en-US"); }
function num(n) { return (+n || 0).toLocaleString("en-US", { maximumFractionDigits: 1 }); }
function uid() { return "d" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }
function sum(a, f) { return a.reduce(function (t, r) { return t + (+f(r) || 0); }, 0); }
function by(k) { return function (a, b) { return String(a[k] || "").localeCompare(String(b[k] || "")); }; }
function rows(v) { if (Array.isArray(v)) return v; try { return JSON.parse(v || "[]"); } catch (e) { return []; } }

/* ---------- modules ----------
   field types: T text, M long text, N number, $ money, D date, C choice (o:[]), B yes/no,
   job (pick a job), sub (pick a sub), emp (pick an employee), R repeater (f:[sub fields]), P photos */
var TRADES = ["Sitework", "Concrete", "Masonry", "Steel", "Carpentry", "Roofing", "Doors & Hardware", "Drywall", "Painting", "Flooring", "Mechanical", "Plumbing", "Electrical", "Fire Protection", "Utilities", "Other"];
var M = GC.modules = {
 dashboard: { title: "Owner Dashboard", group: "Office", who: ["owner"], custom: "dashboard", blurb: "Every job at a glance: progress, money in motion, what's late." },
 compliance: { title: "Compliance Report", group: "Office", who: ["owner", "admin", "pm"], custom: "compliance", blurb: "COIs, fleet renewals, certifications, missing daily reports and toolbox talks." },
 gcdaily: { title: "GC Daily Report", list: "GC Daily Reports", group: "Field", who: ["owner", "admin", "pm", "super"], custom: "gcdaily",
  blurb: "Subs on site, self-perform crew, deliveries, delays and directives, with an owner-ready report.",
  fields: [
   { n: "ReportDate", l: "Date", t: "D", req: 1, idx: 1 }, { n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "Superintendent", t: "T" },
   { n: "Weather", t: "C", o: ["Clear", "Partly cloudy", "Overcast", "Rain", "Snow", "Wind", "Extreme heat"] }, { n: "TempHigh", l: "High °F", t: "N" }, { n: "TempLow", l: "Low °F", t: "N" },
   { n: "WeatherImpact", l: "Weather impact", t: "C", o: ["None", "Partial day", "Full day lost"] },
   { n: "SubsOnSite", l: "Subcontractors on site", t: "R", f: [{ n: "Company", t: "sub" }, { n: "Trade", t: "T" }, { n: "Headcount", t: "N" }, { n: "Hours", t: "N" }, { n: "Work", l: "Work performed", t: "T" }] },
   { n: "SelfPerform", l: "Bassett crew (self-perform)", t: "R", f: [{ n: "Name", t: "emp" }, { n: "Hours", t: "N" }, { n: "Work", l: "Work performed", t: "T" }] },
   { n: "Visitors", l: "Visitors and inspections", t: "R", f: [{ n: "Name", t: "T" }, { n: "Company", t: "T" }, { n: "Purpose", t: "T" }, { n: "Result", t: "C", o: ["", "Passed", "Partial", "Failed", "Info only"] }] },
   { n: "Deliveries", t: "R", f: [{ n: "Supplier", t: "T" }, { n: "Material", t: "T" }, { n: "Ticket", l: "Ticket #", t: "T" }] },
   { n: "Equipment", l: "Equipment on site", t: "R", f: [{ n: "Unit", t: "T" }, { n: "Owner", l: "Owned by", t: "T" }, { n: "Hours", t: "N" }] },
   { n: "Delays", t: "R", f: [{ n: "Description", t: "T" }, { n: "Responsible", l: "Responsible party", t: "C", o: ["Owner", "Architect", "Bassett", "Subcontractor", "Weather", "Utility", "Other"] }, { n: "HoursLost", l: "Hours lost", t: "N" }] },
   { n: "Directives", l: "Owner / architect directives", t: "R", f: [{ n: "From", t: "T" }, { n: "Description", t: "T" }, { n: "PotentialChange", l: "Potential change?", t: "C", o: ["Yes", "No"] }] },
   { n: "ToolboxTopic", l: "Toolbox talk topic", t: "T" }, { n: "Incidents", l: "Incidents / near misses", t: "M" },
   { n: "WorkSummary", l: "Work summary", t: "M" }, { n: "Photos", t: "P" }, { n: "Notes", t: "M" },
   { n: "SubmittedByEmail", t: "T", hide: 1 }, { n: "ReportHTML", t: "M", hide: 1 }],
  cols: ["ReportDate", "JobNo", "Superintendent", "Weather", "_crew", "_delays"], sort: "-ReportDate" },
 punch: { title: "Punch List", list: "Punch Items", group: "Field", who: ["owner", "admin", "pm", "super"], custom: "punch",
  blurb: "Assign an item to a sub and it shows up on their Bassett forms page within a few minutes (only theirs, plus anything you list under \"Also shared with\"). Add photos to show the problem, or use Import list to load an Excel, CSV or PDF punch list. They mark it done with a photo. Items needing approval wait for the super; set Status to Rejected to send one back.",
  fields: [
   { n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "ItemNo", l: "Item #", t: "N" }, { n: "Location", t: "T", req: 1 }, { n: "Description", t: "M", req: 1 },
   { n: "Trade", t: "C", o: TRADES }, { n: "AssignedSub", l: "Assigned to", t: "sub", idx: 1 }, { n: "SharedWith", l: "Also shared with", t: "T" },
   { n: "Status", t: "C", o: ["Open", "Ready for review", "Closed", "Rejected"], def: "Open", idx: 1 }, { n: "Due", t: "D" },
   { n: "SuperApproval", l: "Superintendent must approve before it comes off the list", t: "C", o: ["Yes", "No"], def: "Yes" },
   { n: "Photos", t: "P" }, { n: "SubNotes", l: "Sub notes", t: "M" }, { n: "ClosedBy", l: "Closed by", t: "T", ro: 1 }, { n: "ClosedOn", l: "Closed on", t: "D", ro: 1 }],
  cols: ["ItemNo", "Location", "Description", "AssignedSub", "Due", "Status"], sort: "ItemNo", filters: ["JobNo", "AssignedSub", "Status"],
  chip: { Open: "red", "Ready for review": "amber", Closed: "green", Rejected: "grey" } },
 schedule: { title: "Schedule & Progress", list: "Schedule Activities", group: "Field", who: ["owner", "admin", "pm", "super"], custom: "schedule",
  blurb: "Activities by trade with % complete, weighted by value. Subs update weekly; the super approves.",
  fields: [
   { n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "Activity", t: "T", req: 1 }, { n: "Trade", t: "C", o: TRADES }, { n: "Sub", l: "Performed by", t: "sub" },
   { n: "SelfPerform", l: "Bassett self-perform", t: "C", o: ["No", "Yes"], def: "No" }, { n: "Start", t: "D", req: 1 }, { n: "Finish", t: "D", req: 1 },
   { n: "Value", l: "Schedule of values $", t: "$" }, { n: "BudgetHours", l: "Budget hours", t: "N" }, { n: "Pct", l: "% complete", t: "N" },
   { n: "PendingPct", l: "Sub-reported % (awaiting approval)", t: "N", ro: 1 }, { n: "Notes", t: "M" }],
  cols: ["Activity", "Sub", "Start", "Finish", "Pct"], sort: "Start", filters: ["JobNo"] },
 rfis: { title: "RFI Log", list: "RFIs", group: "Project", who: ["owner", "admin", "pm", "super"],
  blurb: "Ball-in-court and days open on every question.",
  fields: [
   { n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "RFINo", l: "RFI #", t: "N", req: 1 }, { n: "Subject", t: "T", req: 1 }, { n: "Question", t: "M" },
   { n: "RaisedBy", l: "Raised by", t: "T" }, { n: "BallInCourt", l: "Ball in court", t: "C", o: ["Architect", "Engineer", "Owner", "Bassett", "Subcontractor"] },
   { n: "Sent", t: "D" }, { n: "DueBack", l: "Response due", t: "D" }, { n: "Answered", t: "D" }, { n: "Answer", t: "M" },
   { n: "Status", t: "C", o: ["Open", "Answered", "Closed"], def: "Open" }, { n: "CostImpact", l: "Cost impact", t: "C", o: ["TBD", "No", "Yes"] }, { n: "ScheduleImpact", l: "Schedule impact", t: "C", o: ["TBD", "No", "Yes"] }],
  cols: ["RFINo", "Subject", "BallInCourt", "Sent", "_open", "Status"], sort: "-RFINo", filters: ["JobNo", "Status", "BallInCourt"],
  chip: { Open: "red", Answered: "amber", Closed: "green" } },
 submittals: { title: "Submittal Log", list: "Submittals", group: "Project", who: ["owner", "admin", "pm", "super"],
  blurb: "Spec section, sub, ball-in-court and turnaround.",
  fields: [
   { n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "SubmittalNo", l: "Submittal #", t: "T", req: 1 }, { n: "SpecSection", l: "Spec section", t: "T" }, { n: "Description", t: "T", req: 1 },
   { n: "Sub", l: "From", t: "sub" }, { n: "BallInCourt", l: "Ball in court", t: "C", o: ["Subcontractor", "Bassett", "Architect", "Engineer"] },
   { n: "Received", l: "Received from sub", t: "D" }, { n: "Submitted", l: "Sent to architect", t: "D" }, { n: "Returned", t: "D" },
   { n: "Status", t: "C", o: ["Pending", "Approved", "Approved as noted", "Revise & resubmit", "Rejected"], def: "Pending" }, { n: "Notes", t: "M" }],
  cols: ["SubmittalNo", "SpecSection", "Description", "Sub", "BallInCourt", "_open", "Status"], sort: "SubmittalNo", filters: ["JobNo", "Status", "BallInCourt"],
  chip: { Pending: "amber", Approved: "green", "Approved as noted": "green", "Revise & resubmit": "red", Rejected: "red" } },
 changes: { title: "Change Tracking", list: "Change Events", group: "Project", who: ["owner", "admin", "pm"], custom: "changes",
  blurb: "Potential change → owner change order → sub change order, with the money at each step.",
  fields: [
   { n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "PCONo", l: "PCO #", t: "N", req: 1 }, { n: "Title", t: "T", req: 1 }, { n: "Source", t: "C", o: ["RFI", "Owner directive", "Architect directive", "Field condition", "Value engineering"] },
   { n: "SourceRef", l: "Source ref (RFI # etc.)", t: "T" }, { n: "Stage", t: "C", o: ["Potential", "Priced", "Submitted to owner", "Owner approved", "Rejected"], def: "Potential" },
   { n: "EstCost", l: "Estimated cost", t: "$" }, { n: "OwnerAmount", l: "Owner CO amount", t: "$" }, { n: "OCONo", l: "Owner CO #", t: "T" },
   { n: "Sub", l: "Sub involved", t: "sub" }, { n: "SubAmount", l: "Sub CO amount", t: "$" }, { n: "SCONo", l: "Sub CO #", t: "T" }, { n: "DaysAdded", l: "Days added", t: "N" }, { n: "Notes", t: "M" }],
  cols: ["PCONo", "Title", "Source", "Stage", "EstCost", "OwnerAmount", "SubAmount"], sort: "-PCONo", filters: ["JobNo", "Stage"],
  chip: { Potential: "grey", Priced: "amber", "Submitted to owner": "amber", "Owner approved": "green", Rejected: "red" } },
 meetings: { title: "OAC Meetings", list: "OAC Meetings", group: "Project", who: ["owner", "admin", "pm", "super"], custom: "meetings",
  blurb: "Owner-architect-contractor minutes with action items that carry forward.",
  fields: [
   { n: "MeetingDate", l: "Date", t: "D", req: 1 }, { n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "MeetingNo", l: "Meeting #", t: "N" }, { n: "Attendees", t: "M" },
   { n: "Discussion", t: "M" }, { n: "ActionItems", l: "Action items", t: "R", f: [{ n: "Item", t: "T" }, { n: "Owner", l: "Who", t: "T" }, { n: "Due", t: "D" }, { n: "Status", t: "C", o: ["Open", "Done"] }] },
   { n: "NextMeeting", l: "Next meeting", t: "D" }],
  cols: ["MeetingNo", "MeetingDate", "JobNo", "_actions", "NextMeeting"], sort: "-MeetingDate", filters: ["JobNo"] },
 gate: { title: "Gate Sign-In", list: "Gate Log", group: "Field", who: ["owner", "admin", "pm", "super"], custom: "gate",
  blurb: "Kiosk on the super's tablet: everyone signs in and out, with orientation check.",
  fields: [
   { n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "VisitDate", l: "Date", t: "D", idx: 1 }, { n: "PersonName", l: "Name", t: "T", req: 1 }, { n: "Company", t: "T", req: 1 },
   { n: "Phone", t: "T" }, { n: "SignInAs", l: "Signing in as", t: "C", o: ["Sub foreman", "Visitor", "Inspector", "Delivery"] }, { n: "Headcount", l: "Crew on site today", t: "N" }, { n: "WorkToday", l: "Work today", t: "T" },
   { n: "TimeIn", l: "In", t: "T" }, { n: "TimeOut", l: "Out", t: "T" }, { n: "Orientation", l: "Site orientation done", t: "C", o: ["Yes", "No"] }, { n: "Source", t: "T" }],
  cols: ["VisitDate", "PersonName", "Company", "SignInAs", "Headcount", "TimeIn", "TimeOut"], sort: "-VisitDate" },
 subaccess: { title: "Sub Forms Access", list: "Sub Form Access", group: "Field", who: ["owner", "admin", "pm", "super"], custom: "subaccess",
  blurb: "Add a sub's email to a job so they can fill out Bassett's safety & QC forms. They sign in with a one-time email code and only ever see their own forms.",
  fields: [{ n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "JobName", t: "T", hide: 1 }, { n: "Company", t: "sub" }, { n: "Email", t: "T", req: 1 },
   { n: "Active", t: "T" }, { n: "Status", t: "T" }, { n: "StatusDetail", t: "M", hide: 1 }, { n: "GuestId", t: "T", hide: 1 }, { n: "GuestUPN", t: "T", hide: 1 }, { n: "AddedBy", t: "T", hide: 1 }, { n: "Notes", t: "M" }],
  cols: ["Company", "Email", "Status"] },
 subforms: { title: "Sub Safety & QC Forms", list: "Sub Form Records", group: "Field", who: ["owner", "admin", "pm", "super"], custom: "subrecords",
  blurb: "Hot work, firestop, equipment, permits, JHAs and pre-pour checklists submitted by subs. Click one to see the full copy and photos.",
  fields: [{ n: "JobNo", l: "Job", t: "job", idx: 1 }, { n: "FormDate", l: "Date", t: "T" }, { n: "FormName", l: "Form", t: "T" }, { n: "Company", t: "T" }, { n: "CompletedBy", l: "Completed by", t: "T" },
   { n: "SubmittedEmail", l: "Signed in as", t: "T" }, { n: "Authorized", l: "On access list", t: "T" }, { n: "Status", t: "T" }, { n: "FormType", t: "T", hide: 1 }, { n: "JobName", t: "T", hide: 1 }, { n: "ReportHTML", t: "M", hide: 1 },
   { n: "Photo1", t: "M", hide: 1 }, { n: "Photo2", t: "M", hide: 1 }, { n: "Photo3", t: "M", hide: 1 }, { n: "Photo4", t: "M", hide: 1 }],
  cols: ["FormDate", "JobNo", "FormName", "Company", "CompletedBy", "Status", "Authorized"], sort: "-FormDate", filters: ["JobNo", "FormName", "Company", "Status"], chip: { No: "red", Open: "amber", Closed: "green" } },
 subs: { title: "Subcontractors", list: "Subcontractors", group: "Office", who: ["owner", "admin", "pm", "super"],
  custom: "subs", blurb: "Pick a job at the top to see which subs are on it and track their COIs for that job. With no job picked, this is the sub directory.",
  fields: [
   { n: "Company", t: "T", req: 1 }, { n: "Trade", t: "C", o: TRADES }, { n: "Contact", t: "T" }, { n: "Phone", t: "T" }, { n: "Email", l: "Email (portal sign-in)", t: "T" },
   { n: "COIExpires", l: "General liability COI expires", t: "D", hide: 1 }, { n: "WCExpires", l: "Workers' comp expires", t: "D", hide: 1 }, { n: "AutoExpires", l: "Auto policy expires", t: "D", hide: 1 },
   { n: "W9OnFile", l: "W-9 on file", t: "C", o: ["Yes", "No"] }, { n: "License", l: "License #", t: "T" }, { n: "PortalAccess", l: "Portal guest access", t: "C", o: ["Not invited", "Invited", "Active"], def: "Not invited" },
   { n: "Status", t: "C", o: ["Approved", "Pending", "Do not use"], def: "Approved" }, { n: "Notes", t: "M" }],
  cols: ["Company", "Trade", "Contact", "Phone", "_jobs", "PortalAccess"], sort: "Company", filters: ["Trade", "Status"] },
 jobsubs: { title: "Subs on Jobs", list: "Job Subs", group: "Office", who: [], key: "jobsubs",
  fields: [{ n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "Company", t: "sub", req: 1, idx: 1 }, { n: "Trade", t: "T" }, { n: "NoCOI", l: "No COI needed (vendor / supplier / manufacturer)", t: "C", o: ["No", "Yes"], def: "No" }, { n: "Notes", t: "M" }, { n: "AddedBy", t: "T" }] },
 subcois: { title: "Sub COIs", list: "Sub COIs", group: "Office", who: [], key: "subcois",
  fields: [{ n: "JobNo", l: "Job", t: "job", req: 1, idx: 1 }, { n: "Company", t: "sub", req: 1, idx: 1 }, { n: "Coverage", t: "C", o: ["General liability", "Workers' comp", "Auto", "Umbrella / excess", "Other"] }, { n: "Carrier", t: "T" }, { n: "Expires", t: "D" }, { n: "Certificate", l: "Copy of the certificate", t: "P" }, { n: "AddedBy", t: "T" }] },
 fleet: { title: "Fleet & Equipment", list: "Fleet", group: "Office", who: ["owner", "admin", "pm", "super"],
  blurb: "Trucks, trailers and equipment: who has it, where it is, and what's coming due.",
  fields: [
   { n: "UnitNo", l: "Unit #", t: "T", req: 1 }, { n: "Kind", l: "Type", t: "C", o: ["Pickup", "Flatbed", "Trailer", "Skid steer", "Excavator", "Loader", "Forklift", "Light tower", "Generator", "Other"] },
   { n: "Description", l: "Year / make / model", t: "T", req: 1 }, { n: "VIN", l: "VIN / serial", t: "T" }, { n: "Plate", t: "T" },
   { n: "AssignedTo", l: "Assigned to", t: "emp" }, { n: "JobNo", l: "Current job", t: "job" }, { n: "Meter", l: "Miles / hours", t: "N" },
   { n: "NextServiceAt", l: "Next service at (mi/hr)", t: "N" }, { n: "RegExpires", l: "Registration expires", t: "D" }, { n: "InsExpires", l: "Insurance card expires", t: "D" },
   { n: "InspectionDue", l: "Annual inspection due", t: "D" }, { n: "Status", t: "C", o: ["In service", "In shop", "Out of service", "Sold"], def: "In service" }, { n: "Notes", t: "M" }],
  cols: ["UnitNo", "Description", "AssignedTo", "JobNo", "_svc", "_renew", "Status"], sort: "UnitNo", filters: ["Kind", "Status"],
  chip: { "In service": "green", "In shop": "amber", "Out of service": "red", Sold: "grey" } },
 employees: { title: "Employee Setup", list: "Employee Master", group: "Office", who: [], key: "employees", /* edited on employees.html (CSV import); kept here for pickers */
  blurb: "Who can sign in and what they can do: owner, admin, PM, superintendent, field.",
  fields: [
   { n: "EmployeeNumber", l: "Employee #", t: "T", req: 1 }, { n: "EmployeeName", l: "Name", t: "T", req: 1 }, { n: "LoginEmail", l: "Sign-in email", t: "T", idx: 1 },
   { n: "Trade", t: "C", o: ["Superintendent", "Carpenter", "Laborer", "Concrete", "Operator", "Office", "Other"] }, { n: "Phone", t: "T" },
   { n: "Active", t: "C", o: ["Yes", "No"], def: "Yes" }, { n: "Owner", t: "C", o: ["No", "Yes"], def: "No" }, { n: "Admin", t: "C", o: ["No", "Yes"], def: "No" },
   { n: "PM", l: "Project manager", t: "C", o: ["No", "Yes"], def: "No" }, { n: "Foreman", l: "Superintendent / foreman", t: "C", o: ["No", "Yes"], def: "No" },
   { n: "OfficeStaff", l: "Office staff", t: "C", o: ["No", "Yes"], def: "No" },
   { n: "OSHACard", l: "OSHA card", t: "C", o: ["None", "OSHA 10", "OSHA 30"] }, { n: "FirstAidExpires", l: "First aid / CPR expires", t: "D" }, { n: "DLExpires", l: "Driver's license expires", t: "D" }],
  cols: ["EmployeeName", "Trade", "_role", "Phone", "OSHACard", "Active"], sort: "EmployeeName", filters: ["Trade", "Active"] },
 jobs: { title: "Jobs & Website", list: "Jobs", group: "Office", who: ["owner", "admin", "pm"], key: "jobs", custom: "jobs",
  blurb: "Every job on one sheet. Tick the box to list it on the website; type right in the cells and it saves.",
  fields: [
   { n: "JobNo", l: "Job #", t: "T", req: 1 }, { n: "JobName", l: "Job name", t: "T", req: 1 }, { n: "Active", t: "C", o: ["Yes", "No"], def: "Yes" },
   { n: "OwnerClient", l: "Owner / client", t: "T" }, { n: "Address", l: "Location", t: "T" }, { n: "PMName", l: "PM", t: "emp" }, { n: "SuperName", l: "Superintendent", t: "emp" },
   { n: "ContractValue", l: "Contract value", t: "$" }, { n: "StartDate", l: "Start", t: "D" }, { n: "FinishDate", l: "Finish", t: "D" },
   { n: "CertifiedPayroll", l: "Certified payroll", t: "C", o: ["No", "Yes"], def: "No" },
   { n: "WebPublish", l: "Show on website", t: "C", o: ["No", "Yes"], def: "No" }, { n: "WebTitle", l: "Website title", t: "T" }, { n: "WebSector", l: "Website market", t: "C", o: ["Education", "Healthcare", "Government", "Utilities & infrastructure", "Industrial", "Commercial", "Non-profit"] },
   { n: "WebStatus", l: "Website status", t: "C", o: ["In progress", "Completed"] }, { n: "WebBlurb", l: "Website description (1–2 sentences)", t: "M" }, { n: "WebPhoto", l: "Website photo", t: "P" }],
  cols: ["JobNo", "JobName", "OwnerClient", "PMName", "FinishDate", "WebPublish"], sort: "JobNo", filters: ["Active", "WebPublish"] }
};
M.budget = { title: "Job Budgets", list: "Job Budget", group: "Office", who: [], /* loaded from Job Setup; kept for the forecast and dashboard */ custom: "budget", needs: ["timecards"],
  blurb: "Original estimate by phase and cost type, loaded from Viewpoint. Feeds the revenue forecast.",
  fields: [{ n: "JobNo", t: "T", idx: 1 }, { n: "JobName", t: "T" }, { n: "PhaseCode", t: "T" }, { n: "PhaseDesc", t: "T" }, { n: "CostTypeNo", t: "T" }, { n: "CostType", t: "T" }, { n: "Hours", t: "N" }, { n: "Units", t: "N" }, { n: "UM", t: "T" }, { n: "Cost", t: "N" }, { n: "LoadedAt", t: "T" }] };
M.forecast = { title: "Revenue Forecast", group: "Office", who: ["owner"], custom: "forecast", needs: ["budget", "timecards"],
  blurb: "Fiscal year April–March. Contract value spread over each job's dates; cost from the loaded budgets." };
M.timecards = { title: "Timecards", list: "Timecard Entries", who: [], fields: [] }; /* read-only: hours for dashboard and self-perform lines */
Object.keys(M).forEach(function (k) { M[k].key = k; });
function hours(job) { if (S.demo) return SEED.timecards[job] || 0; return sum((S.data.timecards || []).filter(function (t) { return t.JobNo === job; }), function (t) { return t.Hours; }); }

/* who sees what: owner sees all; admin office tools; pm & super field + project; sub only punch/schedule */
var ROLE_LABEL = { owner: "Owner", admin: "Admin", pm: "Project manager", super: "Superintendent", sub: "Subcontractor (guest)" };

/* ---------- data: demo store or SharePoint via Graph ---------- */
var S = { demo: false, role: "owner", me: { name: "", email: "" }, data: {}, mod: null, job: "", view: "list", rec: null, filter: {}, q: "" };
var TOK = "", MSAL = null;
var SCOPES = ["https://graph.microsoft.com/Sites.ReadWrite.All", "https://graph.microsoft.com/User.Read"];

async function gx(method, path, body, raw) {
  var r = await fetch(path.indexOf("http") === 0 ? path : G + path, { method: method, headers: raw ? { Authorization: "Bearer " + TOK } : { Authorization: "Bearer " + TOK, "Content-Type": "application/json" }, body: raw ? body : body ? JSON.stringify(body) : undefined });
  var j = r.status === 204 ? {} : await r.json().catch(function () { return {}; });
  if (!r.ok) throw new Error((j.error && j.error.message) || ("HTTP " + r.status));
  return j;
}
function listTitle(k) { var m = M[k]; return (APP.lists && APP.lists[k]) || m.list; }
var store = {
  load: async function (k) {
    if (S.data[k]) return S.data[k];
    if (S.demo) { S.data[k] = Array.isArray(SEED[k]) ? SEED[k].slice() : []; return S.data[k]; }
    var out = [], url = "sites/" + APP.site + "/lists/" + encodeURIComponent(listTitle(k)) + "/items?expand=fields&$top=2000";
    while (url) { var j = await gx("GET", url); (j.value || []).forEach(function (it) { var f = it.fields || {}; f.id = it.id; out.push(f); }); url = j["@odata.nextLink"] || ""; }
    (M[k].fields || []).forEach(function (f) { if (f.t === "R" || f.t === "P") out.forEach(function (r) { r[f.n] = rows(r[f.n]); }); });
    S.data[k] = out; return out;
  },
  save: async function (k, rec) {
    var list = await store.load(k), fields = {};
    (M[k].fields || []).forEach(function (f) { if (rec[f.n] === undefined) return; var v = rec[f.n]; fields[f.n] = (f.t === "R" || f.t === "P") ? JSON.stringify(v || []) : (f.t === "N" || f.t === "$") ? (v === "" || v == null ? null : +v) : v; });
    if (!fields.Title) fields.Title = String(rec[M[k].fields[0].n] || "");
    if (!S.demo) {
      var base = "sites/" + APP.site + "/lists/" + encodeURIComponent(listTitle(k)) + "/items";
      if (rec.id) await gx("PATCH", base + "/" + rec.id + "/fields", fields);
      else { var made = await gx("POST", base, { fields: fields }); rec.id = made.id; }
    } else if (!rec.id) rec.id = uid();
    var i = list.findIndex(function (r) { return r.id === rec.id; });
    if (i >= 0) list[i] = rec; else list.push(rec);
    return rec;
  },
  upload: async function (k, file) {
    if (S.demo) return await new Promise(function (ok) { var fr = new FileReader(); fr.onload = function () { ok({ name: file.name, url: fr.result }); }; fr.readAsDataURL(file); });
    var path = "Portal Photos/" + listTitle(k) + "/" + today() + "-" + uid() + "-" + file.name.replace(/[^\w.\-]/g, "_");
    var j = await gx("PUT", "sites/" + APP.site + "/drive/root:/" + encodeURI(path) + ":/content", file, true);
    return { name: file.name, url: j.webUrl, path: path };
  }
};
GC.store = store;

/* ---------- demo data (dates float around today so expirations always look current) ---------- */
var T0 = today(), SEED = {};
function seed() {
  var t = function (n) { return addDays(T0, n); };
  SEED.jobs = [
   { id: "j1", JobNo: "24-101", JobName: "AVCF Utility Lines Replacement", Active: "Yes", OwnerClient: "State of Colorado, Dept. of Corrections", Address: "Ordway, CO", PMName: "Rhet French", SuperName: "Tom Casias", ContractValue: 4860000, StartDate: t(-160), FinishDate: t(130), CertifiedPayroll: "Yes", WebPublish: "Yes", WebTitle: "AVCF Utility Lines Replacement", WebSector: "Government", WebStatus: "In progress", WebBlurb: "Site-wide replacement of utility water lines, plus brine system and heating-water pump upgrades at Arkansas Valley Correctional Facility.", WebPhoto: [] },
   { id: "j2", JobNo: "24-114", JobName: "SDCEA Westcliffe Expansion", Active: "Yes", OwnerClient: "Sangre de Cristo Electric Association", Address: "Westcliffe, CO", PMName: "Rhet French", SuperName: "Gerald Pfirsch", ContractValue: 2315000, StartDate: t(-95), FinishDate: t(150), CertifiedPayroll: "No", WebPublish: "Yes", WebTitle: "Westcliffe Expansion", WebSector: "Utilities & infrastructure", WebStatus: "In progress", WebBlurb: "Expansion of Sangre de Cristo Electric Association's Westcliffe facility.", WebPhoto: [] },
   { id: "j3", JobNo: "25-007", JobName: "La Vista Pump Station Generator", Active: "Yes", OwnerClient: "City of Pueblo", Address: "Pueblo, CO", PMName: "Ross Bassett", SuperName: "Tom Casias", ContractValue: 612000, StartDate: t(-40), FinishDate: t(55), CertifiedPayroll: "Yes", WebPublish: "No", WebTitle: "La Vista Pump Station", WebSector: "Utilities & infrastructure", WebStatus: "In progress", WebBlurb: "Standby generator installation at the City of Pueblo's La Vista pump station.", WebPhoto: [] }];
  SEED.employees = [
   ["1001", "Ross Bassett", "rosss@", "Office", "Yes", "Yes", "Yes", "No", "OSHA 30"], ["1002", "Kegan Singleton", "kegan@", "Office", "Yes", "Yes", "Yes", "No", "OSHA 30"],
   ["1003", "Rhet French", "rhet@", "Office", "No", "No", "Yes", "No", "OSHA 30"], ["1004", "Kathy Kochanowski", "kathy@", "Office", "No", "Yes", "No", "No", "None"],
   ["1010", "Tom Casias", "tom@", "Superintendent", "No", "No", "No", "Yes", "OSHA 30"], ["1011", "Gerald Pfirsch", "gerald@", "Superintendent", "No", "No", "No", "Yes", "OSHA 30"],
   ["1020", "Luis Ortega", "", "Carpenter", "No", "No", "No", "No", "OSHA 10"], ["1021", "Dane Whitlock", "", "Laborer", "No", "No", "No", "No", "OSHA 10"], ["1022", "Marco Reyes", "", "Operator", "No", "No", "No", "No", "None"]]
   .map(function (a, i) { return { id: "e" + i, EmployeeNumber: a[0], EmployeeName: a[1], LoginEmail: a[2] ? a[2] + "bassettconstruction.net" : "", Trade: a[3], Owner: a[4], Admin: a[5], PM: a[6], Foreman: a[7], OfficeStaff: a[3] === "Office" ? "Yes" : "No", OSHACard: a[8], Active: "Yes", Phone: "719-555-01" + pad(i + 10), FirstAidExpires: i === 5 ? t(18) : i === 7 ? t(-12) : t(200 + i * 30), DLExpires: i === 8 ? t(24) : t(400 + i * 40) }; });
  SEED.subs = [
   ["Pueblo Excavating Inc.", "Sitework", "Jim Hadley", t(210), t(150), "Active"], ["Front Range Concrete", "Concrete", "Ana Velasquez", t(21), t(21), "Active"],
   ["Arkansas Valley Electric", "Electrical", "Mike Turner", t(95), t(95), "Active"], ["Southern Colorado Mechanical", "Mechanical", "Ray Ortiz", t(-6), t(60), "Invited"],
   ["Summit Fire Protection", "Fire Protection", "Jen Park", t(300), t(300), "Not invited"], ["Wet Mountain Steel", "Steel", "Cody Raines", t(140), t(28), "Active"],
   ["Pikes Peak Roofing", "Roofing", "Sam Lowe", t(180), t(180), "Not invited"], ["Rocky Mtn Doors & Hardware", "Doors & Hardware", "Beth Adair", t(75), t(75), "Invited"]]
   .map(function (a, i) { return { id: "s" + i, Company: a[0], Trade: a[1], Contact: a[2], Phone: "719-555-02" + pad(i + 10), Email: a[2].split(" ")[0].toLowerCase() + "@example.com", COIExpires: a[3], WCExpires: a[4], AutoExpires: t(120 + i * 20), W9OnFile: i === 6 ? "No" : "Yes", License: "", PortalAccess: a[5], Status: "Approved" }; });
  SEED.jobsubs = [["24-114", "Wet Mountain Steel", "Steel", "No"], ["24-114", "Pikes Peak Roofing", "Roofing", "No"], ["24-114", "Rocky Mtn Doors & Hardware", "Doors & Hardware", "No"], ["24-114", "ABC Supply", "Roofing", "Yes"],
   ["24-101", "Pueblo Excavating Inc.", "Sitework", "No"], ["24-101", "Southern Colorado Mechanical", "Mechanical", "No"], ["24-101", "Arkansas Valley Electric", "Electrical", "No"]]
   .map(function (a, i) { return { id: "js" + i, JobNo: a[0], Company: a[1], Trade: a[2], NoCOI: a[3] }; });
  SEED.subcois = [["24-114", "Wet Mountain Steel", "General liability", t(140)], ["24-114", "Wet Mountain Steel", "Workers' comp", t(28)], ["24-114", "Pikes Peak Roofing", "General liability", t(180)],
   ["24-101", "Pueblo Excavating Inc.", "General liability", t(210)], ["24-101", "Pueblo Excavating Inc.", "Workers' comp", t(150)], ["24-101", "Southern Colorado Mechanical", "General liability", t(-6)], ["24-101", "Arkansas Valley Electric", "General liability", t(95)]]
   .map(function (a, i) { return { id: "c" + i, JobNo: a[0], Company: a[1], Coverage: a[2], Carrier: "", Expires: a[3], Certificate: [] }; });
  var act = [
   ["j1", "Mobilize & survey", "Sitework", "Pueblo Excavating Inc.", -160, -150, 60000, 100], ["j1", "Trench & demo existing lines", "Sitework", "Pueblo Excavating Inc.", -150, -60, 980000, 100],
   ["j1", "New water mains", "Utilities", "Pueblo Excavating Inc.", -110, 20, 1450000, 78], ["j1", "Valve vaults & thrust blocks", "Concrete", "Front Range Concrete", -90, 10, 420000, 85],
   ["j1", "Brine system upgrade", "Mechanical", "Southern Colorado Mechanical", -30, 60, 610000, 35], ["j1", "Heating-water pumps", "Mechanical", "Southern Colorado Mechanical", 0, 75, 540000, 5],
   ["j1", "Controls & electrical", "Electrical", "Arkansas Valley Electric", 20, 100, 380000, 0], ["j1", "Restoration & paving", "Sitework", "Pueblo Excavating Inc.", 70, 125, 260000, 0],
   ["j1", "Site supervision & GCs", "Other", "", -160, 130, 160000, 55, "Yes", 2400],
   ["j2", "Site prep & footings", "Concrete", "Front Range Concrete", -95, -55, 310000, 100], ["j2", "Steel erection", "Steel", "Wet Mountain Steel", -50, 5, 420000, 90],
   ["j2", "Roofing", "Roofing", "Pikes Peak Roofing", -5, 30, 240000, 20], ["j2", "Electrical rough-in", "Electrical", "Arkansas Valley Electric", -20, 60, 390000, 30],
   ["j2", "Doors, frames & hardware", "Doors & Hardware", "Rocky Mtn Doors & Hardware", 40, 90, 120000, 0], ["j2", "Bassett carpentry & blocking", "Carpentry", "", -30, 100, 210000, 25, "Yes", 1600],
   ["j3", "Generator pad", "Concrete", "Front Range Concrete", -40, -20, 70000, 100], ["j3", "Generator set & ATS", "Electrical", "Arkansas Valley Electric", -10, 35, 420000, 30], ["j3", "Fuel system & testing", "Mechanical", "Southern Colorado Mechanical", 25, 50, 80000, 0]];
  var jn = { j1: "24-101", j2: "24-114", j3: "25-007" };
  SEED.schedule = act.map(function (a, i) { return { id: "a" + i, JobNo: jn[a[0]], Activity: a[1], Trade: a[2], Sub: a[3], Start: t(a[4]), Finish: t(a[5]), Value: a[6], Pct: a[7], SelfPerform: a[8] || "No", BudgetHours: a[9] || "", PendingPct: i === 4 ? 42 : i === 11 ? 35 : "" }; });
  SEED.punch = [
   ["24-114", "Office 104", "Door closer arm loose, re-adjust swing", "Doors & Hardware", "Rocky Mtn Doors & Hardware", "Open", 7],
   ["24-114", "Mechanical room", "Seal penetrations at north wall", "Fire Protection", "Summit Fire Protection", "Open", 7],
   ["24-114", "Corridor 110", "Missing cover plate at receptacle", "Electrical", "Arkansas Valley Electric", "Ready for review", 3],
   ["24-114", "Exterior east", "Touch up steel primer at canopy connection", "Steel", "Wet Mountain Steel", "Open", 10],
   ["24-114", "Roof", "Flashing at RTU curb lifting", "Roofing", "Pikes Peak Roofing", "Open", -2],
   ["24-114", "Office 102", "Grind and patch slab at old column", "Concrete", "Front Range Concrete", "Closed", -5],
   ["24-101", "Vault V-4", "Grout around pipe sleeve incomplete", "Concrete", "Front Range Concrete", "Ready for review", 2],
   ["24-101", "Pump room B", "Label new valves per schedule", "Mechanical", "Southern Colorado Mechanical", "Open", 14]]
   .map(function (a, i) { return { id: "p" + i, JobNo: a[0], ItemNo: i + 1, Location: a[1], Description: a[2], Trade: a[3], AssignedSub: a[4], Status: a[5], Due: t(a[6]), SharedWith: i === 1 ? "Southern Colorado Mechanical" : "", Photos: [], SubNotes: a[5] === "Ready for review" ? "Done, photo attached." : "", ClosedBy: a[5] === "Closed" ? "Gerald Pfirsch" : "", ClosedOn: a[5] === "Closed" ? t(-3) : "" }; });
  SEED.rfis = [
   ["24-101", 14, "Existing line depth conflicts with storm at STA 4+20", "Engineer", -21, -11, "", "Open", "Yes"], ["24-101", 15, "Brine tank anchor detail missing", "Engineer", -9, 1, "", "Open", "TBD"],
   ["24-101", 13, "Valve type at V-6: gate or butterfly?", "Engineer", -30, -20, -18, "Answered", "No"], ["24-114", 8, "Roof drain size at grid C", "Architect", -6, 4, "", "Open", "TBD"],
   ["24-114", 7, "Door 104 hardware set conflicts with spec", "Architect", -15, -5, -4, "Closed", "No"], ["25-007", 3, "ATS location vs. existing panel clearance", "Engineer", -4, 6, "", "Open", "TBD"]]
   .map(function (a, i) { return { id: "r" + i, JobNo: a[0], RFINo: a[1], Subject: a[2], BallInCourt: a[7] === "Open" ? a[3] : "Bassett", Sent: t(a[4]), DueBack: t(a[5]), Answered: a[6] === "" ? "" : t(a[6]), Status: a[7], CostImpact: a[8], ScheduleImpact: a[8] === "Yes" ? "Yes" : "TBD", RaisedBy: "Tom Casias" }; });
  SEED.submittals = [
   ["24-101", "33 1100-01", "33 11 00", "Ductile iron pipe & fittings", "Pueblo Excavating Inc.", "Bassett", -60, -55, -40, "Approved"], ["24-101", "23 2113-02", "23 21 13", "Heating-water pumps", "Southern Colorado Mechanical", "Engineer", -18, -14, "", "Pending"],
   ["24-101", "22 1116-01", "22 11 16", "Brine piping & valves", "Southern Colorado Mechanical", "Subcontractor", -25, -20, -8, "Revise & resubmit"],
   ["24-114", "05 1200-01", "05 12 00", "Structural steel shop drawings", "Wet Mountain Steel", "Bassett", -80, -76, -62, "Approved as noted"], ["24-114", "08 7100-01", "08 71 00", "Door hardware schedule", "Rocky Mtn Doors & Hardware", "Architect", -10, -8, "", "Pending"],
   ["25-007", "26 3213-01", "26 32 13", "Generator & ATS", "Arkansas Valley Electric", "Engineer", -30, -27, "", "Pending"]]
   .map(function (a, i) { return { id: "u" + i, JobNo: a[0], SubmittalNo: a[1], SpecSection: a[2], Description: a[3], Sub: a[4], BallInCourt: a[5], Received: t(a[6]), Submitted: t(a[7]), Returned: a[8] === "" ? "" : t(a[8]), Status: a[9] }; });
  SEED.changes = [
   ["24-101", 9, "Lower water main at STA 4+20 storm conflict", "RFI", "RFI 14", "Priced", 38500, "", "", "Pueblo Excavating Inc.", 31200], ["24-101", 8, "Add isolation valve at Bldg 6", "Owner directive", "", "Owner approved", 12800, 13900, "CO-03", "Pueblo Excavating Inc.", 9800],
   ["24-101", 7, "Abandoned tank removal", "Field condition", "", "Owner approved", 22000, 24750, "CO-02", "Pueblo Excavating Inc.", 18600], ["24-101", 10, "Brine tank anchor upgrade", "RFI", "RFI 15", "Potential", 6500, "", "", "", ""],
   ["24-114", 4, "Owner-added card readers (3 doors)", "Owner directive", "", "Submitted to owner", 14300, 15800, "", "Arkansas Valley Electric", 11200], ["24-114", 3, "Upsize roof drain at grid C", "RFI", "RFI 8", "Potential", 4200, "", "", "", ""],
   ["25-007", 1, "Relocate ATS for clearance", "RFI", "RFI 3", "Potential", 9000, "", "", "Arkansas Valley Electric", ""]]
   .map(function (a, i) { return { id: "c" + i, JobNo: a[0], PCONo: a[1], Title: a[2], Source: a[3], SourceRef: a[4], Stage: a[5], EstCost: a[6], OwnerAmount: a[7], OCONo: a[8], Sub: a[9], SubAmount: a[10] }; });
  SEED.meetings = [
   { id: "m1", JobNo: "24-101", MeetingNo: 11, MeetingDate: t(-7), NextMeeting: t(7), Attendees: "CDOC: facilities mgr; Engineer of record; Bassett: Rhet French, Tom Casias", Discussion: "Reviewed 3-week look-ahead. Storm conflict at STA 4+20 pending RFI 14 answer. Owner asked for weekly outage notice for water shutdowns.",
     ActionItems: [{ Item: "Answer RFI 14 storm conflict", Owner: "Engineer", Due: t(-1), Status: "Open" }, { Item: "Send outage schedule for week of 3rd", Owner: "Tom Casias", Due: t(2), Status: "Open" }, { Item: "Price PCO 9", Owner: "Rhet French", Due: t(-3), Status: "Done" }] },
   { id: "m2", JobNo: "24-114", MeetingNo: 6, MeetingDate: t(-3), NextMeeting: t(11), Attendees: "SDCEA: ops manager; Architect; Bassett: Rhet French, Gerald Pfirsch", Discussion: "Roofing started. Card reader add pending owner approval of PCO 4.",
     ActionItems: [{ Item: "Approve PCO 4 card readers", Owner: "SDCEA", Due: t(4), Status: "Open" }, { Item: "Return door hardware submittal", Owner: "Architect", Due: t(1), Status: "Open" }] }];
  SEED.fleet = [
   ["T-01", "Pickup", "2022 Ford F-250", "Tom Casias", "24-101", 48210, 50000, 40, 40, 160], ["T-02", "Pickup", "2021 Ram 2500", "Gerald Pfirsch", "24-114", 61880, 65000, 12, 12, 90],
   ["T-03", "Pickup", "2019 Chevy 2500", "Rhet French", "", 98400, 98000, -4, 120, 30], ["TR-01", "Trailer", "2018 Big Tex 14' dump trailer", "", "24-101", "", "", 70, 70, 70],
   ["E-01", "Skid steer", "2020 Bobcat T66", "", "24-114", 1840, 2000, "", "", 25], ["E-02", "Excavator", "2017 Kubota KX057", "", "24-101", 3920, 4000, "", "", 140]]
   .map(function (a, i) { return { id: "f" + i, UnitNo: a[0], Kind: a[1], Description: a[2], AssignedTo: a[3], JobNo: a[4], Meter: a[5], NextServiceAt: a[6], RegExpires: a[7] === "" ? "" : t(a[7]), InsExpires: a[8] === "" ? "" : t(a[8]), InspectionDue: t(a[9]), Status: i === 4 ? "In shop" : "In service", Plate: a[1] === "Pickup" || a[1] === "Trailer" ? "CO " + (731 + i) + "-XKB" : "", VIN: "" }; });
  var dr = [];
  [["24-101", "Tom Casias"], ["24-114", "Gerald Pfirsch"]].forEach(function (j, ji) {
    for (var d = 1; d <= 6; d++) {
      var dt = t(-d), wd = pd(dt).getDay(); if (wd === 0 || wd === 6) continue; if (ji === 1 && d === 2) continue;
      dr.push({ id: "g" + ji + d, ReportDate: dt, JobNo: j[0], Superintendent: j[1], Weather: d === 3 ? "Snow" : "Clear", TempHigh: 44 + d, TempLow: 21 + d, WeatherImpact: d === 3 ? "Partial day" : "None",
        SubsOnSite: ji === 0 ? [{ Company: "Pueblo Excavating Inc.", Trade: "Sitework", Headcount: 6, Hours: 48, Work: "Main line STA 3+80 to 4+10, bedding and backfill" }, { Company: "Southern Colorado Mechanical", Trade: "Mechanical", Headcount: 3, Hours: 24, Work: "Brine piping in pump room B" }]
          : [{ Company: "Wet Mountain Steel", Trade: "Steel", Headcount: 4, Hours: 32, Work: "Canopy steel and bracing" }, { Company: "Pikes Peak Roofing", Trade: "Roofing", Headcount: 5, Hours: 40, Work: "Insulation and membrane, east half" }],
        SelfPerform: ji === 0 ? [{ Name: "Tom Casias", Hours: 9, Work: "Supervision, coordination with CDOC" }, { Name: "Dane Whitlock", Hours: 8, Work: "Traffic control, cleanup" }] : [{ Name: "Gerald Pfirsch", Hours: 9, Work: "Supervision" }, { Name: "Luis Ortega", Hours: 8, Work: "Roof blocking at RTU curbs" }],
        Visitors: d === 2 && ji === 0 ? [{ Name: "County inspector", Company: "Crowley County", Purpose: "Pressure test, main segment 3", Result: "Passed" }] : [],
        Deliveries: d === 4 ? [{ Supplier: "Core & Main", Material: "8\" DI pipe, 18 sticks", Ticket: "CM-44871" }] : [],
        Equipment: ji === 0 ? [{ Unit: "E-02 Kubota KX057", Owner: "Bassett", Hours: 7 }] : [{ Unit: "E-01 Bobcat T66", Owner: "Bassett", Hours: 4 }],
        Delays: d === 3 ? [{ Description: "Snow, started 2 hrs late", Responsible: "Weather", HoursLost: 2 }] : d === 5 && ji === 0 ? [{ Description: "Waiting on RFI 14 answer at storm crossing", Responsible: "Architect", HoursLost: 6 }] : [],
        Directives: d === 4 && ji === 1 ? [{ From: "SDCEA ops manager", Description: "Add card readers at 3 exterior doors", PotentialChange: "Yes" }] : [],
        ToolboxTopic: d === 1 ? (ji ? "Fall protection at roof edge" : "Trench safety & protective systems") : "", Incidents: "", WorkSummary: ji ? "Steel and roofing progressing on schedule." : "Main line advancing; storm conflict holding the crossing.", Photos: [], Notes: "" });
    }
  });
  SEED.gcdaily = dr;
  SEED.gate = [["24-101", "Jim Hadley", "Pueblo Excavating Inc.", "6:42 AM", "", "Yes", "Sub foreman", 6, "Main line bedding and backfill"], ["24-101", "Ray Ortiz", "Southern Colorado Mechanical", "6:55 AM", "", "Yes", "Sub foreman", 3, "Brine piping, pump room B"], ["24-101", "Dale Reyes", "Crowley County", "9:10 AM", "10:05 AM", "Yes", "Inspector", null, "Underground plumbing"]]
   .map(function (a, i) { return { id: "v" + i, JobNo: a[0], VisitDate: T0, PersonName: a[1], Company: a[2], TimeIn: a[3], TimeOut: a[4], Orientation: a[5], SignInAs: a[6], Headcount: a[7], WorkToday: a[8] }; });
  SEED.timecards = { "24-101": 2140, "24-114": 1180, "25-007": 260 };
}
seed();

/* ---------- derived values ---------- */
function expiry(s) { if (!s) return { c: "grey", t: "—" }; var n = days(T0, s); return n < 0 ? { c: "red", t: "Expired " + fd(s) } : n <= 30 ? { c: "amber", t: n + " days" } : { c: "green", t: fd(s) }; }
function jobName(no) { var j = (S.data.jobs || SEED.jobs).find(function (x) { return x.JobNo === no; }); return j ? j.JobName : no; }
function weighted(acts) { var v = sum(acts, function (a) { return a.Value || days(a.Start, a.Finish) || 1; }); return v ? sum(acts, function (a) { return (a.Value || days(a.Start, a.Finish) || 1) * (+a.Pct || 0); }) / v : 0; }
function planned(acts) { var v = sum(acts, function (a) { return a.Value || 1; }); return v ? sum(acts, function (a) { var d = days(a.Start, a.Finish) || 1, e = Math.max(0, Math.min(1, days(a.Start, T0) / d)); return (a.Value || 1) * e * 100; }) / v : 0; }
var CALC = {
  _crew: { l: "Workers", f: function (r) { return sum(rows(r.SubsOnSite), function (x) { return x.Headcount; }) + rows(r.SelfPerform).length; } },
  _delays: { l: "Delays", f: function (r) { var d = rows(r.Delays); return d.length ? '<span class="chip amber">' + d.length + "</span>" : ""; }, html: 1 },
  _open: { l: "Days open", f: function (r) { var end = r.Answered || r.Returned; if (r.Status === "Closed" || (end && r.Status !== "Open" && r.Status !== "Pending")) return ""; var n = days(r.Sent || r.Submitted || T0, T0), late = r.DueBack && days(r.DueBack, T0) > 0; return '<b class="' + (late || n > 14 ? "neg" : "") + '">' + n + "</b>"; }, html: 1 },
  _jobs: { l: "Jobs", f: function (r) { var js = (S.data.jobsubs || []).filter(function (x) { return x.Company === r.Company && activeJob(x.JobNo); }).map(function (x) { return x.JobNo; }); return js.length ? esc(js.join(", ")) : '<span class="mut">—</span>'; }, html: 1 },
  _coi: { l: "Insurance", f: function (r) { var a = [r.COIExpires, r.WCExpires].filter(Boolean).sort()[0], e = expiry(a); return '<span class="chip ' + e.c + '">' + esc(e.t) + "</span>"; }, html: 1 },
  _svc: { l: "Service", f: function (r) { if (!r.NextServiceAt || !r.Meter) return ""; var left = r.NextServiceAt - r.Meter; return '<span class="chip ' + (left <= 0 ? "red" : left < 500 && r.Meter > 10000 || left < 100 ? "amber" : "green") + '">' + (left <= 0 ? "Overdue" : num(left) + " left") + "</span>"; }, html: 1 },
  _renew: { l: "Next renewal", f: function (r) { var a = [r.RegExpires, r.InsExpires, r.InspectionDue].filter(Boolean).sort()[0], e = expiry(a); return '<span class="chip ' + e.c + '">' + esc(e.t) + "</span>"; }, html: 1 },
  _role: { l: "Role", f: function (r) { return [r.Owner === "Yes" && "Owner", r.Admin === "Yes" && "Admin", r.PM === "Yes" && "PM", r.Foreman === "Yes" && "Super"].filter(Boolean).join(", ") || "Field"; } },
  _actions: { l: "Open actions", f: function (r) { return rows(r.ActionItems).filter(function (a) { return a.Status !== "Done"; }).length; } }
};

/* ---------- rendering ---------- */
var ROOT;
function E(id) { return ROOT.querySelector("#" + id); }
function fieldOf(m, n) { return (m.fields || []).find(function (f) { return f.n === n; }) || { n: n, t: "T" }; }
function lbl(m, n) { return CALC[n] ? CALC[n].l : (fieldOf(m, n).l || n.replace(/([a-z])([A-Z])/g, "$1 $2")); }
function show(m, f, v, r) {
  if (CALC[f]) return CALC[f].html ? CALC[f].f(r) : esc(CALC[f].f(r));
  var d = fieldOf(m, f);
  if (v == null || v === "") return "";
  if (d.t === "D") return '<span class="nw">' + fd(v) + "</span>";
  if (d.t === "$") return '<span class="nw">' + money(v) + "</span>";
  if (f === "JobNo") return esc(v);
  if (f === "Pct") return '<span class="bar"><i style="width:' + Math.min(100, +v) + '%"></i></span> ' + (+v) + "%";
  if (m.chip && m.chip[v]) return '<span class="chip ' + m.chip[v] + '">' + esc(v) + "</span>";
  if (d.t === "R") return rows(v).length + " rows";
  if (d.t === "P") return rows(v).length ? rows(v).length + " photo(s)" : "";
  return esc(v);
}
function allowed(k) { var m = M[k]; return !!m && m.who.indexOf(S.role) >= 0; }
function shell() {
  var keys = Object.keys(M).filter(allowed), groups = {};
  keys.forEach(function (k) { (groups[M[k].group] = groups[M[k].group] || []).push(k); });
  var nav = ["Field", "Project", "Office"].filter(function (g) { return groups[g]; }).map(function (g) {
    return '<div class="ng"><span>' + g + "</span>" + groups[g].map(function (k) { return '<button data-go="' + k + '" class="' + (S.mod === k ? "on" : "") + '">' + esc(M[k].title) + "</button>"; }).join("") + "</div>"; }).join("");
  var jobs = (S.data.jobs || []).filter(function (j) { return j.Active !== "No"; });
  return '<div class="gc">' +
    '<header class="gh"><div class="gw"><img src="' + (GC.logo || "logo.png") + '" alt="Bassett Construction"><div class="who">' +
    (S.demo ? '<label>Viewing as <select id="gc-role">' + Object.keys(ROLE_LABEL).map(function (r) { return '<option value="' + r + '"' + (r === S.role ? " selected" : "") + ">" + ROLE_LABEL[r] + "</option>"; }).join("") + "</select></label>" : esc(S.me.name) + " · " + ROLE_LABEL[S.role] + (APP.switchAccount ? ' · <a href="#" id="gc-switch" style="color:inherit">Switch account</a>' : "")) +
    '</div></div></header><nav class="gn"><div class="gw">' + nav + "</div></nav>" +
    '<div class="gw gb"><div class="bar1"><label>Job <select id="gc-job"><option value="">All jobs</option>' + jobs.map(function (j) { return '<option value="' + esc(j.JobNo) + '"' + (j.JobNo === S.job ? " selected" : "") + ">" + esc(j.JobNo + " " + j.JobName) + "</option>"; }).join("") + "</select></label>" +
    (S.demo ? '<span class="demo">Sample data · changes stay in this browser · <button class="lnk" id="gc-reset">reset</button></span>' : "") + '</div><main id="gc-main"></main></div></div>';
}
function render() {
  if (!allowed(S.mod)) S.mod = Object.keys(M).filter(allowed)[0];
  ROOT.innerHTML = shell();
  var main = E("gc-main"), m = M[S.mod];
  ROOT.querySelectorAll("[data-go]").forEach(function (b) { b.onclick = function () { go(b.getAttribute("data-go")); }; });
  E("gc-job").onchange = function () { S.job = this.value; render(); };
  if (E("gc-role")) E("gc-role").onchange = function () { S.role = this.value; S.me = DEMO_ME[S.role]; S.view = "list"; render(); };
  if (E("gc-switch")) E("gc-switch").onclick = function (e) { e.preventDefault(); APP.switchAccount(); };
  if (E("gc-reset")) E("gc-reset").onclick = function () { S.data = {}; seed(); boot(); };
  main.innerHTML = '<div class="mh"><div><h1>' + esc(m.title) + '</h1><p class="mut">' + esc(m.blurb || "") + '</p></div><div id="gc-act"></div></div><div id="gc-body"><p class="mut">Loading…</p></div>';
  var need = ["jobs", "subs", "employees"].concat(m.list ? [S.mod] : [], S.mod === "gcdaily" ? ["gate"] : [], m.needs || []);
  Promise.all(need.map(store.load).concat(["jobsubs", "subcois"].map(function (k) { return store.load(k).catch(function () { S.data[k] = []; }); }))).then(function () {
    var sel = E("gc-job"); if (sel) sel.innerHTML = '<option value="">All jobs</option>' + (S.data.jobs || []).filter(function (j) { return j.Active !== "No"; }).sort(by("JobNo")).map(function (j) { return '<option value="' + esc(j.JobNo) + '"' + (j.JobNo === S.job ? " selected" : "") + ">" + esc(j.JobNo + " " + j.JobName) + "</option>"; }).join("");
    if (S.view === "form") return form(m, S.rec);
    if (S.view === "detail" && VIEWS[m.custom + "Detail"]) return VIEWS[m.custom + "Detail"](m, S.rec);
    (VIEWS[m.custom] || listView)(m);
  }).catch(function (e) { E("gc-body").innerHTML = '<p class="err">Could not load ' + esc(listTitle(S.mod) || m.title) + ": " + esc(e.message) + '</p><p class="mut">If this list does not exist yet, an owner runs setup.html once.</p>'; });
}
function go(k, view, rec) { S.mod = k; S.view = view || "list"; S.rec = rec || null; S.filter = {}; S.q = ""; if (GC.useHash) try { history.replaceState(null, "", "#" + k); } catch (e) {} render(); var t = ROOT.querySelector(".gb"); if (t && t.scrollIntoView && GC.scroll) t.scrollIntoView(); }
GC.go = go;

function scoped(k, rs) {
  rs = rs.filter(function (r) { return !S.job || !("JobNo" in r) || r.JobNo === S.job || (k === "jobs"); });
  if (S.role === "sub") rs = rs.filter(function (r) { var me = S.me.company; return r.AssignedSub === me || r.Sub === me || String(r.SharedWith || "").indexOf(me) >= 0; });
  return rs;
}
function addBtn(m, text) { if (S.role === "sub" || !m.list || m.custom === "subrecords") return ""; return '<button class="btn" id="gc-add">' + (text || "+ New") + "</button>"; }
function wireAdd(m) { var b = E("gc-add"); if (b) b.onclick = function () { go(m.key, "form", null); }; }

function listView(m, opts) {
  opts = opts || {};
  var all = scoped(m.key, S.data[m.key] || []);
  var flt = (m.filters || []).filter(function (f) { return f !== "JobNo"; });
  var rs = all.filter(function (r) { return flt.every(function (f) { return !S.filter[f] || r[f] === S.filter[f]; }) && (!S.q || JSON.stringify(r).toLowerCase().indexOf(S.q.toLowerCase()) >= 0); });
  var s = m.sort || m.cols[0], desc = s[0] === "-"; s = s.replace("-", "");
  rs.sort(function (a, b) { var x = a[s], y = b[s]; var c = (typeof x === "number" || typeof y === "number") ? (+x || 0) - (+y || 0) : String(x || "").localeCompare(String(y || "")); return desc ? -c : c; });
  E("gc-act").innerHTML = addBtn(m);
  wireAdd(m);
  var myDrafts = S.role === "sub" ? [] : listDrafts(m.key);
  var cols = m.cols.filter(function (c) { return !(c === "JobNo" && S.job); });
  var fl = flt.map(function (f) { var vals = Array.from(new Set(all.map(function (r) { return r[f]; }).filter(Boolean))).sort(); return '<select data-f="' + f + '"><option value="">' + esc(lbl(m, f)) + ": all</option>" + vals.map(function (v) { return "<option" + (S.filter[f] === v ? " selected" : "") + ">" + esc(v) + "</option>"; }).join("") + "</select>"; }).join("");
  E("gc-body").innerHTML = draftCards(m, myDrafts) + (opts.top || "") + '<div class="flt"><input id="gc-q" placeholder="Search" value="' + esc(S.q) + '">' + fl + '<span class="mut">' + rs.length + " of " + all.length + "</span></div>" +
    '<div class="scroll"><table class="t stack"><thead><tr>' + cols.map(function (c) { return "<th>" + esc(lbl(m, c)) + "</th>"; }).join("") + "</tr></thead><tbody>" +
    (rs.length ? rs.map(function (r) { return '<tr data-id="' + esc(r.id) + '">' + cols.map(function (c) { return '<td data-l="' + esc(lbl(m, c)) + '">' + show(m, c, r[c], r) + "</td>"; }).join("") + "</tr>"; }).join("") : '<tr><td colspan="' + cols.length + '" class="mut empty">Nothing here yet.</td></tr>') +
    "</tbody></table></div>" + (opts.bottom || "");
  E("gc-q").oninput = function () { S.q = this.value; var p = this.selectionStart; listView(m, opts); var q = E("gc-q"); q.focus(); q.setSelectionRange(p, p); };
  ROOT.querySelectorAll("[data-f]").forEach(function (sel) { sel.onchange = function () { S.filter[sel.getAttribute("data-f")] = sel.value; listView(m, opts); }; });
  wireDraftCards(m, myDrafts, all);
  ROOT.querySelectorAll("tbody tr[data-id]").forEach(function (tr) { tr.onclick = function () { var r = all.find(function (x) { return String(x.id) === tr.getAttribute("data-id"); }); go(m.key, VIEWS[m.custom + "Detail"] ? "detail" : "form", r); }; });
}

/* ---------- form ---------- */
function opts(f) {
  if (f.t === "job") return (S.data.jobs || []).map(function (j) { return [j.JobNo, j.JobNo + " " + j.JobName]; });
  if (f.t === "sub") return (S.data.subs || []).slice().sort(by("Company")).map(function (s) { return [s.Company, s.Company]; });
  if (f.t === "subOnJob") return subsForJob(S.formJob);
  if (f.t === "emp") return (S.data.employees || []).filter(function (e) { return e.Active !== "No"; }).sort(by("EmployeeName")).map(function (e) { return [e.EmployeeName, e.EmployeeName]; });
  return (f.o || []).map(function (o) { return [o, o]; });
}
function input(f, v, name, lock) {
  var dis = lock ? " disabled" : "";
  if (f.t === "sub" && S.formJob && onJob(S.formJob).length) return subSelect(name, v, S.formJob, dis);
  if (["job", "sub", "emp", "C"].indexOf(f.t) >= 0) { var o = opts(f); if (v && !o.some(function (x) { return x[0] === v; })) o.push([v, v]); return '<select name="' + name + '"' + dis + '><option value=""></option>' + o.map(function (x) { return '<option value="' + esc(x[0]) + '"' + (x[0] === v ? " selected" : "") + ">" + esc(x[1]) + "</option>"; }).join("") + "</select>"; }
  if (f.t === "M") return '<textarea name="' + name + '" rows="3"' + dis + ">" + esc(v) + "</textarea>";
  if (f.t === "D") return '<input type="date" name="' + name + '" value="' + esc(String(v || "").slice(0, 10)) + '"' + dis + ">";
  if (f.t === "N" || f.t === "$") return '<input type="number" step="any" inputmode="decimal" name="' + name + '" value="' + esc(v) + '"' + dis + ">";
  return '<input name="' + name + '" value="' + esc(v) + '"' + dis + ">";
}
function repRow(f, r, i) { return '<div class="rr" data-i="' + i + '">' + f.f.map(function (s) { return '<label><span>' + esc(s.l || s.n) + "</span>" + input(s, r[s.n], f.n + "." + i + "." + s.n) + "</label>"; }).join("") + '<button type="button" class="x" data-del="' + f.n + '" title="Remove">×</button></div>'; }
/* ---------- drafts: auto-saved as you type, kept on the device and (through draft.js) in SharePoint for your account, so they open on any device; cleared on submit; 14 days max ---------- */
function draftKey(mod, id) { return "gc_draft_" + mod + "_" + (id ? id : "new"); }
function draftWhen(ts) { var d = new Date(ts), n = new Date(), y = new Date(n); y.setDate(n.getDate() - 1); var tm = d.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" }); return (d.toDateString() === n.toDateString() ? "today" : d.toDateString() === y.toDateString() ? "yesterday" : d.toLocaleDateString([], { month: "numeric", day: "numeric" })) + " at " + tm; }
function readDraft(k) { try { var d = JSON.parse(localStorage.getItem(k) || "null"); if (d && d.r && d.ts && Date.now() - d.ts < 14 * 864e5) return d; } catch (e) {} return null; }
function writeDraft(k, m, r) { var lab = m.title + (r.JobNo ? " \u00b7 " + r.JobNo : "") + (r.ReportDate ? " \u00b7 " + String(r.ReportDate).slice(0, 10) : ""); var u = navigator.userAgent, dev = /iPhone/.test(u) ? "iPhone" : /iPad/.test(u) ? "iPad" : /Android/.test(u) ? "Android phone" : /Windows/.test(u) ? "Windows computer" : /Mac/.test(u) ? "Mac" : "";
  try { localStorage.setItem(k, JSON.stringify({ ts: Date.now(), label: lab, mod: m.key, id: r.id || null, device: dev, r: r })); } catch (e) {} }
function dropDraft(k) { try { localStorage.removeItem(k); } catch (e) {} }
function listDrafts(mod) { var out = []; try { for (var i = 0; i < localStorage.length; i++) { var k = localStorage.key(i); if (k && k.indexOf("gc_draft_" + mod + "_") === 0) { var d = readDraft(k); if (d) out.push({ k: k, d: d }); } } } catch (e) {} return out.sort(function (a, b) { return b.d.ts - a.d.ts; }); }
function draftCards(m, ds) { if (!ds.length) return ""; return '<div class="card drcard"><b>&#128221; Your draft' + (ds.length > 1 ? "s" : "") + " in progress</b>" + ds.map(function (x, i) { return '<div class="drrow"><span>' + esc(x.d.label || m.title) + (x.d.id ? " (edit)" : "") + ' <span class="mut sm">saved ' + esc(draftWhen(x.d.ts)) + (x.d.device ? " on your " + esc(x.d.device) : "") + '</span></span><span><button class="btn sm" data-drgo="' + i + '">Continue</button> <button class="btn ghost sm" data-drdel="' + i + '">Discard</button></span></div>'; }).join("") + "</div>"; }
function wireDraftCards(m, ds, all) {
  ROOT.querySelectorAll("[data-drgo]").forEach(function (b) { b.onclick = function () { var x = ds[+b.getAttribute("data-drgo")], rec = x.d.id ? (all || []).concat(S.data[m.key] || []).find(function (r) { return String(r.id) === String(x.d.id); }) : null; if (x.d.id && !rec) { alert("That report is no longer in the list (it may have been deleted)."); return; } S.draft = x.d.r; go(m.key, "form", rec || null); }; });
  ROOT.querySelectorAll("[data-drdel]").forEach(function (b) { b.onclick = function () { if (!confirm("Discard this draft? It can't be recovered.")) return; dropDraft(ds[+b.getAttribute("data-drdel")].k); render(); }; });
}
function form(m, rec) {
  var isNew = !rec, r = rec ? JSON.parse(JSON.stringify(rec)) : {}, fromDraft = S.draft; S.draft = null;
  var DKEY = draftKey(m.key, rec && rec.id);
  if (fromDraft) { r = JSON.parse(JSON.stringify(fromDraft)); if (rec && rec.id) r.id = rec.id; }
  else if (isNew) { (m.fields || []).forEach(function (f) { if (f.def) r[f.n] = f.def; if (f.n === "JobNo") r.JobNo = S.job || myJob(); if (f.t === "D" && /Date$/.test(f.n)) r[f.n] = T0;  }); if (S.preset) { Object.assign(r, S.preset); S.preset = null; } autoFill(m, r); }
  var subEdit = S.role === "sub"; S.formJob = r.JobNo || S.job || "";
  E("gc-act").innerHTML = '<button class="btn ghost" id="gc-back">← Back</button>';
  E("gc-back").onclick = function () { go(m.key); };
  var html = '<form id="gc-form" class="frm">' + (m.fields || []).map(function (f) {
    if (f.hide) return "";
    var v = r[f.n], lock = f.ro || (subEdit && ["Photos", "SubNotes", "PendingPct"].indexOf(f.n) < 0);
    if (subEdit && f.n === "PendingPct") lock = false;
    if (f.t === "R") return '<fieldset class="rep" data-rep="' + f.n + '"><legend>' + esc(f.l || f.n) + '</legend><div class="rrs">' + rows(v).map(function (x, i) { return repRow(f, x, i); }).join("") + '</div><button type="button" class="btn ghost sm" data-addrow="' + f.n + '">+ Add row</button></fieldset>';
    if (f.t === "P") return '<div class="fp"><span>' + esc(f.l || f.n) + '</span><div class="ph" data-ph="' + f.n + '">' + rows(v).map(function (p) { return '<a href="' + esc(p.url) + '" target="_blank" rel="noopener">' + (/^data:image|\.(jpe?g|png|webp)$/i.test(p.url) ? '<img src="' + esc(p.url) + '" alt="">' : esc(p.name)) + "</a>"; }).join("") + '</div><input type="file" accept="image/*" multiple data-up="' + f.n + '"></div>';
    return '<label class="' + (f.t === "M" ? "wide" : "") + '"><span>' + esc(f.l || f.n) + (f.req ? " *" : "") + "</span>" + input(f, v, f.n, lock) + "</label>";
  }).join("") + '<div class="fa"><button class="btn" type="submit">' + (isNew ? "Submit" : "Save changes") + '</button> <button class="btn ghost" type="button" id="gc-drsave">Save draft &amp; finish later</button><span id="gc-msg" class="mut"></span><span id="gc-drmsg" class="mut sm" style="margin-left:8px"></span></div></form>';
  var dOld = fromDraft ? null : readDraft(DKEY);
  E("gc-body").innerHTML = (dOld ? '<div class="card drcard" id="gc-drask"><b>&#128221; You have a draft of this ' + (isNew ? "form" : "edit") + '</b> <span class="mut sm">saved ' + esc(draftWhen(dOld.ts)) + (dOld.device ? " on your " + esc(dOld.device) : "") + '</span><div style="margin-top:8px"><button class="btn sm" type="button" id="gc-drgo">Continue draft</button> <button class="btn ghost sm" type="button" id="gc-drno">Start over</button></div></div>' : "") + html;
  if (dOld) { E("gc-drgo").onclick = function () { S.draft = dOld.r; form(m, rec); }; E("gc-drno").onclick = function () { if (!confirm("Delete the saved draft and start over?")) return; dropDraft(DKEY); E("gc-drask").remove(); }; }
  var F = E("gc-form");
  if (isNew && !subEdit && window.Talk) window.Talk.gc(m, F);   /* talk.js: "Talk to fill out" */
  addMics(F);
  if (r._auto) { E("gc-msg").textContent = r._auto; delete r._auto; }
  function collect() {
    (m.fields || []).forEach(function (f) {
      if (f.t === "R") { r[f.n] = Array.from(F.querySelectorAll('[data-rep="' + f.n + '"] .rr')).map(function (row) { var o = {}; f.f.forEach(function (s) { var el = row.querySelector('[name$=".' + s.n + '"]'); o[s.n] = el ? el.value : ""; }); return o; }).filter(function (o) { return Object.keys(o).some(function (k) { return o[k] !== ""; }); }); return; }
      if (f.t === "P") return;
      var el = F.elements[f.n]; if (el && !el.disabled) r[f.n] = el.value;
    });
  }
  var drT = null, drDirty = !!fromDraft;
  function saveDraft(now) { clearTimeout(drT); var go2 = function () { collect(); if (!drDirty) return; writeDraft(DKEY, m, r); var el = E("gc-drmsg"); if (el) el.textContent = "Draft saved " + new Date().toLocaleTimeString([], { hour: "numeric", minute: "2-digit" }) + " \u2014 open it on any device"; }; if (now) go2(); else drT = setTimeout(go2, 900); }
  F.addEventListener("input", function () { drDirty = true; saveDraft(); }); F.addEventListener("change", function () { drDirty = true; saveDraft(); });
  F.addEventListener("click", function (e) { if (e.target.closest("[data-addrow],[data-del]")) { drDirty = true; setTimeout(saveDraft, 50); } });
  document.addEventListener("visibilitychange", function onHide() { if (!E("gc-form") || E("gc-form") !== F) { document.removeEventListener("visibilitychange", onHide); return; } if (document.visibilityState === "hidden" && drDirty) saveDraft(true); });
  E("gc-drsave").onclick = function () { drDirty = true; saveDraft(true); go(m.key); };
  if (fromDraft) { E("gc-drmsg").textContent = "Draft restored."; saveDraft(true); }
  F.querySelectorAll("[data-addrow]").forEach(function (b) { b.onclick = function () { var f = fieldOf(m, b.getAttribute("data-addrow")), box = b.previousElementSibling; box.insertAdjacentHTML("beforeend", repRow(f, {}, box.children.length)); addMics(box.lastElementChild); }; });
  if (m.key !== "gcdaily" && F.elements.JobNo && (m.fields || []).some(function (f) { return f.t === "sub" || (f.f || []).some(function (s) { return s.t === "sub"; }); })) F.elements.JobNo.onchange = function () { collect(); r.JobNo = this.value; form(m, Object.assign({}, rec || {}, r, rec && rec.id ? {} : { id: undefined })); };
  if (m.key === "gcdaily") F.elements.JobNo.onchange = function () { collect(); r.JobNo = this.value;
    if (rec && rec.id) { autoFill(m, r, true); return form(m, Object.assign({}, rec, r)); }
    /* new report: keep the job just picked and anything typed; subs, crew and weather refill for that job */
    S.preset = {}; ["JobNo", "ReportDate", "WeatherImpact", "ToolboxTopic", "Incidents", "WorkSummary", "Photos", "Notes"].forEach(function (n) { if (r[n] && r[n].length) S.preset[n] = r[n]; });
    form(m, null); };
  F.onclick = function (e) { var d = e.target.getAttribute && e.target.getAttribute("data-del"); if (d) e.target.parentNode.remove(); };
  F.querySelectorAll("[data-up]").forEach(function (inp) { inp.onchange = async function () { var n = inp.getAttribute("data-up"); E("gc-msg").textContent = "Uploading…"; try { for (var i = 0; i < inp.files.length; i++) { var p = await store.upload(m.key, inp.files[i]); r[n] = rows(r[n]).concat([p]); drDirty = true; saveDraft(); F.querySelector('[data-ph="' + n + '"]').insertAdjacentHTML("beforeend", '<a href="' + esc(p.url) + '" target="_blank" rel="noopener"><img src="' + esc(p.url) + '" alt=""></a>'); } E("gc-msg").textContent = "Photo added. Save to keep it."; } catch (er) { E("gc-msg").textContent = "Upload failed: " + er.message; } }; });
  F.onsubmit = async function (e) {
    e.preventDefault(); collect();
    var miss = (m.fields || []).filter(function (f) { return f.req && !r[f.n]; });
    if (miss.length) { E("gc-msg").innerHTML = '<span class="err">Fill in: ' + miss.map(function (f) { return esc(f.l || f.n); }).join(", ") + "</span>"; return; }
    if (m.key === "schedule" && subEdit && r.PendingPct !== "") r.PendingPct = +r.PendingPct;
    E("gc-msg").textContent = "Saving…";
    var edits = isNew ? [] : fieldChanges(m, rec, r);
    if (m.key === "gcdaily") { r.SubmittedByEmail = r.SubmittedByEmail || S.me.email || ""; r.ReportHTML = isNew ? dailyEmailHtml(r) : (rec.ReportHTML || dailyEmailHtml(rec)); }
    if (!isNew && !edits.length && m.key === "gcdaily") { clearTimeout(drT); dropDraft(DKEY); go(m.key, "detail", rec); return; }
    try { var saved = await store.save(m.key, r); clearTimeout(drT); dropDraft(DKEY); if (edits.length) await logEdit(m, saved, edits); if (m.onSave) await m.onSave(saved, rec); go(m.key, VIEWS[m.custom + "Detail"] ? "detail" : "list", VIEWS[m.custom + "Detail"] ? saved : null); }
    catch (er) { E("gc-msg").innerHTML = '<span class="err">Not saved: ' + esc(er.message) + "</span>"; }
  };
}

/* ---------- talk to text: a mic on every text box (Chrome, Edge, Safari; phones can also use the keyboard mic) ---------- */
var SR = window.SpeechRecognition || window.webkitSpeechRecognition;
function addMics(box) {
  if (!SR || !box) return;
  box.querySelectorAll('input:not([type]),input[type=text],textarea').forEach(function (el) {
    if (el.disabled || el.dataset.mic) return; el.dataset.mic = 1;
    var b = document.createElement("button"); b.type = "button"; b.className = "mic"; b.title = "Talk to type"; b.setAttribute("aria-label", "Talk to type");
    b.innerHTML = '<svg viewBox="0 0 24 24" width="18" height="18"><path fill="currentColor" d="M12 15a3 3 0 0 0 3-3V6a3 3 0 0 0-6 0v6a3 3 0 0 0 3 3zm5-3a5 5 0 0 1-10 0H5a7 7 0 0 0 6 6.9V21h2v-2.1A7 7 0 0 0 19 12z"/></svg>';
    var wrap = document.createElement("span"); wrap.className = "mw"; el.parentNode.insertBefore(wrap, el); wrap.appendChild(el); wrap.appendChild(b);
    b.onclick = function () {
      if (b.rec) { b.rec.stop(); return; }
      var rec = new SR(); rec.lang = "en-US"; rec.interimResults = true; rec.continuous = el.tagName === "TEXTAREA";
      var base = el.value ? el.value.replace(/\s*$/, " ") : "";
      rec.onresult = function (e) { var t = ""; for (var i = 0; i < e.results.length; i++) t += e.results[i][0].transcript; t = t.trim(); if (el.tagName !== "TEXTAREA" || !base) t = t.charAt(0).toUpperCase() + t.slice(1); el.value = base + t; };
      rec.onend = rec.onerror = function () { b.classList.remove("on"); b.rec = null; };
      try { rec.start(); b.rec = rec; b.classList.add("on"); } catch (er) {}
    };
  });
}

/* ---------- automation: fill what the portal already knows, create follow-ups on save ---------- */
function myJob() { var js = (S.data.jobs || []).filter(function (j) { return j.Active !== "No"; }); var j = js.find(function (x) { return x.SuperName === S.me.name; }) || js[0]; return j ? j.JobNo : ""; }
function nextNo(k, f, job) { return Math.max.apply(null, [0].concat((S.data[k] || []).filter(function (x) { return !job || x.JobNo === job; }).map(function (x) { return parseFloat(x[f]) || 0; }))) + 1; }
function autoFill(m, r, jobChanged) {
  var note = [];
  if (m.key === "punch" && r.JobNo) r.ItemNo = nextNo("punch", "ItemNo", r.JobNo);
  if (m.key === "rfis" && r.JobNo) { r.RFINo = nextNo("rfis", "RFINo", r.JobNo); r.Sent = T0; r.DueBack = addDays(T0, 7); r.RaisedBy = S.me.name; }
  if (m.key === "changes" && r.JobNo) r.PCONo = r.PCONo || nextNo("changes", "PCONo", r.JobNo);
  if (m.key === "submittals" && r.JobNo) r.Received = T0;
  if (m.key === "jobs") { r.JobNo = r.JobNo || String(new Date().getFullYear()).slice(2) + "-" + pad(nextNo("jobs", "JobNo") % 1000); }
  if (m.key === "meetings" && r.JobNo) {
    var last = (S.data.meetings || []).filter(function (x) { return x.JobNo === r.JobNo; }).sort(by("MeetingDate")).pop();
    r.MeetingNo = nextNo("meetings", "MeetingNo", r.JobNo); r.NextMeeting = addDays(T0, 14);
    if (last) { r.Attendees = last.Attendees; r.ActionItems = rows(last.ActionItems).filter(function (a) { return a.Status !== "Done"; }); note.push("Attendees and " + r.ActionItems.length + " open action item(s) carried from meeting " + last.MeetingNo + "."); }
  }
  if (m.key === "gcdaily" && r.JobNo) {
    var job = (S.data.jobs || []).find(function (j) { return j.JobNo === r.JobNo; }) || {};
    r.Superintendent = (S.role === "super" ? S.me.name : job.SuperName) || S.me.name; r.WeatherImpact = r.WeatherImpact || "None";
    var prev = (S.data.gcdaily || []).filter(function (x) { return x.JobNo === r.JobNo && x.ReportDate < r.ReportDate; }).sort(by("ReportDate")).pop();
    var gate = (S.data.gate || []).filter(function (v) { return v.JobNo === r.JobNo && String(v.VisitDate).slice(0, 10) === r.ReportDate; });
    /* a sub's foreman signs in once for the whole crew and enters the headcount (and what they're working on) */
    var isSub = function (v) { return v.SignInAs ? v.SignInAs === "Sub foreman" : (S.data.subs || []).some(function (s) { return s.Company === v.Company; }); };
    var bySub = {}; gate.filter(isSub).forEach(function (v) { var b = bySub[v.Company] || (bySub[v.Company] = { n: 0, work: [] }); b.n += Number(v.Headcount) > 0 ? Number(v.Headcount) : 1; if (v.WorkToday) b.work.push(v.WorkToday); });
    var subsRows = Object.keys(bySub).map(function (c) { var s = (S.data.subs || []).find(function (x) { return x.Company === c; }) || {}; var p = prev && rows(prev.SubsOnSite).find(function (x) { return x.Company === c; }); return { Company: c, Trade: s.Trade || (p && p.Trade) || "", Headcount: bySub[c].n, Hours: bySub[c].n * 8, Work: bySub[c].work.join("; ") || (p ? p.Work : "") }; });
    if (subsRows.length) { r.SubsOnSite = subsRows; note.push(subsRows.length + " sub(s) and crew counts from today's gate sign-in."); }
    else if (prev) { r.SubsOnSite = rows(prev.SubsOnSite); note.push("Subs copied from " + fd(prev.ReportDate) + "."); }
    if (prev) { r.SelfPerform = rows(prev.SelfPerform); r.Equipment = rows(prev.Equipment); note.push("Crew and equipment carried from " + fd(prev.ReportDate) + "; timecards replace crew hours when submitted."); }
    var vis = gate.filter(function (v) { return !isSub(v); }); if (vis.length) { r.Visitors = vis.map(function (v) { return { Name: v.PersonName, Company: v.Company, Purpose: v.SignInAs && v.SignInAs !== "Visitor" ? v.SignInAs + (v.WorkToday ? ": " + v.WorkToday : "") : (v.WorkToday || ""), Result: "" }; }); note.push(vis.length + " visitor(s) from the gate log."); }
    if (!S.demo && job.Address) weather(job.Address, r.ReportDate).then(function (w) { if (!w) return; var F = E("gc-form"); if (!F) return; ["Weather", "TempHigh", "TempLow"].forEach(function (k) { if (F.elements[k] && !F.elements[k].value) F.elements[k].value = w[k]; }); });
    else if (S.demo) { r.Weather = r.Weather || "Clear"; r.TempHigh = r.TempHigh || 47; r.TempLow = r.TempLow || 24; note.push("Weather pulled for " + (job.Address || "the job") + "."); }
  }
  if (note.length) r._auto = "Filled in for you: " + note.join(" ");
}
async function weather(addr, date) {
  try {
    var g = await (await fetch("https://geocoding-api.open-meteo.com/v1/search?count=1&name=" + encodeURIComponent(addr.split(",")[0]))).json(), p = (g.results || [])[0]; if (!p) return null;
    var w = await (await fetch("https://api.open-meteo.com/v1/forecast?latitude=" + p.latitude + "&longitude=" + p.longitude + "&daily=temperature_2m_max,temperature_2m_min,weathercode&temperature_unit=fahrenheit&timezone=America%2FDenver&start_date=" + date + "&end_date=" + date)).json();
    var c = w.daily.weathercode[0]; return { TempHigh: Math.round(w.daily.temperature_2m_max[0]), TempLow: Math.round(w.daily.temperature_2m_min[0]), Weather: c >= 71 && c <= 86 ? "Snow" : c >= 51 ? "Rain" : c >= 3 ? "Overcast" : c >= 1 ? "Partly cloudy" : "Clear" };
  } catch (e) { return null; }
}
/* follow-ups the portal creates by itself */
M.gcdaily.onSave = async function (r, old) {
  await store.load("changes");
  var have = (S.data.changes || []).map(function (c) { return c.Title; });
  for (var d of rows(r.Directives)) if (d.PotentialChange === "Yes" && have.indexOf(d.Description) < 0)
    await store.save("changes", { JobNo: r.JobNo, PCONo: nextNo("changes", "PCONo", r.JobNo), Title: d.Description, Source: /arch/i.test(d.From) ? "Architect directive" : "Owner directive", SourceRef: "Daily " + fd(r.ReportDate), Stage: "Potential", Notes: "Created automatically from the daily report. Directed by " + d.From + "." });
};
M.rfis.onSave = async function (r, old) {
  if (r.Answered && r.Status === "Open") { r.Status = "Answered"; r.BallInCourt = "Bassett"; await store.save("rfis", r); }
  if (r.CostImpact === "Yes") { await store.load("changes"); var ref = "RFI " + r.RFINo; if (!(S.data.changes || []).some(function (c) { return c.JobNo === r.JobNo && c.SourceRef === ref; }))
    await store.save("changes", { JobNo: r.JobNo, PCONo: nextNo("changes", "PCONo", r.JobNo), Title: r.Subject, Source: "RFI", SourceRef: ref, Stage: "Potential", Notes: "Created automatically: RFI marked cost impact." }); }
};
M.submittals.onSave = async function (r) { if (r.Returned && r.Status !== "Pending" && r.BallInCourt !== "Subcontractor") { r.BallInCourt = /Revise|Rejected/.test(r.Status) ? "Subcontractor" : "Bassett"; await store.save("submittals", r); } };

/* ---------- custom views ---------- */
var VIEWS = {};
function kpi(items) { return '<div class="kpis">' + items.map(function (k) { return '<div class="kpi' + (k.c ? " " + k.c : "") + '"' + (k.go ? ' data-go="' + k.go + '"' : "") + "><b>" + k.v + "</b><span>" + esc(k.l) + "</span></div>"; }).join("") + "</div>"; }
function wireGo() { ROOT.querySelectorAll("#gc-body [data-go]").forEach(function (b) { b.onclick = function () { go(b.getAttribute("data-go")); }; }); }

VIEWS.dashboard = async function () {
  await Promise.all(["schedule", "rfis", "submittals", "changes", "punch", "subs", "fleet", "gcdaily", "meetings"].concat(S.demo ? [] : ["timecards"]).map(store.load));
  var D = S.data, jobs = D.jobs.filter(function (j) { return j.Active !== "No" && (!S.job || j.JobNo === S.job); });
  var inJob = function (r) { return jobs.some(function (j) { return j.JobNo === r.JobNo; }); };
  var openR = D.rfis.filter(inJob).filter(function (r) { return r.Status === "Open"; }), lateR = openR.filter(function (r) { return r.DueBack && days(r.DueBack, T0) > 0; });
  var pend = D.changes.filter(inJob).filter(function (c) { return ["Potential", "Priced", "Submitted to owner"].indexOf(c.Stage) >= 0; });
  var appr = D.changes.filter(inJob).filter(function (c) { return c.Stage === "Owner approved"; });
  var contract = sum(jobs, function (j) { return j.ContractValue; }), coi = (function () { var seen = {}; coiProblems(S.job).forEach(function (p) { seen[p.r.JobNo + "|" + p.r.Company] = 1; }); return Object.keys(seen); })();
  var rowsH = jobs.map(function (j) {
    var a = D.schedule.filter(function (x) { return x.JobNo === j.JobNo; }), pc = weighted(a), pl = planned(a), v = pc - pl;
    var lastDr = D.gcdaily.filter(function (d) { return d.JobNo === j.JobNo; }).map(function (d) { return d.ReportDate; }).sort().pop();
    var co = sum(appr.filter(function (c) { return c.JobNo === j.JobNo; }), function (c) { return c.OwnerAmount; });
    return "<tr><td data-l=\"Job\"><b>" + esc(j.JobNo) + "</b> " + esc(j.JobName) + '<div class="mut sm">' + esc(j.PMName || "") + " · " + esc(j.SuperName || "") + "</div></td>" +
      '<td data-l="Progress"><div class="prog"><i style="width:' + pc.toFixed(0) + '%"></i><em style="left:' + Math.min(100, pl).toFixed(0) + '%" title="Planned today"></em></div><span class="nw">' + pc.toFixed(0) + "% <span class=\"" + (v < -5 ? "neg" : "mut") + '">(' + (v >= 0 ? "+" : "") + v.toFixed(0) + " vs plan)</span></span></td>" +
      '<td data-l="Contract + COs" class="nw">' + money((+j.ContractValue || 0) + co) + "</td>" +
      '<td data-l="Open RFIs">' + D.rfis.filter(function (r) { return r.JobNo === j.JobNo && r.Status === "Open"; }).length + "</td>" +
      '<td data-l="Pending changes" class="nw">' + money(sum(pend.filter(function (c) { return c.JobNo === j.JobNo; }), function (c) { return c.OwnerAmount || c.EstCost; })) + "</td>" +
      '<td data-l="Open punch">' + D.punch.filter(function (p) { return p.JobNo === j.JobNo && p.Status !== "Closed"; }).length + "</td>" +
      '<td data-l="Last daily" class="nw ' + (lastDr && days(lastDr, T0) > 2 ? "neg" : "") + '">' + (lastDr ? fd(lastDr) : "none") + "</td>" +
      '<td data-l="Finish" class="nw">' + fd(j.FinishDate) + "</td></tr>";
  }).join("");
  var hrs = sum(jobs, function (j) { return hours(j.JobNo); });
  E("gc-act").innerHTML = "";
  E("gc-body").innerHTML = kpi([
    { v: money(contract + sum(appr, function (c) { return c.OwnerAmount; })), l: "Contract value incl. approved COs" },
    { v: money(sum(pend, function (c) { return c.OwnerAmount || c.EstCost; })), l: pend.length + " pending changes", go: "changes", c: pend.length ? "amber" : "" },
    { v: openR.length, l: "open RFIs · " + lateR.length + " past due", go: "rfis", c: lateR.length ? "red" : "" },
    { v: coi.length, l: "subs with COI issues", go: "compliance", c: coi.length ? "red" : "" },
    { v: num(hrs), l: "Bassett labor hours to date", go: "" }]) +
    '<h2 class="h2">Jobs</h2><div class="scroll"><table class="t stack dash"><thead><tr><th>Job</th><th style="min-width:180px">Progress (bar = actual, tick = planned today)</th><th>Contract + COs</th><th>Open RFIs</th><th>Pending changes</th><th>Open punch</th><th>Last daily</th><th>Finish</th></tr></thead><tbody>' + rowsH + "</tbody></table></div>" +
    '<div class="two"><div><h2 class="h2">Past-due RFIs</h2>' + (lateR.length ? '<ul class="lst">' + lateR.map(function (r) { return "<li><b>" + esc(r.JobNo) + " RFI " + r.RFINo + "</b> " + esc(r.Subject) + ' <span class="neg nw">' + days(r.DueBack, T0) + " days late · " + esc(r.BallInCourt) + "</span></li>"; }).join("") + "</ul>" : '<p class="mut">None.</p>') + "</div>" +
    '<div><h2 class="h2">Open OAC action items</h2><ul class="lst">' + D.meetings.filter(inJob).flatMap(function (mt) { return rows(mt.ActionItems).filter(function (a) { return a.Status !== "Done"; }).map(function (a) { return "<li><b>" + esc(mt.JobNo) + "</b> " + esc(a.Item) + ' <span class="mut nw">' + esc(a.Owner) + " · due " + fd(a.Due) + "</span></li>"; }); }).join("") + "</ul></div></div>";
  wireGo();
};

VIEWS.compliance = async function () {
  await Promise.all(["subs", "fleet", "employees", "gcdaily", "jobs", "jobsubs", "subcois"].map(store.load));
  function certLink(c) { var f = c && rows(c.Certificate)[0]; return f ? ' <a class="coiview" href="' + esc(f.url) + '" target="_blank" rel="noopener">&#128196; View certificate</a>' : ""; }
  var D = S.data, out = [];
  function sec(title, items, empty) { return '<section class="cs"><h2 class="h2">' + esc(title) + ' <span class="chip ' + (items.length ? "red" : "green") + '">' + (items.length || "OK") + "</span></h2>" + (items.length ? '<div class="scroll"><table class="t stack"><tbody>' + items.join("") + "</tbody></table></div>" : '<p class="mut">' + empty + "</p>") + "</section>"; }
  function line(a, b, d) { var e = expiry(d); return '<tr><td data-l="">' + a + '</td><td data-l="" class="mut">' + esc(b) + '</td><td data-l=""><span class="chip ' + e.c + '">' + esc(e.t) + "</span></td></tr>"; }
  var ins = coiProblems(S.job).map(function (p) { return p.d ? line("<b>" + esc(p.r.Company) + "</b> · " + esc(p.r.JobNo) + certLink(p.c), p.what, p.d) : '<tr><td data-l=""><b>' + esc(p.r.Company) + "</b> · " + esc(p.r.JobNo) + '</td><td class="mut" data-l="">COI</td><td data-l=""><span class="chip red">None on file for this job</span></td></tr>'; }); D.subs.forEach(function (s) { if (s.W9OnFile === "No") ins.push('<tr><td data-l=""><b>' + esc(s.Company) + '</b></td><td class="mut" data-l="">W-9</td><td data-l=""><span class="chip red">Missing</span></td></tr>'); });
  var fl = []; D.fleet.filter(function (f) { return f.Status !== "Sold"; }).forEach(function (f) { [["RegExpires", "Registration"], ["InsExpires", "Insurance card"], ["InspectionDue", "Annual inspection"]].forEach(function (p) { if (f[p[0]] && days(T0, f[p[0]]) <= 30) fl.push(line("<b>" + esc(f.UnitNo) + "</b> " + esc(f.Description), p[1], f[p[0]])); }); if (f.NextServiceAt && f.Meter && f.NextServiceAt - f.Meter <= 0) fl.push('<tr><td data-l=""><b>' + esc(f.UnitNo) + "</b> " + esc(f.Description) + '</td><td class="mut" data-l="">Service</td><td data-l=""><span class="chip red">Overdue at ' + num(f.Meter) + "</span></td></tr>"); });
  var em = []; D.employees.filter(function (e) { return e.Active !== "No"; }).forEach(function (e) { [["FirstAidExpires", "First aid / CPR"], ["DLExpires", "Driver's license"]].forEach(function (p) { if (e[p[0]] && days(T0, e[p[0]]) <= 30) em.push(line("<b>" + esc(e.EmployeeName) + "</b>", p[1], e[p[0]])); }); });
  var miss = [], tb = [];
  var noStart = D.jobs.filter(function (j) { return j.JobNo && j.Active !== "No" && j.Archive !== "Yes" && (!S.job || j.JobNo === S.job) && !j.StartDate; });
  if (noStart.length) { var ns = '<tr><td data-l="" colspan="2"><b>' + noStart.length + (noStart.length === 1 ? " active job has" : " active jobs have") + " no start date, so " + (noStart.length === 1 ? "it isn't" : "they aren't") + ' checked</b><div class="mut sm">' + noStart.map(function (j) { return esc(j.JobNo + " " + (j.JobName || "")); }).join(" · ") + '</div><div class="mut sm">Add a start date to each job that needs daily reports (Jobs page). Jobs that don\'t need them can be left blank or marked inactive.</div></td><td data-l=""><span class="chip amber">Not checked</span></td></tr>'; miss.push(ns); tb.push(ns); }
  D.jobs.filter(function (j) { return j.Active !== "No" && j.Archive !== "Yes" && (!S.job || j.JobNo === S.job) && j.StartDate && days(j.StartDate, T0) > 0; }).forEach(function (j) {
    var have = {}, talk = 0; D.gcdaily.filter(function (d) { return d.JobNo === j.JobNo; }).forEach(function (d) { have[String(d.ReportDate).slice(0, 10)] = 1; if (d.ToolboxTopic && days(d.ReportDate, T0) <= 7) talk++; });
    for (var i = 1; i <= 10; i++) { var dt = addDays(T0, -i), wd = pd(dt).getDay(); if (wd && wd < 6 && !have[dt]) miss.push('<tr><td data-l=""><b>' + esc(j.JobNo) + "</b> " + esc(j.JobName) + '</td><td class="mut" data-l="">' + esc(j.SuperName || "") + '</td><td data-l=""><span class="chip red">No report ' + fd(dt) + "</span></td></tr>"); }
    if (!talk) tb.push('<tr><td data-l=""><b>' + esc(j.JobNo) + "</b> " + esc(j.JobName) + '</td><td class="mut" data-l="">' + esc(j.SuperName || "") + '</td><td data-l=""><span class="chip red">No toolbox talk in 7 days</span></td></tr>');
  });
  var cp = D.jobs.filter(function (j) { return j.Active !== "No" && j.CertifiedPayroll === "Yes"; });
  E("gc-act").innerHTML = '<span class="mut">As of ' + fd(T0) + "</span>";
  var onFile = (D.subcois || []).filter(function (c) { return activeJob(c.JobNo) && (!S.job || c.JobNo === S.job); }).sort(function (a, b) { return (a.JobNo + a.Company + (a.Coverage || "")).localeCompare(b.JobNo + b.Company + (b.Coverage || "")); });
  var coiSec = '<section class="cs"><h2 class="h2">COIs on file <span class="chip grey">' + onFile.length + '</span> <button class="lnk" id="cmp-subs" style="font-size:13px;font-weight:600">Add or manage COIs &rarr;</button></h2>' +
    (onFile.length ? '<div class="scroll"><table class="t stack"><tbody>' + onFile.map(function (c) { var e = expiry(c.Expires); return '<tr><td data-l=""><b>' + esc(c.Company) + "</b> · " + esc(c.JobNo) + '</td><td data-l="" class="mut">' + esc(c.Coverage || "COI") + (c.Carrier ? " · " + esc(c.Carrier) : "") + '</td><td data-l=""><span class="chip ' + e.c + '">' + (c.Expires ? "Expires " + fd(c.Expires) : "No date") + "</span></td><td data-l=\"\">" + (certLink(c) || '<span class="mut sm">No copy attached</span>') + "</td></tr>"; }).join("") + "</tbody></table></div>" : '<p class="mut">No COIs entered' + (S.job ? " for this job" : "") + " yet.</p>") + "</section>";
  E("gc-body").innerHTML = sec("Subcontractor insurance & paperwork (30-day window)", ins, "Every approved sub is covered for the next 30 days.") + coiSec +
    sec("Fleet renewals & service", fl, "No registrations, insurance cards or inspections due in 30 days.") +
    sec("Employee certifications", em, "Nothing expiring.") +
    sec("Missing daily reports (last 10 workdays)", miss, "Every active job has a daily report for each workday.") +
    sec("Toolbox talks", tb, "Every active job held a toolbox talk this week.") +
    '<section class="cs"><h2 class="h2">Certified payroll jobs</h2><p>' + (cp.length ? cp.map(function (j) { return "<b>" + esc(j.JobNo) + "</b> " + esc(j.JobName); }).join(" · ") + '<br><span class="mut">Weekly WH-347 due from Bassett and every sub on these jobs.</span>' : '<span class="mut">None.</span>') + "</p></section>";
  if (E("cmp-subs")) E("cmp-subs").onclick = function () { go("subs"); };
};

VIEWS.schedule = async function (m) {
  if (!S.demo) await store.load("timecards").catch(function () { S.data.timecards = []; });
  var acts = scoped("schedule", S.data.schedule || []);
  var jobs = Array.from(new Set(acts.map(function (a) { return a.JobNo; })));
  E("gc-act").innerHTML = addBtn(m, "+ Activity"); wireAdd(m);
  var pend = acts.filter(function (a) { return a.PendingPct !== "" && a.PendingPct != null; });
  var html = "";
  if (pend.length && S.role !== "sub") html += '<div class="note"><b>' + pend.length + " update(s) from subs waiting for approval</b>" + pend.map(function (a) { return '<div class="pr"><span>' + esc(a.JobNo) + " · " + esc(a.Activity) + " · " + esc(a.Sub) + ": " + (+a.Pct) + "% → <b>" + (+a.PendingPct) + '%</b></span><span><button class="btn sm" data-ok="' + esc(a.id) + '">Approve</button> <button class="btn ghost sm" data-no="' + esc(a.id) + '">Reject</button></span></div>'; }).join("") + "</div>";
  if (S.role === "sub") html += '<p class="note">Update your % complete on any line below. Your super approves it before it counts.</p>';
  jobs.forEach(function (jn) {
    var a = acts.filter(function (x) { return x.JobNo === jn; }).sort(by("Start"));
    var lo = a.map(function (x) { return x.Start; }).sort()[0], hi = a.map(function (x) { return x.Finish; }).sort().pop(), span = Math.max(1, days(lo, hi));
    var X = function (d) { return (Math.max(0, Math.min(span, days(lo, d))) / span * 100).toFixed(2) + "%"; };
    var months = []; for (var d = pd(lo); d <= pd(hi); d.setMonth(d.getMonth() + 1, 1)) months.push(iso(d)); months = months.filter(function (mo, i) { return i > 0 || days(lo, months[1] || hi) > span * 0.05; });
    var pc = weighted(a), pl = planned(a);
    html += '<section class="gantt"><div class="gh2"><h2 class="h2">' + esc(jn) + " " + esc(jobName(jn)) + '</h2><div class="gp"><b>' + pc.toFixed(0) + '%</b> complete <span class="' + (pc - pl < -5 ? "neg" : "mut") + '">planned ' + pl.toFixed(0) + '% today</span><span class="mut"> · weighted by value</span></div></div>' +
      '<div class="gg"><div class="gr gmon"><div></div><div class="gt">' + months.map(function (mo) { return '<span style="left:' + X(mo) + '">' + pd(mo).toLocaleString("en-US", { month: "short" }) + "</span>"; }).join("") + '<i class="today" style="left:' + X(T0) + '"></i></div></div>' +
      a.map(function (x) {
        var hrs = x.SelfPerform === "Yes" && x.BudgetHours ? '<span class="mut sm"> · ' + num(hours(jn)) + " / " + num(x.BudgetHours) + " hrs</span>" : "";
        var late = +x.Pct < 100 && days(x.Finish, T0) > 0;
        return '<div class="gr" data-id="' + esc(x.id) + '"><div class="gl"><b>' + esc(x.Activity) + "</b><span class=\"mut sm\">" + esc(x.SelfPerform === "Yes" ? "Bassett" : x.Sub || x.Trade || "") + "</span>" + hrs + '</div><div class="gt"><i class="today" style="left:' + X(T0) + '"></i><div class="gbar' + (late ? " late" : "") + '" style="left:' + X(x.Start) + ";width:calc(" + X(x.Finish) + " - " + X(x.Start) + ')"><i style="width:' + Math.min(100, +x.Pct || 0) + '%"></i></div><span class="gpct' + (parseFloat(X(x.Finish)) > 88 ? " end" : "") + '" style="left:' + X(x.Finish) + '">' + (+x.Pct || 0) + "%" + (x.PendingPct !== "" && x.PendingPct != null ? " → " + x.PendingPct + "%?" : "") + "</span></div></div>";
      }).join("") + "</div></section>";
  });
  E("gc-body").innerHTML = html || '<p class="mut">No activities yet.</p>';
  ROOT.querySelectorAll(".gr[data-id]").forEach(function (r) { r.onclick = function () { go("schedule", "form", acts.find(function (a) { return a.id === r.getAttribute("data-id"); })); }; });
  ROOT.querySelectorAll("[data-ok],[data-no]").forEach(function (b) { b.onclick = async function (e) { e.stopPropagation(); var id = b.getAttribute("data-ok") || b.getAttribute("data-no"), a = acts.find(function (x) { return x.id === id; }); if (b.hasAttribute("data-ok")) a.Pct = +a.PendingPct; a.PendingPct = ""; await store.save("schedule", a); render(); }; });
};

VIEWS.punch = function (m) {
  var all = scoped("punch", S.data.punch || []);
  var c = function (s) { return all.filter(function (p) { return p.Status === s; }).length; };
  var top = kpi([{ v: c("Open"), l: "Open", c: "red" }, { v: c("Ready for review"), l: "Ready for review", c: "amber" }, { v: c("Closed"), l: "Closed" }]) +
    (S.role === "sub" ? '<p class="note">Signed in as <b>' + esc(S.me.company) + "</b>. You only see items assigned to or shared with you. Open one, add a photo and note, and mark it ready.</p>" : "");
  listView(m, { top: top });
  if (S.role !== "sub") {
    E("gc-act").insertAdjacentHTML("beforeend", ' <label class="btn ghost" style="cursor:pointer" title="Excel, CSV or PDF punch list">&#128229; Import list<input type="file" id="pi-file" accept=".xlsx,.xls,.csv,.pdf,application/pdf,text/csv" hidden></label>');
    E("pi-file").onchange = function () { if (this.files[0]) piStart(m, this.files[0]); };
  }
};
/* ---------- Punch list import: Excel / CSV / PDF -> preview -> create items ---------- */
var CDN = "https://cdnjs.cloudflare.com/ajax/libs/";
function loadLib(test, src) {
  return test() ? Promise.resolve() : new Promise(function (ok, no) {
    var sc = document.createElement("script"); sc.src = src; sc.onload = ok;
    sc.onerror = function () { no(new Error("The file reader did not load. Check the connection and try again.")); }; document.head.appendChild(sc);
  });
}
var PI_COLS = [
  ["ItemNo", /^(item|no\.?|num|number|#|item ?(#|no\.?|num|number)|position|ref\.?|id|markup ?#)$/i],
  ["Title", /^(title|subject|item name)$/i],
  ["Description", /description|comment|deficien|issue|punch ?item|contents|^notes?$|remarks?|^work ?required/i],
  ["Location", /location|room|area|space|level|floor|grid|page ?label|sheet|^page$/i],
  ["Trade", /trade|discipline|division|csi/i],
  ["AssignedSub", /assign|responsib|contractor|company|^subcontractor|^sub$|ball ?in ?court/i],
  ["Due", /due|required ?by|target ?date/i]
];
function piMapHeader(hdr) {
  var map = {}, used = {};
  PI_COLS.forEach(function (pc) {
    hdr.forEach(function (h, i) { h = String(h == null ? "" : h).trim(); if (h && map[pc[0]] == null && !used[i] && pc[1].test(h)) { map[pc[0]] = i; used[i] = 1; } });
  });
  return map;
}
function piClean(s) { return String(s == null ? "" : s).replace(/\s+/g, " ").trim(); }
function piDate(v) {
  if (!v) return ""; if (v instanceof Date && !isNaN(v)) return iso(v);
  var s = String(v).trim(); if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  var m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/); if (m) { var y = +m[3]; if (y < 100) y += 2000; return y + "-" + ("0" + m[1]).slice(-2) + "-" + ("0" + m[2]).slice(-2); }
  var d = new Date(s); return isNaN(d) ? "" : iso(d);
}
function piTrade(v) { v = piClean(v).toLowerCase(); if (!v) return ""; var t = TRADES.find(function (x) { return x.toLowerCase() === v; }) || TRADES.find(function (x) { var a = x.toLowerCase(); return a.indexOf(v) >= 0 || v.indexOf(a.split(/[ &]/)[0]) >= 0; }); return t || ""; }
function piNorm(s) { return String(s || "").toLowerCase().replace(/&/g, " and ").replace(/[^a-z0-9 ]/g, " ").replace(/\b(inc|llc|co|corp|company|ltd|the|of)\b/g, " ").replace(/\s+/g, " ").trim(); }
function piSub(v) {
  var n = piNorm(v); if (!n) return "";
  var subs = (S.data.subs || []).map(function (s) { return s.Company; }).filter(Boolean);
  return subs.find(function (c) { return piNorm(c) === n; }) || subs.find(function (c) { var x = piNorm(c); return x && (x.indexOf(n) >= 0 || n.indexOf(x) >= 0); }) || "";
}
/* Rows (arrays of cells) from a spreadsheet or a PDF table -> items */
function piFromRows(rows) {
  var best = -1, bestScore = 0, map = null;
  for (var r = 0; r < Math.min(rows.length, 25); r++) {
    var mp = piMapHeader(rows[r]), sc = Object.keys(mp).length + ((mp.Description != null || mp.Title != null) ? 2 : -9);
    if (sc > bestScore) { bestScore = sc; best = r; map = mp; }
  }
  if (best < 0 || bestScore < 3) return null;
  var out = [];
  rows.slice(best + 1).forEach(function (row) {
    var g = function (k) { return map[k] == null ? "" : piClean(row[map[k]]); };
    var t = g("Title"), d = g("Description"), desc = t && d && t !== d ? t + " — " + d : (d || t);
    if (!desc) return;
    out.push({ ItemNo: g("ItemNo").replace(/^#/, ""), Location: g("Location"), Description: desc, Trade: piTrade(g("Trade")), SubText: g("AssignedSub"), Due: piDate(map.Due == null ? "" : row[map.Due]) });
  });
  return { items: out, how: "Matched columns: " + Object.keys(map).map(function (k) { return k === "AssignedSub" ? "Assigned to" : k === "ItemNo" ? "Item #" : k; }).join(", ") };
}
async function piExcel(buf) {
  await loadLib(function () { return window.XLSX; }, CDN + "xlsx/0.18.5/xlsx.full.min.js");
  var wb = XLSX.read(buf, { type: "array", cellDates: true }), best = null;
  wb.SheetNames.forEach(function (n) {
    var rows = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: "" }).filter(function (r) { return r.some(function (c) { return String(c).trim(); }); });
    var res = piFromRows(rows); if (res && (!best || res.items.length > best.items.length)) { best = res; best.how += " (sheet “" + n + "”)"; }
  });
  if (!best) throw new Error("Couldn't find a header row with a Description, Comments or Title column. Add one, or type the items with + New.");
  return best;
}
var PI_LOC = /^(room|rm\.?|level|lvl|floor|flr|area|corridor|hall|stair|roof|unit|bldg|building|mech(anical)?|elec(trical)?|restroom|toilet|office|lobby|exterior|interior|site|kitchen|break ?room|storage|janitor|vestibule|entry|garage|basement|attic|penthouse|suite|space)\b/i;
async function piPdf(buf) {
  await loadLib(function () { return window.pdfjsLib; }, CDN + "pdf.js/3.11.174/pdf.min.js");
  pdfjsLib.GlobalWorkerOptions.workerSrc = CDN + "pdf.js/3.11.174/pdf.worker.min.js";
  var doc = await pdfjsLib.getDocument({ data: buf }).promise, labels = null;
  try { labels = await doc.getPageLabels(); } catch (e) {}
  var pages = [], notes = [];
  for (var p = 1; p <= doc.numPages; p++) {
    var page = await doc.getPage(p), tc = await page.getTextContent(), byY = [];
    tc.items.forEach(function (it) {
      if (!it.str || !it.str.trim()) return; var y = it.transform[5], x = it.transform[4];
      var L = byY.find(function (l) { return Math.abs(l.y - y) < 3; }); if (!L) { L = { y: y, parts: [] }; byY.push(L); } L.parts.push({ x: x, w: it.width || 0, s: it.str });
    });
    byY.sort(function (a, b) { return b.y - a.y; });
    pages.push(byY.map(function (l) { l.parts.sort(function (a, b) { return a.x - b.x; }); var s = "", end = null; l.parts.forEach(function (q) { s += (end == null ? "" : (q.x - end > 14 ? "\t" : (q.x - end > 1.5 ? " " : ""))) + q.s; end = q.x + q.w; }); return s.replace(/ +/g, " ").trim(); }));
    /* Bluebeam / Acrobat markups: each comment with text becomes an item, located by sheet */
    (await page.getAnnotations()).forEach(function (a) {
      if (/^(Link|Widget|Popup)$/.test(a.subtype)) return;
      var c = piClean((a.contentsObj && a.contentsObj.str) || a.contents || ""); if (!c) return;
      notes.push({ ItemNo: "", Location: (labels && labels[p - 1]) || ("Page " + p), Description: c, Trade: "", SubText: "", Due: "" });
    });
  }
  if (notes.length >= 2) return { items: notes, how: "Read " + notes.length + " markup comments from the drawing set (location = sheet)" };
  /* Table-style PDF (Procore / Bluebeam summary / spreadsheet printed to PDF) */
  var all = [].concat.apply([], pages);
  var tab = piFromRows(all.map(function (l) { return l.split("\t"); }));
  if (tab && tab.items.length >= 2) { tab.how = "Read as a table. " + tab.how; return tab; }
  /* Typed list: numbered items, section headings as locations */
  var count = {}; pages.forEach(function (pg) { var seen = {}; pg.forEach(function (l) { if (!seen[l]) { seen[l] = 1; count[l] = (count[l] || 0) + 1; } }); });
  var rep = function (l) { return pages.length > 2 && count[l] >= Math.ceil(pages.length * 0.6); };
  var items = [], cur = null, loc = "";
  all.forEach(function (raw) {
    var l = raw.replace(/\t/g, " ").trim();
    if (!l || rep(raw) || /^page \d+( of \d+)?$/i.test(l) || /^\d+$/.test(l)) return;
    var m = l.match(/^(?:item\s*)?#?\s*(\d{1,4}(?:\.\d{1,3})?)[.):\-]?\s+(.*\S)$/i);
    if (m && !/^\d{1,4}\s*(x|\/|'|"|ft|in)\b/i.test(l.slice(m[1].length).trim())) { cur = { ItemNo: m[1], Location: loc, Description: m[2], Trade: "", SubText: "", Due: "" }; items.push(cur); return; }
    if (l.length <= 60 && (/:$/.test(l) || (/[A-Z]/.test(l) && l === l.toUpperCase() && l.length > 3) || PI_LOC.test(l)) && !/[.;,]$/.test(l)) { loc = l.replace(/:$/, "").trim(); cur = null; return; }
    if (cur) cur.Description += " " + l;
  });
  items.forEach(function (it) {
    it.Description = piClean(it.Description);
    if (!it.Location) { var mm = it.Description.match(/^([^\-–:]{2,32})\s*[\-–:]\s+(.{4,})$/); if (mm && (PI_LOC.test(mm[1]) || /\d/.test(mm[1]))) { it.Location = mm[1].trim(); it.Description = mm[2].trim(); } }
    var t = TRADES.find(function (x) { return new RegExp("\\b" + x.split(/[ &]/)[0].replace(/ing$/, ""), "i").test(it.Description); }); if (t) it.Trade = t;
  });
  if (!items.length) throw new Error("Couldn't find numbered items or markups in this PDF. If it's a scan (a picture of paper), type the items with + New, or ask for the list in Excel.");
  return { items: items, how: "Read " + items.length + " numbered items" + (items.some(function (i) { return i.Location; }) ? "; headings used as locations" : "") + ". Check the wording below." };
}
function piStart(m, file) {
  E("gc-body").innerHTML = '<div class="card"><p class="mut">Reading ' + esc(file.name) + "…</p></div>";
  file.arrayBuffer().then(function (buf) { return /\.pdf$/i.test(file.name) || file.type === "application/pdf" ? piPdf(buf) : piExcel(buf); })
    .then(function (res) {
      res.items.forEach(function (it) { it.AssignedSub = piSub(it.SubText); it.on = true; it.files = []; });
      piPreview(m, file.name, res);
    })
    .catch(function (e) { E("gc-body").innerHTML = '<div class="card"><p class="err"><b>Couldn\'t import ' + esc(file.name) + ":</b> " + esc(e.message) + '</p><button class="btn ghost" id="pi-x">Back to punch list</button></div>'; E("pi-x").onclick = function () { render(); }; });
}
function piPreview(m, name, res) {
  var it = res.items, jobs = (S.data.jobs || []).filter(function (j) { return j.Active !== "No"; }).sort(by("JobNo"));
  var subs = (S.data.subs || []).map(function (s) { return s.Company; }).filter(Boolean).sort();
  var subSel = function (v, attr) { return "<select " + attr + '><option value="">' + (attr.indexOf("pi-all") >= 0 ? "Assign all to…" : "—") + "</option>" + subs.map(function (c) { return "<option" + (c === v ? " selected" : "") + ">" + esc(c) + "</option>"; }).join("") + "</select>"; };
  var tradeSel = function (v, i) { return '<select data-i="' + i + '" data-k="Trade"><option value="">—</option>' + TRADES.map(function (t) { return "<option" + (t === v ? " selected" : "") + ">" + esc(t) + "</option>"; }).join("") + "</select>"; };
  E("gc-act").innerHTML = "";
  E("gc-body").innerHTML = '<div class="card"><h2 class="h2" style="margin-top:0">Import punch list: ' + esc(name) + "</h2>" +
    '<p class="mut">' + it.length + " item(s) found. " + esc(res.how) + " Nothing is saved until you click Create. Uncheck anything you don't want, fix the wording, pick who each goes to, and add photos if you have them.</p>" +
    '<div class="flt"><select id="pi-job"><option value="">Job…</option>' + jobs.map(function (j) { return '<option value="' + esc(j.JobNo) + '"' + (j.JobNo === S.job ? " selected" : "") + ">" + esc(j.JobNo + " " + j.JobName) + "</option>"; }).join("") + "</select>" +
    subSel("", 'id="pi-all"') + '<span class="mut" style="align-self:center">Due for all</span><input type="date" id="pi-due" style="flex:0 0 170px"></div>' +
    '<div class="scroll"><table class="t pi"><thead><tr><th><input type="checkbox" id="pi-ck" checked aria-label="Select all"></th><th>Item #</th><th>Location</th><th style="min-width:260px">Description</th><th>Trade</th><th>Assigned to</th><th>Due</th><th>Photos</th></tr></thead><tbody>' +
    it.map(function (r, i) {
      return '<tr><td><input type="checkbox" data-on="' + i + '" checked></td>' +
        '<td><input data-i="' + i + '" data-k="ItemNo" value="' + esc(r.ItemNo) + '" style="width:64px"></td>' +
        '<td><input data-i="' + i + '" data-k="Location" placeholder="Location" value="' + esc(r.Location) + '" style="min-width:120px"></td>' +
        '<td data-l="Description"><textarea data-i="' + i + '" data-k="Description" rows="2" style="width:100%">' + esc(r.Description) + "</textarea>" + (r.SubText && !r.AssignedSub ? '<div class="mut" style="font-size:12px">File says: ' + esc(r.SubText) + " (not in the sub directory)</div>" : "") + "</td>" +
        "<td data-l=\"Trade\">" + tradeSel(r.Trade, i) + "</td><td data-l=\"Assigned to\">" + subSel(r.AssignedSub, 'data-i="' + i + '" data-k="AssignedSub"') + "</td>" +
        '<td data-l="Due"><input type="date" data-i="' + i + '" data-k="Due" value="' + esc(r.Due) + '"></td>' +
        '<td data-l="Photos" style="white-space:nowrap"><label class="btn ghost sm" style="cursor:pointer">&#128247; Add<input type="file" accept="image/*" multiple hidden data-ph="' + i + '"></label> <span class="mut" data-phn="' + i + '"></span></td></tr>';
    }).join("") + "</tbody></table></div>" +
    '<p style="margin-top:12px"><button class="btn" id="pi-go">Create ' + it.length + ' punch items</button> <button class="btn ghost" id="pi-x">Cancel</button> <span id="pi-msg" class="mut"></span></p></div>';
  var cnt = function () { var n = it.filter(function (r) { return r.on; }).length; E("pi-go").textContent = "Create " + n + " punch item" + (n === 1 ? "" : "s"); };
  ROOT.querySelectorAll("[data-k]").forEach(function (el) { el.oninput = el.onchange = function () { it[+el.getAttribute("data-i")][el.getAttribute("data-k")] = el.value; }; });
  ROOT.querySelectorAll("[data-on]").forEach(function (el) { el.onchange = function () { it[+el.getAttribute("data-on")].on = el.checked; cnt(); }; });
  E("pi-ck").onchange = function () { var v = this.checked; it.forEach(function (r) { r.on = v; }); ROOT.querySelectorAll("[data-on]").forEach(function (el) { el.checked = v; }); cnt(); };
  E("pi-all").onchange = function () { var v = this.value; if (!v) return; it.forEach(function (r) { r.AssignedSub = v; }); ROOT.querySelectorAll('[data-k="AssignedSub"]').forEach(function (el) { el.value = v; }); };
  E("pi-due").onchange = function () { var v = this.value; it.forEach(function (r) { r.Due = v; }); ROOT.querySelectorAll('[data-k="Due"]').forEach(function (el) { el.value = v; }); };
  ROOT.querySelectorAll("[data-ph]").forEach(function (el) { el.onchange = function () { var i = +el.getAttribute("data-ph"); it[i].files = it[i].files.concat([].slice.call(el.files)); ROOT.querySelector('[data-phn="' + i + '"]').textContent = it[i].files.length + " photo" + (it[i].files.length === 1 ? "" : "s"); }; });
  E("pi-x").onclick = function () { render(); };
  E("pi-go").onclick = async function () {
    var job = E("pi-job").value, msg = E("pi-msg"), go = it.filter(function (r) { return r.on && piClean(r.Description); });
    if (!job) { msg.className = "err"; msg.textContent = "Pick the job first."; return; }
    if (!go.length) { msg.className = "err"; msg.textContent = "Nothing checked."; return; }
    var have = (S.data.punch || []).filter(function (p) { return p.JobNo === job; }), next = have.reduce(function (mx, p) { return Math.max(mx, parseInt(p.ItemNo, 10) || 0); }, 0);
    var taken = {}; have.forEach(function (p) { taken[String(p.ItemNo)] = 1; });
    var clash = go.some(function (r) { return r.ItemNo && taken[String(r.ItemNo)]; });
    if (clash) go.forEach(function (r) { if (r.ItemNo) { r.Description = "[List #" + r.ItemNo + "] " + piClean(r.Description); r.ItemNo = ""; } });
    this.disabled = true; E("pi-x").disabled = true; msg.className = "mut"; var done = 0;
    try {
      for (var k = 0; k < go.length; k++) {
        var r = go[k], photos = [];
        msg.textContent = "Saving " + (k + 1) + " of " + go.length + "…";
        for (var f = 0; f < r.files.length; f++) photos.push(await store.upload("punch", r.files[f]));
        await store.save("punch", { JobNo: job, ItemNo: r.ItemNo && !isNaN(+r.ItemNo) ? r.ItemNo : String(++next), Location: piClean(r.Location), Description: piClean(r.Description), Trade: r.Trade || "", AssignedSub: r.AssignedSub || "", Due: r.Due || "", Status: "Open", SuperApproval: "Yes", Photos: photos });
        done++;
      }
      S.job = job; render();
      setTimeout(function () { var b = E("gc-body"); if (b) b.insertAdjacentHTML("afterbegin", '<p class="note"><b>' + done + " punch item(s) created.</b>" + (clash ? " Their numbers were already used on this job, so they were numbered after your last item (the list's own number is kept at the start of each description)." : "") + " Items assigned to a sub show up on their page within a few minutes. Open any item to add more photos.</p>"); }, 600);
    } catch (e) { msg.className = "err"; msg.textContent = "Stopped after " + done + " of " + go.length + ": " + e.message + " (the " + done + " already saved are on the list)."; this.disabled = false; E("pi-x").disabled = false; }
  };
}

VIEWS.punchDetail = function (m, r) {
  var canClose = ["owner", "admin", "pm", "super"].indexOf(S.role) >= 0;
  E("gc-act").innerHTML = '<button class="btn ghost" id="gc-back">← Back</button>' + (S.role !== "sub" ? ' <button class="btn ghost" id="gc-edit">Edit</button>' : "");
  E("gc-back").onclick = function () { go("punch"); };
  if (E("gc-edit")) E("gc-edit").onclick = function () { go("punch", "form", r); };
  E("gc-body").innerHTML = '<div class="card"><div class="ptop"><h2 class="h2">#' + esc(r.ItemNo) + " · " + esc(r.Location) + "</h2>" + show(m, "Status", r.Status) + "</div><p>" + esc(r.Description) + '</p><dl class="dl"><dt>Job</dt><dd>' + esc(r.JobNo + " " + jobName(r.JobNo)) + "</dd><dt>Assigned to</dt><dd>" + esc(r.AssignedSub) + "</dd>" + (r.SharedWith ? "<dt>Also shared with</dt><dd>" + esc(r.SharedWith) + "</dd>" : "") + "<dt>Due</dt><dd>" + fd(r.Due) + "</dd>" + (r.ClosedBy ? "<dt>Closed</dt><dd>" + esc(r.ClosedBy) + " " + fd(r.ClosedOn) + "</dd>" : "") + "</dl>" +
    '<div class="ph">' + rows(r.Photos).map(function (p) { return '<a href="' + esc(p.url) + '" target="_blank" rel="noopener"><img src="' + esc(p.url) + '" alt=""></a>'; }).join("") + "</div>" +
    (r.Status !== "Closed" ? '<label class="wide"><span>Notes from the sub</span><textarea id="pn" rows="3">' + esc(r.SubNotes) + '</textarea></label><label class="up"><span>Add photo</span><input type="file" accept="image/*" id="pu"></label><div class="fa">' +
      (S.role === "sub" ? '<button class="btn" id="pr">' + (r.SuperApproval === "No" ? "Mark complete" : "Mark ready for review") + "</button>" : "") +
      (canClose ? '<button class="btn" id="pc">Close item</button> <button class="btn ghost" id="pj">Send back to sub</button>' : "") + '<span id="gc-msg" class="mut"></span></div>' : '<p class="mut">' + esc(r.SubNotes) + "</p>") + "</div>";
  async function save(st) { r.SubNotes = E("pn").value; if (st) r.Status = st; if (st === "Closed") { r.ClosedBy = S.me.name; r.ClosedOn = T0; } E("gc-msg").textContent = "Saving…"; await store.save("punch", r); go("punch", "detail", r); }
  if (E("pu")) E("pu").onchange = async function () { E("gc-msg").textContent = "Uploading…"; var p = await store.upload("punch", this.files[0]); r.Photos = rows(r.Photos).concat([p]); await save(); };
  if (E("pr")) E("pr").onclick = function () {
    if (!rows(r.Photos).length) { E("gc-msg").innerHTML = '<span class="err">Add a photo of the finished work first.</span>'; return; }
    save(r.SuperApproval === "No" ? "Closed" : "Ready for review");
  };
  if (E("pc")) E("pc").onclick = function () { save("Closed"); };
  if (E("pj")) E("pj").onclick = function () { save("Open"); };
};

VIEWS.changes = function (m) {
  var all = scoped("changes", S.data.changes || []);
  var st = ["Potential", "Priced", "Submitted to owner", "Owner approved"];
  var top = '<div class="pipe">' + st.map(function (s) { var a = all.filter(function (c) { return c.Stage === s; }); return '<div><span>' + esc(s) + "</span><b>" + money(sum(a, function (c) { return c.OwnerAmount || c.EstCost; })) + '</b><span class="mut">' + a.length + " item(s)</span></div>"; }).join("") + "</div>";
  var appr = all.filter(function (c) { return c.Stage === "Owner approved"; });
  top += '<p class="mut">Approved: owner COs ' + money(sum(appr, function (c) { return c.OwnerAmount; })) + " · sub COs " + money(sum(appr, function (c) { return c.SubAmount; })) + " · margin " + money(sum(appr, function (c) { return c.OwnerAmount - (c.SubAmount || 0); })) + "</p>";
  listView(m, { top: top });
};

VIEWS.meetings = function (m) {
  var all = scoped("meetings", S.data.meetings || []);
  var open = all.flatMap(function (mt) { return rows(mt.ActionItems).filter(function (a) { return a.Status !== "Done"; }).map(function (a) { return { a: a, mt: mt }; }); });
  listView(m, { bottom: '<h2 class="h2">Open action items</h2><div class="scroll"><table class="t stack"><thead><tr><th>Job</th><th>Item</th><th>Who</th><th>Due</th></tr></thead><tbody>' + open.map(function (o) { var late = days(o.a.Due, T0) > 0; return '<tr><td data-l="Job">' + esc(o.mt.JobNo) + '</td><td data-l="Item">' + esc(o.a.Item) + '</td><td data-l="Who">' + esc(o.a.Owner) + '</td><td data-l="Due" class="nw ' + (late ? "neg" : "") + '">' + fd(o.a.Due) + "</td></tr>"; }).join("") + "</tbody></table></div>" });
};

VIEWS.gcdaily = function (m) {
  listView(m);
  E("gc-act").insertAdjacentHTML("afterbegin", '<button class="btn ghost" id="gd-prt">&#128424; Print reports</button> ');
  E("gd-prt").onclick = function () {
    var box = E("gd-prtbox"); if (box) { box.remove(); return; }
    E("gc-body").insertAdjacentHTML("afterbegin", '<div class="card" id="gd-prtbox"><b>Print daily reports' + (S.job ? " for " + esc(S.job + " " + jobName(S.job)) : " (all jobs — pick a job at the top to print just one)") + '</b><div class="flt" style="margin-top:8px;flex-wrap:wrap;align-items:center"><label class="mut sm gdl">From <input type="date" id="gd-from" value="' + addDays(T0, -6) + '"></label><label class="mut sm gdl">To <input type="date" id="gd-to" value="' + T0 + '"></label><button class="btn" id="gd-go">Print / PDF</button><span class="mut sm" id="gd-msg"></span></div></div>');
    E("gd-go").onclick = function () {
      var f = E("gd-from").value, to = E("gd-to").value;
      var list = scoped("gcdaily", S.data.gcdaily || []).filter(function (x) { var d = String(x.ReportDate || "").slice(0, 10); return (!f || d >= f) && (!to || d <= to); }).sort(function (a, b) { return (String(a.ReportDate) + a.JobNo).localeCompare(String(b.ReportDate) + b.JobNo); });
      if (!list.length) { E("gd-msg").textContent = "No daily reports in those dates."; return; }
      printDaily(list[0], list, "Daily Reports " + (S.job ? String(S.job).replace(/\.$/, "") + " " : "") + f + " to " + to);
    };
  };
};
/* email-ready copy of the daily report (inline styles only; the flow mails it from reports@ and saves a PDF) */
function dailyEmailHtml(r) {
  var td = 'style="border:1px solid #ddd;padding:5px 8px;font-size:13px;vertical-align:top"', th = 'style="border:1px solid #ddd;padding:5px 8px;font-size:12px;background:#f3f4f6;text-align:left"';
  function tbl(title, data, cols) { data = rows(data).filter(function (x) { return cols.some(function (c) { return x[c[0]]; }); }); if (!data.length) return ""; return '<h3 style="font-size:15px;margin:16px 0 6px;color:#8f0f14">' + esc(title) + '</h3><table style="border-collapse:collapse;width:100%"><tr>' + cols.map(function (c) { return "<th " + th + ">" + esc(c[1]) + "</th>"; }).join("") + "</tr>" + data.map(function (x) { return "<tr>" + cols.map(function (c) { return "<td " + td + ">" + esc(x[c[0]]) + "</td>"; }).join("") + "</tr>"; }).join("") + "</table>"; }
  var subs = rows(r.SubsOnSite), sp = rows(r.SelfPerform), men = sum(subs, function (s) { return s.Headcount; }) + sp.length, hrs = sum(subs, function (s) { return s.Hours; }) + sum(sp, function (s) { return s.Hours; });
  var para = function (h, t) { return t ? '<h3 style="font-size:15px;margin:16px 0 6px;color:#8f0f14">' + h + '</h3><p style="font-size:14px;margin:0;white-space:pre-wrap">' + esc(t) + "</p>" : ""; };
  return '<div style="font-family:Arial,Helvetica,sans-serif;color:#111;max-width:760px">' +
    '<div style="border-bottom:3px solid #d7191f;padding-bottom:8px;margin-bottom:10px"><div style="font-size:20px;font-weight:bold">Daily Report · ' + esc(fd(r.ReportDate)) + '</div><div style="font-size:15px">' + esc(r.JobNo + " · " + jobName(r.JobNo)) + '</div><div style="font-size:13px;color:#555">Superintendent: ' + esc(r.Superintendent || "") + "</div></div>" +
    '<p style="font-size:14px"><b>' + men + "</b> workers · <b>" + num(hrs) + "</b> man-hours · <b>" + subs.length + "</b> subs · Weather: " + esc((r.Weather || "") + (r.TempHigh ? " " + r.TempHigh + "°/" + (r.TempLow || "") + "°" : "")) + (r.WeatherImpact && r.WeatherImpact !== "None" ? " (" + esc(r.WeatherImpact) + ")" : "") + "</p>" +
    para("Summary", r.WorkSummary) +
    tbl("Subcontractors on site", subs, [["Company", "Company"], ["Trade", "Trade"], ["Headcount", "Crew"], ["Hours", "Hours"], ["Work", "Work performed"]]) +
    tbl("Bassett crew", sp, [["Name", "Name"], ["Hours", "Hours"], ["Work", "Work performed"]]) +
    tbl("Visitors & inspections", r.Visitors, [["Name", "Name"], ["Company", "Company"], ["Purpose", "Purpose"], ["Result", "Result"]]) +
    tbl("Deliveries", r.Deliveries, [["Supplier", "Supplier"], ["Material", "Material"], ["Ticket", "Ticket"]]) +
    tbl("Equipment", r.Equipment, [["Unit", "Unit"], ["Owner", "Owned by"], ["Hours", "Hours"]]) +
    tbl("Delays", r.Delays, [["Description", "Description"], ["Responsible", "Responsible"], ["HoursLost", "Hours lost"]]) +
    tbl("Owner / architect directives", r.Directives, [["From", "From"], ["Description", "Description"], ["PotentialChange", "Potential change"]]) +
    para("Safety", "Toolbox talk: " + (r.ToolboxTopic || "none recorded") + "\nIncidents / near misses: " + (r.Incidents || "none")) +
    para("Notes", r.Notes) +
    (rows(r.Photos).length ? '<p style="font-size:13px">' + rows(r.Photos).length + ' photo(s) attached in the portal.</p>' : "") +
    '<p style="font-size:12px;color:#666;margin-top:18px">Bassett Construction Company · sent from the employee portal</p></div>';
}

/* ---------- edit history (shared with Admin Review's "Edit Log" list) ---------- */
var EDITLOG = "Edit Log";
function fieldChanges(m, before, after) {
  var out = [];
  (m.fields || []).forEach(function (f) { if (f.n === "ReportHTML" || f.n === "SubmittedByEmail") return;
    var show = function (v) { if (f.t === "R") return rows(v).map(function (x) { return Object.keys(x).filter(function (k) { return x[k] !== "" && x[k] != null; }).map(function (k) { return x[k]; }).join(" / "); }).join("; "); if (f.t === "P") { var n = rows(v).length; return n ? n + " photo" + (n === 1 ? "" : "s") : ""; } return v == null ? "" : String(v).slice(0, f.t === "D" ? 10 : undefined); };
    var a = show(before[f.n]), b = show(after[f.n]); if (a !== b) out.push({ field: f.n, label: f.l || f.n, from: a, to: b }); });
  return out;
}
async function logEdit(m, rec, changes) {
  var label = m.title, item = (rec.JobNo ? rec.JobNo + " " : "") + String(rec.ReportDate || rec[m.fields[0].n] || "").slice(0, 10);
  var entry = { Title: label + " #" + rec.id, ListName: m.key, ListLabel: label, ItemId: String(rec.id), ItemLabel: item, ChangedBy: S.me.name || "", ChangedByEmail: S.me.email || "", ChangedAt: new Date().toISOString(), Changes: JSON.stringify(changes) };
  if (S.demo) { (S.data.__editlog = S.data.__editlog || []).push(entry); return; }
  try { await gx("POST", "sites/" + APP.site + "/lists/" + encodeURIComponent(EDITLOG) + "/items", { fields: entry }); } catch (e) { /* the save itself worked; the log is best-effort */ }
}
async function editsFor(key, id) {
  if (S.demo) return (S.data.__editlog || []).filter(function (l) { return l.ListName === key && l.ItemId === String(id); });
  try { var out = [], url = "sites/" + APP.site + "/lists/" + encodeURIComponent(EDITLOG) + "/items?$expand=fields&$top=999";
    while (url) { var j = await gx("GET", url); (j.value || []).forEach(function (it) { out.push(it.fields); }); url = j["@odata.nextLink"] || null; }
    return out.filter(function (l) { return l.ListName === key && String(l.ItemId) === String(id); }).sort(function (a, b) { return String(a.ChangedAt).localeCompare(String(b.ChangedAt)); });
  } catch (e) { return []; }
}
function editsHtml(log) {
  if (!log.length) return "";
  var cell = 'style="border:1px solid #d0d5dd;padding:4px 7px;text-align:left;vertical-align:top;font-size:12.5px"';
  return '<h3 style="font-size:15px;margin:18px 0 6px;color:#8f0f14">Edits made in the portal</h3><table style="border-collapse:collapse;width:100%"><tr><th ' + cell + '>When</th><th ' + cell + '>Who</th><th ' + cell + '>Field</th><th ' + cell + '>Was</th><th ' + cell + '>Changed to</th></tr>' +
    log.map(function (l) { var ch = []; try { ch = JSON.parse(l.Changes || "[]"); } catch (e) {} var when = new Date(l.ChangedAt); when = isNaN(when) ? String(l.ChangedAt || "") : when.toLocaleString("en-US", { month: "numeric", day: "numeric", year: "2-digit", hour: "numeric", minute: "2-digit" });
      return ch.map(function (c, i) { return "<tr>" + (i ? "" : '<td ' + cell + ' rowspan="' + ch.length + '">' + esc(when) + '</td><td ' + cell + ' rowspan="' + ch.length + '">' + esc(l.ChangedBy || "") + "</td>") + "<td " + cell + "><b>" + esc(c.label || c.field) + "</b></td><td " + cell + ' style="color:#9a3412">' + esc(c.from) + "</td><td " + cell + ' style="color:#166534">' + esc(c.to) + "</td></tr>"; }).join(""); }).join("") + "</table>";
}
/* clean print / PDF of one daily report: just the report in its own window (no portal menus, Home or Problem buttons).
   The window title becomes the PDF file name. */
function printDaily(r, list, name) {
  list = list || [r];
  name = name || ("Daily Report " + String(r.JobNo || "").replace(/\.$/, "") + " " + String(r.ReportDate || "").slice(0, 10));
  var w = window.open("", "_blank");
  if (!w) { alert("Your browser blocked the print window. Allow pop-ups for the portal and try again."); return; }
  w.document.write("<p style='font-family:Arial;padding:20px'>Getting the report ready…</p>");
  var logo = new URL(GC.logo || "logo.png", location.href).href;
  var page = function (inner, brk) { return '<div style="padding:18px 6px 0' + (brk ? ';page-break-before:always' : '') + '"><img src="' + logo + '" alt="" style="height:48px;margin-bottom:10px">' + inner + "</div>"; };
  (async function () {
    var body;
    if (list.length === 1) {
      var log = await editsFor("gcdaily", r.id);
      body = page((log.length ? '<div style="font:700 12px Arial;color:#9a3412;margin-bottom:6px">CURRENT VERSION \u2014 edited after it was submitted (edits and the original follow)</div>' : "") + dailyEmailHtml(r) + editsHtml(log));
      if (log.length && r.ReportHTML) body += page('<div style="font:700 12px Arial;color:#555;margin-bottom:6px">ORIGINAL AS SUBMITTED</div>' + r.ReportHTML, true);
    } else body = list.map(function (x, i) { return page(dailyEmailHtml(x), i > 0); }).join("");
    w.document.open();
    w.document.write('<!DOCTYPE html><html><head><meta charset="utf-8"><title>' + esc(name) + '</title><style>@page{margin:0.5in}body{margin:0;font-family:Arial,Helvetica,sans-serif;color:#1c2230}tr,img{page-break-inside:avoid}h3{page-break-after:avoid}.bar{position:sticky;top:0;background:#f3f4f6;border-bottom:1px solid #d0d5dd;padding:10px;text-align:center;font:600 14px Arial}.bar button{font:600 14px Arial;padding:8px 18px;margin:0 4px;border-radius:8px;border:1px solid #8f0f14;background:#8f0f14;color:#fff;cursor:pointer}.bar button.g{background:#fff;color:#8f0f14}@media print{.bar{display:none}}</style></head><body><div class="bar"><button onclick="window.print()">Print / Save as PDF</button><button class="g" onclick="window.close()">Close</button></div>' + body + "</body></html>");
    w.document.close();
    var go2 = function () { try { w.focus(); w.print(); } catch (e) {} };
    var im = w.document.images, left = im.length; if (!left) setTimeout(go2, 300); else Array.prototype.forEach.call(im, function (i) { if (i.complete) { if (!--left) setTimeout(go2, 300); } else i.onload = i.onerror = function () { if (!--left) setTimeout(go2, 300); }; });
  })();
}
VIEWS.gcdailyDetail = function (m, r) {
  E("gc-act").innerHTML = '<button class="btn ghost" id="gc-back">← Back</button> <button class="btn ghost" id="gc-edit">Edit</button> <button class="btn" id="gc-pr">Print / PDF</button>';
  E("gc-back").onclick = function () { go("gcdaily"); }; E("gc-edit").onclick = function () { go("gcdaily", "form", r); }; E("gc-pr").onclick = function () { printDaily(r); }; editsFor("gcdaily", r.id).then(function (l) { if (l.length && E("gc-body") && S.view === "detail") E("gc-body").insertAdjacentHTML("beforeend", '<div class="card" style="margin-top:14px">' + editsHtml(l) + '<p class="mut sm" style="margin:8px 0 0">Print / PDF includes these edits and the report as it was originally submitted.</p></div>'); });
  function tbl(title, data, cols) { data = rows(data); if (!data.length) return ""; return "<h3>" + esc(title) + '</h3><div class="scroll"><table class="t"><thead><tr>' + cols.map(function (c) { return "<th>" + esc(c[1]) + "</th>"; }).join("") + "</tr></thead><tbody>" + data.map(function (x) { return "<tr>" + cols.map(function (c) { return "<td>" + esc(x[c[0]]) + "</td>"; }).join("") + "</tr>"; }).join("") + "</tbody></table></div>"; }
  var subs = rows(r.SubsOnSite), sp = rows(r.SelfPerform);
  var men = sum(subs, function (s) { return s.Headcount; }) + sp.length, hrs = sum(subs, function (s) { return s.Hours; }) + sum(sp, function (s) { return s.Hours; });
  var dir = rows(r.Directives).filter(function (d) { return d.PotentialChange === "Yes"; });
  E("gc-body").innerHTML = '<article class="report"><header><img src="' + (GC.logo || "logo.png") + '" alt=""><div><h2>Daily Report</h2><div>' + esc(r.JobNo + " · " + jobName(r.JobNo)) + "</div><div>" + pd(r.ReportDate).toLocaleDateString("en-US", { weekday: "long", month: "long", day: "numeric", year: "numeric" }) + "</div></div></header>" +
    kpi([{ v: men, l: "workers on site" }, { v: num(hrs), l: "man-hours" }, { v: subs.length, l: "subcontractors" }, { v: esc(r.Weather || "") + (r.TempHigh ? " " + r.TempHigh + "°" : ""), l: "weather · " + (r.WeatherImpact || "no impact") }]) +
    (r.WorkSummary ? "<h3>Summary</h3><p>" + esc(r.WorkSummary) + "</p>" : "") +
    tbl("Subcontractors on site", subs, [["Company", "Company"], ["Trade", "Trade"], ["Headcount", "Crew"], ["Hours", "Hours"], ["Work", "Work performed"]]) +
    tbl("Bassett crew", sp, [["Name", "Name"], ["Hours", "Hours"], ["Work", "Work performed"]]) +
    tbl("Visitors & inspections", r.Visitors, [["Name", "Name"], ["Company", "Company"], ["Purpose", "Purpose"], ["Result", "Result"]]) +
    tbl("Deliveries", r.Deliveries, [["Supplier", "Supplier"], ["Material", "Material"], ["Ticket", "Ticket"]]) +
    tbl("Equipment", r.Equipment, [["Unit", "Unit"], ["Owner", "Owned by"], ["Hours", "Hours"]]) +
    tbl("Delays", r.Delays, [["Description", "Description"], ["Responsible", "Responsible"], ["HoursLost", "Hours lost"]]) +
    tbl("Owner / architect directives", r.Directives, [["From", "From"], ["Description", "Description"], ["PotentialChange", "Potential change"]]) +
    (dir.length && S.role !== "sub" ? '<p class="note">' + dir.length + ' directive(s) flagged as potential change were added to Change Tracking automatically. <button class="btn sm" id="gc-pco">View</button></p>' : "") +
    "<h3>Safety</h3><p>Toolbox talk: " + esc(r.ToolboxTopic || "none recorded") + "<br>Incidents / near misses: " + esc(r.Incidents || "none") + "</p>" +
    (rows(r.Photos).length ? '<h3>Photos</h3><div class="ph">' + rows(r.Photos).map(function (p) { return '<img src="' + esc(p.url) + '" alt="">'; }).join("") + "</div>" : "") +
    (r.Notes ? "<h3>Notes</h3><p>" + esc(r.Notes) + "</p>" : "") + '<footer class="mut">Prepared by ' + esc(r.Superintendent || "") + " · Bassett Construction Company · Pueblo, Colorado</footer></article>";
  if (E("gc-pco")) E("gc-pco").onclick = function () { go("changes"); };
};

/* ---------- Job Budgets (Viewpoint "PM Project Original Estimate by Phase") and FY Revenue Forecast ---------- */
var CT_GROUP = { "1": "Labor", "3": "Material", "4": "Subcontract", "5": "Equipment & rental" };
function ctGroup(no) { return CT_GROUP[String(no).trim()] || "Other"; }
var CT_COLOR = { "Labor": "#d7191f", "Material": "#4f7d3a", "Subcontract": "#2f5d9a", "Equipment & rental": "#d98e04", "Other": "#7b8494" };
var CT_ORDER = ["Subcontract", "Material", "Labor", "Equipment & rental", "Other"];
function parseCsv(text) {
  var out = [], row = [], f = "", q = false;
  for (var i = 0; i < text.length; i++) {
    var c = text[i];
    if (q) { if (c === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
    else if (c === '"') q = true; else if (c === ",") { row.push(f); f = ""; } else if (c === "\n" || c === "\r") { if (c === "\r" && text[i + 1] === "\n") i++; row.push(f); out.push(row); row = []; f = ""; } else f += c;
  }
  if (f || row.length) { row.push(f); out.push(row); }
  return out;
}
/* every row carries the report title in column 1; the job is "   2503.  SDCEA - Westcliffe Expansion" in column 8 */
function parseEstimate(text) {
  var J = {};
  parseCsv(text.replace(/^﻿/, "")).forEach(function (r) {
    if (String(r[0] || "").indexOf("PM Project Original Estimate") !== 0 || !r[9]) return;
    var mj = /^\s*(\S+)\s+(.*?)\s*$/.exec(r[7] || ""); if (!mj) return;
    var no = mj[1], j = J[no] || (J[no] = { JobNo: no, JobName: mj[2], rows: [] });
    var n = function (v) { return +String(v || "").replace(/[,$\s]/g, "") || 0; };
    j.rows.push({ JobNo: no, JobName: mj[2], PhaseCode: String(r[9]).replace(/\s+$/, ""), PhaseDesc: (r[10] || "").trim(), CostTypeNo: String(r[11] || "").trim(), CostType: (r[12] || "").trim(), Hours: n(r[13]), Units: n(r[14]), UM: (r[15] || "").trim(), Cost: n(r[16]) });
  });
  return J;
}
async function batchGraph(reqs, onStep) {
  for (var i = 0; i < reqs.length; i += 20) {
    var part = reqs.slice(i, i + 20).map(function (q, n) { return Object.assign({ id: String(n + 1), headers: { "Content-Type": "application/json" } }, q); });
    var j = await gx("POST", "$batch", { requests: part });
    var bad = (j.responses || []).filter(function (x) { return x.status >= 300; });
    if (bad.length) throw new Error(bad.length + " row(s) failed: " + ((bad[0].body && bad[0].body.error && bad[0].body.error.message) || bad[0].status));
    if (onStep) onStep(Math.min(i + 20, reqs.length), reqs.length);
  }
}
async function importBudget(J, msg) {
  var list = await store.load("budget"), jobs = await store.load("jobs"), base = "/sites/" + APP.site + "/lists/" + encodeURIComponent(listTitle("budget")) + "/items";
  for (var no in J) {
    var job = J[no], old = list.filter(function (b) { return b.JobNo === no; }), stamp = new Date().toISOString();
    if (!jobs.some(function (x) { return x.JobNo === no; })) { await store.save("jobs", { JobNo: no, JobName: job.JobName, Active: "Yes" }); msg("Added job " + no + " to the job list."); }
    if (S.demo) { S.data.budget = list.filter(function (b) { return b.JobNo !== no; }).concat(job.rows.map(function (r) { return Object.assign({ id: uid(), LoadedAt: stamp }, r); })); list = S.data.budget; continue; }
    if (old.length) await batchGraph(old.map(function (b) { return { method: "DELETE", url: base + "/" + b.id }; }), function (a, n) { msg("Job " + no + ": clearing old budget " + a + "/" + n); });
    await batchGraph(job.rows.map(function (r) { return { method: "POST", url: base, body: { fields: Object.assign({ Title: r.PhaseCode, LoadedAt: stamp }, r) } }; }), function (a, n) { msg("Job " + no + ": loading " + a + "/" + n + " lines"); });
    S.data.budget = null; list = await store.load("budget");
    /* cost type 1 (Labor) phases become the phase codes crews can pick on timecards for this job */
    var labor = job.rows.filter(function (r) { return r.CostTypeNo === "1"; }), tl = "/sites/" + APP.site + "/lists/" + APP.list("jobtasks") + "/items";
    if (labor.length) {
      var have = {}, url = tl.slice(1) + "?expand=fields($select=PhaseCode,JobNo)&$filter=fields/JobNo eq '" + no.replace(/'/g, "''") + "'&$top=999";
      while (url) { var jt = await gx("GET", url); (jt.value || []).forEach(function (it) { have[String(it.fields.PhaseCode || "").trim()] = 1; }); url = jt["@odata.nextLink"] || ""; }
      var add = labor.filter(function (r, i) { var k = r.PhaseCode.trim(); if (have[k]) return false; have[k] = 1; return true; });
      if (add.length) await batchGraph(add.map(function (r) { var d = r.PhaseDesc.replace(/\s*-\s*Labor$/i, ""); return { method: "POST", url: tl, body: { fields: { Title: no, JobNo: no, JobName: job.JobName, PhaseCode: r.PhaseCode, PhaseDesc: d, LineNum: "", LineDesc: d, BudgetHours: r.Hours || null, Active: "Yes" } } }; }), function (a, n) { msg("Job " + no + ": adding timecard phases " + a + "/" + n); });
      msg("Job " + no + ": " + add.length + " new labor phase(s) added for timecards (" + (labor.length - add.length) + " already there).");
    }
  }
}
function budgetOf(no) {
  var rs = (S.data.budget || []).filter(function (b) { return b.JobNo === no; }), g = {};
  rs.forEach(function (b) { var k = ctGroup(b.CostTypeNo); g[k] = (g[k] || 0) + (+b.Cost || 0); });
  return { rows: rs, byType: g, total: sum(rs, function (b) { return b.Cost; }), hours: sum(rs, function (b) { return b.Hours; }) };
}
VIEWS.budget = function (m) {
  E("gc-act").innerHTML = '<label class="btn" style="cursor:pointer">Load estimate CSV<input type="file" id="gc-bud" accept=".csv,text/csv" hidden></label>';
  var jobs = (S.data.jobs || []).slice().sort(by("JobNo")), has = jobs.filter(function (j) { return budgetOf(j.JobNo).rows.length; });
  var pick = S.job && budgetOf(S.job).rows.length ? S.job : (has[0] || {}).JobNo;
  var body = '<div class="card"><p class="mut" style="margin:0">In Viewpoint run <b>PM Project Original Estimate by Phase</b> for one job or many, export to CSV and load it here. Loading a job again replaces its budget. New jobs are added to the job list, and the Labor (cost type 1) phases become the phase codes on that job\'s timecards.</p><p id="gc-bmsg" class="mut"></p></div>';
  if (!has.length) { E("gc-body").innerHTML = body + '<p class="mut empty">No budgets loaded yet.</p>'; }
  else {
    var b = budgetOf(pick), j = jobs.find(function (x) { return x.JobNo === pick; }) || {}, cv = +j.ContractValue || 0;
    body += '<div class="flt"><select id="gc-bj">' + has.map(function (x) { return "<option" + (x.JobNo === pick ? " selected" : "") + ' value="' + esc(x.JobNo) + '">' + esc(x.JobNo + " " + x.JobName) + "</option>"; }).join("") + '</select><span class="mut">Loaded ' + esc(fd((b.rows[0] || {}).LoadedAt)) + "</span></div>";
    body += '<div class="tiles"><div class="tile"><div class="n">' + money(b.total) + '</div><div class="l">Budgeted cost</div></div><div class="tile"><div class="n">' + (cv ? money(cv) : "—") + '</div><div class="l">Contract value' + (cv ? "" : ' (set it on Jobs &amp; Website)') + '</div></div><div class="tile"><div class="n">' + (cv ? money(cv - b.total) + " · " + Math.round((cv - b.total) / cv * 100) + "%" : "—") + '</div><div class="l">Projected margin</div></div><div class="tile"><div class="n">' + num(hours(pick)) + '</div><div class="l">Labor hours to date (timecards)</div></div></div>';
    body += '<div class="card"><h2 class="h2" style="margin-top:0">By cost type</h2>' + CT_ORDER.filter(function (k) { return b.byType[k]; }).map(function (k) { var p = b.byType[k] / b.total * 100; return '<div class="ctrow"><span>' + k + '</span><span class="ctbar"><i style="width:' + p.toFixed(1) + "%;background:" + CT_COLOR[k] + '"></i></span><b>' + money(b.byType[k]) + '</b><span class="mut">' + p.toFixed(0) + "%</span></div>"; }).join("") + "</div>";
    body += '<div class="scroll"><table class="t"><thead><tr><th>Phase</th><th>Description</th><th>Cost type</th><th style="text-align:right">Budget</th></tr></thead><tbody>' + b.rows.slice().sort(by("PhaseCode")).map(function (r) { return "<tr><td>" + esc(r.PhaseCode) + "</td><td>" + esc(r.PhaseDesc) + "</td><td>" + esc(r.CostType) + '</td><td style="text-align:right">' + money(r.Cost) + "</td></tr>"; }).join("") + "</tbody></table></div>";
    E("gc-body").innerHTML = body;
    E("gc-bj").onchange = function () { S.job = this.value; render(); };
  }
  E("gc-bud").onchange = async function () {
    var f = this.files[0], msg = function (t) { var x = E("gc-bmsg"); if (x) x.textContent = t; }; if (!f) return;
    try { var J = parseEstimate(await f.text()), ks = Object.keys(J); if (!ks.length) throw new Error("That file isn't the PM Project Original Estimate by Phase report.");
      msg("Found " + ks.map(function (k) { return k + " (" + J[k].rows.length + " lines, " + money(sum(J[k].rows, function (r) { return r.Cost; })) + ")"; }).join(", ") + ". Loading…");
      await importBudget(J, msg); S.job = ks[0]; render();
    } catch (e) { msg("Not loaded: " + e.message); }
  };
};
/* FY runs April 1 – March 31; FY2027 = Apr 2026 – Mar 2027 */
function fyOf(d) { return d.getMonth() >= 3 ? d.getFullYear() + 1 : d.getFullYear(); }
function sCurve(t) { t = Math.max(0, Math.min(1, t)); return S.filter.curve === "line" ? t : (1 - Math.cos(Math.PI * t)) / 2; }
function spread(j, a, b) { var s = pd(j.StartDate), f = pd(j.FinishDate); if (!s || !f || f <= s) return 0; var L = f - s; return sCurve((b - s) / L) - sCurve((a - s) / L); }
VIEWS.forecast = function (m) {
  var fy = +(S.filter.fy || fyOf(new Date())), mg = S.filter.margin == null ? 10 : +S.filter.margin;
  var months = []; for (var i = 0; i < 12; i++) months.push(new Date(fy - 1, 3 + i, 1));
  var jobs = (S.data.jobs || []).filter(function (j) { return +j.ContractValue > 0; }).sort(by("JobNo"));
  var missing = (S.data.jobs || []).filter(function (j) { return j.Active !== "No" && !(+j.ContractValue > 0 && j.StartDate && j.FinishDate); });
  var M2 = months.map(function () { return { rev: 0, cost: 0, t: {} }; }), rowsOut = [];
  jobs.forEach(function (j) {
    var b = budgetOf(j.JobNo), cv = +j.ContractValue, est = !b.total, cost = est ? cv * (1 - mg / 100) : b.total, types = est ? { Other: cost } : b.byType;
    if (!j.StartDate || !j.FinishDate) return;
    var fyRev = 0, fyCost = 0;
    months.forEach(function (d, i) { var f = spread(j, d, new Date(d.getFullYear(), d.getMonth() + 1, 1)); if (!f) return; M2[i].rev += cv * f; M2[i].cost += cost * f; fyRev += cv * f; fyCost += cost * f; Object.keys(types).forEach(function (k) { M2[i].t[k] = (M2[i].t[k] || 0) + types[k] * f; }); });
    var after = cv * (1 - sCurve((new Date(fy, 3, 1) - pd(j.StartDate)) / (pd(j.FinishDate) - pd(j.StartDate))));
    rowsOut.push({ j: j, cv: cv, cost: cost, est: est, fyRev: fyRev, fyCost: fyCost, after: after });
  });
  var tot = { rev: sum(M2, function (x) { return x.rev; }), cost: sum(M2, function (x) { return x.cost; }) }, now = new Date(), nowI = months.findIndex(function (d) { return d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth(); });
  E("gc-act").innerHTML = "";
  var fys = []; for (var y = fyOf(now) - 1; y <= fyOf(now) + 2; y++) fys.push(y);
  var h = '<div class="flt"><select id="gc-fy">' + fys.map(function (y) { return "<option" + (y === fy ? " selected" : "") + ' value="' + y + '">FY' + y + " (Apr " + (y - 1) + " – Mar " + y + ")</option>"; }).join("") + '</select><select id="gc-curve"><option value="s">S-curve spend</option><option value="line"' + (S.filter.curve === "line" ? " selected" : "") + '>Straight-line spend</option></select><label class="mut">Margin for jobs with no budget <input id="gc-mg" type="number" value="' + mg + '" style="width:70px">%</label></div>';
  h += '<div class="tiles"><div class="tile"><div class="n">' + money(tot.rev) + '</div><div class="l">FY' + fy + ' revenue (projected)</div></div><div class="tile"><div class="n">' + money(tot.cost) + '</div><div class="l">FY cost</div></div><div class="tile"><div class="n">' + money(tot.rev - tot.cost) + (tot.rev ? " · " + Math.round((tot.rev - tot.cost) / tot.rev * 100) + "%" : "") + '</div><div class="l">Gross margin</div></div><div class="tile"><div class="n">' + money(sum(rowsOut, function (r) { return r.after; })) + '</div><div class="l">Backlog carried past FY' + fy + "</div></div></div>";
  /* chart: stacked monthly cost by type, revenue line */
  var W = 960, H = 300, pl = 64, pb = 28, pt = 12, max = Math.max.apply(null, M2.map(function (x) { return Math.max(x.rev, x.cost); }).concat([1])) * 1.1, bw = (W - pl - 10) / 12;
  var yv = function (v) { return pt + (H - pt - pb) * (1 - v / max); }, svg = '<svg viewBox="0 0 ' + W + " " + H + '" class="fchart" role="img" aria-label="Monthly projected cost by type and revenue">';
  for (var k = 0; k <= 4; k++) { var v = max / 4 * k; svg += '<line x1="' + pl + '" x2="' + (W - 10) + '" y1="' + yv(v) + '" y2="' + yv(v) + '" stroke="#e5e7eb"/><text x="' + (pl - 6) + '" y="' + (yv(v) + 4) + '" text-anchor="end" font-size="11" fill="#6b7280">' + (v >= 1e6 ? "$" + (v / 1e6).toFixed(1) + "M" : "$" + Math.round(v / 1e3) + "k") + "</text>"; }
  M2.forEach(function (x, i) {
    var x0 = pl + i * bw + bw * 0.18, y0 = yv(0);
    CT_ORDER.forEach(function (t) { var v = x.t[t] || 0; if (!v) return; var hh = y0 - yv(v); svg += '<rect x="' + x0.toFixed(1) + '" y="' + (y0 - hh).toFixed(1) + '" width="' + (bw * 0.64).toFixed(1) + '" height="' + hh.toFixed(1) + '" fill="' + CT_COLOR[t] + '"' + (i < nowI ? ' opacity=".45"' : "") + "><title>" + t + " " + money(v) + "</title></rect>"; y0 -= hh; });
    svg += '<text x="' + (pl + i * bw + bw / 2) + '" y="' + (H - 9) + '" text-anchor="middle" font-size="11" fill="#6b7280">' + months[i].toLocaleString("en-US", { month: "short" }) + "</text>";
  });
  svg += '<polyline fill="none" stroke="#111827" stroke-width="2.5" points="' + M2.map(function (x, i) { return (pl + i * bw + bw / 2).toFixed(1) + "," + yv(x.rev).toFixed(1); }).join(" ") + '"/>' + M2.map(function (x, i) { return '<circle cx="' + (pl + i * bw + bw / 2).toFixed(1) + '" cy="' + yv(x.rev).toFixed(1) + '" r="3.5" fill="#111827"><title>Revenue ' + money(x.rev) + "</title></circle>"; }).join("");
  if (nowI >= 0) svg += '<line x1="' + (pl + nowI * bw) + '" x2="' + (pl + nowI * bw) + '" y1="' + pt + '" y2="' + (H - pb) + '" stroke="#9ca3af" stroke-dasharray="4 4"/><text x="' + (pl + nowI * bw + 4) + '" y="' + (pt + 10) + '" font-size="11" fill="#6b7280">today</text>';
  svg += "</svg>";
  h += '<div class="card"><div class="legend">' + CT_ORDER.map(function (t) { return '<span><i style="background:' + CT_COLOR[t] + '"></i>' + t + "</span>"; }).join("") + '<span><i style="background:#111827;height:3px"></i>Revenue</span></div>' + svg + '<p class="mut sm">Revenue is earned as cost is spent (cost-to-cost). Spend follows each job\'s start and finish dates. Months before today are faded because they are the plan, not actuals.</p></div>';
  h += '<div class="scroll"><table class="t"><thead><tr><th>Month</th><th style="text-align:right">Revenue</th><th style="text-align:right">Cost</th>' + CT_ORDER.map(function (t) { return '<th style="text-align:right">' + t + "</th>"; }).join("") + '<th style="text-align:right">Margin</th></tr></thead><tbody>' +
    M2.map(function (x, i) { return "<tr><td>" + months[i].toLocaleString("en-US", { month: "short", year: "numeric" }) + '</td><td style="text-align:right">' + money(x.rev) + '</td><td style="text-align:right">' + money(x.cost) + "</td>" + CT_ORDER.map(function (t) { return '<td style="text-align:right">' + (x.t[t] ? money(x.t[t]) : "") + "</td>"; }).join("") + '<td style="text-align:right">' + money(x.rev - x.cost) + "</td></tr>"; }).join("") + "</tbody></table></div>";
  h += '<h2 class="h2">Jobs</h2><div class="scroll"><table class="t"><thead><tr><th>Job</th><th>Start – finish</th><th style="text-align:right">Contract</th><th style="text-align:right">Cost (budget)</th><th style="text-align:right">Margin</th><th style="text-align:right">FY' + fy + ' revenue</th><th style="text-align:right">After FY' + fy + '</th><th style="text-align:right">Labor hrs to date</th></tr></thead><tbody>' +
    rowsOut.map(function (r) { return "<tr><td><b>" + esc(r.j.JobNo) + "</b> " + esc(r.j.JobName) + "</td><td>" + fd(r.j.StartDate) + " – " + fd(r.j.FinishDate) + '</td><td style="text-align:right">' + money(r.cv) + '</td><td style="text-align:right">' + money(r.cost) + (r.est ? ' <span class="mut sm" title="No budget loaded: uses the margin above">est.</span>' : "") + '</td><td style="text-align:right">' + Math.round((r.cv - r.cost) / r.cv * 100) + '%</td><td style="text-align:right">' + money(r.fyRev) + '</td><td style="text-align:right">' + money(r.after) + '</td><td style="text-align:right">' + num(hours(r.j.JobNo)) + "</td></tr>"; }).join("") + "</tbody></table></div>";
  if (missing.length) h += '<p class="mut sm">Not in the forecast until they have a contract value, start and finish on Jobs &amp; Website: ' + missing.map(function (j) { return esc(j.JobNo); }).join(", ") + ".</p>";
  E("gc-body").innerHTML = h;
  E("gc-fy").onchange = function () { S.filter.fy = this.value; VIEWS.forecast(m); };
  E("gc-curve").onchange = function () { S.filter.curve = this.value; VIEWS.forecast(m); };
  E("gc-mg").onchange = function () { S.filter.margin = this.value; VIEWS.forecast(m); };
};

/* ---------- Jobs & Website: one editable sheet, saves as you go ---------- */
function patchField(k, rec, n, v) {
  var f = (M[k].fields || []).find(function (x) { return x.n === n; }) || {}, val = (f.t === "N" || f.t === "$") ? (v === "" || v == null ? null : +v) : v;
  rec[n] = val; if (S.demo) return Promise.resolve(rec);
  var o = {}; o[n] = val; return gx("PATCH", "sites/" + APP.site + "/lists/" + encodeURIComponent(listTitle(k)) + "/items/" + rec.id + "/fields", o).then(function () { return rec; });
}

/* ---------- sub forms access (per job) ---------- */
var SUBFORMS_URL = "https://portal.bassettconstruction.net/subforms.html", INVITE_SCOPE = ["https://graph.microsoft.com/User.Invite.All"];
async function inviteGuest(email) {
  if (S.demo || APP.emailRe.test(email)) return { id: "", upn: email };
  var acct = MSAL.getActiveAccount() || MSAL.getAllAccounts()[0], t;
  try { t = await MSAL.acquireTokenSilent({ scopes: INVITE_SCOPE, account: acct }); } catch (e) { t = await MSAL.acquireTokenPopup({ scopes: INVITE_SCOPE, account: acct }); }
  var r = await fetch(G + "invitations", { method: "POST", headers: { Authorization: "Bearer " + t.accessToken, "Content-Type": "application/json" },
    body: JSON.stringify({ invitedUserEmailAddress: email, inviteRedirectUrl: SUBFORMS_URL, sendInvitationMessage: false }) });
  var j = await r.json().catch(function () { return {}; });
  if (!r.ok) throw new Error((j.error && j.error.message) || ("HTTP " + r.status));
  return { id: j.invitedUser && j.invitedUser.id || "", upn: email.replace("@", "_") + "#EXT#@bassettconstruction.onmicrosoft.com" };
}
VIEWS.subaccess = function (m) {
  var all = S.data.subaccess || [], job = S.job;
  var chip = function (r) { var st = r.Active === "No" ? (r.Status === "Removed" ? "Removed" : "Removing…") : (r.Status || "Pending"); return '<span class="chip ' + ({ Active: "green", Removed: "", Error: "red" }[st] || "amber") + '">' + esc(st === "Active" ? "Has access" : st) + "</span>"; };
  E("gc-act").innerHTML = "";
  if (!job) {
    var act = all.filter(function (r) { return r.Active !== "No"; }).sort(by("JobNo"));
    E("gc-body").innerHTML = '<div class="card"><p><b>Pick a job at the top</b> to add or remove sub emails for it.</p></div>' +
      '<div class="scroll"><table class="t"><thead><tr><th>Job</th><th>Company</th><th>Email</th><th>Status</th></tr></thead><tbody>' +
      (act.length ? act.map(function (r) { return "<tr><td>" + esc(r.JobNo) + "</td><td>" + esc(r.Company) + "</td><td>" + esc(r.Email) + "</td><td>" + chip(r) + "</td></tr>"; }).join("") : '<tr><td colspan="4" class="mut empty">No subs have form access yet.</td></tr>') + "</tbody></table></div>";
    return;
  }
  var rs = all.filter(function (r) { return r.JobNo === job; }).sort(function (a, b) { return (a.Active === "No") - (b.Active === "No") || String(a.Company).localeCompare(String(b.Company)); });
  var subs = (S.data.subs || []).slice().sort(by("Company"));
  E("gc-body").innerHTML = '<div class="card"><h2 class="h2">Add a sub to ' + esc(job + " · " + jobName(job)) + '</h2><div class="flt">' +
    '<select id="sa-co"><option value="">Company…</option>' + (function () { var on = onJob(job).map(function (x) { return x.Company; }), o = function (s) { return '<option value="' + esc(s.Company) + '">' + esc(s.Company) + "</option>"; }; return on.length ? '<optgroup label="On this job">' + subs.filter(function (s) { return on.indexOf(s.Company) >= 0; }).map(o).join("") + '</optgroup><optgroup label="Other subs">' + subs.filter(function (s) { return on.indexOf(s.Company) < 0; }).map(o).join("") + "</optgroup>" : subs.map(o).join(""); })() + '<option value="__other">Other (type it)</option></select>' +
    '<input id="sa-other" placeholder="Company name" style="display:none"><input id="sa-em" type="email" placeholder="their email address" style="min-width:240px">' +
    '<button class="btn" id="sa-add">Add &amp; send invite</button><span id="sa-msg" class="mut"></span></div>' +
    '<p class="mut sm">They get an email from reports@ with a link to this job\'s forms. The link only works for the email you enter here — forwarding it doesn\'t give anyone else access. Remove them any time and they\'re locked out.</p></div>' +
    '<div class="scroll"><table class="t"><thead><tr><th>Company</th><th>Email</th><th>Status</th><th>Added by</th><th></th></tr></thead><tbody>' +
    (rs.length ? rs.map(function (r) {
      return '<tr><td>' + esc(r.Company) + "</td><td>" + esc(r.Email) + "</td><td>" + chip(r) + (r.Status === "Error" && r.StatusDetail ? '<br><span class="sm err">' + esc(r.StatusDetail) + "</span>" : "") + '</td><td class="sm">' + esc(r.AddedBy || "") + '</td><td class="nw">' +
        (r.Active !== "No" ? (r.Status === "Error" ? '<button class="btn ghost sm" data-on="' + esc(r.id) + '">Try again</button> ' : "") + '<button class="btn ghost sm" data-re="' + esc(r.id) + '">Resend email</button> <button class="btn ghost sm" data-rm="' + esc(r.id) + '">Remove</button>' : '<button class="btn ghost sm" data-on="' + esc(r.id) + '">Give access again</button>') + "</td></tr>"; }).join("")
      : '<tr><td colspan="5" class="mut empty">No subs added to this job yet.</td></tr>') + "</tbody></table></div>";
  E("sa-co").onchange = function () { E("sa-other").style.display = this.value === "__other" ? "" : "none"; var s = subs.find(function (x) { return x.Company === E("sa-co").value; }); if (s && s.Email && !E("sa-em").value) E("sa-em").value = s.Email; };
  var msg = E("sa-msg");
  E("sa-add").onclick = async function () {
    var co = E("sa-co").value === "__other" ? E("sa-other").value.trim() : E("sa-co").value, em = E("sa-em").value.trim().toLowerCase();
    if (!co || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) { msg.className = "err"; msg.textContent = "Pick the company and enter a valid email."; return; }
    var dup = rs.find(function (r) { return String(r.Email).toLowerCase() === em; });
    if (dup && dup.Active !== "No") { msg.className = "err"; msg.textContent = em + " already has access on this job."; return; }
    this.disabled = true; msg.className = "mut"; msg.textContent = "Adding…";
    try {
      var g = await inviteGuest(em);
      var rec = dup || {}; Object.assign(rec, { JobNo: job, JobName: jobName(job), Company: co, Email: em, GuestId: g.id, GuestUPN: g.upn, Active: "Yes", Status: "Pending", StatusDetail: "", AddedBy: S.me.name });
      await store.save("subaccess", rec); VIEWS.subaccess(m); var mm = E("sa-msg"); mm.className = "ok"; mm.textContent = "Added. The invite email goes out within a few minutes.";
    } catch (e) { this.disabled = false; msg.className = "err"; msg.textContent = "Not added: " + e.message; }
  };
  var set = function (id, ch) { var r = all.find(function (x) { return String(x.id) === id; }); Object.assign(r, ch); return store.save("subaccess", r).then(function () { VIEWS.subaccess(m); }).catch(function (e) { alert("Not saved: " + e.message); }); };
  ROOT.querySelectorAll("[data-rm]").forEach(function (b) { b.onclick = function () { if (confirm("Remove this person's access to Bassett forms on this job?")) set(b.getAttribute("data-rm"), { Active: "No", Status: "Removing" }); }; });
  ROOT.querySelectorAll("[data-on]").forEach(function (b) { b.onclick = function () { set(b.getAttribute("data-on"), { Active: "Yes", Status: "Pending", AddedBy: S.me.name }); }; });
  ROOT.querySelectorAll("[data-re]").forEach(function (b) { b.onclick = function () { set(b.getAttribute("data-re"), { Status: "Resend" }); }; });
};
VIEWS.subrecords = function (m) { listView(m); };
VIEWS.subrecordsDetail = function (m, r) {
  var ph = [1, 2, 3, 4].map(function (i) { return r["Photo" + i]; }).filter(function (p) { return /^data:image\//.test(p || ""); });
  E("gc-act").innerHTML = '<button class="btn ghost" id="sr-back">&larr; All forms</button>';
  E("gc-body").innerHTML = (r.Authorized === "No" ? '<p class="err"><b>Heads up:</b> this was submitted by an email that isn\'t on this job\'s access list.</p>' : "") +
    '<iframe id="sr-f" sandbox="" style="width:100%;height:70vh;border:1px solid #e4e7ec;border-radius:10px;background:#fff"></iframe>' +
    (ph.length ? '<h2 class="h2">Photos</h2><div class="ph">' + ph.map(function (p) { return '<a href="' + p + '" download="photo.jpg"><img src="' + p + '" alt="" style="max-width:220px;border-radius:8px;margin:4px"></a>'; }).join("") + "</div>" : "");
  E("sr-f").srcdoc = r.ReportHTML || "<p>No copy saved.</p>";
  E("sr-back").onclick = function () { go(m.key); };
};

VIEWS.jobs = function (m) {
  var all = (S.data.jobs || []).slice().sort(by("JobNo")), showAll = S.filter.jobsAll === "1";
  var rs = all.filter(function (j) { return (showAll || j.Active !== "No") && (!S.q || JSON.stringify(j).toLowerCase().indexOf(S.q.toLowerCase()) >= 0); });
  var emp = opts({ t: "emp" });
  var sel = function (n, v) { var o = emp.slice(); if (v && !o.some(function (x) { return x[0] === v; })) o.push([v, v]); return '<select data-n="' + n + '"><option value=""></option>' + o.map(function (x) { return '<option' + (x[0] === v ? " selected" : "") + ">" + esc(x[0]) + "</option>"; }).join("") + "</select>"; };
  var inp = function (n, v, t, w) { return '<input data-n="' + n + '"' + (t ? ' type="' + t + '"' : "") + (t === "number" ? ' step="1" inputmode="decimal"' : "") + ' value="' + esc(t === "date" ? String(v || "").slice(0, 10) : v == null ? "" : v) + '" style="width:' + w + '">'; };
  E("gc-act").innerHTML = '<button class="btn" id="gc-add">+ New job</button>'; wireAdd(m);
  var live = all.filter(function (j) { return j.WebPublish === "Yes"; }).length;
  E("gc-body").innerHTML = '<div class="flt"><input id="gc-q" placeholder="Search jobs" value="' + esc(S.q) + '"><label class="ck"><input type="checkbox" id="gc-jall"' + (showAll ? " checked" : "") + '> Show closed jobs</label><span class="mut">' + live + ' on the website · changes save automatically</span> <span id="gc-jsave" class="mut"></span></div>' +
    '<div class="scroll"><table class="t jsheet"><thead><tr><th title="List on website">Web</th><th>Job</th><th>Owner / client</th><th>Location</th><th>PM</th><th>Superintendent</th><th>Contract $</th><th>Start</th><th>Finish</th><th>Active</th><th></th></tr></thead><tbody>' +
    (rs.length ? rs.map(function (j) {
      return '<tr data-jid="' + esc(j.id) + '"><td class="c"><input type="checkbox" data-n="WebPublish"' + (j.WebPublish === "Yes" ? " checked" : "") + '></td><td><b>' + esc(j.JobNo) + '</b><br><span class="sm">' + esc(j.JobName) + "</span></td><td>" + inp("OwnerClient", j.OwnerClient, "", "150px") + "</td><td>" + inp("Address", j.Address, "", "120px") + "</td><td>" + sel("PMName", j.PMName) + "</td><td>" + sel("SuperName", j.SuperName) + "</td><td>" + inp("ContractValue", j.ContractValue, "number", "110px") + "</td><td>" + inp("StartDate", j.StartDate, "date", "130px") + "</td><td>" + inp("FinishDate", j.FinishDate, "date", "130px") + '</td><td class="c"><input type="checkbox" data-n="Active"' + (j.Active !== "No" ? " checked" : "") + '></td><td><button class="btn ghost sm" data-web="' + esc(j.id) + '">Website details</button></td></tr>';
    }).join("") : '<tr><td colspan="11" class="mut empty">No jobs.</td></tr>') + "</tbody></table></div>" +
    '<p class="mut sm">Ticked jobs appear on bassettconstruction.net/projects. "Website details" sets the photo, title, market and short description shown there; if those are blank the job name and client are used.</p>';
  E("gc-q").oninput = function () { S.q = this.value; var p = this.selectionStart; VIEWS.jobs(m); var q = E("gc-q"); q.focus(); q.setSelectionRange(p, p); };
  E("gc-jall").onchange = function () { S.filter.jobsAll = this.checked ? "1" : ""; VIEWS.jobs(m); };
  var msg = E("gc-jsave");
  ROOT.querySelectorAll("tr[data-jid] [data-n]").forEach(function (el) {
    el.onchange = function () {
      var j = all.find(function (x) { return String(x.id) === el.closest("tr").getAttribute("data-jid"); }), n = el.getAttribute("data-n");
      var v = el.type === "checkbox" ? (el.checked ? "Yes" : "No") : el.value;
      if (n === "WebPublish" && v === "Yes" && !j.WebStatus) patchField("jobs", j, "WebStatus", j.Active === "No" ? "Completed" : "In progress").catch(function () {});
      msg.textContent = "Saving…"; msg.className = "mut";
      patchField("jobs", j, n, v).then(function () { msg.textContent = "Saved " + j.JobNo; if (n === "WebPublish") VIEWS.jobs(m); })
        .catch(function (e) { msg.textContent = "Not saved: " + e.message; msg.className = "err"; });
    };
  });
  ROOT.querySelectorAll("[data-web]").forEach(function (b) { b.onclick = function () { go("jobs", "form", all.find(function (x) { return String(x.id) === b.getAttribute("data-web"); })); }; });
};

VIEWS.gate = function (m) {
  var job = S.job;
  if (!job) {
    /* no job picked yet: the kiosk is always for one job, so ask which */
    var js = (S.data.jobs || []).filter(function (j) { return j.Active !== "No"; }).sort(by("JobNo"));
    E("gc-act").innerHTML = "";
    E("gc-body").innerHTML = '<div class="card"><h2 class="h2" style="margin-top:0">Which job is this sign-in for?</h2><p class="mut">Pick the job once; the tablet stays on it. You can also open a job\'s sign-in directly with its own link or QR code.</p><div class="jobpick">' +
      js.map(function (j) { return '<button class="btn ghost" data-job="' + esc(j.JobNo) + '"><b>' + esc(j.JobNo) + "</b> " + esc(j.JobName) + "</button>"; }).join("") + "</div></div>";
    ROOT.querySelectorAll("[data-job]").forEach(function (b) { b.onclick = function () { S.job = b.getAttribute("data-job"); render(); }; });
    return;
  }
  var on = (S.data.gate || []).filter(function (v) { return v.JobNo === job && String(v.VisitDate).slice(0, 10) === T0; });
  E("gc-act").innerHTML = '<button class="btn ghost" id="gc-qr">QR code for this job</button>';
  E("gc-qr").onclick = function () { qrSign(job); };
  E("gc-body").innerHTML = '<div class="kiosk"><div class="kin"><h2 class="h2">Sign in to ' + esc(jobName(job)) + '</h2><form id="kf"><label><span>Your name</span><input name="PersonName" required autocomplete="off"></label><label><span>Company</span><input name="Company" list="kco" required autocomplete="off"><datalist id="kco">' + (S.data.subs || []).map(function (s) { return "<option>" + esc(s.Company) + "</option>"; }).join("") + '</datalist></label><label><span>Phone</span><input name="Phone" inputmode="tel"></label><label><span>I am signing in as</span><select name="SignInAs" id="k-as"><option>Sub foreman</option><option>Visitor</option><option>Inspector</option><option>Delivery</option></select></label><label id="k-hc"><span>How many of your crew are on site today (including you)?</span><input name="Headcount" type="number" min="1" inputmode="numeric" required></label><label><span id="k-wl">What is your crew working on today?</span><input name="WorkToday" autocomplete="off"></label><label class="ck"><input type="checkbox" name="Orientation" required> I have completed site orientation and will wear required PPE.</label><button class="btn big">Sign in</button><span id="gc-msg" class="mut"></span></form></div>' +
    '<div class="kon"><h2 class="h2">On site now · ' + sum(on.filter(function (v) { return !v.TimeOut; }), function (v) { return Number(v.Headcount) > 0 ? Number(v.Headcount) : 1; }) + ' people</h2><ul class="lst">' + on.map(function (v) { return "<li><span><b>" + esc(v.PersonName) + "</b> " + esc(v.Company) + (Number(v.Headcount) > 0 ? " · crew of " + esc(v.Headcount) : "") + '<br><span class="mut sm">In ' + esc(v.TimeIn) + (v.TimeOut ? " · out " + esc(v.TimeOut) : "") + "</span></span>" + (v.TimeOut ? "" : '<button class="btn ghost sm" data-out="' + esc(v.id) + '">Sign out</button>') + "</li>"; }).join("") + "</ul></div></div>";
  var tm = function () { return new Date().toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit" }); };
  E("kf").onsubmit = async function (e) { e.preventDefault(); var F = this; var sub = F.SignInAs.value === "Sub foreman"; await store.save("gate", { JobNo: job, VisitDate: T0, PersonName: F.PersonName.value, Company: F.Company.value, Phone: F.Phone.value, SignInAs: F.SignInAs.value, Headcount: sub ? Number(F.Headcount.value) || 1 : null, WorkToday: F.WorkToday.value, TimeIn: tm(), TimeOut: "", Orientation: "Yes", Source: "Kiosk" }); render(); };
  E("k-as").onchange = function () { var sub = this.value === "Sub foreman"; E("k-hc").style.display = sub ? "" : "none"; E("kf").Headcount.required = sub; E("k-wl").textContent = sub ? "What is your crew working on today?" : "Reason for visit"; };
  ROOT.querySelectorAll("[data-out]").forEach(function (b) { b.onclick = async function () { var v = on.find(function (x) { return x.id === b.getAttribute("data-out"); }); v.TimeOut = tm(); await store.save("gate", v); render(); }; });
};

/* ---------- QR sign for a job's gate sign-in (show on screen or print and post at the gate) ---------- */
/* QR goes to the public Microsoft Form (no portal login needed); a flow copies each response into the Gate Log. */
var GATE_FORM = "https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=QNVDdkXWs02PoCt82ljxw4kvmqqttRtCpyVLHjCbRxhUQUdLSksxOFNJVjJQVklZMDlJRDA4VU5MNi4u", GATE_JOBQ = "rbcdb14c6a540411482aeba85c8ec058d";
function gateLink(job) { return GATE_FORM + "&" + GATE_JOBQ + "=" + encodeURIComponent(job); }
function loadQR() {
  return window.QRCode ? Promise.resolve() : new Promise(function (ok, no) {
    var sc = document.createElement("script"); sc.src = "https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js";
    sc.onload = ok; sc.onerror = function () { no(new Error("QR library did not load")); }; document.head.appendChild(sc);
  });
}
function qrSign(job) {
  var link = gateLink(job), old = document.getElementById("gc-qrwrap"); if (old) old.remove();
  var w = document.createElement("div"); w.id = "gc-qrwrap"; w.className = "gc qrwrap";
  w.innerHTML = '<div class="qrsign"><img src="' + (GC.logo || "logo.png") + '" alt="Bassett Construction"><h2>Sign in here</h2><div class="qrjob">' + esc(job + " · " + jobName(job)) + '</div><div id="gc-qrbox" class="qrbox"></div>' +
    '<p>Scan with your phone camera to sign in. Job number: <b>' + esc(job) + '</b></p></div>' +
    '<div class="qrbtns"><button class="btn" id="gc-qrprint">Print sign</button> <button class="btn ghost" id="gc-qrclose">Close</button></div>';
  document.body.appendChild(w);
  w.querySelector("#gc-qrclose").onclick = function () { w.remove(); };
  w.onclick = function (e) { if (e.target === w) w.remove(); };
  w.querySelector("#gc-qrprint").onclick = function () { document.body.classList.add("gc-printing"); try { window.print(); } catch (e) {} setTimeout(function () { document.body.classList.remove("gc-printing"); }, 500); };
  loadQR().then(function () { new QRCode(document.getElementById("gc-qrbox"), { text: link, width: 280, height: 280, correctLevel: QRCode.CorrectLevel.M }); })
    .catch(function (e) { document.getElementById("gc-qrbox").innerHTML = '<p class="err">' + esc(e.message) + "</p>"; });
}
GC.qrSign = qrSign;

/* ---------- website feed: jobs marked "Show on website" → projects.json ---------- */
GC.projectsJson = function (jobs) {
  return (jobs || S.data.jobs || []).filter(function (j) { return j.WebPublish === "Yes"; }).map(function (j) {
    return { title: j.WebTitle || j.JobName, client: j.OwnerClient || "", location: j.Address || "", market: j.WebSector || "", status: j.WebStatus || (j.Active === "No" ? "Completed" : "In progress"), description: j.WebBlurb || "", photo: (rows(j.WebPhoto)[0] || {}).url || "" };
  });
};

/* ---------- SharePoint schema for setup.html ---------- */
/* ---------- Subs on jobs + per-job COIs ---------- */
var COVERAGES = ["General liability", "Workers' comp", "Auto", "Umbrella / excess", "Other"];
function activeJob(no) { var j = (S.data.jobs || []).find(function (x) { return x.JobNo === no; }); return !j || j.Active !== "No"; }
function onJob(job) { return (S.data.jobsubs || []).filter(function (x) { return x.JobNo === job; }); }
function jobCOIs(job, co) { return (S.data.subcois || []).filter(function (c) { return c.JobNo === job && c.Company === co; }); }
function coiStatus(r) {
  if (r.NoCOI === "Yes") return { c: "grey", t: "No COI needed" };
  var cs = jobCOIs(r.JobNo, r.Company).filter(function (c) { return c.Expires; });
  if (!cs.length) return { c: "red", t: "No COI on file" };
  var first = cs.map(function (c) { return String(c.Expires).slice(0, 10); }).sort()[0], n = days(T0, first);
  return n < 0 ? { c: "red", t: "Expired " + fd(first) } : n <= 30 ? { c: "amber", t: "Expires " + fd(first) } : { c: "green", t: "Current to " + fd(first) };
}
function subSelect(name, v, job, dis) {
  var on = onJob(job).map(function (x) { return x.Company; }).sort(), all = (S.data.subs || []).map(function (s) { return s.Company; }).filter(function (c) { return on.indexOf(c) < 0; }).sort();
  if (v && on.indexOf(v) < 0 && all.indexOf(v) < 0) all.push(v);
  var o = function (c) { return '<option value="' + esc(c) + '"' + (c === v ? " selected" : "") + ">" + esc(c) + "</option>"; };
  return '<select name="' + name + '"' + (dis || "") + '><option value=""></option><optgroup label="On this job">' + on.map(o).join("") + '</optgroup><optgroup label="Other subs">' + all.map(o).join("") + "</optgroup></select>";
}
store.remove = async function (k, rec) {
  if (!S.demo) await gx("DELETE", "sites/" + APP.site + "/lists/" + encodeURIComponent(listTitle(k)) + "/items/" + rec.id);
  S.data[k] = (S.data[k] || []).filter(function (x) { return x.id !== rec.id; });
};
VIEWS.subs = function (m) {
  if (!S.job) { listView(m, { top: '<p class="note">Pick a job at the top to see which subs are on it and track their COIs for that job. COIs decide who is on the job.</p>' }); return; }
  var job = S.job, ros = onJob(job).sort(by("Company")), canEdit = S.role !== "sub";
  var dir = (S.data.subs || []).filter(function (s) { return s.Status !== "Do not use" && !ros.some(function (x) { return x.Company === s.Company; }); }).sort(by("Company"));
  E("gc-act").innerHTML = '<button class="btn ghost" id="sb-dir">Sub directory</button>';
  E("sb-dir").onclick = function () { S.job = ""; render(); };
  var ok = ros.filter(function (r) { var s = coiStatus(r); return s.c === "green" || s.c === "grey"; }).length;
  var h = '<div class="card"><h2 class="h2" style="margin-top:0">Subs on ' + esc(job + " · " + jobName(job)) + "</h2>" +
    '<p class="mut" style="margin-top:0">' + ros.length + " on this job · " + ok + " covered or not required · " + (ros.length - ok) + " need attention. Add a COI to put a sub on the job; tick <b>No COI needed</b> for vendors, suppliers and manufacturers.</p>" +
    (canEdit ? '<div class="flt"><select id="sb-add"><option value="">Add a sub to this job…</option>' + dir.map(function (s) { return '<option value="' + esc(s.Company) + '">' + esc(s.Company + (s.Trade ? " · " + s.Trade : "")) + "</option>"; }).join("") + '<option value="__new">+ New company (not in the directory)</option></select><input id="sb-new" placeholder="New company name" style="display:none"><button class="btn" id="sb-go">Add to job</button><span id="sb-msg" class="mut"></span></div>' : "") + "</div>";
  h += '<div class="scroll"><table class="t stack sbt"><thead><tr><th>Company</th><th>COIs for this job</th><th>Status</th></tr></thead><tbody>' +
    (ros.length ? ros.map(function (r) {
      var st = coiStatus(r), cs = jobCOIs(job, r.Company).sort(by("Coverage"));
      return '<tr data-r="' + esc(r.id) + '"><td data-l="Company"><b>' + esc(r.Company) + "</b>" + (r.Trade ? '<div class="mut sm">' + esc(r.Trade) + "</div>" : "") + (canEdit ? '<div class="acts" style="margin-top:8px"><button class="btn sm" data-ac="' + esc(r.id) + '">+ COI</button><button class="btn ghost sm" data-rm="' + esc(r.id) + '">Remove</button><label class="nc"><input type="checkbox" data-nc="' + esc(r.id) + '"' + (r.NoCOI === "Yes" ? " checked" : "") + '> No COI needed</label></div>' : "") + "</td>" +
        '<td data-l="COIs">' + (cs.length ? cs.map(function (c) { var e = expiry(c.Expires), f = rows(c.Certificate)[0];
          return '<div class="coi"><span class="chip ' + e.c + '">' + esc(c.Coverage || "COI") + " · " + esc(c.Expires ? fd(c.Expires) : "no date") + "</span>" + (c.Carrier ? ' <span class="mut sm">' + esc(c.Carrier) + "</span>" : "") +
            (f ? ' <a class="coiview" href="' + esc(f.url) + '" target="_blank" rel="noopener" title="Open the certificate">&#128196; View certificate</a>' : "") + (canEdit ? ' <button class="lnk" data-dc="' + esc(c.id) + '" title="Delete this COI">✕</button>' : "") + "</div>"; }).join("") : (r.NoCOI === "Yes" ? '<span class="mut">Vendor / supplier</span>' : '<span class="mut">None yet</span>')) +
        '<div class="coiform" id="cf-' + esc(r.id) + '" style="display:none"></div></td>' +
        '<td data-l="Status"><span class="chip ' + st.c + '">' + esc(st.t) + "</span></td></tr>";
    }).join("") : '<tr><td colspan="3" class="mut empty">No subs on this job yet. Add one above.</td></tr>') + "</tbody></table></div>";
  E("gc-body").innerHTML = h;
  var byId = function (id) { return ros.find(function (x) { return String(x.id) === id; }); };
  if (E("sb-add")) {
    E("sb-add").onchange = function () { E("sb-new").style.display = this.value === "__new" ? "" : "none"; };
    E("sb-go").onclick = async function () {
      var v = E("sb-add").value, co = v === "__new" ? E("sb-new").value.trim() : v, msg = E("sb-msg");
      if (!co) { msg.textContent = "Pick a sub (or type the new company)."; return; }
      this.disabled = true; msg.textContent = "Adding…";
      try {
        var d = (S.data.subs || []).find(function (s) { return s.Company.toLowerCase() === co.toLowerCase(); });
        if (!d) { d = { Company: co, Status: "Approved", PortalAccess: "Not invited" }; await store.save("subs", d); }
        var rec = { JobNo: job, Company: d.Company, Trade: d.Trade || "", NoCOI: "No", AddedBy: S.me.name };
        await store.save("jobsubs", rec); VIEWS.subs(m); var b = E("cf-" + rec.id); if (b) openCOI(rec);
      } catch (e) { msg.textContent = "Not added: " + e.message; this.disabled = false; }
    };
  }
  function openCOI(r) {
    var box = E("cf-" + r.id); box.style.display = "";
    box.innerHTML = '<div class="flt" style="margin-top:6px"><select data-k="Coverage">' + COVERAGES.map(function (c) { return "<option>" + esc(c) + "</option>"; }).join("") + '</select>' +
      '<label class="mut sm">Expires <input type="date" data-k="Expires"></label><input data-k="Carrier" placeholder="Insurance company (optional)">' +
      '<label class="btn ghost sm" style="cursor:pointer">&#128206; Attach certificate<input type="file" accept="application/pdf,image/*" data-k="File" hidden></label><span class="mut sm" data-fn></span>' +
      '<button class="btn sm" data-sv>Save COI</button><button class="btn ghost sm" data-cx>Cancel</button><span class="mut sm" data-m></span></div>';
    var q = function (s) { return box.querySelector(s); };
    q('[data-k="File"]').onchange = function () { q("[data-fn]").textContent = this.files[0] ? this.files[0].name : ""; };
    q("[data-cx]").onclick = function () { box.style.display = "none"; };
    q("[data-sv]").onclick = async function () {
      var ex = q('[data-k="Expires"]').value, file = q('[data-k="File"]').files[0], mm = q("[data-m]");
      if (!ex) { mm.textContent = "Enter the expiration date."; return; }
      this.disabled = true; mm.textContent = file ? "Uploading certificate…" : "Saving…";
      try {
        var up = file ? [await store.upload("subcois", file)] : [];
        await store.save("subcois", { JobNo: job, Company: r.Company, Coverage: q('[data-k="Coverage"]').value, Carrier: q('[data-k="Carrier"]').value.trim(), Expires: ex, Certificate: up, AddedBy: S.me.name });
        if (r.NoCOI === "Yes") { r.NoCOI = "No"; await store.save("jobsubs", r); }
        VIEWS.subs(m);
      } catch (e) { mm.textContent = "Not saved: " + e.message; this.disabled = false; }
    };
  }
  ROOT.querySelectorAll("[data-ac]").forEach(function (b) { b.onclick = function () { openCOI(byId(b.getAttribute("data-ac"))); }; });
  ROOT.querySelectorAll("[data-nc]").forEach(function (cb) { cb.onchange = async function () { var r = byId(cb.getAttribute("data-nc")); r.NoCOI = cb.checked ? "Yes" : "No"; try { await store.save("jobsubs", r); VIEWS.subs(m); } catch (e) { alert("Not saved: " + e.message); } }; });
  ROOT.querySelectorAll("[data-rm]").forEach(function (b) { b.onclick = async function () { var r = byId(b.getAttribute("data-rm")); if (!confirm("Take " + r.Company + " off " + job + "? Their COIs for this job stay on record.")) return; try { await store.remove("jobsubs", r); VIEWS.subs(m); } catch (e) { alert("Not removed: " + e.message); } }; });
  ROOT.querySelectorAll("[data-dc]").forEach(function (b) { b.onclick = async function () { var c = (S.data.subcois || []).find(function (x) { return String(x.id) === b.getAttribute("data-dc"); }); if (!c || !confirm("Delete this " + (c.Coverage || "COI") + " for " + c.Company + "?")) return; try { await store.remove("subcois", c); VIEWS.subs(m); } catch (e) { alert("Not deleted: " + e.message); } }; });
};
/* COI problems on active jobs (compliance report + dashboard) */
function coiProblems(jobFilter) {
  var out = [];
  (S.data.jobsubs || []).forEach(function (r) {
    if (!activeJob(r.JobNo) || (jobFilter && r.JobNo !== jobFilter) || r.NoCOI === "Yes") return;
    var cs = jobCOIs(r.JobNo, r.Company);
    if (!cs.length) { out.push({ r: r, what: "COI", d: "" }); return; }
    cs.forEach(function (c) { if (c.Expires && days(T0, c.Expires) <= 30) out.push({ r: r, what: c.Coverage || "COI", d: c.Expires, c: c }); });
  });
  return out;
}
GC.schema = function () {
  var out = {};
  Object.keys(M).forEach(function (k) {
    var m = M[k]; if (!m.fields || !m.fields.length) return;
    out[k] = m.fields.map(function (f) { var c = { T: "T", M: "M", N: "N", $: "N", D: "Do", job: "T", sub: "T", emp: "T", R: "M", P: "M" }[f.t] || ("C" + f.o.join("/")); return f.n + "~" + c + (f.idx ? "*" : ""); });
  });
  return out;
};
GC.listNames = function () { var o = {}; Object.keys(M).forEach(function (k) { if (M[k].list) o[k] = M[k].list; }); return o; };

/* ---------- start ---------- */
var DEMO_ME = { owner: { name: "Ross Bassett", email: "rosss@bassettconstruction.net" }, admin: { name: "Kathy Kochanowski" }, pm: { name: "Rhet French" }, super: { name: "Gerald Pfirsch" }, sub: { name: "Beth Adair", company: "Rocky Mtn Doors & Hardware" } };
async function realSignIn() {
  MSAL = new msal.PublicClientApplication({ auth: { clientId: APP.clientId, authority: "https://login.microsoftonline.com/" + APP.tenantId, redirectUri: location.origin + location.pathname }, cache: { cacheLocation: "localStorage" } });
  window.msalInstance = MSAL; /* draft.js keeps a SharePoint copy of each draft so it opens on any device */
  try { await MSAL.handleRedirectPromise(); } catch (e) {}
  var acct = MSAL.getAllAccounts()[0];
  if (!acct) {
    if (APP.otherAccount && APP.otherAccount()) { ROOT.innerHTML = '<div class="gc"><div class="card" style="max-width:560px;margin:40px auto"><h2 class="h2" style="margin-top:0">Sign in with your Bassett account</h2><p class="mut">This browser is signed in to Microsoft as <b>' + esc(APP.otherAccount()) + '</b>, which isn\'t a Bassett account.</p><p><button class="btn" id="gc-sw">Sign in with your Bassett account</button></p><p class="mut"><a href="/subforms.html">Subcontractor? Go to the sub forms page</a></p></div></div>'; ROOT.querySelector("#gc-sw").onclick = function () { APP.switchAccount(); }; return false; }
    MSAL.loginRedirect({ scopes: SCOPES }); return false;
  }
  MSAL.setActiveAccount(acct);
  try { TOK = (await MSAL.acquireTokenSilent({ scopes: SCOPES, account: acct })).accessToken; } catch (e) { MSAL.acquireTokenRedirect({ scopes: SCOPES, account: acct }); return false; }
  var email = (acct.username || "").toLowerCase();
  S.me = { name: acct.name || email, email: email };
  var emps = await store.load("employees").catch(function () { return []; });
  var e = emps.find(function (x) { return String(x.LoginEmail || "").toLowerCase() === email; });
  var owners = (APP.owners || []).map(function (x) { return x.toLowerCase(); });
  if (owners.indexOf(email) >= 0 || (e && e.Owner === "Yes")) S.role = "owner";
  else if (e && e.PM === "Yes") S.role = "pm";
  else if (e && e.Admin === "Yes") S.role = "admin";
  else if (e && e.Foreman === "Yes") S.role = "super";
  else if (!APP.emailRe.test(email)) { location.replace("/subforms.html"); return false; } /* outside (guest) accounts only ever get the sub forms page */
  else S.role = "super";
  if (e) S.me.name = e.EmployeeName;
  return true;
}
async function boot() { render(); }
GC.mount = async function (el, o) {
  o = o || {}; ROOT = el; GC.logo = o.logo; GC.useHash = !!o.hash; GC.scroll = !!o.scroll;
  S.demo = !!o.demo || !window.APP || !APP.clientId || /[?&]demo/.test(location.search);
  var h = (o.hash && location.hash.slice(1)) || "", hq = h.split("?");
  S.mod = o.start || hq[0] || "dashboard"; S.view = "list"; S.rec = null;
  if (hq[1]) { var mj = /(?:^|&)job=([^&]*)/.exec(hq[1]); if (mj) S.job = decodeURIComponent(mj[1]); } S.role = o.role || "owner";
  try { var va = sessionStorage.getItem("vmd_auto") || ""; var mv = /^gc_draft_([a-z]+)_/.exec(va); if (mv && M[mv[1]]) { S.mod = mv[1]; sessionStorage.removeItem("vmd_auto"); } } catch (e) {}
  if (S.demo) { S.me = DEMO_ME[S.role]; return boot(); }
  ROOT.innerHTML = '<p class="mut" style="padding:24px">Signing in…</p>';
  try { if (await realSignIn()) boot(); } catch (e) { ROOT.innerHTML = '<p class="err" style="padding:24px">' + esc(e.message) + "</p>"; }
};
})();
