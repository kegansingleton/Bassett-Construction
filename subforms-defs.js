/* Bassett Construction — shared safety / QC forms for subcontractors.
   Field types: T text, M long text, D date, TM time, N number, C choice (o), CK checklist (items, answered Yes/No/N/A),
   R repeater (f = sub fields), H heading. Every form also gets: job, company, completed by, date, photos, signature. */
window.SUBFORMS = (function () {
  var YN = ["Yes", "No", "N/A"];
  return {
    hotwork: { name: "Hot Work Permit", icon: "&#128293;", blurb: "Welding, cutting, brazing, grinding or torch work.",
      fields: [
        { n: "Location", l: "Exact location / area", t: "T", req: 1 },
        { n: "WorkType", l: "Type of hot work", t: "C", o: ["Welding", "Cutting / torch", "Brazing / soldering", "Grinding", "Torch-applied roofing", "Other"], req: 1 },
        { n: "Description", l: "Work description", t: "M", req: 1 },
        { n: "Start", l: "Permit start time", t: "TM" }, { n: "End", l: "Permit expires", t: "TM" },
        { n: "Checks", l: "Before work starts", t: "CK", items: [
          "Fire extinguisher (charged, correct type) within 10 ft",
          "Combustibles moved 35 ft away or covered with fire-resistant covers",
          "Floors swept; combustible floors wet down or covered",
          "Wall / floor openings within 35 ft covered",
          "Combustible walls, ceilings and roofs protected",
          "Sprinklers / fire alarm in service (or impairment notice issued)",
          "No flammable vapors present; air tested where required",
          "Ventilation adequate for fumes",
          "Cylinders secured upright; hoses, regulators and torches inspected",
          "PPE in use (hood / shield, gloves, FR clothing, eye protection)",
          "Fire watch assigned for the work and after it ends"] },
        { n: "FireWatch", l: "Fire watch name", t: "T", req: 1 },
        { n: "WatchMinutes", l: "Fire watch required after work ends (minutes)", t: "N" }],
      close: [
        { n: "WorkEnded", l: "Hot work ended (time)", t: "TM", req: 1 },
        { n: "FireWatchEnd", l: "Fire watch ended (time)", t: "TM", req: 1 },
        { n: "FinalCheck", l: "Final inspection of area done by", t: "T", req: 1 },
        { n: "CloseChecks", l: "Before closing the permit", t: "CK", req: 1, items: [
          "Area and spaces on the other side of walls/floors checked — no smoldering or heat",
          "Fire watch kept for the full required time after work stopped",
          "Torches and equipment shut off; cylinder valves closed",
          "Fire extinguisher returned / ready"] },
        { n: "CloseNotes", l: "Notes", t: "M" }] },

    firestop: { name: "Firestop Inspection Log", icon: "&#129519;", blurb: "Penetration-by-penetration firestop record.",
      fields: [
        { n: "Level", l: "Floor / level", t: "T" }, { n: "Area", l: "Area / grid", t: "T" },
        { n: "Penetrations", l: "Penetrations", t: "R", min: 1, f: [
          { n: "Location", l: "Room / location", t: "T" }, { n: "Rating", l: "Assembly rating (hr)", t: "T" },
          { n: "Assembly", l: "Wall / floor type", t: "C", o: ["Gypsum wall", "Concrete / CMU wall", "Concrete floor", "Wood floor", "Other"] },
          { n: "Penetrant", l: "Penetrant (pipe, conduit, duct…)", t: "T" }, { n: "Size", t: "T" },
          { n: "System", l: "UL / tested system #", t: "T" }, { n: "Product", t: "T" },
          { n: "Status", t: "C", o: ["Installed", "Ready for inspection", "Passed", "Failed / redo"] }] }] },

    equipment: { name: "Equipment Pre-Use Inspection", icon: "&#128679;", blurb: "Daily check before operating lifts, forklifts and machines.",
      fields: [
        { n: "EquipType", l: "Equipment", t: "C", o: ["Scissor lift", "Boom lift", "Forklift / telehandler", "Skid steer", "Excavator / backhoe", "Other"], req: 1 },
        { n: "MakeModel", l: "Make / model", t: "T" }, { n: "Unit", l: "Unit # / serial", t: "T" }, { n: "Hours", l: "Hour meter", t: "N" },
        { n: "Operator", l: "Operator name", t: "T", req: 1 },
        { n: "Trained", l: "Operator trained / certified on this equipment", t: "C", o: ["Yes", "No"], req: 1 },
        { n: "Checks", l: "Inspection", t: "CK", items: [
          "Operating and emergency controls work", "Fluid levels OK, no leaks", "Tires / tracks in good condition",
          "Guardrails, gates and platform OK", "Horn, alarms and lights work", "Brakes and steering work",
          "Forks, bucket or attachments secure and undamaged", "Decals, load chart and manual present",
          "Battery / charger / fuel system OK", "Fall-protection anchorage OK (aerial lifts)", "Area checked for overhead lines and holes"] },
        { n: "Result", l: "Result", t: "C", o: ["Safe to operate", "Tagged out — do not use"], req: 1 },
        { n: "Defects", l: "Defects found / action taken", t: "M" }] },

    confined: { name: "Confined Space Entry Permit", icon: "&#128371;", blurb: "Permit-required confined space entry.",
      fields: [
        { n: "Space", l: "Space / location", t: "T", req: 1 }, { n: "Purpose", l: "Purpose of entry", t: "M", req: 1 },
        { n: "Start", l: "Entry start", t: "TM" }, { n: "End", l: "Permit expires", t: "TM" },
        { n: "Supervisor", l: "Entry supervisor", t: "T", req: 1 }, { n: "Attendant", l: "Attendant", t: "T", req: 1 },
        { n: "Entrants", l: "Authorized entrants", t: "R", min: 1, f: [{ n: "Name", t: "T" }, { n: "TimeIn", l: "Time in", t: "TM" }, { n: "TimeOut", l: "Time out", t: "TM" }] },
        { n: "Hazards", l: "Hazards present", t: "CK", items: ["Oxygen deficiency / enrichment", "Flammable atmosphere", "Toxic atmosphere", "Engulfment", "Mechanical / moving parts", "Electrical", "Configuration (entrapment)"] },
        { n: "Tests", l: "Atmospheric tests", t: "R", min: 1, f: [{ n: "Time", t: "TM" }, { n: "O2", l: "O₂ %", t: "N" }, { n: "LEL", l: "LEL %", t: "N" }, { n: "CO", l: "CO ppm", t: "N" }, { n: "H2S", l: "H₂S ppm", t: "N" }, { n: "By", l: "Tested by", t: "T" }] },
        { n: "Controls", l: "Controls in place", t: "CK", items: ["Energy isolated / locked out", "Lines blanked or disconnected", "Continuous ventilation", "Continuous monitoring", "Communication between entrant and attendant", "Retrieval equipment / tripod in place", "Rescue plan and rescue service confirmed"] },
        { n: "Rescue", l: "Rescue service and phone", t: "T" }],
      close: [
        { n: "AllOut", l: "All entrants out and accounted for (time)", t: "TM", req: 1 },
        { n: "Reason", l: "Permit closed because", t: "C", o: ["Work complete", "Conditions changed / cancelled", "Permit time expired"], req: 1 },
        { n: "CloseChecks", l: "Close-out", t: "CK", req: 1, items: ["Equipment and tools removed from space", "Space secured / covers replaced", "Isolations removed or handed off", "Any problems reported to Bassett"] },
        { n: "CloseNotes", l: "Notes / problems encountered", t: "M" }] },

    excavation: { name: "Excavation / Trench Daily Inspection", icon: "&#9935;", blurb: "Competent person's daily trench inspection.",
      fields: [
        { n: "Location", t: "T", req: 1 }, { n: "Depth", l: "Depth (ft)", t: "N" }, { n: "Width", l: "Width (ft)", t: "N" },
        { n: "Soil", l: "Soil type", t: "C", o: ["Stable rock", "Type A", "Type B", "Type C"] },
        { n: "Protection", l: "Protective system", t: "C", o: ["Sloping", "Benching", "Shoring", "Trench box / shield", "None — under 5 ft and not hazardous"] },
        { n: "CompetentPerson", l: "Competent person", t: "T", req: 1 }, { n: "Ticket", l: "811 locate ticket #", t: "T" },
        { n: "Checks", l: "Inspection", t: "CK", items: [
          "Utilities located and marked", "Spoils and equipment at least 2 ft from edge", "Ladder / ramp within 25 ft of workers (4 ft+ deep)",
          "No water accumulation (or controlled)", "No cracks, bulging or sloughing", "Adjacent structures and roads stable",
          "Protective system in good condition and used correctly", "Barricades / fall protection at edges",
          "Atmosphere tested where a hazard may exist (4 ft+)", "Inspected after rain or any change in conditions"] },
        { n: "Corrective", l: "Corrective action taken", t: "M" }] },

    loto: { name: "Lockout / Tagout Record", icon: "&#128274;", blurb: "Energy isolation before servicing equipment.",
      fields: [
        { n: "Equipment", l: "Equipment / system", t: "T", req: 1 }, { n: "Reason", l: "Work being done", t: "M" },
        { n: "Energy", l: "Energy sources", t: "CK", items: ["Electrical", "Hydraulic", "Pneumatic", "Mechanical / stored spring", "Thermal", "Chemical", "Gravity"] },
        { n: "Points", l: "Isolation points", t: "R", min: 1, f: [{ n: "Point", l: "Isolation point", t: "T" }, { n: "Device", l: "Lock / device", t: "T" }, { n: "Lock", l: "Lock #", t: "T" }, { n: "AppliedBy", l: "Applied by", t: "T" }] },
        { n: "Verified", l: "Zero energy verified (try-start / test)", t: "C", o: ["Yes", "No"], req: 1 }],
      close: [
        { n: "ReleasedBy", l: "Locks removed by", t: "T", req: 1 }, { n: "ReleaseTime", l: "Release time", t: "TM", req: 1 },
        { n: "CloseChecks", l: "Before re-energizing", t: "CK", req: 1, items: ["Work complete; tools and materials removed", "Guards and covers replaced", "All personnel clear", "Affected employees notified"] },
        { n: "CloseNotes", l: "Notes", t: "M" }] },

    ladder: { name: "Ladder & Scaffold Inspection", icon: "&#129692;", blurb: "Pre-use check of ladders and scaffolds.",
      fields: [
        { n: "Kind", l: "Inspecting", t: "C", o: ["Ladder", "Scaffold"], req: 1 }, { n: "Location", t: "T" }, { n: "Tag", l: "ID / tag #", t: "T" },
        { n: "Checks", l: "Inspection", t: "CK", items: [
          "Correct type and duty rating for the job", "Rails, rungs, steps free of damage", "Feet / base plates / mudsills in place",
          "Spreaders lock; ladder set at 4:1 and extends 3 ft above landing", "Scaffold erected under a competent person",
          "Plumb, level and braced", "Fully planked; planks overlap and secured", "Guardrails, midrails and toe boards installed",
          "Safe access (ladder / stair) provided", "Tied in where required", "Tag status posted"] },
        { n: "TagColor", l: "Tag status", t: "C", o: ["Green — safe", "Yellow — special precautions", "Red — do not use", "N/A (ladder)"] },
        { n: "Notes", t: "M" }] },

    jha: { name: "Pre-Task Plan (JHA)", icon: "&#128203;", blurb: "Daily task hazard analysis with crew sign-on.",
      fields: [
        { n: "Task", l: "Task / activity", t: "T", req: 1 }, { n: "CrewSize", l: "Crew size", t: "N" },
        { n: "Steps", l: "Steps, hazards and controls", t: "R", min: 1, f: [{ n: "Step", t: "T" }, { n: "Hazard", t: "T" }, { n: "Control", t: "T" }] },
        { n: "PPE", l: "PPE required", t: "CK", items: ["Hard hat", "Safety glasses", "Hi-vis", "Gloves", "Hearing protection", "Respirator", "Fall protection", "Face shield"] },
        { n: "Permits", l: "Permits required", t: "CK", items: ["Hot work", "Confined space", "Excavation", "LOTO", "Crane / rigging lift plan", "None"] },
        { n: "Crew", l: "Crew sign-on", t: "R", min: 1, f: [{ n: "Name", t: "T" }] }] },

    prepour: { name: "Concrete Pre-Pour Checklist", icon: "&#127959;", blurb: "QC sign-off before placing concrete.",
      fields: [
        { n: "PourId", l: "Pour location / ID", t: "T", req: 1 }, { n: "Mix", l: "Mix design", t: "T" }, { n: "Volume", l: "Volume (CY)", t: "N" }, { n: "PourDate", l: "Planned pour date", t: "D" },
        { n: "Checks", l: "Checklist", t: "CK", items: [
          "Forms aligned, braced and clean", "Dimensions and elevations checked to drawings", "Rebar size, spacing and cover per drawings",
          "Chairs / supports and ties in place", "Embeds, sleeves and anchor bolts set", "MEP rough-in inspected and signed off",
          "Vapor barrier installed and taped", "Subgrade compacted and tested", "Special inspection / agency notified",
          "Testing lab scheduled", "Hot / cold weather plan in place", "Pump / truck access confirmed"] },
        { n: "Signoffs", l: "Trade sign-offs", t: "R", f: [{ n: "Trade", t: "T" }, { n: "Name", t: "T" }, { n: "OK", l: "OK to pour", t: "C", o: ["Yes", "No"] }] }] }
  };
})();
