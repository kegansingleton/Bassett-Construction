/* Talk to fill out — one question at a time, by voice, on top of the portal's existing forms.
   It only fills in the same boxes a person would type in. It NEVER submits: the person looks it over and taps Submit.
   No AI service, no cost: the phone's own browser turns speech into text and reads the questions aloud.

   Adding a form: add an entry to FORMS below (page name → steps). GC tools (gc.html) build their steps from gc.js by themselves.
   Step: {id, q, l, t, req, confirm, always, quiet, when(), check(v), opts/alias, dir}
     t: text | long | num | money | int | date | time | when | choice | unit | photo
     confirm  ask even when the box is already filled in ("Truck is Unit 14. Right?")
     quiet    don't read the answer back out loud (medical details)
   Rule: never guess silently. A reading that doesn't fit is asked again. */
(function () {
  if (window.Talk) return;

  /* ============================== 1. understanding what was said ============================== */
  var ONES = { zero: 0, oh: 0, o: 0, one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9 };
  var TEENS = { ten: 10, eleven: 11, twelve: 12, thirteen: 13, fourteen: 14, fifteen: 15, sixteen: 16, seventeen: 17, eighteen: 18, nineteen: 19 };
  var TENS = { twenty: 20, thirty: 30, forty: 40, fourty: 40, fifty: 50, sixty: 60, seventy: 70, eighty: 80, ninety: 90 };
  var SOUNDS = { to: "2", too: "2", "for": "4", fore: "4", won: "1", ate: "8", tree: "3", tin: "10" };  /* only when it's the whole answer */
  function own(o, k) { return Object.prototype.hasOwnProperty.call(o, k); }
  function isNumWord(w) { return /^\d+$/.test(w) || own(ONES, w) || own(TEENS, w) || own(TENS, w) || /^(hundred|thousand|grand)$/.test(w); }

  /* a run of number words with no "point" in it → digits as a string. "eighty four two thirteen" and "84 213" → "84213" */
  function joinRun(ws) {
    var k = -1; ws.forEach(function (w, i) { if (w === "thousand" || w === "grand") k = i; });
    if (k >= 0) { var hi = k ? joinRun(ws.slice(0, k)) : "1", lo = ws.length > k + 1 ? joinRun(ws.slice(k + 1)) : "0"; return lo.length > 3 ? null : hi === null ? null : String(+hi * 1000 + +lo); }
    var h = ws.indexOf("hundred");
    if (h >= 0) { var a = h ? joinRun(ws.slice(0, h)) : "1", b = ws.length > h + 1 ? joinRun(ws.slice(h + 1)) : "0"; return a === null || b === null || b.length > 2 ? null : String(+a * 100 + +b); }
    var out = "";
    for (var i = 0; i < ws.length; i++) { var w = ws[i];
      if (/^\d+$/.test(w)) out += w;
      else if (own(TENS, w)) { var n = ws[i + 1]; if (n && ((own(ONES, n) && ONES[n] > 0) || /^[1-9]$/.test(n))) { out += TENS[w] + (own(ONES, n) ? ONES[n] : +n); i++; } else out += TENS[w]; }
      else if (own(TEENS, w)) out += TEENS[w];
      else if (own(ONES, w)) out += ONES[w];
      else return null; }
    return out;
  }
  /* → {n:Number} or {err:"…"} */
  function parseNumber(text, kind) {
    var s = String(text || "").toLowerCase().trim().replace(/[.!?]+$/, "");
    if (own(SOUNDS, s)) s = SOUNDS[s];
    var neg = /^(minus|negative|-\s*\d)/.test(s) || /\bbelow( zero)?$/.test(s);
    s = s.replace(/[$%°#]/g, " ").replace(/(\d),(?=\d{3}(\D|$))/g, "$1").replace(/(\d)\s*k\b/g, "$1 thousand").replace(/\ba (hundred|thousand|grand)\b/g, "one $1");
    s = s.replace(/\b(?:and )?(?:a|one) half\b/g, " point 5 ").replace(/(\d)\.(\d)/g, "$1 point $2").replace(/(^|\s)\.(\d)/g, "$1 point $2");
    if (kind === "money") s = s.replace(/\b(dollars?|bucks)\b(?:\s+and)?\s+(.+?)\s+cents?\b/, function (m, d, c) { var r = joinRun(c.split(/[\s-]+/)); return r === null ? m : " point " + ("0" + r).slice(-2); });
    var ws = s.replace(/[^a-z0-9]+/g, " ").trim().split(" "), runs = [], cur = [];
    ws.forEach(function (w, i) {
      if (isNumWord(w) || w === "point" || w === "dot") cur.push(w === "dot" ? "point" : w);
      else if (w === "and" && cur.length && isNumWord(ws[i + 1] || "") && /^(hundred|thousand|grand)$/.test(cur[cur.length - 1])) return;
      else if (cur.length) { runs.push(cur); cur = []; } });
    if (cur.length) runs.push(cur);
    runs = runs.filter(function (r) { return !(r.length === 1 && (r[0] === "o" || r[0] === "oh" || r[0] === "point")); });
    if (!runs.length) return { err: "I didn't hear a number." };
    if (runs.length > 1) return { err: "I heard more than one number. Just say the one." };
    var r = runs[0], p = r.indexOf("point"), v;
    if (p >= 0) { var a = p ? joinRun(r.slice(0, p)) : "0", b = joinRun(r.slice(p + 1).filter(function (w) { return w !== "point"; })); if (a === null || !b || r.lastIndexOf("point") !== p) return { err: "I didn't catch that number." }; v = parseFloat(a + "." + b); }
    else { var d = joinRun(r); if (d === null) return { err: "I didn't catch that number." };
      /* "seventy eight forty" for a price is $78.40 */
      if (kind === "money" && r.length > 1 && d.length >= 4 && !r.some(function (w) { return /^(hundred|thousand|grand)$/.test(w); })) { var last = joinRun(r.slice(-1)), two = r.length > 2 ? joinRun(r.slice(-2)) : null; if ((last && last.length === 2 && +last >= 10) || (two && two.length === 2)) d = d.slice(0, -2) + "." + d.slice(-2); }
      v = parseFloat(d); }
    if (isNaN(v)) return { err: "I didn't catch that number." };
    if (kind === "int" && v !== Math.round(v)) v = Math.round(v);
    return { n: neg ? -v : v };
  }

  function pad(n) { return (n < 10 ? "0" : "") + n; }
  function iso(d) { return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); }
  var MON = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
  var DOW = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"];
  var ORD = { first: 1, second: 2, third: 3, fourth: 4, fifth: 5, sixth: 6, seventh: 7, eighth: 8, ninth: 9, tenth: 10, eleventh: 11, twelfth: 12, thirteenth: 13, fourteenth: 14, fifteenth: 15, sixteenth: 16, seventeenth: 17, eighteenth: 18, nineteenth: 19, twentieth: 20, thirtieth: 30 };
  /* dir: "past" (it already happened) or "future" (needed by). Decides which Friday "Friday" is. */
  function parseDate(text, dir, now) {
    now = now || new Date(); var d = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    var s = " " + String(text || "").toLowerCase().replace(/[.,]/g, " ").replace(/(\d)(st|nd|rd|th)\b/g, "$1").replace(/\s+/g, " ").trim() + " ", m, i;
    function plus(n) { var x = new Date(d); x.setDate(x.getDate() + n); return { v: iso(x) }; }
    if (/ day after tomorrow /.test(s)) return plus(2);
    if (/ day before yesterday /.test(s)) return plus(-2);
    if (/ (today|now|this morning|this afternoon|tonight) /.test(s)) return plus(0);
    if (/ tomorrow /.test(s)) return plus(1);
    if (/ (yesterday|last night) /.test(s)) return plus(-1);
    s = s.replace(/ (twenty|thirty)[ -](first|second|third|fourth|fifth|sixth|seventh|eighth|ninth) /g, function (x, a, b) { return " " + (TENS[a] + ORD[b]) + " "; });
    s = s.replace(/[a-z]+/g, function (w) { return own(ORD, w) ? String(ORD[w]) : w; });
    if ((m = / (\d+|[a-z]+) (day|week)s?( ago)? /.exec(s)) && !/ (next|last|this) (day|week) /.test(s)) { var pn = m[1] === "a" ? { n: 1 } : parseNumber(m[1]); if (!pn.err) return plus((m[3] ? -1 : 1) * pn.n * (m[2] === "week" ? 7 : 1)); }
    function make(y, mo, da, saidYear) { if (mo < 0 || mo > 11 || da < 1 || da > 31) return null; var x = new Date(y, mo, da); if (x.getMonth() !== mo) return null;
      if (!saidYear) { var diff = Math.round((x - d) / 864e5); if (dir === "past" && diff > 0) x = new Date(y - 1, mo, da); else if (dir !== "past" && diff < -60) x = new Date(y + 1, mo, da); }
      return { v: iso(x) }; }
    if ((m = /(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{2,4}))?/.exec(s))) return make(m[3] ? (+m[3] < 100 ? 2000 + +m[3] : +m[3]) : d.getFullYear(), +m[1] - 1, +m[2], !!m[3]) || { err: "I didn't catch that date." };
    for (i = 0; i < 12; i++) { m = new RegExp(" (" + MON[i] + "|" + MON[i].slice(0, 3) + "|" + MON[i].slice(0, 4) + ")(?: the)? ([a-z0-9]+(?: [a-z]+)?)?").exec(s); if (!m || !m[2]) continue;
      var yr = / (20\d\d) /.exec(s), dm = /^\d+/.exec(m[2]), dn = dm ? { n: +dm[0] } : parseNumber(m[2]); if (dn.err) continue;
      return make(yr ? +yr[1] : d.getFullYear(), i, dn.n, !!yr) || { err: "I didn't catch that date." }; }
    for (i = 0; i < 7; i++) if (new RegExp(" (" + DOW[i] + "|" + DOW[i].slice(0, 3) + ") ").test(s)) { var k = i - d.getDay(); if (dir === "past" || / last /.test(s)) { if (k > 0 || (k === 0 && / last /.test(s))) k -= 7; } else if (k < 0 || (k === 0 && / next /.test(s))) k += 7; return plus(k); }
    if ((m = /^ (?:the )?(\d{1,2}) $/.exec(s))) { var x = new Date(d.getFullYear(), d.getMonth(), +m[1]); if (+m[1] >= 1 && x.getMonth() === d.getMonth()) { if (dir === "past" && x > d) x = new Date(d.getFullYear(), d.getMonth() - 1, +m[1]); else if (dir !== "past" && x < d) x = new Date(d.getFullYear(), d.getMonth() + 1, +m[1]); if (x.getDate() === +m[1]) return { v: iso(x) }; } }
    return { err: "I didn't catch the date. Try something like “yesterday” or “December 28.”" };
  }
  function parseTime(text, now) {
    var s = " " + String(text || "").toLowerCase().replace(/([ap])\.?\s?m\b\.?/g, " $1m ").replace(/[.,]/g, " ").replace(/o'?clock/g, " ").replace(/\s+/g, " ").trim() + " ", h, mi = 0, m;
    if (/ (right now|just now|now) /.test(s)) { now = now || new Date(); return { v: pad(now.getHours()) + ":" + pad(now.getMinutes()) }; }
    if (/ noon /.test(s)) return { v: "12:00" }; if (/ midnight /.test(s)) return { v: "00:00" };
    var ap = / am | in the morning /.test(s) ? "am" : / pm | in the (afternoon|evening) | at night /.test(s) ? "pm" : "";
    function wd(w) { var p = parseNumber(w); return p.err ? null : p.n; }
    if ((m = / (half|quarter) (past|after) ([a-z0-9]+) /.exec(s))) { h = wd(m[3]); mi = m[1] === "half" ? 30 : 15; }
    else if ((m = / quarter (to|till|til) ([a-z0-9]+) /.exec(s))) { h = wd(m[2]); if (h !== null) { h = h === 1 ? 12 : h - 1; mi = 45; } }
    else if ((m = /(\d{1,2}):(\d{2})/.exec(s))) { h = +m[1]; mi = +m[2]; }
    else if ((m = / (\d{1,2})(\d{2}) /.exec(s))) { h = +m[1]; mi = +m[2]; }
    else { var ws = s.trim().split(/[ -]/).filter(isNumWord); if (!ws.length) return { err: "I didn't catch the time. Try “2:30 PM.”" }; h = wd(ws[0]); if (ws.length > 1) mi = +joinRun(ws.slice(1)); }
    if (h === null || h > 23 || mi > 59 || isNaN(mi)) return { err: "I didn't catch the time. Try “2:30 PM.”" };
    if (ap === "pm" && h < 12) h += 12; else if (ap === "am" && h === 12) h = 0; else if (!ap && h >= 1 && h <= 5) h += 12;   /* nobody said AM/PM: 1–5 means afternoon; it's read back either way */
    return { v: pad(h) + ":" + pad(mi) };
  }

  /* ---------- picking from a list ---------- */
  var SMALL = /^(the|a|an|at|it|its|is|was|on|in|of|for|job|jobs|site|number|my|his|her|that|would|be|i|think|um|uh|and|with|to|from)$/;
  function lev(a, b) { if (Math.abs(a.length - b.length) > 2) return 3; var p = [], i, j; for (j = 0; j <= b.length; j++) p[j] = j; for (i = 1; i <= a.length; i++) { var q = [i]; for (j = 1; j <= b.length; j++) q[j] = Math.min(p[j] + 1, q[j - 1] + 1, p[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); p = q; } return p[b.length]; }
  function norm(s) { /* lower case, number words to digits, no punctuation */
    var ws = String(s || "").toLowerCase().replace(/['’]/g, "").replace(/[^a-z0-9]+/g, " ").trim().split(" "), out = [], run = [];
    function flush() { if (!run.length) return; var j = joinRun(run); out.push(j === null ? run.join(" ") : j); run = []; }
    ws.forEach(function (w) { if (isNumWord(w) && w !== "o") run.push(w); else { flush(); if (w) out.push(w); } }); flush(); return out.join(" "); }
  function wordHit(w, list) { return list.some(function (x) { return x === w || (w.length >= 4 && x.length >= 4 && (x.indexOf(w) === 0 || w.indexOf(x) === 0)) || (!/\d/.test(w + x) && w.length >= 4 && lev(w, x) <= (w.length >= 7 ? 2 : 1)); }); }
  /* opts: [{v,l,a:[other names]}] → {o} one clear match, {some:[…]} several, or {} */
  function pick(text, opts) {
    var t = norm(text); if (!t) return {};
    var names = opts.map(function (o) { return [norm(o.l), norm(o.v)].concat((o.a || []).map(norm)).filter(Boolean); });
    var ex = opts.filter(function (o, i) { return names[i].indexOf(t) >= 0; }); if (ex.length === 1) return { o: ex[0] };
    if (/^(yes|yeah|yep|yup|sure|correct|affirmative)\b/.test(t)) { ex = opts.filter(function (o) { return o.v === "Yes"; }); if (ex.length) return { o: ex[0] }; }
    if (/^(no|nope|nah|negative)$/.test(t)) { ex = opts.filter(function (o) { return o.v === "No" || o.v === "None"; }); if (ex.length === 1) return { o: ex[0] }; }
    var digits = t.replace(/\D/g, "");
    if (digits.length >= 3) { ex = opts.filter(function (o) { return String(o.v).replace(/\D/g, "") === digits; }); if (ex.length === 1) return { o: ex[0] }; }
    if (/\b(not|isnt|wasnt)\b/.test(t)) return {};            /* "not clear" is never "Clear" */
    /* the whole name was said somewhere in the answer: keep the longest one */
    var inside = []; opts.forEach(function (o, i) { var L = 0; names[i].forEach(function (n) { if (n.length > 1 && (" " + t + " ").indexOf(" " + n + " ") >= 0) L = Math.max(L, n.length); }); if (L) inside.push({ o: o, L: L }); });
    if (inside.length) { inside.sort(function (a, b) { return b.L - a.L; }); if (inside.length === 1 || inside[0].L > inside[1].L) return { o: inside[0].o }; }
    var tw = t.split(" ").filter(function (w) { return !SMALL.test(w); }); if (!tw.length) return {};
    var sc = opts.map(function (o, i) { var best = 0; names[i].forEach(function (n) { var nw = n.split(" "); var h = tw.length > 1 && wordHit(tw.join(""), nw) ? tw.length : tw.filter(function (w) { return wordHit(w, nw); }).length;   /* "west cliff" = Westcliffe */ best = Math.max(best, h / tw.length + (h / nw.length) * 0.1); }); return { o: o, s: best }; }).filter(function (x) { return x.s >= 0.5; }).sort(function (a, b) { return b.s - a.s; });
    if (!sc.length) return {};
    if (sc[0].s >= 0.6 && (sc.length === 1 || sc[0].s - sc[1].s >= 0.2)) return { o: sc[0].o };
    return { some: sc.slice(0, 5).map(function (x) { return x.o; }) };
  }
  function tidy(s) { s = String(s || "").replace(/\s+/g, " ").trim(); return s ? s.charAt(0).toUpperCase() + s.slice(1) : ""; }
  function isYes(t) { return /^(yes|yeah|yep|yup|yes sir|correct|right|thats right|that is right|sure|keep it|use it|ok|okay|good|looks good|affirmative|uh huh)$/.test(norm(t)); }
  function isNo(t) { return /^(no|nope|nah|none|nothing|no more|negative|not today|no thanks|thats it|thats all|done)$/.test(norm(t)); }

  /* ============================== 2. the forms ============================== */
  function $(id) { return document.getElementById(id); }
  function shown(id) { var e = $(id); return !!e && e.style.display !== "none"; }
  function commas(n) { return Number(n).toLocaleString("en-US"); }
  function btnGroup(box, attr, on) { /* tap-to-pick buttons rather than a dropdown */
    return { list: function () { return Array.prototype.map.call($(box).querySelectorAll("[" + attr + "]"), function (b) { return { v: b.getAttribute(attr), l: b.textContent.trim() }; }); },
      get: function () { var b = $(box).querySelector("[" + attr + "]." + on); return b ? b.getAttribute(attr) : ""; },
      set: function (v) { if (this.get() === v) return; Array.prototype.forEach.call($(box).querySelectorAll("[" + attr + "]"), function (b) { if (b.getAttribute(attr) === v) b.click(); }); } }; }
  function thumbs(box) { return function () { return $(box).querySelectorAll("img").length; }; }
  function slot(k, q, l) { return { t: "photo", q: q, l: l, one: 1, tap: function () { $("slotCam").removeAttribute("multiple"); window.CUR_SLOT = k; $("slotCam").click(); }, count: function () { return window.SHOT && window.SHOT[k] ? 1 : 0; } }; }

  var FORMS = {
    vehicle: { title: "Fuel report", at: "#app", submit: "submitBtn", note: function () { return shown("calc") ? $("calc").innerText : ""; }, steps: [
      { id: "vehicle", l: "Truck", q: "What truck are you in? Say the unit number or the plate.", t: "unit", req: 1, confirm: 1, list: "vehlist" },
      { id: "vmake", l: "Make", q: "That truck isn't on the fleet list yet. What make is it?", t: "choice", req: 1, alias: { Chevrolet: ["chevy"], Ram: ["dodge"], "Mercedes-Benz": ["mercedes", "sprinter"] }, when: function () { return shown("ymmBox"); } },
      { id: "vmodel", l: "Model", q: "What model? Like F-150 or 2500.", t: "text", req: 1, when: function () { return shown("ymmBox"); } },
      { id: "driver", l: "Driver", q: "Who's driving?", t: "text", req: 1 },
      { id: "fdate", l: "Date", q: "What day was the fill-up?", t: "date", dir: "past", req: 1 },
      { id: "miles", l: "Mileage", q: "What's the mileage on the odometer?", t: "int", unit: "miles", req: 1, check: function (v) {
          var L = window.lastFor ? window.lastFor($("vehicle").value) : null; if (!L || !L.miles) return v < 100 ? commas(v) + " miles sounds low." : "";
          return v < L.miles ? commas(v) + " is lower than the last fill-up, which was " + commas(L.miles) + "." : v - L.miles > 1500 ? commas(v) + " is " + commas(v - L.miles) + " miles since the last fill-up." : ""; } },
      slot("odo", "Take a picture of the odometer.", "Odometer photo"),
      { id: "oildue", l: "Oil change due at", q: "What mileage is on the oil change sticker? Say skip if it hasn't changed.", t: "int", unit: "miles" },
      slot("oil", "Take a picture of the oil change sticker.", "Oil sticker photo"),
      { id: "gallons", l: "Gallons", q: "How many gallons did you put in?", t: "num", unit: "gallons", req: 1, check: function (v) { return v > 80 ? commas(v) + " gallons is more than the form will take. If the pump says something like 24 point 5, say the word “point.”" : ""; }, hard: 1 },
      { id: "total", l: "Total", q: "What was the total cost?", t: "money", req: 1, check: function (v) { var g = parseFloat($("gallons").value); if (!g) return ""; var p = v / g; return p < 1.5 || p > 8 ? "$" + v.toFixed(2) + " works out to $" + p.toFixed(2) + " a gallon." : ""; } },
      slot("pump", "Take a picture of the pump, with the gallons and price showing.", "Pump photo"),
      slot("rcpt", "Take a picture of the whole receipt.", "Receipt photo"),
      { id: "station", l: "Station", q: "Which station, and where?", t: "text" },
      { t: "photo", l: "Exterior photos", q: "Any damage, tires or walk-around photos to add? Take them now, or say no.", tap: function () { $("exCam").click(); }, count: thumbs("thumbs") },
      { id: "notes", l: "Notes", q: "Anything the office should know? Warning lights, damage, tires?", t: "long" }] },

    closecall: { title: "Close-call report", at: "#formView", submit: "submitBtn", steps: [
      { id: "worker", l: "Worker", q: "Who had the close call?", t: "text", req: 1, confirm: 1 },
      { id: "ccDate", l: "Date", q: "What day did it happen?", t: "date", dir: "past", req: 1, confirm: 1 },
      { id: "site", l: "Jobsite", q: "Which job?", t: "pick", list: "joblist" },
      { id: "sup", l: "Supervisor", q: "Who's the supervisor?", t: "text" },
      { id: "accType", l: "Type of hazard", q: "What kind of hazard or close call was it? Just a few words.", t: "text" },
      { id: "incDetails", l: "What happened", q: "Tell me what happened, or could have happened, and what would prevent it.", t: "long" },
      { ask: 1, key: "hurt", l: "Was anyone hurt?", q: "Was anyone hurt at all, even if it was handled on site?" },
      { id: "injType", l: "Type of injury", q: "What type of injury?", t: "text", quiet: 1, when: function () { return ANS.hurt === "Yes"; } },
      { id: "bodyPart", l: "Body part", q: "What part of the body?", t: "text", quiet: 1, when: function () { return ANS.hurt === "Yes"; } },
      { id: "injDetails", l: "Injury details", q: "How did the injury happen, and how was it handled?", t: "long", quiet: 1, when: function () { return ANS.hurt === "Yes"; } }] },

    incident: { title: "Incident report", at: "#pForm", submit: "submitBtn", first: "If someone needs help right now, call 911 first.", steps: [
      { t: "choice", l: "Kind of incident", q: "What kind of incident is it?", req: 1, box: btnGroup("types", "data-v", "on"), alias: { Injury: ["hurt", "injured"], Illness: ["sick"], "Property damage": ["damage"], "Vehicle accident": ["wreck", "car accident", "truck accident", "crash"], "Environmental / spill": ["spill", "leak", "environmental"] } },
      { id: "iDate", l: "Date", q: "What day did it happen?", t: "date", dir: "past", req: 1, confirm: 1 },
      { id: "iTime", l: "Time", q: "About what time?", t: "time", confirm: 1 },
      { id: "job", l: "Job", q: "Which job?", t: "choice", req: 1, alias: { Shop: ["yard", "office", "shop", "no job"] } },
      { id: "iLoc", l: "Location on site", q: "Where exactly on the site?", t: "text" },
      { id: "pPick", l: "Person involved", q: "Who was involved? If they don't work for Bassett, say someone else.", t: "choice", label: { __other: "Someone else (not a Bassett employee)" }, alias: { __other: ["someone else", "somebody else", "not an employee", "other"] } },
      { id: "pOther", l: "Name and company", q: "What's their name, and what company are they with?", t: "text", req: 1, when: function () { return shown("pOtherWrap"); } },
      { id: "pTitle", l: "Job title", q: "What's their job title?", t: "text" },
      { id: "iDesc", l: "What happened", q: "Tell me what happened, in order.", t: "long", req: 1 },
      { id: "iAct", l: "Just before", q: "What were they doing just before?", t: "long" },
      { id: "iBody", l: "Body part", q: "What part of the body was hurt?", t: "choice", req: 1, quiet: 1, alias: { "Finger(s)": ["finger", "fingers", "thumb"], "Eye(s)": ["eye", "eyes"], "Ear(s)": ["ear", "ears"], "Toe(s)": ["toe", "toes"], Abdomen: ["stomach", "belly"] }, when: function () { return shown("injCard"); } },
      { id: "iNature", l: "Nature of injury", q: "What kind of injury is it?", t: "choice", req: 1, quiet: 1, alias: { "Cut / laceration": ["cut", "laceration"], "Strain / sprain": ["strain", "sprain", "pulled"], Fracture: ["broken", "broke"], Electrical: ["shock", "shocked"] }, when: function () { return shown("injCard"); } },
      { id: "iTreat", l: "Treatment", q: "What treatment did they get?", t: "choice", req: 1, quiet: 1, alias: { "First aid on site": ["first aid"], "Clinic / urgent care": ["clinic", "urgent care", "doctor"], ER: ["emergency room", "e r"], "Hospitalized overnight": ["overnight", "admitted", "hospitalized"], None: ["no treatment"] }, when: function () { return shown("injCard"); } },
      { t: "choice", l: "Back to work same day", q: "Did they go back to work the same day?", quiet: 1, box: btnGroup("iRtw", "data-v", "on"), when: function () { return shown("injCard"); } },
      { id: "iDamage", l: "Damage / spill", q: function () { return $("propL").textContent + "?"; }, t: "long", when: function () { return shown("propCard"); } },
      { id: "iVeh", l: "Vehicle", q: "Which vehicle or unit?", t: "text", when: function () { return shown("propCard") && shown("vehWrap"); } },
      { id: "iOther", l: "Other party", q: "Is there another party? Give me their name, phone, insurance and plate.", t: "long", when: function () { return shown("propCard") && shown("otherWrap"); } },
      { id: "iWit", l: "Witnesses", q: "Any witnesses? Names and phone numbers.", t: "long" },
      { id: "iSup", l: "Supervisor notified", q: "Which supervisor was told?", t: "text" },
      { id: "iSupWhen", l: "When they were told", q: "What time were they told?", t: "when", dateFrom: "iDate", when: function () { return !!$("iSup").value.trim(); } },
      { id: "iImm", l: "Actions taken", q: "What was done right away? First aid, area blocked off, cleanup?", t: "long" },
      { t: "photo", l: "Photos", q: "Take photos of the area and any damage.", tap: function () { $("phBtn").click(); }, count: thumbs("thumbs") }] },

    transmittal: { title: "Transmittal", at: "#app", submit: "submitBtn", after: "Have them sign at the bottom, then tap Submit.", steps: [
      { id: "tDate", l: "Date", q: "What day was it handed off?", t: "date", dir: "past", req: 1 },
      { id: "fromPerson", l: "From", q: "Who is it from?", t: "text" },
      { id: "jobProject", l: "Job", q: "Which job is it for?", t: "pick", list: "joblist" },
      { id: "receivedBy", l: "Received by", q: "Who received it?", t: "text", req: 1 },
      { id: "receivedCo", l: "Their company", q: "What company are they with?", t: "text" },
      { t: "choice", l: "Who are they", q: "Who are they to us?", box: btnGroup("partyOpts", "data-t", "sel"), alias: { Client: ["owner", "customer"], Subcontractor: ["sub"], Vendor: ["supplier"] } },
      { id: "items", l: "What was handed off", q: "What did you hand off? Say the quantities too.", t: "long", req: 1 },
      { id: "leftAt", l: "Left at / handed to", q: "Where did you leave it, or who took it?", t: "text" },
      { t: "photo", l: "Photos", q: "Take a picture of where it was left, or who took it.", req: 1, tap: function () { $("camIn").click(); }, count: thumbs("thumbs") },
      { id: "notes", l: "Notes", q: "Anything else worth writing down?", t: "long" }] },

    absence: { title: "Absence request", at: "#app", submit: "submitBtn", steps: [
      { id: "empName", l: "Employee", q: "Who is this request for?", t: "text", req: 1, confirm: 1 },
      { t: "choice", l: "Type", q: "What type of absence is it?", req: 1, quiet: 1, box: btnGroup("typeOpts", "data-t", "sel"), alias: { Bereavement: ["funeral"], "Maternity/Paternity": ["maternity", "paternity"] } },
      { id: "dFrom", l: "From", q: "What's the first day off?", t: "date", req: 1 },
      { id: "dTo", l: "To", q: "What's the last day off?", t: "date", req: 1, check: function (v) { return $("dFrom").value && v < $("dFrom").value ? "That's before the first day off." : ""; }, hard: 1 },
      { id: "manager", l: "Manager", q: "Who approves it?", t: "text", req: 1 },
      { id: "dept", l: "Department", q: "What department?", t: "text" },
      { id: "reason", l: "Reason", q: "What's the reason? You can skip this.", t: "long", quiet: 1 }] },

    rentals: { title: "Rental request", at: "#mSub", place: "after", submit: "mSave", steps: [
      { id: "fTitle", l: "Equipment", q: "What do you need? Say the size and type, like a 19 foot electric scissor lift.", t: "text", req: 1 },
      { id: "fCat", l: "Category", q: "Which category does that go in?", t: "choice", always: 1 },
      { id: "fJob", l: "Job", q: "Which job?", t: "choice", req: 1 },
      { id: "fLoc", l: "Location on site", q: "Where on the site should they drop it?", t: "text" },
      { id: "fNeed", l: "Date needed", q: "What day do you need it?", t: "date", req: 1 },
      { id: "fPlan", l: "Planned off-rent", q: "When do you think you'll be done with it?", t: "date", check: function (v) { return $("fNeed").value && v < $("fNeed").value ? "That's before the day you need it." : ""; }, hard: 1 },
      { id: "fNotes", l: "Notes", q: "Anything special? Non-marking tires, power hookup?", t: "long" }] },

    training: { title: "Training sign-in", at: "#app", submit: "submitBtn", steps: [
      { id: "topic", l: "Topic", q: "What was the training on?", t: "text", req: 1 },
      { id: "tDate", l: "Date", q: "What day was it?", t: "date", dir: "past", req: 1, confirm: 1 },
      { id: "instructor", l: "Instructor", q: "Who taught it?", t: "text", req: 1, confirm: 1 },
      { id: "loc", l: "Location", q: "Where was it? A job, or the office.", t: "pick", list: "joblist" },
      { t: "people", l: "Attendees", q: "Who was there? Say one name at a time. Say done when that's everyone.", req: 1,
        list: function () { return (window.crew || []).map(function (c, i) { return { v: String(i), l: c.name }; }); },
        add: function (v) { window.sel[v] = true; window.renderCrew($("crewSearch").value); },
        names: function () { return Object.keys(window.sel || {}).map(function (i) { return window.crew[i].name; }); } },
      { id: "notes", l: "Notes", q: "Any notes about the session?", t: "long" }] }
  };

  /* GC tools: steps come straight from the field list in gc.js, so a new field there gets a question by itself */
  var GCQ = {
    gcdaily: { ReportDate: "What day is this report for?", Superintendent: "Who's the superintendent?", Weather: "What was the weather?", TempHigh: "What was the high temperature?", TempLow: "And the low?", WeatherImpact: "Did weather cost you any time? None, partial day, or full day lost.",
      SubsOnSite: "subcontractor on site", SelfPerform: "Bassett crew member", Visitors: "visitor or inspection", Deliveries: "delivery", Equipment: "piece of equipment", Delays: "delay", Directives: "directive from the owner or architect",
      ToolboxTopic: "What was the toolbox talk on?", Incidents: "Any incidents or near misses?", WorkSummary: "Sum up the day's work.", Photos: "Take your progress photos.", Notes: "Anything else to note?" },
    punch: { Location: "Where is it? Room or area.", Description: "What needs to be fixed?", Trade: "What trade?", AssignedSub: "Who's it assigned to?", Due: "When is it due?", Photos: "Take a picture of the problem.", SharedWith: null, Status: null, SuperApproval: null, SubNotes: null },
    rfis: { Subject: "What's the subject? Just a few words.", Question: "What's the question?", BallInCourt: "Who needs to answer it?", CostImpact: "Is there a cost impact? Yes, no, or to be determined.", ScheduleImpact: "Is there a schedule impact?", Answered: null, Answer: null, Status: null },
    submittals: { SubmittalNo: "What's the submittal number?", SpecSection: "What's the spec section?", Description: "What is it for?", Sub: "Which sub is it from?", BallInCourt: "Who has it now?", Submitted: "When did it go to the architect? Say skip if it hasn't.", Returned: null, Status: null },
    changes: { Title: "What's the change? Just a few words.", Source: "Where did it come from? RFI, owner directive, architect directive, field condition, or value engineering.", SourceRef: "Is there an RFI number or reference?", EstCost: "What's the estimated cost?", Sub: "Which sub is involved?", DaysAdded: "How many days does it add?", Stage: null, OwnerAmount: null, OCONo: null, SubAmount: null, SCONo: null },
    meetings: { MeetingDate: "What day was the meeting?", Attendees: "Who was there?", Discussion: "What was discussed?", ActionItems: "action item", NextMeeting: "When's the next meeting?" }
  };
  var GCALIAS = { TBD: ["to be determined", "not sure", "dont know", "unknown"], Bassett: ["us", "we did", "basset"], None: ["no impact"], "Full day lost": ["full day", "all day"], "Partial day": ["partial", "half day", "part of the day"], Clear: ["sunny"], "Partly cloudy": ["some clouds"], Overcast: ["cloudy"], Rain: ["rainy", "raining"], Snow: ["snowy", "snowing"], Wind: ["windy"], "Extreme heat": ["hot"] };
  function gcEl(name) { var F = document.getElementById("gc-form"); return F ? F.querySelector('[name="' + name + '"]') : null; }
  function gcType(f) { return f.t === "M" ? "long" : f.t === "N" ? "num" : f.t === "$" ? "money" : f.t === "D" ? "date" : /^(C|job|sub|subOnJob|emp)$/.test(f.t) ? "choice" : "text"; }
  function gcSteps(m) {
    var Q = GCQ[m.key], out = [];
    (m.fields || []).forEach(function (f) {
      if (f.hide || f.ro || Q[f.n] === null) return; var l = f.l || f.n.replace(/([a-z])([A-Z])/g, "$1 $2");
      if (f.t === "R") { out.push(gcRep(f, Q[f.n] || l, l)); return; }
      if (f.t === "P") { out.push({ t: "photo", l: l, q: Q[f.n] || "Take any photos you need.", tap: function () { document.querySelector('#gc-form [data-up="' + f.n + '"]').click(); }, count: function () { var b = document.querySelector('#gc-form [data-ph="' + f.n + '"]'); return b ? b.children.length : 0; }, status: function () { var b = document.getElementById("gc-msg"); return b && /Upload/.test(b.textContent) ? b.textContent : ""; } }); return; }
      var past = /^(ReportDate|MeetingDate|Received|Submitted)$/.test(f.n);
      out.push({ el: function () { return gcEl(f.n); }, l: l, q: Q[f.n] || (f.n === "JobNo" ? "Which job?" : l + "?"), t: gcType(f), dir: past ? "past" : "", req: f.req, confirm: /^(JobNo|ReportDate|MeetingDate)$/.test(f.n) ? 1 : 0, alias: GCALIAS }); });
    return out;
  }
  function gcRep(f, noun, l, again) {
    function box() { return document.querySelector('#gc-form [data-rep="' + f.n + '"]'); }
    function count() { return box() ? box().querySelectorAll(".rr").length : 0; }
    return { rep: 1, l: l, count: count, again: again,
      q: function () { var n = count(); return again ? "Another " + noun + "?" : n ? l + ": " + n + " already filled in. Add another?" : "Any " + noun + " to add?"; },
      add: function () { box().querySelector("[data-addrow]").click(); var i = count() - 1;
        return f.f.map(function (s, k) { return { el: function () { var r = box() && box().querySelectorAll(".rr")[i]; return r ? r.querySelector('[name$=".' + s.n + '"]') : null; }, l: (s.l || s.n.replace(/([a-z])([A-Z])/g, "$1 $2")), q: subQ(f.n, s), t: /^(Work|Description)$/.test(s.n) ? "long" : gcType(s), dir: "", alias: GCALIAS, sub: 1, first: k === 0 }; }).concat([gcRep(f, noun, l, 1)]); } };
  }
  function subQ(rep, s) { var K = { "SubsOnSite.Company": "Which company?", "SubsOnSite.Trade": "What trade?", "SubsOnSite.Headcount": "How many people?", "SelfPerform.Name": "Who?", "Visitors.Name": "What's their name?", "Visitors.Company": "What company?", "Visitors.Purpose": "What were they here for?", "Visitors.Result": "What was the result? Passed, partial, failed, or info only.",
    "Deliveries.Supplier": "Who was it from?", "Deliveries.Material": "What did they deliver?", "Deliveries.Ticket": "What's the ticket number?", "Equipment.Unit": "What equipment?", "Equipment.Owner": "Who owns it?", "Delays.Description": "What was the delay?", "Delays.Responsible": "Who's responsible?", "Delays.HoursLost": "How many hours were lost?",
    "Directives.From": "Who gave the directive?", "Directives.Description": "What did they ask for?", "Directives.PotentialChange": "Could it be a change order?", "ActionItems.Item": "What's the action item?", "ActionItems.Owner": "Who has it?", "ActionItems.Due": "When is it due?", "ActionItems.Status": "Is it open or done?" };
    return K[rep + "." + s.n] || (s.n === "Hours" ? "How many hours?" : s.n === "Work" ? "What did they work on?" : (s.l || s.n) + "?"); }

  /* ============================== 3. reading and filling the boxes ============================== */
  var ANS = {};
  function elOf(st) { return st.el ? st.el() : st.id ? $(st.id) : null; }
  function optionsOf(st) {
    if (typeof st.list === "function") return st.list();
    var L; if (st.box) L = st.box.list();
    else if (typeof st.list === "string") L = Array.prototype.map.call(($(st.list) || { options: [] }).options, function (o) { return { v: o.value, l: o.value, a: o.textContent.trim() && o.textContent.trim() !== o.value ? [o.textContent.trim()] : [] }; });
    else { var e = elOf(st); L = e && e.options ? Array.prototype.filter.call(e.options, function (o) { return o.value !== ""; }).map(function (o) { return { v: o.value, l: o.textContent.trim() }; }) : []; }
    var seen = {}; return L.filter(function (o) { if (!o.v || seen[o.v]) return false; seen[o.v] = 1; return true; }).map(function (o) { if (st.label && st.label[o.v]) o.l = st.label[o.v]; if (st.alias && own(st.alias, o.v)) o.a = (o.a || []).concat(st.alias[o.v]); return o; });
  }
  function getVal(st) {
    if (st.t === "photo") { var n = st.count(); return n ? (st.one ? "✓" : n + " photo" + (n === 1 ? "" : "s")) : ""; }
    if (st.t === "people") return st.names().join(", ");
    if (st.rep) { var c = st.count(); return c ? c + " listed" : ""; }
    if (st.ask) return ANS[st.key] || "";
    if (st.box) return st.box.get(); var e = elOf(st); return e ? String(e.value || "") : "";
  }
  function setVal(st, v) {
    if (st.ask) { ANS[st.key] = v; return; }
    if (st.box) { st.box.set(v); return; }
    var e = elOf(st); if (!e) return;
    /* feedback.js puts its own day picker over report dates and throws away a "today" set by code, so choose it in the picker like a person would */
    var pk = e.dataset.vmdate && e.previousElementSibling;
    if (pk && pk.tagName === "SELECT" && Array.prototype.some.call(pk.options, function (o) { return o.value === v; })) { pk.value = v; pk.dispatchEvent(new Event("change", { bubbles: true })); return; }
    e.value = v;
    e.dispatchEvent(new Event("input", { bubbles: true })); e.dispatchEvent(new Event("change", { bubbles: true }));
  }
  function niceDate(v) { var p = String(v).slice(0, 10).split("-"), d = new Date(+p[0], +p[1] - 1, +p[2]), t = new Date(); return isNaN(d) ? v : d.toLocaleDateString("en-US", d.getFullYear() === t.getFullYear() ? { weekday: "long", month: "long", day: "numeric" } : { month: "long", day: "numeric", year: "numeric" }); }
  function niceTime(v) { var m = /(\d\d):(\d\d)/.exec(v); return m ? ((+m[1] % 12) || 12) + ":" + m[2] + (+m[1] < 12 ? " AM" : " PM") : v; }
  function display(st, v) {
    if (v === "" || v == null) return "";
    if (st.t === "date") return niceDate(v); if (st.t === "time") return niceTime(v); if (st.t === "when") return niceDate(v) + ", " + niceTime(String(v).slice(11));
    if (st.t === "money") return "$" + (+v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    if (st.t === "int" || st.t === "num") return commas(v) === "NaN" ? String(v) : (+v).toLocaleString("en-US", { maximumFractionDigits: 3 }) + (st.unit ? " " + st.unit : "");
    if (st.t === "choice") { var o = optionsOf(st).filter(function (x) { return x.v === v; })[0]; return o ? o.l : v; }
    return String(v);
  }
  /* → {v} good, {err} ask again, {some} pick one */
  function read(st, text) {
    var p, r;
    switch (st.t) {
      case "int": case "num": case "money": p = parseNumber(text, st.t); return p.err ? p : (st.t !== "num" || st.id) && p.n < 0 ? { err: "I didn't catch that number." } : { v: st.t === "money" ? Math.round(p.n * 100) / 100 : p.n };
      case "date": return parseDate(text, st.dir);
      case "time": return parseTime(text);
      case "when": p = parseTime(text); if (p.err) return p; r = parseDate(text, "past"); return { v: (r.err ? ($(st.dateFrom).value || iso(new Date())) : r.v) + "T" + p.v };
      case "choice": case "people": r = pick(text, optionsOf(st)); return r.o ? { v: r.o.v, o: r.o } : r.some ? { some: r.some } : { err: st.t === "people" ? "I don't have “" + tidy(text) + "” on the crew list." : "I didn't match “" + tidy(text) + "” to the list. Say it again, or tap one." };
      case "pick": r = pick(text, optionsOf(st)); return r.o ? { v: r.o.v } : r.some ? { some: r.some, free: tidy(text) } : { v: tidy(text) };
      case "unit": var bare = String(text).replace(/^\s*(it'?s |i'?m in )?/i, "").replace(/\b(unit|truck|vehicle|number)\b\s*#?/ig, " "), key = norm(bare).replace(/ /g, "").toUpperCase(), L = optionsOf(st);
        var hit = L.filter(function (o) { return [o.v].concat(o.a || []).some(function (x) { return norm(String(x).replace(/\b(unit|truck|vehicle)\b/ig, " ")).replace(/ /g, "").toUpperCase() === key; }); });
        if (hit.length === 1) return { v: hit[0].v }; if (!key) return { err: "I didn't catch the truck." };
        /* "14" when the list says T-14: offer it, don't assume it */
        hit = L.filter(function (o) { var d = o.v.replace(/\D/g, "").replace(/^0+/, ""), k = key.replace(/\D/g, "").replace(/^0+/, ""); return k && d === k; });
        if (hit.length) return { some: hit, free: norm(bare).toUpperCase() };
        return { v: norm(bare).toUpperCase(), warn: L.length ? norm(bare).toUpperCase() + " isn't on the truck list." : "" };
      default: r = tidy(text); return r ? { v: r } : { err: "I didn't catch that." };
    }
  }

  /* ============================== 4. mouth and ears ============================== */
  var SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  var EARS = SR ? "yes" : "no";          /* "no" = this phone or app won't let a page listen; the keyboard's own mic still works */
  var CMD = /^(skip|skip it|skip that|next|pass|back|go back|previous|repeat|repeat that|say again|stop|cancel|close|quit)$/;
  var gen = 0, rec = null, speakT = null, lisT = null, voiceOn = true;
  try { voiceOn = localStorage.getItem("talk_voice") !== "off"; } catch (e) {}
  function hush() { gen++; clearTimeout(speakT); clearTimeout(lisT); try { window.speechSynthesis && speechSynthesis.cancel(); } catch (e) {} if (rec) { var r = rec; rec = null; try { r.abort(); } catch (e) {} } }
  function say(text, then) {
    hush(); var g = gen, done = false; function fin() { if (done || g !== gen) return; done = true; clearTimeout(speakT); then && then(); }
    text = String(text || "").replace(/[“”]/g, "").replace(/✓/g, "");
    if (!voiceOn || !text || !("speechSynthesis" in window)) { speakT = setTimeout(fin, 150); return; }
    try { var u = new SpeechSynthesisUtterance(text); u.lang = "en-US"; u.rate = 1.05; u.onend = u.onerror = function () { setTimeout(fin, 200); }; say.u = u; speechSynthesis.speak(u); } catch (e) {}
    speakT = setTimeout(fin, 2500 + text.length * 85);     /* some phones never report that they finished talking */
  }
  /* cb(text) with the answer, or cb(null,why) */
  function listen(long, onHear, cb) {
    if (EARS === "no") { cb(null, "noears"); return; }
    var g = gen, whole = "", quiet = 0;
    function round() {
      if (g !== gen) return; var r, best = "", last = "", bad = "", started = false;
      try { r = new SR(); } catch (e) { EARS = "no"; cb(null, "noears"); return; }
      rec = r; r.lang = "en-US"; r.interimResults = true; r.continuous = false; r.maxAlternatives = 1;
      function arm(ms) { clearTimeout(lisT); lisT = setTimeout(function () { if (g !== gen) return; if (!started) { bad = "service-not-allowed"; } try { r.stop(); } catch (e) {} setTimeout(end, 900); }, ms); }
      var ended = false; function end() { if (ended || g !== gen) return; ended = true; clearTimeout(lisT); rec = null;
        var t = (best || last).trim();
        if (/not-allowed|service|audio-capture/.test(bad)) { if (bad !== "not-allowed") EARS = "no"; cb(null, bad === "not-allowed" ? "blocked" : "noears"); return; }
        if (bad === "network") { cb(null, "network"); return; }
        if (long && whole && t && /^(next|done|skip|thats it|thats all|im done|stop)$/.test(norm(t))) { cb(whole, ""); return; }     /* "…next" ends a long answer */
        if (t) whole += (whole ? " " : "") + t;
        if (long && t && !(whole === t && (isNo(t) || CMD.test(norm(t)))) && !/\b(thats it|thats all|done|next)\W*$/i.test(t.replace(/['’]/g, ""))) { round(); return; }     /* keep going until they pause */
        if (long) whole = whole.replace(/[\s,.]*\b(that['’]?s it|that['’]?s all)\W*$/i, "") || whole;
        cb(whole || null, whole ? "" : "silence"); }
      r.onstart = function () { started = true; arm(long && whole ? 4500 : 9000); };
      r.onresult = function (e) { best = ""; last = ""; for (var i = 0; i < e.results.length; i++) { var x = e.results[i][0].transcript; if (e.results[i].isFinal) best += " " + x; last += " " + x; } best = best.trim(); if (g === gen) { onHear((whole ? whole + " " : "") + last.trim()); arm(long ? 3500 : 2500); } };
      r.onerror = function (e) { if (e.error !== "no-speech" && e.error !== "aborted") bad = e.error; };
      r.onend = end; arm(6000);
      try { r.start(); } catch (e) { bad = "service-not-allowed"; end(); }
    }
    round();
  }

  /* ============================== 5. the screen ============================== */
  var CSS = "#talk{position:fixed;inset:0;z-index:10000;background:#fff;color:#111827;display:flex;flex-direction:column;font-family:system-ui,-apple-system,'Segoe UI',Roboto,Arial,sans-serif}#talk *{box-sizing:border-box}" +
    "#talk .hd{background:linear-gradient(135deg,var(--tk1),var(--tk2));color:#fff;padding:calc(10px + env(safe-area-inset-top)) 12px 10px;display:flex;align-items:center;gap:8px}#talk .hd b{flex:1;font-size:16px}" +
    "#talk .hd button{background:rgba(255,255,255,.18);color:#fff;border:0;border-radius:9px;min-height:40px;padding:6px 12px;font-family:inherit;font-weight:700;font-size:13px;cursor:pointer}" +
    "#talk .pg{height:5px;background:#e5e7eb}#talk .pg i{display:block;height:100%;background:var(--tk1);transition:width .25s}" +
    "#talk .bd{flex:1;overflow:auto;padding:20px 18px;max-width:640px;width:100%;margin:0 auto}" +
    "#talk .got{color:#166534;font-weight:700;font-size:15px;min-height:22px;margin-bottom:8px}#talk .q{font-size:25px;font-weight:800;line-height:1.25;margin:0 0 6px}#talk .rq{color:#6b7280;font-size:14px;margin-bottom:14px}" +
    "#talk .er{background:#fef3c7;color:#78350f;border-radius:10px;padding:10px 12px;font-weight:600;font-size:15px;margin:0 0 12px}#talk .er:empty{display:none}" +
    "#talk .an{display:block;width:100%;font-family:inherit;font-weight:600;font-size:19px;border:2px solid #d1d5db;border-radius:12px;padding:12px;background:#fff;color:#111827}#talk textarea.an{min-height:130px;font-size:17px;font-weight:400;line-height:1.4}#talk .an:focus{outline:none;border-color:var(--tk1)}" +
    "#talk .st{color:#4b5563;font-size:14px;min-height:20px;margin:8px 0 0;text-align:center}#talk .ch{display:flex;flex-wrap:wrap;gap:8px;margin-top:14px}#talk .ch button{border:1.5px solid #d1d5db;background:#fff;color:#111827;border-radius:12px;padding:11px 14px;min-height:46px;font-family:inherit;font-weight:600;font-size:15px;text-align:left;cursor:pointer}#talk .ch button.on{border-color:var(--tk1);background:#fef2f2}" +
    "#talk .mic{display:flex;width:84px;height:84px;margin:18px auto 0;border-radius:50%;border:0;background:var(--tk1);color:#fff;align-items:center;justify-content:center;cursor:pointer}#talk .mic.live{animation:talkp 1.3s infinite}@keyframes talkp{0%{box-shadow:0 0 0 0 rgba(215,25,31,.45)}100%{box-shadow:0 0 0 22px rgba(215,25,31,0)}}@media(prefers-reduced-motion:reduce){#talk .mic.live{animation:none;box-shadow:0 0 0 8px rgba(215,25,31,.25)}}" +
    "#talk .cam{display:block;width:100%;background:var(--tk1);color:#fff;border:0;border-radius:14px;padding:26px 14px;font-family:inherit;font-weight:800;font-size:21px;cursor:pointer}" +
    "#talk .ft{border-top:1px solid #e5e7eb;padding:10px 12px calc(10px + env(safe-area-inset-bottom));display:flex;gap:8px;max-width:640px;width:100%;margin:0 auto}#talk .ft button{flex:1;min-height:50px;border-radius:12px;border:1.5px solid #d1d5db;background:#fff;color:#111827;font-family:inherit;font-weight:700;font-size:16px;cursor:pointer}#talk .ft button.p{background:var(--tk1);border-color:var(--tk1);color:#fff;flex:1.6}#talk button:focus-visible{outline:3px solid #2563eb;outline-offset:2px}" +
    "#talk .rv{display:flex;width:100%;gap:10px;text-align:left;background:none;border:0;border-bottom:1px solid #e5e7eb;padding:12px 2px;min-height:48px;font-family:inherit;font-size:15px;color:#111827;cursor:pointer}#talk .rv span{flex:0 0 38%;color:#6b7280}#talk .rv b{flex:1;font-weight:600;white-space:pre-wrap;overflow-wrap:anywhere}#talk .rv.miss b{color:#b91c1c}#talk .rv em{color:var(--tk2);font-style:normal;font-weight:700;font-size:13px}" +
    "#talk .fine{color:#6b7280;font-size:12.5px;text-align:center;margin-top:16px;line-height:1.4}" +
    ".talkgo{display:flex;align-items:center;justify-content:center;gap:10px;width:100%;min-height:58px;margin:0 0 12px;border:0;border-radius:14px;background:linear-gradient(135deg,#d7191f,#8f0f14);color:#fff;font:800 18px system-ui,-apple-system,'Segoe UI',Arial,sans-serif;cursor:pointer;grid-column:1/-1}@media print{.talkgo,#talk{display:none!important}}";
  var MICSVG = '<svg viewBox="0 0 24 24" width="SZ" height="SZ" aria-hidden="true"><path fill="currentColor" d="M12 15a3 3 0 0 0 3-3V6a3 3 0 0 0-6 0v6a3 3 0 0 0 3 3zm5-3a5 5 0 0 1-10 0H5a7 7 0 0 0 6 6.9V21h2v-2.1A7 7 0 0 0 19 12z"/></svg>';
  function mic(n) { return MICSVG.replace(/SZ/g, n); }
  function esc(s) { return String(s == null ? "" : s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
  function css() { if ($("talkcss")) return; var s = document.createElement("style"); s.id = "talkcss"; s.textContent = CSS; document.head.appendChild(s); }

  var D = null, ST = [], AT = 0, HIST = [], EDITING = false, BOX = null, PEND = null, GOT = "", photoT = null, wake = null, strikes = 0;
  function q1(s) { return BOX.querySelector(s); }
  function qText(st) { return typeof st.q === "function" ? st.q() : st.q; }

  function open(def) {
    var sb = def.submit && $(def.submit); if (sb && sb.disabled) return;      /* already submitted, or saving */
    css(); D = def; ST = def.steps.slice(); AT = -1; HIST = []; EDITING = false; GOT = ""; ANS = {}; strikes = 0;
    BOX = document.createElement("div"); BOX.id = "talk"; BOX.setAttribute("data-nodraft", "1"); BOX.setAttribute("role", "dialog"); BOX.setAttribute("aria-modal", "true"); BOX.setAttribute("aria-label", "Talk to fill out");
    BOX.style.setProperty("--tk1", "#d7191f"); BOX.style.setProperty("--tk2", "#8f0f14");
    BOX.innerHTML = '<div class="hd"><b></b><button type="button" id="tkV"></button><button type="button" id="tkX">Close</button></div><div class="pg"><i></i></div><div class="bd"></div><div class="ft"></div>';
    q1(".hd b").textContent = def.title; document.body.appendChild(BOX); document.documentElement.style.overflow = "hidden";
    q1("#tkX").onclick = close; q1("#tkV").onclick = function () { voiceOn = !voiceOn; try { localStorage.setItem("talk_voice", voiceOn ? "on" : "off"); } catch (e) {} voiceBtn(); if (!voiceOn) try { speechSynthesis.cancel(); } catch (e) {} };
    voiceBtn();
    ["input", "change"].forEach(function (n) { BOX.addEventListener(n, function (e) { e.stopPropagation(); }); });
    try { if (navigator.wakeLock) navigator.wakeLock.request("screen").then(function (w) { if (BOX) wake = w; else w.release(); }, function () {}); } catch (e) {}
    GOT = def.first || ""; next();
  }
  function voiceBtn() { q1("#tkV").textContent = voiceOn ? "Voice on" : "Voice off"; q1("#tkV").setAttribute("aria-pressed", String(voiceOn)); }
  function close() { hush(); clearInterval(photoT); if (wake) { try { wake.release(); } catch (e) {} wake = null; } if (BOX) BOX.remove(); BOX = null; document.documentElement.style.overflow = ""; }
  document.addEventListener("visibilitychange", function () { if (BOX && document.visibilityState === "hidden") { hush(); live(false); } });

  function usable(st) { if (st.when && !st.when()) return false; var e = elOf(st); if ((st.el || st.id) && !e) return false; return !(e && e.disabled); }
  function next() { if (EDITING) { EDITING = false; return review(); }
    for (var i = AT + 1; i < ST.length; i++) { var st = ST[i]; if (!usable(st)) continue; if (getVal(st) && !st.confirm && !st.always && !st.rep && !st.ask && st.t !== "photo" && st.t !== "people") continue; if (st.t === "photo" && st.one && getVal(st)) continue; if (AT >= 0) HIST.push(AT); AT = i; return ask(); }
    if (AT >= 0) HIST.push(AT); review(); }
  function back() { if (EDITING) { EDITING = false; return review(); } while (HIST.length) { AT = HIST.pop(); if (usable(ST[AT])) return ask(); } close(); }
  function skip() { GOT = ""; next(); }

  function live(on) { var m = BOX && q1(".mic"); if (m) m.classList.toggle("live", on); }
  function status(t) { var s = BOX && q1(".st"); if (s) s.textContent = t; }
  function error(t) { var e = BOX && q1(".er"); if (e) e.textContent = t || ""; }

  function ask() {
    hush(); clearInterval(photoT); PEND = null; strikes = 0; var st = ST[AT], cur = getVal(st), q = qText(st), spoken = q;
    var isPhoto = st.t === "photo", yn = st.rep || st.ask, keepable = cur && !isPhoto && !yn && st.t !== "people";
    if (cur && st.confirm && !EDITING) spoken = q = st.l + " is " + display(st, cur) + ". Is that right?";
    q1(".pg i").style.width = Math.round(AT / ST.length * 100) + "%";
    var long = st.t === "long", h = '<div class="got" aria-live="polite">' + esc(GOT) + '</div><h2 class="q">' + esc(q) + '</h2><div class="rq">' + (st.req ? "Required" : "Optional: say “skip”") + '</div><div class="er" role="alert"></div>';
    if (isPhoto) h += '<button type="button" class="cam">Take photo</button><div class="st" aria-live="polite"></div>';
    else { if (!yn) h += long ? '<textarea class="an" aria-label="Your answer"></textarea>' : '<input class="an" aria-label="Your answer" autocomplete="off"' + (/^(int|num|money)$/.test(st.t) ? ' inputmode="decimal"' : "") + '>'; h += '<div class="ch"></div>' + (EARS === "yes" ? '<button type="button" class="mic" aria-label="Tap to talk">' + mic(38) + "</button>" : "") + '<div class="st" aria-live="polite"></div>'; }
    if (!HIST.length && !EDITING) h += '<div class="fine">Your phone turns your speech into text using its browser’s speech service (Google or Apple). Nothing is sent to the office until you tap Submit on the form.<br>You can say “back,” “skip,” or “repeat.”</div>';
    q1(".bd").innerHTML = h; q1(".bd").scrollTop = 0;
    q1(".ft").innerHTML = '<button type="button" id="tkB">' + (EDITING ? "Cancel" : "Back") + "</button>" + (st.req ? "" : '<button type="button" id="tkS">Skip</button>') + (yn ? "" : '<button type="button" class="p" id="tkN">' + (isPhoto || st.t === "people" ? "Done" : "Next") + "</button>");
    q1("#tkB").onclick = function () { GOT = ""; back(); }; if (q1("#tkS")) q1("#tkS").onclick = skip;
    var pre = GOT; GOT = "";
    if (isPhoto) return photo(st, (pre && !st.quietPrev ? pre + " " : "") + q);
    if (q1("#tkN")) q1("#tkN").onclick = typed;
    if (q1(".mic")) q1(".mic").onclick = function () { if (rec) { try { rec.stop(); } catch (e) {} return; } hush(); hear(); };
    var a = q1(".an"); if (a) { if (keepable) a.value = display(st, cur); a.onfocus = function () { if (EARS === "yes") { hush(); live(false); status("Type your answer, then tap Next. Or tap the mic."); } }; a.oninput = function () { a.dataset.typed = "1"; }; a.onkeydown = function (e) { if (e.key === "Enter" && !long) { e.preventDefault(); typed(); } }; }
    chips(st, yn ? [{ v: "Yes", l: "Yes" }, { v: "No", l: "No" }] : st.t === "choice" ? optionsOf(st) : cur && st.confirm ? [{ v: "\u0001keep", l: "Yes, that’s right" }] : [], cur);
    if (st.t === "people") peopleLine(st);
    if (st.quiet && cur && !st.confirm) pre = "";
    say((pre ? pre + " " : "") + spoken, hear);
  }
  function chips(st, L, cur) { var c = q1(".ch"); if (!c) return; if (L.length > 12) L = []; c.innerHTML = L.map(function (o, i) { return '<button type="button" data-i="' + i + '"' + (o.v === cur ? ' class="on"' : "") + ">" + esc(o.l) + "</button>"; }).join("");
    c.querySelectorAll("button").forEach(function (b) { b.onclick = function () { hush(); live(false); var o = L[+b.getAttribute("data-i")]; if (o.v === "\u0001keep") return skip(); if (st.rep || st.ask) return yesNo(st, o.v === "Yes"); if (st.t === "people") return person(st, o); accept(st, o.v); }; }); }
  function peopleLine(st) { var n = st.names(); if (n.length) q1(".got").textContent = n.length + " added: " + n.join(", "); }

  function hear() {
    if (!BOX) return; var st = ST[AT];
    if (EARS === "no") return noEars();
    live(true); status(st.t === "long" ? "Listening. Take your time; pause when you're done." : "Listening…");
    listen(st.t === "long", function (t) { var a = q1(".an"); if (a) a.value = t; else status("“" + t + "”"); }, function (t, why) { if (!BOX) return; live(false);
      if (t) { status(""); return heard(t); }
      if (why === "noears") return noEars();
      if (why === "blocked") { status("The microphone is turned off for this page. Allow it in your browser's site settings, or type your answer."); return; }
      if (why === "network") { status("Voice needs a signal. Type your answer, or tap the mic when you're back in range."); return; }
      status("I didn't hear anything. Tap the mic when you're ready."); });
  }
  function noEars() { var m = q1(".mic"); if (m) m.remove(); live(false); var a = q1(".an"); status(a ? "Tap the box, then the microphone on your phone's keyboard, and talk. Then tap Next." : "Tap your answer."); }
  function typed() { hush(); live(false); var st = ST[AT], a = q1(".an"), v = a.value.trim();
    if (st.t === "people" && !v) return peopleDone(st);
    if (!v) { if (st.req && !getVal(st)) { error("This one is required."); return; } return skip(); }
    if (v === display(st, getVal(st)) && !PEND) return skip();                    /* left as it was */
    heard(v, a.dataset.typed === "1"); }

  function heard(t, wasTyped) {
    var st = ST[AT], n = norm(t); error("");
    if (!wasTyped) {
      if (/^(go back|back|previous|back up)$/.test(n)) { GOT = ""; return back(); }
      if (/^(repeat|repeat that|say again|say that again|what|repeat the question)$/.test(n)) { say(qText(st), hear); return; }
      if (/^(stop|cancel|close|quit)$/.test(n)) return close();
      if (/^(skip|skip it|skip that|next|pass)$/.test(n)) { if (st.req && !getVal(st)) return again("This one is required."); return skip(); }
    }
    if (st.rep || st.ask) return isYes(t) ? yesNo(st, true) : isNo(t) ? yesNo(st, false) : again("Say yes or no.");
    if (PEND) { if (isYes(t)) { var v = PEND; PEND = null; return accept(st, v.v, true); } if (isNo(t)) { PEND = null; q1(".an").value = ""; return again("OK. Say it again."); } PEND = null; }
    if (st.t === "people") { if (isNo(t) || /^(done|finished|everyone|thats everyone)$/.test(n)) return peopleDone(st); }
    else if (st.confirm && getVal(st)) { if (isYes(t)) return skip(); if (isNo(t)) { setAsk(st); return; } t = t.replace(/^\s*(no|nope)[\s,.]+(it'?s\s+)?/i, ""); }
    else if (!st.req && (isNo(t) || /^(n a|not applicable)$/.test(n)) && !(st.t === "choice" && pick(t, optionsOf(st)).o)) return skip();
    else if (st.confirm === undefined && st.always && getVal(st) && isYes(t)) return skip();
    var r = read(st, t);
    if (r.some) { chips(st, r.some.concat(r.free ? [{ v: r.free, l: "Use “" + r.free + "”" }] : []), ""); if (r.some.length === 1 && st.t !== "people") PEND = { v: r.some[0].v }; return again(r.some.length === 1 ? "Did you mean " + r.some[0].l + "?" : "Which one? Say it, or tap it.", 1); }
    if (r.err) return again(r.err);
    if (st.t === "people") return person(st, r.o);
    if (r.warn) return doubt(r.warn, r);
    accept(st, r.v);
  }
  function setAsk(st) { q1(".q").textContent = qText(st); q1(".ch").innerHTML = ""; q1(".an").value = ""; if (st.t === "choice") chips(st, optionsOf(st), ""); say(qText(st), hear); }
  function doubt(why, r) { PEND = r; error(why + " Say yes to keep it, or say it again."); say(why + " Say yes to keep it, or say it again.", hear); }
  /* after two misses stop looping: they may be somewhere loud */
  function again(msg, keep) { strikes++; error(msg); if (strikes >= 3 && !keep) { say(msg + " You can type it instead.", function () { status("Type it, or tap the mic to try again."); }); return; } say(msg, hear); }
  function accept(st, v, sure) {
    if (st.check && !sure) { var c = st.check(st.t === "date" ? v : +v || v); if (c) { if (st.hard) return again(c); return doubt(c, { v: v }); } }
    setVal(st, v); var now = getVal(st);
    if (!now) return again("That didn't take. Try it again, or type it.");
    GOT = st.quiet || st.t === "long" ? "Got it." : display(st, now) + ".";
    next();
  }
  function yesNo(st, y) { GOT = ""; if (st.ask) { ANS[st.key] = y ? "Yes" : "No"; return next(); } if (!y) return next(); var ins = st.add(); ST.splice.apply(ST, [AT + 1, 0].concat(ins)); EDITING = false; next(); }
  function person(st, o) { st.add(o.v); q1(".an").value = ""; error(""); chips(st, [], ""); peopleLine(st); strikes = 0; say(o.l + ". Who else?", hear); }
  function peopleDone(st) { if (st.req && !st.names().length) return again("Add at least one person."); GOT = st.names().length + " people."; next(); }

  function photo(st, spoken) {
    var base = st.count(), cam = q1(".cam"), n0 = base; if (st.req && !base) q1("#tkN").style.display = "none"; if (!base && !st.req) q1("#tkN").style.display = "none";
    cam.textContent = base ? (st.one ? "Retake photo" : "Take another photo") : "Take photo";
    if (base) status(getVal(st) + (st.one ? " Photo on file" : " so far"));
    cam.onclick = function () { hush(); status(""); st.tap(); };             /* the camera only opens from a real tap, so this one can't be voice */
    q1("#tkN").onclick = function () { GOT = st.count() ? "Photo saved." : ""; next(); };
    photoT = setInterval(function () { if (!BOX) return clearInterval(photoT); var n = st.count(); if (n === n0) { if (st.status && st.status()) status(st.status()); return; } var more = n > n0; n0 = n; if (!more) return;
      if (st.one) { clearInterval(photoT); GOT = "Got the photo."; setTimeout(function () { if (BOX) next(); }, 500); return; }
      q1("#tkN").style.display = ""; cam.textContent = "Take another photo"; status(getVal(st) + " added"); say("Got it. Take another, or say done.", photoEar); }, 300);
    say(spoken, photoEar);
  }
  function photoEar() { if (!BOX || EARS === "no") return; var st = ST[AT]; if (st.t !== "photo") return;
    listen(false, function () {}, function (t) { if (!BOX || !t) return; var n = norm(t); if (/^(back|go back)$/.test(n)) { GOT = ""; return back(); } if (/^(stop|close|cancel)$/.test(n)) return close(); if (isNo(t) || /^(skip|next|done|skip it|pass)$/.test(n)) { if (st.req && !st.count()) { error("This photo is required."); return; } GOT = ""; return next(); } }); }

  function review() {
    hush(); clearInterval(photoT); q1(".pg i").style.width = "100%"; var miss = 0, note = D.note ? D.note() : "";
    var rows = ST.map(function (st, i) { if (!usable(st) || st.ask || (st.rep && st.again)) return ""; var v = getVal(st), need = st.req && !v; if (need) miss++; if (st.sub && !v) return ""; return '<button type="button" class="rv' + (need ? " miss" : "") + '" data-i="' + i + '"><span>' + esc(st.l) + "</span><b>" + (v ? esc(st.t === "photo" || st.rep || st.t === "people" ? v : display(st, v)) : need ? "Still needed" : "—") + "</b><em>" + (v ? "Change" : "Add") + "</em></button>"; }).join("");
    var msg = miss ? miss + " still needed." : "That's everything. Look it over.";
    q1(".bd").innerHTML = '<h2 class="q">' + esc(msg) + '</h2><div class="er">' + esc(note && /⚠/.test(note) ? note : "") + "</div>" + rows; q1(".bd").scrollTop = 0;
    q1(".bd").querySelectorAll(".rv").forEach(function (b) { b.onclick = function () { EDITING = true; GOT = ""; AT = +b.getAttribute("data-i"); ask(); }; });
    q1(".ft").innerHTML = '<button type="button" class="p" id="tkF">Go to the form to submit</button>';
    q1("#tkF").onclick = function () { var s = D.submit ? $(D.submit) : document.querySelector("#gc-form [type=submit]"); close(); var bar = $("vmdBar"); if (bar) bar.style.display = "none";     /* the draft pill sits on top of Submit; it comes back with the next change */
      if (s) { try { s.scrollIntoView({ behavior: "smooth", block: "center" }); s.focus({ preventScroll: true }); } catch (e) {} } };
    say(miss ? msg + " Tap the red ones to finish them." : msg + " " + (D.after || "Then go to the form and tap Submit."));
  }

  /* ============================== 6. the button ============================== */
  function goBtn(def) { css(); var b = document.createElement("button"); b.type = "button"; b.className = "talkgo"; b.innerHTML = mic(24) + "Talk to fill out"; b.onclick = function () { open(def); }; return b; }
  function mount() { var k = location.pathname.split("/").pop().replace(/\.html$/, ""), d = own(FORMS, k) ? FORMS[k] : null, at = d && document.querySelector(d.at); if (!at) return; var b = goBtn(d); if (d.place === "after") at.insertAdjacentElement("afterend", b); else at.insertBefore(b, at.firstChild); }
  /* gc.js calls this each time it draws a form */
  function gc(m, F) { if (GCQ[m.key] && F) F.insertBefore(goBtn({ title: m.title, steps: gcSteps(m) }), F.firstChild); }

  window.Talk = { open: open, gc: gc, forms: FORMS, _t: { parseNumber: parseNumber, parseDate: parseDate, parseTime: parseTime, pick: pick, norm: norm, read: read } };
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", mount); else mount();
})();
