/* Bright Horizons: reading the authorization emails, matching them to Sitterwise
   bookings and pricing each job. No page code in here, so the tests can run it.

   This repo and the site are public, and the agreement's terms are confidential.
   So no rate, limit or fee is written here, in the README or in the tests, and their
   invoice template isn't in the repo. It all comes from one setup file that is loaded
   once and kept in the browser. */

"use strict";

const BH = (() => {
  const MONTH_NAMES = ["january","february","march","april","may","june","july","august","september","october","november","december"];
  const DAY_RE = `(?:[a-z]+day,?\\s+)?((?:${MONTH_NAMES.join("|")})\\s+\\d{1,2},?\\s+\\d{4})`;
  const TIME_RE = "(\\d{1,2}:\\d{2}\\s*[ap]\\.?m\\.?)";
  const CASE_RE = /\b[0-9A-Z]{3}-[0-9A-Z]{4}-[0-9A-Z]{5}\b/;

  const pad = n => String(n).padStart(2,"0");
  const r2 = n => Math.round((n + Number.EPSILON)*100)/100;
  const tidy = s => String(s ?? "").replace(/\s+/g," ").trim();
  const utc = iso => { const [y,m,d] = iso.split("-").map(Number); return new Date(Date.UTC(y,m-1,d)); };
  const isoOf = d => `${d.getUTCFullYear()}-${pad(d.getUTCMonth()+1)}-${pad(d.getUTCDate())}`;
  const addDays = (iso,n) => { const d = utc(iso); d.setUTCDate(d.getUTCDate()+n); return isoOf(d); };
  const mins = t => { const [h,m] = t.split(":").map(Number); return h*60+m; };
  const spanMin = (s,e) => ((mins(e)-mins(s)+1440)%1440) || 1440;
  const overnight = (s,e) => mins(e) <= mins(s);
  const t12 = t => { const [h,m] = t.split(":").map(Number); return `${h%12||12}:${pad(m)} ${h<12?"AM":"PM"}`; };
  const span = (s,e) => `${t12(s)} to ${t12(e)}`;
  const hm = n => [Math.floor(n/60) ? `${Math.floor(n/60)} hr` : "", n%60 ? `${n%60} min` : ""].filter(Boolean).join(" ") || "0 min";
  const longDate = iso => { const d = utc(iso); return `${MONTH_NAMES[d.getUTCMonth()].replace(/^./,c=>c.toUpperCase())} ${d.getUTCDate()}, ${d.getUTCFullYear()}`; };

  /* ---------- the setup file ---------- */
  const NUMBERS = ["hourlyRate","childrenIncluded","extraChildRate","minimumHours","overtimeAfterHours","overtimeAddOn",
    "holidayPercent","cancelFeeHours","cancelBusinessDays","mileageTrip","mileageOvernight","invoiceWithinDays"];
  function readSetup(text) {
    let r;
    try { r = JSON.parse(text); } catch { throw new Error("that isn't the Bright Horizons setup file"); }
    if (!r || r.kind !== "bright-horizons-setup") throw new Error("that isn't the Bright Horizons setup file");
    for (const k of NUMBERS) if (typeof r[k] !== "number" || !isFinite(r[k]) || r[k] < 0) throw new Error(`the setup file has no usable "${k}"`);
    if (!(r.hourlyRate > 0)) throw new Error("the setup file has no hourly rate");
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(r.cancelCutoff||"")) throw new Error('the setup file has no usable "cancelCutoff"');
    if (!Array.isArray(r.holidays)) throw new Error('the setup file has no "holidays" list');
    const odd = r.holidays.filter(h => !HOLIDAYS[h]);
    if (odd.length) throw new Error(`the setup file names a holiday this app doesn't know: ${odd.join(", ")}`);
    if (!r.agency || !r.agency.name || !r.template) throw new Error("the setup file is missing the agency details or the invoice template");
    return r;
  }

  /* ---------- federal holidays, on the day they are observed ---------- */
  const nth = (m,dow,n) => y => { const d = new Date(Date.UTC(y,m-1,1)); d.setUTCDate(1+((dow-d.getUTCDay()+7)%7)+(n-1)*7); return isoOf(d); };
  const lastMon = m => y => { const d = new Date(Date.UTC(y,m,0)); d.setUTCDate(d.getUTCDate()-((d.getUTCDay()+6)%7)); return isoOf(d); };
  const fixed = (m,day) => y => `${y}-${pad(m)}-${pad(day)}`;
  const HOLIDAYS = {
    "New Year's Day": fixed(1,1), "Martin Luther King Jr. Day": nth(1,1,3), "Washington's Birthday": nth(2,1,3),
    "Memorial Day": lastMon(5), "Juneteenth": fixed(6,19), "Independence Day": fixed(7,4), "Labor Day": nth(9,1,1),
    "Columbus Day": nth(10,1,2), "Veterans Day": fixed(11,11), "Thanksgiving Day": nth(11,4,4), "Christmas Day": fixed(12,25),
  };
  function observed(iso) { const dow = utc(iso).getUTCDay(); return dow === 6 ? addDays(iso,-1) : dow === 0 ? addDays(iso,1) : iso; }
  /* {name, on:"observed"|"actual"} - "actual" is a holiday whose observed day is another date */
  function holidayOn(iso, names) {
    const y = +iso.slice(0,4); let actual = null;
    for (const name of names) for (const yr of [y, y+1]) {   // Jan 1 can be observed on Dec 31
      const day = HOLIDAYS[name](yr);
      if (observed(day) === iso) return {name, on:"observed"};
      if (day === iso) actual = {name, on:"actual", observed: observed(day)};
    }
    return actual;
  }

  /* ---------- the late-cancellation cutoff ---------- */
  function cancelDeadline(careDate, rates, skipHolidays) {
    let d = careDate, left = rates.cancelBusinessDays;
    while (left > 0) {
      d = addDays(d,-1);
      const dow = utc(d).getUTCDay();
      if (dow === 0 || dow === 6) continue;
      if (skipHolidays && holidayOn(d, rates.holidays)?.on === "observed") continue;
      left--;
    }
    return `${d}T${rates.cancelCutoff}`;
  }
  /* cancelledAt is local "YYYY-MM-DDTHH:MM", so plain text comparison is right */
  function cancelCheck(careDate, cancelledAt, rates) {
    const by = cancelDeadline(careDate, rates, false), strict = cancelDeadline(careDate, rates, true);
    const at = String(cancelledAt||"").slice(0,16);
    if (!at) return {known:false, late:false, by, strict};
    return {known:true, late: at > by, unsure: at > strict && at <= by, by, strict};
  }

  /* ---------- reading the pasted authorization emails ---------- */
  const isoFromLong = s => { const m = s.match(/([a-z]+)\s+(\d{1,2}),?\s+(\d{4})/i); return `${m[3]}-${pad(MONTH_NAMES.indexOf(m[1].toLowerCase())+1)}-${pad(m[2])}`; };
  const to24 = s => { const m = s.match(/(\d{1,2}):(\d{2})\s*([ap])/i); let h = +m[1]%12; if (m[3].toLowerCase()==="p") h += 12; return `${pad(h)}:${m[2]}`; };

  function parseEmails(text) {
    const clean = String(text||"").replace(/\r/g,"").replace(/[\u200b-\u200f\u2060\ufeff\u3164\u00ad]/g,"").replace(/[\u00a0\u202f\t]/g," ").replace(/[\u2010-\u2015\u2212]/g,"-")
      .replace(/^[> ]+/gm,"").replace(/\*/g,"").replace(/ {2,}/g," ");
    const marks = [...clean.matchAll(/Care Request Number:\s*([0-9A-Z][0-9A-Z-]{5,})/gi)];
    const emails = [], problems = [];
    const starts = (clean.match(/Scheduled Care for Employee:/gi)||[]).length;
    if (starts > marks.length) problems.push(`${starts-marks.length} email(s) were pasted without the line "Care Request Number," so they weren't read. Copy each one again from the very top.`);
    marks.forEach((m,i) => {
      const body = clean.slice(m.index, marks[i+1]?.index);
      const caseNo = m[1].toUpperCase();
      const employee = tidy((body.match(/Scheduled Care for Employee:\s*([\s\S]*?)\s*(?:Employer:|Preferred Method)/i)||[])[1]);
      const employer = tidy((body.match(/Employer:[ ]*([^\n]*?)(?=\s*(?:\n|Preferred Method|$))/i)||[])[1]);
      const from = body.search(/Date\(s\) of Care:/i);
      const rest = from < 0 ? "" : body.slice(from).replace(/^Date\(s\) of Care:/i,"");
      const to = rest.search(/Care Recipient Details:|IMPORTANT:/i);
      const names = [...body.matchAll(/Care Recipient Details:\s*Name:\s*(.+?)(?=\s*(?:\n|Gender:))/gi)].map(x => tidy(x[1]));
      const {sessions, odd} = readSessions(to < 0 ? rest : rest.slice(0,to), names);
      if (!CASE_RE.test(caseNo) && !/^CAS-\d+$/.test(caseNo)) problems.push(`${caseNo}: the case number doesn't look right. Check that it was copied whole.`);
      if (!employee) problems.push(`${caseNo}: no employee name found. Copy that email again from the top.`);
      if (!sessions.length) problems.push(`${caseNo}: no care dates found. Copy that email again from the top.`);
      odd.forEach(o => problems.push(`${caseNo}: couldn't read part of the care dates ("${o}"), so something may be missing here. Compare it with the email.`));
      emails.push({caseNo, employee, employer, sessions});
    });
    return {emails, problems};
  }
  /* The children on one session. The details further down the email hold the full names,
     which settles names that ran together on one line and lines that aren't names. */
  function readChildren(lines, known) {
    const same = (a,b) => a.toLowerCase() === b.toLowerCase();
    if (!known.length) return {children:[...new Set(lines)], unsure:""};
    const hit = [], unsure = [];
    for (const raw of lines) {
      const l = tidy(raw.replace(/[,;]/g," "));
      const k = known.find(n => same(n,l));
      if (k) { hit.push(k); continue; }
      let left = ` ${l.toLowerCase()} `; const inLine = [];
      for (const n of [...known].sort((a,b) => b.length-a.length)) if (left.includes(` ${n.toLowerCase()} `)) { left = left.replace(` ${n.toLowerCase()} `,"  "); inLine.push(n); }
      hit.push(...inLine); if (left.replace(/[,\s]/g,"")) unsure.push(tidy(left));
    }
    return {children:[...new Set(hit.length ? hit : lines)], unsure:unsure.join(", ")};
  }
  function readSessions(block, childNames) {
    const text = block
      .replace(new RegExp(`${DAY_RE}(?:\\s*-\\s*${DAY_RE})?`,"gi"), (_,a,b) => `\n@DAY ${isoFromLong(a)} ${isoFromLong(b||a)}\n`)
      .replace(new RegExp(`${TIME_RE}\\s*-\\s*${TIME_RE}(?:\\s*-\\s*[\\d.]+\\s*hours?)?(?:\\s*-\\s*([a-z]+))?`,"gi"), (_,a,b,st) => `\n@TIME ${to24(a)} ${to24(b)} ${(st||"").toLowerCase()}\n`)
      .replace(/(Caregiver:|Care Recipient\(s\):)/gi,"\n$1");
    const out = [], odd = []; let range = null, cg = "", needName = false, group = [], kids = null;
    let empty = "";
    const missing = () => { if (empty) odd.push(empty); empty = ""; };
    const close = () => { if (kids) { const c = readChildren(kids, childNames); group.forEach(s => { s.children = c.children; s.unsureKids = c.unsure; }); } group = []; kids = null; };
    for (const raw of text.split("\n")) {
      const line = tidy(raw); if (!line) continue;
      let m;
      if ((m = line.match(/^@DAY (\S+) (\S+)$/))) { close(); missing(); range = [m[1],m[2]]; empty = longDate(m[1]); cg = ""; }
      else if ((m = line.match(/^@TIME (\S+) (\S+) ?(\S*)$/))) {
        if (!range) { odd.push(span(m[1],m[2])); continue; }
        empty = "";
        // "March 9 to March 10, 8 PM to 6 AM" is one night, not two
        const last = overnight(m[1],m[2]) && range[1] > range[0] ? addDays(range[1],-1) : range[1];
        for (let d = range[0], n = 0; d <= last && n < 62; d = addDays(d,1), n++) {
          const s = {date:d, start:m[1], end:m[2], caregiver:cg, status:m[3], children:[], unsureKids:"", ranged: range[0] !== range[1]};
          out.push(s); group.push(s);
        }
      }
      else if ((m = line.match(/^Caregiver:\s*(.*)$/i))) { if (kids) close(); cg = m[1]; needName = !cg; }
      else if ((m = line.match(/^Care Recipient\(s\):\s*(.*)$/i))) { kids = m[1] ? [m[1]] : []; needName = false; }
      else if (/\d{1,2}:\d{2}|\b20\d{2}\b/.test(line)) odd.push(line.slice(0,60));
      else if (kids) kids.push(line);
      else if (needName) { cg = line; needName = false; }
    }
    close(); missing();
    return {sessions:out, odd};
  }

  /* Bright Horizons sends the whole email again when something changes. The last one
     pasted wins for every date on it. */
  function mergeEmails(emails) {
    const cases = new Map();
    for (const e of emails) {
      const had = cases.get(e.caseNo), c = had || {caseNo:e.caseNo, employee:"", employer:"", days:new Map(), lastDays:new Set()};
      c.employee = e.employee || c.employee; c.employer = e.employer || c.employer;
      const byDay = new Map();
      e.sessions.forEach(s => { if (!byDay.has(s.date)) byDay.set(s.date,[]); byDay.get(s.date).push(s); });
      const sig = l => l.map(s=>[s.start,s.end,s.caregiver,s.status,[...s.children].sort()].join("|")).sort().join("/");
      for (const [d,l] of byDay) {
        const old = c.days.get(d);
        c.days.set(d, l.map(s => ({...s, changed: !!old && sig(old) !== sig(l)})));
      }
      c.lastDays = new Set(byDay.keys());
      cases.set(e.caseNo, c);
    }
    const out = [];
    for (const c of cases.values()) for (const [d,l] of c.days) l.forEach(s => out.push({...s, caseNo:c.caseNo, employee:c.employee, employer:c.employer, dropped: !c.lastDays.has(d)}));
    return out.sort((a,b) => a.date.localeCompare(b.date) || a.start.localeCompare(b.start) || a.caseNo.localeCompare(b.caseNo));
  }

  /* ---------- finding each job in the bookings export ---------- */
  const words = s => String(s||"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase().replace(/[^a-z ]+/g," ").split(/\s+/).filter(Boolean);
  function samePerson(a,b) {
    const x = words(a), y = words(b); if (!x.length || !y.length) return false;
    if (x.join(" ") === y.join(" ")) return true;
    const first = x[0].slice(0,4) === y[0].slice(0,4);
    return first && (x[x.length-1] === y[y.length-1] || x.slice(1).some(w => w.length > 3 && y.slice(1).includes(w)));
  }
  const DONE = new Set(["completed","paid"]);
  const looksBH = b => /@(?:[\w-]+\.)*(?:brighthorizons|brighth|bh)\.com$/i.test(b.email) || /bright\s*horizons/i.test(b.client+" "+b.note) || CASE_RE.test(b.jobRaw+" "+b.note);

  /* bookings is null when there is no bookings export at all */
  function matchBookings(sessions, exported) {
    const bookings = exported || [];
    const used = new Set(), taken = new Set(), gone = s => /^cancel/.test(s.status);
    const apart = (s,b) => { const n = Math.abs(mins(b.start)-mins(s.start)); return Math.min(n, 1440-n); };
    const score = (s,b) => (samePerson(b.cg,s.caregiver) ? 8 : 0) + (words(b.client).join(" ") === words(s.employee).join(" ") ? 3 : 0) + (apart(s,b) <= 60 ? 10 : apart(s,b) <= 180 ? 4 : 0)
      + (b.status === "cancelled" ? (gone(s) ? 5 : -9) : DONE.has(b.status) ? (gone(s) ? -9 : 2) : 0);
    const jobs = sessions.map(s => ({s, b:null, how:""}));
    // best pairs first across all the jobs, so one job can't take another's booking
    const assign = (fits,how) => {
      const pairs = [];
      jobs.forEach(j => { if (!j.b) bookings.forEach(b => { if (!b.careJob && !used.has(b) && b.date === j.s.date && fits(j.s,b)) pairs.push({j,b,n:score(j.s,b)}); }); });
      pairs.sort((x,y) => y.n-x.n);
      for (const p of pairs) if (!taken.has(p.j) && !used.has(p.b)) { p.j.b = p.b; p.j.how = how; taken.add(p.j); used.add(p.b); }
    };
    assign((s,b) => samePerson(b.client,s.employee), "name");
    assign((s,b) => looksBH(b) && samePerson(b.cg,s.caregiver) && apart(s,b) <= 60, "caregiver");
    const seen = new Set(sessions.map(s => s.date.slice(0,7)));
    const left = bookings.filter(b => !used.has(b) && !b.careJob && (looksBH(b) || (seen.has(b.date.slice(0,7)) && sessions.some(s => samePerson(b.client,s.employee)))));
    return {jobs: jobs.map(j => ({...newJob(j), noExport:!exported})), left};
  }

  function bookingMinutes(b) {
    if (!b.end) return 0;
    const days = b.endDate ? Math.round((utc(b.endDate)-utc(b.date))/86400000) : (mins(b.end) < mins(b.start) ? 1 : 0);
    const n = mins(b.end)-mins(b.start)+days*1440;
    return n > 0 && n < 1440 ? n : 0;
  }
  function newJob({s,b,how}) {
    const worked = b && DONE.has(b.status) && bookingMinutes(b) > 0;
    const gone = (b && b.status === "cancelled") || /^cancel/.test(s.status);
    return { ...s, booking:b, how, mode: gone ? "cancelled" : "worked", kidCount:String(s.children.length || ""),
      workedStart: worked ? b.start : "", workedEnd: worked ? b.end : "",
      variance:false, cancelledAt:"", extras:[], comment:"" };
  }

  /* ---------- pricing one job ---------- */
  function priceJob(j, rates, today) {
    const lines = [], flags = []; let sendCard = false, needForm = false;
    const flag = (level,text) => flags.push({level,text});
    const typed = parseInt(j.kidCount,10), kidCount = typed >= 0 ? typed : j.children.length;
    const kids = Math.max(kidCount - rates.childrenIncluded, 0);
    const authMin = spanMin(j.start,j.end);
    const b = j.booking;

    if (j.mode === "off") return done();
    if (j.dropped) flag("stop","The newest email for this case doesn't list this date. Check that Bright Horizons still has it before you bill it.");
    if (j.changed) flag("stop","Bright Horizons sent more than one email with this date and they differ. This uses the last one in the box, so make sure that's the newest.");
    if (j.ranged) flag("note","The email gave a range of dates, so each day in it is listed. Leave off any day with no care.");
    if (!b && !j.noExport) flag("stop","No Sitterwise booking found for this family on this date.");
    if (j.how === "caregiver") flag("stop",`Matched to ${b.client}'s booking by caregiver and time, because the family name is different. Check that it's the same job.`);

    else if (b && words(b.client).join(" ") !== words(j.employee).join(" ")) flag("note",`Sitterwise has the name as ${b.client}.`);

    if (!j.employer) flag("stop","The email has no employer, and their invoice has a column for it.");
    if (j.unsureKids && !j.touched?.has("kidCount")) flag("stop",`"${j.unsureKids}" is listed with the children but isn't one of the names in the email. This counts ${j.children.length}, so fix the number if that's wrong.`);
    if (!kidCount) flag("stop","No children found in the email for this date. Enter how many there were.");
    if (today && j.date > today) { flag("note","This date hasn't happened yet, and Bright Horizons turns down invoices for future dates. It goes on once the day has passed."); return done(); }
    if (today && addDays(j.date, rates.invoiceWithinDays) < today) flag("stop",`Their deadline for this date was ${longDate(addDays(j.date, rates.invoiceWithinDays))}. They can refuse it, or the whole invoice.`);
    if (j.mode === "cancelled") {
      if (b && DONE.has(b.status)) flag("stop","The email says cancelled, but Sitterwise shows this job was worked. Check which is right.");
      const c = cancelCheck(j.date, j.cancelledAt, rates);
      const by = `${longDate(c.by.slice(0,10))} at ${t12(c.by.slice(11))}`;
      if (!c.known) flag("stop",`Cancelled, so nothing is billed yet. If the family cancelled after ${by}, enter when they did and the late fee is added. If it wasn't the family who cancelled, leave this off.`);
      else if (c.unsure) flag("stop",`Not billed. The family cancelled before ${by}, but a holiday falls in between, and if Bright Horizons doesn't count it as a business day the fee applies. Ask them.`);
      else if (!c.late) flag("note",`Cancelled on time (by ${by}), so there's no fee.`);
      if (c.late) lines.push({kind:"cancel", desc:"Late cancellation fee", start:j.start, end:j.end, hours:rates.cancelFeeHours, rate:rates.hourlyRate,
        comment:`Family cancelled ${longDate(j.cancelledAt.slice(0,10))} at ${t12(j.cancelledAt.slice(11,16))}`});
      return done();
    }

    const known = !!(j.workedStart && j.workedEnd && j.workedStart !== j.workedEnd);
    if (j.workedStart && j.workedStart === j.workedEnd) flag("stop","The worked times are the same, so they aren't used.");
    const workMin = known ? spanMin(j.workedStart,j.workedEnd) : authMin;
    const notes = [];
    if (!known) flag("stop", b && !DONE.has(b.status) ? "The caregiver hasn't checked out in Sitterwise, so this uses the scheduled hours. Enter the worked times once you have them."
      : "No worked times, so this uses the scheduled hours. Enter the worked times once you have them.");
    if (b && b.cg && j.caregiver && !samePerson(b.cg,j.caregiver)) flag("stop",`Sitterwise has ${b.cg} on this job, but Bright Horizons authorized ${j.caregiver}. The invoice names ${j.caregiver}.`);
    if (b && b.status === "cancelled") flag("stop","This booking is cancelled in Sitterwise.");

    /* Without a signed variance form only the time inside the authorized window bills.
       Everything is in minutes from midnight on the care date. */
    const a0 = mins(j.start), a1 = a0+authMin;
    let w0 = known ? mins(j.workedStart) : a0;
    if (w0-a0 > 720) w0 -= 1440; else if (a0-w0 > 720) w0 += 1440;
    const w1 = w0+workMin;
    const outside = Math.max(a0-w0,0)+Math.max(w1-a1,0);
    const b0 = j.variance ? w0 : Math.max(w0,a0), b1 = j.variance ? w1 : Math.min(w1,a1), billMin = b1-b0;
    if (billMin <= 0) { flag("stop",`The worked times (${span(j.workedStart,j.workedEnd)}) are outside the authorized ${span(j.start,j.end)}, so nothing bills without a signed variance form.`); needForm = true; return done(); }
    const atLeast = n => Math.max(r2(n/60), rates.minimumHours);
    const hours = atLeast(billMin), adds = r2(atLeast(workMin)-atLeast(Math.min(w1,a1)-Math.max(w0,a0)));
    if (outside > 0) {
      const how = [w0 < a0 ? `started ${hm(a0-w0)} early` : "", w1 > a1 ? `ended ${hm(w1-a1)} late` : ""].filter(Boolean).join(" and ");
      if (j.variance) { sendCard = true; notes.push("Signed variance form attached"); flag("note",`The caregiver ${how}. Send the signed variance form with the invoice.`); }
      else if (adds > 0) { needForm = true; flag(outside > 15 ? "stop" : "note",`The caregiver ${how}. That adds ${adds} hours, but they only pay it with a signed variance form, so it's left off until you check that you have one.`); }
      else flag("note",`The caregiver ${how}. It doesn't change the bill, so no variance form is needed.`);
    }
    if (known && w0 > a0+5) flag("note",`The caregiver started ${hm(w0-a0)} late, so it bills from the real start.`);
    const at = n => { const m = ((n%1440)+1440)%1440; return `${pad(Math.floor(m/60))}:${pad(m%60)}`; };
    const start = at(b0), end = at(b1);

    if (hours > r2(billMin/60)) notes.push(`${rates.minimumHours}-hour minimum`);
    let rate = rates.hourlyRate + kids*rates.extraChildRate;
    if (kids) notes.push(`Rate includes ${kids} extra ${kids === 1 ? "child" : "children"}`);
    const hol = holidayOn(j.date, rates.holidays);
    if (hol?.on === "observed") { rate = r2(rate*(1+rates.holidayPercent/100)); notes.push(`Holiday rate, ${hol.name}`); flag("note",`Billed at the holiday rate for ${hol.name}.`); }
    else if (hol) flag("note",`${hol.name} is observed on ${longDate(hol.observed)}, so this date bills at the regular rate.`);
    const regular = Math.min(hours, rates.overtimeAfterHours), ot = r2(hours-regular);
    if (overnight(start,end)) flag("note","This job runs past midnight. It's on one line, under the date it started.");
    if (!known) notes.unshift("Scheduled hours, not confirmed");
    const split = ot > 0 ? at(b0+rates.overtimeAfterHours*60) : end;
    lines.push({kind:"care", desc:"In-home care", start, end:split, hours:regular, rate, comment:notes.join(". ")});
    if (ot > 0) {
      lines.push({kind:"overtime", desc:"In-home care, overtime", start:split, end, hours:ot, rate:r2(rate+rates.overtimeAddOn), comment:`Overtime, hours past ${rates.overtimeAfterHours} on this reservation`});
      flag("note",[`${ot} overtime hours.`, tidy(rates.overtimeNote)].filter(Boolean).join(" "));
    }
    const has = mileage => j.extras.some(x => tidy(x.desc) && parseFloat(x.amount) > 0 && /mileage/i.test(x.desc) === mileage);
    const owed = [b?.reimb > 0 && !has(false) ? `a $${b.reimb.toFixed(2)} reimbursement${b.reimbDesc ? ` (${b.reimbDesc})` : ""}` : "", b?.milAmt > 0 && !has(true) ? `$${b.milAmt.toFixed(2)} of mileage` : ""].filter(Boolean);
    if (owed.length) flag("stop",`The booking has ${owed.join(" and ")}. If Bright Horizons approved it ahead of time, add it as an extra. Otherwise leave it off.`);
    return done(!known);

    function done(estimated=false) {
      const dead = j.mode === "off" || (j.mode === "cancelled" && !lines.length);
      if (dead && j.mode === "cancelled" && j.extras.length) flag("stop","The extra is left off, because nothing else bills for this cancelled job.");
      if (!dead) for (const x of j.extras) {
        const amount = r2(parseFloat(x.amount)||0), desc = tidy(x.desc);
        if (!desc && !amount) continue;
        if (!desc || !(amount > 0)) flag("stop","An extra needs both a description and an amount. It's left off until it has them.");
        else if (!x.approved) flag("stop",`${desc} is left off until you check that Bright Horizons approved it.`);
        else lines.push({kind:"extra", desc, start:"", end:"", hours:null, rate:null, amount, comment:`${desc}, approved by Bright Horizons`});
      }
      for (const l of lines) if (l.amount === undefined) l.amount = r2(l.hours*l.rate);
      if (lines.length && tidy(j.comment)) lines[0].comment = [lines[0].comment, tidy(j.comment)].filter(Boolean).join(". ");
      return {lines, flags, estimated, sendCard, needForm, kidCount, total:r2(lines.reduce((a,l) => a+l.amount, 0))};
    }
  }

  /* ---------- the whole invoice ---------- */
  function buildInvoice(jobs, rates, today) {
    const priced = jobs.map(j => ({j, p:priceJob(j,rates,today)}));
    // two reservations in one day: the overtime mark counts each one by itself
    const days = new Map();
    for (const x of priced) { const h = x.p.lines.filter(l => l.kind === "care" || l.kind === "overtime").reduce((a,l) => a+l.hours, 0);
      if (h) { const k = [x.j.caseNo,x.j.date,words(x.j.caregiver).join(" ")].join("|"); days.set(k, [...(days.get(k)||[]), {x,h}]); } }
    for (const l of days.values()) if (l.length > 1 && l.reduce((a,o) => a+o.h, 0) > rates.overtimeAfterHours)
      l[l.length-1].x.p.flags.push({level:"stop", text:`With the other part of this day, that's ${r2(l.reduce((a,o) => a+o.h, 0))} hours for the same caregiver. Overtime isn't added across the two, so ask Bright Horizons if you want to bill it.`});
    const rows = priced.flatMap(({j,p}) => p.lines.map(l => ({...l, caseNo:j.caseNo, employee:j.employee, employer:j.employer, children:j.children, kidCount:p.kidCount, caregiver:j.caregiver, date:j.date, estimated:p.estimated && l.kind !== "extra"})));
    const dates = rows.map(r => r.date).sort();
    return { priced, rows, total:r2(rows.reduce((a,r) => a+r.amount, 0)), first:dates[0]||null, last:dates[dates.length-1]||null,
      sendBy: dates.length ? addDays(dates[0], rates.invoiceWithinDays) : null,
      draft: priced.some(x => x.p.estimated && x.p.lines.length),
      forms: priced.filter(x => x.p.sendCard).map(x => x.j), formsNeeded: priced.filter(x => x.p.needForm).map(x => x.j) };
  }

  return { readSetup, holidayOn, cancelDeadline, cancelCheck, parseEmails, mergeEmails, samePerson, looksBH, matchBookings, priceJob, buildInvoice,
    addDays, longDate, t12, span, hm, overnight };
})();
