// Run with: npm test
// Everyone and every number here is made up, the rates included.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";

const BH = vm.runInNewContext(readFileSync(new URL("../bright-horizons-rules.js", import.meta.url), "utf8") + "\n;BH");
const plain = x => JSON.parse(JSON.stringify(x));
const RATES = { kind:"bright-horizons-setup", hourlyRate:50, childrenIncluded:3, extraChildRate:2, minimumHours:3, overtimeAfterHours:9, overtimeAddOn:7,
  holidayPercent:20, holidays:["New Year's Day","Independence Day","Labor Day","Christmas Day"], cancelFeeHours:3, cancelBusinessDays:3, cancelCutoff:"15:00",
  mileageTrip:11, mileageOvernight:22, invoiceWithinDays:20, sendTo:"billing@example.com",
  agency:{name:"Test Agency"}, template:"x" };

const email = (caseNo, employee, days, kids=["Ann Sample","Ben Sample"]) => `A Message from Back-Up Care Advantage

Care Request Number: ${caseNo}

Dear Sitterwise,

Scheduled Care for Employee:
${employee}
Employer: Example Co
Care Location:
1 Example Street, San Diego, CA, 92101

Date(s) of Care:

${days.map(([a,b,cg,s,e]) => `${a} - ${b}
Caregiver: ${cg}
${s} - ${e} - 5 hours - Confirmed
Care Recipient(s):
${kids.join("\n")}
`).join("\n")}
${kids.map(k => `Care Recipient Details:\nName: ${k}\nGender: None\nDOB: January 1, 2020\n`).join("\n")}
IMPORTANT: Caregivers are required to make an introductory call.
`;
const D = n => `March ${n}, 2027`;
const read = text => BH.mergeEmails(BH.parseEmails(text).emails);
const booking = o => ({client:"Pat Sample", email:"", svc:"Corporate (Invoiced)", jobRaw:"", careJob:false, date:"2027-03-09", start:"09:00", endDate:"2027-03-09", end:"14:00", cg:"Cara Giver", status:"completed", reimb:0, reimbDesc:"", milAmt:0, note:"", ...o});
const one = (o={}, sess={}) => { const m = BH.matchBookings([{...read(email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(9),"Cara Giver","09:00 AM","02:00 PM"]]))[0], ...sess}], o === null ? [] : [booking(o)]); return m.jobs[0]; };
const price = j => BH.priceJob(j, RATES);
const stops = p => p.flags.filter(f => f.level === "stop").map(f => f.text).join(" ");

test("reads the case, employee, children, caregiver and times", () => {
  const [s] = read(email("10X-AAAA-BBBBB","Pat Q Sample",[[D(9),D(9),"Cara Giver","09:00 AM","12:30 PM"]]));
  assert.deepEqual([s.caseNo,s.employee,s.employer,s.date,s.start,s.end,s.caregiver,plain(s.children)], ["10X-AAAA-BBBBB","Pat Q Sample","Example Co","2027-03-09","09:00","12:30","Cara Giver",["Ann Sample","Ben Sample"]]);
});
test("reads the same thing when the copy lost its line breaks, or was quoted", () => {
  const t = email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(9),"Cara Giver","09:00 AM","02:00 PM"],[D(10),D(10),"Dee Giver","06:00 PM","11:00 PM"]]);
  const good = plain(read(t));
  assert.equal(good.length, 2);
  const flat = t.replace(/\n+/g," ").replace("Pat Sample","Pat Sample\n");
  assert.deepEqual(plain(read(flat)).map(s => [s.date,s.start,s.caregiver,s.children]), good.map(s => [s.date,s.start,s.caregiver,s.children]));
  assert.deepEqual(plain(read(t.replace(/^/gm,"> "))), good);
});
test("several emails, a date range, and a newer email that replaces an older one", () => {
  const a = email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(9),"Cara Giver","09:00 AM","02:00 PM"],[D(12),D(12),"Cara Giver","09:00 AM","02:00 PM"]]);
  const b = email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(9),"Dee Giver","09:00 AM","03:00 PM"]]);
  const c = email("10X-CCCC-DDDDD","Lee Other",[[D(15),D(17),"Cara Giver","08:00 AM","01:00 PM"]]);
  const l = read(a+b+c);
  assert.deepEqual(plain(l.map(s => [s.date,s.end,s.changed,s.dropped,s.ranged])), [["2027-03-09","15:00",true,false,false],["2027-03-12","14:00",false,true,false],
    ["2027-03-15","13:00",false,false,true],["2027-03-16","13:00",false,false,true],["2027-03-17","13:00",false,false,true]]);
  assert.equal(read(a+a).length, 2);
  assert.equal(read(a+a).some(s => s.changed), false);
});
test("a half-copied email is reported, not dropped", () => {
  const {problems} = BH.parseEmails("Care Request Number: 10X-AAAA-BBBBB\nDear Sitterwise,");
  assert.equal(problems.length, 2);
});
test("bills the hours worked, with the minimum", () => {
  assert.equal(price(one()).total, 250);
  assert.equal(price(one({end:"13:20"})).total, 216.5);          // 4.33 hours
  const p = price(one({end:"10:30"}));
  assert.equal(p.total, 150); assert.match(p.lines[0].comment, /3-hour minimum/);
});
test("extra time waits for the signed variance form", () => {
  const j = one({end:"16:00"});
  assert.equal(price(j).total, 250); assert.equal(price(j).needForm, true); assert.match(stops(price(j)), /ended 2 hr late/);
  assert.equal(price(j).lines[0].end, "14:00");                    // the printed times fit the hours billed
  j.variance = true;
  const p = price(j); assert.equal(p.total, 350); assert.equal(p.sendCard, true); assert.equal(stops(p), ""); assert.equal(p.lines[0].end, "16:00");
  // inside the minimum there's nothing extra to bill, so no form is needed
  const q = price(one({end:"11:30"},{end:"10:00"})); assert.equal(stops(q), ""); assert.equal(q.needForm, false); assert.equal(q.total, 150);
  assert.match(stops(price(one({start:"08:00"}))), /started 1 hr early/);
});
test("a late caregiver bills from the real start", () => {
  assert.equal(price(one({start:"10:00"})).total, 200);
  const j = one({start:"10:00",end:"15:00"});                      // moved an hour: the last hour needs a form
  assert.equal(price(j).total, 200); assert.equal(price(j).needForm, true);
  j.variance = true; assert.equal(price(j).total, 250);
});
test("worked times outside the authorization bill nothing without a form", () => {
  const p = price(one({start:"16:00",end:"20:00"})); assert.equal(p.total, 0); assert.match(stops(p), /outside the authorized/);
});
test("dates that haven't happened stay off, and dates past the deadline are flagged", () => {
  assert.equal(BH.priceJob(one(), RATES, "2027-03-08").total, 0);
  assert.equal(BH.priceJob(one(), RATES, "2027-03-29").flags.length, 0);
  assert.match(stops(BH.priceJob(one(), RATES, "2027-03-30")), /deadline/);
});
test("missing employer or children are flagged", () => {
  assert.match(stops(price(one({},{employer:""}))), /no employer/);
  assert.match(stops(price(one({},{children:[]}))), /No children/);
});
test("odd copies: wraps, dashes, lower case, weekdays, single dates, a lost case number", () => {
  const good = email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(9),"Cara Giver","09:00 AM","02:00 PM"],[D(10),D(10),"Dee Giver","06:00 PM","11:00 PM"]]);
  const want = plain(read(good)).map(s => [s.date,s.start,s.end,s.caregiver,s.children]);
  for (const t of [good.replace("March 10, 2027 - March 10, 2027","March 10, 2027 -\nMarch 10,\n2027"), good.replace("March 10, 2027 - March 10, 2027","Wednesday, March 10, 2027"),
    good.replace("06:00 PM - 11:00 PM - 5 hours","06:00 pm \u2014 11:00 pm \u2014 5\nhours"), good.replace("March 10, 2027 -","\u200bMarch 10, 2027 \u2013")]) {
    assert.deepEqual(plain(read(t)).map(s => [s.date,s.start,s.end,s.caregiver,s.children]), want);
    assert.equal(BH.parseEmails(t).problems.length, 0);
  }
  assert.equal(BH.parseEmails(good.replace("March 10, 2027 - March 10, 2027","Marzo 10 2027")).problems.length, 1);
  assert.match(BH.parseEmails(good + good.slice(good.indexOf("Scheduled Care"))).problems[0], /1 email\(s\)/);
});
test("children with names inside other names, and lines that aren't names", () => {
  const t = email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(9),"Cara Giver","09:00 AM","02:00 PM"]],["Ann Sample","Joann Sample","Ben Sample"]);
  const just = t.replace("Care Recipient(s):\nAnn Sample\n","Care Recipient(s):\n");
  assert.deepEqual(plain(read(just)[0].children), ["Joann Sample","Ben Sample"]);
  const [s] = read(just.replace("Joann Sample\nBen Sample","Joann Sample\nBen Sample\nPlease call ahead"));
  assert.equal(s.children.length, 2); assert.match(s.unsureKids, /call ahead/);
});
test("a date whose time can't be read is reported", () => {
  const t = email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(9),"Cara Giver","09:00 AM","02:00 PM"],[D(10),D(10),"Cara Giver","9 AM","2 PM"]]);
  assert.match(BH.parseEmails(t).problems.join(" "), /March 10, 2027/);
});
test("the number of children can be corrected", () => {
  const j = one({},{unsureKids:"x"}); assert.match(stops(price(j)), /isn't one of the names/);
  j.kidCount = "5"; j.touched = new Set(["kidCount"]); const p = price(j); assert.equal(stops(p), ""); assert.equal(p.total, 270);
});
test("names that share only family words are different people", () => {
  assert.equal(BH.samePerson("Maria de la Cruz","Juan de la Cruz"), false);
  assert.equal(BH.samePerson("Pat Sampleton","Pat Sampleton Example Cruz"), true);
  assert.equal(BH.samePerson("Jacquelyn Snow","Jacque Snow"), true);
});
test("cancelled in the email but worked in Sitterwise", () => assert.match(stops(price(one({},{status:"cancelled"}))), /shows this job was worked/));
test("the same start and end time isn't a 24-hour job", () => {
  const j = one(); j.workedEnd = j.workedStart; j.variance = true; assert.equal(price(j).total, 250); assert.equal(price(j).estimated, true);
});
test("two parts of one day past the overtime mark are flagged", () => {
  const a = one(), b = one({start:"15:00",end:"22:00"},{start:"15:00",end:"22:00"});
  assert.match(BH.buildInvoice([a,b], RATES).priced[1].p.flags.map(f => f.text).join(" "), /12 hours/);
});
test("one overnight written as two dates is one job", () => {
  const l = read(email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(10),"Cara Giver","08:00 PM","06:00 AM"]]));
  assert.deepEqual(plain(l.map(s => s.date)), ["2027-03-09"]);
});
test("overtime is its own line, and extra children raise the rate", () => {
  const p = price(one({end:"20:00"},{end:"20:00", children:["a","b","c","d","e"]}));
  assert.deepEqual(plain(p.lines.map(l => [l.kind,l.hours,l.rate,l.amount])), [["care",9,54,486],["overtime",2,61,122]]);
  assert.deepEqual(plain(p.lines.map(l => [l.start,l.end])), [["09:00","18:00"],["18:00","20:00"]]);
});
test("overnight jobs", () => {
  const p = price(one({start:"20:00",end:"01:00",endDate:"2027-03-10"},{start:"20:00",end:"01:00"}));
  assert.equal(p.total, 250); assert.match(p.flags[0].text, /past midnight/);
});
test("holidays bill on the observed day only", () => {
  const h = d => plain(BH.holidayOn(d, RATES.holidays));
  assert.equal(h("2026-12-25").on, "observed");
  assert.deepEqual(h("2027-07-04"), {name:"Independence Day", on:"actual", observed:"2027-07-05"});
  assert.equal(h("2027-07-05").on, "observed");
  assert.equal(h("2027-12-31").name, "New Year's Day");            // Jan 1, 2028 is a Saturday
  assert.equal(h("2027-09-06").name, "Labor Day");
  assert.equal(h("2027-03-09"), null);
  assert.equal(price(one({date:"2027-07-05",endDate:"2027-07-05"},{date:"2027-07-05"})).total, 300);
  assert.equal(price(one({date:"2027-07-04",endDate:"2027-07-04"},{date:"2027-07-04"})).total, 250);
});
test("late cancellation", () => {
  // Tuesday March 9: three business days before is Thursday March 4, 3 PM
  assert.equal(BH.cancelDeadline("2027-03-09", RATES, false), "2027-03-04T15:00");
  assert.equal(BH.cancelDeadline("2027-07-07", RATES, true), "2027-07-01T15:00");  // skips Monday July 5
  assert.equal(BH.cancelDeadline("2027-07-07", RATES, false), "2027-07-02T15:00");
  const j = one({status:"cancelled"});
  assert.equal(price(j).total, 0); assert.match(stops(price(j)), /nothing is billed yet/);
  j.cancelledAt = "2027-03-04T15:00"; assert.equal(price(j).total, 0);
  j.cancelledAt = "2027-03-04T15:01"; assert.equal(price(j).total, 150); assert.equal(price(j).lines[0].kind, "cancel");
  j.date = "2027-07-07"; j.cancelledAt = "2027-07-02T10:00";
  assert.equal(price(j).total, 0); assert.match(stops(price(j)), /holiday/);
});
test("extras need an approval", () => {
  const j = one({reimb:12, reimbDesc:"parking"});
  assert.match(stops(price(j)), /\$12.00 reimbursement \(parking\)/);
  j.extras.push({desc:"Parking", amount:"12", approved:false});
  assert.equal(price(j).total, 250);
  j.extras[0].approved = true;
  assert.equal(price(j).total, 262);
  assert.equal(stops(price(j)), "");
  j.extras.push({desc:"", amount:"", approved:false}); assert.equal(price(j).total, 262);
  j.extras = [{desc:"", amount:"", approved:false}]; assert.match(stops(price(j)), /parking/);
  j.extras = [{desc:"Parking", amount:"12", approved:true}];
  j.extras[0].desc = "Mileage"; assert.match(stops(price(j)), /parking/);   // mileage doesn't settle the parking
});
test("matching: name, reassigned, unfinished, wrong caregiver, missing", () => {
  const s = read(email("10X-AAAA-BBBBB","José Q Sample",[[D(9),D(9),"Cara Giver","09:00 AM","02:00 PM"]]));
  const m = BH.matchBookings(s, [booking({client:"Jose Sample",status:"cancelled",cg:"Dee Giver"}), booking({client:"Jose Sample"})]);
  assert.equal(m.jobs[0].booking.status, "completed"); assert.equal(m.left.length, 1);
  const odd = BH.matchBookings(s, [booking({client:"Q Typo", email:"q@brighthorizons.com"})]);
  assert.match(stops(price(odd.jobs[0])), /family name is different/);
  const p = price(one({status:"confirmed"})); assert.equal(p.estimated, true); assert.equal(p.total, 250); assert.match(stops(p), /hasn't checked out/);
  assert.match(stops(price(one({cg:"Dee Giver"}))), /Dee Giver/);
  assert.match(stops(price(one(null))), /No Sitterwise booking/);
});
test("Bright Horizons bookings with no email are listed; Care.com and private ones aren't", () => {
  const m = BH.matchBookings([one()], [booking(), booking({client:"Zed Alpha",email:"zed@bh.com"}), booking({client:"Yan Beta",note:"case 104-ABCD-EFGHJ"}),
    booking({client:"Care Family",email:"x@care.com",jobRaw:"5551234",careJob:true}), booking({client:"Private Family",svc:"Babysitter"})]);
  assert.deepEqual(plain(m.left.map(b => b.client)), ["Zed Alpha","Yan Beta"]);
});
test("two jobs the same day for one family each get their own booking", () => {
  const s = read(email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(9),"Cara Giver","09:00 AM","02:00 PM"],[D(9),D(9),"Dee Giver","03:00 PM","08:00 PM"]]));
  const m = BH.matchBookings(s, [booking({cg:"Dee Giver",start:"15:00",end:"20:00"}), booking()]);
  assert.deepEqual(plain(m.jobs.map(j => [j.start,j.workedStart])), [["09:00","09:00"],["15:00","15:00"]]);
});
test("split days: a cancelled morning doesn't take the afternoon's booking", () => {
  const s = read(email("10X-AAAA-BBBBB","Pat Sample",[[D(9),D(9),"Cara Giver","09:00 AM","12:00 PM"],[D(9),D(9),"Cara Giver","03:00 PM","10:00 PM"]]));
  const m = BH.matchBookings(s, [booking({end:"12:00",status:"cancelled"}), booking({start:"15:00",end:"22:00"})]);
  assert.deepEqual(plain(m.jobs.map(j => [j.mode,j.workedStart])), [["cancelled",""],["worked","15:00"]]);
});
test("a Care.com booking is never used, even with the same family name", () => {
  const m = BH.matchBookings([one()], [booking({careJob:true, jobRaw:"5551234"})]);
  assert.equal(m.jobs[0].booking, null);
});
test("invoice total, draft mark and send-by date", () => {
  const a = one(), b = one({status:"confirmed", date:"2027-03-20"},{date:"2027-03-20"}), c = one(); c.mode = "off";
  const inv = BH.buildInvoice([a,b,c], RATES);
  assert.deepEqual([inv.total,inv.draft,inv.sendBy,inv.rows.length], [500,true,"2027-03-29",2]);
});
test("the setup file is checked", () => {
  assert.equal(BH.readSetup(JSON.stringify(RATES)).hourlyRate, 50);
  for (const bad of ["nope", "{}", JSON.stringify({...RATES, minimumHours:"3"}), JSON.stringify({...RATES, holidays:["Pie Day"]}), JSON.stringify({...RATES, cancelCutoff:"5pm"}), JSON.stringify({...RATES, template:""})])
    assert.throws(() => BH.readSetup(bad));
});
