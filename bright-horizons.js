/* Bright Horizons: the card on the page and the workbook. The reading and pricing is
   in bright-horizons-rules.js. Uses a few helpers from app.js ($, esc, money, readWB,
   sheetRows, colFinder, isoDate, hhmm, money2num, cleanName) and the bookings export
   dropped in step 1. Changes nothing the Care.com invoice reads.
   The invoice is their own Excel template, filled in. It comes from the setup file. */

"use strict";

(() => {
  const root = $("card-bh"); if (!root) return;
  const SETUP_KEY = "sw-bh-setup";
  const B = { rates:null, jobs:[], left:[], problems:[], month:"", bookName:"", stale:"", built:null };

  root.innerHTML = `
    <h2>Bright Horizons <span class="badge">its own invoice</span></h2>
    <p class="sub">A separate invoice with its own rules. It uses the bookings export from step 1 and the authorization emails Bright Horizons sends for each job. You don't need the Care.com file for this one.</p>
    <div class="callout" id="bh-norates">
      <b>First time on this computer:</b> choose the file named <b>bright-horizons-setup.json</b>. This browser remembers it after that.
    </div>
    <div class="btn-row" style="margin-top:0">
      <label class="btn btn-ghost" for="bh-ratefile" id="bh-ratebtn" style="padding:9px 18px;font-size:13.5px">Choose the setup file</label>
      <input type="file" id="bh-ratefile" accept=".json" class="sr">
      <span class="hint" id="bh-ratehint"></span>
    </div>
    <h3 class="bh-h">Authorization emails</h3>
    <p class="sub" style="margin-bottom:8px">Open each email titled "Sitterwise Authorization for Care," select all of it, copy, and paste it here. Paste them one after another, <b>oldest first</b>. They stay in this browser.</p>
    <textarea id="bh-emails" rows="7" aria-label="Authorization emails" placeholder="Paste the emails here"></textarea>
    <div class="btn-row">
      <button class="btn btn-primary" id="bh-read" disabled>Read the Bright Horizons jobs</button>
      <span class="hint" id="bh-hint"></span>
    </div>
    <div class="err" id="bh-err"></div>
    <div id="bh-out" style="display:none">
      <div class="set-grid" style="margin-top:22px">
        <div class="field"><label for="bh-month">Month</label><select id="bh-month"></select></div>
        <div class="field"><label for="bh-num">Invoice #</label><input id="bh-num" type="text"></div>
        <div class="field"><label for="bh-who">Billing contact</label><input id="bh-who" type="text"></div>
      </div>
      <div class="callout" id="bh-stale" style="display:none;margin-top:16px"></div>
      <div class="chips" id="bh-chips"></div>
      <div id="bh-jobs"></div>
      <div id="bh-left"></div>
      <div class="dl-zone">
        <div class="tot" id="bh-total"></div>
        <div class="hint" id="bh-send" style="margin-bottom:14px"></div>
        <button class="btn btn-primary" id="bh-build">Download the Bright Horizons invoice</button>
      </div>
      <div class="err" id="bh-err2"></div>
    </div>`;

  /* ---------- rates ---------- */
  const tidy = s => String(s ?? "").replace(/\s+/g," ").trim();
  const store = { get(){ try { return localStorage.getItem(SETUP_KEY); } catch { return null; } }, set(v){ try { localStorage.setItem(SETUP_KEY,v); return true; } catch { return false; } } };
  function useRates(text) { B.rates = BH.readSetup(text); showRates(); }
  function showRates() {
    $("bh-norates").style.display = B.rates ? "none" : "";
    $("bh-ratebtn").textContent = B.rates ? "Change the setup file" : "Choose the setup file";
    $("bh-ratehint").textContent = B.rates ? `Rates loaded: ${money(B.rates.hourlyRate)} an hour` : "";
    ready();
  }
  function ready() {
    $("bh-read").disabled = !(B.rates && $("bh-emails").value.trim());
    $("bh-hint").textContent = !B.rates ? "Choose the setup file first."
      : S.bookFile ? `Checks the emails against ${S.bookFile.name}.`
      : "No bookings export yet, so jobs would use the scheduled hours. Add it in step 1 to use the hours worked.";
  }
  const fail = (id,msg) => { $(id).textContent = msg; $(id).style.display = msg ? "block" : "none"; };
  $("bh-ratefile").addEventListener("change", async e => {
    const f = e.target.files[0]; if (!f) return;
    fail("bh-err","");
    try { const t = await readText(f); useRates(t); if (!store.set(t)) $("bh-ratehint").textContent += ". This browser can't remember it, so choose it again next time."; if (B.jobs.length) draw(); }
    catch(err) { fail("bh-err","Couldn't use that file: " + err.message + "."); }
    e.target.value = "";
  });
  const changed = what => { ready(); if (B.jobs.length) { B.stale = `You changed ${what}. Press Read the Bright Horizons jobs again before you download. What you've filled in stays.`; refresh(); } };
  $("bh-emails").addEventListener("input", () => changed("the emails"));
  $("file-book").addEventListener("change", () => changed("the bookings export"));
  try { const t = store.get(); if (t) useRates(t); else showRates(); } catch { showRates(); }

  /* ---------- reading ---------- */
  async function readBookings() {
    if (!S.bookFile) return null;
    const rows = sheetRows(await readWB(S.bookFile)), col = colFinder(rows[0]);
    const C = { careJob:col("care.com job number","care.com job #","care job number"), client:col("client name"), email:col("client email"), svc:col("service type"),
      date:col("start date"), start:col("start time"), endDate:col("end date"), end:col("end time"), cg:col("caregiver name"), status:(rows[0]||[]).findIndex(h => tidy(h).toLowerCase() === "status"),
      reimb:col("reimbursement"), reimbDesc:col("reimbursement description"), milAmt:col("mileage amount"), note:col("admin notes") };
    for (const [k,label] of [["client","Client Name"],["date","Start Date"],["start","Start Time"],["end","End Time"],["cg","Caregiver Name"],["status","Status"]])
      if (C[k] === -1) throw new Error(`the bookings export is missing the "${label}" column`);
    const at = (r,k) => C[k] > -1 ? r[C[k]] : null;
    return rows.slice(1).filter(r => r && r.some(c => c !== null && c !== "")).map(r => {
      const jobRaw = String(at(r,"careJob") ?? "").trim();
      return { client:cleanName(at(r,"client")), email:String(at(r,"email") ?? "").trim(), svc:String(at(r,"svc") ?? "").trim(), jobRaw, careJob:!/^CAS-/i.test(jobRaw) && jobNums(jobRaw).length > 0,
        date:isoDate(at(r,"date")), start:hhmm(at(r,"start")), endDate:isoDate(at(r,"endDate")), end:hhmm(at(r,"end")), cg:cleanName(at(r,"cg")),
        status:String(at(r,"status") ?? "").trim().toLowerCase(), reimb:money2num(at(r,"reimb")), reimbDesc:String(at(r,"reimbDesc") ?? "").replace(/\s+/g," ").trim(),
        milAmt:money2num(at(r,"milAmt")), note:String(at(r,"note") ?? "") };
    }).filter(b => b.date && b.start);
  }

  $("bh-read").addEventListener("click", async () => {
    fail("bh-err",""); fail("bh-err2","");
    try {
      const {emails, problems} = BH.parseEmails($("bh-emails").value);
      if (!emails.length) throw new Error('no authorization emails found in the box. Each one should include the line "Care Request Number"');
      const sessions = BH.mergeEmails(emails);
      if (!sessions.length) throw new Error(problems.join(" ") || "no care dates found");
      const {jobs, left} = BH.matchBookings(sessions, await readBookings());
      // a second read keeps what was filled in the first time
      const olds = [...B.jobs], news = [...jobs], day = (l,j) => l.filter(x => x.caseNo === j.caseNo && x.date === j.date);
      const keep = (j,o) => { for (const f of o.touched||[]) j[f] = o[f]; j.touched = new Set(o.touched); j.extras = o.extras.map(x => ({...x})); olds.splice(olds.indexOf(o),1); news.splice(news.indexOf(j),1); };
      for (const j of [...news]) { const o = olds.find(x => ["caseNo","date","start","caregiver"].every(f => x[f] === j[f])); if (o) keep(j,o); }
      for (const j of [...news]) { const o = day(olds,j); if (o.length === 1 && day(news,j).length === 1) keep(j,o[0]); }   // its time or caregiver changed
      Object.assign(B, {stale:"", jobs, left, problems, bookName:S.bookFile ? S.bookFile.name : ""});
      const count = {}; jobs.forEach(j => { const m = j.date.slice(0,7); count[m] = (count[m]||0)+1; });
      const months = Object.keys(count).sort();
      if (!count[B.month]) B.month = months.slice().sort((a,b) => count[b]-count[a] || b.localeCompare(a))[0];
      $("bh-month").innerHTML = months.map(m => `<option value="${m}"${m===B.month?" selected":""}>${MONTHS[+m.slice(5)-1]} ${m.slice(0,4)} (${count[m]})</option>`).join("");
      if (!$("bh-num").value.trim() || /^SW-BH-\d{4}-\d\d$/.test($("bh-num").value)) $("bh-num").value = `SW-BH-${B.month}`;
      if (!$("bh-who").value.trim()) $("bh-who").value = B.rates.agency.contact || "";
      $("bh-out").style.display = "block";
      draw();
      $("bh-out").scrollIntoView({behavior:"smooth", block:"start"});
    } catch(e) {
      console.error(e); $("bh-out").style.display = "none";
      fail("bh-err","Couldn't read the jobs: " + e.message + ".");
    }
  });
  $("bh-month").addEventListener("change", () => { B.month = $("bh-month").value; $("bh-num").value = `SW-BH-${B.month}`; draw(); });

  /* ---------- the review list ---------- */
  const shown = () => B.jobs.filter(j => j.date.startsWith(B.month));

  function draw() {
    $("bh-jobs").innerHTML = shown().map((j,i) => `<div class="cl" data-bh="${i}">
      <div class="cl-h"><span class="nm">${esc(j.employee || "No name found")}</span><span class="to">${esc(j.caseNo)}</span><span class="amt" data-amt></span></div>
      <div class="cl-meta">
        <span class="pill multi">${esc(BH.longDate(j.date))}</span><span class="pill skip">${esc(j.caregiver || "no caregiver named")}</span><span class="pill skip">${esc(j.employer || "no employer")}</span>
        <span class="pill skip">authorized ${esc(BH.span(j.start,j.end))}</span><span class="pill skip">${esc(j.children.join(", ") || "no children listed")}</span>
      </div>
      <div class="bh-ctl">
        <label>This job <select data-f="mode"><option value="worked">Care was given</option><option value="cancelled">It was cancelled</option><option value="off">Leave it off this invoice</option></select></label>
        <span data-show="worked"><label>Worked from <input type="time" data-f="workedStart"></label> <label>to <input type="time" data-f="workedEnd"></label></span>
        <label>Children <input type="number" data-f="kidCount" min="0" step="1" style="width:62px"></label>
        <label data-show="card"><input type="checkbox" data-f="variance"> I have the variance form (or timecard) the family signed</label>
        <label data-show="cancelled">Family cancelled on <input type="datetime-local" data-f="cancelledAt"></label>
      </div>
      <div class="cl-b"><table data-lines></table>
        <div data-flags></div>
        <div data-extras></div>
        <div class="cl-add"><button type="button" class="sg bh-add" data-add="">Add an extra</button>
          <button type="button" class="sg bh-add" data-add="mileage">Add mileage</button>
          <input type="text" data-f="comment" placeholder="Comment to print on the invoice (optional)" aria-label="Comment to print on the invoice"></div>
      </div></div>`).join("");
    shown().forEach((j,i) => {
      const box = root.querySelector(`[data-bh="${i}"]`);
      box.querySelectorAll("[data-f]").forEach(el => {
        const f = el.dataset.f, check = el.type === "checkbox";
        if (check) el.checked = j[f]; else el.value = j[f];
        el.addEventListener("input", () => { j[f] = check ? el.checked : el.value; (j.touched = j.touched || new Set()).add(f); refresh(); });
      });
      box.querySelectorAll("[data-add]").forEach(b => b.addEventListener("click", () => {
        const late = BH.overnight(j.workedStart||j.start, j.workedEnd||j.end);
        j.extras.push(b.dataset.add ? {desc:"Mileage", amount:String(late ? B.rates.mileageOvernight : B.rates.mileageTrip), approved:false} : {desc:"", amount:"", approved:false});
        drawExtras(box,j); refresh();
      }));
      drawExtras(box,j);
    });
    const odd = B.left.filter(b => b.date.startsWith(B.month) || !B.jobs.some(j => j.date.slice(0,7) === b.date.slice(0,7)));
    const items = B.problems.map(p => `<li>${esc(p)}</li>`).concat(odd.map(b => `<li><b>${esc(b.client)}</b>, ${esc(BH.longDate(b.date))}, ${esc(BH.span(b.start,b.end||b.start))}, ${esc(b.cg||"no caregiver")}: ${b.status==="cancelled"
      ? "cancelled, and there's no authorization email for it here. If Bright Horizons never authorized it, there's nothing to bill."
      : "no authorization email for it here. Paste it above and read the jobs again, or check that this wasn't a Bright Horizons job."}</li>`));
    $("bh-left").innerHTML = items.length ? `<div class="callout"><b>Not on this invoice, please check</b><ul class="noteslist" style="margin:8px 0 0 18px">${items.join("")}</ul></div>` : "";
    refresh();
  }

  function drawExtras(box,j) {
    const holder = box.querySelector("[data-extras]");
    holder.innerHTML = j.extras.map((x,k) => `<div class="cl-add" data-x="${k}">
      <input type="text" data-xf="desc" value="${esc(x.desc)}" placeholder="What it's for, like parking" aria-label="What the extra is for">
      <input type="number" data-xf="amount" value="${esc(x.amount)}" min="0" step="0.01" placeholder="amount" aria-label="Amount" style="width:100px">
      <label><input type="checkbox" data-xf="approved"${x.approved?" checked":""}> Bright Horizons approved it</label>
      <button type="button" class="sg bh-add" data-drop>Remove</button></div>`).join("");
    holder.querySelectorAll("[data-x]").forEach(row => {
      const x = j.extras[+row.dataset.x];
      row.querySelectorAll("[data-xf]").forEach(el => el.addEventListener("input", () => { x[el.dataset.xf] = el.type === "checkbox" ? el.checked : el.value; refresh(); }));
      row.querySelector("[data-drop]").addEventListener("click", () => { j.extras.splice(+row.dataset.x,1); drawExtras(box,j); refresh(); });
    });
  }

  function refresh() {
    const inv = BH.buildInvoice(shown(), B.rates, today()); B.inv = inv;
    inv.priced.forEach(({j,p},i) => {
      const box = root.querySelector(`[data-bh="${i}"]`);
      box.classList.toggle("off", !p.lines.length);
      box.querySelector("[data-amt]").textContent = money(p.total);
      box.querySelector("[data-lines]").innerHTML = p.lines.map(l => `<tr><td>${esc(l.desc)}${l.start && l.kind !== "cancel" ? ` <span class="hint">${esc(BH.span(l.start,l.end))}</span>` : ""}${l.comment ? `<br><span class="hint">${esc(l.comment)}</span>` : ""}</td>
        <td class="q">${l.hours === null ? "" : `${l.hours} × ${money(l.rate)}`}</td><td class="a">${money(l.amount)}</td></tr>`).join("") || `<tr><td class="hint">Nothing billed for this job.</td></tr>`;
      box.querySelector("[data-flags]").innerHTML = p.flags.map(f => `<div class="bh-flag ${f.level}">${f.level === "stop" ? "<b>Check:</b> " : ""}${esc(f.text)}</div>`).join("");
      const show = (k,on) => { box.querySelector(`[data-show="${k}"]`).style.display = on ? "" : "none"; };
      show("worked", j.mode === "worked"); show("cancelled", j.mode === "cancelled");
      show("card", j.mode === "worked" && (j.variance || p.needForm));
    });
    const stops = inv.priced.filter(x => x.p.flags.some(f => f.level === "stop")).length, est = inv.priced.filter(x => x.p.estimated && x.p.lines.length).length;
    $("bh-chips").innerHTML = [`<span class="chip"><b>${inv.priced.filter(x => x.p.lines.length).length}</b> job(s) billed</span>`,
      stops ? `<span class="chip warn">${stops} job(s) to check</span>` : `<span class="chip good">✓ nothing left to check</span>`,
      est ? `<span class="chip warn">${est} on scheduled hours, not confirmed</span>` : "",
      B.bookName ? "" : `<span class="chip warn">no bookings export</span>`].join("");
    $("bh-total").textContent = money(inv.total);
    const late = inv.sendBy && inv.sendBy < today();
    $("bh-send").innerHTML = !inv.rows.length ? "Nothing to bill yet."
      : `${late ? "<b>This is past their deadline.</b> They stop paying for invoices they get after" : "Bright Horizons has to receive it by"} <b>${esc(BH.longDate(inv.sendBy))}</b>. Email it to ${esc(B.rates.sendTo||"their billing address")}.`
        + (inv.forms.length ? `<br>Attach the signed variance form for ${esc(inv.forms.map(who).join(", "))}. Name each one "Variance Form: " and the case number.` : "")
        + (inv.formsNeeded.length ? `<br>Extra time left off until you have a signed variance form: ${esc(inv.formsNeeded.map(who).join(", "))}.` : "")
        + (inv.draft ? "<br>Some hours aren't confirmed, so the file is marked as a draft. Don't send it yet." : "");
    $("bh-stale").textContent = B.stale; $("bh-stale").style.display = B.stale ? "" : "none";
    $("bh-build").disabled = !inv.rows.length || !!B.stale;
    $("bh-build").textContent = inv.draft ? "Download a draft" : "Download the Bright Horizons invoice";
  }
  const today = () => isoDate(new Date());
  const who = j => `${j.employee}, ${BH.longDate(j.date)} (${j.caseNo})`;

  /* ---------- the workbook ---------- */
  /* Fills in their template. Labels and columns are found by their text, so a newer
     template with the same headings still works. */
  async function workbook(inv, num, contact) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(Uint8Array.from(atob(B.rates.template), c => c.charCodeAt(0)).buffer);
    wb.calcProperties.fullCalcOnLoad = true;
    const ws = wb.worksheets[0], txt = (r,c) => { const v = ws.getCell(r,c).value; return typeof v === "string" ? tidy(v).toLowerCase() : ""; };
    let H = 0; for (let r = 1; r <= 30 && !H; r++) if (/^case/.test(txt(r,1))) H = r;
    const COLS = { caseNo:/^case/, employee:/^employee/, employer:/^employer/, kids:/child|adult/, caregiver:/^caregiver/, date:/^date of care/, start:/^start/, end:/^end/, hours:/hours/, rate:/rate/, amount:/^amount/ };
    const C = {}; let lastCol = 0;
    for (let c = 1; H && c <= 30; c++) { const t = txt(H,c); if (t) lastCol = c; for (const k in COLS) if (!C[k] && COLS[k].test(t)) { C[k] = c; break; } }
    const lost = Object.keys(COLS).filter(k => !C[k]);
    if (!H || lost.length) throw new Error("the template in the setup file has changed, and these columns weren't found: " + (lost.join(", ") || "all of them"));
    let T = 0; for (let r = H+1; r <= ws.rowCount && !T; r++) for (let c = 1; c < C.amount; c++) if (/total/.test(txt(r,c))) T = r;
    if (!T) throw new Error("the template in the setup file has no total row");
    if (inv.rows.length > T-H-1) throw new Error(`their template holds ${T-H-1} lines and this month has ${inv.rows.length}. Leave some jobs off and send them on a second invoice`);

    const serial = iso => { const [y,m,d] = iso.split("-").map(Number); return Math.round((Date.UTC(y,m-1,d)-Date.UTC(1899,11,30))/86400000); };
    const frac = t => { const [h,m] = t.split(":").map(Number); return (h*60+m)/1440; };
    const L = n => ws.getColumn(n).letter, copy = o => JSON.parse(JSON.stringify(o||{}));
    const A = B.rates.agency, heading = [[/^agency/,A.name],[/^date submitted/,serial(today())],[/^address/,A.address||""],[/^billing contact/,contact||A.contact||""],[/^phone/,A.phone||""],[/^invoice reference/,num]];
    for (let r = 1; r < H; r++) for (const [re,v] of heading) if (re.test(txt(r,1))) {
      const c = ws.getCell(r,2); c.style = {font:{name:"Arial", size:10}, alignment:{horizontal:"left"}}; c.value = v; if (typeof v === "number") c.numFmt = "mm/dd/yyyy";
    }
    // one added column: the children's names, the minimum and anything else they need to know
    const N = lastCol+1, head = ws.getCell(H,N);
    head.style = copy(ws.getCell(H,C.amount).style); head.numFmt = "General"; head.value = "Care Recipients and Comments"; ws.getColumn(N).width = 46;
    if (inv.draft) { const c = ws.getCell(1,C.kids); c.value = "DRAFT. The shaded hours aren't confirmed. Do not send."; c.style = {font:{name:"Arial", size:11, bold:true, color:{argb:"FFC9484F"}}}; }

    const FONT = {name:"Arial", size:10}, plainAmount = copy(ws.getCell(H+1,C.amount).style);
    for (let r = H+1; r < T; r++) {
      const x = inv.rows[r-H-1];
      for (const k in C) if (k !== "amount") ws.getCell(r,C[k]).value = null;
      const amt = ws.getCell(r,C.amount); amt.style = copy(plainAmount);
      const sum = `ROUND(${L(C.rate)}${r}*${L(C.hours)}${r},2)`;
      if (!x) { amt.value = {formula:sum, result:0}; continue; }
      const vals = { caseNo:x.caseNo, employee:x.employee, employer:x.employer, kids:x.kidCount, caregiver:x.caregiver, date:serial(x.date),
        start:x.start ? frac(x.start) : null, end:x.end ? frac(x.end) : null, hours:x.hours, rate:x.rate };
      const fmt = {date:"mm/dd/yy", start:"h:mm AM/PM", end:"h:mm AM/PM", hours:"0.00", rate:'"$"#,##0.00', kids:"0"};
      for (const k in vals) { const c = ws.getCell(r,C[k]); c.value = vals[k]; c.style = {font:{...FONT}, alignment:{vertical:"top", wrapText:k !== "caseNo", horizontal:fmt[k] ? "right" : "left"}, ...(fmt[k] ? {numFmt:fmt[k]} : {})}; }
      amt.value = x.hours === null ? x.amount : {formula:sum, result:x.amount};
      amt.alignment = {vertical:"top"};
      const note = [x.kind === "extra" ? "" : x.children.join(", "), x.comment].filter(Boolean).join(". ");
      const n = ws.getCell(r,N); n.value = note; n.style = {font:{...FONT}, alignment:{vertical:"top", wrapText:true}};
      ws.getRow(r).height = 13.5*Math.max(1, Math.ceil(note.length/42), Math.ceil(x.employee.length/20), Math.ceil(x.employer.length/18), Math.ceil(x.caregiver.length/13));
      if (x.estimated) for (let c = 1; c <= N; c++) ws.getCell(r,c).fill = {type:"pattern", pattern:"solid", fgColor:{argb:"FFFFF3C4"}};
    }
    ws.getCell(T,C.amount).value = {formula:`SUM(${L(C.amount)}${H+1}:${L(C.amount)}${T-1})`, result:inv.total};
    ws.pageSetup.fitToPage = true; ws.pageSetup.fitToWidth = 1; ws.pageSetup.fitToHeight = 1;
    ws.name = num.replace(/[*?:\\/[\]]/g,"-").slice(0,31).replace(/^'+|'+$/g,"") || "Invoice";
    return wb.xlsx.writeBuffer();
  }

  $("bh-build").addEventListener("click", async () => {
    fail("bh-err2","");
    try {
      refresh();
      const buf = await workbook(B.inv, $("bh-num").value.trim() || `SW-BH-${B.month}`, $("bh-who").value.trim());
      const name = `${B.inv.draft ? "DRAFT_" : ""}Sitterwise_BrightHorizons_Invoice_${MONTHS[+B.month.slice(5)-1]}${B.month.slice(0,4)}.xlsx`;
      B.built = {buf, name};
      const url = URL.createObjectURL(new Blob([buf],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));
      const a = document.createElement("a"); a.href = url; a.download = name; a.click(); URL.revokeObjectURL(url);
    } catch(e) { console.error(e); fail("bh-err2","Couldn't build the invoice: " + e.message); }
  });

  window.BHPage = B;   // for the tests
})();
