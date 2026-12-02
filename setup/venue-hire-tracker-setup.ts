/**
 * Venue Hire Invoicing: one-off tracker setup (option 1)
 * Run once in Excel for the web: Automate > New Script > paste > Run.
 * It refuses to run twice.
 *
 * What it does, on the live "Venue Hire Invoicing" sheet only:
 *  1. Fixes hire dates: text dates (13/11/26) become real dates, and the two
 *     day/month swaps (Coastal Melody Choir 6 Nov, Champion Recovery 5 Dec) are corrected.
 *     Dates then display as "Fri 6 Nov 26" so a wrong weekday stands out.
 *  2. Unmerges the period-invoice cells. The invoice status from each merged block
 *     is copied to every row it covered, and the notes and fee stay on the first row.
 *  3. Turns the four status columns (M-P) into TRUE/FALSE ticks. Invoice numbers
 *     like "Y (#1898)" move to a new "Invoice #" column.
 *  4. Adds "Cancelled" (tick) and "Status" (automatic) columns, and drops the manual strikethrough.
 *  5. Makes the register a table (tblHire). New pasted rows pick up the formula, colours and ticks.
 *  6. Colour-codes every row from Status, adds a legend in K1:O1, and freezes the header rows.
 */
function main(workbook: ExcelScript.Workbook) {
  const sheet = workbook.getWorksheet("Venue Hire Invoicing");
  if (!sheet) { console.log("Stopped: sheet 'Venue Hire Invoicing' not found."); return; }

  // ---- Safety checks: right layout, not already run ----
  if (sheet.getTables().length > 0 || String(sheet.getRange("R3").getValue()) === "Invoice #") {
    console.log("Stopped: this setup has already been run. Nothing changed."); return;
  }
  const hdr = sheet.getRange("A3:Q3").getValues()[0].map(v => String(v).trim());
  if (hdr[0] !== "Date of Hire" || hdr[1] !== "Hirer" || hdr[12] !== "Deposit Invoice Sent" ||
      hdr[13] !== "Deposit Paid" || hdr[14] !== "Balance Invoice Sent" || hdr[15] !== "Balance Paid") {
    console.log("Stopped: row 3 headers aren't what this script expects. Nothing changed."); return;
  }

  // ---- Find the last booking row (last non-empty Hirer cell) ----
  const used = sheet.getUsedRange();
  const usedLast = used.getRowIndex() + used.getRowCount();
  const colB = sheet.getRange(`B1:B${usedLast}`).getValues();
  let last = 3;
  for (let i = 3; i < colB.length; i++) if (String(colB[i][0]).trim() !== "") last = i + 1;
  if (last < 4) { console.log("Stopped: no booking rows found."); return; }
  const n = last - 3;

  const log: string[] = [`Booking rows: 4 to ${last} (${n} rows).`];

  // ---- Unmerge period-invoice blocks, remembering which rows each covered ----
  // Read every merged address in one call, then parse it locally (no reads inside loops).
  const block = sheet.getRange(`A4:Q${last}`);
  const groups: { col: number; first: number; count: number }[] = []; // col 0 = A, rows 0 = row 4
  const mergedAreas = block.getMergedAreas();
  const mergedAddr = mergedAreas ? mergedAreas.getAddress() : "";
  const colNum = (s: string) => s.split("").reduce((acc, ch) => acc * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  for (const part of mergedAddr.split(",")) {
    const m = part.split("!").pop()!.replace(/\$/g, "").trim().match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
    if (!m) continue;
    const c0 = colNum(m[1]), c1 = colNum(m[3]), r0 = +m[2], r1 = +m[4];
    for (let c = c0; c <= c1; c++) groups.push({ col: c, first: r0 - 4, count: r1 - r0 + 1 });
  }
  block.unmerge();
  log.push(`Unmerged ${mergedAddr ? mergedAddr.split(",").length : 0} merged blocks.`);

  const vals = sheet.getRange(`A4:Q${last}`).getValues();

  // Copy status (M-P = cols 12-15) down to every row the merged block covered
  for (const g of groups) {
    if (g.col < 12 || g.col > 15) continue;
    const v = vals[g.first][g.col];
    for (let k = 1; k < g.count; k++) vals[g.first + k][g.col] = v;
  }

  // ---- Dates ----
  const serial = (y: number, m: number, d: number) =>
    Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  const swaps = [
    { hirer: "Coastal Melody Choir", wrong: serial(2026, 6, 11), right: serial(2026, 11, 6), label: "11 Jun -> Fri 6 Nov 2026" },
    { hirer: "Champion Recovery", wrong: serial(2026, 5, 12), right: serial(2026, 12, 5), label: "12 May -> Sat 5 Dec 2026" },
  ];
  const dates: (string | number | boolean)[][] = [];
  for (let i = 0; i < n; i++) {
    let a = vals[i][0];
    const hirer = String(vals[i][1]).trim();
    if (typeof a === "string") {
      const m = a.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/);
      if (m) {
        const d = +m[1], mo = +m[2], y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
        a = serial(y, mo, d);
        log.push(`Row ${i + 4} ${hirer}: text "${vals[i][0]}" -> real date ${d}/${mo}/${y}`);
      } else if (a.trim() !== "") {
        log.push(`Row ${i + 4} ${hirer}: date "${a}" not recognised, left as is (Status will say Check date).`);
      }
    } else if (typeof a === "number") {
      for (const s of swaps) {
        if (hirer === s.hirer && Math.floor(a) === s.wrong) {
          a = s.right; log.push(`Row ${i + 4} ${hirer}: swapped date fixed, ${s.label}`);
        }
      }
    }
    dates.push([a]);
  }
  const dateRange = sheet.getRange(`A4:A${last}`);
  dateRange.setValues(dates);
  dateRange.setNumberFormat("ddd d mmm yy");

  // ---- Status ticks, invoice numbers, cancelled ----
  const yes = (v: string | number | boolean) => /^\s*y/i.test(String(v));
  const ticks: boolean[][] = [];
  const extra: (string | boolean)[][] = []; // R Invoice #, S Cancelled
  for (let i = 0; i < n; i++) {
    const mp = [vals[i][12], vals[i][13], vals[i][14], vals[i][15]];
    // Both struck-through rows in the register say CANCELLED in M-Q, so the text is the marker.
    const cancelled = [vals[i][12], vals[i][13], vals[i][14], vals[i][15], vals[i][16]].some(v => /cancel/i.test(String(v)));
    const nums: string[] = [];
    for (const v of mp) { const m = String(v).match(/#\s*(\d+)/); if (m && nums.indexOf("#" + m[1]) < 0) nums.push("#" + m[1]); }
    ticks.push(mp.map(v => !cancelled && yes(v)));
    extra.push([nums.join(", "), cancelled]);
  }
  sheet.getRange(`M4:P${last}`).setValues(ticks);
  sheet.getRange(`R3:S3`).setValues([["Invoice #", "Cancelled"]]);
  sheet.getRange(`T3`).setValue("Status");
  sheet.getRange(`R3:T3`).copyFrom("Q3", ExcelScript.RangeCopyType.formats);
  sheet.getRange(`R4:S${last}`).setValues(extra);
  sheet.getRange(`A4:Q${last}`).getFormat().getFont().setStrikethrough(false); // colours handle this now

  // ---- Table + automatic Status column ----
  const table = sheet.addTable(`A3:T${last}`, true);
  table.setName("tblHire");
  table.setPredefinedTableStyle("TableStyleLight1");
  table.setShowBandedRows(false);

  const f = '=IF([@Cancelled],"Cancelled",IF([@[Balance Paid]],"Paid",' +
    'IF(NOT(ISNUMBER([@[Date of Hire]])),"Check date",' +
    'IF(OR([@[Balance Invoice Sent]],AND([@[Deposit Invoice Sent]],NOT([@[Deposit Paid]]))),' +
    'IF(TODAY()>=[@[Date of Hire]]-14,"Chase payment","Awaiting payment"),' +
    'IF(TODAY()>=[@[Date of Hire]]-14,"Invoice needed","Not yet due")))))';
  const statusBody = table.getColumnByName("Status").getRangeBetweenHeaderAndTotal();
  const fs: string[][] = []; for (let i = 0; i < n; i++) fs.push([f]);
  statusBody.setFormulas(fs);

  // ---- Colour rules (whole row, driven by Status) ----
  const body = table.getRangeBetweenHeaderAndTotal();
  const rules: { status: string; fill?: string; font?: string; bold?: boolean; strike?: boolean }[] = [
    { status: "Chase payment",    fill: "#FFC7CE", font: "#9C0006", bold: true },
    { status: "Invoice needed",   fill: "#DDEBF7", font: "#1F4E78", bold: true },
    { status: "Awaiting payment", fill: "#FFF2CC", font: "#7F6000" },
    { status: "Paid",             fill: "#E2EFDA", font: "#375623" },
    { status: "Check date",       fill: "#FFFF00", font: "#000000", bold: true },
    { status: "Cancelled",        font: "#A6A6A6", strike: true },
  ];
  for (const r of rules) {
    const cf = body.addConditionalFormat(ExcelScript.ConditionalFormatType.custom).getCustom();
    cf.getRule().setFormula(`=$T4="${r.status}"`);
    const fmt = cf.getFormat();
    if (r.fill) fmt.getFill().setColor(r.fill);
    if (r.font) fmt.getFont().setColor(r.font);
    if (r.bold) fmt.getFont().setBold(true);
    if (r.strike) fmt.getFont().setStrikethrough(true);
  }

  // ---- Legend (K1:O1) and frozen header ----
  const legend = [
    { text: "Chase payment", fill: "#FFC7CE", font: "#9C0006" },
    { text: "Invoice needed", fill: "#DDEBF7", font: "#1F4E78" },
    { text: "Awaiting payment", fill: "#FFF2CC", font: "#7F6000" },
    { text: "Paid", fill: "#E2EFDA", font: "#375623" },
    { text: "Cancelled", fill: "#F2F2F2", font: "#A6A6A6" },
  ];
  legend.forEach((l, i) => {
    const c = sheet.getRange("K1").getOffsetRange(0, i);
    c.setValue(l.text);
    c.getFormat().getFill().setColor(l.fill);
    c.getFormat().getFont().setColor(l.font);
    c.getFormat().getFont().setBold(true);
    c.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  });
  sheet.getFreezePanes().unfreeze();
  sheet.getFreezePanes().freezeRows(3);
  sheet.getRange("R:T").getFormat().autofitColumns();

  log.push("Done. Last step by hand: select M4:P and S4:S down to the last row, then Insert > Checkbox.");
  console.log(log.join("\n"));
}
