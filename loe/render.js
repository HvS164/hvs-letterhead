// Usage: node render.js letter.md out.docx [--allow "<rule>"]   (logo: logo.png from the repo root, beside the script, or in the working folder)
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, AlignmentType,
  BorderStyle, ShadingType, Footer, PageNumber, TableLayoutType, VerticalAlign, TabStopType, PageBreak } = require("docx");
const [src, out] = process.argv.slice(2);
const GOLD = "AE8A3D", CW = 9306, F = "Arial";
let md = fs.readFileSync(src, "utf8").replace(/\r/g, "");
// drop the notes block and anything before the letter
const start = md.search(/^OUR REF:/m); if (start > 0) md = md.slice(start);

// Firm check (v3.2 standard): refuse to render a letter that repeats known faults.
// Pass --allow "<rule>" to override one rule where Hyran has approved it for this matter.
const allow = process.argv.slice(4).filter((a, k, all) => all[k - 1] === "--allow");
const RULES = [
  ["s35(7)", /35\(7\)/, "Remove the section 35(7) sentence (v3.2 clause 5.4)."],
  ["takes-effect", /takes effect, and we act for you/i, "Clause 1.2 ends at 'no steps on your behalf'."],
  ["trust-held-back", /send you our trust account details/i, "Put the trust details in the letter as the clause 5.2 table."],
  ["old-number", /010 14[13] (0185|2084)/, "Use 065 074 8264."],
  ["R1 210", /R1 210/, "R1 210 is not quoted to clients without Hyran's approval."],
  ["em-dash", /\u2014/, "No em dashes."],
  ["no-trust-list", null, "The trust details table (account 63145380985) is missing."],
  ["payer-named", /Payment of our fees by (?!a third party)/i, "Clause 2.2 stays generic: 'Payment of our fees by a third party'. Never name the payer."],
  ["placeholder", /\[(HYRAN TO|VARIES|Date:)/, "A placeholder is still in the letter."],
];
const faults = RULES.filter(([id, re]) => !allow.includes(id) && (re ? re.test(md) : !/63145380985/.test(md)));
if (faults.length) { console.error("Letter NOT rendered. Fix:"); faults.forEach(([id, , msg]) => console.error(` - [${id}] ${msg}`)); process.exit(1); }
const lines = md.split("\n");
const runs = (t, o = {}) => t.split(/(\*\*[^*]+\*\*)/).filter(Boolean).map(s => s.startsWith("**")
  ? new TextRun({ text: s.slice(2, -2), bold: true, font: F, size: o.size || 20 })
  : new TextRun({ text: s, font: F, size: o.size || 20, bold: o.b, italics: o.i, color: o.color }));
const P = (ch, o = {}) => new Paragraph({ children: ch, alignment: o.align || AlignmentType.JUSTIFIED, keepNext: o.keepNext,
  spacing: o.img ? { before: 0, after: o.after ?? 0 } : { before: o.before || 0, after: o.after ?? 100, line: 264 }, indent: o.indent, tabStops: o.tabs, border: o.border });
const nob = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const rule = () => P([new TextRun("")], { after: 100, border: { bottom: { color: GOLD, space: 1, style: BorderStyle.SINGLE, size: 12 } } });
const path = require("path");
const LOGO = [path.join(__dirname, "..", "logo.png"), path.join(__dirname, "logo.png"), path.resolve("logo.png"), path.resolve("header_logo.png")]
  .find(f => fs.existsSync(f));
if (!LOGO) { console.error("logo.png not found. Download it from the repo root next to render.js or into the working folder."); process.exit(1); }
const hdr = fs.readFileSync(LOGO), ftr = fs.readFileSync(LOGO);
const letterhead = new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [1900, 7406], layout: TableLayoutType.FIXED,
  borders: { top: nob, bottom: nob, left: nob, right: nob, insideHorizontal: nob, insideVertical: nob },
  rows: [new TableRow({ children: [
    new TableCell({ width: { size: 1900, type: WidthType.DXA }, children: [P([new ImageRun({ type: "png", data: hdr, transformation: { width: 120, height: 84 } })], { after: 0, align: AlignmentType.LEFT, img: true })] }),
    new TableCell({ width: { size: 7406, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
      children: [P(runs("35 Fricker Rd, Illovo, Sandton | 065 074 8264 | enquiries@hvslegal.co.za | www.hvslegal.co.za", { size: 16 }), { align: AlignmentType.RIGHT, after: 0 })] })] })] });
const footer = new Footer({ children: [
  P([new TextRun("")], { after: 40, border: { top: { color: GOLD, space: 1, style: BorderStyle.SINGLE, size: 6 } } }),
  P([new ImageRun({ type: "png", data: ftr, transformation: { width: 40, height: 28 } })], { align: AlignmentType.CENTER, after: 20, img: true }),
  P([new TextRun({ text: "Director: Hyran van Schalkwyk  |  Page ", font: F, size: 14, italics: true, color: "777777" }),
     new TextRun({ children: [PageNumber.CURRENT], font: F, size: 14, italics: true, color: "777777" })], { align: AlignmentType.CENTER, after: 0 })] });
function mdTable(rows) {
  const cells = rows.filter(r => !/^\|\s*-/.test(r)).map(r => r.replace(/^\||\|$/g, "").split("|").map(c => c.trim()));
  const n = cells[0].length, fee = n === 2 && /fee/i.test(cells[0][1]), w = n === 2 ? (fee ? [6806, 2500] : [3000, 6306]) : Array(n).fill(Math.floor(CW / n));
  return new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: w, layout: TableLayoutType.FIXED,
    borders: { top: { style: BorderStyle.SINGLE, size: 4, color: GOLD }, bottom: { style: BorderStyle.SINGLE, size: 4, color: GOLD }, left: nob, right: nob,
      insideVertical: nob, insideHorizontal: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" } },
    rows: cells.map((r, i) => new TableRow({ cantSplit: true, children: r.map((c, j) => new TableCell({ width: { size: w[j], type: WidthType.DXA },
      margins: { top: 50, bottom: 50, left: 90, right: 90 }, shading: i === 0 ? { type: ShadingType.CLEAR, fill: "F2EEE6", color: "auto" } : undefined,
      children: [P(runs(c, { b: i === 0 }), { after: 0, keepNext: i < cells.length - 1, align: j === n - 1 && fee ? AlignmentType.RIGHT : AlignmentType.LEFT })] })) })) });
}
// Field markers: white text at the bottom-left of each field box, replaced by fill.py with form fields
const tag = t => new TextRun({ text: t, font: F, size: 8, color: "FFFFFF" });
function sigRow(label, t, h) {
  return new TableRow({ cantSplit: true, height: { value: h, rule: "exact" }, children: [
    new TableCell({ width: { size: 2400, type: WidthType.DXA }, verticalAlign: VerticalAlign.BOTTOM, children: [P(runs(label, { b: true }), { after: 0, align: AlignmentType.LEFT })] }),
    new TableCell({ width: { size: 6906, type: WidthType.DXA }, verticalAlign: VerticalAlign.BOTTOM,
      borders: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "000000" }, top: nob, left: nob, right: nob },
      children: [P([tag(t)], { after: 0, align: AlignmentType.LEFT })] })] });
}
const body = [letterhead, rule()];
let li = 0, i = 0, inSign = false;
while (i < lines.length) {
  let l = lines[i].trim();
  if (!l) { i++; continue; }
  if (!/^[-*]\s/.test(l)) li = 0;
  if (l.startsWith("|")) { const t = []; while (i < lines.length && lines[i].trim().startsWith("|")) t.push(lines[i++].trim()); body.push(mdTable(t), P([new TextRun("")], { after: 60 })); continue; }
  if (/^OUR REF:/.test(l)) { const [a, b] = l.split(/\s{2,}|\t/); body.push(P([...runs(a, { b: true }), new TextRun({ text: "\t" + (b || "YOUR REF:"), font: F, size: 20, bold: true })], { tabs: [{ type: TabStopType.LEFT, position: 5000 }], align: AlignmentType.LEFT })); i++; continue; }
  if (/^RE:/.test(l)) { body.push(rule(), P(runs(l.replace(/\*\*/g, ""), { b: true }), { align: AlignmentType.CENTER, after: 60 }), rule()); i++; continue; }
  if (/^Yours faithfully/.test(l)) { inSign = true; }
  if (/^ACCEPTANCE/.test(l)) {
    const n = (body.sigCount = (body.sigCount || 0) + 1);
    const title = l.replace(/\*\*/g, "").trim();
    body.push(P([new TextRun("")], { after: 200 }), P(runs(title, { b: true }), { align: AlignmentType.LEFT, keepNext: true }));
    i++; while (i < lines.length && !/^Signed:/.test(lines[i].trim())) { const x = lines[i].trim(); if (x && !x.startsWith("(")) body.push(P(runs(x), { keepNext: true })); i++; }
    i++;
    const sigRows = [sigRow("Signature", `/s#${n}#200#45/`, 1100), sigRow("Full name", `/n#${n}#290#15/`, 520)];
    sigRows.push(sigRow("Date", `/d#${n}#150#15/`, 520));
    body.push(new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [2400, 6906], layout: TableLayoutType.FIXED,
      borders: { top: nob, bottom: nob, left: nob, right: nob, insideHorizontal: nob, insideVertical: nob },
      rows: sigRows }));
    while (i < lines.length && !/^ACCEPTANCE/.test(lines[i].trim())) i++; continue;
  }
  const m = l.match(/^(\d+(?:\.\d+)+|\d+\.[a-z]|[a-z]\))\s+(.*)$/);
  if (/^\*\*\d+\.\s/.test(l)) body.push(P(runs(l), { before: 120, keepNext: true, align: AlignmentType.LEFT }));
  else if (m) body.push(P([new TextRun({ text: m[1] + "\t", font: F, size: 20 }), ...runs(m[2])], { keepNext: /:$/.test(m[2]), indent: { left: 720, hanging: 720 }, tabs: [{ type: TabStopType.LEFT, position: 720 }] }));
  else if (/^[-*]\s/.test(l)) body.push(P([new TextRun({ text: "(" + String.fromCharCode(97 + li++) + ")\t", font: F, size: 20 }), ...runs(l.slice(2))], { indent: { left: 1440, hanging: 720 }, tabs: [{ type: TabStopType.LEFT, position: 1440 }], after: 40 }));
  else body.push(P(runs(l), { align: inSign || /^(TO:|Dear|\[Date)/.test(l) ? AlignmentType.LEFT : AlignmentType.JUSTIFIED, after: inSign ? 0 : 100, keepNext: inSign }));
  i++;
}
const doc = new Document({ styles: { default: { document: { run: { font: F, size: 20 } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 900, bottom: 760, left: 1300, right: 1300 } } }, footers: { default: footer }, children: body }] });
Packer.toBuffer(doc).then(b => fs.writeFileSync(out, b));
