// HvS report renderer in the house report style (ROG001-14 post-consultation report). Usage: node rpt.js spec.json out.docx
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle,
  ShadingType, Header, Footer, PageNumber, TableLayoutType, VerticalAlign, TabStopType } = require("docx");
const [src, out] = process.argv.slice(2);
const S = JSON.parse(fs.readFileSync(src, "utf8"));
const GOLD = "B8913F", CREAM = "F4F0E8", GREY = "F2F2F2", LINE = "D9D9D9", TXT = "222222", MUTE = "7F7F7F", F = "Arial", CW = 9638;
const logo = fs.readFileSync([require("path").join(__dirname, "..", "logo.png"), require("path").join(__dirname, "logo.png"), "logo.png"].find(f => fs.existsSync(f)));
const R = (t, o = {}) => new TextRun({ text: t, font: F, size: o.size || 19, bold: o.b, italics: o.i, color: o.color || TXT });
const runs = (t, o = {}) => t.split(/(\*\*[^*]+\*\*)/).filter(Boolean).map(s => s.startsWith("**") ? R(s.slice(2, -2), { ...o, b: true }) : R(s, o));
const P = (ch, o = {}) => new Paragraph({ children: ch, alignment: o.align ?? AlignmentType.JUSTIFIED, keepNext: o.keepNext,
  spacing: o.img ? { before: 0, after: 0 } : { before: o.before || 0, after: o.after ?? 120, line: o.line || 276 }, indent: o.indent, tabStops: o.tabs, border: o.border, shading: o.shading });
const nob = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const NB = { top: nob, bottom: nob, left: nob, right: nob, insideHorizontal: nob, insideVertical: nob };
const thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const cell = (ch, w, o = {}) => new TableCell({ width: { size: w, type: WidthType.DXA }, children: ch, verticalAlign: o.va || VerticalAlign.CENTER,
  shading: o.fill ? { type: ShadingType.CLEAR, fill: o.fill, color: "auto" } : undefined, margins: { top: 70, bottom: 70, left: 110, right: 110 },
  borders: o.borders, columnSpan: o.span });
// header and footer
const header = new Header({ children: [new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [800, 3100, 5738], layout: TableLayoutType.FIXED, borders: NB,
  rows: [new TableRow({ children: [
    cell([P([new ImageRun({ type: "png", data: logo, transformation: { width: 40, height: 28 } })], { after: 0, align: AlignmentType.LEFT, img: true })], 800, { borders: NB }),
    cell([P([R("HvS Attorneys", { b: true, size: 20 })], { after: 0, align: AlignmentType.LEFT })], 3100, { borders: NB }),
    cell([P([R("35 Fricker Rd, Illovo, Sandton  |  065 074 8264  |  enquiries@hvslegal.co.za", { size: 14, color: MUTE })], { after: 0, align: AlignmentType.RIGHT })], 5738, { borders: NB })] })] }),
  P([R("")], { after: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: GOLD, space: 1 } } })] });
const footer = new Footer({ children: [
  P([R("")], { after: 60, border: { top: { style: BorderStyle.SINGLE, size: 4, color: LINE, space: 1 } } }),
  new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [3212, 3214, 3212], layout: TableLayoutType.FIXED, borders: NB, rows: [new TableRow({ children: [
    cell([P([R("Confidential", { size: 14, color: MUTE })], { after: 0, align: AlignmentType.LEFT })], 3212, { borders: NB }),
    cell([P([R("Principal:", { size: 14, b: true, color: MUTE })], { after: 0, align: AlignmentType.CENTER }), P([R("Hyran van Schalkwyk", { size: 14, color: MUTE })], { after: 0, align: AlignmentType.CENTER })], 3214, { borders: NB }),
    cell([P([R("Page ", { size: 14, color: MUTE }), new TextRun({ children: [PageNumber.CURRENT], font: F, size: 14, color: MUTE }), R(" of ", { size: 14, color: MUTE }),
      new TextRun({ children: [PageNumber.TOTAL_PAGES], font: F, size: 14, color: MUTE })], { after: 0, align: AlignmentType.RIGHT })], 3212, { borders: NB })] })] })] });
const body = [];
const box = (ch) => new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [CW], layout: TableLayoutType.FIXED,
  borders: { top: nob, bottom: nob, right: nob, insideHorizontal: nob, insideVertical: nob, left: { style: BorderStyle.SINGLE, size: 24, color: GOLD } },
  rows: [new TableRow({ cantSplit: true, children: [cell(ch, CW, { fill: CREAM, borders: { top: nob, bottom: nob, right: nob, left: { style: BorderStyle.SINGLE, size: 24, color: GOLD } } })] })] });
function table(t) {
  const w = t.w, rows = t.rows, hdr = t.header !== false, lab = t.label;
  return new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: w, layout: TableLayoutType.FIXED,
    borders: { top: thin, bottom: thin, left: thin, right: thin, insideHorizontal: thin, insideVertical: thin },
    rows: rows.map((r, i) => new TableRow({ cantSplit: true, tableHeader: hdr && i === 0, children: r.map((c, j) => cell(
      String(c).split("\n").map((ln, k, a) => P(runs(ln, { b: hdr && i === 0, size: 18 }), { after: 0, align: AlignmentType.LEFT })), w[j],
      { fill: hdr && i === 0 ? "D9BE7C" : (lab && j % 2 === 0 ? GREY : undefined) })) })) });
}
const sp = (a = 120) => P([R("")], { after: 0, line: 240, before: 0 }), gap = () => P([R("", { size: 8 })], { after: 80, line: 200 });
let n = 0;
for (const b of S.body) {
  if (b.title) body.push(P([R(b.title, { b: true, size: 34 })], { align: AlignmentType.LEFT, after: 40, before: 120 }));
  else if (b.subtitle) body.push(P(runs(b.subtitle, { size: 22, color: GOLD }), { align: AlignmentType.LEFT, after: 20 }));
  else if (b.tagline) body.push(P([R(b.tagline, { size: 19, color: MUTE })], { align: AlignmentType.LEFT, after: 200 }));
  else if (b.meta) { body.push(table({ w: [1500, 3319, 1500, 3319], rows: b.meta, header: false, label: true })); body.push(gap()); }
  else if (b.box) { body.push(box(b.box.map(t => P(runs(t), { after: 60 })))); body.push(gap()); }
  else if (b.h) {
    const [num, ...rest] = b.h.split(" ");
    body.push(new Paragraph({ children: [R(num + "   ", { b: true, color: GOLD, size: 22 }), R(rest.join(" "), { b: true, size: 22 })], keepNext: true, keepLines: true,
      spacing: { before: 200, after: 140, line: 276 }, shading: { type: ShadingType.CLEAR, fill: CREAM, color: "auto" },
      border: { left: { style: BorderStyle.SINGLE, size: 24, color: GOLD, space: 6 }, top: { style: BorderStyle.SINGLE, size: 2, color: CREAM, space: 3 }, bottom: { style: BorderStyle.SINGLE, size: 2, color: CREAM, space: 3 } },
      indent: { left: 120 } }));
  }
  else if (b.sh) body.push(P([R(b.sh, { b: true, size: 20 })], { before: 120, after: 80, keepNext: true, align: AlignmentType.LEFT }));
  else if (b.n) body.push(P([R(b.n + "\t", { b: true, color: GOLD }), ...runs(b.text)], { indent: { left: 850, hanging: 850 }, tabs: [{ type: TabStopType.LEFT, position: 850 }], keepNext: b.keepNext }));
  else if (b.l) b.l.forEach((t, k) => body.push(P([R("(" + String.fromCharCode(97 + k) + ")\t", { color: GOLD }), ...runs(t)],
    { indent: { left: 1420, hanging: 570 }, tabs: [{ type: TabStopType.LEFT, position: 1420 }], after: k === b.l.length - 1 ? 140 : 50 })));
  else if (b.t) { body.push(table(b.t)); body.push(gap()); }
  else if (b.p !== undefined) body.push(P(runs(b.p), { align: b.left ? AlignmentType.LEFT : AlignmentType.JUSTIFIED, after: b.after ?? 120, indent: b.indent ? { left: 850 } : undefined }));
  else if (b.sign) { body.push(P([R("")], { after: 300 })); b.sign.forEach((t, k) => body.push(P(runs(t), { after: 0, align: AlignmentType.LEFT, keepNext: k < b.sign.length - 1 }))); }
}
const doc = new Document({ styles: { default: { document: { run: { font: F, size: 19 } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1250, bottom: 1000, left: 1134, right: 1134, header: 450, footer: 400 } } },
    headers: { default: header }, footers: { default: footer }, children: body }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(out, b); console.log("wrote " + out); });
