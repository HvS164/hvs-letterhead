import sys, pymupdf as fitz
src, out = sys.argv[1], sys.argv[2]
sched = sys.argv[3] if len(sys.argv) > 3 else None
d = fitz.open(src)
def add(pg, rect, kind, name, label):
    w = fitz.Widget(); w.field_name = name; w.field_label = label; w.rect = rect; w.field_type = kind
    if kind == fitz.PDF_WIDGET_TYPE_TEXT: w.text_fontsize = 10; w.text_font = "Helv"
    pg.add_widget(w)
specs = [("s", fitz.PDF_WIDGET_TYPE_SIGNATURE, "Signature", 200, 45), ("n", fitz.PDF_WIDGET_TYPE_TEXT, "Full_Name", 290, 15),
         ("ot", fitz.PDF_WIDGET_TYPE_TEXT, "Capacity", 290, 15), ("d", fitz.PDF_WIDGET_TYPE_TEXT, "Date", 150, 15)]
for pg in d:
    found = []
    for n in (1, 2):
        for k, kind, label, w, h in specs:
            for r in pg.search_for(f"/{k}#{n}#"):
                found.append((r, kind, f"Client{n}_{label}", label, w, h))
    for r, *_ in found: pg.add_redact_annot(pg.search_for(pg.get_textbox(r).strip())[0] if False else r + (0, 0, 60, 0))
    if found: pg.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
    for r, kind, name, label, w, h in found:
        add(pg, fitz.Rect(r.x0, r.y1 - h, r.x0 + w, r.y1), kind, name, label)
if sched:
    d.insert_pdf(fitz.open(sched))
    for pg in d:
        for r in pg.search_for("Initialled by the client"):
            add(pg, fitz.Rect(r.x1 + 8, r.y0 - 4, r.x1 + 88, r.y1 + 4), fitz.PDF_WIDGET_TYPE_TEXT, f"Client_Initials_p{pg.number + 1}", "Initials")
d.save(out, garbage=3, deflate=True)
