# HvS Attorneys letterhead assets

Public firm logo and the letter renderer used by the hvs-letterhead skill. No client data.

## Letters of engagement (loe/)

Built to the firm standard HvS_LOE_Standard_v3.2.md (SharePoint: 03 Resources > SOPs & Policies). Output is one fillable, signable PDF. SigniFlow is not used.

```bash
B=https://raw.githubusercontent.com/HvS164/hvs-letterhead/main
mkdir -p ~/loe/loe && cd ~/loe && curl -fsSL -o logo.png $B/logo.png
curl -fsSL -o loe/render.js $B/loe/render.js && curl -fsSL -o loe/fill.py $B/loe/fill.py
NODE_PATH=$(npm root -g) node loe/render.js letter.md out.docx      # refuses to render a faulty letter
soffice --headless --convert-to pdf out.docx
pip install --break-system-packages pymupdf   # if missing
python3 -W ignore loe/fill.py out.pdf "<YYMMDD> Letter of Engagement - <matter> - <Surname> - <REF>.pdf" [schedule.pdf]
```

render.js stops with a list of faults if the letter contains: a section 35(7) citation; the "takes effect, and we act for you" sentence; trust details held back; the old 010 numbers; R1 210; an em dash; a missing trust details table; a named third-party payer in clause 2.2; or an unfilled placeholder. Where Hyran has approved an exception for a matter, pass `--allow "<rule>"` (for example `--allow "R1 210"`) and say so when delivering.

fill.py adds the signature, full name, capacity (only where the letter asks for it) and date fields for each signer, appends any fee schedule as the annexure with an initials field, and removes the field markers.

## Reports (post-consultation reports, advice reports)

House style: the ROG001-14 post-consultation report (21 July 2026). Small logo header with the contact line and a gold rule, large title, gold subtitle, grey tagline, a details table, a cream confidentiality box, cream section bands with gold numbers, gold clause numbers and (a), (b) letters, tables with gold header rows, and the footer "Confidential | Principal: Hyran van Schalkwyk | Page x of y".

```bash
NODE_PATH=$(npm root -g) node report/rpt.js spec.json out.docx
soffice --headless --convert-to pdf out.docx
```

Spec blocks (see report/example.json): `title`, `subtitle`, `tagline`, `meta` (rows of label, value, label, value), `box` (paragraphs), `h` ("N Heading" in sentence case), `sh` ("N.N   Sub-heading"), `n` + `text` (numbered clause), `l` (lettered items inside a clause), `t` (`w` widths summing to 9638, `rows` with a header row), `p` (paragraph; `**bold**` allowed), `sign` (sign-off lines).

Drafting: no "to be confirmed" left in an issued report, no disclaimers, no em dashes, options before the recommendation, and no internal labels such as "DRAFT v6" in the title.
