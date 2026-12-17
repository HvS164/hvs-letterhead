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
