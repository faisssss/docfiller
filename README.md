# Visa Letter Filler

Pick **South Africa** or **Philippines** at the top. Each has its own form and documents.

## South Africa

Fills the 5 South Africa visa letters for a student from one short form:

1. Sponsorship Letter
2. Self Affidavit
3. Affidavit of Support
4. Financial Support Letter
5. Covering Letter for Study Visa

You type about 20 details once. The page works out the rest: his/her, son/daughter,
Mr/Ms/Mrs, S/O or D/O, wife/husband, sibling wording, the student's address in South Africa
and amounts in words (Indian format, e.g. `45,00,000/- (Forty Five Lakh Only)`). You get the
letters as A4 PDF with the original Word layout (margins, alignment, lists, footer). Pages break
between paragraphs.

Everything runs in your browser. Student details are not saved or sent anywhere.

## Using it

- **Online:** open the GitHub Pages link (see setup below) and bookmark it.
- **Offline:** download this repo and double-click `index.html`.

Fill the form, check the live preview (blue = filled, red = still empty), then press
**Save all 5 letters as PDF** (one PDF, each letter starting on a new page) or
**Save just this letter as PDF**. The browser's print window opens: choose **Save as PDF**
as the destination (Safari on a Mac: **PDF ▾ → Save as PDF**, bottom left). The file name
is filled in with the student's name. For Word files instead, use **Word (.zip)** (all 5 letters)
or **…as Word** (the letter on screen). Press **Clear** before the next student.

To change a letter's wording for one student, click into the preview and type. The change goes into
the PDF (not the Word files), and that letter stops following the form until you press **Reset this letter**.

## Philippines

Fills 8 documents from one form: Consulate appointment email, Visa application form, Covering
letter, Affidavit of financial support, ROYHLE registration form, Appointment checklist, Joining
letter, Joining letter email.

Each document comes out in one format only:
- **Save the 5 PDF documents** (one PDF): Visa application form, Covering letter, Registration form,
  Appointment checklist, Joining letter.
- **The 3 Word documents (.zip)**: Consulate appointment email, Financial support, Joining letter email.

The tabs show which is which. You can type over the PDF letters in the preview (like South Africa);
the Word ones are edited in Word after download.

- The visa and registration forms are PDFs without fillable boxes. The page shows each page as a
  picture and types the answers on top, in CAPITALS (emails stay as typed). Their answers come from the form only.
- The visa form follows the reference sample (T03): single entry; occupation N/A; purpose "Others",
  "Pilot training student"; contact no. with +91-; dates as dd/mm/yyyy; National ID, Others and the
  fixed list of extra documents ticked; all Yes/No questions "No" except "sponsor in the Philippines"
  (Yes, name "Self" by default); date and signature on page 2 left for the student. Registration: CPL, self-sponsored,
  introduced by a consultancy ("Aerowis Aviation").
- The Aerowis staff details (admin and coordinator names and phones) are remembered in that
  browser and stay after **Clear**.
- The Philippines files (~6 MB) load the first time you switch to it.

To change a Philippines template, edit it in `originals/ph/` (fields are yellow-highlighted
`[Labels]`, mapped in `PH_FIELDS` / `PH_SPECS` in `tools/build_templates.py`) and rebuild.
Answer positions on the two PDF forms are in `forms.js`.

## Built-in choices (South Africa)

| Field | Behaviour |
|---|---|
| Date | Today's date by default; tick "Leave blank" to keep `    /    /2026` for writing by hand |
| Footer phone/email | The student's, on all 5 letters |
| School | Mach1 or Worcester built in. **Other…** asks for name, airfield/town and the student's address in South Africa (where they will stay); after a download it is saved in that browser as its own button (remove it with **Remove this saved school**). Saved schools are per browser, not shared between colleagues. |
| No siblings | The "and his/her sibling…" part is left out |
| Business income | "salary" wording becomes "revenue from the business" / "business" |
| S/O / D/O | Uses the sponsoring parent's name |
| Address | Written on one line in the letter body; split into lines (at commas, or as typed) under the signature |

## Setting up GitHub Pages (once)

1. On GitHub, open the repo's **Settings → Pages**.
2. Under **Build and deployment**, set **Source** to *Deploy from a branch*.
3. Pick the branch with this code (e.g. `main`) and folder `/ (root)`, then **Save**.

After a minute the page is at `https://<your-username>.github.io/docfiller/`.

## Changing a template

The original red-text letters are in `originals/`. To change the wording:

1. Edit the letter in `originals/` (keep the per-student parts in red).
2. If you added, removed or moved red parts, update that letter's list in
   `tools/build_templates.py` (one entry per red part, in order).
3. Run `npm run build` (needs Python 3 with `lxml`), then `npm test`.

To add a new letter, put it in `originals/` with a number prefix (e.g. `6_Name.docx`),
add an entry for it in `SPECS` in `tools/build_templates.py`, then rebuild and test. Any
detail the form doesn't ask for yet also needs a form box (`index.html`) and a value
(`computeValues` in `fill.js`).

Fixed text such as "Kerala", "2 years" or "Mumbai" is ordinary black text in the
templates. Edit it in `originals/` and rebuild.

## Files

| Path | What it is |
|---|---|
| `index.html`, `app.js` | The page: form, preview, downloads |
| `fill.js` | Wording rules, amounts in words, filling the templates |
| `forms.js` | Where the answers go on the two Philippines PDF forms |
| `render.js` | Lays a filled letter out as pages like Word does, for the preview and the PDF |
| `templates/`, `templates.js`, `templates-ph.js` | Generated templates (don't edit by hand) |
| `originals/` | Your original templates (South Africa: red text; `ph/`: yellow `[Labels]` and the 2 PDFs) |
| `tools/build_templates.py` | Turns `originals/` into `templates/` |
| `tests/` | `npm test` fills every letter for sample students and checks the wording |
| `vendor/jszip.min.js` | [JSZip](https://stuk.github.io/jszip/) 3.10.1 (MIT), for reading the .docx templates |
