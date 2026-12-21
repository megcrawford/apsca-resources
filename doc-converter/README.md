# APSCA document converter

Turns an APSCA Word document (built from the GOV, POL, PRO, or REF template) into clean HTML for the website: real headings, lists, and tables, so the page works on phones and with the browser's right-click translate.

**Use it:** https://megcrawford.github.io/apsca-resources/doc-converter/

The file is converted in your browser. Nothing is uploaded.

## How to use it

1. Open the final, approved Word file in the converter.
2. Read any warnings (draft wording, placeholders, a document that isn't Public) and fix them in Word first.
3. Check the preview, on Desktop and Phone.
4. Under **Send it to Pablo**, choose new page or replacement. For a replacement, paste the current page address: if it differs from the new address (for example, a migrated document whose address now ends in its new number), the message asks Pablo for a 301 redirect. Copy the message, and post it on the website task in Productive with the downloaded HTML file attached. Check the task is assigned to Pablo with status Approved to start.
5. Pablo pastes the HTML into an Elementor **HTML** widget on the document page.

## One-time website setup

- Add `apsca-doc.css` to the site once (Appearance > Customize > Additional CSS, or Elementor's custom CSS). It only styles content inside `<div class="apsca-doc">`, so the rest of the site and the old `/resources/` pages are not affected.
- Load the fonts Work Sans (600, 700) and Noto Sans (400, 400 italic, 700).
- Upload the APSCA logo to the Media Library and paste its address into the converter's Settings.

## What it recognizes

The templates format headings by hand, so the converter reads that formatting:

| In Word | On the web |
|---|---|
| Teal caps eyebrow (POLICY) | Eyebrow |
| 24pt Work Sans title | Page title (h1) |
| Grey "REF \| Version" line | Subline |
| Navy 14pt Work Sans ("1  Purpose") | Section heading |
| Navy 12pt Work Sans ("Part A: ...") | Part heading |
| Teal Work Sans ("4.1  ...") | Sub-section heading |
| "4.1.1" then a tab | Numbered clause |
| "•" or "1." then a tab | Bullet or numbered list |
| Paragraph starting "In practice" | In practice note |
| Document control table | Label/value table |

Word's own Heading 1 to 3 styles and list numbering also work.

## Files

- `index.html`: the tool
- `converter.js`: the conversion logic
- `apsca-doc.css`: the website stylesheet
- `vendor/jszip.min.js`: JSZip 3.10.2 (MIT), reads .docx files
- `assets/apsca-logo.png`: the APSCA logo
