# FiRB – Field Report Builder

A web page that turns a site visit into a Union field report in the office template. Host it with GitHub Pages, or serve the folder and open `index.html`. Nothing is uploaded anywhere; projects and drafts are saved in your browser.

## Two ways to use it

The **Utilize AI?** switch at the top of the right column picks the mode.

- **AI off.** Fill in the project, people, open action items and photos, pick the headings and type the lines under each (photo numbers and action items optional), then press **Export Word file**. The page builds the report itself from the office template; done fully, that is the finished report. A heading with no lines gets one empty bullet to fill in in Word.
- **AI on.** Add your notes and talk through the photos, then press **Prepare package (zip)** and attach the zip in a Claude chat. Claude asks its questions (including which open action items were closed, and when), shows you the report lines to approve, then writes `report.json` and runs the included script to build the Word file. Claude never edits the Word file by hand, so the format is the same either way.

## The next report

Drop the last report into **Last report**. The page reads the project, the people and the report number from it, and brings forward every open action item (unticked ones from its table, plus the bold italic action items it raised). Older reports made before this page work too: the page reads their project line, report number, footer project number and Present at Site list. Check each person's role afterwards, since older reports group consultants with the contractor.

## Files

- `index.html`, `app.js` – the page.
- `build-report.js` – fills the template from report data. Runs in the browser and in Node: `node build-report.js report.json "Field Report 01.docx"`.
- `templates/` – the office templates (Single building, Multiple buildings). They are the source of truth for every style; the script only clones their paragraphs, rows and cells. To change the look, edit a template, replace the file here, then run `node make-templates.js` to rebuild `templates.js` (the copy the page reads).
- `lib/jszip.min.js` – JSZip 3.10.1 (MIT).
- `assets/` – the Union mark and the app's fonts (Newsreader and Plus Jakarta Sans, both SIL Open Font License; licences included). The page follows the Field Report App design guide: Alabaster background, white cards, Navy main button, Marigold accents, light and dark mode.

## Report rules built in

Photos are captioned Photo (1), Photo (2)…. Photos you remove on the page are left out and the rest are renumbered. If a photo has to come out after the report is written, it keeps its number and is marked Omitted (set "omitted": true in report.json and build again). Ranges read "Refer to Photos (2-4, 6, 9)." Action items are bold italic. Headings with no items are left out. Every photo page starts on a new page with the orange line. Architect, Owner and Contractor always list their usual people (absent people unticked); Structural, MEPFP and Civil show only when someone from them was there. The AI rules (wording, photos, headings, action items) are the same for everyone and are set in `app.js` (DEFAULT_RULES); change them there, not on the page. The firm is always UNION.
