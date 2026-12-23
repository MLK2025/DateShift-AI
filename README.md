# DateShift AI

DateShift AI is a private browser-based document editor that updates dates and recalculates financial figures in Word and PDF files, previews the result, and downloads an updated copy.

[Open the GitHub Pages site](https://mlk2025.github.io/DateShift-AI/)

## Features

- Upload `.docx` and text-based `.pdf` documents.
- Detect numeric, named, weekday-prefixed, and timestamp date formats.
- Move dates forward or backward by a chosen number of months.
- Preserve month-end dates and exclude dates such as signatures or deadlines through instructions.
- Review and edit each detected date before export.
- Detect currency amounts and financial figures while excluding dates, percentages, and likely IDs.
- Rebalance selected figures to an exact target total proportionally, equally, or by changing only the final figure.
- Calculate with integer minor units so the exported figures cannot drift from the requested total through rounding.
- Preview the exact prepared DOCX or PDF used by the download action.
- Preserve Word formatting runs, tables, colors, headers, footers, and document structure.
- Process documents locally in the browser.

## Sample statements

Open **Mock transactions** to generate rows or fill an uploaded Word ledger template. Set salary paid as a batch total, an amount per payee times the payee count, or the sum of the salary rows. Editing an individual transaction amount locks it. When you set a closing target in **Mock transactions** or **Edit statement**, leave the debit and credit targets blank to let both adjust. The reconciler splits the change across eligible debits and credits when possible, respects explicit side targets, preserves locked amounts and payroll, and reconciles the final running balance in whole minor units. Review the statement before preparing a Word or PDF export with the visible **SAMPLE** footer.

Save account profile presets and custom GH_BANKING descriptions in browser storage. Date shifts apply to the transaction dates, statement period, and reporting date together. Enter reporting time and its timezone separately, and edit transaction times in the row controls.

Generated mock transactions use a different reference for each row. The sequence advances for new uploads and regenerated samples within the same workspace tab. In an uploaded sample statement, select **Transaction descriptions → GH_BANKING** to generate unique synthetic codes for the rows using that preset. Insert `{reference}` in a custom template to control its placement. DateShift appends the code when the template omits it.

When you upload a Word template in **Mock transactions**, use **Review detected statement fields** to edit and approve occurrences, apply your account profile, or use **Manual Find & Replace**. Drafts and skipped fields are not applied to the template. The reviewed template is used for all three export formats. Without a template, DateShift creates a new sample statement from the generator and profile.

The template review also detects editable placeholders, including `{{account_holder}}`, `{{account_number}}`, `{{bank_name}}`, `{{branch}}`, `{{address}}`, `{{currency}}`, `{{currency_symbol}}`, `{{statement_period}}`, and `{{reporting_time}}`. Transaction and balance calculations continue independently of field approval.

## Batch samples

Open **Batch samples** to generate up to 50 independent synthetic test profiles. Enter one test label per line and a minimum closing balance, with an optional maximum. The generator assigns distinct opening and closing balances, debit and credit totals, fictional identifiers, and reporting times at or before 5:00 PM GMT. Each sample reconciles in integer minor units and has a visible **SAMPLE - SYNTHETIC TEST DATA** heading and **SAMPLE** footer. Preview any profile and download it as a Word, PDF, or scanned PDF document individually, or download the entire batch in the selected format as a ZIP archive. Batch samples use a standalone generic test layout.

## Edit an uploaded statement

Choose **Edit statement** for a DOCX or PDF, including scanned statements. OCR runs in the browser on pages with little or no selectable text. If a scan has a faulty text layer, select **Use OCR on every PDF page on next upload** and upload it again. The field review groups repeated values and supports inline, split-cell, and multi-line headers modeled on CalBank, OmniBSIC, GCB, and Stanbic statements. Customer and branch addresses are separate fields. Open each group to edit and approve individual occurrences or set a replacement for the whole group. Use **Manual Find & Replace** when a label is not recognized; matches are reviewed before any edit. Repeated Word headers and footers are edited in their shared document parts; their physical page counts can change with Word pagination. PDF match locations list the actual pages.

Review inferred and low-confidence matches and confirm the result in the live preview. PDF replacements use editable embedded TrueType fonts when available and fall back to a matching font family/style when the original font or glyphs cannot be reused. Scans do not expose their original fonts. For the closest match to the original document, export in its native format. Recognized transaction tables still support exact payroll and balance targets, pinned amounts, date and time edits, and GH_BANKING descriptions.

To update the original name in **Edit statement**, enter the replacement in **Account profile and reporting time** and click **Replace account name in document**. If the match is missing or needs review, approve its occurrence in the field panel or use **Manual Find & Replace**. A Word mock template also reuses the existing name field or recognized name heading instead of inserting a new account-holder line.

In **Export sample statement**, choose **Save as**: **PDF** preserves selectable text where available, **Word (.docx)** allows further editing, and **Scanned PDF** embeds only page images with no searchable text layer. These choices are available for uploaded statements and generated mock statements. The preview and download use the same prepared file, including the visible **SAMPLE** footer. For the closest match to an uploaded document's layout, choose its original format; complex Word files may paginate differently when converted to PDF in the browser.

Word retains the source table and text runs. Changed PDF pages retain their rendered page artwork and receive an updated searchable text layer. Replacement fonts use compatible PDF faces. Scanned PDFs need OCR before their fields can be detected.

## Local development

Requirements:

- Node.js 22.13 or newer
- pnpm

```bash
pnpm install
pnpm dev
```

Open the local URL printed in the terminal.

## Validation

```bash
pnpm lint
pnpm typecheck
pnpm test
```

`pnpm test` builds the GitHub Pages version and runs the HTML, date, calculation, and document regression tests. The export tests verify the visible SAMPLE footer in Word and PDF.

## Deploy to GitHub Pages

This repository includes a GitHub Actions workflow that builds and publishes the site automatically.

1. Create a GitHub repository and upload or push these files to its `main` branch.
2. Open the repository's **Settings → Pages** page.
3. Under **Build and deployment**, select **GitHub Actions** as the source.
4. Open the **Actions** tab and run **Deploy DateShift AI to GitHub Pages**, or push another commit to `main`.

The workflow automatically handles both project repositories such as `DateShift-AI` and account repositories such as `username.github.io`. The static GitHub Pages build keeps document processing in the browser and does not publish an OpenAI API key.

## Technology

- React
- vinext and Vite
- JSZip
- Mammoth
- PDF.js and pdf-lib
- docx-preview

## Document privacy

Uploaded documents are processed in the browser. They are not sent to the application server for date or figure detection, preview generation, or export.

Upload once to share the original document across tools in the current tab. To bring reviewed edits or a Word conversion into the next tool, click **Use this version in other tools** beside the live preview, then choose the next tool. **Restore original** returns to the uploaded file; the working copy never overwrites it. Mock templates and Transactions require a Word ledger. If you start with a PDF, you can open it in **Edit statement**, or use **PDF to Word** and carry the converted file forward without re-uploading.

Every tool has a **Live document preview**. In the date and figure tools, the draft follows the current instructions and the review preview follows the selected changes. In Transactions, PDF to Word, Mock transactions, and Edit statement, the preview follows the active balances, conversion settings, or statement edits. The download is available when the current preview file is ready.

Choose **Scan document** to save any Word (.docx) or PDF as an image-only PDF. Drop in a file or use the document already open in this tab, then preview and select **Download scanned PDF**. Existing visible page content, including SAMPLE markings, is rendered into each page image. Text requires OCR for search or selection. Word page breaks may differ from Microsoft Word because the conversion runs in the browser.

Choose **Edit scanned text** to recognize and edit printed text anywhere in an uploaded Word or PDF document, including image-only scans. Search detected text by page or content, open the region, edit and approve it, and preview the PDF before downloading. OCR estimates the font family, weight, and size from the glyphs; choose a manual font family or emphasis when needed. Turn off **Run OCR on every page** to reuse native PDF text and embedded fonts when available. Source scans do not contain exact font definitions, so font matching is approximate. For image-only pages, each approved edit is drawn into a bounded patch over the original scan at its existing page size and orientation. Changes that overlap surrounding text or require more space are flagged. The image-only export retains its embedded source scan data, so the file is intended for visual sample edits. SAMPLE marks remain visible. Use the shared working version to continue in other tools.

The scanned text editor also shows a selectable source page. Click individual words, drag across words on the same line, or Shift-click to select a range. Use the original-alignment estimate or a manual left, center, or right anchor, then approve the replacement. The uploaded original can be downloaded separately while the edited preview is being prepared.
