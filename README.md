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

Open **Mock transactions** to generate rows or fill an uploaded Word ledger template. Set salary paid as a batch total, an amount per payee times the payee count, or the sum of the salary rows. Editing an individual transaction amount locks it. The reconciler keeps those locks, satisfies the salary target, then uses eligible rows to reconcile debit, credit, and closing targets in whole minor units. Review the statement before preparing a Word or PDF export with the visible **SAMPLE** footer.

Save account profile presets and custom GH_BANKING descriptions in browser storage. Date shifts apply to the transaction dates, statement period, and reporting date together. Enter reporting time and its timezone separately, and edit transaction times in the row controls.

In Word templates, supported metadata labels and placeholders can appear in the body or header. Use placeholders such as `{{account_holder}}`, `{{account_number}}`, `{{bank_name}}`, `{{branch}}`, `{{address}}`, `{{currency}}`, `{{currency_symbol}}`, `{{statement_period}}`, and `{{reporting_time}}`. The Word export uses the template's transaction table. The PDF export uses DateShift's statement layout with the same approved rows and totals.

## Edit an uploaded statement

Choose **Edit statement** for a DOCX or text-based PDF. Review each detected account field, including repeated headers and footers. A saved account profile can supply replacements for several matches at once. Recognized transaction tables also support exact payroll and balance targets, pinned amounts, date and time edits, and GH_BANKING descriptions. One export produces a SAMPLE copy in the source format.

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
