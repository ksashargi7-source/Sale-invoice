# Sale Matcher — Sales Invoice & Excel Data Auditor

Automated Sales Register Excel-to-Invoice verification application powered by **Gemini Vision / Chandra 2 OCR** and **`gemini-3.5-flash-lite`**.

## How It Works

1. Upload your **Sales Excel Sheet (`.xlsx`)** and your **Local Sales Invoice Files** (`.pdf`, `.png`, `.jpg`, or a `.zip` of invoices).
2. Each row is matched by **Invoice Number** against the uploaded invoice files (by filename or extracted OCR Invoice Number).
3. Compares **Invoice Date**, **Client Name**, **GST No**, **Material Type**, **Quantity**, and **Rate** (plus any other selected columns).
4. Outputs an **annotated copy of the original Excel file**:
   - **Green:** All parameters match.
   - **Red + Comment:** Only mismatched/missing parameter cells.
   - **Yellow + Comment:** Invoice not found among uploaded files or duplicate Invoice Number.
   - **Full-Row Highlight + Dark-Green Border:** Previously Red/Yellow rows that are corrected and now match on re-upload.
