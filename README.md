# LC Bill PDF Corrector V5.2

## Usage
1. Upload one or more original invoice PDFs.
2. Optionally upload an .xlsx file with the first worksheet containing two columns, Invoice Number and Opening Balance, in row 1. Invoice numbers must be text; amounts must be non-negative numeric values with up to two decimals. Formulas and duplicate invoice numbers are rejected.
3. Select the optional whole-rupee round-up checkbox.
4. Process and download the review PDF (single) or ZIP (multiple).

Example:
| Invoice Number | Opening Balance |
| --- | ---: |
| NDCPY2600010717 | 5000.25 |

The opening balance is assumed to be a net amount after prior payments. It is used in the Previous Balance field and Last Payment remains zero in the proposed calculation. Account Balance = Opening Balance + Total Current Charges. Rounding, if selected, affects the payment fields and Amount in Words only. Tax, current charges and Account Balance are not rounded.

Without Excel, the numerical calculation is the same as V4.3 (zero opening balance, use current charges). If Excel is uploaded, invoices missing from the workbook are skipped with an error rather than silently assigned a zero balance. Input PDFs never change. Page 1 is a clearly identified review copy, not a payment instruction; original values are displayed in the app for reconciliation, and the payment QR is obscured. Later pages are retained. Official corrections require the billing system.

## GitHub / Streamlit
Upload all five files from this ZIP to your existing repository, replacing matching files and adding balances.py. Commit to the deployed branch. Streamlit entrypoint: app.py. requirements.txt now includes openpyxl. Use approved private hosting or local execution for confidential invoices.

## Local
pip install -r requirements.txt
streamlit run app.py

Tested locally using one original sample invoice with and without the optional workbook, and with both rounding settings. Streamlit deployment was not tested.

V5.1: Signed current charges (including credit notes) remain signed. If opening balance + current charges is negative, retain the exact credit balance and show zero due and zero in words. Rounding applies only to positive payment due. Original-value reconciliation is available in the app, not in the blank QR area. Review notice remains readable.

## V5.2: LC Bill PDF Corrector / AXIS Template Generator
The sidebar has two pages: Invoice PDF Review (unchanged V5.1 processing) and AXIS Template Generator.

### AXIS template procedure
1. Upload the AXIS validated .xlsx source, and the supplied sample .xls or .xlsx upload template.
2. Choose a single combined .xls or one .xls per invoice in a ZIP.
3. Review source totals, line numbering and tax-rate exceptions. Confirm the sample tax-rate rule if discrepancies exist.
4. Generate and download.

The existing sample's 27 column order, Read Me, reference sheets, named ranges, hidden-sheet states and formatting are carried forward. Header fields (including Invoice Number, Invoice Image Name and date) are populated on the first line only. PO line fields and amounts appear on every line. Service dates, state fields, HSN/SAC, IGST and TCS are left blank as in the sample; the source-only Circuit ID, State Code, SR.NO. and total-only columns do not appear in the upload sheet. CGST/SGST percentages follow the sample (9.0 each); CGST/SGST amounts are copied as supplied, never recalculated. Source totals are checked; rate mismatches are shown for user review. Original source invoice line numbers are retained unless the optional restart-numbering checkbox is enabled.

### Deployment
Upload app.py, pdf_page.py, processor.py, balances.py, template_page.py, axis_template.py, requirements.txt, packages.txt and README.md to the existing GitHub repository. The entrypoint stays app.py. packages.txt installs LibreOffice Calc on Streamlit Community Cloud for true Excel 97–2003 .xls export. The first deployment may take longer because of this dependency. Reboot if the managed environment does not detect packages.txt. Local Windows/Linux deployments need LibreOffice installed with the soffice executable on PATH (on Windows, add the LibreOffice program folder to PATH). Source and template workbooks are uploaded by the user and are not bundled with the code.
