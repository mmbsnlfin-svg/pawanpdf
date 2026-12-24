# BSNL Invoice Processor V5.0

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

Without Excel, the numerical calculation is the same as V4.3 (zero opening balance, use current charges). If Excel is uploaded, invoices missing from the workbook are skipped with an error rather than silently assigned a zero balance. Input PDFs never change. Page 1 is a clearly identified review copy, not a payment instruction; original values are displayed for reconciliation, and the payment QR is obscured. Later pages are retained. Official corrections require the billing system.

## GitHub / Streamlit
Upload all five files from this ZIP to your existing repository, replacing matching files and adding balances.py. Commit to the deployed branch. Streamlit entrypoint: app.py. requirements.txt now includes openpyxl. Use approved private hosting or local execution for confidential invoices.

## Local
pip install -r requirements.txt
streamlit run app.py

Tested locally using one original sample invoice with and without the optional workbook, and with both rounding settings. Streamlit deployment was not tested.
