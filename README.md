# BSNL Invoice Processor V4

Upload a single PDF or select multiple PDFs. Click Process PDFs. A single successful input downloads directly as a PDF; multiple inputs download as a ZIP containing only successful review PDFs. Errors are shown on screen. No original copies, separate statements or Excel reports are generated. Input originals are not modified.

The existing template-specific processing engine updates the five payable fields to current charges, zeros previous balance and last payment, and converts the amount to words. First page only; remaining pages retain their content. A compact modification notice and payment QR masking are retained; the e-invoice QR is preserved because the changed amounts are not official billing records. Unsupported layouts are rejected.

## GitHub / Streamlit
Replace app.py, processor.py and requirements.txt in the existing repository and commit. Streamlit entrypoint: app.py. Reboot via the Streamlit dashboard if needed. No invoice data should be committed to GitHub.

## Local Windows
Install Python, extract this folder and double-click START.bat. Local processing is preferred for confidential invoices.
