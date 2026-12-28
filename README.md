# SmartBill — Option A (simple upload URL)

This is the simple public web-app prototype: visitors open a URL, upload bill photos/PDFs, and download an Excel workbook. No account or subscription is included yet.

## Publish and get your URL
1. Create/sign into a GitHub account and create a repository named `smartbill-demo`.
2. Upload `app.py`, `requirements.txt`, and `packages.txt` from this folder to the repository root.
3. Visit https://share.streamlit.io/ and sign in with GitHub.
4. Choose **Create app**, select your repository, branch `main`, and main file `app.py`.
5. Deploy. Streamlit provides a public URL ending in `.streamlit.app`.
6. Test using non-sensitive sample bills.

## Files
- `app.py` — Streamlit web app
- `requirements.txt` — Python packages
- `packages.txt` — Tesseract OCR system package for Streamlit Cloud

## Limits and cautions
Up to 10 files/run, 15 MB/file and 30 pages/PDF. Extracted fields are best-effort; item lines are OCR candidates, not verified accounting records. The hosting provider processes uploaded documents. Review its privacy/retention terms before using real customer bills. No login, payments or subscriptions yet.
