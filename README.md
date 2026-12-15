# Remecure-AI
## Tools (sidebar "Tool")

- **COC / FPS / COA Generator** (default): TDS PDF -> extraction -> review/validation -> COC, FPS and COA documents.
- **Shipping Document Editor**: upload a supplier packing list PDF, enter the tariff code and consignee details, and download
  the edited PDF. The Remecure logo (`assets/remecure_logo.jpg`) and the company name are applied automatically; everything
  else in the PDF is kept as it is. Code: `shipping_ui.py` (page) and `shipping_pdf.py` (PDF editing, PyMuPDF).

### Declarations (same review flow as COC / FPS / COA)

- **Registration Declaration** (`Registration_Declaration_Template.docx`): product heading and dosage form from the TDS,
  issue date, and the registration countries typed in the app (pre-filled from the template; they are not TDS data).
- **Hormones-Steroids Free Certificate** (`Hormones-Steroids_Free_Certificate_Template.docx`): product heading and dosage
  form from the TDS. It is blocked when a TDS ingredient contradicts the declaration (hormones, steroids, ethanol, pork
  derivatives, cannabinoids...); gelatin of unstated origin and similar cases are shown as warnings. Code: `declarations.py`.

## Setup and configuration

- Python packages: `pip install -r requirements.txt` (pinned to the tested versions). Streamlit Cloud also installs
  `packages.txt` (LibreOffice + Carlito font) for the PDF downloads.
- Settings: copy `.env.example` to `.env` (or use Streamlit secrets). Only `GEMINI_API_KEY` is required; invalid numeric
  values fall back to the defaults.
- Templates and the answer cache are looked up next to `app.py`, whatever folder the app is started from.
- PDF downloads need LibreOffice. Without it every document is still generated as `.docx`, and the app says why the PDF
  is missing.

## Tests

Run from this folder (they use the local `QA_Results` evidence, which is not part of the repository):
`test_live_regressions.py`, `test_product_types.py`, `test_app_ui.py`, `test_declarations.py`, `test_shipping_editor.py`,
`e2e_shipping_ui.py` and `test_audit_fixes.py` in `QA_Results/tests/`.
