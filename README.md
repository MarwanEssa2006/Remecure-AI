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
