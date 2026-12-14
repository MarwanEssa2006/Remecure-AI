"""Company settings that are still PENDING CONFIRMATION. Change them here or through environment variables
(.env / Streamlit secrets) - no code change needed.

Signatory
    The templates print the current company-approved signatory (with the matching signature picture). Leave the overrides empty
    to keep exactly what the template prints. If a different signatory is configured, only the printed name / title
    change: the handwritten signature picture is still the template's, and the app warns about it.

COC statements
    Company-approved statements printed under the excipients table of EVERY COC (as '➢' bullets). Defaults below are
    the two approved statements; REMECURE_COC_STATEMENTS (a JSON list) replaces them, '[]' prints none.

Heavy metals
    No company default limits exist. The FPS heavy-metal values are filled only from limits printed in the TDS (or
    typed by the reviewer); otherwise they stay blank.
"""
import json
import os

try:  # .env is optional
    from dotenv import load_dotenv

    load_dotenv()
except ImportError:
    pass


def _json_list(name, default):
    raw = os.getenv(name, "").strip()
    if not raw:
        return list(default)
    try:
        val = json.loads(raw)
    except json.JSONDecodeError:
        raise RuntimeError(f"{name} must be a JSON list of strings, e.g. [\"First statement.\", \"Second.\"]") from None
    if not isinstance(val, list) or not all(isinstance(s, str) for s in val):
        raise RuntimeError(f"{name} must be a JSON list of strings")
    return [s.strip() for s in val if s.strip()]


# Text that identifies the signatory paragraph in BOTH templates (used to anchor the signature picture).
TEMPLATE_SIGNATORY_MARKER = os.getenv("REMECURE_TEMPLATE_SIGNATORY_MARKER", "Andersen")
# Optional overrides of the printed signatory (empty -> keep the template's name and title).
SIGNATORY_NAME = os.getenv("REMECURE_SIGNATORY_NAME", "").strip() or None
SIGNATORY_TITLE = os.getenv("REMECURE_SIGNATORY_TITLE", "").strip() or None

# Company-approved COC statements, printed in this order after the excipients table.
DEFAULT_COC_STATEMENTS = [
    "Provisional composition, for registration purposes only. It may change, being validated only after each industrial batch.",
    "All the ingredients used are of European origin.",
]
COC_STATEMENTS = _json_list("REMECURE_COC_STATEMENTS", DEFAULT_COC_STATEMENTS)

# Standard '**' footnote of the COC (identical to the fixed text of the FPS and COA templates). Used when the TDS does not
# print it, so COC, FPS and COA always carry the same regulatory reference.
REGULATION_FOOTNOTE = ("**Regulation (EU) 1169/2011, Guidance document for competent authorities, Tolerances for the control of "
                       "compliance with EU legislation of nutrient values declared on labelling (Vitamins 80-150%. Minerals 80-145%).")
