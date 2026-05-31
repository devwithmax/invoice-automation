"""
Text extraction from invoice files + Claude API analysis.
Supports: .txt, .pdf
"""

import json
import re
from pathlib import Path

import anthropic

try:
    import PyPDF2
    PDF_SUPPORT = True
except ImportError:
    PDF_SUPPORT = False


# ── Text extraction ───────────────────────────────────────────────────────────

def extract_text(path: Path) -> str:
    ext = path.suffix.lower()

    if ext == ".txt":
        for encoding in ("utf-8", "utf-16", "latin-1"):
            try:
                return path.read_text(encoding=encoding).strip()
            except UnicodeDecodeError:
                continue
        raise ValueError(f"Cannot decode {path.name}")

    if ext == ".pdf":
        if not PDF_SUPPORT:
            raise ImportError("PyPDF2 not installed. Run: pip install PyPDF2")
        text_parts = []
        with open(path, "rb") as f:
            reader = PyPDF2.PdfReader(f)
            for page in reader.pages:
                t = page.extract_text()
                if t:
                    text_parts.append(t)
        text = "\n".join(text_parts).strip()
        if not text:
            raise ValueError(f"No text extracted from {path.name} (scanned PDF?)")
        return text

    raise ValueError(f"Unsupported file type: {ext} — use .txt or .pdf")


# ── Claude prompt ─────────────────────────────────────────────────────────────

EXTRACTION_PROMPT = """Extract all invoice data from the text below and return ONLY valid JSON.

Required JSON structure:
{{
  "company_from": "seller company name or null",
  "company_to": "buyer company name or null",
  "vat_number_from": "seller VAT number or null",
  "vat_number_to": "buyer VAT number or null",
  "invoice_number": "invoice number or null",
  "invoice_date": "date as YYYY-MM-DD or null",
  "due_date": "date as YYYY-MM-DD or null",
  "currency": "EUR / USD / GBP / etc or null",
  "subtotal": number or null,
  "vat_amount": number or null,
  "vat_rate": number or null,
  "total_amount": number or null,
  "payment_terms": "e.g. Net 30 or null",
  "iban": "IBAN or null",
  "line_items": [
    {{
      "description": "item description",
      "quantity": number or null,
      "unit_price": number or null,
      "total": number or null
    }}
  ],
  "warnings": ["list any missing, unclear or suspicious fields here"]
}}

Rules:
- All monetary values must be numbers (no currency symbols)
- If a field is truly absent from the invoice, use null
- If data looks inconsistent (e.g. totals don't add up), add a warning
- warnings must be a list of strings (empty list if no issues)
- Return ONLY the JSON object, no markdown, no explanation

Invoice text:
---
{text}
---"""


# ── Main analysis function ────────────────────────────────────────────────────

def analyze_invoice(text: str, client: anthropic.Anthropic) -> dict:
    """Send invoice text to Claude and return parsed dict."""
    message = client.messages.create(
        model      = "claude-haiku-4-5-20251001",
        max_tokens = 1024,
        messages   = [{"role": "user", "content": EXTRACTION_PROMPT.format(text=text[:8000])}],
    )

    raw = message.content[0].text.strip()

    # Strip accidental markdown fences
    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.IGNORECASE)
    raw = re.sub(r"\s*```\s*$", "", raw)

    # Extract JSON object if surrounded by text
    match = re.search(r"\{[\s\S]*\}", raw)
    if match:
        raw = match.group(0)

    try:
        data = json.loads(raw)
    except json.JSONDecodeError as e:
        raise ValueError(f"Claude returned invalid JSON: {e}\nRaw: {raw[:300]}")

    # Ensure warnings is always a list
    if not isinstance(data.get("warnings"), list):
        data["warnings"] = []

    return data


# ── Pipeline entry point ──────────────────────────────────────────────────────

def process_file(path: Path, client: anthropic.Anthropic) -> dict:
    """
    Full pipeline for one invoice file:
      1. Extract text
      2. Call Claude
      3. Return enriched result dict
    """
    text    = extract_text(path)
    data    = analyze_invoice(text, client)
    has_warn = bool(data.get("warnings"))

    return {
        "file":         path.name,
        "status":       "WARNING" if has_warn else "OK",
        "warnings":     data.get("warnings", []),
        "extracted":    data,
    }
