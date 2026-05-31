# Invoice Automation

> **AI-powered invoice processor for small European businesses — extract data automatically and export to Excel.**

![Python](https://img.shields.io/badge/Python-3.10%2B-blue?logo=python&logoColor=white)
![Claude](https://img.shields.io/badge/Claude-AI-orange?logo=anthropic&logoColor=white)
![Excel](https://img.shields.io/badge/Export-Excel-green?logo=microsoft-excel)
![License](https://img.shields.io/badge/License-MIT-green)

---

## The problem it solves

Small businesses in Europe receive invoices in dozens of different formats — from freelancers, suppliers, and partners across multiple countries. Manually copying data into spreadsheets wastes hours every month and introduces errors.

This tool reads your invoices, extracts all key fields using Claude AI, and delivers a clean Excel report in seconds.

---

## What it extracts

| Field | Example |
|---|---|
| Seller company | TechSolutions BV |
| Buyer company | Acme Corporation SA |
| VAT numbers | NL123456789B01 |
| Invoice number | INV-2024-0042 |
| Invoice date | 2024-11-15 |
| Due date | 2024-12-15 |
| Currency | EUR |
| Subtotal | 10,300.00 |
| VAT rate & amount | 21% — 2,163.00 |
| Total amount | 12,463.00 |
| IBAN | NL91 INGB 0001 2345 67 |
| Payment terms | Net 30 |
| All line items | description, qty, unit price, total |
| Warnings | flags missing or suspicious data |

---

## Installation

### 1. Clone

```bash
git clone https://github.com/devwithmax/invoice-automation.git
cd invoice-automation
```

### 2. Virtual environment

```bash
python -m venv venv
venv\Scripts\activate        # Windows
source venv/bin/activate     # Linux / macOS
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Set API key

```powershell
# Windows PowerShell
$env:ANTHROPIC_API_KEY = "sk-ant-..."

# Linux / macOS
export ANTHROPIC_API_KEY="sk-ant-..."
```

Get your key at [console.anthropic.com](https://console.anthropic.com).

---

## Usage

### Process sample invoice (built-in test)

```bash
python main.py --input ./sample_invoices --output ./output
```

### Process your own invoices

```bash
python main.py --input C:\invoices\november --output C:\reports
```

Drop any `.txt` or `.pdf` invoices into the input folder and run. Results appear in the output folder.

---

## Output

```
output/
├── invoices_20241115_143022.xlsx   ← Excel report (summary + detail per invoice)
└── log.txt                         ← Full processing log
```

### Excel structure

- **Summary sheet** — one row per invoice, all key fields + status (OK / WARNING)
- **Detail sheet per invoice** — full breakdown including line items and warnings

### Status flags

| Status | Meaning |
|---|---|
| OK | All fields extracted successfully |
| WARNING | Some fields missing or inconsistent (e.g. totals don't match) |
| ERROR | File could not be processed |

---

## Supported formats

| Format | Notes |
|---|---|
| `.txt` | Plain text invoices, UTF-8 / UTF-16 / Latin-1 |
| `.pdf` | Text-based PDFs (not scanned images) |

Scanned PDFs require OCR preprocessing (not included).

---

## Project structure

```
invoice-automation/
├── main.py              # CLI entry point + orchestration
├── extractor.py         # Text extraction + Claude API analysis
├── exporter.py          # Excel export with formatting
├── sample_invoices/
│   └── sample.txt       # Example invoice to test with
├── output/              # Auto-created — Excel reports + log
└── requirements.txt
```

---

## Customisation

### Add more fields

Edit the JSON schema in `extractor.py` → `EXTRACTION_PROMPT` to request additional fields.

### Change the AI model

In `extractor.py`, change the `model` parameter:

```python
model = "claude-sonnet-4-6"   # more powerful, slightly slower
```

---

## Requirements

- Python 3.10+
- Anthropic API key (Claude access)

```
anthropic>=0.40.0
openpyxl>=3.1.0
PyPDF2>=3.0.0
```

---

## License

MIT — free to use and adapt for your business.

---

*Built with [Claude AI](https://anthropic.com) · For European small businesses*
