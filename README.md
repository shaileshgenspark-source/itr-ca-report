# ITR CA Report Skill

Professional ITR Computation Reports, Profit & Loss Account, and Balance Sheet generator for Indian proprietorships under **Section 44AD** (Presumptive Taxation).

This skill produces world-class, CA-quality post-filing reports suitable for client presentation. All numbers are taken directly from the filed ITR JSON exports. Every required footnote, disclaimer, and wording follows experienced Chartered Accountant standards.

## Features

- Supports ITR-3 and ITR-4 JSON files (any two consecutive years)
- Fully automatic detection of older vs newer Assessment Year
- Clean, professional Word (.docx) output with proper Indian formatting (₹)
- Optional PDF conversion via LibreOffice
- Shop premises / fixed asset inclusion with ownership footnote
- Complete Executive Summary, Computation, Tax Computation, P&L, Balance Sheet, Important Notes, Annexure, and full Disclaimer
- Highly configurable (CA name, shop value & location, business name)
- Works both standalone (CLI) and as a Grok / AI agent skill

## Requirements

- Python 3.8+
- `python-docx`
- (Optional) LibreOffice (for automatic PDF generation)

## Installation

### 1. As a Grok Skill (recommended for AI users)

```bash
# Clone the repository
git clone https://github.com/shaileshgenspark-source/itr-ca-report.git

# Copy into your Grok skills directory
cp -r itr-ca-report ~/.grok/skills/itr-ca-report
```

After this, the skill `itr-ca-report` becomes available to your Grok agent.

### 2. Standalone use (CLI)

```bash
git clone https://github.com/shaileshgenspark-source/itr-ca-report.git
cd itr-ca-report

pip install -r requirements.txt
```

## Quick Start (CLI)

```bash
# Basic usage (provide two JSON files)
python scripts/generate_itr_ca_report.py 391550800140925.json 928332380240724.json

# With shop ownership proof PDF
python scripts/generate_itr_ca_report.py *.json --shop-pdf "Index Copy Aadarsh General Store.pdf"

# Fully customized
python scripts/generate_itr_ca_report.py itr3.json itr4.json \
  --ca-name "CA Priya R. Sharma" \
  --shop-value 350000 \
  --shop-location "Moraiya Industrial Estate, Sanand" \
  --business-name "Shree Krishna Mobile Care"
```

This will produce:

- `ITR_Report_AY_2024-25.docx` + `.pdf`
- `ITR_Report_AY_2025-26.docx` + `.pdf`

## Usage inside Grok / Build

Once installed as a skill, simply say:

> "Use the itr-ca-report skill on these two JSON files and the shop index copy to generate professional reports."

The agent will automatically:
1. Detect the two ITR files
2. Run the generator script with correct parameters
3. Deliver both .docx (and .pdf when available)

## Command-line Options

| Option              | Description                                      | Default                  |
|---------------------|--------------------------------------------------|--------------------------|
| `--ca-name`         | Name of the Chartered Accountant                 | CA Shailesh S Wadhawaniya |
| `--shop-value`      | Provisional value for shop premises (₹)          | 300000                   |
| `--shop-location`   | Description of shop location                     | Moraiya                  |
| `--business-name`   | Business / trade name to show on cover           | (from data or default)   |
| `--shop-pdf`        | Path to Index Copy / shop ownership PDF          | Auto-detected if present |
| `--no-pdf`          | Skip PDF conversion                              | (attempts conversion)    |

## Input Data

You need two JSON files exported from the Income Tax e-filing portal:

1. One ITR-3 JSON (usually older year)
2. One ITR-4 JSON (usually newer year)

**Do not commit real ITR data** to any public repository. The provided `.gitignore` protects against accidental commits of `*.json` and shop PDFs.

## Output Quality & Compliance

All generated reports include:

- Exact figures from the filed return
- Proper Section 44AD presentation
- Shop asset with ownership footnote (when supplied)
- Full professional disclaimer on the last page
- Consistent formatting suitable for sharing with clients, banks, or for internal records

**Important**: These are management-prepared presentation statements compiled from the filed ITR. They are **not** audited financial statements.

## Project Structure

```
itr-ca-report/
├── README.md
├── SKILL.md                 # Agent instructions for Grok
├── requirements.txt
├── LICENSE
├── .gitignore
├── scripts/
│   └── generate_itr_ca_report.py
├── docs/                    # Extended documentation
└── references/              # Internal notes (optional)
```

## How It Works

The generator script:
1. Reads both JSON files
2. Identifies which is ITR-3 and which is ITR-4
3. Extracts all required financial figures and personal details
4. Builds two polished Word documents using the exact required professional language
5. Optionally converts them to PDF

## Contributing

Contributions, improvements to parsing, additional ITR form support, and better formatting are welcome.

1. Fork the repo
2. Create a feature branch
3. Make your changes (especially improvements to `scripts/generate_itr_ca_report.py`)
4. Test with real (anonymized) data
5. Open a Pull Request

## License

MIT License – see [LICENSE](LICENSE) file.

## Disclaimer

This tool is provided for convenience to help Chartered Accountants and taxpayers prepare presentation reports from filed ITR data. The output is explicitly labeled as management-prepared statements and includes a prominent disclaimer. Use at your own discretion. No warranty is provided regarding fitness for any particular purpose.

## Author / Maintainer

Originally developed for use with Grok Build skills system.

Repository: https://github.com/shaileshgenspark-source/itr-ca-report

---

**Ready to use?** Clone → Install → Run with your two ITR JSONs.
