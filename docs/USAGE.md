# Detailed Usage Guide — ITR CA Report Skill

This guide explains how to use the `itr-ca-report` skill effectively, both from the command line and inside Grok.

## 1. Getting Your Input Files

1. Log in to the Income Tax e-filing portal (incometax.gov.in).
2. Go to **e-File → Income Tax Returns → View Filed Forms**.
3. Download the **JSON** for the relevant Assessment Years (ITR-3 and ITR-4).
4. (Optional) Locate the registered Index Copy (Sub-Registrar document) proving ownership of shop premises. This is usually a PDF.

Keep these files together in one folder for easy processing.

## 2. Command Line Usage

### Basic

```bash
python scripts/generate_itr_ca_report.py 2024.json 2025.json
```

### With Shop Proof

```bash
python scripts/generate_itr_ca_report.py 2024.json 2025.json --shop-pdf "Index Copy.pdf"
```

### Custom CA Name + Shop Details

```bash
python scripts/generate_itr_ca_report.py \
  391550800140925.json \
  928332380240724.json \
  --ca-name "CA Amit K. Patel" \
  --shop-value 325000 \
  --shop-location "Shop No. 7, Moraiya, Sanand, Gujarat" \
  --business-name "Aadarsh General Store"
```

### Skip PDF generation

```bash
python scripts/generate_itr_ca_report.py *.json --no-pdf
```

## 3. Using as a Grok Skill

After installing the skill (see main README), you can simply tell the agent:

> "Generate the professional ITR reports using the itr-ca-report skill for these two files plus the Index Copy PDF."

The agent will:
- Locate the two JSONs and any shop PDF
- Call the generator script with appropriate flags
- Return the resulting `.docx` + `.pdf` files

## 4. Understanding the Output

Each report contains:

1. Cover page with taxpayer and preparer details
2. Executive Summary + Key Particulars table
3. Computation of Total Income (Business + Other Sources)
4. Tax Computation & Liability
5. Profit & Loss Account (full 44AD presentation)
6. Balance Sheet (with shop + current assets)
7. Important Notes (5 points)
8. Annexure (shop ownership reference)
9. Full Disclaimer page

All values match the filed ITR exactly.

## 5. Customizing Reports

Common customizations via CLI flags:

- Different CA name on every report
- Different shop value per client
- Accurate business/trade name
- Accurate shop address for the footnote

## 6. Troubleshooting

| Problem                        | Solution |
|--------------------------------|----------|
| Script says "Could not detect both..." | Confirm you passed one ITR-3 and one ITR-4 JSON |
| PDF not generated              | Install LibreOffice (`sudo apt install libreoffice`) |
| Numbers look wrong             | Verify the JSON files are the actual filed returns |
| Shop not appearing             | Pass `--shop-pdf` or ensure a matching file is present |
| ImportError for docx           | Run `pip install -r requirements.txt` |

## 7. Best Practices

- Never commit real taxpayer JSONs or PDFs to git.
- Always verify key numbers manually on the first use for a client.
- Use `--ca-name` to brand reports for different CAs in a firm.
- Run with `--no-pdf` in environments without LibreOffice, then convert manually if needed.

## 8. Advanced: Extending the Skill

The core logic lives in `scripts/generate_itr_ca_report.py`.

You can:
- Improve field extraction for additional schedules
- Add support for more income heads
- Add more CLI options (logo, letterhead, etc.)
- Enhance formatting (headers/footers, page numbers)

Contributions are welcome!

---

For the quickest start, see the main [README](../README.md).
