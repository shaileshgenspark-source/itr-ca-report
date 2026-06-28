# Example Inputs (Do NOT commit real data)

Place your own files here when testing:

- `itryyyy.json` — ITR-3 or ITR-4 JSON export from the portal
- `Index Copy*.pdf` — (optional) registered shop ownership document

**Never commit actual taxpayer data.**

Suggested test command:

```bash
python ../scripts/generate_itr_ca_report.py your-itr3.json your-itr4.json --shop-pdf "Index Copy.pdf"
```
