# Verification

Checked December 22, 2026, on the files in this repository.

| Test | Result |
|---|---|
| Full recalculation in a second spreadsheet engine (LibreOffice) against saved Excel values | 0 differences |
| Formula errors (#REF!, #DIV/0!, #VALUE!, #N/A) | 0 |
| Scenario values (base value for comparables) rebuilt in Python from the model inputs | Match to 4 decimals |
| Macros, external links, cell comments | None |
| Confidential or personal financial data | None found |

## Independent rebuild

The scripts in [`verification/`](verification/) reimplement the discounting and value math without calling any Excel formula. They read the forecast drivers from the workbook, so they test the calculation and not the judgment behind the assumptions.

```
GOOGL_DCF.xlsx WACC rebuilt 10.2124% | workbook 10.2124%
   Bear  rebuilt $96.8967 | workbook $96.8967 | difference -0.000000
   Base  rebuilt $245.3433 | workbook $245.3433 | difference -0.000000
   Bull  rebuilt $397.3305 | workbook $397.3305 | difference -0.000000
NVDA_DCF.xlsx WACC rebuilt 15.4962% | workbook 15.4962%
   Bear  rebuilt $91.3165 | workbook $91.3165 | difference -0.000000
   Base  rebuilt $231.3892 | workbook $231.3892 | difference +0.000000
   Bull  rebuilt $408.7493 | workbook $408.7493 | difference -0.000000
TTWO_DCF.xlsx WACC rebuilt 8.4496% | workbook 8.4496%
   Bear  rebuilt $72.2994 | workbook $72.2994 | difference -0.000000
   Base  rebuilt $145.7460 | workbook $145.7460 | difference -0.000000
   Bull  rebuilt $246.8272 | workbook $246.8272 | difference +0.000000
```

To rerun: `pip install openpyxl`, then `python verification/<script>.py`.

## Inputs traced to the filing

A sample of key inputs was compared with the source document. All agreed.

| Item | Filing value |
|---|---:|
| Alphabet revenue, nine months 2026 / 2025 | \$357,269mm / \$289,007mm |
| Alphabet cash and marketable securities | \$265,098mm |
| Nvidia revenue, nine months FY27 / FY26 | \$293,681mm / \$147,811mm |
| Nvidia operating income, nine months FY27 / FY26 | \$194,791mm / \$86,088mm |
| Nvidia long-term debt | \$32,371mm |
| Take-Two net revenue, six months FY27 / FY26 | \$3,030.9mm / \$3,277.6mm |
| Take-Two short-term / long-term debt | \$629.2mm / \$1,890.6mm |

Source: [Latest Form 10-Q for each company (links in DATA_SOURCES.md)](DATA_SOURCES.md)

Other inputs, including market estimates, rely on the source log and were not all re-traced.
