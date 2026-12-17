# ADL Landside & Access Platform (LAP)

Concept for an integrated smart parking (ANPR) and perimeter / terminal access-control system
for Airports Developments Limited (ADL) airports: Kamuzu International (Lilongwe), Chileka
(Blantyre), then Mzuzu, Karonga and Likoma.

## Contents

| Path | What it is |
| --- | --- |
| `docs/ADL_Landside_Access_Package.pdf` | Full package in one PDF (32 pages): cover, concept, financial model, risk register, BoQ, consulting proposal |
| `docs/Dividend_Group_Consulting_Proposal_ADL.docx` | Consulting services proposal: strategic implementation by Dividend Group |
| `docs/concept-summary.md` | Concept summary: scope, architecture, costs, returns, risks, roadmap |
| `docs/ADL_Landside_Access_Concept.docx` | Full concept document in Word (diagrams, charts, tables) |
| `docs/ADL_Landside_Access_Risk_Register.docx` | Detailed risk register in Word (19 risks, causes, effects, owners, residual scores) |
| `docs/ADL_Landside_Access_BoQ.docx` | Bill of quantities in Word: basis, summary, 5 bills by airport, Mobipeya option |
| `model/ADL_Landside_Access_BoQ.xlsx` | Priceable bill of quantities in Excel (formulas, rates for bidders to overwrite) |
| `model/ADL_Landside_Access_Financial_Model.xlsx` | Financial model: inputs, bill of quantities, operations, cash flow, risk register (all formulas, editable inputs) |
| `model/build_model.py`, `model/risks.json`, `model/risk_docx.py`, `model/boq.py` | Scripts that regenerates the workbook (`python3 build_model.py out.xlsx risks.json`) |

The full concept document (with diagrams and charts) is kept as a Claude Doc and linked from the project thread.

## Headline numbers (base case, USD)

- Capex: about 4.6 million loaded (phase 1: 3.9 million in 2027; phase 2: 0.7 million in 2028), plus a 0.9 million hardware refresh in year 7.
- Parking pays for itself; access control (e-gates, doors, vehicle gates) is a security cost.
- The programme pays back in 2035 (IRR 10.2%) only with a USD 1 security facilitation charge per departing passenger and a USD 0.50 ANPR precinct charge per vehicle. Without new charges it does not pay back within 10 years.

All revenue baselines, passenger and vehicle counts are planning assumptions to be replaced with ADL actuals on the `Inputs` sheet.
