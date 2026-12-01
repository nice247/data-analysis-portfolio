# Banking Analysis — Data Pipeline

An end-to-end Python pipeline that cleans a retail banking portfolio, builds a relational star-schema model, computes key banking KPIs, and exports a business-ready executive summary.

> **Privacy note:** Real customer, account, transaction, and financing data are **not** included in this repository. The pipeline is published as code only.

---

## Project Structure

```text
bank-analysis/
├── run_pipeline.py
├── README.md
├── requirements.txt
├── .gitignore
├── data/
│   └── sample/          # fictional sample inputs
└── outputs/
    └── .gitkeep         # outputs are generated locally, not committed
```

---

## Pipeline Stages

`run_pipeline.py` runs four stages in one command:

| Stage | Function | What it does |
|---|---|---|
| 1 | `step1_inspect_schemas()` | Inspects column names, data types, and cardinality without printing any raw rows. |
| 2 | `step2_build_data_model()` | Standardizes dates to ISO-8601, builds the SQLite star schema, exports `Models.xlsx`. |
| 3 | `step3_calculate_and_export_kpis()` | Computes KPIs, exports `KPIs_Summary.xlsx` (8 sheets). |
| 4 | `step4_generate_executive_summary_docx()` | Generates `Executive_Summary.docx` (RTL, one page). |

---

## Input Tables

The pipeline expects four cleaned tables:

- `customers`
- `accounts`
- `transactions`
- `financing`

Column schemas are validated on import; the pipeline stops with a clear error if any required column is missing.

---

## Data Model (Star Schema)

- `customers` — central dimension.
- `accounts` — dimension linked to customers and fact.
- `transactions` — fact table linked to accounts.
- `financing` — linked to customers.

Primary keys, foreign keys, and indexes are declared explicitly in SQLite DDL.

---

## Outputs (generated locally, not committed)

| File | Purpose |
|---|---|
| `Models.xlsx` | Star-schema tables + `DAX_Measures` sheet for Power BI import |
| `KPIs_Summary.xlsx` | 8 formatted sheets used as a QA benchmark for dashboards |
| `banking_data_model.db` | SQLite database with PK/FK and indexes |
| `Executive_Summary.docx` | One-page RTL executive summary |

Outputs are written to `outputs/` and are never committed because they may contain real numbers.

---

## KPIs Computed

- Total customers, total accounts
- Active accounts ratio
- Total deposits and balances
- Total transaction volume
- Transaction failure rate
- Financing portfolio size
- Portfolio at Risk (PAR)
- Non-Performing Financing (NPF)

---

## How to Run

```bash
pip install -r requirements.txt
python run_pipeline.py
```

The pipeline runs all four stages end-to-end in seconds.

---

## Requirements

```text
pandas
numpy
openpyxl
python-docx
```

SQLite support is built into Python.

---

## Why Python (Not Excel / Power BI)

- **Environment** — the target environment is Linux; Power BI Desktop is Windows-only.
- **Performance** — pandas handles ~40k transactions in memory in sub-second time and scales to millions.
- **Reproducibility** — one command, same results, no manual clicks.
- **Privacy by design** — no raw rows are printed; only schema and cardinality are inspected.
- **Complementary to Power BI** — outputs `Models.xlsx` and DAX measures so a BI developer can build dashboards in minutes.
- **Portability** — the same data is exported as Excel, SQLite, and Word, so the project is not locked to one tool.

---

## Privacy & Data Handling

- No customer names, account numbers, transaction rows, or balances are printed during execution.
- Real input files and generated outputs are excluded via `.gitignore`.
- `data/sample/` is reserved for small, fictional sample files only.

---

## License

MIT