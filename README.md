# Data Analysis Portfolio

A portfolio of two independent data projects, each in its own folder with its own README, dependencies, and sample data.

| Project | Description | Stack |
|---|---|---|
| [`goalscorers-cleaning`](./goalscorers-cleaning) | Cleaning international football goalscorers data without losing any real goal. | Python, pandas |
| [`bank-analysis`](./bank-analysis) | Star-schema banking model, KPI pipeline, and executive summary for a retail banking portfolio. | Python, pandas, SQLite, openpyxl, python-docx |

## Repository Rules

- Each project is self-contained in its own folder.
- Each project has its own `README.md` and `requirements.txt`.
- **No real, sensitive, or licensed data is uploaded to this repository.**
- `sample_data.csv` files are fictional and for demonstration only.

## How to Run

Open any project folder and follow its `README.md`:

```bash
cd goalscorers-cleaning
pip install -r requirements.txt
python clean_data.py --input sample_data.csv --output goalscorers_clean.csv
```

```bash
cd bank-analysis
pip install -r requirements.txt
python run_pipeline.py
```