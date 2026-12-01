# Goalscorers Data Cleaning

A small Python pipeline that cleans an international football goalscorers dataset and prepares it for analysis **without losing any real goal**.

Only true duplicate goal records are removed. Missing values are preserved where possible, because each row represents a real goal.

> **Note:** This repository does not include the original or cleaned real dataset.
> `sample_data.csv` contains fictional data for demonstration only.

---

## Project Structure

```text
goalscorers-cleaning/
├── clean_data.py
├── README.md
├── requirements.txt
├── .gitignore
└── sample_data.csv
```

---

## How to Run

```bash
pip install -r requirements.txt
python clean_data.py --input sample_data.csv --output goalscorers_clean.csv
```

---

## License

MIT