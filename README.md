# Farmers Data Pipeline and Reporting Dashboard

An ETL pipeline and Streamlit dashboard for farmer registration data, built during my internship at an Ethiopian agritech company.

> **Status: ongoing.** The project currently does data engineering (ETL) and reporting. Machine learning experiments on the cleaned dataset are planned and not built yet.

> **No data in this repo.** The code is published with permission. Farmer data, names, phone numbers and company files are not included. Every data folder is git-ignored.

## The problem

Farmer records arrived as Excel workbooks from many sources:

- **Field-agent files.** Workbooks with many sheets. Headers sat on different rows, extra columns came before the table, and the phone and woreda (district) columns had different names in each file (`Phone Number`, `contactnumber`, `phoneno`, `Woreda`, `WOREDA`, ...).
- **Database exports.** One sheet per file, holding the main records but **no woreda column**.

Phone numbers came in many formats: `0911...`, `911...` with the leading zero lost, `+251911...`, `00251911...`, numbers with spaces, and Excel floats or scientific notation such as `9.11e+08`.

The goal was to give every database record a woreda. The pipeline uses the phone number as the join key: it learns phone-to-woreda pairs from the agents' files and adds a woreda column to the database exports.

## Pipeline

```mermaid
flowchart TD
    A[data/input<br/>raw Excel workbooks] --> B[1. sheet_extracter.py<br/>split into one file per sheet and route it]
    B -->|agent sheets| C[data/extracted/sent_files]
    B -->|database sheets| D[data/cleaned/data_base_files_cleaned]
    B -->|unrelated sheets| U[data/unrelated_files]
    C --> E[2. pre_clean.py<br/>find the header row and first column]
    E --> F[data/cleaned/sent_files_precleaned]
    E -->|header not found or duplicate phone/woreda columns| X[data/files_must_be_fixed]
    F --> G[3. master_clean.py<br/>standardise column names, phone numbers and woreda names]
    G --> H[data/cleaned/sent_files_cleaned]
    G -->|no phone or woreda column| N[data/no_woreda_files]
    H --> I[4. dict_creator.py<br/>build the phone-to-woreda lookup]
    I --> J[data/dict/dict.xlsx]
    D --> K[5. map.py<br/>left-join the lookup on phone number]
    J --> K
    K --> L[data/woreda_added]
    D --> M[script/generate_dataset.py]
    M --> O[data/data_for_analaysis/full_dataset.csv]
    L & D & C & H --> P[app/app.py<br/>Streamlit dashboard]
```

### Stages

| # | Script | Input | Output | What it does |
|---|--------|-------|--------|--------------|
| 1 | `src/sheet_extracter.py` | `data/input/*.xlsx` | `data/extracted/sent_files/`, `data/cleaned/data_base_files_cleaned/`, `data/unrelated_files/` | Splits each workbook into one file per sheet and skips empty sheets. Routes each sheet by its first columns: `id` / `created_by` means a database export, `Farmer UID` / `Decision` means an unrelated file, and anything else is treated as an agent file. |
| 2 | `src/pre_clean.py` | `data/extracted/sent_files/` | `data/cleaned/sent_files_precleaned/`, `data/files_must_be_fixed/` | Checks the first three rows for known header names (phone, name, sex, woreda, ...) and picks the best header row, then trims the columns before the table. Sends files that need manual fixing to a separate folder. |
| 3 | `src/master_clean.py` | `data/cleaned/sent_files_precleaned/` | `data/cleaned/sent_files_cleaned/`, `data/no_woreda_files/` | Finds the phone and woreda columns and renames them to `phone` and `woreda`. Normalises phone numbers to the local `09XXXXXXXX` / `07XXXXXXXX` format. Lowercases woreda names and replaces their spaces with underscores. |
| 4 | `src/dict_creator.py` | `data/cleaned/sent_files_cleaned/` | `data/dict/dict.xlsx` | Stacks the `phone` and `woreda` pairs from all cleaned agent files into one lookup table. Skips files whose woreda column contains numbers, which need manual review. |
| 5 | `src/map.py` | `data/cleaned/data_base_files_cleaned/` + `data/dict/dict.xlsx` | `data/woreda_added/` | Left-joins each database export to the lookup on its phone number column (`phone_number` or `Phone Number`). Rows without a match get `no phone match in the dictionary`. Files that already have a woreda column are copied unchanged. |
| - | `script/generate_dataset.py` | `data/cleaned/data_base_files_cleaned/` | `data/data_for_analaysis/full_dataset.csv` | Combines every sheet of every database file into one CSV for analysis. Each row records its source file and sheet. |

`src/full_pipeline.py` runs stages 1 to 5 in order.

## How to run

Requires Python 3.9 or newer.

```bash
# 1. Create and activate a virtual environment, then install the dependencies
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt

# 2. Create the data folders. The scripts do not create them.
mkdir -p data/input data/extracted/sent_files data/unrelated_files \
         data/cleaned/data_base_files_cleaned data/cleaned/sent_files_precleaned \
         data/cleaned/sent_files_cleaned data/files_must_be_fixed data/no_woreda_files \
         data/dict data/woreda_added

# 3. Put the raw Excel workbooks in data/input/

# 4. Run the full pipeline from the repository root
python -m src.full_pipeline
```

The database files with the added woreda column are written to `data/woreda_added/`.

You can also run each stage on its own from the repository root, for example `python -m src.master_clean`.

To build the combined analysis dataset:

```bash
python script/generate_dataset.py
```

## Dashboard

```bash
streamlit run app/app.py
```

The dashboard reads the Excel files the pipeline produced. It provides:

- **Dataset picker** in the sidebar: *Woreda added*, *Database cleaned*, *Sent files extracted* or *Sent files cleaned*. A **Reload files** button clears the cache.
- **Filters** by folder and by source file.
- **KPIs**: row count, file count and folder count.
- **Explore charts** (Plotly): a bar chart that groups any text column by any numeric column with sum, mean, count, max or min, plus a pie chart of each folder's share.
- **Data table** of the filtered rows and a **Download as Excel** button.

## Tests

```bash
pip install -r requirements-dev.txt
pytest
```

The tests cover the phone number and woreda name normalisers in `master_clean.py`, using synthetic numbers only.

## Known limitations

- The scripts use fixed folder paths under `data/` and print verbose logs. There is no CLI or config file yet.
- Phone numbers in the database exports are converted to strings before the join but are not normalised. They match only if they are already in the same `09XXXXXXXX` format as the lookup.
- If no agent files reach stage 4, the dictionary step fails, because the pipeline has no empty-input handling yet.

## Tech stack

Python, pandas, openpyxl, Streamlit, Plotly, pytest.

## Roadmap

- Handle empty inputs and create the output folders automatically
- Normalise the database phone numbers before the join
- Use the cleaned, woreda-enriched dataset for ML experiments
