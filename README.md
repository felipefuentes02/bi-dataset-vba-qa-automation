# Walsoft BI Data Cleaning Pipeline (Excel VBA)

Deterministic, auditable Excel VBA cleaning pipeline built for the **Walsoft Computer Institute (BI Program)** dataset. Designed as a portfolio-grade data preparation layer before downstream BI modeling (Power BI / SQL) or consulting recommendations on admissions, academic support, and ROI.

## Architecture & Repository Layout

```text
LIMPIEZA VBA/
├── .gitignore
├── README.md
├── data_raw/
│   └── bi.csv                      # Untouched source snapshot (reference only)
├── src/
│   └── mod_bi_data_cleaning.bas    # Version-controlled VBA module
└── workbook/
    └── bi_limpieza.xlsm            # Workbook with control button, raw_data, clean_data, audit_log

## Screenshots

### Before (Raw Data with Encoding & Formatting Issues)
![Before Cleaning](screenshot/dirty_data.png)

### After (Cleaned Data & Audit Log)
![After Cleaning](screenshot/clean_data.png)