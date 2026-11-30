# Retail Sales Data Cleaning & Quality Assessment

## Project Overview

An end-to-end data cleaning and quality assessment project focused on transforming raw retail sales data into a structured and reliable dataset for further business analysis.

## Project Objectives

- Identify and resolve data quality issues.
- Remove duplicate transactions.
- Restore missing values using reference data and mathematical calculations.
- Standardize categorical values.
- Validate transaction calculations.
- Generate a comprehensive data quality report.

## Tools & Technologies

- Python
- Pandas
- NumPy
- Microsoft Excel
- OpenPyXL

## Dataset Overview

The original dataset contains 2,000 retail sales records and a product catalog containing 12 products.

### Identified Data Quality Issues

| Issue | Count |
|---|---:|
| Missing values | 36 |
| Exact duplicate records | 25 |
| Potential IQR outliers | 287 |
| Values with extra whitespace | 81 |
| Nonmatching product names | 70 |
| Nonmatching categories | 30 |

## Project Workflow

1. Project Setup
2. Data Loading
3. Data Quality Audit
4. Data Cleaning
5. Data Validation
6. Data Quality Reporting
7. Export Clean Dataset

## Data Cleaning Strategy

- Duplicate identification and resolution.
- Missing value recovery using the product catalog.
- Financial value reconstruction using transaction formulas.
- Data type conversion and validation.
- Product name and category standardization.
- Financial consistency checks.
- Identification of records requiring further review.

Statistical outliers are flagged rather than automatically removed. Unresolved issues are documented to maintain data integrity and transparency.

## Project Files

| File | Description |
|---|---|
| raw_data.xlsx | Original retail dataset |
| cleaned_retail_data.xlsx | Processed dataset and quality reports |
| retail_data_cleaning.py | Complete Python cleaning pipeline |
| requirements.txt | Project dependencies |
| README.md | Project documentation |

## How to Run

Install the required dependencies:

`pip install -r requirements.txt`

Run the Python script:

`python retail_data_cleaning.py`

## Business Value

This project demonstrates practical data cleaning, data quality assessment, financial validation, and preparation of retail datasets for business intelligence and analytical reporting.

## Author

**Avaz — Data Analyst**

Python | SQL | Pandas | NumPy | Data Visualization