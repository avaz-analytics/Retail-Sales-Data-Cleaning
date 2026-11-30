
# ==========================================================
# Role: Data Analyst
# Tools: Python, Pandas, NumPy, Excel
# ==========================================================


# ==========================================================
# 01 — PROJECT SETUP
# ==========================================================

import pandas as pd
import numpy as np
from pathlib import Path

pd.set_option('display.max_columns', None)
pd.set_option('display.width', 180)

INPUT_FILE = Path('raw_data.xlsx')
OUTPUT_FILE = Path('cleaned_retail_data.xlsx')

print("\n========== RETAIL DATA CLEANING PROJECT ==========")


# ==========================================================
# 02 — DATA LOADING
# ==========================================================

print("\n========== DATA LOADING ==========")

sales_df = pd.read_excel(INPUT_FILE, sheet_name='Sales')

products_df = pd.read_excel(
    INPUT_FILE,
    sheet_name='Product_Catalog'
)

print("\nSales Dataset:")
print(sales_df.head())

print("\nProduct Catalog:")
print(products_df.head())

print("\nSales Dataset Shape:", sales_df.shape)
print("Product Catalog Shape:", products_df.shape)

print("\nSales Dataset Information:")
sales_df.info()

print("\nProduct Catalog Information:")
products_df.info()


# ==========================================================
# 03 — DATA QUALITY AUDIT
# ==========================================================

print("\n========== DATA QUALITY AUDIT ==========")


# 3.1 — Missing Values Analysis

missing_sales = sales_df.isna().sum()
missing_products = products_df.isna().sum()

missing_percentage = (
    sales_df.isna().mean() * 100
).round(2)

missing_audit = pd.DataFrame({
    'Missing_Count': missing_sales,
    'Missing_Percentage': missing_percentage
})

print("\nMissing Values Audit:")
print(missing_audit)

print("\nProduct Catalog Missing Values:")
print(missing_products)

print("Total Missing Sales Values:", missing_sales.sum())


# 3.2 — Duplicate Records Analysis

sales_duplicates = sales_df.duplicated().sum()
products_duplicates = products_df.duplicated().sum()

print("\nExact Sales Duplicates:", sales_duplicates)
print("Exact Product Duplicates:", products_duplicates)

print("Sale ID Unique:", sales_df['Sale_ID'].is_unique)
print("Product ID Unique:", products_df['Product_ID'].is_unique)


# 3.3 — Descriptive Statistics

numeric_columns = [
    'Unit_Price_UZS',
    'Quantity',
    'Discount_Pct',
    'Total_UZS'
]

audit_numeric = sales_df[numeric_columns].apply(
    pd.to_numeric,
    errors='coerce'
)

print("\nDescriptive Statistics:")
print(audit_numeric.describe())


# 3.4 — Outlier Detection Using IQR

q1 = audit_numeric['Total_UZS'].quantile(0.25)
q3 = audit_numeric['Total_UZS'].quantile(0.75)

iqr = q3 - q1

lower_bound = q1 - 1.5 * iqr
upper_bound = q3 + 1.5 * iqr

outlier_mask = (
    (audit_numeric['Total_UZS'] < lower_bound)
    | (audit_numeric['Total_UZS'] > upper_bound)
)

original_outliers = sales_df.loc[outlier_mask].copy()

print("\nIQR:", iqr)
print("Lower Bound:", lower_bound)
print("Upper Bound:", upper_bound)
print("Potential Outliers:", len(original_outliers))


# 3.5 — Categorical Values Audit

categorical_columns = [
    'Product_Name',
    'Category',
    'City',
    'Payment_Method'
]

for column in categorical_columns:
    print(f"\nUnique Values: {column}")
    print(sales_df[column].value_counts(dropna=False))


# 3.6 — Whitespace Detection

whitespace_count = 0

for column in categorical_columns:

    values = sales_df[column].dropna().astype(str)

    whitespace_count += (
        values != values.str.strip()
    ).sum()

print("\nValues with Extra Whitespace:", whitespace_count)


# 3.7 — Product Catalog Consistency

invalid_product_names = (
    sales_df['Product_Name'].notna()
    & ~sales_df['Product_Name'].isin(
        products_df['Product_Name']
    )
)

invalid_categories = (
    sales_df['Category'].notna()
    & ~sales_df['Category'].isin(
        products_df['Category']
    )
)

print(
    "Nonmatching Product Names:",
    invalid_product_names.sum()
)

print(
    "Nonmatching Categories:",
    invalid_categories.sum()
)


# ==========================================================
# 04 — DATA CLEANING
# ==========================================================

print("\n========== DATA CLEANING ==========")


# 4.1 — Create Working Copies

clean_sales = sales_df.copy()
clean_products = products_df.copy()

assert clean_sales.shape == sales_df.shape
assert clean_products.shape == products_df.shape

print("\nWorking Copies Created")


# 4.2 — Remove Exact Duplicates

rows_before = len(clean_sales)

clean_sales = clean_sales.drop_duplicates().copy()
clean_products = clean_products.drop_duplicates().copy()

exact_duplicates_removed = rows_before - len(clean_sales)

print("\nExact Duplicates Removed:", exact_duplicates_removed)

print(
    "Remaining Exact Duplicates:",
    clean_sales.duplicated().sum()
)


# 4.3 — Duplicate ID Investigation

print("\n========== DUPLICATE ID INVESTIGATION ==========")

duplicate_id_mask = clean_sales['Sale_ID'].duplicated(
    keep=False
)

conflicting_sales = clean_sales.loc[
    duplicate_id_mask
].sort_values('Sale_ID').copy()

print("Conflicting Records:", len(conflicting_sales))

print(
    "Conflicting Sale IDs:",
    conflicting_sales['Sale_ID'].nunique()
)

print(conflicting_sales.to_string(index=True))


# 4.3.1 — Resolve Duplicate Sale IDs

print("\n========== DUPLICATE ID RESOLUTION ==========")

# Verify that duplicate records differ only in payment method.
# Do not automatically remove other types of conflicts.

comparison_columns = [
    column for column in clean_sales.columns
    if column not in ['Sale_ID', 'Payment_Method']
]

unresolved_duplicate_ids = []

rows_before = len(clean_sales)

for sale_id, group in conflicting_sales.groupby('Sale_ID'):

    if len(group[comparison_columns].drop_duplicates()) != 1:
        unresolved_duplicate_ids.append(sale_id)
        continue

    known_payments = (
        group['Payment_Method']
        .dropna()
        .unique()
    )

    if len(known_payments) == 1:
        resolved_payment = known_payments[0]
    else:
        resolved_payment = 'Unknown'

    clean_sales.loc[
        clean_sales['Sale_ID'] == sale_id,
        'Payment_Method'
    ] = resolved_payment

    # Preserve one transaction record
    clean_sales = clean_sales.drop(
        index=group.index[1:]
    )

duplicate_ids_removed = rows_before - len(clean_sales)

print("Removed Records:", duplicate_ids_removed)

print(
    "Remaining Duplicate IDs:",
    clean_sales['Sale_ID'].duplicated().sum()
)

print("Unresolved Duplicate IDs:", unresolved_duplicate_ids)

print("Final Sales Records:", len(clean_sales))


# ==========================================================
# 4.4 — MISSING VALUES TREATMENT
# ==========================================================

print("\n========== MISSING VALUES TREATMENT ==========")

missing_before = clean_sales.isna().sum()

print("\nMissing Values Before:")
print(missing_before)


# 4.4.1 — Validate Product Catalog

assert clean_products['Product_ID'].notna().all()
assert clean_products['Product_ID'].is_unique

# Normalize product names for reliable matching

catalog_name_keys = (
    clean_products['Product_Name']
    .astype('string')
    .str.strip()
    .str.casefold()
)

assert catalog_name_keys.notna().all()
assert catalog_name_keys.is_unique


# 4.4.2 — Restore Missing Product IDs

product_id_mapping = pd.Series(
    clean_products['Product_ID'].values,
    index=catalog_name_keys
)

sales_name_keys = (
    clean_sales['Product_Name']
    .astype('string')
    .str.strip()
    .str.casefold()
)

clean_sales['Product_ID'] = clean_sales[
    'Product_ID'
].fillna(
    sales_name_keys.map(product_id_mapping)
)


# 4.4.3 — Restore Missing Product Names

product_name_mapping = clean_products.set_index(
    'Product_ID'
)['Product_Name']

clean_sales['Product_Name'] = clean_sales[
    'Product_Name'
].fillna(
    clean_sales['Product_ID'].map(product_name_mapping)
)


# 4.4.4 — Restore Missing Categories

category_mapping = clean_products.set_index(
    'Product_ID'
)['Category']

clean_sales['Category'] = clean_sales[
    'Category'
].fillna(
    clean_sales['Product_ID'].map(category_mapping)
)


# 4.4.5 — Handle Missing Cities

clean_sales['City'] = clean_sales[
    'City'
].fillna('Unknown')


# 4.4.6 — Prepare Numeric Values

numeric_sales = clean_sales[numeric_columns].apply(
    pd.to_numeric,
    errors='coerce'
)

# Preserve inferred financial values for further review

financial_inferences = []


# 4.4.7 — Restore Missing Unit Prices

denominator = (
    numeric_sales['Quantity']
    * (1 - numeric_sales['Discount_Pct'] / 100)
)

calculated_price = (
    numeric_sales['Total_UZS']
    / denominator.where(denominator > 0)
)

valid_price = (
    (calculated_price > 0)
    & np.isfinite(calculated_price)
    & (numeric_sales['Quantity'] > 0)
    & numeric_sales['Discount_Pct'].between(0, 100)
)

restore_mask = (
    clean_sales['Unit_Price_UZS'].isna()
    & valid_price
)

for idx in clean_sales.index[restore_mask]:
    financial_inferences.append({
        'Sale_ID': clean_sales.at[idx, 'Sale_ID'],
        'Column': 'Unit_Price_UZS',
        'Inferred_Value': round(calculated_price.at[idx], 2)
    })

clean_sales.loc[
    restore_mask, 'Unit_Price_UZS'
] = calculated_price.loc[restore_mask].round(2)


# 4.4.8 — Restore Missing Quantities

numeric_sales = clean_sales[numeric_columns].apply(
    pd.to_numeric,
    errors='coerce'
)

denominator = (
    numeric_sales['Unit_Price_UZS']
    * (1 - numeric_sales['Discount_Pct'] / 100)
)

calculated_quantity = (
    numeric_sales['Total_UZS']
    / denominator.where(denominator > 0)
)

valid_quantity = (
    (calculated_quantity > 0)
    & np.isfinite(calculated_quantity)
    & numeric_sales['Discount_Pct'].between(0, 100)
    & (numeric_sales['Unit_Price_UZS'] > 0)
    & (
        (calculated_quantity - calculated_quantity.round())
        .abs() < 0.000001
    )
)

restore_mask = (
    clean_sales['Quantity'].isna()
    & valid_quantity
)

for idx in clean_sales.index[restore_mask]:
    financial_inferences.append({
        'Sale_ID': clean_sales.at[idx, 'Sale_ID'],
        'Column': 'Quantity',
        'Inferred_Value': calculated_quantity.at[idx].round()
    })

clean_sales.loc[
    restore_mask, 'Quantity'
] = calculated_quantity.loc[restore_mask].round()


# 4.4.9 — Restore Missing Discounts

numeric_sales = clean_sales[numeric_columns].apply(
    pd.to_numeric,
    errors='coerce'
)

gross_total = (
    numeric_sales['Unit_Price_UZS']
    * numeric_sales['Quantity']
)

calculated_discount = (
    1 - numeric_sales['Total_UZS']
    / gross_total.where(gross_total > 0)
) * 100

calculated_discount = calculated_discount.round(2)

restore_mask = (
    clean_sales['Discount_Pct'].isna()
    & calculated_discount.between(0, 100)
    & (numeric_sales['Quantity'] > 0)
    & (numeric_sales['Unit_Price_UZS'] > 0)
)

for idx in clean_sales.index[restore_mask]:
    financial_inferences.append({
        'Sale_ID': clean_sales.at[idx, 'Sale_ID'],
        'Column': 'Discount_Pct',
        'Inferred_Value': calculated_discount.at[idx]
    })

clean_sales.loc[
    restore_mask, 'Discount_Pct'
] = calculated_discount.loc[restore_mask]


# 4.4.10 — Restore Missing Transaction Totals

numeric_sales = clean_sales[numeric_columns].apply(
    pd.to_numeric,
    errors='coerce'
)

calculated_total = (
    numeric_sales['Unit_Price_UZS']
    * numeric_sales['Quantity']
    * (1 - numeric_sales['Discount_Pct'] / 100)
)

valid_total = (
    (numeric_sales['Unit_Price_UZS'] > 0)
    & (numeric_sales['Quantity'] > 0)
    & numeric_sales['Discount_Pct'].between(0, 100)
    & np.isfinite(calculated_total)
)

restore_mask = (
    clean_sales['Total_UZS'].isna()
    & valid_total
)

for idx in clean_sales.index[restore_mask]:
    financial_inferences.append({
        'Sale_ID': clean_sales.at[idx, 'Sale_ID'],
        'Column': 'Total_UZS',
        'Inferred_Value': round(calculated_total.at[idx], 2)
    })

clean_sales.loc[
    restore_mask, 'Total_UZS'
] = calculated_total.loc[restore_mask].round(2)


# 4.4.11 — Handle Missing Payment Methods

clean_sales['Payment_Method'] = clean_sales[
    'Payment_Method'
].fillna('Unknown')


# 4.4.12 — Missing Values Report

missing_after = clean_sales.isna().sum()

missing_values_report = pd.DataFrame({
    'Missing_Before': missing_before,
    'Missing_After': missing_after,
    'Resolved': missing_before - missing_after
})

print("\nMissing Values Report:")
print(missing_values_report)

print("Total Missing Before:", missing_before.sum())
print("Total Missing After:", missing_after.sum())

if missing_before.sum() > 0:

    resolution_rate = (
        (missing_before.sum() - missing_after.sum())
        / missing_before.sum()
    ) * 100

    print(f"Resolution Rate: {resolution_rate:.2f}%")


# ==========================================================
# 4.5 — DATA TYPE CONVERSION
# ==========================================================

print("\n========== DATA TYPE CONVERSION ==========")


# 4.5.1 — Convert Sale Dates

original_dates = clean_sales['Sale_Date'].copy()

clean_sales['Sale_Date'] = pd.to_datetime(
    clean_sales['Sale_Date'],
    format='%Y-%m-%d',
    errors='coerce'
)

invalid_date_mask = (
    original_dates.notna()
    & clean_sales['Sale_Date'].isna()
)

invalid_dates = clean_sales.loc[
    invalid_date_mask
].copy()

invalid_dates['Original_Date'] = original_dates.loc[
    invalid_date_mask
]

print("Invalid Dates:", len(invalid_dates))


# 4.5.2 — Convert Numeric Columns

numeric_conversion_errors = []

for column in numeric_columns:

    original_values = clean_sales[column].copy()

    converted_values = pd.to_numeric(
        original_values,
        errors='coerce'
    )

    converted_values = converted_values.replace(
        [np.inf, -np.inf],
        np.nan
    )

    conversion_error_mask = (
        original_values.notna()
        & converted_values.isna()
    )

    for idx in clean_sales.index[conversion_error_mask]:

        numeric_conversion_errors.append({
            'Sale_ID': clean_sales.at[idx, 'Sale_ID'],
            'Column': column,
            'Original_Value': original_values.at[idx]
        })

    clean_sales[column] = converted_values


# 4.5.3 — Validate Quantity Before Integer Conversion

invalid_quantity_mask = (
    clean_sales['Quantity'].notna()
    & (
        (clean_sales['Quantity'] <= 0)
        | (
            clean_sales['Quantity']
            != clean_sales['Quantity'].round()
        )
    )
)

invalid_quantities = clean_sales.loc[
    invalid_quantity_mask
].copy()

clean_sales.loc[
    invalid_quantity_mask, 'Quantity'
] = np.nan

clean_sales['Quantity'] = clean_sales[
    'Quantity'
].astype('Int64')


# 4.5.4 — Convert Text Columns

text_columns = [
    'Sale_ID',
    'Product_ID',
    'Product_Name',
    'Category',
    'City',
    'Payment_Method'
]

for column in text_columns:

    clean_sales[column] = clean_sales[
        column
    ].astype('string')

print("\nUpdated Data Types:")
print(clean_sales.dtypes)


# ==========================================================
# 4.6 — DATA STANDARDIZATION
# ==========================================================

print("\n========== DATA STANDARDIZATION ==========")


# 4.6.1 — Remove Extra Whitespace

for column in text_columns:

    clean_sales[column] = clean_sales[
        column
    ].str.strip()

for column in ['Product_ID', 'Product_Name', 'Category']:

    clean_products[column] = (
        clean_products[column]
        .astype('string')
        .str.strip()
    )


# 4.6.2 — Standardize Identifiers

clean_sales['Sale_ID'] = clean_sales[
    'Sale_ID'
].str.upper()

clean_sales['Product_ID'] = clean_sales[
    'Product_ID'
].str.upper()

clean_products['Product_ID'] = clean_products[
    'Product_ID'
].str.upper()

assert clean_products['Product_ID'].is_unique


# 4.6.3 — Standardize City Names

clean_sales['City'] = clean_sales[
    'City'
].str.title()

city_mapping = {
    'Toshkent': 'Tashkent',
    'Samarqand': 'Samarkand',
    'Buxoro': 'Bukhara',
    'Andijon': 'Andijan',
    'Namangan': 'Namangan'
}

clean_sales['City'] = clean_sales[
    'City'
].replace(city_mapping)


# 4.6.4 — Standardize Payment Methods

clean_sales['Payment_Method'] = clean_sales[
    'Payment_Method'
].str.title()

valid_payment_methods = [
    'Cash',
    'Card',
    'Online',
    'Unknown'
]

invalid_payment_mask = (
    clean_sales['Payment_Method'].notna()
    & ~clean_sales['Payment_Method'].isin(
        valid_payment_methods
    )
)

invalid_payments = clean_sales.loc[
    invalid_payment_mask
].copy()

clean_sales.loc[
    invalid_payment_mask,
    'Payment_Method'
] = 'Unknown'


# 4.6.5 — Recover Product IDs After Standardization

# Known spelling corrections identified during the audit

product_name_corrections = {
    'smartphon': 'smartphone',
    'lapto': 'laptop',
    'backpac': 'backpack',
    't-shir': 't-shirt'
}

normalized_catalog_names = (
    clean_products['Product_Name']
    .str.casefold()
)

assert normalized_catalog_names.is_unique

normalized_product_mapping = pd.Series(
    clean_products['Product_ID'].values,
    index=normalized_catalog_names
)

normalized_sales_names = (
    clean_sales['Product_Name']
    .str.casefold()
    .replace(product_name_corrections)
)

clean_sales['Product_ID'] = clean_sales[
    'Product_ID'
].fillna(
    normalized_sales_names.map(normalized_product_mapping)
)


# 4.6.6 — Standardize Product Names Using Catalog

product_name_mapping = clean_products.set_index(
    'Product_ID'
)['Product_Name']

expected_names = clean_sales[
    'Product_ID'
].map(product_name_mapping)

name_correction_mask = (
    expected_names.notna()
    & clean_sales['Product_Name']
    .fillna('')
    .ne(expected_names.fillna(''))
)

product_name_corrections_count = name_correction_mask.sum()

product_name_changes = clean_sales.loc[
    name_correction_mask,
    ['Sale_ID', 'Product_ID', 'Product_Name']
].copy()

product_name_changes['Corrected_Name'] = expected_names.loc[
    name_correction_mask
]

clean_sales.loc[
    expected_names.notna(), 'Product_Name'
] = expected_names.loc[expected_names.notna()]


# 4.6.7 — Standardize Categories Using Catalog

category_mapping = clean_products.set_index(
    'Product_ID'
)['Category']

expected_categories = clean_sales[
    'Product_ID'
].map(category_mapping)

category_correction_mask = (
    expected_categories.notna()
    & clean_sales['Category']
    .fillna('')
    .ne(expected_categories.fillna(''))
)

category_corrections_count = category_correction_mask.sum()

category_changes = clean_sales.loc[
    category_correction_mask,
    ['Sale_ID', 'Product_ID', 'Category']
].copy()

category_changes['Corrected_Category'] = (
    expected_categories.loc[category_correction_mask]
)

clean_sales.loc[
    expected_categories.notna(), 'Category'
] = expected_categories.loc[
    expected_categories.notna()
]

print(
    "Corrected Product Names:",
    product_name_corrections_count
)

print(
    "Corrected Categories:",
    category_corrections_count
)

print("\nStandardized Categorical Values:")

for column in categorical_columns:

    print(f"\n{column}:")
    print(clean_sales[column].value_counts(dropna=False))


# ==========================================================
# 05 — DATA VALIDATION
# ==========================================================

print("\n========== DATA VALIDATION ==========")


# 5.1 — Validate Missing Values

final_missing = clean_sales.isna().sum()

print("\nRemaining Missing Values:")
print(final_missing)

print("Total Remaining Missing Values:", final_missing.sum())


# 5.2 — Validate Duplicate Records

final_exact_duplicates = clean_sales.duplicated().sum()

final_duplicate_ids = clean_sales[
    'Sale_ID'
].duplicated().sum()

print("\nRemaining Exact Duplicates:", final_exact_duplicates)
print("Remaining Duplicate Sale IDs:", final_duplicate_ids)


# 5.3 — Validate Product Identifiers

invalid_product_id_mask = (
    clean_sales['Product_ID'].isna()
    | ~clean_sales['Product_ID'].isin(
        clean_products['Product_ID']
    )
)

invalid_product_ids = clean_sales.loc[
    invalid_product_id_mask
].copy()

print("Invalid Product IDs:", len(invalid_product_ids))


# 5.4 — Validate Numeric Ranges

invalid_price_mask = (
    clean_sales['Unit_Price_UZS'].isna()
    | (clean_sales['Unit_Price_UZS'] <= 0)
)

invalid_quantity_mask = (
    clean_sales['Quantity'].isna()
    | (clean_sales['Quantity'] <= 0)
)

invalid_discount_mask = (
    clean_sales['Discount_Pct'].isna()
    | ~clean_sales['Discount_Pct'].between(0, 100)
)

invalid_total_mask = (
    clean_sales['Total_UZS'].isna()
    | (clean_sales['Total_UZS'] < 0)
)

print("\nInvalid or Missing Prices:", invalid_price_mask.sum())
print("Invalid or Missing Quantities:", invalid_quantity_mask.sum())
print("Invalid or Missing Discounts:", invalid_discount_mask.sum())
print("Invalid or Missing Totals:", invalid_total_mask.sum())


# 5.5 — Validate Transaction Calculations

expected_total = (
    clean_sales['Unit_Price_UZS']
    * clean_sales['Quantity']
    * (1 - clean_sales['Discount_Pct'] / 100)
).round(2)

financial_difference = (
    clean_sales['Total_UZS'] - expected_total
).abs()

financial_mismatch_mask = (
    financial_difference > 1
).fillna(False)

financial_mismatches = clean_sales.loc[
    financial_mismatch_mask
].copy()

financial_mismatches['Expected_Total_UZS'] = (
    expected_total.loc[financial_mismatch_mask]
)

financial_mismatches['Difference_UZS'] = (
    financial_difference.loc[financial_mismatch_mask]
)

print("\nFinancial Mismatches:", len(financial_mismatches))


# 5.6 — Compare Transaction Prices with Catalog

catalog_price_mapping = clean_products.set_index(
    'Product_ID'
)['List_Price_UZS']

catalog_prices = pd.to_numeric(
    clean_sales['Product_ID'].map(catalog_price_mapping),
    errors='coerce'
)

price_ratio = (
    clean_sales['Unit_Price_UZS']
    / catalog_prices.where(catalog_prices > 0)
)

# Flag large price deviations for review.
# Catalog prices may differ from actual transaction prices.

price_anomaly_mask = (
    (price_ratio > 2)
    | (price_ratio < 0.5)
).fillna(False)

price_anomalies = clean_sales.loc[
    price_anomaly_mask
].copy()

price_anomalies['Catalog_Price_UZS'] = (
    catalog_prices.loc[price_anomaly_mask]
)

price_anomalies['Price_Ratio'] = (
    price_ratio.loc[price_anomaly_mask]
)

print("Potential Price Anomalies:", len(price_anomalies))


# 5.7 — Final Outlier Detection

q1_final = clean_sales['Total_UZS'].quantile(0.25)
q3_final = clean_sales['Total_UZS'].quantile(0.75)

iqr_final = q3_final - q1_final

lower_final = q1_final - 1.5 * iqr_final
upper_final = q3_final + 1.5 * iqr_final

final_outlier_mask = (
    (clean_sales['Total_UZS'] < lower_final)
    | (clean_sales['Total_UZS'] > upper_final)
)

final_outliers = clean_sales.loc[
    final_outlier_mask
].copy()

print("Potential Outliers After Cleaning:", len(final_outliers))

# Statistical outliers are not automatically deleted.


# 5.8 — Identify Records Requiring Review

inference_report = pd.DataFrame(
    financial_inferences,
    columns=['Sale_ID', 'Column', 'Inferred_Value']
)

inferred_financial_mask = clean_sales['Sale_ID'].isin(
    inference_report['Sale_ID']
)

unknown_category_mask = (
    clean_sales['City'].eq('Unknown')
    | clean_sales['Payment_Method'].eq('Unknown')
).fillna(False)

review_flags = pd.DataFrame({
    'Missing_Values': clean_sales.isna().any(axis=1),
    'Duplicate_ID': clean_sales['Sale_ID'].duplicated(keep=False),
    'Invalid_Product_ID': invalid_product_id_mask,
    'Invalid_Price': invalid_price_mask,
    'Invalid_Quantity': invalid_quantity_mask,
    'Invalid_Discount': invalid_discount_mask,
    'Invalid_Total': invalid_total_mask,
    'Financial_Mismatch': financial_mismatch_mask,
    'Price_Anomaly': price_anomaly_mask,
    'Inferred_Financial_Value': inferred_financial_mask,
    'Unknown_Category_Value': unknown_category_mask
}).fillna(False)

review_mask = review_flags.any(axis=1)

review_required = clean_sales.loc[review_mask].copy()

review_required['Review_Reason'] = review_flags.loc[
    review_mask
].apply(
    lambda row: ', '.join(row.index[row]),
    axis=1
)

print("\nRecords Requiring Review:", len(review_required))


# 5.9 — Final Validation Summary

validation_results = {
    'No Missing Values': final_missing.sum() == 0,
    'No Exact Duplicates': final_exact_duplicates == 0,
    'Unique Sale IDs': final_duplicate_ids == 0,
    'Valid Product IDs': len(invalid_product_ids) == 0,
    'Valid Dates': clean_sales['Sale_Date'].notna().all(),
    'Valid Prices': invalid_price_mask.sum() == 0,
    'Valid Quantities': invalid_quantity_mask.sum() == 0,
    'Valid Discounts': invalid_discount_mask.sum() == 0,
    'Valid Totals': invalid_total_mask.sum() == 0,
    'Consistent Financial Totals': len(financial_mismatches) == 0,
    'No Unresolved Review Flags': len(review_required) == 0
}

print("\n========== VALIDATION RESULTS ==========")

for check, result in validation_results.items():

    status = 'PASSED' if result else 'REVIEW REQUIRED'

    print(f"{check}: {status}")

overall_status = (
    'PASSED'
    if all(validation_results.values())
    else 'REVIEW REQUIRED'
)

print("\nOverall Validation:", overall_status)


# ==========================================================
# 06 — DATA QUALITY REPORT
# ==========================================================

print("\n========== DATA QUALITY REPORT ==========")


# 6.1 — Calculate Data Completeness

original_completeness = (
    1 - sales_df.isna().sum().sum() / sales_df.size
) * 100

final_completeness = (
    1 - clean_sales.isna().sum().sum() / clean_sales.size
) * 100


# 6.2 — Compare Before and After Cleaning

quality_report = pd.DataFrame({

    'Metric': [
        'Sales Records',
        'Missing Values',
        'Exact Duplicates',
        'Duplicate Sale IDs (Extra Rows)',
        'Potential IQR Outliers',
        'Data Completeness (%)'
    ],

    'Before': [
        len(sales_df),
        sales_df.isna().sum().sum(),
        sales_df.duplicated().sum(),
        sales_df['Sale_ID'].duplicated().sum(),
        len(original_outliers),
        round(original_completeness, 2)
    ],

    'After': [
        len(clean_sales),
        final_missing.sum(),
        final_exact_duplicates,
        final_duplicate_ids,
        len(final_outliers),
        round(final_completeness, 2)
    ]
})

print(quality_report.to_string(index=False))


# 6.3 — Column-Level Missing Values Report

final_missing_report = pd.DataFrame({
    'Original_Missing': sales_df.isna().sum(),
    'Final_Missing': clean_sales.isna().sum()
})

final_missing_report['Net_Reduction'] = (
    final_missing_report['Original_Missing']
    - final_missing_report['Final_Missing']
)

print("\nColumn-Level Missing Values:")
print(final_missing_report)


# 6.4 — Cleaning Summary

cleaning_summary = pd.DataFrame({

    'Metric': [
        'Original Sales Records',
        'Final Sales Records',
        'Exact Duplicates Removed',
        'Duplicate ID Records Removed',
        'Product Names Corrected',
        'Categories Corrected',
        'Invalid Dates Detected',
        'Financial Values Inferred',
        'Financial Mismatches',
        'Potential Price Anomalies',
        'Records Requiring Review',
        'Overall Validation'
    ],

    'Result': [
        len(sales_df),
        len(clean_sales),
        exact_duplicates_removed,
        duplicate_ids_removed,
        product_name_corrections_count,
        category_corrections_count,
        len(invalid_dates),
        len(inference_report),
        len(financial_mismatches),
        len(price_anomalies),
        len(review_required),
        overall_status
    ]
})

print("\nCleaning Summary:")
print(cleaning_summary.to_string(index=False))


# 6.5 — Create Validation Report

validation_report = pd.DataFrame({
    'Validation_Check': list(validation_results.keys()),
    'Status': [
        'PASSED' if result else 'REVIEW REQUIRED'
        for result in validation_results.values()
    ]
})


# ==========================================================
# 07 — EXPORT CLEAN DATASET
# ==========================================================

print("\n========== EXPORT CLEAN DATASET ==========")

clean_sales = clean_sales.reset_index(drop=True)
clean_products = clean_products.reset_index(drop=True)

# Export cleaned data and audit reports to Excel

with pd.ExcelWriter(
    OUTPUT_FILE,
    engine='openpyxl'
) as writer:

    clean_sales.to_excel(
        writer,
        sheet_name='Clean_Sales',
        index=False
    )

    clean_products.to_excel(
        writer,
        sheet_name='Product_Catalog',
        index=False
    )

    quality_report.to_excel(
        writer,
        sheet_name='Quality_Report',
        index=False
    )

    cleaning_summary.to_excel(
        writer,
        sheet_name='Cleaning_Summary',
        index=False
    )

    final_missing_report.to_excel(
        writer,
        sheet_name='Missing_Values_Report'
    )

    validation_report.to_excel(
        writer,
        sheet_name='Validation_Report',
        index=False
    )

    conflicting_sales.to_excel(
        writer,
        sheet_name='Duplicate_ID_Audit',
        index=True
    )

    invalid_dates.to_excel(
        writer,
        sheet_name='Invalid_Dates',
        index=True
    )

    financial_mismatches.to_excel(
        writer,
        sheet_name='Financial_Mismatches',
        index=True
    )

    price_anomalies.to_excel(
        writer,
        sheet_name='Price_Anomalies',
        index=True
    )

    final_outliers.to_excel(
        writer,
        sheet_name='Potential_Outliers',
        index=True
    )

    inference_report.to_excel(
        writer,
        sheet_name='Financial_Inferences',
        index=False
    )

    review_required.to_excel(
        writer,
        sheet_name='Review_Required',
        index=True
    )

    product_name_changes.to_excel(
        writer,
        sheet_name='Product_Name_Changes',
        index=True
    )

    category_changes.to_excel(
        writer,
        sheet_name='Category_Changes',
        index=True
    )

    invalid_quantities.to_excel(
        writer,
        sheet_name='Invalid_Quantities',
        index=True
    )

    invalid_payments.to_excel(
        writer,
        sheet_name='Invalid_Payments',
        index=True
    )

    pd.DataFrame(
        numeric_conversion_errors,
        columns=['Sale_ID', 'Column', 'Original_Value']
    ).to_excel(
        writer,
        sheet_name='Conversion_Errors',
        index=False
    )

    # Apply basic Excel formatting

    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    for worksheet in writer.book.worksheets:

        worksheet.freeze_panes = 'A2'
        worksheet.auto_filter.ref = worksheet.dimensions

        for cell in worksheet[1]:

            cell.font = Font(
                bold=True,
                color='FFFFFF'
            )

            cell.fill = PatternFill(
                fill_type='solid',
                fgColor='17365D'
            )

            cell.alignment = Alignment(
                horizontal='center'
            )

        for column in worksheet.columns:

            max_length = max(
                len(str(cell.value))
                if cell.value is not None else 0
                for cell in column
            )

            column_letter = get_column_letter(
                column[0].column
            )

            worksheet.column_dimensions[
                column_letter
            ].width = min(max_length + 3, 65)


print("\nExport Completed Successfully")
print("Output File:", OUTPUT_FILE.resolve())

print("\n========== FINAL PROJECT SUMMARY ==========")

print("Original Records:", len(sales_df))
print("Final Records:", len(clean_sales))
print("Remaining Missing Values:", final_missing.sum())
print("Remaining Duplicate IDs:", final_duplicate_ids)
print(f"Data Completeness: {final_completeness:.2f}%")
print("Records Requiring Review:", len(review_required))
print("Overall Validation:", overall_status)

print("\n========== PROJECT EXECUTION COMPLETED ==========")
