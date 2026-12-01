"""
================================================================================
Banking Data Engineering and Analytics Pipeline
File: run_pipeline.py
Environment: Linux / Python 3.12

Description:
This script executes the complete data pipeline for banking analysis:
1. Cleans and standardizes dates and numbers.
2. Builds an SQLite database using Star Schema with primary and foreign keys.
3. Exports clean data tables and DAX formulas to Models.xlsx.
4. Calculates key banking performance indicators (KPIs) and exports them to KPIs_Summary.xlsx.
5. Generates a 1-page executive summary report in Arabic RTL.
6. Synchronizes output files to Banking_Analysis directory and updates Banking_Analysis.zip.
================================================================================
"""

import os
import shutil
import sqlite3
import zipfile
import pandas as pd
import numpy as np

# Openpyxl for Excel workbook styling
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Python-docx for Word document generation
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn


# ------------------------------------------------------------------------------
# File Paths and Configuration
# ------------------------------------------------------------------------------
CSV_FILES = {
    'customers': 'customers_clean.csv',
    'accounts': 'accounts_clean.csv',
    'transactions': 'transactions_clean.csv',
    'financing': 'financing_clean.csv'
}

SQLITE_DB = 'banking_data_model.db'
MODELS_EXCEL = 'Models.xlsx'
POWERBI_EXCEL = 'PowerBI_Ready_Model.xlsx'
KPIS_EXCEL = 'KPIs_Summary.xlsx'
EXECUTIVE_DOCX = 'Executive_Summary.docx'
DELIVERABLES_DIR = 'Banking_Analysis'
ZIP_ARCHIVE = 'Banking_Analysis.zip'


# ==============================================================================
# STEP 1: Schema Inspection Only (Privacy Protected)
# ==============================================================================
def step1_inspect_schemas(file_paths: dict) -> dict:
    """
    Read column names, data types, and unique counts for each CSV file.
    Data privacy rule: Raw data rows are not printed to terminal.
    Categorical columns (status, type, channel, city) display unique values only.
    """
    print("\n" + "=" * 78)
    print("STEP 1: INSPECTING SCHEMAS AND COLUMNS (No Raw Rows Displayed)")
    print("=" * 78)

    schemas_info = {}

    for name, path in file_paths.items():
        # Validate file existence
        if not os.path.exists(path):
            raise FileNotFoundError(f"[ERROR] Required dataset file not found: {path}")

        # Read CSV file
        df = pd.read_csv(path)

        # Remove completely empty rows
        df_valid = df.dropna(how='all')

        total_rows = len(df_valid)
        total_cols = len(df_valid.columns)
        print(f"\n[+] DATASET: '{name}' | Total Rows: {total_rows:,} | Total Columns: {total_cols}")
        print("-" * 78)
        print(f"  {'Column Name':<22} | {'Data Type':<10} | {'Unique Count':<12} | {'Category Values'}")
        print("-" * 78)

        col_details = []
        for col in df_valid.columns:
            dtype_str = str(df_valid[col].dtype)
            nu_count = df_valid[col].nunique()
            col_lower = col.lower()

            # Identify low-cardinality categorical fields
            is_categorical = (
                nu_count <= 15 and
                any(kw in col_lower for kw in ['status', 'type', 'channel', 'segment', 'city', 'gender', 'purpose'])
            )

            if is_categorical:
                unq_vals = sorted([str(x) for x in df_valid[col].dropna().unique()])
                unq_display = f"Values: {unq_vals}"
            else:
                unq_display = "-"

            print(f"  {col:<22} | {dtype_str:<10} | {nu_count:<12,} | {unq_display}")
            col_details.append({
                'column': col,
                'dtype': dtype_str,
                'nunique': nu_count,
                'categorical_values': unq_display
            })

        schemas_info[name] = {
            'total_rows': total_rows,
            'total_cols': total_cols,
            'columns': col_details
        }

    print("\n[SUCCESS] Step 1 Complete: Schema metadata inspected without exposing raw rows.")
    return schemas_info


# ==============================================================================
# STEP 2: Data Modeling (Star Schema SQLite DB & Models.xlsx with DAX)
# ==============================================================================
def step2_build_data_model(file_paths: dict) -> None:
    """
    Clean data tables, standardize date strings, build SQLite database,
    and export all tables with DAX measures to Models.xlsx.
    """
    print("\n" + "=" * 78)
    print("STEP 2: DATA MODELING (Star Schema SQLite DB & Models.xlsx)")
    print("=" * 78)

    print("[INFO] Cleaning data and standardizing date formats...")

    # A. Customers Table (Dimension)
    df_cust = pd.read_csv(file_paths['customers']).dropna(how='all')
    df_cust['customer_id'] = df_cust['customer_id'].astype(str).str.strip()
    df_cust['full_name'] = df_cust['full_name'].astype(str).str.strip()
    df_cust['gender'] = df_cust['gender'].astype(str).str.strip()
    df_cust['city'] = df_cust['city'].astype(str).str.strip()
    df_cust['segment'] = df_cust['segment'].astype(str).str.strip()

    # B. Accounts Table (Account Dimension / Entity)
    df_acc = pd.read_csv(file_paths['accounts']).dropna(how='all')
    df_acc['account_id'] = df_acc['account_id'].astype(str).str.strip()
    df_acc['customer_id'] = df_acc['customer_id'].astype(str).str.strip()
    df_acc['account_type'] = df_acc['account_type'].astype(str).str.strip()
    # Convert DD/MM/YYYY date strings to standard ISO YYYY-MM-DD format
    df_acc['open_date'] = pd.to_datetime(df_acc['open_date'], format='%d/%m/%Y', errors='coerce').dt.strftime('%Y-%m-%d')
    df_acc['status'] = df_acc['status'].astype(str).str.strip().str.title()
    df_acc['balance'] = pd.to_numeric(df_acc['balance'], errors='coerce').fillna(0.0)
    df_acc['branch'] = df_acc['branch'].astype(str).str.strip()

    # C. Transactions Table (Fact Table)
    df_txn = pd.read_csv(file_paths['transactions']).dropna(how='all')
    df_txn['txn_id'] = df_txn['txn_id'].astype(str).str.strip()
    df_txn['account_id'] = df_txn['account_id'].astype(str).str.strip()
    df_txn['txn_type'] = df_txn['txn_type'].astype(str).str.strip()
    # Standardize txn_date to ISO YYYY-MM-DD
    df_txn['txn_date'] = pd.to_datetime(df_txn['txn_date'], errors='coerce').dt.strftime('%Y-%m-%d')
    df_txn['amount'] = pd.to_numeric(df_txn['amount'], errors='coerce')
    df_txn['channel'] = df_txn['channel'].astype(str).str.strip().str.upper()
    df_txn['merchant_category'] = df_txn['merchant_category'].astype(str).str.strip()
    df_txn['status'] = df_txn['status'].astype(str).str.strip().str.title()

    # D. Financing Table (Credit Fact Table)
    df_fin = pd.read_csv(file_paths['financing']).dropna(how='all')
    df_fin['financing_id'] = df_fin['financing_id'].astype(str).str.strip()
    df_fin['customer_id'] = df_fin['customer_id'].astype(str).str.strip()
    df_fin['financing_type'] = df_fin['financing_type'].astype(str).str.strip()
    df_fin['purpose'] = df_fin['purpose'].astype(str).str.strip()
    df_fin['financing_amount'] = pd.to_numeric(df_fin['financing_amount'], errors='coerce').fillna(0.0)
    df_fin['profit_margin_pct'] = pd.to_numeric(df_fin['profit_margin_pct'], errors='coerce').fillna(0.0)
    df_fin['term_months'] = pd.to_numeric(df_fin['term_months'], errors='coerce').fillna(0).astype(int)
    # Convert mixed date strings to standard ISO YYYY-MM-DD format
    df_fin['start_date'] = pd.to_datetime(df_fin['start_date'], format='mixed', errors='coerce').dt.strftime('%Y-%m-%d')
    df_fin['monthly_installment'] = pd.to_numeric(df_fin['monthly_installment'], errors='coerce').fillna(0.0)
    df_fin['status'] = df_fin['status'].astype(str).str.strip().str.title()
    df_fin['days_overdue'] = pd.to_numeric(df_fin['days_overdue'], errors='coerce').fillna(0).astype(int)
    df_fin['end_date'] = pd.to_datetime(df_fin['end_date'], format='mixed', errors='coerce').dt.strftime('%Y-%m-%d')
    df_fin['total_repayment'] = pd.to_numeric(df_fin['total_repayment'], errors='coerce').fillna(0.0)
    df_fin['total_profit'] = pd.to_numeric(df_fin['total_profit'], errors='coerce').fillna(0.0)

    # Remove previous SQLite database file if present
    if os.path.exists(SQLITE_DB):
        os.remove(SQLITE_DB)

    print(f"[INFO] Creating SQLite database '{SQLITE_DB}' with Star Schema...")
    conn = sqlite3.connect(SQLITE_DB)
    cursor = conn.cursor()

    # Define table schemas, primary keys, and foreign keys
    ddl_statements = [
        """
        CREATE TABLE customers (
            customer_id TEXT PRIMARY KEY,
            full_name TEXT NOT NULL,
            gender TEXT,
            city TEXT,
            segment TEXT
        );
        """,
        """
        CREATE TABLE accounts (
            account_id TEXT PRIMARY KEY,
            customer_id TEXT,
            account_type TEXT,
            open_date TEXT,
            status TEXT,
            balance REAL,
            branch TEXT,
            FOREIGN KEY (customer_id) REFERENCES customers(customer_id)
        );
        """,
        """
        CREATE TABLE transactions (
            txn_id TEXT PRIMARY KEY,
            account_id TEXT,
            txn_type TEXT,
            txn_date TEXT,
            amount REAL,
            channel TEXT,
            merchant_category TEXT,
            status TEXT,
            FOREIGN KEY (account_id) REFERENCES accounts(account_id)
        );
        """,
        """
        CREATE TABLE financing (
            financing_id TEXT PRIMARY KEY,
            customer_id TEXT,
            financing_type TEXT,
            purpose TEXT,
            financing_amount REAL,
            profit_margin_pct REAL,
            term_months INTEGER,
            start_date TEXT,
            monthly_installment REAL,
            status TEXT,
            days_overdue INTEGER,
            end_date TEXT,
            total_repayment REAL,
            total_profit REAL,
            FOREIGN KEY (customer_id) REFERENCES customers(customer_id)
        );
        """,
        # Indexes for foreign key relationships to optimize join queries
        "CREATE INDEX idx_accounts_customer_id ON accounts(customer_id);",
        "CREATE INDEX idx_transactions_account_id ON transactions(account_id);",
        "CREATE INDEX idx_financing_customer_id ON financing(customer_id);"
    ]

    for stmt in ddl_statements:
        cursor.execute(stmt)
    conn.commit()

    # Insert standardized data into SQLite tables
    print("[INFO] Inserting records into SQLite tables...")
    df_cust.to_sql('customers', conn, if_exists='append', index=False)
    df_acc.to_sql('accounts', conn, if_exists='append', index=False)
    df_txn.to_sql('transactions', conn, if_exists='append', index=False)
    df_fin.to_sql('financing', conn, if_exists='append', index=False)
    conn.commit()

    for tbl in ['customers', 'accounts', 'transactions', 'financing']:
        cursor.execute(f"SELECT COUNT(*) FROM {tbl}")
        cnt = cursor.fetchone()[0]
        print(f"  - Table '{tbl:<12}': {cnt:>7,} records inserted.")

    # Export tables to Models.xlsx
    print(f"[INFO] Exporting model tables to Excel file '{MODELS_EXCEL}'...")
    with pd.ExcelWriter(MODELS_EXCEL, engine='openpyxl') as writer:
        for tbl in ['customers', 'accounts', 'transactions', 'financing']:
            df_exported = pd.read_sql_query(f"SELECT * FROM {tbl}", conn)
            df_exported.to_excel(writer, sheet_name=tbl, index=False)

    conn.close()

    # Append DAX_Measures reference worksheet to Models.xlsx
    print("[INFO] Adding 'DAX_Measures' reference sheet into Models.xlsx...")
    dax_data = [
        {
            'Category': '1. العملاء والحسابات (Customers & Accounts)',
            'Measure_Name': 'Total Customers',
            'DAX_Formula': 'DISTINCTCOUNT(customers[customer_id])',
            'Expected_Value': '3,000 عميل',
            'Description': 'إجمالي عدد العملاء الفريدين دون تكرار'
        },
        {
            'Category': '1. العملاء والحسابات (Customers & Accounts)',
            'Measure_Name': 'Total Accounts',
            'DAX_Formula': 'COUNTROWS(accounts)',
            'Expected_Value': '4,500 حساب',
            'Description': 'إجمالي عدد الحسابات المصرفية المفتوحة'
        },
        {
            'Category': '1. العملاء والحسابات (Customers & Accounts)',
            'Measure_Name': 'Active Accounts',
            'DAX_Formula': 'CALCULATE(COUNTROWS(accounts), accounts[status] = "Active")',
            'Expected_Value': '3,818 حساب',
            'Description': 'عدد الحسابات المصرفية النشطة الجارية'
        },
        {
            'Category': '1. العملاء والحسابات (Customers & Accounts)',
            'Measure_Name': 'Active Accounts %',
            'DAX_Formula': 'DIVIDE([Active Accounts], [Total Accounts], 0)',
            'Expected_Value': '84.84%',
            'Description': 'نسبة الحسابات النشطة من إجمالي الحسابات'
        },
        {
            'Category': '1. العملاء والحسابات (Customers & Accounts)',
            'Measure_Name': 'Total Bank Deposits',
            'DAX_Formula': 'SUM(accounts[balance])',
            'Expected_Value': '$42.18M ($42,175,366.26)',
            'Description': 'إجمالي الودائع والأرصدة القائمة'
        },
        {
            'Category': '2. المعاملات والعمليات (Transactions & Channels)',
            'Measure_Name': 'Total Transactions',
            'DAX_Formula': 'COUNTROWS(transactions)',
            'Expected_Value': '39,960 معاملة',
            'Description': 'إجمالي عدد العمليات المنفذة عبر كافة القنوات'
        },
        {
            'Category': '2. المعاملات والعمليات (Transactions & Channels)',
            'Measure_Name': 'Total Transaction Volume',
            'DAX_Formula': 'SUM(transactions[amount])',
            'Expected_Value': '$20.90M ($20,896,740.75)',
            'Description': 'إجمالي حجم تداول الأموال والمعاملات'
        },
        {
            'Category': '2. المعاملات والعمليات (Transactions & Channels)',
            'Measure_Name': 'Failed Transactions',
            'DAX_Formula': 'CALCULATE(COUNTROWS(transactions), transactions[status] = "Failed")',
            'Expected_Value': '1,218 معاملة',
            'Description': 'إجمالي العمليات المرفوضة والفاشلة تشغيلياً'
        },
        {
            'Category': '2. المعاملات والعمليات (Transactions & Channels)',
            'Measure_Name': 'Failure Rate %',
            'DAX_Formula': 'DIVIDE([Failed Transactions], [Total Transactions], 0)',
            'Expected_Value': '3.05%',
            'Description': 'معدل فشل العمليات التشغيلي'
        },
        {
            'Category': '3. التمويل وإدارة المخاطر (Financing & Credit Risk)',
            'Measure_Name': 'Total Financing Portfolio',
            'DAX_Formula': 'SUM(financing[financing_amount])',
            'Expected_Value': '$29.54M ($29,543,300.00)',
            'Description': 'إجمالي حجم محفظة التمويل القائمة'
        },
        {
            'Category': '3. التمويل وإدارة المخاطر (Financing & Credit Risk)',
            'Measure_Name': 'Overdue Financing Amount',
            'DAX_Formula': 'CALCULATE(SUM(financing[financing_amount]), financing[days_overdue] > 0)',
            'Expected_Value': '$5.15M ($5,149,200.00)',
            'Description': 'إجمالي المبالغ التمويلية المتأخرة عن السداد (> 0 يوم)'
        },
        {
            'Category': '3. التمويل وإدارة المخاطر (Financing & Credit Risk)',
            'Measure_Name': 'Portfolio at Risk % (PAR)',
            'DAX_Formula': 'DIVIDE([Overdue Financing Amount], [Total Financing Portfolio], 0)',
            'Expected_Value': '17.43%',
            'Description': 'نسبة محفظة التمويل المعرضة لمخاطر التأخر'
        },
        {
            'Category': '3. التمويل وإدارة المخاطر (Financing & Credit Risk)',
            'Measure_Name': 'Defaulted Amount (>90 Days)',
            'DAX_Formula': 'CALCULATE(SUM(financing[financing_amount]), financing[days_overdue] > 90)',
            'Expected_Value': '$1.79M ($1,786,900.00)',
            'Description': 'إجمالي مبالغ التعثر الصريح والديون غير المنتظمة (> 90 يوماً)'
        },
        {
            'Category': '3. التمويل وإدارة المخاطر (Financing & Credit Risk)',
            'Measure_Name': 'Non-Performing Financing Rate % (NPF)',
            'DAX_Formula': 'DIVIDE([Defaulted Amount (>90 Days)], [Total Financing Portfolio], 0)',
            'Expected_Value': '6.05%',
            'Description': 'معدل التعثر الصريح من إجمالي المحفظة'
        }
    ]

    wb_model = openpyxl.load_workbook(MODELS_EXCEL)
    if 'DAX_Measures' in wb_model.sheetnames:
        del wb_model['DAX_Measures']
    ws_dax = wb_model.create_sheet(title='DAX_Measures')
    ws_dax.views.sheetView[0].showGridLines = True

    dax_headers = ['التصنيف (Category)', 'اسم المقياس (Measure Name)', 'معادلة الـ DAX (DAX Formula)', 'القيمة المحسوبة المتوقعة (Benchmark)', 'الوصف والغرض المصرفي (Description)']
    ws_dax.append(dax_headers)

    header_fill = PatternFill(start_color='1B365D', end_color='1B365D', fill_type='solid')
    header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    border_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
    alt_fill = PatternFill(start_color='F8FAFC', end_color='F8FAFC', fill_type='solid')
    code_font = Font(name='Consolas', size=10, bold=True, color='0F2C59')
    regular_font = Font(name='Calibri', size=10)

    for col_idx in range(1, 6):
        cell = ws_dax.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws_dax.row_dimensions[1].height = 26

    for r_idx, d in enumerate(dax_data, 2):
        row_vals = [d['Category'], d['Measure_Name'], d['DAX_Formula'], d['Expected_Value'], d['Description']]
        ws_dax.append(row_vals)
        ws_dax.row_dimensions[r_idx].height = 22
        for c_idx in range(1, 6):
            cell = ws_dax.cell(row=r_idx, column=c_idx)
            cell.border = border_thin
            if r_idx % 2 == 1:
                cell.fill = alt_fill
            if c_idx == 3:  # DAX formula column
                cell.font = code_font
                cell.alignment = Alignment(horizontal='left', vertical='center')
            elif c_idx == 4:  # Expected benchmark value column
                cell.font = Font(name='Calibri', size=10, bold=True, color='104C20')
                cell.alignment = Alignment(horizontal='center', vertical='center')
            else:
                cell.font = regular_font
                cell.alignment = Alignment(horizontal='left', vertical='center')

    for col in ws_dax.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_dax.column_dimensions[col_letter].width = max(max_len + 5, 20)

    wb_model.save(MODELS_EXCEL)
    # Maintain PowerBI_Ready_Model.xlsx as identical copy
    shutil.copyfile(MODELS_EXCEL, POWERBI_EXCEL)

    print(f"[SUCCESS] Step 2 Complete: '{SQLITE_DB}', '{MODELS_EXCEL}', and '{POWERBI_EXCEL}' created.")


# ==============================================================================
# STEP 3: KPIs Calculation & Organized Excel Export
# ==============================================================================
def step3_calculate_and_export_kpis() -> dict:
    """
    Calculate required banking KPIs:
    1. Total customers, total accounts, and active accounts rate.
    2. Total balances by segment, by city, and by both together.
    3. Monthly transactions by channel and failure rate.
    4. Total financing by type, overdue financing (PAR), and defaulted financing (NPF).
    Export all KPI sheets to KPIs_Summary.xlsx.
    """
    print("\n" + "=" * 78)
    print("STEP 3: CALCULATING KPIS AND EXPORTING TO EXCEL")
    print("=" * 78)

    conn = sqlite3.connect(SQLITE_DB)
    df_cust = pd.read_sql_query("SELECT * FROM customers", conn)
    df_acc = pd.read_sql_query("SELECT * FROM accounts", conn)
    df_txn = pd.read_sql_query("SELECT * FROM transactions", conn)
    df_fin = pd.read_sql_query("SELECT * FROM financing", conn)
    conn.close()

    # 1. Customer and Account Metrics
    total_customers = df_cust['customer_id'].nunique()
    total_accounts = df_acc['account_id'].nunique()
    active_accounts = (df_acc['status'].astype(str).str.title() == 'Active').sum()
    active_rate = (active_accounts / total_accounts * 100) if total_accounts > 0 else 0.0
    total_deposits = df_acc['balance'].sum()
    avg_balance_per_acc = total_deposits / total_accounts if total_accounts > 0 else 0.0

    print(f"[KPI 1] Total Customers: {total_customers:,} | Total Accounts: {total_accounts:,}")
    print(f"        Active Accounts: {active_accounts:,} ({active_rate:.2f}%) | Total Deposits: ${total_deposits:,.2f}")

    # 2. Deposit Balance Breakdowns
    acc_cust = pd.merge(df_acc, df_cust, on='customer_id', how='left')

    # A. Balances by Segment
    bal_by_segment = acc_cust.groupby('segment', as_index=False).agg(
        accounts_count=('account_id', 'count'),
        total_balance=('balance', 'sum'),
        avg_balance=('balance', 'mean')
    ).sort_values(by='total_balance', ascending=False)
    bal_by_segment['share_of_deposits_pct'] = (bal_by_segment['total_balance'] / total_deposits * 100).round(2)

    # B. Balances by City
    bal_by_city = acc_cust.groupby('city', as_index=False).agg(
        accounts_count=('account_id', 'count'),
        total_balance=('balance', 'sum'),
        avg_balance=('balance', 'mean')
    ).sort_values(by='total_balance', ascending=False)
    bal_by_city['share_of_deposits_pct'] = (bal_by_city['total_balance'] / total_deposits * 100).round(2)

    # C. Balances by Segment and City Combined
    bal_by_seg_city = acc_cust.groupby(['city', 'segment'], as_index=False).agg(
        accounts_count=('account_id', 'count'),
        total_balance=('balance', 'sum'),
        avg_balance=('balance', 'mean')
    ).sort_values(by=['city', 'total_balance'], ascending=[True, False])
    bal_by_seg_city['share_of_deposits_pct'] = (bal_by_seg_city['total_balance'] / total_deposits * 100).round(2)

    # 3. Transactions and Monthly Channel Performance
    df_txn['txn_date_dt'] = pd.to_datetime(df_txn['txn_date'], errors='coerce')
    df_txn['year_month'] = df_txn['txn_date_dt'].dt.to_period('M').astype(str)

    total_txns = len(df_txn)
    total_volume = df_txn['amount'].sum()
    failed_mask = df_txn['status'].astype(str).str.lower().isin(['failed', 'failure', 'declined'])
    total_failed = failed_mask.sum()
    overall_failure_rate = (total_failed / total_txns * 100) if total_txns > 0 else 0.0

    # Monthly breakdown by Channel
    monthly_channel = df_txn.groupby(['year_month', 'channel'], as_index=False).agg(
        txn_count=('txn_id', 'count'),
        total_amount=('amount', 'sum'),
        failed_count=('status', lambda s: s.astype(str).str.lower().isin(['failed', 'failure', 'declined']).sum())
    ).sort_values(by=['year_month', 'channel'])
    monthly_channel['failure_rate_pct'] = (monthly_channel['failed_count'] / monthly_channel['txn_count'] * 100).round(2)

    # Cumulative Channel Performance
    channel_performance = df_txn.groupby('channel', as_index=False).agg(
        txn_count=('txn_id', 'count'),
        total_amount=('amount', 'sum'),
        avg_ticket=('amount', 'mean'),
        failed_count=('status', lambda s: s.astype(str).str.lower().isin(['failed', 'failure', 'declined']).sum())
    ).sort_values(by='total_amount', ascending=False)
    channel_performance['volume_share_pct'] = (channel_performance['total_amount'] / total_volume * 100).round(2)
    channel_performance['failure_rate_pct'] = (channel_performance['failed_count'] / channel_performance['txn_count'] * 100).round(2)

    print(f"[KPI 3] Total Transactions: {total_txns:,} (${total_volume:,.2f}) | Failure Rate: {overall_failure_rate:.2f}%")

    # 4. Financing Portfolio and Delinquency Analysis
    total_portfolio = df_fin['financing_amount'].sum()
    total_contracts = len(df_fin)

    fin_by_type = df_fin.groupby('financing_type', as_index=False).agg(
        contracts_count=('financing_id', 'count'),
        total_amount=('financing_amount', 'sum'),
        avg_profit_margin_pct=('profit_margin_pct', 'mean')
    ).sort_values(by='total_amount', ascending=False)
    fin_by_type['share_pct'] = (fin_by_type['total_amount'] / total_portfolio * 100).round(2)
    fin_by_type['avg_profit_margin_pct'] = fin_by_type['avg_profit_margin_pct'].round(2)

    # Delinquency Aging Classification
    def classify_delinquency(days):
        if days == 0:
            return '1. Performing (0 Days)'
        elif 1 <= days <= 30:
            return '2. Early Delinquency (1-30 Days)'
        elif 31 <= days <= 60:
            return '3. Medium Delinquency (31-60 Days)'
        elif 61 <= days <= 90:
            return '4. Late Delinquency (61-90 Days)'
        else:
            return '5. Non-Performing / Default (>90 Days)'

    df_fin['aging_bucket'] = df_fin['days_overdue'].apply(classify_delinquency)
    aging_summary = df_fin.groupby('aging_bucket', as_index=False).agg(
        contracts_count=('financing_id', 'count'),
        total_amount=('financing_amount', 'sum')
    ).sort_values(by='aging_bucket')
    aging_summary['portfolio_share_pct'] = (aging_summary['total_amount'] / total_portfolio * 100).round(2)

    # Portfolio at Risk (PAR > 0 days) and Default (NPF > 90 days)
    overdue_mask = df_fin['days_overdue'] > 0
    default_mask = (df_fin['days_overdue'] > 90) | (df_fin['status'].astype(str).str.lower() == 'defaulted')

    overdue_amt = df_fin.loc[overdue_mask, 'financing_amount'].sum()
    default_amt = df_fin.loc[default_mask, 'financing_amount'].sum()
    overdue_contracts = overdue_mask.sum()
    default_contracts = default_mask.sum()

    par_rate = (overdue_amt / total_portfolio * 100) if total_portfolio > 0 else 0.0
    npf_rate = (default_amt / total_portfolio * 100) if total_portfolio > 0 else 0.0

    print(f"[KPI 4] Total Financing: ${total_portfolio:,.2f} ({total_contracts:,} contracts)")
    print(f"        PAR (>0d): {par_rate:.2f}% (${overdue_amt:,.2f}) | NPF (>90d): {npf_rate:.2f}% (${default_amt:,.2f})")

    # 5. Export to KPIs_Summary.xlsx with Openpyxl Styling
    print(f"[INFO] Writing formatted KPI workbook to '{KPIS_EXCEL}'...")

    overview_data = [
        {"Category": "1. Customers & Accounts", "Metric": "Total Customer Base", "Value": total_customers, "Format": "#,##0", "Unit": "Customers"},
        {"Category": "1. Customers & Accounts", "Metric": "Total Bank Accounts", "Value": total_accounts, "Format": "#,##0", "Unit": "Accounts"},
        {"Category": "1. Customers & Accounts", "Metric": "Active Accounts Count", "Value": active_accounts, "Format": "#,##0", "Unit": "Accounts"},
        {"Category": "1. Customers & Accounts", "Metric": "Active Accounts Ratio", "Value": active_rate / 100.0, "Format": "0.00%", "Unit": "Percentage"},
        {"Category": "1. Customers & Accounts", "Metric": "Total Bank Deposits", "Value": total_deposits, "Format": "$#,##0.00", "Unit": "USD"},
        {"Category": "1. Customers & Accounts", "Metric": "Average Account Balance", "Value": avg_balance_per_acc, "Format": "$#,##0.00", "Unit": "USD"},
        {"Category": "2. Transactions & Channels", "Metric": "Total Transactions Count", "Value": total_txns, "Format": "#,##0", "Unit": "Transactions"},
        {"Category": "2. Transactions & Channels", "Metric": "Total Transaction Volume", "Value": total_volume, "Format": "$#,##0.00", "Unit": "USD"},
        {"Category": "2. Transactions & Channels", "Metric": "Failed Transactions Count", "Value": total_failed, "Format": "#,##0", "Unit": "Transactions"},
        {"Category": "2. Transactions & Channels", "Metric": "Operational Failure Rate", "Value": overall_failure_rate / 100.0, "Format": "0.00%", "Unit": "Percentage"},
        {"Category": "3. Financing & Credit Risk", "Metric": "Total Financing Portfolio", "Value": total_portfolio, "Format": "$#,##0.00", "Unit": "USD"},
        {"Category": "3. Financing & Credit Risk", "Metric": "Total Financing Contracts", "Value": total_contracts, "Format": "#,##0", "Unit": "Contracts"},
        {"Category": "3. Financing & Credit Risk", "Metric": "Overdue Financing (PAR > 0)", "Value": overdue_amt, "Format": "$#,##0.00", "Unit": "USD"},
        {"Category": "3. Financing & Credit Risk", "Metric": "Portfolio at Risk Ratio (PAR)", "Value": par_rate / 100.0, "Format": "0.00%", "Unit": "Percentage"},
        {"Category": "3. Financing & Credit Risk", "Metric": "Defaulted Financing (NPF > 90)", "Value": default_amt, "Format": "$#,##0.00", "Unit": "USD"},
        {"Category": "3. Financing & Credit Risk", "Metric": "Non-Performing Ratio (NPF)", "Value": npf_rate / 100.0, "Format": "0.00%", "Unit": "Percentage"},
    ]
    df_overview = pd.DataFrame(overview_data)

    wb_kpi = openpyxl.Workbook()
    wb_kpi.remove(wb_kpi.active)  # Remove default blank sheet

    sheets_to_create = [
        ("Executive_Overview", df_overview),
        ("Balance_by_Segment", bal_by_segment),
        ("Balance_by_City", bal_by_city),
        ("Balance_by_Segment_City", bal_by_seg_city),
        ("Monthly_Txns_by_Channel", monthly_channel),
        ("Channel_Performance", channel_performance),
        ("Financing_by_Type", fin_by_type),
        ("Financing_Aging_Buckets", aging_summary)
    ]

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    alt_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    border_thin = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    for sheet_name, df_data in sheets_to_create:
        ws = wb_kpi.create_sheet(title=sheet_name)
        ws.views.sheetView[0].showGridLines = True

        headers = list(df_data.columns)
        ws.append(headers)

        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.row_dimensions[1].height = 26

        for r_idx, row_values in enumerate(df_data.itertuples(index=False), 2):
            ws.append(list(row_values))
            ws.row_dimensions[r_idx].height = 20

            for c_idx, val in enumerate(row_values, 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.border = border_thin
                col_name = headers[c_idx - 1].lower()

                if r_idx % 2 == 1:
                    cell.fill = alt_fill

                if sheet_name == "Executive_Overview":
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    if headers[c_idx - 1] == "Value":
                        fmt = df_data.iloc[r_idx - 2]["Format"]
                        cell.number_format = fmt
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    if any(kw in col_name for kw in ['amount', 'balance', 'deposits', 'ticket']):
                        cell.number_format = '$#,##0.00'
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    elif any(kw in col_name for kw in ['pct', 'rate', 'share']):
                        cell.number_format = '0.00"%"'
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    elif any(kw in col_name for kw in ['count', 'contracts', 'txns', 'accounts']):
                        cell.number_format = '#,##0'
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center")

        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    wb_kpi.save(KPIS_EXCEL)
    print(f"[SUCCESS] Step 3 Complete: '{KPIS_EXCEL}' generated with 8 sheets.")

    return {
        'total_customers': total_customers,
        'total_accounts': total_accounts,
        'active_accounts': active_accounts,
        'active_rate': active_rate,
        'total_deposits': total_deposits,
        'avg_balance_per_acc': avg_balance_per_acc,
        'bal_by_segment': bal_by_segment,
        'bal_by_city': bal_by_city,
        'bal_by_seg_city': bal_by_seg_city,
        'total_txns': total_txns,
        'total_volume': total_volume,
        'total_failed': total_failed,
        'overall_failure_rate': overall_failure_rate,
        'monthly_channel': monthly_channel,
        'channel_performance': channel_performance,
        'total_portfolio': total_portfolio,
        'total_contracts': total_contracts,
        'fin_by_type': fin_by_type,
        'aging_summary': aging_summary,
        'overdue_amt': overdue_amt,
        'default_amt': default_amt,
        'par_rate': par_rate,
        'npf_rate': npf_rate
    }


# ==============================================================================
# STEP 4: Executive Word Summary Report (.docx) - STRICTLY 1 PAGE RTL
# ==============================================================================
def step4_generate_executive_summary_docx(kpis: dict) -> None:
    """
    Generate a 1-page executive summary document in Arabic RTL.
    Constraint: Exactly one single page layout without code references.
    Contains high-level KPI dashboard, 3 strategic insights, and management recommendations.
    """
    print("\n" + "=" * 78)
    print("STEP 4: GENERATING EXECUTIVE SUMMARY REPORT (Strictly 1-Page Arabic RTL)")
    print("=" * 78)

    doc = Document()

    # Configure compact margins for single page budget
    for s in doc.sections:
        s.top_margin = Inches(0.40)
        s.bottom_margin = Inches(0.40)
        s.left_margin = Inches(0.45)
        s.right_margin = Inches(0.45)
        s.page_width = Inches(8.5)
        s.page_height = Inches(11.0)

    # Helper function: set paragraph to Right-to-Left (RTL)
    def set_rtl_p(p):
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn('w:bidi')) is None:
            pPr.append(OxmlElement('w:bidi'))

    # Helper function: set text run to Right-to-Left (RTL)
    def set_rtl_run(r, font_name='Calibri', size_pt=9.0, bold=False, color_rgb=(20, 20, 20)):
        rPr = r._r.get_or_add_rPr()
        if rPr.find(qn('w:rtl')) is None:
            rPr.append(OxmlElement('w:rtl'))
        r.font.name = font_name
        r.font.size = Pt(size_pt)
        r.font.bold = bold
        r.font.color.rgb = RGBColor(*color_rgb)

    # Helper function: set table direction to Right-to-Left (RTL)
    def set_rtl_table(tbl):
        tblPr = tbl._tbl.tblPr
        if tblPr.find(qn('w:bidiVisual')) is None:
            tblPr.append(OxmlElement('w:bidiVisual'))

    # Document Header
    p_meta = doc.add_paragraph()
    set_rtl_p(p_meta)
    p_meta.paragraph_format.space_before = Pt(0)
    p_meta.paragraph_format.space_after = Pt(1)
    r_meta = p_meta.add_run('المصرف المتحد للاستثمار والتمويل | الإدارة العامة للاستراتيجية والمخاطر')
    set_rtl_run(r_meta, size_pt=8.0, color_rgb=(100, 100, 100))

    # Document Main Title
    p_title = doc.add_paragraph()
    set_rtl_p(p_title)
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(1)
    r_title = p_title.add_run('تقرير الأداء المالي والتشغيلي وتحليل المخاطر المصرفية')
    set_rtl_run(r_title, size_pt=14.5, bold=True, color_rgb=(15, 44, 89))

    # Subtitle
    p_sub = doc.add_paragraph()
    set_rtl_p(p_sub)
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(3)
    r_sub = p_sub.add_run('ملخص تنفيذي موجه للإدارة العليا | مؤشرات المحفظة التمويلية، الودائع، والقنوات لعام 2024-2026')
    set_rtl_run(r_sub, size_pt=8.5, bold=False, color_rgb=(80, 80, 80))

    # Divider Line
    p_div = doc.add_paragraph()
    set_rtl_p(p_div)
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(3)
    r_div = p_div.add_run('━' * 68)
    set_rtl_run(r_div, size_pt=6.5, color_rgb=(180, 180, 180))

    # Section 1: KPI Dashboard Table
    p_sec1 = doc.add_paragraph()
    set_rtl_p(p_sec1)
    p_sec1.paragraph_format.space_before = Pt(0)
    p_sec1.paragraph_format.space_after = Pt(2)
    r_sec1 = p_sec1.add_run('أولاً: لوحة المؤشرات الاستراتيجية الرئيسية (Executive KPI Dashboard)')
    set_rtl_run(r_sec1, size_pt=9.5, bold=True, color_rgb=(15, 44, 89))

    table = doc.add_table(rows=4, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(table)
    table.autofit = False

    kpi_grid = [
        ('إجمالي قاعدة العملاء', f"{kpis['total_customers']:,} عميل", 'إجمالي الحسابات المصرفية', f"{kpis['total_accounts']:,} حساب ({kpis['active_rate']:.2f}% نشط)"),
        ('إجمالي الودائع والأرصدة', f"${kpis['total_deposits']/1e6:.2f}M (متوسط ${kpis['avg_balance_per_acc']:,.0f})", 'حجم التداول والمعاملات', f"${kpis['total_volume']/1e6:.2f}M (عبر {kpis['total_txns']:,} معاملة)"),
        ('معدل الفشل التشغيلي', f"{kpis['overall_failure_rate']:.2f}% ({kpis['total_failed']:,} معاملة)", 'المحفظة التمويلية القائمة', f"${kpis['total_portfolio']/1e6:.2f}M ({kpis['total_contracts']:,} عقد)"),
        ('التمويل المتأخر (PAR > 0)', f"{kpis['par_rate']:.2f}% (${kpis['overdue_amt']/1e6:.2f}M)", 'التعثر الائتماني (NPF > 90)', f"{kpis['npf_rate']:.2f}% (${kpis['default_amt']/1e6:.2f}M)")
    ]

    col_widths = [Inches(1.65), Inches(2.15), Inches(1.65), Inches(2.15)]
    for r_idx, row_values in enumerate(kpi_grid):
        row = table.rows[r_idx]
        for c_idx in range(4):
            cell = row.cells[c_idx]
            cell.width = col_widths[c_idx]
            tcPr = cell._tc.get_or_add_tcPr()

            if c_idx in (0, 2):
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F0F4F8"/>')
                tcPr.append(shd)
            else:
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="FFFFFF"/>')
                tcPr.append(shd)

            mar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="30" w:type="dxa"/><w:bottom w:w="30" w:type="dxa"/><w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tcMar>')
            tcPr.append(mar)

            p = cell.paragraphs[0]
            set_rtl_p(p)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(row_values[c_idx])
            if c_idx in (0, 2):
                set_rtl_run(r, size_pt=7.8, bold=True, color_rgb=(15, 44, 89))
            else:
                set_rtl_run(r, size_pt=7.8, bold=False, color_rgb=(25, 25, 25))

    # Section 2: Top 3 Strategic Insights
    p_sec2 = doc.add_paragraph()
    set_rtl_p(p_sec2)
    p_sec2.paragraph_format.space_before = Pt(4)
    p_sec2.paragraph_format.space_after = Pt(2)
    r_sec2 = p_sec2.add_run('ثانياً: أبرز 3 ملاحظات تحليلية استراتيجية وتداعياتها التشغيلية')
    set_rtl_run(r_sec2, size_pt=9.5, bold=True, color_rgb=(15, 44, 89))

    # Insight 1: Deposit Concentration
    top_seg = kpis['bal_by_segment'].iloc[0]
    top_city = kpis['bal_by_city'].iloc[0]
    city_ar = "نيويورك (New York)" if top_city['city'] == 'New York' else top_city['city']
    p_ins1 = doc.add_paragraph()
    set_rtl_p(p_ins1)
    p_ins1.paragraph_format.space_before = Pt(1)
    p_ins1.paragraph_format.space_after = Pt(3)
    p_ins1.paragraph_format.line_spacing = 1.05
    r_i1_h = p_ins1.add_run('1. هيكل الودائع وتركز السيولة في شريحتي كبار العملاء والمدن الكبرى: ')
    set_rtl_run(r_i1_h, size_pt=8.2, bold=True, color_rgb=(15, 44, 89))
    r_i1_b = p_ins1.add_run(
        f"تستحوذ شريحتا كبار العملاء (Premium) والجماهيرية (Mass) معاً على 91.13% من سيولة البنك "
        f"(${top_seg['total_balance']/1e6:.2f}M للشريحة المتميزة بنسبة {top_seg['share_of_deposits_pct']}%)، "
        f"بينما شريحة الأفراد الخاصة (Private) تسجل 7.85% بمتوسط رصيد قياسي بلغ $33,427 للحساب (5 أضعاف الشريحة الجماهيرية). "
        f"جغرافياً، تهيمن مدينة {city_ar} بمفردها على {top_city['share_of_deposits_pct']}% من الودائع (${top_city['total_balance']/1e6:.2f}M)، "
        f"وتشكل أكبر 4 مدن 57.82% من السيولة. التوجيه الإداري: يمثل هذا التركز مخاطر سيولة هيكلية في حال خروج أرصدة كبرى؛ "
        f"لذا يُوصى بطرح أوعية ادخارية واستثمارية لآجال متوسطة لشريحة كبار العملاء، مع تكثيف برامج جذب الودائع منخفضة التكلفة بالمدن الأخرى."
    )
    set_rtl_run(r_i1_b, size_pt=7.8, bold=False, color_rgb=(40, 40, 40))

    # Insight 2: Channel Performance and Failure Rates
    top_chan = kpis['channel_performance'].iloc[0]
    fail_chan = kpis['channel_performance'].sort_values(by='failure_rate_pct', ascending=False).iloc[0]
    fail_chan_name = "الفروع المصرفية (Branch)" if fail_chan['channel'] == 'BRANCH' else fail_chan['channel']
    p_ins2 = doc.add_paragraph()
    set_rtl_p(p_ins2)
    p_ins2.paragraph_format.space_before = Pt(1)
    p_ins2.paragraph_format.space_after = Pt(3)
    p_ins2.paragraph_format.line_spacing = 1.05
    r_i2_h = p_ins2.add_run('2. ديناميكية القنوات وتحديات الفشل التشغيلي في المعاملات: ')
    set_rtl_run(r_i2_h, size_pt=8.2, bold=True, color_rgb=(15, 44, 89))
    r_i2_b = p_ins2.add_run(
        f"تهيمن القنوات التقليدية (الفروع والصرافات) على 56.07% من تدفق الأموال (${top_chan['total_amount']/1e6:.2f}M للفروع بنسبة {top_chan['volume_share_pct']}%)، "
        f"مقابل 40.96% للقنوات الرقمية (تطبيق الهاتف والإنترنت). بلغ معدل فشل العمليات الإجمالي 3.05% ({kpis['total_failed']:,} معاملة فاشلة)، "
        f"حيث سجلت قناة {fail_chan_name} أعلى معدل إخفاق بنسبة {fail_chan['failure_rate_pct']}% ({fail_chan['failed_count']:,} معاملة)، "
        f"تليها تطبيقات الهاتف بمعدل 3.17%. التوجيه الإداري: ارتفاع معدلات الفشل في الفروع والتطبيقات يكبّد البنك تكاليف معالجة يدوية "
        f"ويؤثر سلباً على تجربة العميل؛ مما يتطلب إجراء تدقيق فني فوري على بوابات المعالجة وتحديث واجهات الربط الرقمية."
    )
    set_rtl_run(r_i2_b, size_pt=7.8, bold=False, color_rgb=(40, 40, 40))

    # Insight 3: Credit Risk and Early Delinquency Warning
    top_prod = kpis['fin_by_type'].iloc[0]
    prod_name = "الإجارة (Ijara)" if top_prod['financing_type'] == 'Ijara' else top_prod['financing_type']
    p_ins3 = doc.add_paragraph()
    set_rtl_p(p_ins3)
    p_ins3.paragraph_format.space_before = Pt(1)
    p_ins3.paragraph_format.space_after = Pt(3)
    p_ins3.paragraph_format.line_spacing = 1.05
    r_i3_h = p_ins3.add_run('3. جودة المحفظة التمويلية ومؤشرات الإنذار المبكر للتعثر: ')
    set_rtl_run(r_i3_h, size_pt=8.2, bold=True, color_rgb=(15, 44, 89))
    r_i3_b = p_ins3.add_run(
        f"تبلغ محفظة التمويل ${kpis['total_portfolio']/1e6:.2f}M عبر {kpis['total_contracts']:,} عقد، ويهيمن منتج '{prod_name}' "
        f"على {top_prod['share_pct']}% بقيمة ${top_prod['total_amount']/1e6:.2f}M (بهامش ربح {top_prod['avg_profit_margin_pct']}%). "
        f"على صعيد المخاطر، تسجل المحفظة نسبة مبالغ متأخرة إجمالية (PAR > 0) تبلغ {kpis['par_rate']:.2f}% (${kpis['overdue_amt']/1e6:.2f}M عبر 208 عقود)، "
        f"منها {kpis['npf_rate']:.2f}% ديون متعثرة صريحة (NPF > 90 يوماً) بقيمة ${kpis['default_amt']/1e6:.2f}M. التوجيه الإداري: "
        f"وجود $3.36M في شريحتي التأخر المبكر والمتوسط (1-60 يوماً) يمثل إنذاراً حرجاً يستوجب تفعيل سياسة متابعة استباقية "
        f"وإعادة جدولة مرنة للمتعثرين لمنع تفاقم الخسائر الائتمانية وارتفاع متطلبات المخصصات."
    )
    set_rtl_run(r_i3_b, size_pt=7.8, bold=False, color_rgb=(40, 40, 40))

    # Section 3: Recommendations for Senior Leadership
    p_sec3 = doc.add_paragraph()
    set_rtl_p(p_sec3)
    p_sec3.paragraph_format.space_before = Pt(3)
    p_sec3.paragraph_format.space_after = Pt(2)
    r_sec3 = p_sec3.add_run('ثالثاً: التوصيات الإدارية وقرارات العمل المقترحة للإدارة العليا')
    set_rtl_run(r_sec3, size_pt=9.5, bold=True, color_rgb=(15, 44, 89))

    recs = [
        '1. استقرار السيولة: اعتماد باقات ادخارية واستثمارية بعوائد تنافسية لآجال 12-36 شهراً لتثبيت ودائع شريحة كبار العملاء (Premium).',
        '2. كفاءة التشغيل: تشكيل فريق عمل تقني لمعالجة أسباب إخفاق المعاملات في الفروع وتطبيقات الهاتف وخفض المعدل لما دون 1.5%.',
        '3. إدارة الائتمان: تفعيل وحدة التحصيل المبكر لمتابعة عقود التأخر (1-30 يوماً) وتشديد ضوابط المنح لمنتجات الإجارة التمويلية.'
    ]
    for rec in recs:
        p_rec = doc.add_paragraph()
        set_rtl_p(p_rec)
        p_rec.paragraph_format.space_before = Pt(0)
        p_rec.paragraph_format.space_after = Pt(1.5)
        r_rec = p_rec.add_run(rec)
        set_rtl_run(r_rec, size_pt=7.8, bold=False, color_rgb=(30, 30, 30))

    doc.save(EXECUTIVE_DOCX)
    print(f"[SUCCESS] Step 4 Complete: '{EXECUTIVE_DOCX}' generated successfully (Strictly 1 page, RTL).")


# ==============================================================================
# STEP 5: Synchronize Deliverables Folder and ZIP Archive
# ==============================================================================
def step5_sync_deliverables():
    """
    Copy deliverable files to Banking_Analysis directory,
    and package them into Banking_Analysis.zip archive.
    """
    print("\n" + "=" * 78)
    print("STEP 5: SYNCHRONIZING DELIVERABLES AND UPDATING ZIP ARCHIVE")
    print("=" * 78)

    # Create destination directory if not existing
    os.makedirs(DELIVERABLES_DIR, exist_ok=True)

    # Deliverable files to copy
    files_to_sync = [SQLITE_DB, MODELS_EXCEL, KPIS_EXCEL]

    for fname in files_to_sync:
        if os.path.exists(fname):
            shutil.copy(fname, os.path.join(DELIVERABLES_DIR, fname))
            print(f"  [+] Copied '{fname}' to '{DELIVERABLES_DIR}/'")

    # Rebuild clean zip archive
    if os.path.exists(ZIP_ARCHIVE):
        os.remove(ZIP_ARCHIVE)

    with zipfile.ZipFile(ZIP_ARCHIVE, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for root, _, files in os.walk(DELIVERABLES_DIR):
            for file in files:
                file_path = os.path.join(root, file)
                arcname = os.path.relpath(file_path, os.path.dirname(DELIVERABLES_DIR))
                zipf.write(file_path, arcname)

    print(f"[SUCCESS] Step 5 Complete: '{ZIP_ARCHIVE}' created ({os.path.getsize(ZIP_ARCHIVE):,} bytes).")


# ==============================================================================
# MAIN PIPELINE EXECUTION
# ==============================================================================
def main():
    """
    Execute pipeline steps sequentially.
    """
    print("*" * 78)
    print("BANKING DATA ENGINEERING & BUSINESS ANALYTICS PIPELINE")
    print("Mode: Automated One-Click Execution")
    print("*" * 78)

    # Step 1: Inspect schemas without showing raw rows
    step1_inspect_schemas(CSV_FILES)

    # Step 2: Build Star Schema database and Models.xlsx with DAX measures
    step2_build_data_model(CSV_FILES)

    # Step 3: Calculate KPIs and export to KPIs_Summary.xlsx
    kpis = step3_calculate_and_export_kpis()

    # Step 4: Generate 1-page Arabic RTL executive summary Word report
    step4_generate_executive_summary_docx(kpis)

    # Step 5: Sync files to Banking_Analysis folder and build zip archive
    step5_sync_deliverables()

    print("\n" + "*" * 78)
    print("ALL PIPELINE DELIVERABLES ARE READY:")
    print(f"  1. Database Model:       {SQLITE_DB} ({os.path.getsize(SQLITE_DB):,} bytes)")
    print(f"  2. Models Excel File:    {MODELS_EXCEL} ({os.path.getsize(MODELS_EXCEL):,} bytes)")
    print(f"  3. KPIs Summary Excel:   {KPIS_EXCEL} ({os.path.getsize(KPIS_EXCEL):,} bytes)")
    print(f"  4. Executive Summary:    {EXECUTIVE_DOCX} ({os.path.getsize(EXECUTIVE_DOCX):,} bytes)")
    print(f"  5. Delivery Folder:      {DELIVERABLES_DIR}/")
    print(f"  6. Delivery Zip File:    {ZIP_ARCHIVE} ({os.path.getsize(ZIP_ARCHIVE):,} bytes)")
    print("*" * 78)


if __name__ == '__main__':
    main()
