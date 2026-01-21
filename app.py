# Import Statements
import yaml
import pandas as pd
from pathlib import Path
import numpy as np
from openpyxl import load_workbook
from datetime import datetime
from dateutil.relativedelta import relativedelta
from openpyxl.styles import Border, Side, Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
import warnings
from concurrent.futures import ThreadPoolExecutor, ProcessPoolExecutor
from functools import lru_cache
warnings.filterwarnings('ignore')

# Stylings (unchanged)
TITLE_FONT = Font(bold=True, size=14)
HEADER_FONT = Font(bold=True, size=11)
BODY_FONT = Font(size=10)
FOOTER_FONT = Font(bold=True)
TITLE_FILL = PatternFill("solid", fgColor="D9E1F2")
HEADER_FILL = PatternFill("solid", fgColor="BDD7EE")
BODY_FILL = PatternFill("solid", fgColor="FFFFFF")
FOOTER_FILL = PatternFill("solid", fgColor="EDEDED")
THIN = Side(style="thin")
MEDIUM = Side(style="medium")
THIN_BORDER = Border(THIN, THIN, THIN, THIN)
BOLD_BORDER = Border(MEDIUM, MEDIUM, MEDIUM, MEDIUM)

# ============= OPTIMIZATION 1: Cached Configuration Loading =============
@lru_cache(maxsize=1)
def load_config(config_path: str = "config.yaml") -> dict:
    with open(config_path, "r") as f:
        return yaml.safe_load(f)

# ============= OPTIMIZATION 2: Vectorized Date Formatting =============
def format_date_ddmmyyyy(series_or_value):
    """Vectorized date formatting - works on both Series and single values"""
    if isinstance(series_or_value, pd.Series):
        return pd.to_datetime(series_or_value, errors='coerce').dt.strftime("%d/%m/%Y")
    try:
        return pd.to_datetime(series_or_value).strftime("%d/%m/%Y")
    except:
        return ""

# ============= OPTIMIZATION 3: Parallel File Reading =============
def read_single_file(args):
    """Helper function for parallel file reading"""
    full_path, name = args
    try:
        if full_path.suffix.lower() in ['.xlsx', '.xls']:
            df = pd.read_excel(full_path, engine='openpyxl')
            return name, df
    except Exception as e:
        print(f"Failed to load {full_path.name}: {e}")
    return name, None

def read_input_files(base_dir: Path, config: dict) -> dict:
    """Optimized parallel file reading"""
    datasets = {}
    months = config.get("months", [])
    
    for month in months:
        month_dir = base_dir / month
        print(f'Processing month: {month}')
        
        # Prepare file paths
        file_args = []
        for name, file_name in config["inputs"].items():
            full_path = month_dir / file_name
            if full_path.exists():
                file_args.append((full_path, name))
        
        # Read files in parallel
        month_datasets = {}
        with ThreadPoolExecutor(max_workers=4) as executor:
            results = executor.map(read_single_file, file_args)
            for name, df in results:
                if df is not None:
                    month_datasets[name] = df
                    print(f"Loaded {name} ({month})")
        
        datasets[month] = month_datasets
    
    return datasets

# ============= OPTIMIZATION 4: Vectorized Plant Mapping =============
def map_plant_vectorized(addresses: pd.Series) -> pd.Series:
    """Vectorized plant mapping using string operations"""
    if addresses.isna().all():
        return pd.Series([None] * len(addresses), index=addresses.index)
    
    addr_lower = addresses.astype(str).str.lower()
    
    result = pd.Series([None] * len(addresses), index=addresses.index)
    result[addr_lower.str.contains("badli", na=False)] = "INBD"
    result[addr_lower.str.contains("mysore|kadakola", na=False, regex=True)] = "AIX"
    result[addr_lower.str.contains("bengaluru|bangalore|north yelahanka|northyelahanka", 
                                   na=False, regex=True)] = "AIB"
    
    return result

# ============= OPTIMIZATION 5: Cached Column Finding =============
@lru_cache(maxsize=128)
def find_column_cached(columns_tuple, keywords_tuple, exact_match=None):
    """Cached version of find_column"""
    columns = list(columns_tuple)
    keywords = list(keywords_tuple)
    
    if exact_match and exact_match in columns:
        return exact_match
    
    for col in columns:
        col_lower = col.lower().strip()
        for keyword in keywords:
            if keyword.lower() in col_lower:
                return col
    return None

def find_column(df: pd.DataFrame, keywords: list, exact_match: str = None) -> str:
    """Wrapper for cached column finding"""
    return find_column_cached(
        tuple(df.columns), 
        tuple(keywords), 
        exact_match
    )

# ============= OPTIMIZATION 6: Optimized SB Processing =============
def process_sb_data(sb_df: pd.DataFrame, current_esr_df: pd.DataFrame = None, 
                   pre_esr_df: pd.DataFrame = None, config: dict = None, 
                   month: str = "", version: int = 1) -> pd.DataFrame:
    """Optimized SB data processing with vectorized operations"""
    
    if version != 1:
        if 'SR' not in sb_df.columns:
            sb_df.insert(0, "SR", range(1, len(sb_df) + 1))
        return sb_df
    
    if sb_df.empty:
        print("SB DataFrame is empty!")
        return sb_df
    
    print(f"Processing SB data for {month}...")
    sb_df = sb_df.copy()
    
    # Column mapping (unchanged)
    column_mapping = {
        "Filename": "Filename", "SB No": "SB No", "SB Date": "SB Date",
        'Export Part no':'Export Part no', "Port Code": "Port Code",
        "INVOICE Dt.(REF)": "Invoice Date", "ASSESS": "Assess", "EXMN": "Examination",
        "MEIS": "MEIS", "DBK": "DBK", "RODTP": "RODTP", "DFRC": "DFRC", "LUT": "LUT",
        "STATE OF ORIGIN(STATUS)": "State of Origin",
        "PORT OF FINAL DESTINATION(STATUS)": "Port of Final Destination",
        "PORT OF DISCHARGE(STATUS)": "Port of Discharge",
        "COUNTRY OF FINAL DESTINATION(STATUS)": "Country of Destination",
        "AD CODE(DECLAREN DETAILS)": "AD Code",
        "CB NAME(DECLAREN DETAILS)": "FOREX Bank",
        "DBK BANK A/C NO(DECLAREN DETAILS)": "DBK Bank",
        "IFSC NO(DECLAREN DETAILS)": "IFSC No",
        "EXPORTER'S NAME & ADDRESS(DECLAREN DETAILS)": "Exporter Name",
        "CONSIGNEE NAME & ADDRESS(DECLAREN DETAILS)": "Customer Name",
        "FOB (INR)": "FOB", "FREIGHT(INR)(VALU SUMMA)": "FREIGHT",
        "INSURANC(INR)(VALU SUMMA)": "INSURANCE",
        "DISCOU(INR)(VALU SUMMA)": "DISCOUNT",
        "COM(INR)(VALU SUMMA)": "COMMISSION",
        "DEDUCTIONS(INR)(VALU SUMMA)": "DEDUCTION",
        "DUTY(INR)(VALU SUMMA)": "DUTY",
        "DBK CLAIM(INR)(EX.PR.)": "DBK CLAIM",
        "RODTEP AMT(INR)(EX.PR.)": "RODTEP",
        "INVOICE No.(REF)": "Invoice Number",
        "INVOICE AMOUNT(INVOICE DETAILS)": "Invoice Value",
        "CURRENCY(INVOICE DETAILS)": "Currency",
        "INVTERM(REF)": "Invterm",
        "EXCHANGE RATE(VAL DTLS)": "Exchange Rate",
        "INV S.No": "Invoice SNO", "ItemSNo": "Item SNO",
        "HS CD": "HSN", "DESCRIPTION": "Description",
        "QUANTITY(ITEM DETAILS)": "QTY", "UQC(ITEM DETAILS)": "Unit",
        "RATE": "Rate", "VALUE(F/C)": "Extended Value",
        "SCHCOD": "Scheme Code", "SCHEME DESCRIPTION": "Scheme Description",
        "EXPQTY(AA / DFIA LICENCE DETAILS)": "Exp QTY",
        "EXPUQC(AA / DFIA LICENCE DETAILS)": "UQC",
        "EXP FOB VALUE(AA / DFIA LICENCE DETAILS)": "FOB Value(Licence Details)",
        "DBK SNO(DRAWBACK & ROSL CLAIM)": "DBK_SNo",
        "QTY/WT(DRAWBACK & ROSL CLAIM)": "QTY_WT",
        "VALUE(DRAWBACK & ROSL CLAIM)": "DBK_Value",
        "DBK RATE(DRAWBACK & ROSL CLAIM)": "DBK_Rate",
        "DBK AMT(DRAWBACK & ROSL CLAIM)": "DBK_Amt",
        "LEO Date.(PROCESS DETAILS)": "LEO DATE",
        "PMV": "PMV", "SQC MSR": "SQC MSR",    
    }
    
    # Rename columns
    sb_df = sb_df[list(column_mapping.keys())].rename(columns=column_mapping)
    
    # Add Plant column with vectorized mapping
    if 'Plant' not in sb_df.columns:
        sb_df.insert(0, 'Plant', '')
    
    address_col = find_column(sb_df, ['Exporter Address', 'Exporter Name'])
    if address_col:
        sb_df['Plant'] = map_plant_vectorized(sb_df[address_col])
        print(f"Mapped plants using column: {address_col}")
    
    # Vectorized filtering
    scheme_col = find_column(sb_df, ['Scheme Code'])
    if scheme_col:
        valid_schemes = config["filter_conditions"].get("scheme_codes", [19, 43])
        sb_df = sb_df[sb_df[scheme_col].isin(valid_schemes)].copy()
        print(f"Applied scheme filter: {len(sb_df)} rows")
    
    dbk_col = find_column(sb_df, ['DBK_SNo'])
    if dbk_col:
        dbk_str = sb_df[dbk_col].astype(str)
        mask = dbk_str.str.startswith('9807') & dbk_str.str.endswith('B')
        sb_df = sb_df[mask].copy()
        print(f"Applied DBK filter: {len(sb_df)} rows")
    
    # Create unique keys vectorized
    if 'Unique' not in sb_df.columns:
        sb_df['Unique'] = ''
    if 'Export Part no' not in sb_df.columns:
        sb_df['Export Part no'] = ''
    
    invoice_col = find_column(sb_df, ['Invoice Number'])
    item_col = find_column(sb_df, ['Item SNO'])
    
    if invoice_col and item_col:
        sb_df['Unique'] = sb_df[invoice_col].astype(str) + sb_df[item_col].astype(str)
        print("Created unique key")
    
    # Map Export Item No. using merge (faster than map)
    if current_esr_df is not None and not current_esr_df.empty:
        esr_invoice_col = find_column(current_esr_df, ['Invoice Number'])
        esr_item_col = find_column(current_esr_df, ['Sequence'])
        item_code_col = find_column(current_esr_df, ['Item Code'])
        
        if all([esr_invoice_col, esr_item_col, item_code_col]):
            current_esr_df = current_esr_df.copy()
            current_esr_df['Unique'] = (
                current_esr_df[esr_invoice_col].astype(str) +
                current_esr_df[esr_item_col].astype(str)
            )
            
            # Use merge instead of map for better performance
            sb_df = sb_df.merge(
                current_esr_df[['Unique', item_code_col]].rename(
                    columns={item_code_col: 'Export Part no'}
                ),
                on='Unique',
                how='left',
                suffixes=('_old', '')
            )
            
            # Drop old column if exists
            if 'Export Part no_old' in sb_df.columns:
                sb_df['Export Part no'] = sb_df['Export Part no'].fillna(sb_df['Export Part no_old'])
                sb_df.drop('Export Part no_old', axis=1, inplace=True)
            
            print("Mapped Export Part no from current ESR")
    
    # Fill from previous ESR if needed
    if pre_esr_df is not None and not pre_esr_df.empty and 'Export Part no' in sb_df.columns:
        missing_mask = sb_df['Export Part no'].isna()
        if missing_mask.any():
            pre_esr_invoice_col = find_column(pre_esr_df, ['Invoice Number'])
            pre_esr_item_col = find_column(pre_esr_df, ['Sequence'])
            pre_item_code_col = find_column(pre_esr_df, ['Item Code'])
            
            if all([pre_esr_invoice_col, pre_esr_item_col, pre_item_code_col]):
                pre_esr_df = pre_esr_df.copy()
                pre_esr_df['Unique'] = (
                    pre_esr_df[pre_esr_invoice_col].astype(str) +
                    pre_esr_df[pre_esr_item_col].astype(str)
                )
                
                lookup = pre_esr_df.set_index('Unique')[pre_item_code_col].to_dict()
                sb_df.loc[missing_mask, 'Export Part no'] = (
                    sb_df.loc[missing_mask, 'Unique'].map(lookup)
                )
                print("Filled missing Export Part no from previous ESR")
    
    # Remove development items
    if 'Export Part no' in sb_df.columns:
        initial_count = len(sb_df)
        sb_df = sb_df[~sb_df['Export Part no'].astype(str).str.startswith('I')].copy()
        print(f"Removed {initial_count - len(sb_df)} development items")
    
    # Add SR column
    sb_df.insert(0, "SR", range(1, len(sb_df) + 1))
    
    return sb_df

# ============= OPTIMIZATION 7: Batch Excel Writing =============
def save_all_outputs(datasets: dict, month: str, config: dict):
    """Optimized output saving with reduced I/O"""
    output_dir = Path("./data/outputs") / month
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"Saving outputs for {month}")
    app_no = config.get("Aplication_no", "")
    
    # Define sheet configurations
    sheet_configs = {
        "Export Statement": {"file": "main", "title": f"EXPORT STATEMENT - BRAND RATE - {app_no}", "custom_format": False},
        "DBK-1": {"file": "main", "title": f"STATEMENT DBK-I - BRAND RATE - {app_no}", "custom_format": False},
        "DBK-2": {"file": "main", "title": f"STATEMENT DBK-II - BRAND RATE - {app_no}", "custom_format": False},
        "DBK-2A": {"file": "main", "title": f"STATEMENT DBK-IIA - BRAND RATE - {app_no}", "custom_format": False},
        "DBK-3": {"file": "main", "title": f"STATEMENT DBK-III - BRAND RATE - {app_no}", "custom_format": True},
        "DBK-3A": {"file": "main", "title": f"STATEMENT DBK-IIIA - BRAND RATE - {app_no}", "custom_format": True},
        "Consumption Sheet": {"file": "main", "title": f"CONSUMPTION STATEMENT - BRAND RATE - {app_no}", "custom_format": False},
        "Calculation Sheet": {"file": "main", "title": f"WORKING SHEET - BRAND RATE - {app_no}", "custom_format": False},
        "Invoice wise Annexure": {"file": "main", "title": f"ANNEXURE - SUMMARY (INVOICE WISE) - BRAND RATE - {app_no}", "custom_format": False},
        "SB wise Annexure": {"file": "main", "title": f"ANNEXURE - SUMMARY (SB WISE) - BRAND RATE - {app_no}", "custom_format": False},
        "Value Addition Sheet": {"file": "main", "title": f"VALUE ADDITION SHEET - BRAND RATE - {app_no}", "custom_format": False},
        "BOM": {"file": "back", "title": "Bill of Materials Working", "custom_format": False},
        "Consumption Pivot": {"file": "back", "title": "Consumption Pivot - Export Quantities", "custom_format": False},
        "Consumption Pivot DBK": {"file": "back", "title": "Consumption Pivot with DBK Column", "custom_format": False},
        "Count Calculation Sheet": {"file": "back", "title": "Count Calculation Sheet", "custom_format": False},
        "SR Mapping Sheet": {"file": "back", "title": "SR Mapping Sheet", "custom_format": False},
        "Per Unit Assessable Value": {"file": "back", "title": "Per Unit Assessable Value", "custom_format": False},
        "Per Unit Lookup Summary": {"file": "back", "title": "Per Unit Lookup Summary", "custom_format": False}
    }
    
    main_file = output_dir / "DBK Working Sheet.xlsx"
    backworking_file = output_dir / "Backworking Sheets.xlsx"
    
    # Write all sheets at once
    with pd.ExcelWriter(main_file, engine="openpyxl") as main_writer, \
         pd.ExcelWriter(backworking_file, engine="openpyxl") as back_writer:
        
        for sheet_name, df in datasets.items():
            if df.empty:
                continue
            
            cfg = sheet_configs.get(sheet_name, {"file": "back", "title": sheet_name, "custom_format": False})
            writer = main_writer if cfg["file"] == "main" else back_writer
            
            if cfg["custom_format"]:
                df.to_excel(writer, sheet_name=sheet_name[:31], index=False, header=False)
            else:
                df.to_excel(writer, sheet_name=sheet_name[:31], index=False, startrow=8)
    
    # Apply formatting in batch
    main_wb = load_workbook(main_file)
    back_wb = load_workbook(backworking_file)
    
    for sheet_name, df in datasets.items():
        if df.empty:
            continue
        cfg = sheet_configs.get(sheet_name)
        if not cfg:
            continue
        
        wb = main_wb if cfg["file"] == "main" else back_wb
        ws = wb[sheet_name[:31]]
        
        if cfg["custom_format"]:
            format_dbk3_sheets_ws(ws, df)
        else:
            add_sheet_header_ws(ws, cfg["title"], config)
            style_table_body_ws(ws, start_row=8)
            add_sheet_footer_ws(ws, config)
    
    main_wb.save(main_file)
    back_wb.save(backworking_file)
    
    print(f"Saved: {main_file}")
    print(f"Saved: {backworking_file}")

# ============= OPTIMIZATION 8: Vectorized Calculation Sheet =============
def create_calculation_sheet(
    export_df: pd.DataFrame,
    consumption_sheet: pd.DataFrame,
    dbk1_df: pd.DataFrame,
    Count_Calculation_Sheet: pd.DataFrame,
    sr_mapping_sheet: pd.DataFrame,
    per_unit_assessable_value_df: pd.DataFrame,
    lookup_summary_df: pd.DataFrame,
) -> tuple:
    """Optimized calculation sheet with vectorized operations"""
    
    print("Creating Calculation Sheet...")
    
    if export_df.empty:
        return pd.DataFrame(), pd.DataFrame()
    
    # Build lookup dictionary once
    export_dbki_map = build_export_to_dbki_map(dbk1_df)
    
    # Create lookup dictionary for assessable values
    lookup_dict = lookup_summary_df.set_index("DESCRIPTION").to_dict('index')
    
    final_rows = []
    unfullfilled_rows = []
    sr_no_counter = 1
    
    # Get unique invoices
    invoice_list = export_df['INVOICE NO'].dropna().astype(str).str.strip()
    invoice_list = invoice_list[invoice_list != ''].unique()
    
    for invoice in invoice_list:
        current_invoice_rows = export_df[export_df['INVOICE NO'] == invoice]
        if current_invoice_rows.empty:
            continue
        
        first_row_data = current_invoice_rows.iloc[0]
        
        for _, row in current_invoice_rows.iterrows():
            export_qty = pd.to_numeric(row.get("QTY(Nos)", 0), errors="coerce")
            export_qty = 0 if pd.isna(export_qty) else export_qty
            
            # First row
            first_row = {
                'SR No': sr_no_counter,
                'Seq': row.get("SR"),
                'Invoice No': first_row_data.get("INVOICE NO", ""),
                'Invoice Date': first_row_data.get("Invoice Date", ""),
                'Shipping Bill No': first_row_data.get("SB No", ""),
                'Shipping Bill Date': first_row_data.get("SB Date", ""),
                'LEO Date': first_row_data.get("LEO  Date", ""),
                'PART NUMBER': row.get("Part Number of Export Product", ""),
                'NAME OF THE EXPORT PRODUCT': first_row_data.get("DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL", ""),
                'EXPORT  PRODUCT QTY (NOS)': export_qty,
                'NET WEIGHT OF EXPORT PRODUCT (KGS)': export_qty,
                'DBK I/II REFERENCE': '-',
            }
            
            final_rows.append(first_row)
            sr_no_counter += 1
            
            current_part_no = first_row['PART NUMBER']
            dbk1_rows = export_dbki_map.get(current_part_no, pd.DataFrame())
            
            ASSESSABLE_VALUE_TOTAL_ROW = 0
            CIF_VALUE_TOTAL_ROW = 0
            DRAWBACK_AMT__TOTAL_ROW = 0
            
            # Process DBK rows
            for _, dbk_row in dbk1_rows.iterrows():
                gross_per_unit = pd.to_numeric(dbk_row.get('Gross Qty Required'), errors="coerce") or 0
                TOTAL_GROSS_QTY_REQD = export_qty * gross_per_unit
                
                desc = str(dbk_row.get('Name of the material /component', '')).strip().lower()
                
                # Fast lookup using dictionary
                lookup_data = lookup_dict.get(desc, {})
                CUSTOMS_DUTY_PER_UNIT = lookup_data.get("Custom Duty Per Unit", 0)
                ASSESSABLE_VALUE_PER_UNIT = lookup_data.get("PER  UNIT A. VALUE (Rs.)", 0)
                
                ASSESSABLE_VALUE_TOTAL = ASSESSABLE_VALUE_PER_UNIT * TOTAL_GROSS_QTY_REQD
                CIF_VALUE_TOTAL = (ASSESSABLE_VALUE_TOTAL / 110) * 100
                DRAWBACK_AMT = CUSTOMS_DUTY_PER_UNIT * TOTAL_GROSS_QTY_REQD if TOTAL_GROSS_QTY_REQD else 0
                
                cal_row = {
                    'SR No': sr_no_counter,
                    "Description of the product": dbk_row.get('Name of the material /component'),
                    "TECHNICAL CHARACTERISTICS": dbk_row.get('Technical characteristic'),
                    'PART NUMBER': dbk_row.get('part no'),
                    'Unit': dbk_row.get('UQC'),
                    "WHETHER IMPORTEDOR INDIGENOUS": dbk_row.get('whether imported or indigenous'),
                    "GROSS QTY. REQD. Per Unit": gross_per_unit,
                    'TOTAL GROSS QTY REQD': TOTAL_GROSS_QTY_REQD,
                    'NET WEIGHT OF EXPORT PRODUCT (KGS)': export_qty,
                    'DBK I/II REFERENCE': '-',
                    'CUSTOMS DUTY PER UNIT   (Rs.)': CUSTOMS_DUTY_PER_UNIT,
                    'ASSESS-ABLE VALUE PER UNIT (Rs.)': ASSESSABLE_VALUE_PER_UNIT,
                    'FOB VALUE OF EXPORT PRODUCT  (Rs.)': '-',
                    'ASSESSABLE VALUE TOTAL (Rs.)': ASSESSABLE_VALUE_TOTAL,
                    'CIF VALUE TOTAL (Rs.)': CIF_VALUE_TOTAL,
                    'VALUE ADDITION  (%)': '-',
                    'DRAW-BACK    AMT.  TOTAL (Rs.)': DRAWBACK_AMT,
                    'BRAND RATE  OF DRAW BACK (%)': '-',
                    '4/5th AMT  OF BRAND RATE (Rs.)': '-',
                    'ALL INDUSTRY RATE OF DRAWBACK  2%': '-'
                }
                
                ASSESSABLE_VALUE_TOTAL_ROW += ASSESSABLE_VALUE_TOTAL
                CIF_VALUE_TOTAL_ROW += CIF_VALUE_TOTAL
                DRAWBACK_AMT__TOTAL_ROW += DRAWBACK_AMT
                
                final_rows.append(cal_row)
                sr_no_counter += 1
            
            # Total row
            FOB_VALUE = pd.to_numeric(first_row_data.get("FOB VALUE as per SB (Rs)", 0), errors="coerce") or 0
            VALUE_ADDITION = ((FOB_VALUE - CIF_VALUE_TOTAL_ROW) / CIF_VALUE_TOTAL_ROW * 100) if CIF_VALUE_TOTAL_ROW else 0
            
            total_row = {
                'SR No': sr_no_counter,
                'Seq': 'TOTAL',
                'Shipping Bill No': first_row_data.get("SB No", ""),
                'PART NUMBER': current_part_no,
                'NET WEIGHT OF EXPORT PRODUCT (KGS)': first_row_data.get("NET Wt", ""),
                'FOB VALUE OF EXPORT PRODUCT  (Rs.)': FOB_VALUE,
                'ASSESSABLE VALUE TOTAL (Rs.)': ASSESSABLE_VALUE_TOTAL_ROW,
                'CIF VALUE TOTAL (Rs.)': CIF_VALUE_TOTAL_ROW,
                'VALUE ADDITION  (%)': VALUE_ADDITION,
                'DRAW-BACK    AMT.  TOTAL (Rs.)': DRAWBACK_AMT__TOTAL_ROW,
                'BRAND RATE  OF DRAW BACK (%)': (DRAWBACK_AMT__TOTAL_ROW / FOB_VALUE) if FOB_VALUE else 0,
                '4/5th AMT  OF BRAND RATE (Rs.)': DRAWBACK_AMT__TOTAL_ROW * 0.8,
                'ALL INDUSTRY RATE OF DRAWBACK  2%': FOB_VALUE * 0.02
            }
            
            if DRAWBACK_AMT__TOTAL_ROW * 0.8 < FOB_VALUE * 0.02:
                unfullfilled_rows.append({
                    'SR No': row.get("SR"),
                    'PART NUMBER': row.get("Part Number of Export Product")
                })
            
            final_rows.append(total_row)
            sr_no_counter += 1
    
    columns = [
        'SR No', "Seq", "Invoice No", "Invoice Date", "Shipping Bill No", "Shipping Bill Date", "LEO Date",
        "Description of the product", "TECHNICAL CHARACTERISTICS", "NAME OF THE EXPORT PRODUCT",
        "PART NUMBER", "WHETHER IMPORTEDOR INDIGENOUS", "Unit", "GROSS QTY. REQD. Per Unit",
        "EXPORT  PRODUCT QTY (NOS)", "NET WEIGHT OF EXPORT PRODUCT (KGS)", "TOTAL GROSS QTY REQD",
        'DBK I/II REFERENCE', 'CUSTOMS DUTY PER UNIT   (Rs.)',
        'ASSESS-ABLE VALUE PER UNIT (Rs.)', 'FOB VALUE OF EXPORT PRODUCT  (Rs.)',
        'ASSESSABLE VALUE TOTAL (Rs.)', 'CIF VALUE TOTAL (Rs.)',
        'VALUE ADDITION  (%)', 'DRAW-BACK    AMT.  TOTAL (Rs.)',
        'BRAND RATE  OF DRAW BACK (%)', '4/5th AMT  OF BRAND RATE (Rs.)',
        'ALL INDUSTRY RATE OF DRAWBACK  2%'
    ]
    
    calculation_df = pd.DataFrame(final_rows, columns=columns)
    unfullfilled_df = pd.DataFrame(unfullfilled_rows)
    
    print("Calculation sheet created")
    return calculation_df, unfullfilled_df

# ============= Remaining Helper Functions =============

def create_dbk3_sheet(company_name, company_address, brand_rate, plant_code, month_display,
                      product_description, commencement_date, place_left, place_right, current_date):
    
    columns = [
        "SR. NO.", "DESCRIPTION", "TECHNICAL CHARACT- ERISTICS", "S.NO. IN DBK I STATE- MENT",
        "UNIT", "QUANTITY PURCHASED", "ASSES- SABLE VALUE (RS.)", "C. EXCISE TARIFF HEADING NO.",
        "EFFECTIVE RATE OF DUTY (%)", "BASIC EXCISE DUTY PAID", "EDU. CESS", "HIGHER EDU CESS",
        "ADDNL DUTY", "TOTAL DUTY", "NAME AND ADDRESS OF SUPPLIER", "GATE PASS NO AND DATE",
        "IS ASSES- SMENT OF DUTY FINAL ?", "Remarks per Unit(KG) Duty (RS)", "ASSASS- ABLE VALUE PER UNIT(KGS) (Rs)"]
    
    col_numbers = ["1", "2", "3", "4", "4A", "5", "6", "7", "8", "9A", "9B", "9C", "9D", "9E", "10", "11", "12", "13", "14"]
    nil_row = ["NIL"] * 19
    
    data = [col_numbers, nil_row]
    df = pd.DataFrame(data, columns=columns)
    
    df.attrs['company_name'] = company_name
    df.attrs['company_address'] = company_address
    df.attrs['title'] = f"STATEMENT - DBK - III - BRAND RATE-{brand_rate} {plant_code}-{month_display}"
    df.attrs['description'] = f"Materials / Components of Indian origin obtained by the manufacturer during the period commencing three months prior to the date of shipment / first shipment upto the date of application for manufacture of products: - {product_description}"
    df.attrs['commencement'] = f"COMMENCEMENT DATE: {commencement_date}"
    df.attrs['place_left'] = place_left
    df.attrs['place_right'] = place_right
    df.attrs['current_date'] = current_date
    df.attrs['sheet_type'] = 'DBK-3'
    
    return df

def create_dbk3a_sheet(company_name, company_address, brand_rate, plant_code, month_display,
                       product_description, commencement_date, place_left, place_right, current_date):
    
    columns = [
        "SR. NO.", "DESCRIPTION", "TECHNICAL CHARACT- ERISTICS", "S.NO. IN DBK I STATE- MENT",
        "UNIT", "QUANTITY PURCHASED ORIGINALLY", "ASSES- SABLE VALUE (RS.)", "C. EXCISE TARIFF HEADING NO.",
        "EFFECTIVE RATE OF DUTY (%)", "BASIC EXCISE DUTY", "EDU. CESS", "HIGHER EDU CESS",
        "ADDNL DUTY", "TOTAL DUTY", "NAME AND ADDRESS OF SUPPLIER", "GATE PASS NO AND DATE",
        "IS ASSES- SMENT OF DUTY FINAL ?", "STOCK AS ON", "Remarks per Unit(KGS) Duty(Rs)", "ASSASSABLE VALUE UNIT(KGS) RS"
    ]
    
    col_numbers = ["1", "2", "3", "4", "4A", "5", "6", "7", "8", "9A", "9B", "9C", "9D", "9E", "10", "11", "12", "13", "14", "15"]
    nil_row = ["NIL"] * 20
    
    data = [col_numbers, nil_row]
    df = pd.DataFrame(data, columns=columns)
    
    df.attrs['company_name'] = company_name
    df.attrs['company_address'] = company_address
    df.attrs['title'] = f"STATEMENT - DBK - IIIA - BRAND RATE-{brand_rate} {plant_code}-{month_display}"
    df.attrs['description'] = f"Details of procurements relating to stocks of indigenous materials as on commencement date (the date three months prior to the date of shipment / first shipment) based on FIFO principle, required for the manufacture of products: {product_description}"
    df.attrs['place_left'] = place_left
    df.attrs['place_right'] = place_right
    df.attrs['current_date'] = current_date
    df.attrs['sheet_type'] = 'DBK-3A'
    
    return df

def format_dbk3_sheets_ws(ws, df):
    ws.delete_rows(1, ws.max_row)
    ws["A1"] = df.attrs.get("company_name", "")
    ws["A2"] = df.attrs.get("company_address", "")
    ws["A4"] = df.attrs.get("title", "")
    
    for col, name in enumerate(df.columns, 1):
        ws.cell(row=8, column=col, value=name)
    
    for r, row in enumerate(df.itertuples(index=False), 9):
        for c, val in enumerate(row, 1):
            ws.cell(row=r, column=c, value=val)

def build_export_to_dbki_map(dbk1_df: pd.DataFrame) -> dict:
    export_map = {}
    current_export = None
    
    for _, row in dbk1_df.iterrows():
        sr = str(row['Sr No']).strip().lower()
        
        if sr == 'export product':
            current_export = str(row['part no']).strip()
            export_map[current_export] = []
        else:
            if current_export is not None:
                export_map[current_export].append(row)
    
    for k in export_map:
        export_map[k] = pd.DataFrame(export_map[k])
    
    return export_map

def deleteUnfullFilledrows(processed_sb: pd.DataFrame, unfullfilled_df: pd.DataFrame) -> pd.DataFrame:
    sb = processed_sb.copy()
    un_df = unfullfilled_df.copy()
    
    delete_sr_list = un_df['SR No'].tolist()
    new_sb = sb[~sb['SR'].isin(delete_sr_list)].copy()
    new_sb['SR'] = range(1, len(new_sb) + 1)
    new_sb = new_sb[['SR'] + [col for col in new_sb.columns if col != 'SR']]
    
    return new_sb

def add_sheet_header_ws(ws, title, config):
    max_col = ws.max_column
    
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=max_col)
    
    ws["A1"] = config.get("company", "")
    ws["A2"] = config.get("office_address", "")
    ws["A4"] = title
    
    ws["A1"].font = Font(size=14, bold=True)
    ws["A4"].font = Font(size=11, bold=True)

def set_border(cell, top=None, bottom=None, left=None, right=None):
    cell.border = Border(
        top=top or cell.border.top,
        bottom=bottom or cell.border.bottom,
        left=left or cell.border.left,
        right=right or cell.border.right
    )

def style_table_body_ws(ws, start_row=9):
    last_row = ws.max_row
    last_col = ws.max_column
    
    header_font = Font(size=10, bold=True)
    body_font = Font(size=10)
    header_fill = PatternFill("solid", "D9E1F2")
    body_fill = PatternFill("solid", "BDD7EE")
    thin = Side(style="thin")
    medium = Side(style="medium")
    thin_border = Border(thin, thin, thin, thin)
    
    for col in range(1, last_col + 1):
        c = ws.cell(row=start_row, column=col)
        c.font = header_font
        c.fill = header_fill
        c.border = thin_border
        c.alignment = Alignment(horizontal="center", vertical="center")
    
    for row in range(start_row + 1, last_row + 1):
        for col in range(1, last_col + 1):
            c = ws.cell(row=row, column=col)
            c.font = body_font
            c.fill = body_fill
            c.border = thin_border
            c.alignment = Alignment(horizontal="left", vertical="center")
    
    for col in range(1, last_col + 1):
        set_border(ws.cell(start_row, col), top=medium)
        set_border(ws.cell(last_row, col), bottom=medium)
    
    for row in range(start_row, last_row + 1):
        set_border(ws.cell(row, 1), left=medium)
        set_border(ws.cell(row, last_col), right=medium)

def add_sheet_footer_ws(ws, config):
    row = ws.max_row + 4
    max_col = ws.max_column
    date = config.get("date") or datetime.today().strftime("%d/%m/%Y")
    
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    ws.merge_cells(start_row=row, start_column=max_col-3, end_row=row, end_column=max_col)
    
    ws.cell(row=row, column=1, value=f"Place: {config.get('Application_Place','')}")
    ws.cell(row=row+1, column=1, value=f"Date: {date}")
    
    ws.cell(row=row, column=max_col-3, value=config.get("company",""))
    ws.cell(row=row+1, column=max_col-3, value="Authorised Signatory")

def create_export_statement(
    sb_df: pd.DataFrame,
    config: dict,
    month: str,
    output_base: Path = Path("./data/outputs"),
    attempt: str = 'first'
) -> pd.DataFrame:
    
    if sb_df.empty:
        print(f"No SB data for {month}, skipping Export Statement.")
        return pd.DataFrame()
    
    print(f"Creating Export Statement for {month}...")
    
    output_base = Path(output_base)
    month_output_path = output_base / month
    month_output_path.mkdir(parents=True, exist_ok=True)
    
    if attempt == 'first':
        export_statement_path = month_output_path / "export-statement.xlsx"
    elif attempt == "second":
        export_statement_path = month_output_path / "export-statement-Main.xlsx"
    else:
        raise ValueError(f"Invalid attempt value: {attempt}")
    
    export_df = pd.DataFrame({
        "SR": range(1, len(sb_df) + 1),
        "INVOICE NO": sb_df.get("Invoice Number"),
        "Invoice Date": pd.to_datetime(sb_df.get("Invoice Date"), errors="coerce").dt.strftime("%d/%m/%Y"),
        "SB No": sb_df.get("SB No"),
        "SB Date": pd.to_datetime(sb_df.get("SB Date"), errors="coerce").dt.strftime("%d/%m/%Y"),
        "LEO  Date": pd.to_datetime(sb_df.get("LEO DATE"), errors="coerce").dt.strftime("%d/%m/%Y"),
        "PORT OF EXPORT": sb_df.get("Port Code"),
        "Part Number of Export Product": sb_df.get("Export Part no"),
        "DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL": sb_df.get("Description"),
        "QTY(Nos)": sb_df.get("QTY"),
        "FOB VALUE as per SB (Rs)": sb_df.get("DBK_Value"),
        "PM  VALUE as per SB (Rs)": sb_df.get("DBK_Value") * 1.1,
        "NET Wt": sb_df.get("SQC MSR"),
    })
    
    air_dbk_percent = config.get("parameters", {}).get("air_dbk_percent", 0.02)
    export_df["AIR DBK"] = sb_df.get("DBK_Value") * air_dbk_percent
    
    unique_row = pd.Series("", index=export_df.columns)
    unique_row.iloc[0] = "Unique Values"
    unique_row["SB No"] = export_df["SB No"].nunique()
    
    total_row = export_df[[
        "QTY(Nos)", "FOB VALUE as per SB (Rs)", "PM  VALUE as per SB (Rs)",
        "NET Wt", "AIR DBK"
    ]].sum().round()
    
    total_row = total_row.reindex(export_df.columns, fill_value="")
    total_row.iloc[0] = "TOTAL"
    
    empty_row = pd.Series("", index=export_df.columns)
    
    export_df = pd.concat(
        [export_df, empty_row.to_frame().T,
         unique_row.to_frame().T,
         empty_row.to_frame().T,
         total_row.to_frame().T],
        ignore_index=True
    )
    
    with pd.ExcelWriter(export_statement_path, engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name="Export Statement sheet", index=False, startrow=6)
        
        wb = writer.book
        ws = wb["Export Statement sheet"]
        
        ws.merge_cells("A1:O1")
        ws.merge_cells("A2:O2")
        ws.merge_cells("A4:O4")
        
        ws["A1"] = config.get("company", "Company Name")
        ws["A2"] = config.get("office_address", "Office Address")
        ws["A4"] = "Export Statement"
        
        ws["A1"].font = Font(size=14, bold=True)
        ws["A2"].font = Font(size=10)
        ws["A4"].font = Font(size=10, bold=True)
        
        for cell in ["A1", "A2", "A4"]:
            ws[cell].alignment = Alignment(horizontal="center")
    
    print(f"Export Statement created: {len(export_df)} rows")
    return export_df

def create_bom_working(export_df: pd.DataFrame, bom_file: str, bom_sheet: str, config: dict, month: str) -> tuple:
    print(f"Creating BOM Working for {month}...")
    
    df_test = pd.read_excel(bom_file, sheet_name=bom_sheet, header=None, nrows=20)
    header_row = None
    for row_idx in range(20):
        row = df_test.iloc[row_idx]
        if any('parent' in str(val).lower() for val in row if pd.notna(val)):
            header_row = row_idx
            break
    if header_row is None:
        header_row = 0
    
    bom_df = pd.read_excel(bom_file, sheet_name=bom_sheet, engine='openpyxl', header=header_row)
    bom_df.columns = bom_df.columns.str.strip()
    bom_df = bom_df.dropna(how='all')
    
    parent_col = None
    for col in bom_df.columns:
        if str(col).lower().strip() == 'parent':
            parent_col = col
            break
    
    if parent_col is None:
        raise KeyError("'parent' column not found in BOM")
    
    base_dir = Path("./data/outputs")
    month_dir = base_dir / month
    month_dir.mkdir(parents=True, exist_ok=True)
    file_path = month_dir / "bom-working-file.xlsx"
    
    columns = [
        "Sr No", "Name of the material /component", "part no", "Qty",
        "Technical characteristic", "whether imported or indigenous", "UQC",
        "Gross Qty Required", "Recoverable Wastage", "Irrecoverable Wastage",
        "Per Unit Wastage", "ByProduct Qty", "ByProduct Price",
        "Net Qty", "Remarks", "Export quantity"
    ]
    
    bom_working_df = pd.DataFrame(columns=columns)
    unique_export_parts = export_df['Part Number of Export Product'].dropna().unique()
    
    dbk_counter = 1
    for product in unique_export_parts:
        product_rows = export_df[export_df['Part Number of Export Product'] == product]
        product_bom = bom_df[bom_df[parent_col] == product]
        
        if len(product_bom) > 0:
            export_row = {
                "Sr No": "Export Product",
                "Name of the material /component": product_rows.iloc[0].get(
                    "DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL", ""
                ),
                "part no": product,
                "Export quantity": product_rows["QTY(Nos)"].sum(),
                'Qty': product_rows.iloc[0].get("QTY(Nos)", ""),
                "Technical characteristic": product_rows.iloc[0].get(
                    "DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL", ""
                ),
            }
            bom_working_df = pd.concat(
                [bom_working_df, pd.DataFrame([export_row], columns=columns)],
                ignore_index=True
            )
            
            for _, r in product_bom.iterrows():
                desc = str(r.get("child part description", "")).lower()
                if "thread" in desc or "tread" in desc:
                    continue
                
                export_qty = pd.to_numeric(export_row.get("Export quantity", 0), errors="coerce")
                num2 = pd.to_numeric(r.get("number 2", 0), errors="coerce")
                
                dbk_row = {
                    "Sr No": f"DBK-{dbk_counter}",
                    "Name of the material /component": r.get("child part description", ""),
                    "part no": r.get("Child_Part_Number", ""),
                    "Qty": r.get("BOM_Quantity", ""),
                    "Technical characteristic": r.get("child part description", ""),
                    "whether imported or indigenous": r.get("imported", ""),
                    "UQC": r.get("BOM_UOM", ""),
                    "Gross Qty Required": r.get("number 2", ""),
                    "Recoverable Wastage": r.get("1", ""),
                    "Irrecoverable Wastage": r.get("2", ""),
                    "Per Unit Wastage": r.get("3", ""),
                    "ByProduct Qty": r.get("4", ""),
                    "ByProduct Price": r.get("5", ""),
                    "Net Qty": r.get("6.00", ""),
                    "Remarks": "",
                    "Export quantity": export_qty * num2
                }
                bom_working_df = pd.concat(
                    [bom_working_df, pd.DataFrame([dbk_row], columns=columns)],
                    ignore_index=True
                )
                dbk_counter += 1
    
    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        bom_working_df.to_excel(writer, sheet_name="BOM Working Sheet", index=False, startrow=6)
    
    wb = load_workbook(file_path)
    ws = wb["BOM Working Sheet"]
    ws.merge_cells("A1:P1")
    ws.merge_cells("A2:P2")
    ws.merge_cells("A4:P4")
    ws["A1"] = config.get("company", "Company Name")
    ws["A2"] = config.get("office_address", "Office Address")
    ws["A4"] = "Bill of Materials (BOM) Working Sheet"
    ws["A1"].font = Font(size=14, bold=True)
    ws["A2"].font = Font(size=10)
    ws["A4"].font = Font(size=10, bold=True)
    for cell in ["A1", "A2", "A4"]:
        ws[cell].alignment = Alignment(horizontal="center")
    wb.save(file_path)
    wb.close()
    
    print(f"BOM Working saved: {len(bom_working_df)} rows")
    return bom_working_df, export_df

def create_dbk_statements(boe_cs_df, consumption_df, DATE, config):
    if boe_cs_df.empty:
        return pd.DataFrame(), pd.DataFrame()
    
    current_date = pd.Timestamp(DATE).normalize()
    ninety_days_ago = current_date - pd.Timedelta(days=90)
    
    desc_col = find_column(boe_cs_df, ['DESCRIPTION', 'Description'])
    qty_col = find_column(boe_cs_df, ['Stock available', 'STOCK AVAILABLE', 'QTY', 'Quantity'])
    date_col = find_column(boe_cs_df, ['B/E Date', 'BE Date', 'Date'])
    
    if not all([desc_col, qty_col, date_col]):
        raise ValueError("Required BOE columns missing")
    
    boe_cs_df = boe_cs_df.copy()
    
    boe_cs_df["B/E DATE"] = pd.to_datetime(
        boe_cs_df[date_col],
        dayfirst=True,
        errors="coerce"
    ).dt.normalize()
    
    boe_cs_df = boe_cs_df[boe_cs_df["B/E DATE"].notna()]
    
    boe_cs_df["_total_qty"] = pd.to_numeric(
        boe_cs_df[qty_col],
        errors="coerce"
    ).fillna(0)
    
    boe_cs_df["_used_qty"] = 0.0
    
    boe_cs_df["_dbk_type"] = boe_cs_df["B/E DATE"].apply(
        lambda d: "DBK2" if ninety_days_ago <= d <= current_date else "DBK2A"
    )
    
    if not consumption_df.empty:
        for _, cons in consumption_df.iterrows():
            part_no = str(cons.get("part no", "")).strip()
            desc = str(cons.get("Name of the material /component", "")).strip()
            
            required_qty = pd.to_numeric(
                cons.get("Total Export quantity", 0),
                errors="coerce"
            )
            
            if required_qty <= 0:
                continue
            
            matches = boe_cs_df[
                (boe_cs_df[desc_col].astype(str).str.contains(part_no, case=False, na=False)) |
                (boe_cs_df[desc_col].astype(str).str.contains(desc, case=False, na=False))
            ].sort_values("B/E DATE")
            
            remaining = required_qty
            
            for idx, b in matches.iterrows():
                available = b["_total_qty"] - boe_cs_df.at[idx, "_used_qty"]
                if available <= 0:
                    continue
                
                consume = min(available, remaining)
                boe_cs_df.at[idx, "_used_qty"] += consume
                remaining -= consume
                
                if remaining <= 0:
                    break
    
    dbk2_rows, dbk2a_rows = [], []
    sr2, sr2a = 1, 1
    
    for _, b in boe_cs_df.iterrows():
        b_dict = b.to_dict()
        
        if b["_used_qty"] > 0:
            b_dict["USED_QTY"] = b["_used_qty"]
        else:
            b_dict["USED_QTY"] = b["_total_qty"]
        
        mapped_row = {
            "SR. NO.": None,
            "DESCRIPTION": b_dict.get("DESCRIPTION", ""),
            "TECH. CHAR.": b_dict.get("TECH. CHAR.", ""),
            "S.NO. IN DBK I STATEMENT": b_dict.get("S.NO. IN DBK I STATEMENT", ""),
            "B/E. NO. & DT. UNDER WHICH IMPORTED": b_dict.get("B/E. NO. & DT. UNDER WHICH IMPORTED", ""),
            "B/E DATE": b_dict.get("B/E DATE", ""),
            "NAME OF CUSTOMS HOUSE": b_dict.get("NAME OF CUSTOMS HOUSE ", ""),
            "UNIT": b_dict.get("UNIT", ""),
            "QTY. IMPORTED ORIGINALY": b_dict.get("QTY. IMPORTED ORIGINALY", 0),
            "ASSES-SABLE-VALUE(RS.)": b_dict.get("ASSES-SABLE-VALUE(RS.)", 0),
            "HEADING  NO. IN CUSTOMS TARIFF ACT1975": b_dict.get("HEADING  NO. IN CUSTOMS TARIFF ACT1975", ""),
            "RATE OF DUTY (%)": b_dict.get("RATE OF DUTY (%)", ""),
            "COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER": b_dict.get("COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER", ""),
            "IS ASSESSMENT FINAL": b_dict.get("IS ASSESSMENT FINAL", ""),
            "BCD": b_dict.get("BCD", 0),
            "SWS 10%": b_dict.get("SWS 10%", 0),
            "TOTAL DUTY OF  CUSTOMS": b_dict.get("TOTAL DUTY OF  CUSTOMS", 0),
            "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY": b_dict.get("NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY", ""),
            "Stock available": b_dict["USED_QTY"],
            "Remark": ""
        }
        
        if b["_dbk_type"] == "DBK2":
            mapped_row["SR. NO."] = sr2
            dbk2_rows.append(mapped_row)
            sr2 += 1
        else:
            mapped_row["SR. NO."] = sr2a
            dbk2a_rows.append(mapped_row)
            sr2a += 1
    
    columns = [
        "SR. NO.", "DESCRIPTION", "TECH. CHAR.", "S.NO. IN DBK I STATEMENT",
        "B/E. NO. & DT. UNDER WHICH IMPORTED", "B/E DATE", "NAME OF CUSTOMS HOUSE", "UNIT",
        "QTY. IMPORTED ORIGINALY", "ASSES-SABLE-VALUE(RS.)",
        "HEADING  NO. IN CUSTOMS TARIFF ACT1975", "RATE OF DUTY (%)",
        "COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER", "IS ASSESSMENT FINAL",
        "BCD", "SWS 10%", "TOTAL DUTY OF  CUSTOMS",
        "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY",
        "Stock available", "Remark"
    ]
    
    dbk2_df = pd.DataFrame(dbk2_rows, columns=columns)
    dbk2a_df = pd.DataFrame(dbk2a_rows, columns=columns)
    
    dbk2_df["B/E DATE"] = format_date_ddmmyyyy(dbk2_df["B/E DATE"])
    dbk2a_df["B/E DATE"] = format_date_ddmmyyyy(dbk2a_df["B/E DATE"])
    
    total_boe = len(boe_cs_df)
    total_dbk = len(dbk2_df) + len(dbk2a_df)
    
    print(f"BOE rows: {total_boe}")
    print(f"DBK rows: {total_dbk}")
    
    if total_boe != total_dbk:
        raise RuntimeError("BOE and DBK row count mismatch")
    
    return dbk2_df, dbk2a_df

def create_dbk3_statements(config: dict, month: str) -> tuple:
    print(f"Creating DBK-3 and DBK-3A for {month}...")
    
    current_date = datetime.now().strftime("%d/%m/%Y")
    
    try:
        month_str = month.strip()
        for fmt in ["%B %Y", "%B-%Y", "%b %Y", "%b-%Y", "%B", "%b"]:
            try:
                parsed_month = datetime.strptime(month_str, fmt)
                print("parsed_month",parsed_month)
                if fmt in ["%B", "%b"]:
                    parsed_month = parsed_month.replace(year=datetime.now().year)
                month_display = parsed_month.strftime("%b %Y").upper()
                break
            except:
                continue
        else:
            month_display = month.upper()
    except:
        month_display = month.upper()
    
    brand_rate = config.get("brand_rate", "43")
    plant_code = config.get("plant_code", "INBD-ICD")
    product_description = config.get("product_description", "Safety Air Bags, Seat Belts & Steering Wheels")
    commencement_date = config.get("commencement_date", "01-04-2023")
    company_name = config.get("company", "Autoliv India Pvt Limited")
    company_address = config.get("office_address", "")
    place_left = config.get("place_left", "Pune")
    place_right = config.get("place_right", "Bengaluru")
    
    dbk3_df = create_dbk3_sheet(company_name, company_address, brand_rate, plant_code, 
                                 month_display, product_description, commencement_date, 
                                 place_left, place_right, current_date)
    
    dbk3a_df = create_dbk3a_sheet(company_name, company_address, brand_rate, plant_code,
                                   month_display, product_description, commencement_date,
                                   place_left, place_right, current_date)
    
    print(f"DBK-3 and DBK-3A created")
    return dbk3_df, dbk3a_df


def create_consumption_sheet(
    dbk2_df: pd.DataFrame,
    dbk2a_df: pd.DataFrame,
    consumption_pivot: pd.DataFrame,
    consumption_df_dbk: pd.DataFrame
) -> pd.DataFrame:

    print("Creating Consumption Sheet...")

    for df in [dbk2_df, dbk2a_df]:
        if "DESCRIPTION" not in df.columns:
            raise KeyError("Missing 'DESCRIPTION' column")

    dbk2_nil = dbk2_df.empty or (dbk2_df["DESCRIPTION"].astype(str).str.upper() == "NIL").all()
    dbk2a_nil = dbk2a_df.empty or (dbk2a_df["DESCRIPTION"].astype(str).str.upper() == "NIL").all()

    if dbk2_nil and not dbk2a_nil:
        all_boe = dbk2a_df.copy()
    elif dbk2a_nil and not dbk2_nil:
        all_boe = dbk2_df.copy()
    else:
        all_boe = pd.concat([dbk2_df, dbk2a_df], ignore_index=True)

    if all_boe.empty or consumption_pivot.empty:
        return pd.DataFrame()

    cs = all_boe.iloc[:-5].reset_index(drop=True)

    columns = [
        "SR. NO.","DESCRIPTION","TECH. CHAR.","S.NO. IN DBK I STATEMENT","B/E. NO. & DT. UNDER WHICH IMPORTED",
        "B/E DATE","BI No.","NAME OF CUSTOMS HOUSE","UNIT","QTY. IMPORTED ORIGINALY",
        "ASSES-SABLE-VALUE(RS.)","HEADING  NO. IN CUSTOMS TARIFF ACT1975","RATE OF DUTY (%)",
        "COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER","IS ASSESSMENT FINAL","BCD",
        "SWS 10%","TOTAL DUTY OF  CUSTOMS",
        "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY",
        "Stock available","PER UNIT (CUSTOM DUTY) (Rs.)","PER  UNIT A. VALUE (Rs.)",
        "Qty Consumed","Balance","Amt Claimed"
    ]

    final_df = pd.DataFrame(columns=columns)

    for col in columns:
        final_df[col] = cs[col] if col in cs.columns else ""

    final_df["Qty Consumed"] = 0

    if (
        "DESCRIPTION" in final_df.columns
        and "Name of the material /component" in consumption_pivot.columns
        and "Total Export quantity" in consumption_pivot.columns
    ):
        qty_lookup = (
            consumption_pivot
            .set_index("Name of the material /component")["Total Export quantity"]
            .to_dict()
        )

        for idx, row in final_df.iterrows():
            desc = str(row["DESCRIPTION"]).lower()

            for material, qty in qty_lookup.items():
                if str(material).lower() in desc:
                    final_df.at[idx, "Qty Consumed"] = qty
                    break

    numeric_cols = [
        "TOTAL DUTY OF  CUSTOMS",
        "QTY. IMPORTED ORIGINALY",
        "ASSES-SABLE-VALUE(RS.)",
        "Stock available",
        "Qty Consumed"
    ]

    for col in numeric_cols:
        if col in final_df.columns:
            final_df[col] = (
                final_df[col]
                .astype(str)
                .str.replace(",", "", regex=False)
                .str.replace("Rs.", "", regex=False)
                .str.strip()
            )
            final_df[col] = pd.to_numeric(final_df[col], errors="coerce").fillna(0)

    final_df["PER UNIT (CUSTOM DUTY) (Rs.)"] = np.where(
        final_df["QTY. IMPORTED ORIGINALY"] > 0,
        final_df["TOTAL DUTY OF  CUSTOMS"] / final_df["QTY. IMPORTED ORIGINALY"],
        0
    )

    final_df["PER  UNIT A. VALUE (Rs.)"] = np.where(
        final_df["QTY. IMPORTED ORIGINALY"] > 0,
        final_df["ASSES-SABLE-VALUE(RS.)"] / final_df["QTY. IMPORTED ORIGINALY"],
        0
    )

    for desc in final_df["DESCRIPTION"].unique():
        rows = final_df[final_df["DESCRIPTION"] == desc]
        carry = 0

        for idx in rows.index:
            stock = final_df.at[idx, "Stock available"]
            required = final_df.at[idx, "Qty Consumed"] + carry

            if required > stock:
                final_df.at[idx, "Qty Consumed"] = stock
                final_df.at[idx, "Balance"] = 0
                carry = required - stock
            else:
                final_df.at[idx, "Qty Consumed"] = required
                final_df.at[idx, "Balance"] = stock - required
                carry = 0

    final_df["Amt Claimed"] = (
        final_df["PER UNIT (CUSTOM DUTY) (Rs.)"] * final_df["Qty Consumed"]
    )

    final_df["B/E DATE"] = final_df["B/E DATE"].apply(format_date_ddmmyyyy)
    final_df["SR. NO."] = range(1, len(final_df) + 1)

    print(f"Consumption Sheet created: {len(final_df)} rows")
    return final_df

def create_calculation_sheet(
    export_df: pd.DataFrame,
    consumption_sheet: pd.DataFrame,
    dbk1_df: pd.DataFrame,
    Count_Calculation_Sheet: pd.DataFrame,
    sr_mapping_sheet: pd.DataFrame,
    per_unit_assessable_value_df: pd.DataFrame,
    lookup_summary_df: pd.DataFrame,
) -> pd.DataFrame:
    unfullfilled_df = []
    print("Creating Calculation Sheet...")

    if export_df.empty:
        return pd.DataFrame()

    export_dbki_map = build_export_to_dbki_map(dbk1_df)

    columns = [
        'SR No', "Seq", "Invoice No", "Invoice Date", "Shipping Bill No", "Shipping Bill Date", "LEO Date",
        "Description of the product", "TECHNICAL CHARACTERISTICS", "NAME OF THE EXPORT PRODUCT",
        "PART NUMBER", "WHETHER IMPORTEDOR INDIGENOUS", "Unit", "GROSS QTY. REQD. Per Unit",
        "EXPORT  PRODUCT QTY (NOS)", "NET WEIGHT OF EXPORT PRODUCT (KGS)", "TOTAL GROSS QTY REQD",
        'DBK I/II REFERENCE', 'CUSTOMS DUTY PER UNIT   (Rs.)',
        'ASSESS-ABLE VALUE PER UNIT (Rs.)', 'FOB VALUE OF EXPORT PRODUCT  (Rs.)',
        'ASSESSABLE VALUE TOTAL (Rs.)', 'CIF VALUE TOTAL (Rs.)',
        'VALUE ADDITION  (%)', 'DRAW-BACK    AMT.  TOTAL (Rs.)',
        'BRAND RATE  OF DRAW BACK (%)', '4/5th AMT  OF BRAND RATE (Rs.)',
        'ALL INDUSTRY RATE OF DRAWBACK  2%'
    ]

    final_rows = []
    unfullfilled_rows = []
    sr_no_counter = 1

    invoice_no_list = (
        export_df['INVOICE NO']
        .dropna()
        .astype(str)
        .str.strip()
        .loc[lambda x: x != ""]
        .unique()
    )

    for invoice in invoice_no_list:

        current_invoice_rows = export_df[export_df['INVOICE NO'] == invoice]
        if current_invoice_rows.empty:
            continue

        first_row_data = current_invoice_rows.iloc[0]

        for _, row in current_invoice_rows.iterrows():

            export_qty = pd.to_numeric(row.get("QTY(Nos)", 0), errors="coerce")
            export_qty = 0 if pd.isna(export_qty) else export_qty

            first_row = {
                'SR No': sr_no_counter,
                'Seq': row.get("SR"),
                'Invoice No': first_row_data.get("INVOICE NO", ""),
                'Invoice Date': first_row_data.get("Invoice Date", ""),
                'Shipping Bill No': first_row_data.get("SB No", ""),
                'Shipping Bill Date': first_row_data.get("SB Date", ""),
                'LEO Date': first_row_data.get("LEO  Date", ""),
                'PART NUMBER': row.get("Part Number of Export Product", ""),
                'NAME OF THE EXPORT PRODUCT': first_row_data.get(
                    "DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL", ""
                ),
                'EXPORT  PRODUCT QTY (NOS)': export_qty,
                'NET WEIGHT OF EXPORT PRODUCT (KGS)': export_qty,
                'DBK I/II REFERENCE': '-',
            }

            final_rows.append(first_row)
            sr_no_counter += 1

            current_part_no = first_row['PART NUMBER']
            dbk1_rows = export_dbki_map.get(current_part_no, pd.DataFrame())

            ASSESSABLE_VALUE_TOTAL_ROW = 0
            CIF_VALUE_TOTAL_ROW = 0
            DRAWBACK_AMT__TOTAL_ROW = 0

            for _, dbk_row in dbk1_rows.iterrows():

                gross_per_unit = pd.to_numeric(dbk_row.get('Gross Qty Required'), errors="coerce")
                gross_per_unit = 0 if pd.isna(gross_per_unit) else gross_per_unit

                TOTAL_GROSS_QTY_REQD = export_qty * gross_per_unit

                desc = dbk_row.get('Name of the material /component')
                desc_clean = str(desc).strip().lower()

                matched_row = lookup_summary_df[
                    lookup_summary_df["DESCRIPTION"]
                    .astype(str).str.strip().str.lower() == desc_clean
                ]

                CUSTOMS_DUTY_PER_UNIT = (
                    matched_row["Custom Duty Per Unit"].iloc[0]
                    if not matched_row.empty else 0
                )

                ASSESSABLE_VALUE_PER_UNIT = (
                    matched_row["PER  UNIT A. VALUE (Rs.)"].iloc[0]
                    if not matched_row.empty else 0
                )

                ASSESSABLE_VALUE_TOTAL = ASSESSABLE_VALUE_PER_UNIT * TOTAL_GROSS_QTY_REQD
                CIF_VALUE_TOTAL = (ASSESSABLE_VALUE_TOTAL/110) *100

                DRAWBACK_AMT = (
                    CUSTOMS_DUTY_PER_UNIT * TOTAL_GROSS_QTY_REQD
                    if TOTAL_GROSS_QTY_REQD not in [0, None, np.nan]
                    else 0
                )

                cal_row = {
                    'SR No': sr_no_counter,
                    "Description of the product": desc,
                    "TECHNICAL CHARACTERISTICS": dbk_row.get('Technical characteristic'),
                    'PART NUMBER': dbk_row.get('part no'),
                    'Unit': dbk_row.get('UQC'),
                    "WHETHER IMPORTEDOR INDIGENOUS": dbk_row.get('whether imported or indigenous'),
                    "GROSS QTY. REQD. Per Unit": gross_per_unit,
                    'TOTAL GROSS QTY REQD': TOTAL_GROSS_QTY_REQD,
                    'NET WEIGHT OF EXPORT PRODUCT (KGS)': export_qty,
                    'DBK I/II REFERENCE': '-',
                    'CUSTOMS DUTY PER UNIT   (Rs.)': CUSTOMS_DUTY_PER_UNIT,
                    'ASSESS-ABLE VALUE PER UNIT (Rs.)': ASSESSABLE_VALUE_PER_UNIT,
                    'FOB VALUE OF EXPORT PRODUCT  (Rs.)': '-',
                    'ASSESSABLE VALUE TOTAL (Rs.)': ASSESSABLE_VALUE_TOTAL,
                    'CIF VALUE TOTAL (Rs.)': CIF_VALUE_TOTAL,
                    'VALUE ADDITION  (%)': '-',
                    'DRAW-BACK    AMT.  TOTAL (Rs.)': DRAWBACK_AMT,
                    'BRAND RATE  OF DRAW BACK (%)': '-',
                    '4/5th AMT  OF BRAND RATE (Rs.)': '-',
                    'ALL INDUSTRY RATE OF DRAWBACK  2%': '-'
                }

                ASSESSABLE_VALUE_TOTAL_ROW += ASSESSABLE_VALUE_TOTAL
                CIF_VALUE_TOTAL_ROW += CIF_VALUE_TOTAL
                DRAWBACK_AMT__TOTAL_ROW += DRAWBACK_AMT

                final_rows.append(cal_row)
                sr_no_counter += 1

            FOB_VALUE_OF_EXPORT_PRODUCT = pd.to_numeric(
                first_row_data.get("FOB VALUE as per SB (Rs)", 0), errors="coerce"
            )

            VALUE_ADDITION = (
                ((FOB_VALUE_OF_EXPORT_PRODUCT - CIF_VALUE_TOTAL_ROW) / CIF_VALUE_TOTAL_ROW * 100)
                if CIF_VALUE_TOTAL_ROW not in [0, None, np.nan]
                else 0
            )
            filtered = export_df.loc[
                export_df['SR'] == pd.to_numeric(row['SR']),
                'FOB VALUE as per SB (Rs)'
            ]

            value = filtered.iloc[0] if not filtered.empty else 0

            total_row = {
                'SR No': sr_no_counter,
                'Seq': 'TOTAL',
                'Shipping Bill No': first_row_data.get("SB No", ""),
                'PART NUMBER': current_part_no,
                'NET WEIGHT OF EXPORT PRODUCT (KGS)': first_row_data.get("NET Wt", ""),

                'FOB VALUE OF EXPORT PRODUCT  (Rs.)': value,
                'ASSESSABLE VALUE TOTAL (Rs.)': ASSESSABLE_VALUE_TOTAL_ROW,
                'CIF VALUE TOTAL (Rs.)': CIF_VALUE_TOTAL_ROW,
                'VALUE ADDITION  (%)': VALUE_ADDITION,
                'DRAW-BACK    AMT.  TOTAL (Rs.)': DRAWBACK_AMT__TOTAL_ROW,
                'BRAND RATE  OF DRAW BACK (%)': (
                    DRAWBACK_AMT__TOTAL_ROW / FOB_VALUE_OF_EXPORT_PRODUCT
                    if FOB_VALUE_OF_EXPORT_PRODUCT not in [0, None, np.nan]
                    else 0
                ),
                '4/5th AMT  OF BRAND RATE (Rs.)': DRAWBACK_AMT__TOTAL_ROW * 0.8,
                'ALL INDUSTRY RATE OF DRAWBACK  2%': FOB_VALUE_OF_EXPORT_PRODUCT * 0.02
            }
           
            if DRAWBACK_AMT__TOTAL_ROW * 0.8 < FOB_VALUE_OF_EXPORT_PRODUCT * 0.02:
                unfullfilled_rows.append({
                    'SR No': row.get("SR"),
                    'PART NUMBER': row.get("Part Number of Export Product")
                })
                unfullfilled_df = pd.DataFrame(unfullfilled_rows)
            final_rows.append(total_row)
            sr_no_counter += 1

    calculation_df = pd.DataFrame(final_rows, columns=columns)

    print("FINAL STRUCTURED DATAFRAME READY")
    return calculation_df,unfullfilled_df

def create_annexures(export_df: pd.DataFrame, calc_df: pd.DataFrame) -> tuple:
    print("Creating Annexures...")

    annexure_inv = export_df.iloc[:-4].copy()
    calc_df = calc_df.copy()

    annexure_inv.columns = annexure_inv.columns.str.strip()
    calc_df.columns = calc_df.columns.str.strip()


    if 'Seq' in calc_df.columns and 'Invoice No' in calc_df.columns:
        drawback_totals = calc_df[calc_df['Seq'].str.upper() == 'TOTAL'][[
            'Invoice No', 'DRAW-BACK    AMT.  TOTAL (Rs.)'
        ]]
        drawback_lookup = drawback_totals.set_index('Invoice No')['DRAW-BACK    AMT.  TOTAL (Rs.)'].to_dict()
    else:
        drawback_lookup = {}


    annexure_inv['TOTAL DRAWBACK CLAIM (Rs.)'] = annexure_inv['INVOICE NO'].map(drawback_lookup).fillna(0)

    columns = [
        'SR No.', 'Invoice No', 'Invoice Date', 'SB Number', 'SB Date', 'LEO Date',
        'PORT OF EXPORT', 'Part Number of Export Product',
        'Description of Product as per SB', 'Qty (Nos)',
        'TOTAL DRAWBACK CLAIM  (Rs.)', 'REMARK'
    ]

    DRAWBACK_CLAIM_INVOICE_DF = pd.DataFrame(columns=columns)

    if not annexure_inv.empty:
        DRAWBACK_CLAIM_INVOICE_DF['SR No.'] = annexure_inv['SR']
        DRAWBACK_CLAIM_INVOICE_DF['Invoice No'] = annexure_inv['INVOICE NO']
        DRAWBACK_CLAIM_INVOICE_DF['Invoice Date'] = annexure_inv['Invoice Date']
        DRAWBACK_CLAIM_INVOICE_DF['SB Number'] = annexure_inv['SB No']
        DRAWBACK_CLAIM_INVOICE_DF['SB Date'] = annexure_inv['SB Date']
        DRAWBACK_CLAIM_INVOICE_DF['LEO Date'] = annexure_inv['LEO  Date']
        DRAWBACK_CLAIM_INVOICE_DF['PORT OF EXPORT'] = annexure_inv['PORT OF EXPORT']
        DRAWBACK_CLAIM_INVOICE_DF['Part Number of Export Product'] = annexure_inv['Part Number of Export Product']
        DRAWBACK_CLAIM_INVOICE_DF['Description of Product as per SB'] = annexure_inv['DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL']
        DRAWBACK_CLAIM_INVOICE_DF['Qty (Nos)'] = annexure_inv['QTY(Nos)']
        
        calc_df = calc_df.reset_index(drop=True)

        calc_df['Seq'] = calc_df['Seq'].astype(str).str.strip().str.upper()
        calc_df['DRAW-BACK    AMT.  TOTAL (Rs.)'] = pd.to_numeric(
            calc_df['DRAW-BACK    AMT.  TOTAL (Rs.)'],
            errors='coerce'
        )

        sr_to_total = {}

        seq_series = calc_df['Seq']

        for idx, val in seq_series.items():
            if val.isdigit():
                sr = int(val)

                for j in range(idx + 1, len(seq_series)):
                    if seq_series[j] == 'TOTAL':
                        sr_to_total[sr] = calc_df.loc[
                            j, 'DRAW-BACK    AMT.  TOTAL (Rs.)'
                        ]
                        break
        DRAWBACK_CLAIM_INVOICE_DF['TOTAL DRAWBACK CLAIM  (Rs.)'] = (
            annexure_inv['SR']
            .map(sr_to_total)
            .fillna(0)
        )
        DRAWBACK_CLAIM_INVOICE_DF['REMARK'] = '-'

    numeric_cols = ['QTY(Nos)', 'FOB VALUE as per SB (Rs)', 'PM  VALUE as per SB (Rs)']
    br_and_drawback_df_pivot = DRAWBACK_CLAIM_INVOICE_DF.groupby('SB Number', as_index=False).agg({
        'TOTAL DRAWBACK CLAIM  (Rs.)': 'sum'
    })

    for c in numeric_cols:
        annexure_inv[c] = annexure_inv[c].replace(r'^\s*$', pd.NA, regex=True)
        annexure_inv[c] = pd.to_numeric(annexure_inv[c], errors='coerce')

    annexure_inv_clean = annexure_inv.dropna(subset=numeric_cols, how='all')


    annexure_sb = (
        annexure_inv_clean
        .groupby(['SB No', 'SB Date', 'LEO  Date', 'PORT OF EXPORT'], as_index=False)
        .agg({
            'QTY(Nos)': 'sum',
            'FOB VALUE as per SB (Rs)': 'sum',
            'PM  VALUE as per SB (Rs)': 'sum',
        })
    )

    annexure_sb['33% PMV'] = annexure_sb['PM  VALUE as per SB (Rs)'] / 3
    annexure_sb['AIR'] = annexure_sb['FOB VALUE as per SB (Rs)'] * 0.02
    total_rows = calc_df[calc_df['Seq'].str.upper() == 'TOTAL']
    total_rows = total_rows.reset_index(drop=True)
    annexure_sb['Brand Rate'] = br_and_drawback_df_pivot['TOTAL DRAWBACK CLAIM  (Rs.)']
    annexure_sb['4/5 of Br Rate'] = annexure_sb['Brand Rate'] * 0.8
    annexure_sb['Net DBK'] = annexure_sb['Brand Rate'] - annexure_sb['AIR']
    annexure_sb['Rule 7'] = np.where(annexure_sb['4/5 of Br Rate'] > annexure_sb['AIR'], 'Fullfilled', 'Unfullfilled')

    value_addition_sb = (
        calc_df
        .groupby('Shipping Bill No', as_index=False)
        .agg({
            "FOB VALUE OF EXPORT PRODUCT  (Rs.)": "sum",
            "CIF VALUE TOTAL (Rs.)": "sum",
        })
    )

    value_addition_sb["FOB VALUE OF EXPORT PRODUCT  (Rs.)"] = pd.to_numeric(
        value_addition_sb["FOB VALUE OF EXPORT PRODUCT  (Rs.)"],
        errors="coerce"
    )

    value_addition_sb["CIF VALUE TOTAL (Rs.)"] = pd.to_numeric(
        value_addition_sb["CIF VALUE TOTAL (Rs.)"],
        errors="coerce"
    )

    value_addition_sb["VA"] = np.where(
        value_addition_sb["CIF VALUE TOTAL (Rs.)"] > 0,
        (
            (value_addition_sb["FOB VALUE OF EXPORT PRODUCT  (Rs.)"]
            - value_addition_sb["CIF VALUE TOTAL (Rs.)"])
            / value_addition_sb["CIF VALUE TOTAL (Rs.)"]
        ) * 100,
        0
    )

    value_addition_sb["VA"] = value_addition_sb["VA"].round(2)

    value_addition_sb["Application NO"] = ""

    value_addition_sb = value_addition_sb.rename(columns={
        "Shipping Bill No": "SB",
        "FOB VALUE OF EXPORT PRODUCT  (Rs.)": "FOB",
        "CIF VALUE TOTAL (Rs.)": "CIF"
    })

    value_addition_sb["SR No"] = range(1, len(value_addition_sb) + 1)

    value_addition_sb = value_addition_sb[
        ['SR No', 'Application NO', 'SB', 'FOB', 'CIF', 'VA']
    ]

    return DRAWBACK_CLAIM_INVOICE_DF, annexure_sb, value_addition_sb,br_and_drawback_df_pivot


def mainFunction(sb: pd.DataFrame):

    print("=" * 50)

    config = load_config("config.yaml")

    datasets = read_input_files(Path("./data/inputs"), config)
    months = config.get("months", [])

    for i, month in enumerate(months):
        print(f"\n📅 Processing {month}")
        print("-" * 30)

        month_data = datasets.get(month, {})
        output_datasets = {}

        sb_df = sb.copy()
        current_esr_df = month_data.get("export_sales", pd.DataFrame())
        boe_df = month_data.get("boe", pd.DataFrame())
        boe_cs_df = month_data.get("boe_cs", pd.DataFrame())

        

        previous_month = months[i + 1] if i + 1 < len(months) else None
        previous_month_data = datasets.get(previous_month, {}) if previous_month else {}
        previous_esr_df = previous_month_data.get("export_sales", pd.DataFrame())

        if sb_df.empty:
            continue

        processed_sb = process_sb_data(sb_df)
        FIRST_LEO_DATE = processed_sb['LEO DATE'].min()

        month_output = Path("./data/outputs") / month
        month_output.mkdir(parents=True, exist_ok=True)

        processed_sb.to_excel(
            month_output / "Data for DBK Main.xlsx",
            sheet_name="Data For DBK",
            index=False
        )
        export_statement = create_export_statement_main(processed_sb, config, month)
        output_datasets["Export Statement"] = export_statement

        bom_file_path = f"./data/inputs/{month}/BOMWORKING.xlsx"

        bom_working_df, _ = create_bom_working(
            export_statement,
            bom_file=bom_file_path,
            bom_sheet="BOM",
            config=config,
            month=month
        )

        output_datasets["BOM"] = bom_working_df
        output_datasets["DBK-1"] = bom_working_df

        if (
            not bom_working_df.empty
            and "part no" in bom_working_df.columns
            and "Export quantity" in bom_working_df.columns
        ):
            dbk_items = bom_working_df[
                ~bom_working_df['Sr No'].astype(str).str.contains(
                    'Export Product', na=False
                )
            ]

            consumption_df = (
                dbk_items.groupby(
                    ["part no", "Name of the material /component"],
                    as_index=False
                )["Export quantity"]
                .sum()
                .rename(columns={"Export quantity": "Total Export quantity"})
            )

            consumption_df_dbk = (
                dbk_items.groupby(
                    ["Sr No", "part no", "Name of the material /component"],
                    as_index=False
                )["Export quantity"]
                .sum()
                .rename(columns={"Export quantity": "Total Export quantity"})
            )

            output_datasets["Consumption Pivot"] = consumption_df
            output_datasets["Consumption Pivot DBK"] = consumption_df_dbk

        else:
            consumption_df = pd.DataFrame(
                columns=["part no",
                         "Name of the material /component",
                         "Total Export quantity"]
            )

            consumption_df_dbk = pd.DataFrame(
                columns=["Sr No",
                         "part no",
                         "Name of the material /component",
                         "Total Export quantity"]
            )

            output_datasets["Consumption Pivot"] = consumption_df
            output_datasets["Consumption Pivot DBK"] = consumption_df_dbk

        dbk2, dbk2a = create_dbk_statements_90days(
            boe_cs_df=boe_cs_df,
            consumption_df=consumption_df,
            DATE=FIRST_LEO_DATE,
            config=config
        )
        output_datasets["DBK-2"] = dbk2
        output_datasets["DBK-2A"] = dbk2a

        dbk3, dbk3a = create_dbk3_statements(config=config, month=month)
        output_datasets["DBK-3"] = dbk3
        output_datasets["DBK-3A"] = dbk3a

        consumption_sheet = create_consumption_sheet(
            dbk2,
            dbk2a,
            consumption_df,
            consumption_df_dbk
        )

        output_datasets["Consumption Sheet"] = consumption_sheet

        count_calculation_sheet = []
        sr_mapping_sheet = []

        export_part_no_list = export_statement[
            'Part Number of Export Product'
        ].dropna().unique()

        for item in export_part_no_list:

            filtered_rows = export_statement[
                export_statement['Part Number of Export Product'] == item
            ]

            count = len(filtered_rows)

            count_calculation_sheet.append({
                'Export Part Number': item,
                'Count': count
            })

            for sr in filtered_rows['SR']:
                sr_mapping_sheet.append({
                    'Export Part Number': item,
                    'SR': sr
                })

        count_calculation_sheet = pd.DataFrame(count_calculation_sheet)
        sr_mapping_sheet = pd.DataFrame(sr_mapping_sheet)

        output_datasets['Count Calculation Sheet'] = count_calculation_sheet
        output_datasets['SR Mapping Sheet'] = sr_mapping_sheet

        required_cols = [
            "DESCRIPTION",
            "Qty Consumed",
            "Amt Claimed",
            "PER  UNIT A. VALUE (Rs.)"
        ]

        per_unit_assessable_value_df = consumption_sheet[required_cols].copy()
        output_datasets['Per Unit Assessable Value'] = per_unit_assessable_value_df

        lookup_summary_df = (
            consumption_sheet
            .groupby("DESCRIPTION", as_index=False)
            .agg({
                "Qty Consumed": "sum",
                "Amt Claimed": "sum",
                "PER  UNIT A. VALUE (Rs.)": "sum"
            })
        )

        lookup_summary_df["Custom Duty Per Unit"] = (
            lookup_summary_df["Amt Claimed"]
            / lookup_summary_df["Qty Consumed"]
        )

        lookup_summary_df["Custom Duty Per Unit"] = (
            lookup_summary_df["Custom Duty Per Unit"]
            .replace([np.inf, -np.inf], 0)
            .fillna(0)
        )


        per_unit_ass_value_df = []

        consumption_df = consumption_sheet.copy()

        for _, row in consumption_df.iterrows():
            per_unit_ass_value_df.append({
                "DESCRIPTION": row["DESCRIPTION"],
                "Qty Consumed": row["Qty Consumed"],
                "Amt Claimed": row["Amt Claimed"],
                "PER  UNIT A. VALUE (Rs.)": row["PER  UNIT A. VALUE (Rs.)"],
            })

        per_unit_ass_value_df = pd.DataFrame(per_unit_ass_value_df)

        per_unit_df = per_unit_ass_value_df.copy()

        lookup_summary_df = (
            per_unit_df
            .groupby('DESCRIPTION', as_index=False)
            .agg({
                'Qty Consumed': 'sum',
                'Amt Claimed': 'sum',
                'PER  UNIT A. VALUE (Rs.)': 'mean'
            })
        )

        lookup_summary_df['Custom Duty Per Unit'] = (
            lookup_summary_df['Amt Claimed']
            / lookup_summary_df['Qty Consumed']
        )

        lookup_summary_df['Custom Duty Per Unit'] = (
            lookup_summary_df['Custom Duty Per Unit']
            .replace([float('inf'), -float('inf')], 0)
            .fillna(0)
        )

        output_datasets['Per Unit Lookup Summary'] = lookup_summary_df

        calculation_sheet, unfullfilled_df = create_calculation_sheet(
            export_statement,
            consumption_sheet,
            bom_working_df,
            count_calculation_sheet,
            sr_mapping_sheet,
            per_unit_assessable_value_df,
            lookup_summary_df
        )

        output_datasets["Calculation Sheet"] = calculation_sheet

        annexure_inv, annexure_sb, value_addition,br_and_drawback_df_pivot = create_annexures(export_statement, calculation_sheet)
        output_datasets["Invoice wise Annexure"] = annexure_inv
        output_datasets["SB wise Annexure"] = annexure_sb
        output_datasets["Value Addition Sheet"] = value_addition
        output_datasets["br_and_drawback_df_pivot"] = br_and_drawback_df_pivot

        save_all_outputs2(output_datasets, month, config)


def main(config: dict,datasets:dict,months:dict,version:int):

    for i, month in enumerate(months):
        print(f"\nProcessing {month}")
        print("-" * 30)
        
        month_data = datasets.get(month, {})
        output_datasets = {}
        
        sb_df = month_data.get("sb", pd.DataFrame())
        current_esr_df = month_data.get("export_sales", pd.DataFrame())
        boe_df = month_data.get("boe", pd.DataFrame())
        boe_cs_df = month_data.get("boe_cs", pd.DataFrame())
        
        previous_month = months[i + 1] if i + 1 < len(months) else None
        previous_month_data = datasets.get(previous_month, {}) if previous_month else {}
        previous_esr_df = previous_month_data.get("export_sales", pd.DataFrame())
        
        if sb_df.empty:
            print(f"No SB data for {month}, skipping...")
            continue
        
        if (version == 1):
            processed_sb = process_sb_data(sb_df, current_esr_df, previous_esr_df, config, month,1)
        elif (version == 2 or version == 3):
            processed_sb = process_sb_data(sb_df, current_esr_df, previous_esr_df, config, month,2)
        else: 
            print("Shipping Bill Not Processed, give correct version No")
            break

        processed_sb['LEO DATE'] = pd.to_datetime(processed_sb['LEO DATE'])
        FIRST_LEO_DATE = processed_sb['LEO DATE'].min()
        month_output = Path("./data/outputs") / month
        month_output.mkdir(parents=True, exist_ok=True)
        processed_sb.to_excel(month_output / "Data for DBK.xlsx", sheet_name="Data For DBK", index=False)
        print(f"Saved Data for DBK")
    
        # ===== STEP 16-19: Create Export Statement =====
        export_statement = create_export_statement(processed_sb, config, month,'first')
        output_datasets["Export Statement"] = export_statement
        
        # # ===== STEP 20-42: Create BOM Working and DBK-1 =====
        bom_file_path = f"./data/inputs/{month}/BOMWORKING.xlsx"
        bom_working_df, _ = create_bom_working(
            export_statement,
            bom_file=bom_file_path,
            bom_sheet="BOM",
            config=config,
            month=month
        )
        output_datasets["BOM"] = bom_working_df
        output_datasets["DBK-1"] = bom_working_df
        
        # # ===== STEP 43-47: Create Consumption Pivot =====
        if (
            not bom_working_df.empty
            and "part no" in bom_working_df.columns
            and "Export quantity" in bom_working_df.columns
        ):
            dbk_items = bom_working_df[~bom_working_df['Sr No'].astype(str).str.contains('Export Product', na=False)]

            consumption_df = (
                dbk_items.groupby(["part no", "Name of the material /component"], as_index=False)["Export quantity"]
                .sum()
                .rename(columns={"Export quantity": "Total Export quantity"})
            )
            consumption_df_dbk = (
                dbk_items.groupby(["Sr No","part no", "Name of the material /component"], as_index=False)["Export quantity"]
                .sum()
                .rename(columns={"Export quantity": "Total Export quantity"})
            )
            output_datasets["Consumption Pivot"] = consumption_df
            output_datasets["Consumption Pivot DBK"] = consumption_df_dbk
            print(f"Created consumption pivot: {len(consumption_df)} rows")
            print(f"Created Consumption Pivot DBK: {len(consumption_df_dbk)} rows")
        else:
            consumption_df = pd.DataFrame(
                columns=["part no", "Name of the material /component", "Total Export quantity"]
            )
            consumption_df_dbk = pd.DataFrame(
                columns=["Sr No","part no", "Name of the material /component","Total Export quantity"]
            )
            output_datasets["Consumption Pivot"] = consumption_df
            output_datasets["Consumption Pivot DBK"] = consumption_df_dbk
        
        # # ===== STEP 48-51: Create DBK-2 and DBK-2A =====
        N90DAYS = FIRST_LEO_DATE - pd.Timedelta(days=90)
        if version == 1 or version == 2:        
            dbk2, dbk2a = create_dbk_statements(
                boe_cs_df=boe_df,
                consumption_df=consumption_df,
                DATE=FIRST_LEO_DATE,
                config=config
            )
        elif version == 3:
            dbk2, dbk2a = create_dbk_statements(
                boe_cs_df=boe_cs_df,
                consumption_df=consumption_df,
                DATE=FIRST_LEO_DATE,
                config=config
            )
        output_datasets["DBK-2"] = dbk2
        output_datasets["DBK-2A"] = dbk2a
        
        # # ===== Create DBK-3 and DBK-3A =====
        dbk3, dbk3a = create_dbk3_statements(config=config, month=month)
        output_datasets["DBK-3"] = dbk3
        output_datasets["DBK-3A"] = dbk3a
        
        # # ===== STEP 52-54: Create Consumption Sheet =====
        consumption_sheet = create_consumption_sheet(dbk2, dbk2a, consumption_df,consumption_df_dbk)
        output_datasets["Consumption Sheet"] = consumption_sheet

        # Create Backworking Sheets 
        count_calculation_sheet = []
        sr_mapping_sheet = []

        export_part_no_list = export_statement['Part Number of Export Product'].dropna().unique()

        for item in export_part_no_list:
            
            filtered_rows = export_statement[
                export_statement['Part Number of Export Product'] == item
            ]

            count = len(filtered_rows)

            count_calculation_sheet.append({
                'Export Part Number': item,
                'Count': count
            })

            for sr in filtered_rows['SR']:
                sr_mapping_sheet.append({
                    'Export Part Number': item,
                    'SR': sr
                })

        count_calculation_sheet = pd.DataFrame(count_calculation_sheet)
        sr_mapping_sheet = pd.DataFrame(sr_mapping_sheet)

        output_datasets['Count Calculation Sheet'] = count_calculation_sheet
        output_datasets['SR Mapping Sheet'] = sr_mapping_sheet

        
        #creating backworking sheets using Consumption sheet

        required_cols = [
            "DESCRIPTION",
            "Qty Consumed",
            "Amt Claimed",
            "PER  UNIT A. VALUE (Rs.)"
        ]

        # Create Sheet 1
        per_unit_assessable_value_df = consumption_sheet[required_cols].copy()

        #Store in output
        output_datasets['Per Unit Assessable Value'] = per_unit_assessable_value_df

        print("Per Unit Assessable Value Sheet Created")
        print(per_unit_assessable_value_df)

        lookup_summary_df = (
            consumption_sheet
            .groupby("DESCRIPTION", as_index=False)
            .agg({
                "Qty Consumed": "sum",
                "Amt Claimed": "sum",
                "PER  UNIT A. VALUE (Rs.)": "sum"
            })
        )

        lookup_summary_df["Custom Duty Per Unit"] = (
            lookup_summary_df["Amt Claimed"] / lookup_summary_df["Qty Consumed"]
        )

        lookup_summary_df["Custom Duty Per Unit"] = (
            lookup_summary_df["Custom Duty Per Unit"]
            .replace([np.inf, -np.inf], 0)
            .fillna(0)
        )

        output_datasets['Per Unit Lookup Summary'] = lookup_summary_df

        print("✅ Per Unit Lookup Summary Sheet Created")
        print(lookup_summary_df)


        per_unit_ass_value_df = []

        consumption_df = consumption_sheet.copy()

        for _, row in consumption_df.iterrows():
            per_unit_ass_value_df.append({
                "DESCRIPTION": row["DESCRIPTION"],
                "Qty Consumed": row["Qty Consumed"],
                "Amt Claimed": row["Amt Claimed"],
                "PER  UNIT A. VALUE (Rs.)": row["PER  UNIT A. VALUE (Rs.)"],
            })

        per_unit_ass_value_df = pd.DataFrame(per_unit_ass_value_df)

        print('per_unit_ass_value_df')
        print(per_unit_ass_value_df)


        per_unit_df = per_unit_ass_value_df.copy()

        lookup_summary_df = (
            per_unit_df
            .groupby('DESCRIPTION', as_index=False)
            .agg({
                'Qty Consumed': 'sum',
                'Amt Claimed': 'sum',
                'PER  UNIT A. VALUE (Rs.)': 'mean'
            })
        )

        #Add NEW calculated column: Custom Duty Per Unit
        lookup_summary_df['Custom Duty Per Unit'] = (
            lookup_summary_df['Amt Claimed'] / lookup_summary_df['Qty Consumed']
        )

        # Handle divide by zero safely
        lookup_summary_df['Custom Duty Per Unit'] = lookup_summary_df['Custom Duty Per Unit'].replace([float('inf'), -float('inf')], 0).fillna(0)

        # Store output
        output_datasets['Per Unit Lookup Summary'] = lookup_summary_df
        
        
        # STEP 55-71: Create Calculation Sheet 
        calculation_sheet, unfullfilled_df = create_calculation_sheet(export_statement, consumption_sheet, bom_working_df,count_calculation_sheet,sr_mapping_sheet,per_unit_assessable_value_df,lookup_summary_df)
        output_datasets["Calculation Sheet"] = calculation_sheet
        output_datasets['unfullfilled_df'] = unfullfilled_df

        new_shiping_bill = deleteUnfullFilledrows(processed_sb, unfullfilled_df)

        output_datasets['new_shiping_bill'] = new_shiping_bill

        annexure_inv, annexure_sb, value_addition,tf = create_annexures(export_statement, calculation_sheet)
        output_datasets["Invoice wise Annexure"] = annexure_inv
        output_datasets["SB wise Annexure"] = annexure_sb
        output_datasets["Value Addition Sheet"] = value_addition
        output_datasets["tf"] = tf
        mainFunction(new_shiping_bill)
        
        print(f"\nOutput datasets summary for {month}:")
        for sheet_name, df in output_datasets.items():
            print(f"   - {sheet_name}: {len(df)} rows")
        
        
        print("FIRST_LEO_DATE",FIRST_LEO_DATE)
        print("90 Days",N90DAYS)
        
        save_all_outputs(output_datasets, month, config)
      
        
        print(f"Completed processing for {month}")
    
    print("\nAll months processed successfully!")
    print("=" * 50)


print("Welcome to Brand Rate Application By Optitaxs !!!\n")
config = load_config("config.yaml")   
datasets = read_input_files(Path("./data/inputs"), config)
months = config.get("months", [])

while True:
    print("Choose Any Option From Below:- ")
    print("A) Generate Application (Using SB - automatically generate Export Statement & Data for DBK)")
    print("B) Generate Application (By Giving the SB & Bill Of Entries)")
    print("C) Generate Application (By Giving the SB & Consumption Mapping)")
    print("D) Exit\n")
    print("-"*50)
    choise = input("Enter Your Choise: ")
    match(choise):
        case 'a':
            main(config,datasets,months,1)
        case 'b':
            main(config,datasets,months,2)
        case 'c':
            main(config,datasets,months,3)
        case 'd':
            print("Exiting the program, thanks for Using this software !!!!\n")
            exit()
        case _:
            print("Choose Correct Option\n\n\n")
    