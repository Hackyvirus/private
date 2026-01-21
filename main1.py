import yaml
import pandas as pd
from pathlib import Path
import numpy as np
import warnings
warnings.filterwarnings('ignore')
from openpyxl import load_workbook
from datetime import datetime
from dateutil.relativedelta import relativedelta
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Border, Side, Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from pathlib import Path
import pandas as pd

def load_config(config_path: str = "config.yaml") -> dict:
    """Load YAML config file."""
    with open(config_path, "r") as f:
        return yaml.safe_load(f)

def format_date_ddmmyyyy(value):
    try:
        return pd.to_datetime(value).strftime("%d/%m/%Y")
    except:
        return ""
   
def read_input_files(base_dir: Path, config: dict) -> dict:
    """
    Reads input files for all months specified in config.
    Returns nested dict: datasets[month][name] = DataFrame
    """
    datasets = {}
    months = config.get("months", [])
    print('months', months)
    
    for month in months:
        month_dir = base_dir / month
        print('month_dir', month_dir)
        month_datasets = {}
        
        for name, file_name in config["inputs"].items():
            full_path = month_dir / file_name
            print('full_path', full_path)
            if full_path.exists():
                try:
                    if file_name.lower().endswith(('.xlsx', '.xls')):
                        try:
                            df = pd.read_excel(full_path, engine='openpyxl')
                        except Exception as e:
                            print(f"⚠️ openpyxl failed for {file_name}, retrying with xlrd...")
                            df = pd.read_excel(full_path, engine='xlrd')
                    else:
                        continue
                    month_datasets[name] = df
                    print(f"✅ Loaded {name} ({month}): {full_path.name}")
                except Exception as e:
                    print(f"❌ Failed to load {full_path.name}: {e}")
            else:
                print(f"⚠️ Missing file ({month}): {full_path}")
        
        datasets[month] = month_datasets
    
    return datasets

def map_plant(address: str) -> str:
    """Map exporter address to plant code based on location."""
    if pd.isna(address):
        return None
    
    addr = str(address).strip().lower()
    
    if "badli" in addr:
        return "INBD"
    elif "mysore" in addr or "kadakola" in addr:
        return "AIX"
    elif "bengaluru" in addr or "bangalore" in addr or "north yelahanka" in addr or "northyelahanka" in addr:
        return "AIB"
    
    return None

def find_column(df: pd.DataFrame, keywords: list, exact_match: str = None) -> str:
    """Find column by keywords or exact match."""
    if exact_match and exact_match in df.columns:
        return exact_match
    
    for col in df.columns:
        col_lower = col.lower().strip()
        for keyword in keywords:
            if keyword.lower() in col_lower:
                return col
    return None

def process_sb_data(sb_df: pd.DataFrame, current_esr_df: pd.DataFrame, pre_esr_df: pd.DataFrame, config: dict, month: str) -> pd.DataFrame:
    """Process Shipping Bill data according to steps 1-15."""
    if sb_df.empty:
        print("⚠️ SB DataFrame is empty!")
        return sb_df
    
    print(f"Processing SB data for {month}...")
    sb_df = sb_df.copy()
    print('sb_dfsb_df',sb_df.columns)
    column_mapping = {
    "Filename": "Filename",
    "SB No": "SB No",
    "SB Date": "SB Date",
    'Export Part no':'Export Part no.',
    "Port Code": "Port Code",
    "INVOICE Dt.(REF)": "Invoice Date",
    "ASSESS": "Assess",
    "EXMN": "Examination",
    "MEIS": "MEIS",
    "DBK": "DBK",
    "RODTP": "RODTP",
    "DFRC": "DFRC",
    "LUT": "LUT",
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
    "FOB (INR)": "FOB",
    "FREIGHT(INR)(VALU SUMMA)": "FREIGHT",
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
    "INV S.No": "Invoice SNO",
    "ItemSNo": "Item SNO",
    "HS CD": "HSN",
    "DESCRIPTION": "Description",
    "QUANTITY(ITEM DETAILS)": "QTY",
    "UQC(ITEM DETAILS)": "Unit",
    "RATE": "Rate",
    "VALUE(F/C)": "Extended Value",
    "SCHCOD": "Scheme Code",
    "SCHEME DESCRIPTION": "Scheme Description",
    "EXPQTY(AA / DFIA LICENCE DETAILS)": "Exp QTY",
    "EXPUQC(AA / DFIA LICENCE DETAILS)": "UQC",
    "EXP FOB VALUE(AA / DFIA LICENCE DETAILS)": "FOB Value(Licence Details)",
    "DBK SNO(DRAWBACK & ROSL CLAIM)": "DBK_SNo",
    "QTY/WT(DRAWBACK & ROSL CLAIM)": "QTY_WT",
    "VALUE(DRAWBACK & ROSL CLAIM)": "DBK_Value",
    "DBK RATE(DRAWBACK & ROSL CLAIM)": "DBK_Rate",
    "DBK AMT(DRAWBACK & ROSL CLAIM)": "DBK_Amt",
    "LEO Date(PROCESS DETAILS)": "LEO DATE",
    "PMV": "PMV",
    "SQC MSR": "SQC MSR",    
    }
    sb_df = sb_df[list(column_mapping.keys())].rename(columns=column_mapping)
    final_columns = list(column_mapping.values())
    sb_df = sb_df[final_columns]

    
    # Step 4: Add Plant column
    # if 'Plant' not in sb_df.columns:
    #     sb_df.insert(0, 'Plant', '')
    #     print("Step 4) Plant Column Added")
    
    # Step 5: Map plants
    # address_col = find_column(sb_df, ['Exporter Address'])
    # if address_col:
    #     sb_df['Plant'] = sb_df[address_col].apply(map_plant)
    #     print(f"Step 5) Mapped plants using column: {address_col}")
    
    # Step 7: Apply filters
    scheme_col = find_column(sb_df, ['Scheme Code'])
    if scheme_col:
        valid_schemes = config["filter_conditions"].get("scheme_codes", [19, 43])
        sb_df = sb_df[sb_df[scheme_col].isin(valid_schemes)]
        print(f"Step 7A) Applied scheme code filter: {len(sb_df)} rows remaining")
    
    dbk_col = find_column(sb_df, ['DBK_SNo'])
    if dbk_col:
        mask = (sb_df[dbk_col].astype(str).str.startswith('9807') & 
                sb_df[dbk_col].astype(str).str.endswith('B'))
        sb_df = sb_df[mask]
        print(f"Step 7B) Applied DBK_SNo filter: {len(sb_df)} rows remaining")
    
    # Step 8-10: Create unique keys
    # if 'Unique' not in sb_df.columns:
    #     sb_df['Unique'] = ''
    # if 'Export Item No.' not in sb_df.columns:
    # sb_df['Export Item No.'] = ''
    
    # invoice_col = find_column(sb_df, ['Invoice Number'])
    # item_col = find_column(sb_df, ['Item SNO'])
    
    # if invoice_col and item_col:
    #     sb_df['Unique'] = sb_df[invoice_col].astype(str) + sb_df[item_col].astype(str)
    #     print(f"Step 10) Created unique key")
    
    # Step 12-13: Map Export Item No.
    # if not current_esr_df.empty and not pre_esr_df.empty:
    #     esr_invoice_col = find_column(current_esr_df, ['Invoice Number'])
    #     esr_item_col = find_column(current_esr_df, ['Sequence'])
    #     pre_esr_invoice_col = find_column(pre_esr_df, ['Invoice Number'])
    #     pre_esr_item_col = find_column(pre_esr_df, ['Sequence'])

        # if esr_invoice_col and esr_item_col:
        #     current_esr_df['Unique'] = (
        #         current_esr_df[esr_invoice_col].astype(str) +
        #         current_esr_df[esr_item_col].astype(str)
        #     )

        # if pre_esr_invoice_col and pre_esr_item_col:
        #     pre_esr_df['Unique'] = (
        #         pre_esr_df[pre_esr_invoice_col].astype(str) +
        #         pre_esr_df[pre_esr_item_col].astype(str)
        #     )

        # item_code_col = find_column(current_esr_df, ['Item Code'])
        # pre_item_code_col = find_column(pre_esr_df, ['Item Code'])

        # if item_code_col and 'Unique' in current_esr_df.columns:
        #     lookup_dict = current_esr_df.set_index('Unique')[item_code_col].to_dict()
            # sb_df['Export Item No.'] = sb_df['Unique'].map(lookup_dict)
            # print("✅ Step 13A: Added 'Export Item No.' from CURRENT ESR")

        # if pre_item_code_col and 'Unique' in pre_esr_df.columns:
        #     lookup_dict_prev = pre_esr_df.set_index('Unique')[pre_item_code_col].to_dict()
            # sb_df['Export Item No.'] = sb_df['Export Item No.'].fillna(
            #     sb_df['Unique'].map(lookup_dict_prev)
            # )
            # print("✅ Step 13B: Filled missing 'Export Item No.' from PREVIOUS ESR")
    
    # Step 14: Remove development items
    # if 'Export Item No.' in sb_df.columns:
    #     initial_count = len(sb_df)
    #     sb_df = sb_df[~sb_df['Export Item No.'].astype(str).str.startswith('I')]
    #     removed_count = initial_count - len(sb_df)
    #     print(f"Step 14) Removed {removed_count} development items")
    
    # Step 15: Count BR applications
    # if 'Plant' in sb_df.columns and 'Port Code' in sb_df.columns:
        # result = (
        #     sb_df[sb_df['Plant'].isin(['INBD', 'AIB', 'AIX'])]
        #     .groupby('Plant')['Port Code']
        #     .nunique()
        #     .reset_index(name='Unique_PortCode_Count')
        # )
        # print(f"\n✅ Total BR Applications required: {result['Unique_PortCode_Count'].sum()}")
    
    return sb_df

def create_export_statement(sb_df: pd.DataFrame, config: dict, month: str, output_base: Path = Path("./data/outputs")) -> pd.DataFrame:
    """Create Export Statement (Steps 16-19)"""
    if sb_df.empty:
        print(f"⚠️ No SB data for {month}, skipping Export Statement.")
        return pd.DataFrame()

    print(f"📋 Creating Export Statement for {month}...")

    month_output_path = output_base / month
    month_output_path.mkdir(parents=True, exist_ok=True)
    export_statement_path = month_output_path / "export-statement.xlsx"

    # Create structure
    export_statement_sheet = pd.DataFrame(columns=[
        'SR', 'INVOICE NO', 'Invoice Date', 'SB No', 'SB Date', 'LEO  Date',
        'PORT OF EXPORT', 'Part Number of Export Product',
        'DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL',
        'QTY(Nos)', 'FOB VALUE as per SB (Rs)', 'PM  VALUE as per SB (Rs)',
        'NET Wt', 'AIR DBK'
    ])

    with pd.ExcelWriter(export_statement_path, mode="w", engine="openpyxl") as writer:
        export_statement_sheet.to_excel(writer, sheet_name="Export Statement sheet", index=False, startrow=6)

    # Add header
    wb = load_workbook(export_statement_path)
    ws = wb['Export Statement sheet']
    ws.merge_cells("A1:O1")
    ws.merge_cells("A2:O2")
    ws.merge_cells("A4:O4")
    ws['A1'] = config.get('company', 'Company Name')
    ws['A2'] = config.get('office_address', 'Office Address')
    ws['A4'] = 'Export Statement'
    ws['A1'].font = Font(size=14, bold=True)
    ws['A2'].font = Font(size=10)
    ws['A4'].font = Font(size=10, bold=True)
    for cell in ['A1', 'A2', 'A4']:
        ws[cell].alignment = Alignment(horizontal='center')
    wb.save(export_statement_path)
    wb.close()

    # Fill data
    export_df = pd.read_excel(export_statement_path, engine='openpyxl', header=6)
    export_df["INVOICE NO"] = sb_df.get("Invoice Number")
    export_df["Invoice Date"] = pd.to_datetime(sb_df.get("Invoice Date"), errors="coerce").dt.strftime("%d/%m/%Y")
    export_df["SB No"] = sb_df.get("SB No")
    export_df["SB Date"] = pd.to_datetime(sb_df.get("SB Date"), errors="coerce").dt.strftime("%d/%m/%Y")
    export_df["LEO  Date"] = pd.to_datetime(sb_df.get("LEO DATE"), errors="coerce").dt.strftime("%d/%m/%Y")
    export_df["PORT OF EXPORT"] = sb_df.get("Port Code")
    export_df["Part Number of Export Product"] = sb_df.get("Export Part no.")
    export_df["DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL"] = sb_df.get("Description")
    export_df["QTY(Nos)"] = sb_df.get("QTY")
    export_df["FOB VALUE as per SB (Rs)"] = sb_df.get("DBK_Value")
    export_df["PM  VALUE as per SB (Rs)"] = sb_df.get("PMV")
    export_df["NET Wt"] = sb_df.get("SQC MSR")

    # Step 18: Calculated columns
    air_dbk_percent = config.get("parameters", {}).get("air_dbk_percent", 0.02)
    export_df["AIR DBK"] = np.ceil(export_df["FOB VALUE as per SB (Rs)"].astype(float) * air_dbk_percent)
    export_df["Total Shipment"] = export_df.groupby("Part Number of Export Product")["QTY(Nos)"].transform("sum")
    export_df.dropna(subset=["Part Number of Export Product"], inplace=True)
    export_df["SR"] = range(1, len(export_df) + 1)

    with pd.ExcelWriter(export_statement_path, mode="a", if_sheet_exists="overlay", engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name="Export Statement sheet", index=False, startrow=6)

    print(f"✅ Export Statement created: {len(export_df)} rows")
    return export_df

def create_bom_working(export_df: pd.DataFrame, bom_file: str, bom_sheet: str, config: dict, month: str) -> tuple:
    """Create BOM Working file (Steps 20-42)"""
    print(f"🔧 Creating BOM Working for {month}...")

    # Read BOM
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

    # Create output directory
    base_dir = Path("./data/outputs")
    month_dir = base_dir / month
    month_dir.mkdir(parents=True, exist_ok=True)
    file_path = month_dir / "bom-working-file.xlsx"

    # Step 32-42: Build BOM working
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
            # Export product row
            export_row = {
                "Sr No": "Export Product",
                "Name of the material /component": product_rows.iloc[0].get(
                    "DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL", ""
                ),
                "part no": product,
                "Export quantity": product_rows["QTY(Nos)"].sum(),
            }
            bom_working_df = pd.concat(
                [bom_working_df, pd.DataFrame([export_row], columns=columns)],
                ignore_index=True
            )

            # BOM items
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

    # Save with header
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

    print(f"✅ BOM Working saved: {len(bom_working_df)} rows")
    return bom_working_df, export_df

def map_to_dbk_format(rows, serial_no, required_qty=0):
    """Map BOE rows to DBK format"""
    def to_float(value):
        try:
            if isinstance(value, str):
                value = value.replace(",", "").strip()
            return float(value or 0)
        except:
            return 0.0

    required_qty = to_float(required_qty)
    mapped_rows = []
    remaining_qty = required_qty

    for row in rows:
        qty_imported = to_float(row.get("QTY", row.get("Quantity", 0)))
        stock_available = qty_imported - remaining_qty
        remaining_qty -= qty_imported
        remaining_qty = max(remaining_qty, 0)

        bcd_amount = to_float(row.get("BCD Amount", 0))
        sws_10 = round(bcd_amount * 0.10, 2)
        total_duty = round(bcd_amount + sws_10, 2)

        mapped_row = {
            "SR. NO.": serial_no,
            "DESCRIPTION": row.get("Description", "") or row.get("DESCRIPTION", ""),
            "TECH. CHAR.": row.get("Description", "") or row.get("DESCRIPTION", ""),
            "S.NO. IN DBK I STATEMENT": "",
            "B/E. NO. & DT. UNDER WHICH IMPORTED": str(row.get("BE No", "")),
            "B/E DATE": row.get("BE Date", "") or row.get("BOE Date", ""),
            "NAME OF CUSTOMS HOUSE": row.get("Port code", ""),
            "UNIT": row.get("UOM", ""),
            "QTY. IMPORTED ORIGINALY": qty_imported,
            "ASSES-SABLE-VALUE(RS.)": row.get("Assesable Value", ""),
            "HEADING  NO. IN CUSTOMS TARIFF ACT1975": row.get("HSN code as per BE", ""),
            "RATE OF DUTY (%)": row.get("BCD Rate", ""),
            "COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER": str(row.get("Supplier Name And Address", "")),
            "IS ASSESSMENT FINAL": row.get("Prov/Final", ""),
            "AMOUNT  OF  DUTY PAID (Rs.)": bcd_amount,
            "BCD": bcd_amount,
            "SWS 10%": sws_10,
            "TOTAL DUTY OF  CUSTOMS": total_duty,
            "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY": row.get("LOCAL SUPPLIER", ""),
            "Stock available": qty_imported,
            "Remark": row.get("Remark", "")
        }
        mapped_rows.append(mapped_row)
        serial_no += 1

    return mapped_rows

# def create_dbk_statements(boe_df: pd.DataFrame, consumption_df: pd.DataFrame, month: str, config: dict) -> tuple:
#     """Create DBK-2 and DBK-2A (Steps 48-51)"""
#     print(f"🔍 Creating DBK-2 and DBK-2A for {month}...")

#     if consumption_df.empty or boe_df.empty:
#         print("⚠️ Consumption or BOE data is empty!")
#         return pd.DataFrame(), pd.DataFrame()

#     # Parse month
#     try:
#         month_str = month.strip()
#         for fmt in ["%B %Y", "%B-%Y", "%b %Y", "%b-%Y", "%B", "%b"]:
#             try:
#                 current_date = datetime.strptime(month_str, fmt)
#                 if fmt in ["%B", "%b"]:
#                     current_date = current_date.replace(year=datetime.now().year)
#                 break
#             except:
#                 continue
#         current_month_start = current_date.replace(day=1)
#     except Exception as e:
#         print(f"❌ Error parsing month '{month}': {e}")
#         return pd.DataFrame(), pd.DataFrame()

#     # Preprocess BOE
#     desc_col = find_column(boe_df, ['Description', 'DESCRIPTION'])
#     qty_col = find_column(boe_df, ['QTY', 'Quantity'])
#     date_col = find_column(boe_df, ['B/E Date', 'BOE Date', 'Date'])
    
#     if not all([desc_col, qty_col, date_col]):
#         print(f"❌ Missing required columns in BOE")
#         return pd.DataFrame(), pd.DataFrame()

#     boe_df = boe_df.copy()
#     boe_df['BE Date'] = pd.to_datetime(boe_df[date_col], errors='coerce', dayfirst=True)
#     boe_df = boe_df[boe_df['BE Date'].notna()]

#     # Exclude current month
#     boe_df_filtered = boe_df[boe_df['BE Date'] < current_month_start].copy()
#     print(f"📊 BOE rows (excluding current month): {len(boe_df_filtered)}")

#     dbk2_rows, dbk2a_rows = [], []
#     serial_no_dbk2 = 1
#     serial_no_dbk2a = 1

#     for idx, row in consumption_df.iterrows():
#         part_no = str(row.get('part no', '')).strip()
#         description = str(row.get('Name of the material /component', '')).strip()
#         required_qty = pd.to_numeric(row.get('Total Export quantity', 0), errors='coerce')

#         print(f"\n🔹 Processing: {part_no} | Required Qty: {required_qty}")
#         if pd.isna(required_qty) or required_qty <= 0 or not part_no:
#             continue

#         # Find matching BOE
#         matching_boe = boe_df_filtered[
#             (boe_df_filtered[desc_col].astype(str).str.contains(part_no, case=False, na=False)) |
#             (boe_df_filtered[desc_col].astype(str).str.contains(description, case=False, na=False) if description else False)
#         ].copy()
        
#         if matching_boe.empty:
#             print(f"⚠️ No matching BOE entries found for {part_no}")
#             continue

#         matching_boe = matching_boe.sort_values('BE Date')

#         # Select rows until required qty is met
#         cumulative_qty_total = 0
#         total_selected_rows = []
#         for _, boe_row in matching_boe.iterrows():
#             boe_qty = pd.to_numeric(boe_row.get(qty_col, 0), errors='coerce')
#             if pd.isna(boe_qty) or boe_qty <= 0:
#                 continue
#             total_selected_rows.append(boe_row)
           
#             cumulative_qty_total += boe_qty
#             if cumulative_qty_total >= required_qty:
#                 break
#         total_count = len(total_selected_rows)

#         # Decision: DBK-2 if ≤3 rows, DBK-2A if >3 rows
#         if total_count <= 3 and total_count > 0:
#             for boe_row in total_selected_rows:
#                 mapped_row = map_to_dbk_format([boe_row.to_dict()], serial_no_dbk2, required_qty=required_qty)
#                 serial_no_dbk2 += len(mapped_row)
#                 dbk2_rows.extend(mapped_row)
#         elif total_count > 3:
#             for boe_row in total_selected_rows:
#                 mapped_row = map_to_dbk_format([boe_row.to_dict()], serial_no_dbk2a, required_qty=required_qty)
#                 serial_no_dbk2a += len(mapped_row)
#                 dbk2a_rows.extend(mapped_row)

#     columns = [
#         "SR. NO.", "DESCRIPTION", "TECH. CHAR.", "S.NO. IN DBK I STATEMENT",
#         "B/E. NO. & DT. UNDER WHICH IMPORTED", "B/E DATE", "NAME OF CUSTOMS HOUSE", "UNIT",
#         "QTY. IMPORTED ORIGINALY", "ASSES-SABLE-VALUE(RS.)",
#         "HEADING  NO. IN CUSTOMS TARIFF ACT1975", "RATE OF DUTY (%)",
#         "COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER", "IS ASSESSMENT FINAL",
#         "AMOUNT  OF  DUTY PAID (Rs.)", "BCD", "SWS 10%", "TOTAL DUTY OF  CUSTOMS",
#         "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY",
#         "Stock available", "Remark"
#     ]

#     dbk2_df = pd.DataFrame(dbk2_rows, columns=columns) if dbk2_rows else pd.DataFrame(columns=columns)
#     dbk2a_df = pd.DataFrame(dbk2a_rows, columns=columns) if dbk2a_rows else pd.DataFrame(columns=columns)

#     print(f"✅ DBK-2: {len(dbk2_df)} rows")
#     print(f"✅ DBK-2A: {len(dbk2a_df)} rows")

#     return dbk2_df, dbk2a_df

def create_dbk_statements_90days(boe_cs_df: pd.DataFrame, consumption_df, DATE, config):

    if boe_cs_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    # -----------------------------
    # Date setup
    # -----------------------------
    current_date = pd.Timestamp(DATE).normalize()
    ninety_days_ago = current_date - pd.Timedelta(days=90)

    # -----------------------------
    # Detect required columns
    # -----------------------------
    desc_col = find_column(boe_cs_df, ['DESCRIPTION'])
    qty_col  = find_column(boe_cs_df, ['Stock available', 'STOCK AVAILABLE','QTY','Quantity'])
    date_col = find_column(boe_cs_df, ['B/E Date', 'BOE Date', 'Date'])

    if not all([desc_col, qty_col, date_col]):
        raise ValueError("Required BOE columns missing")

    boe_cs_df = boe_cs_df.copy()

    # -----------------------------
    # Normalize BOE date
    # -----------------------------
    boe_cs_df["B/E DATE"] = pd.to_datetime(
        boe_cs_df[date_col],
        dayfirst=True,
        errors="coerce"
    ).dt.normalize()

    boe_cs_df = boe_cs_df[boe_cs_df["B/E DATE"].notna()]

    # -----------------------------
    # Quantity tracking
    # -----------------------------
    boe_cs_df["_total_qty"] = pd.to_numeric(
        boe_cs_df[qty_col],
        errors="coerce"
    ).fillna(0)

    boe_cs_df["_used_qty"] = 0.0

    # -----------------------------
    # DBK classification (ONCE)
    # -----------------------------
    boe_cs_df["_dbk_type"] = boe_cs_df["B/E DATE"].apply(
        lambda d: "DBK2" if ninety_days_ago <= d <= current_date else "DBK2A"
    )

    # =========================================================
    # CONSUMPTION ALLOCATION (NO DBK ROW CREATION HERE)
    # =========================================================
    if not consumption_df.empty:

        for _, cons in consumption_df.iterrows():

            part_no = str(cons.get("part no", "")).strip()
            desc    = str(cons.get("Name of the material /component", "")).strip()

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
            "B/E. NO. & DT. UNDER WHICH IMPORTED":
                b_dict.get("B/E. NO. & DT. UNDER WHICH IMPORTED", ""),
            "B/E DATE": b_dict.get("B/E DATE", ""),
            "NAME OF CUSTOMS HOUSE": b_dict.get("NAME OF CUSTOMS HOUSE ", ""),
            "UNIT": b_dict.get("UNIT", ""),
            "QTY. IMPORTED ORIGINALY": b_dict.get("QTY. IMPORTED ORIGINALY", 0),
            "ASSES-SABLE-VALUE(RS.)": b_dict.get("ASSES-SABLE-VALUE(RS.)", 0),
            "HEADING  NO. IN CUSTOMS TARIFF ACT1975":
                b_dict.get("HEADING  NO. IN CUSTOMS TARIFF ACT1975", ""),
            "RATE OF DUTY (%)": b_dict.get("RATE OF DUTY (%)", ""),
            "COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER":
                b_dict.get("COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER", ""),
            "IS ASSESSMENT FINAL": b_dict.get("IS ASSESSMENT FINAL", ""),
            "BCD": b_dict.get("BCD", 0),
            "SWS 10%": b_dict.get("SWS 10%", 0),
            "TOTAL DUTY OF  CUSTOMS":
                b_dict.get("TOTAL DUTY OF  CUSTOMS", 0),
            "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY":
                b_dict.get(
                    "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY", ""
                ),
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
        "SR. NO.","DESCRIPTION","TECH. CHAR.","S.NO. IN DBK I STATEMENT",
        "B/E. NO. & DT. UNDER WHICH IMPORTED","B/E DATE","NAME OF CUSTOMS HOUSE","UNIT",
        "QTY. IMPORTED ORIGINALY","ASSES-SABLE-VALUE(RS.)",
        "HEADING  NO. IN CUSTOMS TARIFF ACT1975","RATE OF DUTY (%)",
        "COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER","IS ASSESSMENT FINAL",
        "BCD","SWS 10%","TOTAL DUTY OF  CUSTOMS",
        "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY",
        "Stock available","Remark"
    ]

    dbk2_df  = pd.DataFrame(dbk2_rows,  columns=columns)
    dbk2a_df = pd.DataFrame(dbk2a_rows, columns=columns)

    dbk2_df["B/E DATE"]  = dbk2_df["B/E DATE"].apply(format_date_ddmmyyyy)
    dbk2a_df["B/E DATE"] = dbk2a_df["B/E DATE"].apply(format_date_ddmmyyyy)

    total_boe = len(boe_cs_df)
    total_dbk = len(dbk2_df) + len(dbk2a_df)

    print(f"BOE rows : {total_boe}")
    print(f"DBK rows : {total_dbk}")

    if total_boe != total_dbk:
        raise RuntimeError("❌ BOE and DBK row count mismatch")

    return dbk2_df, dbk2a_df

def create_dbk3_statements(config: dict, month: str) -> tuple:
    """Create DBK-3 and DBK-3A sheets"""
    print(f"📝 Creating DBK-3 and DBK-3A for {month}...")
    
    current_date = datetime.now().strftime("%d/%m/%Y")
    
    try:
        month_str = month.strip()
        print("month str", month_str)
        for fmt in ["%B %Y", "%B-%Y", "%b %Y", "%b-%Y", "%B", "%b"]:
            try:
                parsed_month = datetime.strptime(month_str, fmt)
                print("parsed_month",parsed_month)
                if fmt in ["%B", "%b"]:
                    parsed_month = parsed_month.replace(year=datetime.now().year)
                month_display = parsed_month.strftime("%b %Y").upper()
                print("month_display",month_display)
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
    
    print(f"✅ DBK-3 and DBK-3A created")
    return dbk3_df, dbk3a_df

def create_dbk3_sheet(company_name, company_address, brand_rate, plant_code, month_display,
                      product_description, commencement_date, place_left, place_right, current_date):
    """Create DBK-3 sheet structure"""
    
    columns = [
        "SR. NO.", "DESCRIPTION", "TECHNICAL CHARACT- ERISTICS", "S.NO. IN DBK I STATE- MENT",
        "UNIT", "QUANTITY PURCHASED", "ASSES- SABLE VALUE (RS.)", "C. EXCISE TARIFF HEADING NO.",
        "EFFECTIVE RATE OF DUTY (%)", "BASIC EXCISE DUTY PAID", "EDU. CESS", "HIGHER EDU CESS",
        "ADDNL DUTY", "TOTAL DUTY", "NAME AND ADDRESS OF SUPPLIER", "GATE PASS NO AND DATE",
        "IS ASSES- SMENT OF DUTY FINAL ?", "Remarks per Unit(KG) Duty (RS)", "ASSASS- ABLE VALUE PER UNIT(KGS) (Rs)"]
    
    col_numbers = ["1", "2", "3", "4", "4A", "5", "6", "7", "8", "9A", "9B", "9C", "9D", "9E", "10", "11", "12", "13", "14"]
    nil_row = ["NIL"] * 19
    
    data = [col_numbers,nil_row]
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
    """Create DBK-3A sheet structure"""
    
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
    df.attrs['description'] = f"Details of procurements relating to stocks of indigenous materials as on commencement date {commencement_date} (the date three months prior to the date of shipment / first shipment) based on FIFO principle, required for the manufacture of products: {product_description}"
    df.attrs['place_left'] = place_left
    df.attrs['place_right'] = place_right
    df.attrs['current_date'] = current_date
    df.attrs['sheet_type'] = 'DBK-3A'
    
    return df

def format_dbk3_sheets(file_path: Path, sheet_name: str, df: pd.DataFrame):
    """Apply full styling to DBK-3 or DBK-3A sheets"""
    try:
        wb = load_workbook(file_path)
        if sheet_name not in wb.sheetnames:
            print(f"⚠️ Sheet '{sheet_name}' not found")
            wb.close()
            return

        ws = wb[sheet_name]

        # === Attributes from dataframe ===
        company_name = df.attrs.get('company_name', '')
        company_address = df.attrs.get('company_address', '')
        title = df.attrs.get('title', '')
        description = df.attrs.get('description', '')
        commencement = df.attrs.get('commencement', '')
        place_left = df.attrs.get('place_left', 'Pune')
        place_right = df.attrs.get('place_right', 'Bengaluru')
        current_date = df.attrs.get('current_date', '')

        # === Styles ===
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        bold_font = Font(bold=True, size=10)
        title_font = Font(bold=True, size=11)
        center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
        right_align = Alignment(horizontal='right', vertical='center', wrap_text=True)
        light_gray_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

        ws.delete_rows(1, ws.max_row)

        # === Header Rows ===
        ws.merge_cells('A1:T1')
        ws['A1'] = company_name
        ws['A1'].font = Font(bold=True, size=12)
        ws['A1'].alignment = center_align
        ws['A1'].border = thin_border

        ws.merge_cells('A2:T2')
        ws['A2'] = company_address
        ws['A2'].font = Font(size=9)
        ws['A2'].alignment = center_align
        ws['A2'].border = thin_border

        ws.row_dimensions[3].height = 5

        ws.merge_cells('A4:T4')
        ws['A4'] = title
        ws['A4'].font = title_font
        ws['A4'].alignment = center_align
        ws['A4'].border = thin_border

        ws.merge_cells('A5:T5')
        ws['A5'] = description
        ws['A5'].font = Font(size=9)
        ws['A5'].alignment = left_align
        ws['A5'].border = thin_border
        ws.row_dimensions[5].height = 30

        if commencement:
            ws.merge_cells('A6:T6')
            ws['A6'] = commencement
            ws['A6'].font = bold_font
            ws['A6'].alignment = left_align
            ws['A6'].border = thin_border
            header_start = 8
        else:
            header_start = 7

        ws.row_dimensions[header_start - 1].height = 10
        header_row = header_start

        # === Table Headers ===
        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=header_row, column=col_idx)
            cell.value = col_name
            cell.font = Font(bold=True, size=8)
            cell.alignment = center_align
            cell.border = thin_border
            cell.fill = light_gray_fill
            ws.column_dimensions[get_column_letter(col_idx)].width = 12

        # === Column Numbers Row ===
        for col_idx, value in enumerate(df.iloc[0], start=1):
            cell = ws.cell(row=header_row + 1, column=col_idx)
            cell.value = value
            cell.font = bold_font
            cell.alignment = center_align
            cell.border = thin_border

        # === Empty Row before NIL ===
        empty_before = header_row + 2
        for col_idx in range(1, len(df.columns) + 1):
            ws.cell(row=empty_before, column=col_idx).border = thin_border

        # === NIL Row ===
        nil_row = header_row + 3
        for col_idx, value in enumerate(df.iloc[1], start=1):
            cell = ws.cell(row=nil_row, column=col_idx)
            cell.value = value
            cell.alignment = center_align
            cell.border = thin_border

        # === Empty Row after NIL ===
        empty_after = nil_row + 1
        for col_idx in range(1, len(df.columns) + 1):
            ws.cell(row=empty_after, column=col_idx).border = thin_border

        # === Certificate Section ===
        cert_row = empty_after + 3
        ws.merge_cells(f'A{cert_row}:T{cert_row}')
        ws[f'A{cert_row}'] = "C  E  R  T  I  F  I  C  A  T  E"
        ws[f'A{cert_row}'].font = Font(bold=True, size=11)
        ws[f'A{cert_row}'].alignment = center_align

        cert_text = (
            "Certified that the particulars mentioned in this statement are correct to the best of my "
            "knowledge and belief and no claims for refund of duty in respect of any of the above "
            "mentioned materials/components procured against Gate Passes/subsidiary gate passes has "
            "been or will be lodged with the Central Excise Authorities."
        )
        ws.merge_cells(f'A{cert_row + 2}:T{cert_row + 2}')
        ws[f'A{cert_row + 2}'] = cert_text
        ws[f'A{cert_row + 2}'].font = Font(size=9)
        ws[f'A{cert_row + 2}'].alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        ws.row_dimensions[cert_row + 2].height = 40

        # === Signature Section ===
        sig_row = cert_row + 5
        ws.merge_cells(f'A{sig_row}:I{sig_row}')
        ws[f'A{sig_row}'] = "Signature and stamp of independent Chartered Accountant."
        ws[f'A{sig_row}'].font = bold_font
        ws[f'A{sig_row}'].alignment = left_align

        ws.merge_cells(f'K{sig_row}:T{sig_row}')
        ws[f'K{sig_row}'] = company_name
        ws[f'K{sig_row}'].font = bold_font
        ws[f'K{sig_row}'].alignment = Alignment(horizontal='right', vertical='center')

        ws.merge_cells(f'K{sig_row + 1}:T{sig_row + 1}')
        ws[f'K{sig_row + 1}'] = "Authorised Signatory"
        ws[f'K{cert_row}'].font = Font(bold=True, size=11)
        ws[f'K{sig_row + 1}'].alignment = center_align

        ws[f'A{sig_row + 3}'] = "Place"
        ws[f'A{sig_row + 3}'].font = bold_font
        ws[f'B{sig_row + 3}'] = place_left
        ws[f'K{sig_row + 3}'] = "Place"
        ws[f'K{sig_row + 3}'].font = bold_font
        ws[f'L{sig_row + 3}'] = place_right

        ws[f'A{sig_row + 4}'] = "Date"
        ws[f'A{sig_row + 4}'].font = bold_font
        ws[f'B{sig_row + 4}'] = current_date
        ws[f'K{sig_row + 4}'] = "Date"
        ws[f'K{sig_row + 4}'].font = bold_font
        ws[f'L{sig_row + 4}'] = current_date

        # === Final Table Borders ===
        last_row = sig_row + 4
        for row in ws.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=20):
            for cell in row:
                cell.border = thin_border

        # === Add thicker outer frame ===
        for col in range(1, 21):
            top_cell = ws.cell(row=1, column=col)
            bottom_cell = ws.cell(row=last_row, column=col)
            top_cell.border = Border(
                top=Side(style='medium'),
                left=top_cell.border.left,
                right=top_cell.border.right,
                bottom=top_cell.border.bottom
            )
            bottom_cell.border = Border(
                bottom=Side(style='medium'),
                left=bottom_cell.border.left,
                right=bottom_cell.border.right,
                top=bottom_cell.border.top
            )

        for row in range(1, last_row + 1):
            left_cell = ws.cell(row=row, column=1)
            right_cell = ws.cell(row=row, column=20)
            left_cell.border = Border(
                left=Side(style='medium'),
                top=left_cell.border.top,
                right=left_cell.border.right,
                bottom=left_cell.border.bottom
            )
            right_cell.border = Border(
                right=Side(style='medium'),
                top=right_cell.border.top,
                left=right_cell.border.left,
                bottom=right_cell.border.bottom
            )

        # === Page setup ===
        ws.print_area = f'A1:T{last_row}'
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToPage = True

        wb.save(file_path)
        wb.close()
        print(f"✨ Formatted {sheet_name} successfully!")

    except Exception as e:
        print(f"❌ Error formatting {sheet_name}: {e}")

def create_consumption_sheet(dbk2_df: pd.DataFrame, dbk2a_df: pd.DataFrame, consumption_pivot: pd.DataFrame) -> pd.DataFrame:
    """Create Consumption sheet (Steps 52-54)"""
    print("📊 Creating Consumption Sheet...")
    
    all_boe = pd.concat([dbk2_df, dbk2a_df], ignore_index=True)
    
    if all_boe.empty or consumption_pivot.empty:
        return pd.DataFrame()
    
    consumption_sheet = all_boe.copy()
    
    # Step 53: Map consumed quantity
    if 'DESCRIPTION' in consumption_sheet.columns and 'part no' in consumption_pivot.columns:
        # Create lookup from consumption pivot
        qty_lookup = consumption_pivot.set_index('part no')['Total Export quantity'].to_dict()
        
        # Map using description or part number matching
        consumption_sheet['Qty Consumed'] = 0
        for idx, row in consumption_sheet.iterrows():
            desc = str(row.get('DESCRIPTION', ''))
            for part_no, qty in qty_lookup.items():
                if part_no in desc:
                    consumption_sheet.at[idx, 'Qty Consumed'] = qty
                    break
    
    # Step 54: Calculate balanced quantity
    if 'QTY. IMPORTED ORIGINALY' in consumption_sheet.columns and 'Qty Consumed' in consumption_sheet.columns:
        consumption_sheet['Available Qty'] = consumption_sheet['QTY. IMPORTED ORIGINALY']
        consumption_sheet['Balanced'] = consumption_sheet['Available Qty'] - consumption_sheet['Qty Consumed']
    
    print(f"✅ Consumption Sheet created: {len(consumption_sheet)} rows")
    return consumption_sheet

def create_calculation_sheet(export_df: pd.DataFrame, consumption_sheet: pd.DataFrame, dbk1_df: pd.DataFrame) -> pd.DataFrame:
    """Create Calculation sheet (Steps 55-71)"""
    print("🧮 Creating Calculation Sheet...")
    
    if export_df.empty:
        return pd.DataFrame()
    
    # Step 55-56: Create count pivots
    if 'Part Number of Export Product' in export_df.columns:
        count_pivot = export_df.groupby('Part Number of Export Product').size().reset_index(name='Count')
    else:
        return pd.DataFrame()
    
    # Build calculation sheet
    calc_rows = []
    
    for _, count_row in count_pivot.iterrows():
        part_no = count_row['Part Number of Export Product']
        count = count_row['Count']
        
        # Get matching export records
        part_exports = export_df[export_df['Part Number of Export Product'] == part_no]
        
        # Add rows for each invoice
        for idx, exp_row in part_exports.iterrows():
            calc_rows.append({
                'Seq': exp_row.get('SR', 0),
                'Invoice Number': exp_row.get('INVOICE NO', ''),
                'Invoice Date': exp_row.get('Invoice Date', ''),
                'SB No': exp_row.get('SB No', ''),
                'SB Date': exp_row.get('SB Date', ''),
                'LEO Date': exp_row.get('LEO  Date', ''),
                'Part Number of Export Product': part_no,
                'DESCRIPTION': exp_row.get('DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL', ''),
                'Export Product Qty (Nos)': exp_row.get('QTY(Nos)', 0),
                'NET Wt': exp_row.get('NET Wt', 0),
                'FOB VALUE OF EXPORT PRODUCT (Rs.)': exp_row.get('FOB VALUE as per SB (Rs)', 0)
            })
        
        # Add total row
        calc_rows.append({
            'Seq': 'Total',
            'Part Number of Export Product': part_no,
            'Export Product Qty (Nos)': part_exports['QTY(Nos)'].sum(),
            'NET Wt': part_exports['NET Wt'].sum(),
            'FOB VALUE OF EXPORT PRODUCT (Rs.)': part_exports['FOB VALUE as per SB (Rs)'].sum()
        })
    
    calc_df = pd.DataFrame(calc_rows)
    
    # Steps 70-71: Add customs duty and assessable value
    if not consumption_sheet.empty and 'DESCRIPTION' in consumption_sheet.columns:
        # Create per unit duty lookup
        per_unit_pivot = consumption_sheet.groupby('DESCRIPTION').agg({
            'Qty Consumed': 'sum',
            'AMOUNT  OF  DUTY PAID (Rs.)': 'sum',
            'ASSES-SABLE-VALUE(RS.)': 'mean'
        }).reset_index()
        
        per_unit_pivot['Customs Duty Per Unit'] = (
            per_unit_pivot['AMOUNT  OF  DUTY PAID (Rs.)'] / per_unit_pivot['Qty Consumed']
        )
        
        duty_lookup = per_unit_pivot.set_index('DESCRIPTION')['Customs Duty Per Unit'].to_dict()
        assess_lookup = per_unit_pivot.set_index('DESCRIPTION')['ASSES-SABLE-VALUE(RS.)'].to_dict()
        
        calc_df['CUSTOMS DUTY PER UNIT (Rs.)'] = calc_df['DESCRIPTION'].map(duty_lookup)
        calc_df['ASSESS-ABLE VALUE PER UNIT (Rs.)'] = calc_df['DESCRIPTION'].map(assess_lookup)
        
        # Calculate total drawback
        calc_df['DRAW-BACK AMT. TOTAL (Rs.)'] = (
            calc_df['Export Product Qty (Nos)'] * calc_df['CUSTOMS DUTY PER UNIT (Rs.)']
        )
        
        # Calculate CIF value
        calc_df['CIF VALUE TOTAL (Rs.)'] = (
            calc_df['Export Product Qty (Nos)'] * calc_df['ASSESS-ABLE VALUE PER UNIT (Rs.)']
        )
    
    print(f"✅ Calculation Sheet created: {len(calc_df)} rows")
    return calc_df

def create_annexures(export_df: pd.DataFrame, calc_df: pd.DataFrame) -> tuple:
    """Create Annexure sheets (Steps 72-87)"""
    print("📎 Creating Annexures...")
    
    # Step 72-75: Invoice-wise annexure
    annexure_inv = export_df.copy()
    annexure_inv['TOTAL DRAWBACK CLAIM (Rs.)'] = 0
    
    if not calc_df.empty and 'DRAW-BACK AMT. TOTAL (Rs.)' in calc_df.columns:
        # Get total drawback per invoice
        drawback_totals = calc_df[calc_df['Seq'] == 'Total'].copy()
        if 'Invoice Number' in drawback_totals.columns:
            drawback_lookup = drawback_totals.set_index('Invoice Number')['DRAW-BACK AMT. TOTAL (Rs.)'].to_dict()
            annexure_inv['TOTAL DRAWBACK CLAIM (Rs.)'] = annexure_inv['INVOICE NO'].map(drawback_lookup)
    
    # Steps 76-81: SB-wise annexure
    if 'SB No' in annexure_inv.columns:
        annexure_sb = annexure_inv.groupby(['SB No', 'SB Date', 'LEO  Date']).agg({
            'QTY(Nos)': 'sum',
            'TOTAL DRAWBACK CLAIM (Rs.)': 'sum',
            'FOB VALUE as per SB (Rs)': 'sum'
        }).reset_index()
        
        annexure_sb.columns = ['SB No', 'SB Date', 'LEO Date', 'Qty (Nos)', 
                               'TOTAL DRAWBACK CLAIM (Rs.)', 'FOB VALUE as per SB (Rs)']
    else:
        annexure_sb = pd.DataFrame()
    
    # Steps 85-87: Value addition
    value_addition = pd.DataFrame()
    if not calc_df.empty and 'SB No' in calc_df.columns:
        va_totals = calc_df[calc_df['Seq'] == 'Total'].copy()
        
        if len(va_totals) > 0 and 'FOB VALUE OF EXPORT PRODUCT (Rs.)' in va_totals.columns:
            va_pivot = va_totals.groupby('SB No').agg({
                'FOB VALUE OF EXPORT PRODUCT (Rs.)': 'sum',
                'CIF VALUE TOTAL (Rs.)': 'sum'
            }).reset_index()
            
            va_pivot['VA%'] = ((va_pivot['FOB VALUE OF EXPORT PRODUCT (Rs.)'] - 
                               va_pivot['CIF VALUE TOTAL (Rs.)']) / 
                              va_pivot['CIF VALUE TOTAL (Rs.)']) * 100
            
            value_addition = va_pivot
    
    print(f"✅ Annexures created")
    return annexure_inv, annexure_sb, value_addition

def set_border(cell, top=None, bottom=None, left=None, right=None):
    cell.border = Border(
        top=top or cell.border.top,
        bottom=bottom or cell.border.bottom,
        left=left or cell.border.left,
        right=right or cell.border.right
    )

def add_sheet_footer(file_path, sheet_name, config):
    wb = load_workbook(file_path)
    ws = wb[sheet_name]
    

    max_col = ws.max_column
    row = ws.max_row + 4

    # -------- SAFE COLUMN LOGIC --------
    left_end = min(4, max_col)
    has_right = max_col > 4
    right_start = max_col - 3 if has_right else None
    thick = Side(style="medium")

    date_value = config.get("date") or datetime.today().strftime("%d/%m/%Y")

    bold = Font(bold=True)
    normal = Font(bold=False)

    if sheet_name == "DBK-1":

        note_text = (
            "@ Give convenient units by which goods are invoiced for export "
            "(e.g. per tonne, per dozen/Pcs., per Sq. metre etc.). Notes: "
            "1. The Units of quantity to be furnished in Col. 6 should be given "
            "in such a manner that it could be related to Statements II and III respectively. "
            "2. Maintenance stores/materials such as lubricating oil, greases, fuel etc. "
            "which are employed to run the machinery and plant should be excluded. "
            "3. The data for packing materials should be for the same unit quantity for which "
            "data for export product for raw materials and components have been given. "
            "4. Only these raw materials/components etc. to be indicated for which proof of "
            "payment of Customs/Central Excise duties is shown in DBK-II/III. "
            "Details of such inputs need not be given where no benefit of duty paid is claimed "
            "because of MODVAT or absence of proof of duty. Only a brief mention of such inputs "
            "being used would be sufficient."
        )


        ws.cell(row=row, column=1, value=note_text)
        ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=row, start_column=1, end_row=row + 4, end_column=max_col)

        for col in range(1, max_col + 1):
                cell = ws.cell(row=row, column=col)
                cell.border = Border(
                    top=thick,
                    bottom=thick,
                    left=thick,
                    right=thick
                )
        row += 7

        ws.cell(row=row, column=1, value="CERTIFICATE REQUIRED FOR DBK-I STATEMENT")
        ws.cell(row=row, column=1).font = bold
        ws.cell(row=row, column=1).alignment = Alignment(horizontal="center")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)

            cell.border = Border(
                top=thick,
                bottom=thick,
                left=thick if col == 1 else Side(style=None),
                right=thick if col == max_col else Side(style=None),
            )
        row += 2

        cert1 = (
            "I. On behalf of the applicant, I hereby certify that the materials as mentioned "
            "above are actually required and being used for production of export product."
        )

        ws.cell(row=row, column=1, value=cert1)
        ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True)
        ws.merge_cells(start_row=row, start_column=1, end_row=row , end_column=max_col)
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)

            cell.border = Border(
                top=thick,
                bottom=thick,
                left=thick if col == 1 else Side(style=None),
                right=thick if col == max_col else Side(style=None),
            )
        row += 3

        ws.cell(row=row, column=1, value=f"Place   {config.get('CA_place', '')}")
        ws.cell(row=row + 1, column=1, value=f"Date    {date_value}")
        ws.cell(row=row, column=1).font = bold
        ws.cell(row=row + 1, column=1).font = bold

        if has_right:
            ws.cell(row=row, column=right_start, value="Signature")
            ws.cell(row=row + 1, column=right_start,
                    value="Name & designation of chief executive/production incharge (with seal)")
            ws.cell(row=row, column=right_start).alignment = Alignment(horizontal="center")
            ws.cell(row=row + 1, column=right_start).alignment = Alignment(horizontal="center")

        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=left_end)
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=left_end)

        if has_right:
            ws.merge_cells(start_row=row, start_column=right_start, end_row=row, end_column=max_col)
            ws.merge_cells(start_row=row + 1, start_column=right_start, end_row=row + 1, end_column=max_col)

        row += 3

        cert2 = (
            "II. It is certified that (To be given by an independent Chartered Engineer):"
        )

        ws.cell(row=row, column=1, value=cert2)
        ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)

            cell.border = Border(
                top=thick,
                bottom=thick,
                left=thick if col == 1 else Side(style=None),
                right=thick if col == max_col else Side(style=None),
            )
        row += 2

        ws.cell(row=row, column=1, value=f"Place   {config.get('Application_Place', 'Pune')}")
        ws.cell(row=row + 1, column=1, value=f"Date:    {date_value}")
        ws.cell(row=row +4 , column=13, value=f"Name :   {config.get("Engineer_Name")}")
        ws.cell(row=row + 5, column=13, value=f"Designation:  :   {config.get("Designation")}")
        ws.cell(row=row + 6, column=13, value=f"Address:  :   {config.get("Designation_Address")}")
        ws.cell(row=row + 7, column=13, value=f"Branch of Engg.in which qualified :   {config.get("Branch")}")
        ws.cell(row=row + 8, column=13, value=f"Name & Address of the institution under which Chared. Ref No & date of Membership:   {config.get("NameAdd")}")


        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=left_end)
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=left_end)

    if sheet_name == 'DBK-2':
        ws.cell(row=row, column=1, value="CERTIFICATE REQUIRED FOR DBK-I STATEMENT")
        ws.cell(row=row, column=1).font = bold
        ws.cell(row=row, column=1).alignment = Alignment(horizontal="center")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)

            cell.border = Border(
                top=thick,
                bottom=thick,
                left=thick if col == 1 else Side(style=None),
                right=thick if col == max_col else Side(style=None),
            )

        row += 2

        cert1 = ("Certified that the particulars mentioned in this statement are correct to the best of my knowledge and belief and no claims for refund of duty in respect of any of the above-mentioned bills of entries (other than whose details are furnished) has been or will be lodged with the Customs Authorities.The various imported inputs as enumerated above in column 12 above  which are imported from our related parties (our group companies. Such Bills of Entry have been provisionally assessed as our SVB renewal applications is pending."
        )

        ws.cell(row=row, column=1, value=cert1)
        ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True)
        ws.merge_cells(start_row=row, start_column=1, end_row=row + 1, end_column=max_col)
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)

            cell.border = Border(
                top=thick,
                bottom=thick,
                left=thick if col == 1 else Side(style=None),
                right=thick if col == max_col else Side(style=None),
            )
        row += 3

        ws.cell(row=row, column=1, value='Signature & Stamp of independent Charterd Accountant/Chartered Engineer')
        ws.cell(row=row, column=1).font = bold

        row += 4

        ws.cell(row=row, column=1,value=f'Place: {config.get('CA_place')}')
        ws.cell(row=row+1, column=1,value=f'Date: {date_value}')
        ws.cell(row=row, column=1).font = bold

    if sheet_name == 'DBK-2A':
        ws.cell(row=row, column=1, value="CERTIFICATE REQUIRED FOR DBK-I STATEMENT")
        ws.cell(row=row, column=1).font = bold
        ws.cell(row=row, column=1).alignment = Alignment(horizontal="center")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)

            cell.border = Border(
                top=thick,
                bottom=thick,
                left=thick if col == 1 else Side(style=None),
                right=thick if col == max_col else Side(style=None),
            )

        row += 2

        cert1 = ("Certified that the particulars mentioned in this statement are correct to the best of my knowledge and belief and no claims for refund of duty in respect of any of the above-mentioned bills of entries (other than whose details are furnished) has been or will be lodged with the Customs Authorities.The various imported inputs as enumerated above in column 12 above  which are imported from our related parties (our group companies. Such Bills of Entry have been provisionally assessed as our SVB renewal applications is pending."
        )

        ws.cell(row=row, column=1, value=cert1)
        ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True)
        ws.merge_cells(start_row=row, start_column=1, end_row=row + 1, end_column=max_col)
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)

            cell.border = Border(
                top=thick,
                bottom=thick,
                left=thick if col == 1 else Side(style=None),
                right=thick if col == max_col else Side(style=None),
            )
        row += 3

        ws.cell(row=row, column=1, value='Signature & Stamp of independent Charterd Accountant/Chartered Engineer')
        ws.cell(row=row, column=1).font = bold

        ws.cell(row=row, column=14,value=f'{config.get('company')}')
        ws.cell(row=row,column=14).font =  bold

        row += 4

        ws.cell(row=row, column=1,value=f'Place: {config.get('CA_place')}')
        ws.cell(row=row+1, column=1,value=f'Date: {date_value}')
        ws.cell(row=row, column=1).font = bold
        ws.cell(row=row, column=14, value='Authorised Signatory')
        ws.cell(row=row, column=14).font = bold

    else:
        ws.cell(row=row, column=1, value=f"Place   {config.get('Application_Place', '')}")
        ws.cell(row=row + 1, column=1, value=f"Date    {date_value}")

        ws.cell(row=row, column=1).font = bold
        ws.cell(row=row + 1, column=1).font = bold

        if has_right:
            ws.cell(row=row, column=right_start, value=config.get("company", ""))
            ws.cell(row=row + 1, column=right_start, value="Authorised Signatory")
            ws.cell(row=row, column=right_start).alignment = Alignment(horizontal="center")
            ws.cell(row=row + 1, column=right_start).alignment = Alignment(horizontal="center")

        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=left_end)
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=left_end)

        if has_right:
            ws.merge_cells(start_row=row, start_column=right_start, end_row=row, end_column=max_col)
            ws.merge_cells(start_row=row + 1, start_column=right_start, end_row=row + 1, end_column=max_col)

    wb.save(file_path)
    wb.close()

def style_table_body(file_path, sheet_name, start_row=9):
    wb = load_workbook(file_path)
    ws = wb[sheet_name]

    last_row = ws.max_row
    last_col = ws.max_column

    header_font = Font(size=10, bold=True)
    body_font = Font(size=10)

    header_fill = PatternFill(
        fill_type="solid",
        start_color="D9E1F2",
        end_color="D9E1F2"
    )
    body_fill = PatternFill(
        fill_type="solid",
        start_color="BDD7EE",
        end_color="BDD7EE"
    )

    thin = Side(style="thin")
    medium = Side(style="medium")

    thin_border = Border(thin, thin, thin, thin)

    # -------- HEADER --------
    for col in range(1, last_col + 1):
        cell = ws.cell(row=start_row, column=col)

        if cell.coordinate in ws.merged_cells:
            continue

        cell.font = header_font
        # cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in range(start_row + 1, last_row + 1):
        for col in range(1, last_col + 1):
            cell = ws.cell(row=row, column=col)

            if cell.coordinate in ws.merged_cells:
                continue

            cell.font = body_font
            # cell.fill = body_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="left", vertical="center")

    for col in range(1, last_col + 1):
        set_border(ws.cell(row=start_row, column=col), top=medium)
        set_border(ws.cell(row=last_row, column=col), bottom=medium)

    # Left & Right
    for row in range(start_row, last_row + 1):
        set_border(ws.cell(row=row, column=1), left=medium)
        set_border(ws.cell(row=row, column=last_col), right=medium)

    # -------- CORNERS (extra safety) --------
    set_border(ws.cell(start_row, 1), top=medium, left=medium)
    set_border(ws.cell(start_row, last_col), top=medium, right=medium)
    set_border(ws.cell(last_row, 1), bottom=medium, left=medium)
    set_border(ws.cell(last_row, last_col), bottom=medium, right=medium)

    wb.save(file_path)
    wb.close()


def create_dbk_sr_numbers(dbk1_df: pd.DataFrame, dbk2_df: pd.DataFrame, 
                         dbk2a_df: pd.DataFrame, calc_df: pd.DataFrame,
                         consumption_sheet: pd.DataFrame) -> dict:
    """Create DBK serial numbers mapping (Steps 88-94)"""
    print("🔢 Creating DBK Serial Numbers...")
    
    if dbk1_df.empty:
        return {}
    
    # Step 89-92: Create pivot and concatenate serial numbers
    if 'Name of the material /component' in dbk1_df.columns and 'Sr No' in dbk1_df.columns:
        dbk_sr_pivot = dbk1_df.groupby('Name of the material /component')['Sr No'].apply(
            lambda x: '&'.join(map(str, x))
        ).reset_index()
        
        dbk_sr_pivot.columns = ['Description', 'Serial_Numbers']
        sr_lookup = dbk_sr_pivot.set_index('Description')['Serial_Numbers'].to_dict()
        
        # Step 93: Apply to all sheets
        for df in [dbk2_df, dbk2a_df, calc_df, consumption_sheet]:
            if not df.empty and 'DESCRIPTION' in df.columns:
                df['S.NO. IN DBK I STATEMENT'] = df['DESCRIPTION'].map(sr_lookup)
        
        print("✅ DBK serial number mappings added")
        return sr_lookup
    
    return {}

def add_sheet_header(file_path: Path, sheet_name: str, title: str, config: dict):
    """Add formatted header to a sheet"""
    try:
        wb = load_workbook(file_path)
        
        if sheet_name not in wb.sheetnames:
            wb.close()
            return
        
        ws = wb[sheet_name]
        
        max_col = ws.max_column if ws.max_column > 1 else 15
        merge_range = f"A1:{get_column_letter(max_col)}1"
        merge_range_2 = f"A2:{get_column_letter(max_col)}2"
        merge_range_4 = f"A4:{get_column_letter(max_col)}4"
        
        ws.merge_cells(merge_range)
        ws.merge_cells(merge_range_2)
        ws.merge_cells(merge_range_4)
        
        ws['A1'] = config.get('company', 'Company Name')
        ws['A2'] = config.get('office_address', 'Office Address')
        ws['A4'] = title
        
        ws['A1'].font = Font(size=14, bold=True)
        ws['A2'].font = Font(size=10)
        ws['A4'].font = Font(size=10, bold=True)
        
        for cell in ['A1', 'A2', 'A4']:
            ws[cell].alignment = Alignment(horizontal='center', vertical='center')
        
        wb.save(file_path)
        wb.close()
    except Exception as e:
        print(f"❌ Error formatting sheet '{sheet_name}': {e}")

# def save_all_outputs(datasets: dict, month: str, config: dict):
#     """Save all output datasets with formatted headers"""
#     output_dir = Path("./data/outputs") / month
#     output_dir.mkdir(parents=True, exist_ok=True)
    
#     print(f"💾 Saving outputs for {month}...")

#     main_file = output_dir / "DBK Working Sheet.xlsx"
#     backworking_file = output_dir / "Backworking Sheets.xlsx"

#     sheet_configs = {
#         "Export Statement": {"file": "main", "title": "Export Statement for Brand Rate Application", "custom_format": False},
#         "DBK-1": {"file": "main", "title": "DBK-1: Bill of Materials Statement", "custom_format": False},
#         "DBK-2": {"file": "main", "title": "DBK-2", "custom_format": False},
#         "DBK-2A": {"file": "main", "title": "DBK-2A", "custom_format": False},
#         "DBK-3": {"file": "main", "title": "DBK-3: Indigenous Purchases Statement", "custom_format": True},
#         "DBK-3A": {"file": "main", "title": "DBK-3A: Additional Indigenous Purchases", "custom_format": True},
#         "Consumption Sheet": {"file": "main", "title": "Consumption Sheet - Material Usage Analysis", "custom_format": False},
#         "Calculation Sheet": {"file": "main", "title": "Calculation Sheet - Drawback Computation", "custom_format": False},
#         "Annexure Invoice": {"file": "main", "title": "Annexure - Invoice-wise Summary", "custom_format": False},
#         "Annexure SB": {"file": "main", "title": "Annexure - SB-wise Summary", "custom_format": False},
#         "Value Addition Sheet": {"file": "main", "title": "Value Addition Calculation Sheet", "custom_format": False},
#         "BOM": {"file": "back", "title": "Bill of Materials Working", "custom_format": False},
#         "Consumption Pivot": {"file": "back", "title": "Consumption Pivot - Export Quantities", "custom_format": False},
#         "Consumption Pivot DBK": {"file": "back", "title": "Consumption Pivot with DBK colomn - Export Quantities", "custom_format": False}
#     }

#     with pd.ExcelWriter(main_file, engine='openpyxl') as main_writer, \
#          pd.ExcelWriter(backworking_file, engine='openpyxl') as back_writer:
        
#         for sheet_name, df in datasets.items():
#             if df.empty:
#                 continue

#             sheet_config = sheet_configs.get(sheet_name, {
#                 "file": "back",
#                 "title": sheet_name,
#                 "custom_format": False
#             })
            
#             safe_sheet_name = sheet_name[:31]
            
#             if sheet_config.get("custom_format"):
#                 if sheet_config["file"] == "main":
#                     df.to_excel(main_writer, sheet_name=safe_sheet_name, index=False, header=False)
#                 else:
#                     df.to_excel(back_writer, sheet_name=safe_sheet_name, index=False, header=False)
#             else:
#                 if sheet_config["file"] == "main":
#                     df.to_excel(main_writer, sheet_name=safe_sheet_name, index=False, startrow=6)
#                 else:
#                     df.to_excel(back_writer, sheet_name=safe_sheet_name, index=False, startrow=6)

#     # Apply formatting
#     for sheet_name, df in datasets.items():
#         if df.empty:
#             continue
            
#         sheet_config = sheet_configs.get(sheet_name, {})
        
#         if sheet_config.get("file") == "main":
#             safe_sheet_name = sheet_name[:31]
            
#             if sheet_config.get("custom_format"):
#                 format_dbk3_sheets(main_file, safe_sheet_name, df)
#             else:
#                 title = sheet_config.get("title", sheet_name)
#                 add_sheet_header(main_file, safe_sheet_name, title, config)

#     for sheet_name, df in datasets.items():
#         if df.empty:
#             continue
            
#         sheet_config = sheet_configs.get(sheet_name, {})
        
#         if sheet_config.get("file") == "back":
#             safe_sheet_name = sheet_name[:31]
#             title = sheet_config.get("title", sheet_name)
#             add_sheet_header(backworking_file, safe_sheet_name, title, config)

#     print(f"✅ Saved main report: {main_file}")
#     print(f"✅ Saved backworking file: {backworking_file}")

def save_all_outputs(datasets: dict, month: str, config: dict):
    """Save all output datasets with formatted headers, body and footer"""

    output_dir = Path("./data/outputs") / month
    output_dir.mkdir(parents=True, exist_ok=True)

    print(f"💾 Saving outputs for {month}...")

    main_file = output_dir / "DBK Working Sheet.xlsx"
    backworking_file = output_dir / "Backworking Sheets.xlsx"

    app_no = config.get("Aplication_no", "")

    sheet_configs = {
        # ---------------- MAIN FILE ----------------
        "Export Statement": {
            "file": "main",
            "title": f"EXPORT STATEMENT - BRAND RATE - {app_no}",
            "custom_format": False
        },
        "DBK-1": {
            "file": "main",
            "title": f"STATEMENT DBK-I - BRAND RATE - {app_no}",
            "custom_format": False
        },
        "DBK-2": {
            "file": "main",
            "title": f"STATEMENT DBK-II - BRAND RATE - {app_no}",
            "custom_format": False
        },
        "DBK-2A": {
            "file": "main",
            "title": f"STATEMENT DBK-IIA - BRAND RATE - {app_no}",
            "custom_format": False
        },
        "DBK-3": {
            "file": "main",
            "title": f"STATEMENT DBK-III - BRAND RATE - {app_no}",
            "custom_format": True
        },
        "DBK-3A": {
            "file": "main",
            "title": f"STATEMENT DBK-IIIA - BRAND RATE - {app_no}",
            "custom_format": True
        },
        "Consumption Sheet": {
            "file": "main",
            "title": f"CONSUMPTION STATEMENT - BRAND RATE - {app_no}",
            "custom_format": False
        },
        "Calculation Sheet": {
            "file": "main",
            "title": f"WORKING SHEET - BRAND RATE - {app_no}",
            "custom_format": False
        },
        "Invoice wise Annexure": {
            "file": "main",
            "title": f"ANNEXURE - SUMMARY OF DRAWBACK CLAIM (INVOICE WISE) - BRAND RATE - {app_no}",
            "custom_format": False
        },
        "SB wise Annexure": {
            "file": "main",
            "title": f"ANNEXURE - SUMMARY OF DRAWBACK CLAIM (SB WISE) - BRAND RATE - {app_no}",
            "custom_format": False
        },
        "Value Addition Sheet": {
            "file": "main",
            "title": f"VALUE ADDITION SHEET - BRAND RATE - {app_no}",
            "custom_format": False
        },

        # ---------------- BACKWORKING FILE ----------------
        "BOM": {
            "file": "back",
            "title": "Bill of Materials Working",
            "custom_format": False
        },
        "Consumption Pivot": {
            "file": "back",
            "title": "Consumption Pivot - Export Quantities",
            "custom_format": False
        },
        "Consumption Pivot DBK": {
            "file": "back",
            "title": "Consumption Pivot with DBK Column - Export Quantities",
            "custom_format": False
        },
        "Count Calculation Sheet": {
            "file": "back",
            "title": "Count Calculation Sheet Using Export Statement",
            "custom_format": False
        },
        "SR Mapping Sheet": {
            "file": "back",
            "title": "SR Mapping Sheet Using Export Statement",
            "custom_format": False
        },
        "Per Unit Assessable Value": {
            "file": "back",
            "title": "Per Unit Assessable Value Using Consumption Sheet",
            "custom_format": False
        },
        "Per Unit Lookup Summary": {
            "file": "back",
            "title": "Per Unit Lookup Summary Using Consumption Sheet",
            "custom_format": False
        }
    }

    # ---------------- WRITE DATA ----------------
    with pd.ExcelWriter(main_file, engine="openpyxl") as main_writer, \
         pd.ExcelWriter(backworking_file, engine="openpyxl") as back_writer:

        for sheet_name, df in datasets.items():
            if df.empty:
                continue

            sheet_config = sheet_configs.get(sheet_name, {
                "file": "back",
                "title": sheet_name,
                "custom_format": False
            })

            safe_sheet_name = sheet_name[:31]
            writer = main_writer if sheet_config["file"] == "main" else back_writer

            if sheet_config["custom_format"]:
                df.to_excel(writer, sheet_name=safe_sheet_name, index=False, header=False)
            else:
                df.to_excel(writer, sheet_name=safe_sheet_name, index=False, startrow=8)

    # ---------------- FORMAT MAIN FILE ----------------
    for sheet_name, df in datasets.items():
        if df.empty:
            continue

        sheet_config = sheet_configs.get(sheet_name)
        if not sheet_config or sheet_config["file"] != "main":
            continue

        safe_sheet_name = sheet_name[:31]

        if sheet_config["custom_format"]:
            format_dbk3_sheets(main_file, safe_sheet_name, df)
        else:
            add_sheet_header(main_file, safe_sheet_name, sheet_config["title"], config)
            style_table_body(main_file, safe_sheet_name, start_row=8)
            add_sheet_footer(main_file, safe_sheet_name, config)

    # ---------------- FORMAT BACKWORKING FILE ----------------
    for sheet_name, df in datasets.items():
        if df.empty:
            continue

        sheet_config = sheet_configs.get(sheet_name)
        if not sheet_config or sheet_config["file"] != "back":
            continue

        safe_sheet_name = sheet_name[:31]

        add_sheet_header(backworking_file, safe_sheet_name, sheet_config["title"], config)
        style_table_body(backworking_file, safe_sheet_name, start_row=9)
        add_sheet_footer(backworking_file, safe_sheet_name, config)

    print(f"✅ Saved main report: {main_file}")
    print(f"✅ Saved backworking file: {backworking_file}")


def main():
    """Main processing function implementing all 94 steps"""
    print("🚀 Starting Autoliv DBK Automation Process")
    print("=" * 50)
    
    config = load_config("config.yaml")
    print("✅ Configuration loaded")
    
    datasets = read_input_files(Path("./data/inputs"), config)
    
    months = config.get("months", [])
    
    for i, month in enumerate(months):
        print(f"\n📅 Processing {month}")
        print("-" * 30)
        
        month_data = datasets.get(month, {})
        output_datasets = {}
        
        # Get current month data
        sb_df = month_data.get("sb", pd.DataFrame())
        current_esr_df = month_data.get("export_sales", pd.DataFrame())
        boe_df = month_data.get("boe", pd.DataFrame())
        
        # Get previous month data (for fallback Export Item No.)
        previous_month = months[i + 1] if i + 1 < len(months) else None
        previous_month_data = datasets.get(previous_month, {}) if previous_month else {}
        previous_esr_df = previous_month_data.get("export_sales", pd.DataFrame())
        
        if sb_df.empty:
            print(f"⚠️ No SB data for {month}, skipping...")
            continue

        # ===== STEP 1-15: Process SB Data =====
        processed_sb = process_sb_data(sb_df, current_esr_df, previous_esr_df, config, month)
        FIRST_LEO_DATE = processed_sb['LEO DATE'].min()
        
        # Save processed SB data
        month_output = Path("./data/outputs") / month
        month_output.mkdir(parents=True, exist_ok=True)
        processed_sb.to_excel(month_output / "Data for DBK.xlsx", sheet_name="Data For DBK", index=False)
        print(f"✅ Saved Data for DBK")
    
        # ===== STEP 16-19: Create Export Statement =====
        export_statement = create_export_statement(processed_sb, config, month)
        output_datasets["Export Statement"] = export_statement
        
        # ===== STEP 20-42: Create BOM Working and DBK-1 =====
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
        
        # ===== STEP 43-47: Create Consumption Pivot =====
        if (
            not bom_working_df.empty
            and "part no" in bom_working_df.columns
            and "Export quantity" in bom_working_df.columns
        ):
            # Filter out Export Product rows
            dbk_items = bom_working_df[~bom_working_df['Sr No'].astype(str).str.contains('Export Product', na=False)]

            # Create consumption pivot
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
            print(f"✅ Created consumption pivot: {len(consumption_df)} rows")
            print(f"✅ Created Consumption Pivot DBK: {len(consumption_df_dbk)} rows")
        else:
            consumption_df = pd.DataFrame(
                columns=["part no", "Name of the material /component", "Total Export quantity"]
            )
            consumption_df_dbk = pd.DataFrame(
                columns=["Sr No","part no", "Name of the material /component","Total Export quantity"]
            )
            output_datasets["Consumption Pivot"] = consumption_df
            output_datasets["Consumption Pivot DBK"] = consumption_df_dbk
        
        # ===== STEP 48-51: Create DBK-2 and DBK-2A =====
        dbk2, dbk2a = create_dbk_statements_90days(
            boe_cs_df=boe_df,
            consumption_df=consumption_df,
            DATE=FIRST_LEO_DATE,
            config=config
        )
        output_datasets["DBK-2"] = dbk2
        output_datasets["DBK-2A"] = dbk2a
        
        # ===== Create DBK-3 and DBK-3A =====
        dbk3, dbk3a = create_dbk3_statements(config=config, month=month)
        output_datasets["DBK-3"] = dbk3
        output_datasets["DBK-3A"] = dbk3a
        
        # ===== STEP 52-54: Create Consumption Sheet =====
        consumption_sheet = create_consumption_sheet(dbk2, dbk2a, consumption_df)
        output_datasets["Consumption Sheet"] = consumption_sheet
        
        # ===== STEP 55-71: Create Calculation Sheet =====
        calculation_sheet = create_calculation_sheet(export_statement, consumption_sheet, bom_working_df)
        output_datasets["Calculation Sheet"] = calculation_sheet
        
        # ===== STEP 72-87: Create Annexures =====
        # annexure_inv, annexure_sb, value_addition = create_annexures(export_statement, calculation_sheet)
        # output_datasets["Annexure Invoice"] = annexure_inv
        # output_datasets["Annexure SB"] = annexure_sb
        # output_datasets["Value Addition Sheet"] = value_addition
        
        # # ===== STEP 88-94: Create DBK Serial Numbers =====
        # dbk_sr_mapping = create_dbk_sr_numbers(
        #     bom_working_df, dbk2, dbk2a, calculation_sheet, consumption_sheet
        # )
        
        # # Update datasets with serial numbers
        # if dbk_sr_mapping:
        #     output_datasets["DBK-2"] = dbk2
        #     output_datasets["DBK-2A"] = dbk2a
        #     output_datasets["Calculation Sheet"] = calculation_sheet
        #     output_datasets["Consumption Sheet"] = consumption_sheet
        
        # # ===== Summary =====
        print(f"\n📊 Output datasets summary for {month}:")
        for sheet_name, df in output_datasets.items():
            print(f"   - {sheet_name}: {len(df)} rows")
        
        # ===== Save All Outputs =====
        save_all_outputs(output_datasets, month, config)
        
        print(f"✅ Completed processing for {month}")
    
    print("\n🎉 All months processed successfully!")
    print("=" * 50)


if __name__ == "__main__":
    main()