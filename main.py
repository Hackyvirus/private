import yaml
import pandas as pd
from pathlib import Path
import numpy as np
import warnings
warnings.filterwarnings('ignore')
from openpyxl import load_workbook
from datetime import datetime
from dateutil.relativedelta import relativedelta
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter



def load_config(config_path: str = "config.yaml") -> dict:
    """Load YAML config file."""
    with open(config_path, "r") as f:
        return yaml.safe_load(f)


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


def process_sb_data(sb_df: pd.DataFrame, current_esr_df: pd.DataFrame, pre_esr_df : pd.DataFrame, config: dict, month: str) -> pd.DataFrame:
    """Process Shipping Bill data according to steps 1-15."""
    if sb_df.empty:
        print("⚠️ SB DataFrame is empty!")
        return sb_df
    
    print(f"Processing SB data for {month}...")
    sb_df = sb_df.copy()
    
    print(f"SB Columns available: {list(sb_df.columns)}")
    
    if 'Plant' not in sb_df.columns:
        sb_df.insert(0, 'Plant', '')
        print("Step 4) Plant Colomn Added")
    

    address_col = find_column(sb_df, ['Exporter Address'])
    print('address_col',address_col)
    if address_col:
        sb_df['Plant'] = sb_df[address_col].apply(map_plant)
        print("sb_df['Plant'] ",sb_df )
        print(f"Step 5) Mapped plants using column: {address_col}")
    else:
        print("Warning: No exporter address column found")
    

    scheme_col = find_column(sb_df, ['Scheme Code'])
    if scheme_col:
        valid_schemes = config["filter_conditions"].get("scheme_codes", [19, 43])
        sb_df = sb_df[sb_df[scheme_col].isin(valid_schemes)]
        print(f"Step 7 A)Applied scheme code filter: {len(sb_df)} rows remaining")
    
    dbk_col = find_column(sb_df, ['DBK_SNo'])
    if dbk_col:
        mask = (sb_df[dbk_col].astype(str).str.startswith('9807') & 
                sb_df[dbk_col].astype(str).str.endswith('B'))
        sb_df = sb_df[mask]
        print(f"Step 7 B) Applied DBK_SNo filter: {len(sb_df)} rows remaining")
    

    if 'Unique' not in sb_df.columns:
        sb_df['Unique'] = ''
    if 'Export Item No.' not in sb_df.columns:
        sb_df['Export Item No.'] = ''
    

    invoice_col = find_column(sb_df, ['Invoice Number'])
    item_col = find_column(sb_df, ['Item SNO'])
    
    if invoice_col and item_col:
        sb_df['Unique'] = sb_df[invoice_col].astype(str) + sb_df[item_col].astype(str)
        print(f"Step 10) Created unique key using: {invoice_col} + {item_col}")
    
    print('current_esr_df',current_esr_df.head())
    print('pre_esr_df',pre_esr_df.head())
    if not current_esr_df.empty and not pre_esr_df.empty:
        print(f"ESR Columns available: {list(current_esr_df.columns)}")

        # --- 1. Identify column names dynamically ---
        esr_invoice_col = find_column(current_esr_df, ['Invoice Number'])
        esr_item_col = find_column(current_esr_df, ['Sequence'])
        pre_esr_invoice_col = find_column(pre_esr_df, ['Invoice Number'])
        pre_esr_item_col = find_column(pre_esr_df, ['Sequence'])

        # --- 2. Create Unique key for current ESR ---
        if esr_invoice_col and esr_item_col:
            current_esr_df['Unique'] = (
                current_esr_df[esr_invoice_col].astype(str)
                + current_esr_df[esr_item_col].astype(str)
            )
            print("✅ Created 'Unique' key in current_esr_df")
            print()

        # --- 3. Create Unique key for previous ESR ---
        if pre_esr_invoice_col and pre_esr_item_col:
            pre_esr_df['Unique'] = (
                pre_esr_df[pre_esr_invoice_col].astype(str)
                + pre_esr_df[pre_esr_item_col].astype(str)
            )
            print("✅ Created 'Unique' key in pre_esr_df")

        # --- 4. Find 'Item Code' column in both ESRs ---
        item_code_col = find_column(current_esr_df, ['Item Code'])
        pre_item_code_col = find_column(pre_esr_df, ['Item Code'])

        # --- 5. Map Item Code from current ESR to SB ---
        if item_code_col and 'Unique' in current_esr_df.columns:
            lookup_dict = current_esr_df.set_index('Unique')[item_code_col].to_dict()
            sb_df['Export Item No.'] = sb_df['Unique'].map(lookup_dict)
            print("✅ Step 13A: Added 'Export Item No.' from CURRENT ESR to SB")

        # --- 6. Fallback: fill missing Export Item No. from previous ESR ---
        if pre_item_code_col and 'Unique' in pre_esr_df.columns:
            lookup_dict_prev = pre_esr_df.set_index('Unique')[pre_item_code_col].to_dict()
            sb_df['Export Item No.'] = sb_df['Export Item No.'].fillna(
                sb_df['Unique'].map(lookup_dict_prev)
            )
            print("✅ Step 13B: Filled missing 'Export Item No.' using PREVIOUS ESR")

        

    if 'Export Item No.' in sb_df.columns:
        initial_count = len(sb_df)
        print('initial_count',initial_count)
        sb_df = sb_df[~sb_df['Export Item No.'].astype(str).str.startswith('I')]
        removed_count = initial_count - len(sb_df)
        print(f"Step 14) Removed {removed_count} development items (starting with 'I')")
    
    if 'Plant' in sb_df.columns and 'Port Code' in sb_df.columns:
        print("Counting unique Port Codes by Plant for BR applications")
        plants = ['INBD', 'AIB', 'AIX']
        total_applications = 0
        application_details = []
        
        for plant in plants:
            if 'Plant' in sb_df.columns:
                # print("++++++++",sb_df[sb_df['Plant'].notnull()])
                print("++++++++",sb_df)
                result = (
                    sb_df[sb_df['Plant'].isin(['INBD', 'AIB', 'AIX'])]
                    .groupby('Plant')['Port Code']
                    .nunique()
                    .reset_index(name='Unique_PortCode_Count')
                )
                print('result',result)
        
        print(f"\nTotal BR Applications required: {(result.Unique_PortCode_Count.count())}")        
        print(f"Total records processed: {len(sb_df)}")
        
    else:
        print("Available columns:", list(sb_df.columns))
        print("Warning: 'Plant' or 'Port Code' column not found")
        sb_df._br_applications = pd.DataFrame()
    
    return sb_df


def create_export_statement(sb_df: pd.DataFrame, config: dict, month: str, output_base: Path = Path("./data/outputs")) -> pd.DataFrame:
    """
    Create Export Statement based on SB data and configuration.
    Dynamically saves to: ./data/outputs/<month>/export-statement.xlsx
    """

    if sb_df.empty:
        print(f"⚠️ No SB data for {month}, skipping Export Statement creation.")
        return pd.DataFrame()

    print(f"📋 Creating Export Statement for {month}...")

    # --- Create output folder ---
    month_output_path = output_base / month
    month_output_path.mkdir(parents=True, exist_ok=True)

    export_statement_path = month_output_path / "export-statement.xlsx"

    # --- Step 1: Create blank Excel sheet structure ---
    export_statement_sheet = pd.DataFrame(columns=[
        'SR', 'INVOICE NO', 'Invoice Date', 'SB No', 'SB Date', 'LEO  Date',
        'PORT OF EXPORT', 'Part Number of Export Product',
        'DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL',
        'QTY(Nos)', 'FOB VALUE as per SB (Rs)', 'PM  VALUE as per SB (Rs)',
        'NET Wt', 'AIR DBK'
    ])

    with pd.ExcelWriter(export_statement_path, mode="w", engine="openpyxl") as writer:
        export_statement_sheet.to_excel(writer, sheet_name="Export Statement sheet", index=False, startrow=6)

    # --- Step 2: Add Header Formatting ---
    wb = load_workbook(export_statement_path)
    ws = wb['Export Statement sheet']

    ws.merge_cells("A1:O1")
    ws.merge_cells("A2:O2")
    ws.merge_cells("A4:O4")

    ws['A1'] = config.get('company', 'Company Name')
    ws['A2'] = config.get('office_address', 'Office Address')
    ws['A4'] = 'Export Statement _______ ______ _____ _______'

    ws['A1'].font = Font(size=14, bold=True)
    ws['A2'].font = Font(size=10)
    ws['A4'].font = Font(size=10)

    for cell in ['A1', 'A2', 'A4']:
        ws[cell].alignment = Alignment(horizontal='center')

    wb.save(export_statement_path)
    wb.close()

    # --- Step 3: Fill data from sb_df ---
    export_df = pd.read_excel(export_statement_path, engine='openpyxl', header=6)

    export_df["INVOICE NO"] = sb_df.get("Invoice Number")
    export_df["Invoice Date"] = pd.to_datetime(sb_df.get("Invoice Date"), errors="coerce").dt.strftime("%d/%m/%Y")
    export_df["SB No"] = sb_df.get("SB No")
    export_df["SB Date"] = pd.to_datetime(sb_df.get("SB Date"), errors="coerce").dt.strftime("%d/%m/%Y")
    export_df["LEO  Date"] = pd.to_datetime(sb_df.get("LEO DATE"), errors="coerce").dt.strftime("%d/%m/%Y")
    export_df["PORT OF EXPORT"] = sb_df.get("Port Code")
    export_df["Part Number of Export Product"] = sb_df.get("Export Item No.")
    export_df["DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL"] = sb_df.get("Description")
    export_df["QTY(Nos)"] = sb_df.get("QTY")
    export_df["FOB VALUE as per SB (Rs)"] = sb_df.get("DBK_Value")
    export_df["PM  VALUE as per SB (Rs)"] = sb_df.get("PMV")
    export_df["NET Wt"] = sb_df.get("SQC MSR")

    # --- Step 4: Derived columns ---
    air_dbk_percent = config.get("parameters", {}).get("air_dbk_percent", 0.02)
    export_df["AIR DBK"] = np.ceil(export_df["FOB VALUE as per SB (Rs)"].astype(float) * air_dbk_percent)
    export_df["Total Shipment"] = export_df.groupby("Part Number of Export Product")["QTY(Nos)"].transform("sum")
    export_df.dropna(subset=["Part Number of Export Product"], inplace=True)
    export_df["SR"] = range(1, len(export_df) + 1)

    # --- Step 5: Save the completed Export Statement ---
    with pd.ExcelWriter(export_statement_path, mode="a", if_sheet_exists="overlay", engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name="Export Statement sheet", index=False, startrow=6)

    print(f"✅ Export Statement created: {export_statement_path}")
    print(f"📊 Total Rows: {len(export_df)}")

    return export_df


def find_header_row(file_path: str, sheet_name: str, required_columns: list) -> int:
    """
    Automatically find the header row by searching for required columns.
    
    Parameters:
        file_path: Path to Excel file
        sheet_name: Name of the sheet
        required_columns: List of column names to search for (case-insensitive)
    
    Returns:
        Row index where headers are found, or 0 if not found
    """
    import pandas as pd
    
    # Try first 20 rows
    for row_idx in range(20):
        try:
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=row_idx, nrows=1)
            columns_lower = [str(col).strip().lower() for col in df.columns]
            
            # Check if any required column exists
            found = any(req_col.lower() in columns_lower for req_col in required_columns)
            
            if found:
                print(f"✅ Found header row at index {row_idx}")
                return row_idx
        except Exception as e:
            continue
    
    print(f"⚠️ Could not find header row with columns {required_columns}, using default (0)")
    return 0


def create_bom_working(
    export_df: pd.DataFrame,
    bom_file: str = None,
    bom_sheet: str = "BOM",
    bom_df: pd.DataFrame = None,
    config: dict = None,
    month: str = None,
    header_row: int = None
) -> tuple:
    """
    Create BOM working file for a given month.
    Dynamically saves to: ./data/outputs/<month>/bom-working-file.xlsx

    - Detects BOM header automatically by scanning for 'parent'
    - Adds formatted title & description header (like Export Statement)
    """
    print(f"🔧 Creating BOM Working for {month}...")

    if bom_df is None:
        if bom_file is None:
            raise ValueError("Either bom_df or bom_file must be provided!")

        print(f"📖 Reading BOM from: {bom_file}")

        if header_row is None:
            df_test = pd.read_excel(bom_file, sheet_name=bom_sheet, header=None, nrows=20)
            for row_idx in range(20):
                row = df_test.iloc[row_idx]
                if any('parent' in str(val).lower() for val in row if pd.notna(val)):
                    header_row = row_idx
                    print(f"✅ Found 'parent' at row {header_row}")
                    break
            if header_row is None:
                header_row = 0
                print(f"⚠️ Could not find 'parent', using row 0")

        bom_df = pd.read_excel(bom_file, sheet_name=bom_sheet, engine='openpyxl', header=header_row)
        bom_df.columns = bom_df.columns.str.strip()
        bom_df = bom_df.dropna(how='all')

    print(f"📋 BOM Columns: {list(bom_df.columns)}")
    print(f"📊 BOM Shape: {bom_df.shape}")

    parent_col = None
    for col in bom_df.columns:
        if str(col).lower().strip() == 'parent':
            parent_col = col
            break

    if parent_col is None:
        print(f"\n❌ ERROR: 'parent' column not found!")
        print(f"Available columns: {list(bom_df.columns)}")
        raise KeyError("'parent' column not found in BOM DataFrame")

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
    print(f"🔍 Processing {len(unique_export_parts)} unique export parts")

    dbk_counter = 1
    for product in unique_export_parts:
        product_rows = export_df[export_df['Part Number of Export Product'] == product]
        product_bom = bom_df[bom_df[parent_col] == product]

        if len(product_bom) > 0:
            print(f"   ✅ {product}: {len(product_bom)} BOM entries")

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

    # Title & Description Header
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
    print(f"✅ BOM Working saved: {file_path}")
    print(f"📊 Total rows: {len(bom_working_df)}")

    return bom_working_df, export_df


def map_to_dbk_format(rows, serial_no, required_qty=0):
    def to_float(value):
        try:
            if isinstance(value, str):
                value = value.replace(",", "").strip()
            return float(value or 0)
        except:
            return 0.0

    required_qty = to_float(required_qty)
    mapped_rows = []

    # Track remaining required quantity
    remaining_qty = required_qty

    for row in rows:
        qty_imported = to_float(row.get("QTY", row.get("Quantity", 0)))
        # Allow negative values - don't force to 0
        stock_available = qty_imported - remaining_qty
        remaining_qty -= qty_imported
        # Only prevent remaining_qty from going negative for next iteration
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
            "B/E DATE": row.get("BE Date", "") or row.get("BOE Date", "") or row.get("B/E Date", ""),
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
            "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY": row.get("LOCAL SUPPLIER", "") or row.get("NAME & FULL ADD. OF SUPLR", ""),
            "Stock available": qty_imported,
            "Remark": row.get("Remark", "")
        }
        mapped_rows.append(mapped_row)
        serial_no += 1

    return mapped_rows

# Create DBK 2 and DBK 2 A
def create_dbk_statements(boe_df: pd.DataFrame, consumption_df: pd.DataFrame,
                          month: str, config: dict) -> tuple:
    """
    Create DBK-2 and DBK-2A sheets based on BOE and consumption data.

    Rules:
    1. Exclude current month data from both sheets
    2. Count total selected rows from historical data (excluding current month)
    3. If total rows ≤ 3: DBK-2 (use all historical rows except current month)
    4. If total rows > 3: DBK-2A (use all historical rows except current month, oldest first)
    5. Separate serial numbers for DBK-2 and DBK-2A
    """

    print(f"🔍 Creating DBK-2 and DBK-2A for {month}...")

    if consumption_df.empty or boe_df.empty:
        print("⚠️ Consumption or BOE data is empty!")
        return pd.DataFrame(), pd.DataFrame()

    # --- Parse month string ---
    try:
        month_str = month.strip()
        for fmt in ["%B %Y", "%B-%Y", "%b %Y", "%b-%Y"]:
            try:
                current_date = datetime.strptime(month_str, fmt)
                break
            except:
                continue
        else:
            current_date = datetime.strptime(month_str, "%B").replace(year=datetime.now().year)

        current_month_start = current_date.replace(day=1)
    except Exception as e:
        print(f"❌ Error parsing month '{month}': {e}")
        return pd.DataFrame(), pd.DataFrame()

    # --- Identify relevant columns in BOE ---
    desc_col = find_column(boe_df, ['Description', 'DESCRIPTION'])
    qty_col = find_column(boe_df, ['QTY', 'Quantity'])
    date_col = find_column(boe_df, ['B/E Date', 'BOE Date', 'Date'])
    if not all([desc_col, qty_col, date_col]):
        print(f"❌ Missing required columns in BOE")
        return pd.DataFrame(), pd.DataFrame()

    # --- Preprocess BOE ---
    boe_df = boe_df.copy()
    boe_df['BE Date'] = pd.to_datetime(boe_df[date_col], errors='coerce', dayfirst=True)
    boe_df = boe_df[boe_df['BE Date'].notna()]

    # Exclude current month
    boe_df_filtered = boe_df[boe_df['BE Date'] < current_month_start].copy()
    print(f"📊 Total BOE rows available (excluding current month): {len(boe_df_filtered)}")

    dbk2_rows, dbk2a_rows = [], []
    serial_no_dbk2 = 1
    serial_no_dbk2a = 1

    for idx, row in consumption_df.iterrows():
        part_no = str(row.get('part no', '')).strip()
        description = str(row.get('Name of the material /component', '')).strip()
        required_qty = pd.to_numeric(row.get('Total Export quantity', 0), errors='coerce')
        if pd.isna(required_qty) or required_qty <= 0 or not part_no:
            continue

        print(f"\n🔹 Processing: {part_no} | Required Qty: {required_qty}")

        # --- All historical matching BOE (excluding current month) ---
        matching_boe = boe_df_filtered[
            (boe_df_filtered[desc_col].astype(str).str.contains(part_no, case=False, na=False)) |
            (boe_df_filtered[desc_col].astype(str).str.contains(description, case=False, na=False) if description else False)
        ].copy()
        if matching_boe.empty:
            print(f"   ⚠️ No matching BOE entries found for {part_no}")
            continue

        matching_boe = matching_boe.sort_values('BE Date')

        # --- Count total selected rows from historical data ---
        cumulative_qty_total = 0
        total_selected_rows = []
        for _, boe_row in matching_boe.iterrows():
            boe_qty = pd.to_numeric(boe_row.get(qty_col, 0), errors='coerce')
            if pd.isna(boe_qty) or boe_qty <= 0:
                continue
            total_selected_rows.append(boe_row)
            cumulative_qty_total += boe_qty
            if cumulative_qty_total >= required_qty:
                break

        total_count = len(total_selected_rows)
        print(f"📊 Total selected rows (historical): {total_count} | Cumulative Qty: {cumulative_qty_total}")

        # --- Decision ---
        if total_count <= 3 and total_count > 0:
            # DBK-2: use all historical rows except current month
            print(f"➡️ DBK-2 (count ≤ 3, excluding current month)")
            for boe_row in total_selected_rows:
                # FIXED: Using serial_no_dbk2 instead of serial_no_dbk2a
                mapped_row = map_to_dbk_format([boe_row.to_dict()], serial_no_dbk2, required_qty=required_qty)
                serial_no_dbk2 += 1
                dbk2_rows.extend(mapped_row)

        elif total_count > 3:
            # DBK-2A: use all historical rows (oldest first)
            print(f"➡️ DBK-2A (count > 3, excluding current month)")
            for boe_row in total_selected_rows:
                mapped_row = map_to_dbk_format([boe_row.to_dict()], serial_no_dbk2a, required_qty=required_qty)
                serial_no_dbk2a += 1
                dbk2a_rows.extend(mapped_row)

    # --- Build DataFrames ---
    columns = [
        "SR. NO.", "DESCRIPTION", "TECH. CHAR.", "S.NO. IN DBK I STATEMENT",
        "B/E. NO. & DT. UNDER WHICH IMPORTED", "B/E DATE", "NAME OF CUSTOMS HOUSE", "UNIT",
        "QTY. IMPORTED ORIGINALY", "ASSES-SABLE-VALUE(RS.)",
        "HEADING  NO. IN CUSTOMS TARIFF ACT1975", "RATE OF DUTY (%)",
        "COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER", "IS ASSESSMENT FINAL",
        "AMOUNT  OF  DUTY PAID (Rs.)", "BCD", "SWS 10%", "TOTAL DUTY OF  CUSTOMS",
        "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY",
        "Stock available", "Remark"
    ]

    dbk2_df = pd.DataFrame(dbk2_rows, columns=columns) if dbk2_rows else pd.DataFrame(columns=columns)
    dbk2a_df = pd.DataFrame(dbk2a_rows, columns=columns) if dbk2a_rows else pd.DataFrame(columns=columns)

    print(f"\n✅ DBK-2 created: {len(dbk2_df)} rows")
    print(f"✅ DBK-2A created: {len(dbk2a_df)} rows")

    return dbk2_df, dbk2a_df

def create_dbk3_statements(config: dict, month: str) -> tuple:
    """
    Create beautifully formatted static DBK-3 and DBK-3A sheets.
    
    Parameters:
        config: Configuration dictionary
        month: Current month being processed (e.g., "December 2024")
    
    Returns:
        tuple: (dbk3_df, dbk3a_df)
    """
    print(f"📝 Creating beautifully formatted DBK-3 and DBK-3A sheets for {month}...")
    
    # Get current date
    current_date = datetime.now().strftime("%d/%m/%Y")
    
    # Parse month for display
    try:
        month_str = month.strip()
        for fmt in ["%B %Y", "%B-%Y", "%b %Y", "%b-%Y"]:
            try:
                parsed_month = datetime.strptime(month_str, fmt)
                month_display = parsed_month.strftime("%b %Y").upper()  # e.g., "DEC 2024"
                break
            except:
                continue
        else:
            month_display = month.upper()
    except:
        month_display = month.upper()
    
    # Get config values
    brand_rate = config.get("brand_rate", "43")
    plant_code = config.get("plant_code", "INBD-ICD")
    product_description = config.get("product_description", "Safety Air Bags, Seat Belts & Steering Wheels")
    commencement_date = config.get("commencement_date", "01-04-2023")
    company_name = config.get("company", "Autoliv India Pvt Limited")
    company_address = config.get("office_address", "Plot No 31, 32-P, 33-P, HiTech Def Jala Industrial Area, Hobli - Bengaluru 562149")
    place_left = config.get("place_left", "Pune")
    place_right = config.get("place_right", "Bengaluru")
    
    # Create DBK-3 and DBK-3A
    dbk3_df = create_dbk3_sheet(company_name, company_address, brand_rate, plant_code, 
                                 month_display, product_description, commencement_date, 
                                 place_left, place_right, current_date)
    
    dbk3a_df = create_dbk3a_sheet(company_name, company_address, brand_rate, plant_code,
                                   month_display, product_description, commencement_date,
                                   place_left, place_right, current_date)
    
    print(f"✅ DBK-3 created with beautiful formatting")
    print(f"✅ DBK-3A created with beautiful formatting")
    print(f"📅 Date: {current_date}")
    
    return dbk3_df, dbk3a_df


def create_dbk3_sheet(company_name, company_address, brand_rate, plant_code, month_display,
                      product_description, commencement_date, place_left, place_right, current_date):
    """Create DBK-3 sheet structure"""
    
    # Create simple DataFrame for data
    columns = [
        "SR. NO.", "DESCRIPTION", "TECHNICAL CHARACT- ERISTICS", "S.NO. IN DBK I STATE- MENT",
        "UNIT", "QUANTITY PURCHASED", "ASSES- SABLE VALUE (RS.)", "C. EXCISE TARIFF HEADING NO.",
        "EFFECTIVE RATE OF DUTY (%)", "BASIC EXCISE DUTY PAID", "EDU. CESS", "HIGHER EDU CESS",
        "ADDNL DUTY", "TOTAL DUTY", "NAME AND ADDRESS OF SUPPLIER", "GATE PASS NO AND DATE",
        "IS ASSES- SMENT OF DUTY FINAL ?", "STOCK AS ON 07.06.12", "ASSASS- ABLE VALUE PER UNIT(KGS) (Rs)", "REMARKS"
    ]
    
    # Column numbers row
    col_numbers = ["1", "2", "3", "4", "4A", "5", "6", "7", "8", "9A", "9B", "9C", "9D", "9E", "10", "11", "12", "13", "14", "15"]
    
    # NIL row
    nil_row = ["NIL"] * 20
    
    # Create DataFrame
    data = [col_numbers, nil_row]
    df = pd.DataFrame(data, columns=columns)
    
    # Store metadata for formatting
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
    
    # Create simple DataFrame for data
    columns = [
        "SR. NO.", "DESCRIPTION", "TECHNICAL CHARACT- ERISTICS", "S.NO. IN DBK I STATE- MENT",
        "UNIT", "QUANTITY PURCHASED ORIGINALLY", "ASSES- SABLE VALUE (RS.)", "C. EXCISE TARIFF HEADING NO.",
        "EFFECTIVE RATE OF DUTY (%)", "BASIC EXCISE DUTY", "EDU. CESS", "HIGHER EDU CESS",
        "ADDNL DUTY", "TOTAL DUTY", "NAME AND ADDRESS OF SUPPLIER", "GATE PASS NO AND DATE",
        "IS ASSES- SMENT OF DUTY FINAL ?", "STOCK AS ON", "ASSASS- ABLE VALUE PER UNIT(KGS) (Rs)", "DUTY UNIT(KGS)"
    ]
    
    # Column numbers row
    col_numbers = ["1", "2", "3", "4", "4A", "5", "6", "7", "8", "9A", "9B", "9C", "9D", "9E", "10", "11", "12", "13", "14", "15"]
    
    # NIL row
    nil_row = ["NIL"] * 20
    
    # Create DataFrame
    data = [col_numbers, nil_row]
    df = pd.DataFrame(data, columns=columns)
    
    # Store metadata for formatting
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
    """
    Apply beautiful formatting to DBK-3 or DBK-3A sheets after saving.
    This creates the exact look from your image.
    """
    try:
        wb = load_workbook(file_path)
        
        if sheet_name not in wb.sheetnames:
            print(f"⚠️ Sheet '{sheet_name}' not found")
            wb.close()
            return
        
        ws = wb[sheet_name]
        
        # Get metadata
        company_name = df.attrs.get('company_name', 'Autoliv India Private Limited')
        company_address = df.attrs.get('company_address', '')
        title = df.attrs.get('title', '')
        description = df.attrs.get('description', '')
        commencement = df.attrs.get('commencement', '')
        place_left = df.attrs.get('place_left', 'Pune')
        place_right = df.attrs.get('place_right', 'Bengaluru')
        current_date = df.attrs.get('current_date', '')
        
        # Define styles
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
        
        # Clear existing content
        ws.delete_rows(1, ws.max_row)
        
        # Row 1: Company Name (merged, bold, centered)
        ws.merge_cells('A1:T1')
        ws['A1'] = company_name
        ws['A1'].font = Font(bold=True, size=12)
        ws['A1'].alignment = center_align
        ws['A1'].border = thin_border
        
        # Row 2: Company Address (merged, centered)
        ws.merge_cells('A2:T2')
        ws['A2'] = company_address
        ws['A2'].font = Font(size=9)
        ws['A2'].alignment = center_align
        ws['A2'].border = thin_border
        
        # Row 3: Empty
        ws.row_dimensions[3].height = 5
        
        # Row 4: Title (merged, bold, centered)
        ws.merge_cells('A4:T4')
        ws['A4'] = title
        ws['A4'].font = title_font
        ws['A4'].alignment = center_align
        ws['A4'].border = thin_border
        
        # Row 5: Description (merged, wrap text)
        ws.merge_cells('A5:T5')
        ws['A5'] = description
        ws['A5'].font = Font(size=9)
        ws['A5'].alignment = left_align
        ws['A5'].border = thin_border
        ws.row_dimensions[5].height = 30
        
        # Row 6: Commencement (if exists for DBK-3)
        if commencement:
            ws.merge_cells('A6:T6')
            ws['A6'] = commencement
            ws['A6'].font = bold_font
            ws['A6'].alignment = left_align
            ws['A6'].border = thin_border
            header_start = 8
        else:
            header_start = 7
        
        # Row 7/8: Empty
        ws.row_dimensions[header_start - 1].height = 10
        
        # Header rows (column names and numbers)
        header_row = header_start
        
        # Write column headers from DataFrame
        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=header_row, column=col_idx)
            cell.value = col_name
            cell.font = Font(bold=True, size=8)
            cell.alignment = center_align
            cell.border = thin_border
            ws.column_dimensions[get_column_letter(col_idx)].width = 12
        
        # Write column numbers
        for col_idx, value in enumerate(df.iloc[0], start=1):
            cell = ws.cell(row=header_row + 1, column=col_idx)
            cell.value = value
            cell.font = bold_font
            cell.alignment = center_align
            cell.border = thin_border
        
        # Write NIL row
        for col_idx, value in enumerate(df.iloc[1], start=1):
            cell = ws.cell(row=header_row + 2, column=col_idx)
            cell.value = value
            cell.alignment = center_align
            cell.border = thin_border
        
        # Add empty rows
        for i in range(3):
            ws.row_dimensions[header_row + 3 + i].height = 15
        
        # Certificate section
        cert_row = header_row + 6
        
        # Certificate header
        ws.merge_cells(f'A{cert_row}:T{cert_row}')
        ws[f'A{cert_row}'] = "C  E  R  T  I  F  I  C  A  T  E"
        ws[f'A{cert_row}'].font = Font(bold=True, size=11)
        ws[f'A{cert_row}'].alignment = center_align
        
        # Certificate text
        cert_text = "Certfied that the particulars mentioned in this statement are correct to the best of my knowledge and belief and no claims for refund of duty in respect of any of the above mentioned materials/components procured against Gate Passes/subsidiary gate passes has been or will be lodged with the Central Excise Authorities."
        ws.merge_cells(f'A{cert_row + 2}:T{cert_row + 2}')
        ws[f'A{cert_row + 2}'] = cert_text
        ws[f'A{cert_row + 2}'].font = Font(size=9)
        ws[f'A{cert_row + 2}'].alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        ws.row_dimensions[cert_row + 2].height = 40
        
        # Signature section
        sig_row = cert_row + 5
        
        # Company name and CA signature
        ws.merge_cells(f'A{sig_row}:I{sig_row}')
        ws[f'A{sig_row}'] = company_name
        ws[f'A{sig_row}'].font = bold_font
        ws[f'A{sig_row}'].alignment = left_align
        
        ws.merge_cells(f'K{sig_row}:T{sig_row}')
        ws[f'K{sig_row}'] = "Signature and stamp of independent Chartered Accountant."
        ws[f'K{sig_row}'].font = Font(size=9)
        ws[f'K{sig_row}'].alignment = Alignment(horizontal='right', vertical='center')
        
        # Authorised Signatory
        ws.merge_cells(f'A{sig_row + 1}:I{sig_row + 1}')
        ws[f'A{sig_row + 1}'] = "Authorised Signatory"
        ws[f'A{sig_row + 1}'].alignment = left_align
        
        # Empty row
        ws.row_dimensions[sig_row + 2].height = 15
        
        # Place
        ws[f'A{sig_row + 3}'] = f"Place"
        ws[f'B{sig_row + 3}'] = place_left
        ws[f'K{sig_row + 3}'] = f"Place"
        ws[f'L{sig_row + 3}'] = place_right
        
        # Date
        ws[f'A{sig_row + 4}'] = f"Date"
        ws[f'B{sig_row + 4}'] = current_date
        ws[f'K{sig_row + 4}'] = f"Date"
        ws[f'L{sig_row + 4}'] = current_date
        
        # Set print area and page setup
        ws.print_area = f'A1:T{sig_row + 4}'
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToPage = True
        ws.page_setup.fitToHeight = 1
        ws.page_setup.fitToWidth = 1
        
        wb.save(file_path)
        wb.close()
        
        print(f"✨ Beautiful formatting applied to {sheet_name}")
        
    except Exception as e:
        print(f"❌ Error formatting {sheet_name}: {e}")


# ========================================
# Modified save_all_outputs function
# ========================================

def save_all_outputs(datasets: dict, month: str, config: dict):
    """
    Save all output datasets with formatted headers and titles.
    """
    output_dir = Path("./data/outputs") / month
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"💾 Saving outputs for {month}...")

    # File paths
    main_file = output_dir / "DBK Working Sheet.xlsx"
    backworking_file = output_dir / "Backworking Sheets.xlsx"

    # Define sheet configurations with their titles
    sheet_configs = {
        # Main report sheets
        "Export Statement": {
            "file": "main",
            "title": "Export Statement for Brand Rate Application",
            "custom_format": False
        },
        "DBK-1": {
            "file": "main",
            "title": "DBK-1: Bill of Materials Statement",
            "custom_format": False
        },
        "DBK-2": {
            "file": "main",
            "title": "DBK-2",
            "custom_format": False
        },
        "DBK-2A": {
            "file": "main",
            "title": "DBK-2A",
            "custom_format": False
        },
        "DBK-3": {
            "file": "main",
            "title": "DBK-3: Indigenous Purchases Statement",
            "custom_format": True  # Special formatting
        },
        "DBK-3A": {
            "file": "main",
            "title": "DBK-3A: Additional Indigenous Purchases",
            "custom_format": True  # Special formatting
        },
        "Consumption Sheet": {
            "file": "main",
            "title": "Consumption Sheet - Material Usage Analysis",
            "custom_format": False
        },
        "Calculation Sheet": {
            "file": "main",
            "title": "Calculation Sheet - Drawback Computation",
            "custom_format": False
        },
        "Annexure": {
            "file": "main",
            "title": "Annexure - Invoice-wise Summary",
            "custom_format": False
        },
        "Value Addition Sheet": {
            "file": "main",
            "title": "Value Addition Calculation Sheet",
            "custom_format": False
        },
        # Backworking sheets
        "BOM": {
            "file": "back",
            "title": "Bill of Materials Working",
            "custom_format": False
        },
        "New_BOM": {
            "file": "back",
            "title": "New BOM Processing Sheet",
            "custom_format": False
        },
        "Back Working file - Consumption": {
            "file": "back",
            "title": "Back Working - Consumption Analysis",
            "custom_format": False
        }
    }

    # Create both Excel writers and save data
    with pd.ExcelWriter(main_file, engine='openpyxl') as main_writer, \
         pd.ExcelWriter(backworking_file, engine='openpyxl') as back_writer:
        
        for sheet_name, df in datasets.items():
            if df.empty:
                print(f"⚠️ Skipping empty sheet: {sheet_name}")
                continue

            # Get configuration for this sheet
            sheet_config = sheet_configs.get(sheet_name, {
                "file": "back",
                "title": sheet_name,
                "custom_format": False
            })
            
            # Truncate sheet name to Excel's 31 character limit
            safe_sheet_name = sheet_name[:31]
            
            # DBK-3 and DBK-3A: Write without offset (they have their own structure)
            if sheet_config.get("custom_format"):
                if sheet_config["file"] == "main":
                    df.to_excel(main_writer, sheet_name=safe_sheet_name, index=False, header=False)
                    print(f"  ✓ Added '{safe_sheet_name}' to main file (custom format)")
                else:
                    df.to_excel(back_writer, sheet_name=safe_sheet_name, index=False, header=False)
                    print(f"  ✓ Added '{safe_sheet_name}' to backworking file (custom format)")
            else:
                # Write to appropriate file with data starting at row 7 (after headers)
                if sheet_config["file"] == "main":
                    df.to_excel(main_writer, sheet_name=safe_sheet_name, index=False, startrow=6)
                    print(f"  ✓ Added '{safe_sheet_name}' to main file")
                else:
                    df.to_excel(back_writer, sheet_name=safe_sheet_name, index=False, startrow=6)
                    print(f"  ✓ Added '{safe_sheet_name}' to backworking file")

    # Now add headers to all sheets in main file (except custom formatted ones)
    print(f"\n🎨 Formatting main file headers...")
    for sheet_name, df in datasets.items():
        if df.empty:
            continue
            
        sheet_config = sheet_configs.get(sheet_name, {})
        
        if sheet_config.get("file") == "main":
            safe_sheet_name = sheet_name[:31]
            
            # Apply custom formatting for DBK-3 and DBK-3A
            if sheet_config.get("custom_format"):
                format_dbk3_sheets(main_file, safe_sheet_name, df)
                print(f"  ✨ Applied custom formatting to '{safe_sheet_name}'")
            else:
                title = sheet_config.get("title", sheet_name)
                add_sheet_header(main_file, safe_sheet_name, title, config)
                print(f"  ✓ Formatted '{safe_sheet_name}'")

    # Add headers to backworking file
    print(f"\n🎨 Formatting backworking file headers...")
    for sheet_name, df in datasets.items():
        if df.empty:
            continue
            
        sheet_config = sheet_configs.get(sheet_name, {})
        
        if sheet_config.get("file") == "back":
            safe_sheet_name = sheet_name[:31]
            
            # Apply custom formatting if needed
            if sheet_config.get("custom_format"):
                format_dbk3_sheets(backworking_file, safe_sheet_name, df)
                print(f"  ✨ Applied custom formatting to '{safe_sheet_name}'")
            else:
                title = sheet_config.get("title", sheet_name)
                add_sheet_header(backworking_file, safe_sheet_name, title, config)
                print(f"  ✓ Formatted '{safe_sheet_name}'")

    print(f"\n✅ Saved main report: {main_file}")
    print(f"✅ Saved backworking file: {backworking_file}")

def create_consumption_sheet(dbk2_df: pd.DataFrame, dbk2a_df: pd.DataFrame,
                           consumption_pivot: pd.DataFrame) -> pd.DataFrame:
    """Create Consumption sheet based on steps 52-54."""
    print("Creating Consumption Sheet...")
    
    all_boe = pd.concat([dbk2_df, dbk2a_df], ignore_index=True)
    
    if all_boe.empty or consumption_pivot.empty:
        return pd.DataFrame()
    
    consumption_sheet = all_boe.copy()
    
    if 'Part Number' in consumption_sheet.columns and not consumption_pivot.empty:
        qty_lookup = consumption_pivot.set_index('Part Number')['Export Quantity'].to_dict()
        consumption_sheet['Qty Consumed'] = consumption_sheet['Part Number'].map(qty_lookup)
    
    if 'Available Qty' in consumption_sheet.columns and 'Qty Consumed' in consumption_sheet.columns:
        consumption_sheet['Balanced'] = consumption_sheet['Available Qty'] - consumption_sheet['Qty Consumed']
    
    print(f"✅ Created Consumption Sheet with {len(consumption_sheet)} rows")
    return consumption_sheet


def create_calculation_sheet(export_df: pd.DataFrame, consumption_sheet: pd.DataFrame) -> pd.DataFrame:
    """Create Calculation sheet based on steps 55-71."""
    print("🧮 Creating Calculation Sheet...")
    
    if export_df.empty:
        return pd.DataFrame()
    
    if 'Part Number of Export Product' in export_df.columns:
        count_pivot = export_df.groupby('Part Number of Export Product').size().reset_index(name='Count')
        inv_pivot = export_df.groupby(['Part Number of Export Product', 'SR']).size().reset_index(name='Count')
    else:
        return pd.DataFrame()
    
    calc_df = export_df.copy()
    calc_df['Seq'] = 0
    
    required_fields = [
        'Invoice Number', 'Invoice Date', 'SB No', 'SB Date', 'LEO Date',
        'Part Number of Export Product', 'Export Product Qty (Nos)',
        'NET Wt.', 'FOB Value as per SB (Rs)'
    ]
    
    if not consumption_sheet.empty and 'PER UNIT A. VALUE (Rs.)' in consumption_sheet.columns:
        per_unit_pivot = consumption_sheet.groupby('Description').agg({
            'Qty Consumed': 'sum',
            'Amt Claimed': 'sum',
            'PER UNIT A. VALUE (Rs.)': 'mean'
        }).reset_index()
        
        per_unit_pivot['Customs Duty Per Unit'] = (
            per_unit_pivot['Amt Claimed'] / per_unit_pivot['Qty Consumed']
        )
        
        if 'Part Number of Export Product' in calc_df.columns:
            duty_lookup = per_unit_pivot.set_index('Description')['Customs Duty Per Unit'].to_dict()
            assess_lookup = per_unit_pivot.set_index('Description')['PER UNIT A. VALUE (Rs.)'].to_dict()
            
            calc_df['Customs Duty Per Unit (Rs.)'] = calc_df['Part Number of Export Product'].map(duty_lookup)
            calc_df['Assess-able Value Per Unit (Rs.)'] = calc_df['Part Number of Export Product'].map(assess_lookup)
    
    print(f"✅ Created Calculation Sheet with {len(calc_df)} rows")
    return calc_df


def create_annexures(export_df: pd.DataFrame, calc_df: pd.DataFrame) -> tuple:
    """Create Annexure sheets based on steps 72-87."""
    print("📎 Creating Annexures...")
    
    annexure_inv = export_df.copy()
    
    if 'TOTAL DRAWBACK CLAIM (Rs.)' in annexure_inv.columns:
        annexure_inv['TOTAL DRAWBACK CLAIM (Rs.)'] = 0
    
    if not calc_df.empty and 'DRAW-BACK AMT. TOTAL (Rs.)' in calc_df.columns:
        drawback_lookup = calc_df.set_index('Invoice Number')['DRAW-BACK AMT. TOTAL (Rs.)'].to_dict()
        if 'Invoice Number' in annexure_inv.columns:
            annexure_inv['TOTAL DRAWBACK CLAIM (Rs.)'] = annexure_inv['Invoice Number'].map(drawback_lookup)
    
    if 'SB No' in annexure_inv.columns:
        annexure_sb = annexure_inv.groupby(['SB No', 'SB Date', 'LEO Date']).agg({
            'Export Product Qty (Nos)': 'sum',
            'TOTAL DRAWBACK CLAIM (Rs.)': 'sum'
        }).reset_index()
        
        fob_pivot = export_df.groupby('SB No')['FOB Value as per SB (Rs)'].sum().reset_index()
        annexure_sb = annexure_sb.merge(fob_pivot, on='SB No', how='left')
    else:
        annexure_sb = pd.DataFrame()
    
    value_addition = pd.DataFrame()
    if not calc_df.empty and 'SB No' in calc_df.columns:
        va_pivot = calc_df.groupby('SB No').agg({
            'FOB VALUE OF EXPORT PRODUCT (Rs.)': 'sum',
            'CIF VALUE TOTAL (Rs.)': 'sum'
        }).reset_index()
        
        if len(va_pivot) > 0:
            va_pivot['VA'] = ((va_pivot['FOB VALUE OF EXPORT PRODUCT (Rs.)'] - 
                             va_pivot['CIF VALUE TOTAL (Rs.)']) / 
                            va_pivot['CIF VALUE TOTAL (Rs.)']) * 100
        
        value_addition = va_pivot
    
    print(f"✅ Created Annexures: Invoice-wise ({len(annexure_inv)} rows), SB-wise ({len(annexure_sb)} rows)")
    return annexure_inv, annexure_sb, value_addition


def create_dbk_sr_numbers(dbk1_df: pd.DataFrame, dbk2_df: pd.DataFrame, 
                         dbk2a_df: pd.DataFrame, calc_df: pd.DataFrame,
                         consumption_sheet: pd.DataFrame) -> dict:
    """Create DBK serial numbers mapping based on steps 88-94."""
    print("🔢 Creating DBK Serial Numbers...")
    
    if dbk1_df.empty:
        return {}
    
    if 'Description' in dbk1_df.columns and 'Sr no.' in dbk1_df.columns:
        dbk_sr_pivot = dbk1_df.groupby('Description')['Sr no.'].apply(list).reset_index()
        
        dbk_sr_pivot['Serial_Numbers'] = dbk_sr_pivot['Sr no.'].apply(
            lambda x: '&'.join(map(str, x)) if isinstance(x, list) else str(x)
        )
        
        sr_lookup = dbk_sr_pivot.set_index('Description')['Serial_Numbers'].to_dict()
        
        for df_name, df in [('DBK-II', dbk2_df), ('DBK-IIA', dbk2a_df), 
                           ('Calculation', calc_df), ('Consumption', consumption_sheet)]:
            if not df.empty and 'Description' in df.columns:
                df['S.NO. IN DBK I STATEMENT'] = df['Description'].map(sr_lookup)
        
        print("✅ Added DBK serial number mappings")
        return sr_lookup
    
    return {}


def add_sheet_header(file_path: Path, sheet_name: str, title: str, config: dict):
    """
    Add formatted header (company name, address, sheet title) to a sheet.
    
    Parameters:
        file_path: Path to the Excel file
        sheet_name: Name of the sheet to format
        title: Title to display in row 4
        config: Configuration dictionary with company info
    """
    try:
        wb = load_workbook(file_path)
        
        if sheet_name not in wb.sheetnames:
            print(f"⚠️ Sheet '{sheet_name}' not found in workbook")
            wb.close()
            return
        
        ws = wb[sheet_name]
        
        # Determine the number of columns to merge
        max_col = ws.max_column if ws.max_column > 1 else 15
        merge_range = f"A1:{chr(64 + max_col)}1"
        merge_range_2 = f"A2:{chr(64 + max_col)}2"
        merge_range_4 = f"A4:{chr(64 + max_col)}4"
        
        # Merge cells for header rows
        ws.merge_cells(merge_range)
        ws.merge_cells(merge_range_2)
        ws.merge_cells(merge_range_4)
        
        # Set content
        ws['A1'] = config.get('company', 'Company Name')
        ws['A2'] = config.get('office_address', 'Office Address')
        ws['A4'] = title
        
        # Set fonts
        ws['A1'].font = Font(size=14, bold=True)
        ws['A2'].font = Font(size=10)
        ws['A4'].font = Font(size=10, bold=True)
        
        # Set alignment
        for cell in ['A1', 'A2', 'A4']:
            ws[cell].alignment = Alignment(horizontal='center', vertical='center')
        
        wb.save(file_path)
        wb.close()
    except Exception as e:
        print(f"❌ Error formatting sheet '{sheet_name}': {e}")

def save_all_outputs(datasets: dict, month: str, config: dict):
    """
    Save all output datasets with formatted headers and titles.
    """
    output_dir = Path("./data/outputs") / month
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"💾 Saving outputs for {month}...")

    # File paths
    main_file = output_dir / "DBK Working Sheet.xlsx"
    backworking_file = output_dir / "Backworking Sheets.xlsx"

    # Define sheet configurations with their titles
    sheet_configs = {
        # Main report sheets
        "Export Statement": {
            "file": "main",
            "title": "Export Statement for Brand Rate Application",
            "custom_format": False
        },
        "DBK-1": {
            "file": "main",
            "title": "DBK-1: Bill of Materials Statement",
            "custom_format": False
        },
        "DBK-2": {
            "file": "main",
            "title": "DBK-2",
            "custom_format": False
        },
        "DBK-2A": {
            "file": "main",
            "title": "DBK-2A",
            "custom_format": False
        },
        "DBK-3": {
            "file": "main",
            "title": "DBK-3: Indigenous Purchases Statement",
            "custom_format": True  # Special formatting
        },
        "DBK-3A": {
            "file": "main",
            "title": "DBK-3A: Additional Indigenous Purchases",
            "custom_format": True  # Special formatting
        },
        "Consumption Sheet": {
            "file": "main",
            "title": "Consumption Sheet - Material Usage Analysis",
            "custom_format": False
        },
        "Calculation Sheet": {
            "file": "main",
            "title": "Calculation Sheet - Drawback Computation",
            "custom_format": False
        },
        "Annexure": {
            "file": "main",
            "title": "Annexure - Invoice-wise Summary",
            "custom_format": False
        },
        "Value Addition Sheet": {
            "file": "main",
            "title": "Value Addition Calculation Sheet",
            "custom_format": False
        },
        # Backworking sheets
        "BOM": {
            "file": "back",
            "title": "Bill of Materials Working",
            "custom_format": False
        },
        "New_BOM": {
            "file": "back",
            "title": "New BOM Processing Sheet",
            "custom_format": False
        },
        "Back Working file - Consumption": {
            "file": "back",
            "title": "Back Working - Consumption Analysis",
            "custom_format": False
        }
    }

    # Create both Excel writers and save data
    with pd.ExcelWriter(main_file, engine='openpyxl') as main_writer, \
         pd.ExcelWriter(backworking_file, engine='openpyxl') as back_writer:
        
        for sheet_name, df in datasets.items():
            if df.empty:
                print(f"⚠️ Skipping empty sheet: {sheet_name}")
                continue

            # Get configuration for this sheet
            sheet_config = sheet_configs.get(sheet_name, {
                "file": "back",
                "title": sheet_name,
                "custom_format": False
            })
            
            # Truncate sheet name to Excel's 31 character limit
            safe_sheet_name = sheet_name[:31]
            
            # DBK-3 and DBK-3A: Write without offset (they have their own structure)
            if sheet_config.get("custom_format"):
                if sheet_config["file"] == "main":
                    df.to_excel(main_writer, sheet_name=safe_sheet_name, index=False, header=False)
                    print(f"  ✓ Added '{safe_sheet_name}' to main file (custom format)")
                else:
                    df.to_excel(back_writer, sheet_name=safe_sheet_name, index=False, header=False)
                    print(f"  ✓ Added '{safe_sheet_name}' to backworking file (custom format)")
            else:
                # Write to appropriate file with data starting at row 7 (after headers)
                if sheet_config["file"] == "main":
                    df.to_excel(main_writer, sheet_name=safe_sheet_name, index=False, startrow=6)
                    print(f"  ✓ Added '{safe_sheet_name}' to main file")
                else:
                    df.to_excel(back_writer, sheet_name=safe_sheet_name, index=False, startrow=6)
                    print(f"  ✓ Added '{safe_sheet_name}' to backworking file")

    # Now add headers to all sheets in main file (except custom formatted ones)
    print(f"\n🎨 Formatting main file headers...")
    for sheet_name, df in datasets.items():
        if df.empty:
            continue
            
        sheet_config = sheet_configs.get(sheet_name, {})
        
        if sheet_config.get("file") == "main":
            safe_sheet_name = sheet_name[:31]
            
            # Apply custom formatting for DBK-3 and DBK-3A
            if sheet_config.get("custom_format"):
                format_dbk3_sheets(main_file, safe_sheet_name, df)
                print(f"  ✨ Applied custom formatting to '{safe_sheet_name}'")
            else:
                title = sheet_config.get("title", sheet_name)
                add_sheet_header(main_file, safe_sheet_name, title, config)
                print(f"  ✓ Formatted '{safe_sheet_name}'")

    # Add headers to backworking file
    print(f"\n🎨 Formatting backworking file headers...")
    for sheet_name, df in datasets.items():
        if df.empty:
            continue
            
        sheet_config = sheet_configs.get(sheet_name, {})
        
        if sheet_config.get("file") == "back":
            safe_sheet_name = sheet_name[:31]
            
            # Apply custom formatting if needed
            if sheet_config.get("custom_format"):
                format_dbk3_sheets(backworking_file, safe_sheet_name, df)
                print(f"  ✨ Applied custom formatting to '{safe_sheet_name}'")
            else:
                title = sheet_config.get("title", sheet_name)
                add_sheet_header(backworking_file, safe_sheet_name, title, config)
                print(f"  ✓ Formatted '{safe_sheet_name}'")

    print(f"\n✅ Saved main report: {main_file}")
    print(f"✅ Saved backworking file: {backworking_file}")


def main():
    """Main processing function implementing all 94 steps."""
    print("🚀 Starting Autoliv DBK Automation Process")
    print("=" * 50)
    
    config = load_config("config.yaml")
    print("✅ Configuration loaded")
    
    datasets = read_input_files(Path("./data/inputs"), config)
    
    months = config.get("months", [])
    print('Month length ', len(months))
    
    for i, month in enumerate(months):
        print(f"\n📅 Processing {month}")
        print("-" * 30)
        
        month_data = datasets.get(month, {})
        output_datasets = {}
        
        sb_df = month_data.get("sb", pd.DataFrame())
        current_esr_df = month_data.get("export_sales", pd.DataFrame())
        boe_df = month_data.get("boe", pd.DataFrame())
        bom_df = month_data.get("bom", pd.DataFrame())
        
        print('i + 1', i + 1)
        previous_month = months[i + 1] if i + 1 < len(months) else None
        print('previous_month', previous_month)
        previous_month_data = datasets.get(previous_month, {}) if previous_month else {}
        print('previous_month_data keys:', previous_month_data.keys())
        previous_esr_df = previous_month_data.get("export_sales", pd.DataFrame())
        print(f"current_esr_df shape: {current_esr_df.shape}")
        print(f"previous_esr_df shape: {previous_esr_df.shape}")
        print(f"🔁 Previous month: {previous_month}")

        if sb_df.empty:
            print(f"⚠️ No SB data for {month}, skipping...")
            continue

        # Process SB data
        processed_sb = process_sb_data(sb_df, current_esr_df, previous_esr_df, config, month)
        print('Saving processed SB data...')
        processed_sb.to_excel(f"./data/outputs/{month}/Data for DBK.xlsx", sheet_name="Data For DBK", index=False)        
    
        # Create Export Statement
        export_statement = create_export_statement(processed_sb, config, month)
        output_datasets["Export Statement"] = export_statement
        
        # Create BOM Working
        bom_file_path = f"./data/inputs/{month}/BOMWORKING.xlsx"
        bom_parts, new_bom = create_bom_working(
            export_statement,
            bom_file=bom_file_path,
            bom_sheet="BOM",
            config=config,
            month=month
        )
        output_datasets["BOM"] = bom_parts  # Add BOM to backworking sheets
        output_datasets["DBK-1"] = bom_parts  # Also add as DBK-1 for main file
        
        # Create consumption data for DBK-2 and DBK-2A
        cols_to_keep = ["Sr No", "Name of the material /component", "part no", "Export quantity"]
        available_cols = [c for c in cols_to_keep if c in bom_parts.columns]
            
        dbk1_df = output_datasets["DBK-1"]

        if (
            not dbk1_df.empty
            and "part no" in dbk1_df.columns
            and "Export quantity" in dbk1_df.columns
        ):
            consumption_df = (
                dbk1_df.groupby(["part no", "Name of the material /component"], as_index=False)["Export quantity"]
                .sum()
                .rename(columns={"Export quantity": "Total Export quantity"})
            )
            output_datasets["Back Working file - Consumption"] = consumption_df
            print(f"✅ Created consumption dataframe with {len(consumption_df)} rows")
        else:
            consumption_df = pd.DataFrame(
                columns=["part no", "Name of the material /component", "Total Export quantity"]
            )
            output_datasets["Back Working file - Consumption"] = consumption_df
            print("⚠️ Created empty consumption dataframe")
        
        # Create DBK-2 and DBK-2A
        print(f"\n🔄 Creating DBK-2 and DBK-2A statements...")
        print(f"   BOE data rows: {len(boe_df)}")
        print(f"   Consumption data rows: {len(consumption_df)}")
        
        dbk2, dbk2a = create_dbk_statements(
            boe_df=boe_df,
            consumption_df=consumption_df,
            month=month,
            config=config
        )
        
        # Add to output datasets with exact sheet names
        output_datasets["DBK-2"] = dbk2
        output_datasets["DBK-2A"] = dbk2a
        dbk3, dbk3a = create_dbk3_statements(config=config, month=month)
        output_datasets["DBK-3"] = dbk3
        output_datasets["DBK-3A"] = dbk3a
        print(f"\n📊 Output datasets summary:")
        for sheet_name, df in output_datasets.items():
            print(f"   - {sheet_name}: {len(df)} rows")
        
        # Save all outputs
        save_all_outputs(output_datasets, month, config)
        
        print(f"✅ Completed processing for {month}")
    
    print("\n🎉 All months processed successfully!")
    print("=" * 50)


if __name__ == "__main__":
    main()