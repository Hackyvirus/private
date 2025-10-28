
    
import yaml
import pandas as pd
from pathlib import Path
import numpy as np
import warnings
warnings.filterwarnings('ignore')

from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment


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
    
    print("\n📂 Reading input files...")
    print("="*50)
    
    for month in months:
        month_dir = base_dir / month
        month_datasets = {}
        
        print(f"\n📁 Processing folder: {month_dir}")
        
        for name, file_name in config["inputs"].items():
            full_path = month_dir / file_name
            
            print(f"   Looking for: {full_path}")
            
            if full_path.exists():
                try:
                    if file_name.lower().endswith(('.xlsx', '.xls')):
                        df = pd.read_excel(full_path, engine='openpyxl' if file_name.endswith('.xlsx') else 'xlrd')
                        month_datasets[name] = df
                        print(f"   ✅ Loaded {name}: {len(df)} rows, {len(df.columns)} columns")
                    else:
                        continue
                except Exception as e:
                    print(f"   ❌ Failed to load {full_path.name}: {e}")
            else:
                print(f"   ⚠️ File NOT FOUND: {full_path}")
        
        datasets[month] = month_datasets
        print(f"\n   📊 {month} Summary: {len(month_datasets)} files loaded")
    
    print("\n" + "="*50)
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
    
    print(f"\nProcessing SB data for {month}...")
    sb_df = sb_df.copy()
    
    print(f"SB Columns available: {list(sb_df.columns)}")
    
    # Step 4: Add Plant column
    if 'Plant' not in sb_df.columns:
        sb_df.insert(0, 'Plant', '')
        print("Step 4) Plant Column Added")
    
    # Step 5: Map plants using address
    address_col = find_column(sb_df, ['Exporter Address'])
    if address_col:
        sb_df['Plant'] = sb_df[address_col].apply(map_plant)
        print(f"Step 5) Mapped plants using column: {address_col}")
    else:
        print("Warning: No exporter address column found")
    
    # Step 7A: Filter by scheme code
    scheme_col = find_column(sb_df, ['Scheme Code'])
    if scheme_col:
        valid_schemes = config["filter_conditions"].get("scheme_codes", [19, 43])
        sb_df = sb_df[sb_df[scheme_col].isin(valid_schemes)]
        print(f"Step 7A) Applied scheme code filter: {len(sb_df)} rows remaining")
    
    # Step 7B: Filter by DBK_SNo
    dbk_col = find_column(sb_df, ['DBK_SNo'])
    if dbk_col:
        mask = (sb_df[dbk_col].astype(str).str.startswith('9807') & 
                sb_df[dbk_col].astype(str).str.endswith('B'))
        sb_df = sb_df[mask]
        print(f"Step 7B) Applied DBK_SNo filter: {len(sb_df)} rows remaining")
    
    # Step 10: Create Unique column
    if 'Unique' not in sb_df.columns:
        sb_df['Unique'] = ''
    if 'Export Item No.' not in sb_df.columns:
        sb_df['Export Item No.'] = ''
    
    invoice_col = find_column(sb_df, ['Invoice Number'])
    item_col = find_column(sb_df, ['Item SNO'])
    
    if invoice_col and item_col:
        sb_df['Unique'] = sb_df[invoice_col].astype(str) + sb_df[item_col].astype(str)
        print(f"Step 10) Created unique key using: {invoice_col} + {item_col}")
    
    # Step 13: Map Export Item No. from ESR files
    print("\n📋 Processing ESR Data...")
    print(f"   Current ESR empty? {current_esr_df.empty}")
    print(f"   Previous ESR empty? {pre_esr_df.empty}")
    
    # ⭐ FIX: Use OR condition instead of AND
    if not current_esr_df.empty or not pre_esr_df.empty:
        
        # Track which ESRs are available
        has_current = not current_esr_df.empty
        has_previous = not pre_esr_df.empty
        
        print(f"\n   ESR Availability:")
        print(f"   Current ESR: {'✅ Available' if has_current else '❌ Not Available'}")
        print(f"   Previous ESR: {'✅ Available' if has_previous else '❌ Not Available'}")
        
        # --- 1. Process CURRENT ESR if available ---
        if has_current:
            print(f"\n   🔍 Processing CURRENT ESR...")
            print(f"   Current ESR shape: {current_esr_df.shape}")
            print(f"   Current ESR Columns: {list(current_esr_df.columns)}")
            
            esr_invoice_col = find_column(current_esr_df, ['Invoice Number'])
            esr_item_col = find_column(current_esr_df, ['Sequence'])
            
            print(f"   Found columns - Invoice: {esr_invoice_col}, Item: {esr_item_col}")
            
            if esr_invoice_col and esr_item_col:
                current_esr_df['Unique'] = (
                    current_esr_df[esr_invoice_col].astype(str)
                    + current_esr_df[esr_item_col].astype(str)
                )
                print(f"   ✅ Created 'Unique' key in current ESR ({len(current_esr_df)} rows)")
                print(f"   Sample Unique keys: {current_esr_df['Unique'].head(3).tolist()}")
                
                # Map Item Code from current ESR
                item_code_col = find_column(current_esr_df, ['Item Code'])
                print(f"   Found Item Code column: {item_code_col}")
                
                if item_code_col:
                    lookup_dict = current_esr_df.set_index('Unique')[item_code_col].to_dict()
                    print(f"   Created lookup dictionary with {len(lookup_dict)} entries")
                    
                    sb_df['Export Item No.'] = sb_df['Unique'].map(lookup_dict)
                    matched = sb_df['Export Item No.'].notna().sum()
                    print(f"   ✅ Step 13A: Mapped {matched}/{len(sb_df)} items from CURRENT ESR")
        
        # --- 2. Process PREVIOUS ESR if available (for fallback) ---
        if has_previous:
            print(f"\n   🔍 Processing PREVIOUS ESR (Fallback)...")
            print(f"   Previous ESR shape: {pre_esr_df.shape}")
            print(f"   Previous ESR Columns: {list(pre_esr_df.columns)}")
            
            pre_esr_invoice_col = find_column(pre_esr_df, ['Invoice Number'])
            pre_esr_item_col = find_column(pre_esr_df, ['Sequence'])
            
            print(f"   Found columns - Invoice: {pre_esr_invoice_col}, Item: {pre_esr_item_col}")
            
            if pre_esr_invoice_col and pre_esr_item_col:
                pre_esr_df['Unique'] = (
                    pre_esr_df[pre_esr_invoice_col].astype(str)
                    + pre_esr_df[pre_esr_item_col].astype(str)
                )
                print(f"   ✅ Created 'Unique' key in previous ESR ({len(pre_esr_df)} rows)")
                print(f"   Sample Unique keys: {pre_esr_df['Unique'].head(3).tolist()}")
                
                # Fallback: Fill missing Export Item No. from previous ESR
                pre_item_code_col = find_column(pre_esr_df, ['Item Code'])
                print(f"   Found Item Code column: {pre_item_code_col}")
                
                if pre_item_code_col:
                    # Count how many are still missing
                    missing_before = sb_df['Export Item No.'].isna().sum()
                    print(f"   Items missing before fallback: {missing_before}")
                    
                    lookup_dict_prev = pre_esr_df.set_index('Unique')[pre_item_code_col].to_dict()
                    print(f"   Created fallback lookup dictionary with {len(lookup_dict_prev)} entries")
                    
                    sb_df['Export Item No.'] = sb_df['Export Item No.'].fillna(
                        sb_df['Unique'].map(lookup_dict_prev)
                    )
                    
                    missing_after = sb_df['Export Item No.'].isna().sum()
                    filled = missing_before - missing_after
                    print(f"   ✅ Step 13B: Filled {filled} items from PREVIOUS ESR (fallback)")
                    print(f"   Items still missing: {missing_after}")
        
        # --- 3. Summary ---
        total_items = len(sb_df)
        matched_items = sb_df['Export Item No.'].notna().sum()
        unmatched_items = sb_df['Export Item No.'].isna().sum()
        
        print(f"\n📈 ESR Mapping Summary:")
        print(f"   Total items: {total_items}")
        print(f"   Matched: {matched_items} ({matched_items/total_items*100:.1f}%)")
        print(f"   Unmatched: {unmatched_items} ({unmatched_items/total_items*100:.1f}%)")
        
        if unmatched_items > 0:
            print(f"\n   ⚠️ Sample unmatched Unique keys:")
            unmatched_keys = sb_df[sb_df['Export Item No.'].isna()]['Unique'].head(5).tolist()
            for key in unmatched_keys:
                print(f"      - {key}")
    else:
        print("\n⚠️ Warning: No ESR data available (neither current nor previous)")
    
    # Step 14: Remove development items (starting with 'I')
    if 'Export Item No.' in sb_df.columns:
        initial_count = len(sb_df)
        sb_df = sb_df[~sb_df['Export Item No.'].astype(str).str.startswith('I')]
        removed_count = initial_count - len(sb_df)
        print(f"\nStep 14) Removed {removed_count} development items (starting with 'I')")
    
    # Step 15: Count BR applications
    if 'Plant' in sb_df.columns and 'Port Code' in sb_df.columns:
        print("\n📊 Counting unique Port Codes by Plant for BR applications")
        
        result = (
            sb_df[sb_df['Plant'].isin(['INBD', 'AIB', 'AIX'])]
            .groupby('Plant')['Port Code']
            .nunique()
            .reset_index(name='Unique_PortCode_Count')
        )
        
        if len(result) > 0:
            print(f"\n   Plant-wise BR Applications:")
            for _, row in result.iterrows():
                print(f"   {row['Plant']}: {row['Unique_PortCode_Count']} application(s)")
            print(f"\n   Total BR Applications required: {result['Unique_PortCode_Count'].sum()}")
        
        print(f"   Total records processed: {len(sb_df)}")
    else:
        print("\n⚠️ Warning: 'Plant' or 'Port Code' column not found")
    
    return sb_df


def create_export_statement(sb_df: pd.DataFrame, config: dict, month: str, output_base: Path = Path("./data/outputs")) -> pd.DataFrame:
    """
    Create Export Statement based on SB data and configuration.
    Dynamically saves to: ./data/outputs/<month>/export-statement.xlsx
    """
    if sb_df.empty:
        print(f"⚠️ No SB data for {month}, skipping Export Statement creation.")
        return pd.DataFrame()

    print(f"\n📋 Creating Export Statement for {month}...")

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
    print(f"\n🔧 Creating BOM Working for {month}...")

    # --- Load BOM if not provided ---
    if bom_df is None:
        if bom_file is None:
            raise ValueError("Either bom_df or bom_file must be provided!")

        print(f"📖 Reading BOM from: {bom_file}")

        # Try to find the correct header row automatically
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

    # --- Identify 'parent' column ---
    parent_col = None
    for col in bom_df.columns:
        if str(col).lower().strip() == 'parent':
            parent_col = col
            break

    if parent_col is None:
        print(f"\n❌ ERROR: 'parent' column not found!")
        print(f"Available columns: {list(bom_df.columns)}")
        raise KeyError("'parent' column not found in BOM DataFrame")

    # --- Output path ---
    base_dir = Path("./data/outputs")
    month_dir = base_dir / month
    month_dir.mkdir(parents=True, exist_ok=True)
    file_path = month_dir / "bom-working-file.xlsx"

    # --- Columns for BOM Working ---
    columns = [
        "Sr No", "Name of the material /component", "part no", "Qty",
        "Technical characteristic", "whether imported or indigenous", "UQC",
        "Gross Qty Required", "Recoverable Wastage", "Irrecoverable Wastage",
        "Per Unit Wastage", "ByProduct Qty", "ByProduct Price",
        "Net Qty", "Remarks", "Export quantity"
    ]

    bom_working_df = pd.DataFrame(columns=columns)

    # --- Build BOM rows ---
    unique_export_parts = export_df['Part Number of Export Product'].dropna().unique()
    print(f"🔍 Processing {len(unique_export_parts)} unique export parts")

    dbk_counter = 1
    for product in unique_export_parts:
        product_rows = export_df[export_df['Part Number of Export Product'] == product]

        # Export product row
        export_row = {
            "Sr No": "Export Product",
            "Name of the material /component": product_rows.iloc[0].get(
                "DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL", ""
            ),
            "part no": product,
            "Export quantity": product_rows["QTY(Nos)"].sum(),
            "Technical characteristic": product_rows["DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL"].iloc[0]
        }
        bom_working_df = pd.concat([bom_working_df, pd.DataFrame([export_row], columns=columns)], ignore_index=True)

        # BOM child rows
        product_bom = bom_df[bom_df[parent_col] == product]
        if len(product_bom) > 0:
            print(f"   ✅ {product}: {len(product_bom)} BOM entries")
            for _, r in product_bom.iterrows():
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
                    "Export quantity": export_row["Export quantity"]
                }
                bom_working_df = pd.concat([bom_working_df, pd.DataFrame([dbk_row], columns=columns)], ignore_index=True)
                dbk_counter += 1

    # --- Save to Excel ---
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


def create_dbk_statements(new_bom: pd.DataFrame, export_df: pd.DataFrame, 
                         boe_df: pd.DataFrame) -> tuple:
    """Create DBK-I, DBK-II, and DBK-IIA statements based on steps 32-51."""
    print("📄 Creating DBK Statements...")
    
    dbk1_df = new_bom.copy()
    
    if 'Name of the material /component' in dbk1_df.columns:
        dbk1_df = dbk1_df[~dbk1_df['Name of the material /component'].str.contains('Thread', na=False)]
    
    if not export_df.empty and 'Part Number of Export Product' in export_df.columns:
        qty_lookup = export_df.groupby('Part Number of Export Product')['Export Product Qty (Nos)'].sum()
        if 'Part Number' in dbk1_df.columns:
            dbk1_df['Export Quantity'] = dbk1_df['Part Number'].map(qty_lookup)
    
    if 'Export Quantity' in dbk1_df.columns and 'Quantity' in dbk1_df.columns:
        dbk1_df['Consumption Quantity'] = dbk1_df['Export Quantity'] * dbk1_df['Quantity']
    
    if not dbk1_df.empty:
        consumption_pivot = dbk1_df.groupby(['Name of the material /component', 'Part Number']).agg({
            'Export Quantity': 'sum'
        }).reset_index()
        consumption_pivot.name = 'Consumption'
    else:
        consumption_pivot = pd.DataFrame()
    
    dbk2_df = pd.DataFrame()
    dbk2a_df = pd.DataFrame()
    
    if not boe_df.empty and not export_df.empty:
        if 'LEO Date' in export_df.columns:
            first_leo = pd.to_datetime(export_df['LEO Date']).min()
            three_months_ago = first_leo - pd.DateOffset(months=3)
            
            if 'Import Date' in boe_df.columns:
                boe_df['Import Date'] = pd.to_datetime(boe_df['Import Date'])
                dbk2_df = boe_df[boe_df['Import Date'] < three_months_ago].copy()
                dbk2a_df = boe_df[boe_df['Import Date'] >= three_months_ago].copy()
    
    print(f"✅ Created DBK-I ({len(dbk1_df)} rows), DBK-II ({len(dbk2_df)} rows), DBK-IIA ({len(dbk2a_df)} rows)")
    return dbk1_df, dbk2_df, dbk2a_df, consumption_pivot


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


def save_all_outputs(datasets: dict, month: str, config: dict):
    """Save all processed data to Excel files."""
    output_dir = Path("./data/outputs") / month
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"\n💾 Saving outputs for {month}...")
    
    main_file = output_dir / "DBK_Working_Sheet.xlsx"
    
    with pd.ExcelWriter(main_file, engine='xlsxwriter') as writer:
        for sheet_name, df in datasets.items():
            if not df.empty:
                df.to_excel(writer, sheet_name=sheet_name, index=False)
    
    print(f"✅ Saved main working file: {main_file}")


def main():
    """Main processing function implementing all 94 steps."""
    print("🚀 Starting Autoliv DBK Automation Process")
    print("=" * 50)
    
    # Load configuration
    config = load_config("config.yaml")
    print("✅ Configuration loaded")
    
    # Read all input files
    datasets = read_input_files(Path("./data/inputs"), config)
    
    # Get list of months to process
    months = config.get("months", [])
    print(f'\nTotal months to process: {len(months)}')
    
    for i, month in enumerate(months):
        print(f"\n{'='*60}")
        print(f"📅 Processing {month} (index {i})")
        print('='*60)
        
        month_data = datasets.get(month, {})
        output_datasets = {}
        
        # Get current month data
        sb_df = month_data.get("sb", pd.DataFrame())
        current_esr_df = month_data.get("export_sales", pd.DataFrame())
        boe_df = month_data.get("boe", pd.DataFrame())
        bom_df = month_data.get("bom", pd.DataFrame())
        
        print(f"\n📦 Current Month ({month}) Data Loaded:")
        print(f"   SB: {len(sb_df)} rows")
        print(f"   ESR (export_sales): {len(current_esr_df)} rows")
        print(f"   BOE: {len(boe_df)} rows")
        print(f"   BOM: {len(bom_df)} rows")
        
        # ⭐ SMART PREVIOUS MONTH DETECTION
        # Determines chronological previous month, not just list order
        from datetime import datetime
        
        # Try to parse current month
        try:
            current_month_dt = datetime.strptime(month, "%B")
            previous_month = None
            
            # Look through all months to find chronologically previous one
            for other_month in months:
                if other_month == month:
                    continue
                try:
                    other_month_dt = datetime.strptime(other_month, "%B")
                    # Check if other_month is chronologically before current month
                    if other_month_dt.month < current_month_dt.month:
                        # This could be the previous month
                        if previous_month is None:
                            previous_month = other_month
                        else:
                            # Choose the closest one (highest month number that's still less)
                            prev_dt = datetime.strptime(previous_month, "%B")
                            if other_month_dt.month > prev_dt.month:
                                previous_month = other_month
                except:
                    continue
            
            print(f"\n🔁 Chronological previous month for {month}: {previous_month if previous_month else 'None'}")
        except:
            # Fallback to list order if month name parsing fails
            print(f"\n⚠️ Could not parse month name, using list order")
            previous_month = months[i + 1] if i + 1 < len(months) else None
            print(f"🔁 Previous month (by list order): {previous_month if previous_month else 'None'}")
        
        if previous_month:
            print(f"\n🔁 Previous month detected: {previous_month}")
            print(f"   Checking if {previous_month} data exists in datasets...")
            
            if previous_month in datasets:
                print(f"   ✅ {previous_month} folder found in datasets")
                previous_month_data = datasets[previous_month]
                
                # List what's available in previous month
                print(f"   Available files in {previous_month}:")
                for key, df in previous_month_data.items():
                    print(f"      - {key}: {len(df)} rows")
                
                # Get previous ESR
                previous_esr_df = previous_month_data.get("export_sales", pd.DataFrame())
                
                if not previous_esr_df.empty:
                    print(f"   ✅ Previous ESR loaded: {len(previous_esr_df)} rows")
                else:
                    print(f"   ❌ Previous ESR is EMPTY or not found!")
            else:
                print(f"   ❌ {previous_month} NOT found in datasets!")
                previous_esr_df = pd.DataFrame()
        else:
            print(f"\n🔁 Previous month: None (this is the first month)")
            previous_esr_df = pd.DataFrame()
        
        # Enhanced debugging
        print(f"\n📊 ESR Availability Check:")
        print(f"   Current ESR: {'✅ Available' if not current_esr_df.empty else '❌ Empty'} (shape: {current_esr_df.shape})")
        print(f"   Previous ESR: {'✅ Available' if not previous_esr_df.empty else '❌ Empty'} (shape: {previous_esr_df.shape})")

        if sb_df.empty:
            print(f"⚠️ No SB data for {month}, skipping...")
            continue

        # Process SB data with both current and previous ESR
        processed_sb = process_sb_data(sb_df, current_esr_df, previous_esr_df, config, month)
        output_datasets["Data_for_DBK"] = processed_sb
        
        # Create export statement
        export_statement = create_export_statement(processed_sb, config, month)
        output_datasets["Export_Statement"] = export_statement
        
        # Create BOM working
        bom_file_path = f"./data/inputs/{month}/BOMWORKING.xlsx"
        bom_parts, new_bom = create_bom_working(
            export_statement,
            bom_file=bom_file_path,
            bom_sheet="BOM",
            config=config,
            month=month
        )
        
        # output_datasets["BOM"] = bom_parts
        # output_datasets["New_BOM"] = new_bom
        
        # dbk1, dbk2, dbk2a, consumption_pivot = create_dbk_statements(
        #     new_bom, export_statement, boe_df
        # )
        # output_datasets["DBK-I"] = dbk1
        # output_datasets["DBK-II"] = dbk2
        # output_datasets["DBK-IIA"] = dbk2a
        # output_datasets["Back_Working_Consumption"] = consumption_pivot
        
        # consumption_sheet = create_consumption_sheet(dbk2, dbk2a, consumption_pivot)
        # output_datasets["Consumption_Sheet"] = consumption_sheet
        
        # calculation_sheet = create_calculation_sheet(export_statement, consumption_sheet)
        # output_datasets["Calculation_Sheet"] = calculation_sheet
        
        # annexure_inv, annexure_sb, value_addition = create_annexures(
        #     export_statement, calculation_sheet
        # )
        # output_datasets["Annexure_Invoice_Wise"] = annexure_inv
        # output_datasets["Annexure_SB_Wise"] = annexure_sb
        # output_datasets["Value_Addition"] = value_addition
        
        # sr_lookup = create_dbk_sr_numbers(
        #     dbk1, dbk2, dbk2a, calculation_sheet, consumption_sheet
        # )
        
        # Save all outputs
        save_all_outputs(output_datasets, month, config)
        
        print(f"\n✅ Completed processing for {month}")
    
    print("\n" + "="*60)
    print("🎉 All months processed successfully!")
    print("="*60)


if __name__ == "__main__":
    main()    