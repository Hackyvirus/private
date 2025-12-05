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

def format_date_ddmmyyyy(value):
    try:
        return pd.to_datetime(value).strftime("%d/%m/%Y")
    except:
        return ""
        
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

def process_sb_data(dbk_df: pd.DataFrame) -> pd.DataFrame:
    return dbk_df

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
    export_df["Part Number of Export Product"] = sb_df.get("Part Number of Export Product")
    export_df["DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL"] = sb_df.get("Description")
    export_df["QTY(Nos)"] = sb_df.get("QTY")
    export_df["FOB VALUE as per SB (Rs)"] = sb_df.get("DBK_Value")
    export_df["PM  VALUE as per SB (Rs)"] = sb_df.get("DBK_Value") * 1.1
    export_df["NET Wt"] = sb_df.get("SQC MSR")
    export_df["Part Number of Export Product"] = sb_df.get("Part Number of Export Product")

    # Step 18: Calculated columns
    air_dbk_percent = config.get("parameters", {}).get("air_dbk_percent", 0.02)
    export_df["AIR DBK"] = sb_df.get("DBK_Value") * 0.02
    export_df["Total Shipment"] = export_df.groupby("Part Number of Export Product")["QTY(Nos)"].transform("sum")

    unique_sb_no = export_df["SB No"].unique()
    unique_value = len(unique_sb_no)
    unique_row = pd.Series("", index=export_df.columns)
    unique_row.iloc[0] = "Unique Values"
    unique_row.iloc[3] = unique_value

    cols_to_sum = ["QTY(Nos)", "FOB VALUE as per SB (Rs)", "PM  VALUE as per SB (Rs)","NET Wt","AIR DBK"]
    total_row = export_df[cols_to_sum].sum().round()
    total_row = total_row.reindex(export_df.columns, fill_value="")
    total_row.iloc[0] = "TOTAL"
    export_df["SR"] = range(1, len(export_df) + 1)
    empty_row = pd.Series("", index=export_df.columns)

    export_df.loc[len(export_df)] = empty_row
    export_df.loc[len(export_df)] = unique_row
    export_df.loc[len(export_df)] = empty_row
    export_df.loc[len(export_df)] = total_row

    with pd.ExcelWriter(export_statement_path, mode="a", if_sheet_exists="overlay", engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name="Export Statement sheet", index=False, startrow=6)
       
    print(f"✅ Export Statement created: {len(export_df)} rows")
    return export_df


def create_bom_working(export_df: pd.DataFrame, bom_file: str, bom_sheet: str, config: dict, month: str) -> tuple:
    """Create BOM Working file (Steps 20-42)"""
    print(f"🔧 Creating BOM Working for {month}...")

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
                'Qty' : product_rows.iloc[0].get("QTY(Nos)", ""),
                "Technical characteristic": product_rows.iloc[0].get("DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL", ""),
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

    print(f"✅ BOM Working saved: {len(bom_working_df)} rows")
    return bom_working_df, export_df


def map_to_dbk_format(rows, serial_no, required_qty=0, consumption_df=pd.DataFrame(), part_no=0):
    """Map BOE rows to DBK format"""
    not_found = 0
    not_found_rows = []
    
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
        match = consumption_df.loc[consumption_df['part no'] == part_no]
        
        if not match.empty:
            description = match['Name of the material /component'].iloc[0]
        else:
            description = None
        
        print('description')
        print(description)
        print('part_no')
        print(part_no)
 
        stock_available = qty_imported - remaining_qty
        remaining_qty -= qty_imported
        remaining_qty = max(remaining_qty, 0)
        bcd_amount = to_float(row.get("BCD Amount", 0))
        sws_10 = round(bcd_amount * 0.10, 2)
        total_duty = round(bcd_amount + sws_10, 2)
        
        mapped_row = {
            "SR. NO.": serial_no,
            "DESCRIPTION": description,
            "TECH. CHAR.": description,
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
    
    print("mapped_rows++")
    print(len(mapped_rows))
    
    for mapped_row in mapped_rows:
        print('row type', type(mapped_row))
        desc = mapped_row.get('DESCRIPTION')
        print('row.get)', desc)
        print('Cusmption DataFrame',consumption_df['Name of the material /component'].values)
        
        if desc is not None and desc not in consumption_df['Name of the material /component'].values:
            print('Not Found the Description', desc)
            print('not_found', not_found)
            not_found_rows.append(desc)
            not_found += 1
            print('not_found', not_found)
    
    print('*** not found', not_found)
    print('not_found_rows')
    print(not_found_rows)
    
    return mapped_rows, not_found_rows

all_not_found_rows = []

def create_dbk_statements(boe_df: pd.DataFrame, consumption_df: pd.DataFrame, month: str, config: dict) -> tuple:
    """Create DBK-2 and DBK-2A (Steps 48-51)"""
    print(f"🔍 Creating DBK-2 and DBK-2A for {month}...")
    if consumption_df.empty or boe_df.empty:
        print("⚠️ Consumption or BOE data is empty!")
        return pd.DataFrame(), pd.DataFrame()

    try:
        month_str = month.strip()
        for fmt in ["%B %Y", "%B-%Y", "%b %Y", "%b-%Y", "%B", "%b"]:
            try:
                current_date = datetime.strptime(month_str, fmt)
                if fmt in ["%B", "%b"]:
                    current_date = current_date.replace(year=datetime.now().year)
                break
            except:
                continue
        current_month_start = current_date.replace(day=1)
        print('current_month_start',current_month_start)
    except Exception as e:
        print(f"❌ Error parsing month '{month}': {e}")
        return pd.DataFrame(), pd.DataFrame()

    desc_col = find_column(boe_df, ['Description', 'DESCRIPTION'])
    print("desc_col")
    print(desc_col)
    qty_col = find_column(boe_df, ['QTY', 'Quantity'])
    date_col = find_column(boe_df, ['B/E Date', 'BOE Date', 'Date'])
    
    if not all([desc_col, qty_col, date_col]):
        print(f"❌ Missing required columns in BOE")
        return pd.DataFrame(), pd.DataFrame()

    boe_df = boe_df.copy()
    boe_df['BE Date'] = pd.to_datetime(boe_df[date_col], errors='coerce', dayfirst=True)
    boe_df = boe_df[boe_df['BE Date'].notna()]

    boe_df_filtered = boe_df[boe_df['BE Date'] < current_month_start].copy()
    print(f"📊 BOE rows (excluding current month): {len(boe_df_filtered)}")

    dbk2_rows, dbk2a_rows = [], []
    serial_no_dbk2 = 1
    serial_no_dbk2a = 1

    for idx, row in consumption_df.iterrows():
        part_no = str(row.get('part no', '')).strip()
        description = str(row.get('Name of the material /component', '')).strip()
        required_qty = pd.to_numeric(row.get('Total Export quantity', 0), errors='coerce')

        print(f"\n🔹 Processing: {part_no} | Required Qty: {required_qty}")
        if pd.isna(required_qty) or required_qty <= 0 or not part_no:
            continue

        matching_boe = boe_df_filtered[
            (boe_df_filtered[desc_col].astype(str).str.contains(part_no, case=False, na=False)) |
            (boe_df_filtered[desc_col].astype(str).str.contains(description, case=False, na=False) if description else False)
        ].copy()
  
        if matching_boe.empty:
            print(f"⚠️ No matching BOE entries found for {part_no}")
            continue

        matching_boe = matching_boe.sort_values('BE Date')
        print('matching_boe')
        print(matching_boe)

        cumulative_qty_total = 0
        total_selected_rows = []
        for _, boe_row in matching_boe.iterrows():
            print('len(total_selected_rows)',len(total_selected_rows))
            boe_qty = pd.to_numeric(boe_row.get(qty_col, 0), errors='coerce')
            print('boe_qty',boe_qty)
            if pd.isna(boe_qty) or boe_qty <= 0:
                continue
            print('boe_row',boe_row)
            total_selected_rows.append(boe_row)
            print('total_selected_rows',total_selected_rows)
            cumulative_qty_total += boe_qty
            print('cumulative_qty_total',cumulative_qty_total)
            print('required_qty',required_qty)
            if cumulative_qty_total >= required_qty:
                break
            print('total_selected_rows')
            print(total_selected_rows)
            print('current_month_start',current_month_start)

        total_count = len(total_selected_rows)
        

        print('Bill of date')
        print(total_selected_rows[0]["BE Date"])
        first_prev_month = current_month_start - pd.DateOffset(months=1)
        second_prev_month = current_month_start - pd.DateOffset(months=2)
        third_prev_month = current_month_start - pd.DateOffset(months=3) 

        for row in total_selected_rows:
            current_row_date = pd.to_datetime(row["BE Date"])
            print('current_row_date',current_row_date)
            is_recent = current_row_date >= third_prev_month

            if is_recent:
                print('DBK 2 Row',row["BE Date"])
                mapped_row, not_found_list = map_to_dbk_format([row.to_dict()], serial_no_dbk2, required_qty=required_qty, consumption_df=consumption_df, part_no=part_no)
                
                print('not_found_list')
                print(not_found_list)
                serial_no_dbk2 += len(mapped_row)
                dbk2_rows.extend(mapped_row)
                all_not_found_rows = not_found_list.copy()
                
            else:
                print('DBK2-A row',row["BE Date"])
                mapped_row, not_found_list = map_to_dbk_format([row.to_dict()], serial_no_dbk2a, required_qty=required_qty, consumption_df=consumption_df, part_no=part_no)
                
                print('not_found_list')
                print(not_found_list)
                serial_no_dbk2a += len(mapped_row)
                dbk2a_rows.extend(mapped_row)
                all_not_found_rows = not_found_list.copy()
                
        print('all_not_found_rows')
        print(all_not_found_rows)
        print('total_selected_rows')
        print(len(total_selected_rows))
        print(total_selected_rows)
        print('total_count',total_count)
        
    columns = [
        "SR. NO.", "DESCRIPTION", "TECH. CHAR.", "S.NO. IN DBK I STATEMENT",
        "B/E. NO. & DT. UNDER WHICH IMPORTED", "B/E DATE", "NAME OF CUSTOMS HOUSE", "UNIT",
        "QTY. IMPORTED ORIGINALY", "ASSES-SABLE-VALUE(RS.)",
        "HEADING  NO. IN CUSTOMS TARIFF ACT1975", "RATE OF DUTY (%)",
        "COUNTRY  FROM WHERE  IMPORTED  & NAMEOF SUPPLIER", "IS ASSESSMENT FINAL", "BCD", "SWS 10%", "TOTAL DUTY OF  CUSTOMS",
        "NAME & FULL ADD. OF SUPLR IN CASE FOREIGN MATRL/CMPNT OBTND LOCALY",
        "Stock available", "Remark"
    ]
    
    if dbk2_rows:
        dbk2_df = pd.DataFrame(dbk2_rows, columns=columns)
        dbk2_df["B/E DATE"] = dbk2_df["B/E DATE"].apply(format_date_ddmmyyyy)
    else:
        null_row = {col: "NIL" for col in columns}
        dbk2_df = pd.DataFrame([null_row])

    # Create one NULL row if DBK2A empty
    if dbk2a_rows:
        dbk2a_df = pd.DataFrame(dbk2a_rows, columns=columns)
        dbk2a_df["B/E DATE"] = dbk2a_df["B/E DATE"].apply(format_date_ddmmyyyy)
    else:
        null_row = {col: "NIL" for col in columns}
        dbk2a_df = pd.DataFrame([null_row])


    
    print(f"✅ DBK-2: {len(dbk2_df)} rows")
    print(f"✅ DBK-2A: {len(dbk2a_df)} rows")
    print(f"✅ DBK-2A: {len(total_selected_rows)} rows")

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

        company_name = df.attrs.get('company_name', '')
        company_address = df.attrs.get('company_address', '')
        title = df.attrs.get('title', '')
        description = df.attrs.get('description', '')
        commencement = df.attrs.get('commencement', '')
        place_left = df.attrs.get('place_left', 'Pune')
        place_right = df.attrs.get('place_right', 'Bengaluru')
        current_date = df.attrs.get('current_date', '')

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

        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=header_row, column=col_idx)
            cell.value = col_name
            cell.font = Font(bold=True, size=8)
            cell.alignment = center_align
            cell.border = thin_border
            cell.fill = light_gray_fill
            ws.column_dimensions[get_column_letter(col_idx)].width = 12

        for col_idx, value in enumerate(df.iloc[0], start=1):
            cell = ws.cell(row=header_row + 1, column=col_idx)
            cell.value = value
            cell.font = bold_font
            cell.alignment = center_align
            cell.border = thin_border

        empty_before = header_row + 2
        for col_idx in range(1, len(df.columns) + 1):
            ws.cell(row=empty_before, column=col_idx).border = thin_border

        nil_row = header_row + 3
        for col_idx, value in enumerate(df.iloc[1], start=1):
            cell = ws.cell(row=nil_row, column=col_idx)
            cell.value = value
            cell.alignment = center_align
            cell.border = thin_border

        empty_after = nil_row + 1
        for col_idx in range(1, len(df.columns) + 1):
            ws.cell(row=empty_after, column=col_idx).border = thin_border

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

        last_row = sig_row + 4
        for row in ws.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=20):
            for cell in row:
                cell.border = thin_border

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
    print("📊 Creating Consumption Sheet...")

    for df in [dbk2_df, dbk2a_df]:
        if 'DESCRIPTION' not in df.columns:
            raise KeyError("Missing 'DESCRIPTION' column")

    dbk2_nil = dbk2_df.empty or (dbk2_df['DESCRIPTION'].astype(str).str.upper() == 'NIL').all()
    dbk2a_nil = dbk2a_df.empty or (dbk2a_df['DESCRIPTION'].astype(str).str.upper() == 'NIL').all()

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
        if col in cs.columns:
            final_df[col] = cs[col]
        else:
            final_df[col] = ""

    final_df["Qty Consumed"] = 0

    if ("DESCRIPTION" in final_df.columns 
        and "Name of the material /component" in consumption_pivot.columns):

        qty_lookup = consumption_pivot.set_index("Name of the material /component")["Total Export quantity"].to_dict()

        for idx, row in final_df.iterrows():
            desc = str(row.get("DESCRIPTION", "")).lower()

            for material_name, qty in qty_lookup.items():
                material_name_str = str(material_name).lower()

                if material_name_str in desc:      # substring match
                    final_df.at[idx, "Qty Consumed"] += qty
                    break

    final_df["Qty Consumed"] = (
        pd.to_numeric(final_df["Qty Consumed"], errors="coerce")
        .fillna(0)
    )

    final_df['PER UNIT (CUSTOM DUTY) (Rs.)'] = (
        final_df['TOTAL DUTY OF  CUSTOMS'] / final_df['QTY. IMPORTED ORIGINALY']
    )

    final_df['PER  UNIT A. VALUE (Rs.)'] = (
        final_df['ASSES-SABLE-VALUE(RS.)'] / final_df['QTY. IMPORTED ORIGINALY']
    )

    # final_df["Balance"] = final_df["Stock available"] - final_df["Qty Consumed"]
    
    unique_descriptions_consuption = final_df['DESCRIPTION'].unique()

    for unique_description in unique_descriptions_consuption:
        filter_rows = final_df[final_df['DESCRIPTION'] == unique_description]
        next_row_consumed = 0   # leftover from previous row

        for i, (idx, row) in enumerate(filter_rows.iterrows()):

            # Step 1: Decide consumed for this row
            if i == 0:
                qty_consumed = row["Qty Consumed"]
            else:
                qty_consumed = next_row_consumed  # from previous row

            stock = row["Stock available"]

            # Step 2: Calculate balance
            balance = stock - qty_consumed

            # Step 3: If negative balance, forward to next row
            if balance < 0:
                next_row_consumed = -balance  # forward to next row
                final_df.at[idx, "Qty Consumed"] = stock     # replace consumed
                final_df.at[idx, "Balance"] = 0              # balance cannot be negative

            else:
                next_row_consumed = 0
                final_df.at[idx, "Qty Consumed"] = qty_consumed
                final_df.at[idx, "Balance"] = balance


    # for unique_description in unique_descriptions_consuption:
    #     filter_rows = final_df[final_df['DESCRIPTION'] == unique_description]
    #     print('+++++++++++++++')
    #     # These must be computed *inside* the row loop, not before
    #     next_row_qty_consumed = 0
    #     for i, (idx, row) in enumerate(filter_rows.iterrows()):
    #         print(row)
    #         if i == 0:
    #             current_row_qty_consumed = row["Qty Consumed"]
    #         else:
    #             current_row_qty_consumed = next_row_qty_consumed

    #         current_row_available_stock = row["Stock available"]
    #         print('current_row_qty_consumed',current_row_qty_consumed)
    #         print('current_row_available_stock',current_row_available_stock)
    #         current_row_ballance = current_row_available_stock - next_row_qty_consumed
    #         print('current_row_ballance',current_row_ballance)
    #         if current_row_ballance < 0:
    #             next_row_qty_consumed = -current_row_ballance
    #         else:
    #             next_row_qty_consumed = current_row_ballance
            
    #         print('next_row_qty_consumed',next_row_qty_consumed)

    #         # Update dataframe values
    #         if len(filter_rows) == 1:
    #             final_df.at[idx, "Qty Consumed"] = row["Qty Consumed"]
    #         else:
    #             final_df.at[idx, "Qty Consumed"] = current_row_available_stock
    #         print('current_row_available_stock',current_row_available_stock)
    #         print('row["Qty Consumed"]',row["Qty Consumed"])
    #         final_df.at[idx, "Balance"] = current_row_available_stock - current_row_qty_consumed
    #         print('current_row_available_stock - current_row_qty_consumed',current_row_available_stock - current_row_qty_consumed)
            
    




    final_df['Amt Claimed'] = (
        final_df['PER UNIT (CUSTOM DUTY) (Rs.)'] * final_df['Qty Consumed']
    )

    final_df['B/E DATE'] =   final_df['B/E DATE'].apply(format_date_ddmmyyyy)
    final_df["SR. NO."] = range(1, len(final_df) + 1)

    print(f"✅ Consumption Sheet created: {len(final_df)} rows")

    return final_df


# def get_dbki_rows_by_export_part(dbk1_df: pd.DataFrame, export_part_no: str) -> pd.DataFrame:
#     """
#     Returns all DBKI rows mapped to a given Export Product Part Number
#     """

#     # ✅ Find the index of the Export Product row
#     export_rows = dbk1_df[
#         (dbk1_df['Sr No'].str.strip().str.lower() == 'export product') &
#         (dbk1_df['part no'].astype(str).str.strip() == export_part_no)
#     ]

#     if export_rows.empty:
#         print(f"❌ Export Part Number not found: {export_part_no}")
#         return pd.DataFrame(columns=dbk1_df.columns)

#     export_index = export_rows.index[0]

#     # ✅ All rows BELOW export row
#     after_export = dbk1_df.loc[export_index + 1:]

#     # ✅ Stop when next "Export Product" appears
#     dbki_rows = after_export[
#         ~after_export['Sr No'].str.contains('Export Product', case=False, na=False)
#     ]

#     return dbki_rows.reset_index(drop=True)


# def create_calculation_sheet(export_df: pd.DataFrame, consumption_sheet: pd.DataFrame, dbk1_df: pd.DataFrame, Count_Calculation_Sheet: pd.DataFrame,sr_mapping_sheet: pd.DataFrame,per_unit_assessable_value_df:pd.DataFrame,lookup_summary_df:pd.DataFrame,) -> pd.DataFrame:
#     """Create Calculation sheet (Steps 55-71)"""
#     print("🧮 Creating Calculation Sheet...")
    
#     if export_df.empty:
#         return pd.DataFrame()
    
#     columns = ["Seq","Invoice No","Invoice Date","Shipping Bill No","Shipping Bill Date","LEO Date","Description of the product","TECHNICAL CHARACTERISTICS","NAME OF THE EXPORT PRODUCT",
#            "PART NUMBER","WHETHER IMPORTEDOR INDIGENOUS","Unit","GROSS QTY. REQD. Per Unit",
#            "EXPORT  PRODUCT QTY (NOS)","NET WEIGHT OF EXPORT PRODUCT (KGS)","TOTAL GROSS QTY REQD",
#            "DBK I/II REFERENCE","CUSTOMS DUTY PER UNIT   (Rs.)","ASSESS-ABLE VALUE PER UNIT (Rs.)",
#            "FOB VALUE OF EXPORT PRODUCT  (Rs.)","ASSESSABLE VALUE TOTAL (Rs.)","CIF VALUE TOTAL (Rs.)",
#            "VALUE ADDITION  (%)","DRAW-BACK    AMT.  TOTAL (Rs.)","BRAND RATE  OF DRAW BACK (%)",
#            "4/5th AMT  OF BRAND RATE (Rs.)","ALL INDUSTRY RATE OF DRAWBACK  2%"]

#     calculation_df = pd.DataFrame(columns=columns)

#     invoice_no_list = export_df['INVOICE NO'].dropna()

#     for invoice in invoice_no_list:

#         current_invoice_rows = export_df[export_df['INVOICE NO'] == invoice]

#         if current_invoice_rows.empty:
#             continue

#         # ✅ ========== FIRST ROW ==========
#         first_row_data = current_invoice_rows.iloc[0]

#         first_row = {
#             'Seq': first_row_data.get("SR", ""),
#             'Invoice No': first_row_data.get("INVOICE NO", ""),
#             'Invoice Date': first_row_data.get("Invoice Date", ""),
#             'Shipping Bill No': first_row_data.get("SB No", ""),
#             'Shipping Bill Date': first_row_data.get("SB Date", ""),
#             'LEO Date': first_row_data.get("LEO  Date", ""),
#             'PART NUMBER': first_row_data.get("Part Number of Export Product", ""),
#             'NAME OF THE EXPORT PRODUCT': first_row_data.get(
#                 "DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL", ""
#             ),
#         'EXPORT  PRODUCT QTY (NOS)': first_row_data.get(
#                 "QTY(Nos)", ""),

#         }

#         calculation_df = pd.concat(
#             [calculation_df, pd.DataFrame([first_row])],
#             ignore_index=True
#         )

#         current_part_no = first_row['PART NUMBER']

#         dbk1_rows = get_dbki_rows_by_export_part(dbk1_df, current_part_no)

#         for _, row in dbk1_rows.iterrows():
#             cal_row = {
#                 "Description of the product": row.get('Name of the material /component'),
#                 "TECHNICAL CHARACTERISTICS": row.get('Technical characteristic'),
#                 "WHETHER IMPORTEDOR INDIGENOUS": row.get('whether imported or indigenous'),
#                 "GROSS QTY. REQD. Per Unit": row.get('Gross Qty Required'),
#                 'NET WEIGHT OF EXPORT PRODUCT (KGS)': first_row_data.get(
#                 "QTY(Nos)", ""),
#                 'TOTAL GROSS QTY REQD': (
#                 pd.to_numeric(first_row_data.get("QTY(Nos)"), errors="coerce") *
#                 pd.to_numeric(row.get('GROSS QTY. REQD. Per Unit'), errors="coerce")
#             )
#                             }

#             calculation_df = pd.concat(
#                 [calculation_df, pd.DataFrame([cal_row])],
#                 ignore_index=True
#             )

#         # ✅ ========== TOTAL ROW ==========
#         total_row = {
#             'Invoice No': 'TOTAL',
#             'Shipping Bill No': first_row_data.get("SB No", ""),
#             'PART NUMBER': current_part_no,
#             'NET WEIGHT OF EXPORT PRODUCT (KGS)': pd.to_numeric(
#                 dbk1_rows['Net Qty'],
#                 errors='coerce'
#             ).fillna(0).sum()

#             # 'FOB VALUE OF EXPORT PRODUCT  (Rs.)': dbk1_rows['FOB VALUE OF EXPORT PRODUCT  (Rs.)'].sum(),
#         }

#         calculation_df = pd.concat(
#             [calculation_df, pd.DataFrame([total_row])],
#             ignore_index=True
#         )

#     print("✅ FINAL STRUCTURED DATAFRAME")
#     print(calculation_df)

#     # columns = ["Seq","Invoice No","Invoice Date","Shipping Bill No","Shipping Bill Date","LEO Date","Description of the product","TECHNICAL CHARACTERISTICS","NAME OF THE EXPORT PRODUCT","PART NUMBER","WHETHER IMPORTEDOR INDIGENOUS","Unit","GROSS QTY. REQD. Per Unit","EXPORT  PRODUCT QTY (NOS)","NET WEIGHT OF EXPORT PRODUCT (KGS)","TOTAL GROSS QTY REQD","DBK I/II REFERENCE","CUSTOMS DUTY PER UNIT   (Rs.)","ASSESS-ABLE VALUE PER UNIT (Rs.)","FOB VALUE OF EXPORT PRODUCT  (Rs.)","ASSESSABLE VALUE TOTAL (Rs.)","CIF VALUE TOTAL (Rs.)","VALUE ADDITION  (%)","DRAW-BACK    AMT.  TOTAL (Rs.)","BRAND RATE  OF DRAW BACK (%)","4/5th AMT  OF BRAND RATE (Rs.)","ALL INDUSTRY RATE OF DRAWBACK  2%"]

#     # calculation_df = pd.DataFrame(columns=columns)

#     # invoice_no_list = export_df['INVOICE NO'].dropna().unique()

#     # for invoice in invoice_no_list:
#     #     current_invoice_rows = export_df[export_df['INVOICE NO'] == invoice]

#     #     if not current_invoice_rows.empty:
#     #         first_row_data = current_invoice_rows.iloc[0]  
#     #         first_row = {
#     #             'Seq': first_row_data.get("SR", ""),
#     #             'Invoice No': first_row_data.get("INVOICE NO", ""),
#     #             'Invoice Date': first_row_data.get("Invoice Date", ""),
#     #             'Shipping Bill No': first_row_data.get("SB No", ""),
#     #             'Shipping Bill Date': first_row_data.get("SB Date", ""),
#     #             'LEO Date': first_row_data.get("LEO  Date", ""),
#     #             'PART NUMBER': first_row_data.get("Part Number of Export Product", ""),
#     #             'NAME OF THE EXPORT PRODUCT': first_row_data.get("DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL", ""),
#     #         }
#     #         print('first_row')
#     #         print(first_row)
#     #         current_part_no = first_row_data.get("Part Number of Export Product")

#     #         calculation_df = pd.concat(
#     #             [calculation_df, pd.DataFrame([first_row])],
#     #             ignore_index=True
#     #         )

#     #         dbk1_rows = dbk1_df[dbk1_df['part no']== current_part_no]

#     #         for _, row in dbk1_rows.iterrows():
#     #             cal_row = {
#     #                 "Description of the product": row.get('Name of the material /component'),
#     #                 "TECHNICAL CHARACTERISTICS":row.get('Technical characteristic'),
#     #                 "WHETHER IMPORTEDOR INDIGENOUS":row.get('whether imported or indigenous')
#     #             }
#     #             print('cal_row')
#     #             print(cal_row)
#     #         calculation_df = pd.concat(
#     #             [calculation_df, pd.DataFrame([cal_row])],
#     #             ignore_index=True
#     #         )

#     #         total_row = {
#     #             'Shipping Bill No':first_row_data.get("SB No", ""),
#     #             'PART NUMBER': first_row_data.get("Part Number of Export Product", ""),
#     #             'NET WEIGHT OF EXPORT PRODUCT (KGS)': dbk1_rows['NET WEIGHT OF EXPORT PRODUCT (KGS)'].sum(),
#     #             'FOB VALUE OF EXPORT PRODUCT  (Rs.)': dbk1_rows['FOB VALUE OF EXPORT PRODUCT  (Rs.)'].sum(),
#     #         }

#     #         calculation_df = pd.concat(
#     #             [calculation_df, pd.DataFrame([total_row])],
#     #             ignore_index=True
#     #         )
#     # print("✅ Final calculation_df")
#     # print(calculation_df)


#     # ---------------------------

#     # calculation_df = pd.DataFrame(columns=columns)

    
#     # calc_rows = []

#     # invoice_no_list = export_df['INVOICE NO'].unique()

#     # for invoice in invoice_no_list:
#     #     current_invoice_rows = export_df[export_df['INVOICE NO'] == invoice]
#     #     total_row = []
#     #     if len(current_invoice_rows) > 0:
#     #         for row in current_invoice_rows:
#     #             first_row = {
#     #                 'Seq': row.iloc[0].get("SR",""),
#     #                 'Invoice No': row.iloc[0].get("INVOICE NO",""),
#     #                 'Invoice Date': row.iloc[0].get("Invoice Date",""),
#     #                 'Shipping Bill No': row.iloc[0].get("SB No",""),
#     #                 'Shipping Bill Date': row.iloc[0].get("SB Date",""),
#     #                 'LEO Date': row.iloc[0].get("LEO Date",""),
#     #             }
#     #             calculation_df = pd.concat([calculation_df,pd.DataFrame(first_row,columns=columns)],ignore_index=True)
#     #             print('calculation_df')
#     #             print(calculation_df)

#     # print('count_calculation_sheet')
#     # print(Count_Calculation_Sheet)
    
#     # for _, count_row in count_pivot.iterrows():
#     #     part_no = count_row['Part Number of Export Product']
#     #     count = count_row['Count']
        
#     #     part_exports = export_df[export_df['Part Number of Export Product'] == part_no]
        
#     #     for idx, exp_row in part_exports.iterrows():
#     #         calc_rows.append({
#     #             'Seq': exp_row.get('SR', 0),
#     #             'Invoice Number': exp_row.get('INVOICE NO', ''),
#     #             'Invoice Date': exp_row.get('Invoice Date', ''),
#     #             'SB No': exp_row.get('SB No', ''),
#     #             'SB Date': exp_row.get('SB Date', ''),
#     #             'LEO Date': exp_row.get('LEO  Date', ''),
#     #             'Part Number of Export Product': part_no,
#     #             'DESCRIPTION': exp_row.get('DESCRIPTION  OF  THE EXPORT  PRODUCT AS  PER  SHIPPING  BILL', ''),
#     #             'Export Product Qty (Nos)': exp_row.get('QTY(Nos)', 0),
#     #             'NET Wt': exp_row.get('NET Wt', 0),
#     #             'FOB VALUE OF EXPORT PRODUCT (Rs.)': exp_row.get('FOB VALUE as per SB (Rs)', 0)
#     #         })
        
#         # calc_rows.append({
#         #     'Seq': 'Total',
#         #     'Part Number of Export Product': part_no,
#         #     'Export Product Qty (Nos)': part_exports['QTY(Nos)'].sum(),
#         #     'NET Wt': part_exports['NET Wt'].sum(),
#         #     'FOB VALUE OF EXPORT PRODUCT (Rs.)': part_exports['FOB VALUE as per SB (Rs)'].sum()
#         # })
    
#     # calc_df = pd.DataFrame(calc_rows)
    
#     # # # Steps 70-71: Add customs duty and assessable value
#     # if not consumption_sheet.empty and 'DESCRIPTION' in consumption_sheet.columns:
#     #     per_unit_pivot = consumption_sheet.groupby('DESCRIPTION').agg({
#     #         'Qty Consumed': 'sum',
#     #         'AMOUNT  OF  DUTY PAID (Rs.)': 'sum',
#     #         'ASSES-SABLE-VALUE(RS.)': 'mean'
#     #     }).reset_index()
        
#     #     per_unit_pivot['Customs Duty Per Unit'] = (
#     #         per_unit_pivot['AMOUNT  OF  DUTY PAID (Rs.)'] / per_unit_pivot['Qty Consumed']
#     #     )
        
#     #     duty_lookup = per_unit_pivot.set_index('DESCRIPTION')['Customs Duty Per Unit'].to_dict()
#     #     assess_lookup = per_unit_pivot.set_index('DESCRIPTION')['ASSES-SABLE-VALUE(RS.)'].to_dict()
        
#     #     calc_df['CUSTOMS DUTY PER UNIT (Rs.)'] = calc_df['DESCRIPTION'].map(duty_lookup)
#     #     calc_df['ASSESS-ABLE VALUE PER UNIT (Rs.)'] = calc_df['DESCRIPTION'].map(assess_lookup)
        
#     #     calc_df['DRAW-BACK AMT. TOTAL (Rs.)'] = (
#     #         calc_df['Export Product Qty (Nos)'] * calc_df['CUSTOMS DUTY PER UNIT (Rs.)']
#     #     )
        
#     #     calc_df['CIF VALUE TOTAL (Rs.)'] = (
#     #         calc_df['Export Product Qty (Nos)'] * calc_df['ASSESS-ABLE VALUE PER UNIT (Rs.)']
#     #     )
    
#     # print(f"✅ Calculation Sheet created: {len(calc_df)} rows")
#     # colomns_df = pd.DataFrame(colomns)
#     # return calc_df
#     return calculation_df

def build_export_to_dbki_map(dbk1_df: pd.DataFrame) -> dict:
    """
    Builds a fast lookup map:
    {
        '656314800C': [row1, row2, row3...],
        '656314900D': [row1, row2...]
    }
    """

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

    # Convert list of Series → DataFrame
    for k in export_map:
        export_map[k] = pd.DataFrame(export_map[k])

    return export_map

def get_dbki_rows_by_export_part_fast(export_map: dict, export_part_no: str) -> pd.DataFrame:
    return export_map.get(str(export_part_no).strip(), pd.DataFrame())


def create_calculation_sheet(
    export_df: pd.DataFrame, consumption_sheet: pd.DataFrame, dbk1_df: pd.DataFrame, Count_Calculation_Sheet: pd.DataFrame,sr_mapping_sheet: pd.DataFrame,per_unit_assessable_value_df:pd.DataFrame,lookup_summary_df:pd.DataFrame,
) -> pd.DataFrame:

    print("🧮 Creating Calculation Sheet...")

    if export_df.empty:
        return pd.DataFrame()

    # ✅ Build FAST lookup once
    export_dbki_map = build_export_to_dbki_map(dbk1_df)

    columns = [
        'SR No',"Seq","Invoice No","Invoice Date","Shipping Bill No","Shipping Bill Date","LEO Date",
        "Description of the product","TECHNICAL CHARACTERISTICS","NAME OF THE EXPORT PRODUCT",
        "PART NUMBER","WHETHER IMPORTEDOR INDIGENOUS","Unit","GROSS QTY. REQD. Per Unit",
        "EXPORT  PRODUCT QTY (NOS)","NET WEIGHT OF EXPORT PRODUCT (KGS)","TOTAL GROSS QTY REQD",
    ]

    final_rows = []   # ✅ FAST list storage

    invoice_no_list = export_df['INVOICE NO'].dropna()
    sr_no_counter = 1
    for invoice in invoice_no_list:
        current_invoice_rows = export_df[export_df['INVOICE NO'] == invoice]
        print('current_invoice_rows',invoice)
        print(current_invoice_rows['Part Number of Export Product'])

        if current_invoice_rows.empty:
            continue

        first_row_data = current_invoice_rows.iloc[0]
        Unit = first_row_data.get("UQC", "")

        export_qty = pd.to_numeric(first_row_data.get("QTY(Nos)"), errors="coerce")
        gross_per_unit = pd.to_numeric(first_row_data.get('Gross Qty Required'), errors="coerce")
        print('gross_per_unitgross_per_unit',gross_per_unit)
        for idx, row in current_invoice_rows.iterrows():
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
                'TOTAL GROSS QTY REQD': export_qty * gross_per_unit,
                'NET WEIGHT OF EXPORT PRODUCT (KGS)': export_qty,
                'EXPORT  PRODUCT QTY (NOS)': row.get("QTY(Nos)", "")
            }

            # print(first_row) 
            final_rows.append(first_row)
            sr_no_counter += 1

            current_part_no = first_row['PART NUMBER']

            # ✅ FAST DBKI FETCH (NO LOOP SCAN)
            dbk1_rows = export_dbki_map.get(current_part_no, pd.DataFrame())

            net_weight_total = 0

            for _, row in dbk1_rows.iterrows():

                gross_per_unit = pd.to_numeric(row.get('Gross Qty Required'), errors="coerce")
                net_qty = pd.to_numeric(row.get('Net Qty'), errors="coerce")

                net_weight_total += net_qty if pd.notna(net_qty) else 0

                cal_row = {
                    'SR No': sr_no_counter,
                    "Description of the product": row.get('Name of the material /component'),
                    "TECHNICAL CHARACTERISTICS": row.get('Technical characteristic'),
                    'PART NUMBER': row.get('part no'),
                    'Unit': row.get('UQC'),
                    "WHETHER IMPORTEDOR INDIGENOUS": row.get('whether imported or indigenous'),
                    'NET WEIGHT OF EXPORT PRODUCT (KGS)': export_qty,
                    "GROSS QTY. REQD. Per Unit": gross_per_unit,
                    'TOTAL GROSS QTY REQD': export_qty * gross_per_unit,
                    'FOB VALUE OF EXPORT PRODUCT  (Rs.)': export_qty,

                }
                final_rows.append(cal_row)
                sr_no_counter += 1

            # ✅ TOTAL ROW
            total_row = {
                'SR No': sr_no_counter,
                'Invoice No': 'TOTAL',
                'Shipping Bill No': first_row_data.get("SB No", ""),
                'PART NUMBER': current_part_no,
                'NET WEIGHT OF EXPORT PRODUCT (KGS)': first_row_data.get(
                    "NET Wt", ""
                ),
                'FOB VALUE OF EXPORT PRODUCT  (Rs.)': first_row_data.get(
                    " FOB VALUE as per SB (Rs)", ""
                )
            }

            final_rows.append(total_row)
            sr_no_counter += 1

    calculation_df = pd.DataFrame(final_rows, columns=columns)

    print("✅ FINAL STRUCTURED DATAFRAME READY")
    return calculation_df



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

def save_all_outputs(datasets: dict, month: str, config: dict):
    """Save all output datasets with formatted headers"""
    output_dir = Path("./data/outputs") / month
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"💾 Saving outputs for {month}...")

    main_file = output_dir / "DBK Working Sheet.xlsx"
    backworking_file = output_dir / "Backworking Sheets.xlsx"

    sheet_configs = {
        "Export Statement": {"file": "main", "title": "Export Statement for Brand Rate Application", "custom_format": False},
        "DBK-1": {"file": "main", "title": "DBK-1: Bill of Materials Statement", "custom_format": False},
        "DBK-2": {"file": "main", "title": "DBK-2", "custom_format": False},
        "DBK-2A": {"file": "main", "title": "DBK-2A", "custom_format": False},
        "DBK-3": {"file": "main", "title": "DBK-3: Indigenous Purchases Statement", "custom_format": True},
        "DBK-3A": {"file": "main", "title": "DBK-3A: Additional Indigenous Purchases", "custom_format": True},
        "Consumption Sheet": {"file": "main", "title": "Consumption Sheet - Material Usage Analysis", "custom_format": False},
        "Calculation Sheet": {"file": "main", "title": "Calculation Sheet - Drawback Computation", "custom_format": False},
        "Annexure Invoice": {"file": "main", "title": "Annexure - Invoice-wise Summary", "custom_format": False},
        "Annexure SB": {"file": "main", "title": "Annexure - SB-wise Summary", "custom_format": False},
        "Value Addition Sheet": {"file": "main", "title": "Value Addition Calculation Sheet", "custom_format": False},
        "BOM": {"file": "back", "title": "Bill of Materials Working", "custom_format": False},
        "Consumption Pivot": {"file": "back", "title": "Consumption Pivot - Export Quantities", "custom_format": False},
        "Consumption Pivot DBK": {"file": "back", "title": "Consumption Pivot with DBK colomn - Export Quantities", "custom_format": False},
        "Count Calculation Sheet": {"file": "back", "title": "Count Calculation Sheet Using Export Statement", "custom_format": False},
        "SR Mapping Sheet": {"file": "back", "title": "SR Mapping Sheet Using Export Statement", "custom_format": False},
        "Per Unit Assessable Value": {"file": "back", "title": "Per Unit Assessable Value Using Consumption Sheet", "custom_format": False},
        "Per Unit Lookup Summary": {"file": "back", "title": "Per Unit Lookup Summary Using Consumption Sheet", "custom_format": False}
    }

    with pd.ExcelWriter(main_file, engine='openpyxl') as main_writer, \
         pd.ExcelWriter(backworking_file, engine='openpyxl') as back_writer:
        
        for sheet_name, df in datasets.items():
            if df.empty:
                continue

            sheet_config = sheet_configs.get(sheet_name, {
                "file": "back",
                "title": sheet_name,
                "custom_format": False
            })
            
            safe_sheet_name = sheet_name[:31]
            
            if sheet_config.get("custom_format"):
                if sheet_config["file"] == "main":
                    df.to_excel(main_writer, sheet_name=safe_sheet_name, index=False, header=False)
                else:
                    df.to_excel(back_writer, sheet_name=safe_sheet_name, index=False, header=False)
            else:
                if sheet_config["file"] == "main":
                    df.to_excel(main_writer, sheet_name=safe_sheet_name, index=False, startrow=6)
                else:
                    df.to_excel(back_writer, sheet_name=safe_sheet_name, index=False, startrow=6)

    # Apply formatting
    for sheet_name, df in datasets.items():
        if df.empty:
            continue
            
        sheet_config = sheet_configs.get(sheet_name, {})
        
        if sheet_config.get("file") == "main":
            safe_sheet_name = sheet_name[:31]
            
            if sheet_config.get("custom_format"):
                format_dbk3_sheets(main_file, safe_sheet_name, df)
            else:
                title = sheet_config.get("title", sheet_name)
                add_sheet_header(main_file, safe_sheet_name, title, config)

    for sheet_name, df in datasets.items():
        if df.empty:
            continue
            
        sheet_config = sheet_configs.get(sheet_name, {})
        
        if sheet_config.get("file") == "back":
            safe_sheet_name = sheet_name[:31]
            title = sheet_config.get("title", sheet_name)
            add_sheet_header(backworking_file, safe_sheet_name, title, config)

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
        
        sb_df = month_data.get("sb", pd.DataFrame())
        current_esr_df = month_data.get("export_sales", pd.DataFrame())
        boe_df = month_data.get("boe", pd.DataFrame())
        
        previous_month = months[i + 1] if i + 1 < len(months) else None
        previous_month_data = datasets.get(previous_month, {}) if previous_month else {}
        previous_esr_df = previous_month_data.get("export_sales", pd.DataFrame())
        
        if sb_df.empty:
            print(f"⚠️ No SB data for {month}, skipping...")
            continue

        # ===== STEP 1-15: Process SB Data =====
        processed_sb = process_sb_data(sb_df)

        month_output = Path("./data/outputs") / month
        month_output.mkdir(parents=True, exist_ok=True)
        processed_sb.to_excel(month_output / "Data for DBK.xlsx", sheet_name="Data For DBK", index=False)
        print(f"✅ Saved Data for DBK")
    
        # ===== STEP 16-19: Create Export Statement =====
        export_statement = create_export_statement(processed_sb, config, month)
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
        
        # # ===== STEP 48-51: Create DBK-2 and DBK-2A =====
        dbk2, dbk2a = create_dbk_statements(
            boe_df=boe_df,
            consumption_df=consumption_df,
            month=month,
            config=config
        )
        print('dbk2, dbk2a')
        print(dbk2, dbk2a)

        output_datasets["DBK-2"] = dbk2
        output_datasets["DBK-2A"] = dbk2a
        
        # # ===== Create DBK-3 and DBK-3A =====
        dbk3, dbk3a = create_dbk3_statements(config=config, month=month)
        output_datasets["DBK-3"] = dbk3
        output_datasets["DBK-3A"] = dbk3a
        
        # # ===== STEP 52-54: Create Consumption Sheet =====
        consumption_sheet = create_consumption_sheet(dbk2, dbk2a, consumption_df)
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

        print('count_calculation_sheet')
        print(count_calculation_sheet)

        print('sr_mapping_sheet')
        print(sr_mapping_sheet)

        output_datasets['Count Calculation Sheet'] = count_calculation_sheet
        output_datasets['SR Mapping Sheet'] = sr_mapping_sheet

        
        #creating backworking sheets using Consumption sheet

        required_cols = [
            "DESCRIPTION",
            "Qty Consumed",
            "Amt Claimed",
            "ASSES-SABLE-VALUE(RS.)"
        ]

        # ✅ Create Sheet 1
        per_unit_assessable_value_df = consumption_sheet[required_cols].copy()

        # ✅ Store in output
        output_datasets['Per Unit Assessable Value'] = per_unit_assessable_value_df

        print("✅ Per Unit Assessable Value Sheet Created")
        print(per_unit_assessable_value_df)

        lookup_summary_df = (
            consumption_sheet
            .groupby("DESCRIPTION", as_index=False)
            .agg({
                "Qty Consumed": "sum",
                "Amt Claimed": "sum",
                "ASSES-SABLE-VALUE(RS.)": "sum"
            })
        )

        # ✅ Add Custom Duty Per Unit
        lookup_summary_df["Custom Duty Per Unit"] = (
            lookup_summary_df["Amt Claimed"] / lookup_summary_df["Qty Consumed"]
        )

        # ✅ Handle divide-by-zero & NaN safely
        lookup_summary_df["Custom Duty Per Unit"] = (
            lookup_summary_df["Custom Duty Per Unit"]
            .replace([np.inf, -np.inf], 0)
            .fillna(0)
        )

        # ✅ Store in output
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
                "ASSES-SABLE-VALUE": row["ASSES-SABLE-VALUE(RS.)"],
            })

        # ✅ Convert LIST → DataFrame (THIS FIXES YOUR ERROR)
        per_unit_ass_value_df = pd.DataFrame(per_unit_ass_value_df)

        print('per_unit_ass_value_df')
        print(per_unit_ass_value_df)

        # ✅ Store correctly
        output_datasets['Per Unit Asseable Value'] = per_unit_ass_value_df

        # ✅ Source sheet
        per_unit_df = output_datasets['Per Unit Asseable Value'].copy()

        # ✅ Create LOOKUP SUMMARY sheet (No duplicate DESCRIPTION)
        lookup_summary_df = (
            per_unit_df
            .groupby('DESCRIPTION', as_index=False)
            .agg({
                'Qty Consumed': 'sum',
                'Amt Claimed': 'sum',
                'ASSES-SABLE-VALUE': 'sum'
            })
        )

        # ✅ Add NEW calculated column: Custom Duty Per Unit
        lookup_summary_df['Custom Duty Per Unit'] = (
            lookup_summary_df['Amt Claimed'] / lookup_summary_df['Qty Consumed']
        )

        # ✅ OPTIONAL: Handle divide by zero safely
        lookup_summary_df['Custom Duty Per Unit'] = lookup_summary_df['Custom Duty Per Unit'].replace([float('inf'), -float('inf')], 0).fillna(0)

        # ✅ Print for verification
        print('lookup_summary_df')
        print(lookup_summary_df)

        # ✅ Store output
        output_datasets['Per Unit Lookup Summary'] = lookup_summary_df
        
        
        # # ===== STEP 55-71: Create Calculation Sheet =====
        calculation_sheet = create_calculation_sheet(export_statement, consumption_sheet, bom_working_df,count_calculation_sheet,sr_mapping_sheet,per_unit_assessable_value_df,lookup_summary_df)
        output_datasets["Calculation Sheet"] = calculation_sheet
        
        # # ===== STEP 72-87: Create Annexures =====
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
        
        # ===== Summary =====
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