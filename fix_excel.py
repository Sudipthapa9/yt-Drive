"""
Fix corrupted Excel sheets by consolidating all data into a single "Video Log" sheet
"""

from pathlib import Path
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

EXCEL_FILE = Path("video_log.xlsx")
HEADERS = ["#", "Video Name", "URL", "Status", "Downloaded At"]
COL_WIDTHS = [6, 30, 58, 12, 22]
STATUS_COLORS = {"success": "CCFFCC", "failed": "FFCCCC"}

def extract_all_data():
    """Extract all data from all sheets in the Excel file"""
    if not EXCEL_FILE.exists():
        print("No Excel file found")
        return []
    
    try:
        wb = load_workbook(EXCEL_FILE)
        all_data = []
        
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            print(f"Reading sheet: {sheet_name}")
            for row in ws.iter_rows(min_row=2, values_only=False):  # Skip header
                # Only get data if first cell isn't empty
                if row[0].value and row[0].value != "TOTAL":
                    all_data.append([cell.value for cell in row])
        
        print(f"Extracted {len(all_data)} rows from existing sheets")
        return all_data
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return []

def create_clean_workbook(data):
    """Create a fresh workbook with "Video Log" sheet and all data"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Video Log"
    
    # Add headers
    ws.append(HEADERS)
    
    # Style header row
    for col, cell in enumerate(ws[1], 1):
        cell.font = Font(bold=True, name="Arial", size=11)
        cell.fill = PatternFill("solid", start_color="4472C4")
        cell.font = Font(bold=True, name="Arial", size=11, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col)].width = COL_WIDTHS[col - 1]
    
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"
    
    # Add all extracted data
    for row_data in data:
        ws.append(row_data)
        
        # Apply styling to data rows
        row_num = ws.max_row
        status = row_data[3] if len(row_data) > 3 else None
        bg_color = STATUS_COLORS.get(str(status).lower() if status else "", "F2F2F2")
        
        fill = PatternFill("solid", start_color=bg_color)
        border = Border(
            bottom=Side(style="thin", color="DDDDDD"),
            right=Side(style="thin", color="DDDDDD"),
        )
        center_cols = {1, 4, 5}
        
        for col, cell in enumerate(ws[row_num], 1):
            cell.font = Font(name="Arial", size=10)
            cell.fill = fill
            cell.border = border
            cell.alignment = Alignment(
                horizontal="center" if col in center_cols else "left",
                vertical="center",
            )
    
    return wb

if __name__ == "__main__":
    print("🔧 Fixing Excel sheets...")
    
    # Step 1: Extract all data
    data = extract_all_data()
    
    # Step 2: Backup original file
    if EXCEL_FILE.exists():
        backup_path = EXCEL_FILE.with_name(f"{EXCEL_FILE.stem}.backup-{datetime.now():%Y%m%d%H%M%S}{EXCEL_FILE.suffix}")
        EXCEL_FILE.rename(backup_path)
        print(f"✅ Backed up original to: {backup_path}")
    
    # Step 3: Create clean workbook
    wb = create_clean_workbook(data)
    
    # Step 4: Save new file
    wb.save(EXCEL_FILE)
    print(f"✅ Created clean Excel file: {EXCEL_FILE}")
    print(f"   - Sheet name: 'Video Log'")
    print(f"   - Total rows: {len(data)}")
    print("✨ Done!")
