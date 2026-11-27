#!/usr/bin/env python3
"""
Bulk Import Script for Artifact Excel Data
Directly imports all artifacts from Excel file to SQLite database
"""
import sqlite3
import openpyxl
from datetime import date
import os
import sys

# Configuration
EXCEL_FILE = r"c:\Users\Danu Dissanayake\Desktop\Artifact_Bulk_Import_Template_v2 (1).xlsx"
DB_PATH = r"D:\Archaeology_System\data\archaeology.db"

def get_connection():
    """Get database connection"""
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")
    return conn

def bulk_import_excel():
    """Import all artifacts from Excel file"""
    
    if not os.path.exists(EXCEL_FILE):
        print(f"❌ Excel file not found: {EXCEL_FILE}")
        return False
    
    if not os.path.exists(DB_PATH):
        print(f"❌ Database not found: {DB_PATH}")
        return False
    
    try:
        # Load Excel file
        print(f"📂 Loading Excel file: {EXCEL_FILE}")
        wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
        ws = wb.active
        print(f"📄 Sheet: {ws.title}")
        
        # Get headers
        headers = [str(cell.value).strip().lower() if cell.value else "" for cell in ws[1]]
        print(f"📋 Found {len(headers)} columns")
        
        # Create column mapping
        alias_map = {
            # Registration info
            "reg number": "reg_number", "register number": "reg_number",
            "reg no": "reg_number", "regnum": "reg_number",
            "year code": "year_code", "yearcode": "year_code",
            "year": "year", "yr": "year",
            "reg date": "reg_date", "registration date": "reg_date",
            
            # Project info
            "project": "project",
            "excavation site": "excavation_site", "site": "excavation_site",
            "site code": "site_code",
            
            # Artifact basic info
            "artifact": "name_en", "artifact name": "name_en", "name": "name_en", 
            "artifact name (english)": "name_en",
            "type": "coin_type",  # General artifact type
            "sub type": "sub_type", "subtype": "sub_type",
            "shape": "shape",
            "context": "context",
            
            # Material & appearance
            "material": "material", 
            "color": "color", 
            "munsell color": "munsell_color", "munsell": "munsell_color",
            
            # Quantity & weight
            "quantity": "quantity", "qty": "quantity",
            "weight": "weight",
            
            # Dimensions
            "length x": "length_x", "length": "length_x", "x": "length_x",
            "width y": "width_y", "width": "width_y", "y": "width_y",
            "height z": "height_z", "height": "height_z", "z": "height_z",
            "radius": "radius", 
            "thickness": "thickness",
            "artifact length": "artifact_length",
            "artifact width": "artifact_width",
            "artifact height": "artifact_height",
            
            # Condition & storage
            "condition": "condition", 
            "storage": "storage",
            "rack number": "rack_number", "rack": "rack_number",
            "box number": "box_number", "box": "box_number",
            
            # Location
            "gps latitude": "gps_lat", "latitude": "gps_lat",
            "gps longitude": "gps_lon", "longitude": "gps_lon",
            "altitude": "altitude_m",
            "grid ref": "grid_ref", "grid": "grid_ref",
            
            # Stratigraphic info
            "layer": "layer", 
            "found date": "found_date", "founddate": "found_date",
            
            # Documentation
            "description": "description",
            "plans": "plans",
            "photo path": "photo_path", "photo": "photo_path",
            "site plan path": "site_plan_path", "site plan": "site_plan_path",
            
            # Legal & permissions
            "permit number": "permit_number", "permit": "permit_number",
            "legal status": "legal_status",
            
            # People & dates
            "researcher": "researcher", 
            "data entry": "data_entry", "dataentry": "data_entry",
            "added by": "added_by", 
            "date added": "date_added",
        }
        
        col_map = {}
        for idx, h in enumerate(headers):
            mapped = alias_map.get(h, h)
            if mapped not in col_map:
                col_map[mapped] = idx
        
        def get_text(name, row):
            idx = col_map.get(name)
            if idx is None or idx >= len(row):
                return ""
            val = row[idx]
            return str(val).strip() if val not in (None, "") else ""
        
        def get_date(name, row):
            """Extract and format date properly"""
            idx = col_map.get(name)
            if idx is None or idx >= len(row):
                return ""
            val = row[idx]
            if val is None or val == "":
                return ""
            # If it's already a datetime object from openpyxl
            from datetime import datetime
            if isinstance(val, datetime):
                return val.strftime("%Y-%m-%d")
            # If it's a string, try to parse and reformat
            val_str = str(val).strip()
            if not val_str:
                return ""
            # Try to parse common date formats
            for fmt in ["%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"]:
                try:
                    parsed = datetime.strptime(val_str, fmt)
                    return parsed.strftime("%Y-%m-%d")
                except:
                    continue
            return val_str
        
        def get_num(name, row):
            idx = col_map.get(name)
            if idx is None or idx >= len(row):
                return 0
            try:
                v = row[idx]
                if v is None or v == "":
                    return 0
                return float(v)
            except:
                return 0
        
        # Connect to database
        conn = get_connection()
        cursor = conn.cursor()
        
        success = 0
        skipped = 0
        errors = 0
        error_rows = []
        
        # Import rows
        print(f"\n🔄 Importing artifacts...")
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            try:
                # Skip empty rows
                if not row or all(c in (None, "") for c in row):
                    continue
                
                reg_number = get_text("reg_number", row)
                year_code = get_text("year_code", row) or get_text("year", row)
                
                # Auto-generate registration number if missing
                if not reg_number:
                    if not year_code:
                        year_code = str(date.today().year)
                    cursor.execute("SELECT reg_number FROM artifacts WHERE year_code=? ORDER BY id DESC", (year_code,))
                    existing = cursor.fetchall()
                    nums = [int(r[0].split('/')[-1]) for r in existing if r[0] and '/' in r[0] and r[0].split('/')[-1].isdigit()]
                    next_num = max(nums) + 1 if nums else 1
                    reg_number = f"{year_code}/{next_num:03d}"
                
                # Insert artifact
                cursor.execute("""
                    INSERT OR IGNORE INTO artifacts
                    (reg_number, year_code, year, reg_date, project, excavation_site, site_code,
                     name_en, material, quantity, color, weight, length_x, width_y, height_z,
                     radius, thickness, condition, storage, description, grid_ref, layer,
                     found_date, researcher, data_entry, plans, added_by, date_added,
                     coin_type, sub_type, shape, context, munsell_color, artifact_length,
                     artifact_width, artifact_height, rack_number, box_number, gps_lat, gps_lon,
                     altitude_m, photo_path, site_plan_path, permit_number, legal_status)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,
                            ?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                """, (
                    reg_number, year_code,
                    get_text("year", row), get_date("reg_date", row),
                    get_text("project", row), get_text("excavation_site", row),
                    get_text("site_code", row), get_text("name_en", row),
                    get_text("material", row), get_text("quantity", row),
                    get_text("color", row), get_text("weight", row),
                    get_num("length_x", row), get_num("width_y", row), get_num("height_z", row),
                    get_num("radius", row), get_num("thickness", row),
                    get_text("condition", row), get_text("storage", row),
                    get_text("description", row), get_text("grid_ref", row),
                    get_text("layer", row), get_date("found_date", row),
                    get_text("researcher", row), get_text("data_entry", row),
                    get_text("plans", row),
                    get_text("added_by", row) or "bulk_import",
                    get_date("date_added", row) or str(date.today()),
                    # New columns
                    get_text("coin_type", row), get_text("sub_type", row),
                    get_text("shape", row), get_text("context", row),
                    get_text("munsell_color", row),
                    get_num("artifact_length", row), get_num("artifact_width", row),
                    get_num("artifact_height", row),
                    get_text("rack_number", row), get_text("box_number", row),
                    get_num("gps_lat", row), get_num("gps_lon", row),
                    get_num("altitude_m", row),
                    get_text("photo_path", row), get_text("site_plan_path", row),
                    get_text("permit_number", row), get_text("legal_status", row)
                ))
                
                if cursor.rowcount > 0:
                    success += 1
                    if success % 50 == 0:
                        print(f"  ✓ {success} records added...")
                else:
                    skipped += 1
                    
            except Exception as e:
                errors += 1
                error_rows.append((row_idx, str(e)))
                if errors <= 5:  # Print first 5 errors only
                    print(f"  ⚠️  Row {row_idx}: {str(e)[:80]}")
        
        # Commit changes
        conn.commit()
        conn.close()
        
        # Print results
        print(f"\n{'='*60}")
        print(f"✅ Import Complete!")
        print(f"{'='*60}")
        print(f"✓ Added:           {success}")
        print(f"⊘ Skipped (dup):   {skipped}")
        print(f"✗ Errors:          {errors}")
        print(f"{'='*60}")
        
        if error_rows:
            print(f"\nFirst error (row {error_rows[0][0]}): {error_rows[0][1]}")
        
        return True
        
    except Exception as e:
        print(f"\n❌ Error: {str(e)}")
        import traceback
        traceback.print_exc()
        return False

if __name__ == "__main__":
    success = bulk_import_excel()
    sys.exit(0 if success else 1)
