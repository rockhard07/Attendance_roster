"""
Night Duty Allowance (NDA) Calculator & Night Shift Analysis
Handles NDA computation for Train Operations (timing rules & INR slabs)
and Night Shift reports for Stations/OCC.
"""

import pandas as pd
import numpy as np
import re
from pathlib import Path
from calendar import monthrange
import datetime

# --- Timing & Allowance Rules ---
# N4 (₹175): Sign-off [01:01 - 08:00] OR Sign-on [01:00 - 01:59]
# N3 (₹140): Sign-off [00:01 - 01:00] OR Sign-on [02:00 - 02:59]
# N2 (₹120): Sign-off [23:01 - 00:00] OR Sign-on [03:00 - 03:59]
# N1 (₹90):  Sign-off [22:01 - 23:00] OR Sign-on [04:00 - 04:59]

NDA_CATEGORIES = [
    {'name': 'N4', 'value': 175, 'off_range': (61, 480),   'on_range': (60, 119)},
    {'name': 'N3', 'value': 140, 'off_range': (1, 60),     'on_range': (120, 179)},
    {'name': 'N2', 'value': 120, 'off_range': (1381, 1440), 'on_range': (180, 239)},
    {'name': 'N1', 'value': 90,  'off_range': (1321, 1380), 'on_range': (240, 299)},
]

MONTH_NUM_MAP = {
    'JANUARY': 1, 'FEBRUARY': 2, 'MARCH': 3, 'APRIL': 4,
    'MAY': 5, 'JUNE': 6, 'JULY': 7, 'AUGUST': 8,
    'SEPTEMBER': 9, 'OCTOBER': 10, 'NOVEMBER': 11, 'DECEMBER': 12,
    'JAN': 1, 'FEB': 2, 'MAR': 3, 'APR': 4, 'MAY': 5, 'JUN': 6,
    'JUL': 7, 'AUG': 8, 'SEP': 9, 'OCT': 10, 'NOV': 11, 'DEC': 12
}


def extract_times(cell_str):
    """
    Extract Sign-On and Sign-Off times from duty cell string.
    Example formats:
      - 'SMR-3115:00-23:00' -> ('15:00', '23:00')
      - 'N-RITH 22:00-07:00' -> ('22:00', '07:00')
      - 'CHSB-0214:00-22:15' -> ('14:00', '22:15')
    """
    if not isinstance(cell_str, str) or not cell_str.strip():
        return None
    match = re.search(r'(\d{1,2}:\d{2})\s*-\s*(\d{1,2}:\d{2})', cell_str.strip())
    if match:
        return match.groups()
    return None


def to_minutes(time_str):
    """Convert HH:MM string to total minutes from start of day."""
    if not time_str:
        return -1
    try:
        parts = time_str.strip().split(':')
        h, m = int(parts[0]), int(parts[1])
        return h * 60 + m
    except (ValueError, AttributeError, IndexError):
        return -1


def calculate_nda(sign_on_str, sign_off_str):
    """
    Calculate NDA tier name (N1-N4) and INR allowance amount for given sign-on/sign-off times.
    """
    on_m = to_minutes(sign_on_str)
    off_m = to_minutes(sign_off_str)

    if on_m == -1 or off_m == -1:
        return None, 0

    # Midnight wrap: 00:00 after an evening shift represents 24:00 (1440 mins)
    if off_m == 0 and on_m > 720:
        off_m = 1440

    best_cat = None
    max_val = 0

    for cat in NDA_CATEGORIES:
        off_match = cat['off_range'][0] <= off_m <= cat['off_range'][1]
        on_match = cat['on_range'][0] <= on_m <= cat['on_range'][1]
        if off_match or on_match:
            if cat['value'] > max_val:
                max_val = cat['value']
                best_cat = cat['name']

    return best_cat, max_val


def load_employee_metadata(department=None):
    """
    Load employee metadata (designation, location/station/crew control, AM)
    from the Employee details folder.
    """
    base_dir = Path(__file__).parent.resolve()
    emp_details_dir = base_dir / "Employee details"

    meta = {
        'designation': {},
        'location': {},
        'am': {}
    }

    if not emp_details_dir.exists():
        return meta

    # 1. Train Operations (TO/TA)
    to_ta_path = emp_details_dir / "to_ta_emp_details.xlsx"
    if to_ta_path.exists():
        for sheet in ['TO', 'TA']:
            try:
                df = pd.read_excel(to_ta_path, sheet_name=sheet, engine='openpyxl')
                if 'Emp Id' in df.columns:
                    df['clean_id'] = df['Emp Id'].astype(str).str.split('.').str[0].str.strip()
                    for _, r in df.iterrows():
                        eid = r['clean_id']
                        if eid and eid != 'nan':
                            if 'Designation' in r and pd.notna(r['Designation']):
                                meta['designation'][eid] = str(r['Designation']).strip()
                            if 'Crew Control' in r and pd.notna(r['Crew Control']):
                                meta['location'][eid] = str(r['Crew Control']).strip()
                            if 'AM' in r and pd.notna(r['AM']):
                                meta['am'][eid] = str(r['AM']).strip()
            except Exception:
                pass

    # 2. Stations
    stn_path = emp_details_dir / "station_employee_details.xlsx"
    if stn_path.exists():
        for sheet in ['SC', 'EFO', 'Combined']:
            try:
                df = pd.read_excel(stn_path, sheet_name=sheet, engine='openpyxl')
                if 'Emp Id' in df.columns:
                    df['clean_id'] = df['Emp Id'].astype(str).str.split('.').str[0].str.strip()
                    for _, r in df.iterrows():
                        eid = r['clean_id']
                        if eid and eid != 'nan' and eid not in meta['designation']:
                            if 'Designation' in r and pd.notna(r['Designation']):
                                meta['designation'][eid] = str(r['Designation']).strip()
                            if 'Station' in r and pd.notna(r['Station']):
                                meta['location'][eid] = str(r['Station']).strip()
                            if 'AM' in r and pd.notna(r['AM']):
                                meta['am'][eid] = str(r['AM']).strip()
            except Exception:
                pass

    # 3. OCC
    occ_path = emp_details_dir / "occ_emp_details.xlsx"
    if occ_path.exists():
        try:
            df = pd.read_excel(occ_path, sheet_name=0, engine='openpyxl')
            if 'Emp Id' in df.columns:
                df['clean_id'] = df['Emp Id'].astype(str).str.split('.').str[0].str.strip()
                for _, r in df.iterrows():
                    eid = r['clean_id']
                    if eid and eid != 'nan' and eid not in meta['designation']:
                        if 'Designation' in r and pd.notna(r['Designation']):
                            meta['designation'][eid] = str(r['Designation']).strip()
                        if 'Division' in r and pd.notna(r['Division']):
                            meta['location'][eid] = str(r['Division']).strip()
                        if 'AM' in r and pd.notna(r['AM']):
                            meta['am'][eid] = str(r['AM']).strip()
        except Exception:
            pass

    return meta


def load_designations():
    """Returns mapping of employee ID -> Designation."""
    return load_employee_metadata()['designation']


def generate_nda_report(df, designation_map=None, default_designation=None):
    """
    Process DataFrame and generate the Night Duty Allowance (NDA) Report.

    Args:
        df: DataFrame containing attendance data (Day_1 .. Day_N)
        designation_map: Optional dict of personnel_number -> designation
        default_designation: Fallback designation if not matched (e.g. 'Train Attendant')
    """
    if designation_map is None:
        designation_map = load_designations()

    day_columns = [col for col in df.columns if col.startswith('Day_')]
    report_rows = []

    for _, row in df.iterrows():
        emp_name = str(row.get('Employee', '')).strip()
        raw_id = str(row.get('Personnel_Number', '')).strip()
        clean_id = raw_id.split('.')[0].strip()

        if not emp_name or emp_name.upper() in ['EMPLOYEE', 'NONE', '', 'NAN']:
            continue

        designation = 'N/A'
        if 'Designation' in row and pd.notna(row['Designation']) and str(row['Designation']).strip():
            designation = str(row['Designation']).strip()
        elif clean_id in designation_map:
            designation = designation_map[clean_id]
        elif default_designation:
            designation = default_designation

        emp_record = {
            'Employee': emp_name,
            'Personnel Number': clean_id,
            'Designation': designation
        }

        counts = {'N1': 0, 'N2': 0, 'N3': 0, 'N4': 0}
        total_allowance = 0

        for day_col in day_columns:
            cell_val = str(row.get(day_col, '')).strip()
            times = extract_times(cell_val)
            result_str = ""

            if times:
                sign_on, sign_off = times
                cat, cost = calculate_nda(sign_on, sign_off)
                if cat:
                    result_str = f"{cat} ({cost})"
                    counts[cat] += 1
                    total_allowance += cost

            emp_record[day_col] = result_str

        # Add summary columns
        for cat in ['N1', 'N2', 'N3', 'N4']:
            emp_record[f'{cat} Count'] = counts[cat]

        emp_record['Total Allowance (INR)'] = total_allowance
        report_rows.append(emp_record)

    report_df = pd.DataFrame(report_rows)
    return report_df


def get_date_columns_for_month(year, months):
    """Generate ordered list of formatted date strings (e.g., '01-Oct-2026') for given month(s)."""
    try:
        year_int = int(year)
    except Exception:
        year_int = datetime.datetime.now().year

    if not isinstance(months, list):
        months = [months]

    date_headers = []
    for month in months:
        m_upper = str(month).strip().upper()
        month_num = MONTH_NUM_MAP.get(m_upper, MONTH_NUM_MAP.get(m_upper[:3], 1))
        days_in_month = monthrange(year_int, month_num)[1]

        for day in range(1, days_in_month + 1):
            dt = datetime.date(year_int, month_num, day)
            date_headers.append(dt.strftime("%d-%b-%Y"))

    return date_headers


def create_night_shift_report(df, year, months, department="Stations"):
    """
    Generate binary Night Shift Report (1 for Night Shift starting with N/N-, 0 otherwise)
    for Stations and OCC departments, enriched with employee metadata.
    """
    meta = load_employee_metadata(department)
    date_headers = get_date_columns_for_month(year, months)
    day_columns = [col for col in df.columns if col.startswith('Day_')]

    report_data = []
    loc_label = 'Crew Control' if department == "Train Operations" else ('Division' if department == "OCC" else 'Station')

    for _, row in df.iterrows():
        emp_name = str(row.get('Employee', '')).strip()
        raw_id = str(row.get('Personnel_Number', '')).strip()
        clean_id = raw_id.split('.')[0].strip()

        if not emp_name or emp_name.upper() in ['EMPLOYEE', 'NONE', '', 'NAN']:
            continue

        emp_record = {
            'Employee': emp_name,
            'Personnel_Number': clean_id,
            'Designation': meta['designation'].get(clean_id, 'N/A'),
            loc_label: meta['location'].get(clean_id, ''),
            'AM': meta['am'].get(clean_id, '')
        }

        date_idx = 0
        for day_col in day_columns:
            if date_idx >= len(date_headers):
                break
            header = date_headers[date_idx]
            val = row.get(day_col, '')
            if pd.notna(val) and str(val).strip():
                val_upper = str(val).strip().upper()
                emp_record[header] = 1 if (val_upper.startswith('N') or val_upper.startswith('N-')) else 0
            else:
                emp_record[header] = 0
            date_idx += 1

        # Fill remaining days if any
        while date_idx < len(date_headers):
            emp_record[date_headers[date_idx]] = 0
            date_idx += 1

        report_data.append(emp_record)

    report_df = pd.DataFrame(report_data)
    info_cols = ['Employee', 'Personnel_Number', 'Designation', loc_label, 'AM']
    date_cols = [c for c in report_df.columns if c not in info_cols]

    report_df['Total Night Shifts'] = report_df[date_cols].sum(axis=1) if date_cols else 0
    sort_cols = [c for c in ['AM', 'Employee'] if c in report_df.columns]
    if sort_cols:
        report_df = report_df.sort_values(sort_cols)

    return report_df


def main():
    """Standalone CLI execution for testing or batch processing."""
    import sys
    if len(sys.argv) > 1:
        target = sys.argv[1]
        print(f"Loading {target}...")
        if target.lower().endswith('.pdf'):
            from pdf_extractor import RosterExtractor
            extractor = RosterExtractor(target)
            df = extractor.create_dataframe()
        else:
            df = pd.read_excel(target)

        report = generate_nda_report(df)
        out_name = f"NDA_Report_{Path(target).stem}.xlsx"
        report.to_excel(out_name, index=False)
        print(f"Report saved to {out_name}")
        print(f"Total Allowance across all staff: INR {report['Total Allowance (INR)'].sum():,}")
    else:
        print("Usage: python nda_calculator.py <path_to_pdf_or_excel>")


if __name__ == "__main__":
    main()
