"""
Online IVU Attendance & NDA Converter
Web-based application for PDF to Excel conversion and Night Duty Allowance (NDA) reporting.
"""

import streamlit as st
import pandas as pd
from pathlib import Path
from datetime import datetime
import io
import os
import tempfile
import re

# Core extractors and calculators
from pdf_extractor import AttendancePDFExtractor, RosterExtractor
from nda_calculator import (
    generate_nda_report,
    load_designations,
    load_employee_metadata,
    create_night_shift_report
)

# Page configuration
st.set_page_config(
    page_title="IVU Attendance & NDA Converter",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom Styling
st.markdown("""
    <style>
    .main-header {
        font-size: 2.2rem;
        font-weight: 700;
        text-align: center;
        padding: 1rem;
        background: linear-gradient(90deg, #1f4037 0%, #99f2c8 100%);
        color: white;
        border-radius: 10px;
        margin-bottom: 1.5rem;
    }
    .metric-container {
        display: flex;
        justify-content: space-between;
        margin-bottom: 1rem;
    }
    .stAlert {
        border-radius: 8px;
    }
    </style>
""", unsafe_allow_html=True)


def process_pdf_to_excel(uploaded_file, pdf_type='attendance'):
    """Process uploaded PDF file and return Excel bytes."""
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
            tmp_file.write(uploaded_file.getvalue())
            tmp_path = tmp_file.name

        if pdf_type == 'trip_chart':
            extractor = AttendancePDFExtractor(tmp_path)
            extractor.extract_tables()
            df = extractor.create_dataframe()
            sheet_name = 'Trip Chart Data'
        else:
            extractor = RosterExtractor(tmp_path)
            extractor.extract_tables()
            df = extractor.create_dataframe()
            sheet_name = 'Attendance Data'

        if df is None or df.empty:
            return None, "No tabular attendance data found in PDF."

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name=sheet_name, index=False)

        try:
            os.unlink(tmp_path)
        except Exception:
            pass

        return output.getvalue(), None
    except Exception as e:
        return None, f"Error processing PDF: {str(e)}"


@st.cache_data(show_spinner=False)
def extract_df_from_bytes(file_bytes: bytes, pdf_type: str = 'attendance'):
    """Extract DataFrame from uploaded PDF bytes with caching for quick previews."""
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
            tmp_file.write(file_bytes)
            tmp_path = tmp_file.name

        if pdf_type == 'trip_chart':
            extractor = AttendancePDFExtractor(tmp_path)
            extractor.extract_tables()
            df = extractor.create_dataframe()
        else:
            extractor = RosterExtractor(tmp_path)
            extractor.extract_tables()
            df = extractor.create_dataframe()

        try:
            os.unlink(tmp_path)
        except Exception:
            pass

        return df
    except Exception:
        return None


def export_styled_nda_excel(report_df):
    """Generate styled Excel file for NDA Report with highlighted duty cells."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        report_df.to_excel(writer, sheet_name='NDA Report', index=False)
        worksheet = writer.sheets['NDA Report']

        try:
            from openpyxl.styles import PatternFill, Font, Alignment
            fill_nda = PatternFill(start_color='FFD6D6', end_color='FFD6D6', fill_type='solid')
            header_fill = PatternFill(start_color='E8EFF8', end_color='E8EFF8', fill_type='solid')
            bold_font = Font(bold=True)

            for cell in worksheet[1]:
                cell.font = bold_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center')

            day_col_indices = [i + 1 for i, col in enumerate(report_df.columns) if col.startswith('Day_')]
            for row in worksheet.iter_rows(min_row=2, max_row=len(report_df) + 1):
                for col_idx in day_col_indices:
                    cell = row[col_idx - 1]
                    if cell.value and str(cell.value).startswith('N'):
                        cell.fill = fill_nda
                        cell.alignment = Alignment(horizontal='center')
        except Exception:
            pass

    return output.getvalue()


def export_styled_night_shift_excel(report_df, date_cols):
    """Generate styled Excel file for Night Shift Report with red 1-value cells."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        report_df.to_excel(writer, sheet_name='Night Shift Report', index=False)
        worksheet = writer.sheets['Night Shift Report']

        try:
            from openpyxl.styles import PatternFill, Font, Alignment
            red_fill = PatternFill(start_color='FFCCCC', end_color='FFCCCC', fill_type='solid')
            header_fill = PatternFill(start_color='E8EFF8', end_color='E8EFF8', fill_type='solid')
            bold_font = Font(bold=True)

            for cell in worksheet[1]:
                cell.font = bold_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center')

            header_row = list(report_df.columns)
            if date_cols:
                first_date_col_idx = header_row.index(date_cols[0]) + 1
                last_date_col_idx = header_row.index(date_cols[-1]) + 1

                for row in worksheet.iter_rows(min_row=2, min_col=first_date_col_idx, max_col=last_date_col_idx):
                    for cell in row:
                        if cell.value == 1:
                            cell.fill = red_fill
                            cell.alignment = Alignment(horizontal='center')
        except Exception:
            pass

    return output.getvalue()


def main():
    # Header
    st.markdown('<div class="main-header">📊 Online Attendance & NDA Converter</div>', unsafe_allow_html=True)

    # Sidebar Controls
    st.sidebar.title("⚙️ Tool Settings")

    st.sidebar.header("1️⃣ Department")
    department = st.sidebar.selectbox(
        "Choose Department",
        ["Train Operations", "Stations", "OCC"],
        help="Select the department for this roster/attendance report"
    )

    train_ops_mode = None
    if department == "Train Operations":
        st.sidebar.header("1b️⃣ Roster Format")
        train_ops_mode = st.sidebar.radio(
            "Select Format Type",
            ["Roster", "Trip Chart"],
            help="Choose 'Roster' for standard employee duty rosters, or 'Trip Chart' for shift timing splits"
        )

    st.sidebar.header("2️⃣ Time Period")
    current_year = datetime.now().year
    selected_year = st.sidebar.selectbox(
        "Year",
        [2024, 2025, 2026, 2027],
        index=2
    )

    available_months = [
        "January", "February", "March", "April", "May", "June",
        "July", "August", "September", "October", "November", "December"
    ]
    # Default to October or current month
    default_month_idx = 9  # October
    selected_months = st.sidebar.multiselect(
        "Month(s)",
        available_months,
        default=[available_months[default_month_idx]],
        help="Selected month is used for date column headers and night shift analysis"
    )

    st.sidebar.header("3️⃣ Features")
    enable_night_allowance = st.sidebar.checkbox(
        "🌙 Night Allowance / Night Shift Report",
        value=True,
        help="Calculate Night Duty Allowance (NDA) for Train Operations or binary Night Shift report for Stations/OCC"
    )

    # Main conversion section
    st.markdown("### 📄 PDF to Excel Converter")

    if department == "Train Operations" and train_ops_mode == "Trip Chart":
        conversion_type = "trip_chart"
        hint_text = "Upload Train Operations Trip Chart PDF"
    else:
        conversion_type = "attendance"
        hint_text = f"Upload {department} Roster PDF"

    uploaded_file = st.file_uploader(
        f"Choose a PDF file ({department})",
        type=['pdf'],
        help=f"Select your {hint_text}"
    )

    if uploaded_file is not None:
        file_name_stem = Path(uploaded_file.name).stem
        st.success(f"✅ Loaded file: **{uploaded_file.name}** ({uploaded_file.size / 1024:.1f} KB)")

        col_act1, col_act2 = st.columns([1, 3])
        with col_act1:
            show_preview = st.checkbox("👀 Preview Raw Data", value=False)

        if show_preview:
            with st.spinner("Parsing PDF table preview..."):
                preview_df = extract_df_from_bytes(uploaded_file.getvalue(), conversion_type)

            if preview_df is not None and not preview_df.empty:
                st.dataframe(preview_df.head(15), use_container_width=True)
                st.caption(f"Showing first 15 of {len(preview_df)} records | Total columns: {len(preview_df.columns)}")
            else:
                st.warning("Could not extract tabular preview. Please check PDF format.")

        # Conversion Button
        if st.button("🔄 Convert PDF to Excel", type="primary", use_container_width=True):
            with st.spinner("Converting PDF to Excel..."):
                excel_bytes, err = process_pdf_to_excel(uploaded_file, conversion_type)

            if err:
                st.error(f"❌ {err}")
            else:
                out_filename = f"{file_name_stem}_{department.lower().replace(' ', '_')}.xlsx"
                st.success("✅ Conversion complete!")
                st.download_button(
                    label="📊 Download Converted Excel File",
                    data=excel_bytes,
                    file_name=out_filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

        # Night Allowance / Night Shift Report Section
        if enable_night_allowance:
            st.markdown("---")

            if department == "Train Operations":
                st.markdown("### 🌙 Night Duty Allowance (NDA) Report")
                st.markdown(
                    "Calculates NDA tiers based on shift timings: "
                    "**N4 (₹175)**, **N3 (₹140)**, **N2 (₹120)**, and **N1 (₹90)**."
                )

                with st.spinner("Extracting duties and computing NDA..."):
                    df = extract_df_from_bytes(uploaded_file.getvalue(), conversion_type)

                    if df is not None and not df.empty:
                        # Determine default designation from filename hint
                        default_desig = "Train Attendant" if "TA" in file_name_stem.upper() else "Train Operator"
                        designations = load_designations()

                        nda_df = generate_nda_report(
                            df,
                            designation_map=designations,
                            default_designation=default_desig
                        )

                        # Summary Metrics
                        total_staff = len(nda_df)
                        total_allowance = int(nda_df['Total Allowance (INR)'].sum())
                        n4_total = int(nda_df['N4 Count'].sum())
                        n3_total = int(nda_df['N3 Count'].sum())
                        n2_total = int(nda_df['N2 Count'].sum())
                        n1_total = int(nda_df['N1 Count'].sum())
                        total_night_duties = n4_total + n3_total + n2_total + n1_total

                        m_col1, m_col2, m_col3, m_col4, m_col5 = st.columns(5)
                        m_col1.metric("Total Employees", f"{total_staff}")
                        m_col2.metric("Total NDA (INR)", f"₹{total_allowance:,}")
                        m_col3.metric("Night Duties", f"{total_night_duties}")
                        m_col4.metric("N4 / N3 Counts", f"{n4_total} / {n3_total}")
                        m_col5.metric("N2 / N1 Counts", f"{n2_total} / {n1_total}")

                        # Highlight NDA cells
                        date_cols = [c for c in nda_df.columns if c.startswith('Day_')]

                        def highlight_nda(val):
                            if isinstance(val, str) and val.startswith('N'):
                                return 'background-color: #ffd6d6; font-weight: 600; color: #900;'
                            return ''

                        try:
                            styled_nda = nda_df.style.map(highlight_nda, subset=date_cols)
                        except AttributeError:
                            styled_nda = nda_df.style.applymap(highlight_nda, subset=date_cols)

                        st.dataframe(styled_nda, use_container_width=True, height=500)

                        # Download Buttons
                        col_d1, col_d2 = st.columns(2)
                        with col_d1:
                            styled_excel_data = export_styled_nda_excel(nda_df)
                            st.download_button(
                                label="📊 Download NDA Report as Excel (.xlsx)",
                                data=styled_excel_data,
                                file_name=f"{file_name_stem}_NDA_Report.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                use_container_width=True
                            )

                        with col_d2:
                            csv_data = nda_df.to_csv(index=False).encode('utf-8')
                            st.download_button(
                                label="⬇️ Download NDA Report as CSV",
                                data=csv_data,
                                file_name=f"{file_name_stem}_NDA_Report.csv",
                                mime="text/csv",
                                use_container_width=True
                            )
                    else:
                        st.warning("Could not extract attendance data for NDA calculation.")

            else:
                # Stations / OCC Night Shift Report
                st.markdown(f"### 🌙 {department} Night Shift Report")
                st.markdown("Flags shifts starting with **N** or **N-** with calendar date mapping and employee metadata.")

                if not selected_months:
                    st.info("ℹ️ Select at least one month from the sidebar to generate calendar date headers.")
                else:
                    with st.spinner(f"Generating Night Shift Report for {department}..."):
                        df = extract_df_from_bytes(uploaded_file.getvalue(), conversion_type)

                        if df is not None and not df.empty:
                            night_df = create_night_shift_report(
                                df,
                                year=selected_year,
                                months=selected_months,
                                department=department
                            )

                            info_cols = ['Employee', 'Personnel_Number', 'Designation', 'Station', 'Division', 'Crew Control', 'AM', 'Total Night Shifts']
                            cal_date_cols = [c for c in night_df.columns if c not in info_cols]

                            # Metrics
                            total_staff = len(night_df)
                            total_night_shifts = int(night_df['Total Night Shifts'].sum())
                            staff_with_nights = int((night_df['Total Night Shifts'] > 0).sum())

                            col_m1, col_m2, col_m3 = st.columns(3)
                            col_m1.metric("Total Employees", f"{total_staff}")
                            col_m2.metric("Total Night Shifts", f"{total_night_shifts}")
                            col_m3.metric("Employees on Night Duty", f"{staff_with_nights}")

                            def highlight_night(val):
                                if val == 1:
                                    return 'background-color: #ffd6d6; font-weight: 600; color: #900;'
                                return ''

                            try:
                                styled_night = night_df.style.map(highlight_night, subset=cal_date_cols)
                            except AttributeError:
                                styled_night = night_df.style.applymap(highlight_night, subset=cal_date_cols)

                            st.dataframe(styled_night, use_container_width=True, height=500)

                            # Download Buttons
                            col_n1, col_n2 = st.columns(2)
                            month_slug = "_".join(selected_months)
                            with col_n1:
                                excel_night_bytes = export_styled_night_shift_excel(night_df, cal_date_cols)
                                st.download_button(
                                    label="📊 Download Night Shift Report as Excel",
                                    data=excel_night_bytes,
                                    file_name=f"{file_name_stem}_NightShift_{selected_year}_{month_slug}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    use_container_width=True
                                )
                            with col_n2:
                                csv_night = night_df.to_csv(index=False).encode('utf-8')
                                st.download_button(
                                    label="⬇️ Download Night Shift Report as CSV",
                                    data=csv_night,
                                    file_name=f"{file_name_stem}_NightShift_{selected_year}_{month_slug}.csv",
                                    mime="text/csv",
                                    use_container_width=True
                                )
                        else:
                            st.warning("Could not extract attendance data for Night Shift Report.")

    # Instructions Expander
    with st.expander("📖 Instructions & Supported Formats"):
        st.markdown("""
        **Features Included**:
        1. **PDF to Excel Conversion**:
           - **Stations & OCC**: Extracts Employee name, Personnel ID, Scheduling row, Paid time, and daily attendance codes.
           - **Train Operations (Roster)**: Extracts daily duty assignments across the month.
           - **Train Operations (Trip Chart)**: Extracts shift names and sign-on/off timings.
        2. **Night Duty Allowance (NDA) Report**:
           - Scans duty sign-on and sign-off timings.
           - Assigns NDA categories: N4 (₹175), N3 (₹140), N2 (₹120), N1 (₹90).
           - Handles midnight wrap (00:00 after evening duties).
           - Computes category counts and total INR allowance per employee.
        3. **Night Shift Report (Stations/OCC)**:
           - Maps Day columns to real calendar dates (`DD-Mmm-YYYY`).
           - Matches employee ID against reference database for Designation, Station, and Assistant Manager.
           - Flags night shifts (`N` or `N-`) with count totals.
        """)

    st.markdown("---")
    st.markdown(
        f"**Online IVU Tool** | Active Features: PDF Converter & Night Allowance | Streamlit Cloud Ready"
    )


if __name__ == "__main__":
    main()
