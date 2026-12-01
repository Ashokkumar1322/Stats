
import os
import re
import html
from datetime import date, datetime
from io import BytesIO

import pandas as pd
import streamlit as st

# ---------------------------------------------------------
# PAGE CONFIGURATION
# ---------------------------------------------------------
st.set_page_config(
    page_title="Premium Figures Dashboard",
    layout="wide",
    page_icon="📊",
)
st.title("📊 Office 713300 - Complete Figures Dashboard")

# ---------------------------------------------------------
# DATA SOURCE
# ---------------------------------------------------------
st.sidebar.header("📁 Data Source")
uploaded_file = st.sidebar.file_uploader(
    "Upload your Excel file", type=["xls", "xlsx"]
)

DEFAULT_FILE = "for github stats.xls"

if uploaded_file is None and not os.path.exists(DEFAULT_FILE):
    st.error(
        f"Could not find '{DEFAULT_FILE}'. Upload the Excel file."
    )
    st.stop()

if st.sidebar.button("🔄 Refresh Data / Clear Cache"):
    st.cache_data.clear()
    st.rerun()


def normalise_sheet_name(name):
    return str(name).strip()


@st.cache_data(show_spinner="Loading Excel workbook…")
def load_all_excel_sheets(file_bytes, file_name, file_mtime=None):
    extension = os.path.splitext(file_name.lower())[1]
    engine = "xlrd" if extension == ".xls" else "openpyxl"

    workbook = pd.ExcelFile(BytesIO(file_bytes), engine=engine)
    cleaned_sheets = {}

    for original_name in workbook.sheet_names:
        sheet_name = normalise_sheet_name(original_name)

        df = pd.read_excel(
            workbook,
            sheet_name=original_name,
            header=1,
        ).copy()

        df = df.dropna(axis=1, how="all")
        df = df.loc[
            :,
            ~(
                df.columns.astype(str).str.startswith("Unnamed")
                & ~df.notna().any()
            ),
        ]

        new_columns = []

        for column in df.columns:
            if isinstance(column, (pd.Timestamp, datetime, date)):
                new_columns.append(
                    pd.Timestamp(column).strftime("%b-%y")
                )
            else:
                column_text = str(column).strip()

                # Excel month headings may arrive as strings such as
                # Apr-25 (6 characters), Apr-2025, or as actual dates.
                parsed_date = pd.NaT
                if column_text:
                    for month_format in (
                        "%b-%y", "%b-%Y", "%b %y", "%b %Y",
                        "%B-%y", "%B-%Y", "%B %y", "%B %Y",
                    ):
                        parsed_date = pd.to_datetime(
                            column_text, format=month_format, errors="coerce"
                        )
                        if pd.notna(parsed_date):
                            break

                    if pd.isna(parsed_date):
                        parsed_date = pd.to_datetime(
                            column_text, errors="coerce"
                        )

                if pd.notna(parsed_date):
                    new_columns.append(
                        parsed_date.strftime("%b-%y")
                    )
                else:
                    new_columns.append(column_text)

        # Make column headings unique.
        unique_columns = []
        seen_columns = {}

        for column in new_columns:
            base = str(column).strip()
            count = seen_columns.get(base, 0)
            seen_columns[base] = count + 1
            unique_columns.append(
                base if count == 0 else f"{base}.{count}"
            )

        df.columns = unique_columns

        text_columns = {
            "Party Code", "Party Name", "AGENT", "BROKER", "POSP",
            "MISP's NAME", "DEALER CODE", "LOB Name", "Dept",
            "Dept ", "Dept  FOR THE MONTH",
            "Dept   UPTO THE MONTH", "Dept Code", "Sl no", "SL NO",
        }

        for column_index, column_name in enumerate(df.columns):
            if column_index == 0 or column_name in text_columns:
                continue

            # Convert safely even when Excel has formatted an otherwise
            # blank column as a date. NaT values must become NaN before
            # numeric conversion; otherwise pandas can turn them into the
            # integer sentinel -9223372036854775808.
            source_values = df[column_name]
            source_values = source_values.astype("object")
            source_values = source_values.where(
                pd.notna(source_values), None
            )

            numeric_values = pd.to_numeric(
                source_values, errors="coerce"
            )

            # Assign by column name so pandas replaces the original
            # datetime dtype instead of trying to write integers into it.
            df[column_name] = numeric_values

        cleaned_sheets[sheet_name] = df.round(2)

    return cleaned_sheets


# ---------------------------------------------------------
# LOAD EXCEL FILE
# ---------------------------------------------------------
try:
    if uploaded_file is not None:
        file_bytes = uploaded_file.getvalue()
        file_name = uploaded_file.name
        file_mtime = None
    else:
        file_name = DEFAULT_FILE
        file_mtime = os.path.getmtime(file_name)

        with open(file_name, "rb") as excel_file:
            file_bytes = excel_file.read()

    all_sheets = load_all_excel_sheets(
        file_bytes, file_name, file_mtime
    )

    # Keep every worksheet available internally for dashboard lookups,
    # but do not list the Heading sheet under View Sheets because its
    # figures are already presented in the dashboard above.
    sheet_names = list(all_sheets.keys())
    view_sheet_names = [
        name for name in sheet_names
        if name.strip().casefold() != "heading"
    ]

    if not sheet_names:
        st.error("No worksheets were found.")
        st.stop()

    if not view_sheet_names:
        st.error("No worksheets are available to display under View Sheets.")
        st.stop()

    st.sidebar.success(
        f"Successfully loaded {len(sheet_names)} sheets!"
    )

    # -----------------------------------------------------
    # SHEET NAVIGATION
    # -----------------------------------------------------
    st.sidebar.markdown("---")
    st.sidebar.header("📑 View Sheets")

    selected_sheet = st.sidebar.radio(
        "Select the sheet you want to view:",
        view_sheet_names
    )

    # -----------------------------------------------------
    # HELPER FUNCTIONS
    # -----------------------------------------------------
    def format_indian_number(value):
        number = int(round(float(value)))
        sign = "-" if number < 0 else ""
        digits = str(abs(number))

        if len(digits) <= 3:
            return sign + digits

        last_three = digits[-3:]
        remaining = digits[:-3]
        groups = []

        while remaining:
            groups.insert(0, remaining[-2:])
            remaining = remaining[:-2]

        return sign + ",".join(groups + [last_three])

    def parse_month_header(value):
        if isinstance(value, (pd.Timestamp, datetime, date)):
            return pd.Timestamp(value)

        if isinstance(value, str):
            month_text = value.strip()

            for month_format in (
                "%b-%y", "%b-%Y", "%b %y", "%b %Y",
                "%B-%y", "%B-%Y", "%B %y", "%B %Y",
            ):
                parsed = pd.to_datetime(
                    month_text, format=month_format, errors="coerce"
                )
                if pd.notna(parsed):
                    return pd.Timestamp(parsed)

            parsed = pd.to_datetime(month_text, errors="coerce")
            if pd.notna(parsed):
                return pd.Timestamp(parsed)

        return pd.NaT

    # -----------------------------------------------------
    # DASHBOARD SUMMARY - ALL FIGURES FROM THE "HEADING" SHEET
    # -----------------------------------------------------
    extension = os.path.splitext(file_name.lower())[1]
    engine = "xlrd" if extension == ".xls" else "openpyxl"

    # Retain the monthly comparison worksheet for the detailed LOB
    # accretion table shown further below.
    monthly_sheet_name = next(
        (
            name for name in sheet_names
            if name.strip().casefold() == "revised upto mon comp 2526 2627"
        ),
        None,
    )

    df_monthly_raw = None
    if monthly_sheet_name is not None:
        df_monthly_raw = pd.read_excel(
            BytesIO(file_bytes),
            sheet_name=monthly_sheet_name,
            header=None,
            engine=engine,
        )

    heading_sheet_name = next(
        (
            name for name in sheet_names
            if name.strip().casefold() == "heading"
        ),
        None,
    )

    def format_dashboard_value(label, value, section_heading=""):
        """Format values from Heading, using the section to identify percentage groups."""
        if pd.isna(value):
            return "—"

        numeric_value = pd.to_numeric(value, errors="coerce")
        if pd.isna(numeric_value):
            return str(value).strip()

        label_upper = str(label).strip().upper()
        section_upper = str(section_heading).strip().upper()

        percentage_section = (
            "SHARE OF PREMIUM" in section_upper
            or "GROWTH OF PREMIUM" in section_upper
        )
        if percentage_section or "%" in label_upper or "ACCRETION" in label_upper:
            return f"{float(numeric_value):,.2f}%"

        number = float(numeric_value)
        sign = "-" if number < 0 else ""
        number_text = format_indian_number(abs(number))
        return f"{sign}₹ {number_text}"

    dashboard_groups = []
    office_heading = None

    if heading_sheet_name is not None:
        heading_raw = pd.read_excel(
            BytesIO(file_bytes),
            sheet_name=heading_sheet_name,
            header=None,
            engine=engine,
        )

        current_group = None

        # The Heading worksheet uses columns B, C and D:
        # B = section heading, C = figure heading, D = figure.
        for row_index in range(len(heading_raw)):
            section_value = (
                heading_raw.iloc[row_index, 1]
                if heading_raw.shape[1] > 1 else None
            )
            figure_label = (
                heading_raw.iloc[row_index, 2]
                if heading_raw.shape[1] > 2 else None
            )
            figure_value = (
                heading_raw.iloc[row_index, 3]
                if heading_raw.shape[1] > 3 else None
            )

            section_text = (
                str(section_value).strip()
                if pd.notna(section_value) else ""
            )
            label_text = (
                str(figure_label).strip()
                if pd.notna(figure_label) else ""
            )

            if not section_text and not label_text and pd.isna(figure_value):
                continue

            # The office/period heading is a standalone line in column B.
            if section_text and not label_text and pd.isna(figure_value):
                office_heading = section_text
                current_group = None
                continue

            # A non-empty column B starts a new dashboard section.
            if section_text:
                current_group = {
                    "heading": section_text,
                    "items": [],
                }
                dashboard_groups.append(current_group)

            if current_group is not None and label_text:
                current_group["items"].append(
                    (label_text, figure_value)
                )

        # Build compact dashboard sections using the exact labels and
        # corresponding values supplied in the Heading worksheet.
        # Keep Premium first even if the Heading worksheet sections are reordered.
        dashboard_groups.sort(
            key=lambda group: 0 if group["heading"].strip().casefold() == "premium" else 1
        )
        st.markdown(
            """
            <style>
            div[data-testid="stMetric"] {
                padding: 5px 7px;
            }
            div[data-testid="stMetricLabel"] {
                font-size: 0.78rem !important;
            }
            div[data-testid="stMetricValue"] {
                font-size: 1.25rem !important;
            }
            div[data-testid="stMetricDelta"] {
                font-size: 0.72rem !important;
            }
            .dashboard-section {
                border: 1px solid rgba(128,128,128,0.28);
                border-radius: 7px;
                padding: 8px 10px;
                margin: 3px 0 6px 0;
                font-size: 0.86rem;
            }
            .dashboard-section-title {
                font-weight: 650;
                font-size: 0.92rem;
                margin-bottom: 7px;
            }
            .dashboard-row {
                display: flex;
                justify-content: space-between;
                gap: 14px;
                padding: 3px 0;
                border-bottom: 1px solid rgba(128,128,128,0.16);
            }
            .dashboard-row:last-child {
                border-bottom: none;
            }
            .dashboard-label {
                flex: 1;
                overflow-wrap: anywhere;
            }
            .dashboard-value {
                font-weight: 600;
                text-align: right;
                white-space: nowrap;
                font-variant-numeric: tabular-nums;
            }
            </style>
            """,
            unsafe_allow_html=True,
        )

        if office_heading:
            st.markdown(f"#### {html.escape(office_heading)}")

        # Three compact sections per row make better use of the page width.
        for group_start in range(0, len(dashboard_groups), 3):
            section_columns = st.columns(3, gap="small")
            for column, group in zip(
                section_columns,
                dashboard_groups[group_start:group_start + 3],
            ):
                rows_html = ""
                for label, value in group["items"]:
                    display_value = format_dashboard_value(
                        label, value, group["heading"]
                    )
                    rows_html += (
                        "<div class='dashboard-row'>"
                        f"<span class='dashboard-label'>{html.escape(label)}</span>"
                        f"<span class='dashboard-value'>{html.escape(display_value)}</span>"
                        "</div>"
                    )

                section_html = (
                    "<div class='dashboard-section'>"
                    f"<div class='dashboard-section-title'>{html.escape(group['heading'])}</div>"
                    f"{rows_html}"
                    "</div>"
                )
                with column:
                    st.markdown(section_html, unsafe_allow_html=True)

    else:
        st.warning(
            "Worksheet 'Heading' was not found. "
            "Please check the worksheet name in the Excel file."
        )

    # -----------------------------------------------------
    # LOB / DEPARTMENT-WISE ACCRETION
    # -----------------------------------------------------
    st.markdown("#### LOB / Department-wise Accretion")

    if monthly_sheet_name is not None and df_monthly_raw is not None:

        header_row = df_monthly_raw.iloc[1]
        data_rows = df_monthly_raw.iloc[2:28].copy()

        # Find the latest Accretion upto month column.
        accretion_month_columns = {}

        month_pattern = re.compile(
            r"accretion\s+upto\s+([a-z]{3}\s+\d{2})",
            flags=re.IGNORECASE,
        )

        for col_index, heading in enumerate(header_row):

            match = month_pattern.search(str(heading).strip())

            if match:
                parsed_month = pd.to_datetime(
                    match.group(1),
                    format="%b %y",
                    errors="coerce"
                )

                if pd.notna(parsed_month):
                    accretion_month_columns[
                        parsed_month.to_period("M")
                    ] = col_index

        if accretion_month_columns:

            latest_period = max(accretion_month_columns)
            latest_accretion_col = accretion_month_columns[latest_period]
            month_text = latest_period.strftime("%b %y")

            # Find matching prior-year and current-year
            # monthly premium columns.
            premium_month_columns = {}

            for col_index, heading in enumerate(header_row):

                parsed_date = parse_month_header(heading)

                if (
                    pd.notna(parsed_date)
                    and parsed_date.month == latest_period.month
                ):
                    if parsed_date.year in (
                        latest_period.year - 1,
                        latest_period.year
                    ):
                        premium_month_columns[parsed_date.year] = col_index

            def find_code_row(code):

                prefix = re.compile(
                    r"^\s*" + re.escape(code) + r"\s*-"
                )

                matches = data_rows[
                    data_rows.iloc[:, 0].astype(str).str.match(
                        prefix, na=False
                    )
                ]

                return matches.iloc[0] if not matches.empty else None

            def motor_group_accretion(codes):

                prior_year = latest_period.year - 1
                current_year = latest_period.year

                if (
                    prior_year not in premium_month_columns
                    or current_year not in premium_month_columns
                ):
                    return None

                prior_col = premium_month_columns[prior_year]
                current_col = premium_month_columns[current_year]

                prior_total = 0.0
                current_total = 0.0

                for code in codes:

                    row = find_code_row(code)

                    if row is not None:

                        prior_total += (
                            pd.to_numeric(
                                row.iloc[prior_col],
                                errors="coerce"
                            )
                            if pd.notna(row.iloc[prior_col])
                            else 0.0
                        )

                        current_total += (
                            pd.to_numeric(
                                row.iloc[current_col],
                                errors="coerce"
                            )
                            if pd.notna(row.iloc[current_col])
                            else 0.0
                        )

                if prior_total == 0:
                    return None

                return (
                    (current_total / prior_total) - 1
                ) * 100

            def display_percent(value, truncate=False):

                if value is None or pd.isna(value):
                    return "—"

                numeric_value = float(value)

                if truncate:
                    numeric_value = (
                        int(numeric_value * 100) / 100
                    )

                return f"{numeric_value:.2f}%"

            # -------------------------------------------------
            # SHARE OF PREMIUM: use the same latest cumulative
            # month as the accretion figure and the total row
            # from this worksheet as the denominator.
            # -------------------------------------------------
            current_premium_col = premium_month_columns.get(
                latest_period.year
            )

            total_lob_premium = None
            if current_premium_col is not None:
                total_row_mask = (
                    df_monthly_raw.iloc[:, 0]
                    .astype(str)
                    .str.strip()
                    .str.casefold()
                    .eq("sum for all departments")
                )
                total_rows = df_monthly_raw.loc[total_row_mask]

                if not total_rows.empty:
                    total_lob_premium = pd.to_numeric(
                        total_rows.iloc[0, current_premium_col],
                        errors="coerce",
                    )

            def premium_for_code(code):
                row = find_code_row(code)
                if row is None or current_premium_col is None:
                    return 0.0

                value = pd.to_numeric(
                    row.iloc[current_premium_col],
                    errors="coerce",
                )
                return float(value) if pd.notna(value) else 0.0

            def premium_share(premium_amount):
                if (
                    total_lob_premium is None
                    or pd.isna(total_lob_premium)
                    or total_lob_premium == 0
                ):
                    return None
                return (float(premium_amount) / float(total_lob_premium)) * 100

            compact_rows = []

            excluded_motor_tp_codes = {
                "032", "033", "038", "039"
            }

            # Read normal LOB accretion from the selected
            # Accretion upto month column.
            for _, row in data_rows.iterrows():

                dept_text = str(row.iloc[0]).strip()

                code_match = re.match(
                    r"^\s*(\d{3})\s*-",
                    dept_text
                )

                if not code_match:
                    continue

                code = code_match.group(1)

                # Do not display individual TP codes.
                if code in excluded_motor_tp_codes:
                    continue

                if code == "031":
                    display_name = "(031) Motor Own Damage"
                else:
                    display_name = dept_text

                source_value = row.iloc[latest_accretion_col]
                premium_amount = (
                    pd.to_numeric(
                        row.iloc[current_premium_col],
                        errors="coerce",
                    )
                    if current_premium_col is not None
                    else None
                )

                compact_rows.append(
                    (
                        display_name,
                        display_percent(source_value),
                        display_percent(
                            premium_share(premium_amount)
                            if premium_amount is not None and pd.notna(premium_amount)
                            else None
                        ),
                    )
                )

            # Calculate the three motor figures.
            motor_od_row = find_code_row("031")

            motor_od_value = (
                motor_od_row.iloc[latest_accretion_col]
                if motor_od_row is not None
                else None
            )

            motor_od_premium = premium_for_code("031")
            motor_tp_premium = sum(
                premium_for_code(code)
                for code in ["032", "033", "038", "039"]
            )
            overall_motor_premium = motor_od_premium + motor_tp_premium

            motor_tp_value = motor_group_accretion(
                ["032", "033", "038", "039"]
            )

            overall_motor_value = motor_group_accretion(
                ["031", "032", "033", "038", "039"]
            )

            # Replace individual 031 line with three motor summaries.
            compact_rows = [
                item for item in compact_rows
                if item[0] != "(031) Motor Own Damage"
            ]

            insert_at = 0

            for index, (label, _, _) in enumerate(compact_rows):
                if label.startswith("011 -"):
                    insert_at = index + 1

            motor_items = [
                (
                    "(031) Motor Own Damage",
                    display_percent(motor_od_value),
                    display_percent(premium_share(motor_od_premium)),
                ),
                (
                    "(032+033+038+039) Motor TP",
                    display_percent(motor_tp_value, True),
                    display_percent(premium_share(motor_tp_premium)),
                ),
                (
                    "Overall Motor (OD + TP)",
                    display_percent(overall_motor_value, True),
                    display_percent(premium_share(overall_motor_premium)),
                ),
            ]

            compact_rows[insert_at:insert_at] = motor_items

            # Display compact table in smaller font.
            table_rows_html = "".join(
                "<tr><td style='padding:4px 10px;"
                "border-bottom:1px solid #ddd;'>"
                + html.escape(label)
                + "</td><td style='padding:4px 10px;"
                "text-align:right;border-bottom:1px solid #ddd;"
                "font-variant-numeric:tabular-nums;'>"
                + html.escape(accretion_value)
                + "</td><td style='padding:4px 10px;text-align:right;"
                "border-bottom:1px solid #ddd;"
                "font-variant-numeric:tabular-nums;'>"
                + html.escape(share_value)
                + "</td></tr>"
                for label, accretion_value, share_value in compact_rows
            )

            st.caption(
                f"Accretion and Share of Premium up to {month_text}"
            )

            st.markdown(
                "<div style='font-size:13px;max-width:950px;'>"
                "<table style='width:100%;border-collapse:collapse;'>"
                "<thead><tr>"
                "<th style='text-align:left;padding:5px 10px;'>"
                "LOB / Department</th>"
                "<th style='text-align:right;padding:5px 10px;'>"
                "Accretion %</th>"
                "<th style='text-align:right;padding:5px 10px;'>"
                "Share of Premium %</th>"
                "</tr></thead><tbody>"
                + table_rows_html
                + "</tbody></table></div>",
                unsafe_allow_html=True,
            )

        else:
            st.info(
                "No 'Accretion upto <month>' columns were found."
            )

    else:
        st.info(
            "The monthly comparison worksheet is unavailable."
        )

    st.markdown("---")

    # -----------------------------------------------------
    # SELECTED WORKSHEET DISPLAY
    # Channel-wise sheets are divided by the explicit Excel
    # section headings ending in ':-'. All other sheets remain
    # complete, single scrollable worksheets.
    # -----------------------------------------------------
    st.header(f"📄 {selected_sheet}")

    channel_sheet_names = {"channel wise 25 26", "channel wise 26 27"}

    if selected_sheet.strip().casefold() in channel_sheet_names:
        raw_sheet = pd.read_excel(
            BytesIO(file_bytes),
            sheet_name=selected_sheet,
            header=None,
            engine=engine,
        )

        # In these two Excel sheets, section titles are in column B
        # and end with the user's marker ':-'. The next populated row
        # is the table header; a blank row ends that section.
        section_heading_rows = []
        if raw_sheet.shape[1] > 1:
            for row_index in range(len(raw_sheet)):
                heading_value = raw_sheet.iloc[row_index, 1]
                if (
                    isinstance(heading_value, str)
                    and heading_value.strip().endswith(":-")
                ):
                    section_heading_rows.append(row_index)

        def channel_display_header(value, index):
            if isinstance(value, (pd.Timestamp, datetime, date)):
                return pd.Timestamp(value).strftime("%b-%y")
            if isinstance(value, str):
                parsed = parse_month_header(value.strip())
                if pd.notna(parsed):
                    return parsed.strftime("%b-%y")
                return value.strip() or f"Column {index + 1}"
            if pd.isna(value):
                return f"Column {index + 1}"
            return str(value).strip()

        def unique_channel_headers(values):
            counts = {}
            result = []
            for index, value in enumerate(values):
                base = str(value).strip() or f"Column {index + 1}"
                counts[base] = counts.get(base, 0) + 1
                result.append(base if counts[base] == 1 else f"{base}.{counts[base]}")
            return result

        for section_no, heading_index in enumerate(section_heading_rows):
            heading_text = str(raw_sheet.iloc[heading_index, 1]).strip()
            section_title = heading_text[:-2].strip()
            next_heading_index = (
                section_heading_rows[section_no + 1]
                if section_no + 1 < len(section_heading_rows)
                else len(raw_sheet)
            )

            # Skip blank spacer rows after the section title.
            header_index = None
            for candidate in range(heading_index + 1, next_heading_index):
                if raw_sheet.iloc[candidate].notna().any():
                    header_index = candidate
                    break
            if header_index is None:
                continue

            # The first fully blank row marks the end of this table.
            data_end = next_heading_index
            for candidate in range(header_index + 1, next_heading_index):
                if not raw_sheet.iloc[candidate].notna().any():
                    data_end = candidate
                    break

            # Excel channel tables start in column B. Trim only empty
            # leading/trailing columns, preserving all populated data.
            first_col = 1
            last_col = raw_sheet.shape[1]
            while last_col > first_col and not raw_sheet.iloc[header_index:data_end, last_col - 1].notna().any():
                last_col -= 1

            headers = unique_channel_headers([
                channel_display_header(value, index)
                for index, value in enumerate(raw_sheet.iloc[header_index, first_col:last_col].tolist())
            ])
            section_df = raw_sheet.iloc[header_index + 1:data_end, first_col:last_col].copy()
            section_df.columns = headers
            section_df = section_df.dropna(how="all")
            if section_df.empty:
                continue

            section_config = {}
            for column in section_df.columns:
                upper = str(column).upper()
                if any(term in upper for term in ["SHARE", "GROWTH", "%", "ACCRETION", "ICR"]):
                    section_config[column] = st.column_config.NumberColumn(format="%.2f%%")
                elif any(term in upper for term in ["PREMIUM", "TOTAL"]) or re.match(r"^[A-Z][a-z]{2}-\d{2}$", str(column)):
                    section_config[column] = st.column_config.NumberColumn(format="₹ %,.0f")

            # A bordered card and clear title distinguish every section;
            # vertical spacing mirrors the blank rows in the workbook.
            with st.container(border=True):
                st.markdown(f"### {html.escape(section_title)}")
                st.dataframe(
                    section_df,
                    use_container_width=True,
                    hide_index=True,
                    height=min(520, max(120, 38 * (len(section_df) + 1))),
                    column_config=section_config,
                )
                section_csv = section_df.to_csv(index=False).encode("utf-8-sig")
                st.download_button(
                    label=f"📥 Download {section_title} as CSV",
                    data=section_csv,
                    file_name=f"{selected_sheet.replace(' ', '_')}_{section_no + 1}.csv",
                    mime="text/csv",
                    key=f"channel_section_download_{selected_sheet}_{section_no}",
                )

    else:
        # The Heading sheet is used only for the dashboard summary above.
        # Every other selected worksheet remains a full, scrollable sheet.
        df = all_sheets[selected_sheet].copy()

        col_format_config = {}
        for column in df.columns:
            upper = str(column).upper()
            if any(term in upper for term in ["ICR", "ACCRETION", "SHARE", "GROWTH"]):
                col_format_config[column] = st.column_config.NumberColumn(format="%.2f")
            elif any(
                term in upper
                for term in [
                    "PREMIUM", "TOTAL", "APR-", "MAY-", "JUN-",
                    "JUL-", "AUG-", "SEP-", "OCT-", "NOV-",
                    "DEC-", "JAN-", "FEB-", "MAR-",
                ]
            ):
                col_format_config[column] = st.column_config.NumberColumn(format="₹ %,.2f")

        if len(df.columns) > 0:
            first_column = df.columns[0]
            col_format_config.setdefault(
                first_column,
                st.column_config.TextColumn(pinned="left"),
            )

        st.dataframe(
            df,
            use_container_width=True,
            height=650,
            hide_index=True,
            column_config=col_format_config,
        )

        csv_data = df.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label=f"📥 Download '{selected_sheet}' Data as CSV",
            data=csv_data,
            file_name=f"{selected_sheet.replace(' ', '_')}_full.csv",
            mime="text/csv",
        )

except Exception as error:

    st.error(
        f"An error occurred while loading the dashboard: {error}"
    )

    st.caption(
        "If this persists, check the Streamlit app logs "
        "for the exact line number."
    )

    st.info(
        "For .xls files, ensure xlrd is listed in requirements.txt. "
        "For .xlsx files, openpyxl is required."
    )     
