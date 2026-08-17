"""
Indicator Harmonizer - Indicator Mapping Tool
Allows focal persons to upload raw project data and map it to country-level master sheet.

Features:
- Upload raw project data (any format/structure)
- Manual indicator mapping (match project indicators to country indicators)
- Auto-fill values in master sheet format
- Output file in master sheet structure
"""

import streamlit as st
import pandas as pd
import io
from datetime import datetime

# Page configuration
st.set_page_config(
    page_title="Indicator Mapping Tool",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS
st.markdown("""
    <style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #2c3e50;
        margin-bottom: 1rem;
    }
    .section-header {
        font-size: 1.5rem;
        font-weight: bold;
        color: #2c3e50;
        margin-top: 2rem;
        margin-bottom: 1rem;
        border-bottom: 3px solid #3498db;
        padding-bottom: 0.5rem;
    }
    .step-box {
        background-color: #ecf0f1;
        padding: 1.5rem;
        border-radius: 0.5rem;
        margin: 1rem 0;
        border-left: 5px solid #3498db;
    }
    .success-box {
        background-color: #d5f4e6;
        border: 1px solid #27ae60;
        color: #145a32;
        padding: 1rem;
        border-radius: 0.5rem;
        margin: 1rem 0;
    }
    .info-box {
        background-color: #d6eaf8;
        border: 1px solid #3498db;
        color: #1a5276;
        padding: 1rem;
        border-radius: 0.5rem;
        margin: 1rem 0;
    }
    .warning-box {
        background-color: #fdebd0;
        border: 1px solid #e67e22;
        color: #7d3c0a;
        padding: 1rem;
        border-radius: 0.5rem;
        margin: 1rem 0;
    }
    .mapping-row {
        background-color: #f8f9fa;
        padding: 1rem;
        margin: 0.5rem 0;
        border-radius: 0.5rem;
        border-left: 4px solid #3498db;
    }
    </style>
""", unsafe_allow_html=True)

# Initialize session state
if 'master_sheet_df' not in st.session_state:
    st.session_state.master_sheet_df = pd.DataFrame()
if 'project_data_df' not in st.session_state:
    st.session_state.project_data_df = pd.DataFrame()
if 'filled_sheet' not in st.session_state:
    st.session_state.filled_sheet = pd.DataFrame()
if 'focal_person_name' not in st.session_state:
    st.session_state.focal_person_name = ""
if 'project_name' not in st.session_state:
    st.session_state.project_name = ""
if 'state_name' not in st.session_state:
    st.session_state.state_name = ""
if 'partner_name' not in st.session_state:
    st.session_state.partner_name = ""
if 'indicator_column' not in st.session_state:
    st.session_state.indicator_column = None
if 'value_column' not in st.session_state:
    st.session_state.value_column = None
if 'indicator_code_column' not in st.session_state:
    st.session_state.indicator_code_column = None
if 'master_key_column' not in st.session_state:
    st.session_state.master_key_column = None

# Sidebar
st.sidebar.markdown("# 📋 Indicator Mapping Tool")
st.sidebar.markdown("**Data Mapping & Auto-Fill**")
st.sidebar.markdown("---")

# Focal person info
focal_name = st.sidebar.text_input(
    "Your Name",
    value=st.session_state.get('focal_person_name', ''),
    placeholder="Enter your name"
)
if focal_name:
    st.session_state.focal_person_name = focal_name

project_name = st.sidebar.text_input(
    "Project Name",
    value=st.session_state.get('project_name', ''),
    placeholder="Enter project name"
)
if project_name:
    st.session_state.project_name = project_name

state_name = st.sidebar.text_input(
    "State",
    value=st.session_state.get('state_name', ''),
    placeholder="Enter state/region"
)
if state_name:
    st.session_state.state_name = state_name

partner_name = st.sidebar.text_input(
    "Partner",
    value=st.session_state.get('partner_name', ''),
    placeholder="Enter partner name"
)
if partner_name:
    st.session_state.partner_name = partner_name

st.sidebar.markdown("---")

page = st.sidebar.radio(
    "Steps",
    ["🏠 Home", "1️⃣ Upload Master Indicator Sheet", "2️⃣ Upload Project Indicator Sheet", "3️⃣ Select Columns", "4️⃣ Fill Values", "5️⃣ Download"]
)

st.sidebar.markdown("---")
st.sidebar.markdown("### 📊 Status")
col1, col2 = st.sidebar.columns(2)
with col1:
    st.metric("Master Indicator Sheet", len(st.session_state.master_sheet_df))
with col2:
    st.metric("Project Indicator Sheet", len(st.session_state.project_data_df))

# ============================================================================
# PAGE: HOME
# ============================================================================
if page == "🏠 Home":
    st.markdown('<div class="main-header">📋 Indicator Mapping Tool</div>', unsafe_allow_html=True)

    st.markdown("""
    Welcome! This tool helps you map your project indicator data to the country-level indicator master sheet.

    ### 🎯 What This Tool Does

    1. **You upload** the master indicator sheet and your project indicator sheet
    2. **You choose** the matching column on each side (join key) and the Value column
    3. **System joins** the two files on your chosen keys and pulls the value across
    4. **You download** the filled master sheet

    ### 🔄 Workflow

    ```
    Step 1: Upload Master Indicator Sheet
        ↓
    Step 2: Upload Project Indicator Sheet
        ↓
    Step 3: Select Matching Columns (join key) + Value column
        ↓
    Step 4: Fill Values (join master key ↔ project key)
        ↓
    Step 5: Download Filled Master Sheet
    ```
    """)

# ============================================================================
# PAGE: STEP 1 - UPLOAD MASTER SHEET
# ============================================================================
elif page == "1️⃣ Upload Master Indicator Sheet":
    st.markdown('<div class="section-header">Step 1: Upload Country-Level or Project-Level Indicator Sheet</div>', unsafe_allow_html=True)

    st.markdown('<div class="info-box">', unsafe_allow_html=True)
    st.markdown("""
    Upload the country-level indicator master sheet that you received from the M&E team.
    """)
    st.markdown('</div>', unsafe_allow_html=True)

    col1, col2 = st.columns([2, 1])

    with col1:
        master_file = st.file_uploader(
            "Upload Master Indicator Sheet (CSV or Excel)",
            type=["csv", "xlsx"],
            key="master_upload"
        )

    if master_file is not None:
        if master_file.name.endswith('.csv'):
            st.session_state.master_sheet_df = pd.read_csv(master_file)
        else:
            st.session_state.master_sheet_df = pd.read_excel(master_file)
        st.success(f"✅ Master sheet loaded: {len(st.session_state.master_sheet_df)} indicators")

    if len(st.session_state.master_sheet_df) > 0:
        st.markdown("### 📋 Master Sheet Preview")
        st.dataframe(st.session_state.master_sheet_df, use_container_width=True)

# ============================================================================
# PAGE: STEP 2 - UPLOAD PROJECT DATA
# ============================================================================
elif page == "2️⃣ Upload Project Indicator Sheet":
    st.markdown('<div class="section-header">Step 2: Upload Your Project Indicator Sheet</div>', unsafe_allow_html=True)

    if len(st.session_state.master_sheet_df) == 0:
        st.warning("⚠️ Please upload the master sheet first (Step 1)")
    else:
        st.markdown('<div class="info-box">', unsafe_allow_html=True)
        st.markdown("""
        Upload your raw project indicator data. It can have any structure or column names.
        """)
        st.markdown('</div>', unsafe_allow_html=True)

        col1, col2 = st.columns([2, 1])

        with col1:
            project_file = st.file_uploader(
                "Upload Your Project Indicator Sheet (CSV or Excel)",
                type=["csv", "xlsx"],
                key="project_upload"
            )

        if project_file is not None:
            if project_file.name.endswith('.csv'):
                st.session_state.project_data_df = pd.read_csv(project_file)
            else:
                st.session_state.project_data_df = pd.read_excel(project_file)
            st.success(f"✅ Project data loaded: {len(st.session_state.project_data_df)} rows")

        if len(st.session_state.project_data_df) > 0:
            st.markdown("### 📊 Your Project Data Preview")
            st.dataframe(st.session_state.project_data_df, use_container_width=True)

# ============================================================================
# PAGE: STEP 3 - SELECT COLUMNS
# ============================================================================
elif page == "3️⃣ Select Columns":
    st.markdown('<div class="section-header">Step 3: Select Matching & Value Columns</div>', unsafe_allow_html=True)

    if len(st.session_state.master_sheet_df) == 0 or len(st.session_state.project_data_df) == 0:
        st.warning("⚠️ Please upload both master sheet and project data first")
    else:
        st.markdown('<div class="info-box">', unsafe_allow_html=True)
        st.markdown("""
        Pick the **matching column on each side** (they can be named differently — e.g. the master
        might use *Indicator No* or *Indicator ID*), plus the **Value** column to pull numbers from.
        The tool joins master ↔ project on the two matching columns and copies the value across.
        """)
        st.markdown('</div>', unsafe_allow_html=True)

        master_columns = st.session_state.master_sheet_df.columns.tolist()
        your_columns = st.session_state.project_data_df.columns.tolist()

        def _guess_key(cols):
            # Prefer an indicator-specific key; only fall back to a bare 'ID' if none exists.
            priority = ('indicator no.', 'indicator no', 'indicator id', 'indicator code', 'indicator number')
            for i, c in enumerate(cols):
                if str(c).strip().lower() in priority:
                    return i
            for i, c in enumerate(cols):
                if str(c).strip().lower() == 'id':
                    return i
            return 0

        def _guess_value(cols):
            for i, c in enumerate(cols):
                if str(c).strip().lower() in ('value', 'total', 'achievement', 'result'):
                    return i
            return 0

        st.markdown("### 🔗 Matching Columns")
        col1, col2 = st.columns(2)
        with col1:
            st.markdown("**Master matching column**")
            master_key = st.selectbox(
                "Which master column is the key?",
                master_columns,
                index=_guess_key(master_columns),
                key="master_key_select",
                label_visibility="collapsed"
            )
            st.session_state.master_key_column = master_key
        with col2:
            st.markdown("**Project matching column**")
            proj_key = st.selectbox(
                "Which project column is the key?",
                your_columns,
                index=_guess_key(your_columns),
                key="proj_key_select",
                label_visibility="collapsed"
            )
            st.session_state.indicator_code_column = proj_key

        st.markdown("### 🔢 Value Column")
        st.markdown("**Project value column**")
        value_col = st.selectbox(
            "Which project column contains the values?",
            your_columns,
            index=_guess_value(your_columns),
            key="value_column_select",
            label_visibility="collapsed"
        )
        st.session_state.value_column = value_col

        if st.session_state.master_key_column and st.session_state.indicator_code_column and st.session_state.value_column:
            st.info(
                f"✅ Ready. Join **master '{st.session_state.master_key_column}'** ↔ "
                f"**project '{st.session_state.indicator_code_column}'**, pulling values from "
                f"**'{st.session_state.value_column}'**. Go to Step 4: Fill Values."
            )

# ============================================================================
# PAGE: STEP 4 - FILL VALUES
# ============================================================================
elif page == "4️⃣ Fill Values":
    st.markdown('<div class="section-header">Step 4: Fill Master Sheet (join on your chosen columns)</div>', unsafe_allow_html=True)

    if len(st.session_state.master_sheet_df) == 0 or len(st.session_state.project_data_df) == 0:
        st.warning("⚠️ Please upload both files first")
    elif not st.session_state.value_column:
        st.warning("⚠️ Please select the Value column first (Step 3)")
    elif not st.session_state.master_key_column or not st.session_state.indicator_code_column:
        st.warning("⚠️ Please select the master and project matching columns first (Step 3)")
    else:
        master_code_col = st.session_state.master_key_column
        proj_code_col = st.session_state.indicator_code_column

        st.success(
            f"🔎 **Join** master **'{master_code_col}'** ↔ project **'{proj_code_col}'**, "
            f"then pull the value from **'{st.session_state.value_column}'**."
        )

        if st.button("🔄 Fill Master Sheet"):
            filled_sheet = st.session_state.master_sheet_df.copy()
            project_data = st.session_state.project_data_df.copy()

            # Value starts blank; it is filled only where a matching project row is found.
            # Use object dtype so blanks ('') and numeric values can coexist in the column.
            filled_sheet['Value'] = pd.Series([''] * len(filled_sheet), index=filled_sheet.index, dtype=object)
            filled_sheet['Data Reported?'] = 'No'

            matched_count = 0

            def _sum_values(rows):
                """Sum the selected value column across matched project rows (safe / numeric)."""
                total = 0.0
                got = False
                for _, r in rows.iterrows():
                    v = pd.to_numeric(r.get(st.session_state.value_column), errors='coerce')
                    if pd.notna(v):
                        total += float(v)
                        got = True
                return (total, got)

            for idx, master_row in filled_sheet.iterrows():
                matched = False
                total_value, got_value = 0.0, False

                # Join master key == project key, then pull value
                if proj_code_col and master_code_col:
                    master_code = str(master_row[master_code_col]).strip()
                    if master_code and master_code.lower() != 'nan':
                        code_matches = project_data[
                            project_data[proj_code_col].astype(str).str.strip() == master_code
                        ]
                        if len(code_matches) > 0:
                            matched = True
                            total_value, got_value = _sum_values(code_matches)

                if matched:
                    filled_sheet.at[idx, 'Data Reported?'] = 'Yes'
                    matched_count += 1
                    if got_value:
                        filled_sheet.at[idx, 'Value'] = total_value

            # Add metadata
            filled_sheet['Last Updated'] = datetime.now().strftime('%Y-%m-%d')
            if st.session_state.focal_person_name:
                filled_sheet['Responsible Officer'] = st.session_state.focal_person_name
            if st.session_state.state_name:
                filled_sheet['State'] = st.session_state.state_name
            if st.session_state.project_name:
                filled_sheet['Project'] = st.session_state.project_name
            if st.session_state.partner_name:
                filled_sheet['Partner'] = st.session_state.partner_name

            st.session_state.filled_sheet = filled_sheet
            st.success(
                f"✅ Done — **{matched_count}** master indicator(s) matched project data and had their values filled."
            )
            st.info(
                "Values are pulled straight from your selected value column "
                f"(**'{st.session_state.value_column}'**). Unmatched indicators stay blank — enter those manually."
            )

        if len(st.session_state.filled_sheet) > 0:
            st.markdown("### 📋 Filled Master Sheet Preview")
            st.dataframe(st.session_state.filled_sheet, use_container_width=True)

            st.markdown("### 📊 Summary")
            col1, col2, col3, col4 = st.columns(4)
            with col1:
                if 'Data Reported?' in st.session_state.filled_sheet.columns:
                    matched = int((st.session_state.filled_sheet['Data Reported?'] == 'Yes').sum())
                else:
                    matched = 0
                st.metric("Indicators with Data", matched)
            with col2:
                total_value = pd.to_numeric(
                    st.session_state.filled_sheet['Value'], errors='coerce'
                ).sum()
                st.metric("Total Value", f"{total_value:,.0f}")
            with col3:
                state_display = st.session_state.state_name if st.session_state.state_name else "--"
                st.metric("State", state_display)
            with col4:
                partner_display = st.session_state.partner_name if st.session_state.partner_name else "--"
                st.metric("Partner", partner_display)

# ============================================================================
# PAGE: STEP 6 - DOWNLOAD
# ============================================================================
elif page == "5️⃣ Download":
    st.markdown('<div class="section-header">Step 6: Download Your Filled Master Sheet</div>', unsafe_allow_html=True)

    if len(st.session_state.filled_sheet) == 0:
        st.warning("⚠️ Please fill the master sheet first (Step 4)")
    else:
        st.markdown('<div class="success-box">', unsafe_allow_html=True)
        st.markdown("✅ Your master sheet is ready to download!")
        st.markdown('</div>', unsafe_allow_html=True)

        col1, col2 = st.columns(2)

        with col1:
            # Download as Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                st.session_state.filled_sheet.to_excel(writer, sheet_name='Country Indicators', index=False)
            output.seek(0)

            st.download_button(
                label="📥 Download as Excel",
                data=output.getvalue(),
                file_name=f"master_sheet_{st.session_state.project_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        with col2:
            # Download as CSV
            csv = st.session_state.filled_sheet.to_csv(index=False)
            st.download_button(
                label="📥 Download as CSV",
                data=csv,
                file_name=f"master_sheet_{st.session_state.project_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                mime="text/csv",
                use_container_width=True
            )

        st.markdown("### 📋 Final Master Sheet")
        st.dataframe(st.session_state.filled_sheet, use_container_width=True)

        st.markdown("### 📊 Submission Info")
        col1, col2, col3, col4, col5 = st.columns(5)
        with col1:
            focal_display = st.session_state.focal_person_name if st.session_state.focal_person_name else "--"
            st.metric("Focal Person", focal_display)
        with col2:
            project_display = st.session_state.project_name if st.session_state.project_name else "--"
            st.metric("Project", project_display)
        with col3:
            state_display = st.session_state.state_name if st.session_state.state_name else "--"
            st.metric("State", state_display)
        with col4:
            partner_display = st.session_state.partner_name if st.session_state.partner_name else "--"
            st.metric("Partner", partner_display)
        with col5:
            st.metric("Date", datetime.now().strftime('%Y-%m-%d'))
