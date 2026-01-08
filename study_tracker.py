import streamlit as st
import pandas as pd
import os
import io

# set page config
st.set_page_config(page_title="Study Tracker", layout="wide")

DATA_FILE = "study_data.xlsx"

# --- DEFAULTS ---
# Only used if sys_config doesn't exist yet
DEFAULT_CONFIG = [
    {"Group Name": "Group 1", "Subject Name": "Financial Reporting (FR)", "Sheet ID": "FR_Log"},
    {"Group Name": "Group 1", "Subject Name": "Adv. Financial Mgmt (AFM)", "Sheet ID": "AFM_Log"},
    {"Group Name": "Group 1", "Subject Name": "Audit", "Sheet ID": "Audit_Log"},
    {"Group Name": "Group 2", "Subject Name": "Direct Tax (DT)", "Sheet ID": "DT_Log"},
    {"Group Name": "Group 2", "Subject Name": "Indirect Tax (IDT)", "Sheet ID": "IDT_Log"},
    {"Group Name": "Group 2", "Subject Name": "Integrated Business Solutions (IBS)", "Sheet ID": "IBS_Log"}
]

def load_or_create_data():
    """Loads data from local file or creates a new one if missing."""
    if os.path.exists(DATA_FILE):
        try:
            xls = pd.read_excel(DATA_FILE, sheet_name=None)
            
            # 1. Ensure sys_config exists
            if "sys_config" not in xls:
                xls["sys_config"] = pd.DataFrame(DEFAULT_CONFIG)
                
            # 1b. Ensure settings exists (New for Phase 10)
            if "settings" not in xls:
                xls["settings"] = pd.DataFrame(columns=["Key", "Value"])
                
            # 2. Ensure all referenced sheets exist
            config_df = xls["sys_config"]
            for index, row in config_df.iterrows():
                sheet_id = str(row["Sheet ID"]).strip()
                if sheet_id and sheet_id not in xls:
                     xls[sheet_id] = pd.DataFrame(columns=["Lecture No.", "Chapter Name", "Duration (Hours)", "Completion (%)", "Completed?", "Hours Completed"])
            
            # 3. Heal existing sheets (col checks)
            for name, df in xls.items():
                if name == "sys_config": continue
                
                if "Completion (%)" not in df.columns:
                    if "Completed?" in df.columns:
                         bool_series = df["Completed?"].astype(str).replace({'nan': 'False', 'True': True, 'False': False}).apply(lambda x: True if x == True or x == 'True' else False)
                         df["Completion (%)"] = bool_series.apply(lambda x: 100 if x else 0)
                    else:
                        df["Completion (%)"] = 0
                        
                if "Completed?" not in df.columns:
                    df["Completed?"] = df["Completion (%)"] == 100
                    
                xls[name] = df
                
            return xls
        except Exception as e:
            st.error(f"Error loading existing data: {e}")
            return None
    else:
        # Create default structure
        data = {}
        data["sys_config"] = pd.DataFrame(DEFAULT_CONFIG)
        data["settings"] = pd.DataFrame(columns=["Key", "Value"])
        
        for item in DEFAULT_CONFIG:
            sheet_id = item["Sheet ID"]
            data[sheet_id] = pd.DataFrame(columns=["Lecture No.", "Chapter Name", "Duration (Hours)", "Completion (%)", "Completed?", "Hours Completed"])
        
        save_data(data)
        return data

def save_data(data):
    """Saves the dictionary of dataframes to the local Excel file."""
    try:
        with pd.ExcelWriter(DATA_FILE, engine='xlsxwriter') as writer:
            for sheet_name, df in data.items():
                df.to_excel(writer, sheet_name=sheet_name, index=False)
        return True
    except Exception as e:
        st.error(f"Error saving data: {e}")
        return False

def to_excel_bytes(data_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        workbook = writer.book
        
        # --- STYLES ---
        # Dark Mode / Teal Theme Colors
        header_fmt = workbook.add_format({
            'bold': True, 'text_wrap': True, 'valign': 'top', 
            'bg_color': '#262730', 'font_color': '#FAFAFA', 'border': 1
        })
        string_fmt = workbook.add_format({'text_wrap': False})
        num_fmt = workbook.add_format({'num_format': '#,##0.00'})
        pct_fmt = workbook.add_format({'num_format': '0%'})
        
        # Dashboard Styles
        title_fmt = workbook.add_format({'bold': True, 'font_size': 16, 'font_color': '#008080'})
        metric_label_fmt = workbook.add_format({'bold': True, 'font_color': '#FAFAFA', 'bg_color': '#0E1117'})
        metric_val_fmt = workbook.add_format({'bold': True, 'font_size': 12, 'font_color': '#008080', 'bg_color': '#0E1117', 'num_format': '0.0%'})
        group_header_fmt = workbook.add_format({'bold': True, 'font_size': 12, 'bg_color': '#008080', 'font_color': 'white'})
        
        # 1. Create Dashboard Sheet
        dash_sheet = workbook.add_worksheet("Dashboard")
        dash_sheet.hide_gridlines(2) # Hide all gridlines
        dash_sheet.set_column('A:A', 30)
        dash_sheet.set_column('B:C', 15)
        
        dash_sheet.write('A1', "Study Tracker Dashboard", title_fmt)
        
        # --- User Details Section (Editable) ---
        # Styles for input fields
        label_fmt = workbook.add_format({'bold': True, 'font_color': '#FAFAFA', 'bg_color': '#262730', 'border': 1, 'align': 'right'})
        input_fmt = workbook.add_format({'border': 1, 'bg_color': '#FFFFFF', 'font_color': '#000000'})
        
        dash_sheet.write('A3', "Name:", label_fmt)
        dash_sheet.merge_range('B3:D3', "", input_fmt) # Editable Area
        
        dash_sheet.write('A4', "Registration No:", label_fmt)
        dash_sheet.merge_range('B4:D4', "", input_fmt) # Editable Area
        
        # --- Main Table Headers (Moved down) ---
        header_row_idx = 5 # Row 6
        dash_sheet.write(header_row_idx, 0, "Subject", header_fmt)
        dash_sheet.write(header_row_idx, 1, "Total Duration", header_fmt)
        dash_sheet.write(header_row_idx, 2, "Hours Done", header_fmt)
        dash_sheet.write(header_row_idx, 3, "Progress", header_fmt)
        
        row_idx = header_row_idx + 1
        
        # Track ranges to calculate Grand Total later
        dur_cells = []
        done_cells = []
        
        # 2. Write Data Sheets & Build Dashboard Rows
        # Get groups from config if available
        if "sys_config" in data_dict:
            config_df = data_dict["sys_config"]
            # Reconstruct groups map locally
            groups = {}
            for _, r in config_df.iterrows():
                g = str(r["Group Name"]).strip()
                s_name = str(r["Subject Name"]).strip()
                s_id = str(r["Sheet ID"]).strip()
                if g and s_id:
                    if g not in groups: groups[g] = []
                    groups[g].append((s_id, s_name))
        else:
            # Fallback (shouldn't happen with current logic)
            groups = {"Default": []}
            
        # Helper to process a sheet
        def process_sheet(sheet_name, df_in):
            # Write sheet
            df_in.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1, header=False)
            ws = writer.sheets[sheet_name]
            
            # Write Header
            for col_num, value in enumerate(df_in.columns.values):
                ws.write(0, col_num, value, header_fmt)
                
            # Column Widths
            ws.set_column('A:A', 8)  # Lecture No
            ws.set_column('B:B', 40) # Chapter
            ws.set_column('C:C', 15) # Duration
            ws.set_column('D:D', 15) # Completion %
            ws.set_column('E:E', 10) # Completed?
            ws.set_column('F:F', 15) # Hours Completed
            
            # Apply Formulas to Data Rows
            # Assuming columns: A, B, C(Duration), D(%), E(Bool), F(HrsDone)
            # F = C * (D/100)
            max_row = len(df_in) + 1
            for r in range(1, max_row): # 1-indexed rows in xlsxwriter
                # Formula for F (Hours Completed)
                # Row is r+1 in Excel
                xl_row = r + 1
                formula = f'=C{xl_row}*(D{xl_row}/100)'
                ws.write_formula(r, 5, formula, num_fmt)
                
            # Add Totals Row at bottom
            total_row = max_row + 1
            ws.write(max_row, 1, "Total", header_fmt)
            ws.write_formula(max_row, 2, f'=SUM(C2:C{max_row})', num_fmt) # Sum Duration
            ws.write_formula(max_row, 5, f'=SUM(F2:F{max_row})', num_fmt) # Sum Hours Done
            
            return max_row
            
        # Iterate Groups for Dashboard
        for g_name, subjects in groups.items():
            dash_sheet.write(row_idx, 0, g_name, group_header_fmt)
            row_idx += 1
            
            for s_id, s_name in subjects:
                if s_id in data_dict:
                    df = data_dict[s_id]
                    # Process the data sheet
                    last_data_row = process_sheet(s_id, df)
                    
                    # Add Row to Dashboard
                    # Link to the Totals we just added
                    # Sheet names with spaces need single quotes
                    safe_s_id = f"'{s_id}'"
                    
                    dash_sheet.write_string(row_idx, 0, s_name)
                    
                    # Link Duration Total (Column C is index 2 -> col C)
                    # "Total" row index in code is `last_data_row`. In Excel 1-base: it's last_data_row+1
                    # But wait, `last_data_row` from process_sheet returned `len(df)+1`.
                    # The total row was written at `max_row` (which is len+1 index). Excel row is `max_row+1`.
                    total_xl_row = last_data_row + 1
                    
                    link_dur = f"={safe_s_id}!C{total_xl_row}"
                    link_done = f"={safe_s_id}!F{total_xl_row}"
                    
                    dash_sheet.write_formula(row_idx, 1, link_dur, num_fmt)
                    dash_sheet.write_formula(row_idx, 2, link_done, num_fmt)
                    
                    # Progress % Formula
                    dash_sheet.write_formula(row_idx, 3, f'=IF(B{row_idx+1}>0, C{row_idx+1}/B{row_idx+1}, 0)', pct_fmt)
                    
                    # Track cell refs for Grand Total
                    dur_cells.append(f"B{row_idx+1}")
                    done_cells.append(f"C{row_idx+1}")
                    
                    row_idx += 1
            
            # Spacer after group
            row_idx += 1
            
        # Grand Total on Dashboard
        dash_sheet.write(row_idx, 0, "GRAND TOTAL", header_fmt)
        if dur_cells:
            dash_sheet.write_formula(row_idx, 1, f"=SUM({','.join(dur_cells)})", num_fmt)
            dash_sheet.write_formula(row_idx, 2, f"=SUM({','.join(done_cells)})", num_fmt)
            dash_sheet.write_formula(row_idx, 3, f'=IF(B{row_idx+1}>0, C{row_idx+1}/B{row_idx+1}, 0)', metric_val_fmt)
            
        # 3. Write Config & Settings sheets (Hidden/Auxiliary)
        for name in ["sys_config", "settings"]:
            if name in data_dict:
                data_dict[name].to_excel(writer, sheet_name=name, index=False)
                
    return output.getvalue()

def get_config_map(df_config):
    """Parses sys_config dataframe into a nested dictionary: {Group: {SheetID: SubjectName}}"""
    groups = {}
    # Sort to be safe?
    # df_config = df_config.sort_values(by=["Group Name", "Subject Name"])
    
    for index, row in df_config.iterrows():
        g_name = str(row["Group Name"]).strip()
        s_name = str(row["Subject Name"]).strip()
        s_id = str(row["Sheet ID"]).strip()
        
        if not g_name or not s_id: continue
        
        if g_name not in groups:
            groups[g_name] = {}
        
        groups[g_name][s_id] = s_name
    return groups

def main():
    st.title("📚 CA Final Study Tracker")

    # --- Theme Logic Moved to Top ---


    if 'data' not in st.session_state:
        data = load_or_create_data()
        if data:
            st.session_state['data'] = data
        else:
            st.stop()
            
    # Session Patch: Ensure all subjects exist (for hot-reloading or schema updates)
    # We do this dynamically now based on config
    if "sys_config" not in st.session_state['data']:
         st.session_state['data']["sys_config"] = pd.DataFrame(DEFAULT_CONFIG)
         
    if "settings" not in st.session_state['data']:
         st.session_state['data']["settings"] = pd.DataFrame(columns=["Key", "Value"])
         
    config_df = st.session_state['data']["sys_config"]
    GROUPS = get_config_map(config_df)
    
    # Check for missing sheets again (in case user added one in UI)
    for g in GROUPS:
        for s_id in GROUPS[g]:
            if s_id not in st.session_state['data']:
                st.session_state['data'][s_id] = pd.DataFrame(columns=["Lecture No.", "Chapter Name", "Duration (Hours)", "Completion (%)", "Completed?", "Hours Completed"])

    # === Navigation ===
    st.sidebar.title("Navigation")
    
    # Custom Sidebar Menu
    
    # Clean Radio List
    nav_options = ["Dashboard"]
    
    for g_name, subjects in GROUPS.items():
        # separator removed as per user request to avoid clickable headers
        nav_options.extend(subjects.values())

    final_selection = st.sidebar.radio("Go to", nav_options)
        
    active_view = final_selection
    
    # Helper to find sheet_id from display name
    active_sheet_id = None
    if active_view != "Dashboard":
        found = False
        for g in GROUPS:
            for s_id, s_name in GROUPS[g].items():
                if s_name == active_view:
                    active_sheet_id = s_id
                    found = True
                    break
            if found: break
    
    # === THEME SETTINGS (Static Dark Mode enforced) ===
    # Hardcoded Dark/Teal Theme
    bg_color = "#0E1117"
    sec_bg_color = "#262730"
    text_color = "#FAFAFA"
    card_bg = "#262730"
    border_color = "#41444C"
    
    # Button Styles (Dark Teal)
    btn_bg = "#008080"
    btn_text = "white"
    btn_border = "#006666"
    btn_hover_bg = "#006666"
    btn_hover_text = "white"

    # === DYNAMIC THEME INJECTION ===
    st.markdown(f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Merriweather:wght@300;400;700&display=swap');
        
        /* Base Styles */
        :root {{
            --primary-color: #008080;
            --background-color: {bg_color};
            --secondary-background-color: {sec_bg_color};
            --text-color: {text_color};
            --font: "serif";
        }}
        
        html, body, .stApp {{
            font-family: 'Merriweather', serif;
            background-color: {bg_color} !important;
            color: {text_color} !important;
        }}
        
        /* Text Color Enforcers */
        h1, h2, h3, h4, h5, h6, p, label, .stMarkdown, .stText, span, div {{
            color: {text_color} !important;
        }}
        
        /* Specific Header Color Override for Aesthetics if needed, but keeping it simple for readability first */
        h1, h2, h3 {{
            color: #008080 !important;
        }}
        
        /* Metrics */
        .stMetric {{
            background-color: {card_bg} !important;
            border: 1px solid {border_color} !important;
            padding: 10px;
            border-radius: 5px;
        }}
        
        /* Dataframes & Tables */
        [data-testid="stDataFrame"], [data-testid="stDataEditor"] {{
            background-color: {card_bg} !important;
            border: 1px solid {border_color};
        }}
        
        /* Input Widgets */
        .stTextInput input, .stNumberInput input, .stSelectbox, .stDateInput {{
            color: {text_color} !important;
            background-color: {card_bg} !important;
        }}
        
        /* File Uploader */
        [data-testid="stFileUploader"] section {{
            background-color: {card_bg} !important;
        }}
        
        /* Dropdowns & Popovers */
        div[data-baseweb="select"] > div {{
            background-color: {card_bg} !important;
        }}
        
        div[data-baseweb="popover"] {{
            background-color: {card_bg} !important;
        }}

        /* Toast Notification */
        div[data-baseweb="toast"] {{
            background-color: {card_bg} !important;
            border: 1px solid {border_color} !important;
        }}
        
        /* Date Picker Calendar - NUCLEAR OPTION (Restored for Dark Mode) */
        div[data-baseweb="calendar"], div[data-baseweb="calendar"] * {{
            background: {card_bg} !important;
            box-shadow: none !important;
        }}
        
        /* Restore Text Colors (Dynamic) */
        div[data-baseweb="calendar"] div, div[data-baseweb="calendar"] button, div[data-baseweb="calendar"] svg {{
             color: {text_color} !important;
             fill: {text_color} !important;
        }}
        
        /* Hover Effects for Navigation Buttons */
        div[data-baseweb="calendar"] button:hover {{
            background-color: {sec_bg_color} !important;
            border-radius: 50%;
        }}

        /* Selected Day (Teal) */
        div[data-baseweb="calendar"] div[aria-selected="true"], div[data-baseweb="calendar"] div[aria-selected="true"]:hover {{
             background: #008080 !important;
             color: white !important;
        }}
        
        /* Today's Date (Teal Text) */
        div[data-baseweb="calendar"] div[aria-label*="Today"] {{
             color: #008080 !important;
             font-weight: bold;
        }}
        
        /* Day Cells Hover */
        div[data-baseweb="calendar"] div[role="gridcell"]:hover {{
             background-color: {sec_bg_color} !important;
        }}

        /* Buttons - Dynamic Based on Theme */
        div[class*="stButton"] > button, div[class*="stDownloadButton"] > button {{
            background-color: {btn_bg} !important;
            color: {btn_text} !important;
            border: 1px solid {btn_border} !important;
        }}
        
        /* Hover State for Buttons */
        div[class*="stButton"] > button:hover, div[class*="stDownloadButton"] > button:hover {{
            background-color: {btn_hover_bg} !important;
            border-color: {btn_border} !important;
            color: {btn_hover_text} !important;
        }}

        /* Data Editor Header Backgrounds */
        th {{
            background-color: {sec_bg_color} !important; 
            color: {text_color} !important;
        }}
        
        </style>
    """, unsafe_allow_html=True)


    # === Render View ===
    if active_view == "Dashboard":
        show_dashboard(GROUPS)
    elif active_sheet_id:
        show_subject_page(active_sheet_id, active_view)
    
    # === MANAGE CURRICULUM ===
    st.sidebar.markdown("---")
    with st.sidebar.expander("⚙️ Manage Curriculum"):
        st.write("Add or Edit Groups/Subjects here.")
        
        # We edit the sys_config dataframe directly
        edited_config = st.data_editor(
            st.session_state['data']["sys_config"],
            num_rows="dynamic",
            use_container_width=True,
            key="config_editor"
        )
        
        if st.button("Apply Changes"):
            # Auto-generate IDs if missing
            def generate_id(row):
                if pd.isna(row["Sheet ID"]) or str(row["Sheet ID"]).strip() == "":
                    # Simple heuristic: clean name
                    sname = str(row["Subject Name"])
                    clean = "".join(c for c in sname if c.isalnum())
                    return f"{clean}_Log"
                return row["Sheet ID"]
                
            edited_config["Sheet ID"] = edited_config.apply(generate_id, axis=1)
            
            # Save to session
            st.session_state['data']["sys_config"] = edited_config
            save_data(st.session_state['data'])
            st.success("Changes Applied! Reloading...")
            st.rerun()

    # === Data Management ===
    with st.sidebar.expander("📂 Data Management"):
        st.download_button(
            "📄 Download Template", 
            to_excel_bytes(st.session_state['data']), # Download current structure as template
            "Study_Tracker_Template.xlsx"
        )
        st.download_button(
            "💾 Download Current Data",
            to_excel_bytes(st.session_state['data']),
            "My_Study_Progress.xlsx"
        )
        
        up = st.file_uploader("Import Excel", type=["xlsx"], key="imp")
        if up and st.button("🚨 Replace Data"):
            try:
                new_data = pd.read_excel(up, sheet_name=None)
                # Ensure sys_config
                if "sys_config" not in new_data:
                     new_data["sys_config"] = pd.DataFrame(DEFAULT_CONFIG)
                
                st.session_state['data'] = new_data
                save_data(new_data)
                st.rerun()
            except Exception as e:
                st.error(e)
        
    # Save
    st.sidebar.markdown("---")
    if st.sidebar.button("💾 Quick Save"):
        save_data(st.session_state['data'])
        st.toast("Saved!")

def show_subject_page(sheet_name, display_name):
    st.header(f"📖 {display_name}")
    
    df_old = st.session_state['data'].get(sheet_name)
    
    # Robustness in case sheet was just created empty
    cols = ["Lecture No.", "Chapter Name", "Duration (Hours)", "Completion (%)", "Completed?", "Hours Completed"]
    if df_old is None:
         df_old = pd.DataFrame(columns=cols)
         st.session_state['data'][sheet_name] = df_old

    for c in cols:
        if c not in df_old.columns: 
            if c == "Completion (%)": df_old[c] = 0
            elif c == "Completed?": df_old[c] = False
            else: df_old[c] = pd.NA
            
    df_old["Duration (Hours)"] = pd.to_numeric(df_old["Duration (Hours)"], errors='coerce').fillna(0)
    df_old["Completion (%)"] = pd.to_numeric(df_old["Completion (%)"], errors='coerce').fillna(0)
    df_old["Completed?"] = df_old["Completed?"].astype(str).replace({'nan': 'False', 'True': True, 'False': False}).apply(lambda x: True if x == True or x == 'True' else False)

    column_config = {
        "Lecture No.": st.column_config.NumberColumn("Lecture #", step=1),
        "Chapter Name": st.column_config.TextColumn("Chapter", width="medium"),
        "Duration (Hours)": st.column_config.NumberColumn("Duration (Hrs)", min_value=0.0, format="%.2f"),
        "Completion (%)": st.column_config.NumberColumn("Progress (%)", min_value=0, max_value=100, step=10, format="%d%%"),
        "Completed?": st.column_config.CheckboxColumn("Done?", default=False),
        "Hours Completed": st.column_config.NumberColumn("Hrs Done", disabled=True, format="%.2f")
    }
    
    edited_df = st.data_editor(
        df_old,
        column_config=column_config,
        use_container_width=True,
        num_rows="dynamic",
        key=f"ed_{sheet_name}_static"
    )
    
    # Hybrid Diff Logic
    if not edited_df.equals(df_old):
        df_new = edited_df.copy()
        df_new["Completion (%)"] = pd.to_numeric(df_new["Completion (%)"], errors='coerce').fillna(0)
        df_new["Completed?"] = df_new["Completed?"].astype(str).replace({'nan': 'False', 'True': True, 'False': False}).apply(lambda x: True if x == True or x == 'True' else False)
        
        limit = min(len(df_old), len(df_new))
        for i in range(limit):
            old_b = df_old.iloc[i]["Completed?"]
            new_b = df_new.iloc[i]["Completed?"]
            old_p = df_old.iloc[i]["Completion (%)"]
            new_p = df_new.iloc[i]["Completion (%)"]
            
            if new_b != old_b:
                df_new.at[i, "Completion (%)"] = 100 if new_b else 0
            elif new_p != old_p:
                if new_p == 100: df_new.at[i, "Completed?"] = True
                elif new_p < 100: df_new.at[i, "Completed?"] = False
        
        df_new["Duration (Hours)"] = pd.to_numeric(df_new["Duration (Hours)"], errors='coerce').fillna(0)
        df_new["Hours Completed"] = df_new["Duration (Hours)"] * (df_new["Completion (%)"] / 100.0)
        
        st.session_state['data'][sheet_name] = df_new
        st.rerun()

def show_dashboard(groups_map):
    st.title("📊 Dashboard")
    
    # --- DATE COUNTDOWN LOGIC (Phase 10) ---
    import datetime
    
    settings_df = st.session_state['data'].get("settings", pd.DataFrame(columns=["Key", "Value"]))
    
    # Fetch existing date
    target_date_str = None
    if not settings_df.empty:
        row = settings_df[settings_df["Key"] == "target_date"]
        if not row.empty:
            target_date_str = row.iloc[0]["Value"]
            
    default_date = datetime.date.today() + datetime.timedelta(days=365)
    if target_date_str:
        try:
            default_date = datetime.datetime.strptime(str(target_date_str), "%Y-%m-%d").date()
        except:
            pass
            
    # Layout for Date Picker
    c_date, c_days = st.columns([1, 1])
    with c_date:
        new_date = st.date_input("🎯 Target Exam Date", value=default_date)
        
    # Save if changed
    if new_date != default_date:
        # Update Settings
        new_val = new_date.strftime("%Y-%m-%d")
        
        # Check if key exists
        if "target_date" in settings_df["Key"].values:
            settings_df.loc[settings_df["Key"] == "target_date", "Value"] = new_val
        else:
            new_row = pd.DataFrame([{"Key": "target_date", "Value": new_val}])
            settings_df = pd.concat([settings_df, new_row], ignore_index=True)
            
        st.session_state['data']["settings"] = settings_df
        save_data(st.session_state['data'])
        # No rerun needed strictly, but good for sync
        
    # Calculate Days Remaining
    days_left = (new_date - datetime.date.today()).days
    
    with c_days:
        if days_left > 0:
            st.metric("⏳ Days Remaining", f"{days_left} Days", delta_color="normal")
        elif days_left == 0:
            st.metric("⏳ Days Remaining", "Today!", delta_color="off")
        else:
            st.metric("⏳ Days Remaining", f"{abs(days_left)} Days Ago", delta_color="inverse")
            
    st.markdown("---")
    
    # Aggregates
    total_avg_pct_sum = 0
    group_count = 0
    
    # 1. Calc stats per group
    group_stats = {}
    
    for g_name, subjects in groups_map.items():
        g_dur = 0
        g_done = 0
        s_list = []
        
        for s_id, s_name in subjects.items():
            if s_id in st.session_state['data']:
                df = st.session_state['data'][s_id]
                d = pd.to_numeric(df["Duration (Hours)"], errors='coerce').sum()
                dn = pd.to_numeric(df["Hours Completed"], errors='coerce').sum()
                g_dur += d
                g_done += dn
                s_list.append({"Subject": s_name, "Total": d, "Done": dn, "Progress": (dn/d*100) if d>0 else 0})
        
        g_pct = (g_done/g_dur*100) if g_dur>0 else 0
        group_stats[g_name] = {
            "duration": g_dur,
            "done": g_done,
            "pct": g_pct,
            "subjects": s_list
        }
        
        total_avg_pct_sum += g_pct
        group_count += 1

    # Overall Average
    overall_progress = (total_avg_pct_sum / group_count) if group_count > 0 else 0
    
    # --- UI LAYOUT ---
    
    # Top: Grand Total
    st.subheader("🎓 Overall Progress")
    st.caption(f"Average of {group_count} Group(s)")
    
    c1, c2 = st.columns([1, 3])
    c1.metric("Total Completion", f"{overall_progress:.2f}%")
    c2.progress(overall_progress/100)
    
    st.markdown("---")
    
    # Dynamic Group Rendering (2 cols per row)
    
    group_names = list(group_stats.keys())
    
    # Iterate in chunks of 2 for grid layout
    for i in range(0, len(group_names), 2):
        cols = st.columns(2)
        
        # 1st in pair
        g1 = group_names[i]
        d1 = group_stats[g1]
        
        with cols[0]:
            st.subheader(f"🔹 {g1}")
            st.metric("Progress", f"{d1['pct']:.2f}%", help=f"{d1['done']:.1f} / {d1['duration']:.1f} Hours")
            st.progress(d1['pct']/100)
            
            st.dataframe(
                pd.DataFrame(d1['subjects']),
                column_config={
                    "Total": st.column_config.NumberColumn(format="%.2f"),
                    "Done": st.column_config.NumberColumn(format="%.2f"),
                    "Progress": st.column_config.ProgressColumn(format="%.1f%%", min_value=0, max_value=100)
                },
                hide_index=True,
                use_container_width=True
            )
            
        # 2nd in pair (if exists)
        if i + 1 < len(group_names):
            g2 = group_names[i+1]
            d2 = group_stats[g2]
            with cols[1]:
                st.subheader(f"🔸 {g2}")
                st.metric("Progress", f"{d2['pct']:.2f}%", help=f"{d2['done']:.1f} / {d2['duration']:.1f} Hours")
                st.progress(d2['pct']/100)
                
                st.dataframe(
                    pd.DataFrame(d2['subjects']),
                    column_config={
                        "Total": st.column_config.NumberColumn(format="%.2f"),
                        "Done": st.column_config.NumberColumn(format="%.2f"),
                        "Progress": st.column_config.ProgressColumn(format="%.1f%%", min_value=0, max_value=100)
                    },
                    hide_index=True,
                    use_container_width=True
                )
        
        st.markdown("---")

if __name__ == "__main__":
    main()
