import streamlit as st
import pandas as pd
import json
import os

st.set_page_config(
    page_title="ARK Hospitality | COA Lookup & Coding Assistant",
    page_icon="🏨",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom styling
st.markdown("""
<style>
    .main-header {
        font-size: 1.8rem;
        font-weight: 700;
        color: #1E3A5F;
        margin-bottom: 0.2rem;
    }
    .sub-header {
        font-size: 0.95rem;
        color: #5A6A85;
        margin-bottom: 1.5rem;
    }
    .gl-badge {
        background-color: #1E3A5F;
        color: #FFFFFF;
        padding: 4px 10px;
        border-radius: 6px;
        font-family: monospace;
        font-weight: 700;
        font-size: 1.05rem;
    }
    .dept-tag {
        background-color: #E8F0FE;
        color: #1967D2;
        padding: 2px 8px;
        border-radius: 12px;
        font-size: 0.8rem;
        font-weight: 600;
    }
    .status-active {
        background-color: #E6F4EA;
        color: #137333;
        padding: 2px 8px;
        border-radius: 12px;
        font-size: 0.8rem;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

NOTES_FILE = "team_coding_notes.json"

def load_notes():
    if os.path.exists(NOTES_FILE):
        with open(NOTES_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {
        "50210": "Rooms Equipment Rental: Use only for sporadic Rooms equipment or temporary replacements. For F&B/Breakfast dishmachine rentals (e.g., Ecolab OMEGA5E), check F&B Equipment Rental and split Eqp. Property Tax / Sales Tax per property rules.",
        "50140": "Complimentary Breakfast: Food, beverage, coffee, and disposable breakfast supplies only (not equipment rental or chemicals)."
    }

def save_notes(notes):
    with open(NOTES_FILE, "w", encoding="utf-8") as f:
        json.dump(notes, f, indent=2)

# Sample starter rows matching COA DICTIONARY_08172026.xlsx schema
SAMPLE_DATA = [
    {"COA": "50100", "COAName": "RMS - CLEANING SUPPLIES", "Account Type": "EXPENSE", "Main Group": "DEPARTMENTAL", "Sub Group 1": "ROOMS", "Sub Group 2": "OTHER", "Definitions and Examples": "The cost of products used in cleaning, sweeping, polishing, waxing and disinfection areas associated with the Rooms department.", "Status": "Active"},
    {"COA": "50140", "COAName": "RMS - COMPLIMENTARY BREAKFAST", "Account Type": "EXPENSE", "Main Group": "DEPARTMENTAL", "Sub Group 1": "ROOMS", "Sub Group 2": "OTHER", "Definitions and Examples": "Includes the cost of food and beverage breakfast items and related supplies provided complimentary to guest. This also includes complimentary coffee often offered in the hotel lobby.", "Status": "Active"},
    {"COA": "50160", "COAName": "RMS - CONTRACT SERVICES", "Account Type": "EXPENSE", "Main Group": "DEPARTMENTAL", "Sub Group 1": "ROOMS", "Sub Group 2": "OTHER", "Definitions and Examples": "Expenses for activities performed by outside contractors and professional service providers rather than by hotel employees.", "Status": "Active"},
    {"COA": "50210", "COAName": "RMS - EQUIPMENT RENTAL", "Account Type": "EXPENSE", "Main Group": "DEPARTMENTAL", "Sub Group 1": "ROOMS", "Sub Group 2": "OTHER", "Definitions and Examples": "The costs of renting any type of equipment that may be used either sporadically in the Rooms department or as a replacement for equipment temporarily out of service. Equipment lease payments made under a qualified operating lease are recorded under the Rent section of Nonoperating Income & Expense.", "Status": "Active"},
    {"COA": "50230", "COAName": "RMS - GUEST SUPPLIES", "Account Type": "EXPENSE", "Main Group": "DEPARTMENTAL", "Sub Group 1": "ROOMS", "Sub Group 2": "OTHER", "Definitions and Examples": "The cost of consumable supplies and amenities provided for guests in the guest room, such as soaps, shampoos, lotions, toilet tissue, shower caps and writing materials.", "Status": "Active"},
    {"COA": "50300", "COAName": "RMS - OPERATING SUPPLIES", "Account Type": "EXPENSE", "Main Group": "DEPARTMENTAL", "Sub Group 1": "ROOMS", "Sub Group 2": "OTHER", "Definitions and Examples": "The cost of items needed to operate the Rooms department that are not included in the descriptions of specific supply accounts. Examples are alarm clocks, irons, keycards, do-not-disturb signs, ice buckets, drinking glasses and all general office supplies.", "Status": "Active"},
    {"COA": "51000", "COAName": "F&B - COST OF FOOD", "Account Type": "EXPENSE", "Main Group": "DEPARTMENTAL", "Sub Group 1": "FOOD & BEVERAGE", "Sub Group 2": "FOOD", "Definitions and Examples": "The cost of food served to guests in the Food & Beverage outlets, which includes cost of coffee, tea, milk, juice, sodas and other nonalcoholic beverages.", "Status": "Active"},
    {"COA": "64130", "COAName": "POM - HVAC", "Account Type": "EXPENSE", "Main Group": "UNDISTRIBUTED", "Sub Group 1": "PROPERTY OPERATION AND MAINTENANCE", "Sub Group 2": "OTHER", "Definitions and Examples": "The cost of repairing and maintaining heating, ventilation, and air conditioning equipment.", "Status": "Active"},
    {"COA": "64140", "COAName": "POM - KITCHEN EQUIPMENT", "Account Type": "EXPENSE", "Main Group": "UNDISTRIBUTED", "Sub Group 1": "PROPERTY OPERATION AND MAINTENANCE", "Sub Group 2": "OTHER", "Definitions and Examples": "The cost of repairing and maintaining kitchen equipment (such as dishmachines, ovens, coolers, and food prep equipment).", "Status": "Active"},
    {"COA": "64150", "COAName": "POM - LAUNDRY EQUIPMENT", "Account Type": "EXPENSE", "Main Group": "UNDISTRIBUTED", "Sub Group 1": "PROPERTY OPERATION AND MAINTENANCE", "Sub Group 2": "OTHER", "Definitions and Examples": "The cost of repairing and maintaining laundry washers, dryers, and folders.", "Status": "Active"},
]

@st.cache_data
def load_coa_excel(uploaded_file, sheet_name=None):
    xl = pd.ExcelFile(uploaded_file)
    target_sheet = sheet_name if sheet_name else xl.sheet_names[0]
    df = xl.parse(target_sheet)
    # Normalize column names
    df.columns = [str(c).strip() for c in df.columns]
    # Ensure COA is string without trailing .0
    if "COA" in df.columns:
        df["COA"] = df["COA"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    return df, xl.sheet_names

# Sidebar: File upload & Filters
with st.sidebar:
    st.header("📂 COA Data Source")
    uploaded_file = st.file_uploader(
        "Upload COA Spreadsheet (.xlsx / .csv)",
        type=["xlsx", "xls", "csv"],
        help="Upload COA DICTIONARY_08172026.xlsx or any property Chart of Accounts file."
    )

    if uploaded_file is not None:
        if uploaded_file.name.endswith(".csv"):
            df = pd.read_csv(uploaded_file)
            df.columns = [str(c).strip() for c in df.columns]
            if "COA" in df.columns:
                df["COA"] = df["COA"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
            sheet_names = ["CSV Data"]
        else:
            xl_temp = pd.ExcelFile(uploaded_file)
            selected_sheet = st.selectbox("Select Property / Dictionary Tab", xl_temp.sheet_names)
            df, sheet_names = load_coa_excel(uploaded_file, selected_sheet)
        st.success(f"Loaded {len(df):,} GL accounts")
    else:
        df = pd.DataFrame(SAMPLE_DATA)
        st.info("Showing starter preview. Upload `COA DICTIONARY_08172026.xlsx` above to load all accounts.")

    st.divider()
    st.header("🔍 Filters")

    for col_name, label in [
        ("Account Type", "Account Type"),
        ("Main Group", "Main Group"),
        ("Sub Group 1", "Department (Sub Group 1)"),
        ("Sub Group 2", "Category (Sub Group 2)"),
        ("Status", "Status"),
    ]:
        if col_name in df.columns:
            options = ["All"] + sorted(df[col_name].dropna().astype(str).unique().tolist())
            choice = st.selectbox(label, options, key=f"filter_{col_name}")
            if choice != "All":
                df = df[df[col_name].astype(str) == choice]

# Main Page Header
st.markdown('<div class="main-header">🏨 Chart of Accounts Lookup & AP Coding Tool</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">Search GL codes, definitions, invoice item examples, and team coding notes across M3 & Inn-Flow properties.</div>', unsafe_allow_html=True)

# Search Bar
col_search, col_mode = st.columns([4, 1])
with col_search:
    query = st.text_input(
        "Search by GL Code, Account Name, Vendor, or Invoice Description",
        placeholder="e.g., dishmachine rental, 50210, Ecolab, breakfast, kitchen equipment, HVAC..."
    )
with col_mode:
    match_all = st.checkbox("Match all words", value=True, help="When checked, results must contain every word typed in the search box.")

# Apply keyword search across all columns
filtered_df = df.copy()
if query.strip():
    keywords = [k.strip().lower() for k in query.split() if k.strip()]
    search_blob = filtered_df.fillna("").astype(str).agg(" ".join, axis=1).str.lower()
    if match_all:
        mask = pd.Series(True, index=filtered_df.index)
        for kw in keywords:
            mask &= search_blob.str.contains(kw, regex=False)
    else:
        mask = pd.Series(False, index=filtered_df.index)
        for kw in keywords:
            mask |= search_blob.str.contains(kw, regex=False)
    filtered_df = filtered_df[mask]

# Summary metrics
m1, m2, m3 = st.columns(3)
m1.metric("Matching GL Accounts", f"{len(filtered_df):,}")
if "Sub Group 1" in filtered_df.columns:
    m2.metric("Departments Shown", f"{filtered_df['Sub Group 1'].nunique()}")
if "Status" in filtered_df.columns:
    active_count = (filtered_df["Status"].astype(str).str.lower() == "active").sum()
    m3.metric("Active Accounts", f"{active_count:,}")

st.divider()

# Tabs for Table View vs Card + Team Notes View
tab_cards, tab_table, tab_notes = st.tabs(["📋 Detailed Coding Cards", "📊 Compact Table & Export", "📌 Team Coding Rules"])

notes_data = load_notes()

with tab_cards:
    if filtered_df.empty:
        st.warning("No matching GL accounts found. Try broader keywords or clear sidebar filters.")
    else:
        max_cards = st.slider("Cards to display per page", 10, 100, 25, step=5)
        for _, row in filtered_df.head(max_cards).iterrows():
            coa_code = str(row.get("COA", ""))
            coa_name = str(row.get("COAName", row.get("Account Name", "")))
            main_grp = str(row.get("Main Group", ""))
            sub1 = str(row.get("Sub Group 1", ""))
            sub2 = str(row.get("Sub Group 2", ""))
            status = str(row.get("Status", ""))
            definition = str(row.get("Definitions and Examples", row.get("Description", "")))

            with st.container(border=True):
                c1, c2 = st.columns([4, 1])
                with c1:
                    st.markdown(
                        f'<span class="gl-badge">{coa_code}</span> &nbsp; <strong>{coa_name}</strong> &nbsp; '
                        f'<span class="dept-tag">{sub1}</span> <span class="status-active">{status}</span>',
                        unsafe_allow_html=True
                    )
                    if main_grp or sub2:
                        st.caption(f"Group: {main_grp}  •  Sub-category: {sub2}")
                with c2:
                    st.code(coa_code, language=None)

                if definition and definition != "nan":
                    st.write(definition)

                if coa_code in notes_data:
                    st.info(f"**Team Rule:** {notes_data[coa_code]}")

with tab_table:
    st.dataframe(filtered_df, width='stretch', hide_index=True)
    csv_export = filtered_df.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="⬇️ Download Filtered Results (CSV)",
        data=csv_export,
        file_name="filtered_coa_lookup.csv",
        mime="text/csv"
    )

with tab_notes:
    st.subheader("Shared Team Coding Rules & Vendor Exceptions")
    st.write("Pin internal AP rules (e.g., Ecolab dishmachine rental vs. chemical splits, property tax handling, or M3 vs. Inn-Flow mappings) to specific GL codes.")

    with st.form("add_rule_form"):
        new_gl = st.text_input("GL Code (e.g., 50210)")
        new_note = st.text_area("Team Coding Note / Vendor Instruction")
        submitted = st.form_submit_button("Save Team Rule")
        if submitted and new_gl.strip() and new_note.strip():
            notes_data[new_gl.strip()] = new_note.strip()
            save_notes(notes_data)
            st.success(f"Saved rule for GL {new_gl.strip()}")
            st.rerun()

    for gl_key, rule_text in notes_data.items():
        with st.container(border=True):
            col_a, col_b = st.columns([5, 1])
            col_a.markdown(f"**GL `{gl_key}`** — {rule_text}")
            if col_b.button("Delete", key=f"del_{gl_key}"):
                del notes_data[gl_key]
                save_notes(notes_data)
                st.rerun()
