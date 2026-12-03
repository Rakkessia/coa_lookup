# ARK Hospitality — Chart of Accounts Lookup & AP Coding App (Python)

## Features
- **Direct Excel & CSV Support:** Upload `COA DICTIONARY_08172026.xlsx` (or any multi-tab property COA workbook) directly in the sidebar and switch between property tabs.
- **Multi-Keyword Search:** Search across GL codes, account names, definitions, and invoice item examples (e.g., `dishmachine rental`, `Ecolab`, `50210`, `kitchen equipment`).
- **Department & Group Filters:** Filter by Account Type, Main Group, Department (`Sub Group 1`), Category (`Sub Group 2`), and Status.
- **One-Click Copy & CSV Export:** Copy GL codes directly for M3 / Inn-Flow entry or export filtered results.
- **Team Coding Rules:** Pin vendor-specific coding rules (stored in `team_coding_notes.json`) right onto matching GL account cards.

## Quick Start (Run Locally or on Internal Server)
1. Install Python dependencies:
   ```bash
   pip install -r requirements.txt
   ```
2. Launch the app:
   ```bash
   streamlit run coa_lookup_app.py
   ```
3. Open the local or network URL shown in your terminal (e.g., `http://localhost:8501`) and upload `COA DICTIONARY_08172026.xlsx` in the left sidebar.

## Sharing with Your Team
- **Option A (Shared Local Network):** Run `streamlit run coa_lookup_app.py --server.address 0.0.0.0` on a shared office machine so teammates can open `http://<machine-ip>:8501` in Chrome.
- **Option B (Cloud Hosting):** Deploy `coa_lookup_app.py` and `requirements.txt` to Streamlit Community Cloud or an internal container with password protection.
