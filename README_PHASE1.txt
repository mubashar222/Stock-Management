SHAFAY TEX Stock Management - Phase 1

Included:
- app.py: updated Streamlit application
- inventory_core.py: existing transactional inventory engine (unchanged)
- stock_management.db: supplied database, copied under the filename expected by app.py
- stock_management_backup_before_phase1.db: untouched backup of the supplied database

Run:
1. Extract this folder.
2. Open PowerShell in this folder.
3. Install dependencies if needed:
   python -m pip install streamlit pandas altair openpyxl
4. Start:
   python -m streamlit run app.py

Important:
- Keep app.py, inventory_core.py and stock_management.db in the same folder.
- Keep the backup file safe.
- Phase 1 updates the Stock Position report and Dashboard stock detail to show Variant Number and Lot Number.
- Existing database records were not edited by this update.
