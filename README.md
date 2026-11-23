# SHAFAY TEX — Stock Management (Variant & Lot Edition)

## What is included

- One main product can have many variants (e.g. LPG > L10, L20, L25).
- Each variant can have many lot numbers, with stock separated **per warehouse**.
- Stock In adds to the exact matching lot; repeated receipts into the same lot increase its balance.
- Stock Out can only issue from the selected warehouse + product + variant + lot. Zero-stock lots remain visible but cannot be issued.
- Stock Transfer creates a **PENDING** request. Only an Admin can approve or reject it. On approval, Stock Out from the source and Stock In to the destination are posted together in one database transaction.
- Lot-wise stock adjustments, Stock History, and Product/Variant/Lot reports.
- Customer and Supplier NTN/STN, Excel template/import/export.
- Existing stock Excel import is replaced by a variant/lot-aware Stock In Excel import.

## IMPORTANT — Data and backups

This ZIP contains a **fresh local SQLite database**. The original uploaded database has **not** been modified. Its dummy products, transactions, customers, suppliers, petty cash, and audit logs are **not included** in the fresh database. The existing warehouse records and login user accounts were preserved so you can sign in with your current credentials.

Before replacing any existing project folder, make a backup. **Do not copy only `app.py`: keep `app.py`, `inventory_core.py`, and `stock_management.db` together.**

The app checks for old stock movements that lack variant/lot IDs. If it detects them, it stops instead of mixing legacy inventory with the new lot inventory.

## Run on Windows / VS Code

1. Extract the ZIP into a **new** folder (do not overwrite your old folder).
2. Open the extracted folder in VS Code.
3. Open **Terminal > New Terminal**.
4. Run:

   ```powershell
   python -m pip install -r requirements.txt
   python -m streamlit run app.py
   ```

5. Open the URL shown by Streamlit (usually `http://localhost:8501`).
6. Log in using the **existing** account credentials from your previous Stock Management app.
7. In **Products**, create the main product and first variant. Add other variants. Assign the product to warehouses.
8. Add a supplier under **Suppliers**, then enter **Stock In** with the variant and lot number.
9. For a warehouse transfer, submit a request under **Stock Transfer**; Admin approves it in the same page's **Admin Approval Center**.

## Deployment / Neon PostgreSQL

**This package is the SQLite/local testing version. It is NOT yet connected to Neon PostgreSQL and is not production-deployment-ready.** PostgreSQL conversion and deployment must be handled separately. Never share your Neon connection string in chat, and never commit the included database or private credentials to a public GitHub repository.

## Testing

`python test_inventory.py` runs core database tests using a temporary copy of the fresh database; it does not change your real database.
