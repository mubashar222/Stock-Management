PostgreSQL migration candidate (fresh database only)
1. Keep the original GitHub repository and database backups.
2. In Streamlit Secrets keep DATABASE_URL and add ADMIN_SETUP_KEY = "your-long-random-private-setup-key". Choose your own unique secret. Never commit secrets.
3. Replace the five existing files with those in this ZIP and add db_config.py. Main file remains app.py. Prefer a private test deployment before production.
4. On first launch enter the setup key and create your new Admin username and password. No old accounts are imported.
5. Verify login, add a warehouse user, reboot, and verify both accounts. Test stock in/out, transfers, requests, aging, expenses and imports before entering real data.
6. The old SQLite database is not used by these files. No data is migrated. Do not delete backups until verification is complete.
Validation: Python syntax compilation only and sample SQL translation checks. No live PostgreSQL integration test was possible in this environment. This is a migration candidate, not a verified production release.
