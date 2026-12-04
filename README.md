# Z-Vault (GR)
CSV/XLSX postback file → user names from admin → Earned / Rejected / Net per name → Excel report.

Windows desktop app. GitHub Actions builds the `ZVault-GR-Setup.exe` installer.

- `desktop.py`, `web/` — app and UI
- `engine.py`, `core.py`, `admin_client.py` — calculation and admin connection
- `installer.iss` — Windows installer
