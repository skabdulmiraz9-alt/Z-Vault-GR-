# Z-Vault (GR)
CSV/XLSX postback ফাইল → admin থেকে ইউজারের নাম → নাম অনুযায়ী Earned / Rejected / Net হিসাব → Excel রিপোর্ট।

Windows ডেস্কটপ অ্যাপ। GitHub Actions এ `ZVault-GR-Setup.exe` ইনস্টলার বানায়।

- `desktop.py`, `web/` — অ্যাপ ও ডিজাইন
- `engine.py`, `core.py`, `admin_client.py` — হিসাব ও admin সংযোগ
- `installer.iss` — Windows ইনস্টলার
