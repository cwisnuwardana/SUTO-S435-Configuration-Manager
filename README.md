# SUTO S435 Configuration Manager V1

Mobile-friendly internal web app / PWA prototype for S435 parameter records.

## Features
- Internal username/password login
- S435 unit register (serial, customer, site, location)
- Parameter entry grouped by the transcribed S435 menu sections
- Initial / After Troubleshooting / Periodic Check / Commissioning records
- Configuration history and comparison
- Excel export
- SQLite for local testing; PostgreSQL via DATABASE_URL for hosted deployment

## Run locally
1. Install Python 3.11+
2. `python -m venv .venv`
3. Activate the environment
4. `pip install -r requirements.txt`
5. Set environment variables:
   - `SECRET_KEY` = long random secret
   - `ADMIN_USERNAME` = admin username
   - `ADMIN_PASSWORD` = strong password (minimum 10 characters)
6. `python app.py`
7. Open `http://127.0.0.1:5000`

## Deploy for SUTO
Deploy to a company-approved hosting environment. Configure a managed PostgreSQL database and set `DATABASE_URL`, `SECRET_KEY`, `ADMIN_USERNAME`, and `ADMIN_PASSWORD` as protected environment variables. Enable HTTPS, backups, and access restrictions/VPN if required by SUTO IT.

## Important security and data notes
- This is a prototype starter, not yet approved for production.
- Do not use the shared engineering/menu password as an app login.
- Create individual user accounts and enforce strong unique passwords.
- Restrict hosting to SUTO internal users; use SSO/MFA and company-approved infrastructure before real deployment.
- Uploaded sensitive/customer data should only be stored after SUTO IT/security approval.
- The parameter names/options reflect the provided transcription; confirm menu spellings and duplicate calibration entries against the actual device/manual before production use.
- Empty parameter fields are allowed because not every value is available for every instrument.
