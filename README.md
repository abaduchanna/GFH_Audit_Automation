# GFH Audit Automation

PySide6 desktop app for GFH Telecom inventory audits: pulls B2B/GFH portal data,
tracks per-store audit status and variances, runs the audit scheduler, and
reports to WhatsApp groups (Web or Desktop mode, with OCR reply monitoring).

## Files

| File | Purpose |
|------|---------|
| `GFH_Audit_Automation.py` | The app (Qt / PySide6) |
| `GFH_Audit_Automation.spec` | PyInstaller build (onefile + splash) |
| `boot_splash_qt.py` | Branded boot splash with a live loading bar |
| `header_manager_qt.py`, `theme_manager_qt.py`, `native_titlebar_qt.py` | Shared UI chrome |
| `GFH_Audit_Automation.ico` | App icon |

## Build

Every push to `main` builds `GFH_Audit_Automation.exe` on GitHub Actions and
publishes a **GFH Build N** release. Locally: `pyinstaller GFH_Audit_Automation.spec`.

## Tests

`python -m pytest -q`
