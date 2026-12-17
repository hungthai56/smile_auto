# Smile Auto — direct receiving recovery

Windows Win32 / twinBASIC. Existing 32-bit ODBC AMACC and SMILE_BO only. Unicode UI, TCVN3 compatibility, PDF parsing, PO lookup and editable receipt preview remain. Credential Manager remembers the authorized SQL connection on the current Windows profile.

## Development status

The experimental native UI automation route has been removed. The target is standalone SQL receiving; original Smile need not be running. The current application still only reads SQL. There is no working create-voucher button and no release claiming otherwise.

`recovery/direct_receipt_sql.py` contains parameterized SQL statement builders based on the recovered native SaveHeader and receiving-item insert/delete paths. It does not execute statements. Native operator authentication, numbering configuration, period, full field values, InvTrnInfo branch and server-side calculation procedure definitions still require recovery before the writer can be wired into the application. No database/table creation, no local voucher storage, no automatic posting. Do not execute isolated builders against production.

## Existing development setup

Run SETUP_PDF_ENGINE.bat once in VB6_Automation_Preview. Import SmileBO_Automation_Preview.vbp in twinBASIC Win32. The code has not been compiled or run against a live Windows/SQL instance in this development environment. Keep actual database exports, credentials and PO documents out of GitHub.
