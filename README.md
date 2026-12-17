# Smile Auto v0.9.18

Uses existing 32-bit System DSN AMACC / SMILE_BO. No additional database, tables, SQL writes or local trial files.

Startup attempts connection with the installed DSN's authentication settings. If exactly one valid HotelID exists in tmpPO it loads the receipt list. Multiple hotel codes require explicit selection. The actual PO hotel is still checked. If the DSN does not supply authentication, the Ket noi fallback accepts an authorized SQL read-only account once per session; DSN and database are fixed. No passwords saved. SQL connectivity is NOT native Smile login.

Native Smile authentication and permissions remain unverified. Do not enter a Smile password in the SQL password field unless it is also an authorized SQL login. No simulated successful login or PUser impersonation.

PDF processing and editable receipt review remain. The editor validates dates and fields in memory; closing discards changes. Local save/load/delete and the experimental description write probe were removed. No new voucher creation yet.

tools/inspect_smile_auth_metadata.sql is a SELECT-only metadata discovery script; no password values or stored procedure definitions. tools/receiving_snapshot.sql reads relevant PO/receipt records before and after a normal authorized operation in original Smile on SMILE_BO. Native SQL tracing may still be required to establish numbering, receipt creation, permission and reversal logic. Keep all real outputs private, never commit hotel data or credentials.

Run SETUP_PDF_ENGINE.bat once and import the VBP into twinBASIC Win32. Reimport after git pull. Windows compilation/live ODBC not verified here.
