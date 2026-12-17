# Smile Auto v0.9.19

Uses the existing Win32 ODBC System DSN AMACC / SMILE_BO. No additional database, tables, SQL writes or local voucher files.

## One-time SQL connection setup
Open the app. It first tries the remembered authorized SQL connection, otherwise the installed DSN. If unavailable, click Ket noi, select the correct HotelID, enter the authorized SELECT-only SQL user/password, confirm authorized access, and check "Remember SQL connection on this Windows account". Click Connect SQL. Only after SQL/database/hotel verification succeeds is the credential saved in Windows Credential Manager (Generic Credentials, SmileAuto/AMACC/SMILE_BO). If saving fails, the current connection remains usable and the reason is displayed. Do not use a privileged SQL admin account for routine access.

On later starts the same Windows user on the same PC can connect without re-entering SQL credentials. Saved credentials are checked against the Win32 DSN Server/Driver registry settings and HotelID; changed settings or failed login require reconfiguration. The vault is not an application-level access boundary against other processes running as that Windows user. Use separate Windows profiles and least-privilege SQL accounts. No password is stored in source, GitHub, registry settings or text files. To forget the credential, remove SmileAuto/AMACC/SMILE_BO via Windows Credential Manager > Windows Credentials > Generic Credentials (or use Forget saved connection in the fallback dialog). Disconnect/restart after removal.

Native Smile operator authentication and permissions (e.g. AC1) remain unverified. SQL credentials are not Smile credentials. No simulated successful Smile login, no PUser impersonation.

PDF processing and editable receipt review remain; changes are in memory and discarded on close. No new voucher creation yet. tools/inspect_smile_auth_metadata.sql returns metadata only for native login discovery. tools/receiving_snapshot.sql is a read-only helper for capturing native receiving changes. Keep real output private.

Run SETUP_PDF_ENGINE.bat once and import the VBP into twinBASIC Win32. Reimport after git pull. Static checks only; Windows compilation and actual credential persistence/ODBC are not verified here.
