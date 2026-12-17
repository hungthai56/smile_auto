# Smile Auto — direct receiving recovery

Windows Win32 / twinBASIC. Existing 32-bit ODBC AMACC and SMILE_BO only. Unicode UI, TCVN3 compatibility, PDF parsing, PO lookup and editable receipt preview remain. Credential Manager remembers the authorized SQL connection on the current Windows profile.

## Development status

The experimental native UI automation route has been removed. The target is standalone SQL receiving; original Smile need not be running. The current application still only reads SQL. There is no working create-voucher button and no release claiming otherwise.

`recovery/direct_receipt_sql.py` contains parameterized SQL statement builders based on the recovered native SaveHeader and receiving-item insert/delete paths. It does not execute statements. Native operator authentication, numbering configuration, period, full field values, InvTrnInfo branch and server-side calculation procedure definitions still require recovery before the writer can be wired into the application. No database/table creation, no local voucher storage, no automatic posting. Do not execute isolated builders against production.

## Existing development setup

Run SETUP_PDF_ENGINE.bat once in VB6_Automation_Preview. Import SmileBO_Automation_Preview.vbp in twinBASIC Win32. The code has not been compiled or run against a live Windows/SQL instance in this development environment. Keep actual database exports, credentials and PO documents out of GitHub.

## Direct transaction core

`recovery/receipt_transaction.py` implements parameterized header/invoice/detail inserts, SQL-generated identities, optional InvTrnInfo, scoped PO row locks and ReceivedQty updates, and field-by-field readback, all on a dedicated SQL transaction. Default is rollback, not a production test (SQL identities and trigger effects may still be observable). The explicit commit API is for development only: the concrete NativeRules policy for Smile authentication, numbering, period/status, stock/unit, tax/FX, finish flags and native calculation procedures has not been recovered. No app entry point invokes this engine. Do not run it against production using fixture rules or assume a rollback is a substitute for a safe test environment.

`recovery/native_context.py` reads the native GlobPara INVPeriod and JType numbering configuration, and can query metadata for UpdateReceivingHeader1 and sp_UpdateAmounttmpReceivingHeader. It does not allocate voucher numbers or read passwords. The JType fields and period key were identified in SMILEINV.dll; actual configuration values and branching remain unverified.

Local verification: 16 Python unit tests passed against synthetic cursor/connection objects, covering transaction flow, rollback, duplicate numbering, fully received PO, readback mismatch, missing rules and uncertain commit; all 86 mapped header/invoice/detail columns were compared with the supplied SQL schema. No live SQL execution or Windows compile. Run `python -m unittest discover -s recovery` for these development tests. The former UI automation route remains removed.

## Native numbering and receiving totals recovery

The normal numbering path at SMILEINV.dll 0x111F24D0 (receiving call at 0x112DE61A) expands VoucherInit date placeholders, enforces a minimum three-digit suffix, scans 11 native MAX queries, applies month/year reset scope and formats the next suffix. The LastVoucher numeric read is discarded in this branch (0x111F29A3). `recovery/native_numbering.py` implements the restricted ordinary single-database branch as a candidate calculator; the special SR global flag, actual JType selection and database routing must be verified first. It never reserves a number or mutates the database. Its MAX query helper requires explicit verified branch/routing and a caller-owned transaction. Sequence overflow or unsupported templates fail closed.

`recovery/native_amounts.py` reconstructs the 18 header aggregate field pairs from SQL fragments referenced at 0x113B1081 and 0x112CE221. All pairs match the exported schema; added HotelID scope and exact-decimal readback. This does not replace the unrecovered server calculation routines or resolve line-level tax/FX and rounding. No app writer is enabled. All 32 local Python tests passed (16 new tests); synthetic data only, no live SQL or Windows compile. The production button is still not ready; native authentication, actual configuration, line mapping, finish/reversal and procedure behavior remain required. No UI automation, extra database or automatic posting.
