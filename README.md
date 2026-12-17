# Smile Auto v0.9.16

Active Win32 twinBASIC / VB6-compatible receiving project. SQL is read only. The new **Phieu thu / Chinh sua** action opens a local simulator for a parsed PDF, including PO with existing receiving history. It does not create a voucher in Smile BO. The simulator edits voucher/invoice dates, description, invoice series/number, warehouse, unit, quantity and unit price. Line amounts and total before tax recalculate. A directly edited line amount recalculates the unit price on apply/save if the result is exact at the supported five-decimal precision. Save/load/delete apply only to the local trial file under `%LOCALAPPDATA%\SmileAutoTrial`. The typed warehouse is not validated against the SQL warehouse master. No automatic posting.

1. Run `VB6_Automation_Preview/SETUP_PDF_ENGINE.bat`.
2. Import `VB6_Automation_Preview/SmileBO_Automation_Preview.vbp` in twinBASIC Win32. Save the imported project in the same folder; reimport after pulling updated VBP source.
3. Connect to the correct hotel using a SELECT-only account, choose PDF, and open the trial editor.

The legacy placeholder forms are retained because the VBP references them. No original binaries, database exports, real PO fixtures or old reports are included. Windows compilation still requires validation. Do not use this release for real receiving or accounting writes.
