# Smile Auto v0.9.17 - real SQL description probe

Normal production connections remain read-only. The editable local trial remains available. This increment does NOT create a receiving voucher and does not implement full receiving writes.

## Real test on a restored copy

1. Restore a separate, isolated copy of the database named **SMILE_BO_TEST**. Never overwrite SMILE_BO. Configure a test DSN and SQL account with access only to the restored copy (SELECT and UPDATE of dbo.tmpReceivingHeader.VDesc). Do not connect the production Smile client to the test copy during normal work.
2. Import the updated VBP into twinBASIC Win32. Connect to the test DSN, database SMILE_BO_TEST, and the correct HotelID. Explicitly confirm the test write prompt.
3. Choose an existing PO with exactly one temporary voucher and no official receipt history. Open the editable receipt form. Change the description only (make it different), then click **Test SQL (description)**.
4. The app checks database, hotel, unique voucher and PO scope, updates VDesc in a transaction, verifies the raw TCVN3 value, commits and reads again. It displays voucher number and VSeq. Open the test copy in the original Smile BO and compare the description, or reconnect read-only and inspect the same voucher.
5. No change to dates, quantities, prices, warehouse, invoice or PO counters is committed by the probe. No voucher is created or posted. A failed write/verification before commit attempts rollback; if commit outcome is unclear, inspect the test DB before retrying.

Windows/twinBASIC compilation and actual SQL execution still require testing. No internal data or credentials are stored here.

For recovery of the new-voucher operation, `VB6_Automation_Preview/tools/receiving_snapshot.sql` is a read-only helper for capturing the relevant PO and receipt rows before/after one native receiving operation on the test copy. It does not capture every possible side effect; native statement tracing and further verification are still required before implementing full creation.
