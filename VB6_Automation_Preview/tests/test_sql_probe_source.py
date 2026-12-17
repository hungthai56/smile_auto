"""Static guards for the isolated SQL description probe; not Windows/SQL execution tests."""
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]

class SQLProbeTests(unittest.TestCase):
    def test_guard_and_write_scope(self):
        s = (ROOT / "modReceiptSQLProbe.bas").read_text()
        self.assertIn("If Not SessionTestWrite()", s)
        self.assertIn("DB_NAME()=N'SMILE_BO_TEST'", s)
        self.assertEqual(s.count("UPDATE dbo."), 1)
        self.assertIn("UPDATE dbo.tmpReceivingHeader SET VDesc=", s)
        self.assertNotIn("INSERT INTO", s)
        self.assertNotIn("DELETE FROM", s)
    def test_transaction_and_readback(self):
        s = (ROOT / "modReceiptSQLProbe.bas").read_text()
        self.assertLess(s.index("cn.BeginTrans"), s.index("UPDATE dbo."))
        self.assertLess(s.index("TCVN3 readback mismatch"), s.index("cn.CommitTrans"))
        self.assertIn("cn.RollbackTrans", s)
        self.assertIn("COMMITTED + SQL READBACK MATCH", s)
    def test_explicit_opt_in(self):
        s = (ROOT / "frmPOLive.frm").read_text()
        self.assertIn('vbDefaultButton2', s)
        self.assertIn('SMILE_BO_TEST', s)
        self.assertIn('pass, testWrite)', s)
        s = (ROOT / "modPOLiveRead.bas").read_text()
        self.assertIn('Optional ByVal testWrite As Boolean = False', s)
        self.assertIn('cn.Mode = 1', s)
        self.assertIn('cn.Mode = 3', s)

if __name__ == "__main__":
    unittest.main()
