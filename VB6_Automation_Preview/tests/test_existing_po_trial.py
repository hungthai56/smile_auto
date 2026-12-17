"""Static guards for explicit existing-PO trials; not live SQL/Windows tests."""
import unittest
from pathlib import Path
P=Path(__file__).resolve().parents[1]
class ExistingPOTrial(unittest.TestCase):
    def test_opt_in(self):
        s=(P/'frmReceiptTrial.frm').read_text()
        self.assertIn('cmdNative.Enabled = True',s)
        self.assertIn('allowExisting = (mStatus = "EXISTING_HISTORY")',s)
        self.assertIn('mItems, allowExisting)',s)
    def test_history_and_new_identity(self):
        s=(P/'modNativeReceipt.bas').read_text()
        self.assertEqual(s.count('If Not allowExisting Then NoReceiptHistory cn, po'),2)
        self.assertIn('Optional ByVal allowExisting As Boolean = False',s)
        self.assertLess(s.index('Set beforeHeaders = HeaderIdentities'),s.index('rc = sh.Run'))
        self.assertIn('If Not beforeHeaders.Exists(candidate) Then',s)
        self.assertIn('If newLinked.Count = 0 Then',s)
        self.assertNotRegex(s,r'(?i)\b(INSERT INTO|UPDATE dbo|DELETE FROM)\b')
if __name__=='__main__': unittest.main()
