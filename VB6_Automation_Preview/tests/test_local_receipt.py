"""Static contracts for isolated local SQL persistence; no live DB or Windows tests."""
from pathlib import Path
import re
import unittest
P=Path(__file__).resolve().parents[1]
S=(P/'modLocalReceiptTrial.bas').read_text()
F=(P/'frmReceiptTrial.frm').read_text()
class LocalReceiptTests(unittest.TestCase):
    def test_local_guards(self):
        self.assertIn('SmileDSN As String = "SmileLocal"',(P/'modSQLSession.bas').read_text())
        self.assertIn('RequireLocalTrialServer cn',(P/'modPOLiveRead.bas').read_text())
        self.assertIn('RequireLocalTrialServer cn',S)
        self.assertIn("SERVERPROPERTY('MachineName')",S)
        self.assertIn("SERVERPROPERTY('InstanceName')",S)
        self.assertIn('SmileAuto/SmileLocal/SMILE_BO',(P/'modWindowsCredential.bas').read_text())
    def test_writes_with_transaction(self):
        for token in ('INSERT INTO dbo.tmpReceivingHeader','INSERT INTO dbo.ReceivingInvoice','INSERT INTO dbo.tmpReceivingDetail','BEGIN TRANSACTION','COMMIT TRANSACTION','ROLLBACK TRANSACTION'):
            self.assertIn(token,S)
        self.assertLess(S.index('Not the local SQLEXPRESS instance'),S.index('INSERT INTO dbo.tmpReceivingHeader'))
        self.assertLess(S.index('Detail readback mismatch'),S.index('COMMIT TRANSACTION'))
        save, cleanup = S.split('Public Function DeleteLocalReceiptTrial', 1)
        self.assertNotRegex(save,r'(?i)\b(UPDATE dbo|DELETE FROM|RCVUpdateGL|RCVLoadBack)\b')
        self.assertNotRegex(cleanup,r'(?i)\b(UPDATE dbo|RCVUpdateGL|RCVLoadBack)\b')
        self.assertEqual(re.findall(r'DELETE FROM dbo\.(\w+)',cleanup), ['tmpReceivingDetail','ReceivingInvoice','tmpReceivingHeader'])
        self.assertLess(cleanup.index('Not a uniquely marked local trial'),cleanup.index('DELETE FROM dbo.'))
        self.assertIn('Official receipt conflict',cleanup)
        self.assertIn('Deletion readback mismatch',cleanup)
        self.assertIn('Committed details readback mismatch',save)
    def test_editor_and_caption(self):
        self.assertIn('cmdSaveLocal_Click',F)
        self.assertIn('mSaveAttempted = True',F)
        self.assertIn('SaveLocalReceiptTrial(',F)
        self.assertIn('Module=modLocalReceiptTrial; modLocalReceiptTrial.bas',(P/'SmileBO_Automation_Preview.vbp').read_text())
        for m in re.finditer(r'DecodeUnicodeHex\("([^"]*)"\)',F):
            bytes.fromhex(m[1]).decode('utf-16-be')
if __name__=='__main__': unittest.main()
