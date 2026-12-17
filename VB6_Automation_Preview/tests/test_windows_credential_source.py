"""Static source checks only; actual Credential Manager / ADO requires Win32."""
import unittest
from pathlib import Path
P=Path(__file__).resolve().parents[1]
class CredentialSource(unittest.TestCase):
    def test_native_vault(self):
        s=(P/'modWindowsCredential.bas').read_text()
        self.assertIn('CredWriteW',s)
        self.assertIn('CredReadW',s)
        self.assertIn('CredDeleteW',s)
        self.assertIn('CRED_PERSIST_LOCAL_MACHINE As Long = 2',s)
        self.assertIn('LenB(c) <> 52',s)
        self.assertIn('c.BlobSize > 2560',s)
        self.assertNotIn('CreateTextFile',s)
        self.assertNotIn('SaveSetting',s)
    def test_binding_and_session(self):
        s=(P/'modWindowsCredential.bas').read_text()
        self.assertIn('StrComp(Mid$(meta, sep + 1), binding',s)
        self.assertIn('If ptr <> 0 Then CredFree ptr',s)
        q=(P/'modSQLSession.bas').read_text()
        self.assertIn('state = ReadSmileCredential',q)
        self.assertIn('StartSQLSession SmileDSN, SmileDB, hotel, False, user, password',q)
        self.assertIn('If rs.EOF Then Err.Raise',q)
    def test_save_after_connect_and_opt_in(self):
        s=(P/'frmPOLive.frm').read_text()
        self.assertIn('remember = (chkRemember.Value = 1',s)
        self.assertLess(s.index('StartSQLSession SmileDSN, SmileDB, Trim$'),s.index('If SaveSmileCredential'))
        self.assertIn('pass = ""',s)
        self.assertIn('ForgetSmileCredential',s)
        self.assertIn('TryStartRememberedSmile(reason)',(P/'frmListOfReceiving.frm').read_text())
        self.assertIn('Module=modWindowsCredential; modWindowsCredential.bas',(P/'SmileBO_Automation_Preview.vbp').read_text())
if __name__=='__main__': unittest.main()
