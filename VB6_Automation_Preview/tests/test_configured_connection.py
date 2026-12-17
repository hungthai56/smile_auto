"""Static source contracts; not a twinBASIC compile or live ODBC test."""
from pathlib import Path
import unittest
P=Path(__file__).resolve().parents[1]
class ConfiguredConnection(unittest.TestCase):
    def test_dsn(self):
        s=(P/'modSQLSession.bas').read_text()
        self.assertIn('SmileDSN As String = "SmileLocal"',s)
        self.assertIn('SmileDB As String = "SMILE_BO"',s)
        self.assertIn('OpenPOReadConnection(SmileDSN, SmileDB, False, "", "", True)',s)
        self.assertIn('Multiple HotelID values',s)
        self.assertIn('cn.Mode = 1',(P/'modPOLiveRead.bas').read_text())
    def test_probe_removed(self):
        self.assertFalse((P/'modReceiptSQLProbe.bas').exists())
        self.assertNotIn('modReceiptSQLProbe',(P/'SmileBO_Automation_Preview.vbp').read_text())
        for f in list(P.glob('*.bas'))+list(P.glob('*.frm')):
            self.assertNotIn('SMILE_BO_TEST',f.read_text(),f.name)
            self.assertNotIn('SessionTestWrite()',f.read_text(),f.name)
if __name__=='__main__': unittest.main()
