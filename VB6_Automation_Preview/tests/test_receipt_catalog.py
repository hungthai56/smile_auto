"""Static source checks; Windows/SQL runtime not exercised."""
import unittest
from pathlib import Path
P=Path(__file__).resolve().parents[1]
class CatalogSource(unittest.TestCase):
    def test_selects(self):
        s=(P/'modReceiptCatalog.bas').read_text()
        for token in ('dbo.Location','dbo.IUnitDef','dbo.ItemDef','HotelID=','i.IUnit1=u.UnitCode','i.IUnit2=u.UnitCode','If hit = 1'):
            self.assertIn(token,s)
        self.assertNotRegex(s,r'(?i)\b(INSERT INTO|UPDATE dbo|DELETE FROM)\b')
    def test_editor(self):
        s=(P/'frmReceiptTrial.frm').read_text()
        self.assertIn('Begin VB.ComboBox txtWarehouse',s)
        self.assertIn('Begin VB.ComboBox txtUnit',s)
        self.assertIn('LoadItemChoices item',s)
        self.assertIn('CatalogDisplay(mUnits',s)
        self.assertIn('Native voucher creation is not yet available',s)
if __name__=='__main__': unittest.main()
