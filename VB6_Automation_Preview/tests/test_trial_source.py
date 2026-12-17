"""Static source contracts and a synthetic PDF-text parser test, not VB compilation."""
import re, sys, unittest
from decimal import Decimal
from pathlib import Path
P = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(P/'tools'))
import po_reader
F=(P/'frmReceiptTrial.frm').read_text()
A=(P/'frmAutoReceiving.frm').read_text()
class TrialSource(unittest.TestCase):
    def test_vbp_dependencies(self):
        text=(P/'SmileBO_Automation_Preview.vbp').read_text()
        for form in re.findall(r'^Form=(.*)$',text,re.M): self.assertTrue((P/form).is_file(),form)
        for mod in re.findall(r'^Module=.*; (.*)$',text,re.M): self.assertTrue((P/mod).is_file(),mod)
        self.assertIn('Form=frmReceiptTrial.frm',text)
    def test_controls(self):
        design, code = F.split('Attribute VB_Name',1)
        controls=set(re.findall(r'Begin VB\.\w+ (\w+)',design))
        for name in set(re.findall(r'\b(?:txt|lbl|cmd|lst)[A-Z]\w*\b',code)):
            self.assertIn(name.split('_')[0],controls)
        self.assertNotIn('Locked = -1',design.split('Begin VB.TextBox txtAmount')[1].split('   End')[0])
    def test_trial_uses_pdf_even_with_history(self):
        self.assertIn('cmdTrial.Enabled = True', A)
        self.assertIn('frmReceiptTrial.OpenTrial mData(i)', A)
        self.assertIn('lines = Split(d.RowsUnicode, vbCrLf)',F)
        self.assertIn('txtVDate.Text = d.OrderDate: txtIDate.Text = d.OrderDate', F)
        self.assertNotIn('AutoQtyValid', F)
    def test_no_sql_mutation(self):
        for x in (F,A): self.assertNotRegex(x, r'(?i)\b(INSERT INTO|UPDATE dbo|DELETE FROM|RCVUpdateGL|RCVLoadBack|BeginTrans|CommitTrans)\b')
        self.assertIn('LOCALAPPDATA',F)
        self.assertIn('SMILE_AUTO_LOCAL_TEST_V1',F)
        self.assertIn('fs.DeleteFile mSavedPath, False',F)
        self.assertIn('If MsgBox("Delete this LOCAL test file only?',F)
    def test_dates_and_amount(self):
        self.assertIn('ReceivingDate(txtVDate.Text)',F)
        self.assertIn('ReceivingDate(txtIDate.Text)',F)
        self.assertIn('AutoDescriptionGlyph(txtDesc.Text)',F)
        self.assertIn('derivedPrice = CDec(targetAmount / qty)',F)
        self.assertIn('CDec(qty) * CDec(validatedPrice) <> targetAmount',F)
        self.assertIn('total = total + ItemAmount(item)',F)
        self.assertEqual(Decimal('2.5')*Decimal('10000'),Decimal('25000'))
    def test_synthetic_po(self):
        text='''Purchase Order
Order No: 1,234 Ngày : 15/12/2026
To: Demo Vendor
Tel:
STT DVT Số Lượng Đơn Giá Thành Tiền Kho
Tên Hàng
1   Hàng mẫu   Kg   2,00   10.000   20.000   Kho mẫu
Total : 20.000
- Ngày giao : 16/12/2026'''
        data=po_reader.parse(text)
        self.assertEqual(data['order'],'1234')
        self.assertEqual(data['total'],20000)
        self.assertEqual(data['rows'][0]['name'],'Hàng mẫu')
    def test_clean_source(self):
        self.assertEqual(list(P.parent.rglob('*.txt')),[])
        self.assertTrue((P/'tools/requirements.in').is_file())
        self.assertIn('tools\\requirements.in',(P/'SETUP_PDF_ENGINE.bat').read_text())
if __name__=='__main__': unittest.main()
