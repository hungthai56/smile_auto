import unittest
from decimal import Decimal as D
from native_amounts import *

class AmountTests(unittest.TestCase):
    def test_aggregate(self):
        a=dict.fromkeys((src for _,src in TOTALS),None);b=a.copy()
        a.update(subAmount=D('200000'),SubAmountVN=D('200000'),TaTolAmount=D('216000'),TotalAmountVN=D('216000'),Tax4Amount=D('16000'),Tax4AmountVN=D('16000'))
        b.update(subAmount=D('612000'),SubAmountVN=D('612000'),TaTolAmount=D('612000'),TotalAmountVN=D('612000'))
        totals=aggregate_details([a,b]);self.assertEqual(totals['TotalAmountVN'],D('828000'));self.assertEqual(totals['Tax4Amount'],D('16000'));self.assertEqual(totals['Discount'],D(0))
    def test_missing_column(self):
        with self.assertRaises(AmountError):aggregate_details([{}])
    def test_empty(self):
        with self.assertRaises(AmountError):aggregate_details([])
    def test_float_rejected(self):
        a=dict.fromkeys((src for _,src in TOTALS),None);a['subAmount']=1.5
        with self.assertRaises(AmountError):aggregate_details([a])
    def test_scoped_sql(self):
        sql,args=scoped_aggregate_statement('FIXTURE',42)
        self.assertEqual(args,('FIXTURE',42,'FIXTURE',42))
        self.assertIn('SUM([TaTolAmount])',sql);self.assertIn('SUM([TotalAmountVN])',sql)
        self.assertEqual(sql.count('HotelID=?'),2);self.assertNotIn('FIXTURE',sql)
    def test_readback(self):
        a=dict.fromkeys((src for _,src in TOTALS),D(0))
        class Cursor:
            def execute(self,*args):pass
            def fetchall(self):return [tuple(D(0) for _ in TOTALS)]
        self.assertEqual(verify_header_amounts(Cursor(),'FIXTURE',42,[a]),aggregate_details([a]))
        a['Tax4Amount']=D(1)
        with self.assertRaises(AmountError):verify_header_amounts(Cursor(),'FIXTURE',42,[a])
if __name__=='__main__':unittest.main()
