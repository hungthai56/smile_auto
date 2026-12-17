import unittest
from native_numbering import *

class Cursor:
    def __init__(self):self.calls=[]
    def execute(self,sql,*args):self.calls.append((sql,args))
    def fetchall(self):return [(None,)]

class NativeNumberingTests(unittest.TestCase):
    def test_expansion_and_minimum(self):
        p=expand_pattern(202612,'SR{YY}{MM}-',0,1,0)
        self.assertEqual((p.prefix,p.width,p.like),('SR2612-',3,'SR2612-[0-9][0-9][0-9]'))
        self.assertEqual(next_candidate(p,[None]*len(SOURCES)),'SR2612-001')
    def test_all_sources(self):
        p=expand_pattern(202612,'SR{YY}{MM}-',10,1,0)
        n=[None]*len(SOURCES);n[4]='SR2612-253';n[5]='SR2612-254';n[-1]='SR2612-257'
        self.assertEqual(next_candidate(p,n),'SR2612-258')
    def test_year_placeholder(self):
        p=expand_pattern(202601,'SR{YYYY}{YY}{MM}-',15,0,1)
        self.assertEqual(p.prefix,'SR20262601-')
    def test_default(self):
        self.assertEqual(next_candidate(expand_pattern(202612,'',5,0,0),[None]*len(SOURCES)),'V0001')
    def test_overflow_and_bad_scope(self):
        p=expand_pattern(202612,'SR{YY}{MM}-',10,1,0)
        with self.assertRaises(NumberingError):next_candidate(p,[None])
        n=[None]*len(SOURCES);n[4]='SR2612-999'
        with self.assertRaises(NumberingError):next_candidate(p,n)
        n[4]='SR2612-01'
        with self.assertRaises(NumberingError):next_candidate(p,n)
    def test_invalid(self):
        for args in [(202613,'SR',5,1,0),(202612,'SR%',5,1,0),(202612,'SR',21,1,0),(202612,'SR',5,None,0)]:
            with self.subTest(args=args),self.assertRaises(NumberingError):expand_pattern(*args)
    def test_block_unverified(self):
        c=Cursor()
        with self.assertRaises(NumberingError):query_maxima(c,expand_pattern(202612,'SR',5,1,0))
        self.assertEqual(c.calls,[])
    def test_month_precedence_and_all_sources(self):
        c=Cursor();p=expand_pattern(202612,'SR',5,1,1)
        query_maxima(c,p,same_database_verified=True,ordinary_sr_verified=True)
        self.assertEqual(len(c.calls),11)
        for sql,args in c.calls:
            self.assertIn('UPDLOCK,HOLDLOCK',sql);self.assertNotIn('HotelID',sql);self.assertNotIn('BETWEEN',sql);self.assertEqual(args,(p.like,202612))
        self.assertIn('COALESCE(PaymentMode,0)=1',c.calls[-1][0])
    def test_year_filter(self):
        c=Cursor();p=expand_pattern(202612,'SR',5,0,1)
        query_maxima(c,p,same_database_verified=True,ordinary_sr_verified=True)
        self.assertTrue(all(a==(p.like,202601,202612) for _,a in c.calls))
    def test_no_reset(self):
        c=Cursor();p=expand_pattern(202612,'SR',5,0,0)
        query_maxima(c,p,same_database_verified=True,ordinary_sr_verified=True)
        self.assertTrue(all(a==(p.like,) for _,a in c.calls))

if __name__=='__main__':unittest.main()
