import unittest
from native_context import *
class Cursor:
    def __init__(self,period='202612',defs=None):
        self.period=period; self.defs=defs if defs is not None else [('FIXTURE','SR',1,'X',5,0,1,0)]
    def execute(self,q,*args):self.q=q;self.args=args
    def fetchall(self):
        if 'GlobPara' in self.q:return [(self.period,)]
        return self.defs
class ContextTests(unittest.TestCase):
    def test_config(self):
        c=load_numbering_context(Cursor(),'FIXTURE');self.assertEqual(c.period,202612);self.assertEqual(c.voucher_type,'SR')
    def test_period_invalid(self):
        with self.assertRaises(ContextError):load_numbering_context(Cursor('202613'),'FIXTURE')
    def test_ambiguous(self):
        c=Cursor();c.defs*=2
        with self.assertRaises(ContextError):load_numbering_context(c,'FIXTURE')
    def test_missing(self):
        with self.assertRaises(ContextError):load_numbering_context(Cursor(defs=[]),'FIXTURE')
if __name__=='__main__':unittest.main()
