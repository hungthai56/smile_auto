import unittest
from copy import deepcopy
from decimal import Decimal as D
from receipt_transaction import *


class FakeCursor:
    def __init__(self, conn):
        self.cn = conn
        self.description = None
        self.rows = []

    def execute(self, sql, *args):
        self.cn.log.append(sql)
        self.rows = []
        self.description = None
        s = self.cn.state
        if sql.startswith('SET XACT_ABORT'):
            return self
        if self.cn.fail and self.cn.fail in sql:
            raise RuntimeError('simulated DB failure')
        if sql == 'SELECT DB_NAME();':
            self.rows = [(self.cn.db,)]
        elif sql.startswith('SELECT COUNT(*) FROM dbo.tmpPO '):
            self.rows = [(1,)]
        elif sql.startswith('SELECT (SELECT COUNT(*)'):
            self.rows = [(self.cn.duplicate,)]
        elif sql.startswith('SELECT Qty,ReceivedQty,'):
            self.rows = [(D('2'), s['received'], False, False, 'ITEM01', 42)]
        elif 'INSERT INTO dbo.[' in sql:
            table = sql.split('INSERT INTO dbo.[')[1].split(']')[0]
            cols = sql.split('INSERT INTO dbo.[')[1].split('(',1)[1].split(')',1)[0].replace('[','').replace(']','').split(',')
            s[table] = dict(zip(cols,args))
            self.rows = [(100 if table == 'tmpReceivingHeader' else 200 if table == 'tmpReceivingDetail' else 1,)]
        elif 'UPDATE dbo.tmpPODtl' in sql:
            s['received'] += args[0]
            self.rows = [(1,)]
        elif sql.startswith('SELECT COUNT(*) FROM dbo.tmpReceivingDetail'):
            self.rows = [(1,)]
        elif sql.startswith('SELECT ReceivedQty'):
            self.rows = [(s['received'],)]
        elif sql.startswith('SELECT ['):
            col, tail = sql.removeprefix('SELECT ').split(' FROM dbo.[',1)
            table = tail.split(']')[0]
            keys = col.replace('[','').replace(']','').split(',')
            self.rows = [tuple(s[table][k] for k in keys)]
            if self.cn.mismatch and table == 'ReceivingInvoice':
                self.rows = [('BAD',)+self.rows[0][1:]]
        else:
            raise AssertionError(sql)
        self.description = [('value',)]
        return self

    def fetchall(self):
        return self.rows
    def nextset(self):
        self.description = None
        return None
    def close(self):
        pass


class FakeConnection:
    autocommit = False
    def __init__(self):
        self.state = {'received': D('0')}
        self.initial = deepcopy(self.state)
        self.log = []
        self.commits = self.rollbacks = self.duplicate = 0
        self.db = 'SMILE_BO'
        self.fail = self.mismatch = self.fail_commit = False
    def cursor(self):
        return FakeCursor(self)
    def rollback(self):
        self.rollbacks += 1
        self.state = deepcopy(self.initial)
    def commit(self):
        self.commits += 1
        if self.fail_commit:
            raise OSError('connection lost')


class FixtureRules:
    # Synthetic only: explicitly NOT an implementation of Smile authentication or rules.
    def resolve(self, cur, request):
        h = dict.fromkeys(HEADER, None)
        h.update(HotelID='TEST', VendorCode=42, ReceivedNonePO=0, PUser='FIXTURE', VNo='FIXTURE-1', VPeriod=202612)
        i = dict.fromkeys(set(INVOICE)-{'VSeq'}, None)
        i.update(HotelID='TEST', VNo='FIXTURE-1', VPeriod=202612)
        d = dict.fromkeys(set(DETAIL)-{'CheckNo'}, None)
        d.update(HotelID='TEST', IPONo=3, Cashier='FIXTURE', podtlID=4, IVCode='ITEM01', Location=10, TrnQty=D('2'), UPrice=D('25'))
        return ResolvedReceipt(h,i,(d,),(None,))
    def finalize(self, cur, resolved, vseq, line_ids):
        pass
    def verify(self, cur, resolved, vseq, line_ids):
        pass


class TransactionTests(unittest.TestCase):
    def setUp(self):
        self.cn = FakeConnection()
        self.req = ReceiptRequest('TEST',3,42,{},())
        self.rules = FixtureRules()
    def run_tx(self, **kwargs):
        return execute_receipt(self.cn,self.req,self.rules,**kwargs)
    def test_default_rollback(self):
        r = self.run_tx()
        self.assertEqual(r.vseq,100)
        self.assertFalse(r.committed)
        self.assertEqual(self.cn.state,self.cn.initial)
        self.assertEqual(self.cn.commits,0)
    def test_commit_with_synthetic_rules(self):
        r=self.run_tx(commit=True)
        self.assertTrue(r.committed)
        self.assertEqual(self.cn.state['received'],D('2'))
        self.assertEqual(self.cn.state['tmpReceivingDetail']['CheckNo'],100)
        self.assertEqual(self.cn.state['ReceivingInvoice']['VSeq'],100)
    def test_detail_failure_rolls_back_header_and_invoice(self):
        self.cn.fail='INSERT INTO dbo.[tmpReceivingDetail]'
        with self.assertRaises(RuntimeError):self.run_tx(commit=True)
        self.assertEqual(self.cn.state,self.cn.initial)
        self.assertEqual(self.cn.commits,0)
    def test_counter_failure_rolls_back_all(self):
        self.cn.fail='UPDATE dbo.tmpPODtl'
        with self.assertRaises(RuntimeError):self.run_tx(commit=True)
        self.assertEqual(self.cn.state,self.cn.initial)
    def test_readback_mismatch_rolls_back(self):
        self.cn.mismatch=True
        with self.assertRaisesRegex(ReceiptError,'Readback mismatch'):self.run_tx(commit=True)
        self.assertEqual(self.cn.state,self.cn.initial)
    def test_duplicate_number(self):
        self.cn.duplicate=1
        with self.assertRaisesRegex(ReceiptError,'already exists'):self.run_tx()
        self.assertFalse(any('INSERT INTO' in q for q in self.cn.log))
    def test_fully_received_po(self):
        self.cn.state['received']=self.cn.initial['received']=D('2')
        with self.assertRaisesRegex(ReceiptError,'insufficient'):self.run_tx()
        self.assertFalse(any('INSERT INTO' in q for q in self.cn.log))
    def test_wrong_db(self):
        self.cn.db='WRONG'
        with self.assertRaisesRegex(ReceiptError,'Wrong database'):self.run_tx()
    def test_no_policy(self):
        with self.assertRaisesRegex(ReceiptError,'not resolved'):execute_receipt(self.cn,self.req,None)
        self.assertEqual(self.cn.log,[])
    def test_commit_unknown(self):
        self.cn.fail_commit=True
        with self.assertRaisesRegex(ReceiptError,'Commit outcome uncertain'):self.run_tx(commit=True)
    def test_requires_dedicated_connection(self):
        self.cn.autocommit=True
        with self.assertRaisesRegex(ReceiptError,'non-autocommit'):self.run_tx()
    def test_policy_failure_rolls_back(self):
        def fail(*args):raise ReceiptError('native totals mismatch')
        self.rules.verify=fail
        with self.assertRaisesRegex(ReceiptError,'native totals'):self.run_tx(commit=True)
        self.assertEqual(self.cn.state,self.cn.initial)

if __name__ == '__main__':unittest.main()
