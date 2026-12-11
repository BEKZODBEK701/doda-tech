import tempfile, unittest, pathlib, sqlite3, os
import core as C
import workbook as W
from actions import run
from bot_v09 import Bot
class Tests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.old=(C.ROOT,C.DB,W.PATH);C.ROOT=pathlib.Path(self.tmp.name);C.DB=C.ROOT/'test.db';W.PATH=C.ROOT/'test.xlsx';C.init()
        with C.tx() as c:
            self.g=C.group(c,'ETY GLOBAL','Woori','credit',15000000,5000000);self.k=C.add_card(c,self.g,'Ali','94100912','4682');self.g2=C.group(c,'KORUZ HOLDING','Hana','debit',0,3000000);self.k2=C.add_card(c,self.g2,'Ali','12345678','1234')
    def tearDown(self):C.ROOT,C.DB,W.PATH=self.old;self.tmp.cleanup()
    def order(self,c,oid='101',card=None,dt='2026-11-01',charge=2000000,items=None,historical=False):
        return C.purchase(c,dict(store='Coupang',order_id=oid,order_ids=[oid],date=dt,card_id=card or self.k,recipient='Ali',address='서울 123',account=None,card_amount=charge,historical=historical,items=items or [dict(model='HP Victus',cpu='R7',qty=2,line_charge=charge)]))
    def test_mixed_order_charged_once(self):
        with C.tx() as c:
            self.order(c,items=[dict(model='HP Victus',qty=1,line_charge=1200000),dict(model='Dyson',qty=2,line_charge=800000)])
            self.assertEqual(C.status(c,self.g)['balance'],7000000);self.assertEqual(len(C.inventory(c)),2);self.assertEqual(C.one(c,'SELECT count(*) FROM bank_events')[0],1)
    def test_duplicate_rollback(self):
        with C.tx() as c:self.order(c)
        with self.assertRaises(sqlite3.IntegrityError):
            with C.tx() as c:self.order(c)
        with C.tx() as c:self.assertEqual(C.status(c,self.g)['balance'],7000000)
    def test_refund_not_cancel(self):
        with C.tx() as c:
            o=self.order(c);l=C.inventory(c)[0]['id'];C.cancel(c,l,1);self.assertEqual(C.status(c,self.g)['balance'],7000000);C.refund(c,o,1000000,'2026-11-03');self.assertEqual(C.status(c,self.g)['balance'],6000000)
            self.assertEqual(C.one(c,"SELECT card FROM bank_events WHERE kind='refund'")[0],self.k)
    def test_debit_and_credit(self):
        with C.tx() as c:
            self.order(c,card=self.k2);self.assertEqual(C.status(c,self.g2)['balance'],1000000);C.event(c,self.g2,'deposit',500000,'2026-11-02');self.assertEqual(C.status(c,self.g2)['balance'],1500000);C.event(c,self.g,'payment',1000000,'2026-11-02');self.assertEqual(C.status(c,self.g)['balance'],4000000)
    def test_mask_position(self):
        with C.tx() as c:self.assertEqual(C.match_card(c,{'bank':'우리','prefix':'941009','last4_pattern':'468*'}),self.k)
    def test_fifo_and_transfer(self):
        with C.tx() as c:
            self.order(c);self.order(c,'102',card=self.k2,dt='2026-11-02');ls=C.inventory(c)
            for r in ls:C.pick(c,r['id'],2)
            s=C.sale(c,'Abu','HP Victus',3,'850','2026-11-03');self.assertEqual([r['available'] for r in C.inventory(c)],[0,1]);self.assertEqual(C.customer_balance(c,C.customer(c,'Abu')),255000)
            C.customer_pay(c,'Abu','1000','2026-11-04');C.transfer(c,s,1,'Ilyos','870','2026-11-05');self.assertEqual(C.customer_balance(c,C.customer(c,'Abu')),70000);self.assertEqual(C.customer_balance(c,C.customer(c,'Ilyos')),87000);self.assertEqual([r['available'] for r in C.inventory(c)],[0,1]);C.sale_return(c,s,1);self.assertEqual(sum(r['available'] for r in C.inventory(c)),2)
    def test_historical_no_debt(self):
        with C.tx() as c:self.order(c,historical=True);self.assertEqual(C.status(c,self.g)['balance'],5000000)
    def test_unknown_account_and_missing(self):
        with C.tx() as c:self.order(c);self.assertEqual(C.one(c,'SELECT account FROM profiles')[0],'')
    def test_staff_expense(self):
        with C.tx() as c:
            C.expense(c,'ETY GLOBAL','Ali','Benzin',70000,'personal','2026-11-01');C.reimburse(c,'ETY GLOBAL','Ali',20000,'2026-11-30');self.assertEqual(C.employee_balance(c,1,'Ali'),50000);self.assertEqual(C.employee_balance(c,2,'Ali'),0)
    def test_xlsx_idempotency(self):
        w=W.initial();s=w[W.INPUT['company']];s.cell(2,1,'NEW CO');self.assertEqual(W.process(w)[0],1);self.assertEqual(W.process(w)[0],0);s.cell(2,1,'CHANGED');self.assertIn('o‘zgargan',W.process(w)[1][0]);W.refresh(w);W.save(w,W.PATH);self.assertTrue(W.PATH.exists())
    def test_mixed_ids_rejected(self):
        with self.assertRaises(ValueError):
            with C.tx() as c:C.purchase(c,{'store':'Coupang','order_id':'100','order_ids':['100','101']})
    def test_missing_price_rolls_back(self):
        with self.assertRaises(ValueError):
            with C.tx() as c:self.order(c,items=[dict(model='HP',qty=1),dict(model='Dyson',qty=1)])
        with C.tx() as c:self.assertEqual(C.one(c,'SELECT count(*) FROM orders')[0],0)
    def test_staff_cannot_download_admin_workbook(self):
        class Fake:
            def send(self,*a):pass
            def document(self,*a):raise AssertionError('Leaked admin workbook')
        with C.tx() as c:run(c,'staff',['2','Ali','excel'])
        b=Bot(Fake(),1)
        with self.assertRaises(ValueError):b.handle({'update_id':1,'message':{'from':{'id':2},'chat':{'id':2,'type':'private'},'text':'/excel'}})
    def test_backup(self):
        f=C.backup();self.assertTrue(f.exists());c=sqlite3.connect(f);self.assertEqual(c.execute('PRAGMA integrity_check').fetchone()[0],'ok');c.close()
if __name__=='__main__':unittest.main()
