"""Customer-wide payment allocation and immutable public receipt snapshots."""
import json
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import core as C
import export_sales as E

SCHEMA=(
 'CREATE TABLE IF NOT EXISTS customer_v2_payments(id INTEGER PRIMARY KEY, customer INTEGER NOT NULL REFERENCES customers, dt TEXT NOT NULL, amount INTEGER NOT NULL, won INTEGER NOT NULL, rate TEXT NOT NULL, exchange_dt TEXT NOT NULL)',
 'CREATE TABLE IF NOT EXISTS customer_v2_parts(payment INTEGER PRIMARY KEY REFERENCES customer_payments, group_id INTEGER NOT NULL REFERENCES customer_v2_payments, won INTEGER NOT NULL)',
 'CREATE TABLE IF NOT EXISTS customer_v2_checks(id INTEGER PRIMARY KEY, customer INTEGER NOT NULL REFERENCES customers, kind TEXT NOT NULL, source INTEGER NOT NULL, dt TEXT NOT NULL, snapshot TEXT NOT NULL, UNIQUE(kind,source))',
 'CREATE TABLE IF NOT EXISTS customer_v2_sale_rates(batch INTEGER PRIMARY KEY REFERENCES export_batches, rate TEXT NOT NULL)',
)
def init(c):
 E.init(c)
 for q in SCHEMA:c.execute(q)
def exists(c):return c.execute("SELECT 1 FROM sqlite_master WHERE name='customer_v2_checks' AND type='table'").fetchone() is not None

def rate(v):
 try:d=Decimal(v)
 except (InvalidOperation,ValueError,TypeError):raise ValueError('Dollar kursini to‘g‘ri kiriting.') from None
 if not d.is_finite() or d<=0 or d>10000000 or d.as_tuple().exponent<-4:raise ValueError('Dollar kursini to‘g‘ri kiriting.')
 return d

def public_line(r):
 return {'model':r['model'],'specs':' · '.join(str(r[k]) for k in ('cpu','gpu','ram','ssd','display','os','color') if r.get(k)), 'qty':r['active_qty'],'price':r['usd_cents'],'total':r['total']}
def snapshot(c,k,kind,source,dt,opening,goods,payments):
 name=C.one(c,'SELECT name FROM customers WHERE id=?',(k,))[0]
 s={'name':name,'dt':dt,'kind':kind,'source':source,'opening':opening,'goods':goods,'payments':payments,'closing':opening+sum(x['total'] for x in goods)-sum(x['amount'] for x in payments)}
 return C.insert(c,'INSERT INTO customer_v2_checks(customer,kind,source,dt,snapshot) VALUES(?,?,?,?,?)',(k,kind,source,dt,json.dumps(s,ensure_ascii=False)))

def create(c,args):
 name,dt,payload,fx=args; r=rate(fx);name=C.val(name);k=C.customer(c,name);opening=C.customer_balance(c,k)
 items=json.loads(payload);stock={x['id']:x for x in C.inventory(c)}
 if not isinstance(items,list):raise ValueError('Mahsulot tanlang.')
 for x in items:
  if not isinstance(x,list) or len(x)!=6:raise ValueError('Mahsulot maydonlari noto‘g‘ri.')
  lot=stock.get(C.num(x[0]));
  if not lot:raise ValueError('Mahsulot topilmadi.')
  wg=E.dec_scaled(x[2],1000,10000000,'Vazn');tc=E.cents(x[3]);base=Decimal(lot['cost'])/lot['qty']/r+Decimal(wg)*tc/100000
  x[4]=str(base.quantize(Decimal('0.01'),rounding=ROUND_HALF_UP))
 b=E.create(c,[name,dt,json.dumps(items)]);init(c);c.execute('INSERT INTO customer_v2_sale_rates VALUES(?,?)',(b,str(r)))
 v=E.get_batch(c,b);snapshot(c,k,'sale',b,dt,opening,[{**public_line(x),'dt':dt} for x in v['lines']],[])
 return b

def payment(c,args):
 k,a,dt,fx,ex,actual=args;k=C.num(k);a=E.cents(a);dt=E.valid_date(dt);ex=E.valid_date(ex);r=rate(fx)
 if ex<dt:raise ValueError('Almashtirish sanasi to‘lovdan oldin.')
 w=E.won(actual) if actual!='0' else E.won(str((Decimal(a)*r/100).quantize(Decimal(1),rounding=ROUND_HALF_UP)))
 name=C.one(c,'SELECT name FROM customers WHERE id=?',(k,))[0];opening=C.customer_balance(c,k)
 if a>opening:raise ValueError('To‘lov joriy qarzdan oshib ketdi.')
 init(c);bs=[E.batch_view(c,b) for b in C.rows(c,'SELECT b.*,k.name FROM export_batches b JOIN customers k ON k.id=b.customer WHERE customer=? ORDER BY b.dt,b.id',(k,))]
 if any(b['changed'] or b['balance']<0 for b in bs):raise ValueError('Qaytarilgan yoki ortiqcha to‘langan sotuv bor. Avval hisobni tekshiring.')
 legacy=opening-sum(b['balance'] for b in bs)
 if legacy<0:raise ValueError('Eski umumiy to‘lovlar eksportga bog‘lanmagan. Avval eski hisobni tekshiring.')
 # The legacy balance is an aggregate, not reconstructed per-invoice. Treat it as an opening debt.
 parts=[];left=a
 if legacy:
  last=c.execute('SELECT MAX(s.dt) FROM sales s WHERE customer=? AND NOT EXISTS(SELECT 1 FROM export_lines e WHERE e.sale=s.id)',(k,)).fetchone()[0]
  if not last or last[:10]>dt:raise ValueError('Eski sotuv sanasini tekshiring.')
  n=min(left,legacy);parts.append((None,n));left-=n
 for b in bs:
  if not left:break
  if b['dt']>dt:continue
  n=min(left,b['balance'])
  if n:parts.append((b['id'],n));left-=n
 if left:raise ValueError('To‘lov sanasida yetarli qarz yo‘q.')
 # One logical receipt, split existing customer_payments only for allocation compatibility.
 g=C.insert(c,'INSERT INTO customer_v2_payments(customer,dt,amount,won,rate,exchange_dt) VALUES(?,?,?,?,?,?)',(k,dt,a,w,str(r),ex))
 for (b,n),kw in zip(parts,E.allocate(w,[n for b,n in parts])):
  p=C.customer_pay(c,name,str(Decimal(n)/100),dt);c.execute('INSERT INTO customer_v2_parts VALUES(?,?,?)',(p,g,kw))
  if b is not None:c.execute('INSERT INTO export_receipts VALUES(?,?,?,?)',(p,b,kw,ex))
 if C.customer_balance(c,k)!=opening-a:raise ValueError('Hisob mos kelmadi.')
 snapshot(c,k,'payment',g,dt,opening,[],[{'dt':dt,'amount':a}]);return g

def history(c,k):
 """Read only; older sales and payments retained. Current outstanding quantities."""
 goods=[]
 approved=bool(c.execute("SELECT 1 FROM sqlite_master WHERE name='approved_returns'").fetchone())
 extra=",COALESCE((SELECT SUM(qty) FROM approved_returns r WHERE r.sale=s.id),0) approved_qty" if approved else ",0 approved_qty"
 for r in C.rows(c,'''SELECT s.id,s.dt,s.model,s.usd_cents,l.cpu,l.gpu,l.ram,l.ssd,l.display,l.os,l.color,a.qty-a.returned active_qty'''+extra+''' FROM sales s JOIN allocations a ON a.sale=s.id JOIN lots l ON l.id=a.lot WHERE s.customer=? ORDER BY s.dt,s.id,a.id''',(k,)):
  x=dict(r);x['active_qty']+=x['approved_qty']
  if x['active_qty']:
   x['total']=x['active_qty']*x['usd_cents'];goods.append({**public_line(x),'dt':x['dt'],'sale':x['id']})
  if x['approved_qty']:
   for z in C.rows(c,'SELECT qty,dt FROM approved_returns WHERE sale=? ORDER BY dt,id',(x['id'],)):
    y={**x,'model':'Qaytarildi: '+x['model'],'active_qty':-z['qty'],'total':-z['qty']*x['usd_cents']};goods.append({**public_line(y),'dt':z['dt'],'sale':x['id']})
 goods.sort(key=lambda x:(x['dt'],x['sale']))
 payments=[];v2=exists(c);exp=E.exists(c)
 if v2:
  for r in C.rows(c,'SELECT * FROM customer_v2_payments WHERE customer=? ORDER BY dt,id',(k,)):
   x=dict(r);payments.append({'dt':x['dt'],'amount':x['amount'],'won':x['won'],'rate':x['rate'],'exchange_dt':x['exchange_dt'],'group':x['id']})
 q='SELECT p.*'+(',e.won,e.exchange_dt' if exp else '')+' FROM customer_payments p '+('LEFT JOIN export_receipts e ON e.payment=p.id ' if exp else '')+'WHERE p.customer=? '+('AND NOT EXISTS(SELECT 1 FROM customer_v2_parts z WHERE z.payment=p.id) ' if v2 else '')+'ORDER BY p.dt,p.id'
 for r in C.rows(c,q,(k,)):
  x=dict(r);w=x.get('won');payments.append({'dt':x['dt'],'amount':x['amount'],'won':w,'rate':str(Decimal(w)*100/Decimal(x['amount'])) if w is not None else None,'exchange_dt':x.get('exchange_dt'),'payment':x['id']})
 payments.sort(key=lambda p:(p['dt'],p.get('payment',0),p.get('group',0)))
 return goods,payments

def statement(c,k,start=None):
 k=C.num(k);name=C.one(c,'SELECT name FROM customers WHERE id=?',(k,))[0];goods,payments=history(c,k)
 if start is None:start=max((x['dt'][:10] for x in goods),default=C.today())
 start=E.valid_date(start)
 selected=[x for x in goods if x['dt'][:10]>=start];ps=[x for x in payments if x['dt']>=start];balance=C.customer_balance(c,k)
 return {'name':name,'kind':'statement','dt':C.today(),'start':start,'opening':balance-sum(x['total'] for x in selected)+sum(x['amount'] for x in ps),'goods':[{k:x[k] for k in ('model','specs','qty','price','total','dt')} for x in selected],'payments':[{k:x[k] for k in ('dt','amount')} for x in ps],'closing':balance}

def get_check(c,k,check):
 k=C.num(k);check=C.num(check)
 if not exists(c):raise ValueError('Chek topilmadi.')
 return json.loads(C.one(c,'SELECT snapshot FROM customer_v2_checks WHERE customer=? AND id=?',(k,check))[0])

def view(c):
 d=E.view(c)
 for x in d['customers']:
  goods,payments=history(c,x['id']);x.update(goods=goods,payments=payments,spent=sum(p['total'] for p in goods),paid=sum(p['amount'] for p in payments),last_sale=max((p['dt'] for p in goods),default=None),last_payment=max((p['dt'] for p in payments),default=None),checks=[dict(r) for r in C.rows(c,'SELECT id,kind,dt,source FROM customer_v2_checks WHERE customer=? ORDER BY id DESC',(x['id'],))] if exists(c) else [])
  for b in d['batches']:
   if b['customer']==x['id'] and exists(c):
    rr=c.execute('SELECT rate FROM customer_v2_sale_rates WHERE batch=?',(b['id'],)).fetchone();b['quote_rate']=rr[0] if rr else None
 return d
