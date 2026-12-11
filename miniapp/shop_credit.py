"""Separate shop receivables. USD cents, exact actual KRW receipts, no export ledger mutations."""
import core as C, release as R, export_sales as E

def init(c):
 c.execute('CREATE TABLE IF NOT EXISTS shop_credit_customers(id INTEGER PRIMARY KEY,name TEXT NOT NULL,name_key TEXT NOT NULL UNIQUE)')
 c.execute('CREATE TABLE IF NOT EXISTS shop_credit_sales(sale INTEGER PRIMARY KEY REFERENCES shop_sales(id),customer INTEGER NOT NULL REFERENCES shop_credit_customers(id))')
 c.execute('CREATE TABLE IF NOT EXISTS shop_credit_payments(id INTEGER PRIMARY KEY,sale INTEGER NOT NULL REFERENCES shop_credit_sales(sale),amount INTEGER NOT NULL CHECK(amount>0),won INTEGER NOT NULL CHECK(won>0),dt TEXT NOT NULL)')

def linked(c,sid):
 return R.has(c,'shop_credit_sales') and bool(c.execute('SELECT 1 FROM shop_credit_sales WHERE sale=?',(sid,)).fetchone())

def sell(c,args):
 stock,qty,price,dt,name=args;name=C.val(name.strip(),'Mijoz');key=' '.join(name.split()).casefold();init(c)
 c.execute('INSERT INTO shop_credit_customers(name,name_key) VALUES(?,?) ON CONFLICT(name_key) DO NOTHING',(name,key))
 customer=C.one(c,'SELECT id FROM shop_credit_customers WHERE name_key=?',(key,))[0]
 sid=R.shop_sell(c,[stock,qty,price,'0',dt]);c.execute('INSERT INTO shop_credit_sales VALUES(?,?)',(sid,customer));return sid

def view(c,admin=True):
 if not R.has(c,'shop_credit_sales'):return []
 out=[]
 for u in C.rows(c,'SELECT * FROM shop_credit_customers ORDER BY name'):
  lines=[]
  for s in C.rows(c,'''SELECT s.id,s.qty,s.price,s.dt,l.model FROM shop_credit_sales z JOIN shop_sales s ON s.id=z.sale JOIN shop_stock t ON t.id=s.stock JOIN lots l ON l.id=t.lot WHERE z.customer=? ORDER BY s.dt,s.id''',(u['id'],)):
   p=[dict(x) for x in C.rows(c,'SELECT id,amount,won,dt FROM shop_credit_payments WHERE sale=? ORDER BY dt,id',(s['id'],))]
   paid=sum(x['amount'] for x in p);total=s['qty']*s['price'];row={**dict(s),'total':total,'paid':paid,'balance':total-paid,'payments':p}
   if not admin:row['payments']=[{k:v for k,v in x.items() if k!='won'} for x in p]
   lines.append(row)
  out.append({'id':u['id'],'name':u['name'],'total':sum(x['total'] for x in lines),'paid':sum(x['paid'] for x in lines),'balance':sum(x['balance'] for x in lines),'sales':lines})
 return out

def pay(c,args):
 sid,amount,won,dt=args;sid=C.num(sid);a=E.cents(amount);w=E.won(won);dt=E.valid_date(dt)
 if not linked(c,sid):raise ValueError('Do‘konning qarz savdosi topilmadi.')
 s=C.one(c,'SELECT * FROM shop_sales WHERE id=?',(sid,));paid,actual,last=c.execute('SELECT COALESCE(SUM(amount),0),COALESCE(SUM(won),0),MAX(dt) FROM shop_credit_payments WHERE sale=?',(sid,)).fetchone()
 if s['won'] is not None or paid+a>s['qty']*s['price'] or dt<s['dt'] or (last and dt<last):raise ValueError('To‘lov summasi yoki sanasi mos emas.')
 p=C.insert(c,'INSERT INTO shop_credit_payments(sale,amount,won,dt) VALUES(?,?,?,?)',(sid,a,w,dt))
 if paid+a==s['qty']*s['price']:c.execute('UPDATE shop_sales SET won=?,exchange_dt=? WHERE id=?',(actual+w,dt,sid))
 return p

def exchange(c,args):
 if linked(c,C.num(args[0])):raise ValueError('Qarz savdosining tushumini Mijozlar bo‘limidan kiriting.')
 return R.shop_exchange(c,args)
