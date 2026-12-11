"""Admin-only partner settlements, separate shop stock, and controlled unpaid returns."""
import json
import core as C
import export_sales as E
from decimal import Decimal, ROUND_HALF_UP

def has(c,t):return bool(c.execute('SELECT 1 FROM sqlite_master WHERE type="table" AND name=?',(t,)).fetchone())
def init(c):
 for q in (
 'CREATE TABLE IF NOT EXISTS shop_stock(id INTEGER PRIMARY KEY,lot INTEGER NOT NULL REFERENCES lots,qty INTEGER NOT NULL CHECK(qty>0),cost INTEGER NOT NULL CHECK(cost>=0),dt TEXT NOT NULL)',
 'CREATE TABLE IF NOT EXISTS shop_sales(id INTEGER PRIMARY KEY,stock INTEGER NOT NULL REFERENCES shop_stock,qty INTEGER NOT NULL CHECK(qty>0),price INTEGER NOT NULL CHECK(price>0),won INTEGER CHECK(won>0),dt TEXT NOT NULL,exchange_dt TEXT)',
 'CREATE TABLE IF NOT EXISTS shop_managers(uid INTEGER PRIMARY KEY,name TEXT NOT NULL,enabled INTEGER NOT NULL CHECK(enabled IN (0,1)))',
 'CREATE TABLE IF NOT EXISTS shop_expenses(id INTEGER PRIMARY KEY,amount INTEGER NOT NULL CHECK(amount>0),dt TEXT NOT NULL,note TEXT NOT NULL)',
 'CREATE TABLE IF NOT EXISTS partner_rules(company INTEGER PRIMARY KEY REFERENCES companies,shares TEXT NOT NULL)',
 'CREATE TABLE IF NOT EXISTS partner_closed(batch INTEGER NOT NULL REFERENCES export_batches,company INTEGER NOT NULL REFERENCES companies,profit INTEGER NOT NULL,shares TEXT NOT NULL,dt TEXT NOT NULL,PRIMARY KEY(batch,company))',
 'CREATE TABLE IF NOT EXISTS partner_paid(id INTEGER PRIMARY KEY,batch INTEGER NOT NULL,company INTEGER NOT NULL,name TEXT NOT NULL,amount INTEGER NOT NULL CHECK(amount!=0),dt TEXT NOT NULL,FOREIGN KEY(batch,company) REFERENCES partner_closed(batch,company))',
 'CREATE TABLE IF NOT EXISTS approved_returns(id INTEGER PRIMARY KEY,sale INTEGER NOT NULL REFERENCES sales,qty INTEGER NOT NULL CHECK(qty>0),dt TEXT NOT NULL,note TEXT NOT NULL)',
 ):c.execute(q)
 # All existing stock paths (including old Telegram/Excel actions) are guarded in SQLite.
 for event,exclude in [('INSERT',''),('UPDATE',' AND id!=OLD.id')]:
  c.execute(f'''CREATE TRIGGER IF NOT EXISTS shop_guard_alloc_{event.lower()} BEFORE {event} ON allocations BEGIN SELECT CASE WHEN NEW.qty-NEW.returned+COALESCE((SELECT SUM(qty-returned) FROM allocations WHERE lot=NEW.lot{exclude}),0)+COALESCE((SELECT SUM(qty) FROM shop_stock WHERE lot=NEW.lot),0)>(SELECT picked FROM lots WHERE id=NEW.lot) THEN RAISE(ABORT,'Ombor qoldigi yetarli emas') END; END''')
 c.execute('''CREATE TRIGGER IF NOT EXISTS shop_guard_pick BEFORE UPDATE OF picked ON lots BEGIN SELECT CASE WHEN NEW.picked<COALESCE((SELECT SUM(qty) FROM shop_stock WHERE lot=NEW.id),0)+COALESCE((SELECT SUM(qty-returned) FROM allocations WHERE lot=NEW.id),0) THEN RAISE(ABORT,'Ombor ajratilgan') END; END''')
 c.execute('''CREATE TRIGGER IF NOT EXISTS shop_guard_transfer BEFORE INSERT ON shop_stock BEGIN SELECT CASE WHEN NEW.qty+COALESCE((SELECT SUM(qty) FROM shop_stock WHERE lot=NEW.lot),0)+COALESCE((SELECT SUM(qty-returned) FROM allocations WHERE lot=NEW.lot),0)>(SELECT picked FROM lots WHERE id=NEW.lot) THEN RAISE(ABORT,'Ombor qoldigi yetarli emas') END; END''')
 c.execute('''CREATE TRIGGER IF NOT EXISTS shop_guard_sale BEFORE INSERT ON shop_sales BEGIN SELECT CASE WHEN NEW.qty+COALESCE((SELECT SUM(qty) FROM shop_sales WHERE stock=NEW.stock),0)>(SELECT qty FROM shop_stock WHERE id=NEW.stock) THEN RAISE(ABORT,'Dokon qoldigi yetarli emas') END; END''')

def transfer(c,a):
 lot,q,dt=a;lot=C.num(lot);q=C.num(q);dt=E.valid_date(dt);init(c)
 r=next((r for r in C.inventory(c) if r['id']==lot),None)
 if not r or q>r['available'] or dt<r['dt'][:10]:raise ValueError('Ombor soni yoki sana mos emas.')
 # Only untouched lots: exact total won allocation, no double use of residual rounding after previous sales.
 if c.execute('SELECT 1 FROM allocations WHERE lot=?',(lot,)).fetchone():raise ValueError('Oldin sotilgan lotni do‘konga ajratish hozircha yopiq.')
 used=c.execute('SELECT COALESCE(SUM(qty),0) FROM shop_stock WHERE lot=?',(lot,)).fetchone()[0]
 base,rem=divmod(r['cost'],r['qty']);cost=base*q+max(0,min(used+q,rem)-min(used,rem))
 return C.insert(c,'INSERT INTO shop_stock(lot,qty,cost,dt) VALUES(?,?,?,?)',(lot,q,cost,dt))

def shop_sell(c,a):
 stock,q,price,rate,dt=a;stock=C.num(stock);q=C.num(q);p=E.cents(price);dt=E.valid_date(dt);init(c)
 r=C.one(c,'SELECT * FROM shop_stock WHERE id=?',(stock,));used=c.execute('SELECT COALESCE(SUM(qty),0) FROM shop_sales WHERE stock=?',(stock,)).fetchone()[0]
 if q>r['qty']-used or dt<r['dt']:raise ValueError('Do‘kon qoldig‘i yoki sana mos emas.')
 from customer_v2 import rate as parse
 w=None if rate=='0' else E.won(str((Decimal(p*q)*parse(rate)/100).quantize(Decimal(1),rounding=ROUND_HALF_UP)))
 return C.insert(c,'INSERT INTO shop_sales(stock,qty,price,won,dt,exchange_dt) VALUES(?,?,?,?,?,?)',(stock,q,p,w,dt,dt if w is not None else None))

def expense(c,a):
 amount,dt,note=a;init(c);return C.insert(c,'INSERT INTO shop_expenses(amount,dt,note) VALUES(?,?,?)',(E.won(amount),E.valid_date(dt),C.val(note)))

def shop_view(c):
 stock=[];sales=[];expenses=[]
 if has(c,'shop_stock'):
  stock=[dict(r) for r in C.rows(c,'''SELECT t.*,l.model,l.cpu,l.gpu,l.ram,l.ssd,l.display,t.qty-COALESCE((SELECT SUM(qty) FROM shop_sales WHERE stock=t.id),0) available FROM shop_stock t JOIN lots l ON l.id=t.lot ORDER BY t.id DESC''')]
  for r in stock:
   base,rem=divmod(r['cost'],r['qty']);used=0
   for s in C.rows(c,'SELECT * FROM shop_sales WHERE stock=? ORDER BY id',(r['id'],)):
    s=dict(s);q=s['qty'];cost=base*q+max(0,min(used+q,rem)-min(used,rem));used+=q;s.update(model=r['model'],cost=cost,profit=None if s['won'] is None else s['won']-cost);sales.append(s)
  expenses=[dict(r) for r in C.rows(c,'SELECT * FROM shop_expenses ORDER BY dt,id')]
 names=dict(C.rows(c,'SELECT id,name FROM companies'))
 available=[{**dict(r),'company_name':names[r['company']]} for r in C.inventory(c) if r['available']>0]
 return dict(stock=stock,sales=sales,expenses=expenses,available=available,profit=None if any(s['won'] is None for s in sales) else sum(s['profit'] for s in sales)-sum(e['amount'] for e in expenses), managers=[dict(r) for r in C.rows(c,'SELECT * FROM shop_managers ORDER BY name')] if has(c,'shop_managers') else [])

def rules(c,a):
 co,raw=a;co=C.company(c,co);init(c);shares=[];seen=set()
 # Input: name=50; name=50. Hundredths of percent, exact total.
 for part in raw.split(';'):
  name,sep,percent=part.partition('=');name=C.val(name.strip(),'Sherik');pct=E.dec_scaled(percent,100,10000,'Ulush')
  if not sep or name.casefold() in seen:raise ValueError('Sheriklar takrorlanmasin.')
  seen.add(name.casefold());shares.append([name,pct])
 if sum(x[1] for x in shares)!=10000:raise ValueError('Ulushlar jami 100% bo‘lishi kerak.')
 c.execute('INSERT INTO partner_rules VALUES(?,?) ON CONFLICT(company) DO UPDATE SET shares=excluded.shares',(co,json.dumps(shares,ensure_ascii=False)));return co

def result(c,b,co):
 x=E.get_batch(c,b);name=C.one(c,'SELECT name FROM companies WHERE id=?',(co,))[0]
 z=next((r for r in x['results'] if r['company']==name),None)
 if not x['ready'] or z is None:raise ValueError('Sotuv hali yakunlanmagan.')
 return z['profit']
def close(c,a):
 b,co,dt=a;b=C.num(b);co=C.company(c,co);dt=E.valid_date(dt);init(c)
 p=result(c,b,co);shares=json.loads(C.one(c,'SELECT shares FROM partner_rules WHERE company=?',(co,))[0]);amounts=E.allocate(abs(p),[x[1] for x in shares]);shares=[[x[0],x[1],v if p>=0 else -v] for x,v in zip(shares,amounts)]
 c.execute('INSERT INTO partner_closed VALUES(?,?,?,?,?)',(b,co,p,json.dumps(shares,ensure_ascii=False),dt));return b

def pay(c,a):
 b,co,name,amount,dt=a;b=C.num(b);co=C.company(c,co);dt=E.valid_date(dt);init(c);r=C.one(c,'SELECT * FROM partner_closed WHERE batch=? AND company=?',(b,co))
 if result(c,b,co)!=r['profit']:raise ValueError('Yopilgan foyda o‘zgargan. Avval tekshiring.')
 target=next((x[2] for x in json.loads(r['shares']) if x[0]==name),None)
 if target is None or dt<r['dt']:raise ValueError('Sherik yoki sana noto‘g‘ri.')
 n=E.won(amount);n=n if target>0 else -n;paid=c.execute('SELECT COALESCE(SUM(amount),0) FROM partner_paid WHERE batch=? AND company=? AND name=?',(b,co,name)).fetchone()[0]
 if abs(paid+n)>abs(target):raise ValueError('Ulushdan ortiq to‘lov.')
 return C.insert(c,'INSERT INTO partner_paid(batch,company,name,amount,dt) VALUES(?,?,?,?,?)',(b,co,name,n,dt))

def partners(c):
 companies=[dict(r) for r in C.rows(c,'SELECT * FROM companies ORDER BY id')];rules={};closed={};out=[]
 if has(c,'partner_rules'):
  rules={r['company']:json.loads(r['shares']) for r in C.rows(c,'SELECT * FROM partner_rules')};closed={(r['batch'],r['company']):dict(r) for r in C.rows(c,'SELECT * FROM partner_closed')}
 for r in companies:r['shares']=rules.get(r['id'],[])
 if E.exists(c):
  for row in C.rows(c,'SELECT id FROM export_batches ORDER BY id DESC'):
   b=E.get_batch(c,row['id'])
   for co in companies:
    old=closed.get((b['id'],co['id']));z=next((x for x in b['results'] if x['company']==co['name']),None)
    if not old and not z:continue
    shares=json.loads(old['shares']) if old else []
    for x in shares:x.append(c.execute('SELECT COALESCE(SUM(amount),0) FROM partner_paid WHERE batch=? AND company=? AND name=?',(b['id'],co['id'],x[0])).fetchone()[0])
    out.append(dict(batch=b['id'],company=co['name'],profit=z['profit'] if z else None,closed=bool(old),stale=bool(old and (not z or z['profit']!=old['profit'])),shares=shares))
 return dict(companies=companies,results=out)

def return_limit(c,b,l):
 # Only returns covered by the remaining unpaid balance; actual cash refund is a separate future operation.
 if b['changed'] or b['cargo_krw'] is not None or b['other_krw'] is not None:return 0
 if has(c,'partner_closed') and c.execute('SELECT 1 FROM partner_closed WHERE batch=?',(b['id'],)).fetchone():return 0
 if c.execute('SELECT 1 FROM allocations WHERE lot=? AND sale!=?',(l['lot'],l['sale'])).fetchone():return 0
 if has(c,'shop_stock') and c.execute('SELECT 1 FROM shop_stock WHERE lot=?',(l['lot'],)).fetchone():return 0
 # All the customer's historical payments must be linked to an export batch.
 if c.execute('SELECT 1 FROM customer_payments p LEFT JOIN export_receipts e ON e.payment=p.id WHERE p.customer=? AND e.payment IS NULL',(b['customer'],)).fetchone():return 0
 return max(0,min(l['active_qty'],b['balance']//l['usd_cents'],C.customer_balance(c,b['customer'])//l['usd_cents']))

def return_sale(c,a):
 sid,q,dt,note=a;sid=C.num(sid);q=C.num(q);dt=E.valid_date(dt);note=C.val(note);init(c)
 s=C.one(c,'SELECT * FROM sales WHERE id=?',(sid,));line=C.one(c,'SELECT * FROM export_lines WHERE sale=?',(sid,));b=E.get_batch(c,line['batch']);l=next(x for x in b['lines'] if x['sale']==sid)
 last=c.execute('SELECT MAX(dt) FROM customer_payments WHERE customer=?',(s['customer'],)).fetchone()[0]
 last_return=c.execute('SELECT MAX(dt) FROM approved_returns WHERE sale=?',(sid,)).fetchone()[0]
 if q>return_limit(c,b,l) or dt<s['dt'] or (last and dt<last[:10]) or (last_return and dt<last_return):raise ValueError('Qaytarish qarzdan ortiq yoki hisob yopilgan. Haqiqiy pul refundi hozircha alohida hisob talab qiladi.')
 C.sale_return(c,sid,q);return C.insert(c,'INSERT INTO approved_returns(sale,qty,dt,note) VALUES(?,?,?,?)',(sid,q,dt,note))

def returns(c):
 if not E.exists(c):return []
 out=[]
 for r in C.rows(c,'SELECT id FROM export_batches ORDER BY id DESC'):
  b=E.get_batch(c,r['id'])
  for l in b['lines']:
   if l['active_qty']:
    limit=return_limit(c,b,l);out.append(dict(sale=l['sale'],batch=b['id'],customer=b['name'],model=l['model'],qty=l['active_qty'],price=l['usd_cents'],safe=bool(limit),max_return=limit))
 return out


def manager(c,a):
 import re
 uid,name,on=a;init(c)
 if not re.fullmatch(r'[1-9][0-9]{0,15}',uid) or on not in ('0','1'):raise ValueError('Telegram ID yoki ruxsat xato.')
 uid=int(uid);name=C.val(name,'Ism')
 c.execute('INSERT INTO shop_managers VALUES(?,?,?) ON CONFLICT(uid) DO UPDATE SET name=excluded.name,enabled=excluded.enabled',(uid,name,int(on)));return uid

def manager_view(c):
 d=shop_view(c)
 return {'stock':[{k:r[k] for k in ('id','model','cpu','gpu','ram','ssd','display','qty','available','dt')} for r in d['stock']], 'sales':[{k:r[k] for k in ('id','model','qty','price','dt')} for r in d['sales']]}

def shop_exchange(c,a):
 sid,won,dt=a;init(c);sid=C.num(sid);r=C.one(c,'SELECT * FROM shop_sales WHERE id=?',(sid,));dt=E.valid_date(dt)
 if r['won'] is not None or dt<r['dt']:raise ValueError('Almashtirish kiritilgan yoki sana xato.')
 c.execute('UPDATE shop_sales SET won=?,exchange_dt=? WHERE id=?',(E.won(won),dt,sid));return sid
