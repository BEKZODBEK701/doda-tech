"""Admin export ledger. Existing sales/allocations remain the stock source of truth."""
import json
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import core as C

SCHEMA = (
 "CREATE TABLE IF NOT EXISTS export_batches(id INTEGER PRIMARY KEY, customer INTEGER NOT NULL REFERENCES customers, dt TEXT NOT NULL, cargo_krw INTEGER, other_krw INTEGER, cost_note TEXT NOT NULL DEFAULT '')",
 "CREATE TABLE IF NOT EXISTS export_lines(sale INTEGER PRIMARY KEY REFERENCES sales, batch INTEGER NOT NULL REFERENCES export_batches, lot INTEGER NOT NULL REFERENCES lots, qty INTEGER NOT NULL, unit_cost INTEGER NOT NULL, weight_g INTEGER NOT NULL, tariff_cents INTEGER NOT NULL, offer_cents INTEGER NOT NULL)",
 "CREATE TABLE IF NOT EXISTS export_receipts(payment INTEGER PRIMARY KEY REFERENCES customer_payments, batch INTEGER NOT NULL REFERENCES export_batches, won INTEGER, exchange_dt TEXT)",
)

def init(c):
    for sql in SCHEMA:c.execute(sql)

def exists(c):return c.execute("SELECT 1 FROM sqlite_master WHERE name='export_batches' AND type='table'").fetchone() is not None

def dec_scaled(x,scale,maxval,label,zero=False):
    try:d=Decimal(str(x).strip())*scale
    except (InvalidOperation,ValueError):raise ValueError(label+' noto‘g‘ri.') from None
    if not d.is_finite() or d!=d.to_integral_value() or d<0 or (not zero and d==0) or d>maxval:raise ValueError(label+' noto‘g‘ri.')
    return int(d)

def won(x,zero=False):return dec_scaled(x,1,10**13,'KRW summa',zero)
def cents(x):return dec_scaled(x,100,10**10,'USD summa')
def valid_date(x):
    if len(x)!=10 or C.day(x)!=x or x>C.today():raise ValueError('Sana noto‘g‘ri yoki kelajakda.')
    return x

def allocate(total,weights):
    """Exact integer allocation; deterministic remainder order."""
    if not weights:return []
    s=sum(weights)
    if s<=0:raise ValueError('Taqsimlash uchun asos yo‘q.')
    result=[total*w//s for w in weights]
    for i in sorted(range(len(weights)),key=lambda i:(-(total*weights[i]%s),i))[:total-sum(result)]:result[i]+=1
    return result

def create(c,args):
    name,dt,payload=args;dt=valid_date(dt);items=json.loads(payload)
    if not isinstance(items,list) or not 1<=len(items)<=50:raise ValueError('1–50 ta mahsulot tanlang.')
    stock={r['id']:r for r in C.inventory(c)};lines=[];used=set()
    for x in items:
        if not isinstance(x,list) or len(x)!=6 or any(not isinstance(v,str) or len(v)>60 for v in x):raise ValueError('Mahsulot maydonlari noto‘g‘ri.')
        lot,q,weight,tariff,offer,price=x;lot=C.num(lot);q=C.num(q);r=stock.get(lot)
        if lot in used or not r or q>r['available'] or r['dt'][:10]>dt:raise ValueError('Ombor qoldig‘i yoki mahsulot tanlovini tekshiring.')
        used.add(lot);wg=dec_scaled(weight,1000,10000000,'Vazn');tc=cents(tariff);oc=cents(offer);pc=cents(price)
        if q*pc>10**12:raise ValueError('Sotuv summasi juda katta.')
        # The lot cost is total KRW. Allocate indivisible won by unit index; no rounding drift.
        consumed=r['picked']-r['available'];base=r['cost']//r['qty'];rem=r['cost']%r['qty'];cost=base*q+max(0,min(consumed+q,rem)-min(consumed,rem))
        lines.append((r,q,wg,tc,oc,pc,cost))
    init(c);customer=C.customer(c,name);batch=C.insert(c,'INSERT INTO export_batches(customer,dt) VALUES(?,?)',(customer,dt))
    for r,q,wg,tc,oc,pc,cost in lines:
        sid=C.sale(c,name,r['model'],q,str(Decimal(pc)/100),dt,[r['id']]);c.execute('INSERT INTO export_lines VALUES(?,?,?,?,?,?,?,?)',(sid,batch,r['id'],q,cost,wg,tc,oc))
    return batch

def batch_view(c,b):
    lines=[dict(r) for r in C.rows(c,'''SELECT e.*,s.model,s.usd_cents,s.dt, l.cpu,l.gpu,l.ram,l.ssd,l.display,l.os,l.color,b.company,co.name company_name,a.qty-a.returned active_qty FROM export_lines e JOIN sales s ON s.id=e.sale JOIN lots l ON l.id=e.lot JOIN allocations a ON a.sale=s.id AND a.lot=l.id JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id JOIN companies co ON co.id=b.company WHERE e.batch=? ORDER BY e.sale''',(b['id'],))]
    approved=bool(c.execute("SELECT 1 FROM sqlite_master WHERE name='approved_returns'").fetchone())
    changed=False
    for l in lines:
        returned=l['qty']-l['active_qty']
        ok=c.execute('SELECT COALESCE(SUM(qty),0) FROM approved_returns WHERE sale=?',(l['sale'],)).fetchone()[0] if approved else 0
        if returned!=ok:changed=True
        if returned and returned==ok:
            base,rem=divmod(l['unit_cost'],l['qty']);l['unit_cost']=base*l['active_qty']+min(l['active_qty'],rem)
    
    receipts=[dict(r) for r in C.rows(c,'SELECT e.*,p.amount,p.dt FROM export_receipts e JOIN customer_payments p ON p.id=e.payment WHERE e.batch=? ORDER BY p.id',(b['id'],))]
    for l in lines:l['total']=l['active_qty']*l['usd_cents'];l['estimated_freight_milli_cents']=l['active_qty']*l['weight_g']*l['tariff_cents']
    total=sum(l['total'] for l in lines);paid=sum(p['amount'] for p in receipts);krw=sum(p['won'] or 0 for p in receipts);pending=sum(p['amount'] for p in receipts if p['won'] is None)
    # No result until actual cash, exchange and actual freight/other expenses are all known.
    ready=total>0 and not changed and total==paid and pending==0 and b['cargo_krw'] is not None and b['other_krw'] is not None
    result=[]
    if ready:
        lines_active=[l for l in lines if l['active_qty']>0]
        revenue=allocate(krw,[l['total'] for l in lines_active]);freight=allocate(b['cargo_krw'],[l['estimated_freight_milli_cents'] for l in lines_active]);other=allocate(b['other_krw'],[l['total'] for l in lines_active]);groups={}
        for i,l in enumerate(lines_active):
            g=groups.setdefault(l['company'],dict(company=l['company_name'],revenue=0,cost=0,cargo=0,other=0,profit=0));g['revenue']+=revenue[i];g['cost']+=l['unit_cost'];g['cargo']+=freight[i];g['other']+=other[i];g['profit']+=revenue[i]-l['unit_cost']-freight[i]-other[i]
        result=list(groups.values())
    return {**dict(b),'lines':lines,'receipts':receipts,'total':total,'paid':paid,'balance':total-paid,'krw':krw,'unconverted':pending,'changed':changed,'ready':ready,'results':result,'profit':sum(r['profit'] for r in result) if ready else None}

def get_batch(c,i):return batch_view(c,C.one(c,'SELECT b.*,k.name FROM export_batches b JOIN customers k ON k.id=b.customer WHERE b.id=?',(C.num(i),)))

def receipt(c,args):
    i,amount,dt,actual,exchange_dt=args;dt=valid_date(dt);b=get_batch(c,i);a=cents(amount)
    if b['changed'] or a>b['balance'] or dt<b['dt']:raise ValueError('To‘lov qoldig‘i yoki sotuv sanasini tekshiring.')
    w=None if actual=='0' else won(actual);ex=None if w is None else valid_date(exchange_dt)
    if ex and ex<dt:raise ValueError('Almashtirish sanasi to‘lovdan oldin.')
    p=C.customer_pay(c,b['name'],str(Decimal(a)/100),dt);c.execute('INSERT INTO export_receipts VALUES(?,?,?,?)',(p,b['id'],w,ex));return p

def exchange(c,args):
    i,actual,dt=args;dt=valid_date(dt);p=C.one(c,'SELECT e.*,p.dt FROM export_receipts e JOIN customer_payments p ON p.id=e.payment WHERE payment=?',(C.num(i),))
    if p['won'] is not None or dt<p['dt']:raise ValueError('Kurs oldin kiritilgan yoki sana noto‘g‘ri.')
    c.execute('UPDATE export_receipts SET won=?,exchange_dt=? WHERE payment=?',(won(actual),dt,p['payment']));return p['payment']

def costs(c,args):
    i,cargo,other,note=args;b=get_batch(c,i)
    if b['changed']:raise ValueError('Sotuv qaytarilgan; hisobni tekshiring.')
    if c.execute("SELECT 1 FROM sqlite_master WHERE name='partner_closed'").fetchone() and c.execute('SELECT 1 FROM partner_closed WHERE batch=?',(b['id'],)).fetchone():raise ValueError('Sheriklar ulushi tasdiqlangan. Xarajatni o‘zgartirish yopiq.')
    c.execute('UPDATE export_batches SET cargo_krw=?,other_krw=?,cost_note=? WHERE id=?',(won(cargo,True),won(other,True),C.val(note),b['id']));return b['id']

def view(c):
    batches=[batch_view(c,b) for b in C.rows(c,'SELECT b.*,k.name FROM export_batches b JOIN customers k ON k.id=b.customer ORDER BY b.id DESC')] if exists(c) else []
    stock=[dict(r) for r in C.inventory(c) if r['available']>0];names={r['id']:r['name'] for r in C.rows(c,'SELECT * FROM companies')}
    for r in stock:r['company_name']=names[r['company']]
    customers=[{'id':r['id'],'name':r['name'],'balance':C.customer_balance(c,r['id'])} for r in C.rows(c,'SELECT * FROM customers ORDER BY name')]
    legacy=[dict(r) for r in C.rows(c,'SELECT s.id,s.model,s.dt,s.usd_cents,k.name customer,COALESCE(SUM(a.qty-a.returned),0) qty FROM sales s JOIN customers k ON k.id=s.customer LEFT JOIN allocations a ON a.sale=s.id '+('WHERE NOT EXISTS (SELECT 1 FROM export_lines e WHERE e.sale=s.id) ' if exists(c) else '')+'GROUP BY s.id ORDER BY s.id DESC')]
    return {'batches':batches,'stock':stock,'customers':customers,'legacy':legacy}
