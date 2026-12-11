import os, json, time, hmac, hashlib, sqlite3, re, logging
from urllib.parse import parse_qsl, urlsplit
from http.server import HTTPServer, ThreadingHTTPServer, BaseHTTPRequestHandler
from threading import BoundedSemaphore
from pathlib import Path
from datetime import date
from contextlib import closing
import core as C
import export_sales as E
import customer_v2 as V
import receipt_png as P
import analytics as A
import worker_access as WA
import finance_admin as F
import sales_admin as S
import release as R
import operations as O
import shop_credit as SC
from actions import run, SPEC
TOKEN=os.environ.get('TELEGRAM_BOT_TOKEN','')
ADMIN=int(os.environ.get('ADMIN_ID','0'))
ROOT=Path(__file__).resolve().parent
ORIGIN='https://app.mkhold.com'

def verify(raw,token,now=None):
    if not isinstance(raw,str) or not raw or len(raw)>16000: raise PermissionError('Telegram bot ichidan oching.')
    try:
        pairs=parse_qsl(raw,keep_blank_values=True,strict_parsing=True,max_num_fields=40)
        d=dict(pairs)
        if len(d)!=len(pairs):raise ValueError()
        given=d.pop('hash'); key=hmac.digest(b'WebAppData',token.encode(),'sha256')
        check='\n'.join(f'{k}={v}' for k,v in sorted(d.items()))
        if not hmac.compare_digest(hmac.new(key,check.encode(),hashlib.sha256).hexdigest(),given):raise ValueError()
        age=(time.time() if now is None else now)-int(d['auth_date'])
        if not -60<=age<=3600:raise ValueError()
        u=json.loads(d['user'])
        if type(u['id']) is not int or u['id']<=0:raise ValueError()
        return u
    except (ValueError,KeyError,TypeError):raise PermissionError('Kirish tasdiqlanmadi. Ilovani qayta oching.') from None

def reversal_exists(c):
    return c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='pickup_reversals'").fetchone() is not None

def reversal_map(c,ids):
    if not ids or not reversal_exists(c):return {}
    return {r['pickup_id']:dict(r) for r in c.execute('SELECT * FROM pickup_reversals WHERE pickup_id IN ('+','.join('?' for _ in ids)+')',ids)}

def annotate_pickups(c,events):
    reversed_events=reversal_map(c,[e['id'] for e in events])
    for e in events:
        r=reversed_events.get(e['id']);e['reversed']=bool(r)
        e['reversal']=r
        lot=C.one(c,'SELECT picked FROM lots WHERE id=?',(e['lot'],))
        sold=c.execute('SELECT COALESCE(SUM(qty-returned),0) FROM allocations WHERE lot=?',(e['lot'],)).fetchone()[0]
        e['can_undo']=not r and not sold and lot['picked']>=e['qty']
    return events

def purchase_period(start=None,end=None):
    today=C.today()
    if start is None and end is None:return today[:7]+'-01',today
    for value in (start,end):
        if not isinstance(value,str) or not re.fullmatch(r'[0-9]{4}-[0-9]{2}-[0-9]{2}',value):
            raise ValueError('Boshlanish va tugash sanasini kiriting.')
        try:date.fromisoformat(value)
        except ValueError:raise ValueError('Sana noto‘g‘ri.') from None
    if start>end:raise ValueError('Boshlanish sanasi tugash sanasidan keyin bo‘lmasin.')
    return start,end

def expense_version(r):
    return hashlib.sha256(json.dumps([r[k] for k in ('person','description','amount','source','dt')],ensure_ascii=False).encode()).hexdigest()

def expense_center(c,start,end):
    start,end=purchase_period(start,end)
    companies=[]
    for co in C.rows(c,'SELECT * FROM companies ORDER BY id'):
        i=co['id']; entries=[dict(r) for r in C.rows(c,'SELECT * FROM expenses WHERE company=? AND substr(dt,1,10) BETWEEN ? AND ? ORDER BY dt DESC,id DESC',(i,start,end))]
        for r in entries:r['version']=expense_version(r)
        people=[]
        for r in C.rows(c,"SELECT person FROM expenses WHERE company=? AND source='personal' UNION SELECT person FROM reimbursements WHERE company=? ORDER BY person",(i,i)):
            person=r[0]; balance=C.employee_balance(c,i,person)
            spent=c.execute("SELECT COALESCE(SUM(amount),0) FROM expenses WHERE company=? AND person=? AND source='personal'",(i,person)).fetchone()[0]
            returned=c.execute('SELECT COALESCE(SUM(amount),0) FROM reimbursements WHERE company=? AND person=?',(i,person)).fetchone()[0]
            people.append({'name':person,'balance':balance,'spent':spent,'returned':returned,**O.expense_period_person(c,i,person,start,end)})
        refunds=[dict(r) for r in C.rows(c,'SELECT * FROM reimbursements WHERE company=? AND substr(dt,1,10) BETWEEN ? AND ? ORDER BY dt DESC,id DESC',(i,start,end))]
        companies.append({'id':i,'name':co['name'],'total':sum(r['amount'] for r in entries),'debt':sum(max(0,r['balance']) for r in people),'period_personal':sum(r['period_spent'] for r in people),'opening':sum(r['opening'] for r in people),'period_closing':sum(r['closing'] for r in people),'people':people,'entries':entries,'reimbursements':refunds})
    return {'start':start,'end':end,'today':C.today(),'companies':companies}

def company_center(c):
    start,end=purchase_period(); result=[]
    inventory=C.inventory(c)
    def total(q,args):return c.execute(q,args).fetchone()[0]
    join=' FROM orders o JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id WHERE b.company=?'
    for co in C.rows(c,'SELECT * FROM companies ORDER BY id'):
        i=co['id']; gross=total('SELECT COALESCE(SUM(o.charge),0)'+join+' AND historical=0',(i,)); refund=total("SELECT COALESCE(SUM(e.amount),0) FROM bank_events e JOIN banks b ON b.id=e.bank_id WHERE b.company=? AND e.kind='refund'",(i,)); paid=total('SELECT COALESCE(SUM(amount),0) FROM company_payments WHERE company=?',(i,))
        result.append({'id':i,'name':co['name'],'monthly':total('SELECT COALESCE(SUM(o.charge),0)'+join+' AND substr(o.dt,1,10) BETWEEN ? AND ?',(i,start,end)),'gross':gross,'refund':refund,'paid':paid,'debt':gross-refund-paid,'stock':sum(x['available'] for x in inventory if x['company']==i),'pending':total('SELECT COALESCE(SUM(l.qty-l.picked-l.canceled),0) FROM lots l JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id WHERE b.company=?',(i,)),'payments':[dict(r) for r in C.rows(c,'SELECT id,amount,dt FROM company_payments WHERE company=? ORDER BY dt DESC,id DESC',(i,))]})
    return {'start':start,'end':end,'companies':result}

def excel_url(c):
    r=c.execute("SELECT value FROM meta WHERE key='mini_excel_url'").fetchone()
    return r[0] if r else ''

def set_excel_url(c,value):
    try:u=urlsplit(value)
    except ValueError:raise ValueError('OneDrive havolasi noto‘g‘ri.') from None
    if u.scheme!='https' or u.netloc.lower() not in ('onedrive.live.com','1drv.ms') or not u.path and not u.query or any(ord(x)<33 for x in value):raise ValueError('Faqat HTTPS OneDrive havolasini kiriting.')
    c.execute("INSERT INTO meta(key,value) VALUES('mini_excel_url',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",(value,))
    return 1

def edit_expense(c,args):
    rid,version,person,description,amount,source,dt=args
    r=C.one(c,'SELECT * FROM expenses WHERE id=?',(C.num(rid),));i=r['company']
    if version!=expense_version(r):raise ValueError('Xarajat boshqa joyda o‘zgargan. Yangilab qayta oching.')
    person=C.val(person);description=C.val(description);amount=C.num(amount);dt=purchase_period(dt,dt)[0]
    if source not in ('personal','company'):raise ValueError('Manba noto‘g‘ri.')
    keys=('person','description','amount','source','dt');before={k:r[k] for k in keys};after=dict(zip(keys,(person,description,amount,source,dt)))
    c.execute('UPDATE expenses SET person=?,description=?,amount=?,source=?,dt=? WHERE id=?',(person,description,amount,source,dt,r['id']))
    for name in {r['person'],person}:
        if C.employee_balance(c,i,name)<0:raise ValueError('Avval qaytarilgan pul xarajatdan oshib ketadi. Tahrir saqlanmadi.')
    return r['id'],{'before':before,'after':after}

def profit_report(c,start=None,end=None):
    start,end=purchase_period(start,end)
    companies=[dict(r) for r in C.rows(c,'SELECT id,name FROM companies ORDER BY id')]
    groups={x['name']:{**x,'profit':None,'settled':0,'pending':0,'results':[]} for x in companies}
    if E.exists(c):
        for r in C.rows(c,'SELECT id FROM export_batches WHERE substr(dt,1,10) BETWEEN ? AND ? ORDER BY id DESC',(start,end)):
            b=E.get_batch(c,r[0]); active={l['company_name'] for l in b['lines'] if l['active_qty']>0}
            for name in active:
                g=groups[name]
                if not b['ready']:
                    g['pending']+=1
                    g['results'].append({'batch':b['id'],'dt':b['dt'],'name':b['name'],'ready':False})
            for z in b['results']:
                g=groups[z['company']];g['settled']+=1;g['profit']=(g['profit'] or 0)+z['profit'];g['results'].append({**z,'batch':b['id'],'dt':b['dt'],'name':b['name'],'ready':True})
    return {'start':start,'end':end,'today':C.today(),'companies':list(groups.values()),'profit':sum(g['profit'] or 0 for g in groups.values()) if any(g['settled'] for g in groups.values()) else None}

def data(c,view,start=None,end=None,light=False):
    def query(q,p=()):return [dict(x) for x in c.execute(q,p)]
    if view=='profit':return profit_report(c,start,end)
    if view=='partners':raise ValueError('Sherik ulushlari o‘chirilgan. Foyda / zarar bo‘limidan foydalaning.')
    if view=='shop':return {**R.shop_view(c),'company_debts':O.shop_debts(c),'credit_customers':SC.view(c)}
    if view=='sale_returns':return R.returns(c)
    if view=='export_sales':return S.view(c)
    if view=='expense_center':return expense_center(c,start,end)
    if view=='company_center':return company_center(c)
    if view=='excel':return {'url':excel_url(c)}
    if view=='home':
        start,end=purchase_period(start,end)
        # Each order is counted once; amounts represent gross recorded card charges.
        total,count=c.execute('SELECT COALESCE(SUM(charge),0),COUNT(*) FROM orders WHERE substr(dt,1,10) BETWEEN ? AND ?',(start,end)).fetchone()
        return {'month':C.today()[:7], 'today':C.today(), 'start':start, 'end':end, 'purchases':total, 'order_count':count, 'stock':sum(x['available'] for x in C.inventory(c)), 'pending':c.execute('SELECT COALESCE(SUM(qty-picked-canceled),0) FROM lots').fetchone()[0], 'companies':query('SELECT * FROM companies ORDER BY id')}
    if view=='banks':
        bs=query('SELECT b.*,c.name company_name FROM banks b JOIN companies c ON c.id=b.company ORDER BY c.name,b.bank')
        for b in bs:
            b['balance']=C.status(c,b['id'])['balance'];b['available']=b['limit_krw']-b['balance'] if b['kind']=='credit' else b['balance'];b['cards']=query('SELECT id,holder,prefix,suffix FROM cards WHERE bank_id=?',(b['id'],))
        return bs
    if view=='pickup':return query('SELECT l.id,l.model,l.qty-l.picked-l.canceled remaining,p.recipient,p.address,p.phone,p.postcode,o.number,o.store,c.name company_name FROM lots l JOIN orders o ON o.id=l.order_id JOIN profiles p ON p.id=o.profile JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id JOIN companies c ON c.id=b.company WHERE l.qty>l.picked+l.canceled ORDER BY p.address,o.dt,l.id LIMIT 500')
    if view=='stock':
        stock=[dict(x) for x in C.inventory(c) if x['available']>0]
        names={x['id']:x['name'] for x in query('SELECT id,name FROM companies')}
        for x in stock:x['company_name']=names.get(x['company'],'Noma’lum');x['version']=product_version(x)
        if stock:
            ids=[x['id'] for x in stock]
            events=[]
            for offset in range(0,len(ids),200):
                batch=ids[offset:offset+200]
                rows=query('SELECT id,lot,qty,worker,dt FROM pickup_events WHERE lot IN ('+','.join('?' for _ in batch)+') ORDER BY id',batch)
                for i in range(0,len(rows),200):events.extend(annotate_pickups(c,rows[i:i+200]))
            by_lot={i:[] for i in ids}
            for e in events:
                if not e['reversed']:by_lot[e['lot']].append(e)
            for x in stock:
                x['pickups']=by_lot[x['id']]
                x['unknown_pickup_qty']=max(0,x['picked']-sum(e['qty'] for e in x['pickups']))
        return stock
    if view=='pickup_history':
        return annotate_pickups(c,query("""SELECT e.id,e.lot,e.qty,e.worker,e.dt,l.model,o.number,o.store,
            p.recipient,p.address,p.phone,p.postcode,c.name company_name
            FROM pickup_events e JOIN lots l ON l.id=e.lot
            JOIN orders o ON o.id=l.order_id JOIN profiles p ON p.id=o.profile
            JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id
            JOIN companies c ON c.id=b.company ORDER BY e.dt DESC,e.id DESC LIMIT 500"""))
    if view=='orders':
        records=query('SELECT l.id,l.model,l.cpu,l.gpu,l.ram,l.ssd,l.display,l.os,l.color,l.qty,l.cost,l.canceled,o.id order_id,o.dt,o.number,o.store,b.company,c.name company_name,p.recipient FROM lots l JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id JOIN companies c ON c.id=b.company JOIN profiles p ON p.id=o.profile ORDER BY o.dt DESC,l.id DESC')
        financial={}
        for r in records:
            r['version']=product_version(r)
            if not light:
                if r['order_id'] not in financial:financial[r['order_id']]=F.view(c,r['order_id'])
                r['finance']=financial[r['order_id']]
        return records
    if view=='expenses':return query('SELECT e.id,c.name company_name,e.person,e.description,e.amount,e.source,e.dt FROM expenses e JOIN companies c ON c.id=e.company ORDER BY e.dt DESC,e.id DESC LIMIT 300')
    if view=='customers':return [{'name':x['name'],'balance':C.customer_balance(c,x['id'])} for x in C.rows(c,'SELECT * FROM customers ORDER BY name')]
    if view=='sales':return query('SELECT s.id,c.name customer,s.model,s.qty,s.usd_cents,s.dt FROM sales s JOIN customers c ON c.id=s.customer ORDER BY s.dt DESC,s.id DESC LIMIT 300')
    raise ValueError('Bo‘lim topilmadi.')

ALLOWED={'expense','pick','bank','card','pay','deposit','company','undo_pick','edit_bank','edit_card','edit_expense','reimburse','companypay','set_excel_url'}
EXTRA={'customer_v2_create':4,'customer_v2_pay':6,'export_create':3,'export_receipt':5,'export_exchange':3,'export_costs':4,'merge_employee':3,'undo_pick':1,'edit_bank':4,'edit_card':4,'edit_expense':7,'set_excel_url':1}

def undo_pick(c,pickup_id,actor,worker):
    e=C.one(c,'SELECT * FROM pickup_events WHERE id=?',(C.num(pickup_id),))
    if reversal_exists(c) and c.execute('SELECT 1 FROM pickup_reversals WHERE pickup_id=?',(e['id'],)).fetchone():raise ValueError('Bu olish amali avval qaytarilgan.')
    if c.execute('SELECT 1 FROM allocations WHERE lot=? AND qty>returned',(e['lot'],)).fetchone():raise ValueError('Bu buyurtmadan sotuv mavjud. Avval sotuvni qaytaring.')
    l=C.one(c,'SELECT * FROM lots WHERE id=?',(e['lot'],))
    if l['picked']<e['qty']:raise ValueError('Omborda yetarli mahsulot yo‘q.')
    c.execute('CREATE TABLE IF NOT EXISTS pickup_reversals(pickup_id INTEGER PRIMARY KEY REFERENCES pickup_events(id),actor TEXT NOT NULL,worker TEXT NOT NULL,dt TEXT NOT NULL)')
    c.execute('INSERT INTO pickup_reversals VALUES(?,?,?,?)',(e['id'],str(actor),worker,C.now()))
    # Arrival is retained: undoing a pickup does not prove that delivery did not occur.
    c.execute('UPDATE lots SET picked=picked-? WHERE id=?',(e['qty'],e['lot']))
    return e['id']

def edit_bank(c,args):
    g,name,limit,opening=args;g=C.num(g);b=C.status(c,g);name=C.bank(name);limit=C.num(limit,True);opening=C.num(opening,True)
    if b['kind']=='credit' and limit<=0 or b['kind']=='debit' and limit!=0:raise ValueError('Bank turiga mos limit kiriting.')
    if name!=b['bank'] and (c.execute('SELECT 1 FROM cards WHERE bank_id=?',(g,)).fetchone() or c.execute('SELECT 1 FROM bank_events WHERE bank_id=?',(g,)).fetchone()):raise ValueError('Karta yoki operatsiyasi bor bankning nomini almashtirib bo‘lmaydi.')
    before={k:b[k] for k in ('bank','limit_krw','opening')};after={'bank':name,'limit_krw':limit,'opening':opening}
    c.execute('UPDATE banks SET bank=?,limit_krw=?,opening=? WHERE id=?',(name,limit,opening,g))
    return g,{'before':before,'after':after}

def edit_card(c,args):
    k,h,p,s=args;k=C.num(k);r=C.one(c,'SELECT k.*,b.bank FROM cards k JOIN banks b ON b.id=k.bank_id WHERE k.id=?',(k,));h=C.val(h)
    if not re.fullmatch(r'[0-9]{8}',p) or not re.fullmatch(r'[0-9]{4}',s):raise ValueError('Faqat birinchi 8 va oxirgi 4 raqamni yozing.')
    if c.execute('SELECT 1 FROM cards k JOIN banks b ON b.id=k.bank_id WHERE b.bank=? AND k.prefix=? AND k.suffix=? AND k.id<>?',(r['bank'],p,s,k)).fetchone():raise ValueError('Karta takrorlangan.')
    before={key:r[key] for key in ('holder','prefix','suffix')};after={'holder':h,'prefix':p,'suffix':s}
    c.execute('UPDATE cards SET holder=?,prefix=?,suffix=? WHERE id=?',(h,p,s,k))
    return k,{'before':before,'after':after}

ALLOWED.update(('edit_product','customer_v2_create','customer_v2_pay','export_create','export_receipt','export_exchange','export_costs','merge_employee'))

PRODUCT_FIELDS=('model','cpu','gpu','ram','ssd','display','os','color')
def product_version(r):
    return hashlib.sha256(json.dumps([r[k] for k in PRODUCT_FIELDS],ensure_ascii=False).encode()).hexdigest()
def edit_product(c,args):
    lot,version,*values=args;lot=C.num(lot);r=C.one(c,'SELECT * FROM lots WHERE id=?',(lot,))
    if version!=product_version(r):raise ValueError('Mahsulot o‘zgargan. Yangilab qayta oching.')
    before={k:r[k] for k in PRODUCT_FIELDS};after={k:C.english_product(k,v) for k,v in zip(PRODUCT_FIELDS,values)}
    after['model']=C.val(after['model'],'Model')
    if any(re.search(r'[가-힣]',v) for v in after.values()):raise ValueError('Model va parametrlarni inglizchada yozing.')
    # Do not rename mixed allocations: old sales may cover several distinct lots.
    sales=C.rows(c,'SELECT DISTINCT sale FROM allocations WHERE lot=?',(lot,))
    if before['model']!=after['model']:
        for sale in sales:
            if c.execute('SELECT COUNT(DISTINCT lot) FROM allocations WHERE sale=?',(sale[0],)).fetchone()[0]!=1:raise ValueError('Bu sotuv bir nechta lotga bog‘langan. Modelni alohida tuzatish kerak.')
        for sale in sales:c.execute('UPDATE sales SET model=? WHERE id=?',(after['model'],sale[0]))
    c.execute('UPDATE lots SET '+','.join(k+'=?' for k in PRODUCT_FIELDS)+' WHERE id=?',(*after.values(),lot))
    return lot,{'before':before,'after':after}

EXTRA['edit_product']=10

def merge_employee(c,args):
    co,old,new=args;co=C.company(c,co)
    if old==new or old.casefold()!=new.casefold():raise ValueError('Faqat bir xil ismning katta-kichik harflari birlashtiriladi.')
    if not c.execute("SELECT 1 FROM expenses WHERE company=? AND person=? AND source='personal'",(co,old)).fetchone():raise ValueError('Xodim topilmadi.')
    if not c.execute("SELECT 1 FROM expenses WHERE company=? AND person=? AND source='personal'",(co,new)).fetchone():raise ValueError('Asosiy xodim topilmadi.')
    c.execute("UPDATE expenses SET person=? WHERE company=? AND person=? AND source='personal'",(new,co,old));c.execute('UPDATE reimbursements SET person=? WHERE company=? AND person=?',(new,co,old));return co

ALLOWED.update(('finance_edit_order','finance_cancel_order','finance_refund_order'))
EXTRA.update(finance_edit_order=5,finance_cancel_order=3,finance_refund_order=5,sales_edit_line=5,sales_edit_payment=7)
ALLOWED.update(('sales_edit_line','sales_edit_payment'))

RELEASE={'shop_transfer':(3,R.transfer),'shop_sell':(5,R.shop_sell),'shop_expense':(3,R.expense),'shop_manager':(3,R.manager),'shop_exchange':(3,R.shop_exchange),'sale_return_safe':(4,R.return_sale)}
RELEASE['shop_company_pay']=(4,O.shop_pay)
RELEASE.update(shop_credit_sell=(5,SC.sell),shop_credit_pay=(4,SC.pay),shop_exchange=(3,SC.exchange))
ALLOWED.update(RELEASE)
EXTRA.update({k:v[0] for k,v in RELEASE.items()})

def action(c,u,cmd,args,req):
    if cmd not in ALLOWED or not isinstance(args,list) or len(args)!=(EXTRA[cmd] if cmd in EXTRA else len(SPEC[cmd][2])) or any(not isinstance(x,str) or len(x)>(24000 if cmd in ('export_create','customer_v2_create') and j==2 else 500) for j,x in enumerate(args)):raise ValueError('Ma’lumot noto‘g‘ri.')
    if not isinstance(req,str) or not re.fullmatch('[a-f0-9-]{36}',req):raise ValueError('Amal ID noto‘g‘ri.')
    ref=f'mini:{u["id"]}:{req}'
    if c.execute('SELECT 1 FROM audit WHERE ref=?',(ref,)).fetchone():return {'saved':True,'duplicate':True}
    registered=c.execute('SELECT name FROM staff WHERE uid=?',(u['id'],)).fetchone()
    delegated=O.get(c,u['id']) if u['id']!=ADMIN else None
    worker=(delegated['name'] if delegated else None) or (registered['name'] if registered else None) or ' '.join(str(u.get(k,'')) for k in ('first_name','last_name')).strip() or 'Administrator'
    details=None
    if cmd in RELEASE:i=RELEASE[cmd][1](c,args);details={'args':args}
    elif cmd=='sales_edit_line':i,details=S.edit_sale(c,args)
    elif cmd=='sales_edit_payment':i,details=S.edit_payment(c,args)
    elif cmd=='finance_edit_order':i,details=F.edit(c,args)
    elif cmd=='finance_cancel_order':i,details=F.cancel(c,args)
    elif cmd=='finance_refund_order':i,details=F.refund(c,args)
    elif cmd=='customer_v2_create':i=V.create(c,args)
    elif cmd=='customer_v2_pay':i=V.payment(c,args)
    elif cmd=='export_create':i=E.create(c,args)
    elif cmd=='export_receipt':i=E.receipt(c,args)
    elif cmd=='export_exchange':i=E.exchange(c,args)
    elif cmd=='export_costs':i=E.costs(c,args)
    elif cmd=='merge_employee':i=merge_employee(c,args);details={'from':args[1],'to':args[2]}
    elif cmd=='undo_pick':i=undo_pick(c,args[0],u['id'],worker)
    elif cmd=='edit_product':i,details=edit_product(c,args)
    elif cmd=='edit_bank':i,details=edit_bank(c,args)
    elif cmd=='edit_card':i,details=edit_card(c,args)
    elif cmd=='edit_expense':i,details=edit_expense(c,args)
    elif cmd=='set_excel_url':i=set_excel_url(c,args[0])
    else:i=run(c,cmd,args,actor=str(u['id']),worker=worker)
    C.audit(c,u['id'],cmd+':'+str(i)+((' '+json.dumps(details,ensure_ascii=False)) if details else ''),ref)
    return {'saved':True,'id':i}

# Limit concurrency on the small VPS. Slow report/PNG requests no longer block all other requests.
class MiniServer(ThreadingHTTPServer):
    daemon_threads=True
    request_queue_size=24
    def __init__(self,*a,**k):
        self.slots=BoundedSemaphore(6);super().__init__(*a,**k)
    def process_request(self,request,address):
        self.slots.acquire()
        try:super().process_request(request,address)
        except BaseException:self.slots.release();raise
    def process_request_thread(self,request,address):
        try:super().process_request_thread(request,address)
        finally:self.slots.release()

# Business-wide delegation excludes owner/permission administration, even for all companies.
OWNER_ONLY={'company','shop_manager','set_excel_url'}
class Handler(BaseHTTPRequestHandler):
    def log_message(self,fmt,*args):pass
    def reply(self,status,obj,typ='application/json; charset=utf-8'):
        b=json.dumps(obj,ensure_ascii=False).encode() if typ.startswith('application/json') else obj
        self.send_response(status);self.send_header('Content-Type',typ);self.send_header('Content-Length',str(len(b)));self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.send_header('Referrer-Policy','no-referrer');self.end_headers();self.wfile.write(b)
    def do_GET(self):
        if self.path=='/':return self.reply(200,(ROOT/'index.html').read_bytes(),'text/html; charset=utf-8')
        if self.path=='/app.js':return self.reply(200,(ROOT/'app.js').read_bytes(),'application/javascript; charset=utf-8')
        if self.path=='/style.css':return self.reply(200,(ROOT/'style.css').read_bytes(),'text/css; charset=utf-8')
        if self.path=='/health':return self.reply(200,{'ok':True})
        self.reply(404,{'error':'Topilmadi'})
    def do_POST(self):
        try:
            if self.path not in ('/api/view','/api/action','/api/customer_check','/api/customer_check_send','/api/analytics','/api/access','/api/analytics_staff','/api/operations_staff','/api/order_finance'):return self.reply(404,{'error':'Topilmadi'})
            if self.headers.get('Origin')!=ORIGIN:raise PermissionError('Ilovani Telegramdan oching.')
            n=int(self.headers.get('Content-Length','0'))
            if not 0<n<=32000:raise ValueError('So‘rov hajmi noto‘g‘ri.')
            self.connection.settimeout(10)
            d=json.loads(self.rfile.read(n));u=verify(d.get('initData'),TOKEN)
            with closing(C.conn()) as c:
                c.execute('PRAGMA query_only=ON');role=WA.role(c,u['id'],ADMIN)
                full=role=='operations' and O.all_business(c,u['id'])
            if self.path=='/api/access':return self.reply(200,{'data':{'role':'business' if full else role,'uid':u['id']}})
            if self.path=='/api/order_finance':
                with closing(C.conn()) as c:
                    c.execute('PRAGMA query_only=ON');c.execute('BEGIN')
                    o=C.num(d.get('order'));r=WA.role(c,u['id'],ADMIN)
                    if r!='admin' and not (r=='operations' and O.all_business(c,u['id'])):
                        if r!='operations':raise PermissionError('Ruxsat yo‘q.')
                        O.require_scope(c,u['id'],'order_finance',O.order_scope(c,o))
                    result=F.view(c,o)
                return self.reply(200,{'data':result})
            if full:
                if self.path not in ('/api/view','/api/action','/api/analytics','/api/customer_check','/api/customer_check_send'):raise PermissionError('Faqat administrator.')
                if self.path=='/api/view':
                    if d.get('view') in ('excel','partners'):raise PermissionError('Faqat administrator.')
                    with closing(C.conn()) as c:
                        c.execute('PRAGMA query_only=ON');c.execute('BEGIN')
                        if not O.all_business(c,u['id']):raise PermissionError('Ruxsat o‘zgargan. Ilovani qayta oching.')
                        result=data(c,d.get('view'),d.get('start'),d.get('end'),light=True)
                        if d.get('view')=='shop':result.pop('managers',None)
                    return self.reply(200,{'data':result})
                if self.path=='/api/action':
                    if d.get('cmd') in OWNER_ONLY:raise PermissionError('Faqat administrator.')
                    with C.tx() as c:
                        if not O.all_business(c,u['id']):raise PermissionError('Ruxsat o‘zgargan.')
                        result=action(c,u,d.get('cmd'),d.get('args'),d.get('requestId'))
                    return self.reply(200,{'data':result})
                if self.path in ('/api/customer_check','/api/customer_check_send'):
                    # Keep normal authenticated check workflow; check again in the read snapshot below.
                    role='business'

            if role=='operations' and self.path in ('/api/customer_check','/api/customer_check_send'):
                with closing(C.conn()) as c:
                    c.execute('PRAGMA query_only=ON');O.global_right(c,u['id'],'sales_manage')
                role='sales_delegate'
            if role=='operations':
                if self.path=='/api/analytics':
                    with closing(C.conn()) as c:
                        c.execute('PRAGMA query_only=ON');c.execute('BEGIN');result=WA.search(c,u['id'],ADMIN,d.get('filters'))
                elif self.path=='/api/view':
                    with closing(C.conn()) as c:
                        c.execute('PRAGMA query_only=ON');c.execute('BEGIN')
                        if WA.role(c,u['id'],ADMIN)!='operations':raise PermissionError('Ruxsat yopilgan.')
                        v=d.get('view')
                        if v in ('export_sales','sale_returns'):
                            profile=O.global_right(c,u['id'],'sales_read')
                            if v=='sale_returns' and 'sales_manage' not in profile['rights']:raise PermissionError('Tahrirlashga ruxsat yo‘q.')
                            result=data(c,v,light=True)
                            if isinstance(result,dict):
                                result['can_manage']='sales_manage' in profile['rights']
                                if not result['can_manage']:result['stock']=[]
                        elif v=='shop':
                            profile=O.global_right(c,u['id'],'shop_read');result=data(c,v,light=True);result.pop('managers',None);result['can_manage']='shop_manage' in profile['rights']
                            if not result['can_manage']:result['available']=[]
                        elif v=='profit':
                            profile=O.checked(c,u['id'],'profit_read');report=profit_report(c,d.get('start'),d.get('end'));groups=[g for g in report['companies'] if g['id'] in profile['companies']]
                            # No customer names in a scoped profit report.
                            for g in groups:
                                for item in g['results']:item.pop('name',None)
                            result={'start':report['start'],'end':report['end'],'today':report['today'],'companies':groups,'profit':sum(g['profit'] or 0 for g in groups) if any(g['settled'] for g in groups) else None}
                        else:result=O.view(c,u['id'],v)
                elif self.path=='/api/action':
                    with C.tx() as c:
                        if WA.role(c,u['id'],ADMIN)!='operations':raise PermissionError('Ruxsat yopilgan.')
                        if d.get('cmd') in ('pick','staff_expense'):
                            result=(O.pick if d['cmd']=='pick' else O.staff_expense)(c,u['id'],d.get('args'),d.get('requestId'))
                        else:
                            O.authorize_action(c,u['id'],d.get('cmd'),d.get('args'))
                            result=action(c,u,d.get('cmd'),d.get('args'),d.get('requestId'))
                else:raise PermissionError('Bu amalga ruxsat yo‘q.')
                return self.reply(200,{'data':result})
            if role=='manager':
                if self.path=='/api/view' and d.get('view')=='shop':
                    with closing(C.conn()) as c:
                        c.execute('PRAGMA query_only=ON');c.execute('BEGIN')
                        if WA.role(c,u['id'],ADMIN)!='manager':raise PermissionError('Ruxsat yopilgan.')
                        result={**R.manager_view(c),'credit_customers':SC.view(c,False)}
                elif self.path=='/api/action' and d.get('cmd') in ('shop_sell','shop_credit_sell'):
                    args=d.get('args')
                    if not isinstance(args,list) or len(args)!=5:raise ValueError('Ma’lumot noto‘g‘ri.')
                    args=list(args)
                    if d['cmd']=='shop_sell':args[3]='0'
                    with C.tx() as c:
                        if WA.role(c,u['id'],ADMIN)!='manager':raise PermissionError('Ruxsat yopilgan.')
                        result=action(c,u,d['cmd'],args,d.get('requestId'))
                else:raise PermissionError('Faqat do‘kon sotuvlari.')
                return self.reply(200,{'data':result})
            if role!='admin' and not (role=='analytics' and self.path=='/api/analytics') and not (role in ('business','sales_delegate') and self.path in ('/api/customer_check','/api/customer_check_send')):raise PermissionError('Bu bo‘limga ruxsat yo‘q.')
            if self.path=='/api/operations_staff':
                if role!='admin':raise PermissionError('Faqat administrator.')
                if d.get('op')=='list':
                    with closing(C.conn()) as c:result={'staff':O.list_staff(c),'companies':[dict(x) for x in C.rows(c,'SELECT id,name FROM companies')]}
                elif d.get('op')=='save':
                    with C.tx() as c:result=O.grant(c,u['id'],ADMIN,d)
                else:raise ValueError('Amal noma’lum.')
                return self.reply(200,{'data':result})
            if self.path=='/api/analytics_staff':
                if d.get('op')=='list':
                    with closing(C.conn()) as c:result=WA.list_staff(c)
                elif d.get('op')=='save':
                    with C.tx() as c:result=WA.change(c,u['id'],d,ADMIN)
                else:raise ValueError('Amal noma’lum.')
                return self.reply(200,{'data':result})
            if self.path in ('/api/customer_check','/api/customer_check_send'):
                with closing(C.conn()) as c:
                    c.execute('PRAGMA query_only=ON');c.execute('BEGIN')
                    if role=='business' and not O.all_business(c,u['id']):raise PermissionError('Ruxsat o‘zgargan.')
                    if role=='sales_delegate':O.global_right(c,u['id'],'sales_manage')
                    s=V.get_check(c,d.get('customer'),d['check']) if d.get('check') else V.statement(c,d.get('customer'),d.get('start'))
                s=P.public_view(s)
                digest=hashlib.sha256(json.dumps(s,sort_keys=True,ensure_ascii=False).encode()).hexdigest()
                if self.path.endswith('_send'):
                    if d.get('digest')!=digest:raise ValueError('Hisob o‘zgargan. Chekni qayta oching.')
                    result={'pages':P.send_to_admin(TOKEN,u['id'],s)}
                else:result={**s,'digest':digest}
            elif self.path=='/api/analytics':
                with closing(C.conn()) as c:
                    c.execute('PRAGMA query_only=ON');c.execute('BEGIN');result=WA.search(c,u['id'],ADMIN,d.get('filters'))
            elif self.path=='/api/view':
                with closing(C.conn()) as c:
                    c.execute('PRAGMA query_only=ON');c.execute('BEGIN');result=data(c,d.get('view'),d.get('start'),d.get('end'),light=True)
            else:
                with C.tx() as c:result=action(c,u,d.get('cmd'),d.get('args'),d.get('requestId'))
            self.reply(200,{'data':result})
        except PermissionError as e:self.reply(403,{'error':str(e)})
        except (ValueError,TypeError,KeyError,AttributeError,sqlite3.IntegrityError) as e:self.reply(400,{'error':str(e) if isinstance(e,ValueError) else 'Ma’lumotni tekshiring.'})
        except Exception as e:
            logging.error('Mini App error: %s',type(e).__name__);self.reply(500,{'error':'Server xatosi. Keyinroq qayta urinib ko‘ring.'})

if __name__=='__main__':
    if not TOKEN or not ADMIN or not C.DB.is_file():raise SystemExit('Bot konfiguratsiyasi yoki baza topilmadi.')
    with closing(C.conn()) as c:c.execute('SELECT id FROM companies LIMIT 1').fetchone()
    MiniServer(('127.0.0.1',8765),Handler).serve_forever()
