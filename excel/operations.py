"""Restricted company-scoped staff access and shop cost settlements."""
import json,re
import core as C
def has(c,t):return bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",(t,)).fetchone())
RIGHTS=('pickup','stock','orders','prices','expenses','banks','pick','analytics','expense_add','product_edit','order_finance','expense_edit','expense_reimburse','bank_edit','bank_pay','sales_read','sales_manage','shop_read','shop_manage','profit_read','business_all')
def get(c,uid):
 if not has(c,'operations_staff'):return None
 r=c.execute('SELECT * FROM operations_staff WHERE uid=?',(uid,)).fetchone()
 if r is None:return None
 return {**dict(r),'companies':json.loads(r['companies']),'rights':json.loads(r['rights'])}
def list_staff(c):
 return [get(c,r[0]) for r in c.execute('SELECT uid FROM operations_staff ORDER BY name,uid')] if has(c,'operations_staff') else []
def grant(c,actor,admin,d):
 if actor!=admin:raise PermissionError('Faqat administrator.')
 uid=str(d.get('uid',''));name=d.get('name');on=d.get('enabled');cos=d.get('companies');rights=d.get('rights')
 if not re.fullmatch(r'[1-9][0-9]{0,15}',uid) or int(uid)==admin or type(on) is not bool or not isinstance(name,str) or not name.strip() or len(name)>80 or not isinstance(cos,list) or not isinstance(rights,list) or any(type(x) is not int for x in cos) or any(not isinstance(x,str) or x not in RIGHTS for x in rights):raise ValueError('Xodim yoki ruxsatlar noto‘g‘ri.')
 if not set(cos)<={x[0] for x in C.rows(c,'SELECT id FROM companies')}:raise ValueError('Kompaniya topilmadi.')
 rights=set(rights)
 if 'pick' in rights:rights.add('pickup')
 if 'expense_add' in rights:rights.add('expenses')
 if 'prices' in rights:rights.add('orders')
 if 'product_edit' in rights:rights.add('orders')
 if 'order_finance' in rights:rights.update(('orders','prices'))
 if rights & {'expense_edit','expense_reimburse'}:rights.add('expenses')
 if rights & {'bank_edit','bank_pay'}:rights.add('banks')
 if 'sales_manage' in rights:rights.add('sales_read')
 if 'shop_manage' in rights:rights.add('shop_read')
 if on and rights & {'business_all','sales_read','sales_manage','shop_read','shop_manage'}:
  if set(cos)!={x[0] for x in C.rows(c,'SELECT id FROM companies')}:raise ValueError('Umumiy mijoz / do‘kon yoki to‘liq biznes huquqi uchun barcha kompaniyalarni tanlang.')
 if 'business_all' in rights:rights.add('analytics')
 if on and (not cos or not rights):raise ValueError('Kompaniya va ruxsat tanlang.')
 if has(c,'shop_managers') and c.execute('SELECT 1 FROM shop_managers WHERE uid=?',(int(uid),)).fetchone():raise ValueError('Manager roli mavjud. Uni Do‘kon bo‘limidan boshqaring.')
 c.execute('CREATE TABLE IF NOT EXISTS operations_staff(uid INTEGER PRIMARY KEY,name TEXT NOT NULL,enabled INTEGER NOT NULL,companies TEXT NOT NULL,rights TEXT NOT NULL)')
 c.execute('INSERT INTO operations_staff VALUES(?,?,?,?,?) ON CONFLICT(uid) DO UPDATE SET name=excluded.name,enabled=excluded.enabled,companies=excluded.companies,rights=excluded.rights',(int(uid),name.strip(),int(on),json.dumps(sorted(set(cos))),json.dumps(sorted(rights))))
 C.audit(c,actor,'operations_staff:'+uid+':'+str(on));return {'saved':True}
def checked(c,uid,view):
 r=get(c,uid)
 if not r or not r['enabled'] or view not in r['rights']:raise PermissionError('Bu bo‘limga ruxsat yo‘q.')
 return r
def view(c,uid,v):
 if v=='staff_home':
  r=get(c,uid)
  if not r or not r['enabled']:raise PermissionError('Ruxsat yopilgan.')
  companies=[dict(x) for x in C.rows(c,'SELECT id,name FROM companies')]
  rights=r['rights'] if set(r['companies'])=={x['id'] for x in companies} else [k for k in r['rights'] if k not in ('business_all','sales_read','sales_manage','shop_read','shop_manage')]
  return {'name':r['name'],'rights':rights,'companies':[x for x in companies if x['id'] in r['companies']]}
 r=checked(c,uid,'expense_reimburse' if v=='expense_balance' else v);cos=set(r['companies']);names=dict(C.rows(c,'SELECT id,name FROM companies'))
 if v=='expense_balance':
  out=[]
  for x in C.rows(c,"SELECT DISTINCT company,person FROM expenses WHERE source='personal' ORDER BY person"):
   if x['company'] in cos:
    b=C.employee_balance(c,x['company'],x['person'])
    if b>0:out.append({'company_id':x['company'],'company':names[x['company']],'person':x['person'],'balance':b,**expense_period_person(c,x['company'],x['person'],C.today()[:7]+'-01',C.today())})
  return out
 if v=='stock':return [{**{k:x[k] for k in ('id','model','cpu','gpu','ram','ssd','display','available')},'company':names[x['company']]} for x in C.inventory(c) if x['company'] in cos and x['available']>0]
 if v in ('orders','pickup'):
  q='''SELECT l.id,l.model,l.cpu,l.gpu,l.ram,l.ssd,l.display,l.os,l.color,l.qty,l.cost,o.id order_id,l.qty-l.picked-l.canceled remaining,o.number,o.dt,o.store,b.company,p.recipient,p.address,p.phone,p.postcode FROM lots l JOIN orders o ON o.id=l.order_id JOIN profiles p ON p.id=o.profile JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id ORDER BY o.dt DESC,l.id DESC'''
  keys=('id','model','cpu','gpu','ram','ssd','display','number','dt','store','qty')
  if v=='pickup':keys+=('remaining','recipient','address','phone','postcode')
  elif 'prices' in r['rights']:keys+=('cost',)
  out=[]
  for x in C.rows(c,q):
   if x['company'] not in cos or (v=='pickup' and x['remaining']<=0):continue
   item={**{k:x[k] for k in keys},'company':names[x['company']]}
   if v=='pickup':item['can_pick']='pick' in r['rights']
   elif 'product_edit' in r['rights']:
    import hashlib
    fields=('model','cpu','gpu','ram','ssd','display','os','color')
    item.update(os=x['os'],color=x['color'],version=hashlib.sha256(json.dumps([x[k] for k in fields],ensure_ascii=False).encode()).hexdigest())
   if v=='orders' and 'order_finance' in r['rights']:item['order_id']=x['order_id'];item['can_finance']=True
   out.append(item)
  return out
 if v=='expenses':
  out=[]
  for x in C.rows(c,'SELECT * FROM expenses ORDER BY dt DESC,id DESC'):
   if x['company'] not in cos:continue
   item={**{k:x[k] for k in ('dt','person','description','amount','source')},'company':names[x['company']]}
   if 'expense_edit' in r['rights']:
    import hashlib
    item.update(id=x['id'],version=hashlib.sha256(json.dumps([x[k] for k in ('person','description','amount','source','dt')],ensure_ascii=False).encode()).hexdigest())
   out.append(item)
  return out
 if v=='banks':
  out=[]
  for x in C.rows(c,'SELECT * FROM banks'):
   if x['company'] not in cos:continue
   b=C.status(c,x['id'])['balance'];item={'company':names[x['company']],'bank':x['bank'],'kind':x['kind'],'balance':b,'available':x['limit_krw']-b if x['kind']=='credit' else b}
   if 'bank_edit' in r['rights']:item.update(id=x['id'],company_id=x['company'],limit_krw=x['limit_krw'],opening=x['opening'],cards=[dict(z) for z in C.rows(c,'SELECT id,holder,prefix,suffix FROM cards WHERE bank_id=?',(x['id'],))],can_edit=True)
   if 'bank_pay' in r['rights']:item.update(id=x['id'],can_pay=True)
   out.append(item)
  return out
 raise PermissionError('Bu bo‘limga ruxsat yo‘q.')
def pick(c,uid,args,req):
 r=checked(c,uid,'pick')
 if not isinstance(args,list) or len(args)!=2 or any(not isinstance(x,str) or len(x)>50 for x in args) or not isinstance(req,str) or not re.fullmatch('[a-f0-9-]{36}',req):raise ValueError('Amal noto‘g‘ri.')
 lot=C.num(args[0]);co=C.one(c,'SELECT b.company FROM lots l JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id WHERE l.id=?',(lot,))[0]
 if co not in r['companies']:raise PermissionError('Kompaniyaga ruxsat yo‘q.')
 ref=f'mini:{uid}:{req}'
 if c.execute('SELECT 1 FROM audit WHERE ref=?',(ref,)).fetchone():return {'saved':True,'duplicate':True}
 C.pick(c,lot,args[1],actor=str(uid),worker=r['name']);C.audit(c,uid,'staff_pick:'+str(lot),ref);return {'saved':True}

def shop_debts(c):
 out=[]
 for co,name in C.rows(c,'SELECT id,name FROM companies ORDER BY name'):
  owed=c.execute('''SELECT COALESCE(SUM(s.cost),0) FROM shop_stock s JOIN lots l ON l.id=s.lot JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id WHERE b.company=?''',(co,)).fetchone()[0] if has(c,'shop_stock') else 0
  rows=[dict(x) for x in C.rows(c,'SELECT * FROM shop_company_payments WHERE company=? ORDER BY dt,id',(co,))] if has(c,'shop_company_payments') else []
  paid=sum(x['amount'] for x in rows)
  if owed or rows:out.append({'id':co,'name':name,'owed':owed,'paid':paid,'balance':owed-paid,'payments':rows})
 return out
def shop_pay(c,args):
 import export_sales as E
 co,amount,dt,note=args;co=C.company(c,co);amount=E.won(amount);dt=E.valid_date(dt);note=C.val(note)
 row=next((x for x in shop_debts(c) if x['id']==co),None)
 if not row or amount>row['balance']:raise ValueError('To‘lov do‘kon qarzidan ortiq.')
 # No backdated payment before the corresponding available transferred cost.
 eligible=c.execute('''SELECT COALESCE(SUM(s.cost),0) FROM shop_stock s JOIN lots l ON l.id=s.lot JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id WHERE b.company=? AND s.dt<=?''',(co,dt)).fetchone()[0]
 if amount+row['paid']>eligible or any(x['dt']>dt for x in row['payments']):raise ValueError('To‘lov sanasi tannarx transferi yoki oldingi to‘lov bilan mos emas.')
 c.execute('CREATE TABLE IF NOT EXISTS shop_company_payments(id INTEGER PRIMARY KEY,company INTEGER NOT NULL REFERENCES companies,amount INTEGER NOT NULL CHECK(amount>0),dt TEXT NOT NULL,note TEXT NOT NULL)')
 return C.insert(c,'INSERT INTO shop_company_payments(company,amount,dt,note) VALUES(?,?,?,?)',(co,amount,dt,note))


def staff_expense(c,uid,args,req):
 import export_sales as E
 r=checked(c,uid,'expense_add')
 if not isinstance(args,list) or len(args)!=4 or any(not isinstance(x,str) or len(x)>500 for x in args) or not isinstance(req,str) or not re.fullmatch('[a-f0-9-]{36}',req):raise ValueError('Amal noto‘g‘ri.')
 co,desc,amount,dt=args;co=C.num(co)
 if co not in r['companies']:raise PermissionError('Kompaniyaga ruxsat yo‘q.')
 ref=f'mini:{uid}:{req}'
 if c.execute('SELECT 1 FROM audit WHERE ref=?',(ref,)).fetchone():return {'saved':True,'duplicate':True}
 if any(x['uid']!=uid and x['name'].strip().casefold()==r['name'].strip().casefold() and co in x['companies'] for x in list_staff(c)):raise ValueError('Bir xil ismli xodimlar bor. Administrator ismlarni ajratsin.')
 i=C.expense(c,str(co),r['name'],desc,E.won(amount),'personal',E.valid_date(dt));C.audit(c,uid,'staff_expense:'+str(i),ref);return {'saved':True,'id':i}


# Permissions are checked in the same transaction as the write. Never trust the UI.
def all_business(c,uid):
 r=get(c,uid)
 return bool(r and r['enabled'] and 'business_all' in r['rights'] and set(r['companies'])=={x[0] for x in C.rows(c,'SELECT id FROM companies')})

def global_right(c,uid,right):
 r=checked(c,uid,right)
 if set(r['companies'])!={x[0] for x in C.rows(c,'SELECT id FROM companies')}:raise PermissionError('Umumiy bo‘lim uchun barcha kompaniyalarga ruxsat kerak.')
 return r

SALES_COMMANDS={'customer_v2_create','customer_v2_pay','export_create','export_receipt','export_exchange','export_costs','sales_edit_line','sales_edit_payment','sale_return_safe'}
SHOP_COMMANDS={'shop_transfer','shop_sell','shop_credit_sell','shop_credit_pay','shop_exchange','shop_expense','shop_company_pay'}
def require_scope(c,uid,right,co):
 r=checked(c,uid,right)
 if co not in r['companies']:raise PermissionError('Kompaniyaga ruxsat yo‘q.')
 return r

def order_scope(c,order):
 return C.one(c,'SELECT b.company FROM orders o JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id WHERE o.id=?',(C.num(order),))[0]

def authorize_action(c,uid,cmd,args):
 if not isinstance(args,list) or not args or any(not isinstance(a,str) for a in args):raise ValueError('Amal noto‘g‘ri.')
 if cmd in SALES_COMMANDS:return global_right(c,uid,'sales_manage')
 if cmd in SHOP_COMMANDS:return global_right(c,uid,'shop_manage')
 direct={'edit_product':'product_edit','finance_edit_order':'order_finance','finance_cancel_order':'order_finance','finance_refund_order':'order_finance','edit_expense':'expense_edit','reimburse':'expense_reimburse','bank':'bank_edit','card':'bank_edit','edit_bank':'bank_edit','edit_card':'bank_edit','pay':'bank_pay','deposit':'bank_pay'}
 if cmd not in direct:raise PermissionError('Bu amalga ruxsat yo‘q.')
 right=direct[cmd];checked(c,uid,right)
 if cmd=='edit_product':co=C.one(c,'SELECT b.company FROM lots l JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id WHERE l.id=?',(C.num(args[0]),))[0]
 elif cmd.startswith('finance_'):co=order_scope(c,args[0])
 elif cmd=='edit_expense':co=C.one(c,'SELECT company FROM expenses WHERE id=?',(C.num(args[0]),))[0]
 elif cmd in ('reimburse','bank'):co=C.company(c,args[0])
 elif cmd=='edit_card':co=C.one(c,'SELECT b.company FROM cards k JOIN banks b ON b.id=k.bank_id WHERE k.id=?',(C.num(args[0]),))[0]
 else:co=C.one(c,'SELECT company FROM banks WHERE id=?',(C.num(args[0]),))[0]
 return require_scope(c,uid,right,co)


# Calendar reports only: no financial data is reset or deleted on month rollover.
def expense_period_person(c,co,person,start,end):
 def amount(table,where,args):
  return c.execute('SELECT COALESCE(SUM(amount),0) FROM '+table+' WHERE company=? AND person=? '+where,(co,person,*args)).fetchone()[0]
 a="AND source='personal' "
 old=amount('expenses',a+'AND substr(dt,1,10)<?',(start,))-amount('reimbursements','AND substr(dt,1,10)<?',(start,))
 spent=amount('expenses',a+'AND substr(dt,1,10) BETWEEN ? AND ?',(start,end))
 returned=amount('reimbursements','AND substr(dt,1,10) BETWEEN ? AND ?',(start,end))
 return {'opening':old,'period_spent':spent,'period_returned':returned,'closing':old+spent-returned}

def month_rows(c):
 # Revenue is net of recorded returns and assigned to original sale month.
 # Profit is actual, only fully settled export batches, assigned to sale month.
 import export_sales as E
 from collections import defaultdict
 from datetime import date
 import calendar
 data=defaultdict(lambda:dict(purchase=0,refund=0,sale=0,qty=0,expense=0,personal=0,reimbursed=0,profit=0,settled=0,pending=0))
 def put(q,key):
  for co,m,v in C.rows(c,q):
   if m:data[co,m][key]=v or 0
 join=' FROM orders o JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id '
 put('SELECT b.company,substr(o.dt,1,7),SUM(o.charge)'+join+'GROUP BY 1,2','purchase')
 put("SELECT b.company,substr(e.dt,1,7),SUM(e.amount) FROM bank_events e JOIN banks b ON b.id=e.bank_id WHERE e.kind='refund' GROUP BY 1,2",'refund')
 join=' FROM sales s JOIN allocations a ON a.sale=s.id JOIN lots l ON l.id=a.lot JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id '
 put('SELECT b.company,substr(s.dt,1,7),SUM(s.usd_cents*(a.qty-a.returned))'+join+'GROUP BY 1,2','sale')
 put('SELECT b.company,substr(s.dt,1,7),SUM(a.qty-a.returned)'+join+'GROUP BY 1,2','qty')
 put('SELECT company,substr(dt,1,7),SUM(amount) FROM expenses GROUP BY 1,2','expense')
 put("SELECT company,substr(dt,1,7),SUM(amount) FROM expenses WHERE source='personal' GROUP BY 1,2",'personal')
 put('SELECT company,substr(dt,1,7),SUM(amount) FROM reimbursements GROUP BY 1,2','reimbursed')
 if E.exists(c):
  names={r[1]:r[0] for r in C.rows(c,'SELECT id,name FROM companies')}
  for row in C.rows(c,'SELECT id FROM export_batches'):
   b=E.get_batch(c,row[0]);m=b['dt'][:7]
   if b['ready']:
    for z in b['results']:
     d=data[names[z['company']],m];d['profit']+=z['profit'];d['settled']+=1
   else:
    for co in {l['company'] for l in b['lines'] if l['active_qty']>0}:data[co,m]['pending']+=1
 today=C.today();cur=today[:7];out=[]
 for co,name in C.rows(c,'SELECT id,name FROM companies ORDER BY id'):
  months={m for i,m in data if i==co}|{cur}
  for m in sorted(months,reverse=True):
   d=data[co,m];start=m+'-01';end=m+'-'+str(calendar.monthrange(int(m[:4]),int(m[5:]))[1]);end=min(end,today) if m==cur else end
   people=C.rows(c,"SELECT person FROM expenses WHERE company=? AND source='personal' UNION SELECT person FROM reimbursements WHERE company=?",(co,co))
   balances=[expense_period_person(c,co,r[0],start,end) for r in people]
   out.append(dict(company=co,name=name,month=m,**d,opening=sum(x['opening'] for x in balances),closing=sum(x['closing'] for x in balances)))
 return out
