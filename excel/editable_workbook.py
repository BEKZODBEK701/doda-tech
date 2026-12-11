"""Explicit administrator corrections. Reports remain derived, never silently deleted."""
import hashlib,json,re,sqlite3,os,uuid
from openpyxl.styles import Protection,PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
import core as C,workbook as W

# title, table, key, editable columns, fixed columns shown for context, delete allowed
SPECS=[
 ('Tahrir banklar','banks','id',('limit_krw','opening'),('company','bank','kind'),False),
 ('Tahrir kartalar','cards','id',('holder','prefix','suffix'),('bank_id',),True),
 ('Tahrir manzillar','profiles','id',('recipient','address','phone','postcode'),('store','account'),True),
 ('Tahrir xaridlar','orders','id',('number','dt','card','profile'),('store','charge','historical'),False),
 ('Tahrir mahsulotlar','lots','id',('model','cpu','gpu','ram','ssd','display','os','color','qty','cost'),('order_id','arrived','picked','canceled'),False),
 ('Tahrir oddiy sotuvlar','sales','id',('customer','usd_cents','dt'),('model','qty'),False),
 ('Tahrir mijozlar','customers','id',('name',),(),True),
 ('Tahrir xarajatlar','expenses','id',('person','description','amount','source','dt'),('company',),True),
 ('Tahrir bank tolovlari','bank_events','id',('amount','dt','note'),('bank_id','kind','order_id'),True),
 ('Tahrir mijoz tolovlari','customer_payments','id',('amount','dt'),('customer',),True),
 ('Tahrir kompaniya tolov','company_payments','id',('amount','dt'),('company',),True),
 ('Tahrir qaytarilgan pul','reimbursements','id',('amount','dt'),('company','person'),True),
]
LABEL={'number':'Buyurtma raqami','card':'Karta ID','profile':'Manzil ID','charge':'Buyurtma jami KRW','historical':'Tarixiy 0/1','arrived':'Yetib kelgan','usd_cents':'Bir dona USD','name':'Nomi','limit_krw':'Limit KRW','company':'Kompaniya ID','bank':'Bank','kind':'Turi','opening':'Boshlang‘ich balans','holder':'Karta egasi','prefix':'Birinchi 8','suffix':'Oxirgi 4','bank_id':'Bank ID','recipient':'ID egasi','address':'Manzil','phone':'Telefon (mask)','postcode':'Pochta indeksi','store':'Platforma','account':'Akkaunt','model':'Model','cpu':'CPU','gpu':'GPU','ram':'RAM','ssd':'SSD','display':'Display','os':'OS','color':'Rang','order_id':'Buyurtma ID','qty':'Soni','cost':'Xarid jami KRW','picked':'Olingan','canceled':'Bekor','person':'Kim','description':'Izoh','amount':'Summa (USD sent / KRW)','source':'Manba','dt':'Sana','note':'Izoh','customer':'Mijoz ID'}

def digest(row):
    return hashlib.sha256(json.dumps(list(row),ensure_ascii=False,separators=(',',':')).encode()).hexdigest()

def has(c,t):return bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",(t,)).fetchone())

def refs(c,t):
    # Fixed schema metadata, not Excel-controlled SQL.
    for (table,) in C.rows(c,"SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"):
        if not re.fullmatch(r'[A-Za-z0-9_]+',table):continue
        for fk in C.rows(c,f'PRAGMA foreign_key_list("{table}")'):
            if fk[2]==t and re.fullmatch(r'[A-Za-z0-9_]+',fk[3]):yield table,fk[3]

def linked(c,t,rid,exclude=()):
    return any(tab not in exclude and c.execute(f'SELECT 1 FROM "{tab}" WHERE "{col}"=? LIMIT 1',(rid,)).fetchone() for tab,col in refs(c,t))

def revision(c,t,rid):
    prefix=f'edit:{t}:{rid}:'
    return C.one(c,'SELECT COALESCE(MAX(id),0) FROM audit WHERE ref>=? AND ref<?',(prefix,prefix+'\uffff'))[0]

def version(c,t,row):return digest((*row,revision(c,t,row[0])))

def input_digest(values):
    from decimal import Decimal
    from datetime import date,datetime
    def val(x):
        if x is None or x=='':return ''
        if isinstance(x,(int,float)) and not isinstance(x,bool):return str(Decimal(str(x)).normalize())
        if isinstance(x,(date,datetime)):return x.isoformat()
        return str(x)
    return digest(tuple(val(v) for v in values))

def backup():
    dest=C.ROOT/'backups'/('excel-edit-'+uuid.uuid4().hex+'.db')
    dest.parent.mkdir(parents=True,exist_ok=True,mode=0o700)
    a=C.conn();b=sqlite3.connect(dest)
    try:a.backup(b)
    finally:a.close();b.close()
    os.chmod(dest,0o600)

def query(c,spec):
    _,t,k,fields,fixed,_=spec
    where=" WHERE kind IN ('payment','deposit') AND order_id IS NULL" if t=='bank_events' else ''
    if t=='sales' and has(c,'export_lines'):where=' WHERE NOT EXISTS (SELECT 1 FROM export_lines e WHERE e.sale=sales.id)'
    if t=='customer_payments':
        # Linked FX/settlement rows require the original Mini App correction logic.
        where=' WHERE 1=1'+''.join(f' AND NOT EXISTS (SELECT 1 FROM "{tab}" x WHERE x."{col}"=customer_payments.id)' for tab,col in refs(c,t))
    return C.rows(c,f'SELECT {k},{",".join(fields+fixed)} FROM {t}'+where+f' ORDER BY {k}')

def headers(spec):
    _,t,k,fields,fixed,_=spec
    return ['ID','Amal (TAHRIR / OCHIR)']+[('Summa USD' if t=='customer_payments' and x=='amount' else 'Summa KRW' if x=='amount' else LABEL[x]) for x in fields+fixed]+['Asl (bot)','Versiya (bot)']

def add_sheets(w):
    with C.tx() as c:
        for spec in SPECS:
            title,t,k,fields,fixed,delete=spec
            s=w.create_sheet(title); h=headers(spec);W.style(s,h,readonly=True)
            s.column_dimensions['B'].width=30
            for col in (len(h)-1,len(h)):s.column_dimensions[__import__('openpyxl').utils.get_column_letter(col)].hidden=True
            s.protection.autoFilter=False
            for i,row in enumerate(query(c,spec),2):
                vals=[row[0],None,*list(row)[1:]]
                if t=='customer_payments':vals[2]=row['amount']/100
                if t=='sales':vals[3]=row['usd_cents']/100
                vals.extend([input_digest(vals[2:2+len(fields)]),version(c,t,row)])
                for j,v in enumerate(vals,1):
                    cell=s.cell(i,j);W.safe_text(cell,v)
                    if 2<=j<=2+len(fields):
                        cell.protection=Protection(locked=False);cell.fill=PatternFill('solid',fgColor='DBEED5')
                    if j>=3 and j<3+len(fields) and fields[j-3] in ('prefix','suffix','postcode','phone','number'):cell.number_format='@'
            s.auto_filter.ref=f'A1:{__import__("openpyxl").utils.get_column_letter(len(h)-2)}{max(1,s.max_row)}'

def canonical(t,fields,values):
    out=[]
    for f,v in zip(fields,values):
        if f=='usd_cents' or f=='amount' and t=='customer_payments':v=C.money(v)
        elif f in ('amount','limit_krw','opening','qty','cost','customer','card','profile'):v=C.num(v, f in ('limit_krw','opening','cost'))
        elif f=='dt':
            if t=='orders':
                from datetime import datetime
                v=C.purchase_date((v.date().isoformat() if not any((v.hour,v.minute,v.second)) else v.isoformat(timespec='seconds')) if isinstance(v,datetime) else v)
            else:v=C.day(v)
        elif f in ('prefix','suffix'):
            v=str(v or '').strip()
            if not re.fullmatch(r'\d{8}' if f=='prefix' else r'\d{4}',v):raise ValueError('Karta: 8+4 raqam kerak.')
        elif f=='phone':v=C.phone_mask(v)
        elif f=='postcode':v=str(v or '').strip()
        elif f=='source':
            v=str(v or '').strip().lower()
            if v not in ('personal','company'):raise ValueError('Manba personal yoki company.')
        elif f in ('cpu','gpu','ram','ssd','display','os','color','note'):v=str(v or '').strip()
        else:v=C.val(v,f)
        if t=='lots' and re.search(r'[가-힣]',str(v)):raise ValueError('Model va parametrlar inglizcha bo‘lsin.')
        out.append(v)
    if t=='profiles':out[3]=C.postal(out[3],out[1])
    return out

def apply(w):
    if not any(spec[0] in w for spec in SPECS):return 0
    edits=[];seen=set()
    for spec in SPECS:
        title,t,k,fields,fixed,delete=spec
        if title not in w:continue
        s=w[title];h=headers(spec)
        if [s.cell(1,j).value for j in range(1,len(h)+1)]!=h or s.max_row>20000:raise ValueError(title+': ustunlar noto‘g‘ri.')
        for i in range(2,s.max_row+1):
            cells=[s.cell(i,j) for j in range(1,len(h)+1)]
            action=str(cells[1].value or '').strip().upper().replace('‘','').replace('’','').replace("'",'')
            if not action:
                if cells[0].value is None:continue
                if input_digest([x.value for x in cells[2:2+len(fields)]])==cells[-2].value:continue
                action='TAHRIR'
            if any(x.data_type=='f' for x in cells):raise ValueError(title+': formula mumkin emas.')
            if action not in ('TAHRIR','OCHIR') or action=='OCHIR' and not delete:raise ValueError(title+': amal ruxsat etilmagan.')
            rid=C.num(cells[0].value);base=str(cells[-1].value or '')
            if not re.fullmatch('[0-9a-f]{64}',base) or (t,rid) in seen:raise ValueError(title+': ID / versiya xato.')
            seen.add((t,rid));vals=canonical(t,fields,[x.value for x in cells[2:2+len(fields)]]) if action=='TAHRIR' else []
            edits.append((spec,rid,base,action,vals))
    if not edits:return 0
    backup();count=0
    with C.tx() as c:
        affected=set();changed_orders=set()
        for spec,rid,base,action,vals in edits:
            title,t,k,fields,fixed,delete=spec
            ref=f'edit:{t}:{rid}:'+digest((base,action,*vals))
            if c.execute('SELECT 1 FROM audit WHERE ref=?',(ref,)).fetchone():continue
            old=c.execute(f'SELECT {k},{",".join(fields+fixed)} FROM {t} WHERE {k}=?',(rid,)).fetchone()
            if old is None or version(c,t,old)!=base:raise ValueError(f'{title} ID {rid}: baza o‘zgargan; eski Excelni qo‘llamang.')
            current=dict(old)
            if t=='bank_events' and (current['kind'] not in ('payment','deposit') or current['order_id'] is not None):raise ValueError('Xarid/refund tarixini bu yerda tahrirlab bo‘lmaydi.')
            if t=='customer_payments' and linked(c,t,rid):raise ValueError('Kurs yoki boshqa hisobga bog‘langan to‘lovni Mini App orqali tahrirlang.')
            if t in ('expenses','reimbursements'):affected.add((current['company'],current['person']))
            if action=='OCHIR':
                if linked(c,t,rid):raise ValueError(f'{title} ID {rid}: bog‘langan yozuvni o‘chirib bo‘lmaydi.')
                c.execute(f'DELETE FROM {t} WHERE {k}=?',(rid,)) # SQLite foreign keys protect dependent records
            else:
                if t=='banks':
                    if (current['kind']=='debit' and vals[0]!=0) or (current['kind']=='credit' and vals[0]<=0):raise ValueError('Bank limiti noto‘g‘ri.')
                if t=='cards':
                    b=C.one(c,'SELECT bank FROM banks WHERE id=?',(current['bank_id'],))[0]
                    if c.execute('SELECT 1 FROM cards k JOIN banks b ON b.id=k.bank_id WHERE b.bank=? AND k.prefix=? AND k.suffix=? AND k.id<>?',(b,vals[1],vals[2],rid)).fetchone():raise ValueError('Karta takrorlangan.')
                if t=='profiles' and ('*' in C.mask_key(vals[0]) or '*' in C.mask_key(vals[1])) and not vals[2]:raise ValueError('Niqoblangan profil uchun telefon kerak.')
                if t=='orders':
                    newnum,newdt,newcard,newprofile=vals
                    if current['store']=='Dyson':newnum=C.dyson_order_number(newnum);vals[0]=newnum
                    if current['store']=='Dyson' and re.fullmatch(r'\d{12}',newnum):
                        if c.execute('SELECT 1 FROM orders WHERE store=? AND UPPER(TRIM(number)) IN (?,?,?,?) AND id<>?',('Dyson',newnum,'KCP'+newnum,'#'+newnum,'#KCP'+newnum,rid)).fetchone():raise ValueError('Takroriy Dyson buyurtmasi.')
                    oldbank=C.one(c,'SELECT bank_id FROM cards WHERE id=?',(current['card'],))[0]
                    newbank=C.one(c,'SELECT bank_id FROM cards WHERE id=?',(newcard,))[0]
                    if oldbank!=newbank:raise ValueError('Boshqa bank hisobiga o‘tkazish Mini App orqali amalga oshiriladi.')
                    if C.one(c,'SELECT store FROM profiles WHERE id=?',(newprofile,))[0]!=current['store']:raise ValueError('Manzil platformaga mos emas.')
                    if newdt!=current['dt'] or newcard!=current['card']:
                        if c.execute("SELECT 1 FROM bank_events WHERE order_id=? AND kind='refund'",(rid,)).fetchone():raise ValueError('Refund bor buyurtma sanasi/kartasini Mini App orqali tuzating.')
                        if any(linked(c,'lots',r[0],('serials','pickup_events')) for r in C.rows(c,'SELECT id FROM lots WHERE order_id=?',(rid,))):raise ValueError('Sotilgan yoki bog‘langan buyurtma sanasi/kartasi bu yerda o‘zgarmaydi.')
                        if c.execute('SELECT 1 FROM pickup_events p JOIN lots l ON l.id=p.lot WHERE l.order_id=? AND substr(p.dt,1,10)<?',(rid,newdt[:10])).fetchone():raise ValueError('Xarid sanasi yuk olingan sanadan keyin bo‘lmasin.')
                        c.execute("UPDATE bank_events SET dt=?,card=? WHERE order_id=? AND kind='purchase'",(newdt,newcard,rid))
                if t=='lots':
                    if vals[0]!=current['model'] and linked(c,'lots',rid,('serials','pickup_events')):raise ValueError('Sotilgan yoki bog‘langan mahsulot modelini alohida tuzatish kerak.')
                    if vals[8]!=current['qty'] or vals[9]!=current['cost']:
                        order=current['order_id']
                        if any(linked(c,'lots',r[0],('serials','pickup_events')) for r in C.rows(c,'SELECT id FROM lots WHERE order_id=?',(order,))):raise ValueError('Sotilgan yoki bog‘langan xarid soni/narxi bu yerda o‘zgarmaydi.')
                        if c.execute("SELECT 1 FROM bank_events WHERE order_id=? AND kind='refund'",(order,)).fetchone():raise ValueError('Refund bor xarid soni/narxini Mini App orqali tuzating.')
                        if vals[8]<current['arrived']+current['canceled'] or vals[8]<C.one(c,'SELECT COUNT(*) FROM serials WHERE lot=?',(rid,))[0]:raise ValueError('Soni yetib kelgan/bekor/seriya sonidan kam.')
                        changed_orders.add(order)
                if t=='sales':
                    if linked(c,'sales',rid,('allocations',)) or c.execute('SELECT 1 FROM allocations WHERE sale=? AND returned>0',(rid,)).fetchone():raise ValueError('Eksport yoki qaytarilgan sotuvni Mini App orqali tuzating.')
                    if c.execute('SELECT 1 FROM allocations a JOIN lots l ON l.id=a.lot JOIN orders o ON o.id=l.order_id WHERE a.sale=? AND substr(o.dt,1,10)>?',(rid,vals[2])).fetchone():raise ValueError('Sotuv sanasi xariddan oldin.')
                c.execute(f'UPDATE {t} SET '+','.join(f'{f}=?' for f in fields)+f' WHERE {k}=?',(*vals,rid))
                if t=='bank_events':
                    c.execute('UPDATE bank_events SET delta=? WHERE id=?',((-1 if current['kind']=='payment' else 1)*vals[0],rid))
                if t=='expenses':affected.add((current['company'],vals[0]))
            C.audit(c,'excel-admin',json.dumps({'table':t,'id':rid,'action':action,'before':list(old),'after':vals},ensure_ascii=False),ref);count+=1
        for order in changed_orders:
            r=C.one(c,'SELECT * FROM orders WHERE id=?',(order,));total=C.one(c,'SELECT COALESCE(SUM(cost),0) FROM lots WHERE order_id=?',(order,))[0]
            events=C.rows(c,"SELECT * FROM bank_events WHERE order_id=? AND kind='purchase'",(order,))
            if not r['historical']:
                if len(events)!=(1 if r['charge'] else 0) or events and events[0]['amount']!=r['charge']:raise ValueError('Xarid va bank tarixi mos emas.')
                if events and total:
                    e=events[0];sign=-1 if e['delta']<0 else 1;c.execute('UPDATE bank_events SET amount=?,delta=? WHERE id=?',(total,sign*total,e['id']))
                elif events:c.execute('DELETE FROM bank_events WHERE id=?',(events[0]['id'],))
                elif total:
                    bank=C.one(c,'SELECT bank_id FROM cards WHERE id=?',(r['card'],))[0];C.event(c,bank,'purchase',total,r['dt'],r['card'],order,note='Excel tahriri')
            c.execute('UPDATE orders SET charge=? WHERE id=?',(total,order));C.audit(c,'excel-admin',json.dumps({'order':order,'charge_before':r['charge'],'charge_after':total}))
        for co,person in affected:
            if C.employee_balance(c,co,person)<0:raise ValueError('Xodimga qaytarilgan pul xarajatdan ortib ketadi.')
        if c.execute('PRAGMA foreign_key_check').fetchone():raise ValueError('Bog‘langan yozuvlarni o‘zgartirish mumkin emas.')
    return count
