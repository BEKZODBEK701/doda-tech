import core as C
import json
# Commands and workbook input share the exact same validation and database transaction.
SPEC={
'company':('admin','Kompaniya',['Nomi']),
'bank':('admin','Bank hisobi',['Kompaniya','Bank','Turi credit/debit','Limit KRW (debit 0)','Boshlang‘ich qarz yoki balans']),
'card':('admin','Karta',['Bank ID','Egasi','Birinchi 8','Oxirgi 4']),
'accountowner':('buyers','Akkaunt egasi',['Platforma','Akkaunt ID','Egasi']),
'profile':('buyers','Xarid akkaunti',['Platforma','Akkaunt (ixtiyoriy)','Oluvchi','Manzil']),
'purchase':('purchase','Xarid (bitta model)',['Platforma','Buyurtma raqami','Sana','Karta ID','Akkaunt (ixtiyoriy)','Oluvchi','Manzil','Model','CPU','RAM','SSD','Display','Soni','Haqiqiy karta summasi KRW','Tarixiy 0/1','GPU','Operatsion tizim','Rang']),
'pick':('pickup','Yuk olish',['Lot ID','Soni']),
'arrive':('pickup','Yetib kelgan',['Lot ID','Soni']),
'cancel':('returns','Bekor qilish',['Lot ID','Soni']),
'cardrefund':('returns','Karta refund',['Buyurtma ID','Summa KRW','Sana']),
'pay':('payments','Kredit to‘lovi',['Bank ID','Summa KRW','Sana']),
'deposit':('payments','Debit pul tashlash',['Bank ID','Summa KRW','Sana']),
'sale':('sale','Sotuv',['Mijoz','Model','Soni','Bir dona USD','Sana']),
'salelot':('sale','Lot bo‘yicha sotuv',['Mijoz','Model','Soni','Bir dona USD','Sana','Lot ID lar (vergul)']),
'salereturn':('returns','Mijoz qaytardi',['Sotuv ID','Soni']),
' transfer':('returns','Mijozga o‘tkazish',['Sotuv ID','Soni','Yangi mijoz','Bir dona USD','Sana']),
'customerpay':('customers','Mijoz to‘lovi',['Mijoz','Summa USD','Sana']),
'expense':('expenses','Xarajat',['Kompaniya','Kim to‘ladi','Izoh','Summa KRW','Manba personal/company','Sana']),
'reimburse':('expenses','Xodimga qaytarish',['Kompaniya','Kimga','Summa KRW','Sana']),
'companypay':('payments','Kompaniyaga to‘lov',['Kompaniya','Summa KRW','Sana']),
'serial':('stock','Seriya raqam',['Lot ID','Seriya']),
'staff':('admin','Xodim ruxsati',['Telegram ID','Ism','Ruxsatlar vergul bilan']),
}
SPEC['transfer']=SPEC.pop(' transfer')
def run(c,cmd,p,actor="excel-admin",worker=None):
    if cmd=='purchase' and len(p) in (14,15):p=list(p)+['','','']
    if cmd in ('profile','purchase') and len(p)==len(SPEC[cmd][2])-1:
        p=list(p);p.insert(1 if cmd=='profile' else 4,'')
    if cmd not in SPEC or len(p)!=len(SPEC[cmd][2]):raise ValueError('Ustunlar soni noto‘g‘ri.')
    if cmd=='company':return C.add_company(c,*p)
    if cmd=='bank':return C.group(c,*p)
    if cmd=='card':return C.add_card(c,*p)
    if cmd=='profile':return C.profile(c,C.store(p[0]),*p[1:])
    if cmd=='purchase':
        st,o,dt,k,a,r,ad,m,cpu,ram,ssd,disp,q,charge,h,gpu,os,color=p
        if str(h) not in ('0','1',''):raise ValueError('Tarixiy 0/1.')
        return C.purchase(c,dict(store=st,order_id=o,date=dt,card_id=k,account=a,recipient=r,address=ad,card_amount=charge,historical=str(h)=='1',items=[dict(model=m,cpu=cpu,ram=ram,ssd=ssd,display=disp,gpu=gpu,os=os,color=color,qty=q)]))
    if cmd=='pick':return C.pick(c,*p,actor=actor,worker=worker or 'Excel administrator')
    if cmd=='accountowner':
        st,ac,name=C.store(p[0]),C.val(p[1]),C.val(p[2]);c.execute('INSERT INTO account_owners VALUES(?,?,?) ON CONFLICT(store,account) DO UPDATE SET owner=excluded.owner',(st,ac,name));return ac
    if cmd=='arrive':
        l,q=map(C.num,p);r=C.one(c,'SELECT * FROM lots WHERE id=?',(l,));q+=r['arrived']
        if q>r['qty']-r['canceled']:raise ValueError('Yetib kelgan soni ortiqcha.')
        c.execute('UPDATE lots SET arrived=? WHERE id=?',(q,l));return l
    if cmd=='cancel':return C.cancel(c,*p)
    if cmd=='cardrefund':return C.refund(c,*p)
    if cmd in ('pay','deposit'):return C.event(c,C.num(p[0]),'payment' if cmd=='pay' else 'deposit',p[1],p[2])
    if cmd=='sale':return C.sale(c,*p)
    if cmd=='salelot':return C.sale(c,*p[:5],lot_ids=[C.num(x.strip()) for x in str(p[5]).split(',')])
    if cmd in ('salereturn','transfer'):
        if c.execute("SELECT 1 FROM sqlite_master WHERE name='export_lines'").fetchone() and c.execute('SELECT 1 FROM export_lines WHERE sale=?',(C.num(p[0]),)).fetchone():raise ValueError('Eksport sotuvini Mini App → Sotuvni qaytarish bo‘limidan boshqaring.')
        return C.sale_return(c,*p) if cmd=='salereturn' else C.transfer(c,*p)
    if cmd=='customerpay':return C.customer_pay(c,*p)
    if cmd=='expense':return C.expense(c,*p)
    if cmd=='reimburse':return C.reimburse(c,*p)
    if cmd=='companypay':return C.company_pay(c,*p)
    if cmd=='serial':
        l=C.num(p[0]);r=C.one(c,'SELECT qty FROM lots WHERE id=?',(l,));n=C.one(c,'SELECT COUNT(*) FROM serials WHERE lot=?',(l,))[0]
        if n>=r[0]:raise ValueError('Seriya raqamlari soni ortiqcha.')
        return C.insert(c,'INSERT INTO serials VALUES(?,?)',(C.val(p[1]),l))
    if cmd=='staff':
        u=C.num(p[0]);rr=[x.strip() for x in str(p[2]).split(',') if x.strip() and x.strip()!='none']
        if not set(rr)<=set(C.RIGHTS):raise ValueError('Ruxsatlar noto‘g‘ri.')
        c.execute('INSERT INTO staff VALUES(?,?,?) ON CONFLICT(uid) DO UPDATE SET name=excluded.name,rights=excluded.rights',(u,C.val(p[1]),json.dumps(rr)));return u
    raise ValueError('Buyruq mavjud emas.')
def helptext(cmd):
    h=list(SPEC[cmd][2])
    if cmd in ('profile','purchase'):
        h.pop(1 if cmd=='profile' else 4);h[h.index('Oluvchi')]='ID egasi'
    return '/'+cmd+' '+' | '.join(h)
