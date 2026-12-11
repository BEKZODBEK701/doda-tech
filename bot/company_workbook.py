"""Company-centric preview. DB is authoritative; protected reports are derived.
New operations append via reserved sections, expenses can also be edited in place.
"""
from pathlib import Path
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Protection
from openpyxl.utils import get_column_letter as L
import core as C,workbook as W,compact_workbook as N
from actions import SPEC
MARK='_DODA_company_layout'
GLOBAL={'Umumiy hisobot':['company','staff'],'Umumiy xaridlar':['purchase','cancel','cardrefund'],'Umumiy ombor':['serial'],'Olinmagan yuklar':['arrive','pick'],'Sotuvlar':['sale','salelot','salereturn','transfer'],'Mijozlar va qarzdorlik':['customerpay'],'Akkauntlar va manzillar':['profile']}
COMP=['bank','card','pay','deposit','companypay','reimburse','purchase','arrive','pick','cancel','cardrefund','serial']
FIXED={'bank','companypay','reimburse','expense'}
BYBANK={'card','pay','deposit'};BYLOT={'arrive','pick','cancel','serial'}
OMIT={'profile':1,'purchase':4}
def input_headers(key):
    h=SPEC[key][2]+['Amal ID (bot)','Holat (bot)']
    if key not in OMIT:return h
    i=OMIT[key];h=h[:i]+h[i+1:];h[h.index('Oluvchi')]='ID egasi';return h
def vals(s,r,n):return [s.cell(r,j).value for j in range(1,n+1)]
def scope(c,cmd,p):
    if cmd in FIXED:return C.company(c,W.normalize(p[0]))
    if cmd in BYBANK:return C.one(c,'SELECT company FROM banks WHERE id=?',(C.num(p[0]),))[0]
    if cmd=='purchase':return C.one(c,'SELECT b.company FROM cards k JOIN banks b ON b.id=k.bank_id WHERE k.id=?',(C.num(p[3]),))[0]
    if cmd in BYLOT or cmd=='cardrefund':
        q='SELECT b.company FROM orders o JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id '
        q+= 'JOIN lots l ON l.order_id=o.id WHERE l.id=?' if cmd in BYLOT else 'WHERE o.id=?'
        return C.one(c,q,(C.num(p[0]),))[0]
    return None

def read_new(raw):
    old=W.initial();ex=Workbook().active;ex.append(['Xarajat']);ex.append(N.EXP_HEADERS)
    with C.tx() as c:
        companies=dict(C.rows(c,'SELECT id,name FROM companies'))
        erows=N.expense_rows(c)
        for tab,kind,key,co,start,end,n in raw[MARK].iter_rows(min_row=2,values_only=True):
            if tab not in raw or kind not in ('input','expense') or not isinstance(start,int) or not isinstance(end,int) or end-start>20000:raise ValueError('Excel ichki tuzilmasi noto‘g‘ri.')
            s=raw[tab];headers=N.EXP_HEADERS if kind=='expense' else SPEC[key][2]+['Amal ID (bot)','Holat (bot)']
            short=(kind=='input' and key in OMIT and n==len(input_headers(key)) and vals(s,start,n)==input_headers(key))
            legacy_purchase=False
            if kind=='input' and key=='purchase':
                legacy_full=SPEC[key][2][:-3]+['Amal ID (bot)','Holat (bot)']
                legacy_short=legacy_full[:4]+legacy_full[5:];legacy_short[legacy_short.index('Oluvchi')]='ID egasi'
                if vals(s,start,n)==legacy_short:short=True;legacy_purchase=True
                elif vals(s,start,n)==legacy_full:legacy_purchase=True
            if not short and not legacy_purchase and (n!=len(headers) or vals(s,start,n)!=headers):raise ValueError(tab+' / '+key+' ustunlari o‘zgargan.')
            for r in range(start+1,end+1):
                p=vals(s,r,n)
                if not any(v is not None for v in p):continue
                if any(s.cell(r,j).data_type=='f' for j in range(1,n+1)):raise ValueError(f'{tab} {r}: formula qabul qilinmaydi.')
                if kind=='expense':
                    if not any(v is not None for v in p[:7]):continue
                    if p[0] is not None and (C.num(p[0]) not in erows or erows[C.num(p[0])][0]!=companies[co]):raise ValueError('Xarajat boshqa kompaniyaga tegishli.')
                    if p[1] is None:p[1]=companies[co]
                    if C.company(c,p[1])!=co:raise ValueError('Xarajat kompaniyasi mos emas.')
                    ex.append(p)
                else:
                    if not any(v is not None for v in p[:-2]):continue
                    if short:p.insert(OMIT[key],None)
                    if legacy_purchase:p[-2:-2]=[None,None,None]
                    if co is not None:
                        if key in FIXED and p[0] is None:p[0]=companies[co]
                        if scope(c,key,p)!=co:raise ValueError(f'{tab} {r}: amal bu kompaniyaga tegishli emas.')
                    old[W.INPUT[key]].append(p)
    return old,ex

def section(s,meta,title,headers,rr,row,kind=None,key=None,co=None,editable=(),reserve=0):
    n=len(headers);s.cell(row,1,title).font=Font(size=14,bold=True,color='163B54');s.row_dimensions[row].height=23
    for j,h in enumerate(headers,1):
        cell=s.cell(row+1,j,h);cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='163B54');cell.alignment=Alignment(wrap_text=True,vertical='center');s.column_dimensions[L(j)].width=max(s.column_dimensions[L(j)].width,min(30,max(23 if 'Sana / vaqt' in h else 15,len(h)+2)))
    s.row_dimensions[row+1].height=33
    for r,data in enumerate(rr,row+2):
        N.write(s,r,1,data)
        for j,v in enumerate(data,1):
            cell=s.cell(r,j)
            if isinstance(v,(int,float)):cell.number_format='#,##0.00' if isinstance(v,float) else '#,##0'
            if r%2==0:cell.fill=PatternFill('solid',fgColor='EEF4F7')
    end=row+1+len(rr)+reserve
    for r in range(row+2,end+1):
        for j in editable:
            if kind=='input' and r<=row+1+len(rr) and str(rr[r-row-2][-1] or '').startswith('SAQLANDI'):continue
            cell=s.cell(r,j);cell.protection=Protection(locked=False)
            if r>row+1+len(rr):cell.fill=PatternFill('solid',fgColor='E6F4EA')
            if any(x in headers[j-1] for x in ['Birinchi 8','Oxirgi 4','raqami','Akkaunt','Seriya']):cell.number_format='@'
    if kind=='expense':
        for r in range(row+2,end+1):s.cell(r,9).number_format=';;;'
    if kind:meta.append([s.title,kind,key,co,row+1,end,n])
    return end+3

def monthly(c,co):
    # Actual charged total per order (not per lot); historic purchases are included in purchase history only.
    purchases={r[0]:(r[1],r[2]) for r in C.rows(c, """SELECT substr(o.dt,1,7),COUNT(*),SUM(o.charge) FROM orders o JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id WHERE b.company=? GROUP BY 1""",(co,))}
    refunds=dict(C.rows(c,"SELECT substr(e.dt,1,7),SUM(e.amount) FROM bank_events e JOIN banks b ON b.id=e.bank_id WHERE b.company=? AND e.kind='refund' GROUP BY 1",(co,)))
    current=C.today()[:7];months=set(purchases)|set(refunds)|{current}
    return [(m,*purchases.get(m,(0,0)),refunds.get(m,0),purchases.get(m,(0,0))[1]-refunds.get(m,0)) for m in sorted(months,reverse=True)]

def build(old,pending=()):
    w=Workbook();w.remove(w.active);meta=w.create_sheet(MARK);meta.append(['Tab','Kind','Key','Company ID','Header','End','Width']);meta.sheet_state='hidden'
    sections={}
    def setup(name):
        s=w.create_sheet(name);s.sheet_view.showGridLines=False;s.freeze_panes='A2';s.cell(1,1,name).font=Font(bold=True,size=18,color='163B54');s.row_dimensions[1].height=30;s.protection.sheet=True;sections[name]=[];return s
    def add(s,row,title,headers,rr,**kw):
        sections[s.title].append((title,row));return section(s,meta,title,headers,list(rr),row,**kw)
    def rep(s,row,key,pred=lambda x:True):
        data=list(old[key].values);return add(s,row,key,list(data[0]),[r for r in data[1:] if pred(r)])
    with C.tx() as c:
        companies=dict(C.rows(c,'SELECT id,name FROM companies')); banks={r['id']:r['company'] for r in C.rows(c,'SELECT id,company FROM banks')};lots={r['id']:r['company'] for r in C.inventory(c)}
        inputs={}
        for cmd in SPEC:
            if cmd=='expense':continue
            src=old[W.INPUT[cmd]] if W.INPUT[cmd] in old else None
            for p in list(src.values)[1:] if src else []:
                if not any(v is not None for v in p):continue
                co=scope(c,cmd,p) if cmd in COMP else None
                inputs.setdefault((co,cmd),[]).append(p)
        def inp(s,row,cmd,co=None):
            h=SPEC[cmd][2]+['Amal ID (bot)','Holat (bot)'];rr=inputs.get((co,cmd),[])
            if cmd in OMIT and not any(p[OMIT[cmd]] not in (None,'') for p in rr):
                i=OMIT[cmd];h=input_headers(cmd);rr=[p[:i]+p[i+1:] for p in rr]
            return add(s,row,'Yangi amal — '+SPEC[cmd][1],h,rr,kind='input',key=cmd,co=co,editable=range(1,len(h)-1),reserve=15)
        all_ex=N.expense_rows(c);bad={str(x[0]) for x in pending if x[0] is not None}
        # Prior login records remain in SQLite for historical compatibility.
        cargo=C.rows(c,'''SELECT l.id,a.name,o.store,o.number,p.recipient,p.address,l.model,l.qty,l.arrived,l.picked,l.canceled,l.qty-l.picked-l.canceled,p.phone,p.postcode,o.dt,l.cpu,l.gpu,l.ram,l.ssd,l.display,l.os,l.color FROM lots l JOIN orders o ON o.id=l.order_id JOIN profiles p ON p.id=o.profile JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id JOIN companies a ON a.id=b.company ORDER BY p.address,l.id''')
        cargo=[tuple(r[:14])+(C.purchase_display(r[14]),)+tuple(r[15:]) for r in cargo]
        ch=['Lot ID','Kompaniya','Platforma','Buyurtma','ID egasi','Manzil','Model','Soni','Yetib kelgan','Olingan','Bekor','Olinmagan','Telefon (mask)','Pochta indeksi','Sana / vaqt (KST)','CPU','GPU','RAM','SSD','Display','Operatsion tizim','Rang']
        has_reverse=c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='pickup_reversals'").fetchone()
        revcols="CASE WHEN v.pickup_id IS NULL THEN 'Olingan' ELSE 'Qaytarilgan' END,v.worker,v.dt" if has_reverse else "'Olingan',NULL,NULL"
        revjoin=" LEFT JOIN pickup_reversals v ON v.pickup_id=e.id " if has_reverse else " "
        pickups=C.rows(c,'''SELECT e.lot,a.name,o.store,o.number,p.recipient,p.address,l.model,e.qty,e.worker,e.dt,p.phone,p.postcode,'''+revcols+''' FROM pickup_events e JOIN lots l ON l.id=e.lot JOIN orders o ON o.id=l.order_id JOIN profiles p ON p.id=o.profile JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id JOIN companies a ON a.id=b.company'''+revjoin+'ORDER BY e.id')
        ph=['Lot ID','Kompaniya','Platforma','Buyurtma','ID egasi','Manzil','Model','Olingan soni','Olgan ishchi','Olingan vaqt (KST)','Telefon (mask)','Pochta indeksi','Holati','Qaytargan ishchi','Qaytarilgan vaqt (KST)']
        known={}
        for p in pickups:
            if p[12]=='Olingan':known[p[0]]=known.get(p[0],0)+p[7]
        pickups=list(pickups)+[tuple(r[:7])+(r[9]-known.get(r[0],0),'Noma’lum (eski yozuv)',None,r[12],r[13],'Olingan',None,None) for r in cargo if r[9]>known.get(r[0],0)]
        for name,cmds in GLOBAL.items():
            s=setup(name);row=9
            if name=='Umumiy hisobot':
                s.cell(2,1,'Yashil kataklarga yozing. Saqlab yoping, keyin sinxronizatsiya qiling.');row=rep(s,row,'Kompaniya hisobi');row=add(s,row,'Joriy oy xaridlari',['Kompaniya','Oy','Buyurtmalar','Xarid KRW','Refund KRW','Farq KRW'],[(nm,*next(r for r in monthly(c,ci) if r[0]==C.today()[:7])) for ci,nm in companies.items()]);row=add(s,row,'Xodimlar',['Telegram ID','Ism','Ruxsatlar'],C.rows(c,'SELECT uid,name,rights FROM staff'))
            elif name=='Olinmagan yuklar':row=add(s,row,name,ch,[r for r in cargo if r[11]>0])
            elif name=='Mijozlar va qarzdorlik':row=rep(s,row,'Mijozlar');row=rep(s,row,'Mijoz to‘lovlari')
            elif name=='Akkauntlar va manzillar':row=rep(s,row,'Akkauntlar')
            else:row=rep(s,row,name)
            for cmd in cmds:row=inp(s,row,cmd)
        for co,name in companies.items():
            title=''.join(x for x in name if x not in '[]:*?/\\')[:31] or f'Kompaniya {co}'
            if title.casefold() in {x.casefold() for x in w.sheetnames}:title=(title[:24]+f' {co}')[:31]
            s=setup(title);row=9
            mr=monthly(c,co);current=next(r for r in mr if r[0]==C.today()[:7]);s.cell(2,1,f'{current[0]} — xarid: {C.won(current[2])}').font=Font(bold=True,color='163B54',size=14)
            row=add(s,row,'Oylik xaridlar — refund tushgan oyida hisoblanadi',['Oy','Buyurtmalar','Xarid KRW','Refund KRW','Farq KRW'],mr)
            row=rep(s,row,'Kompaniya hisobi',lambda r:r[0]==name)
            row=rep(s,row,'Banklar',lambda r:r[1]==name);row=inp(s,row,'bank',co)
            row=rep(s,row,'Kartalar',lambda r:banks.get(r[1])==co);row=inp(s,row,'card',co)
            row=rep(s,row,'Bank tarixi',lambda r:banks.get(r[1])==co)
            for cmd in ('pay','deposit','cardrefund'):row=inp(s,row,cmd,co)
            rr=[[i,*p,'SAQLANDI',N.fingerprint(p)] for i,p in all_ex.items() if p[0]==name and str(i) not in bad]+[p for p in pending if W.normalize(p[1])==name]
            row=add(s,row,'Xarajatlar — shu jadvalga yozing / tahrirlang',N.EXP_HEADERS,rr,kind='expense',key='expense',co=co,editable=range(2,8),reserve=40)
            row=rep(s,row,'Xodim qarzi',lambda r:r[0]==name);row=add(s,row,'Xodimlarga qaytarilgan pul',['ID','Kim','KRW','Sana'],C.rows(c,'SELECT id,person,amount,dt FROM reimbursements WHERE company=?',(co,)));row=inp(s,row,'reimburse',co)
            row=rep(s,row,'Umumiy xaridlar',lambda r:r[1]==name);row=inp(s,row,'purchase',co)
            row=add(s,row,'Yuklar va manzillar',ch,[r for r in cargo if r[1]==name]);row=add(s,row,'Ishchilar olib ketgan yuklar',ph,[r for r in pickups if r[1]==name])
            for cmd in ('arrive','pick','cancel'):row=inp(s,row,cmd,co)
            row=rep(s,row,'Seriyalar',lambda r:lots.get(r[1])==co);row=inp(s,row,'serial',co)
            row=rep(s,row,'Sotuvlar',lambda r:r[15]==name);row=add(s,row,'Kompaniyaga qaytarilgan pul',['ID','KRW','Sana'],C.rows(c,'SELECT id,amount,dt FROM company_payments WHERE company=?',(co,)));row=inp(s,row,'companypay',co)
    # Navigation links in row 2, each jumps to relevant section below.
    for name,ls in sections.items():
        s=w[name]
        for j,(label,r) in enumerate(ls):
            rr,cc=3+j//6,1+j%6
            cell=s.cell(rr,cc,label);cell.hyperlink=f"#'{name.replace(chr(39),chr(39)*2)}'!A{r}";cell.font=Font(color='126B9B',underline='single',size=10);cell.alignment=Alignment(wrap_text=True);s.column_dimensions[L(cc)].width=max(15,s.column_dimensions[L(cc)].width);s.row_dimensions[rr].height=30
    w.active=1;return w

def sync(path):
    C.init();path=Path(path);raw=load_workbook(path) if path.exists() else W.initial();pending=[]
    if MARK in raw:
        old,ex=read_new(raw);n,e,pending=N.import_expenses(ex);m,errs=W.process(old);n+=m;e+=errs
    elif N.MARK in raw:
        old=N.unpack(raw);n,e,pending=N.import_expenses(raw['Xarajatlar']);m,errs=W.process(old);n+=m;e+=errs
    else:
        old=raw;n,e=W.process(old)
    # Invalid generic inputs remain in original workbook if their scope cannot be established.
    if any(not x.startswith('Xarajatlar ') for x in e):raise ValueError('Excel amallarini tekshiring: '+'; '.join(e[:8]))
    W.refresh(old);W.save(build(old,pending),path);return n,e
