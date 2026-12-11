"""Company-centric preview. DB is authoritative; protected reports are derived.
New operations append via reserved sections, expenses can also be edited in place.
"""
from pathlib import Path
from contextlib import closing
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
                    if p[0] is not None:
                        rid=C.num(p[0])
                        if rid not in erows and N.fingerprint(p[1:7])==p[8] and c.execute("SELECT 1 FROM audit WHERE actor='excel-admin' AND action LIKE ?", ('%\"table\": \"expenses\", \"id\": '+str(rid)+', \"action\": \"OCHIR\"%',)).fetchone():continue
                        if rid not in erows or erows[rid][0]!=companies[co]:raise ValueError('Xarajat boshqa kompaniyaga tegishli.')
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
        
        if kw.get('kind')!='input':sections[s.title].append((title,row))
        return section(s,meta,title,headers,list(rr),row,**kw)
    def rep(s,row,key,pred=lambda x:True):
        data=list(old[key].values);headers=list(data[0]);rr=[r for r in data[1:] if pred(r)]
        if key=='Sotuvlar':
            front=[headers.index(h) for h in ('MODEL','CPU','GPU','RAM','SSD','DISPLAY','QTY')];idx=front+[i for i in range(len(headers)) if i not in front];headers=[headers[i] for i in idx];rr=[[r[i] for i in idx] for r in rr]
        return add(s,row,key,headers,rr)
    with closing(C.conn()) as c:
        c.execute('PRAGMA query_only=ON');c.execute('BEGIN')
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
        # One row per lot, with stock and pickup history on the same line. Order-level
        # amounts are not repeated across multi-line orders; lot cost remains additive.
        inv={r['id']:r for r in C.inventory(c)}
        info={r['lot']:r for r in C.rows(c,"""SELECT l.id lot,o.id order_id,o.charge,b.bank,k.prefix,k.suffix,k.holder FROM lots l JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id""")}
        bylot={}
        for p in pickups:bylot.setdefault(p[0],[]).append(p)
        sold=dict(C.rows(c,'SELECT lot,SUM(qty-returned) FROM allocations GROUP BY lot'))
        shop=dict(C.rows(c,'SELECT lot,SUM(qty) FROM shop_stock GROUP BY lot')) if c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='shop_stock'").fetchone() else {}
        uh=['Model','Soni','Xarid KRW jami','Olinmagan','Olingan','Omborda','Sotilgan','Do‘konga','Bekor','Holat','Olgan ishchi / soni','Olingan vaqt (KST)','Platforma','Buyurtma raqami','Sana / vaqt (KST)','ID egasi','Manzil','Telefon (mask)','Pochta indeksi','CPU','GPU','RAM','SSD','DISPLAY','OS','Rang','Bank','Karta (mask)','Karta egasi','Yetib kelgan','Lot ID','Kompaniya','Qaytarish tarixi','Buyurtma jami ₩ (bir marta)','Refund jami ₩ (bir marta)','Refund sanalari']
        refunds={}
        for x in C.rows(c,"SELECT order_id,amount,dt FROM bank_events WHERE kind='refund' AND order_id IS NOT NULL ORDER BY dt,id"):
            refunds.setdefault(x[0],[]).append((x[1],x[2]))
        seen_orders=set();united=[]
        for r in cargo:
            l=inv[r[0]];k=info[r[0]];events=bylot.get(r[0],[]);active=[p for p in events if p[12]=='Olingan'];rev=[p for p in events if p[12]!='Olingan']
            workers='\n'.join(f'{p[8]} ({p[7]})' for p in active); times='\n'.join(str(p[9] or 'Noma’lum') for p in active)
            reversals='\n'.join(f'{p[8]} ({p[7]}) {p[9] or ""} → {p[13] or ""} {p[14] or ""}' for p in rev)
            status='Bekor' if r[10]==r[7] else 'Qisman olindi' if r[11] and r[9] else 'Olinmagan' if r[11] else 'Olindi'
            first=k['order_id'] not in seen_orders;seen_orders.add(k['order_id']);rf=refunds.get(k['order_id'],[])
            united.append([r[6],r[7],l['cost'],r[11],r[9],l['available'],sold.get(r[0],0),shop.get(r[0],0),r[10],status,workers,times,r[2],r[3],r[14],r[4],r[5],r[12],r[13],*r[15:22],k['bank'],k['prefix']+'****'+k['suffix'],k['holder'],r[8],r[0],r[1],reversals,k['charge'] if first else None,sum(x[0] for x in rf) if first else None,'\n'.join(str(x[1])+' · '+C.won(x[0]) for x in rf) if first else None])
        def joined(s,row,rr):
            # Only the report is reordered; the editable command schema and hidden markers are untouched.
            idx=[0,19,20,21,22,23,1,None,-1,2,24,25]+list(range(3,19))+list(range(26,36))
            headers=['' if i is None else 'Xarid narxi ₩/dona' if i==-1 else uh[i] for i in idx]
            # Blank separator is visual only. Exact lot total stays additive.
            ordered=[[None if i is None else r[2]/r[1] if i==-1 and r[1] else r[i] for i in idx] for r in rr]
            end=add(s,row,'Xaridlar va yuk holati',headers,ordered)
            s.auto_filter.ref=f'A{row+1}:{L(len(headers))}{max(row+1,end-3)}'
            s.protection.autoFilter=False
            for original in (-1,2,33,34):
                j=idx.index(original)+1
                for i in range(row+2,end-2):s.cell(i,j).number_format='"₩"#,##0.##;[Red]-"₩"#,##0.##' if original==-1 else '"₩"#,##0;[Red]-"₩"#,##0'
            for j,width in {1:40,2:23,3:17,4:15,5:15,6:15,7:15,8:13,9:10,10:20,11:13,12:13,13:13,14:13,15:13,16:13,17:18,18:30,19:28,20:17,21:25,22:25,23:22,24:42,25:20,26:15,33:46,36:35}.items():s.column_dimensions[L(j)].width=max(width,s.column_dimensions[L(j)].width or 0)
            s.freeze_panes=f'B{row+2}'
            return end
        for name,cmds in GLOBAL.items():
            s=setup(name);row=9
            if name=='Umumiy hisobot':
                s.cell(2,1,'Yashil kataklarga yozing. Saqlab yoping, keyin sinxronizatsiya qiling.');row=rep(s,row,'Kompaniya hisobi');row=add(s,row,'Joriy oy xaridlari',['Kompaniya','Oy','Buyurtmalar','Xarid KRW','Refund KRW','Farq KRW'],[(nm,*next(r for r in monthly(c,ci) if r[0]==C.today()[:7])) for ci,nm in companies.items()]);row=add(s,row,'Xodimlar',['Telegram ID','Ism','Ruxsatlar'],C.rows(c,'SELECT uid,name,rights FROM staff'))
            elif name=='Olinmagan yuklar':row=joined(s,row,[r for r in united if r[3]>0])
            elif name=='Umumiy xaridlar':row=joined(s,row,united)
            elif name=='Umumiy ombor':row=joined(s,row,[r for r in united if r[5]>0])
            elif name=='Mijozlar va qarzdorlik':pass # unified ledger supplies the full customer history
            elif name=='Akkauntlar va manzillar':row=rep(s,row,'Akkauntlar')
            elif name=='Sotuvlar':
                exported={r[0] for r in C.rows(c,'SELECT sale FROM export_lines')} if c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='export_lines'").fetchone() else set()
                row=rep(s,row,name,lambda r:r[0] not in exported)
            else:row=rep(s,row,name)
            if cmds:s.cell(row,1,'Excel orqali amal kiritish (+)');row+=2
            for cmd in cmds:row=inp(s,row,cmd)
        import operations as O
        months=O.month_rows(c)
        for co,name in companies.items():
            title=''.join(x for x in name if x not in '[]:*?/\\')[:31] or f'Kompaniya {co}'
            if title.casefold() in {x.casefold() for x in w.sheetnames}:title=(title[:24]+f' {co}')[:31]
            s=setup(title);row=9
            mr=monthly(c,co);current=next(r for r in mr if r[0]==C.today()[:7]);s.cell(2,1,f'{current[0]} — xarid: {C.won(current[2])}').font=Font(bold=True,color='163B54',size=14)
            row=joined(s,row,[r for r in united if r[31]==name])
            mh=['Oy','Xarid ₩','Refund ₩','Sotuv $','Sotilgan soni','Xarajat ₩','Xodim xarajati ₩','Xodimga qaytarildi ₩','Oldingi qoldiq ₩','Oy oxiri qarzi ₩','Eksport foyda / zarar ₩','Yakunlangan','Kutilmoqda','Buyurtmalar','Xarid − refund ₩']
            counts={r[0]:r[1] for r in mr}
            row=add(s,row,'Oylik xaridlar va hisob — sotuv sanasi bo‘yicha',mh,[(x['month'],x['purchase'],x['refund'],x['sale']/100,x['qty'],x['expense'],x['personal'],x['reimbursed'],x['opening'],x['closing'],x['profit'],x['settled'],x['pending'],counts.get(x['month'],0),x['purchase']-x['refund']) for x in months if x['company']==co])
            row=rep(s,row,'Kompaniya hisobi',lambda r:r[0]==name)
            row=rep(s,row,'Banklar',lambda r:r[1]==name)
            row=rep(s,row,'Kartalar',lambda r:banks.get(r[1])==co)
            row=rep(s,row,'Bank tarixi',lambda r:banks.get(r[1])==co)
            rr=[[i,*p,'SAQLANDI',N.fingerprint(p)] for i,p in all_ex.items() if p[0]==name and str(i) not in bad]+[p for p in pending if W.normalize(p[1])==name]
            row=add(s,row,'Xarajatlar — shu jadvalga yozing / tahrirlang',N.EXP_HEADERS,rr,kind='expense',key='expense',co=co,editable=range(2,8),reserve=40)
            start=C.today()[:7]+'-01';end=C.today();people=C.rows(c,"SELECT person FROM expenses WHERE company=? AND source='personal' UNION SELECT person FROM reimbursements WHERE company=? ORDER BY person",(co,co))
            er=[]
            for person, in people:
                x=O.expense_period_person(c,co,person,start,end);er.append([person,x['period_spent'],x['period_returned'],x['opening'],x['closing']])
            row=add(s,row,'Xodimlar — joriy oy va oldingi qoldiq',['Kim','Shu oy xarajati ₩','Shu oy qaytarildi ₩','Oldingi qoldiq ₩','Qaytarilishi kerak ₩'],er);row=add(s,row,'Xodimlarga qaytarilgan pul',['ID','Kim','KRW','Sana'],C.rows(c,'SELECT id,person,amount,dt FROM reimbursements WHERE company=?',(co,)))
            row=rep(s,row,'Seriyalar',lambda r:lots.get(r[1])==co)
            row=rep(s,row,'Sotuvlar',lambda r:r[14]==name);row=add(s,row,'Kompaniyaga qaytarilgan pul',['ID','KRW','Sana'],C.rows(c,'SELECT id,amount,dt FROM company_payments WHERE company=?',(co,)))
            s.cell(row,1,'Excel orqali amal kiritish — pastdagi + belgilarini oching')
            row+=2
            for cmd in ('bank','card','pay','deposit','cardrefund','reimburse','purchase','arrive','pick','cancel','serial','companypay'):row=inp(s,row,cmd,co)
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
