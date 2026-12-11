"""Compact cloud preview. Existing financial actions retain their audit IDs.
Expense records support validated three-way edits. No automatic deletion.
"""
import hashlib,json,sqlite3
from pathlib import Path
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Protection
from openpyxl.utils import get_column_letter as L
import core as C
import workbook as W
from actions import SPEC

# (tab name, report sections, input sections). Fixed order; a block occupies its own columns.
GROUPS=[
 ('Kompaniyalar',['Kompaniyalar','Kompaniya hisobi'],['company','companypay']),
 ('Banklar va kartalar',['Banklar','Kartalar','Bank tarixi'],['bank','card','pay','deposit','cardrefund']),
 ('Akkaunt va manzillar',['Akkauntlar'],['profile']),
 ('Umumiy xaridlar',['Umumiy xaridlar','Seriyalar'],['purchase','cancel','serial']),
 ('Umumiy ombor',['Umumiy ombor'],[]),
 ('Olinmagan yuklar',['Olinmagan yuklar'],['arrive','pick']),
 ('Sotuvlar',['Sotuvlar'],['sale','salelot','salereturn','transfer']),
 ('Mijozlar',['Mijozlar','Mijoz to‘lovlari'],['customerpay']),
 ('Xarajatlar',['Xarajatlar','Xodim qarzi'],['reimburse']),
 ('Xodimlar',[],['staff']),
]
MARK='_DODA_layout'; EXP_HEADERS=['ID','Kompaniya','Kim to‘ladi','Izoh','Summa KRW','Manba personal/company','Sana','Holat','_old']

def norm(v): return W.normalize(v)
def fingerprint(p): return hashlib.sha256(json.dumps([norm(v) for v in p],ensure_ascii=False,separators=(',',':')).encode()).hexdigest()
def rowvals(s,r,col,n):return [s.cell(r,col+i).value for i in range(n)]
def write(s,r,col,vals):
    for j,v in enumerate(vals,col):
        if v is not None: W.safe_text(s.cell(r,j),v)
def expense_rows(c):
    return {r[0]:list(r[1:]) for r in C.rows(c,'SELECT e.id,a.name,e.person,e.description,e.amount,e.source,e.dt FROM expenses e JOIN companies a ON a.id=e.company ORDER BY e.id')}
def canonical(c,p):
    co=C.company(c,norm(p[0]));name=C.one(c,'SELECT name FROM companies WHERE id=?',(co,))[0]
    person=C.val(norm(p[1]));desc=C.val(norm(p[2]));amount=C.num(norm(p[3]));source=norm(p[4]).lower();dt=C.day(norm(p[5]))
    if source not in ('personal','company'):raise ValueError('Manba personal yoki company bo‘lsin.')
    return co,[name,person,desc,amount,source,dt]

def import_expenses(s):
    if rowvals(s,2,1,9)!=EXP_HEADERS:raise ValueError('Xarajatlar ustunlari o‘zgartirilgan.')
    if s.max_row>20000:raise ValueError('Qatorlar soni juda ko‘p.')
    errors=[];pending=[];count=0;seen=set()
    for i in range(3,s.max_row+1):
        rid,*p,status,baseline=rowvals(s,i,1,9)
        if rid is None and not any(v is not None for v in p):continue
        # Clearing all input cells never deletes a committed record.
        if rid is not None and not any(v is not None for v in p):continue
        try:
            if any(s.cell(i,j).data_type=='f' for j in range(1,10)):raise ValueError('Formula qabul qilinmaydi.')
            with C.tx() as c:
                co,vals=canonical(c,p);dg=fingerprint(vals)
                rows=expense_rows(c)
                if rid is not None:
                    rid=C.num(rid)
                    if rid in seen:raise ValueError('Takroriy xarajat ID.')
                    if rid not in rows:
                        if dg==baseline and c.execute("SELECT 1 FROM audit WHERE actor='excel-admin' AND action LIKE ?", ('%\"table\": \"expenses\", \"id\": '+str(rid)+', \"action\": \"OCHIR\"%',)).fetchone():continue
                        raise ValueError('Xarajat ID topilmadi.')
                    current=rows[rid];current_dg=fingerprint(current)
                    if dg!=current_dg and dg!=baseline:
                        if baseline!=current_dg:raise ValueError('Bazadagi yozuv ham o‘zgargan. Tahrirni tekshiring.')
                        old_co=C.company(c,current[0]);old_person=current[1]
                        c.execute('UPDATE expenses SET company=?,person=?,description=?,amount=?,source=?,dt=? WHERE id=?',(co,*vals[1:],rid))
                        for group,person in {(old_co,old_person),(co,vals[1])}:
                            if C.employee_balance(c,group,person)<0:raise ValueError('Tahrir qaytarilgan puldan kam qarz hosil qiladi.')
                        C.audit(c,'excel-admin',json.dumps({'expense':rid,'before':current,'after':vals},ensure_ascii=False));count+=1
                    elif dg!=current_dg and dg==baseline:
                        pass # unchanged spreadsheet, newer database wins
                else:
                    ref='compact-expense:'+dg
                    prior=c.execute('SELECT action FROM audit WHERE ref=?',(ref,)).fetchone()
                    if prior:
                        rid=int(prior[0]);
                        if rid not in rows or fingerprint(rows[rid])!=dg or rid in seen:raise ValueError('Takroriy xarajat; tekshiring.')
                    else:
                        if any(fingerprint(v)==dg for v in rows.values()):raise ValueError('Aynan bir xil xarajat mavjud; tekshiring.')
                        rid=C.expense(c,*vals);C.audit(c,'excel-admin',str(rid),ref);count+=1
                seen.add(rid)
        except (ValueError,TypeError,sqlite3.IntegrityError) as e:
            msg=str(e);errors.append(f'Xarajatlar {i}: {msg}');pending.append([rid,*p,'XATO: '+msg,baseline])
    return count,errors,pending

def unpack(w):
    """Recover old input tables verbatim; existing audit IDs survive compaction."""
    old=W.initial()
    for tab,kind,key,col,n in w[MARK].iter_rows(min_row=2,values_only=True):
        if kind!='input':continue
        if key not in SPEC or tab not in w:raise ValueError('Excel ichki tuzilmasi noto‘g‘ri.')
        headers=SPEC[key][2]+['Amal ID (bot)','Holat (bot)']
        legacy=key=='purchase' and rowvals(w[tab],2,col,n)==headers[:-5]+headers[-2:]
        if not legacy and (n!=len(headers) or rowvals(w[tab],2,col,n)!=headers):raise ValueError('Excel ustunlari o‘zgartirilgan: '+tab+' / '+key)
        s=w[tab];dst=old[W.INPUT[key]]
        if s.max_row>20000:raise ValueError('Qatorlar soni juda ko‘p.')
        for r in range(3,s.max_row+1):
            vals=rowvals(s,r,col,n)
            if legacy:vals[-2:-2]=[None,None,None]
            if any(v is not None for v in vals):
                for j,v in enumerate(vals,1):
                    if v is not None:
                        cell=dst.cell(r-1,j,v)
                        if s.cell(r,col+j-1).data_type=='f':cell.data_type='f'
    return old

def block(s,col,title,headers,rr,editable=(),reserve=0):
    n=len(headers);s.cell(1,col,title).font=Font(bold=True,size=14,color='163B54')
    for j,h in enumerate(headers,col):
        cell=s.cell(2,j,h);cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='163B54');cell.alignment=Alignment(wrap_text=True,vertical='center');s.column_dimensions[L(j)].width=min(37,max(15,len(h)+3))
    for r,vals in enumerate(rr,3):
        write(s,r,col,vals)
        for j in range(n):
            cell=s.cell(r,col+j)
            if isinstance(cell.value,(int,float)):cell.number_format='#,##0.00' if isinstance(cell.value,float) else '#,##0'
            if r%2==1:cell.fill=PatternFill('solid',fgColor='EEF4F7')
    for j in editable:
        for r in range(3,max(3+reserve,3+len(rr))):
            cell=s.cell(r,col+j);cell.protection=Protection(locked=False)
            if any(k in headers[j] for k in ('Birinchi 8','Oxirgi 4','raqami','Akkaunt','Seriya')):cell.number_format='@'
    return col+n+2

def compact(old,pending=()):
    w=Workbook();w.remove(w.active);meta=w.create_sheet(MARK);meta.append(['Tab','Kind','Key','Column','Width']);meta.sheet_state='hidden'
    intro=w.create_sheet('BOSHLASH',0);intro.column_dimensions['A'].width=110
    for v in ['DODA TECH — ixcham sinov Excel','Xarajatlar: B:G ustunlarida eski qatorni tahrirlang yoki bo‘sh qatorga yangi xarajat yozing.','ID, Holat va hisob-kitob ustunlarini o‘zgartirmang. Qator o‘chirish bazadan o‘chirmaydi.','Boshqa bo‘limlarda chapda hisobot, o‘ngda yangi amallar uchun jadvallar. Yuqori qatordagi sarlavhalarga qarang.','Sotuv, refund va bank to‘lovlari tarixini tahrirlash hali qo‘llanmaydi.','Faylni saqlab yoping, keyin sync qiling. Bu faqat qo‘lda sinov.']:
        intro.append([v])
    intro['A1'].font=Font(bold=True,size=16,color='163B54');intro.protection.sheet=True
    used={'BOSHLASH'}
    for tab,reports,commands in GROUPS:
        s=w.create_sheet(tab);s.freeze_panes='A3';s.sheet_view.showGridLines=False;s.row_dimensions[2].height=33;col=1
        if tab=='Xarajatlar':
            with C.tx() as c: rr=[[i,*p,'SAQLANDI',fingerprint(p)] for i,p in expense_rows(c).items()]
            # preserve invalid edits without duplicating the canonical record; database history is never deleted.
            bad_ids={str(p[0]) for p in pending if p[0] is not None};rr=[p for p in rr if str(p[0]) not in bad_ids]+list(pending)
            col=block(s,1,'Xarajatlar — shu jadvalga yozing',EXP_HEADERS,rr,range(1,7),max(300,len(rr)+100));s.column_dimensions['I'].hidden=True;s.column_dimensions['H'].width=35;s.auto_filter.ref=f'A2:H{max(3,len(rr)+2)}';reports=[x for x in reports if x!='Xarajatlar'];used.add('Xarajatlar')
        for name in reports:
            src=old[name];headers=list(next(src.values));rr=list(src.values)[1:];col=block(s,col,name,headers,rr);used.add(name)
        if tab=='Xodimlar':
            with C.tx() as c:rr=[list(r) for r in C.rows(c,'SELECT uid,name,rights FROM staff ORDER BY uid')]
            col=block(s,col,'Mavjud xodimlar',['Telegram ID','Ism','Ruxsatlar'],rr)
        for cmd in commands:
            src=old[W.INPUT[cmd]];headers=SPEC[cmd][2]+['Amal ID (bot)','Holat (bot)'];rr=[list(r) for r in list(src.values)[1:] if any(v is not None for v in r)]
            # Keep only pending/error rows; committed history resides in DB and report sections.
            # Also keep actions without an equivalent history section for now, avoiding information loss.
            meta.append([tab,'input',cmd,col,len(headers)]);col=block(s,col,'Yangi amal — '+SPEC[cmd][1],headers,rr,range(len(headers)-2),max(100,len(rr)+50))
        s.protection.sheet=True;s.protection.autoFilter=False;s.protection.selectLockedCells=False;s.protection.selectUnlockedCells=False
    with C.tx() as c:
        company_tabs={(''.join(ch for ch in f'{r[0]} {r[1]}' if ch not in '[]:*?/\\')[:31]):r[1] for r in C.rows(c,'SELECT id,name FROM companies')}
        ex=list(expense_rows(c).values())
    for src in old:
        if src.title in used or src.title.startswith('K_'):continue
        s=w.create_sheet(src.title);headers=list(next(src.values));rr=list(src.values)[1:];col=block(s,1,src.title,headers,rr)
        if src.title in company_tabs:
            name=company_tabs[src.title];col=block(s,col,'Kompaniya xarajatlari',EXP_HEADERS[1:7],[p for p in ex if p[0]==name]);summary=old['Kompaniya hisobi'];block(s,col,'Kompaniya hisobi',list(next(summary.values)),[r for r in list(summary.values)[1:] if r[0]==name])
        s.freeze_panes='A3';s.protection.sheet=True
    w.active=0;return w

def sync(path):
    path=Path(path);raw=load_workbook(path) if path.exists() else W.initial()
    if MARK in raw:
        old=unpack(raw);n,e,pending=import_expenses(raw['Xarajatlar'])
        m,errs=W.process(old);n+=m;e+=errs
    else:
        old=raw;n,e=W.process(old);pending=[]
        if e:raise ValueError('Eski Excelda hal qilinmagan qatorlar bor; ixchamlashtirishdan oldin tekshiring: '+'; '.join(e[:8]))
    W.refresh(old);w=compact(old,pending);W.save(w,path);return n,e
