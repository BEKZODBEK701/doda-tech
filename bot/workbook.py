"""Runtime workbook generator and idempotent append-only input processor. No AI."""
import json, hashlib, os, uuid
from datetime import datetime,date
from pathlib import Path
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import core as C
from actions import SPEC,run
PATH=C.ROOT/'DODA TECH BUSINESS.xlsx'
INPUT={cmd:'K_'+title[:28] for cmd,(_,title,_) in SPEC.items()}
# Explicit new-row input tables; past transaction edits are rejected, not silently reapplied.
def normalize(v):
    if v is None:return ''
    if isinstance(v,datetime):return v.isoformat()[:10]
    if isinstance(v,date):return v.isoformat()
    return str(v)
def safe_text(cell,value):
    cell.value=value
    if isinstance(value,str):cell.data_type='s'
def style(ws,headers,readonly=False):
    ws.freeze_panes='A2';ws.sheet_view.showGridLines=False;ws.row_dimensions[1].height=30
    for i,h in enumerate(headers,1):
        cell=ws.cell(1,i,h);cell.font=Font(name='Calibri',bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='163B54');cell.alignment=Alignment(wrap_text=True,vertical='center');ws.column_dimensions[get_column_letter(i)].width=min(42,max(15,len(h)+3))
    if readonly:ws.protection.sheet=True
    ws.auto_filter.ref=f'A1:{get_column_letter(len(headers))}{max(ws.max_row,2)}'
def view(wb,name,headers,rr):
    if name in wb:del wb[name]
    ws=wb.create_sheet(name)
    for i,r in enumerate(rr,2):
        for j,v in enumerate(r,1):
            cell=ws.cell(i,j);safe_text(cell,v)
            if isinstance(v,(int,float)):cell.number_format='#,##0.00' if isinstance(v,float) else '#,##0'
            if i%2==0:cell.fill=PatternFill('solid',fgColor='EEF4F7')
    style(ws,headers,True);return ws
def initial():
    w=Workbook();ws=w.active;ws.title='BOSHLASH';ws.append(['DODA TECH BUSINESS — sinov versiyasi']);ws.append(['K_ bilan boshlangan varaqlarga yangi qator yozing. Holat va ID ustunlarini o‘zgartirmang.']);ws.append(['Saqlangan qatorni tahrirlamang: bu versiyada tuzatish avtomatik qo‘llanmaydi.']);ws.append(['Tarixiy xarid uchun 1: bank hisobiga qayta yozilmaydi.']);ws.append(['USD — bir dona sotuv narxi; KRW — xarid summasi.']);ws.column_dimensions['A'].width=105;ws['A1'].font=Font(bold=True,size=16,color='163B54')
    for cmd,(_,_,headers) in SPEC.items():
        s=w.create_sheet(INPUT[cmd]);style(s,headers+['Amal ID (bot)','Holat (bot)']);
        for j,h in enumerate(headers,1):
            if any(x in h for x in ['Birinchi 8','Oxirgi 4','raqami','Akkaunt','Seriya']):s.column_dimensions[get_column_letter(j)].number_format='@'
    return w
def process(w,actor='excel-admin',allowed=None):
    count=0;errors=[]
    # Upgrade legacy purchase input tables, retaining row IDs and existing audit fingerprints.
    if INPUT['purchase'] in w:
        s=w[INPUT['purchase']];h=SPEC['purchase'][2]
        if [s.cell(1,j).value for j in range(1,len(h))]==h[:-3]+['Amal ID (bot)','Holat (bot)']:
            s.insert_cols(len(h)-2,3)
            for j,v in enumerate(h[-3:],len(h)-2):safe_text(s.cell(1,j),v)
    for cmd,(_,_,headers) in SPEC.items():
        if allowed is not None and SPEC[cmd][0] not in allowed:continue
        if INPUT[cmd] not in w:continue
        s=w[INPUT[cmd]];n=len(headers)
        if [s.cell(1,j).value for j in range(1,n+1)]!=headers:raise ValueError('Excel ustunlari o‘zgartirilgan: '+s.title)
        if s.max_row>20000:raise ValueError('Excel qatorlari chegaradan ortiq.')
        for i in range(2,s.max_row+1):
            if any(s.cell(i,j).data_type=='f' for j in range(1,n+1)):
                safe_text(s.cell(i,n+2),'XATO: formulalar qabul qilinmaydi.');continue
            p=[normalize(s.cell(i,j).value) for j in range(1,n+1)]
            if cmd=='purchase':
                dc=s.cell(i,3)
                if isinstance(dc.value,datetime) and not str(s.cell(i,n+2).value or '').startswith('SAQLANDI'):
                    if dc.value.time()!=datetime.min.time() or 'h' in dc.number_format.lower():
                        p[2]=dc.value.isoformat(timespec='seconds');safe_text(dc,p[2])
            if not any(p):continue
            # Fingerprint is scoped to file row ID; identical legitimate later payments need separate rows.
            rid=normalize(s.cell(i,n+1).value) or str(uuid.uuid4());safe_text(s.cell(i,n+1),rid)
            if not (len(rid)==36 and all(x in '0123456789abcdef-' for x in rid)):
                safe_text(s.cell(i,n+2),'XATO: amal ID o‘zgartirilgan.');continue
            fingerprint_p=p[:-3] if cmd=='purchase' and not any(p[-3:]) else p
            digest=hashlib.sha256(json.dumps([cmd,fingerprint_p],ensure_ascii=False).encode()).hexdigest();ref='excel:'+rid
            # Crash/retry: row ID not yet published may change; identical row fingerprints also deduplicate.
            refhash='excel-content:'+digest
            try:
                with C.tx() as c:
                    old=c.execute('SELECT action FROM audit WHERE ref=?',(ref,)).fetchone()
                    if old:
                        if not old[0].startswith(digest+':'):raise ValueError('Saqlangan qator o‘zgargan; avtomatik tuzatish hozircha mavjud emas.')
                        result=old[0].split(':',1)[1]
                    else:
                        # Conservative protection for identical entries after a failed workbook write.
                        dup=c.execute('SELECT action FROM audit WHERE ref=?',(refhash,)).fetchone()
                        if dup:raise ValueError('Aynan bir xil amal avval saqlangan; administrator tekshirsin.')
                        result=run(c,cmd,p);C.audit(c,actor,digest+':'+str(result),ref);C.audit(c,actor,str(result),refhash);count+=1
                safe_text(s.cell(i,n+2),'SAQLANDI #'+str(result))
            except (ValueError,TypeError,sqlite_error()) as e:
                msg=str(e) if isinstance(e,(ValueError,TypeError)) else 'Takroriy yoki noto‘g‘ri ma’lumot.'
                safe_text(s.cell(i,n+2),'XATO: '+msg);errors.append(f'{s.title} {i}: {msg}')
    return count,errors
def sqlite_error():
    import sqlite3
    return sqlite3.IntegrityError
def refresh(w):
    with C.tx() as c:
        co={r['id']:r['name'] for r in C.rows(c,'SELECT * FROM companies')};view(w,'Kompaniyalar',['ID','Kompaniya'],co.items())
        rr=C.rows(c,'SELECT * FROM banks');bs=[]
        for b in rr:
            z=C.status(c,b['id']);bs.append((b['id'],co[b['company']],b['bank'],b['kind'],b['limit_krw'],z['balance'] if b['kind']=='credit' else None,b['limit_krw']-z['balance'] if b['kind']=='credit' else None,z['balance'] if b['kind']=='debit' else None))
        view(w,'Banklar',['ID','Kompaniya','Bank','Turi','Limit','Qarz','Bo‘sh limit','Debit balans'],bs)
        view(w,'Kartalar',['ID','Bank ID','Egasi','Niqoblangan karta'],[(r['id'],r['bank_id'],r['holder'],r['prefix']+'****'+r['suffix']) for r in C.rows(c,'SELECT * FROM cards')]);view(w,'Akkauntlar',['ID','Platforma','ID egasi','Manzil','Telefon (mask)','Pochta indeksi'],C.rows(c,'SELECT id,store,recipient,address,phone,postcode FROM profiles'))
        inv=C.inventory(c);headers=['Lot ID','Kompaniya','Platforma','Buyurtma','Sana / vaqt (KST)','Model','CPU','GPU','RAM','SSD','Display','Operatsion tizim','Rang','Soni','Xarid KRW jami','Yetib kelgan','Olingan','Bekor','Omborda'];data=[(r['id'],co[r['company']],r['store'],r['number'],C.purchase_display(r['dt']),r['model'],r['cpu'],r['gpu'],r['ram'],r['ssd'],r['display'],r['os'],r['color'],r['qty'],r['cost'],r['arrived'],r['picked'],r['canceled'],r['available']) for r in inv];view(w,'Umumiy xaridlar',headers,data);view(w,'Umumiy ombor',headers,[r for r in data if r[-1]>0]);
        view(w,'Olinmagan yuklar',['Lot ID','Manzil','ID egasi','Kompaniya','Model','Olinmagan','Yetib kelgan olinmagan'],C.rows(c,'SELECT l.id,p.address,p.recipient,a.name,l.model,l.qty-l.picked-l.canceled,l.arrived-l.picked FROM lots l JOIN orders o ON o.id=l.order_id JOIN profiles p ON p.id=o.profile JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id JOIN companies a ON a.id=b.company WHERE l.qty>l.picked+l.canceled ORDER BY p.address,p.recipient'))
        view(w,'Sotuvlar',['Sotuv ID','Sana','Mijoz','MODEL','CPU','GPU','RAM','SSD','DISPLAY','Operatsion tizim','Rang','QTY','USD (dona)','KRW (dona)','USD jami','Kompaniya','Qaytgan'],[(r['id'],r['dt'],r['name'],r['model'],r['cpu'],r['gpu'],r['ram'],r['ssd'],r['display'],r['os'],r['color'],r['qty']-r['returned'],r['usd_cents']/100,r['cost']/r['lot_qty'],(r['qty']-r['returned'])*r['usd_cents']/100,r['company'],r['returned']) for r in C.rows(c,'SELECT s.id,s.dt,k.name,s.model,l.cpu,l.ram,l.ssd,l.display,l.gpu,l.os,l.color,a.qty,a.returned,s.usd_cents,l.cost,l.qty lot_qty,x.name company FROM sales s JOIN customers k ON k.id=s.customer JOIN allocations a ON a.sale=s.id JOIN lots l ON l.id=a.lot JOIN orders o ON o.id=l.order_id JOIN cards ca ON ca.id=o.card JOIN banks b ON b.id=ca.bank_id JOIN companies x ON x.id=b.company ORDER BY s.id')]);
        view(w,'Mijozlar',['ID','Mijoz','Qarzdorlik USD'],[(r['id'],r['name'],C.customer_balance(c,r['id'])/100) for r in C.rows(c,'SELECT * FROM customers')]);view(w,'Mijoz to‘lovlari',['ID','Mijoz','USD','Sana'],[(r[0],r[1],r[2]/100,r[3]) for r in C.rows(c,'SELECT p.id,k.name,p.amount,p.dt FROM customer_payments p JOIN customers k ON k.id=p.customer')]);view(w,'Xarajatlar',['ID','Kompaniya','Kim','Izoh','KRW','Manba','Sana'],C.rows(c,'SELECT e.id,a.name,e.person,e.description,e.amount,e.source,e.dt FROM expenses e JOIN companies a ON a.id=e.company'));view(w,'Xodim qarzi',['Kompaniya','Kim','Qoldiq KRW'],[(co[r['company']],r['person'],C.employee_balance(c,r['company'],r['person'])) for r in C.rows(c,"SELECT DISTINCT company,person FROM expenses WHERE source='personal'")]);
        view(w,'Bank tarixi',['ID','Bank ID','Karta ID','Amal','KRW','O‘zgarish','Sana','Buyurtma ID','Izoh'],C.rows(c,'SELECT * FROM bank_events'));view(w,'Seriyalar',['Seriya','Lot ID'],C.rows(c,'SELECT * FROM serials'))
        summary=[]
        for k,name in co.items():
            gross=C.one(c,'SELECT COALESCE(SUM(o.charge),0) FROM orders o JOIN cards ca ON ca.id=o.card JOIN banks b ON b.id=ca.bank_id WHERE b.company=? AND historical=0',(k,))[0];refund=C.one(c,"SELECT COALESCE(SUM(e.amount),0) FROM bank_events e JOIN banks b ON b.id=e.bank_id WHERE b.company=? AND e.kind='refund'",(k,))[0];paid=C.one(c,'SELECT COALESCE(SUM(amount),0) FROM company_payments WHERE company=?',(k,))[0];exp=C.one(c,'SELECT COALESCE(SUM(amount),0) FROM expenses WHERE company=?',(k,))[0];summary.append((name,gross,refund,paid,gross-refund-paid,exp));
            title=f'{k} '+name;title=''.join(ch for ch in title if ch not in '[]:*?/\\')[:31];view(w,title,headers,[r for r in data if r[1]==name])
        view(w,'Kompaniya hisobi',['Kompaniya','Joriy xarid','Refund','Qaytarilgan pul','Xarid qarzi (alohida)','Xarajat'],summary)
    return w
def save(w,path=PATH):
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True);tmp=path.with_name('.'+path.name+'.tmp');w.save(tmp);os.chmod(tmp,0o600);os.replace(tmp,path)
def sync(path=PATH):
    path=Path(path);w=load_workbook(path) if path.exists() else initial();n,e=process(w);refresh(w);save(w,path);return n,e
