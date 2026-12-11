"""Edit canonical records from the existing reports; derived numbers remain read-only.
The hidden snapshots retain optimistic concurrency checks and replay protection.
"""
import json,re
from openpyxl import Workbook
from openpyxl.styles import Protection,PatternFill
from openpyxl.worksheet.hyperlink import Hyperlink
import core as C,editable_workbook as E,company_workbook as B,workbook as W
MARK='_DODA_direct_v2'
GREEN=PatternFill('solid',fgColor='DBEED5')
SPECS={x[1]:x for x in E.SPECS}

def unlock(cell):
    cell.protection=Protection(locked=False);cell.fill=GREEN

def same(a,b):return E.input_digest([a])==E.input_digest([b])

def sanitize(w):
    # No empty validation collection, no external relationship for internal links.
    for s in w:
        if not any(d.sqref for d in s.data_validations.dataValidation):s.data_validations.dataValidation=[]
        else:s.data_validations.dataValidation=[d for d in s.data_validations.dataValidation if d.sqref]
        for row in s.iter_rows():
            for cell in row:
                if cell.hyperlink and cell.hyperlink.target and cell.hyperlink.target.startswith('#'):
                    cell.hyperlink=Hyperlink(ref=cell.coordinate,location=cell.hyperlink.target[1:],display=str(cell.value or ''))
    # openpyxl may emit count=0 when the container has been explicitly assigned.
    # The generator never creates validators in the snapshot sheets.
    return w

def add(w):
    E.add_sheets(w)
    meta=w.create_sheet(MARK);meta.append(['sheet','header row','row','key column','key','table','ID','field columns','original display','delete column']);meta.sheet_state='veryHidden'
    snaps={}
    for t,spec in SPECS.items():
        s=w[spec[0]];s.sheet_state='veryHidden'
        snaps[t]={s.cell(r,1).value:r for r in range(2,s.max_row+1)}
    with C.tx() as c:
        customers={r['name']:r['id'] for r in C.rows(c,'SELECT id,name FROM customers')}
        orderids=dict(C.rows(c,'SELECT id,order_id FROM lots'))
        def bind(s,h,r,keycol,t,rid,columns,delete_col=0):
            if rid not in snaps[t]:return
            if not columns and not delete_col:return
            key=s.cell(r,keycol).value
            baseline={f:s.cell(r,j).value for f,j in columns.items()}
            # Do not attach a fresh version to a report made from a different DB revision.
            spec=SPECS[t];snap=w[spec[0]];sr=snaps[t][rid];expected={f:snap.cell(sr,3+i).value for i,f in enumerate(spec[3])}
            for f,v in baseline.items():
                if f=='mask':want=str(expected['prefix'])+'****'+str(expected['suffix'])
                elif f=='card_mask':
                    ca=C.one(c,'SELECT prefix,suffix FROM cards WHERE id=?',(expected['card'],));want=ca[0]+'****'+ca[1]
                elif f=='customer_name':want=C.one(c,'SELECT name FROM customers WHERE id=?',(expected['customer'],))[0]
                elif f=='dt' and t=='orders':want=C.purchase_display(expected[f])
                else:want=expected[f]
                if not same(v,want):raise ValueError('Excel hisoboti tuzilayotganda baza o‘zgardi: '+s.title+' / '+f+'; qayta sync qiling.')
            meta.append([s.title,h,r,keycol,key,t,rid,json.dumps(columns),json.dumps(baseline,ensure_ascii=False,default=str),delete_col])
            for j in columns.values():unlock(s.cell(r,j))
            if delete_col:unlock(s.cell(r,delete_col))
        def delcol(s,h,width):
            j=width+1;W.safe_text(s.cell(h,j),'Amal (OCHIR)');s.column_dimensions[__import__('openpyxl').utils.get_column_letter(j)].width=max(17,s.column_dimensions[__import__('openpyxl').utils.get_column_letter(j)].width or 0);return j
        if 'Mijozlar va qarzdorlik' in w:
            s=w['Mijozlar va qarzdorlik'];r=s.max_row+3
            W.safe_text(s.cell(r,1),'Mijoz to‘lovlari — tahrirlash');h=['ID','Mijoz','Summa USD','Sana']
            for j,x in enumerate(h,1):W.safe_text(s.cell(r+1,j),x);s.cell(r+1,j).fill=GREEN
            for i,x in enumerate(E.query(c,SPECS['customer_payments']),r+2):
                for j,v in enumerate((x['id'],C.one(c,'SELECT name FROM customers WHERE id=?',(x['customer'],))[0],x['amount']/100,x['dt']),1):W.safe_text(s.cell(i,j),v)
                s.cell(i,3).number_format='"$"#,##0.00'
        # Capture sections before modifying headers; all reports have contiguous data rows.
        for s in list(w):
            if s.sheet_state!='visible':continue
            for h in range(2,s.max_row+1):
                title=s.cell(h-1,1).value
                headers=[s.cell(h,j).value for j in range(1,s.max_column+1)]
                def col(label):return headers.index(label)+1 if label in headers else 0
                mappings=[];width=max((j for j,v in enumerate(headers,1) if v is not None),default=0)
                if title=='Xaridlar va yuk holati' and col('Lot ID'):
                    key=col('Lot ID');mapping={f:col(label) for f,label in [('model','Model'),('cpu','CPU'),('gpu','GPU'),('ram','RAM'),('ssd','SSD'),('display','DISPLAY'),('os','OS'),('color','Rang'),('qty','Soni'),('cost','Xarid KRW jami')]};mappings=[('lots',mapping,False),('orders',{'number':col('Buyurtma raqami'),'dt':col('Sana / vaqt (KST)'),'card_mask':col('Karta (mask)')},False)]
                elif title=='Banklar' and col('Limit') and col('ID'):
                    key=col('ID');mappings=[('banks',{'limit_krw':col('Limit')},False)]
                elif title=='Kartalar' and col('Niqoblangan karta'):
                    key=col('ID');mappings=[('cards',{'holder':col('Egasi'),'mask':col('Niqoblangan karta')},True)]
                elif title=='Akkauntlar' and col('ID egasi'):
                    key=col('ID');mappings=[('profiles',{'recipient':col('ID egasi'),'address':col('Manzil'),'phone':col('Telefon (mask)'),'postcode':col('Pochta indeksi')},True)]
                elif title=='Sotuvlar' and col('Sotuv ID') and col('USD (dona)'):
                    key=col('Sotuv ID');mappings=[('sales',{'customer_name':col('Mijoz'),'dt':col('Sana'),'usd_cents':col('USD (dona)')},False)]
                elif title=='Bank tarixi' and col('Bank ID') and col('ID'):
                    key=col('ID');mappings=[('bank_events',{'amount':col('KRW'),'dt':col('Sana'),'note':col('Izoh')},True)]
                elif title=='Xodimlarga qaytarilgan pul' and col('ID'):
                    key=col('ID');mappings=[('reimbursements',{'amount':col('KRW'),'dt':col('Sana')},True)]
                elif title=='Kompaniyaga qaytarilgan pul' and col('ID'):
                    key=col('ID');mappings=[('company_payments',{'amount':col('KRW'),'dt':col('Sana')},True)]
                elif title=='Mijoz to‘lovlari — tahrirlash' and col('ID'):
                    key=col('ID');mappings=[('customer_payments',{'amount':col('Summa USD'),'dt':col('Sana')},True)]
                elif title=='Mijozlar — umumiy hisob' and col('Mijoz'):
                    key=col('Mijoz');mappings=[('customers',{'name':key},True)]
                elif isinstance(title,str) and title.startswith('Xarajatlar — shu jadvalga') and col('ID'):
                    # Existing expense importer already handles edits and inserts. Only add delete.
                    key=col('ID');mappings=[('expenses',{},True)]
                else:continue
                dcol=0
                for r in range(h+1,s.max_row+1):
                    v=s.cell(r,key).value
                    if v is None or (not isinstance(v,int) and mappings[0][0]!='customers'):break
                    for t,cols,deletable in mappings:
                        rid=orderids.get(v) if t=='orders' else customers.get(v) if t=='customers' else v
                        if rid not in snaps[t]:continue
                        if deletable and not dcol:dcol=delcol(s,h,width)
                        bind(s,h,r,key,t,rid,{f:j for f,j in cols.items() if j},dcol if deletable else 0)
        # Make the existing entry areas visible instead of hiding them behind outline controls.
        for name,kind,key,co,start,end,n in list(w[B.MARK].values)[1:]:
            s=w[name]
            for r in range(start-1,end+1):s.row_dimensions[r].hidden=False;s.row_dimensions[r].outlineLevel=0;s.row_dimensions[r].collapsed=False
        for s in w:
            if s.sheet_state!='visible':continue
            for row in s.iter_rows():
                for cell in row:
                    if isinstance(cell.value,str) and cell.value.startswith('Excel orqali amal kiritish —'):
                        W.safe_text(cell,'Yangi amal — pastdagi yashil qatorlarga yozing')
            if s.title not in ('Mahsulotlar bazasi','Narxlar tarixi') and s['A7'].value is None:
                s['A7']='Yashil katak: tahrir. Yangi amal: pastdagi yashil qatorlar. OCHIR: ruxsat etilgan yozuv.'
                s.row_dimensions[7].height=28
    return sanitize(w)

def prepare(raw):
    if MARK not in raw:return raw
    # Only existing, authenticated-by-version row snapshots can be changed.
    # Hidden metadata is not a security boundary; workbook access is administrator-only.
    target=Workbook();target.remove(target.active)
    for spec in E.SPECS:
        s=target.create_sheet(spec[0]);src=raw[spec[0]]
        for row in src.iter_rows():
            for cell in row:
                if cell.value is not None:
                    dest=s.cell(cell.row,cell.column);dest.value=cell.value;dest.data_type=cell.data_type
    index={t:{s.cell(r,1).value:r for r in range(2,s.max_row+1)} for t,spec in SPECS.items() for s in [target[spec[0]]]}
    changes={};deletions=set()
    with C.tx() as c:
        for name,h,r,keycol,key,t,rid,cols,base,dcol in list(raw[MARK].values)[1:]:
            if name not in raw or t not in SPECS or rid not in index[t]:raise ValueError('Excel ichki tuzilmasi o‘zgargan.')
            s=raw[name];columns=json.loads(cols);original=json.loads(base)
            if not same(s.cell(r,keycol).value,key) and not (t=='customers' and columns.get('name')==keycol):raise ValueError(f'{name} {r}: qator joyi/ID o‘zgargan. Qatorni kesmang yoki siljitmang.')
            record=(t,rid)
            if dcol and s.cell(r,dcol).value not in (None,''):
                if str(s.cell(r,dcol).value).strip().upper()!='OCHIR':raise ValueError(f'{name} {r}: Amal ustuniga OCHIR yozing.')
                deletions.add(record)
            def setval(f,v):
                d=changes.setdefault(record,{})
                if f in d and not same(d[f],v):raise ValueError(f'{name} {r}: bir yozuvga ikki xil tahrir kiritilgan.')
                d[f]=v
            for f,j in columns.items():
                cell=s.cell(r,j);v=cell.value
                if same(v,original[f]):continue
                if cell.data_type=='f':raise ValueError(f'{name} {r}: formulaga ruxsat yo‘q.')
                if f=='mask':
                    m=re.fullmatch(r'(\d{8})\*{4}(\d{4})',re.sub(r'[\s-]','',str(v or '')))
                    if not m:raise ValueError('Karta: 12345678****1234 formatida yozing.')
                    setval('prefix',m[1]);setval('suffix',m[2])
                elif f=='card_mask':
                    m=re.fullmatch(r'(\d{8})\*{4}(\d{4})',re.sub(r'[\s-]','',str(v or '')))
                    if not m:raise ValueError('Karta: 12345678****1234 formatida yozing.')
                    rr=C.rows(c,'SELECT k.id FROM cards k WHERE k.prefix=? AND k.suffix=? AND k.bank_id=(SELECT ca.bank_id FROM orders o JOIN cards ca ON ca.id=o.card WHERE o.id=?)',(m[1],m[2],rid))
                    if len(rr)!=1:raise ValueError('Shu bank hisobida bunday karta topilmadi.')
                    setval('card',rr[0][0])
                elif f=='customer_name':setval('customer',C.one(c,'SELECT id FROM customers WHERE name=? COLLATE NOCASE',(str(v or ''),))[0])
                else:setval(f,v)
    for t,rid in set(changes)|deletions:
        spec=SPECS[t];s=target[spec[0]];r=index[t][rid]
        if (t,rid) in deletions:
            if changes.get((t,rid)):raise ValueError('Bitta yozuvni bir vaqtda tahrirlab va o‘chirib bo‘lmaydi.')
            s.cell(r,2,'OCHIR');continue
        for f,v in changes[t,rid].items():
            # None must actually clear the cell, not call Worksheet.cell(value=None).
            s.cell(r,3+spec[3].index(f)).value=v
    return target
