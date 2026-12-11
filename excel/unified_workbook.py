"""Runtime extension of existing company workbook. No changes to transaction schema."""
from collections import defaultdict
import math,textwrap
from openpyxl.cell.cell import MergedCell
from contextlib import closing
from copy import copy
from openpyxl.styles import Font,PatternFill,Alignment
from openpyxl.utils import get_column_letter as L
import core as C, company_workbook as B, workbook as W
import analytics as A, customer_v2 as V, export_sales as E
import release as R
import operations as O
import shop_credit as SC
import editable_workbook as EDIT
import direct_workbook as DIRECT
LIGHT='DBEED5'; MEDIUM='B7DDA8'; RED='FCE5E5'; GREY='F3F4F6'; BLACK='000000'
USD='"$"#,##0.00;[Red]-"$"#,##0.00'; KRW='"₩"#,##0;[Red]-"₩"#,##0'
BASE_BUILD=B.build

def cell(s,r,j,v,fmt=None):
    c=s.cell(r,j);W.safe_text(c,v);c.font=Font(name='Calibri',size=11,color=BLACK);c.alignment=Alignment(vertical='center',wrap_text=True)
    if fmt:c.number_format=fmt
    return c

def table(s,row,title,headers,rows,formats=None,widths=None):
    formats=formats or {}; rows=list(rows)
    # Move laptop specifications together to the front of any model report, never the editable command tables.
    if all(k in headers for k in ('MODEL','CPU','GPU','RAM','SSD','DISPLAY')):
        front=[headers.index(k) for k in ('MODEL','CPU','GPU','RAM','SSD','DISPLAY')]
        front += [headers.index(k) for k in ('QTY',) if k in headers]
        perm=front+[i for i in range(len(headers)) if i not in front]
        headers=[headers[i] for i in perm];rows=[[r[i] for i in perm] for r in rows]
        formats={j+1:formats[i+1] for j,i in enumerate(perm) if i+1 in formats}
        if widths:widths=[widths[i] for i in perm]
    cell(s,row,1,title).font=Font(name='Calibri',size=14,bold=True,color=BLACK)
    for j in range(1,len(headers)+1):s.cell(row,j).fill=PatternFill('solid',fgColor=MEDIUM)
    s.row_dimensions[row].height=25
    for j,h in enumerate(headers,1):
        c=cell(s,row+1,j,h);c.font=Font(name='Calibri',bold=True,color=BLACK);c.fill=PatternFill('solid',fgColor=LIGHT)
        if widths:s.column_dimensions[L(j)].width=widths[j-1]
        else:s.column_dimensions[L(j)].width=max(s.column_dimensions[L(j)].width,min(36,max(15,len(h)+2)))
    s.row_dimensions[row+1].height=30
    for i,data in enumerate(rows,row+2):
        for j,v in enumerate(data,1):cell(s,i,j,v,formats.get(j))
        s.row_dimensions[i].height=34 if any(len(str(v or ''))>29 for v in data) else 20
    return row+2+len(rows)

def tab(w,name):
    if name in w:raise ValueError('Sahifa nomi band: '+name)
    s=w.create_sheet(name);s.sheet_view.showGridLines=False;s.freeze_panes='B4';s.protection.sheet=True;s.protection.autoFilter=False;s.sheet_properties.tabColor=MEDIUM
    return s

def recolor(w):
    for s in w:
        if s.sheet_state!='visible':continue
        s.sheet_properties.tabColor=MEDIUM
        for row in s.iter_rows():
            for c in row:
                f=c.fill
                if f.patternType=='solid' and f.fgColor.type=='rgb':
                    col=f.fgColor.rgb[-6:].upper(); new={'163B54':LIGHT,'EEF4F7':'FFFFFF','E6F4EA':LIGHT}.get(col)
                    if new:c.fill=PatternFill('solid',fgColor=new)
                if c.value is not None:
                    font=copy(c.font);font.color=BLACK;c.font=font
        s['A1'].fill=PatternFill('solid',fgColor=MEDIUM)
        s.sheet_view.showGridLines=False
        s.protection.formatRows=False # permit unhide of reserved operation rows
        s.sheet_properties.outlinePr.summaryBelow=False
    blocks=defaultdict(list)
    for name,kind,key,co,start,end,n in list(w[B.MARK].values)[1:]:
        s=w[name]
        if kind=='input':blocks[name].append((start-1,end))
        else:
            blanks=[r for r in range(start+1,end+1) if all(s.cell(r,j).value is None for j in range(1,n+1))]
            for r in blanks[1:]:s.row_dimensions[r].hidden=True;s.row_dimensions[r].outlineLevel=1
    # All generic commands on each sheet are one collapsed group; metadata rows
    # and validation remain intact. Unhide rows manually if Excel disallows +/-.
    for name,ranges in blocks.items():
        s=w[name];first=min(a for a,b in ranges);last=max(b for a,b in ranges)
        for r in range(first,last+1):s.row_dimensions[r].hidden=True;s.row_dimensions[r].outlineLevel=1
        s.row_dimensions[first-1].collapsed=True
        if first>2:s.cell(first-2,1,'Excel orqali amal kiritish — + yoki Unhide Rows')

def prices(w,records):
    groups=defaultdict(list)
    for r in records:groups[A.key(r)].append(r)
    def stats(rows,k):
        vals=[r[k] for r in rows if r[k] is not None and not r.get('duplicate_of')]
        dated=sorted((r for r in rows if r[k] is not None and r['date'] and not r.get('duplicate_of')),key=lambda r:r['date'])
        return (min(vals),max(vals),dated[-1][k] if dated else None,len(vals)) if vals else (None,None,None,0)
    summaries=[]
    for g in sorted(groups.values(),key=lambda g:A.norm(g[0]['model'])):
        r=g[0];summaries.append([*(r[k] for k in A.FIELDS),*stats(g,'buy_krw'),*stats(g,'sell_usd')])
    s=tab(w,'Mahsulotlar bazasi');cell(s,1,1,'Mahsulotlar bazasi — avtomatik hisobot');cell(s,2,1,'Sanasiz narxlar minimum / maksimumga kiradi, oxirgi narxga kirmaydi.')
    h=['MODEL','CPU','GPU','RAM','SSD','DISPLAY','Min xarid ₩','Max xarid ₩','Oxirgi xarid ₩','Xarid yozuvi','Min sotuv $','Max sotuv $','Oxirgi sotuv $','Sotuv yozuvi']
    end=table(s,3,'Model va konfiguratsiya',h,summaries,{**dict.fromkeys((7,8,9),KRW),**dict.fromkeys((11,12,13),USD)},[43,22,16,16,14,15,16,16,17,13,15,15,16,13]);s.auto_filter.ref=f'A4:N{max(end-1,4)}';s.freeze_panes='B5'
    s=tab(w,'Narxlar tarixi');cell(s,1,1,'Narxlar tarixi — avtomatik hisobot');cell(s,2,1,'Eski Excel yozuvlari ombor va qarzdorlikka kirmaydi. Takrorlar belgilangan.')
    h=['MODEL','CPU','GPU','RAM','SSD','DISPLAY','Sana','Soni','Xarid ₩/dona','Sotuv $/dona','Platforma','Mijoz','Kompaniya','Manba','Excel qatori','Takror qatori','Izoh']
    rr=[[*(r[k] for k in A.FIELDS),r['date'],r['qty'],r['buy_krw'],r['sell_usd'],r['store'],r['customer'],r['company'],r['source'],r.get('source_row'),r.get('duplicate_of'),r.get('note')] for r in records]
    end=table(s,3,'Eski Excel + botdagi haqiqiy amallar',h,rr,{9:KRW,10:USD},[43,22,16,16,14,15,25,10,17,17,15,18,20,15,12,12,46]);s.auto_filter.ref=f'A4:Q{max(end-1,4)}';s.freeze_panes='B5'

def ledger(w,c):
    s=w['Mijozlar va qarzdorlik'];r=s.max_row+3
    # All amounts integer cents until presentation. Returns reflected in active quantities.
    totals=[];events=[]
    for k,name in C.rows(c,'SELECT id,name FROM customers ORDER BY name'):
        goods,payments=V.history(c,k);sold=sum(x['total'] for x in goods);paid=sum(x['amount'] for x in payments);balance=C.customer_balance(c,k);opening=balance-sold+paid
        totals.append([name,opening/100,sold/100,paid/100,balance/100]); running=opening
        if opening:raise ValueError("Mijoz hisobi mos emas: "+name)
        # On date-only rows sales before payments; no fictitious time.
        timeline=[(x['dt'],0,x) for x in goods]+[(x['dt'],1,x) for x in payments]
        for dt,kind,x in sorted(timeline,key=lambda t:(t[0],t[1])):
            if kind:running-=x['amount'];events.append([name,dt,'To‘lov',None,-x['amount']/100,float(x['rate']) if x['rate'] else None,x['won'],x.get('exchange_dt'),running/100])
            else:running+=x['total'];events.append([name,dt,'Yuk: '+x['model'],x['qty'],x['total']/100,None,None,None,running/100])
        if running!=balance:raise ValueError('Mijoz qoldig‘i mos emas.')
    s['B2']='Batafsil mijoz hisobi ↓';s['B2'].hyperlink=f"#'{s.title}'!A{r}"
    r=table(s,r,'Mijozlar — umumiy hisob',['Mijoz','Oldingi qoldiq $','Jami yuk $','To‘langan $','Qoldi $'],totals,dict.fromkeys(range(2,6),USD))+2
    start=r;r=table(s,r,'Sana bo‘yicha hisob (astatka)',['Mijoz','Sana','Amal','QTY','+ / − USD','Kurs KRW/USD','Tushum ₩','Almashgan sana','QOLDI $'],events,{5:USD,6:'#,##0.00',7:KRW,9:USD})
    for i,ev in enumerate(events,start+2):
        if ev[2]=='To‘lov':s.cell(i,5).fill=PatternFill('solid',fgColor=RED)
        s.cell(i,9).fill=PatternFill('solid',fgColor=LIGHT)
    # Individual export lines and actual settled results, without duplicating legacy sales.
    s=w['Sotuvlar'];r=s.max_row+3;s['B2']='Eksport ichki hisobi ↓';s['B2'].hyperlink=f"#'{s.title}'!A{r}"
    details=[];results=[]
    if E.exists(c):
        for b in C.rows(c,'SELECT b.*,k.name FROM export_batches b JOIN customers k ON k.id=b.customer ORDER BY b.dt,b.id'):
            x=E.batch_view(c,b);rate=None
            if V.exists(c):
                z=c.execute('SELECT rate FROM customer_v2_sale_rates WHERE batch=?',(b['id'],)).fetchone();rate=float(z[0]) if z else None
            for l in x['lines']:
                q=l['active_qty'];cost=l['unit_cost']/q if q else 0;cargo=l['weight_g']/1000*l['tariff_cents']/100
                details.append([b['id'],b['dt'],b['name'],l['model'],l['cpu'],l['gpu'],l['ram'],l['ssd'],l['display'],q,l['usd_cents']/100,l['total']/100,cost,rate,l['weight_g']/1000,l['tariff_cents']/100,cargo,(cost/rate+cargo) if rate else None,l['company_name'],l['sale'],l['lot'],l['os'],l['color'],l['qty']-l['active_qty']])
            if x['ready']:
                for z in x['results']:results.append([b['id'],b['name'],z['company'],z['revenue'],z['cost'],z['cargo'],z['other'],z['profit'],'Yakunlangan'])
            else:results.append([b['id'],b['name'],None,x['krw'],None,b['cargo_krw'],b['other_krw'],None,'Yakunlanmagan'])
    r=table(s,r,'Eksport sotuvlari — ichki hisob',['Sotuv #','Sana','Mijoz','MODEL','CPU','GPU','RAM','SSD','DISPLAY','QTY','PRICE $','TOTAL $','COST ₩/dona','RATE','KG/dona','Cargo $/kg','Cargo $/dona','Tannarx + cargo $/dona','Kompaniya','Sotuv ID','Lot ID','OS','Rang','Qaytarilgan soni'],details,{11:USD,12:USD,13:KRW,14:'#,##0.00',16:USD,17:USD,18:USD})+2
    table(s,r,'Kompaniyalar foyda / zarar — QQS kiritilmagan',['Sotuv #','Mijoz','Kompaniya','Tushum ₩','Tannarx ₩','Cargo ₩','Boshqa ₩','Foyda ₩','Holat'],results,dict.fromkeys(range(4,9),KRW))

def owner_reports(w,c):
    s=w['Umumiy hisobot'];r=s.max_row+3
    companies=dict(C.rows(c,'SELECT id,name FROM companies'));summary={name:[0,0,0,0,0,0] for name in companies.values()}
    if E.exists(c):
        for x in C.rows(c,'SELECT id FROM export_batches ORDER BY id'):
            b=E.get_batch(c,x[0]);names={l['company_name'] for l in b['lines'] if l['active_qty']>0}
            if not b['ready']:
                for name in names:summary[name][5]+=1
            for z in b['results']:
                a=summary[z['company']];a[0]+=z['revenue'];a[1]+=z['cost'];a[2]+=z['cargo'];a[3]+=z['other'];a[4]+=1
    r=table(s,r,'Yakunlangan eksport — foyda / zarar (QQS yo‘q)',['Kompaniya','Tushum ₩','Tannarx ₩','Cargo ₩','Boshqa ₩','Foyda / zarar ₩','Yakunlangan','Kutilmoqda'],[[name,*a[:4],a[0]-sum(a[1:4]) if a[4] else None,*a[4:]] for name,a in summary.items()],dict.fromkeys(range(2,7),KRW))+2
    r=table(s,r,'Xodimlarning operatsion ruxsatlari',['Telegram ID','Ism','Faol','Kompaniyalar','Ruxsatlar'],[[str(x['uid']),x['name'],'Ha' if x['enabled'] else 'Yo‘q',', '.join(companies.get(i,str(i)) for i in x['companies']),', '.join(x['rights'])] for x in O.list_staff(c)])+2
    table(s,r,'Amallar tarixi — administrator',['Sana','Kim (ID)','Amal','ID'],[[x['dt'],x['actor'],x['action'],x['id']] for x in C.rows(c,'SELECT * FROM audit ORDER BY id DESC')])

def readable(w):
    for s in w:
        if s.sheet_state!='visible':continue
        # Keep action row positions and hidden reserve rows unchanged.
        for col in s.column_dimensions.values():
            if not col.hidden:col.width=max(14,col.width or 14)
        if s.title=='Mijozlar va qarzdorlik':
            for key,width in {'A':23,'B':25,'C':54,'D':15,'E':18,'F':18,'G':19,'H':23,'I':19}.items():s.column_dimensions[key].width=max(width,s.column_dimensions[key].width)
        for row in s.iter_rows():
            if s.row_dimensions[row[0].row].hidden:continue
            maxlines=1
            for c in row:
                if isinstance(c,MergedCell) or c.value is None:continue
                font=copy(c.font);font.name='Calibri';font.size=max(12,font.size or 12);font.bold=True;font.color=BLACK;c.font=font
                color=c.fill.fgColor.rgb[-6:].upper() if c.fill.patternType=='solid' and c.fill.fgColor.type=='rgb' else ''
                if color in (LIGHT,MEDIUM):
                    font=copy(c.font);font.size=max(13,font.size);c.font=font
                if isinstance(c.value,(int,float)) and c.value<0 and not isinstance(c.value,bool):
                    font=copy(c.font);font.color='B42318';c.font=font
                a=copy(c.alignment);a.wrap_text=True;a.vertical='center';c.alignment=a
                if isinstance(c.value,str) and c.data_type!='f':
                    width=s.column_dimensions[c.column_letter].width or 14
                    for merged in s.merged_cells.ranges:
                        if c.coordinate in merged:
                            width=sum(s.column_dimensions[L(j)].width or 14 for j in range(merged.min_col,merged.max_col+1));break
                    chars=max(8,int(width*.75));maxlines=max(maxlines,sum(max(1,len(textwrap.wrap(line,width=chars))) for line in c.value.split('\n')))
            rd=s.row_dimensions[row[0].row];rd.height=max(rd.height or 20,min(160,20*maxlines+6))
        # Title band without merging cells used by the synchronization parser.
        if s['A1'].value is not None:
            for j in range(1,min(s.max_column,12)+1):s.cell(1,j).fill=PatternFill('solid',fgColor=MEDIUM)
            f=copy(s['A1'].font);f.size=16;f.bold=True;f.color=BLACK;s['A1'].font=f;s.row_dimensions[1].height=max(32,s.row_dimensions[1].height or 32)

def build(old,pending=()):
    w=BASE_BUILD(old,pending);recolor(w)
    with closing(C.conn()) as c:
        c.execute('PRAGMA query_only=ON');c.execute('BEGIN')
        prices(w,list(A.history(c)));ledger(w,c);extra_reports(w,c);owner_reports(w,c)
        s=w['Umumiy hisobot'];table(s,s.max_row+3,'Oylik umumiy hisob — kompaniya bo‘yicha',['Oy','Kompaniya','Xarid ₩','Refund ₩','Sotuv $','Sotilgan soni','Xarajat ₩','Xodim xarajati ₩','Qaytarildi ₩','Oldingi qoldiq ₩','Oy oxiri qarzi ₩','Eksport foyda / zarar ₩','Yakunlangan','Kutilmoqda'],[[x['month'],x['name'],x['purchase'],x['refund'],x['sale']/100,x['qty'],x['expense'],x['personal'],x['reimbursed'],x['opening'],x['closing'],x['profit'],x['settled'],x['pending']] for x in O.month_rows(c)],{3:KRW,4:KRW,5:USD,7:KRW,8:KRW,9:KRW,10:KRW,11:KRW,12:KRW})
    for sheet in w:
        if sheet.sheet_state!='visible':continue
        sheet.sheet_view.zoomScale=95
        sheet.sheet_view.zoomScaleNormal=100
        # Product table heading names are stable; prevent other report blocks making model/spec columns excessively wide.
        if any(str(r[0]).upper()=='MODEL' and str(r[1]).upper()=='CPU' for r in sheet.values if len(r)>1):
            for j,width in {1:39,2:23,3:17,4:14,5:14,6:15}.items():sheet.column_dimensions[L(j)].width=width
        if sheet.title not in ('Umumiy xaridlar','Umumiy ombor','Olinmagan yuklar') and not any(r[0]=='Xaridlar va yuk holati' for r in sheet.values):continue
        # Only hide detail columns on pure lot reports. Company sheets share columns with other financial blocks.
        if sheet.title in ('Umumiy xaridlar','Umumiy ombor','Olinmagan yuklar'):
            sheet.sheet_properties.outlinePr.summaryRight=False
            for j in range(24,37):
                dim=sheet.column_dimensions[L(j)];dim.outlineLevel=1;dim.hidden=True
            sheet.column_dimensions['W'].collapsed=True
            sheet.protection.formatColumns=False
    readable(w)
    return DIRECT.add(w)

def sync(path):
    from pathlib import Path
    from openpyxl import load_workbook
    path=Path(path)
    raw=load_workbook(path) if path.exists() else None
    import sqlite3
    try:
        n=EDIT.apply(DIRECT.prepare(raw)) if raw is not None else 0
    except (ValueError, TypeError, sqlite3.IntegrityError) as exc:
        # Preserve the user's input instead of regenerating over an invalid change.
        # No explicit correction in this batch is committed on validation error.
        name='Tahrir xatolari'
        if name in raw:del raw[name]
        sheet=raw.create_sheet(name,1)
        W.style(sheet,['Tahrir saqlanmadi','Nima qilish kerak'],readonly=True)
        sheet.column_dimensions['A'].width=90;sheet.column_dimensions['B'].width=65
        W.safe_text(sheet.cell(2,1),str(exc))
        W.safe_text(sheet.cell(2,2),'Tahrir varaqlaridagi xatoni tuzating yoki qiymatni asl holatiga qaytaring. Excelni saqlab yoping.')
        sheet.row_dimensions[2].height=72
        for cell in sheet[2]:cell.alignment=Alignment(wrap_text=True,vertical='center')
        raw.active=raw.index(sheet)
        W.save(DIRECT.sanitize(raw),path)
        return 0,['Tahrir xato: '+str(exc)]
    B.build=build
    try:
        m,e=B.sync(path)
        return n+m,e
    finally:B.build=BASE_BUILD


def extra_reports(w,c):
 s=w['Sotuvlar'];r=s.max_row+3
 d=R.shop_view(c)
 if d['stock'] or d['expenses']:
  names=dict(C.rows(c,'SELECT id,name FROM companies'));lots={x['id']:x for x in C.inventory(c)}
  r=table(s,r,'Shaxsiy do‘kon — tannarxda berilgan',['Sana','Model','Kompaniya','Berildi','Qoldi','Tannarx jami ₩'],[[x['dt'],x['model'],names[lots[x['lot']]['company']],x['qty'],x['available'],x['cost']] for x in d['stock']],{6:KRW})+2
  r=table(s,r,'Shaxsiy do‘kon — sotuvlar',['Sana','Model','QTY','Dona $','Tushum ₩','Tannarx ₩','Natija ₩'],[[x['dt'],x['model'],x['qty'],x['price']/100,x['won'],x['cost'],x['profit']] for x in d['sales']],{4:USD,5:KRW,6:KRW,7:KRW})+2
  r=table(s,r,'Shaxsiy do‘kon — xarajatlar',['Sana','Izoh','KRW'],[[x['dt'],x['note'],x['amount']] for x in d['expenses']],{3:KRW})+2
  r=table(s,r,'Do‘konning sof natijasi (eksportdan alohida)',['Holat','Natija ₩'],[['Kurs kiritilishi kerak' if d['profit'] is None else 'Jami',d['profit']]],{2:KRW})+2

 r=s.max_row+3
 debts=O.shop_debts(c)
 if debts:
  r=table(s,r,'Do‘kon — kompaniyalarga tannarx qarzi',['Kompaniya','Berilgan ₩','To‘langan ₩','Qoldiq ₩'],[[x['name'],x['owed'],x['paid'],x['balance']] for x in debts],{2:KRW,3:KRW,4:KRW})+2
  table(s,r,'Do‘kon — tannarx to‘lovlari',['Kompaniya','Sana','Summa ₩','Izoh'],[[x['name'],p['dt'],p['amount'],p['note']] for x in debts for p in x['payments']],{3:KRW})

 # Shop receivables are distinct from export customers.
 customers=SC.view(c)
 if customers:
  r=table(s,s.max_row+3,'Do‘kon — mijozlar qarzi',['Mijoz','Jami $','To‘langan $','Qoldiq $'],[[x['name'],x['total']/100,x['paid']/100,x['balance']/100] for x in customers],{2:USD,3:USD,4:USD})+2
  r=table(s,r,'Do‘kon — qarz savdolari',['Mijoz','Sana','Model','QTY','Jami $','To‘langan $','Qoldiq $','Sotuv ID'],[[x['name'],a['dt'],a['model'],a['qty'],a['total']/100,a['paid']/100,a['balance']/100,a['id']] for x in customers for a in x['sales']],{5:USD,6:USD,7:USD})+2
  table(s,r,'Do‘kon — mijoz to‘lovlari',['Mijoz','Sana','Sotuv ID','USD','Haqiqiy KRW'],[[x['name'],p['dt'],a['id'],p['amount']/100,p['won']] for x in customers for a in x['sales'] for p in a['payments']],{4:USD,5:KRW})
