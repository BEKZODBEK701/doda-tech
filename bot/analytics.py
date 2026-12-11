"""Read-only price history. Legacy observations do not create financial transactions."""
import json,re,unicodedata
from pathlib import Path
from decimal import Decimal
from collections import defaultdict
FIELDS=('model','cpu','gpu','ram','ssd','display')
LEGACY=Path(__file__).with_name('legacy_prices.json')

def norm(x):return re.sub(r'[^\w]','',unicodedata.normalize('NFKC',str(x or '')).casefold())
def fieldnorm(k,x):
    v=norm(x)
    if k in ('ram','ssd'):
        if v.isdigit():v+='gb'
        if re.fullmatch(r'ddr[45]\d+gb',v):v=re.sub(r'^(ddr[45])(\d+gb)$',r'\2\1',v)
        if v in ('1t','1tb','1024gb'):v='1tb'
        if v in ('2t','2tb','2048gb'):v='2tb'
    if k=='gpu' and re.fullmatch(r'(?:30|40|50)\d0',v):v='rtx'+v
    return v

def key(r):return tuple(fieldnorm(k,r.get(k)) for k in FIELDS)
def specs(r):return {k:str(r.get(k) or '') for k in FIELDS}
def money_per_unit(cost,qty):return round(float(Decimal(cost)/qty),2)
def history(c):
    for r in json.loads(LEGACY.read_text(encoding='utf-8')):
        yield {**specs(r),'source':'Excel eski','source_row':r['source_row'],'duplicate_of':r['duplicate_of'],'note':r['note'],'date':None,'qty':None,'store':None,'customer':None,'company':None,'buy_krw':r['buy_krw'],'sell_usd':r['sell_usd'],'kind':'legacy','raw_model':r['raw_model']}
    q='''SELECT l.*,o.dt,o.store,o.historical,co.name company FROM lots l JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id JOIN companies co ON co.id=b.company WHERE l.qty>l.canceled'''
    for row in c.execute(q):
        r=dict(row);yield {**specs(r),'source':'Bot xarid','date':r['dt'],'qty':r['qty']-r['canceled'],'store':r['store'],'company':r['company'],'customer':None,'buy_krw':money_per_unit(r['cost'],r['qty']),'sell_usd':None,'kind':'buy','note':'Qisman bekor qilingan' if r['canceled'] else ''}
    q='''SELECT l.*,s.dt,s.usd_cents,a.qty-a.returned sold_qty,cu.name customer,co.name company FROM allocations a JOIN sales s ON s.id=a.sale JOIN customers cu ON cu.id=s.customer JOIN lots l ON l.id=a.lot JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id JOIN companies co ON co.id=b.company WHERE a.qty>a.returned'''
    for row in c.execute(q):
        r=dict(row);yield {**specs(r),'source':'Bot sotuv','date':r['dt'],'qty':r['sold_qty'],'store':None,'customer':r['customer'],'company':r['company'],'buy_krw':None,'sell_usd':r['usd_cents']/100,'kind':'sell','note':''}

def search(c,filters=None):
    filters=filters or {}
    if not isinstance(filters,dict):raise ValueError('Qidiruv noto‘g‘ri.')
    if any(k not in (*FIELDS,'q') or not isinstance(v,str) or len(v)>150 for k,v in filters.items()):raise ValueError('Qidiruv noto‘g‘ri.')
    q=norm(filters.get('q'));f={k:fieldnorm(k,filters.get(k)) for k in FIELDS if filters.get(k)}
    if not q and not f:return {'groups':[],'total':0,'prompt':True}
    groups=defaultdict(list)
    for r in history(c):
        if q and q not in norm(r['model']) and q not in norm(r.get('raw_model')):continue
        if any(v not in fieldnorm(k,r.get(k)) for k,v in f.items()):continue
        groups[key(r)].append(r)
    result=[]
    for g in groups.values():
        g.sort(key=lambda r:r['date'] or '',reverse=True)
        valid=[r for r in g if not r.get('duplicate_of')]
        def stat(k):
            values=[r[k] for r in valid if r[k] is not None];dated=[r for r in valid if r[k] is not None and r['date']]
            return {'min':min(values) if values else None,'max':max(values) if values else None,'latest':dated[0][k] if dated else None,'count':len(values)}
        result.append({**specs(g[0]),'buy':stat('buy_krw'),'sell':stat('sell_usd'),'records':g,'count':len(g)})
    result.sort(key=lambda g:norm(g['model']))
    return {'groups':result[:40],'total':len(result),'prompt':False}
