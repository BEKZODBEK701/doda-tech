"""Conservative corrections. Existing payment and stock IDs are preserved; caller owns transaction."""
import hashlib,json
from decimal import Decimal,ROUND_HALF_UP
import core as C, export_sales as E, customer_v2 as V

def digest(*parts):return hashlib.sha256(json.dumps(parts,sort_keys=True,ensure_ascii=False).encode()).hexdigest()
def sale_state(c,sid):
 s=dict(C.one(c,'SELECT * FROM sales WHERE id=?',(C.num(sid),)))
 e=dict(C.one(c,'SELECT * FROM export_lines WHERE sale=?',(s['id'],)))
 b=dict(C.one(c,'SELECT * FROM export_batches WHERE id=?',(e['batch'],)))
 lot=dict(C.one(c,'SELECT * FROM lots WHERE id=?',(e['lot'],)))
 aa=[dict(a) for a in C.rows(c,'SELECT * FROM allocations WHERE lot=? OR sale=? ORDER BY id',(lot['id'],s['id']))]
 own=[a for a in aa if a['sale']==s['id']]
 paid=c.execute('SELECT COUNT(*) FROM customer_payments WHERE customer=?',(s['customer'],)).fetchone()[0]
 safe=(not paid and s['customer']==b['customer'] and len(own)==1 and own[0]['lot']==lot['id'] and own[0]['returned']==0 and own[0]['qty']==s['qty']==e['qty'] and not E.get_batch(c,b['id'])['changed'])
 shop=c.execute("SELECT 1 FROM sqlite_master WHERE name='shop_stock'").fetchone() and bool(c.execute('SELECT 1 FROM shop_stock WHERE lot=?',(lot['id'],)).fetchone())
 return {'version':digest(s,e,b,lot,aa,paid,bool(shop)),'edit':safe,'quantity':safe and len(aa)==1 and not shop,'max_qty':lot['picked']},s,e,lot,own

def edit_sale(c,args):
 sid,version,qty,price,reason=args;note=C.val(reason,'Sabab');v,s,e,l,a=sale_state(c,sid)
 if v['version']!=version or not v['edit']:raise ValueError('Sotuv o‘zgargan yoki mijoz to‘lov qilgan. Qayta oching.')
 q=C.num(qty);p=E.cents(price)
 if q*p>10**12:raise ValueError('Sotuv summasi juda katta.')
 cost=e['unit_cost']
 if q!=s['qty']:
  if not v['quantity'] or q>v['max_qty']:raise ValueError('Soni ombor qoldig‘iga yoki boshqa sotuvlarga mos emas.')
  cost=(l['cost']//l['qty'])*q+min(q,l['cost']%l['qty'])
  c.execute('UPDATE allocations SET qty=? WHERE id=?',(q,a[0]['id']))
  c.execute('UPDATE export_lines SET qty=?,unit_cost=? WHERE sale=?',(q,cost,s['id']))
 c.execute('UPDATE sales SET qty=?,usd_cents=? WHERE id=?',(q,p,s['id']))
 return s['id'],{'reason':note,'before':{'qty':s['qty'],'price':s['usd_cents'],'cost':e['unit_cost']},'after':{'qty':q,'price':p,'cost':cost}}

def payment_state(c,gid):
 g=dict(C.one(c,'SELECT * FROM customer_v2_payments WHERE id=?',(C.num(gid),)))
 parts=[dict(r) for r in C.rows(c,'''SELECT z.payment,z.won part_won,p.customer,p.amount,p.dt,e.batch,e.won receipt_won,e.exchange_dt FROM customer_v2_parts z JOIN customer_payments p ON p.id=z.payment LEFT JOIN export_receipts e ON e.payment=p.id WHERE z.group_id=? ORDER BY z.payment''',(g['id'],))]
 safe=bool(parts) and sum(p['amount'] for p in parts)==g['amount'] and sum(p['part_won'] for p in parts)==g['won']
 safe=safe and all(p['customer']==g['customer'] and p['dt']==g['dt'] and (p['batch'] is None or (p['receipt_won']==p['part_won'] and p['exchange_dt']==g['exchange_dt'])) for p in parts)
 batches={p['batch']:E.get_batch(c,p['batch']) for p in parts if p['batch'] is not None}
 if c.execute("SELECT 1 FROM sqlite_master WHERE name='partner_closed'").fetchone() and any(c.execute('SELECT 1 FROM partner_closed WHERE batch=?',(bid,)).fetchone() for bid in batches):safe=False
 safe=safe and all(b['customer']==g['customer'] and not b['changed'] and b['balance']>=0 for b in batches.values())
 latest=bool(parts) and not c.execute('SELECT 1 FROM customer_payments WHERE customer=? AND (id>? OR dt>?)',(g['customer'],parts[-1]['payment'],g['dt'])).fetchone()
 bal=C.customer_balance(c,g['customer'])
 amount_edit=bool(safe and latest and len(parts)==1 and parts[0]['batch'] is not None and bal>=0)
 max_amount=g['amount']+min(bal,batches[parts[0]['batch']]['balance']) if amount_edit else g['amount']
 return {'version':digest(g,parts,batches,latest,bal),'edit':bool(safe),'amount':amount_edit,'max_amount':max_amount},g,parts

def edit_payment(c,args):
 gid,version,amount,fx,actual,ex,reason=args;note=C.val(reason,'Sabab');v,g,parts=payment_state(c,gid)
 if not v['edit'] or v['version']!=version:raise ValueError('To‘lov o‘zgargan yoki taqsimot mos emas. Qayta oching.')
 a=E.cents(amount);r=V.rate(fx);ex=E.valid_date(ex)
 if ex<g['dt']:raise ValueError('Almashtirish sanasi to‘lovdan oldin.')
 if a!=g['amount'] and (not v['amount'] or a>v['max_amount']):raise ValueError('Bu to‘lov summasini o‘zgartirish mumkin emas; taqsimot yoki qoldiqni tekshiring.')
 w=E.won(actual) if actual!='0' else E.won(str((Decimal(a)*r/100).quantize(Decimal(1),rounding=ROUND_HALF_UP)))
 before=C.customer_balance(c,g['customer'])
 if a!=g['amount']:
  c.execute('UPDATE customer_payments SET amount=? WHERE id=?',(a,parts[0]['payment']));parts[0]['amount']=a
 for p,kw in zip(parts,E.allocate(w,[p['amount'] for p in parts])):
  c.execute('UPDATE customer_v2_parts SET won=? WHERE payment=?',(kw,p['payment']))
  if p['batch'] is not None:c.execute('UPDATE export_receipts SET won=?,exchange_dt=? WHERE payment=?',(kw,ex,p['payment']))
 c.execute('UPDATE customer_v2_payments SET amount=?,won=?,rate=?,exchange_dt=? WHERE id=?',(a,w,str(r),ex,g['id']))
 if C.customer_balance(c,g['customer'])!=before+g['amount']-a:raise ValueError('Qarz hisobi mos emas.')
 return g['id'],{'reason':note,'before':{k:g[k] for k in ('amount','won','rate','exchange_dt')},'after':{'amount':a,'won':w,'rate':str(r),'exchange_dt':ex}}

def view(c):
 d=V.view(c)
 for b in d['batches']:
  for l in b['lines']:l['correction']=sale_state(c,l['sale'])[0]
 for x in d['customers']:
  for p in x['payments']:
   if 'group' in p:p['correction']=payment_state(c,p['group'])[0]
 return d
