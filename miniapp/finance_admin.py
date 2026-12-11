"""Conservative admin corrections for uncollected orders. All writes use caller transaction."""
import hashlib,json
import core as C
import export_sales as E

def state(c,order):
    o=dict(C.one(c,'SELECT * FROM orders WHERE id=?',(C.num(order),)))
    lots=[dict(r) for r in C.rows(c,'SELECT * FROM lots WHERE order_id=? ORDER BY id',(o['id'],))]
    events=[dict(r) for r in C.rows(c,'SELECT * FROM bank_events WHERE order_id=? ORDER BY id',(o['id'],))]
    allocations=c.execute('SELECT COUNT(*) FROM allocations a JOIN lots l ON l.id=a.lot WHERE l.order_id=?',(o['id'],)).fetchone()[0]
    version=hashlib.sha256(json.dumps([o,lots,events,allocations],sort_keys=True,ensure_ascii=False).encode()).hexdigest()
    refunded=sum(e['amount'] for e in events if e['kind']=='refund')
    safe=bool(lots) and not o['historical'] and not allocations and all(not l['picked'] for l in lots)
    clean=safe and not refunded and all(not l['canceled'] for l in lots)
    purchase=[e for e in events if e['kind']=='purchase']
    editable=clean and len(lots)==1 and len(purchase)==1 and purchase[0]['amount']==o['charge']==lots[0]['cost'] and len(events)==1
    return {'id':o['id'],'version':version,'charge':o['charge'],'refunded':refunded,'remaining_refund':o['charge']-refunded,'can_cancel':safe and any(l['qty']>l['canceled'] for l in lots) and not refunded,'can_refund':safe and all(l['qty']==l['canceled'] for l in lots) and refunded<o['charge'],'can_edit':editable},o,lots,events

def view(c,order):return state(c,order)[0]

def checked(c,order,version,flag):
    s,o,lots,events=state(c,order)
    if s['version']!=version:raise ValueError('Buyurtma o‘zgargan. Qayta oching.')
    if not s[flag]:raise ValueError('Bu buyurtmada amal xavfsiz emas. Ombor, sotuv yoki refund tarixini tekshiring.')
    return s,o,lots,events

def edit(c,args):
    order,version,amount,qty,reason=args;s,o,ls,es=checked(c,order,version,'can_edit');l=ls[0];e=es[0]
    a=E.won(amount);q=C.num(qty);note=C.val(reason)
    if q!=l['qty'] and l['arrived']:raise ValueError('Yetib kelgan yuk sonini bu yerda o‘zgartirib bo‘lmaydi.')
    if q>1000000:raise ValueError('Soni juda katta.')
    b=C.one(c,'SELECT kind FROM banks WHERE id=?',(e['bank_id'],));delta=a if b['kind']=='credit' else -a
    c.execute('UPDATE orders SET charge=? WHERE id=?',(a,o['id']))
    c.execute('UPDATE lots SET cost=?,qty=? WHERE id=?',(a,q,l['id']))
    c.execute('UPDATE bank_events SET amount=?,delta=? WHERE id=?',(a,delta,e['id']))
    return o['id'],{'before':{'charge':o['charge'],'qty':l['qty'],'bank_delta':e['delta']},'after':{'charge':a,'qty':q,'bank_delta':delta},'reason':note}

def cancel(c,args):
    order,version,reason=args;s,o,ls,es=checked(c,order,version,'can_cancel');note=C.val(reason)
    before=[]
    for l in ls:
        n=l['qty']-l['canceled'];before.append({'lot':l['id'],'canceled':l['canceled'],'arrived':l['arrived'],'new_canceled':l['qty']})
        if n:C.cancel(c,l['id'],n)
    return o['id'],{'lots':before,'reason':note,'bank_changed':False}

def refund(c,args):
    order,version,amount,dt,reason=args;s,o,ls,es=checked(c,order,version,'can_refund');a=E.won(amount);dt=E.valid_date(dt);note=C.val(reason)
    if dt<o['dt'][:10]:raise ValueError('Refund sanasi xariddan oldin.')
    if a>s['remaining_refund']:raise ValueError('Refund qoldig‘idan oshdi.')
    if any(e['kind']=='refund' and e['dt']==dt and e['amount']==a for e in es):raise ValueError('Shu sana va summada refund bor. Takroriy kiritish bloklandi.')
    i=C.refund(c,o['id'],a,dt)
    return i,{'order':o['id'],'amount':a,'date':dt,'reason':note,'previous_refund':s['refunded'],'total_refund':s['refunded']+a}
