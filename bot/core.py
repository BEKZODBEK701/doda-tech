"""DODA v1 core. Integer KRW, integer USD cents, atomic SQLite ledger."""
import os, sqlite3, json, re, hashlib
from pathlib import Path
from decimal import Decimal, InvalidOperation
from contextlib import contextmanager
from datetime import datetime,date
from zoneinfo import ZoneInfo
from legacy import bank as legacy_bank, store as legacy_store, num, textval, clean
ROOT=Path(os.environ.get('DODA_DATA','/var/lib/doda-tech-bot'))
DB=ROOT/'doda_business_v100.db'
TZ=ZoneInfo('Asia/Seoul')
COMPANIES=['ETY GLOBAL','KORUZ HOLDING','BM HOLDING','MK HOLDING','SOMOK']
RIGHTS=['purchase','sale','stock','pickup','buyers','cards','payments','expenses','reports','excel','returns','history','customers']
SCHEMA='''
CREATE TABLE IF NOT EXISTS companies(id INTEGER PRIMARY KEY,name TEXT NOT NULL UNIQUE COLLATE NOCASE);
CREATE TABLE IF NOT EXISTS banks(id INTEGER PRIMARY KEY,company INTEGER NOT NULL REFERENCES companies,bank TEXT NOT NULL,kind TEXT NOT NULL CHECK(kind IN ('credit','debit')),limit_krw INTEGER NOT NULL,opening INTEGER NOT NULL,UNIQUE(company,bank,kind));
CREATE TABLE IF NOT EXISTS cards(id INTEGER PRIMARY KEY,bank_id INTEGER NOT NULL REFERENCES banks,holder TEXT NOT NULL,prefix TEXT NOT NULL,suffix TEXT NOT NULL,UNIQUE(bank_id,prefix,suffix));
CREATE TABLE IF NOT EXISTS profiles(id INTEGER PRIMARY KEY,store TEXT NOT NULL,account TEXT NOT NULL DEFAULT '',recipient TEXT NOT NULL,address TEXT NOT NULL,phone TEXT NOT NULL DEFAULT '',postcode TEXT NOT NULL DEFAULT '',UNIQUE(store,account,recipient,address,phone,postcode));
CREATE TABLE IF NOT EXISTS orders(id INTEGER PRIMARY KEY,store TEXT NOT NULL,number TEXT NOT NULL,dt TEXT NOT NULL,card INTEGER NOT NULL REFERENCES cards,profile INTEGER NOT NULL REFERENCES profiles,charge INTEGER NOT NULL CHECK(charge>=0),historical INTEGER NOT NULL DEFAULT 0,UNIQUE(store,number));
CREATE TABLE IF NOT EXISTS lots(id INTEGER PRIMARY KEY,order_id INTEGER NOT NULL REFERENCES orders,model TEXT NOT NULL,cpu TEXT NOT NULL DEFAULT '',ram TEXT NOT NULL DEFAULT '',ssd TEXT NOT NULL DEFAULT '',display TEXT NOT NULL DEFAULT '',qty INTEGER NOT NULL CHECK(qty>0),cost INTEGER NOT NULL CHECK(cost>=0),arrived INTEGER NOT NULL DEFAULT 0,picked INTEGER NOT NULL DEFAULT 0,canceled INTEGER NOT NULL DEFAULT 0,CHECK(arrived>=picked AND picked>=0 AND canceled>=0 AND arrived+canceled<=qty));
CREATE TABLE IF NOT EXISTS bank_events(id INTEGER PRIMARY KEY,bank_id INTEGER NOT NULL REFERENCES banks,card INTEGER REFERENCES cards,kind TEXT NOT NULL,amount INTEGER NOT NULL CHECK(amount>0),delta INTEGER NOT NULL,dt TEXT NOT NULL,order_id INTEGER REFERENCES orders,note TEXT NOT NULL DEFAULT '');
CREATE TABLE IF NOT EXISTS customers(id INTEGER PRIMARY KEY,name TEXT NOT NULL UNIQUE COLLATE NOCASE);
CREATE TABLE IF NOT EXISTS sales(id INTEGER PRIMARY KEY,customer INTEGER NOT NULL REFERENCES customers,model TEXT NOT NULL,qty INTEGER NOT NULL CHECK(qty>0),usd_cents INTEGER NOT NULL CHECK(usd_cents>0),dt TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS allocations(id INTEGER PRIMARY KEY,sale INTEGER NOT NULL REFERENCES sales,lot INTEGER NOT NULL REFERENCES lots,qty INTEGER NOT NULL CHECK(qty>0),returned INTEGER NOT NULL DEFAULT 0 CHECK(returned>=0 AND returned<=qty));
CREATE TABLE IF NOT EXISTS customer_payments(id INTEGER PRIMARY KEY,customer INTEGER NOT NULL REFERENCES customers,amount INTEGER NOT NULL CHECK(amount>0),dt TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS expenses(id INTEGER PRIMARY KEY,company INTEGER NOT NULL REFERENCES companies,person TEXT NOT NULL,description TEXT NOT NULL,amount INTEGER NOT NULL CHECK(amount>0),source TEXT NOT NULL,dt TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS reimbursements(id INTEGER PRIMARY KEY,company INTEGER NOT NULL REFERENCES companies,person TEXT NOT NULL,amount INTEGER NOT NULL CHECK(amount>0),dt TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS company_payments(id INTEGER PRIMARY KEY,company INTEGER NOT NULL REFERENCES companies,amount INTEGER NOT NULL CHECK(amount>0),dt TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS serials(serial TEXT PRIMARY KEY COLLATE NOCASE,lot INTEGER NOT NULL REFERENCES lots);
CREATE TABLE IF NOT EXISTS staff(uid INTEGER PRIMARY KEY,name TEXT NOT NULL,rights TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS pickup_events(id INTEGER PRIMARY KEY,lot INTEGER NOT NULL REFERENCES lots,qty INTEGER NOT NULL CHECK(qty>0),actor TEXT NOT NULL,worker TEXT NOT NULL,dt TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS account_owners(store TEXT NOT NULL,account TEXT NOT NULL,owner TEXT NOT NULL,PRIMARY KEY(store,account));
CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY,actor TEXT NOT NULL,action TEXT NOT NULL,dt TEXT NOT NULL,ref TEXT UNIQUE);
CREATE TABLE IF NOT EXISTS image_hashes(hash TEXT PRIMARY KEY,ref TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY,value TEXT NOT NULL);
'''
def now(): return datetime.now(TZ).isoformat(timespec='seconds')
def today(): return now()[:10]
def day(x): return date.fromisoformat(str(x)[:10]).isoformat()
def purchase_date(value):
    v=str(value or '').strip().replace('/', '-')
    try:
        if re.fullmatch(r'\d{4}-\d{2}-\d{2}',v):return date.fromisoformat(v).isoformat()
        m=re.fullmatch(r'\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(:\d{2})?(?:Z|[+-]\d{2}:\d{2})?',v)
        if not m:raise ValueError()
        dt=datetime.fromisoformat(v.replace('Z','+00:00'))
        dt=dt.astimezone(TZ) if dt.tzinfo else dt.replace(tzinfo=TZ)
        return dt.isoformat(timespec='seconds' if m.group(1) else 'minutes')
    except (ValueError,TypeError):raise ValueError('Xarid sanasi yoki vaqti noto‘g‘ri.') from None
def purchase_display(value):
    v=purchase_date(value)
    return v if len(v)==10 else v[:-6].replace('T',' ')

def val(x, label='Ma’lumot'): return textval(x,label,500)
def money(x):
    try: d=Decimal(str(x).replace(',','').replace('$','').strip())*100
    except InvalidOperation: raise ValueError('USD narx xato.') from None
    if not d.is_finite() or d<=0 or d!=d.to_integral_value() or d>10**12: raise ValueError('USD narx xato.')
    return int(d)
def usd(x): return f'${Decimal(x)/100:,.2f}'
def won(x): return f'₩{x:,}'
def conn():
    ROOT.mkdir(parents=True,exist_ok=True,mode=0o700); c=sqlite3.connect(DB,timeout=20); c.row_factory=sqlite3.Row;c.execute('PRAGMA foreign_keys=ON');return c
@contextmanager
def tx():
    c=conn()
    try: c.execute('BEGIN IMMEDIATE');yield c;c.commit()
    except BaseException:c.rollback();raise
    finally:c.close()
def init():
    c=conn()
    try:
        c.executescript(SCHEMA)
        # Preserve profile IDs and foreign keys while extending the legacy unique key.
        if 'phone' not in {r[1] for r in c.execute('PRAGMA table_info(profiles)')}:
            c.execute('PRAGMA foreign_keys=OFF');c.execute('BEGIN IMMEDIATE')
            if 'phone' not in {r[1] for r in c.execute('PRAGMA table_info(profiles)')}:
                c.execute("CREATE TABLE profiles_new(id INTEGER PRIMARY KEY,store TEXT NOT NULL,account TEXT NOT NULL DEFAULT '',recipient TEXT NOT NULL,address TEXT NOT NULL,phone TEXT NOT NULL DEFAULT '',postcode TEXT NOT NULL DEFAULT '',UNIQUE(store,account,recipient,address,phone,postcode))")
                c.execute('INSERT INTO profiles_new(id,store,account,recipient,address) SELECT id,store,account,recipient,address FROM profiles')
                c.execute('DROP TABLE profiles');c.execute('ALTER TABLE profiles_new RENAME TO profiles')
                if c.execute('PRAGMA foreign_key_check').fetchone():raise RuntimeError('Profil migratsiyasi: foreign key xato.')
            c.commit();c.execute('PRAGMA foreign_keys=ON')
        c.execute('BEGIN IMMEDIATE')
        for col in ('gpu','os','color'):
            if col not in {r[1] for r in c.execute('PRAGMA table_info(lots)')}:
                c.execute(f"ALTER TABLE lots ADD COLUMN {col} TEXT NOT NULL DEFAULT ''")
        c.executemany('INSERT OR IGNORE INTO companies(name) VALUES(?)',[(x,) for x in COMPANIES]);c.commit()
    finally:c.close()
def rows(c,q,args=()):return c.execute(q,args).fetchall()
def one(c,q,args=()):
    r=c.execute(q,args).fetchone()
    if r is None:raise ValueError('Ma’lumot topilmadi.')
    return r
def insert(c,q,args):return c.execute(q,args).lastrowid
def company(c,x):return one(c,'SELECT id FROM companies WHERE name=? COLLATE NOCASE OR CAST(id AS TEXT)=?',(str(x),str(x)))[0]
def add_company(c,x):return insert(c,'INSERT INTO companies(name) VALUES(?)',(val(x),))
def group(c,co,b,k,l,o):
    co=company(c,co);b=bank(b);k=str(k).lower();l=num(l,True);o=num(o,True)
    if k not in ('credit','debit') or (k=='credit' and (l<=0 or o>l)) or (k=='debit' and l!=0):raise ValueError('Bank turi, limit yoki boshlang‘ich balans xato.')
    return insert(c,'INSERT INTO banks(company,bank,kind,limit_krw,opening) VALUES(?,?,?,?,?)',(co,b,k,l,o))
def add_card(c,g,h,p,s):
    p,s=str(p),str(s)
    if not re.fullmatch(r'\d{8}',p) or not re.fullmatch(r'\d{4}',s):raise ValueError('Faqat 8+4 ni yozing.')
    b=one(c,'SELECT * FROM banks WHERE id=?',(num(g),))
    if c.execute('SELECT 1 FROM cards k JOIN banks b ON b.id=k.bank_id WHERE b.bank=? AND k.prefix=? AND k.suffix=?',(b['bank'],p,s)).fetchone():raise ValueError('Karta takrorlangan.')
    return insert(c,'INSERT INTO cards(bank_id,holder,prefix,suffix) VALUES(?,?,?,?)',(g,val(h),p,s))
def status(c,g):return one(c,'SELECT b.*,opening+COALESCE((SELECT SUM(delta) FROM bank_events WHERE bank_id=b.id),0) balance FROM banks b WHERE id=?',(g,))
def event(c,g,kind,amount,dt,card=None,order=None,note=''):
    a=num(amount);b=status(c,g);dt=purchase_date(dt) if kind=='purchase' else day(dt)
    if card is not None and one(c,'SELECT bank_id FROM cards WHERE id=?',(card,))[0]!=g:raise ValueError('Karta bankka mos emas.')
    if kind not in ('purchase','refund','payment','deposit','expense'):raise ValueError('Operatsiya xato.')
    if kind=='payment' and b['kind']!='credit' or kind=='deposit' and b['kind']!='debit':raise ValueError('Bank turi mos emas.')
    d=a if kind in ('purchase','expense') else -a
    if b['kind']=='debit':d=-d
    # Bank statements may legitimately exceed limit or create credit balance; no silent clamping.
    return insert(c,'INSERT INTO bank_events(bank_id,card,kind,amount,delta,dt,order_id,note) VALUES(?,?,?,?,?,?,?,?)',(g,card,kind,a,d,dt,order,note))
def bank(x):
    key=re.sub(r'[\s()._-]+','',str(x or '')).casefold()
    if key in ('외환카드','외환','keb','kebcard','kebhana','kebhanacard'):return 'hana'
    return legacy_bank(x)

def english_product(field,value):
    # Only explicit vocabulary; do not manufacture model codes or unseen specifications.
    v=' '.join(str(value or '').split())
    mapping={'다이슨':'Dyson','뉴로비':'Nurobi','스팟앤스크럽':'Spot+Scrub','로봇 청소기':'Robot Cleaner','로봇청소기':'Robot Cleaner','프리도스':'FreeDOS','지포스':'GeForce','인텔':'Intel','코어':'Core','라이젠':'Ryzen','미카실버':'Mica Silver','미카 실버':'Mica Silver','기가바이트':'GB','기가':'GB'}
    if re.fullmatch(r'다이슨\s+r3\s+뉴로비\s+스팟앤스크럽\s+UV\s+로봇\s*청소기',v,re.I):return 'Dyson R3 Nurobi Spot+Scrub UV Robot Cleaner'
    for a,b in mapping.items():v=v.replace(a,b)
    v=re.sub(r'(\d{1,2})세대',lambda m:m[1]+('th' if 10<=int(m[1])%100<=20 else {1:'st',2:'nd',3:'rd'}.get(int(m[1])%10,'th'))+' Gen',v)
    v=re.sub(r'(?i)(\d)\s+(GB|TB|Hz)\b',r'\1\2',v)
    return v

def store(x):
    key=re.sub(r'[\s()._-]+','',str(x or '')).casefold()
    aliases={'쿠팡':'Coupang','쿠팡주':'Coupang','주쿠팡':'Coupang','coupang':'Coupang','coupanginc':'Coupang','g마켓':'Gmarket','지마켓':'Gmarket','gmarket':'Gmarket','옥션':'Auction','auction':'Auction','11번가':'11st','11st':'11st','다이슨':'Dyson','dyson':'Dyson','다이슨코리아':'Dyson','다이슨코리아유':'Dyson','유다이슨코리아':'Dyson','dysonkorea':'Dyson','dysonkorealtd':'Dyson'}
    return aliases[key] if key in aliases else legacy_store(x)

def card_candidates(c,d):
    # Compare only digits that are visible in both the receipt and the stored mask.
    # Never infer unknown digits. The same bank is a mandatory filter.
    b=bank(d.get('bank'))
    def tidy(v):
        return re.sub(r'[\s\-–—()]','',str(v or '')).translate(str.maketrans({'＊':'*','•':'*','●':'*','×':'*','X':'*','x':'*','·':'*'}))
    z={k:tidy(d.get(k)) for k in ('card_number','prefix','suffix','last4_pattern')}
    if any(re.fullmatch(r'\d{13,19}',v) for v in z.values()):raise ValueError('To‘liq karta raqamini yubormang.')
    full=[]
    for k in ('card_number','prefix','suffix','last4_pattern'):
        v=z[k]
        if re.fullmatch(r'[0-9*]{16}',v) and '*' in v:full.append(v)
    # Raw receipt mask takes precedence over redundant AI-derived fragments.
    # A conflict between two full masks is not safe to auto-save.
    conflict=any(any(x.isdigit() and y.isdigit() and x!=y for x,y in zip(full[0],v)) for v in full[1:]) if full else False
    lead=''; tails=['****']
    if full:
        v=full[0];lead=v[:8];tails=[v[-4:]]
    else:
        heads=[]
        for k in ('card_number','prefix'):
            v=z[k]
            if not v:continue
            if re.fullmatch(r'[0-9*]{4,8}',v) and v[0].isdigit():heads.append(v.ljust(8,'*'))
            elif re.fullmatch(r'\d{4,8}\*+',v):heads.append(v.rstrip('*').ljust(8,'*'))
            else:conflict=True
        if heads:
            lead=heads[0]
            for h in heads[1:]:
                if any(x.isdigit() and y.isdigit() and x!=y for x,y in zip(lead,h)):conflict=True
                lead=''.join(x if x.isdigit() else y for x,y in zip(lead,h))
        explicit=[]; bare=[]
        for k in ('last4_pattern','suffix'):
            v=z[k]
            if not v:continue
            if re.fullmatch(r'\d{3}',v):bare.append(v)
            elif re.fullmatch(r'[0-9*]{4}',v):explicit.append(v)
            elif re.fullmatch(r'\*+[0-9*]{4}',v):explicit.append(v[-4:])
            else:conflict=True
        if explicit:
            tail=explicit[0]
            for t in explicit[1:]:
                if any(x.isdigit() and y.isdigit() and x!=y for x,y in zip(tail,t)):conflict=True
                tail=''.join(x if x.isdigit() else y for x,y in zip(tail,t))
            # A bare 3-digit fragment has no position; do not right-align it
            # over an explicit mask such as 206*. Accept redundant 206.
            for v in bare:
                if not any(all(a=='*' or a==b for a,b in zip(tail,t)) for t in (v+'*','*'+v)):conflict=True
            tails=[tail]
        elif bare:
            if len(set(bare))>1:conflict=True
            tails=[bare[0]+'*','*'+bare[0]]
    lead=lead.ljust(8,'*')
    if not any(x.isdigit() for x in lead+''.join(tails)):raise ValueError('Karta raqami yetishmaydi.')
    rr=rows(c,'SELECT k.*,b.bank,b.company,b.kind,co.name company_name FROM cards k JOIN banks b ON b.id=k.bank_id JOIN companies co ON co.id=b.company WHERE b.bank=? ORDER BY k.id',(b,))
    def counts(pattern,stored):
        pairs=[(x,y) for x,y in zip(pattern,stored) if x.isdigit() and y.isdigit()]
        return sum(x==y for x,y in pairs),sum(x!=y for x,y in pairs)
    ranked=[]
    for r in rr:
        pm,pe=counts(lead,r['prefix'])
        tm,te=max((counts(t,r['suffix']) for t in tails),key=lambda v:(-v[1],v[0]))
        ranked.append((r,pm,pe,tm,te))
    ranked.sort(key=lambda x:(x[2]+x[4],-(x[1]+x[3]),-x[1],x[0]['id']))
    exact=[x for x in ranked if x[2]+x[4]==0]
    if exact and not conflict:
        r,pm,pe,tm,te=exact[0]
        strong=(pm>=6 and tm>=3) or (pm>=4 and tm==4) or (pm==8) or (pm==0 and tm==4)
        if len(exact)==1 and strong:return [r],True
        return [x[0] for x in exact],False
    # OCR disagreement or incomplete evidence: show closest same-bank cards,
    # but require administrator confirmation before changing financial balances.
    near=[x for x in ranked if x[1]+x[3]>=4 and x[2]+x[4]<=2]
    return [x[0] for x in (near or ranked)[:15]],False

def card_match(c,d):
    rr,strong=card_candidates(c,d)
    if len(rr)==1 and strong:return rr[0]['id'],'Karta: ko‘rinadigan raqamlar bo‘yicha mos.'
    if not rr:raise ValueError('Mos karta topilmadi. Bank va karta niqobini tekshiring.')
    options='; '.join(f"ID {r['id']}: {r['company_name']} / {r['bank']} / {r['prefix']}****{r['suffix']}" for r in rr[:15])
    raise ValueError('Karta tasdiqlanishi kerak: '+options+'. Administrator: /fix card_id | ID')

def match_card(c,d):return card_match(c,d)[0]
def mask_key(x):
    return re.sub(r'\*+', '*', re.sub(r'\s+', '', str(x).casefold().replace('＊','*')))
def visible_match(a,b):
    a,b=mask_key(a),mask_key(b)
    if a==b:return True
    # A partial string may match a full one, but never equate different partial strings.
    if ('*' in a)==('*' in b):return False
    if '*' in b:a,b=b,a
    return bool(re.fullmatch(re.escape(a).replace(r'\*','.*'),b))
def phone_mask(x):
    if x is None or str(x).strip()=='':return ''
    t=re.sub(r'[\s()-]','',str(x)).replace('＊','*')
    m=re.fullmatch(r'(010)(?:\*{1,8}|\d{4})?(\d{4})',t)
    if not m:raise ValueError('Telefon: 010****4434 kabi ko‘rinadigan raqamlarni yozing.')
    return m[1]+'****'+m[2]
def postal(x,address):
    m=re.search(r'^\s*\((\d{5})\)',address)
    v=str(x or '').strip()
    if v and not re.fullmatch(r'\d{5}',v):raise ValueError('Pochta indeksi 5 raqam bo‘lsin.')
    if m and v and m[1]!=v:raise ValueError('Pochta indeksi manzilga mos emas.')
    return v or (m[1] if m else '')
def profile(c,st,account,recipient,address,phone=None,postcode=None):
    r=val(recipient,'ID egasi');a=val(address,'Manzil');ac=''  # legacy account argument intentionally ignored
    if not any(ch.isalnum() for ch in r) or not any(ch.isalnum() for ch in a):raise ValueError('ID egasi yoki manzil ko‘rinmaydi.')
    ph=phone_mask(phone);pc=postal(postcode,a)
    # The visible recipient is the internal ID-owner label. Legacy login is not a matching key.
    rr=rows(c,'SELECT * FROM profiles WHERE store=?',(st,))
    def addr(x):return re.sub(r'^\s*\(\d{5}\)\s*','',x)
    exact=[x for x in rr if mask_key(x['recipient'])==mask_key(r) and mask_key(addr(x['address']))==mask_key(addr(a)) and x['phone']==ph and (x['postcode'] or postal(None,x['address']))==pc]
    if len(exact)==1:return exact[0]['id']
    if len(exact)>1:raise ValueError('Bir nechta profil mos. ID egasini aniqlashtiring.')
    # Match a masked observation to a known profile only when phone AND postal code agree.
    if ph and pc:
        matches=[x for x in rr if x['phone']==ph and (x['postcode'] or postal(None,x['address']))==pc and visible_match(r,x['recipient']) and visible_match(addr(a),addr(x['address']))]
        if len(matches)==1:return matches[0]['id']
        if len(matches)>1:raise ValueError('Bir nechta profil mos. ID egasini aniqlashtiring.')
    # Masked recipient/address are legitimate observations, not missing values.
    # Without a visible phone, do not silently merge multiple masked people.
    if ('*' in mask_key(r) or '*' in mask_key(a)) and not ph:raise ValueError('Niqoblangan profil uchun telefonning ko‘rinadigan raqamlari kerak.')
    c.execute('INSERT OR IGNORE INTO profiles(store,account,recipient,address,phone,postcode) VALUES(?,?,?,?,?,?)',(st,ac,r,a,ph,pc))
    return one(c,'SELECT id FROM profiles WHERE store=? AND account=? AND recipient=? AND address=? AND phone=? AND postcode=?',(st,ac,r,a,ph,pc))[0]
def dyson_order_number(value):
    v=value.strip()
    m=re.fullmatch(r'#?(?:KCP)?([0-9]{12})',v,re.IGNORECASE)
    return m[1] if m else v
def purchase(c,d,hashes=()):
    st=store(d.get('store'));oid=val(d.get('order_id'),'Buyurtma raqami');ids=d.get('order_ids') or [oid]
    if not isinstance(ids,list):raise ValueError('Buyurtma raqamlari ro‘yxati noto‘g‘ri.')
    if st=='Dyson':
        # KCP payment references can wrap the exact 12-digit Dyson order number.
        # Never merge different numeric IDs or discard a conflicting number.
        oid=dyson_order_number(oid);ids=[dyson_order_number(str(x)) for x in ids]
    if set(map(str,ids))!={oid}:raise ValueError('Bir nechta buyurtma raqami topildi.')
    if st=='Dyson' and re.fullmatch(r'[0-9]{12}',oid):
        aliases=(oid,'KCP'+oid,'#'+oid,'#KCP'+oid)
        if c.execute('SELECT 1 FROM orders WHERE store=? AND UPPER(TRIM(number)) IN (?,?,?,?)',(st,*aliases)).fetchone():raise ValueError('Takroriy Dyson buyurtmasi.')
    dt=purchase_date(d.get('date'));charge=num(d.get('card_amount'),True);card,note=card_match(c,d) if not d.get('card_id') else (num(d['card_id']),'');k=one(c,'SELECT * FROM cards WHERE id=?',(card,));pr=profile(c,st,d.get('account'),d.get('recipient'),d.get('address'),d.get('phone'),d.get('postcode'))
    items=d.get('items');historical=d.get('historical') is True
    if not isinstance(items,list) or not items or len(items)>100:raise ValueError('Mahsulotlar yetishmaydi.')
    parsed=[]
    for it in items:
        q=num(it.get('qty'));cost=num(it.get('line_charge'),True) if it.get('line_charge') is not None else None
        if len(items)==1 and cost is None:cost=charge
        if cost is None:raise ValueError('Aralash buyurtmada har modelning haqiqiy xarid summasi kerak.')
        model=english_product('model',val(it.get('model'),'Model'))
        specs=[english_product(z,it.get(z)) for z in ('cpu','ram','ssd','display','gpu','os','color')]
        if any(re.search(r'[가-힣]',x) for x in [model,*specs]):raise ValueError('Model/parametrni inglizchada kiriting: /fix items | JSON. Noma’lum parametrni bo‘sh qoldiring.')
        parsed.append((model,*specs,q,cost))
    if sum(x[-1] for x in parsed)!=charge:raise ValueError('Mahsulot summalari karta to‘loviga teng emas.')
    for h in hashes:
        if c.execute('SELECT 1 FROM image_hashes WHERE hash=?',(h,)).fetchone():raise ValueError('Takroriy chek.')
    i=insert(c,'INSERT INTO orders(store,number,dt,card,profile,charge,historical) VALUES(?,?,?,?,?,?,?)',(st,oid,dt,card,pr,charge,int(historical)))
    for x in parsed:
        ar=x[-2] if d.get('delivered') is True else 0
        c.execute('INSERT INTO lots(order_id,model,cpu,ram,ssd,display,gpu,os,color,qty,cost,arrived) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',(i,*x,ar))
    if charge and not historical:event(c,k['bank_id'],'purchase',charge,dt,card,i,note=note)
    for h in hashes:c.execute('INSERT INTO image_hashes VALUES(?,?)',(h,f'order:{i}'))
    return i
def pick(c,l,q,actor="unknown",worker=None):
    l=num(l);q=num(q);r=one(c,'SELECT * FROM lots WHERE id=?',(l,));p=r['picked']+q
    if p>r['qty']-r['canceled']:raise ValueError('Olib ketish soni ortiqcha.')
    c.execute('UPDATE lots SET picked=?,arrived=MAX(arrived,?) WHERE id=?',(p,p,l))
    c.execute('INSERT INTO pickup_events(lot,qty,actor,worker,dt) VALUES(?,?,?,?,?)',(l,q,str(actor),worker or 'Noma’lum',now()));return l
def cancel(c,l,q):
    l=num(l);q=num(q);r=one(c,'SELECT * FROM lots WHERE id=?',(l,));n=r['canceled']+q
    if n>r['qty']-r['picked']:raise ValueError('Omborga olingan mahsulot uchun qaytarish alohida kerak.')
    c.execute('UPDATE lots SET canceled=?,arrived=MIN(arrived,qty-?) WHERE id=?',(n,n,l));return l
def refund(c,o,a,dt):
    o=num(o);a=num(a);r=one(c,'SELECT o.*,k.bank_id FROM orders o JOIN cards k ON k.id=o.card WHERE o.id=?',(o,))
    if r['historical']:raise ValueError('Tarixiy buyurtma refundini alohida joriy operatsiya sifatida kiriting.')
    paid=one(c,"SELECT COALESCE(SUM(amount),0) FROM bank_events WHERE order_id=? AND kind='refund'",(o,))[0]
    if a+paid>r['charge']:raise ValueError('Refund xariddan katta.')
    note=one(c,"SELECT COALESCE(MAX(note),'') FROM bank_events WHERE order_id=? AND kind='purchase'",(o,))[0]
    return event(c,r['bank_id'],'refund',a,dt,r['card'],o,note=note)
def inventory(c):
    shop="-COALESCE((SELECT SUM(t.qty) FROM shop_stock t WHERE t.lot=l.id),0)" if c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='shop_stock'").fetchone() else ""
    return rows(c,'SELECT l.*,o.dt,o.number,o.store,b.company,l.picked-COALESCE((SELECT SUM(a.qty-a.returned) FROM allocations a WHERE a.lot=l.id),0)'+shop+' available FROM lots l JOIN orders o ON o.id=l.order_id JOIN cards k ON k.id=o.card JOIN banks b ON b.id=k.bank_id ORDER BY o.dt,l.id')
def customer(c,name):
    name=val(name);c.execute('INSERT OR IGNORE INTO customers(name) VALUES(?)',(name,));return one(c,'SELECT id FROM customers WHERE name=? COLLATE NOCASE',(name,))[0]
def sale(c,name,model,q,price,dt,lot_ids=None):
    q=num(q);price=money(price);dt=day(dt);model=val(model);match=[r for r in inventory(c) if clean(r['model'])==clean(model) and r['available']>0 and r['dt'][:10]<=dt and (not lot_ids or r['id'] in lot_ids)]
    if sum(r['available'] for r in match)<q:raise ValueError('Omborda yetarli aniq model yo‘q.')
    # Disambiguate identical model names with different specifications unless lots were chosen explicitly.
    if len({tuple(clean(r[k]) for k in ('cpu','ram','ssd','display','gpu','os','color')) for r in match})>1 and not lot_ids:raise ValueError('Model parametrlari turlicha. Lot ID tanlang.')
    i=insert(c,'INSERT INTO sales(customer,model,qty,usd_cents,dt) VALUES(?,?,?,?,?)',(customer(c,name),model,q,price,dt));left=q
    for r in match:
        n=min(left,r['available']);c.execute('INSERT INTO allocations(sale,lot,qty) VALUES(?,?,?)',(i,r['id'],n));left-=n
        if not left:break
    return i
def sale_return(c,s,q):
    s=num(s);q=num(q);rs=rows(c,'SELECT * FROM allocations WHERE sale=? ORDER BY id DESC',(s,))
    if sum(r['qty']-r['returned'] for r in rs)<q:raise ValueError('Qaytarish soni sotuvdan katta.')
    for r in rs:
        n=min(q,r['qty']-r['returned']);c.execute('UPDATE allocations SET returned=returned+? WHERE id=?',(n,r['id']));q-=n
        if not q:break
    return s
def transfer(c,s,q,new,price,dt):
    r=one(c,'SELECT * FROM sales WHERE id=?',(num(s),));before={a['lot']:a['returned'] for a in rows(c,'SELECT * FROM allocations WHERE sale=?',(s,))};sale_return(c,s,q)
    # Transfer the precise returned lots rather than other FIFO stock.
    diffs=[(a['lot'],a['returned']-before[a['lot']]) for a in rows(c,'SELECT * FROM allocations WHERE sale=?',(s,)) if a['returned']>before[a['lot']]]
    dt=day(dt)
    if dt<r['dt']:raise ValueError('Sana eski sotuvdan oldin.')
    i=insert(c,'INSERT INTO sales(customer,model,qty,usd_cents,dt) VALUES(?,?,?,?,?)',(customer(c,new),r['model'],num(q),money(price),dt))
    for l,n in diffs:c.execute('INSERT INTO allocations(sale,lot,qty) VALUES(?,?,?)',(i,l,n))
    return i
def customer_balance(c,k):return one(c,'SELECT COALESCE((SELECT SUM(s.usd_cents*(a.qty-a.returned)) FROM sales s JOIN allocations a ON a.sale=s.id WHERE s.customer=?),0)-COALESCE((SELECT SUM(amount) FROM customer_payments WHERE customer=?),0)',(k,k))[0]
def customer_pay(c,name,a,dt):return insert(c,'INSERT INTO customer_payments(customer,amount,dt) VALUES(?,?,?)',(customer(c,name),money(a),day(dt)))
def expense(c,co,person,desc,a,source,dt):
    if source not in ('personal','company'):raise ValueError('Manba personal yoki company.')
    return insert(c,'INSERT INTO expenses(company,person,description,amount,source,dt) VALUES(?,?,?,?,?,?)',(company(c,co),val(person),val(desc),num(a),source,day(dt)))
def employee_balance(c,co,p):return one(c,"SELECT COALESCE((SELECT SUM(amount) FROM expenses WHERE company=? AND person=? AND source='personal'),0)-COALESCE((SELECT SUM(amount) FROM reimbursements WHERE company=? AND person=?),0)",(co,p,co,p))[0]
def reimburse(c,co,p,a,dt):
    co=company(c,co);a=num(a)
    if a>employee_balance(c,co,p):raise ValueError('Qaytarish qarzdan katta.')
    return insert(c,'INSERT INTO reimbursements(company,person,amount,dt) VALUES(?,?,?,?)',(co,p,a,day(dt)))
def company_pay(c,co,a,dt):return insert(c,'INSERT INTO company_payments(company,amount,dt) VALUES(?,?,?)',(company(c,co),num(a),day(dt)))
def audit(c,actor,action,ref=None):return insert(c,'INSERT INTO audit(actor,action,dt,ref) VALUES(?,?,?,?)',(str(actor),action,now(),ref))
def backup():
    p=ROOT/'backups';p.mkdir(exist_ok=True,mode=0o700);f=p/(now().replace(':','-')+'.db');a=conn();b=sqlite3.connect(f)
    try:a.backup(b)
    finally:b.close();a.close()
    os.chmod(f,0o600);return f
