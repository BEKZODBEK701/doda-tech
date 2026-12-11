"""Public-only statement renderer. No internal figures are ever supplied to image renderer."""
import io, textwrap, re
import core as C
from PIL import Image, ImageDraw, ImageFont
from pathlib import Path
FONT=Path('/usr/share/fonts/truetype/dejavu')
def font(n,b=False):
 cjk=Path('/usr/share/fonts/opentype/noto')/('NotoSansCJK-Bold.ttc' if b else 'NotoSansCJK-Regular.ttc')
 return ImageFont.truetype(str(cjk if cjk.is_file() else FONT/('DejaVuSans-Bold.ttf' if b else 'DejaVuSans.ttf')),n)

def public_view(s):
 # Group only exact recorded configurations, prices and dates; no change to the ledger.
 groups={};goods=[]
 for row in s['goods']:
  r=dict(row);r['model']=C.english_product('model',r['model']);r['specs']=C.english_product('specs',r.get('specs'))
  key=(r['model'].casefold(),r['specs'].casefold(),r['price'],r.get('dt',s['dt']))
  if r['specs'] and key in groups:
   g=groups[key];g['qty']+=r['qty'];g['total']+=r['total']
  else:
   goods.append(r)
   if r['specs']:groups[key]=r
 return {**s,'goods':goods}

def money(n):return ('-' if n<0 else '')+f'${abs(n)//100:,}.{abs(n)%100:02d}'
def render(s):
 s=public_view(s)
 # One continuous sheet per page; split long ledgers to keep Telegram/document limits safe.
 f=font(23);fb=font(24,True);small=font(20);head=font(40,True);width=1200
 def wrap(t,lim):
  out=[]; line=''
  for word in str(t).split():
   for part in textwrap.wrap(word,width=55,break_long_words=True,break_on_hyphens=False) or ['']:
    if line and f.getlength(line+' '+part)>lim:out.append(line);line=''
    line=(line+' '+part).strip()
  if line:out.append(line)
  return out or ['']
 rows=[]
 for g in s['goods']:
  a=wrap(g['model'],510);b=wrap((g.get('specs') or 'Parametr kiritilmagan')+' · '+g.get('dt',s['dt']),540);rows.append(('goods',a,b,g, max(100,30*(len(a)+len(b))+26)))
 for p in s['payments']:rows.append(('pay',[],[],p,70))
 pages=[];chunk=[];height=0
 for r in rows:
  if chunk and height+r[4]>2300:pages.append(chunk);chunk=[];height=0
  chunk.append(r);height+=r[4]
 pages.append(chunk)
 out=[]
 for i,chunk in enumerate(pages):
  h=415+sum(r[4] for r in chunk)+(245 if i==len(pages)-1 else 30);im=Image.new('RGB',(width,h),'white');d=ImageDraw.Draw(im);green='#B7DDA8';dark='#162521';gray='#46554F';line='#C7D1CD'
  def txt(x,y,t,ft=f,fill=dark,anchor=None):d.text((x,y),str(t),font=ft,fill=fill,anchor=anchor)
  d.rectangle((0,0,width,100),fill=green);txt(40,24,'DODA TECH',head,dark);txt(1160,42,f'{i+1}/{len(pages)}',fb,dark,'ra')
  txt(40,124,{'sale':'YANGI YUK','payment':'TO‘LOV CHEKI'}.get(s.get('kind'),'HISOB-KITOB'),head);txt(40,185,'Mijoz: '+s['name'],fb);txt(1160,187,s['dt'],f,dark,'ra')
  txt(40,232,('Chek '+('S' if s.get('kind')=='sale' else 'P')+'-'+str(s['source'])+' · ' if 'source' in s else '')+'Davr: '+s.get('start',s['dt'])+' — '+s['dt'],small,gray)
  d.rectangle((40,270,1160,326),fill='#DBEED5');txt(55,284,'Oldingi qoldiq',fb);txt(1140,284,money(s['opening']),fb,dark,'ra')
  d.rectangle((40,345,1160,395),fill=green);txt(55,357,'Model / parametr',fb,dark);txt(710,357,'Soni',fb,dark,'ra');txt(920,357,'Narxi',fb,dark,'ra');txt(1140,357,'Jami',fb,dark,'ra');y=395
  for kind,a,b,r,rh in chunk:
   d.rectangle((40,y,1160,y+rh),outline=line,width=1)
   if kind=='goods':
    for j,t in enumerate(a):txt(55,y+12+j*30,t,fb)
    for j,t in enumerate(b):txt(55,y+12+(len(a)+j)*30,t,small,gray)
    txt(710,y+12,str(r['qty']),f,dark,'ra');txt(920,y+12,money(r['price']),f,dark,'ra');txt(1140,y+12,money(r['total']),fb,dark,'ra')
   else:
    txt(55,y+20,r['dt']+'  ·  To‘lov',fb);txt(1140,y+20,money(-r['amount']),fb,'#B42318','ra')
   y+=rh
  if i==len(pages)-1:
   total=sum(x['total'] for x in s['goods']);paid=sum(x['amount'] for x in s['payments'])
   for label,val in [('Yangi mahsulotlar',total),('Jami qarz',s['opening']+total),('Qabul qilingan to‘lov',-paid)]:
    txt(55,y+12,label,f);txt(1140,y+12,money(val),fb,dark,'ra');y+=48
   d.rectangle((40,y+10,1160,y+90),fill=green);txt(55,y+34,'QOLGAN QARZ' if s['closing']>=0 else 'OLDINDAN TO‘LOV',fb,dark);txt(1140,y+27,money(abs(s['closing'])),head,dark,'ra')
  bio=io.BytesIO();im.save(bio,'PNG');out.append(bio.getvalue())
 return out

def send_to_admin(token,uid,s):
 import urllib.request,json,uuid
 pages=render(s)
 if len(pages)>20:raise ValueError('Chek juda uzun. Qisqaroq sana tanlang.')
 for i,blob in enumerate(pages):
  boundary=uuid.uuid4().hex;parts=[]
  for key,val in [('chat_id',str(uid)),('caption',f'DODA TECH · {i+1}/{len(pages)}')]:parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="{key}"\r\n\r\n{val}\r\n'.encode())
  parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="document"; filename="DODA-check-{i+1}.png"\r\nContent-Type: image/png\r\n\r\n'.encode()+blob+b'\r\n');parts.append(f'--{boundary}--\r\n'.encode())
  req=urllib.request.Request('https://api.telegram.org/bot'+token+'/sendDocument',data=b''.join(parts),headers={'Content-Type':'multipart/form-data; boundary='+boundary})
  try:
   with urllib.request.urlopen(req,timeout=15) as resp:result=json.load(resp)
   if not result.get('ok'):raise ValueError()
  except Exception:raise ValueError(f'Telegramga {i+1}-rasm yuborilmadi. Oldingi rasmlar yuborilgan bo‘lishi mumkin.') from None
 return len(pages)
