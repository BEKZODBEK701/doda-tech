"""Manual OneDrive pilot; never uses live database or Telegram. Close Excel before sync."""
import os, sys, subprocess, tempfile, hashlib, fcntl
from pathlib import Path

os.umask(0o077)
ROOT=Path.home()/'.doda-v100-cloud-preview'
ROOT.mkdir(mode=0o700, exist_ok=True)
os.environ["DODA_DATA"]="/var/lib/doda-v100-telegram-preview"
import core as C
import unified_workbook as W
REMOTE_DIR='onedrive:DODA_TECH'
NAME='DODA TECH SINOV.xlsx'
REMOTE=REMOTE_DIR+'/'+NAME
LOCAL=ROOT/NAME

def rclone(*args):
    return subprocess.run(['rclone',*args],check=True,stdout=subprocess.PIPE,timeout=120).stdout

def get():
    return rclone('cat',REMOTE)

def put():
    rclone('copyto','--ignore-times',str(LOCAL),REMOTE)
    if hashlib.sha256(get()).digest()!=hashlib.sha256(LOCAL.read_bytes()).digest():
        raise RuntimeError('OneDrive fayli mos kelmadi; qayta tekshiring.')

def workbook_equal(before, after):
    # Ignore ZIP container timestamps and workbook creation/modification timestamps only.
    # Every other workbook part (including hidden action tables) must match byte for byte.
    import io, zipfile, xml.etree.ElementTree as ET
    def parts(data):
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            names=z.namelist()
            if len(set(names))!=len(names): raise ValueError('duplicate archive entries')
            out={name:z.read(name) for name in names}
            if 'docProps/core.xml' in out:
                root=ET.fromstring(out['docProps/core.xml'])
                for tag in ('created','modified'):
                    for elem in root.findall('{http://purl.org/dc/terms/}'+tag):root.remove(elem)
                out['docProps/core.xml']=ET.tostring(root)
            return out
    try:
        return before==after or parts(before)==parts(after)
    except (ValueError, zipfile.BadZipFile, ET.ParseError, OSError, RuntimeError, NotImplementedError):
        return False

def main():
    if len(sys.argv)!=2 or sys.argv[1] not in ('init','sync'):
        raise SystemExit('cloud_preview.py init yoki sync')
    with (ROOT/'sync.lock').open('a') as lock:
        fcntl.flock(lock,fcntl.LOCK_EX|fcntl.LOCK_NB)
        C.init()
        if sys.argv[1]=='init':
            names=rclone('lsf',REMOTE_DIR,'--files-only').decode().splitlines()
            if NAME in names: raise SystemExit('Sinov Excel avval yaratilgan. init qayta ishlatilmaydi.')
            W.sync(LOCAL);put();print('OneDrive sinov Excel yaratildi:',NAME)
        else:
            original=get()
            if len(original)>20*1024*1024: raise SystemExit('Sinov fayli juda katta.')
            LOCAL.write_bytes(original)
            n,e=W.sync(LOCAL)
            if get()!=original: raise SystemExit('Excel bu orada o‘zgargan. Faylni yoping va sync ni takrorlang; bulutga yozilmadi.')
            if workbook_equal(original,LOCAL.read_bytes()):
                print('DODA SYNC: O‘ZGARISH YO‘Q — OneDrive ga yozilmadi.')
            else:
                put()
                print('DODA SYNC: O‘ZGARISH BOR — Excel yangilandi.')
            print('Yangi amallar:',n);print('\n'.join(e) if e else 'Sinxronizatsiya tekshirildi.')
if __name__=='__main__':main()
