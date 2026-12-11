"""Manual OneDrive pilot; never uses live database or Telegram. Close Excel before sync."""
import os, sys, subprocess, tempfile, hashlib, fcntl
from pathlib import Path

os.umask(0o077)
ROOT=Path.home()/'.doda-v100-cloud-preview'
ROOT.mkdir(mode=0o700, exist_ok=True)
os.environ['DODA_DATA']=str(ROOT)
import core as C
import workbook as W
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
            put();print('Yangi amallar:',n);print('\n'.join(e) if e else 'Excel va sinov bazasi yangilandi.')
if __name__=='__main__':main()
