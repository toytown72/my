from pathlib import Path
import urllib.request, base64, re, json, shutil, subprocess, os
p=Path.cwd()/'coway-yugu-ulaanbaatar-guide.html'
s=p.read_text(encoding='utf-8')
url='https://res.cloudinary.com/dlo8veppc/image/upload/v1695863543/image_9b2e72040a.png'
try:
    req=urllib.request.Request(url,headers={'User-Agent':'Mozilla/5.0'})
    img=urllib.request.urlopen(req,timeout=30).read()
    s=s.replace('src="'+url+'"','src="data:image/png;base64,'+base64.b64encode(img).decode()+'"')
    p.write_text(s,encoding='utf-8')
    print('photo_embedded',len(img))
except Exception as e:
    print('photo_embedding_failed',type(e).__name__,str(e))
assert len(s)>20000
ids=re.findall(r'\bid="([^"]+)"',s)
assert len(ids)==len(set(ids)), 'duplicate ids'
refs=re.findall(r"el\('([^']+)'\)",s)
assert set(refs)<=set(ids),set(refs)-set(ids)
assert sum([1,3,3,24,3,5,4,2])==45
assert sum([1,5,4,32,4,7,5,2])==60
print(json.dumps({'file':str(p),'bytes':p.stat().st_size,'ids':len(ids),'self_contained_photo':'data:image/png;base64' in s},ensure_ascii=False))
browsers=[Path(os.environ.get('PROGRAMFILES(X86)','C:/Program Files (x86)'))/'Microsoft/Edge/Application/msedge.exe',Path(os.environ.get('PROGRAMFILES','C:/Program Files'))/'Google/Chrome/Application/chrome.exe',Path(os.environ.get('PROGRAMFILES','C:/Program Files'))/'Microsoft/Edge/Application/msedge.exe']
print('browsers', [str(x) for x in browsers if x.exists()])

