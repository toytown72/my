from pathlib import Path
import subprocess,tempfile,json
p=Path.cwd()/'coway-yugu-ulaanbaatar-guide.html'
chrome=r'C:\Program Files\Google\Chrome\Application\chrome.exe'
profile=tempfile.mkdtemp(prefix='coway-report-check-')
args=[chrome,'--headless=new','--disable-gpu','--no-first-run','--disable-extensions','--no-default-browser-check','--user-data-dir='+profile,'--virtual-time-budget=1500','--dump-dom',p.as_uri()]
r=subprocess.run(args,stdout=subprocess.PIPE,stderr=subprocess.PIPE,timeout=45)
dom=r.stdout.decode('utf-8','replace')
(Path.cwd()/'.transport-work/rendered.html').write_text(dom,encoding='utf-8')
assert '2027-01-15' in dom, 'date calculator did not initialize'
assert '톈진 반출·철도 배차 대기' in dom
assert 'width:40%' in dom, 'timeline did not initialize'
print(json.dumps({'exit':r.returncode,'dom_bytes':len(r.stdout),'javascript_initialized':True}))
shot=Path.cwd()/'.transport-work/report-desktop.png'
r=subprocess.run([chrome,'--headless=new','--disable-gpu','--no-first-run','--user-data-dir='+profile,'--virtual-time-budget=1500','--window-size=1280,1100','--screenshot='+str(shot),p.as_uri()],stdout=subprocess.PIPE,stderr=subprocess.PIPE,timeout=45)
print('screenshot',shot.exists())
