
import json,re,sys,time,datetime,subprocess,collections
from pathlib import Path
import openpyxl
HERE=Path(__file__).resolve().parent
XLSX=Path(sys.argv[1])
F=json.loads(re.search(r'const F=(\[.*?\]);',(HERE/'index.html').read_text(encoding='utf-8')).group(1))
def s(x):
    if isinstance(x,datetime.datetime): return f'{x.day}/{x.month}/{x.year}'
    if isinstance(x,float) and x.is_integer(): x=int(x)
    return '' if x is None else str(x).strip()
def convert():
    wb=openpyxl.load_workbook(XLSX,data_only=True,read_only=True)
    it=wb['الأجهزة'].iter_rows(values_only=True)
    H=[s(h) for h in next(it)]
    seen=collections.Counter();out=[]
    for row in it:
        r=dict(zip(H,row))
        if not s(r.get('اسم الجهاز')): continue
        d={k:s(r.get(k)) for k in F}
        i=d['كود الجهاز'] or d['الرقم التسلسلي'] or 'row-'+s(r.get('م'))
        seen[i]+=1
        d['id']=i if seen[i]==1 else f'{i} ({seen[i]})'
        out.append(d)
    it=wb['دفتر الأعطال'].iter_rows(values_only=True)
    H=[s(h) for h in next(it)]
    K={'no':'رقم أمر الشغل','date':'تاريخ العطل','code':'كود الجهاز','name':'اسم الجهاز','dept':'القسم','level':'درجة الخطورة','state':'الحالة'}
    W=[]
    for row in it:
        r=dict(zip(H,row))
        if s(r.get(K['code'])): W.append({k:s(r.get(c)) for k,c in K.items()})
    (HERE/'faults.json').write_text(json.dumps(W[::-1],ensure_ascii=False),encoding='utf-8')
    wb.close()
    (HERE/'data.json').write_text(json.dumps(out,ensure_ascii=False),encoding='utf-8')
    return len(out)
def git(*a): return subprocess.run(['git',*a],cwd=HERE).returncode
def publish():
    if not (HERE/'.git').exists(): return
    git('add','data.json','faults.json')
    if git('diff','--cached','--quiet'): git('commit','-m','update data')
    if git('push'): raise RuntimeError('git push failed')
done=None
print('المراقبة شغالة. اقفل النافذة للإيقاف.')
while True:
    try:
        m=XLSX.stat().st_mtime
        if m!=done:
            time.sleep(3)
            print('تم تحديث',convert(),'جهاز')
            publish()
            done=m
    except Exception as e:
        print('هحاول تاني:',e)
    time.sleep(10)
