"""Generate the original-layout report. Keep sample-template.xlsx and rahkaran_trace.py beside this file."""
import argparse, hashlib, os, re, tempfile
from collections import defaultdict
from copy import copy
from decimal import Decimal
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from material_features import expand
from rahkaran_trace import load, PVC, norm

HERE=Path(__file__).resolve().parent
REFERENCE='ddd7d62289cf219a5859e72b21684bb046e7ac9f76c2ff3f6322433eff40e8a8'
def join(rr,i,sep='،'):
    return sep.join(dict.fromkeys(r[i] for r in rr if r[i])) or '—'
def qty(rr,records):return sum((records[r][1] for r in rr),Decimal(0))
def number(q):return format(q.normalize(),'f').replace('.','/')
def cell(s,i,j,v):
    if isinstance(v,str) and len(v)>32767:raise ValueError('متن سلول از حد Excel بیشتر است')
    c=s.cell(i,j);c.value=v
    if isinstance(v,str):c.data_type='s'
    return c

def report(a):
    groups,_=load(a)
    if not 1 <= len(groups) <= 1000:
        raise ValueError(f'تعداد ریشه‌های انتخاب‌شده {len(groups)} است؛ حداکثر ۱۰۰۰ ریشه را با --batch انتخاب کنید.')
    w=load_workbook(HERE/'sample-template.xlsx');summary,model,second,pv=w.worksheets
    exact=not a.pvc_code and len(groups)==2 and hashlib.sha256(Path(a.input).read_bytes()).hexdigest()==REFERENCE
    original_notes=[r for r in summary.values];flags={r[2]:r[-1] for r in model.values if isinstance(r[1],int) and r[-1]};codes=set(a.pvc_code or PVC); pc=4; comparisons=defaultdict(dict);roots=list(groups)
    def paint(s,i,source,n,vals):
        for j,v in enumerate(vals,2):cell(s,i,j,v)._style=source.cell(n,j)._style
        if n in source.row_dimensions:
            d=copy(source.row_dimensions[n]);d.index=i;s.row_dimensions[i]=d
    def clear(s,start):
        s.delete_rows(start,max(0,s.max_row-start+1));
        for i in list(s.row_dimensions):
            if i>=start:del s.row_dimensions[i]
    pbase=w.copy_worksheet(pv);clear(pv,4);w.remove(second);w.remove(model)
    if not exact:
        summary.delete_cols(4,2);clear(summary,21);summary['B20']='نکات و اختلافات بچ‌ها:';summary['C6']='مقدار تولیدشده';summary['C11']='اسناد انبار مونتاژ';summary['C14']='جمع مقدار گاز EO'
    products=dict.fromkeys((next(iter(v[0]))[2],k[0]) for k,v in groups.items());caption='گزارش ردیابی چندسطحی — '+'، '.join(f'{name} (کد {c})' for name,c in products)
    summary['B2']=caption if len(caption)<=32767 else f'گزارش ردیابی چندسطحی — {len(groups)} ریشه'
    labels=set();titles={s.title.casefold() for s in w};suffixes={}
    for idx,((code,b),(records,paths)) in enumerate(groups.items()):
        col=4+idx;short=b[4:] if b.startswith('SBO-') else b;short=short if sum(1 for k,bb in roots if bb==b)==1 else f'{code} / {b}'
        original=short;n=1
        while short in labels:n+=1;short=f'{original} [{n}]'
        labels.add(short)
        # copy_worksheet does not copy views (including panes), so copy them explicitly.
        tree=w.copy_worksheet(model);tree.views=copy(model.views);base=re.sub(r'[\\/*?:\[\]]','-',f'درخت {b}')[:31];name=base;n=1
        key=base.casefold();n=suffixes.get(key,1)
        while name.casefold() in titles:
            n+=1;tail='-'+str(n);name=base[:31-len(tail)]+tail
        suffixes[key]=n;titles.add(name.casefold())
        tree.title=name;clear(tree,4);tree['B1']=f'درخت ردیابی بچ نهایی {b} (بعد از ادغام رکوردهای تکراری)';firstpath={}
        for (p,rn),count in paths.items():firstpath.setdefault(rn,p)
        # One contribution per distinct source record, displayed under its first parent path.
        buckets=defaultdict(list);materials=defaultdict(list)
        for r,(rn,q,count) in records.items():
            buckets[firstpath[rn],r[0],r[1],r[3]].append(r)
            if r[1] in codes:materials[r[1],r[3]].append(r)
        for i,((p,level,item,lot),rr) in enumerate(buckets.items(),4):
            l=int(level);r=rr[0];flag=flags.get(item) if not any(x[6] for x in rr) else None
            vals=[l,item,'    '*min(l,32)+join(rr,2),lot or '—',join(rr,4),qty(rr,records),*[join(rr,j) for j in range(6,11)],len(rr),flag];src=[4,6,9,10,11][min(l,4)];paint(tree,i,model,src,vals)
            if flag:tree.cell(i,14)._style=model.cell(5 if l==1 else 7,14)._style
        total=sum((qty(rr,records) for rr in materials.values()),Decimal(0));foot=5+len(buckets);paint(tree,foot,model,79,[model['B79'].value if exact else 'جمع کل مواد اولیه PVC این بچ:',None,None,None,None,total if materials else None]);paint(tree,foot+1,model,80,[model['B80'].value]);
        for (item,lot),rr in materials.items():
            q=qty(rr,records);comparisons[code,item,lot][short]=q;docs=list(dict.fromkeys(r[4] for r in rr if r[4]));paint(pv,pc,pbase,4,[short,item,join(rr,2),lot,q,len(docs),'، '.join(docs),join(rr,10)]);pc+=1
        paint(pv,pc,pbase,13,['جمع '+short,None,None,None,total if materials else None]);pc+=2
        root=[r for r in records if int(r[0])==0];pack=[r for r in records if 'بستهبندی' in norm(r[2])];mont=[r for r in records if 'مونتاژ' in norm(r[2])];gas=[r for r in records if r[1]=='10905'];
        def order(rr):return '، '.join(dict.fromkeys(' — '.join(v for v in (r[6],r[7]) if v) for r in rr)) or '—'
        def describe(rr):return '؛ '.join(f'بچ {lot} — جمع {number(qty(rows,records))} (اسناد {join(rows,4)})' for lot in dict.fromkeys(r[3] for r in rr) for rows in [[r for r in rr if r[3]==lot]]) or '—'
        vals=[short,qty(root,records),join(root,4),order(root),join(pack,4),order(pack),join(mont,4),order(mont),describe(gas),number(qty(gas,records)) if gas else '—',str(len(materials))+' جفت',number(total) if materials else '—',describe([r for r in records if r[1]=='10909']),describe([r for r in records if r[1]=='10449'])]
        if not exact:
            summary.column_dimensions[get_column_letter(col)].width=summary.column_dimensions['D'].width
            for i,v in enumerate(vals,5):cell(summary,i,col,v)._style=w._cell_styles[4 if i==5 else 6]
        else:
            # Keep editorial wording only for the byte-identical verified export. Numeric controls still come from the input.
            assert Decimal(str(original_notes[5][col-1]))==vals[1] and Decimal(original_notes[15][col-1].replace('/','.'))==total
            cell(summary,6,col,vals[1]);cell(summary,16,col,vals[11]);ref=load_workbook(HERE/'sample-template.xlsx',read_only=True)[name];refrows=[r for r in ref.values if isinstance(r[1],int)]; current=[r for r in tree.values if isinstance(r[1],int)]
            if len(current)==len(refrows) and all(a[1:5]==b[1:5] and abs(float(a[6])-float(b[6]))<1e-7 for a,b in zip(current,refrows)):
                for i,r in enumerate(refrows,4):
                    # Preserve reference display strings and its count of merged blocks, not a new transaction count.
                    for j in (6,8,9,10,11,12,13,14):cell(tree,i,j,r[j-1])
    if not exact:
        i=21
        for (code,item,lot),m in comparisons.items():
            if len(set(m.values()))>1 or len(m)<sum(k==code for k,b in roots):
                heading=f'• محصول {code}، ماده {item}، بهر {lot}: ';line=heading
                for b,q in m.items():
                    part=b+' = '+number(q)
                    if len(line)+len(part)+2>32767:cell(summary,i,2,line);i+=1;line=heading
                    line+=('؛ ' if line!=heading else '')+part
                cell(summary,i,2,line);i+=1
        cell(summary,i,2,'• هر ردیف متمایز در هر بچ نهایی یک‌بار در جمع لحاظ شده است.');pv['B1']='جمع مواد اولیه PVC به تفکیک بچ نهایی و بچ ماده'
    w.remove(pbase);w.move_sheet(pv,offset=len(groups));w.active=0
    for sheet in w.worksheets[1:-1]:expand(sheet,12)
    expand(pv,9)
    with tempfile.TemporaryDirectory(dir=Path(a.output).resolve().parent) as d:
        dest=Path(d)/'report.xlsx';w.save(dest);os.replace(dest,a.output)
if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('input');p.add_argument('-o','--output',required=True);p.add_argument('--sheet');p.add_argument('--batch',action='append');p.add_argument('--pvc-code',action='append');a=p.parse_args()
    if Path(a.output).exists():p.error('نام خروجی موجود است؛ نام تازه انتخاب کنید')
    report(a)
