"""Rahkaran XLSX trace report. Python >=3.9; pip install openpyxl XlsxWriter"""
import argparse, os, re, tempfile
from pathlib import Path
from decimal import Decimal, InvalidOperation
from collections import defaultdict, Counter
from datetime import datetime
import openpyxl
import xlsxwriter

H='سطح|کد کالا|عنوان کالا|بچ|سند انبار|مقدار مصرف/تولید|سفارش تولید|تاریخ سفارش تولید|نوع بچ|سند عملکرد|ویژگی‌های بچ'.split('|')
COLORS=['FFD966','DDEBF7','E2EFDA','FCE4D6','FFFFFF']
PVC={'101121','10143','10144'}
FLAGS={'10909':'قلم کنترل استریل؛ بررسی سند و واحد','10449':'جوهر کارتریج؛ بررسی مقدار و واحد','10905':'گاز استریل؛ بررسی سند'}
def norm(v):return re.sub(r'[\s\u200c]+','',str(v)).replace('ي','ی').replace('ك','ک')
def text(v):return '' if v is None else v.strftime('%Y/%m/%d') if isinstance(v,datetime) else str(v).strip()
def load(args):
    w=openpyxl.load_workbook(args.input,read_only=True,data_only=True); candidates=[]
    for s in ([w[args.sheet]] if args.sheet else w):
        for n,row in enumerate(s.iter_rows(max_row=30,values_only=True),1):
            h=list(map(norm,row));req=list(map(norm,H));
            if all(i in h for i in req[:6]):
                candidates.append((s,n,[h.index(i) if i in h else None for i in req]));break
    if not candidates:raise ValueError('برگه با شش عنوان اصلی پیدا نشد: '+', '.join(H[:6]))
    if len(candidates)>1:raise ValueError('برگه را با --sheet انتخاب کنید: '+', '.join(s.title for s,_,_ in candidates))
    s,n,idx=candidates[0];groups={};stack=[];root=None;where=None
    hdr=list(map(norm,next(s.iter_rows(min_row=n,max_row=n,values_only=True)))); parent_idx=[hdr.index(norm(h)) for h in ('کد والد','بچ والد')] if all(norm(h) in hdr for h in ('کد والد','بچ والد')) else []
    for rn,row in enumerate(s.iter_rows(min_row=n+1,values_only=True),n+1):
        if not any(x not in ('',None) for x in row):continue
        r=tuple(text(row[i]) if i is not None and i<len(row) else '' for i in idx)
        try:l=int(r[0]);q=Decimal(r[5].replace('/','.').replace('٫','.').replace('٬',''));assert q.is_finite()
        except (ValueError,InvalidOperation,AssertionError):raise ValueError(f'{s.title}!{rn}: سطح یا مقدار نامعتبر {r[0:6]}')
        if not r[1] or l<0 or l>len(stack):raise ValueError(f'{s.title}!{rn}: کد یا توالی سطح نامعتبر')
        if l==0:
            if not r[3]:raise ValueError(f'{rn}: بچ محصول خالی است')
            root=r[1],r[3];where=groups.setdefault(root,({},Counter())) if not args.batch or r[3] in args.batch else None
        stack[l:]=[(r[1],r[3])];
        if where is None:continue
        records,paths=where
        if r not in records:records[r]=[rn,q,0]
        records[r][2]+=1
        parents=tuple(stack[:-1]) if not parent_idx else ((tuple(text(row[i]) for i in parent_idx),) if l else ())
        paths[(parents,records[r][0])]+=1
    w.close()
    missing=set(args.batch or [])-{b for c,b in groups}
    if missing or not groups:raise ValueError('بچ یافت نشد: '+', '.join(missing))
    return groups,s.title

def build(args,dest):
    groups,src=load(args); book=xlsxwriter.Workbook(dest,{'constant_memory':True,'strings_to_formulas':False,'strings_to_urls':False});formats={};used=set();pvc=set(args.pvc_code or PVC)
    def fmt(bg,kind=''):
        k=bg,kind
        if k not in formats:formats[k]=book.add_format({'font_name':'B Nazanin','font_size':12,'bg_color':'#'+bg,'font_color':'#FFFFFF' if kind=='header' else '#C00000' if kind=='alert' else '#162F46','bold':kind in ('header','alert'),'align':'right','valign':'vcenter','text_wrap':True,'num_format':'#,##0.######' if kind=='qty' else 'General'})
        return formats[k]
    def sheet(name,caption,headers,widths):
        base=re.sub(r"[\[\]:*?/\\]",'-',name).strip("'")[:31];nm=base;i=1
        while nm.lower() in used:i+=1;nm=base[:27]+'-'+str(i)
        used.add(nm.lower());s=book.add_worksheet(nm);s.right_to_left();s.hide_gridlines(2);s.freeze_panes(2,2);s.set_landscape();s.fit_to_pages(1,0);s.repeat_rows(0,1);s.set_tab_color('#1F4E78');s.merge_range(0,0,0,len(headers)-1,caption,fmt('1F4E78','header'));s.set_row(0,32);s.write_row(1,0,headers,fmt('1F4E78','header'));s.set_row(1,32)
        for i,wd in enumerate(widths):s.set_column(i,i,wd)
        return [s,2,len(headers)]
    def put(tab,vals,bg='FFFFFF',alert=-1):
        s,i,_=tab
        if i>=1048576:raise ValueError('حد ردیف اکسل؛ با --batch زیرمجموعه انتخاب کنید')
        height=24
        for j,v in enumerate(vals):
            if len(str(v))>32767:raise ValueError('حد متن سلول اکسل؛ گزارش تفکیکی لازم است')
            if isinstance(v,str):height=max(height,min(120,20*((len(v)//55)+1)))
            s.write(i,j,float(v) if isinstance(v,Decimal) else v,fmt(bg,'alert' if j==alert and v else 'qty' if isinstance(v,Decimal) else ''))
        s.set_row(i,height);tab[1]+=1
    def end(tab):s,i,n=tab;s.autofilter(1,0,max(i-1,1),n-1)
    summary=sheet('خلاصه','ردیابی تولید | هر سطر یک محصول و بچ نهایی', ['کد محصول','بچ نهایی','محصول','مقدار تولید','سند تولید','سفارش / تاریخ','اسناد بسته‌بندی','سفارش / تاریخ بسته‌بندی','اسناد مونتاژ','سفارش / تاریخ مونتاژ','جمع گاز EO','جفت PVC','جمع PVC','ردیف ورودی','ردیف متمایز','برگه جزئیات'],[16,21,34,17,18,30,25,35,28,35,17,14,22,16,17,28]);
    ph=['کد محصول','بچ نهایی','کد ماده','عنوان ماده','بهر ماده','مقدار ادغام‌شده','تعداد اسناد','اسناد','ویژگی‌های بچ'];pt=sheet('مواد PVC ادغام‌شده','مواد PVC | ردیابی معکوس با فیلتر کد ماده و بهر',ph,[16,22,16,42,18,22,14,55,70]); diff=sheet('مقایسه PVC','مقایسه بچ‌های یک محصول | خانه خالی = ثبت نشده', ['کد محصول','کد ماده','بهر ماده']+[f'{c} | {b}' for c,b in groups],[16,16,18]+[24]*len(groups));matrix=defaultdict(dict)
    ah=['کد محصول','بچ نهایی','ردیف نخست منبع']+H+['تعداد وقوع'];audit=sheet('ممیزی','ردیف‌های متمایز | مقدار و تاریخ به صورت متن منبع',ah,[16,22,18,10,16,44,24,20,24,20,20,18,20,75,15]);path=sheet('مسیرها','مسیرهای واقعی قبل از ادغام | پیوند به ممیزی با ردیف نخست منبع',['کد محصول','بچ نهایی','مسیر والد (کد : بهر)','کد کالا','بهر','ردیف نخست در ممیزی منبع','تعداد وقوع در مسیر'],[16,21,100,18,22,28,22]);guide=sheet('راهنما','شناسنامه و راهنمای کنترل گزارش',['موضوع','توضیح'],[29,110]);
    for key,val in [('فایل / برگه',Path(args.input).name+' / '+src),('منطق مقدار','در هر محصول و بچ نهایی، فقط ردیف‌های متمایز بر اساس تمام ستون‌های استاندارد جمع می‌شوند. این جمع نمایشی است، نه تخصیص واقعی مصرف.'),('ریسک تشابه','دو تراکنش واقعاً مستقل با تمام فیلدهای یکسان قابل تشخیص نیستند؛ تعداد وقوع و ردیف نخست برای بازبینی حفظ شده است.'),('ترتیب','درخت ادغامی به ترتیب اولین مشاهده است و برای اقلام چندوالدی مسیر کامل نیست. والدهای واقعی را در مسیرها بررسی کنید.'),('فایل تمیز','در داده تمیز، اگر ستون‌های کد و بچ والد موجود باشند فقط والد مستقیم ثبت‌شده نمایش داده می‌شود. تعداد تکرار ضریب مقدار نیست. برای مسیر کامل از خروجی خام استفاده کنید.'),('قواعد نمونه','PVC بر اساس کد: '+', '.join(sorted(pvc))+'؛ گاز: 10905؛ اقلام کنترلی: 10909 و 10449؛ بسته‌بندی و مونتاژ بر اساس عنوان.'),('تم','قلم B Nazanin؛ سرستون #1F4E78؛ سطح صفر تا چهار: '+', '.join('#'+c for c in COLORS)+'؛ سطوح بالاتر سفید؛ پرچم #C00000 نشانه بررسی است نه رد کیفی.'),('حدود','عدد / فقط در ستون مقدار ممیز است. شناسه و تاریخ متنی‌اند. خانه خالی یعنی داده ثبت نشده است.')]:put(guide,[key,val]);
    def join(vals):return '، '.join(dict.fromkeys(v for v in vals if v))
    for pos,((code,batch),(records,paths)) in enumerate(groups.items()):
        tree=sheet('درخت '+batch,'نمای ادغام‌شده | '+code+' / '+batch,H+['ردیف متمایز','کل وقوع','نکته / پرچم'],[10,16,45,23,54,23,24,23,19,24,78,16,16,39]);by=defaultdict(list);lookup={};rootrows=[];packs=[];mont=[];gas=[];np=0;pv=Decimal(0)
        for r,(rn,q,count) in records.items():
            by[(r[1],r[3])].append(r);lookup[rn]=r;put(audit,[code,batch,rn,*r,count]);
            if int(r[0])==0:rootrows.append(r)
            if 'بستهبندی' in norm(r[2]):packs.append(r)
            if 'مونتاژ' in norm(r[2]):mont.append(r)
            if r[1]=='10905':gas.append(r)
        for (parents,rn),count in paths.items():
            r=lookup[rn];put(path,[code,batch,' ← '.join(c+' : '+b for c,b in parents),r[1],r[3],rn,count]);
        for (item,lot),rr in by.items():
            first=rr[0];l=int(first[0]);vals=[join(r[j] for r in rr) for j in range(11)];q=sum(records[r][1] for r in rr);vals[2]='    '*min(l,12)+vals[2];vals[5]=q;flag=FLAGS.get(item,'');put(tree,vals+[len(rr),sum(records[r][2] for r in rr),flag],COLORS[min(l,4)],13)
            if item in pvc:
                pv+=q;np+=1;put(pt,[code,batch,item,first[2],lot,q,len({r[4] for r in rr if r[4]}),vals[4],vals[10]]);matrix[code,item,lot][pos]=q
        def docs(rr):return join(r[4] for r in rr)
        def orders(rr):return join(' / '.join(v for v in (r[6],r[7]) if v) for r in rr)
        put(summary,[code,batch,rootrows[0][2],sum(records[r][1] for r in rootrows),docs(rootrows),orders(rootrows),docs(packs),orders(packs),docs(mont),orders(mont),sum((records[r][1] for r in gas),Decimal(0)) if gas else None,np,pv if np else None,sum(v[2] for v in records.values()),len(records),tree[0].name],COLORS[1 if pos%2==0 else 2]);end(tree)
    for k,v in matrix.items():put(diff,[*k,*[v.get(i) for i in range(len(groups))]])
    for tab in [summary,pt,diff,audit,path,guide]:end(tab)
    book.close()

if __name__=='__main__':
    p=argparse.ArgumentParser(description='Generate a Persian Rahkaran batch trace workbook');p.add_argument('input');p.add_argument('-o','--output',required=True);p.add_argument('--sheet');p.add_argument('--batch',action='append',help='Exact final batch; repeat to select several');p.add_argument('--pvc-code',action='append',help='Override PVC item codes; repeat for each');a=p.parse_args();out=Path(a.output)
    if out.exists():p.error('خروجی موجود است؛ نام تازه انتخاب کنید')
    with tempfile.TemporaryDirectory(dir=out.parent) as d:
        tmp=Path(d)/'report.xlsx';build(a,tmp);os.replace(tmp,out)
    print(out)
