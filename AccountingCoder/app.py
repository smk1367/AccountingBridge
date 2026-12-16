import os, re, json, zipfile, posixpath, unicodedata, difflib, tempfile
from pathlib import Path
from collections import defaultdict, Counter
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

M='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P='http://schemas.openxmlformats.org/package/2006/relationships'
def tag(t): return '{'+M+'}'+t
TRANS=str.maketrans('يكىلۀة۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩','یکیلهه01234567890123456789')
def norm(s):
    s=unicodedata.normalize('NFKC',str(s or '')).translate(TRANS).casefold()
    s=re.sub(r'[\u200c\u200d\u200e\u200f\ufeff]', ' ', s)
    s=re.sub(r'[\u064b-\u065f\u0640]', '',s)
    return ' '.join(s.split())
def code(s): return str(s or '').strip().translate(str.maketrans('۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩','01234567890123456789'))
def tech(s): return norm(s).upper()
def key(kind,name,t=''): return json.dumps([kind,norm(name),tech(t) if kind=='p' else ''],ensure_ascii=False)
def read_book(path):
    with zipfile.ZipFile(path) as z:
        wb=ET.fromstring(z.read('xl/workbook.xml')); sheets=wb.find(tag('sheets'))
        rid=sheets[0].get('{'+R+'}id'); rel=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        target=next(e.get('Target') for e in rel if e.get('Id')==rid)
        loc=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl',target))
        ss=[]
        if 'xl/sharedStrings.xml' in z.namelist():
            ss=[''.join(t.text or '' for t in s.iter(tag('t'))) for s in ET.fromstring(z.read('xl/sharedStrings.xml'))]
        styles=[]; formats={}
        if 'xl/styles.xml' in z.namelist():
            st=ET.fromstring(z.read('xl/styles.xml')); styles=list(st.find(tag('cellXfs')) or [])
            formats={x.get('numFmtId'):x.get('formatCode') for x in st.find(tag('numFmts')) or []}
        rows={}
        for row in ET.fromstring(z.read(loc)).iter(tag('row')):
            vals={}
            for c in row.findall(tag('c')):
                col=re.match(r'[A-Z]+',c.get('r','')); v=c.find(tag('v')); typ=c.get('t'); val=v.text or '' if v is not None else ''
                if typ=='s' and val: val=ss[int(val)]
                elif typ=='inlineStr': val=''.join(t.text or '' for t in c.iter(tag('t')))
                elif typ=='e': val=''
                elif typ in (None,'n') and val:
                    si=int(c.get('s','0')); fmt=formats.get(styles[si].get('numFmtId')) if si<len(styles) else None
                    if fmt and re.fullmatch('0+',fmt) and re.fullmatch(r'\d+',val): val=val.zfill(len(fmt))
                if col: vals[col.group()]=val
            rows[int(row.get('r'))]=vals
        return loc,rows

def require(rows, cols, label):
    head=rows.get(1,{})
    for c, allowed in cols.items():
        if norm(head.get(c,'')) not in [norm(x) for x in allowed]: raise ValueError(f'{label}: عنوان ستون {c} مطابق قالب نیست: {head.get(c, "")}')
def load_master(path,kind):
    _,rows=read_book(path)
    require(rows,{'A':['نام مرکز','نام مشتری'] if kind=='c' else ['نام کالا'],'B':['کد مرکز','کد مشتری'] if kind=='c' else ['کد کالا']},'فایل مرجع')
    byname=defaultdict(set); bycode=defaultdict(set); bytech=defaultdict(list)
    for i,r in sorted(rows.items()):
        if i==1: continue
        n=r.get('A','').strip(); c=code(r.get('B',''))
        if not n and not c: continue
        if not n or not c: raise ValueError(f'فایل مرجع: نام یا کد در ردیف {i} ناقص است.')
        byname[norm(n)].add(c); bycode[c].add(n)
        if kind=='p':
            # Match complete catalog tokens anywhere in the reference name.
            for token in re.findall(r'[A-Z0-9]+(?:[._/\-][A-Z0-9]+)*', tech(n)):
                if any(ch.isdigit() for ch in token) and c not in bytech[token]: bytech[token].append(c)
    return byname,bycode,bytech

def customer_name(s):
    s=norm(s)
    # Strip only conventional leading titles, never substantive company words.
    s=re.sub(r'^(?:(?:شرکت|محترم|مجترم|جناب|سرکار|آقای|خانم|خانوم)\s+)+', '', s)
    return s.strip()

def customer_compact(s):
    return re.sub(r'\s+', '', customer_name(s))

def resolve(kind,n,t,master,aliases):
    names,codes,technical=master; k=key(kind,n,t)
    a=aliases.get(k)
    if isinstance(a,dict) and a.get('code') in codes and sorted(norm(x) for x in codes[a['code']])==a.get('names'):
        return a['code'], 'تایید قبلی', []
    exact=names.get(norm(n),set()); ident=technical.get(tech(t),set()) if kind=='p' and t else set()
    if kind=='p':
        if len(ident)==1: return ident[0], 'شناسه فنی در نام مرجع', []
        if ident: return ident[0], 'شناسه فنی مشترک؛ اولین کد در لیست مرجع', []
        if not tech(t): return '', 'شناسه فنی خالی', sorted(exact)
        return '', 'شناسه فنی یافت نشد', sorted(exact)
    candidates=exact|ident
    if len(candidates)==1 and (exact or ident): return next(iter(candidates)), 'تطبیق نام' if exact else 'شناسه فنی', []
    if candidates: return '', 'چند کد احتمالی', sorted(candidates)
    # Customer-only fallback; never choose arbitrarily between different codes.
    if kind=='c':
        cleaned=customer_name(n)
        if cleaned:
            similar={c for name,ids in names.items() if customer_name(name)==cleaned for c in ids}
            if len(similar)==1: return next(iter(similar)), 'تطبیق نام بدون عنوان', []
            if similar: return '', 'چند کد پس از حذف عنوان', sorted(similar)
            compact=customer_compact(n)
            similar={c for name,ids in names.items() if customer_compact(name)==compact for c in ids}
            if len(similar)==1: return next(iter(similar)), 'تطبیق نام بدون عنوان و فاصله', []
            if similar: return '', 'چند کد پس از حذف عنوان و فاصله', sorted(similar)
    close=difflib.get_close_matches(norm(n),names.keys(),n=3,cutoff=.64) if n else []
    return '', 'بدون تطبیق قطعی', sorted({c for v in close for c in names[v]})[:8]

def xlsx_report(path, rows):
    # Minimal standards-compliant spreadsheet, every value stored as text to preserve codes.
    data=[]
    for i,row in enumerate(rows,1):
        cells=''.join(f'<c r="{chr(65+j)}{i}" t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>' for j,v in enumerate(row))
        data.append(f'<row r="{i}">{cells}</row>')
    sheet=f'<worksheet xmlns="{M}"><sheetViews><sheetView rightToLeft="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="1" width="65" customWidth="1"/><col min="2" max="3" width="20" customWidth="1"/><col min="4" max="4" width="26" customWidth="1"/><col min="5" max="5" width="90" customWidth="1"/><col min="6" max="6" width="18" customWidth="1" style="1"/></cols><sheetData>{"".join(data)}</sheetData><autoFilter ref="A1:F{len(rows)}"/></worksheet>'
    # Format correction column as text, including blank cells for manual entry.
    sheet=sheet.replace(' t="inlineStr"><is><t xml:space="preserve"></t></is></c>',' s="1" t="inlineStr"><is><t xml:space="preserve"></t></is></c>')
    ct='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'
    rel0=f'<Relationships xmlns="{P}"><Relationship Id="rId1" Type="{R}/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    rel1=f'<Relationships xmlns="{P}"><Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{R}/styles" Target="styles.xml"/></Relationships>'
    wb=f'<workbook xmlns="{M}" xmlns:r="{R}"><bookViews><workbookView/></bookViews><sheets><sheet name="اصلاح کد" sheetId="1" r:id="rId1"/></sheets></workbook>'
    st=f'<styleSheet xmlns="{M}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    with zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED) as z:
        for name,value in {'[Content_Types].xml':ct,'_rels/.rels':rel0,'xl/workbook.xml':wb,'xl/_rels/workbook.xml.rels':rel1,'xl/styles.xml':st,'xl/worksheets/sheet1.xml':sheet}.items(): z.writestr(name,value)

def rewrite(src,dst,loc,replacements):
    if Path(src).resolve()==Path(dst).resolve(): raise ValueError('فایل خروجی نباید همان فایل اصلی باشد.')
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst,'w') as zo:
        for info in zi.infolist():
            b=zi.read(info.filename)
            if info.filename==loc:
                xml=b.decode('utf-8'); seen=set()
                def replace(m):
                    attrs=m.group(1); match=re.search(r'\br="([ABCD]\d+)"',attrs)
                    if not match or match[1] not in replacements: return m.group(0)
                    ref=match[1]; seen.add(ref); attrs=re.sub(r'\s+t="[^"]*"','',attrs).rstrip('/')
                    if replacements[ref]=='': return f'<c{attrs}/>'
                    return f'<c{attrs} t="inlineStr"><is><t xml:space="preserve">{escape(replacements[ref])}</t></is></c>'
                xml=re.sub(r'<c\b([^>]*?)(?:/>|>.*?</c>)',replace,xml,flags=re.S)
                if seen!=set(replacements): raise ValueError('برخی سلول‌ها در قالب فایل پیدا نشدند. خروجی معتبر نیست.')
                b=xml.encode('utf-8')
            zo.writestr(info,b)

def process(sales,customer,product,out,aliases,corrections=()):
    loc,rows=read_book(sales)
    require(rows,{'A':['شماره فاکتور'],'C':['نام طرف حساب'],'D':['نام کالا'],'J':['مشخصات فنی 1']},'فروش')
    masters={'c':load_master(customer,'c'),'p':load_master(product,'p')}
    groups={}; refs={}; newaliases=dict(aliases); errors=[]
    for i,r in rows.items():
        if i==1: continue
        if not r.get('A','').strip():
            if r.get('C','').strip() or r.get('D','').strip(): raise ValueError(f'ردیف {i}: شماره فاکتور خالی است ولی مشتری یا کالا دارد.')
            continue
        for k,col in [('c','C'),('p','D')]:
            n=r.get(col,''); t=r.get('J','') if k=='p' else ''; q=key(k,n,t)
            if not n.strip(): raise ValueError(f'نام خالی در سطر {i} ستون {col}')
            groups.setdefault(q,(k,n,t)); refs.setdefault(q,[]).append(f'{col}{i}')
    if not groups: raise ValueError('فایل فروش فاقد ردیف فاکتور است.')
    for kind,path in corrections:
        if not path: continue
        _,rs=read_book(path); require(rs,{'A':['نام در فایل فروش'],'B':['شناسه فنی'],'F':['کد صحیح حسابداری']},'فایل اصلاحی')
        accepted={}
        for i,r in rs.items():
            if i==1 or not code(r.get('F','')): continue
            q=key(kind,r.get('A',''),r.get('B','')); c=code(r.get('F','')); codes=masters[kind][1]
            if q not in groups: errors.append(f'ردیف {i}: نام/شناسه اصلاحی در فروش فعلی نیست.'); continue
            if c not in codes: errors.append(f'ردیف {i}: کد {c} در مرجع حسابداری نیست. ابتدا مرجع را به‌روز کنید.'); continue
            if q in accepted and accepted[q]!=c: errors.append(f'ردیف {i}: دو کد متفاوت برای یک مورد.'); continue
            accepted[q]=c; newaliases[q]={'code':c,'names':sorted(norm(x) for x in codes[c])}
    if errors: raise ValueError('\n'.join(errors[:12]))
    reports={'c':[],'p':[]}; matched={'c':[],'p':[]}; replacements={}; count=Counter(); sources=Counter()
    for q,(k,n,t) in groups.items():
        c,reason,cands=resolve(k,n,t,masters[k],newaliases)
        if c:
            for cell in refs[q]: replacements[cell]=c
            count[k]+=len(refs[q]); sources[reason]+=len(refs[q])
            matched[k].append([n,t,len(refs[q]),reason,' / '.join(sorted(masters[k][1][c])),c])
        else:
            labels=' | '.join(c+' : '+ ' / '.join(sorted(masters[k][1][c])) for c in cands)
            reports[k].append([n,t,len(refs[q]),reason,labels,''])
    out=Path(out); out.mkdir(parents=True,exist_ok=True)
    # Separate run directories prevent old final output from being mistaken for current output.
    from datetime import datetime
    run=Path(tempfile.mkdtemp(prefix=datetime.now().strftime('%Y%m%d-%H%M%S-'),dir=out))
    headers=['نام در فایل فروش','شناسه فنی','تعداد ردیف','وضعیت','کد و نام پیشنهادی','کد صحیح حسابداری']
    for k,name in [('c','مشتریان نیازمند اصلاح.xlsx'),('p','کالاهای نیازمند اصلاح.xlsx')]:
        xlsx_report(run/name,[headers]+reports[k])
    matched_headers=['نام در فایل فروش','شناسه فنی','تعداد ردیف','روش تطبیق','نام در مرجع حسابداری','کد حسابداری']
    for k,name in [('c','مشتریان تطبیق یافته.xlsx'),('p','کالاهای تطبیق یافته.xlsx')]:
        xlsx_report(run/name,[matched_headers]+matched[k])
    final=not (reports['c'] or reports['p']); dest=run/('فروش - نهایی.xlsx' if final else 'فروش - ناقص - غیرقابل ارسال.xlsx')
    # Both final and incomplete exports: one header per contiguous invoice.
    previous=None; seen=set(); header=None
    for i,r in sorted(rows.items()):
        if i==1: continue
        number=code(r.get('A',''))
        if not number:
            previous=None
            continue
        customer_id=('code',replacements[f'C{i}']) if f'C{i}' in replacements else ('name',norm(r.get('C','')))
        current=(r.get('B','').strip(),customer_id)
        if number==previous:
            if current!=header:
                raise ValueError(f'فاکتور {number} در ردیف {i}: تاریخ یا کد مشتری با ردیف اول فاکتور متفاوت است.')
            for col in ('A','B','C'):
                if col in r: replacements[f'{col}{i}']=''
        else:
            if number in seen:
                raise ValueError(f'ردیف‌های فاکتور {number} پشت سر هم نیستند. ابتدا فایل اصلی فروش را مرتب کنید.')
            seen.add(number); previous=number; header=current
    rewrite(sales,dest,loc,replacements)
    _,after=read_book(dest)
    for i,r in rows.items():
        for col,val in r.items():
            if after[i].get(col,'')!=replacements.get(f'{col}{i}',val): raise ValueError(f'کنترل خروجی ناموفق: {col}{i}')
    if final:
        try:
            accounting_import(run/'ارسال به حسابداری.xlsx',after)
        except (ValueError, ET.ParseError) as e:
            (run/'هشدار ارسال به حسابداری.txt').write_text(str(e),encoding='utf-8-sig')
    invoice_numbers=[code(r.get('A','')) for i,r in rows.items() if i!=1 and r.get('A','').strip()]
    return run,final,count,reports,newaliases,sources,len(invoice_numbers),len(set(invoice_numbers))

def accounting_import(path, rows):
    """Export the user's 28-column tagged Excel layout, with no extra dependencies."""
    from decimal import Decimal, InvalidOperation
    data=[['<ACC>','<Faktors>']+['']*26, ['']*28]
    items=[]; current=None; seen=set()
    def number(value, label, i):
        value=code(value)
        if not re.fullmatch(r'-?\d+(?:\.\d+)?',value):
            raise ValueError(f'ردیف {i}: مقدار {label} معتبر نیست: {value}')
        return value
    for i,r in sorted(rows.items()):
        if i==1: continue
        inv=code(r.get('A',''))
        if inv:
            if inv in seen: raise ValueError(f'فاکتور تکراری: {inv}')
            seen.add(inv)
            date=code(r.get('B','')).replace('.','/').replace('-','/')
            m=re.fullmatch(r'(\d{4})/(\d{1,2})/(\d{1,2})',date)
            if not m or not 1<=int(m[2])<=12 or not 1<=int(m[3])<=31:
                raise ValueError(f'ردیف {i}: تاریخ فاکتور معتبر نیست: {date}')
            date=f'{m[1]}/{int(m[2]):02d}/{int(m[3]):02d}'
            cust=code(r.get('C',''))
            if not cust: raise ValueError(f'ردیف {i}: کد مشتری خالی است.')
            current=(inv,date,cust); items.append((current,[]))
        elif not r.get('D','').strip():
            continue
        if current is None: raise ValueError(f'ردیف {i}: کالا بدون فاکتور است.')
        item=code(r.get('D',''))
        if not item: raise ValueError(f'ردیف {i}: کد کالا خالی است.')
        qty=number(r.get('E',''),'تعداد',i); price=number(r.get('F',''),'فی',i)
        gross=number(r.get('G',''),'جمع هر سطر',i)
        discount=number(r.get('H','') or '0','تخفیف',i)
        net=number(r.get('I',''),'جمع با تخفیف',i)
        if Decimal(discount)!=0:
            raise ValueError(f'ردیف {i}، فاکتور {current[0]}: قالب ارسالی برای تخفیف مشخص نشده است؛ فایل مخصوص ارسال ساخته نشد.')
        # Preserve the final source amount for differences of at most one rial
        # caused by rounding the unit price. Never silently accept larger differences.
        if abs(Decimal(gross)-Decimal(net))>1 or (Decimal(gross)!=Decimal(net) and Decimal(qty)*Decimal(price)!=Decimal(gross)):
            raise ValueError(f'ردیف {i}، فاکتور {current[0]}: مغایرت مبلغ؛ جمع سطر {gross}، مبلغ نهایی {net}، تخفیف {discount}. فایل فروش اصلی را بررسی کنید؛ فایل مخصوص ارسال ساخته نشد.')
        items[-1][1].append((item,qty,price,net))
    if not items: raise ValueError('فاکتوری برای ارسال وجود ندارد.')
    for (inv,date,cust), articles in items:
        for j,(item,qty,price,amount) in enumerate(articles):
            first=j==0; last=j==len(articles)-1
            row=['']*28
            if first:
                row[2:13]=['<Faktor>','<Date>',date,'</Date>','<Num1>',inv,'</Num1>','<Grp2>',cust,'</Grp2>','<CodeFaktorType>1</CodeFaktorType><TypeFaktor>2</TypeFaktor>']
            row[13:28]=['<Articles> <Article>' if first else '<Article>','<Kala>',item,'</Kala>','<Tedad1>',qty,'</Tedad1>','<Gimat>',price,'</Gimat>','<Mablag>',amount,'</Mablag>','</Article></Articles>' if last else '</Article>','</Faktor>' if last else '']
            data.append(row)
    data.append(['</Faktors>','</ACC>']+['']*26)
    # Verify the exact flattened tag sequence is valid XML and preserves all lines.
    root=ET.fromstring(''.join(escape(v) if not v.startswith('<') else v for row in data for v in row))
    factors=root.findall('./Faktors/Faktor')
    if len(factors)!=len(items) or len(root.findall('.//Article'))!=sum(len(a) for _,a in items):
        raise ValueError('کنترل ساختار فاکتورها ناموفق بود.')
    def colname(n):
        result=''
        while n:
            n,r=divmod(n-1,26); result=chr(65+r)+result
        return result
    content=[]
    for i,row in enumerate(data,1):
        cells=''.join(f'<c r="{colname(j)}{i}" t="inlineStr"><is><t xml:space="preserve">{escape(v)}</t></is></c>' for j,v in enumerate(row,1) if v!='')
        content.append(f'<row r="{i}">{cells}</row>')
    widths=[12,14,13,11,15,12,11,10,12,11,12,12,65,25,11,16,12,12,12,13,11,16,12,12,18,13,26,13]
    cols=''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i,w in enumerate(widths,1))
    sheet=f'<worksheet xmlns="{M}"><dimension ref="A1:AB{len(data)}"/><sheetViews><sheetView rightToLeft="0" workbookViewId="0"/></sheetViews><cols>{cols}</cols><sheetData>{"".join(content)}</sheetData></worksheet>'
    ct='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
    rel0=f'<Relationships xmlns="{P}"><Relationship Id="rId1" Type="{R}/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    rel1=f'<Relationships xmlns="{P}"><Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
    wb=f'<workbook xmlns="{M}" xmlns:r="{R}"><bookViews><workbookView/></bookViews><sheets><sheet name="Faktors" sheetId="1" r:id="rId1"/></sheets></workbook>'
    path=Path(path); tmp=path.with_suffix('.tmp')
    try:
        with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as z:
            for name,value in {'[Content_Types].xml':ct,'_rels/.rels':rel0,'xl/workbook.xml':wb,'xl/_rels/workbook.xml.rels':rel1,'xl/worksheets/sheet1.xml':sheet}.items(): z.writestr(name,value)
        _,check=read_book(tmp)
        for i,row in enumerate(data,1):
            if any(check.get(i,{}).get(colname(j),'')!=v for j,v in enumerate(row,1)):
                raise ValueError(f'کنترل فایل ارسال در ردیف {i} ناموفق بود.')
        tmp.replace(path)
    finally:
        if tmp.exists(): tmp.unlink()

def gui():
    import tkinter as tk
    from tkinter import ttk,filedialog,messagebox
    appdir=Path(os.environ.get('LOCALAPPDATA',str(Path.home())))/'AccountingCoder'; appdir.mkdir(parents=True,exist_ok=True)
    statefile=appdir/'settings.json'; aliasfile=appdir/'aliases.json'
    def load(p):
        if p.exists(): return json.loads(p.read_text(encoding='utf-8'))
        return {}
    def save(p,data):
        tmp=p.with_suffix('.tmp'); tmp.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8'); tmp.replace(p)
    root=tk.Tk(); root.title('کدگذار فاکتور فروش | نسخه ۲.۲.۳ - Accounting Export'); root.geometry('920x630'); root.minsize(800,600); root.configure(bg='#edf2f7')
    style=ttk.Style(); style.theme_use('clam'); style.configure('.',font=('Tahoma',10)); style.configure('TButton',padding=8); style.configure('Run.TButton',font=('Tahoma',12,'bold'),foreground='white',background='#145e83'); style.map('Run.TButton',background=[('active','#1b789e')]); style.configure('TLabel',background='#edf2f7'); style.configure('TFrame',background='#edf2f7')
    settings=load(statefile); aliases=load(aliasfile); fields={}; last=[None]
    frame=ttk.Frame(root,padding=20); frame.pack(fill='both',expand=True); frame.columnconfigure(1,weight=1)
    ttk.Label(frame,text='کدگذار فاکتور فروش',font=('Tahoma',19,'bold'),foreground='#154462').grid(row=0,column=0,columnspan=3,sticky='e',pady=(0,8))
    ttk.Label(frame,text='ورودی اکسل ← تطبیق شناسه فنی ← گزارش تطبیق و اصلاح ← خروجی نهایی').grid(row=1,column=0,columnspan=3,sticky='e',pady=(0,15))
    items=[('sales','فایل اصلی فروش'),('customer','مرجع مشتریان حسابداری'),('product','مرجع کالاهای حسابداری'),('cc','فایل اصلاح مشتریان (اختیاری)'),('pc','فایل اصلاح کالاها (اختیاری)'),('out','پوشه ذخیره خروجی')]
    def choose(k):
        p=filedialog.askdirectory() if k=='out' else filedialog.askopenfilename(filetypes=[('Excel XLSX','*.xlsx')]);
        if p: fields[k].set(p)
    for row,(k,label) in enumerate(items,2):
        fields[k]=tk.StringVar(value=settings.get(k,'') if k not in ('cc','pc') else '')
        ttk.Label(frame,text=label).grid(row=row,column=2,sticky='e',padx=(12,0),pady=6)
        ttk.Entry(frame,textvariable=fields[k],justify='left').grid(row=row,column=1,sticky='ew',pady=6)
        ttk.Button(frame,text='انتخاب',command=lambda k=k:choose(k)).grid(row=row,column=0,sticky='ew',padx=(0,8))
    if not fields['out'].get(): fields['out'].set(str(Path.home()/'Documents'/'AccountingCoder-Output'))
    status=tk.StringVar(value='فایل‌های مرجع و فروش را انتخاب کنید.'); ttk.Label(frame,textvariable=status,justify='right',wraplength=790,font=('Tahoma',11)).grid(row=9,column=0,columnspan=3,sticky='e',pady=12)
    def run():
        nonlocal aliases
        try:
            p={k:v.get().strip() for k,v in fields.items()};
            if not all(p[k] for k in ('sales','customer','product','out')): raise ValueError('سه فایل اصلی و پوشه خروجی را انتخاب کنید.')
            status.set('در حال بررسی ...'); root.update_idletasks()
            d,ok,c,reps,a,sources,n,invoice_count=process(p['sales'],p['customer'],p['product'],p['out'],aliases,[('c',p['cc']),('p',p['pc'])]); aliases=a; save(aliasfile,a); save(statefile,{k:p[k] for k in ('sales','customer','product','out')}); last[0]=d
            status.set(f'تعداد فاکتورها: {invoice_count} | ردیف‌های فروش: {n} | کد مشتری: {c["c"]} | کد کالا: {c["p"]}\nمشتریان نیازمند اصلاح: {len(reps["c"])} | کالاهای نیازمند اصلاح: {len(reps["p"])}\nچهار گزارش کنترل و اصلاح در پوشه خروجی ذخیره شد.\nشماره فاکتور، تاریخ و مشتری فقط در ردیف اول هر فاکتور درج شده‌اند.\n'+('خروجی کدگذاری کامل است. کنترل مالی و فرمت ورود با حسابداری ضروری است.' if ok else 'خروجی ناقص است؛ فایل‌های اصلاح را تکمیل و دوباره وارد کنید.'))
            if ok:
                if (d/'ارسال به حسابداری.xlsx').exists(): status.set(status.get()+'\nفایل مخصوص ارسال به حسابداری.xlsx ساخته شد.')
                else: status.set(status.get()+'\nفایل مخصوص ارسال ساخته نشد؛ فایل هشدار را بررسی کنید.')
            messagebox.showinfo('نتیجه',status.get()); os.startfile(str(d))
        except Exception as e: status.set('عملیات کامل نشد.'); messagebox.showerror('خطا',str(e))
    def openout():
        p=last[0] or Path(fields['out'].get());
        if p.exists(): os.startfile(str(p))
    def reset():
        nonlocal aliases
        if messagebox.askyesno('حافظه','همه تطبیق‌های دستی ذخیره‌شده پاک شوند؟'): aliases={}; save(aliasfile,aliases)
    buttons=ttk.Frame(frame); buttons.grid(row=10,column=0,columnspan=3,sticky='ew'); ttk.Button(buttons,text='بررسی و کدگذاری',style='Run.TButton',command=run).pack(side='right',padx=4); ttk.Button(buttons,text='باز کردن خروجی',command=openout).pack(side='right',padx=4); ttk.Button(buttons,text='پاک کردن حافظه تطبیق',command=reset).pack(side='left')
    ttk.Label(frame,text='فقط فایل XLSX؛ کد جدید باید ابتدا در حسابداری ایجاد و در مرجع به‌روزرسانی شود.\nدر فایل اصلاحی فقط ستون F را تکمیل کنید. فایل اصلی هیچ‌گاه بازنویسی نمی‌شود.',justify='right',foreground='#526575',wraplength=790).grid(row=11,column=0,columnspan=3,sticky='e',pady=15)
    root.mainloop()
if __name__=='__main__': gui()
