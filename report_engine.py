import re
from collections import defaultdict
from openpyxl import load_workbook

def text(v):
    return '' if v is None else str(v).strip()

def date(v):
    return re.sub(r'[/\-\s]','',text(v).translate(str.maketrans('۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩','01234567890123456789')))

def read(path):
    w=load_workbook(path,read_only=True,data_only=True)
    try:
        rows=w['Data'].iter_rows(min_row=2,max_col=23,values_only=True)
        h=[text(x).lower() for x in next(rows)]
        ix=[h.index(k) for k in ('date','shift no.','cargo','sample locatioon','tank/ship name','plate no./order no./cottage/seal no.','loading of','loading to','sampler','tonnage','discriotions')]
        data=defaultdict(list)
        for r in rows:
            d,s,*fields=(text(r[i]) for i in ix)
            if re.fullmatch(r'\d{8}',date(d)) and s:
                data[date(d),s].append(fields)
        return data
    finally: w.close()

def tank(s):
    return bool(re.fullmatch(r'(?:T(?:K)?\s*)?\d{3,6}(?:\s*[/,]\s*(?:T(?:K)?\s*)?\d{3,6})*',s,re.I))

def key(s): return re.sub(r'[\W_]','',s.upper())
def unit(s): return {'CDUT8':'CDU8'}.get(key(s),s)

def report(rows,day,shift,site,transfers,feeds,roster):
    ins={}; outs={}; pending={}; samples={}; inspection={}; active={}
    for cargo,loc,name,detail,src,dst,sampler,mt,note in rows:
        if not any((cargo,loc,name,detail,src,dst,sampler,mt,note)): continue
        k=key(sampler); l=loc.upper()
        kind={'TRUCK':'TANKER','LINE':'LINE','ENDLINE':'END LINE','SHIP':'SHIP'}.get(l,loc)
        route=' | '.join(filter(None,(kind,cargo,detail if l in ('LINE','ENDLINE') else '',f'{src or "?"} → {dst or "?"}')))
        if k=='TKOPERATION' and (src or dst):
            if l in ('TRUCK','LINE','ENDLINE','SHIP') and src and dst and not tank(src) and tank(dst): ins[route]=None
            elif l in ('TRUCK','LINE','ENDLINE','SHIP') and src and dst and tank(src) and (not tank(dst) or detail.upper()=='EXPORT'): outs[route]=None
            else: pending[route]=None
        if k and k!='TKOPERATION': active[key(unit(sampler))]=unit(sampler)
        if l=='TANK' and k in ('INSPECTION','بازرسیفنی') and name:
            inspection[name]=None; continue
        if l=='TRUCK': extra=' → '.join(filter(None,(src,dst)))
        else: extra=' | '.join(filter(None,(name,detail,' → '.join(filter(None,(src,dst))))))
        label=' | '.join(filter(None,(kind,cargo,extra,f'MT {mt}' if mt else '',note,sampler)))
        if label: samples[label]=None
    out=[f'گزارش پایان شیفت | {day[:4]}/{day[4:6]}/{day[6:]}',f'{site} | {shift}',f'تعداد ردیف‌های ثبت‌شده: {len(rows)}']
    def section(title,items,empty='موردی ثبت نشده است'):
        out.extend(['',title]); out.extend([f'• {x}' for x in items] or [empty])
    section('↘ ورودی‌ها | IN',ins); section('↗ خروجی‌ها | OUT',outs)
    section('⇄ نقل‌وانتقالات مخازن',transfers.splitlines(),'اطلاعات دستی وارد نشده است')
    units={key(unit(x.strip())):unit(x.strip()) for x in roster.splitlines() if key(x) and key(x)!='TKOPERATION'}; units.update(active)
    entries={key(unit(a.strip())):b.strip() for line in feeds.splitlines() if ':' in line for a,b in [line.split(':',1)]}
    section('وضعیت واحدها', [f'{u} — '+(('نمونه ثبت شده | '+entries.get(k,'خوراک و محصولات وارد نشده‌اند')) if k in active else 'SHUT DOWN (بدون نمونه ثبت‌شده)') for k,u in units.items()])
    section('نمونه‌های شیفت | SAMPLES',(['Tank Inspection: '+' / '.join(inspection)] if inspection else [])+list(samples))
    if pending: section('مسیرهای نیازمند بررسی دستی',pending)
    return '\n'.join(out)+'\n\nپیروز باشید. 🌱'

