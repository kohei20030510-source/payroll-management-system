"""勤怠・給与集計の試作版。外部サービスへデータは送信しない。"""
from __future__ import annotations
import csv, io, re, unicodedata
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

D = Decimal
RATE_KEYS = ('1:1時給','1:2時給','チューター時給','代理時給','研修時給','交通費/日')
SEAT_KEYS = ('教室ID','日付','講師名','開始時間','終了時間','生徒番号','生徒名','欠席','振替不可')
PUNCH_KEYS = ('講師名','日付','入室時間','退室時間','合計時間')
MANUAL_KEYS = ('教室ID','日付','講師名','代理分','研修分','移動交通費','その他','備考')

def clean(x):
    return unicodedata.normalize('NFKC', str(x or '')).strip()

def read_csv(path, required):
    raw = Path(path).read_bytes()
    for enc in ('utf-8-sig','cp932'):
        try: text = raw.decode(enc); break
        except UnicodeDecodeError: continue
    else: raise ValueError('CSVの文字コードを判定できません: '+Path(path).name)
    reader = csv.DictReader(io.StringIO(text))
    headers = [clean(x) for x in (reader.fieldnames or [])]
    missing = set(required)-set(headers)
    if missing: raise ValueError('CSVの列が不足: '+', '.join(sorted(missing)))
    if len(headers)!=len(set(headers)): raise ValueError('CSVの列名が重複しています')
    result=[]
    for i,row in enumerate(reader,2):
        if None in row or any(v is None for v in row.values()): raise ValueError(f'CSV {i}行目の列数が不正')
        result.append({clean(k):clean(v) for k,v in row.items()})
    return result

def day(s):
    s=clean(s)
    m=re.match(r'^(\d{4})[年/\-](\d{1,2})[月/\-](\d{1,2})(?:日(?:\([^)]*\))?)?$',s)
    if not m: raise ValueError('日付形式が不正: '+s)
    return date(*map(int,m.groups()))

def clock(s):
    m=re.fullmatch(r'(\d{1,2}):(\d{2})(?::(\d{2}))?',clean(s))
    if not m: raise ValueError('時刻形式が不正: '+str(s))
    h,mi,sec=map(int,(m[1],m[2],m[3] or 0))
    if h>23 or mi>59 or sec>59: raise ValueError('時刻範囲が不正')
    return h*60+mi

def nonnegative(s):
    try: n=D(s or '0')
    except Exception: raise ValueError('数値形式が不正: '+str(s))
    if not n.is_finite() or n<0 or n!=n.to_integral_value(): raise ValueError('0以上の整数を入力してください: '+str(s))
    return int(n)

def yen(amount): return int(D(amount).quantize(D('1'),rounding=ROUND_HALF_UP))
def truth(s): return clean(s).lower() in ('1','true','yes','○','〇','有','あり','対象','欠席','振替不可','不可')
def absent(s): return bool(clean(s)) and clean(s).lower() not in ('0','false','no','-','なし','無','出席')
def fmt(t): return '' if t is None else f'{t//60:02}:{t%60:02}'

def calculate(seats, punches, rates, month, campus, cutoff, allowance=0, contracts=None, manual=None):
    """CSVを読み込み、授業枠ごとに分類し、講師×日付で集計する。"""
    if not re.fullmatch(r'\d{4}-\d{2}',month): raise ValueError('対象月は YYYY-MM 形式')
    date.fromisoformat(month+'-01')
    cutoff=day(cutoff)
    if cutoff.strftime('%Y-%m')!=month: raise ValueError('集計基準日は対象月内に指定してください')
    allowance=nonnegative(str(allowance)); campus=clean(campus)
    if not campus: raise ValueError('教室IDを指定してください')
    master={}; excluded=set()
    for r in read_csv(rates,('講師名',*RATE_KEYS,'給与集計')):
        n=r['講師名']
        if not n or n in master or n in excluded: raise ValueError('講師設定の空欄または重複')
        if r['給与集計']=='除外': excluded.add(n); continue
        if r['給与集計']!='対象': raise ValueError('給与集計は対象/除外を指定')
        if any(not r[k] for k in RATE_KEYS): raise ValueError('時給・交通費設定に空欄があります')
        master[n]={k:nonnegative(r[k]) for k in RATE_KEYS}
    contract={}
    if contracts:
        for r in read_csv(contracts,('生徒番号','契約区分')):
            if not r['生徒番号'] or r['生徒番号'] in contract or r['契約区分'] not in ('1:1','1:2'): raise ValueError('生徒契約設定が不正')
            contract[r['生徒番号']]=r['契約区分']
    warnings=[]; slots=defaultdict(dict); times=defaultdict(list); daily={}; detail=[]
    counts={'対象外・未来日':0,'振替対象欠席':0,'重複行':0,'未配当行':0}
    def warn(d,n,msg): warnings.append({'日付':str(d),'講師名':n,'確認事項':msg})
    def base(d,n):
        return daily.setdefault((d,n), {'日付':str(d),'教室ID':campus,'講師名':n,'1:1分':0,'1:2分':0,'チューター分':0,'代理分':0,'研修分':0,'移動交通費':0,'その他':0,'最初の授業':'','入室':'','出勤手当':0,'交通費':0})
    def selected(d): return d.strftime('%Y-%m')==month and d<=cutoff
    for r in read_csv(seats,SEAT_KEYS):
        if r['教室ID']!=campus: counts['対象外・未来日']+=1; continue
        d=day(r['日付']); n=r['講師名']
        if not selected(d) or n in excluded: counts['対象外・未来日']+=1; continue
        if not n: counts['未配当行']+=1; continue
        if n not in master: warn(d,n,'講師設定なし。給与未計算'); continue
        a,b=clock(r['開始時間']),clock(r['終了時間'])
        if b<=a: warn(d,n,'終了時刻が開始時刻以前。除外'); continue
        student=r['生徒番号'] or r['生徒名']
        if absent(r['欠席']) and not (truth(r['振替不可']) or '振替不可' in r['欠席']): counts['振替対象欠席']+=1; continue
        if r.get('再配当') and not r.get('再配当') in ('0','なし','無','-'): warn(d,n,'再配当の記録あり。実施状況を確認')
        key=(d,n,a,b)
        if student in slots[key]: counts['重複行']+=1; continue
        slots[key][student]=contract.get(r['生徒番号'],'')
    for r in read_csv(punches,PUNCH_KEYS):
        if not r['日付']: continue  # CSVの合計行
        d=day(r['日付']); n=r['講師名']
        if not selected(d) or not n or n in excluded: continue
        if n not in master: warn(d,n,'入退室記録の講師設定なし'); continue
        if r['入室時間'] in ('','-'): warn(d,n,'入室未記録'); continue
        t=clock(r['入室時間']); times[(d,n)].append(t)
        if r['退室時間'] in ('','-'): warn(d,n,'退室未記録。実績確認が必要')
    last_end={}; first={}
    for (d,n,a,b), students in sorted(slots.items()):
        num=sum(bool(s) for s in students); key=(d,n)
        if a<last_end.get(key,-1): warn(d,n,'授業枠の重複。重複時間の自動加算を停止'); continue
        if num>2 or (num==2 and '1:1' in students.values()): warn(d,n,'定員または1:1契約の矛盾。要確認・未計上'); continue
        if '' in students and num: warn(d,n,'空席枠と指導枠が混在。指導枠を優先')
        category='1:2' if num==2 else '1:1' if num==1 else 'チューター'
        if num==0: warn(d,n,'生徒なしの枠をチューター候補として集計。実施確認が必要')
        last_end[key]=b; row=base(d,n); row[category+'分']+=b-a
        if num: first[key]=min(a,first.get(key,a))
        detail.append({'日付':str(d),'教室ID':campus,'講師名':n,'開始':fmt(a),'終了':fmt(b),'人数':num,'給与区分':category,'分数':b-a})
    if manual:
        for r in read_csv(manual,MANUAL_KEYS):
            if r['教室ID']!=campus: continue
            d=day(r['日付']); n=r['講師名']
            if not selected(d) or n in excluded: continue
            if n not in master: warn(d,n,'手入力の講師設定なし'); continue
            row=base(d,n)
            for k in ('代理分','研修分','移動交通費','その他'): row[k]+=nonnegative(r[k])
    for key in times.keys()-daily.keys(): warn(*key,'入退室記録のみ。CSV外業務を手入力で確認')
    for key,row in sorted(daily.items()):
        d,n=key; rate=master[n]; arrival=min(times[key]) if times[key] else None; start=first.get(key)
        row['最初の授業']=fmt(start); row['入室']=fmt(arrival)
        if arrival is None: warn(d,n,'入室記録なし。交通費・出勤手当の確認が必要')
        row['出勤手当']=allowance if arrival is not None and start is not None and arrival<=start-5 else 0
        row['交通費']=rate['交通費/日']  # 日別1回、実出勤は要確認
        row['指導給']=yen(D(row['1:1分']*rate['1:1時給']+row['1:2分']*rate['1:2時給'])/60)
        row['チューター給']=yen(D(row['チューター分']*rate['チューター時給'])/60)
        row['代理・研修給']=yen(D(row['代理分']*rate['代理時給']+row['研修分']*rate['研修時給'])/60)
        row['支給額（暫定）']=sum(row[k] for k in ('指導給','チューター給','代理・研修給','出勤手当','交通費','移動交通費','その他'))
    fields=('1:1分','1:2分','チューター分','代理分','研修分','指導給','チューター給','代理・研修給','出勤手当','交通費','移動交通費','その他','支給額（暫定）')
    monthly={}
    for (_,n),r in sorted(daily.items()):
        out=monthly.setdefault(n,{'講師名':n,'出勤日数（予定含む）':0,**dict.fromkeys(fields,0)});out['出勤日数（予定含む）']+=1
        for k in fields: out[k]+=r[k]
    return {'monthly':list(monthly.values()),'daily':[v for _,v in sorted(daily.items())],'detail':detail,'warnings':warnings,'counts':counts,'month':month,'campus':campus,'cutoff':str(cutoff)}

def export_excel(result,path):
    wb=Workbook(); wb.remove(wb.active)
    for name,key in [('月別給与','monthly'),('日別勤務','daily'),('授業枠','detail'),('要確認','warnings')]:
        ws=wb.create_sheet(name); rows=result[key]
        if not rows: ws.append(['対象データなし']); continue
        headers=list(rows[0]);ws.append(headers)
        for r in rows:
            ws.append([r.get(k,'') for k in headers])
            # CSVの文字列を数式として実行しない
            for c in ws[ws.max_row]:
                if c.data_type=='f': c.data_type='s'
        ws.freeze_panes='C2' if len(headers)>2 else 'A2';ws.auto_filter.ref=ws.dimensions
        for c in ws[1]: c.fill=PatternFill('solid',fgColor='314D63');c.font=Font(name='Yu Gothic',bold=True,color='FFFFFF');c.alignment=Alignment(wrap_text=True)
        ws.row_dimensions[1].height=32
        for i,k in enumerate(headers,1):
            ws.column_dimensions[get_column_letter(i)].width=42 if k=='確認事項' else max(14,min(24,len(k)*2+4))
            for cells in ws.iter_rows(min_row=2,min_col=i,max_col=i):
                c=cells[0];c.font=Font(name='Yu Gothic',size=10);c.alignment=Alignment(vertical='center',wrap_text=k=='確認事項')
                if isinstance(c.value,int): c.number_format='#,##0'
        ws.sheet_view.showGridLines=False
    ws=wb.create_sheet('集計条件');
    for r in [('項目','内容'),('対象月',result['month']),('教室ID',result['campus']),('集計基準日',result['cutoff']),('注意','授業予定を含む暫定額。実施・欠勤・手当を必ず確認。税・社会保険未計算。'),*result['counts'].items()]:ws.append(r)
    ws.column_dimensions['A'].width=24;ws.column_dimensions['B'].width=85
    for c in ws['B']:
        if c.data_type=='f':c.data_type='s'
    wb.save(path)
