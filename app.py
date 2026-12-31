from http.server import BaseHTTPRequestHandler,HTTPServer
from pathlib import Path
from datetime import date
import json,io,webbrowser,sys,os
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment

assets=Path(__file__).resolve().parent
root=Path(sys.executable).resolve().parent if getattr(sys,'frozen',False) else assets
from configparser import ConfigParser
def destination():
    config=ConfigParser(interpolation=None)
    config.read(root/'settings.ini',encoding='utf-8-sig')
    folder=config.get('storage','folder',fallback='.').strip() or '.'
    return (root/Path(folder).expanduser()).resolve()/'상한가 기록.xlsx'
out=destination()
sheet='종목 키워드'
def code(v):
    return str(v).strip().upper().zfill(6)
def dates(w):
    for s in w:
        try: date.fromisoformat(s.title)
        except ValueError:continue
        yield s
def catalog(w):
    result={}
    for s in sorted(dates(w),key=lambda t:t.title):
        for a,b,c in s.iter_rows(min_row=2,max_col=3,values_only=True):
            if b:result[code(b)]=[c,str(a or '') if s['A1'].value=='키워드' else '']
    if sheet in w:
        for b,c,k in w[sheet].iter_rows(min_row=2,max_col=3,values_only=True):
            if b:result[code(b)]=[c or result.get(code(b),[''])[0],str(k or '')]
    return result
def put(c,value):
    c.value=value
    if isinstance(value,str):c.data_type='s'
def clean_keywords(value, exclude=''):
    result={}
    for part in str(value or '').replace('，', ',').split(','):
        word=part.strip()
        if word and word.casefold()!=exclude.casefold():
            result.setdefault(word.casefold(),word)
    return ', '.join(result.values())


def remove_keyword(keyword):
    keyword=keyword.strip()
    if not keyword or not out.exists():return
    w=load_workbook(out)
    items=catalog(w)
    for entry in items.values():
        entry[1]=clean_keywords(entry[1],keyword)
    if sheet in w:
        for cell in w[sheet]['E'][1:]:
            if str(cell.value or '').strip().casefold()==keyword.casefold():
                cell.value=None
    commit(w,items)


def keyword_names(w,items):
    names={}
    if sheet in w and w[sheet]['E1'].value=='키워드 목록':
        for c in w[sheet]['E'][1:]:
            if c.value:names[str(c.value).strip().casefold()]=str(c.value).strip()
    for _,words in items.values():
        for word in words.replace('，',',').split(','):
            if word.strip():names.setdefault(word.strip().casefold(),word.strip())
    return list(names.values())

def commit(w,items,created=''):
    out.parent.mkdir(exist_ok=True,parents=True)
    if sheet not in w:w.create_sheet(sheet)
    t=w[sheet]
    t.freeze_panes='A2'
    for j,(name,width) in enumerate(zip(['종목코드','종목명','키워드'],[16,28,48]),1):
        c=t.cell(1,j,name)
        t.column_dimensions[c.column_letter].width=width
        c.font=Font(color='FFFFFF',bold=True)
        c.fill=PatternFill('solid',fgColor='2563EB')
    index={code(c.value):c.row for c in t['A'][1:] if c.value}
    for b,(name,word) in items.items():
        i=index.get(b,t.max_row+1)
        index[b]=i
        for j,val in enumerate([b,name,word],1):put(t.cell(i,j),val)
    t.auto_filter.ref=f'A1:C{max(index.values(),default=1)}'
    names=keyword_names(w,items)
    if created and created.casefold() not in {n.casefold() for n in names}:names.append(created)
    put(t['E1'],'키워드 목록')
    t['E1'].font=Font(color='FFFFFF',bold=True)
    t['E1'].fill=PatternFill('solid',fgColor='2563EB')
    t.column_dimensions['E'].width=30
    for cell in t['E'][1:]:cell.value=None
    for i,word in enumerate(names,2):put(t.cell(i,5),word)

    for s in dates(w):
        s['A1']='키워드'
        for col in 'DEF':s.column_dimensions[col].hidden=True
        s.column_dimensions['A'].hidden=False
        s.column_dimensions['A'].width=25
        for c in s['B'][1:]:
            if c.value:
                dest=s.cell(c.row,1)
                put(dest,items[code(c.value)][1])
                dest.alignment=Alignment(wrap_text=True)
    tmp=out.with_suffix('.tmp.xlsx')
    w.save(tmp)
    tmp.replace(out)
def update_keyword(symbol='',name='',keyword=''):
    w=load_workbook(out) if out.exists() else Workbook()
    if not out.exists():w.active.title=sheet
    items=catalog(w)
    if symbol:
        assert name
        items[code(symbol)]=[name,clean_keywords(keyword)]
        commit(w,items)
    else:
        assert keyword.strip() and not any(c in keyword for c in ',，')
        commit(w,items,keyword.strip())

headers=['키워드']+ '종목코드 종목명 현재가 대비 등락폭 등락률'.split()
headers[7:]=['','','상승이유']
def parse(data):
    w=load_workbook(io.BytesIO(data),data_only=True)
    it=iter(next(s for s in w if s.title!=sheet).values)
    h=next(it)
    if h[1:3]!=('종목코드','종목명'):raise ValueError()
    rows={}
    for v in it:
        if not v[1] or not v[2]:continue
        r=(list(v)+[None]*11)[:11]
        r[1]=code(r[1])
        if len(h)<10 or h[9]!='상승이유':r[9]=''
        rows[r[1]]=[r[0] if h[0]=='키워드' else None]+r[1:7]+[None,None,r[9]]
    if not rows:raise ValueError()
    return list(rows.values())
def state():
    w=load_workbook(out) if out.exists() else Workbook()
    items=catalog(w)
    records=[[s.title,items[code(r[1])][1],code(r[1]),*r[2:]] for s in dates(w) for r in s.iter_rows(min_row=2,max_col=10,values_only=True) if r[1]]
    return dict(records=records,items=items,keywords=keyword_names(w,items),folder=str(out.parent))
def records():return state()['records']
def save(d,rows,renamed=None):
    assert date.fromisoformat(d).isoformat()==d
    if out.exists():w=load_workbook(out)
    else:
        w=Workbook()
        w.remove(w.active)
    items=catalog(w)
    if d not in w:
        s=w.create_sheet(d)
        s.append(headers)
        s.column_dimensions['H'].hidden=s.column_dimensions['I'].hidden=True
        s.freeze_panes='D2'
        for c,width in zip(s[1],[10,14,24,14,9,12,12,16,16,55,9]):
            c.font=Font(color='FFFFFF',bold=True)
            c.fill=PatternFill('solid',fgColor='2563EB')
            s.column_dimensions[c.column_letter].width=width
    s=w[d]
    s.column_dimensions['A'].hidden=False
    idx={code(c.value):c.row for c in s['B'][1:] if c.value}
    for old,new in (renamed or {}).items():
        if old not in idx or new in idx or new not in {r[1] for r in rows}:
            raise ValueError('code conflict')
        idx[new]=idx.pop(old)
    for r in rows:
        assert len(r)==10 and r[1]
        r[1]=code(r[1])
        items[r[1]]=[r[2],clean_keywords(r[0]) if r[0] is not None else items.get(r[1],[None,''])[1]]
        i=idx.setdefault(r[1],s.max_row+1)
        for j,v in enumerate(r,1):
            if j in (1,8,9):v=None
            if j in (4,5,6,10) and v is None:continue
            c=s.cell(i,j)
            c.value=v
            if isinstance(v,str):c.data_type='s'
            if j==10:c.alignment=Alignment(wrap_text=True)
            if j in (4,6,8,9):c.number_format='#,##0'
            if j==7:c.number_format='0.00"%"'
    s.auto_filter.ref=s.dimensions
    commit(w,items)
class Handler(BaseHTTPRequestHandler):
    timeout=3
    def log_message(self,*args):
        if sys.stderr is not None:super().log_message(*args)
    def reply(self,b,t='application/json'):
        self.send_response(200)
        self.send_header('Content-Type',t+'; charset=utf-8')
        self.end_headers()
        self.wfile.write(b)
    def do_GET(self):
        global out
        if self.path=='/':
            if not globals().get('test',True):out=destination()
            return self.reply((assets/'index.html').read_bytes(),'text/html')
        self.send_error(404)
    def do_POST(self):
        if self.headers.get('Origin')!=url or self.headers.get('X-Note')!='1':return self.send_error(403)
        try:
            data=self.rfile.read(int(self.headers['Content-Length']))
            if self.path=='/open-workbook':
                if not out.exists():save(date.today().isoformat(),[])
                try:os.startfile(str(out))
                except OSError:
                    os.startfile(str(out.parent))
                return self.reply(b'{}')
            if self.path=='/save':save(**json.loads(data))
            if self.path=='/remove-keyword':remove_keyword(**json.loads(data))
            if self.path=='/keyword':update_keyword(**json.loads(data))
            result=parse(data) if self.path=='/import' else state()
            b=json.dumps(result,default=str)
        except PermissionError:b=json.dumps({'error':'엑셀에서 상한가 기록.xlsx를 닫고 다시 시도해 주세요.'})
        except Exception:b=json.dumps({'error':'엑셀 파일 형식과 날짜를 확인해 주세요. 첫 시트 B열은 종목코드, C열은 종목명이어야 해요.'})
        self.reply(b.encode())
if __name__=='__main__':
    test='--test' in sys.argv
    if test:out=root/'test.xlsx'
    elif not out.exists():save(date.today().isoformat(),[])
    url='http://127.0.0.1:'+('18763' if test else ('18765' if root.name=='상한가 노트' else '18764'))
    try:server=HTTPServer(('127.0.0.1',int(url[-5:])),Handler)
    except OSError:
        webbrowser.open(url)
        sys.exit()
    if not test:webbrowser.open(url)
    server.serve_forever()


