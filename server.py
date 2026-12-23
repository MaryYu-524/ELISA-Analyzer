from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from pathlib import Path
from decimal import Decimal
from io import BytesIO
import json, base64, webbrowser, threading, re
from engine import analyze,FIELDS,WELLS,MOUSE_COLORS,POSITIVE_COLORS,OBSERVATION_COLORS
from openpyxl import Workbook,load_workbook
from openpyxl.styles import PatternFill,Font,Alignment
from openpyxl.utils import get_column_letter
from excel_import import scan
from batch import combine
ROOT=Path(__file__).parent

def json_default(x):
    if isinstance(x,Decimal): return float(x)
    raise TypeError(type(x))

def read_input(data):
    w=load_workbook(BytesIO(data),data_only=True,read_only=True)
    if 'Wells' not in w.sheetnames: raise ValueError('V0.1仅支持标准模板：缺少 Wells 工作表；旧版实验表需先迁移。')
    it=w['Wells'].values; header=list(next(it)); missing=set(FIELDS)-set(header)
    if missing: raise ValueError('Wells 缺少字段：'+', '.join(sorted(missing)))
    return [{k: ('' if row[header.index(k)] is None else str(row[header.index(k)])) for k in FIELDS} for row in it if any(x is not None for x in row)]

def write_book(rows, analysis=None):
    w=Workbook(); s=w.active;s.title='Wells';s.append(FIELDS)
    def layout_color(r):
        c=r.get('source_color','');return c[1:] if re.fullmatch(r'#[0-9A-Fa-f]{6}',c or '') else MOUSE_COLORS.get(r.get('mouse_id'),'DCE5E8')
    def val(v): return float(v) if isinstance(v,Decimal) else v
    def append(ws,items):
        ws.append([val(x) for x in items]);
        for c in ws[ws.max_row]:
            if isinstance(c.value,str): c.data_type='s'
    for r in rows: append(s,[r.get(k,'') for k in FIELDS])
    def style(ws,widths=None):
        ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
        for c in ws[1]: c.fill=PatternFill('solid',fgColor='245E68');c.font=Font(color='FFFFFF',bold=True)
        for i in range(1,ws.max_column+1): ws.column_dimensions[get_column_letter(i)].width=(widths or {}).get(i,19)
    style(s,{4:23,6:26,10:22})
    audit=w.create_sheet('导入来源');audit.append(['plate','well','wavelength','raw_label','source_color','layout_source','od_source'])
    for r in rows: append(audit,[r.get(k,'') for k in ['plate','well','wavelength','raw_label','source_color','layout_source','od_source']])
    style(audit,{4:40,6:35,7:35})
    if analysis is not None:
        a=w.create_sheet('逐孔结果'); extra=['n','mean_od','cutoff','ratio','status','control_wells','reason'];a.append(FIELDS+extra)
        for r in analysis['wells']:
            append(a,[r.get(k) for k in FIELDS+extra]); rr=a.max_row
            for j in (13,14,15): a.cell(rr,j).number_format='0.00000'
            if r['sample_type']!='serum' and r['status'] in ('阳性','观察','待核验'):
                col=POSITIVE_COLORS.get(r['mouse_id'],'E8AAB4') if r['status']=='阳性' else OBSERVATION_COLORS.get(r['mouse_id'],'FFB9B9') if r['status']=='观察' else 'E5E7EB'
                a.cell(rr,16).fill=PatternFill('solid',fgColor=col)
        style(a,{6:26,17:50,18:40})
        ck=['scope','wavelength','toxin','mouse_id','applicable_mice','reagent','dilution','wells','od_values','n','mean_od','cutoff','reason']
        def report_sheet(name, keys, records, widths=None):
            sheet=w.create_sheet(name);sheet.append(keys)
            for r in records: append(sheet,[r.get(k) for k in keys])
            style(sheet,widths)
            for k in ('mean_od','cutoff'):
                if k in keys:
                    for cells in sheet.iter_rows(min_row=2,min_col=keys.index(k)+1,max_col=keys.index(k)+1):cells[0].number_format='0.00000'
            return sheet
        report_sheet('培养基Cutoff',ck,[r for r in analysis['controls'] if r['control_type']=='medium'],{8:50,9:35,13:40})
        report_sheet('空白血清Cutoff',ck,[r for r in analysis['controls'] if r['control_type']=='blank_serum'],{8:50,9:35,13:40})
        report_sheet('血清统计',['scope','wavelength','mouse_id','toxin','reagent','sample_id','dilution','wells','od_values','n','mean_od','cutoff','status','control_wells','reason'],analysis['serum'],{6:25,8:45,9:35,14:45,15:40})
        report_sheet('细胞阳性统计',['scope','wavelength','mouse_id','toxin','samples','positive','negative','observation','pending','positive_wells','observation_wells'],analysis['cell_summary'])
        o=report_sheet('观察孔清单',['plate','well','wavelength','mouse_id','toxin','sample_id','od','n','mean_od','cutoff','ratio','control_wells'],analysis['observations'],{6:26,12:45})
        for cells in o.iter_rows(min_row=2,max_row=o.max_row,min_col=11,max_col=11): cells[0].number_format='0.00%'
        q=w.create_sheet('分析设置'); q.append(['参数','值']);
        for k,v in analysis['settings'].items(): append(q,[k,val(v)])
        append(q,['波长说明','各波长独立计算及判读，不做联合判定']);style(q,{1:30,2:58})
        results={(r['plate'],str(r['wavelength']),r['well']):r for r in analysis['wells']}
    else: results={}
    groups={}
    for r in rows: groups.setdefault((str(r.get('plate','')),str(r.get('wavelength',''))),{})[str(r.get('well','')).upper()]=r
    for idx,((plate,wave),group) in enumerate(groups.items(),1):
        p=w.create_sheet(f'Plate {idx}');p.cell(1,1,f'{plate} / {wave} nm');p.cell(1,1).data_type='s';p.cell(2,1,'排版');p.cell(13,1,'OD / 判定');p.cell(24,1,'阳性：深色；观察：同鼠号浅色；血清：见独立统计表')
        for start in (3,14):
            for j in range(1,13): p.cell(start,j+1,j)
            for i,r in enumerate('ABCDEFGH',1): p.cell(start+i,1,r)
        for well in WELLS:
            r=group.get(well,{});i='ABCDEFGH'.index(well[0]);j=int(well[1:])+1
            text='\n'.join(str(r.get(k,'')) for k in ('reagent','toxin','sample_id','sample_type','mouse_id','dilution') if r.get(k,'')!='')
            x=p.cell(4+i,j,text);x.data_type='s';x.alignment=Alignment(wrap_text=True,vertical='center',horizontal='center')
            if text: x.fill=PatternFill('solid',fgColor=layout_color(r))
            rr=results.get((plate,wave,well)); v=r.get('od',''); y=p.cell(15+i,j)
            try: y.value=float(v) if v!='' else None
            except (ValueError,TypeError): y.value=str(v);y.data_type='s'
            y.number_format='0.000';y.alignment=Alignment(horizontal='center')
            if rr and rr['sample_type']!='serum':
                colors={'阳性':POSITIVE_COLORS.get(rr['mouse_id'],'E8AAB4'),'观察':OBSERVATION_COLORS.get(rr['mouse_id'],'FFB9B9'),'待核验':'E5E7EB','对照':'DCE5E8'}
                if rr['status'] in colors:
                    y.fill=PatternFill('solid',fgColor=colors[rr['status']]);y.font=Font(bold=True,color='FFFFFF' if rr['status']=='阳性' else '20383E')
        if analysis is not None:
            pct=analysis['settings']['observation_pct']
            p.cell(25,1,'观察门槛：'+('关闭' if pct is None else f'{pct}% Cutoff（未达阳性）'))
            for i,(mouse,col) in enumerate(POSITIVE_COLORS.items(),2):
                for row,label,palette in [(26,'阳性',POSITIVE_COLORS),(27,'观察',OBSERVATION_COLORS)]:
                    c=p.cell(row,i,f'{mouse} {label}');c.fill=PatternFill('solid',fgColor=palette[mouse]);c.font=Font(color='FFFFFF' if row==26 else '20383E',bold=True)
        for j in range(2,14): p.column_dimensions[get_column_letter(j)].width=20
        for i in range(4,12):p.row_dimensions[i].height=90
        p.column_dimensions['A'].width=22
    b=BytesIO();w.save(b);return b.getvalue()

class Handler(BaseHTTPRequestHandler):
    def send(self,data,typ='application/json',code=200):
        self.send_response(code);self.send_header('Content-Type',typ);self.send_header('Content-Length',str(len(data)));self.end_headers();self.wfile.write(data)
    def do_GET(self):
        if self.path=='/':self.send((ROOT/'index.html').read_bytes(),'text/html; charset=utf-8')
        else:self.send(b'Not found','text/plain',404)
    def do_POST(self):
        try:
            n=int(self.headers.get('Content-Length',0))
            if n>20_000_000: raise ValueError('文件过大')
            d=json.loads(self.rfile.read(n)); route=self.path
            if route=='/import': out={'rows':read_input(base64.b64decode(d['file']))}
            elif route in ('/scan-layout','/scan-od'): out=scan(base64.b64decode(d['file']), 'layout' if route=='/scan-layout' else 'od')
            elif route=='/batch': out=combine(d['layouts'],d['ods'],str(d.get('scope','')),str(d.get('fallback_wave','')))
            elif route=='/analyze': out=analyze(d['rows'],d.get('observation'),bool(d.get('share_reagents')),bool(d.get('mouse_controls')))
            elif route=='/export':
                a=analyze(d['rows'],d.get('observation'),bool(d.get('share_reagents')),bool(d.get('mouse_controls'))) if d.get('report') else None
                out={'file':base64.b64encode(write_book(d['rows'],a)).decode()}
            else: raise ValueError('未知接口')
            self.send(json.dumps(out,ensure_ascii=False,default=json_default,allow_nan=False).encode())
        except Exception as e:self.send(json.dumps({'error':str(e)},ensure_ascii=False).encode(),code=400)
if __name__=='__main__':
    addr='http://127.0.0.1:8765';print('ELISA Analyzer V0.4: '+addr+'\nCtrl+C 退出。');threading.Timer(.7,lambda:webbrowser.open(addr)).start();ThreadingHTTPServer(('127.0.0.1',8765),Handler).serve_forever()
