"""Read legacy Excel plate matrices, with explicit candidate selection and provenance."""
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter
from xml.etree import ElementTree as ET
import colorsys,re,unicodedata,math
from engine import FIELDS,WELLS

def txt(v): return '' if v is None else str(v).strip()
def norm(v): return unicodedata.normalize('NFKC',txt(v))
def num(v):
    try: return not isinstance(v,bool) and math.isfinite(float(v))
    except (ValueError,TypeError): return False

def rgb(wb,c):
    if c.fill.patternType!='solid': return ''
    x=c.fill.fgColor
    try:
        if x.type=='rgb': h=x.rgb[-6:]
        elif x.type=='indexed': h=COLOR_INDEX[x.indexed][-6:]
        elif x.type=='theme':
            ns={'a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
            scheme=ET.fromstring(wb.loaded_theme).find('.//a:clrScheme',ns)
            key=['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'][x.theme]
            v=list(scheme.find('a:'+key,ns))[0];h=v.get('lastClr') or v.get('val')
        else:return ''
        rr,gg,bb=[int(h[i:i+2],16)/255 for i in (0,2,4)]
        hue,l,s=colorsys.rgb_to_hls(rr,gg,bb);t=x.tint or 0
        l=l*(1+t) if t<0 else l*(1-t)+t
        return '#'+''.join(f'{round(v*255):02X}' for v in colorsys.hls_to_rgb(hue,l,s))
    except (ValueError,TypeError,IndexError,AttributeError): return ''

def parse_label(lines):
    out={k:'' for k in FIELDS}; lines=[txt(x) for x in lines]
    if not any(lines):return out
    out['reagent']=lines[0] if len(lines)>=1 else ''
    out['toxin']=norm(lines[1]) if len(lines)>=2 else ''
    toxin_alias={'YJ':'YJ毒','YH':'YH毒','JH':'JH毒','FS':'FS毒','眼镜蛇':'YJ毒','眼镜蛇毒':'YJ毒','银环蛇':'YH毒','银环蛇毒':'YH毒','金环蛇':'JH毒','金环蛇毒':'JH毒','蝮蛇':'FS毒','蝮蛇毒':'FS毒'}
    out['toxin']=toxin_alias.get(out['toxin'].upper(),out['toxin'])
    out['sample_id']=lines[2] if len(lines)>=3 else ''
    name=norm(out['sample_id']); n=name.replace(' ','')
    if '空白血清' in n: t='blank_serum'
    elif '培养基' in n: t='medium'
    elif '血清' in n: t='serum'
    else:t='cell' if name else ''
    out['sample_type']=t
    d=re.search(r'(\d+)\s*[xX×倍]',n) or re.search(r'\((\d+)\)$',n)
    if not d and t=='blank_serum': d=re.search(r'血清(\d+)$',n)
    if d:out['dilution']=d.group(1)
    elif '原倍' in n:out['dilution']='1'
    if t=='serum':
        m=re.search(r'(?:^|血清)(\d+)(?:-\d+)?(?:号|血清|\()',n)
        if m:out['mouse_id']='M'+m.group(1)
    # v0.1 visual export / optional fourth line explicit type and mouse
    if len(lines)>=4:
        for word,k in [('空白血清','blank_serum'),('培养基','medium'),('血清','serum'),('细胞','cell')]:
            if word in lines[3] or lines[3]==k:out['sample_type']=k;break
        m=re.search(r'\bM(\d+)\b',' '.join(lines[3:]),re.I)
        if m:out['mouse_id']='M'+m.group(1)
        if len(lines)>=6 and lines[5].isdigit():out['dilution']=lines[5]
    return out

def scan(data, mode):
    wb=load_workbook(BytesIO(data),data_only=True);found=[];warnings=[]
    for ws in wb:
        before=len(found)
        for row in ws.iter_rows():
            for c in row:
                if c.column<2 or txt(c.value)!='1' or not all(txt(ws.cell(c.row,c.column+j).value)==str(j+1) for j in range(12)):continue
                # Find A-H in order, allowing merged/variable-height layout rows.
                positions=[]; last=c.row
                for letter in 'ABCDEFGH':
                    candidates=[i for i in range(last+1,min(last+5,ws.max_row+1)) if txt(ws.cell(i,c.column-1).value).upper()==letter]
                    if not candidates:break
                    last=candidates[0];positions.append(last)
                if len(positions)!=8 or positions[0]!=c.row+1:continue
                cells=[ws.cell(r,c.column+j) for r in positions for j in range(12)]
                vals=[v.value for v in cells if v.value is not None and txt(v.value)]
                if not vals:continue
                is_od=all(num(v) for v in vals) and all(b-a==1 for a,b in zip(positions,positions[1:]))
                if (mode=='od')!=is_od:continue
                if not is_od and not any('毒' in txt(v) or '\n' in txt(v) or '培养基' in txt(v) for v in vals) and not any('毒' in txt(ws.cell(r+1,c.column+j).value) for r in positions for j in range(12)):continue
                title=' '.join(txt(ws.cell(i,j).value) for i in range(max(1,c.row-2),c.row) for j in range(max(1,c.column-1),c.column+12))
                header=txt(ws.cell(c.row,c.column-1).value); mm=re.findall(r'(\d{3})\s*nm',header or title,re.I);wave=mm[-1] if mm else ''
                loc=f'{ws.title}!{c.coordinate}'; rows=[]
                for i,cell in enumerate(cells):
                    well=WELLS[i]
                    if is_od:
                        rows.append({'well':well,'od':txt(cell.value),'od_source':f'{ws.title}!{cell.coordinate}'})
                    else:
                        ri=i//12;stop=positions[ri+1] if ri<7 else positions[ri]+3
                        raw=txt(cell.value); lines=raw.splitlines() if '\n' in raw else [txt(ws.cell(k,cell.column).value) for k in range(cell.row,min(stop,cell.row+3))]
                        # single-row layout: one multiline cell or empty; do not read next plate row
                        if ri==7 and all(b-a==1 for a,b in zip(positions,positions[1:])):lines=raw.splitlines()
                        color=rgb(wb,cell); r=parse_label(lines)
                        # Explicit blood-titer title and structured serum ID, not arbitrary cell ID.
                        if '血清效价' in title and r['sample_type']=='cell':
                            m=re.fullmatch(r'(\d+)-\d+\s+(\d+)',norm(r['sample_id']))
                            if m:r.update(sample_type='serum',mouse_id='M'+m.group(1),dilution=m.group(2))
                        # A single explicit mouse in a plate title is a candidate, unless serum panel.
                        mice=re.findall(r'(?<![\d-])(\d+)号鼠',title)
                        # Titles do not determine mouse identity; use confirmed color mapping instead.
                        r.update(well=well,plate=ws.title,wavelength='',raw_label='\n'.join(lines).strip(),source_color=color,layout_source=f'{ws.title}!{cell.coordinate}')
                        rows.append(r)
                found.append({'sheet':ws.title,'location':loc,'wave':wave,'count':len(vals),'rows':rows,'label':f'{loc}'+(f' · {wave} nm' if wave else '')+f' · {len(vals)} 个非空孔'})
        if len(found)==before:warnings.append(f'{ws.title}：未识别到完整{ "OD" if mode=="od" else "排版"}矩阵')
    return {'candidates':found,'warnings':warnings}
