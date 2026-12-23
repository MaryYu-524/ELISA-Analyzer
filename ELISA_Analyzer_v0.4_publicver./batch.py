"""Match full matrices by sheet name and wavelength; never match by ordinal."""
from excel_import import scan
from engine import SOURCE_MOUSE
from collections import Counter

def combine(layouts, ods, scope, fallback_wave=''):
    if not scope.strip(): raise ValueError('请填写实验批次')
    counts=Counter(c['sheet'] for c in layouts)
    lookup={c['sheet']:c for c in layouts if counts[c['sheet']]==1}
    pairs=Counter((c['sheet'],c['wave'] or fallback_wave) for c in ods)
    rows=[]; warnings=[]; used=set()
    for od in ods:
        sheet=od['sheet']; wave=od['wave'] or fallback_wave
        if sheet not in lookup or not wave or pairs[sheet,wave]!=1:
            warnings.append(f"{od['location']}：排版或波长不唯一/缺失，未配对");continue
        l=lookup[sheet]
        if l['wave'] and l['wave']!=wave:
            warnings.append(f'{sheet}：波长冲突，未配对');continue
        used.add(sheet); data={x['well']:x for x in od['rows']}
        for x in l['rows']:
            y={**x,**data[x['well']], 'plate':sheet,'wavelength':wave}
            if any(y.get(k) for k in ('sample_type','sample_id','od','reagent','toxin')): y['control_scope']=scope
            rows.append(y)
    for l in layouts:
        if l['sheet'] not in used:warnings.append(f"{l['location']}：无唯一匹配OD，未导入")
    return {'rows':rows,'warnings':warnings,'pairs':len({(r['plate'],r['wavelength']) for r in rows})}
