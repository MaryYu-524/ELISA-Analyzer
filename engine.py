"""Deterministic ELISA engine; no GUI or Excel dependency."""
from decimal import Decimal, InvalidOperation
from collections import defaultdict
import re
WELLS=[f'{r}{c}' for r in 'ABCDEFGH' for c in range(1,13)]
FIELDS=['plate','well','wavelength','reagent','toxin','sample_id','sample_type','mouse_id','dilution','control_scope','od']
TYPES={'cell','serum','medium','blank_serum'}
MOUSE_COLORS={'M1':'F5BFCB','M2':'B4E3E7','M3':'D4E7B7','M4':'F0D1A3','M5':'D5C7ED'}
POSITIVE_COLORS={'M1':'FF0000','M2':'258D89','M3':'63953E','M4':'C55A11','M5':'B8860B'}
OBSERVATION_COLORS={'M1':'FFB9B9','M2':'81D9D3','M3':'C9E4AC','M4':'F6CEA8','M5':'F4E3A0'}
SOURCE_MOUSE={'#FADBDF':'M1','#FADADE':'M1','#D4F4F2':'M2','#D2F4F2':'M2','#E3F2D9':'M3','#FCE6D5':'M4','#FFF2CA':'M5'}
def clean(x): return '' if x is None else str(x).strip()
def number(x):
    try:
        d=Decimal(clean(x)); return d if d.is_finite() else None
    except (InvalidOperation,ValueError): return None

def analyze(rows, observation=None, share_reagents=False, mouse_controls=False):
    """Scope must be explicit for cross-plate controls; replicate grouping stays within plate."""
    obs=number(observation) if observation not in ('',None) else None
    if observation not in ('',None) and (obs is None or not 0<=obs<=100): raise ValueError('观察比例必须为0–100或留空')
    result=[]; errors=[]; counts=defaultdict(int); ctrl=defaultdict(list); samples=defaultdict(list)
    for raw in rows:
        r={k:clean(raw.get(k)) for k in FIELDS}; r['well']=r['well'].upper(); r['mouse_id']=r['mouse_id'].upper()
        if number(r['wavelength']) is not None: r['wavelength']=format(number(r['wavelength']).normalize(),'f')
        if not any(r[k] for k in ('sample_id','sample_type','od','toxin','reagent','mouse_id','dilution','control_scope')): continue
        r['control_scope']=r['control_scope'] or r['plate']; r.update(status='待核验',mean_od=None,cutoff=None,ratio=None,n=None,reason='',control_wells='')
        result.append(r); counts[(r['plate'],r['well'],r['wavelength'])]+=1
    for r in result:
        reasons=[]; t=r['sample_type']; od=number(r['od']); wave=number(r['wavelength'])
        if not r['plate'] or r['well'] not in WELLS or wave is None or wave<=0: reasons.append('板号/孔位/波长无效')
        if counts[(r['plate'],r['well'],r['wavelength'])]>1: reasons.append('重复孔位记录')
        if t not in TYPES: reasons.append('样本类型未识别')
        if not r['toxin'] or not r['reagent']: reasons.append('缺少毒素或试剂')
        if t in ('cell','serum') and (not r['sample_id'] or not r['mouse_id']): reasons.append('缺少样本编号或鼠号')
        if t in ('serum','blank_serum') and (number(r['dilution']) is None or number(r['dilution'])<=0): reasons.append('血清稀释倍数缺失或无效')
        if r['dilution'] and (number(r['dilution']) is None or number(r['dilution'])<=0): reasons.append('稀释倍数无效')
        if od is None: reasons.append('OD缺失或非数字')
        if reasons: r['reason']='；'.join(reasons)
        r['_od']=od
        if t not in TYPES: continue
        # One control pool per scope/wavelength/toxin/reagent/control type; serum dilution must match.
        control_type='medium' if t in ('cell','medium') else 'blank_serum'
        dilution=str(number(r['dilution']).normalize()) if control_type=='blank_serum' and number(r['dilution']) is not None else ''
        key=(r['control_scope'],r['wavelength'],r['toxin'],'' if share_reagents else r['reagent'],control_type,dilution,r['mouse_id'] if mouse_controls and control_type=='medium' else '')
        if t in ('medium','blank_serum'): ctrl[key].append(r)
        else:
            sk=(key,r['plate'],r['reagent'],r['mouse_id'],r['sample_id'],r['dilution'],t)
            samples[sk].append(r)
    registry={}
    for key, group in ctrl.items():
        wells=', '.join(f"{r['plate']}:{r['well']}" for r in group)
        why=''
        if any(r['reason'] for r in group): why='对照孔存在无效记录'
        if len({r['dilution'] for r in group})>1 and key[4]=='medium': why='同一培养基池存在多个稀释标识，请拆分scope'
        avg=None if why else sum(r['_od'] for r in group)/len(group)
        if avg is not None and avg<=0: why='对照均值非正，无法判定'
        cutoff=None if why else avg*Decimal('2.1')
        registry[key]={'mouse_id':key[6],'scope':key[0],'wavelength':key[1],'toxin':key[2],'reagent':key[3] or '共享试剂','control_type':key[4],'dilution':key[5], 'wells':wells,'od_values':', '.join(r['od'] for r in group),'n':len(group),'mean_od':avg,'cutoff':cutoff,'reason':why or ('仅1个对照孔，请核验' if len(group)==1 else '')}
        for r in group: r.update(status='对照' if not why else '待核验',mean_od=avg,cutoff=cutoff,n=len(group),control_wells=wells,reason=r['reason'] or why)
    for sk, group in samples.items():
        pool=registry.get(sk[0]); why=''
        if mouse_controls and sk[0][6] and not pool:
            # Only an explicitly shared (unlabelled) pool is eligible as fallback.
            pool=registry.get(sk[0][:-1]+('',))
        if any(r['reason'] for r in group): why='复孔组存在无效记录'
        elif not pool or pool['cutoff'] is None: why='找不到有效匹配对照'
        avg=None if any(r['reason'] for r in group) else sum(r['_od'] for r in group)/len(group)
        cutoff=pool['cutoff'] if pool else None
        ratio=avg/cutoff if avg is not None and cutoff is not None else None
        status='待核验' if why else '阳性' if avg>=cutoff else '观察' if group[0]['sample_type']=='cell' and obs is not None and avg>=cutoff*obs/100 else '阴性'
        for r in group: r.update(status=status,mean_od=avg,cutoff=cutoff,ratio=ratio,n=len(group),control_wells=pool['wells'] if pool else '',reason=r['reason'] or why)
    for r in result:
        r.pop('_od',None)
        if r['status']=='待核验': errors.append(f"{r['plate']}:{r['well']} ({r['wavelength']} nm) {r['reason']}")
    # One row per actual replicate group; distinguish sample counts from well counts.
    summary=defaultdict(lambda: dict(samples=0,positive=0,negative=0,observation=0,pending=0,positive_wells=0,observation_wells=0))
    serum=[]
    for sk, group in samples.items():
        r=group[0]; key=(r['control_scope'],r['wavelength'],r['mouse_id'],r['toxin'])
        if r['sample_type']=='serum':
            serum.append(dict(scope=key[0],wavelength=key[1],mouse_id=key[2],toxin=key[3],reagent=r['reagent'],sample_id=r['sample_id'],dilution=r['dilution'],wells=', '.join(f"{x['plate']}:{x['well']}" for x in group),od_values=', '.join(x['od'] for x in group),n=len(group),mean_od=r['mean_od'],cutoff=r['cutoff'],status=r['status'],control_wells=r['control_wells'],reason=r['reason']))
        else:
            q=summary[key];q['samples']+=1;q[{'阳性':'positive','阴性':'negative','观察':'observation','待核验':'pending'}[r['status']]]+=1
            if r['status']=='阳性':q['positive_wells']+=len(group)
            if r['status']=='观察':q['observation_wells']+=len(group)
    cell_summary=[dict(scope=k[0],wavelength=k[1],mouse_id=k[2],toxin=k[3],**v) for k,v in summary.items()]
    for c in registry.values():
        c['applicable_mice']=', '.join(sorted({r['mouse_id'] for r in result if r['sample_type'] in ('cell','serum') and r['mouse_id'] and r['control_wells']==c['wells'] and r['wavelength']==c['wavelength'] and r['control_scope']==c['scope']}))
    observations=sorted((r.copy() for r in result if r['sample_type']=='cell' and r['status']=='观察'),key=lambda r:(-r['ratio'],r['plate'],r['wavelength'],WELLS.index(r['well'])))
    return {'observations':observations,'wells':result,'controls':list(registry.values()),'cell_summary':cell_summary,'serum':serum,'errors':errors,'settings':{'multiplier':'2.1','observation_pct':obs,'share_reagents':share_reagents,'mouse_controls':mouse_controls,'replicate_scope':'same plate and identical metadata'}}
