"""Desktop BOM processing tool; never modifies imported files."""
import copy
import json
import re
import sys
from difflib import SequenceMatcher
from pathlib import Path
from dataclasses import dataclass, field
from collections import defaultdict
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

FIELDS = {
    'item': ['item', '序号', '项次', 'no'],
    'code': ['part number', '物料编码', '料号', '物料编号', '编码'],
    'type': ['part type', '种类', '物料类别', '类型', '名称'],
    'description': ['description', '物料描述', '描述', '规格描述', '品名规格'],
    'quantity': ['quantity', 'qty', '用量', '数量', '单机用量'],
    'refs': ['reference', 'references', '位号', '位号列表', '位置'],
    'part': ['part', 'value', '参数', '元件值', '值'],
    'footprint': ['pcb footprint', '封装名称', '封装', 'footprint'],
}
LABELS = dict(zip(FIELDS, ['序号','料号','类型','描述','用量','位号','Part','PCB footprint']))

def text(v):
    return '' if v is None else str(v).strip()

def norm(v):
    import unicodedata
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', text(v))).lower()

def spec_variants(v):
    # Accept legacy delimiters and compact RC alternatives. A slash before
    # voltage/tolerance (10uF/25V, 10K/1%) remains part of one specification.
    parts=[s.strip() for s in re.split(r'\s*\|\s*|\s+/\s+',text(v)) if s.strip()]
    out=[]
    for part in parts:
        # NC/10K is a single non-populated specification, not two variants.
        if re.search(r'(?<![a-z0-9])nc(?![a-z0-9])',part,re.I):out.append(part)
        else:out.extend(s.strip() for s in re.split(r'/(?=\s*\d+(?:\.\d+)?(?:uf|nf|pf|ohm|kohm|mohm|[rkm])(?:\b|_))',part,flags=re.I) if s.strip())
    return out

def refs(v):
    return [x.upper() for x in re.split(r'[,，;；\s]+', text(v)) if x]

PACKAGE_SIZES='01005|0201|0402|0603|0805|1206|1210|1812|2010|2512'

def footprint_key(v):
    """Only explicit resistor aliases are equivalent; special suffixes stay exact."""
    value=norm(v)
    m=re.fullmatch(r'(?:(?:sr|r)('+PACKAGE_SIZES+r')|('+PACKAGE_SIZES+r')r)',value)
    return 'r'+(m[1] or m[2]) if m else value

def resistor_footprint(v):
    return bool(re.fullmatch(r'r('+PACKAGE_SIZES+r')',footprint_key(v)))

def package(v):
    m = re.search(r'(?<!\d)('+PACKAGE_SIZES+r')(?!\d)', norm(v))
    return m[1] if m else ''

def fpc_specs(v):
    """Extract explicit pin count/pitch only; suffixes are not orientation proof."""
    s=norm(v)
    if 'fpc' not in s:return None
    pins=re.findall(r'(?<![a-z0-9.])(\d+)(?:pins?|p)(?![a-z0-9])',s)
    pitches=re.findall(r'(?<![a-z0-9.])(0[._]\d+)(?:mm|s|p)?(?![a-z0-9])',s)
    if len(set(pins))!=1 or len(set(pitches))!=1:return None
    return int(pins[0]),float(pitches[0].replace('_','.'))

def scalar(v, kind):
    import unicodedata
    s = unicodedata.normalize('NFKC',text(v)).lower().replace('µ','u').replace('μ','u').replace('ω','ohm')
    if kind=='R':
        s=re.sub(r'(?<![a-z0-9])o(?=(?:\.\d+)?r(?![a-z0-9]))','0',s)
    units = {'R':'rkm','C':'pnu'}
    factors = {'R': {'k':1e3,'m':1e6}, 'C': {'n':1e3,'u':1e6}}
    if kind in units:
        m = re.search(r'(?<![a-z0-9.])(\d+)(['+units[kind]+r'])(\d+)(?:f|ohm)?(?![a-z0-9])',s)
        if m: return float(m[1]+'.'+m[3])*factors[kind].get(m[2],1)
    if kind=='V':
        # ORCAD decimal voltage notation: ..._02_6_3V means 6.3 V.
        # Restrict the fractional part to one digit so ..._02_25V stays 25 V.
        s=re.sub(r'(?<![a-z0-9.])((?!0\d)\d+)_([0-9])(?=\s*v(?![a-z0-9]))',r'\1.\2',s)
        m=re.search(r'(?<![a-z0-9.])(\d+(?:\.\d+)?)\s*(kv|mv|v)(?![a-z0-9])',s)
        return float(m[1])*{'kv':1000,'mv':.001,'v':1}[m[2]] if m else None
    u = {'R':r'kohm|mohm|ohm|r|k|m', 'C':r'uf|nf|pf|u|n|p', '%':'%'}[kind]
    m = re.search(r'(?<![a-z0-9.])(\d+(?:\.\d+)?)\s*('+u+r')(?![a-z0-9])', s)
    if m: return float(m[1])*factors.get(kind,{}).get(m[2][0],1)
    if kind=='%':
        m=re.search(r'(?:±|\+/-)\s*(\d+(?:\.\d+)?)',s)
        if m:return float(m[1])
    if kind=='R' and re.fullmatch(r'\d+(?:\.\d+)?',s): return float(s)

def same(a,b):
    return abs(a-b) <= max(abs(a),abs(b),1)*1e-9

def kind_of(row):
    rr=refs(row.get('refs'))
    if rr and all(re.fullmatch(r'R\d+',r) for r in rr): return 'R'
    if rr and all(re.fullmatch(r'C\d+',r) for r in rr): return 'C'
    return ''

def testpoint_refs(rr):
    return bool(rr) and all(re.fullmatch(r'(?:GND\d*|[+-]?\d+(?:\.\d+)?V\d*|TPC?\d*)',r) for r in rr)

def mechanical_filter(row):
    """Only exclude whole rows supported by both footprint and all references."""
    rr=refs(row.get('refs'))
    if not rr:return ''
    fp=norm(row.get('footprint'))
    part=norm(row.get('part'))
    if re.fullmatch(r'(?:tp|tpc|test|testpad|testpoint)\d*',fp):
        if all(re.fullmatch(r'TP(?:C)?\d+',r) for r in rr) and re.fullmatch(r'(?:tp|tpc|test|testpad|testpoint)\d*',part):
            return '测试点'
        if fp=='tpc' and testpoint_refs(rr) and re.fullmatch(r'(?:gnd\d*|[+-]?\d+(?:\.\d+)?v\d*|tp|tpc|testpad)',part):
            return '电源测试点'
    if all(re.fullmatch(r'(?:H|MH|HOLE)\d+',r) for r in rr) and re.fullmatch(r'hole\d*',part) and re.fullmatch(r'hole\d+(?:x\d+)?(?:-c\d+x\d+|cir\d+)?',fp):
        return '螺丝孔'
    return ''

def material_type(source, chosen):
    """Use a real master type first. A resistor footprint is not a part type."""
    master=text(chosen.get('type'))
    original=text(source.get('type'))
    def usable(value):
        return norm(value) not in ('','na','n/a','-') and not resistor_footprint(value)
    if usable(master):return master
    if kind_of(source)=='R' and re.match(r'^(?:贴片)?电阻-',text(chosen.get('description'))) and resistor_footprint(source.get('footprint')) and package(source.get('footprint'))==package(chosen.get('description')):
        return original if usable(original) and '电阻' in original else '贴片电阻'
    return master or original

def short_chip_match(row,d):
    model=norm(row.get('part'))
    fp=norm(row.get('footprint'))
    return (re.fullmatch(r'[a-z]+\d{3,}[a-z0-9]*',model) and fp
            and norm(d.get('footprint'))==fp
            and norm(d.get('part')).startswith(model+'-'+fp+'-')
            and norm(d.get('description')).startswith('芯片-'+model+'-'+fp+'-')
            and norm(row.get('description'))==norm(d.get('description')))

def source_conflicts(row,master):
    """One conflict check for original codes, automatic matches and history."""
    desc=text(master.get('description'))
    fp=footprint_key(row.get('footprint'))
    target=footprint_key(master.get('footprint'))
    kind=kind_of(row)
    if kind:
        bad=compare(row,desc)[0]
        if (kind=='R' and '电容' in desc) or (kind=='C' and '电阻' in desc):
            bad.append('阻容类型冲突')
        if package(fp) and package(target) and package(fp)!=package(target):
            bad.append(f'总表封装不同：{target}')
        return bad
    bad=[]
    part=norm(row.get('part'))
    if fp and target and fp!=target and not (set((fp,target))=={'sot23','sot23-3'} and re.fullmatch(r'Q\d+',text(row.get('refs')).split(',')[0],re.I)):
        bad.append(f'封装不同：{fp} / {target}')
    model=re.match(r'^(?:芯片|三极管|[pn]-mos管|mos管|电池|光耦|tvs管|肖特基二极管|tvs保护管|esd保护器件|esd保护管)-([a-z0-9]+)',norm(desc))
    if model and part and re.search(r'\d',model[1]):
        tokens=re.findall('[a-z0-9]+',part)
        if model[1] not in tokens:
            bad.append(f'型号不同：{part} / {model[1]}')
    if 'fpc' in part:
        pins=lambda v:re.search(r'(?<!\d)(\d+)(?:pins?|p)(?![a-z0-9])',norm(v))
        a,b=pins(part),pins(desc)
        if a and b and a[1]!=b[1]:bad.append(f'FPC针数不同：{a[1]} / {b[1]}')
    return bad

def filter_reason(row):
    mechanical=mechanical_filter(row)
    if mechanical:return mechanical
    reasons=[]
    if re.search(r'(?<![A-Z0-9])(NC|DNP|DNI|NOFIT)(?![A-Z0-9])',text(row.get('part')).upper()): reasons.append('NC/DNP')
    if re.search(r'(?<![A-Z0-9])(TP|TPC|HOLE|MARK|FID|FIDUCIAL|MH)\d*(?![A-Z0-9])',text(row.get('footprint')).upper()): reasons.append('测试/孔/标记封装')
    if any(re.fullmatch(r'(TP|TPC|HOLE|MARK|FID|MH)\d*',r) for r in refs(row.get('refs'))): reasons.append('测试/孔/标记位号（核对整行）')
    return '；'.join(reasons)

def explicit_nc(row):
    """Only a standalone NC on every Part variant can auto-confirm exclusion."""
    import unicodedata
    part=unicodedata.normalize('NFKC',text(row.get('part'))).upper()
    # Spaces around a leading NC slash do not separate two part variants.
    parts=spec_variants(re.sub(r'^NC\s*/\s*','NC/',part))
    if not parts:return False
    if not all(re.search(r'(?<![A-Z0-9])NC(?![A-Z0-9])',p) for p in parts):return False
    rr=refs(row.get('refs'))
    if testpoint_refs(rr):return True
    markers=[bool(re.fullmatch(r'(TP|TPC|HOLE|MARK|FID|MH)\d*',r)) for r in rr]
    return not (any(markers) and not all(markers))

def compare(row, desc):
    """Returns explicit conflicts and unverified required fields."""
    kind=kind_of(row)
    if not kind:
        return [], ['非阻容需人工确认']
    bad=[]; missing=[]
    for k,label in [(kind,'阻值' if kind=='R' else '容量'),('%','精度')]+([('V','耐压')] if kind=='C' else []):
        a=scalar(row.get('part'),k); b=scalar(desc,k)
        if a is None:
            if k==kind: missing.append(label+'无法解析')
            continue
        if b is None: missing.append(label+'描述缺失')
        elif not same(a,b): bad.append(f'{label}: Part={a:g} / 描述={b:g}')
    a=package(row.get('footprint')); b=package(desc)
    if kind=='C' and resistor_footprint(row.get('footprint')):
        bad.append('封装类型冲突：电容位号使用了电阻封装')
    if not a: missing.append('封装未确认')
    elif not b:
        key=footprint_key(row.get('footprint')).upper() if kind=='R' and resistor_footprint(row.get('footprint')) else a
        missing.append(f'已识别{key}，描述缺少封装')
    elif a!=b: bad.append(f'封装: {a} / {b}')
    return bad,missing

ORCAD_COLUMNS=('item','code','type','description','quantity','refs','part','footprint')

def headerless_orcad(sheet):
    """Accept only the fixed eight-column Capture layout, including row one."""
    rows=[]
    for n,values in enumerate(sheet.values,1):
        if not any(map(text,values)):continue
        if len(values)<8 or any(map(text,values[8:])):return []
        d=dict(zip(ORCAD_COLUMNS,values))
        if not all(text(d[k]) for k in ('refs','part','footprint')):return []
        if not all(re.fullmatch(r'[1-9]\d*(?:\.0+)?',text(d[k])) for k in ('item','quantity')):return []
        rr=refs(d['refs'])
        if not rr or not all(re.fullmatch(r'(?:[A-Z][A-Z0-9_.-]*\d[A-Z0-9_.-]*|\d+(?:\.\d+)?V)',ref) for ref in rr):return []
        rows.append(dict(d,_row=n,_sheet=sheet.title,_headerless=True))
    return rows

def read_table(path, required):
    w=openpyxl.load_workbook(path,read_only=True,data_only=True)
    try:
        for s in w:
            for rn,row in enumerate(s.iter_rows(max_row=40,values_only=True),1):
                mapping={}
                for c,v in enumerate(row):
                    for key,aliases in FIELDS.items():
                        if norm(v) in [norm(a) for a in aliases] and key not in mapping: mapping[key]=c
                if all(k in mapping for k in required):
                    out=[]
                    for n,values in enumerate(s.iter_rows(min_row=rn+1,values_only=True),rn+1):
                        d={k: values[c] if c<len(values) else None for k,c in mapping.items()}
                        if required!=('code','description'):
                            for key in ('code','type','description'):d.setdefault(key,'')
                        if all(not text(v) for v in d.values()): continue
                        # ORCAD exports may retain item numbers, zero quantity or
                        # formatting on otherwise empty rows. They are not parts.
                        if required!=('code','description') and not any(
                            text(d.get(k)) for k in ('code','description','part','footprint','refs')
                        ):continue
                        if required==('code','description') and not text(d.get('code')): continue
                        d['_row']=n;d['_sheet']=s.title
                        out.append(d)
                    return out
        if set(required)=={'part','footprint','quantity','refs'}:
            matches=[rows for sheet in w if (rows:=headerless_orcad(sheet))]
            if len(matches)==1:return matches[0]
            if matches:raise ValueError('多个工作表符合无表头格式，请只保留要导入的工作表或补上表头。')
            raise ValueError('找不到必要表头。无表头时请按 8 列排列：Item、Part number、Part Type、Description、Quantity、Reference、Value、PCB footprint。请检查序号、用量、位号、值和封装。')
        raise ValueError('找不到必要表头：'+','.join(LABELS[k] for k in required))
    finally: w.close()

@dataclass
class Result:
    original: dict
    output: dict
    excluded: bool = False
    filter: str = ''
    status: str = ''
    reason: str = ''
    candidates: list = field(default_factory=list)
    filter_confirmed: bool = False
    filter_auto: bool = False
    review_confirmed: bool = False
    library_status: str = ''
    standard_description: str = ''
    part_status: str = ''
    part_details: list = field(default_factory=list)
    standard_part_status: str = ''
    standard_part_details: list = field(default_factory=list)
    resolution: str = ''
    selection_made: bool = False
    selected_part_status: str = ''
    selected_part_details: list = field(default_factory=list)

class Engine:
    def __init__(self, library, history=None, manual=None):
        self.manual=defaultdict(list)
        for record in manual or []:
            self.manual[norm(record[0]),footprint_key(record[1])].append(record)
        self.library=library;self.codes=defaultdict(list);self.rc=defaultdict(list)
        self.history=defaultdict(set)
        self.fpc_history=defaultdict(set)
        for d in history or []:
            key=(norm(d.get('part')),footprint_key(d.get('footprint')))
            if all(key) and norm(d.get('code')) not in ('','na','n/a'):
                self.history[key].add(norm(d['code']))
                specs=fpc_specs(d.get('part'))
                if specs:self.fpc_history[(specs,footprint_key(d.get('footprint')))].add(norm(d['code']))
        for d in library:
            code=norm(d.get('code'))
            if not code or code in ('na','n/a'): continue
            self.codes[code].append(d)
            for kind in ['R','C']:
                label=text(d.get('type'))+' '+text(d.get('description'))
                if kind=='R' and '电阻' not in label:continue
                if kind=='C' and '电容' not in label:continue
                val=scalar(d.get('description'),kind);p=package(d.get('description'))
                if val is not None and p:self.rc[(kind,p)].append((val,d))

    def process(self,rows):
        return [self.check(r) for r in rows]

    def select(self, result, code):
        if norm(code)=='na':
            result.output.update(code='NA',description='NA')
            result.status='未匹配'
            result.selected_part_status='未选择物料'
            result.selected_part_details=[]
        else:
            matches=self.codes.get(norm(code),[])
            if not matches or len({norm(d.get('description')) for d in matches})!=1:
                raise ValueError('料号不存在或总表同料号描述有冲突')
            chosen=matches[0]
            result.output.update(code=chosen['code'],description=chosen['description'])
            result.output['type']=material_type(result.original,chosen)
            bad=source_conflicts(result.original,chosen)
            missing=compare(result.original,chosen['description'])[1]
            result.selected_part_status='参数冲突' if bad else '无法完整核对' if missing else '可检查参数一致'
            result.selected_part_details=bad+missing
            result.status='人工确认'
        result.selection_made=True
        result.review_confirmed=False
        result.reason+='；人工指定：'+code
        result.resolution='人工指定料号：'+code+'，采用总表标准描述' if norm(code)!='na' else '人工指定为NA'

    def search(self, query, limit=40):
        tokens=[norm(x) for x in re.split(r'\s+',text(query)) if norm(x)]
        if not tokens:return {'items':[],'total':0}
        # Expand common category words only for search, never for automatic matching.
        synonyms={'led':['led','发光二极管','发光管'],'电阻':['电阻','resistor'],
                  '电容':['电容','capacitor'],'green':['green','绿'],'red':['red','红'],
                  'white':['white','白'],'blue':['blue','蓝'],'磁珠':['磁珠','bead','ferrite']}
        found={}
        for d in self.library:
            code=text(d.get('code'))
            if not code or norm(code) in ('na','n/a'):continue
            fields=[norm(d.get(k)) for k in ('code','description','part','footprint','type')]
            score=0;approx=False
            for token in tokens:
                variants=synonyms.get(token,[token])
                matches=[(i,v) for i,f in enumerate(fields) for v in variants if v in f]
                if matches:
                    score+=max((150 if fields[i]==v else 80 if fields[i].startswith(v) else 50)+(30 if i==0 else 0) for i,v in matches)
                else:
                    ratio=max((SequenceMatcher(None,token,f).ratio() for f in fields if f),default=0)
                    if len(token)<4 or ratio<.68:break
                    score+=ratio*25;approx=True
            else:
                conflict=len({norm(x.get('description')) for x in self.codes[norm(code)]})!=1
                item={k:text(d.get(k)) for k in ('code','description','part','footprint','type')}
                item.update(score=score,approximate=approx,conflict=conflict)
                key=(norm(code),norm(d.get('description')))
                if key not in found or found[key]['score']<score:found[key]=item
        items=sorted(found.values(),key=lambda d:(-d['score'],d['code']))
        return {'items':items[:limit],'total':len(items)}

    def check(self,row,auto_nc=True):
        out=copy.deepcopy(row); reason=filter_reason(row)
        res=Result(copy.deepcopy(row),out,bool(reason),reason)
        auto_reason='NC不装' if explicit_nc(row) else mechanical_filter(row)
        if auto_nc and auto_reason:
            res.excluded=True;res.filter_confirmed=True;res.filter_auto=True
            res.filter=auto_reason+'，规则自动确认过滤'
            res.status='自动过滤'
            res.library_status=auto_reason+'，不参与核对'
            res.part_status=res.standard_part_status=auto_reason+'，跳过参数核对'
            res.resolution=auto_reason+'自动过滤，无需重复确认；可剔除过滤恢复'
            res.reason='不参与生产BOM合并，保留原始值及过滤记录'
            return res
        known=self.codes.get(norm(row.get('code')),[])
        descs={norm(d.get('description')) for d in known}
        res.standard_description='\n'.join(dict.fromkeys(text(d.get('description')) for d in known))
        res.library_status=('料号重复冲突' if len(descs)>1 else '料号未收录' if not known else '标准描述为空' if not next(iter(descs)) else '描述一致' if norm(row.get('description')) in descs else '描述不一致')
        original_bad,original_missing=compare(row,row.get('description'))
        res.part_status='参数冲突' if original_bad else '无法完整核对' if original_missing else '可检查参数一致'
        res.part_details=original_bad+original_missing
        if len(descs)==1 and known:
            sb,sm=compare(row,known[0].get('description'))
            res.standard_part_status='参数冲突' if sb else '无法完整核对' if sm else '可检查参数一致'
            res.standard_part_details=sb+sm
        else:res.standard_part_status='无唯一标准描述'
        audit=[]
        try:
            if float(row.get('quantity'))!=len(refs(row.get('refs'))):audit.append('用量与位号数量不一致，请核对；导出仍按原用量相加')
        except (ValueError,TypeError):audit.append('用量无效，导出前需修正原表')
        if len(descs)>1:audit.append('总表同料号描述冲突')
        elif not known:audit.append('原料号未收录')
        elif norm(row.get('description')) not in descs:audit.append('原料号与描述不一致')
        kind=kind_of(row)
        def conflicts(d):
            return source_conflicts(row,d)
        prior_conflicts=conflicts(known[0]) if len(descs)==1 and known else []
        if prior_conflicts:
            res.standard_part_status='参数冲突'
            res.standard_part_details=prior_conflicts
            audit.extend(prior_conflicts)
            if not kind:
                res.part_status='参数冲突'
                res.part_details=prior_conflicts
        candidates=[]
        short_codes=set()
        if kind:
            value=scalar(row.get('part'),kind);p=package(row.get('footprint'))
            if value is not None and p:
                for v,d in self.rc[(kind,p)]:
                    if not same(value,v):continue
                    bad,missing=compare(row,d.get('description'))
                    if not bad and not missing and len({norm(x.get('description')) for x in self.codes[norm(d.get('code'))]})==1:
                        candidates.append(d)
        else:
            part=norm(row.get('part'))
            fp=footprint_key(row.get('footprint'))
            for d in self.library:
                exact=part and fp and part==norm(d.get('part')) and fp==footprint_key(d.get('footprint'))
                if not exact and not short_chip_match(row,d):continue
                code=norm(d.get('code'))
                if code not in self.codes or len({norm(x.get('description')) for x in self.codes[code]})!=1:continue
                if not text(d.get('description')) or conflicts(d):continue
                if not exact:short_codes.add(code)
                candidates.append(d)
        candidates=[d for d in candidates if not conflicts(d)]
        unique={norm(d.get('code')):d for d in candidates}
        res.candidates=list(unique.values())
        current=unique.get(norm(row.get('code')))
        chosen=current or (res.candidates[0] if len(res.candidates)==1 else None)
        retained_unverified=False
        identity_text_matches=bool(len(descs)==1 and known and next(iter(descs)) and norm(row.get('description')) in descs)
        original_identity_matches=False
        if prior_conflicts:
            res.library_status=('描述一致，但' if identity_text_matches else '')+'Value/封装冲突，原料号不适用'
            audit.append('原料号与Value/封装存在明确冲突，不保留该料号')
        elif len(descs)==1 and known and next(iter(descs)):
            # Only use an incomplete original when no stronger match exists.
            if current or not unique or (kind and compare(row,known[0].get('description'))[1]):
                chosen=current=known[0]
                original_identity_matches=identity_text_matches
                retained_unverified=bool(compare(row,chosen.get('description'))[1]) if kind else not (original_identity_matches or unique)
        history_codes=self.history.get((norm(row.get('part')),footprint_key(row.get('footprint'))),set())
        history_used=False
        if not current and history_codes and norm(row.get('part')) and norm(row.get('footprint')):
            valid={}
            for code in sorted(history_codes):
                items=self.codes.get(code,[])
                if not items or not text(items[0].get('description')) or len({norm(d.get('description')) for d in items})!=1:continue
                d=items[0]
                problems=conflicts(d)
                if problems:
                    audit.append(f"历史料号{d['code']}已排除："+'，'.join(problems))
                    continue
                if kind and compare(row,d['description'])[1]:continue
                if unique and code not in unique:continue
                valid[code]=d
            if not unique:res.candidates=list(valid.values())
            if len(valid)==1 and (not unique or len(unique)>1):
                chosen=next(iter(valid.values()));history_used=True
        if kind and not chosen and not res.candidates:
            for v,d in self.rc.get((kind,package(row.get('footprint'))),[]):
                if value is not None and same(value,v):
                    bad=conflicts(d)
                    if bad:audit.append(f"排除{d['code']}："+'，'.join(bad))
        learned=self.manual.get((norm(row.get('part')),footprint_key(row.get('footprint'))))
        manual_note=''
        if learned:
            from manual_learning import policy, AUTO, ALIAS
            options={}
            reusable=set()
            for record in learned:
                code=norm(record[2])
                items=self.codes.get(code,[])
                if not items or len({norm(d.get('description')) for d in items})!=1:continue
                d=items[0]
                options[code]=d
                if tuple(map(norm,record[3:6]))!=tuple(norm(d.get(k)) for k in ('description','part','footprint')):continue
                mode=policy(row,d,record[6]==ALIAS)
                if mode in (AUTO,ALIAS) and mode==record[6]:reusable.add(code)
            if options:
                for d in res.candidates:options.setdefault(norm(d['code']),d)
                res.candidates=list(options.values())
                codes={norm(r[2]) for r in learned}
                if len(codes)==1 and codes==reusable and (not chosen or norm(chosen['code']) in codes):
                    chosen=options[next(iter(codes))]
                    retained_unverified=False
                    manual_note='命中总表「手动匹配」，已复核 Value、封装及标准描述'
                else:
                    manual_note='总表有手动选料记录，存在差异或多个料号，请复核'
                    chosen=None
                audit.append(manual_note)
        if chosen:
            out['code']=text(chosen.get('code'));out['description']=text(chosen.get('description'))
            out['type']=material_type(row,chosen)
            res.status='保留' if norm(out['code'])==norm(row.get('code')) and norm(out['description'])==norm(row.get('description')) else '已修正'
            res.resolution='原料号符合Part与封装，采用总表标准描述' if current else '按Part与封装检索总表，唯一匹配后更换料号和描述'
            if norm(out['code']) in short_codes:
                res.resolution='芯片短型号、完整封装及原描述与总表唯一相符，补全料号'
                audit.append(res.resolution)
            if retained_unverified:
                res.status='待确认'
                res.resolution='原料号在总表有效且未发现明确冲突，保留料号并采用标准描述；部分参数未验证，不代表完整匹配成功'
                audit.append('保留有效原料号，部分参数未验证')
            if norm(out['code'])==norm(row.get('code')):
                out['code']=row['code']
            if original_identity_matches:
                res.library_status='原料号核对通过（描述一致）'
                res.resolution='Value、封装无已知冲突，原料号与总表描述一致，保留原料号'
                if original_bad:
                    res.status='待确认'
                    audit.append('原料号核对通过；参数差异单独提示，未改动原料号')
                elif not kind:
                    res.part_status=res.standard_part_status='按原料号规则通过'
                    detail='原料号与唯一标准描述一致，自动保留；非阻容规格未逐项解析，无需重复确认'
                    res.part_details=[detail];res.standard_part_details=[detail]
                    res.resolution='原料号及描述已按总表规则核对通过，自动保留，无需重复确认'
                    if any(message.startswith('用量') for message in audit):
                        res.status='待确认'
                        res.resolution+='；用量异常仍需核查'
                elif res.part_details:
                    res.status='待确认'
                    audit.append('原料号核对通过；部分阻容参数未验证')
            elif history_used:
                res.status='已修正'
                res.resolution='历史确认BOM的Part+封装命中（按已定义的封装别名规则），料号经当前总表验证，采用当前标准描述'
                audit.append('采用历史确认映射；历史依据不代表总表未提供的规格已验证')
        else:
            # Different FPC Part names may describe the same pin count/pitch,
            # but do not establish latch/contact direction. Recommend only.
            specs=fpc_specs(row.get('part'))
            suggested=self.fpc_history.get((specs,footprint_key(row.get('footprint'))),set()) if specs else set()
            for code in sorted(suggested):
                items=self.codes.get(code,[])
                if items and len({norm(d.get('description')) for d in items})==1:
                    d=items[0]
                    if fpc_specs(d.get('description'))!=specs:continue
                    if norm(d['code']) not in {norm(x['code']) for x in res.candidates}:res.candidates.append(d)
            out['code']='NA';out['description']='NA'
            if not text(out.get('type')):out['type']='NA'
            res.status='待确认' if res.candidates else '未匹配'
            res.resolution=f'总表有{len(res.candidates)}个候选，无法唯一确定，料号与描述填NA' if res.candidates else '总表未找到可靠匹配，料号与描述填NA'
            if not res.candidates:
                rejected=[msg for msg in audit if msg.startswith(('排除','历史料号'))]
                if rejected:res.resolution+='；'+rejected[0]
            if kind=='R' and len(res.candidates)>1 and scalar(row.get('part'),'%') is None:
                tolerances={scalar(d.get('description'),'%') for d in res.candidates}
                if None not in tolerances and len(tolerances)>1:
                    options='、'.join(f'±{v:g}%' for v in sorted(tolerances))
                    res.resolution=f'阻值和封装匹配，Part未写精度（{options}），请选料。'+res.resolution
            if suggested and res.candidates:
                res.resolution='历史FPC针数、间距及完整封装一致，Part写法不同；已推荐候选，请确认翻盖/接触方向后选料'
            audit.append(f'匹配到{len(res.candidates)}个候选；未自动选料' if res.candidates else '无可靠匹配，料号和描述填写NA')
        if manual_note:res.resolution=manual_note
        bad,missing=compare(row,row.get('description'))
        audit+=bad+([] if original_identity_matches and not kind else missing)
        if kind:audit.append('仅校验主值/封装及Part明确给出的精度、耐压；功率/介质未验证')
        res.reason='；'.join(audit)
        return res

def merged(results):
    groups={};report=[];seen={}
    for i,res in enumerate(results):
        if res.excluded:continue
        d=copy.deepcopy(res.output)
        try:q=float(d.get('quantity'))
        except (ValueError,TypeError):raise ValueError(f'源行{d.get("_row")}用量不是有效数字')
        if q<0 or not __import__('math').isfinite(q):raise ValueError('用量必须是非负有限数字')
        rr=refs(d.get('refs'))
        if not rr:raise ValueError(f'源行{d.get("_row")}缺少位号，无法用位号公式计算用量；请补充原表位号后重新导入')
        if len(rr)!=len(set(rr)):raise ValueError(f'源行{d.get("_row")}位号重复')
        for ref in rr:
            if ref in seen:raise ValueError(f'位号 {ref} 在源行{seen[ref]}和{d.get("_row")}重复，请修正原表后导入')
            seen[ref]=d.get('_row')
        code=norm(d.get('code'))
        key=code if code not in ('','na','n/a') else f'NA:{i}'
        if key in groups:
            old=groups[key]
            if norm(old.get('description'))!=norm(d.get('description')):raise ValueError('同料号描述冲突，不允许合并')
            old['quantity']+=q;old['refs']+=rr
            for f in ('part','footprint'):
                vals=spec_variants(old.get(f))
                for value in spec_variants(d.get(f)):
                    if value not in vals:vals.append(value)
                old[f]=re.sub(r'\s*/\s*','/','/'.join(vals))
        else:
            d['quantity']=q;d['refs']=rr
            for f in ('part','footprint'):d[f]=re.sub(r'\s*/\s*','/','/'.join(dict.fromkeys(spec_variants(d.get(f)))))
            groups[key]=d
    for n,d in enumerate(groups.values(),1):
        d['item']=n;d['refs']=','.join(sorted(d['refs'],key=lambda x:[int(t) if t.isdigit() else t for t in re.split(r'(\d+)',x)]))
        report.append(d)
    return report

def template_info(path):
    w=openpyxl.load_workbook(path)
    info={s.title:[[text(c.value) for c in row] for row in s.iter_rows(max_row=min(s.max_row,40))] for s in w}
    w.close();return info

def output_sheet_name(sheet,product=None):
    name=text((product or {}).get('board')) or sheet
    if len(name)>31 or re.search(r'[\\/*?:\[\]\x00-\x1f]',name) or name.startswith("'") or name.endswith("'"):
        raise ValueError('PCB名称用于工作表标签，请限制为31字符，且不能包含 \\ / * ? : [ ] 或首尾单引号')
    if name.casefold() in ('处理记录','过滤记录','history'):
        raise ValueError('PCB名称与保留工作表名称冲突，请修改PCB名称')
    return name

def export_file(path,template,sheet,header,mapping,results,start=None,product=None):
    """Native template round-trip: preserve styles/merged headers/print setup."""
    data=merged(results)
    w=openpyxl.load_workbook(template);s=w[sheet]
    for other in list(w):
        if other != s:w.remove(other)
    s.title=output_sheet_name(sheet,product)
    first=start or header+1; width=s.max_column; old_last=s.max_row
    styles=[copy.copy(s.cell(first,c)._style) for c in range(1,width+1)]
    height=s.row_dimensions[first].height
    # Template contract: all rows below selected header are the data area.
    for rng in list(s.merged_cells.ranges):
        if rng.max_row>=first:s.unmerge_cells(str(rng))
    for row in s.iter_rows(min_row=first,max_row=max(old_last,first+len(data)-1)):
        for c in row:c.value=None
    if product and first==5 and header==2:
        for cell,value in {'B3':product.get('pcba','NA') or 'NA','D3':product.get('name',''), 'B4':product.get('pcb','NA') or 'NA','D4':product.get('board','')}.items():s[cell]=value
    for i,d in enumerate(data,first):
        s.row_dimensions[i].height=height
        for c in range(1,width+1):s.cell(i,c)._style=copy.copy(styles[c-1])
        for key,col in mapping.items():
            cell=s.cell(i,col,(i-header if first>header+1 else d.get(key,'')) if key=='item' else d.get(key,''))
            if isinstance(cell.value,str):cell.data_type='s'
            if key=='code':cell.number_format='@'
        if 'quantity' in mapping and 'refs' in mapping:
            ref=f'{openpyxl.utils.get_column_letter(mapping["refs"])}{i}'
            cell=s.cell(i,mapping['quantity'])
            cell.value=f'=IF({ref}="",0,(LEN({ref})-LEN(SUBSTITUTE({ref},",",""))+1)+LEN({ref})-LEN(SUBSTITUTE({ref},"，","")))'
            cell.number_format='0'
        # Long merged reference lists must remain visible in the production BOM.
        import math
        lines=1
        for key,col in mapping.items():
            if key not in ('refs','description','part','footprint'):continue
            cell=s.cell(i,col);value=text(cell.value)
            column_width=s.column_dimensions[cell.column_letter].width or 12
            units=sum(2 if ord(c)>255 else 1 for c in value)
            needed=max(1,math.ceil(units/max(column_width-2,4)))
            if needed>1:
                align=copy.copy(cell.alignment);align.wrap_text=True;cell.alignment=align
            lines=max(lines,needed)
        s.row_dimensions[i].height=min(409,max(height or 20,lines*15+6))
    last=max(first-1,first+len(data)-1)
    # Clearing values leaves template borders/fills and explicit row heights.
    # Remove the unused data rows themselves, including dimension-only rows.
    tail=max(s.max_row,max(s.row_dimensions,default=last))
    if tail>last:s.delete_rows(last+1,tail-last)
    for rn in list(s.row_dimensions):
        if rn>last:del s.row_dimensions[rn]
    s.auto_filter.ref=f'A{header}:{openpyxl.utils.get_column_letter(width)}{last}'
    s.print_area=f'A1:{openpyxl.utils.get_column_letter(width)}{last}'
    for title, headers, records in [
        ('处理记录',['源行','原料号','原描述','新料号','新描述','位号','状态','原因','总表核对结果','总表标准描述','Part与原描述核对','冲突或未验证项','Part与标准描述核对','标准描述核对详情','候选数','最终选料依据','当前选料核对','当前选料问题','人工核对已确认'],
         [[r.original.get('_row'),r.original.get('code'),r.original.get('description'),r.output.get('code'),r.output.get('description'),r.original.get('refs'),r.status,r.reason,r.library_status,r.standard_description,r.part_status,'；'.join(r.part_details),r.standard_part_status,'；'.join(r.standard_part_details),len(r.candidates),r.resolution,r.selected_part_status if r.selection_made else r.standard_part_status,'；'.join(r.selected_part_details if r.selection_made else r.standard_part_details),'是' if r.review_confirmed else '否'] for r in results if not r.excluded]),
        ('过滤记录',['源行','料号','描述','Part','PCB footprint','位号','用量','过滤原因'],
         [[r.original.get('_row'),r.original.get('code'),r.original.get('description'),r.original.get('part'),r.original.get('footprint'),r.original.get('refs'),r.original.get('quantity'),r.filter] for r in results if r.excluded])]:
        a=w.create_sheet(title);a.append(headers)
        for record in records:
            a.append(record)
            for c in a[a.max_row]:
                if isinstance(c.value,str):c.data_type='s'
        a.freeze_panes='A2';a.auto_filter.ref=a.dimensions
        for c in a[1]:c.fill=PatternFill('solid',fgColor='17365D');c.font=Font(color='FFFFFF',bold=True)
        for col in a.columns:a.column_dimensions[col[0].column_letter].width=25 if col[0].column not in (3,5,8) else 55
    from openpyxl.workbook.properties import CalcProperties
    for worksheet in w:
        for row in worksheet.iter_rows():
            for cell in row:
                font=copy.copy(cell.font)
                font.name='宋体'
                font.scheme=None
                cell.font=font
    w.calculation=CalcProperties(calcId=0,fullCalcOnLoad=True,forceFullCalc=True,calcMode='auto')
    w.save(path);w.close()
    return len(data)

