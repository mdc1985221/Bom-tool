"""Supplement the user's master from explicitly confirmed historical BOMs."""
import copy
from collections import defaultdict
import openpyxl
from bom_tool import FIELDS, norm, text, spec_variants


def supplement_plan(library, incoming):
    existing=defaultdict(set);grouped=defaultdict(list)
    for d in library:existing[norm(d.get('code'))].add(norm(d.get('description')))
    for d in incoming:grouped[norm(d.get('code'))].append(d)
    report={'added':0,'existing':0,'conflicts':0,'skipped':0,'changes':[]}
    additions=[]
    for code,entries in grouped.items():
        if code in ('','na','n/a'):continue
        descriptions={norm(d.get('description')) for d in entries}
        valid_descriptions={d for d in descriptions if d not in ('','na','n/a')}
        item={k:text(entries[0].get(k)) for k in ('code','description','type','part','footprint')}
        if code in existing:
            if valid_descriptions and (len(existing[code])!=1 or not valid_descriptions.issubset(existing[code])):
                result='总表描述冲突，未覆盖';report['conflicts']+=1
            else:result='总表已有，保留';report['existing']+=1
        elif len(valid_descriptions)>1:
            result='本次同料号描述冲突，未加入';report['conflicts']+=1
        elif not valid_descriptions:
            result='缺少有效描述，未加入';report['skipped']+=1
        else:
            item=next({k:text(d.get(k)) for k in ('code','description','type','part','footprint')} for d in entries if norm(d.get('description')) in valid_descriptions)
            for key in ('part','footprint','type'):
                values=list(dict.fromkeys(v for d in entries for v in spec_variants(d.get(key))))
                item[key]=' / '.join(values)
            additions.append(item);report['added']+=1;result='已加入总表'
        report['changes'].append({**item,'result':result,'master_descriptions':sorted(existing.get(code,[])),
                                  'import_descriptions':list(dict.fromkeys(text(d.get('description')) for d in entries))})
    return additions,report


def append_to_workbook(source, target, additions):
    """Preserve the current workbook, add missing mapped columns and new materials."""
    w=openpyxl.load_workbook(source)
    try:
        selected=None
        for sheet in w:
            for rn,values in enumerate(sheet.iter_rows(max_row=40,values_only=True),1):
                mapping={}
                for c,value in enumerate(values,1):
                    for key,aliases in FIELDS.items():
                        if key not in mapping and norm(value) in {norm(a) for a in aliases}:mapping[key]=c
                if 'code' in mapping and 'description' in mapping:
                    selected=(sheet,rn,mapping);break
            if selected:break
        if not selected:raise ValueError('当前总表找不到料号和描述表头')
        sheet,header,mapping=selected
        labels={'type':'种类','part':'Part','footprint':'PCB footprint'}
        for key,label in labels.items():
            if key not in mapping:
                col=sheet.max_column+1;sheet.cell(header,col,label);mapping[key]=col
                sheet.cell(header,col)._style=copy.copy(sheet.cell(header,mapping['description'])._style)
                sheet.column_dimensions[openpyxl.utils.get_column_letter(col)].width=24
        last=sheet.max_row
        for i,d in enumerate(additions,last+1):
            if last>header:
                for c in range(1,sheet.max_column+1):sheet.cell(i,c)._style=copy.copy(sheet.cell(last,c)._style)
            for key,value in d.items():
                cell=sheet.cell(i,mapping[key],value)
                cell.data_type='s'
                if key=='code':cell.number_format='@'
        if sheet.auto_filter.ref:
            sheet.auto_filter.ref=f'A{header}:{openpyxl.utils.get_column_letter(sheet.max_column)}{sheet.max_row}'
        w.save(target)
    finally:w.close()
