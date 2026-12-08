"""Accumulative history mappings and per-import differences, stored atomically."""
import copy
import json
from datetime import datetime, timezone, timedelta
from threading import RLock
from pathlib import Path
from bom_tool import norm, footprint_key

_LOCK = RLock()

def mapping_key(d):
    return (norm(d.get('part')),footprint_key(d.get('footprint')),norm(d.get('code')))

def grouped_records(rows):
    records={}
    for d in rows:
        key=mapping_key(d)
        if key not in records:
            records[key]=copy.deepcopy(d)
        else:
            record=records[key]
            record.setdefault('_sources',[]).extend(copy.deepcopy(d.get('_sources',[])))
            record.setdefault('_variants',[]).append(copy.deepcopy({k:v for k,v in d.items() if k not in ('_sources','_variants')}))
            record['_variants'].extend(copy.deepcopy(d.get('_variants',[])))
    return records

def load(folder):
    folder=Path(folder)
    target=folder/'history_store.json'
    if target.exists():return json.loads(target.read_text(encoding='utf-8'))
    old=folder/'history.json'
    return {'records':json.loads(old.read_text(encoding='utf-8')) if old.exists() else [],'imports':[]}

def write(folder, data):
    folder=Path(folder);folder.mkdir(parents=True,exist_ok=True)
    target=folder/'history_store.new'
    target.write_text(json.dumps(data,ensure_ascii=False,default=str,indent=2),encoding='utf-8')
    target.replace(folder/'history_store.json')

def import_rows(folder, rows, filename, library_report=None):
    with _LOCK:
        return _import_rows(folder, rows, filename, library_report)

def _import_rows(folder, rows, filename, library_report=None):
    db=load(folder)
    records=grouped_records(db['records'])
    # Session audit is append-only, even when a whole file is imported again.
    event={'id':len(db['imports'])+1,'file':filename,'time':datetime.now(timezone(timedelta(hours=8))).isoformat(timespec='seconds'),'added':0,'duplicates':0,'conflicts':0,'description_changed':0,'changes':[]}
    if library_report is not None:event['library']=copy.deepcopy(library_report)
    incoming={}
    for d in rows:
        key=mapping_key(d)
        incoming.setdefault(key,[]).append(d)
    codes={}
    for key,d in list(records.items())+[(k,v[0]) for k,v in incoming.items()]:
        codes.setdefault(key[:2],{})[key[2]]=d['code']
    for key,entries in incoming.items():
        before=[code for k,code in codes[key[:2]].items() if k!=key[2]]
        existed=key in records
        previous_descriptions=list(dict.fromkeys([records[key].get('description') or '']+[s.get('description') or '' for s in records[key].get('_sources',[])]+[s.get('description') or '' for s in records[key].get('_variants',[])])) if existed else []
        description_changed=existed and any(norm(d.get('description')) not in {norm(v) for v in previous_descriptions} for d in entries)
        event['description_changed']+=int(description_changed)
        event['duplicates']+=len(entries) if existed else len(entries)-1
        if not existed:event['added']+=1;records[key]=copy.deepcopy(entries[0])
        if before:event['conflicts']+=1
        record=records[key];record.setdefault('_sources',[])
        for d in entries:
            source={'import_id':event['id'],'file':filename,'sheet':d.get('_sheet'),'row':d.get('_row'),'part':d.get('part'),'footprint':d.get('footprint'),'description':d.get('description'),'time':event['time']}
            record['_sources'].append(source)
        event['changes'].append({'part':entries[0].get('part'),'footprint':entries[0].get('footprint'),'code':entries[0].get('code'),'description':entries[0].get('description'),'result':'已存在' if existed else '新增','description_changed':description_changed,'previous_descriptions':previous_descriptions,'other_codes':before,'sources':[{'sheet':d.get('_sheet'),'row':d.get('_row'),'footprint':d.get('footprint'),'description':d.get('description')} for d in entries],'source_rows':[d.get('_row') for d in entries]})
    db['records']=list(records.values());db['imports'].append(event);write(folder,db)
    return event

def info(folder):
    db=load(folder);keys={}
    for d in db['records']:keys.setdefault(mapping_key(d)[:2],set()).add(norm(d.get('code')))
    return {'count':len(grouped_records(db['records'])),'conflicts':sum(len(v)>1 for v in keys.values()),'imports':db['imports']}

def clear(folder):
    with _LOCK:
        write(folder,{'records':[],'imports':[]})
