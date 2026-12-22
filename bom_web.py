"""Local-only browser UI for BOM processing. No cloud or external services."""
import base64
import json
import os
import secrets
import re
import sys
import threading
import webbrowser
import shutil
import history_store
import library_store
import manual_learning
import copy
import export_saver
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from bom_tool import Engine, read_table, template_info, export_file, merged, compare, norm, spec_variants, output_sheet_name, FIELDS, LABELS

TOKEN=secrets.token_urlsafe(32)
TMP=TemporaryDirectory(prefix='bom_workbench_')
STATE={'paths':{},'results':[]}
ASSETS=Path(getattr(sys,'_MEIPASS',Path(__file__).parent))
CONFIG_DIR=Path(os.environ.get('BOM_CONFIG_DIR', str((Path(sys.executable).parent if getattr(sys,'frozen',False) else Path(__file__).parent)/'用户配置')))
BUILTIN_NAMES={'library':'演示物料总表.xlsx','template':'通用生产BOM模板.xlsx'}
HISTORY_IMPORT_LOCK=threading.RLock()

def preferences():
    try:return json.loads((CONFIG_DIR/'settings.json').read_text(encoding='utf-8'))
    except (OSError,ValueError):return {}

def save_preferences(prefs):
    CONFIG_DIR.mkdir(parents=True,exist_ok=True)
    tmp=CONFIG_DIR/'settings.new'
    tmp.write_text(json.dumps(prefs,ensure_ascii=False,indent=2),encoding='utf-8')
    tmp.replace(CONFIG_DIR/'settings.json')

def remember(kind,path,name):
    prefs=preferences();CONFIG_DIR.mkdir(parents=True,exist_ok=True)
    filename=kind+'_'+secrets.token_hex(6)+'.xlsx'
    dest=CONFIG_DIR/filename;shutil.copyfile(path,dest)
    prefs[kind]={'file':filename,'name':name}
    if kind=='template':prefs.pop('template_config',None)
    save_preferences(prefs)
    return str(dest)

def template_payload(path):
    info=template_info(path);guesses={}
    for sheet,rows in info.items():
        for rn,row in enumerate(rows,1):
            mapping={k:i+1 for i,v in enumerate(row) for k,aliases in FIELDS.items() if norm(v) in [norm(a) for a in aliases]}
            if all(k in mapping for k in ['code','description','quantity','refs']):
                start=rn+1
                if len(rows)>rn+1 and norm(rows[rn][mapping.get('type',3)-1])=='pcba':start=rn+3
                guesses={'sheet':sheet,'header':rn,'start':start,'mapping':mapping};break
        if guesses:break
    return {'sheets':info,'guess':guesses}

def load_defaults():
    prefs=preferences();out={};warnings=[]
    for kind in ('library','template'):
        saved=prefs.get(kind,{})
        override=CONFIG_DIR/Path(saved.get('file','missing')).name
        path=override if saved and override.is_file() else ASSETS/'builtin'/(kind+'.xlsx')
        name=saved.get('name') if path==override else BUILTIN_NAMES[kind]+'（内置）'
        try:
            if kind=='library':
                rows=read_table(path,('code','description'))
                if not rows:raise ValueError('总表无数据')
                STATE['library']=rows;payload={'count':len(rows)}
            else:
                payload=template_payload(path)
                payload['config']=prefs.get('template_config')
            STATE['paths'][kind]=str(path)
            out[kind]={'name':name,**payload}
        except Exception as e:warnings.append(kind+': '+str(e))
    return {**out,'warnings':warnings}

def import_confirmed_history(rows, filename, master_rows=None):
    with HISTORY_IMPORT_LOCK:
        if not STATE.get('library') or 'library' not in STATE.get('paths',{}):
            load_defaults()
        if not STATE.get('library') or 'library' not in STATE.get('paths',{}):
            raise ValueError('请先加载有效总表，再导入已确认BOM')
        previous=history_store.load(CONFIG_DIR)
        master_rows=rows if master_rows is None else master_rows
        additions,report=library_store.supplement_plan(STATE['library'],master_rows)
        report['mapping_skipped']=len(master_rows)-len(rows)
        staged=None;updated=None
        if additions:
            staged=Path(TMP.name)/('library_'+secrets.token_hex(6)+'.xlsx')
            library_store.append_to_workbook(STATE['paths']['library'],staged,additions)
            updated=read_table(staged,('code','description'))
        event=history_store.import_rows(CONFIG_DIR,rows,filename,library_report=report)
        if staged:
            try:
                saved=remember('library',staged,'BOM标准物料总表_学习补充.xlsx')
            except Exception:
                history_store.write(CONFIG_DIR,previous)
                raise
            STATE['paths']['library']=saved;STATE['library']=updated
        STATE['results']=[]
        name=preferences().get('library',{}).get('name',BUILTIN_NAMES['library']+'（内置）')
        return {**history_store.info(CONFIG_DIR),'event':event,'library':{'name':name,'count':len(STATE['library'])}}


def manual_choice(i, args):
    with HISTORY_IMPORT_LOCK:
        result=copy.deepcopy(STATE['results'][i])
        engine=STATE['engine']
        engine.select(result,str(args['code']))
        message=''
        if args.get('learn') and not result.excluded and norm(result.output['code']) not in ('','na','n/a'):
            source=Path(STATE['paths']['library'])
            active=preferences().get('library',{}).get('file')
            if source.name!=(active or 'library.xlsx') or engine.library is not STATE['library']:
                raise ValueError('当前总表有变动，请重新加载后分析，或取消勾选学习')
            master=engine.codes[norm(result.output['code'])][0]
            with TemporaryDirectory(dir=TMP.name) as folder:
                stage=Path(folder)/'learn.xlsx'
                message=manual_learning.save(source,stage,result.original,master,args.get('alias') is True,STATE.get('bom_name',''))
                if stage.exists():
                    if read_table(stage,('code','description'))!=STATE['library']:
                        raise ValueError('总表校验失败，未保存。可取消勾选学习后选料')
                    manual_learning.read(stage)
                    STATE['paths']['library']=remember('library',stage,'BOM标准物料总表_手动学习.xlsx')
            result.reason+='；'+message
        STATE['results'][i]=result
        return {**snapshot(),'learning':message}

def public_result(r,i):
    return {'id':i,'original':r.original,'output':r.output,'excluded':r.excluded,'filter_confirmed':r.filter_confirmed,'filter_auto':r.filter_auto,'filter':r.filter,'status':r.status,'reason':r.reason,
            'library_status':r.library_status,'standard_description':r.standard_description,'part_status':r.part_status,'part_details':r.part_details,
            'standard_part_status':r.standard_part_status,'standard_part_details':r.standard_part_details,'resolution':r.resolution,
            'review_confirmed':r.review_confirmed,
            'selection_made':r.selection_made,'selected_part_status':r.selected_part_status,'selected_part_details':r.selected_part_details,
            'candidates':[{'code':d.get('code'),'description':d.get('description')} for d in r.candidates]}

def snapshot():
    return {'rows':[public_result(r,i) for i,r in enumerate(STATE['results'])]}

def preview_html(path, sheet, mapping, first):
    import html
    import openpyxl
    w=openpyxl.load_workbook(path);s=w[sheet]
    spans={};skip=set()
    for m in s.merged_cells.ranges:
        spans[(m.min_row,m.min_col)]=(m.max_row-m.min_row+1,m.max_col-m.min_col+1)
        skip.update((r,c) for r in range(m.min_row,m.max_row+1) for c in range(m.min_col,m.max_col+1) if (r,c)!=(m.min_row,m.min_col))
    out=['<!doctype html><meta charset="utf-8"><style>body{font-family:SimSun,serif;margin:16px}table{border-collapse:collapse;width:100%;table-layout:fixed}td{border:1px solid #aaa;padding:5px;overflow-wrap:anywhere;white-space:pre-wrap;font-size:12px}button{cursor:pointer;color:#087c74;border:1px solid #ddd;background:white;padding:5px}h3{font-family:sans-serif}</style><h3>导出 BOM 预览</h3><p>用量按位号计数显示；Excel 内保存的是公式。点击物料行末“修改”定位来源。</p><table><colgroup>']
    for c in range(1,s.max_column+1):out.append(f'<col style="width:{s.column_dimensions[openpyxl.utils.get_column_letter(c)].width or 12}ch">')
    out.append('<col style="width:7ch"></colgroup>')
    for row in s:
        out.append('<tr>')
        for cell in row:
            if (cell.row,cell.column) in skip:continue
            v=cell.value
            if cell.data_type=='f':
                if cell.row>=first and cell.column==mapping.get('quantity'):
                    rr=str(s.cell(cell.row,mapping['refs']).value or '')
                    v=len([x for x in re.split('[,，]',rr) if x.strip()])
                elif re.fullmatch(r'=[A-Z]+\d+',str(v)):v=s[str(v)[1:]].value
            color=cell.font.color
            rgb=color.rgb[-6:] if color and color.type=='rgb' and isinstance(color.rgb,str) else '222222'
            rs,cs=spans.get((cell.row,cell.column),(1,1))
            out.append(f'<td rowspan="{rs}" colspan="{cs}" style="color:#{rgb};font-weight:{"bold" if cell.font.bold else "normal"};text-align:{cell.alignment.horizontal or "left"}">{html.escape(str(v) if v is not None else "")}</td>')
        if row[0].row>=first:
            rr=str(s.cell(row[0].row,mapping['refs']).value or '')
            out.append('<td><button onclick="parent.previewFind('+html.escape(json.dumps(rr,ensure_ascii=False),quote=True)+')">修改</button></td>')
        else:out.append('<td></td>')
        out.append('</tr>')
    w.close();return ''.join(out)+'</table>'

class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args):pass
    def send(self,data,status=200,typ='application/json; charset=utf-8',saved_path=None):
        if not isinstance(data,bytes):data=json.dumps(data,ensure_ascii=False,default=str).encode()
        self.send_response(status);self.send_header('Content-Type',typ);self.send_header('Content-Length',str(len(data)))
        if saved_path:self.send_header('X-BOM-Saved-Path',base64.b64encode(str(saved_path).encode('utf-8')).decode('ascii'))
        self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.end_headers();self.wfile.write(data)
    def do_GET(self):
        if self.path.split('?')[0]!='/':self.send({'error':'not found'},404);return
        self.send((ASSETS/'bom_ui.html').read_bytes(),typ='text/html; charset=utf-8')
    def do_POST(self):
        if self.headers.get('X-BOM-Token')!=TOKEN:self.send({'error':'访问会话已失效，请重新启动工具'},403);return
        try:
            length=int(self.headers.get('Content-Length',0))
            if length>60_000_000:raise ValueError('单次文件不得超过45MB')
            args=json.loads(self.rfile.read(length))
            if self.path=='/defaults':self.send(load_defaults());return
            if self.path=='/history-info':
                self.send(history_store.info(CONFIG_DIR));return
            if self.path=='/download-library':
                if 'library' not in STATE.get('paths',{}):load_defaults()
                if 'library' not in STATE.get('paths',{}):raise ValueError('请先加载总表')
                self.send(Path(STATE['paths']['library']).read_bytes(),typ='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');return
            if self.path=='/clear-history':
                history_store.clear(CONFIG_DIR);STATE['results']=[]
                self.send({'count':0});return
            if self.path=='/template-config':
                prefs=preferences();prefs['template_config']=args;save_preferences(prefs);self.send({'ok':True});return
            if self.path=='/reset-defaults':
                prefs=preferences()
                for key in ('library','template','template_config'):prefs.pop(key,None)
                save_preferences(prefs);STATE['results']=[];self.send(load_defaults());return
            if self.path=='/quit':
                self.send({'ok':True});threading.Thread(target=self.server.shutdown,daemon=True).start();return
            if self.path=='/export-preview':
                if not STATE.get('last_export'):raise ValueError('请先生成导出文件')
                self.send({'html':preview_html(**STATE['last_export'])});return
            if self.path=='/save-export':
                if not STATE.get('last_export'):raise ValueError('请先生成并预览Excel')
                source=Path(STATE['last_export']['path'])
                export_saver.validate(source)
                name=re.sub(r'[<>:"/\\|?*\x00-\x1f]','_',STATE.get('bom_name','BOM'))[:100]+'_处理完成.xlsx'
                target=export_saver.choose_destination(name,source.parent)
                if target is None:self.send({'cancelled':True,'backup':str(source)});return
                self.send({**export_saver.save_copy(source,target),'backup':str(source)});return
            if self.path=='/upload':
                kind=args['kind']
                if kind not in ('bom','library','template','history'):raise ValueError('文件类型无效')
                if not args['name'].lower().endswith('.xlsx'):raise ValueError('请使用.xlsx文件；旧版.xls请在Excel中另存为.xlsx')
                path=Path(TMP.name)/(kind+'_'+secrets.token_hex(6)+'.xlsx');path.write_bytes(base64.b64decode(args['data'],validate=True))
                if kind=='history':
                    try:raw=read_table(path,('code','description'))
                    except ValueError:raw=read_table(path,('code','part','footprint'))
                    master_rows=[d for d in raw if norm(d.get('code')) not in ('','na','n/a') and not __import__('bom_tool').filter_reason(d)]
                    rows=[d for d in master_rows if norm(d.get('part')) and norm(d.get('footprint')) and len(spec_variants(d.get('part')))==1 and len(spec_variants(d.get('footprint')))==1]
                    if not master_rows:raise ValueError('已确认BOM没有有效料号；NA和过滤项不导入')
                    self.send(import_confirmed_history(rows,args['name'],master_rows=master_rows));return
                if kind=='template':
                    payload=template_payload(path)
                    STATE['paths'][kind]=remember(kind,path,args['name']);self.send(payload);return
                rows=read_table(path,('code','description') if kind=='library' else ('part','footprint','quantity','refs'))
                if not rows:raise ValueError('没有读取到数据行')
                STATE['paths'][kind]=remember(kind,path,args['name']) if kind=='library' else str(path);STATE['results']=[]
                if kind=='library':STATE['library']=rows
                else:STATE['bom']=rows
                if kind=='bom':STATE['bom_name']=Path(args['name']).stem
                self.send({'count':len(rows),'headerless':bool(rows[0].get('_headerless'))});return
            if self.path=='/analyze':
                if not STATE.get('library') or not STATE.get('bom'):raise ValueError('请先导入总表和ORCAD原始BOM')
                history=history_store.load(CONFIG_DIR)['records']
                manual=manual_learning.read(STATE['paths']['library'])
                STATE['engine']=Engine(STATE['library'],history,manual);STATE['results']=STATE['engine'].process(STATE['bom']);self.send(snapshot());return
            if self.path=='/search-library':
                if not STATE.get('library'):raise ValueError('请先加载总表')
                engine=Engine(STATE['library'])
                self.send(engine.search(str(args.get('query',''))[:200]));return
            if self.path=='/action':
                if args['action']=='confirm-review':
                    ids=list(dict.fromkeys(int(i) for i in args.get('ids',[])))
                    if not ids:raise ValueError('请先选择需要确认的行')
                    selected=[STATE['results'][i] for i in ids]
                    if any(r.excluded for r in selected):raise ValueError('过滤项请在过滤确认页处理')
                    for r in selected:r.review_confirmed=True
                    self.send(snapshot());return
                if args['action']=='confirm-filter':
                    ids=list(dict.fromkeys(int(i) for i in args.get('ids',[])))
                    if not ids:raise ValueError('请先勾选要确认过滤的行')
                    selected=[STATE['results'][i] for i in ids]
                    if any(not r.excluded for r in selected):raise ValueError('所选行已恢复，请刷新后重新选择')
                    for r in selected:r.filter_confirmed=True
                    self.send(snapshot());return
                r=STATE['results'][int(args['id'])]
                if args['action']=='toggle':
                    if r.excluded and r.filter_auto:
                        restored=STATE['engine'].check(r.original,auto_nc=False)
                        restored.excluded=False;restored.filter_confirmed=False
                        if r.selection_made:
                            STATE['engine'].select(restored,r.output['code'])
                            restored.review_confirmed=r.review_confirmed
                        STATE['results'][int(args['id'])]=restored
                    else:r.excluded=not r.excluded;r.filter_confirmed=False
                elif args['action']=='choose':
                    self.send(manual_choice(int(args['id']),args));return
                self.send(snapshot());return
            if self.path=='/export':
                if not STATE['results']:raise ValueError('请先完成分析')
                if any(r.excluded and not r.filter_confirmed for r in STATE['results']):raise ValueError('还有待确认过滤项，请在“过滤确认”勾选后点击“确认过滤”，误过滤的请剔除过滤')
                if 'template' not in STATE['paths']:raise ValueError('请导入模板')
                mapping={k:int(v) for k,v in args['mapping'].items() if v}
                if not all(k in mapping for k in ('code','description','quantity','refs')):raise ValueError('请映射料号、描述、用量和位号')
                if len(set(mapping.values()))!=len(mapping):raise ValueError('输出列不能重复')
                header=int(args['header']);start=int(args['start'])
                if not 1<=header<start<=1000:raise ValueError('数据起始行必须大于表头行')
                data=merged(STATE['results'])
                if not data:raise ValueError('没有保留物料')
                out=Path(TMP.name)/'output.xlsx'
                export_file(out,STATE['paths']['template'],args['sheet'],header,mapping,STATE['results'],start,args.get('product'))
                import zipfile
                with zipfile.ZipFile(out) as archive:
                    if archive.testzip() is not None or 'xl/workbook.xml' not in archive.namelist():raise ValueError('Excel文件校验失败，未保存，请联系检查')
                import openpyxl
                check=openpyxl.load_workbook(out,read_only=True)
                check.close()
                base=Path(sys.executable).parent if getattr(sys,'frozen',False) else Path(__file__).parent
                folder=Path(os.environ.get('BOM_EXPORT_DIR',str(base/'导出结果')))
                folder.mkdir(parents=True,exist_ok=True)
                name=re.sub(r'[<>:"/\\|?*\x00-\x1f]','_',STATE.get('bom_name','BOM'))[:100]
                saved=folder/(name+'_处理完成_'+datetime.now().strftime('%Y%m%d_%H%M%S_%f')+'.xlsx')
                shutil.copyfile(out,saved)
                STATE['last_export']={'path':str(saved),'sheet':output_sheet_name(args['sheet'],args.get('product')),'mapping':mapping,'first':start}
                self.send(out.read_bytes(),typ='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',saved_path=saved.resolve());return
            self.send({'error':'unknown action'},404)
        except Exception as e:self.send({'error':str(e)},400)

if __name__=='__main__':
    server=ThreadingHTTPServer(('127.0.0.1',0),Handler)
    url=f'http://127.0.0.1:{server.server_port}/#'+TOKEN
    if '--url-file' in sys.argv:Path(sys.argv[sys.argv.index('--url-file')+1]).write_text(url,encoding='utf-8')
    if '--no-browser' in sys.argv:
        if sys.stdout:print(url,flush=True)
    else:webbrowser.open(url)
    try:server.serve_forever()
    finally:server.server_close();TMP.cleanup()
