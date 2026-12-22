"""Manual selections travel with the active workbook, separate from master rows."""
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill
from bom_tool import norm, footprint_key, text, kind_of, compare, source_conflicts, spec_variants

SHEET = '手动匹配'
HEAD = ('原始Value','原始PCB footprint','确认料号','确认时标准描述','总表Value','总表封装','复用方式','首次来源','首次确认时间')
AUTO, ALIAS, ASK = '匹配', '封装等效', '仅推荐'

def key(row):
    return norm(row.get('part')), footprint_key(row.get('footprint'))

def records(book):
    if SHEET not in book.sheetnames:
        return []
    rows = book[SHEET].values
    if tuple(next(rows, ())) != HEAD:
        raise ValueError('手动匹配工作表的列名已变化，请检查总表')
    return [tuple(map(text, r)) for r in rows if all(r[:3])]

def read(path):
    book = openpyxl.load_workbook(path, read_only=True)
    try:
        return records(book)
    finally:
        book.close()

def policy(row, master, alias):
    problems = source_conflicts(row, master)
    if kind_of(row):
        return ASK if problems or compare(row,master['description'])[1] else AUTO
    if not norm(master.get('part')) or norm(row['part']) != norm(master['part']):
        return ASK
    if not norm(master.get('footprint')):
        return ASK
    if not problems:
        return AUTO
    if alias and all(p.startswith('封装不同') for p in problems):
        return ALIAS
    return ASK

def save(source, target, row, master, alias, filename):
    if any(k in ('','na','n/a') for k in key(row)) or any(
            len(spec_variants(row.get(k)))!=1 for k in ('part','footprint')):
        return '未学习，Value 或封装为空或含多个规格'
    if not norm(master.get('description')):
        return '未学习，缺少标准描述'
    mode = policy(row, master, alias)
    book = openpyxl.load_workbook(source)
    try:
        existing = records(book)
        if SHEET not in book.sheetnames:
            sheet = book.create_sheet(SHEET)
            sheet.append(HEAD)
            sheet.freeze_panes = 'A2'
            for c,width in zip(sheet[1],(30,26,21,60,32,28,16,36,24)):
                c.font = Font(name='宋体',bold=True,color='FFFFFF')
                c.fill = PatternFill('solid',fgColor='136E68')
                sheet.column_dimensions[c.column_letter].width = width
        sheet = book[SHEET]
        values = [text(row['part']),text(row['footprint'])]+[text(master.get(k)) for k in
                  ('code','description','part','footprint')]+[mode,filename,datetime.now().isoformat(timespec='seconds')]
        same = [r for r in existing if (norm(r[0]),footprint_key(r[1]))==key(row)]
        if any(tuple(map(norm,r[2:7]))==tuple(map(norm,values[2:7])) for r in same):
            return '总表已有此记录，未重复添加'
        sheet.append(values)
        for c in sheet[sheet.max_row]:
            c.data_type='s'
            c.font=Font(name='宋体')
        sheet.auto_filter.ref=sheet.dimensions
        book.save(target)
        if any(norm(r[2])!=norm(master['code']) for r in same):
            return '已记录多个料号，下次需确认'
        return '已写入总表「手动匹配」，'+('下次仅推荐，需复核' if mode==ASK else '下次核对后复用')
    finally:
        book.close()
