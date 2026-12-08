"""Windows save dialog and atomic, verified export copies; no browser writes."""
import ctypes
from ctypes import wintypes
import hashlib
import os
from pathlib import Path
import tempfile
import zipfile
import openpyxl

def validate(path):
    path=Path(path)
    if not path.is_file() or path.stat().st_size==0:raise ValueError('Excel文件为空，未保存')
    with zipfile.ZipFile(path) as z:
        if z.testzip() is not None or 'xl/workbook.xml' not in z.namelist():raise ValueError('Excel内容校验失败')
    workbook=openpyxl.load_workbook(path,read_only=True)
    workbook.close()

def save_copy(source,destination):
    source=Path(source);destination=Path(destination)
    validate(source)
    if destination.suffix.lower()!='.xlsx':destination=destination.with_name(destination.name+'.xlsx')
    if not destination.parent.is_dir():raise ValueError('保存文件夹不存在')
    expected=hashlib.sha256(source.read_bytes()).digest()
    fd,tmp=tempfile.mkstemp(prefix='.bom_save_',suffix='.xlsx',dir=destination.parent)
    tmp=Path(tmp)
    try:
        with os.fdopen(fd,'wb') as f:
            f.write(source.read_bytes());f.flush();os.fsync(f.fileno())
        validate(tmp)
        if hashlib.sha256(tmp.read_bytes()).digest()!=expected:raise ValueError('文件内容未完整写入')
        os.replace(tmp,destination)
        if destination.stat().st_size!=source.stat().st_size or hashlib.sha256(destination.read_bytes()).digest()!=expected:
            raise ValueError('保存后校验失败，请使用自动备份')
        return {'path':str(destination.resolve()),'bytes':destination.stat().st_size,'verified':True}
    finally:
        if tmp.exists():tmp.unlink()

def choose_destination(suggested,initial_dir):
    if os.name!='nt':raise ValueError('此平台请使用“浏览器下载”保存')
    class OPENFILENAMEW(ctypes.Structure):
        _fields_=[('lStructSize',wintypes.DWORD),('hwndOwner',wintypes.HWND),('hInstance',wintypes.HINSTANCE),
                  ('lpstrFilter',wintypes.LPCWSTR),('lpstrCustomFilter',wintypes.LPWSTR),('nMaxCustFilter',wintypes.DWORD),('nFilterIndex',wintypes.DWORD),
                  ('lpstrFile',wintypes.LPWSTR),('nMaxFile',wintypes.DWORD),('lpstrFileTitle',wintypes.LPWSTR),('nMaxFileTitle',wintypes.DWORD),
                  ('lpstrInitialDir',wintypes.LPCWSTR),('lpstrTitle',wintypes.LPCWSTR),('Flags',wintypes.DWORD),('nFileOffset',wintypes.WORD),
                  ('nFileExtension',wintypes.WORD),('lpstrDefExt',wintypes.LPCWSTR),('lCustData',wintypes.LPARAM),('lpfnHook',ctypes.c_void_p),
                  ('lpTemplateName',wintypes.LPCWSTR),('pvReserved',ctypes.c_void_p),('dwReserved',wintypes.DWORD),('FlagsEx',wintypes.DWORD)]
    dialog=ctypes.WinDLL('comdlg32',use_last_error=True)
    dialog.GetSaveFileNameW.argtypes=[ctypes.POINTER(OPENFILENAMEW)];dialog.GetSaveFileNameW.restype=wintypes.BOOL
    dialog.CommDlgExtendedError.argtypes=[];dialog.CommDlgExtendedError.restype=wintypes.DWORD
    buffer=ctypes.create_unicode_buffer(32768);buffer.value=Path(suggested).name
    options=OPENFILENAMEW();options.lStructSize=ctypes.sizeof(options)
    options.lpstrFilter='Excel 工作簿 (*.xlsx)\0*.xlsx\0\0'
    options.lpstrFile=ctypes.cast(buffer,wintypes.LPWSTR);options.nMaxFile=len(buffer)
    options.lpstrInitialDir=str(initial_dir);options.lpstrTitle='保存已校验的 BOM Excel'
    options.lpstrDefExt='xlsx';options.nFilterIndex=1
    options.Flags=0x2|0x8|0x800|0x10000|0x80000|0x02000000
    if dialog.GetSaveFileNameW(ctypes.byref(options)):return Path(buffer.value)
    error=dialog.CommDlgExtendedError()
    if error:raise OSError(f'保存对话框打开失败（{error}），请使用浏览器下载')
    return None
