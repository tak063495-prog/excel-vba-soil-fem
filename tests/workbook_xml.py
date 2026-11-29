"""Read cached workbook cell values without opening Excel or changing VBA."""
from pathlib import Path
import zipfile,xml.etree.ElementTree as E

N={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

def read(path):
    with zipfile.ZipFile(Path(path)) as z:
        strings=[]
        if 'xl/sharedStrings.xml' in z.namelist():
            strings=[''.join(v.text or '' for v in item.iter('{'+N['m']+'}t'))
                     for item in E.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si',N)]
        rels={v.get('Id'):v.get('Target') for v in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        result={}
        for sheet in E.fromstring(z.read('xl/workbook.xml')).findall('m:sheets/m:sheet',N):
            file=rels[sheet.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
            file=file.lstrip('/') if file.startswith('/') else 'xl/'+file
            cells={}
            for cell in E.fromstring(z.read(file)).findall('.//m:sheetData/m:row/m:c',N):
                value=cell.find('m:v',N);kind=cell.get('t');value=value.text if value is not None else None
                if kind=='s':value=strings[int(value)] if value is not None else ''
                elif kind=='inlineStr':value=''.join(v.text or '' for v in cell.findall('.//m:t',N))
                elif kind=='b':value=value=='1'
                elif kind not in ('str','e') and value is not None:value=float(value)
                if value is not None:cells[cell.get('r')]=value
            result[sheet.get('name')]=cells
        return result
