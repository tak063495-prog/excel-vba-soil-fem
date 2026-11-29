"""Shared read-only VBA and original-input audit helpers.

Offline verification of recorded evidence; this does not run the full 1m SRM.
"""
from pathlib import Path
import hashlib, io, json, re, zipfile, xml.etree.ElementTree as E
from oletools.olevba import VBA_Parser
from check_embedded_sources import normalize

ROOT = Path(__file__).resolve().parents[1]
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
INPUT_SHEETS = ['形状入力', '図形定義', '節点データ', '要素データ', '材料データ',
                '載荷', 'ステージ', '接合', '水条件', '設定', 'メッシュ設定',
                '解析設定', '高速化設定', '詳細設定', '出力・表示', 'SRM準備メッシュ']


def sha(data):
    return hashlib.sha256(data).hexdigest()


def modules(data):
    parser = VBA_Parser('checked.xlsm', data=data)
    try:
        return {name: normalize(code) for _, _, name, code in parser.extract_macros()}
    finally:
        parser.close()


def input_cells(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        strings = [''.join(t.text or '' for t in s.iter('{' + NS['m'] + '}t'))
                   for s in E.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si', NS)]
        rels = {v.get('Id'): v.get('Target')
                for v in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        result = {}
        for sheet in E.fromstring(z.read('xl/workbook.xml')).findall('m:sheets/m:sheet', NS):
            name = sheet.get('name')
            if name not in INPUT_SHEETS:
                continue
            file = rels[sheet.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
            file = file.lstrip('/') if file.startswith('/') else 'xl/' + file
            cells = {}
            for c in E.fromstring(z.read(file)).findall('.//m:sheetData/m:row/m:c', NS):
                v, f = c.find('m:v', NS), c.find('m:f', NS)
                value = v.text if v is not None else ''
                if c.get('t') == 's':
                    value = strings[int(value)] if value else ''
                if c.get('t') == 'inlineStr':
                    value = ''.join(t.text or '' for t in c.findall('.//m:t', NS))
                if value or f is not None:
                    cells[c.get('r')] = (value, f.text if f is not None else None)
            result[name] = cells
        assert set(result) == set(INPUT_SHEETS)
        return result


def constants(source):
    return sorted(s.strip() for code in source.values() for s in code.splitlines()
                  if re.match(r'\s*(public |private )?const ', s, re.I)
                  and 'fem_build_stamp' not in s.lower())
