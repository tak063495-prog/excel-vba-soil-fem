"""Verify the current 1m issue-fix delivery, source, inputs and test identities.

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


evidence = json.loads((ROOT / 'docs/verification/open_issues_20261130.json').read_text(encoding='utf8'))
archive = ROOT / evidence['archive']
assert sha(archive.read_bytes()) == evidence['archive_sha256']
with zipfile.ZipFile(archive) as z:
    assert z.testzip() is None
    base = evidence['archive_root'] + '/'
    read = lambda name: z.read(base + name)
    obj = lambda name: json.loads(read(name))
    for name, digest in obj('file_hashes.json').items():
        assert sha(read(name)) == digest, name
    book = read('2DSoilFEM_1m_issue_fix_c6000.xlsm')
    assert sha(book) == evidence['workbook_sha256']
    assert sha(read('soilfem_band_fast_x64.dll')) == evidence['dll_sha256']
    embedded = modules(book)
    catalog = json.loads((ROOT / 'src/vba/modules.json').read_text(encoding='utf-8-sig'))
    assert len(catalog) == 54 and len(embedded) == 102
    for item in catalog:
        name = item['file']
        current = (ROOT / 'src/vba' / name).read_bytes()
        assert read('source/' + name) == current, name
        assert normalize(current.decode('utf-8-sig')) == embedded[name], name
    # No injected test procedures may be present inside production modules either.
    assert not any(re.search(r'(?mi)^\s*(public |private )?(sub|function) qa\w*', code)
                   for code in embedded.values())
    audit = obj('verification/build.json')
    assert audit['passed'] and audit['compile_passed']
    assert audit['workbook_sha256'] == sha(book)
    assert audit['input_cells_identical'] == 710691
    assert audit['all_nonversion_constants_identical']
    for name, count in [('provenance', 11), ('ui', 7), ('fixtures', 17), ('cumulative', 5),
                        ('classification', 10), ('reuse', 13)]:
        report = obj('verification/' + name + '.json')
        if name != 'cumulative':
            assert report['source_sha256'] == sha(book), name
        assert len(report['records']) == count, name
        assert report.get('passed', True), name
        assert all(v.get('passed', True) for v in report['records']), name
    classification = obj('verification/classification.json')
    assert not classification['expected_stagnation_bug']
    assert len(classification['abort_controls']) == 2
    assert all(v['result'] == [True, 'NUMERICAL_FAILURE', 'UNDETERMINED', False, 0, 0, 0, 1.1]
               for v in classification['abort_controls'])
    assert obj('verification/issue78_before.json')['expected_stagnation_bug']
    fixtures = obj('verification/fixtures.json')
    actual_records = []
    for path in fixtures['source_reports']:
        attempt = obj('raw_final_validation/' + path)
        assert attempt['source_sha256'] == sha(book)
        actual_records.extend(attempt['records'])
    assert actual_records == fixtures['records']
    assert len({v['case'] for v in actual_records}) == 17
    checkpoint = obj('verification/checkpoint.json')
    assert set(checkpoint) == {'62', '63', '65', '66', '66_disabled_prefix', '67'}
    assert all(v['status'] == 'PASS' for v in checkpoint.values())
    assert obj('verification/all_passed.json')['passed']
    comparison = obj('verification/issue26_physical_comparison.json')
    assert comparison['after_source_sha256'] == sha(book)
    assert comparison['passed'] and len(comparison['checks']) == 8
    assert all(v['max_difference'] == 0 for v in comparison['checks'])
    assert len(comparison['hold_controls']) == 2
    assert all(v['before_bug_delta'] > 0 and v['after_fixed_delta'] == 0
               for v in comparison['hold_controls'])
    for filename in ['pr68_build.json', 'pr68_issue71.json']:
        report = obj('verification/' + filename)
        assert report['passed'] and report['reference_commit'] == evidence['pr68_reference_commit']
    assert obj('verification/pr68_followups.json')['status'] == 'PASS'

    # Compare all original inputs and every non-version constant to the frozen V5.
    historical = json.loads((ROOT / 'docs/verification/srm_tangent_1m_20261130.json').read_text(encoding='utf8'))
    with zipfile.ZipFile(ROOT / historical['archive']) as old:
        names = [n for n in old.namelist() if '/再解析用入力/' in n and n.endswith('.xlsm')]
        assert len(names) == 1
        seed = old.read(names[0])
    assert sha(seed) == audit['source_sha256']
    inputs = input_cells(book)
    assert inputs == input_cells(seed)
    assert sum(map(len, inputs.values())) == 710691
    assert inputs['材料データ']['G12'][0] == inputs['材料データ']['G13'][0] == '6000'
    assert constants(modules(seed)) == constants(embedded)
    assert '20261130_OPEN_ISSUES_FIX_02' in embedded['FEMCore.bas']

print('PASS: current54 modules,102 embedded modules,710691 original input cells,unchanged constants/DLL; final-build regressions and separate PR68 evidence; full1m SRM not rerun')
