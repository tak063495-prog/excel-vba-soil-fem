"""Independently verify the frozen full1m SRM result archive without Excel."""
from pathlib import Path
import csv, hashlib, io, json, math, re, zipfile
import xml.etree.ElementTree as E
from workbook_audit import modules, input_cells, NS

ROOT = Path(__file__).resolve().parents[1]
sha = lambda b: hashlib.sha256(b).hexdigest()
e = json.loads((ROOT / 'docs/verification/full_srm_1m_20261201.json').read_bytes())
p = ROOT / e['archive']
assert p.stat().st_size == e['archive_bytes'] and sha(p.read_bytes()) == e['archive_sha256']
with zipfile.ZipFile(p) as z:
    assert z.testzip() is None
    read = lambda n: z.read(e['archive_root'] + '/' + n)
    obj = lambda n: json.loads(read(n))
    for n, h in obj('file_hashes.json').items(): assert sha(read(n)) == h, n
    book = read(e['result_workbook'])
    assert sha(book) == e['result_workbook_sha256']
    run, verification = obj('実行記録.json'), obj('検証記録.json')
    assert run['status'] == 'completed' and run['fresh_full_search_no_historical_reuse']
    assert run['merged_commit'] == e['computed_main_commit']
    assert run['checked_build_and_convergence'] == ['20261130_ISSUES80_82_FIX_01', 1e-5, 1e-4, 1e-8, 50, 4]
    base = json.loads((ROOT / 'docs/verification/issues80_82_20261130.json').read_bytes())
    expected_dlls = base['dll_sha256']
    assert set(expected_dlls) == {'soilfem_band_fast_x64.dll', 'soilfem_native_x64.dll', 'soilfem_sparse_x64.dll'}
    assert run.get('dll_sha256') == expected_dlls, 'DLL list/hashes differ from baseline'
    for n, h in expected_dlls.items(): assert sha(read(n)) == h, 'DLL bytes differ from baseline: ' + n
    with zipfile.ZipFile(ROOT / base['archive']) as old:
        source = old.read(base['archive_root'] + '/2DSoilFEM_1m_issues80_82_c6000.xlsm')
    assert sha(source) == run['source_sha256'] == base['workbook_sha256']
    code = modules(book)
    assert len(code) == 108 and code == modules(source)
    a, b = input_cells(source), input_cells(book)
    assert sum(map(len, a.values())) == 710691
    actual = {(s, c): (a[s].get(c), b[s].get(c)) for s in a for c in set(a[s]) | set(b[s]) if a[s].get(c) != b[s].get(c)}
    recorded = {(d['sheet'], d['address']): tuple(tuple(v) if v else None for v in [d['before'], d['after']])
        for d in verification['automatic_ui_migration_differences']}
    assert actual == recorded and len(actual) == 723
    physical = ['形状入力', '図形定義', '要素データ', '載荷', '水条件', 'SRM準備メッシュ']
    assert all(a[s] == b[s] for s in physical)
    for s, allowed in [('節点データ', lambda c: c in ['K2', 'K3', 'L2', 'L3']),
        ('材料データ', lambda c: c in ['N1', 'O8', 'P4', 'P8']),
        ('接合', lambda c: re.match('[A-Z]+', c)[0] in ['K', 'L']),
        ('ステージ', lambda c: re.match('[A-Z]+', c)[0] in ['H', 'I'])]:
        assert all(allowed(c) for sh, c in actual if sh == s)
    assert b['材料データ']['G12'][0] == b['材料データ']['G13'][0] == '6000'
    def settings(cells):
        return {v[0]: cells.get('C' + k[1:]) for k, v in cells.items() if re.fullmatch('E[0-9]+', k) and int(k[1:]) >= 5 and v[0]}
    before, after = settings(a['設定']), settings(b['設定'])
    assert len(before) == 85 and all(after.get(k) == v for k, v in before.items())
    assert len(set(after) - set(before)) == 27
    with zipfile.ZipFile(io.BytesIO(book)) as wb:
        root = E.fromstring(wb.read('xl/workbook.xml'))
        rel = {r.get('Id'): r.get('Target') for r in E.fromstring(wb.read('xl/_rels/workbook.xml.rels'))}
        names = {n.get('name'): n.text for n in root.findall('m:definedNames/m:definedName', NS)}
        assert names['_FEMViewerResultsDirty'] == 'FALSE'
        path = next(rel[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
            for s in root.findall('m:sheets/m:sheet', NS) if s.get('name') == '結果節点')
        path = path.lstrip('/') if path.startswith('/') else 'xl/' + path
        rows = E.fromstring(wb.read(path)).findall('m:sheetData/m:row', NS)[1:]
        values = [{re.match('[A-Z]+', c.get('r'))[0]: c.find('m:v', NS).text
            for c in r.findall('m:c', NS) if c.find('m:v', NS) is not None} for r in rows]
    def unique_nodes(rows, column, label):
        indexed = {}
        for row in rows:
            node = int(row[column])
            assert node not in indexed, 'Duplicate node ID in ' + label + ': ' + str(node)
            indexed[node] = row
        return indexed
    result_nodes = unique_nodes(values, 'B', 'result workbook')
    cp = unique_nodes(csv.DictReader(io.StringIO(read(e['logs'] + '/stg02_SRM/node.csv').decode('cp932'))), 'node', 'checkpoint CSV')
    expected_nodes = {int(v[0]) for c, v in a['節点データ'].items() if re.fullmatch('A[0-9]+', c) and int(c[1:]) >= 2}
    assert len(expected_nodes) == 24568
    assert set(result_nodes) == set(cp) == expected_nodes, 'Node ID sets differ from original input'
    for node, r in result_nodes.items():
        assert r['A'] == '2'
        for col, field in [('C', 'x'), ('D', 'y'), ('E', 'ux'), ('F', 'uy')]:
            assert math.isclose(float(r[col]), float(cp[node][field]), rel_tol=2e-13, abs_tol=1e-11)
    assert abs(math.fsum(float(r['G']) + float(r['I']) for r in values)) < 1e-7
    assert abs(math.fsum(float(r['H']) + float(r['J']) for r in values)) < 1e-7
    inc = list(csv.DictReader(io.StringIO(read(e['logs'] + '/increment_summary.csv').decode('cp932'))))
    assert len(inc) == 317 and sum(r['accepted'] == 'True' for r in inc) == 266
    assert all(float(r['relative_residual']) <= 1e-5 and int(r['iterations']) <= 50 for r in inc if r['accepted'] == 'True')
    lower = [r for r in inc if float(r['fs']) == 1.25 and r['accepted'] == 'True']
    upper = [r for r in inc if float(r['fs']) == 1.2625]
    assert len(lower) == 52 and float(lower[-1]['lambda_target']) == 1
    assert len(upper) == 9 and all(r['accepted'] == 'False' for r in upper)
    assert upper[-1]['failure_reason'] == 'GLOBAL_ITERATION_LIMIT'
    result = run['result']
    assert result['fos_interpretation'] == 'NUMERICAL_BRACKET' and result['srm_trials'] == 7
    assert math.isclose(result['fos_pass'], 1.25) and math.isclose(result['fos_fail'], 1.2625)
    assert result['fos_width'] <= run['settings']['SRM_TOL'] == .02
    meta = read(e['logs'] + '/stg02_SRM/meta.txt').decode('cp932')
    assert 'STATUS=SUCCESS' in meta and 'FS=1.250000000000' in meta
print('PASS: full1m SRM archive;108 VBA; original input/settings; unchanged3 DLLs;24568 saved nodes;force balance;317 attempts;266 accepted;Fs1.25..1.2625')
