"""Package the issue-fixed 1m Fs=1 run and its matching regression evidence."""
from pathlib import Path
import argparse, json, re, shutil
from package_deformation_stage_b import digest, zip_verified
from deformation_delivery_contract import EXPECTED_DLLS
from workbook_audit import modules
from check_embedded_sources import normalize


def main():
    p = argparse.ArgumentParser()
    p.add_argument('--artifacts', type=Path, required=True)
    p.add_argument('--out', type=Path, required=True)
    a = p.parse_args()
    root = Path(__file__).resolve().parents[1]
    art, out = a.artifacts.resolve(), a.out.resolve()
    build = json.loads((art/'build/build.json').read_bytes())
    source = art/'build/candidate.xlsm'
    assert build['passed'] and build['workbook_sha256'] == digest(source)
    assert json.loads((art/'pipeline.json').read_text(encoding='utf-8-sig'))['status'] == 'completed_verified'
    state = json.loads((art/'full_1m/state.json').read_bytes())
    assert state['status'] == 'completed_verified' and state['source_sha256'] == digest(source)
    reports = {name: art/name/'report.json' for name in [
        'core', 'staging', 'ground', 'ground_mixed', 'joint', 'wet_k0',
        'structure', 'reference_integrity', 'stage_options', 'ui', 'initialization']}
    reports.update({
        'build': art/'build/build.json', 'compatibility': art/'build/compatibility.json',
        '1m_full': art/'full_1m/verification.json', '1m_unchanged': art/'full_1m/unchanged.json',
        'zip_negative_baseline': art/'zip_negative_baseline/report.json',
        'zip_negative_fixed': art/'zip_negative_fixed/report.json',
        'delivery': art/'delivery_verified.json',
    })
    for name in ['gravity', 'loaded', 'restart']:
        reports['independent_'+name] = art/'full_1m'/('independent_'+name+'.json')
    for name, path in reports.items():
        record = json.loads(path.read_bytes())
        assert record['passed'], name
        if name in ['core', 'staging', 'ground', 'ground_mixed', 'joint', 'wet_k0',
                    'structure', 'reference_integrity', 'stage_options', 'initialization', '1m_full']:
            assert record['source_sha256'] == digest(source), name
    assert build['dll_sha256'] == EXPECTED_DLLS
    expected = modules(source.read_bytes())
    catalog = json.loads((root/'src/vba/modules.json').read_bytes())
    assert len(catalog) == build['registered_modules']
    for item in catalog:
        assert expected[item['file']] == normalize((root/'src/vba'/item['file']).read_text(encoding='utf-8-sig'))
    books = {
        '2DSoilFEM_1m_Fs1_施工入力_issues87_89.xlsm': art/'full_1m/continuous/prepared_input.xlsm',
        '2DSoilFEM_1m_Fs1_施工結果_issues87_89.xlsm': art/'full_1m/continuous/result.xlsm',
    }
    for path in list(books.values())+[art/'full_1m/restart/result.xlsm']:
        code = modules(path.read_bytes())
        assert all(code[k] == v for k, v in expected.items()) and 'Construction1mQA.bas' not in code
        assert all(re.fullmatch(r'Sheet\d+\.cls', k) and not code[k] for k in code.keys()-expected.keys())
    out.mkdir(exist_ok=False)
    excel, evidence = out/'Excel', out/'Evidence'
    excel.mkdir(); evidence.mkdir()
    for name, path in books.items():
        shutil.copy2(path, excel/name)
    for name, sha in EXPECTED_DLLS.items():
        path = art/'build'/name
        assert digest(path) == sha
        shutil.copy2(path, excel/name)
    note = '''1m・Fs=1施工変形解析 / issues #87～#89修正版（2026-12-03）

施工入力・施工結果・3DLLを同じフォルダに置いて使用してください。
材料11・12のc=6000kPa、元の物性・メッシュ・支持・収束判定を保持しました。
仮定施工：自重→変位基準→材料12上面90mに10kPa（900kN/m）載荷。
「結果節点」は自重を含む全変位、「施工変位」はREFERENCE_Uからの差分です。
図の施工変位表示はVIEW_DEFORMATION_REFERENCE=1で選択します。
地盤剛性・接合履歴の新オプションは、この1mケースではOFFです。
実施工・試験・実測への較正は未実施。小変形の解析です。
新ビルドでの1mフルSRMの再実行結果ではありません。
使い方・仮定・照合結果はEvidence/docs/ISSUES87_89_20261203.mdを参照してください。
'''
    (excel/'README.txt').write_text(note, encoding='utf-8-sig')
    for name, path in reports.items():
        target = evidence/'reports'/(name+'.json')
        target.parent.mkdir(exist_ok=True)
        shutil.copy2(path, target)
    for relative in ['src', 'tests', 'docs']:
        for path in (root/relative).rglob('*'):
            if path.is_file() and '__pycache__' not in path.parts and path.suffix.lower() not in ['.xlsm', '.xlsx', '.zip', '.dll', '.pyc'] and not any(v in path.relative_to(root/relative).parts for v in ['tmp', 'results']):
                dest = evidence/path.relative_to(root)
                dest.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(path, dest)
    for name in ['README.md', 'LICENSE', 'NOTICE']:
        if (root/name).exists():
            shutil.copy2(root/name, evidence/name)
    audit = evidence/'source'
    audit.mkdir()
    shutil.copy2(source, audit/'compiled_source_audit.xlsm')
    shutil.copy2(art/'build/build.json', audit/'build.json')
    for relative in ['full_1m', 'core', 'staging', 'ground', 'ground_mixed', 'joint', 'wet_k0', 'structure',
                     'reference_integrity', 'stage_options', 'ui', 'initialization',
                     'reproduce_reference', 'reproduce_choices', 'zip_negative_baseline', 'zip_negative_fixed']:
        for path in (art/relative).rglob('*'):
            if path.is_file() and path.suffix.lower() not in ['.xlsm', '.xlsx', '.zip', '.dll', '.pyc']:
                dest = evidence/'runs'/path.relative_to(art)
                dest.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(path, dest)
    (evidence/'README.txt').write_text(note+'\nsource/compiled_source_audit.xlsmは埋込ソース照合用です。解析はExcel配下の施工入力を使用してください。\n', encoding='utf-8-sig')
    archives = [zip_verified(excel, out/'2DSoilFEM_1m_Fs1_issues87_89_20261203.zip'),
                zip_verified(evidence, out/'2DSoilFEM_issues87_89_Evidence_20261203.zip')]
    assert all(v['bytes'] < 100*1024**2 for v in archives), archives
    report = dict(passed=True, source_sha256=digest(source), archives=archives)
    (out/'delivery.json').write_bytes(json.dumps(report, ensure_ascii=False, indent=2).encode())
    print(json.dumps(report), flush=True)


if __name__ == '__main__':
    main()
