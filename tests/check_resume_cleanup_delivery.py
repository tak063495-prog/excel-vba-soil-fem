"""Frozen review delivery: input workbook, source, DLLs and scoped regressions.

This is a save/resume repair release; it does not claim a new full 1m solve.
"""
from pathlib import Path
import argparse, hashlib, json, math, zipfile
from workbook_audit import modules
from check_embedded_sources import normalize
from deformation_delivery_contract import EXPECTED_DLLS

BOOK_SHA256 = 'f6fa3e5a7c5f28bad79ec484fadd15e134e0f8487fa8cd5cc443da9044b60b63'
BASE_SHA256 = '0e7e25e057c6f1af083451393f3fb80e9375298870eb3c476bf9fa582e3615f2'


def verify(z):
    names = z.namelist()
    assert len(names) == len(set(names)), 'Duplicate archive entries'
    checksums = json.loads(z.read('checksums.json'))
    assert set(checksums) == set(names) - {'checksums.json'}
    for name, digest in checksums.items():
        assert hashlib.sha256(z.read(name)).hexdigest() == digest, name
    book = z.read('修正版1m.xlsm')
    assert hashlib.sha256(book).hexdigest() == BOOK_SHA256
    embedded = modules(book)
    catalog = json.loads(z.read('src/vba/modules.json'))
    assert len(catalog) == 64 and len(embedded) == 112
    for item in catalog:
        assert normalize(z.read('src/vba/' + item['file']).decode('utf-8-sig')) == embedded[item['file']], item
    for name, digest in EXPECTED_DLLS.items():
        assert hashlib.sha256(z.read(name)).hexdigest() == digest, name
    def report(name):
        return json.loads(z.read('evidence/' + name + '.json'))
    build = report('build')
    assert build['passed'] and build['compile_passed'] and build['workbook_sha256'] == BOOK_SHA256
    assert build['source_sha256'] == BASE_SHA256 and build['dll_sha256'] == EXPECTED_DLLS
    delta = report('source_delta')
    assert delta['passed'] and delta['source_sha256'] == BOOK_SHA256 and delta['baseline_sha256'] == BASE_SHA256
    assert delta['changed_modules'] == ['FEMCore.bas', 'FEMFixedStress.bas', 'FEMFixedStressLedger.bas', 'FEMFixedStressResults.bas']
    assert delta['unchanged_embedded_modules'] == 108
    compatibility = report('compatibility')
    assert compatibility['passed'] and compatibility['workbook_sha256'] == BOOK_SHA256
    assert all(compatibility[k] for k in ['physical_data_preserved', 'existing_numerical_constants_unchanged', 'existing_udt_layouts_unchanged'])
    for label, count in [('core', 17), ('staging', 18), ('wet_k0', 12)]:
        data = report(label)
        assert data['passed'] and data['source_sha256'] == BOOK_SHA256
        assert len(data['records']) == count
        for row in data['records']:
            assert row['state'][1] in ['PASS', 'INPUT_ERROR'], row['state']
            assert row['state'][0] == (row['state'][1] == 'PASS')
    initialization = report('initialization')
    assert initialization['passed'] and initialization['source_sha256'] == BOOK_SHA256
    assert initialization['result'][:9] == [True, 'INPUT_ERROR', -2147217514, 24568, 12117, 49136, 6000, 6000, 0]
    ui = report('ui')
    assert ui['passed'] and ui['active_node_flags_checked'] and ui['result'][0]
    for label, before in [('cleanup_before', True), ('cleanup_after', False)]:
        data = report(label)
        assert data['passed'] and data['bug_reproduction'] is before
        assert data['source_sha256'] == (BASE_SHA256 if before else BOOK_SHA256)
        assert len(data['records']) == 1 and data['records'][0]['state'][:2] == [True, 'PASS']
        check = data['records'][0]['in_app']
        probes = check['probes']
        cases = {'valid', 'empty', 'truncated', 'nonnumeric', 'ordinary_error', 'cancel'}
        readers = {'fixed_stress.csv', 'fixed_stress_volume.csv'}
        assert len(probes) == 12 and {(p['reader'], p['case']) for p in probes} == {(r, c) for r in readers for c in cases}
        for p in probes:
            code, _, first, after, cancel, fatal = p['result']
            assert (code == 0) == (p['case'] == 'valid')
            leak = p['case'] in {'empty', 'nonnumeric', 'ordinary_error', 'cancel'} or (p['case'] == 'truncated' and p['reader'] == 'fixed_stress.csv')
            assert (first != after) == (before and leak)
            if p['case'] == 'ordinary_error': assert code == 5
            if p['case'] == 'cancel':
                assert code == 18
                if not before: assert cancel and fatal
        resumed = check['resumed']
        assert len(resumed) == 3 and {r['case'] for r in resumed} == {'normal', 'blank_row', 'cleared_id'}
        for r in resumed:
            bad = before and r['case'] != 'normal'
            assert r['state'][:2] == ([False, 'RUNTIME_ERROR'] if bad else [True, 'PASS'])
            if not bad:
                for key, limit in [('max_node_table_difference', 1e-8), ('max_water_stress_reaction_time_difference', 1e-7)]:
                    assert math.isfinite(r[key]) and 0 <= r[key] < limit
    return dict(passed=True, workbook_sha256=BOOK_SHA256, registered_modules=64, embedded_modules=112,
                prior_regression_cases=47, read_controls=12, resume_controls=3,
                scope='Scoped save/resume repair, physical input/criteria audit and 1m initialization; no new full 1m solve.')


def main():
    p = argparse.ArgumentParser()
    p.add_argument('archive', type=Path)
    p.add_argument('--report', type=Path)
    a = p.parse_args()
    with zipfile.ZipFile(a.archive) as z: result = verify(z)
    result['archive_sha256'] = hashlib.sha256(a.archive.read_bytes()).hexdigest()
    if a.report: a.report.write_bytes(json.dumps(result, indent=2).encode())
    print(json.dumps(result, indent=2))


if __name__ == '__main__': main()
