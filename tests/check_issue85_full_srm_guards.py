"""Exercise the real delivery checker on consistently repackaged full archives."""
from pathlib import Path
import argparse, copy, csv, hashlib, io, json, os, shutil, subprocess, sys, tempfile, zipfile
import xml.etree.ElementTree as E

ROOT = Path(__file__).resolve().parents[1]
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
sha = lambda data: hashlib.sha256(data).hexdigest()


def change_workbook(data, kind):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        rel = {r.get('Id'): r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        wb = E.fromstring(z.read('xl/workbook.xml'))
        path = next(rel[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
                    for s in wb.findall('m:sheets/m:sheet', NS) if s.get('name') == '結果節点')
        path = path.lstrip('/') if path.startswith('/') else 'xl/' + path
        sheet = E.fromstring(z.read(path))
        rows = sheet.findall('m:sheetData/m:row', NS)[1:]
        cells = lambda row: {''.join(c for c in v.get('r') if c.isalpha()): v.find('m:v', NS)
                             for v in row.findall('m:c', NS)}
        first, last = cells(rows[0]), cells(rows[-1])
        if kind == 'workbook_duplicate':
            # Keep row count and all force/reaction columns unchanged. Only the
            # identity and the compared coordinates/displacements are duplicated.
            for col in ['B', 'C', 'D', 'E', 'F']: last[col].text = first[col].text
        else:
            last['B'].text = '24569'
        changed = E.tostring(sheet, encoding='utf-8', xml_declaration=True)
        result = io.BytesIO()
        with zipfile.ZipFile(result, 'w') as out:
            for info in z.infolist(): out.writestr(info, changed if info.filename == path else z.read(info))
    return result.getvalue()


def repack(original, target, evidence, kind):
    e = copy.deepcopy(evidence)
    prefix = e['archive_root'] + '/'
    with zipfile.ZipFile(original) as z:
        run = json.loads(z.read(prefix + '実行記録.json'))
        hashes = json.loads(z.read(prefix + 'file_hashes.json'))
        updates = {}
        dll = 'soilfem_band_fast_x64.dll'
        if kind in ['dll_replaced_and_rehashed', 'dll_bytes_only']:
            updates[dll] = z.read(prefix + dll) + b'ISSUE85_TEST_ONLY'
            if kind == 'dll_replaced_and_rehashed': run['dll_sha256'][dll] = sha(updates[dll])
        elif kind == 'dll_empty_list': run['dll_sha256'] = {}
        elif kind == 'dll_missing_entry': del run['dll_sha256'][dll]
        elif kind == 'dll_extra_entry':
            updates['extra_test.dll'] = b'not a real DLL'
            run['dll_sha256']['extra_test.dll'] = sha(updates['extra_test.dll'])
        if kind in ['workbook_duplicate', 'matching_foreign_ids']:
            book = e['result_workbook']
            updates[book] = change_workbook(z.read(prefix + book), kind)
            e['result_workbook_sha256'] = run['final_workbook_sha256'] = sha(updates[book])
            verification = json.loads(z.read(prefix + '検証記録.json'))
            verification['result_sha256'] = sha(updates[book])
            updates['検証記録.json'] = (json.dumps(verification, ensure_ascii=False, indent=2) + '\n').encode()
        if kind in ['csv_duplicate', 'node_sets_differ', 'matching_foreign_ids']:
            name = e['logs'] + '/stg02_SRM/node.csv'
            rows = list(csv.reader(io.StringIO(z.read(prefix + name).decode('cp932'))))
            if kind == 'csv_duplicate': rows[-1] = rows[1][:]
            else: rows[-1][0] = '24569'
            stream = io.StringIO(newline=''); csv.writer(stream).writerows(rows)
            updates[name] = stream.getvalue().encode('cp932')
        updates['実行記録.json'] = (json.dumps(run, ensure_ascii=False, indent=2) + '\n').encode()
        for name, data in updates.items(): hashes[name] = sha(data)
        updates['file_hashes.json'] = (json.dumps(hashes, ensure_ascii=False, indent=2) + '\n').encode()
        with zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as out:
            existing = set()
            for info in z.infolist():
                relative = info.filename[len(prefix):]
                out.writestr(info, updates.get(relative, z.read(info)))
                existing.add(relative)
            for relative in set(updates) - existing: out.writestr(prefix + relative, updates[relative])
    e['archive_bytes'] = target.stat().st_size
    e['archive_sha256'] = sha(target.read_bytes())
    return e


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--checker', type=Path, default=ROOT / 'tests/check_full_srm_1m_delivery.py')
    parser.add_argument('--expect-vulnerable', action='store_true', help='Reproduce the old checker bypasses')
    parser.add_argument('--report', type=Path)
    args = parser.parse_args()
    evidence = json.loads((ROOT / 'docs/verification/full_srm_1m_20261201.json').read_bytes())
    baseline = json.loads((ROOT / 'docs/verification/issues80_82_20261130.json').read_bytes())
    original = ROOT / evidence['archive']
    assert sha(original.read_bytes()) == evidence['archive_sha256']
    cases = [
        ('normal', True, ''),
        ('dll_replaced_and_rehashed', True, 'DLL list/hashes differ from baseline'),
        ('dll_empty_list', True, 'DLL list/hashes differ from baseline'),
        ('dll_missing_entry', True, 'DLL list/hashes differ from baseline'),
        ('dll_extra_entry', True, 'DLL list/hashes differ from baseline'),
        ('dll_bytes_only', False, 'DLL bytes differ from baseline'),
        ('workbook_duplicate', True, 'Duplicate node ID in result workbook'),
        ('csv_duplicate', False, 'Duplicate node ID in checkpoint CSV'),
        ('node_sets_differ', False, 'Node ID sets differ from original input'),
        ('matching_foreign_ids', True, 'Node ID sets differ from original input'),
    ]
    tmp_root = ROOT / 'tests/tmp'; tmp_root.mkdir(exist_ok=True)
    records = []
    for kind, old_accepts, diagnostic in cases:
        with tempfile.TemporaryDirectory(prefix='issue85_', dir=tmp_root) as folder:
            # All recursive cleanup stays within this test's generated workspace.
            scratch = Path(folder).resolve(); assert scratch.is_relative_to(tmp_root.resolve())
            (scratch / 'tests').mkdir(); (scratch / 'docs/verification').mkdir(parents=True)
            for name in ['workbook_audit.py', 'check_embedded_sources.py']:
                shutil.copyfile(ROOT / 'tests' / name, scratch / 'tests' / name)
            shutil.copyfile(args.checker.resolve(), scratch / 'tests/check_full_srm_1m_delivery.py')
            for name in [baseline['archive']]:
                dest = scratch / name; dest.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(ROOT / name, dest)
            shutil.copyfile(ROOT / 'docs/verification/issues80_82_20261130.json', scratch / 'docs/verification/issues80_82_20261130.json')
            target = scratch / evidence['archive']; target.parent.mkdir(parents=True, exist_ok=True)
            if kind == 'normal':
                shutil.copyfile(original, target); updated = evidence
            else: updated = repack(original, target, evidence, kind)
            (scratch / 'docs/verification/full_srm_1m_20261201.json').write_text(json.dumps(updated), encoding='utf8')
            proc = subprocess.run([sys.executable, str(scratch / 'tests/check_full_srm_1m_delivery.py')],
                capture_output=True, text=True, encoding='utf8', errors='replace',
                env={**os.environ, 'PYTHONUTF8': '1', 'PYTHONDONTWRITEBYTECODE': '1'}, timeout=180)
            accepted = proc.returncode == 0
            expected = old_accepts if args.expect_vulnerable else kind == 'normal'
            assert accepted == expected, (kind, proc.stdout, proc.stderr)
            if not args.expect_vulnerable and kind != 'normal': assert diagnostic in proc.stderr, (kind, proc.stderr)
            records.append(dict(case=kind, accepted=accepted, expected_accepted=expected, passed=True,
                                diagnostic=diagnostic if not accepted and not args.expect_vulnerable else None))
            print(('ACCEPTED ' if accepted else 'REJECTED ') + kind, flush=True)
    report = dict(passed=True, vulnerable_checker=args.expect_vulnerable,
                  checker_sha256=sha(args.checker.read_bytes()),
                  source_archive_sha256=evidence['archive_sha256'],
                  mutation_method='Full ZIP/XLSM repacking; inner manifests, result hashes and outer evidence hashes updated consistently',
                  records=records)
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf8')
    print('PASS: ' + str(len(records)) + ' full-archive issue85 scenarios', flush=True)


if __name__ == '__main__': main()
