"""Compare the opt-in regular native path with VBA through composite apex flow.

Requires Windows Excel and the native DLL beside a workbook built from the
current sources. Synthetic inputs only; the supplied workbook is never edited.
"""
import argparse
import csv
import hashlib
import json
from pathlib import Path
import re
import subprocess

import numpy as np


def fixture(element_type='Q8'):
    points = [(0, 0), (1, 0), (1, 1), (0, 1), (.5, 0), (1, .5), (.5, 1), (0, .5)]
    nodes, elements, loads, lookup = [], [], [], {}
    for cell in range(5):
        ids = []
        for x, y in points:
            key = (x + cell, y)
            if key not in lookup:
                lookup[key] = len(nodes) + 1
                nodes.append([lookup[key], *key, 1, 1, 0, 0, 0, 0])
            ids.append(lookup[key])
        if element_type == 'Q8':
            elements.append([len(elements) + 1, *ids, 1, 'Q8'])
        else:
            center = (cell + .5, .5)
            lookup[center] = len(nodes) + 1
            nodes.append([lookup[center], *center, 1, 1, 0, 0, 0, 0])
            for a, b, c, ab, bc, ca in [(ids[0], ids[1], ids[2], ids[4], ids[5], lookup[center]),
                                       (ids[0], ids[2], ids[3], lookup[center], ids[6], ids[7])]:
                elements.append([len(elements) + 1, a, b, c, c, ab, bc, c, ca, 1, 'T6'])
    for node, x, y, *_ in nodes:
        if x <= 2:
            ux, uy = -.001*x, -.001*y
        elif x <= 3:
            ux, uy = -.002 + .001*(x-2), (-.001 + .002*(x-2))*y
        elif x <= 4:
            ux, uy = -.001 - .002*(x-3) + .004*(x-3)*y, (.001 - .002*(x-3))*y
        else:
            ux, uy = -.003 - .002*(x-4) + .004*y, -.001*y
        for direction, value in [('X', ux), ('Y', uy)]:
            loads.append([1, node, direction, 'DISP', value, None, None, None, None, ''])
    return dict(
        nodes=nodes, elements=elements, loads=loads,
        materials=[[1, 10000, .3, 1, 20, 30, 0, 0, 1, 1, 'SOIL', 0, 0, 20]],
        stages=[[1, 'LOAD', '', 1, 1, 'compression, tensile apex, regular plastic shear'],
                [2, 'WATER', 'B', 1, 1, 'wet to dry'],
                [3, 'WATER', 'C', 1, 1, 'dry history after wet stage']],
        water=dict(mode='HYDROSTATIC', gamma=10, defaultProfile='W', auto='OFF',
                   profiles=[['W', 1, .5, ''], ['W', 2, .5, ''],
                             ['B', 1, -.2, ''], ['B', 2, -.2, ''],
                             ['C', 1, -.4, ''], ['C', 2, -.4, '']],
                   materials=[[1, 'EFFECTIVE', 0, '*', '']], boundaries=[]),
        settings=dict(GW_PROFILE_OUTSIDE='DRY', MC_ZERO_PSI_C0_TENSION_APEX=1,
                      MC_APEX_CORRECTION=1, NATIVE_DRY_WATER=1,
                      NATIVE_WATER_TANGENT=1, NONSYM_SOLVER='GMRES',
                      NATIVE_SPARSE_DIRECT=1, NATIVE_SPARSE_LU=1,
                      NONSYM_ELASTIC_START_DOF=0))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--book', type=Path, required=True)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--element-type', choices=['Q8', 'T6'], default='T6')
    parser.add_argument('--allow-legacy-c0-fallback', action='store_true',
                        help='Expect older DLLs to decline c=0, psi=0 material updates')
    args = parser.parse_args()
    root = Path(__file__).resolve().parents[1]
    book, out = args.book.resolve(), args.out.resolve()
    out.mkdir(parents=True, exist_ok=False)
    source_hash = hashlib.sha256(book.read_bytes()).hexdigest()
    results = {}
    for label, enabled in [('baseline', 0), ('hybrid', 1)]:
        data = fixture(args.element_type)
        data['name'] = 'apex_policy_' + label
        data['settings']['NATIVE_MC_APEX_FALLBACK'] = enabled
        path, dest = out/(label + '.json'), out/label
        path.write_text(json.dumps(data), encoding='utf-8')
        with (out/(label + '.log')).open('w', encoding='utf-8') as stream:
            run = subprocess.run([
                'pwsh', '-NoProfile', '-File', str(root/'tests/run_groundwater_fixture.ps1'),
                '-Book', str(book), '-Fixture', str(path), '-Out', str(dest),
                '-Flow', 'INCONSISTENT', '-Resume'],
                cwd=root, stdout=stream, stderr=subprocess.STDOUT)
        assert run.returncode == 0, (label, run.returncode)
        result = json.loads((dest/'result.json').read_text(encoding='utf-8-sig'))
        resume = json.loads((dest/'resume.json').read_text(encoding='utf-8-sig'))
        assert result['status'].startswith('PASS|') and resume['status'].startswith('PASS|')
        checkpoint = dest/(data['name'] + '_out')/'stg03_WATER/plastic_cumulative.csv'
        with checkpoint.open(encoding='utf-8-sig', newline='') as stream:
            rows = list(csv.reader(stream))[1:]
        assert rows and all(row[7] == 'FROM_ZERO_STATE' for row in rows)
        result['plastic_values'] = [[float(x) for x in row[2:7]] for row in rows]
        results[label] = result
    baseline, hybrid = results['baseline'], results['hybrid']
    assert 'TENSION_APEX_VBA_MATERIAL' in baseline['native']
    native_count = int(re.search(r'dry_water_elements=(\d+)', hybrid['native'])[1])
    apex_declines = int(re.search(r'point=(\d+)', hybrid['native'])[1])
    if args.allow_legacy_c0_fallback:
        material_declines = int(re.search(r'material=(\d+)', hybrid['native'])[1])
        assert native_count == 0 and material_declines > 0, hybrid['native']
    else:
        assert native_count > 0 and apex_declines > 0, hybrid['native']
    du = float(np.max(abs(np.array(baseline['disp']) - hybrid['disp'])))
    a = np.array(baseline['stress']).reshape(-1, 17)
    b = np.array(hybrid['stress']).reshape(-1, 17)
    ds = float(np.max(abs(a[:, [0, 1, 2, 16]] - b[:, [0, 1, 2, 16]])))
    dep = float(np.max(abs(np.array(baseline['plastic_values']) - hybrid['plastic_values'])))
    assert du < 1e-10 and ds < 1e-8 and dep < 1e-10, (du, ds, dep)
    assert hashlib.sha256(book.read_bytes()).hexdigest() == source_hash
    report = dict(passed=True, book_sha256=source_hash, max_displacement_difference=du,
                  max_stress_difference=ds, max_plastic_history_difference=dep,
                  native_dry_elements=native_count, vertex_declines=apex_declines,
                  baseline_native=baseline['native'], hybrid_native=hybrid['native'])
    (out/'comparison.json').write_text(json.dumps(report, indent=2), encoding='utf-8')
    print(json.dumps(report), flush=True)


if __name__ == '__main__':
    main()
