"""Native Excel checks for verified Fs=1 reuse and the surface-bound gate.

Uses a manufactured elastic rectangle, never the third-party EXSSAS workbook.
"""
import argparse
import json
from pathlib import Path
import subprocess
import sys

import numpy as np

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))
from exssas_ground import audit_geometry, mesh_ground
from exssas_soil import soil_fixture


def fixture():
    ground = dict(kh=0, gamma_water=10, ground=[[0, 2], [4, 2]],
                  water=[[0, -1], [4, -1]],
                  loads=[dict(active=True, x1=0, x2=4, q=1)],
                  source={'kind': 'manufactured rectangle'}, search={},
                  layers=[dict(id=1, polygon=[[0, 0], [4, 0], [4, 2], [0, 2], [0, 0]],
                               cohesion=1000, phi=30, gamma_t=18, gamma_sat=20)])
    ground['audit'] = audit_geometry(ground)
    mesh = mesh_ground(ground, 1, split_water=False)
    return soil_fixture(ground, mesh, young=10000, poisson=.3, dilation=0,
                        fixed_fs=1, sparse_lu=True)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--book', type=Path, required=True)
    p.add_argument('--out', type=Path, required=True)
    a = p.parse_args()
    a.out.mkdir(parents=True, exist_ok=False)
    records = []
    for case in ['replay', 'reuse', 'bound_reject']:
        data = fixture()
        data['name'] = case
        data['settings']['SRM_REUSE_STATIC_FS1'] = int(case != 'replay')
        if case == 'bound_reject':
            # Deliberately artificial upper bound: test the rejection path,
            # rather than claiming this strong rectangle has that bound.
            data['settings'].update(SRM_FIXED_FS=1.2, SRM_GLOBAL_FS_UPPER=1.1)
            data['expectedAnalysisError'] = 'INPUT_ERROR'
            data['checkNoFsResult'] = True
        path = a.out / (case + '.json')
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf8')
        out = a.out / (case + '_run')
        with (a.out / (case + '.console.txt')).open('w', encoding='utf8') as log:
            subprocess.run(['pwsh', '-NoProfile', '-File', str(ROOT / 'tests/run_groundwater_fixture.ps1'),
                            '-Book', str(a.book.resolve()), '-Fixture', str(path.resolve()),
                            '-Out', str(out.resolve())], stdout=log, stderr=subprocess.STDOUT,
                           check=True, cwd=ROOT)
        result = out / ('expected_failure.json' if case == 'bound_reject' else 'result.json')
        records.append(json.loads(result.read_text(encoding='utf-8-sig')))
    replay, reuse, rejected = records
    assert [replay['srm_fs1_reuse_count'], reuse['srm_fs1_reuse_count']] == [0, 1]
    differences = {}
    for key in ['stress', 'disp', 'metrics']:
        x, y = np.asarray(replay[key], dtype=float), np.asarray(reuse[key], dtype=float)
        assert x.shape == y.shape
        differences[key] = float(np.max(np.abs(x-y)))
        np.testing.assert_allclose(x, y, rtol=1e-9, atol=1e-9)
    for result in [replay, reuse]:
        assert result['status'].startswith('PASS|')
        assert abs(result['metrics'][0] - 144) < 1e-7
        assert abs(result['metrics'][2] - 148) < 1e-7
    assert 'INPUT_ERROR' in rejected['status']
    assert all(abs(rejected['metrics'][i]) < 1e-12 for i in [4, 6, 7])
    report = dict(passed=True, max_absolute_differences=differences,
                  reuse_counts=[0, 1], rejected_status=rejected['status'])
    (a.out / 'result.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf8')
    print(json.dumps(report, ensure_ascii=True))


if __name__ == '__main__':
    main()
