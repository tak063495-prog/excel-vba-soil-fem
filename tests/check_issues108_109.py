"""Independent checks of real Excel drain flux and resumed time checkpoints."""
import argparse
import csv
import json
import math
from pathlib import Path

import numpy as np


def read(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def compare_csv(a, b):
    with a.open(encoding='utf-8-sig', newline='') as f:
        ra = list(csv.reader(f))
    with b.open(encoding='utf-8-sig', newline='') as f:
        rb = list(csv.reader(f))
    assert len(ra) == len(rb), (a.name, len(ra), len(rb))
    for rowa, rowb in zip(ra, rb):
        assert len(rowa) == len(rowb), a.name
        for x, y in zip(rowa, rowb):
            try:
                u, v = float(x), float(y)
            except ValueError:
                assert x == y, (a.name, x, y)
            else:
                assert math.isfinite(u) and math.isfinite(v), a.name
                assert abs(u - v) <= 1e-10 + 1e-12 * max(abs(u), abs(v)), (a.name, u, v)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--root', type=Path, required=True)
    ap.add_argument('--resume-root', type=Path, required=True)
    ap.add_argument('--out', type=Path, required=True)
    args = ap.parse_args()
    fixtures = Path(__file__).parent / 'tmp/issues108_109_fixtures'
    report = dict(status='PASS', rejected=[], flux=[], resumed=[])
    for name in ['internal_single', 'internal_both', 'internal_reversed', 'internal_opposite', 'joint_continuous']:
        result = read(args.root / ('issue108_' + name) / 'expected_failure.json')
        assert result['status'].startswith('INPUT_ERROR|') and 'FLUX' in result['status']
        report['rejected'].append(name)
    for name in ['exterior', 'joint_prescribed']:
        label = 'issue108_' + name
        folder = args.root / label
        assert read(folder / 'result.json')['status'].startswith('PASS|')
        model = read(fixtures / (label + '.json'))
        coords = {n[0]: np.array(n[1:3]) for n in model['nodes']}
        expected = 0.
        for row in model['water']['drainSets']:
            if row[3] != 'FLUX':
                continue
            _, eid, side, _, _, q, *_ = row
            element = model['elements'][eid - 1]
            a, b, mid = [coords[element[i + 1]] for i in [side - 1, side % 4, side + 3]]
            xi, w = np.polynomial.legendre.leggauss(16)
            deriv = (xi[:, None] - .5) * a + (xi[:, None] + .5) * b - 2 * xi[:, None] * mid
            length = float(w @ np.linalg.norm(deriv, axis=1))
            thickness = model['materials'][element[9] - 1][3]
            expected += q * length * thickness
        history = read(folder / '時間履歴.json')[1:]
        duration = sum(float(row[3]) for row in history)
        actual = sum(float(row[16]) for row in history) / duration
        assert abs(actual - expected) < 1e-14, (name, actual, expected)
        report['flux'].append(dict(case=name, expected_m3_s=expected, actual_m3_s=actual))
    for name, interval in [('binary', .125), ('decimal', .1)]:
        folder = args.resume_root / ('issue109_' + name)
        assert read(folder / 'result.json')['status'].startswith('PASS|')
        assert read(folder / 'resume.json')['status'].startswith('PASS|')
        history = read(folder / '時間履歴.json')[1:]
        assert len(history) == 12
        assert [r[0] for r in history] == [f'C{i:06}' for i in range(1, 13)]
        assert all(abs(r[2] - (i + 1) * interval) < 1e-12 and r[3] > interval / 2 for i, r in enumerate(history))
        roots = sorted(folder.glob('*_out/time_*'))
        assert len(roots) == 2, roots
        assert sorted(p.name for p in roots[1].iterdir() if p.is_dir()) == [f'C{i:06}' for i in range(7, 13)]
        for i in range(7, 13):
            a, b = [root / f'C{i:06}' for root in roots]
            for file in ['node.csv', 'gauss.csv', 'dof.csv', 'fixed_stress.csv', 'fixed_stress_volume.csv']:
                compare_csv(a / file, b / file)
        report['resumed'].append(dict(case=name, fresh_steps=12, resumed_steps=6, next_time_s=7 * interval,
                                      compared='IDs, time steps, pressure, displacement, stress, locked loads and water volume'))
    args.out.write_text(json.dumps(report, indent=2) + '\n')
    print(json.dumps(report, indent=2))


if __name__ == '__main__':
    main()
