"""Derive focused regressions from the existing fixed-stress validation models."""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT = ROOT / 'tmp' / 'issues108_109_fixtures'


def read(name):
    return json.loads((ROOT / 'fixtures' / name).read_text(encoding='utf-8'))


def save(name, model):
    model['name'] = name
    (OUT / (name + '.json')).write_text(json.dumps(model, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')


def main():
    OUT.mkdir(parents=True, exist_ok=False)
    for label, pairs in [('single', [(1, 3, 1e-5)]), ('both', [(1, 3, 1e-5), (2, 1, 1e-5)]),
                         ('reversed', [(2, 1, 1e-5), (1, 3, 1e-5)]), ('opposite', [(1, 3, 1e-5), (2, 1, -1e-5)])]:
        m = read('issue49_57/noflow_internal.json')
        m['water']['drainSets'] = [['D', e, side, 'FLUX', '', q, 'shared face'] for e, side, q in pairs]
        m['expectedAnalysisError'] = 'FLUX'
        save('issue108_internal_' + label, m)
    for kind in ['exterior', 'joint_prescribed', 'joint_continuous']:
        m = read('issue49_57/noflow_' + kind + '.json')
        for row in m['water']['drainSets']:
            if row[3] == 'NOFLOW':
                row[3], row[5] = 'FLUX', 1e-7
        if 'expectedAnalysisError' in m:
            m['expectedAnalysisError'] = 'FLUX'
        save('issue108_' + kind, m)
    for label, duration, dt, interval in [('decimal', 1.2, .15, .1), ('binary', 1.5, .1875, .125)]:
        m = read('fixed_stress/column_smoke.json')
        for node in m['nodes']:
            node[3] = node[4] = 1
        m['loads'] = []
        m['stages'] = [m['stages'][0], [2, 'WAIT', '', 1, 1, 'resume at sixth save']]
        m['water']['stagePlans'] = [[2, 'FIXED_STRESS', '', duration, dt, '', 200, 1e-8, '']]
        m['water']['timeOptions'] = [[2, 'S', 'HOLD', 'INSTANT', 0, 0, interval, '', '', '']]
        save('issue109_' + label, m)
    print('Generated 9 focused fixtures:', OUT)


if __name__ == '__main__':
    main()
