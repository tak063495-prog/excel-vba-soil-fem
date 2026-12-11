"""Known partial submergence at the first water-profile X, in real Excel."""
import argparse
import json
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))
from exssas_ground import audit_geometry, mesh_ground
from exssas_soil import soil_fixture
from check_exssas_result import qualify


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--book', type=Path, required=True)
    p.add_argument('--out', type=Path, required=True)
    p.add_argument('--delta',type=float,default=0,help='Positive horizontal offset of the nearly vertical top vertex')
    a = p.parse_args()
    a.out.mkdir(parents=True, exist_ok=False)
    g = dict(kh=0, gamma_water=10, ground=[[0, 1], [2, 1], [2, 2], [4, 2]],
             water=[[2, 1.5], [3, 2.5]], loads=[dict(active=True, x1=2, x2=4, q=10)],
             source={'kind': 'manufactured vertical first-profile edge'}, search={},
             layers=[dict(id=1, polygon=[[0, 0], [4, 0], [4, 1], [0, 1], [0, 0]],
                          cohesion=100, phi=30, gamma_t=18, gamma_sat=20),
                     dict(id=2, polygon=[[2, 1], [4, 1], [4, 2], [2, 2], [2, 1]],
                          cohesion=20, phi=0, gamma_t=19, gamma_sat=21)])
    g['ground'][2][0]+=a.delta
    g['layers'][1]['polygon'][3][0]+=a.delta
    g['audit'] = audit_geometry(g)
    f = soil_fixture(g, mesh_ground(g, .4, split_water=False), young=10000, poisson=.3,
                     dilation=0, fixed_fs=1, tension_apex=False, sparse_lu=True,
                     native_water_tangent=True)
    f['name'] = 'vertical_exterior_first'
    fixture = a.out / 'fixture.json'
    fixture.write_text(json.dumps(f, ensure_ascii=False, indent=2), encoding='utf8')
    run = a.out / 'run'
    with (a.out / 'console.txt').open('w', encoding='utf8') as log:
        subprocess.run(['pwsh', '-NoProfile', '-File', str(ROOT / 'tests/run_groundwater_fixture.ps1'),
                        '-Book', str(a.book.resolve()), '-Fixture', str(fixture.resolve()),
                        '-Out', str(run.resolve())], stdout=log, stderr=subprocess.STDOUT,
                       check=True, cwd=ROOT)
    native = json.loads((run / 'result.json').read_text(encoding='utf-8-sig'))
    assert native['status'].startswith('PASS|')
    table = json.loads((run / '水圧確認.json').read_text(encoding='utf-8-sig'))
    nodes = {int(r[16]): r for r in table[35:] if len(r) > 20 and isinstance(r[16], (int, float))}
    measured = [sum(r[17] or 0 for r in nodes.values()), sum(r[18] or 0 for r in nodes.values()),
                sum((r[19] or 0)*(r[18] or 0)-(r[20] or 0)*(r[17] or 0) for r in nodes.values())]
    # This elastic fixture isolates the hydraulic boundary and reactions.
    # Triangle on vertical x=2: Fx=1.25 at y=7/6. Triangle on upper
    # horizontal face [2.5,3]: Fy=-1.25 at x=17/6. Moment = -5.
    d=a.delta;rise=1.25/(1-d)
    expected = [rise, -1.25-d*rise, -rise*(1+2*d+(1+d*d)/(6*(1-d)))-85/24]
    assert all(abs(x-y) < 1e-9 for x, y in zip(measured, expected)), measured
    water = f['provenance']['exterior_water_resultant']
    assert all(abs(x-y) < 1e-9 for x, y in zip(water.values(), expected)), water
    assert qualify(f, native, 'INCONSISTENT')['status'] == 'NUMERICAL_CHECK_ONLY'
    assert abs(native['metrics'][1]+1.25) < 1e-4
    assert abs(native['metrics'][2]-native['metrics'][0]-21.25) < 1e-4
    report = dict(passed=True, expected_water_resultant=expected, native_water_resultant=measured,
                  metrics=native['metrics'], minimum_global_Fs_qualified=False)
    (a.out / 'result.json').write_text(json.dumps(report, indent=2), encoding='utf8')
    print(json.dumps(report))


if __name__ == '__main__':
    main()
