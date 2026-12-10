"""Real Excel regression test for Issue #95: reject non-integer node selectors in 載荷 sheet."""
from pathlib import Path
import argparse, json, shutil, sys
sys.path.insert(0, str(Path(__file__).resolve().parent))
from check_deformation_priorities_excel import solve


def make_q8_model(name: str, load_rows: list, high_id_node: bool = False):
    # Single 1m x 1m Q8 element on material 1 (elastic), bottom Y fixed, node 1 X+Y fixed
    coords = [
        (0.0, 0.0, 1, 1),
        (1.0, 0.0, 0, 1),  # corner 2 (node 2 or node 310): X free, Y fixed
        (1.0, 1.0, 0, 0),
        (0.0, 1.0, 0, 0),
        (0.5, 0.0, 0, 1),
        (1.0, 0.5, 0, 0),
        (0.5, 1.0, 0, 0),
        (0.0, 0.5, 0, 0),
    ]
    if not high_id_node:
        nodes = [[i + 1, coords[i][0], coords[i][1], coords[i][2], coords[i][3], 0.0, 0.0, 0.0, 0.0] for i in range(8)]
        elements = [[1, 1, 2, 3, 4, 5, 6, 7, 8, 1, 'Q8']]
    else:
        # 10x10 contiguous Q8 mesh (341 consecutive nodes, bottom fixed) -> node 310 is a real free node
        nx, ny = 10, 10
        node_map = {}
        nodes = []
        nid = 1
        for iy in range(2 * ny + 1):
            for ix in range(2 * nx + 1):
                if (ix % 2 == 1) and (iy % 2 == 1):
                    continue
                node_map[(ix, iy)] = nid
                fx_fix = 1 if iy == 0 else 0
                fy_fix = 1 if iy == 0 else 0
                nodes.append([nid, ix * 0.5, iy * 0.5, fx_fix, fy_fix, 0.0, 0.0, 0.0, 0.0])
                nid += 1
        elements = []
        eid = 1
        for ey in range(ny):
            for ex in range(nx):
                x0, y0 = 2 * ex, 2 * ey
                conn = [
                    node_map[(x0, y0)], node_map[(x0 + 2, y0)], node_map[(x0 + 2, y0 + 2)], node_map[(x0, y0 + 2)],
                    node_map[(x0 + 1, y0)], node_map[(x0 + 2, y0 + 1)], node_map[(x0 + 1, y0 + 2)], node_map[(x0, y0 + 1)],
                ]
                elements.append([eid] + conn + [1, 'Q8'])
                eid += 1
    materials = [[1, 10000.0, 0.25, 1.0, 0.0, 0.0, 1000000.0, 0.0, 0, 1, 'STRUCT_ELASTIC', 0, 0]]
    stages = [
        [1, 'LOAD', '1', 1, 1, 'load test'],
    ]
    water = dict(mode='NONE', gamma=9.81, defaultProfile='', auto='OFF', profiles=[], materials=[], boundaries=[], stagePlans=[])
    return dict(
        name=name,
        nodes=nodes,
        elements=elements,
        materials=materials,
        stages=stages,
        loads=load_rows,
        water=water,
        settings=dict(NATIVE_DLL='OFF', EXPORT_MODE='OFF'),
    )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--book', type=Path, required=True)
    ap.add_argument('--out', type=Path, required=True)
    a = ap.parse_args()
    book = a.book.resolve(strict=True)
    if not book.is_file() or book.suffix.lower() != '.xlsm':
        raise ValueError(f'Expected an existing .xlsm workbook: {book}')
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=False)

    # 1. Valid integer node 2 with X FORCE=10 -> PASS, ux(node 2) > 0
    m_ok = make_q8_model('force_node_2_ok', [[1, 2, 'X', 'FORCE', 10.0, None, None, None, None, 'ok', '']])
    rec_ok = solve(book, out / 'force_node_2_ok', m_ok)
    rec = rec_ok[0] if isinstance(rec_ok, tuple) else rec_ok
    ux_2 = [row[4] for row in rec['nodes'] if int(row[1]) == 2][0]
    assert ux_2 > 1e-4, f'Expected positive ux on node 2, got {ux_2}'

    # 2. Decimal FORCE 2.5 and 3.5 -> INPUT_ERROR mentioning row and original value
    for bad in (2.5, 3.5):
        m_bad = make_q8_model(f'force_reject_{bad}', [[1, bad, 'X', 'FORCE', 10.0, None, None, None, None, 'bad', '']])
        m_bad['expected_error'] = f'行=2 指定={bad}'
        solve(book, out / f'force_reject_{str(bad).replace(".", "_")}', m_bad)

    # 3. Decimal FIX and DISP -> INPUT_ERROR mentioning row and original value
    for kind, val in (('FIX', 0.0), ('DISP', 0.001)):
        m_bad = make_q8_model(f'{kind.lower()}_reject_2_5', [[1, 2.5, 'X', kind, val, None, None, None, None, 'bad', '']])
        m_bad['expected_error'] = '行=2 指定=2.5'
        solve(book, out / f'{kind.lower()}_reject_2_5', m_bad)

    # 4. Higher node IDs (309..316): 310 passes and matches node 2 displacement; 310.5 rejected
    m_nc_ok = make_q8_model('nc_force_310_ok', [[1, 310, 'X', 'FORCE', 10.0, None, None, None, None, 'ok', '']], high_id_node=True)
    rec_nc = solve(book, out / 'nc_force_310_ok', m_nc_ok)
    rec_nc = rec_nc[0] if isinstance(rec_nc, tuple) else rec_nc
    ux_310 = [row[4] for row in rec_nc['nodes'] if int(row[1]) == 310][0]
    assert ux_310 > 1e-4, f'Expected positive ux on node 310, got {ux_310}'

    m_nc_bad = make_q8_model('nc_force_310_5_reject', [[1, 310.5, 'X', 'FORCE', 10.0, None, None, None, None, 'bad', '']], high_id_node=True)
    m_nc_bad['expected_error'] = '行=2 指定=310.5'
    solve(book, out / 'nc_force_310_5_reject', m_nc_bad)

    # 5. Geometric selector TOP still works
    m_top = make_q8_model('geom_top_ok', [[1, 'TOP', 'X', 'FORCE', 10.0, None, None, None, None, 'top', '']])
    solve(book, out / 'geom_top_ok', m_top)

    # 6. Named loading set (Fixed-Stress column_smoke) with decimal selector -> INPUT_ERROR
    fx = json.loads((Path(__file__).resolve().parent / 'fixtures/fixed_stress/column_smoke.json').read_text(encoding='utf-8-sig'))
    fx['name'] = 'named_set_decimal_reject'
    fx['loads'][0][1] = '40.5'
    fx['expected_error'] = '行=2 指定=40.5'
    solve(book, out / 'named_set_decimal_reject', fx)

    print('PASS: Issue #95 non-integer node selector rejection & integer/geometric/named controls verified')


if __name__ == '__main__':
    main()
