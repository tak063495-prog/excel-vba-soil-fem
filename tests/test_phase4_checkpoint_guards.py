"""Regression coverage for Issues #105 and #106; no Excel process required."""
import csv
from pathlib import Path
import shutil

import pytest

from check_issue104_tangent_reuse_excel import prepare_workspace
from check_perf_phase4_excel import verify_checkpoints


def test_existing_output_is_preserved(tmp_path):
    source = tmp_path / 'source.xlsm'
    source.write_bytes(b'workbook')
    out = tmp_path / 'existing'
    out.mkdir()
    marker = out / 'keep.txt'
    marker.write_bytes(b'keep')
    with pytest.raises(FileExistsError):
        prepare_workspace(source, out)
    assert marker.read_bytes() == b'keep'
    with pytest.raises(FileExistsError):
        prepare_workspace(source, tmp_path)
    assert source.read_bytes() == b'workbook'
    assert marker.read_bytes() == b'keep'


def test_invalid_input_is_checked_before_output(tmp_path):
    out = tmp_path / 'new'
    with pytest.raises(FileNotFoundError):
        prepare_workspace(tmp_path / 'missing.xlsm', out)
    assert not out.exists()
    with pytest.raises(ValueError):
        prepare_workspace(tmp_path, out)
    assert not out.exists()


def test_new_workspace_copies_inputs(tmp_path):
    source = tmp_path / 'source.xlsm'
    source.write_bytes(b'workbook')
    (tmp_path / 'solver.dll').write_bytes(b'dll')
    out = tmp_path / 'new'
    book = prepare_workspace(source, out)
    assert book.read_bytes() == source.read_bytes()
    assert (out / 'solver.dll').read_bytes() == b'dll'


def write_csv(path, header, rows):
    with path.open('w', encoding='utf-8', newline='') as f:
        writer = csv.writer(f)
        writer.writerow(header.split(','))
        writer.writerows(rows)


@pytest.fixture
def checkpoints(tmp_path):
    base, cand = tmp_path / 'base', tmp_path / 'candidate'
    base.mkdir()
    write_csv(base / 'node.csv', 'node,x,y,ux,uy,condx,condy',
              [[1, 0, 0, .001, -.002, 0, 1], [2, 1, 0, .003, -.004, 1, 0]])
    write_csv(base / 'gauss.csv', 'elem,gp,sx,sy,txy,sz,ex_pl,ey_pl,gxy_pl,ez_pl,mult,f,yielded',
              [[1, gp, 10, 20, 1, 5, .01, .02, .03, .04, .05, -1, 0] for gp in range(4)])
    write_csv(base / 'dof.csv', 'dof,locked_sw,locked_ap,bound_disp,cond',
              [[dof, 0, .1, .001, dof % 2] for dof in range(4)])
    write_csv(base / 'plastic_cumulative.csv',
              'elem,gp,ex_pl_cumulative,ey_pl_cumulative,gxy_pl_cumulative,ez_pl_cumulative,mult_cumulative,coverage,successful_increments',
              [[1, gp, .01, .02, .03, .04, .05, 'FROM_ZERO_STATE', 3] for gp in range(4)])
    shutil.copytree(base, cand)
    return base, cand


def test_matching_checkpoints_pass(checkpoints):
    assert verify_checkpoints(*checkpoints, nodes=2, gauss=4)[-1] == 0


@pytest.mark.parametrize('name,width', [('node.csv', 7), ('gauss.csv', 13), ('dof.csv', 5), ('plastic_cumulative.csv', 9)])
def test_every_column_is_checked(checkpoints, name, width):
    base, cand = checkpoints
    path = cand / name
    original = path.read_text()
    for col in range(width):
        rows = list(csv.reader(original.splitlines()))
        rows[1][col] = 'PARTIAL_FROM_RESUME' if name == 'plastic_cumulative.csv' and col == 7 else str(float(rows[1][col]) + 1)
        write_csv(path, ','.join(rows[0]), rows[1:])
        with pytest.raises(ValueError):
            verify_checkpoints(base, cand, nodes=2, gauss=4)


@pytest.mark.parametrize('name,col', [('node.csv', 3), ('gauss.csv', 6), ('dof.csv', 2), ('plastic_cumulative.csv', 2)])
@pytest.mark.parametrize('value', ['nan', 'inf', '-inf'])
def test_nonfinite_values_are_rejected(checkpoints, name, col, value):
    base, cand = checkpoints
    path = cand / name
    rows = list(csv.reader(path.read_text().splitlines()))
    rows[1][col] = value
    write_csv(path, ','.join(rows[0]), rows[1:])
    with pytest.raises(ValueError, match='[Nn]onfinite'):
        verify_checkpoints(base, cand, nodes=2, gauss=4)


@pytest.mark.parametrize('name', ['node.csv', 'gauss.csv', 'dof.csv', 'plastic_cumulative.csv'])
def test_duplicate_keys_on_both_sides_are_rejected(checkpoints, name):
    for folder in checkpoints:
        path = folder / name
        rows = list(csv.reader(path.read_text().splitlines()))
        rows[2] = rows[1]
        write_csv(path, ','.join(rows[0]), rows[1:])
    with pytest.raises(ValueError, match='keys'):
        verify_checkpoints(*checkpoints, nodes=2, gauss=4)
