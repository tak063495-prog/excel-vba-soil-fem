"""Phase 4A+4B A/B benchmark & accuracy verification on the 1m T6 model (SPARSE_DIRECT=1)."""
from pathlib import Path
import argparse, csv, hashlib, json, shutil, time
import numpy as np
import win32com.client

DEFAULT_CANDIDATE_BUILD = '20261206_PERF_PHASE4_01'
DEFAULT_EXPECTED_NODES = 24568
DEFAULT_EXPECTED_GAUSS = 48468

DRIVER = '''Option Explicit
Public Function PerfPhase4RunGravity(ByVal useSparse As Long, ByVal precMode As String, ByVal ioFast As Long) As Variant
 On Error GoTo Failed
 SuppressUserMessages = True
 Dim ws As Worksheet, r As Long, lastR As Long
 Set ws = ThisWorkbook.Worksheets("ステージ")
 lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
 For r = 2 To lastR
  If UCase$(Trim$(CStr(ws.Cells(r, 2).Value2))) = "SRM" Then ws.Cells(r, 5).Value2 = 0
 Next r
 FEMWriteNumericSetting "NATIVE_SPARSE_DIRECT", CDbl(useSparse)
 FEMWriteTextSetting "NATIVE_PRECISION", precMode
 FEMWriteNumericSetting "IO_FAST_PATH", CDbl(ioFast)
 P0_RunAnalysis
 PerfPhase4RunGravity = Array( _
  AnalysisOK, ResultStatus, AnalysisMessage, FEM_BUILD_STAMP, _
  P3LastCompletedStage, P3SuccessfulIncrementCount, P3GlobalIterationCount, _
  P6FactorizationCount, P6FactorizationReuseCount, _
  RelativeResidualFree, ResidualNormFree, MatrixSymmetryError, _
  P6ReactionSumX, P6ReactionSumY, _
  TimeInput, TimeElementStiffness, TimeAssembly, TimePlastic, TimeOutput, _
  P6ProfFactorMs, P6ProfSolveMs, P6ProfTangentMs, P6ProfAssembleMs, P6ProfEvalMs, _
  FEMMatEvalCalls, FEMMatDeclines, FEMMatTangentCalls, FEMMatTangentElements, _
  P3TangentDirtyRebuildCount, FEMNativeStateCopies, _
  FEMSparseFactorCalls, FEMSparseSolveCalls, FEMSparseReason, _
  P6SolverMode, FEMNativeStatusText(), FEMMatStatusText())
 Exit Function
Failed:
 PerfPhase4RunGravity = Array(False, "ERROR", Err.Description)
End Function
'''


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1048576), b''):
            h.update(chunk)
    return h.hexdigest()


def run_one(source: Path, dest_dir: Path, use_sparse: int, prec_mode: str, io_fast: int = 1, *, pinned=None):
    dest_dir.mkdir(parents=True, exist_ok=False)
    book = dest_dir / 'model_1m.xlsm'
    shutil.copy2(source, book)
    dll_hashes = {}
    libraries = (source.parent / name for name in pinned['dll_sha256']) if pinned else source.parent.glob('*.dll')
    for dll in sorted(libraries):
        shutil.copy2(dll, dest_dir / dll.name)
        dll_hashes[dll.name] = sha256_file(dest_dir / dll.name)
    if pinned and (sha256_file(book) != pinned['book_sha256'] or dll_hashes != pinned['dll_sha256']):
        raise ValueError("Workbook or DLL changed after validation")
    t_excel0 = time.perf_counter()
    app = win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.AutomationSecurity = 1
    try:
        w = app.Workbooks.Open(str(book), UpdateLinks=0)
        for ws in w.Worksheets:
            ws.Unprotect()
        comp = w.VBProject.VBComponents.Add(1)
        comp.Name = 'PerfPhase4QA'
        comp.CodeModule.AddFromString(DRIVER)
        t0 = time.perf_counter()
        raw = list(app.Run("'" + w.Name + "'!PerfPhase4RunGravity", int(use_sparse), str(prec_mode), int(io_fast)))
        macro_wall_s = time.perf_counter() - t0
        w.Close(False)
    finally:
        for wb in list(app.Workbooks):
            wb.Close(False)
        app.Quit()
    total_excel_s = time.perf_counter() - t_excel0
    assert raw[0] is True and raw[1] == 'PASS', raw
    keys = [
        'ok', 'status', 'message', 'build',
        'last_stage', 'increments', 'newton_iters',
        'factorizations', 'factor_reuses',
        'rel_res_free', 'res_norm_free', 'matrix_sym_err',
        'react_x', 'react_y',
        'time_input_s', 'time_elm_stiff_s', 'time_assembly_s', 'time_plastic_s', 'time_output_s',
        'factor_ms', 'solve_ms', 'tangent_ms', 'assemble_ms', 'eval_ms',
        'mat_eval_calls', 'mat_declines', 'mat_tangent_calls', 'mat_tangent_elements',
        'tangent_dirty_rebuilds', 'state_copies',
        'sparse_factor_calls', 'sparse_solve_calls', 'sparse_reason',
        'solver_mode', 'native_status', 'mat_status'
    ]
    rec = dict(zip(keys, raw))
    rec['macro_wall_seconds'] = macro_wall_s
    rec['total_excel_seconds'] = total_excel_s
    rec['dll_sha256'] = dll_hashes
    out_dir = dest_dir / 'model_1m_out' / 'stg01_GRAVITY'
    rec['out_dir'] = str(out_dir)
    return rec


def load_numeric_csv(path: Path):
    data = np.loadtxt(str(path), delimiter=',', skiprows=1, ndmin=2)
    if not np.isfinite(data).all():
        raise ValueError(f'Nonfinite checkpoint value: {path}')
    return data


def numeric_pair(base, candidate, name, header, keys, exact, atol, rtol):
    """Check the complete checkpoint schema, key sequence and every numeric column."""
    arrays = []
    for folder in (base, candidate):
        path = folder / name
        with path.open(encoding='utf-8-sig', newline='') as f:
            actual = next(csv.reader(f), None)
        if actual != header.split(','):
            raise ValueError(f'{path}: unexpected header {actual}')
        data = load_numeric_csv(path)
        if data.shape != (len(keys), len(header.split(','))):
            raise ValueError(f'{path}: unexpected shape {data.shape}')
        if not np.array_equal(data[:, :keys.shape[1]], keys):
            raise ValueError(f'{path}: missing, duplicate or reordered keys')
        arrays.append(data)
    a, b = arrays
    if not np.array_equal(a[:, exact], b[:, exact]):
        raise ValueError(f'{name}: discrete values differ')
    if not np.all(np.abs(a - b) <= np.asarray(atol) + np.asarray(rtol) * np.abs(a)):
        raise ValueError(f'{name}: checkpoint values differ beyond tolerance')
    return a, b


def verify_plastic_csv(p_base: Path, p_cand: Path):
    tables = []
    header = 'elem,gp,ex_pl_cumulative,ey_pl_cumulative,gxy_pl_cumulative,ez_pl_cumulative,mult_cumulative,coverage,successful_increments'.split(',')
    for path in (p_base, p_cand):
        with path.open(encoding='utf-8-sig', newline='') as f:
            rows = list(csv.reader(f))
        if not rows or rows[0] != header or len(rows) < 2 or (len(rows) - 1) % 4:
            raise ValueError(f'{path}: unexpected plastic checkpoint schema or row count')
        for idx, row in enumerate(rows[1:]):
            if len(row) != 9 or row[:2] != [str(idx // 4 + 1), str(idx % 4)]:
                raise ValueError(f'{path}: missing, duplicate or reordered plastic keys')
            values = np.array([float(x) for x in row[2:7]])
            steps = float(row[8])
            if not np.isfinite(values).all() or not np.isfinite(steps):
                raise ValueError(f'{path}: nonfinite plastic checkpoint value')
            if row[7] not in ('FROM_ZERO_STATE', 'PARTIAL_FROM_RESUME') or steps < 0 or steps != int(steps):
                raise ValueError(f'{path}: invalid plastic coverage or increments')
        tables.append(rows)
    r1, r2 = tables
    if len(r1) != len(r2):
        raise ValueError('Plastic checkpoint row counts differ')
    max_diff = 0.0
    for a, b in zip(r1[1:], r2[1:]):
        if a[:2] != b[:2] or a[7:] != b[7:]:
            raise ValueError('Plastic checkpoint keys, coverage or increments differ')
        for i in range(2, 7):
            d = abs(float(a[i]) - float(b[i]))
            if d > max_diff:
                max_diff = d
    return max_diff


def verify_checkpoints(base, candidate, nodes=DEFAULT_EXPECTED_NODES, gauss=DEFAULT_EXPECTED_GAUSS):
    if nodes < 1 or gauss < 4 or gauss % 4:
        raise ValueError('Expected positive node count and complete four-point elements')
    node_keys = np.arange(1, nodes + 1)[:, None]
    gauss_keys = np.column_stack((np.repeat(np.arange(1, gauss // 4 + 1), 4), np.tile(np.arange(4), gauss // 4)))
    bn, cn = numeric_pair(base, candidate, 'node.csv', 'node,x,y,ux,uy,condx,condy', node_keys,
                          [0, 5, 6], [0, 1e-12, 1e-12, 1e-12, 1e-12, 0, 0], [0, 1e-9, 1e-9, 1e-9, 1e-9, 0, 0])
    bg, cg = numeric_pair(base, candidate, 'gauss.csv', 'elem,gp,sx,sy,txy,sz,ex_pl,ey_pl,gxy_pl,ez_pl,mult,f,yielded',
                          gauss_keys, [0, 1, 12], [0, 0] + [1e-8] * 4 + [1e-12] * 5 + [1e-8, 0],
                          [0, 0] + [1e-8] * 4 + [1e-9] * 5 + [1e-8, 0])
    bf, cf = numeric_pair(base, candidate, 'dof.csv', 'dof,locked_sw,locked_ap,bound_disp,cond',
                          np.arange(2 * nodes)[:, None], [0, 4], [0, 1e-10, 1e-10, 1e-10, 0], [0] * 5)
    for data in (bn, cn, bf, cf):
        flags = data[:, -2:] if data.shape[1] == 7 else data[:, -1:]
        if not np.equal(flags, np.trunc(flags)).all():
            raise ValueError('Invalid checkpoint constraint flag')
    if not np.isin(bg[:, 12], [0, 1]).all() or not np.isin(cg[:, 12], [0, 1]).all():
        raise ValueError('Invalid checkpoint yielded flag')
    plas_diff = verify_plastic_csv(base / 'plastic_cumulative.csv', candidate / 'plastic_cumulative.csv')
    with (base / 'plastic_cumulative.csv').open(encoding='utf-8-sig') as f:
        if sum(1 for _ in csv.reader(f)) != gauss + 1:
            raise ValueError('Plastic checkpoint row count does not match gauss.csv')
    if plas_diff > 1e-9:
        raise ValueError(f'plastic_cumulative.csv diff: {plas_diff}')
    return bn, cn, bg, cg, bf, cf, plas_diff


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--baseline', type=Path, required=True)
    ap.add_argument('--candidate', type=Path, required=True)
    ap.add_argument('--out', type=Path, required=True)
    ap.add_argument('--expected-candidate-build', default=DEFAULT_CANDIDATE_BUILD)
    a = ap.parse_args()
    assert a.baseline.resolve() != a.candidate.resolve(), 'Baseline and candidate must differ'
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=False)

    print('1) Running baseline (main, SPARSE_DIRECT=1)...', flush=True)
    base = run_one(a.baseline.resolve(), out / 'baseline_sparse', 1, 'AUTO', 1)
    print(f'   Baseline: build={base["build"]} macro={base["macro_wall_seconds"]:.2f}s excel={base["total_excel_seconds"]:.2f}s plastic={base["time_plastic_s"]:.2f}s fac={base["factor_ms"]:.1f}ms tan={base["tangent_ms"]:.1f}ms asm={base["assemble_ms"]:.1f}ms eval={base["eval_ms"]:.1f}ms', flush=True)

    print('2) Running Phase 4 (SPARSE_DIRECT=1, IO_FAST_PATH=1)...', flush=True)
    cand = run_one(a.candidate.resolve(), out / 'phase4_sparse', 1, 'AUTO', 1)
    print(f'   Phase 4 : build={cand["build"]} macro={cand["macro_wall_seconds"]:.2f}s excel={cand["total_excel_seconds"]:.2f}s plastic={cand["time_plastic_s"]:.2f}s fac={cand["factor_ms"]:.1f}ms tan={cand["tangent_ms"]:.1f}ms asm={cand["assemble_ms"]:.1f}ms eval={cand["eval_ms"]:.1f}ms', flush=True)

    assert base['build'] != cand['build'], (base['build'], cand['build'])
    assert cand['build'] == a.expected_candidate_build, (cand['build'], a.expected_candidate_build)
    assert base['solver_mode'] == 'SPARSE_LDLT' and cand['solver_mode'] == 'SPARSE_LDLT'
    assert cand['sparse_reason'] == 'OK' and cand['sparse_factor_calls'] > 0
    assert base['increments'] == cand['increments']
    assert base['newton_iters'] == cand['newton_iters']
    assert base['factorizations'] == cand['factorizations']

    bd, cd = Path(base['out_dir']), Path(cand['out_dir'])
    bn, cn, bg, cg, bf, cf, plas_diff = verify_checkpoints(bd, cd)

    max_u = float(np.max(np.abs(bn[:, 3:5])))
    du = float(np.max(np.abs(bn[:, 3:5] - cn[:, 3:5])))
    ds_rel = float(np.max(np.abs(bg[:, 2:6] - cg[:, 2:6]) / (1.0 + np.abs(bg[:, 2:6]))))
    dof_diff = float(np.max(np.abs(bf - cf)))

    assert du <= 1e-12 + 1e-9 * max_u, f'disp diff exceeds gate: {du} (max_u={max_u})'
    assert ds_rel <= 1e-8, f'stress rel diff: {ds_rel}'
    assert dof_diff <= 1e-10, f'dof.csv diff: {dof_diff}'
    assert plas_diff <= 1e-9, f'plastic_cumulative.csv diff: {plas_diff}'

    summary = dict(
        passed=True,
        baseline=base,
        phase4=cand,
        comparison=dict(
            baseline_build=base['build'],
            candidate_build=cand['build'],
            nodes=int(bn.shape[0]),
            gauss_points=int(bg.shape[0]),
            max_disp_diff=du,
            max_stress_rel_diff=ds_rel,
            max_dof_csv_diff=dof_diff,
            max_plastic_csv_diff=plas_diff,
            macro_wall_speedup=base['macro_wall_seconds'] / max(cand['macro_wall_seconds'], 1e-9),
            total_excel_speedup=base['total_excel_seconds'] / max(cand['total_excel_seconds'], 1e-9),
            time_plastic_speedup=base['time_plastic_s'] / max(cand['time_plastic_s'], 1e-9),
            factor_speedup=base['factor_ms'] / max(cand['factor_ms'], 1e-9),
            tangent_speedup=base['tangent_ms'] / max(cand['tangent_ms'], 1e-9),
            assemble_speedup=base['assemble_ms'] / max(cand['assemble_ms'], 1e-9),
            eval_speedup=base['eval_ms'] / max(cand['eval_ms'], 1e-9),
        ),
    )
    (out / 'summary.json').write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps(summary['comparison'], indent=2), flush=True)
    print('PASS: Phase 4A+4B 1m SPARSE_DIRECT verified (all 4 checkpoint CSVs matched)', flush=True)


if __name__ == '__main__':
    main()
