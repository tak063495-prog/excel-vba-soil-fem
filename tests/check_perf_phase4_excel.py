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


def run_one(source: Path, dest_dir: Path, use_sparse: int, prec_mode: str, io_fast: int = 1):
    dest_dir.mkdir(parents=True, exist_ok=False)
    book = dest_dir / 'model_1m.xlsm'
    shutil.copy2(source, book)
    dll_hashes = {}
    for dll in sorted(source.parent.glob('*.dll')):
        shutil.copy2(dll, dest_dir / dll.name)
        dll_hashes[dll.name] = sha256_file(dll)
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
    return np.loadtxt(str(path), delimiter=',', skiprows=1, ndmin=2)


def verify_plastic_csv(p_base: Path, p_cand: Path):
    r1 = list(csv.reader(p_base.open(encoding='utf-8-sig')))
    r2 = list(csv.reader(p_cand.open(encoding='utf-8-sig')))
    assert r1[0] == r2[0], (r1[0], r2[0])
    assert len(r1) == len(r2), (len(r1), len(r2))
    max_diff = 0.0
    for a, b in zip(r1[1:], r2[1:]):
        assert a[0] == b[0] and a[1] == b[1] and a[7] == b[7] and a[8] == b[8], (a, b)
        for i in range(2, 7):
            d = abs(float(a[i]) - float(b[i]))
            if d > max_diff:
                max_diff = d
    return max_diff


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
    bn, cn = load_numeric_csv(bd / 'node.csv'), load_numeric_csv(cd / 'node.csv')
    bg, cg = load_numeric_csv(bd / 'gauss.csv'), load_numeric_csv(cd / 'gauss.csv')
    bf, cf = load_numeric_csv(bd / 'dof.csv'), load_numeric_csv(cd / 'dof.csv')
    assert bn.shape == cn.shape and bn.shape[0] == DEFAULT_EXPECTED_NODES, (bn.shape, cn.shape)
    assert bg.shape == cg.shape and bg.shape[0] == DEFAULT_EXPECTED_GAUSS, (bg.shape, cg.shape)
    assert bf.shape == cf.shape, (bf.shape, cf.shape)

    max_u = float(np.max(np.abs(bn[:, 3:5])))
    du = float(np.max(np.abs(bn[:, 3:5] - cn[:, 3:5])))
    ds_rel = float(np.max(np.abs(bg[:, 2:6] - cg[:, 2:6]) / (1.0 + np.abs(bg[:, 2:6]))))
    dof_diff = float(np.max(np.abs(bf - cf)))
    plas_diff = verify_plastic_csv(bd / 'plastic_cumulative.csv', cd / 'plastic_cumulative.csv')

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
