"""Phase 3 A/B benchmark & accuracy verification on the 1m T6 model (SPARSE_DIRECT) + GWSeepSolve."""
from pathlib import Path
import argparse, json, shutil, time
import numpy as np
import win32com.client

DRIVER = '''Option Explicit
Public Function PerfPhase3RunGravity(ByVal useSparse As Long, ByVal precMode As String) As Variant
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
 P0_RunAnalysis
 PerfPhase3RunGravity = Array( _
  AnalysisOK, ResultStatus, AnalysisMessage, FEM_BUILD_STAMP, _
  P3LastCompletedStage, P3SuccessfulIncrementCount, P3GlobalIterationCount, _
  P6FactorizationCount, P6FactorizationReuseCount, _
  RelativeResidualFree, ResidualNormFree, MatrixSymmetryError, _
  P6ReactionSumX, P6ReactionSumY, _
  P6ProfFactorMs, P6ProfSolveMs, P6ProfTangentMs, P6ProfAssembleMs, P6ProfEvalMs, _
  FEMMatEvalCalls, FEMMatDeclines, FEMMatTangentCalls, FEMMatTangentElements, _
  P3TangentDirtyRebuildCount, FEMNativeStateCopies, _
  FEMSparseFactorCalls, FEMSparseSolveCalls, FEMSparseReason, _
  P6SolverMode, FEMNativeStatusText(), FEMMatStatusText())
 Exit Function
Failed:
 PerfPhase3RunGravity = Array(False, "ERROR", Err.Description)
End Function
'''


def run_one(source: Path, dest_dir: Path, use_sparse: int, prec_mode: str):
    dest_dir.mkdir(parents=True, exist_ok=False)
    book = dest_dir / 'model_1m.xlsm'
    shutil.copy2(source, book)
    for dll in source.parent.glob('*.dll'):
        shutil.copy2(dll, dest_dir / dll.name)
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
        comp.Name = 'PerfPhase3QA'
        comp.CodeModule.AddFromString(DRIVER)
        t0 = time.perf_counter()
        raw = list(app.Run("'" + w.Name + "'!PerfPhase3RunGravity", int(use_sparse), str(prec_mode)))
        wall_s = time.perf_counter() - t0
        w.Close(False)
    finally:
        for wb in list(app.Workbooks):
            wb.Close(False)
        app.Quit()
    assert raw[0] is True and raw[1] == 'PASS', raw
    keys = [
        'ok', 'status', 'message', 'build',
        'last_stage', 'increments', 'newton_iters',
        'factorizations', 'factor_reuses',
        'rel_res_free', 'res_norm_free', 'matrix_sym_err',
        'react_x', 'react_y',
        'factor_ms', 'solve_ms', 'tangent_ms', 'assemble_ms', 'eval_ms',
        'mat_eval_calls', 'mat_declines', 'mat_tangent_calls', 'mat_tangent_elements',
        'tangent_dirty_rebuilds', 'state_copies',
        'sparse_factor_calls', 'sparse_solve_calls', 'sparse_reason',
        'solver_mode', 'native_status', 'mat_status'
    ]
    rec = dict(zip(keys, raw))
    rec['wall_seconds'] = wall_s
    out_dir = dest_dir / 'model_1m_out' / 'stg01_GRAVITY'
    rec['node_csv'] = str(out_dir / 'node.csv')
    rec['gauss_csv'] = str(out_dir / 'gauss.csv')
    return rec


def load_csv(path: str):
    return np.loadtxt(path, delimiter=',', skiprows=1, ndmin=2)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--baseline', type=Path, required=True)
    ap.add_argument('--candidate', type=Path, required=True)
    ap.add_argument('--out', type=Path, required=True)
    a = ap.parse_args()
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=False)

    print('1) Running baseline (SPARSE_DIRECT=1, original Eigen SimplicialLDLT)...', flush=True)
    base = run_one(a.baseline.resolve(), out / 'baseline_sparse', 1, 'AUTO')
    print(f'   Baseline : wall={base["wall_seconds"]:.2f}s fac={base["factor_ms"]:.1f}ms sol={base["solve_ms"]:.1f}ms tan={base["tangent_ms"]:.1f}ms asm={base["assemble_ms"]:.1f}ms eval={base["eval_ms"]:.1f}ms | mode={base["solver_mode"]} sp={base["sparse_factor_calls"]}/{base["sparse_solve_calls"]} ({base["sparse_reason"]})', flush=True)

    print('2) Running Phase 3 (SPARSE_DIRECT=1, Supernodal AVX2/MT + mapped scatter + Phase 1+2)...', flush=True)
    cand = run_one(a.candidate.resolve(), out / 'phase3_sparse', 1, 'AUTO')
    print(f'   Phase 3  : wall={cand["wall_seconds"]:.2f}s fac={cand["factor_ms"]:.1f}ms sol={cand["solve_ms"]:.1f}ms tan={cand["tangent_ms"]:.1f}ms asm={cand["assemble_ms"]:.1f}ms eval={cand["eval_ms"]:.1f}ms | mode={cand["solver_mode"]} sp={cand["sparse_factor_calls"]}/{cand["sparse_solve_calls"]} ({cand["sparse_reason"]})', flush=True)

    bn = load_csv(base['node_csv']); bg = load_csv(base['gauss_csv'])
    cn = load_csv(cand['node_csv']); cg = load_csv(cand['gauss_csv'])

    assert base['solver_mode'] == 'SPARSE_LDLT', base['solver_mode']
    assert cand['solver_mode'] == 'SPARSE_LDLT', cand['solver_mode']
    assert cand['sparse_reason'] == 'OK', cand['sparse_reason']
    assert base['increments'] == cand['increments'], (base['increments'], cand['increments'])
    assert base['newton_iters'] == cand['newton_iters'], (base['newton_iters'], cand['newton_iters'])
    assert base['factorizations'] == cand['factorizations'], (base['factorizations'], cand['factorizations'])

    max_u = float(np.max(np.abs(bn[:, 3:5])))
    du = float(np.max(np.abs(bn[:, 3:5] - cn[:, 3:5])))
    ds_rel = float(np.max(np.abs(bg[:, 2:6] - cg[:, 2:6]) / (1.0 + np.abs(bg[:, 2:6]))))
    assert du <= 1e-12 + 1e-9 * max_u, f'disp diff exceeds gate: {du} (max_u={max_u})'
    assert ds_rel <= 1e-8, f'stress rel diff: {ds_rel}'

    base_core_ms = base['factor_ms'] + base['solve_ms'] + base['tangent_ms'] + base['eval_ms']
    cand_core_ms = cand['factor_ms'] + cand['solve_ms'] + cand['tangent_ms'] + cand['eval_ms']

    summary = dict(
        passed=True,
        baseline=base,
        phase3=cand,
        comparison=dict(
            nodes=int(bn.shape[0]),
            gauss_points=int(bg.shape[0]),
            max_disp_diff=du,
            max_stress_rel_diff=ds_rel,
            factor_speedup=base['factor_ms'] / max(cand['factor_ms'], 1e-9),
            solve_speedup=base['solve_ms'] / max(cand['solve_ms'], 1e-9),
            tangent_speedup=base['tangent_ms'] / max(cand['tangent_ms'], 1e-9),
            assemble_speedup=base['assemble_ms'] / max(cand['assemble_ms'], 1e-9),
            eval_speedup=base['eval_ms'] / max(cand['eval_ms'], 1e-9),
            compute_core_speedup=base_core_ms / max(cand_core_ms, 1e-9),
            wall_speedup=base['wall_seconds'] / max(cand['wall_seconds'], 1e-9),
            base_core_ms=base_core_ms,
            cand_core_ms=cand_core_ms,
        ),
    )
    (out / 'summary.json').write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps(summary['comparison'], indent=2), flush=True)
    print('PASS: Phase 3 1m SPARSE_DIRECT verified', flush=True)


if __name__ == '__main__':
    main()
