"""Phase 1 A/B benchmark & 0-ULP accuracy verification on the 1m T6 model + GWSeepSolve."""
from pathlib import Path
import argparse, csv, hashlib, json, shutil, time
import numpy as np
import win32com.client

DRIVER = '''Option Explicit
Public Function PerfPhase1RunGravity(ByVal useSparse As Long) As Variant
 On Error GoTo Failed
 SuppressUserMessages = True
 Dim ws As Worksheet, r As Long, lastR As Long
 Set ws = ThisWorkbook.Worksheets("ステージ")
 lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
 For r = 2 To lastR
  If UCase$(Trim$(CStr(ws.Cells(r, 2).Value2))) = "SRM" Then ws.Cells(r, 5).Value2 = 0
 Next r
 FEMWriteNumericSetting "NATIVE_SPARSE_DIRECT", CDbl(useSparse)
 P0_RunAnalysis
 PerfPhase1RunGravity = Array( _
  AnalysisOK, ResultStatus, AnalysisMessage, FEM_BUILD_STAMP, _
  P3LastCompletedStage, P3SuccessfulIncrementCount, P3GlobalIterationCount, _
  P6FactorizationCount, P6FactorizationReuseCount, _
  RelativeResidualFree, ResidualNormFree, MatrixSymmetryError, _
  P6ReactionSumX, P6ReactionSumY, _
  P6ProfFactorMs, P6ProfSolveMs, P6ProfTangentMs, P6ProfAssembleMs, P6ProfEvalMs, _
  FEMMatEvalCalls, FEMMatDeclines, FEMMatTangentCalls, FEMMatTangentElements, _
  P3TangentDirtyRebuildCount, FEMSparseFactorCalls, FEMSparseSolveCalls, _
  P6SolverMode, FEMNativeStatusText(), FEMMatStatusText())
 Exit Function
Failed:
 PerfPhase1RunGravity = Array(False, "ERROR", Err.Description)
End Function
'''


def run_one(source: Path, dest_dir: Path, use_sparse: int):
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
        comp.Name = 'PerfPhase1QA'
        comp.CodeModule.AddFromString(DRIVER)
        t0 = time.perf_counter()
        raw = list(app.Run("'" + w.Name + "'!PerfPhase1RunGravity", int(use_sparse)))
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
        'tangent_dirty_rebuilds', 'sparse_factors', 'sparse_solves',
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
    ap.add_argument('--sparse', type=int, default=1)
    a = ap.parse_args()
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=False)

    print(f'Running baseline (sparse={a.sparse})...', flush=True)
    base = run_one(a.baseline.resolve(), out / 'baseline', a.sparse)
    print(f'Baseline done: wall={base["wall_seconds"]:.2f}s tan={base["tangent_ms"]:.1f}ms asm={base["assemble_ms"]:.1f}ms fac={base["factor_ms"]:.1f}ms eval={base["eval_ms"]:.1f}ms tan_elems={base["mat_tangent_elements"]}', flush=True)

    print(f'Running candidate (sparse={a.sparse})...', flush=True)
    cand = run_one(a.candidate.resolve(), out / 'candidate', a.sparse)
    print(f'Candidate done: wall={cand["wall_seconds"]:.2f}s tan={cand["tangent_ms"]:.1f}ms asm={cand["assemble_ms"]:.1f}ms fac={cand["factor_ms"]:.1f}ms eval={cand["eval_ms"]:.1f}ms tan_elems={cand["mat_tangent_elements"]}', flush=True)

    bn = load_csv(base['node_csv'])
    cn = load_csv(cand['node_csv'])
    bg = load_csv(base['gauss_csv'])
    cg = load_csv(cand['gauss_csv'])
    assert bn.shape == cn.shape and bg.shape == cg.shape, (bn.shape, cn.shape, bg.shape, cg.shape)
    max_node_diff = float(np.max(np.abs(bn - cn)))
    max_gauss_diff = float(np.max(np.abs(bg - cg)))
    sym_diff = abs(float(base['matrix_sym_err']) - float(cand['matrix_sym_err']))
    res_diff = abs(float(base['rel_res_free']) - float(cand['rel_res_free']))

    assert base['increments'] == cand['increments'], (base['increments'], cand['increments'])
    assert base['newton_iters'] == cand['newton_iters'], (base['newton_iters'], cand['newton_iters'])
    assert base['factorizations'] == cand['factorizations'], (base['factorizations'], cand['factorizations'])
    assert max_node_diff == 0.0, f'Node CSV mismatch: {max_node_diff}'
    assert max_gauss_diff == 0.0, f'Gauss CSV mismatch: {max_gauss_diff}'
    assert sym_diff == 0.0, f'MatrixSymmetryError mismatch: {sym_diff}'
    assert res_diff == 0.0, f'RelativeResidualFree mismatch: {res_diff}'

    summary = dict(
        passed=True,
        use_sparse=a.sparse,
        baseline=base,
        candidate=cand,
        comparison=dict(
            nodes=int(bn.shape[0]),
            gauss_points=int(bg.shape[0]),
            max_node_diff=max_node_diff,
            max_gauss_diff=max_gauss_diff,
            matrix_sym_err_diff=sym_diff,
            rel_res_free_diff=res_diff,
            wall_speedup=base['wall_seconds'] / max(cand['wall_seconds'], 1e-9),
            tangent_speedup=base['tangent_ms'] / max(cand['tangent_ms'], 1e-9),
            assemble_speedup=base['assemble_ms'] / max(cand['assemble_ms'], 1e-9),
            tangent_elements_ratio=cand['mat_tangent_elements'] / max(base['mat_tangent_elements'], 1),
        ),
    )
    (out / 'summary.json').write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps(summary['comparison'], indent=2), flush=True)
    print('PASS: 1m GRAVITY 0-ULP bit-identical verification & benchmark succeeded', flush=True)


if __name__ == '__main__':
    main()
