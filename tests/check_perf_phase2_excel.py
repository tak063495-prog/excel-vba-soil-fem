"""Phase 2 A/B benchmark & accuracy verification on the 1m T6 model (BAND AUTO + STRICT)."""
from pathlib import Path
import argparse, json, shutil, time
import numpy as np
import win32com.client

DRIVER = '''Option Explicit
Public Function PerfPhase2RunGravity(ByVal useSparse As Long, ByVal precMode As String) As Variant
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
 PerfPhase2RunGravity = Array( _
  AnalysisOK, ResultStatus, AnalysisMessage, FEM_BUILD_STAMP, _
  P3LastCompletedStage, P3SuccessfulIncrementCount, P3GlobalIterationCount, _
  P6FactorizationCount, P6FactorizationReuseCount, _
  RelativeResidualFree, ResidualNormFree, MatrixSymmetryError, _
  P6ReactionSumX, P6ReactionSumY, _
  P6ProfFactorMs, P6ProfSolveMs, P6ProfTangentMs, P6ProfAssembleMs, P6ProfEvalMs, _
  FEMMatEvalCalls, FEMMatDeclines, FEMMatTangentCalls, FEMMatTangentElements, _
  P3TangentDirtyRebuildCount, FEMNativeStateCopies, _
  P6SolverMode, FEMNativeStatusText(), FEMMatStatusText())
 Exit Function
Failed:
 PerfPhase2RunGravity = Array(False, "ERROR", Err.Description)
End Function
'''


def run_one(source: Path, dest_dir: Path, use_sparse: int, prec_mode: str, skip_band_fast: bool = False):
    dest_dir.mkdir(parents=True, exist_ok=False)
    book = dest_dir / 'model_1m.xlsm'
    shutil.copy2(source, book)
    for dll in source.parent.glob('*.dll'):
        if skip_band_fast and dll.name.lower() == 'soilfem_band_fast_x64.dll':
            continue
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
        comp.Name = 'PerfPhase2QA'
        comp.CodeModule.AddFromString(DRIVER)
        t0 = time.perf_counter()
        raw = list(app.Run("'" + w.Name + "'!PerfPhase2RunGravity", int(use_sparse), str(prec_mode)))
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

    print('1) Running baseline (BAND, AUTO -> hijacked by STRICT_X87)...', flush=True)
    base = run_one(a.baseline.resolve(), out / 'baseline_band', 0, 'AUTO')
    print(f'   Baseline : wall={base["wall_seconds"]:.2f}s fac={base["factor_ms"]:.1f}ms sol={base["solve_ms"]:.1f}ms tan={base["tangent_ms"]:.1f}ms eval={base["eval_ms"]:.1f}ms | {base["native_status"]}', flush=True)

    print('2) Running Phase 2 (BAND, STRICT parallel x87, without band_fast)...', flush=True)
    cand_strict = run_one(a.candidate.resolve(), out / 'phase2_band_strict', 0, 'STRICT', skip_band_fast=True)
    print(f'   P2 STRICT: wall={cand_strict["wall_seconds"]:.2f}s fac={cand_strict["factor_ms"]:.1f}ms sol={cand_strict["solve_ms"]:.1f}ms tan={cand_strict["tangent_ms"]:.1f}ms eval={cand_strict["eval_ms"]:.1f}ms | {cand_strict["native_status"]}', flush=True)

    print('3) Running Phase 2 (BAND, AUTO panel AVX2/FMA + MT)...', flush=True)
    cand_auto = run_one(a.candidate.resolve(), out / 'phase2_band_auto', 0, 'AUTO')
    print(f'   P2 AUTO  : wall={cand_auto["wall_seconds"]:.2f}s fac={cand_auto["factor_ms"]:.1f}ms sol={cand_auto["solve_ms"]:.1f}ms tan={cand_auto["tangent_ms"]:.1f}ms eval={cand_auto["eval_ms"]:.1f}ms | {cand_auto["native_status"]}', flush=True)

    bn = load_csv(base['node_csv']); bg = load_csv(base['gauss_csv'])
    sn = load_csv(cand_strict['node_csv']); sg = load_csv(cand_strict['gauss_csv'])
    an = load_csv(cand_auto['node_csv']); ag = load_csv(cand_auto['gauss_csv'])

    strict_node_diff = float(np.max(np.abs(bn - sn)))
    strict_gauss_diff = float(np.max(np.abs(bg - sg)))
    assert strict_node_diff == 0.0, f'STRICT node diff: {strict_node_diff}'
    assert strict_gauss_diff == 0.0, f'STRICT gauss diff: {strict_gauss_diff}'
    assert base['increments'] == cand_strict['increments'] == cand_auto['increments']
    assert base['newton_iters'] == cand_strict['newton_iters'] == cand_auto['newton_iters']
    assert base['factorizations'] == cand_strict['factorizations'] == cand_auto['factorizations']

    # Repository SIMD gate: max|u_fast - u_ref| <= 1e-12 + 1e-9 * max|u_ref|
    max_u = float(np.max(np.abs(bn[:, 3:5])))
    auto_du = float(np.max(np.abs(bn[:, 3:5] - an[:, 3:5])))
    auto_ds_rel = float(np.max(np.abs(bg[:, 2:6] - ag[:, 2:6]) / (1.0 + np.abs(bg[:, 2:6]))))
    assert auto_du <= 1e-12 + 1e-9 * max_u, f'AUTO disp diff exceeds gate: {auto_du} (max_u={max_u})'
    assert auto_ds_rel <= 1e-8, f'AUTO stress rel diff: {auto_ds_rel}'
    assert 'band_fast=NATIVE(soilfem_band_fast_x64.dll;STRICT_X87;factor=0;solve=0)' in cand_auto['native_status'], cand_auto['native_status']

    summary = dict(
        passed=True,
        baseline=base,
        phase2_strict=cand_strict,
        phase2_auto=cand_auto,
        comparison=dict(
            nodes=int(bn.shape[0]),
            gauss_points=int(bg.shape[0]),
            strict_max_node_diff=strict_node_diff,
            strict_max_gauss_diff=strict_gauss_diff,
            strict_factor_speedup=base['factor_ms'] / max(cand_strict['factor_ms'], 1e-9),
            strict_eval_speedup=base['eval_ms'] / max(cand_strict['eval_ms'], 1e-9),
            strict_wall_speedup=base['wall_seconds'] / max(cand_strict['wall_seconds'], 1e-9),
            auto_max_disp_diff=auto_du,
            auto_max_stress_rel_diff=auto_ds_rel,
            auto_factor_speedup=base['factor_ms'] / max(cand_auto['factor_ms'], 1e-9),
            auto_tangent_speedup=base['tangent_ms'] / max(cand_auto['tangent_ms'], 1e-9),
            auto_eval_speedup=base['eval_ms'] / max(cand_auto['eval_ms'], 1e-9),
            auto_wall_speedup=base['wall_seconds'] / max(cand_auto['wall_seconds'], 1e-9),
        ),
    )
    (out / 'summary.json').write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps(summary['comparison'], indent=2), flush=True)
    print('PASS: Phase 2 1m BAND STRICT (0-ULP) + AUTO (panel AVX2+MT) verified', flush=True)


if __name__ == '__main__':
    main()
