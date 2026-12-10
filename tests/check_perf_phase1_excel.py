"""Phase 1 A/B benchmark & 0-ULP accuracy verification on the 1m T6 model."""
from pathlib import Path
import argparse, hashlib, json, shutil, time
import numpy as np
import win32com.client

REQUIRED_DLLS = (
    'soilfem_band_fast_x64.dll',
    'soilfem_native_x64.dll',
    'soilfem_sparse_x64.dll',
)
DEFAULT_CANDIDATE_BUILD = '20261206_PERF_PHASE1_01'
DEFAULT_EXPECTED_NODES = 24568
DEFAULT_EXPECTED_GAUSS = 48468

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
  FEMSparseReason, P6SolverMode, FEMNativeStatusText(), FEMMatStatusText())
 Exit Function
Failed:
 PerfPhase1RunGravity = Array(False, "ERROR", Err.Description)
End Function
'''


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1048576), b''):
            h.update(chunk)
    return h.hexdigest()


def collect_dll_hashes(folder: Path) -> dict[str, str]:
    hashes = {}
    for name in REQUIRED_DLLS:
        p = folder / name
        if not p.is_file():
            raise ValueError(f'Missing required DLL beside workbook: {p}')
        hashes[name] = sha256_file(p)
    return hashes


def validate_inputs(baseline: Path, candidate: Path) -> tuple[dict[str, str], dict[str, str]]:
    b_res = baseline.resolve()
    c_res = candidate.resolve()
    if not b_res.is_file():
        raise ValueError(f'Baseline workbook not found: {b_res}')
    if not c_res.is_file():
        raise ValueError(f'Candidate workbook not found: {c_res}')
    if b_res == c_res:
        raise ValueError(f'Baseline and candidate must not be the same workbook: {b_res}')
    if sha256_file(b_res) == sha256_file(c_res):
        raise ValueError('Baseline and candidate workbooks are byte-identical.')
    b_dlls = collect_dll_hashes(b_res.parent)
    c_dlls = collect_dll_hashes(c_res.parent)
    for name in REQUIRED_DLLS:
        if b_dlls[name] != c_dlls[name]:
            raise ValueError(
                f'Phase 1 is pure-VBA A/B comparison, but DLL {name} differs '
                f'(baseline={b_dlls[name][:12]}, candidate={c_dlls[name][:12]}).'
            )
    return b_dlls, c_dlls


def validate_ab_records(
    base: dict,
    cand: dict,
    bn_rows: int,
    cn_rows: int,
    bg_rows: int,
    cg_rows: int,
    use_sparse: int,
    expected_candidate_build: str = DEFAULT_CANDIDATE_BUILD,
    expected_baseline_build: str = '',
    expected_nodes: int = DEFAULT_EXPECTED_NODES,
    expected_gauss: int = DEFAULT_EXPECTED_GAUSS,
):
    b_build = str(base.get('build', '')).strip()
    c_build = str(cand.get('build', '')).strip()
    if not b_build or not c_build:
        raise ValueError(f'Missing FEM_BUILD_STAMP: baseline={b_build!r}, candidate={c_build!r}')
    if b_build == c_build:
        raise ValueError(f'Baseline and candidate reported identical build stamp: {b_build!r}')
    if expected_candidate_build and c_build != expected_candidate_build:
        raise ValueError(
            f'Candidate build stamp mismatch: got {c_build!r}, expected {expected_candidate_build!r} '
            f'(baseline was {b_build!r}; check for swapped arguments).'
        )
    if expected_baseline_build and b_build != expected_baseline_build:
        raise ValueError(
            f'Baseline build stamp mismatch: got {b_build!r}, expected {expected_baseline_build!r}.'
        )
    if expected_candidate_build and b_build == expected_candidate_build:
        raise ValueError(f'Baseline appears to already be candidate build {b_build!r}.')

    if bn_rows != cn_rows or bg_rows != cg_rows:
        raise ValueError(f'CSV row count mismatch: nodes={bn_rows}/{cn_rows}, gauss={bg_rows}/{cg_rows}')
    if expected_nodes > 0 and bn_rows != expected_nodes:
        raise ValueError(f'Unexpected node row count: got {bn_rows}, expected {expected_nodes}')
    if expected_gauss > 0 and bg_rows != expected_gauss:
        raise ValueError(f'Unexpected gauss row count: got {bg_rows}, expected {expected_gauss}')

    for label, rec in (('baseline', base), ('candidate', cand)):
        mode = str(rec.get('solver_mode', '')).strip()
        sp_fac = int(rec.get('sparse_factors', 0))
        sp_sol = int(rec.get('sparse_solves', 0))
        if use_sparse == 1:
            if mode != 'SPARSE_LDLT' or sp_fac <= 0 or sp_sol <= 0:
                raise ValueError(
                    f'{label} did not use SPARSE_LDLT as requested '
                    f'(mode={mode!r}, sparse_factors={sp_fac}, sparse_solves={sp_sol}, reason={rec.get("sparse_reason")!r}).'
                )
        else:
            if mode == 'SPARSE_LDLT' or sp_fac != 0 or sp_sol != 0:
                raise ValueError(
                    f'{label} unexpectedly used sparse solver when --sparse 0 '
                    f'(mode={mode!r}, sparse_factors={sp_fac}, sparse_solves={sp_sol}).'
                )


def run_one(source: Path, dest_dir: Path, use_sparse: int):
    dest_dir.mkdir(parents=True, exist_ok=False)
    book = dest_dir / 'model_1m.xlsm'
    shutil.copy2(source, book)
    dll_hashes = collect_dll_hashes(source.parent)
    for name in REQUIRED_DLLS:
        shutil.copy2(source.parent / name, dest_dir / name)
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
        comp.Name = 'PerfPhase1QA'
        comp.CodeModule.AddFromString(DRIVER)
        t0 = time.perf_counter()
        raw = list(app.Run("'" + w.Name + "'!PerfPhase1RunGravity", int(use_sparse)))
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
        'factor_ms', 'solve_ms', 'tangent_ms', 'assemble_ms', 'eval_ms',
        'mat_eval_calls', 'mat_declines', 'mat_tangent_calls', 'mat_tangent_elements',
        'tangent_dirty_rebuilds', 'sparse_factors', 'sparse_solves',
        'sparse_reason', 'solver_mode', 'native_status', 'mat_status'
    ]
    rec = dict(zip(keys, raw))
    rec['wall_seconds'] = macro_wall_s
    rec['macro_wall_seconds'] = macro_wall_s
    rec['total_excel_seconds'] = total_excel_s
    rec['dll_sha256'] = dll_hashes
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
    ap.add_argument('--expected-candidate-build', default=DEFAULT_CANDIDATE_BUILD)
    ap.add_argument('--expected-baseline-build', default='')
    ap.add_argument('--expected-nodes', type=int, default=DEFAULT_EXPECTED_NODES)
    ap.add_argument('--expected-gauss', type=int, default=DEFAULT_EXPECTED_GAUSS)
    a = ap.parse_args()

    validate_inputs(a.baseline, a.candidate)
    out = a.out.resolve()
    out.mkdir(parents=True, exist_ok=False)

    print(f'Running baseline (sparse={a.sparse})...', flush=True)
    base = run_one(a.baseline.resolve(), out / 'baseline', a.sparse)
    print(f'Baseline done: build={base["build"]} mode={base["solver_mode"]} macro={base["macro_wall_seconds"]:.2f}s excel={base["total_excel_seconds"]:.2f}s tan={base["tangent_ms"]:.1f}ms asm={base["assemble_ms"]:.1f}ms fac={base["factor_ms"]:.1f}ms eval={base["eval_ms"]:.1f}ms tan_elems={base["mat_tangent_elements"]}', flush=True)

    print(f'Running candidate (sparse={a.sparse})...', flush=True)
    cand = run_one(a.candidate.resolve(), out / 'candidate', a.sparse)
    print(f'Candidate done: build={cand["build"]} mode={cand["solver_mode"]} macro={cand["macro_wall_seconds"]:.2f}s excel={cand["total_excel_seconds"]:.2f}s tan={cand["tangent_ms"]:.1f}ms asm={cand["assemble_ms"]:.1f}ms fac={cand["factor_ms"]:.1f}ms eval={cand["eval_ms"]:.1f}ms tan_elems={cand["mat_tangent_elements"]}', flush=True)

    bn = load_csv(base['node_csv'])
    cn = load_csv(cand['node_csv'])
    bg = load_csv(base['gauss_csv'])
    cg = load_csv(cand['gauss_csv'])
    validate_ab_records(
        base, cand,
        int(bn.shape[0]), int(cn.shape[0]),
        int(bg.shape[0]), int(cg.shape[0]),
        a.sparse,
        expected_candidate_build=a.expected_candidate_build,
        expected_baseline_build=a.expected_baseline_build,
        expected_nodes=a.expected_nodes,
        expected_gauss=a.expected_gauss,
    )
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
            baseline_build=base['build'],
            candidate_build=cand['build'],
            nodes=int(bn.shape[0]),
            gauss_points=int(bg.shape[0]),
            max_node_diff=max_node_diff,
            max_gauss_diff=max_gauss_diff,
            matrix_sym_err_diff=sym_diff,
            rel_res_free_diff=res_diff,
            wall_speedup=base['macro_wall_seconds'] / max(cand['macro_wall_seconds'], 1e-9),
            total_excel_speedup=base['total_excel_seconds'] / max(cand['total_excel_seconds'], 1e-9),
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
