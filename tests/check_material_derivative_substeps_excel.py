"""Refine a valid MC stress integration when its derivative probes fail."""
from pathlib import Path
import argparse, hashlib, json, re, shutil
import numpy as np

DRIVER = '''
Public Function DSProbe(ByVal legacy As Long, ByVal phi As Double, ByVal ex As Double, ByVal ey As Double, ByVal gamma As Double, ByVal preferred As Long, ByVal budget As Long) As Variant
 Dim x As P2_MaterialPointInput,y As P2_MaterialPointOutput,ok As Boolean,i As Long
 AccelMaterialCalls=0:AccelMaterialSuccess=0
 For i=0 To 8:AccelSubstepCalls(i)=0:Next i
 x.young=10000#:x.Poisson=0.3:x.frictionAngle=phi:x.cohesion=0#:x.dilationAngle=0#
 x.CohesionlessTensionApex=True:x.tolerance=P2_DEFAULT_TOLERANCE:x.maxIterations=50
 x.maxSubsteps=budget:x.EnableSubstepping=True:x.PreferredSubsteps=preferred
 x.PreviousStress(0)=0.35:x.PreviousStress(1)=0.4:x.PreviousStress(2)=0.175:x.PreviousStress(3)=0.225
 x.StrainIncrement(0)=ex:x.StrainIncrement(1)=ey:x.StrainIncrement(2)=gamma
 If legacy=2 Then
  ok=P2MaterialPointUpdateCounterLegacy(x,y)
 ElseIf legacy<>0 Then
  ok=P2MaterialPointUpdateLegacy(x,y)
 Else
  ok=P2MaterialPointUpdate(x,y)
 End If
 DSProbe=Array(ok,y.converged,y.TangentCorrectionOnly,y.UsedSubsteps,y.Stress(0),y.Stress(1),y.Stress(2),y.Stress(3),y.PlasticStrain(0),y.PlasticStrain(1),y.PlasticStrain(2),y.PlasticStrain(3),y.PlasticMultiplier,y.tangent(0,0),y.tangent(0,1),y.tangent(0,2),y.tangent(1,0),y.tangent(1,1),y.tangent(1,2),y.tangent(2,0),y.tangent(2,1),y.tangent(2,2),y.YieldFunction,AccelMaterialCalls,AccelMaterialSuccess,AccelMaterialCalls-AccelMaterialSuccess,AccelSubstepCalls(0),AccelSubstepCalls(1),AccelSubstepCalls(2),AccelSubstepCalls(3),AccelSubstepCalls(4),AccelSubstepCalls(5),AccelSubstepCalls(6),AccelSubstepCalls(7),AccelSubstepCalls(8))
End Function
'''


def main():
    import psutil, win32com.client, win32process
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--book', type=Path, required=True)
    ap.add_argument('--out', type=Path, required=True)
    a = ap.parse_args(); a.out = a.out.resolve(); a.out.mkdir(parents=True, exist_ok=False)
    root = Path(__file__).resolve().parents[1]
    original = hashlib.sha256(a.book.read_bytes()).hexdigest()
    target = a.out / 'derivative_substeps.xlsm'; shutil.copy2(a.book, target)
    before = {p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower() == 'excel.exe'}
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx('Excel.Application')
    _, pid = win32process.GetWindowThreadProcessId(app.Hwnd); assert pid not in before
    (a.out / 'excel_owner.json').write_text(json.dumps(dict(pid=pid, start=psutil.Process(pid).create_time(), preexisting_pids=list(before))))
    app.Visible = False; app.DisplayAlerts = False; app.EnableEvents = False; app.AutomationSecurity = 1
    w = None; records = []
    try:
        w = app.Workbooks.Open(str(target), UpdateLinks=0)
        code = (root / 'src/vba/FEMEngine.bas').read_text(encoding='utf-8-sig')
        # Keep the former near-apex gate in this isolated test copy so the
        # derivative-retry path remains exercised after its separate repair.
        from check_near_apex_edge_excel import legacy_near_edge_gate
        from check_cohesionless_scaling_excel import unscaled_material_code
        code = unscaled_material_code(legacy_near_edge_gate(code))
        legacy = re.search(r'Public Function P2MaterialPointUpdate\b.*?End Function', code, re.S).group()
        bad_counts = legacy.replace('  AccelNoteSubsteps stepCount\n', '')
        needle = '  outputState.AlgorithmicTangentReady = (stepCount = 1 And stepOutput.AlgorithmicTangentReady)'
        assert bad_counts.count(needle) == 1
        bad_counts = bad_counts.replace(needle, needle + '\n  AccelNoteSubsteps stepCount')
        bad_counts = re.sub(r'\bP2MaterialPointUpdate\b', 'P2MaterialPointUpdateCounterLegacy', bad_counts)
        legacy = re.sub(r"      ' A successful stress return.*?        GoTo RetryMaterialDerivative\n      End If\n", '', legacy, flags=re.S)
        legacy = legacy.replace('RetryMaterialDerivative:\n', '')
        legacy = re.sub(r'\bP2MaterialPointUpdate\b', 'P2MaterialPointUpdateLegacy', legacy)
        cm = w.VBProject.VBComponents('FEMEngine').CodeModule
        cm.DeleteLines(1, cm.CountOfLines); cm.AddFromString(code); cm.AddFromString(legacy + '\n' + bad_counts + '\n' + DRIVER)
        control = app.VBE.CommandBars.FindControl(1, 578)
        if control.Enabled: control.Execute()
        assert not app.VBE.CommandBars.FindControl(1, 578).Enabled

        def probe(old, phi, strain, preferred=1, budget=8):
            return list(app.Run("'" + w.Name + "'!DSProbe", old, phi, *map(float, strain), preferred, budget))

        # Synthetic plane-strain elastic prestress: sz=nu*(sx+sy).
        # Small volumetric offsets place the subsequent return near the apex.
        for phi, ey, gamma in [(28., -.0001789999997746066, -.0002),
                               (28., -.00017899999968377223, -.0002),
                               (28.4, -.00017899999968377223, -.000225)]:
            strain = np.array([.00014, ey, gamma]); old = probe(True, phi, strain)
            new = probe(False, phi, strain)
            assert not old[0] and not old[1], old
            assert new[0] and new[1] and not new[2] and new[3] > old[3], (old, new)
            # The repaired result is exactly the pre-existing finer integration,
            # including its derivative, rather than an elastic substitute.
            reference = probe(True, phi, strain, preferred=new[3])
            assert reference[0] and reference[1] and not reference[2]
            np.testing.assert_allclose(new[4:23], reference[4:23], rtol=0, atol=1e-12)
            assert new[23:26] == [1, 1, 0] and sum(new[26:]) == 1, new
            assert new[26 + int(np.log2(new[3]))] == 1, new
            bad = probe(2, phi, strain)
            assert bad[0] and bad[23] == 1 and bad[24] > 1 and bad[25] < 0, bad
            limited = probe(False, phi, strain, budget=new[3] // 2)
            assert not limited[0] and not limited[1], limited
            assert limited[23:26] == [1, 0, 1] and sum(limited[26:]) == 0, limited
            stress = np.array(new[4:8]); ep = np.array(new[8:12])
            mu = 10000 / 2.6; lam = 10000 * .3 / (1.3 * .4)
            elastic = np.r_[strain[:2], strain[2], 0.] - ep
            tr = elastic[[0, 1, 3]].sum()
            reconstructed = np.array([2*mu*elastic[0]+lam*tr, 2*mu*elastic[1]+lam*tr, mu*elastic[2], 2*mu*elastic[3]+lam*tr]) + [.35, .4, .175, .225]
            np.testing.assert_allclose(stress, reconstructed, rtol=0, atol=1e-10)
            assert abs(ep[[0, 1, 3]].sum()) < 1e-12 and new[12] >= 0
            principal = np.linalg.eigvalsh([[stress[0],stress[2],0],[stress[2],stress[1],0],[0,0,stress[3]]])
            excess = principal[-1]-principal[0]-(principal[-1]+principal[0])*np.sin(np.deg2rad(phi))
            assert excess < 1e-8
            records.append(dict(phi=phi, strain=strain.tolist(), old_substeps=old[3], accepted_substeps=new[3], budget_exhaustion_rejected=True, finer_reference_equal=True, reconstruction_max_error=float(np.max(abs(stress-reconstructed))), yield_excess_kPa=float(excess), legacy_retry_counters=bad[23:26], accepted_retry_counters=new[23:26], accepted_buckets=new[26:], rejected_counters=limited[23:26], rejected_buckets=limited[26:]))
        for strain in [[0,0,0], [.001,.0002,.0001], [-.01,.01,.01]]:
            old = probe(True, 28., strain); new = probe(False, 28., strain)
            assert old[0] == new[0]
            if old[0]: np.testing.assert_array_equal(new, old)
            assert new[23:26] == [1, int(bool(new[0])), int(not new[0])]
            assert sum(new[26:]) == int(bool(new[0]))
        assert app.Run("'" + w.Name + "'!P2RunMaterialPointSelfTest")
        assert app.Run("'" + w.Name + "'!P2RunEdgeReturnSelfTest")
        w.Close(False); w = None
    finally:
        if w is not None: w.Close(False)
        app.Quit()
    assert hashlib.sha256(a.book.read_bytes()).hexdigest() == original
    (a.out / 'verification.json').write_text(json.dumps(dict(passed=True, cases=records, regular_returns_unchanged=True, existing_self_tests=True), indent=2), encoding='utf8')
    print('PASS: real VBA derivative retries, finer integration parity, stress/flow checks and budget rejection')


if __name__ == '__main__': main()
