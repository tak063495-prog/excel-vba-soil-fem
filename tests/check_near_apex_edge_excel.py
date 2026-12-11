"""Qualify positive-mean, zero-dilation MC returns near the zero apex in VBA."""
from pathlib import Path
import argparse, hashlib, json, re, shutil
import numpy as np
from scipy.optimize import nnls


def legacy_near_edge_gate(code):
    if 'returnedEdgeTolerance' not in code:
        return code
    pattern = r'      If Abs\(inputState\.frictionAngle - inputState\.dilationAngle\) > 0\.000000000001 Then\n.*?      End If'
    code, count = re.subn(pattern, '      If Abs(inputState.frictionAngle - inputState.dilationAngle) > 0.000000000001 Then GoTo NextCandidate', code, flags=re.S)
    assert count == 1
    return code


DRIVER = '''
Public Function NEProbe(ByVal phi As Double, ByVal ex As Double, ByVal ey As Double, ByVal gamma As Double, ByVal budget As Long) As Variant
 Dim x As P2_MaterialPointInput,y As P2_MaterialPointOutput,ok As Boolean
 x.young=10000#:x.Poisson=0.3:x.frictionAngle=phi:x.cohesion=0#:x.dilationAngle=0#
 x.CohesionlessTensionApex=True:x.tolerance=P2_DEFAULT_TOLERANCE:x.maxIterations=50
 x.maxSubsteps=budget:x.EnableSubstepping=True:x.PreferredSubsteps=1
 x.PreviousStress(0)=0.35:x.PreviousStress(1)=0.4:x.PreviousStress(2)=0.175:x.PreviousStress(3)=0.225
 x.StrainIncrement(0)=ex:x.StrainIncrement(1)=ey:x.StrainIncrement(2)=gamma
 ok=P2MaterialPointUpdate(x,y)
 NEProbe=Array(ok,y.converged,y.AlgorithmicTangentReady,y.UsedSubsteps,y.Stress(0),y.Stress(1),y.Stress(2),y.Stress(3),y.PlasticStrain(0),y.PlasticStrain(1),y.PlasticStrain(2),y.PlasticStrain(3),y.PlasticMultiplier,y.tangent(0,0),y.tangent(0,1),y.tangent(0,2),y.tangent(1,0),y.tangent(1,1),y.tangent(1,2),y.tangent(2,0),y.tangent(2,1),y.tangent(2,2))
End Function
'''


def main():
    import psutil, win32com.client, win32process
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--book', type=Path, required=True)
    ap.add_argument('--out', type=Path, required=True)
    a = ap.parse_args(); a.out = a.out.resolve(); a.out.mkdir(parents=True, exist_ok=False)
    root = Path(__file__).resolve().parents[1]
    source_hash = hashlib.sha256(a.book.read_bytes()).hexdigest()
    target = a.out / 'near_apex_edge.xlsm'; shutil.copy2(a.book, target)
    before = {p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower() == 'excel.exe'}
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx('Excel.Application')
    _, pid = win32process.GetWindowThreadProcessId(app.Hwnd); assert pid not in before
    (a.out/'excel_owner.json').write_text(json.dumps(dict(pid=pid, start=psutil.Process(pid).create_time(), preexisting_pids=list(before))))
    app.Visible = False; app.DisplayAlerts = False; app.EnableEvents = False; app.AutomationSecurity = 1
    w = None
    try:
        w = app.Workbooks.Open(str(target), UpdateLinks=0)
        current = (root/'src/vba/FEMEngine.bas').read_text(encoding='utf-8-sig')
        cm = w.VBProject.VBComponents('FEMEngine').CodeModule
        cases = [(28., .00014, -.0001789999997746066, -.0002),
                 (28., .00014, -.00017899999968377223, -.0002),
                 (28.4, .00014, -.00017899999968377223, -.000225),
                 (28., .001, .0002, .0001), (28., -.01, .01, .01)]

        def install(code):
            cm.DeleteLines(1, cm.CountOfLines); cm.AddFromString(code); cm.AddFromString(DRIVER)
            control = app.VBE.CommandBars.FindControl(1, 578)
            if control.Enabled: control.Execute()
            assert not app.VBE.CommandBars.FindControl(1, 578).Enabled

        def probe(case, budget=1):
            return list(app.Run("'"+w.Name+"'!NEProbe", *case, budget))

        install(legacy_near_edge_gate(current)); old = [probe(c) for c in cases]
        install(current); records = []
        mu = 10000/2.6; lam = 10000*.3/(1.3*.4)
        C = np.array([[2*mu+lam,lam,0,lam],[lam,2*mu+lam,0,lam],[0,0,mu,0],[lam,lam,0,2*mu+lam]])
        prior = np.array([.35,.4,.175,.225])
        for index, case in enumerate(cases):
            new = probe(case); assert new[0] and new[1] and new[3] == 1, new
            if index < 3:
                assert new[2] and not old[index][0], (old[index], new)
            else: np.testing.assert_array_equal(new, old[index])
            phi, ex, ey, gamma = case; stress = np.array(new[4:8]); ep = np.array(new[8:12])
            strain = np.array([ex,ey,gamma,0.]); reconstructed = prior+C@(strain-ep)
            np.testing.assert_allclose(stress, reconstructed, atol=1e-10, rtol=0)
            assert abs(ep[[0,1,3]].sum()) < 1e-12 and new[12] >= 0
            trial = prior+C@strain
            _, V = np.linalg.eigh([[trial[0],trial[2],0],[trial[2],trial[1],0],[0,0,trial[3]]])
            S = V.T@np.array([[stress[0],stress[2],0],[stress[2],stress[1],0],[0,0,stress[3]]])@V
            P = V.T@np.array([[ep[0],ep[2]/2,0],[ep[2]/2,ep[1],0],[0,0,ep[3]]])@V
            sinphi = np.sin(np.deg2rad(phi)); rays = []; active = []; excess = -np.inf
            for i in range(3):
                for j in range(3):
                    if i == j: continue
                    y = (1-sinphi)*S[i,i]-(1+sinphi)*S[j,j]; excess = max(excess,y)
                    if abs(y) < 1e-12:
                        ray = np.zeros(3); ray[i]=1; ray[j]=-1; rays.append(ray); active.append([i,j])
            assert excess < 1e-12 and np.min(np.diag(S)) > -1e-12
            cone_error = nnls(np.array(rays).T,np.diag(P))[1] if rays else np.linalg.norm(P)
            assert cone_error < 1e-11 and np.max(abs(P-np.diag(np.diag(P)))) < 1e-11
            tangent = np.array(new[13:22]).reshape(3,3); checks = []
            if index < 3:
                for col in range(3):
                    perturbed = list(case); eps = 1e-9; perturbed[col+1] += eps; plus = probe(perturbed)
                    assert plus[0] and plus[3] == 1
                    fd = (np.array(plus[4:7])-stress[:3])/eps
                    error = float(np.linalg.norm(fd-tangent[:,col])/max(1.,np.linalg.norm(tangent[:,col])))
                    assert error < 3e-5, (case,col,error)
                    checks.append(dict(column=col,epsilon=eps,relative_error=error))
            records.append(dict(input=list(case),old_accepted=bool(old[index][0]),accepted_substeps=new[3],active_faces=active,active_flow_cone_error=float(cone_error),yield_excess_kPa=float(excess),reconstruction_error_kPa=float(np.max(abs(stress-reconstructed))),tangent_checks=checks))
        assert app.Run("'"+w.Name+"'!P2RunMaterialPointSelfTest")
        assert app.Run("'"+w.Name+"'!P2RunEdgeReturnSelfTest")
        w.Close(False); w = None
    finally:
        if w is not None: w.Close(False)
        app.Quit()
    assert hashlib.sha256(a.book.read_bytes()).hexdigest() == source_hash
    (a.out/'verification.json').write_text(json.dumps(dict(passed=True,cases=records,ordinary_returns_unchanged=True,existing_self_tests=True),indent=2))
    print('PASS: real VBA near-apex edges, active flow cone, stress reconstruction and tangent')


if __name__ == '__main__': main()
