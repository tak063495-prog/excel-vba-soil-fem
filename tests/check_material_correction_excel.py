"""Native Excel checks for a derivative-only correction, with strict controls."""
from pathlib import Path
import argparse, hashlib, json, shutil
import win32com.client

ap = argparse.ArgumentParser()
ap.add_argument('--book', type=Path, required=True)
ap.add_argument('--out', type=Path, required=True)
a = ap.parse_args()
source = a.book.resolve(); out = a.out.resolve(); out.mkdir(parents=True, exist_ok=False)
digest = hashlib.sha256(source.read_bytes()).hexdigest()
target = out/'material_correction_probe.xlsm'; shutil.copyfile(source, target)
fixture = Path(__file__).resolve().parent/'fixtures/associated_correction_points.json'
cases = json.loads(fixture.read_text(encoding='utf8'))
app = win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
app.Visible = False; app.DisplayAlerts = False; app.EnableEvents = False; app.AutomationSecurity = 1
code = '''
Public Function QAMaterialCorrection(ByVal v As Variant, ByVal allowCorrection As Boolean) As Variant
 Dim x As P2_MaterialPointInput, y As P2_MaterialPointOutput
 Dim z(0 To 28) As Variant, ok As Boolean, i As Long, j As Long, k As Long
 x.young=v(0):x.Poisson=v(1):x.frictionAngle=v(2):x.cohesion=v(3):x.dilationAngle=v(4):x.PreferredSubsteps=v(5)
 For i=0 To 3:x.PreviousStress(i)=v(6+i):Next i
 For i=0 To 2:x.StrainIncrement(i)=v(10+i):Next i
 x.tolerance=P2_DEFAULT_TOLERANCE:x.maxIterations=P2_DEFAULT_MAX_ITERATIONS
 x.maxSubsteps=P2_DEFAULT_MAX_SUBSTEPS:x.EnableSubstepping=True
 ok=P2MaterialPointUpdate(x,y,allowCorrection)
 z(0)=ok:z(1)=y.TangentCorrectionOnly:z(2)=y.converged:z(3)=y.failureCode
 z(4)=y.UsedSubsteps:z(5)=y.iterations:z(6)=y.PlasticMultiplier:z(7)=y.YieldFunction
 For i=0 To 3:z(8+i)=y.Stress(i):z(12+i)=y.PlasticStrain(i):z(25+i)=y.TrialStress(i):Next i
 k=16:For i=0 To 2:For j=0 To 2:z(k)=y.tangent(i,j):k=k+1:Next j:Next i
 QAMaterialCorrection=z
End Function
'''
try:
    w = app.Workbooks.Open(str(target), UpdateLinks=0)
    w.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString(code)
    ctl = app.VBE.CommandBars.FindControl(1, 578)
    if ctl.Enabled: ctl.Execute()
    assert not app.VBE.CommandBars.FindControl(1, 578).Enabled
    records = []
    for case in cases:
        v = case['input']
        call = lambda allow: list(app.Run("'"+w.Name+"'!QAMaterialCorrection", tuple(v), allow))
        strict, correction = call(False), call(True)
        if case['expected_recovery']:
            assert not strict[0] and strict[3] == 4103, (case['name'], strict)
            assert correction[0] and correction[1] and correction[2], correction
            # Stress, plastic flow, multiplier, yield, substeps, iteration count,
            # and elastic trial stress are bit identical to the strict call.
            assert strict[4:16] == correction[4:16] and strict[25:] == correction[25:]
            e, nu = v[:2]; d00=e*(1-nu)/((1+nu)*(1-2*nu)); d01=e*nu/((1+nu)*(1-2*nu)); d22=e/(2*(1+nu))
            expected=[d00,d01,0,d01,d00,0,0,0,d22]
            assert max(abs(x-y) for x,y in zip(expected,correction[16:25])) < 1e-10
            # Independently reconstruct the final stress from the accumulated
            # plastic strain and the original plane-strain elasticity law.
            ep=correction[12:16]; elastic=[v[10]-ep[0],v[11]-ep[1],-ep[3],v[12]-ep[2]]
            reference=[v[6]+d00*elastic[0]+d01*(elastic[1]+elastic[2]),
                       v[7]+d00*elastic[1]+d01*(elastic[0]+elastic[2]),
                       v[8]+d22*elastic[3],
                       v[9]+d00*elastic[2]+d01*(elastic[0]+elastic[1])]
            assert max(abs(x-y) for x,y in zip(reference,correction[8:12])) < 1e-8
        else:
            assert strict == correction and not correction[1], case['name']
        records.append(dict(name=case['name'], strict=strict, correction=correction))
    assert not records[-1]['correction'][0], 'An invalid material input was accepted'
    (out/'report.json').write_text(json.dumps(dict(passed=True, cases=len(records), source_sha256=digest, records=records), indent=2), encoding='utf8')
    print('MATERIAL_CORRECTION_PASS: 6 derivative recoveries preserve stress/plastic state; 3 controls unchanged', flush=True)
finally:
    for w in list(app.Workbooks): w.Close(False)
    app.Quit()
assert hashlib.sha256(source.read_bytes()).hexdigest() == digest
