"""Exercise a genuine nonsymmetric composed material derivative in native VBA.

The correction matrix may change; the constitutive state and its derivative
must remain bit identical. All changes and test hooks are confined to a copy.
"""
from pathlib import Path
import argparse, hashlib, json, shutil
import win32com.client

ap = argparse.ArgumentParser()
ap.add_argument('--book', type=Path, required=True)
ap.add_argument('--out', type=Path, required=True)
a = ap.parse_args()
source = a.book.resolve(); out = a.out.resolve(); out.mkdir(parents=True, exist_ok=False)
digest = hashlib.sha256(source.read_bytes()).hexdigest()
target = out / 'correction_probe.xlsm'; shutil.copyfile(source, target)
app = win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
app.Visible = False; app.DisplayAlerts = False; app.EnableEvents = False; app.AutomationSecurity = 1
code = '''
Public Function QAComposedCorrection(ByVal mode As Long) As Variant
  Dim x As P2_MaterialPointInput, y As P2_MaterialPointOutput
  Dim beforeState As Element_Data, g As Long, i As Long, j As Long, q As Long
  Dim ok As Boolean, originalUnsym As Boolean, afterUnsym As Boolean
  Dim delta As Double, elasticError As Double, expected(15, 15) As Double
  Dim beforeK(15, 15) As Double, d(2, 2) As Double, result(0 To 7) As Variant
  x.young = 14000#: x.Poisson = 0.3: x.frictionAngle = 30#: x.dilationAngle = 30#: x.cohesion = 0#
  x.PreviousStress(0) = 120#: x.PreviousStress(1) = 90#: x.PreviousStress(2) = 10#: x.PreviousStress(3) = 85#
  x.StrainIncrement(0) = 0.2927313285159812: x.StrainIncrement(1) = -0.1859153784875118: x.StrainIncrement(2) = 0.1397791424707406
  x.tolerance = P2_DEFAULT_TOLERANCE: x.maxIterations = P2_DEFAULT_MAX_ITERATIONS
  x.maxSubsteps = P2_DEFAULT_MAX_SUBSTEPS: x.EnableSubstepping = True: x.PreferredSubsteps = 4
  If Not P2MaterialPointUpdate(x, y) Then Err.Raise 5, , "Material fixture failed"
  NumberOfElement = 1: NumberOfMaterial = 1: ReDim Elem(0): ReDim Material(0)
  Material(0).thickness = 1#: Material(0).weight = 20#: Material(0).fai = 30#: Material(0).psai = 30#
  If mode = 1 Then Material(0).psai = 25#
  P3PolicyCacheReady = True: P3FlowPolicyMode = 1
  GWActive = (mode = 2): FSActive = (mode = 3): P6MixedUP = (mode = 4)
  If mode = 5 Then Elem(0).IsJoint = True
  If mode = 6 Then P3FlowPolicyMode = 0
  Elem(0).node(0) = 0: Elem(0).node(1) = 1: Elem(0).node(2) = 2
  Elem(0).node(3) = 2: Elem(0).node(6) = 2
  d(0, 0) = 14000# * 0.7 / (1.3 * 0.4): d(1, 1) = d(0, 0)
  d(0, 1) = 14000# * 0.3 / (1.3 * 0.4): d(1, 0) = d(0, 1): d(2, 2) = 14000# / 2.6
  For g = 0 To 3
    Elem(0).dj(g) = 0.25: Elem(0).P2LastSuccessfulSubsteps(g) = y.UsedSubsteps
    For i = 0 To 2
      Elem(0).bMat(i, i, g) = 1#
      For j = 3 To 15: Elem(0).bMat(i, j, g) = (i + 1#) * (j - 7#) / 24#: Next j
    Next i
    For i = 0 To 2
      For j = 0 To 2: Elem(0).Dpmat(i, j, g) = y.tangent(i, j): Next j
      For j = 0 To 15
        For q = 0 To 2
          Elem(0).Smat(i, j, g) = Elem(0).Smat(i, j, g) + d(i, q) * Elem(0).bMat(q, j, g)
          Elem(0).Spmat(i, j, g) = Elem(0).Spmat(i, j, g) + y.tangent(i, q) * Elem(0).bMat(q, j, g)
        Next q
      Next j
    Next i
    For i = 0 To 16
      Elem(0).Stmat(i, g) = y.Stress(i Mod 4)
      Elem(0).mStmat(i, g) = x.PreviousStress(i Mod 4)
    Next i
  Next g
  SetElmStiffness Material(0).thickness, Material(0).weight, Elem(0).bMat, Elem(0).Spmat, Elem(0).kmat, Elem(0).ElmWeight, Elem(0).dj, Elem(0).n
  originalUnsym = P3KmatIsUnsymmetric(Elem(0).kmat)
  beforeState = Elem(0)
  ok = P3TryAssociatedElasticCorrection(0)
  afterUnsym = P3KmatIsUnsymmetric(Elem(0).kmat)
  For g = 0 To 3
    For i = 0 To 16
      delta = delta + Abs(Elem(0).Stmat(i, g) - beforeState.Stmat(i, g)) + Abs(Elem(0).mStmat(i, g) - beforeState.mStmat(i, g))
    Next i
    For i = 0 To 2
      For j = 0 To 2: delta = delta + Abs(Elem(0).Dpmat(i, j, g) - beforeState.Dpmat(i, j, g)): Next j
      For j = 0 To 15
        delta = delta + Abs(Elem(0).Spmat(i, j, g) - beforeState.Spmat(i, j, g)) + Abs(Elem(0).Smat(i, j, g) - beforeState.Smat(i, j, g))
      Next j
    Next i
  Next g
  For i = 0 To 15
    For j = 0 To 15
      For g = 0 To 3
        For q = 0 To 2: expected(i, j) = expected(i, j) + Elem(0).bMat(q, i, g) * Elem(0).Smat(q, j, g) * 0.25: Next q
      Next g
      If ok Then
        elasticError = elasticError + Abs(Elem(0).kmat(i, j) - expected(i, j))
      Else
        elasticError = elasticError + Abs(Elem(0).kmat(i, j) - beforeState.kmat(i, j))
      End If
    Next j
  Next i
  result(0) = originalUnsym: result(1) = ok: result(2) = afterUnsym
  result(3) = delta: result(4) = elasticError: result(5) = y.UsedSubsteps
  result(6) = y.Stress(0): result(7) = y.tangent(1, 2) - y.tangent(2, 1)
  QAComposedCorrection = result
End Function
'''
try:
    w = app.Workbooks.Open(str(target), UpdateLinks=0)
    w.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString(code)
    ctl = app.VBE.CommandBars.FindControl(1, 578)
    if ctl.Enabled: ctl.Execute()
    assert not app.VBE.CommandBars.FindControl(1, 578).Enabled
    records = []
    for mode in range(7):
        result = list(app.Run("'" + w.Name + "'!QAComposedCorrection", mode))
        assert result[0] and result[3] == 0 and result[4] < 1e-8, result
        assert result[5] == 4 and abs(result[7]) > 1, result
        if mode in (0,6): assert result[1] and not result[2], result
        else: assert not result[1] and result[2], result
        records.append(dict(mode=mode, result=result))
    (out/'report.json').write_text(json.dumps(dict(passed=True, source_sha256=digest, records=records), indent=2), encoding='utf8')
    print('ASSOCIATED_CORRECTION_PASS: composed derivative preserved; elastic operator matches for both associated policy labels; 5 rejection controls pass', flush=True)
finally:
    for w in list(app.Workbooks): w.Close(False)
    app.Quit()
assert hashlib.sha256(source.read_bytes()).hexdigest() == digest
