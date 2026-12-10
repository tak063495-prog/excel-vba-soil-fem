"""Real Excel regression test for Issue #104: 0-ULP summation order in sfm_small_tangent_change.

Compares VBA AccelSmallTangentChange (NATIVE_DLL=OFF) against real soilfem_native_x64.dll
(NATIVE_DLL=AUTO) on:
1. Exact Issue #104 boundary counterexample:
   ref(2,15)=1, cur(1,0)=2^-4, cur(0,1..8)=2^-31, ACCEL_TANGENT_CHANGE=0.0625
   -> both VBA and DLL must reject (TANGENT_CHANGE / rebuild).
2. Exact-at-threshold control (cur(1,0)=2^-4, cur(0,1..8)=0) -> both OK (reuse).
3. Well-below-threshold control (cur(1,0)=0.03125) -> both OK (reuse).
4. Well-above-threshold control (cur(1,0)=0.125) -> both TANGENT_CHANGE (rebuild).
"""
from pathlib import Path
import argparse, json, shutil
import win32com.client

DRIVER = '''Option Explicit
Public Function RunIssue104Cases() As Variant
 On Error GoTo Failed
 Dim res(0 To 3, 0 To 3) As Variant
 Dim caseIdx As Long, modeIdx As Long
 Dim reason As String, ok As Boolean
 Dim i As Long, j As Long, gp As Long

 ' Minimal 1-element setup in memory
 NumberOfElement = 1: NumberOfFreeNode = 8: NumberOfMaterial = 1: lastDof = 15: nDof = 16
 ReDim Elem(0 To 0)
 ReDim Material(0 To 0)
 ReDim P3ElementActive(0 To 0): P3ElementActive(0) = True: P3ElementActiveReady = True
 P3HasJointElements = False: P6MixedUP = False: GWActive = False: FEMGroundActive = False
 P6FactorReady = True: P6FactorNodeCondN = lastDof
 P6FactorActivePlastic = 0: P3ActivePlasticPointCount = 0
 P6FactorFs = 1#: P3CurrentStrengthFactor = 1#
 P6FactorActiveGen = 0: P3ActiveSetGen = 0
 P6FactorConstraintGen = 0: P3ConstraintGeneration = 0
 P6FactorYieldMaskN = 1: ReDim P6FactorYieldMask(0 To 0): P6FactorYieldMask(0) = 0
 P6FactorJointContactN = 0
 AccelV2a = True: AccelTangentLimit = 0.0625 ' 2^-4

 For caseIdx = 0 To 3
  For modeIdx = 0 To 1
   If modeIdx = 0 Then FEMNativeSetMode "OFF" Else FEMNativeSetMode "AUTO"
   ' Initialize clean reference tangent: only (2, 15, gp=0) = 1.0
   Elem(0).IsJoint = False: Elem(0).MatNo = 0
   For gp = 0 To 3
    Elem(0).P2Yielded(gp) = False
    Elem(0).SpmatValid(gp) = True
    For i = 0 To 2
     For j = 0 To 15
      Elem(0).Smat(i, j, gp) = 0#
      Elem(0).Spmat(i, j, gp) = 0#
     Next j
    Next i
   Next gp
   Elem(0).Spmat(2, 15, 0) = 1#
   AccelCaptureFactorTangent

   ' Apply case-specific perturbation to current tangent
   Select Case caseIdx
    Case 0 ' Exact Issue #104 boundary counterexample
     Elem(0).Spmat(1, 0, 0) = 0.0625 ' 2^-4
     For j = 1 To 8
      Elem(0).Spmat(0, j, 0) = 2# ^ -31
     Next j
    Case 1 ' Exact at threshold (num == limit^2 * den -> reuse)
     Elem(0).Spmat(1, 0, 0) = 0.0625
    Case 2 ' Well below threshold -> reuse
     Elem(0).Spmat(1, 0, 0) = 0.03125
    Case 3 ' Well above threshold -> rebuild
     Elem(0).Spmat(1, 0, 0) = 0.125
   End Select

   reason = ""
   ok = AccelSmallTangentChange(reason)
   If modeIdx = 1 Then
    If Not FEMMatAvailable(True) Then Err.Raise vbObjectError + 9901, , "FEMMatAvailable(True) was False in AUTO mode"
    If Not FEMMatHasExport("sfm_small_tangent_change") Then Err.Raise vbObjectError + 9902, , "sfm_small_tangent_change export missing"
   End If
   res(caseIdx, modeIdx * 2) = ok
   res(caseIdx, modeIdx * 2 + 1) = reason
  Next modeIdx
 Next caseIdx
 FEMNativeSetMode ""
 RunIssue104Cases = Array(True, _
  res(0, 0), res(0, 1), res(0, 2), res(0, 3), _
  res(1, 0), res(1, 1), res(1, 2), res(1, 3), _
  res(2, 0), res(2, 1), res(2, 2), res(2, 3), _
  res(3, 0), res(3, 1), res(3, 2), res(3, 3))
 Exit Function
Failed:
 RunIssue104Cases = Array(False, Err.Description)
End Function
'''


def prepare_workspace(source: Path, output: Path):
    """Validate the input before creating a fresh directory; never replace existing output."""
    src = source.resolve(strict=True)
    if not src.is_file() or src.suffix.lower() != '.xlsm':
        raise ValueError(f'Expected an existing .xlsm workbook: {src}')
    out = output.resolve()
    out.mkdir(parents=True, exist_ok=False)
    book = out / 'test_issue104.xlsm'
    shutil.copy2(src, book)
    for dll in src.parent.glob('*.dll'):
        shutil.copy2(dll, out / dll.name)
    return book


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--book', type=Path, required=True)
    ap.add_argument('--out', type=Path, required=True)
    a = ap.parse_args()
    book = prepare_workspace(a.book, a.out)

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
        comp.Name = 'Issue104QA'
        comp.CodeModule.AddFromString(DRIVER)
        raw = list(app.Run("'" + w.Name + "'!RunIssue104Cases"))
        w.Close(False)
    finally:
        for wb in list(app.Workbooks):
            wb.Close(False)
        app.Quit()

    assert raw[0] is True, raw
    expected = [
        ('boundary_counterexample', False, 'TANGENT_CHANGE'),
        ('exact_at_threshold', True, 'OK'),
        ('well_below_threshold', True, 'OK'),
        ('well_above_threshold', False, 'TANGENT_CHANGE'),
    ]
    report = []
    for idx, (label, exp_ok, exp_reason) in enumerate(expected):
        vba_ok, vba_reason, dll_ok, dll_reason = raw[1 + idx * 4 : 5 + idx * 4]
        rec = dict(case=label, vba=[vba_ok, vba_reason], dll=[dll_ok, dll_reason], expected=[exp_ok, exp_reason])
        report.append(rec)
        assert vba_ok == exp_ok and vba_reason == exp_reason, rec
        assert dll_ok == vba_ok and dll_reason == vba_reason, f'VBA vs DLL mismatch: {rec}'

    print(json.dumps({'status': 'PASS', 'cases': report}, indent=2))


if __name__ == '__main__':
    main()
