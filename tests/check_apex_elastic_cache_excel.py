"""Check the optional constant elastic operand cache with native Excel.

Uses synthetic Q8/T6 patches, compares complete histories and resume, then
checks all correction matrices, cache reuse, thickness/shape invalidation,
memory fallback, and preservation of trial/committed material state.
"""
import argparse
import csv
import hashlib
import json
from pathlib import Path
import shutil
import subprocess

import numpy as np
import psutil
import win32com.client
import win32process

from check_native_mc_apex_hybrid_excel import fixture


DRIVER = '''
Public Function ApexElasticCacheAudit(ByVal folder As String) As Variant
 On Error GoTo Failed
 Dim base() As Double,force() As Double,originalK() As Double,changedK() As Double,history() As Double
 Dim comm As Variant,commMult As Variant,n0 As Long,e As Long,g As Long,i As Long,j As Long,q As Long
 Dim firstErr As Double,repeatErr As Double,keyErr As Double,shapeErr As Double,memoryErr As Double,stateErr As Double
 Dim hitsBefore As Double,buildBefore As Double,reuse As Double,keyBuilds As Double,shapeBuilds As Double
 SuppressUserMessages=True:P3LoadTimeFrame folder
 FEMWriteNumericSetting "APEX_ELASTIC_CACHE",0#
 FEMWriteNumericSetting "NATIVE_MC_APEX_FALLBACK",1#
 base=P3CommittedDisp:comm=P3CommittedPlasticStrain:commMult=P3CommittedPlasticMultiplier:n0=P3SuccessfulIncrementCount
 For i=0 To lastDof:TDisp(i)=base(i)+0.0000001*Sin(CDbl(i)+1#):UDisp(i)=TDisp(i):Next i
 P3RestoreCommittedMaterialState False:ReDim force(lastDof)
 If Not P3EvaluateTrialState(base,force) Then Err.Raise 1010,,"Trial preparation failed"
 ReDim originalK(0 To 15,0 To 15,0 To NumberOfElement-1)
 ReDim changedK(0 To 15,0 To 15,0 To NumberOfElement-1)
 ReDim history(0 To 21,0 To 3,0 To NumberOfElement-1)
 For e=0 To NumberOfElement-1:For g=0 To 3
  For i=0 To 16:history(i,g,e)=Elem(e).Stmat(i,g):Next i
  For i=0 To 3:history(17+i,g,e)=Elem(e).P2PlasticStrain(i,g):Next i
  history(21,g,e)=Elem(e).P2PlasticMultiplier(g)
 Next g:Next e
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1011,,"Original matrix failed"
 For e=0 To NumberOfElement-1:For i=0 To 15:For j=0 To 15
  originalK(i,j,e)=Elem(e).kmat(i,j)
 Next j:Next i:Next e
 FEMWriteNumericSetting "APEX_ELASTIC_CACHE",1#
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1012,,"Cached matrix failed"
 For e=0 To NumberOfElement-1:For i=0 To 15:For j=0 To 15
  If Abs(originalK(i,j,e)-Elem(e).kmat(i,j))>firstErr Then firstErr=Abs(originalK(i,j,e)-Elem(e).kmat(i,j))
 Next j:Next i:Next e
 hitsBefore=mApexElasticHits
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1013,,"Repeated matrix failed"
 reuse=mApexElasticHits-hitsBefore
 For e=0 To NumberOfElement-1:For i=0 To 15:For j=0 To 15
  If Abs(originalK(i,j,e)-Elem(e).kmat(i,j))>repeatErr Then repeatErr=Abs(originalK(i,j,e)-Elem(e).kmat(i,j))
 Next j:Next i:Next e
 ' Change a cache key without changing the epoch: stale entries must rebuild.
 buildBefore=mApexElasticBuilds
 For i=0 To NumberOfMaterial-1:Material(i).thickness=Material(i).thickness*1.1:Next i
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1014,,"Thickness matrix failed"
 keyBuilds=mApexElasticBuilds-buildBefore
 For e=0 To NumberOfElement-1:For i=0 To 15:For j=0 To 15
  changedK(i,j,e)=Elem(e).kmat(i,j)
 Next j:Next i:Next e
 FEMWriteNumericSetting "APEX_ELASTIC_CACHE",0#
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1015,,"Fresh thickness matrix failed"
 For e=0 To NumberOfElement-1:For i=0 To 15:For j=0 To 15
  If Abs(changedK(i,j,e)-Elem(e).kmat(i,j))>keyErr Then keyErr=Abs(changedK(i,j,e)-Elem(e).kmat(i,j))
 Next j:Next i:Next e
 FEMWriteNumericSetting "APEX_ELASTIC_CACHE",1#
 P6HgShapeGeneration=P6HgShapeGeneration+1:buildBefore=mApexElasticBuilds
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1016,,"Shape generation matrix failed"
 shapeBuilds=mApexElasticBuilds-buildBefore
 For e=0 To NumberOfElement-1:For i=0 To 15:For j=0 To 15
  If Abs(changedK(i,j,e)-Elem(e).kmat(i,j))>shapeErr Then shapeErr=Abs(changedK(i,j,e)-Elem(e).kmat(i,j))
 Next j:Next i:Next e
 FEMWriteNumericSetting "SOLVER_MEMORY_LIMIT_MB",0.0001:P3InvalidateElasticKmatCache
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1017,,"Memory fallback matrix failed"
 If mApexElasticReady Then Err.Raise 1018,,"Memory fallback allocated the cache"
 For e=0 To NumberOfElement-1:For i=0 To 15:For j=0 To 15
  If Abs(changedK(i,j,e)-Elem(e).kmat(i,j))>memoryErr Then memoryErr=Abs(changedK(i,j,e)-Elem(e).kmat(i,j))
 Next j:Next i:Next e
 For e=0 To NumberOfElement-1:For g=0 To 3
  For i=0 To 16
   If Abs(history(i,g,e)-Elem(e).Stmat(i,g))>stateErr Then stateErr=Abs(history(i,g,e)-Elem(e).Stmat(i,g))
  Next i
  For i=0 To 3
   If Abs(history(17+i,g,e)-Elem(e).P2PlasticStrain(i,g))>stateErr Then stateErr=Abs(history(17+i,g,e)-Elem(e).P2PlasticStrain(i,g))
   If Abs(comm(i,g,e)-P3CommittedPlasticStrain(i,g,e))>stateErr Then stateErr=Abs(comm(i,g,e)-P3CommittedPlasticStrain(i,g,e))
  Next i
  If Abs(history(21,g,e)-Elem(e).P2PlasticMultiplier(g))>stateErr Then stateErr=Abs(history(21,g,e)-Elem(e).P2PlasticMultiplier(g))
  If Abs(commMult(g,e)-P3CommittedPlasticMultiplier(g,e))>stateErr Then stateErr=Abs(commMult(g,e)-P3CommittedPlasticMultiplier(g,e))
 Next g:Next e
 For i=0 To lastDof
  If Abs(force(i)-iNForce(i))>stateErr Then stateErr=Abs(force(i)-iNForce(i))
  If Abs(base(i)-P3CommittedDisp(i))>stateErr Then stateErr=Abs(base(i)-P3CommittedDisp(i))
 Next i
 If n0<>P3SuccessfulIncrementCount Then Err.Raise 1019,,"Matrix evaluation committed an increment"
 ApexElasticCacheAudit=Array("PASS",firstErr,repeatErr,keyErr,shapeErr,memoryErr,stateErr,reuse,keyBuilds,shapeBuilds,NumberOfElement):Exit Function
Failed:
 ApexElasticCacheAudit=Array("ERROR|" & Err.Description):Err.Clear
End Function
'''


def matrix_check(book, checkpoint, out):
    out.mkdir(exist_ok=False)
    target = out/'matrix_check.xlsm'
    shutil.copy2(book, target)
    for dll in ['soilfem_native_x64.dll', 'soilfem_sparse_x64.dll']:
        shutil.copy2(book.parent/dll, out/dll)
    before = {p.pid for p in psutil.process_iter(['name'])
              if (p.info['name'] or '').lower() == 'excel.exe'}
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx('Excel.Application')
    _, pid = win32process.GetWindowThreadProcessId(app.Hwnd)
    assert pid not in before
    (out/'excel_owner.json').write_text(json.dumps(dict(pid=pid, owned=True,
                                                     start=psutil.Process(pid).create_time())), encoding='utf8')
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.AutomationSecurity = 1
    wb = None
    try:
        wb = app.Workbooks.Open(str(target), UpdateLinks=0)
        wb.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString(DRIVER)
        compiler = app.VBE.CommandBars.FindControl(1, 578)
        if compiler.Enabled:
            compiler.Execute()
        assert not app.VBE.CommandBars.FindControl(1, 578).Enabled
        values = list(app.Run("'" + wb.Name + "'!ApexElasticCacheAudit", str(checkpoint)))
        assert len(values) == 11 and values[0] == 'PASS', values
        assert all(v == 0 for v in values[1:7]), values
        assert all(v >= values[10] for v in values[7:10]), values
        return dict(zip(['status', 'first_matrix_difference', 'repeated_matrix_difference',
                         'thickness_key_difference', 'shape_generation_difference',
                         'memory_fallback_difference', 'force_and_material_state_change',
                         'cache_reuses', 'thickness_rebuilds', 'shape_rebuilds', 'elements'], values))
    finally:
        if wb is not None:
            wb.Close(False)
        app.Quit()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--book', type=Path, required=True)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--element-type', choices=['Q8', 'T6'], default='T6')
    args = parser.parse_args()
    root, book, out = Path(__file__).resolve().parents[1], args.book.resolve(), args.out.resolve()
    out.mkdir(parents=True, exist_ok=False)
    original = hashlib.sha256(book.read_bytes()).hexdigest()
    results, plastic = {}, {}
    for label, enabled in [('baseline', 0), ('cached', 1)]:
        f = fixture(args.element_type)
        f['name'] = 'elastic_cache_' + label
        f['settings'].update(APEX_ELASTIC_CACHE=enabled, NATIVE_MC_APEX_FALLBACK=1,
                             MC_TENSION_APEX_DAMPING=.001)
        path, dest = out/(label + '.json'), out/label
        path.write_text(json.dumps(f), encoding='utf8')
        with (out/(label + '.log')).open('w', encoding='utf8') as stream:
            run = subprocess.run(['pwsh', '-NoProfile', '-File', str(root/'tests/run_groundwater_fixture.ps1'),
                                  '-Book', str(book), '-Fixture', str(path), '-Out', str(dest),
                                  '-Flow', 'INCONSISTENT', '-Resume'], stdout=stream, stderr=subprocess.STDOUT)
        assert run.returncode == 0, label
        result = json.loads((dest/'result.json').read_text(encoding='utf-8-sig'))
        resume = json.loads((dest/'resume.json').read_text(encoding='utf-8-sig'))
        assert result['status'].startswith('PASS|') and resume['status'].startswith('PASS|')
        with (dest/(f['name']+'_out/stg03_WATER/plastic_cumulative.csv')).open(encoding='utf-8-sig', newline='') as stream:
            rows = list(csv.reader(stream))[1:]
        plastic[label] = np.array([[float(v) for v in row[2:7]] for row in rows])
        results[label] = result
        if enabled:
            events = dest/'initial_run_logs'/(f['name']+'_out/solver_events.csv')
            assert 'APEX_ELASTIC_CACHE_READY' in events.read_text(encoding='cp932', errors='replace')
    a, b = results['baseline'], results['cached']
    du = float(np.max(abs(np.array(a['disp'])-b['disp'])))
    ds = float(np.max(abs(np.array(a['stress'])-b['stress'])))
    dep = float(np.max(abs(plastic['baseline']-plastic['cached'])))
    assert du == 0 and ds == 0 and dep == 0, (du, ds, dep)
    baseline = out/'baseline'
    matrix = matrix_check(baseline/'elastic_cache_baseline.xlsm',
                          baseline/'elastic_cache_baseline_out/stg03_WATER', out/'matrix_check')
    assert hashlib.sha256(book.read_bytes()).hexdigest() == original
    record = dict(passed=True, element_type=args.element_type, max_displacement_difference=du,
                  max_all_stress_strain_values_difference=ds, max_plastic_history_difference=dep,
                  matrix_check=matrix, source_book_sha256=original)
    (out/'comparison.json').write_text(json.dumps(record, indent=2), encoding='utf8')
    print(json.dumps(record), flush=True)


if __name__ == '__main__':
    main()
