"""Check the force derivative independently of the regularized correction.

Uses synthetic Q8/T6 patches. Finite differences hold the committed history
fixed. A fully tensile cohesionless apex has identically zero stress/derivative;
its elastic correction must not become a spurious residual gradient.
"""
import argparse
import hashlib
import json
from pathlib import Path
import shutil
import subprocess

import numpy as np
import psutil
from scipy import sparse
import win32com.client
import win32process

from check_native_mc_apex_hybrid_excel import fixture


DRIVER = '''
Private RJBase() As Double,RJOld() As Double,RJTrue() As Double,RJDir() As Double
Private RJPlus() As Double,RJMinus() As Double,RJLocked() As Long
Private RJNative() As Double,RJVba() As Double
Public Function ResidualJacobianData(ByVal kind As String) As Variant
 Select Case kind
 Case "rows":ResidualJacobianData=P6CSRRowPtr
 Case "columns":ResidualJacobianData=P6CSRColumnIndex
 Case "old":ResidualJacobianData=RJOld
 Case "true":ResidualJacobianData=RJTrue
 Case "direction":ResidualJacobianData=RJDir
 Case "plus":ResidualJacobianData=RJPlus
 Case "minus":ResidualJacobianData=RJMinus
 Case "locked":ResidualJacobianData=RJLocked
 Case "native":ResidualJacobianData=RJNative
 Case "vba":ResidualJacobianData=RJVba
 End Select
End Function
Public Function ResidualJacobianProbe(ByVal folder As String,ByVal apex As Boolean) As Variant
 On Error GoTo Failed
 Dim internal() As Double,trial() As Double,i As Long,j As Long,e As Long,g As Long,p As Long
 Dim originalCond() As Long,comm As Variant,mult As Variant,n0 As Long,h As Double,sign As Long
 Dim stateError As Double,matrixError As Double,oldOK As Boolean,newOK As Boolean,nativeCalls As Long
 SuppressUserMessages=True:P3LoadTimeFrame folder
 P3SrmEnabled=True:P3IncoElasticCorrection=False:P3PolicyCacheReady=False
 FEMWriteNumericSetting "MC_APEX_CORRECTION",1#
 FEMWriteNumericSetting "MC_ZERO_PSI_C0_TENSION_APEX",1#
 FEMWriteNumericSetting "MC_TENSION_APEX_DAMPING",0.01
 RJBase=P3CommittedDisp:originalCond=NodeCond:RJLocked=NodeCond
 comm=P3CommittedPlasticStrain:mult=P3CommittedPlasticMultiplier:n0=P3SuccessfulIncrementCount
 ReDim RJDir(lastDof):ReDim internal(lastDof):ReDim trial(lastDof)
 For i=0 To lastDof
  RJDir(i)=Sin((CDbl(i)+1#)*2.31)
  trial(i)=RJBase(i)+0.000001*Sin((CDbl(i)+1#)*1.17)
 Next i
 If apex Then
  For e=0 To NumberOfElement-1:For j=0 To 7
   i=Elem(e).elnode(2*j)
   If i>=0 Then trial(i)=RJBase(i)+0.02*Elem(e).x(j)
   i=Elem(e).elnode(2*j+1)
   If i>=0 Then trial(i)=RJBase(i)+0.02*Elem(e).y(j)
  Next j:Next e
 End If
 TDisp=trial:UDisp=trial:P3RestoreCommittedMaterialState False
 If Not P3EvaluateTrialState(RJBase,internal) Then Err.Raise 1600,,"Synthetic material trial failed"
 P3MarkAllTangentDirty
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1601,,"Correction assembly failed"
 RJOld=P6CSROriginalValues
 If Not P6BuildMaterialResidualJacobian(RJTrue) Then Err.Raise 1602,,"Material Jacobian declined synthetic SRM patch"
 For p=0 To P6CSRNNZ-1
  If Abs(RJOld(p)-P6CSROriginalValues(p))>matrixError Then matrixError=Abs(RJOld(p)-P6CSROriginalValues(p))
 Next p
 If apex Then
  For i=0 To lastDof:NodeCond(i)=0:force(i)=Sin(CDbl(i)+1#):Disp(i)=0#:Next i
  oldOK=P6SolveResidualRecovery(0.00000001,False)
  For i=0 To lastDof:Disp(i)=0#:Next i
  newOK=P6SolveResidualRecovery(0.00000001,True)
  NodeCond=originalCond
 Else
  ' Both paths must solve the SAME material-Jacobian normal equations.
  For i=0 To lastDof:NodeCond(i)=0:force(i)=Sin(CDbl(i)+1#):Disp(i)=0#:Next i
  FEMNativeSetMode "AUTO":FEMWriteNumericSetting "NATIVE_SPARSE_LM",1#
  nativeCalls=FEMSparseLMCalls
  If Not P6SolveResidualRecovery(0.0001,True) Then Err.Raise 1605,,"Native material-Jacobian correction failed"
  If FEMSparseLMCalls<=nativeCalls Then Err.Raise 1606,,"Native sparse LM was not exercised"
  RJNative=Disp
  For i=0 To lastDof:Disp(i)=0#:Next i
  FEMNativeSetMode "OFF":FEMWriteNumericSetting "NATIVE_SPARSE_LM",0#
  If Not P6SolveResidualRecovery(0.0001,True) Then Err.Raise 1607,,"VBA material-Jacobian correction failed"
  RJVba=Disp
  FEMNativeSetMode "AUTO":FEMWriteNumericSetting "NATIVE_SPARSE_LM",1#
  NodeCond=originalCond
  h=0.0000000001
  For sign=1 To -1 Step -2
   P3RestoreCommittedMaterialState False
   For i=0 To lastDof:TDisp(i)=trial(i)+CDbl(sign)*h*RJDir(i):UDisp(i)=TDisp(i):Next i
   If Not P3EvaluateTrialState(RJBase,internal) Then Err.Raise 1603,,"Finite-difference trial failed"
   If sign=1 Then RJPlus=internal Else RJMinus=internal
  Next sign
 End If
 For i=0 To lastDof
  If Abs(RJBase(i)-P3CommittedDisp(i))>stateError Then stateError=Abs(RJBase(i)-P3CommittedDisp(i))
 Next i
 For e=0 To NumberOfElement-1:For g=0 To 3
  For i=0 To 3
   If Abs(comm(i,g,e)-P3CommittedPlasticStrain(i,g,e))>stateError Then stateError=Abs(comm(i,g,e)-P3CommittedPlasticStrain(i,g,e))
  Next i
  If Abs(mult(g,e)-P3CommittedPlasticMultiplier(g,e))>stateError Then stateError=Abs(mult(g,e)-P3CommittedPlasticMultiplier(g,e))
 Next g:Next e
 For p=0 To P6CSRNNZ-1
  If Abs(RJOld(p)-P6CSROriginalValues(p))>matrixError Then matrixError=Abs(RJOld(p)-P6CSROriginalValues(p))
 Next p
 If n0<>P3SuccessfulIncrementCount Then Err.Raise 1604,,"Probe committed an increment"
 ResidualJacobianProbe=Array("PASS",matrixError,stateError,oldOK,newOK,nDof,P6CSRNNZ):Exit Function
Failed:
 ResidualJacobianProbe=Array("ERROR",Err.Number,Err.Description):Err.Clear
End Function
'''


def audit(book, checkpoint, out):
    out.mkdir(exist_ok=False)
    target = out/'derivative_probe.xlsm'
    original = hashlib.sha256(book.read_bytes()).hexdigest()
    shutil.copy2(book, target)
    for name in ['soilfem_native_x64.dll', 'soilfem_sparse_x64.dll']:
        shutil.copy2(book.parent/name, out/name)
    before = {p.pid for p in psutil.process_iter(['name'])
              if (p.info['name'] or '').lower() == 'excel.exe'}
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx('Excel.Application')
    _, pid = win32process.GetWindowThreadProcessId(app.Hwnd)
    assert pid not in before
    (out/'excel_owner.json').write_text(json.dumps(dict(pid=pid, start=psutil.Process(pid).create_time(), preexisting_pids=sorted(before))))
    app.Visible=False; app.DisplayAlerts=False; app.EnableEvents=False; app.AutomationSecurity=1
    wb=None; records=[]
    try:
        wb=app.Workbooks.Open(str(target), UpdateLinks=0)
        wb.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString(DRIVER)
        compiler=app.VBE.CommandBars.FindControl(1,578)
        if compiler.Enabled:compiler.Execute()
        assert not app.VBE.CommandBars.FindControl(1,578).Enabled
        macro="'"+wb.Name+"'!"
        for apex in [False, True]:
            values=list(app.Run(macro+'ResidualJacobianProbe',str(checkpoint),apex))
            assert values[0]=='PASS',values
            assert values[1]==0 and values[2]==0,values
            arrays={k:np.array(app.Run(macro+'ResidualJacobianData',k))
                    for k in ['rows','columns','old','true','direction','locked']}
            n=int(values[5]);row=arrays['rows'].astype(int);col=arrays['columns'].astype(int)
            old=sparse.csr_matrix((arrays['old'],col,row),shape=(n,n))
            actual=sparse.csr_matrix((arrays['true'],col,row),shape=(n,n))
            if apex:
                assert np.max(abs(arrays['true']))==0
                assert np.max(abs(arrays['old']))>0
                assert values[3] and not values[4],values
                records.append(dict(mode='cohesionless_tension_apex',material_derivative_max=0,
                                    elastic_correction_max=float(np.max(abs(arrays['old']))),
                                    old_spurious_gradient_solved=True,new_zero_gradient_declined=True,
                                    committed_state_change=values[2],correction_matrix_change=values[1]))
            else:
                plus=np.array(app.Run(macro+'ResidualJacobianData','plus'))
                minus=np.array(app.Run(macro+'ResidualJacobianData','minus'))
                fd=(plus-minus)/2e-10;direction=arrays['direction'];scale=np.linalg.norm(fd)
                error=float(np.linalg.norm(fd-actual@direction)/scale)
                old_error=float(np.linalg.norm(fd-old@direction)/scale)
                assert error<2e-5,(error,old_error)
                assert old_error>max(1e-4,20*error),(error,old_error)
                column_scale=np.sqrt(np.asarray(actual.power(2).sum(axis=0)).ravel())
                column_scale[column_scale<1e-30]=1
                normalized=actual@sparse.diags(1/column_scale)
                rhs=normalized.T@np.sin(np.arange(n)+1.)
                corrections={kind:np.array(app.Run(macro+'ResidualJacobianData',kind))
                             for kind in ['native','vba']}
                for kind,correction in corrections.items():
                    y=correction*column_scale
                    residual=rhs-normalized.T@(normalized@y)-1e-4*y
                    assert np.linalg.norm(residual)/np.linalg.norm(rhs)<1e-8,kind
                difference=float(np.linalg.norm((corrections['native']-corrections['vba'])*column_scale)
                                 /max(1.,np.linalg.norm(corrections['native']*column_scale)))
                assert difference<2e-7,difference
                records.append(dict(mode='mixed_return_regions',finite_difference_relative_error=error,
                                    corrected_matrix_relative_error=old_error,committed_state_change=values[2],
                                    correction_matrix_change=values[1],native_vba_scaled_direction_difference=difference))
    finally:
        if wb is not None:wb.Close(False)
        app.Quit()
    assert hashlib.sha256(book.read_bytes()).hexdigest()==original
    return records


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True)
    a=p.parse_args();a.out.mkdir(parents=True,exist_ok=False)
    root=Path(__file__).resolve().parents[1];reports={}
    for element in ['T6','Q8']:
        data=fixture(element);data['name']='residual_jacobian_'+element
        data['settings'].update(NATIVE_MC_APEX_FALLBACK=1,NATIVE_SPARSE_LM=1,APEX_ELASTIC_CACHE=1)
        fp=a.out/(element+'.json');fp.write_text(json.dumps(data),encoding='utf8')
        dest=a.out/element
        with (a.out/(element+'.log')).open('w',encoding='utf8') as log:
            r=subprocess.run(['pwsh','-NoProfile','-File',str(root/'tests/run_groundwater_fixture.ps1'),
                              '-Book',str(a.book.resolve()),'-Fixture',str(fp.resolve()),'-Out',str(dest.resolve()),
                              '-Flow','INCONSISTENT','-Resume'],cwd=root,stdout=log,stderr=subprocess.STDOUT)
        assert r.returncode==0,(element,r.returncode)
        result=json.loads((dest/'result.json').read_text(encoding='utf-8-sig'))
        assert result['status'].startswith('PASS|'),result['status']
        reports[element]=audit(dest/(data['name']+'.xlsm'),dest/(data['name']+'_out/stg03_WATER'),a.out/(element+'_audit'))
    (a.out/'verification.json').write_text(json.dumps(dict(passed=True,reports=reports),indent=2),encoding='utf8')
    print(json.dumps(reports),flush=True)


if __name__=='__main__':main()
