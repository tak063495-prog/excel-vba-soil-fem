"""Compare old/native sparse LM on one real assembled FEM correction system.

The book and checkpoint must describe the same input. All operations run in a
separate copy and do not commit a displacement/material increment.
"""
import argparse
import hashlib
import json
from pathlib import Path
import shutil

import numpy as np
import psutil
import win32com.client
import win32process


DRIVER = '''
Private LMOriginal() As Double,LMInput() As Double,LMOld() As Double,LMNew() As Double
Public Function SparseLMData(ByVal kind As String) As Variant
 Select Case kind
  Case "rows":SparseLMData=P6CSRRowPtr
  Case "columns":SparseLMData=P6CSRColumnIndex
  Case "values":SparseLMData=LMOriginal
  Case "locked":SparseLMData=NodeCond
  Case "force":SparseLMData=LMInput
  Case "old":SparseLMData=LMOld
  Case "new":SparseLMData=LMNew
 End Select
End Function
Public Function SparseLMFrameAudit(ByVal folder As String,ByVal amplitude As Double,ByVal damping As Double,ByVal nativeLimitMB As Double) As Variant
 On Error GoTo Failed
 Dim base() As Double,internal() As Double,u1() As Double,u2() As Double,orig() As Double
 Dim sheet As Worksheet,data As Variant,stage As Long,node As Long,freeNode As Long,r As Long
 Dim i As Long,p As Long,j As Long,bw As Long,firstColumn As Long,lastColumn As Long
 Dim codeOld As Long,codeNew As Long,factOld As Boolean,factNew As Boolean
 Dim residualOld As Double,residualNew As Double,t0 As Double,secondsOld As Double,secondsNew As Double
 Dim cacheError As Double,inputError As Double,stateError As Double,n0 As Long,calls As Long
 SuppressUserMessages=True:P3LoadTimeFrame folder
 base=P3CommittedDisp:n0=P3SuccessfulIncrementCount
 ReDim u1(0 To 2*NumberOfNode-1):ReDim u2(0 To 2*NumberOfNode-1)
 Set sheet=ThisWorkbook.Worksheets("結果節点"):data=sheet.UsedRange.Value2
 For r=2 To UBound(data,1)
  If IsNumeric(data(r,1)) And IsNumeric(data(r,2)) Then
   stage=CLng(data(r,1)):node=CLng(data(r,2))-1
   If node>=0 And node<NumberOfNode Then
    If stage=1 Then u1(2*node)=CDbl(data(r,5)):u1(2*node+1)=CDbl(data(r,6))
    If stage=2 Then u2(2*node)=CDbl(data(r,5)):u2(2*node+1)=CDbl(data(r,6))
   End If
  End If
 Next r
 For i=0 To lastDof:TDisp(i)=base(i):Next i
 For node=0 To NumberOfNode-1
  freeNode=FEMFreeNodeMap(node)
  If freeNode>=0 Then
   freeNode=P6GetInternalFreeNode(freeNode)
   If freeNode>=0 Then
    For i=0 To 1
     j=2*freeNode+i
     If NodeCond(j)=0 Then TDisp(j)=base(j)+amplitude*(u2(2*node+i)-u1(2*node+i))
    Next i
   End If
  End If
 Next node
 For i=0 To lastDof:UDisp(i)=TDisp(i):Next i
 P3RestoreCommittedMaterialState False:ReDim internal(lastDof)
 If Not P3EvaluateTrialState(base,internal) Then Err.Raise 1020,,"Material trial failed; choose another probe amplitude"
 FEMWriteNumericSetting "APEX_ELASTIC_CACHE",0#
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1021,,"Original tangent failed"
 orig=P6CSROriginalValues
 FEMWriteNumericSetting "APEX_ELASTIC_CACHE",1#
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1022,,"Cached tangent failed"
 If Not P6UseCSR Or Not P6CSRReady Then Err.Raise 1023,,"CSR path not active"
 For p=0 To P6CSRNNZ-1
  If Abs(orig(p)-P6CSROriginalValues(p))>cacheError Then cacheError=Abs(orig(p)-P6CSROriginalValues(p))
 Next p
 If Not P3RebuildTangentFromSpmat() Then Err.Raise 1024,,"Cached repeat failed"
 LMOriginal=P6CSROriginalValues
 ReDim LMInput(lastDof):ReDim LMOld(lastDof):ReDim LMNew(lastDof)
 For i=0 To lastDof
  If NodeCond(i)=0 Then LMInput(i)=Sin(CDbl(i)+1#)
 Next i
 bw=0
 For i=0 To nDof-1
  If NodeCond(i)=0 Then
   firstColumn=nDof:lastColumn=-1
   For p=P6CSRRowPtr(i) To P6CSRRowPtr(i+1)-1
    j=P6CSRColumnIndex(p)
    If NodeCond(j)=0 And LMOriginal(p)<>0# Then
     If j<firstColumn Then firstColumn=j
     If j>lastColumn Then lastColumn=j
    End If
   Next p
   If lastColumn-firstColumn>bw Then bw=lastColumn-firstColumn
  End If
 Next i
 FEMWriteNumericSetting "NATIVE_SPARSE_LM",0#:t0=Timer
 codeOld=FEMKernRegularized(nDof,bw,P6CSRRowPtr,P6CSRColumnIndex,LMOriginal,NodeCond,LMInput,LMOld,damping,0.00000001,residualOld,factOld)
 secondsOld=P6ElapsedMs(t0)/1000#
 FEMWriteNumericSetting "NATIVE_SPARSE_LM",1#
 If nativeLimitMB>0# Then FEMWriteNumericSetting "SOLVER_MEMORY_LIMIT_MB",nativeLimitMB
 calls=FEMSparseLMCalls:t0=Timer
 codeNew=FEMKernRegularized(nDof,bw,P6CSRRowPtr,P6CSRColumnIndex,LMOriginal,NodeCond,LMInput,LMNew,damping,0.00000001,residualNew,factNew)
 secondsNew=P6ElapsedMs(t0)/1000#
 For p=0 To P6CSRNNZ-1
  If Abs(LMOriginal(p)-P6CSROriginalValues(p))>inputError Then inputError=Abs(LMOriginal(p)-P6CSROriginalValues(p))
 Next p
 For i=0 To lastDof
  If Abs(base(i)-P3CommittedDisp(i))>stateError Then stateError=Abs(base(i)-P3CommittedDisp(i))
 Next i
 If n0<>P3SuccessfulIncrementCount Then Err.Raise 1025,,"Linear solve committed an increment"
 SparseLMFrameAudit=Array("PASS",codeOld,codeNew,residualOld,residualNew,secondsOld,secondsNew,FEMSparseLMCalls-calls,cacheError,inputError,stateError,MatrixSymmetryError,nDof,P6CSRNNZ,bw,mApexElasticHits):Exit Function
Failed:
 SparseLMFrameAudit=Array("ERROR|" & Err.Description):Err.Clear
End Function
'''


def run(book, checkpoint, out, amplitude, damping, expect_fallback=False, native_limit_mb=0):
    out.mkdir(parents=True, exist_ok=False)
    original = hashlib.sha256(book.read_bytes()).hexdigest()
    target = out/'lm_matrix_probe.xlsm'
    shutil.copy2(book, target)
    for dll in ['soilfem_native_x64.dll', 'soilfem_sparse_x64.dll']:
        shutil.copy2(book.parent/dll, out/dll)
    before = {p.pid for p in psutil.process_iter(['name'])
              if (p.info['name'] or '').lower() == 'excel.exe'}
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx('Excel.Application')
    _, pid = win32process.GetWindowThreadProcessId(app.Hwnd)
    assert pid not in before
    (out/'excel_owner.json').write_text(json.dumps(dict(pid=pid,owned=True,start=psutil.Process(pid).create_time())),encoding='utf8')
    app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
    wb=None
    try:
        wb=app.Workbooks.Open(str(target),UpdateLinks=0)
        wb.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString(DRIVER)
        compiler=app.VBE.CommandBars.FindControl(1,578)
        if compiler.Enabled:compiler.Execute()
        assert not app.VBE.CommandBars.FindControl(1,578).Enabled
        values=list(app.Run("'"+wb.Name+"'!SparseLMFrameAudit",str(checkpoint),amplitude,damping,native_limit_mb))
        assert len(values)==16 and values[0]=='PASS',values
        names=['status','old_code','new_code','old_normal_residual','new_normal_residual',
               'old_seconds','new_seconds','sparse_lm_calls','elastic_cache_matrix_change',
               'matrix_input_change','committed_displacement_change','matrix_asymmetry',
               'dofs','nnz','normal_bandwidth','elastic_cache_reuses']
        record=dict(zip(names,values))
        assert record['old_code']==1 and record['new_code']==1,record
        assert record['elastic_cache_reuses']>0,record
        assert (record['sparse_lm_calls']==0 if expect_fallback else record['sparse_lm_calls']>0),record
        assert all(record[k]==0 for k in ['elastic_cache_matrix_change','matrix_input_change','committed_displacement_change']),record
        arrays={kind:np.array(app.Run("'"+wb.Name+"'!SparseLMData",kind))
                for kind in ['rows','columns','values','locked','force','old','new']}
    finally:
        if wb is not None:wb.Close(False)
        app.Quit()
    assert hashlib.sha256(book.read_bytes()).hexdigest()==original
    rows,cols=arrays['rows'].astype(int),arrays['columns'].astype(int)
    a,locked=arrays['values'],arrays['locked']!=0
    row_id=np.repeat(np.arange(len(locked)),np.diff(rows))
    masked=np.where(locked[row_id]|locked[cols],0.,a)
    scale=np.sqrt(np.bincount(cols,weights=masked*masked,minlength=len(locked)))
    scale[scale<1e-30]=1
    normalized=masked/scale[cols]
    rhs=np.bincount(cols,weights=normalized*arrays['force'][row_id],minlength=len(locked))
    for name in ['old','new']:
        y=arrays[name]*scale
        product=np.bincount(row_id,weights=normalized*y[cols],minlength=len(locked))
        residual=rhs-np.bincount(cols,weights=normalized*product[row_id],minlength=len(locked))-damping*y
        residual[locked]=-y[locked]
        relative=float(np.linalg.norm(residual)/np.linalg.norm(rhs))
        record['independent_'+name+'_normal_residual']=relative
        assert relative<1e-8,record
    difference=float(np.linalg.norm((arrays['old']-arrays['new'])*scale)/max(1.,np.linalg.norm(arrays['old']*scale)))
    record.update(passed=True,amplitude=amplitude,damping=damping,scaled_correction_difference=difference,expected_legacy_fallback=expect_fallback,native_limit_mb=native_limit_mb,source_book_sha256=original,sparse_dll_sha256=hashlib.sha256((book.parent/'soilfem_sparse_x64.dll').read_bytes()).hexdigest())
    assert (difference==0 if expect_fallback else difference<5e-7),record
    np.savez_compressed(out/'assembled_system.npz',**arrays)
    (out/'comparison.json').write_text(json.dumps(record,indent=2),encoding='utf8')
    print(json.dumps(record),flush=True)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--book',type=Path,required=True)
    parser.add_argument('--checkpoint',type=Path,required=True)
    parser.add_argument('--out',type=Path,required=True)
    parser.add_argument('--amplitude',type=float,default=1e-4)
    parser.add_argument('--damping',type=float,default=1e-8)
    parser.add_argument('--expect-fallback',action='store_true')
    parser.add_argument('--native-memory-limit-mb',type=float,default=0)
    args=parser.parse_args()
    run(args.book.resolve(),args.checkpoint.resolve(),args.out.resolve(),args.amplitude,args.damping,args.expect_fallback,args.native_memory_limit_mb)
