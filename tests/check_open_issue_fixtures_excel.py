"""Run selected issue fixtures in owned Excel instances, preserving the source.
Supports expected input rejection and full dry/wet issue67 save/reopen/resume.
"""
from pathlib import Path
import argparse,csv,hashlib,json,math,re,shutil,time
import win32com.client

ap=argparse.ArgumentParser();ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True)
ap.add_argument('--expect-cumulative-bug',action='store_true')
ap.add_argument('--fixtures',nargs='+',required=True);a=ap.parse_args()
root=Path(__file__).resolve().parents[1];source=a.book.resolve();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False)
digest=hashlib.sha256(source.read_bytes()).hexdigest();records=[]

def save():
    (out/'report.json').write_bytes(json.dumps(dict(source_sha256=digest,records=records),ensure_ascii=False,indent=2,allow_nan=False).encode('utf8'))

for fixture in a.fixtures:
    f=Path(fixture);f=f if f.is_absolute() else root/'tests/fixtures'/fixture
    d=json.loads(f.read_text(encoding='utf-8-sig'));folder=out/d['name'];folder.mkdir()
    target=folder/'fixture.xlsm';shutil.copyfile(source,target)
    for dll in ['soilfem_band_fast_x64.dll','soilfem_native_x64.dll']:
        if (source.parent/dll).exists():shutil.copyfile(source.parent/dll,folder/dll)
    app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
    app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
    try:
        w=app.Workbooks.Open(str(target),UpdateLinks=0)
        for ws in w.Worksheets:ws.Unprotect()
        def run(name,*args):return app.Run("'"+w.Name+"'!"+name,*args)
        def rows(sheet,r,c,data):
            if data:
                cols=max(map(len,data));v=tuple(tuple(row+[None]*(cols-len(row))) for row in data)
                w.Worksheets(sheet).Cells(r,c).GetResize(len(v),cols).Value=v
        run('FEMEnsureStageSheets')
        for sheet,key in [('節点データ','nodes'),('要素データ','elements'),('材料データ','materials'),('ステージ','stages'),('載荷','loads'),('接合','jointPairs')]:
            w.Worksheets(sheet).Range('A2:N60001').ClearContents();rows(sheet,2,1,d.get(key))
        run('FEMWaterInstallUi');water=d['water'];ws=w.Worksheets('水条件')
        for addr in ['A12:D211','F12:J211','L12:T211','V12:AB211','AC12:AL211','A216:F415','V216:AB415','V420:X2000']:ws.Range(addr).ClearContents()
        for addr,value in [('B3',water['mode']),('B4',water['gamma']),('B5',water['defaultProfile']),('B6',water['auto'])]:ws.Range(addr).Value=value
        for key,r,c in [('profiles',12,1),('materials',12,6),('boundaries',216,1),('stagePlans',12,12),('coupledMaterials',12,22),('timeOptions',12,29),('drainSets',216,22),('timeCurves',420,22)]:rows('水条件',r,c,water.get(key))
        settings=dict(MESH_GEN_COMPARE=1,EXPORT_MODE='STAGE',EXPORT_LOAD='',FLOW_POLICY='INCONSISTENT',NATIVE_DLL='AUTO',OUTPUT_STAGE_MODE='ALL')
        settings.update(d.get('settings',{}))
        for key,value in settings.items():run('FEMWriteTextSetting' if isinstance(value,str) else 'FEMWriteNumericSetting',key,value)
        driver=w.VBProject.VBComponents.Add(1);driver.Name='OpenIssueQA'
        driver.CodeModule.AddFromString('''Option Explicit
Public Function QARunIssue() As String
 On Error GoTo Failed
 SuppressUserMessages=True:FEMInvalidateSettingCache
 If UCase$(ThisWorkbook.Worksheets("水条件").Range("B3").Value2)<>"NONE" Then GWPreviewCompute
 ThisWorkbook.Worksheets("水条件").Range("B7").Value2=GWInputSignature()
 P0_RunAnalysis
 QARunIssue=ResultStatus & "|" & AnalysisMessage:Exit Function
Failed:QARunIssue="ERROR|" & Err.Description
End Function
Public Function QAStateIssue() As Variant
 QAStateIssue=Array(AnalysisOK,ResultStatus,AnalysisMessage,FSS,P3FosPass,P3FosFail,P3FosMid,P3FosWidth,P3FosInterpretation,P3SrmTrialCount,P3FosSourceStageId)
End Function
Public Function QAPhysicalIssue() As Variant
 Dim a() As Variant,i As Long,k As Long,g As Long,j As Long,n As Long
 ReDim a(0 To lastDof+NumberOfElement*16)
 For i=0 To lastDof:a(i)=TDisp(i):Next i:n=lastDof+1
 For k=0 To NumberOfElement-1:For g=0 To 3:For j=0 To 2:a(n)=Elem(k).Stmat(j,g):n=n+1:Next j
 a(n)=Elem(k).Stmat(16,g):n=n+1:Next g:Next k
 QAPhysicalIssue=a
End Function
Public Function QAPlotIssue() As String
 On Error GoTo Failed
 SuppressUserMessages=True:FEM24Error="":FEM24Plot
 If Len(FEM24Error)>0 Then Err.Raise vbObjectError+8240,,FEM24Error
 If Len(FEMViewerLastSvg)=0 Then Err.Raise vbObjectError+8241,,"No result drawing"
 QAPlotIssue="PASS":Exit Function
Failed:QAPlotIssue="ERROR|" & Err.Description
End Function
''')
        if d.get('checkWaterSnapshot'):
            ps=(root/'tests/run_issue43_snapshot.ps1').read_text(encoding='utf-8-sig')
            probes=re.findall(r"AddFromString\(@'\n(.*?)\n'@\)",ps,re.S)
            assert len(probes)==2
            # Editing a VBA module resets the project. Install all probes before
            # computing the physical state that they will subsequently inspect.
            for module,probe in zip(['FEMEngine','FEMWater'],probes):w.VBProject.VBComponents(module).CodeModule.AddFromString(probe)
            driver.CodeModule.AddFromString('''
Public Function QASave43() As String
 On Error GoTo Failed
 Call I43Save
 QASave43="PASS":Exit Function
Failed:QASave43="ERROR|" & Err.Description
End Function
Public Function QADump43(ByVal path As String) As String
 On Error GoTo Failed
 I43Dump path:QADump43="PASS":Exit Function
Failed:QADump43="ERROR|" & Err.Description
End Function
Public Function QARestore43() As String
 On Error GoTo Failed
 If I43Restore() Then
  QARestore43="PASS"
 Else
  QARestore43="REJECT|" & ResultStatus & "|" & AnalysisMessage
 End If
 Exit Function
Failed:QARestore43="ERROR|" & Err.Description
End Function
''')
        t=time.time();status=run('QARunIssue')
        record=dict(case=d['name'],status=status,seconds=time.time()-t,fixture_sha256=hashlib.sha256(f.read_bytes()).hexdigest())
        if d.get('expectedPreviewError'):
            assert status.startswith('ERROR|') and d['expectedPreviewError'] in status,status
            record['passed']=True;record['expected_input_rejection']=True
        else:
            assert status.startswith('PASS|'),status
            record['state']=list(run('QAStateIssue'));record['passed']=True
            if d['name']=='issue26_hold':
                checkpoints=sorted((folder/'fixture_out').glob('stg*/plastic_cumulative.csv'))
                assert len(checkpoints)==4
                def values(p,keys):
                    with p.open(encoding='cp932') as f:return [[float(r[k]) for k in keys] for r in csv.DictReader(f)]
                keys=['ex_pl_cumulative','ey_pl_cumulative','gxy_pl_cumulative','ez_pl_cumulative','mult_cumulative']
                plastic=[values(p,keys) for p in checkpoints]
                nodes=[values(p.parent/'node.csv',['ux','uy']) for p in checkpoints]
                errors=[]
                for i,j in [(0,1),(2,3)]:
                    assert max(abs(x-y) for a,b in zip(nodes[i],nodes[j]) for x,y in zip(a,b))<1e-11
                    errors.append(max(abs(x-y) for a,b in zip(plastic[i],plastic[j]) for x,y in zip(a,b)))
                if a.expect_cumulative_bug:assert all(e>1e-8 for e in errors),errors
                else:assert all(e<1e-12 for e in errors),errors
                nonzero=max(abs(x-y) for a,b in zip(plastic[1],plastic[2]) for x,y in zip(a,b))
                assert nonzero>1e-8,nonzero
                record.update(cumulative_hold_deltas=errors,real_loading_plastic_delta=nonzero,expected_cumulative_bug=a.expect_cumulative_bug)
            if d['name'].startswith('issue46_'):
                plot=run('QAPlotIssue');assert plot=='PASS',plot
                shape=w.Worksheets('図').Shapes('P1Agg_ViewSVG')
                assert shape.Type==6 and shape.GroupItems.Count>1
                record['actual_result_plot_shapes']=shape.GroupItems.Count
                if d['name']=='issue46_no_reset':
                    cell=w.Worksheets('節点データ').Cells(2,2);x=cell.Value2;cell.Value2=x+.01
                    rejected=run('QAPlotIssue');assert rejected.startswith('ERROR|'),rejected
                    cell.Value2=x;record['changed_input_guard']=rejected
            if d.get('checkWaterSnapshot'):
                assert run('QASave43')=='PASS'
                assert run('QADump43',str(folder/'accepted_water.csv'))=='PASS'
                dirty=run('I43Dirty','A',0);assert dirty=='DIRTY',dirty
                assert run('QADump43',str(folder/'dirty_water.csv'))=='PASS'
                assert (folder/'accepted_water.csv').read_bytes()!=(folder/'dirty_water.csv').read_bytes()
                restored=run('QARestore43');assert restored=='PASS',restored
                assert run('QADump43',str(folder/'restored_water.csv'))=='PASS'
                assert (folder/'accepted_water.csv').read_bytes()==(folder/'restored_water.csv').read_bytes()
                record['water_snapshot_roundtrip']='PASS: actual private snapshot restored after deliberately changed profile; not a naturally generated failed SRM trial'
            if d.get('checkFosSourceResume'):
                checkpoints=list((folder/'fixture_out').glob('stg04_*/meta.txt'))
                assert len(checkpoints)==1,checkpoints
                checkpoint=checkpoints[0].parent
                original=(checkpoint/'meta.txt').read_text(encoding='cp932')
                assert '\nFOS_STAGE_ID=2\n' in original.replace('\r','')
                physical=list(run('QAPhysicalIssue'))
                # Persist and reopen the actual accepted model before resuming.
                w.Save();w.Close(False);w=app.Workbooks.Open(str(target),UpdateLinks=0)
                run('FEMWriteTextSetting','EXPORT_LOAD',str(checkpoint));resumed=run('QARunIssue')
                assert resumed.startswith('PASS|'),resumed
                after=list(run('QAPhysicalIssue'));err=max(abs(float(x)-float(y)) for x,y in zip(physical,after))
                assert len(after)==len(physical) and err<1e-8,err
                def result_rows():
                    r=w.Worksheets('ステージ結果').Range('A2:J12').Value2
                    return [list(v) for v in r if v[0] is not None]
                rr=result_rows();executed=[v for v in rr if v[0]==2];disabled=[v for v in rr if v[0]==3]
                assert len(executed)==len(disabled)==1
                assert abs(executed[0][4]-1.2)<1e-12 and executed[0][8]>0,rr
                assert disabled[0][4]==1 and disabled[0][8]==0,rr
                legacy=folder/'legacy_without_source';shutil.copytree(checkpoint,legacy)
                (legacy/'meta.txt').write_bytes(('\r\n'.join(l for l in original.splitlines() if not l.startswith('FOS_STAGE_ID='))+'\r\n').encode('cp932'))
                run('FEMWriteTextSetting','EXPORT_LOAD',str(legacy));legacy_result=run('QARunIssue')
                assert legacy_result.startswith('PASS|'),legacy_result
                rr_legacy=result_rows();assert [v for v in rr_legacy if v[0]==2][0][4]==1.2
                assert [v for v in rr_legacy if v[0]==3][0][8]==0
                invalid=[]
                for value in ['3','4','999','-1','NaN','2\nFOS_STAGE_ID=2']:
                    bad=folder/('bad_source_'+str(len(invalid)));shutil.copytree(checkpoint,bad)
                    text=original.replace('FOS_STAGE_ID=2','FOS_STAGE_ID='+value)
                    (bad/'meta.txt').write_bytes(text.replace('\n','\r\n').encode('cp932'))
                    run('FEMWriteTextSetting','EXPORT_LOAD',str(bad));bad_result=run('QARunIssue')
                    assert bad_result.startswith(('INPUT_ERROR|','ERROR|')),bad_result
                    assert '照査元' in bad_result or 'Fs診断' in bad_result,bad_result
                    invalid.append(dict(source=value,result=bad_result))
                record.update(resumed=resumed,result_rows=rr,physical_max_error=err,legacy_result=legacy_result,invalid_source_controls=invalid)
            w.SaveCopyAs(str(folder/'fresh_results.xlsm'))
        records.append(record);save();print('PASS',d['name'],status,flush=True)
    finally:
        for wb in list(app.Workbooks):wb.Close(False)
        app.Quit()
assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
print('PASS: native issue fixtures',len(records),flush=True)
