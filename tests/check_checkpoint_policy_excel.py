"""Reject changed material/Fs policies before loading actual Excel checkpoints."""
from pathlib import Path
import argparse,hashlib,json,shutil,subprocess
import numpy as np
import psutil,win32com.client,win32process
from check_exssas_srm_excel import fixture,ROOT

DRIVER='''
Public Function CPPResume(ByVal folder As String) As Variant
 On Error GoTo Failed
 SuppressUserMessages=True
 FEMWriteTextSetting "EXPORT_LOAD",folder
 P0_RunAnalysis
 CPPResume=Array(ResultStatus,AnalysisMessage,FSS,P3FosPass,P3FosFail,P3FosWidth,P3SuccessfulIncrementCount)
 Exit Function
Failed:
 CPPResume=Array("ERROR",Err.Source & "|" & Err.Description)
End Function
'''

ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);a=ap.parse_args();a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);book=a.book.resolve();source_hash=hashlib.sha256(book.read_bytes()).hexdigest();records=[]
win32com.client.gencache.GetClassForCLSID=lambda _:None
for group in ['direct','davis','analytic','apex']:
 f=fixture();f['name']='policy_'+group;f['settings'].update(EXPORT_MODE='STAGE',MC_ZERO_PSI_C0_TENSION_APEX=1,SRM_FIXED_FS=1.2,SRM_GLOBAL_FS_UPPER=0,SRM_GLOBAL_DAVIS0_FS_UPPER=-1,SRM_ANALYTIC_UPPER_INTERVAL=0)
 flow='DAVIS' if group=='davis' else 'INCONSISTENT'
 if group=='analytic':f['settings'].update(SRM_FIXED_FS=0,SRM_FMAX=1.15,SRM_SCAN_STEP=.15,SRM_TOL=.005,SRM_GLOBAL_FS_UPPER=1.154)
 if group=='apex':
  f['materials'][0][5:8]=[35,0,0]
  f['loads']=[];f['stages']=[[1,'LOAD','',1,1,'Prescribed uniform expansion; actual composite apex history']]
  for node in f['nodes']:node[3:9]=[1,1,node[1]*1e-4,node[2]*1e-4,0,0]
 path=a.out/(group+'.json');path.write_text(json.dumps(f),encoding='utf8');dest=a.out/group
 with (a.out/(group+'.log')).open('w',encoding='utf8') as log:
  subprocess.run(['pwsh','-NoProfile','-File',str(ROOT/'tests/run_groundwater_fixture.ps1'),'-Book',str(book),'-Fixture',str(path),'-Out',str(dest),'-Flow',flow,'-Resume'],cwd=ROOT,stdout=log,stderr=subprocess.STDOUT,check=True)
 result=json.loads((dest/'result.json').read_text(encoding='utf-8-sig'));assert result['status'].startswith('PASS|')
 frames=[p.parent for p in dest.rglob('meta.txt') if p.parent.name.startswith('stg') and ('KIND=SRM' if group!='apex' else 'KIND=APPLY') in p.read_text(encoding='cp932')];assert len(frames)==1,frames;frame=frames[0]
 meta=(frame/'meta.txt').read_text(encoding='cp932');assert 'MODEL_FOS_POLICY=MODEL_FOS_POLICY_V1;' in meta
 if group=='apex':
  stress=np.array(result['stress']).reshape(-1,17)
  cap=(np.max(abs(stress[:,[0,1,2,16]]),axis=1)<1e-9)&(stress[:,[10,11,13]].sum(axis=1)<-1e-6)
  assert np.any(cap),'The saved history must actually contain a zero-stress tensile composite apex'
 changes=[('SRM_GLOBAL_FS_UPPER',1.1)] if group=='direct' else [('SRM_GLOBAL_DAVIS0_FS_UPPER',1.1)] if group=='davis' else [('SRM_ANALYTIC_UPPER_INTERVAL',1)] if group=='analytic' else [('MC_ZERO_PSI_C0_TENSION_APEX',0)]
 changes += [('LEGACY_WITHOUT_POLICY',0)] if group=='direct' else []
 for key,value in changes:
  probe=a.out/(group+'_'+key);probe.mkdir();copy=probe/'resume.xlsm';shutil.copy2(dest/'fresh_results.xlsm',copy)
  for dll in ['soilfem_native_x64.dll','soilfem_sparse_x64.dll']:shutil.copy2(dest/dll,probe/dll)
  cp=probe/'checkpoint';shutil.copytree(frame,cp)
  if key=='LEGACY_WITHOUT_POLICY':(cp/'meta.txt').write_text('\n'.join(s for s in meta.splitlines() if not s.startswith('MODEL_FOS_POLICY='))+'\n',encoding='cp932')
  # The policy check must precede mechanical-state reads, even if the later
  # payload is damaged. The unmodified real frame above already resumed.
  (cp/'gauss.csv').write_text('INVALID_TEST_PAYLOAD\n',encoding='ascii')
  before={p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower()=='excel.exe'};app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before
  (probe/'excel_owner.json').write_text(json.dumps(dict(pid=pid,start=psutil.Process(pid).create_time(),preexisting_pids=list(before))));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None
  try:
   w=app.Workbooks.Open(str(copy),UpdateLinks=0);cm=w.VBProject.VBComponents.Add(1);cm.Name='CheckpointPolicyTest';cm.CodeModule.AddFromString(DRIVER);macro="'"+w.Name+"'!"
   control=app.VBE.CommandBars.FindControl(1,578)
   if control.Enabled:control.Execute()
   assert not app.VBE.CommandBars.FindControl(1,578).Enabled
   if key!='LEGACY_WITHOUT_POLICY':app.Run(macro+'FEMWriteNumericSetting',key,float(value))
   v=list(app.Run(macro+'CPPResume',str(cp)));(probe/'response.json').write_text(json.dumps(v,ensure_ascii=False),encoding='utf8');assert len(v)==7 and v[0]=='INPUT_ERROR',v
   assert ('旧チェックポイント' if key=='LEGACY_WITHOUT_POLICY' else '材料則・Fs上限・解析上限区間') in v[1],v
   assert all(float(x)==0 for x in v[3:]),v
   # With no SRM stage, FSS is the initialized material parameter 1, not
   # a safety-factor result. The FOS diagnostics must still stay empty.
   assert float(v[2])==(1 if group=='apex' else 0),v
   records.append(dict(group=group,changed_setting=key,value=value,rejected_before_state_read=True,status=v[0],message=v[1],restored_fs=0,accepted_increments=0));print(group,key,'PASS',flush=True)
  finally:
   if w is not None:w.Close(False)
   app.Quit()
 assert json.loads((dest/'resume.json').read_text(encoding='utf-8-sig'))['status'].startswith('PASS|')
 if group!='apex':
  fresh=json.loads(json.dumps(f));key,value=changes[0];fresh['name']=group+'_new_policy';fresh['settings'][key]=value
  if group in ['direct','davis']:fresh.update(expectedAnalysisError='INPUT_ERROR',checkNoFsResult=True)
  fresh_path=a.out/(fresh['name']+'.json');fresh_path.write_text(json.dumps(fresh),encoding='utf8');fresh_out=a.out/fresh['name']
  with (a.out/(fresh['name']+'.log')).open('w',encoding='utf8') as log:
   subprocess.run(['pwsh','-NoProfile','-File',str(ROOT/'tests/run_groundwater_fixture.ps1'),'-Book',str(book),'-Fixture',str(fresh_path),'-Out',str(fresh_out),'-Flow',flow],cwd=ROOT,stdout=log,stderr=subprocess.STDOUT,check=True)
  if group=='analytic':
   new=json.loads((fresh_out/'result.json').read_text(encoding='utf-8-sig'));assert new['status'].startswith('PASS|') and new['fos'][0]=='FEM_ANALYTIC_UPPER_INTERVAL';np.testing.assert_allclose(new['fos'][1:5],[1.15,1.154,1.152,.004],atol=1e-10,rtol=0)
  records.append(dict(group=group,fresh_changed_policy_checked=True,expected_result='FEM_ANALYTIC_UPPER_INTERVAL' if group=='analytic' else 'INPUT_ERROR'))
 (a.out/'verification_partial.json').write_text(json.dumps(dict(completed_group=group,records=records),ensure_ascii=False,indent=2),encoding='utf8')
assert hashlib.sha256(book.read_bytes()).hexdigest()==source_hash
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,source_unchanged=True,unchanged_resume_groups=['direct','davis','analytic','apex'],actual_composite_apex_before_flag_change=True,records=records),ensure_ascii=False,indent=2),encoding='utf8')
