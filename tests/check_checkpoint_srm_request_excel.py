"""Actual Excel fixed-Fs request changes, with compatible pre-SRM parents."""
from pathlib import Path
import argparse,hashlib,json,shutil,subprocess
import numpy as np
import psutil,win32com.client,win32process
from check_exssas_srm_excel import fixture,ROOT

DRIVER='''
Public Function CSRResume(ByVal folder As String) As Variant
 On Error GoTo Failed
 SuppressUserMessages=True
 FEMWriteTextSetting "EXPORT_LOAD",folder
 P0_RunAnalysis
 CSRResume=Array(ResultStatus,AnalysisMessage,FSS,P3FosPass,P3FosFail,P3FosWidth,P3SuccessfulIncrementCount,P3FosInterpretation,WFStress(),WFDisplacements())
 Exit Function
Failed:
 CSRResume=Array("ERROR",Err.Source & "|" & Err.Description)
End Function
'''

ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);a=ap.parse_args();a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);book=a.book.resolve();source_hash=hashlib.sha256(book.read_bytes()).hexdigest();records=[]
def fresh(f,label,resume=False):
 path=a.out/(label+'.json');f['name']=label;path.write_text(json.dumps(f),encoding='utf8');dest=a.out/label
 with (a.out/(label+'.log')).open('w',encoding='utf8') as log:
  subprocess.run(['pwsh','-NoProfile','-File',str(ROOT/'tests/run_groundwater_fixture.ps1'),'-Book',str(book),'-Fixture',str(path),'-Out',str(dest),'-Flow','INCONSISTENT']+(['-Resume'] if resume else []),cwd=ROOT,stdout=log,stderr=subprocess.STDOUT,check=True)
 result=json.loads((dest/'result.json').read_text(encoding='utf-8-sig'));assert result['status'].startswith('PASS|') and result['fos'][0]=='FIXED_FS_VERIFIED',result['fos']
 expected=f",FIXED,Fs={f['settings']['SRM_FIXED_FS']:.3f}"
 assert any(expected in log.read_text(encoding='cp932') for log in dest.rglob('run.log')),expected
 return dest,result
f=fixture();f['checkResumeAgainstSolverTolerance']=True;f['settings'].update(SRM_PSI_POLICY='CAP',SRM_FIXED_FS=1.2,MC_ZERO_PSI_C0_TENSION_APEX=1,SRM_GLOBAL_FS_UPPER=0,SRM_GLOBAL_DAVIS0_FS_UPPER=-1,SRM_ANALYTIC_UPPER_INTERVAL=0)
base,saved=fresh(f,'saved_120',True)
frames=[p.parent for p in base.rglob('meta.txt') if p.parent.name.startswith('stg')];final=[p for p in frames if 'KIND=SRM' in (p/'meta.txt').read_text(encoding='cp932')];assert len(final)==1;final=final[0]
parent=max([p for p in frames if p!=final],key=lambda p:p.name)
request=next(s for s in (final/'meta.txt').read_text(encoding='cp932').splitlines() if s.startswith('SRM_REQUEST='))
assert request.startswith('SRM_REQUEST=SRM_REQUEST_V2;fixed_fs=') and request.endswith(';psi=CAP') and ';tol=' not in request
f['settings']['SRM_FIXED_FS']=1.1;_,new=fresh(f,'fresh_110')
win32com.client.gencache.GetClassForCLSID=lambda _:None
for label,value,frame,reject,legacy in [('changed_fixed',1.1,final,True,False),('fixed_to_search',0,final,True,False),('unchanged',1.2,final,False,False),('parent_changed',1.1,parent,False,False),('legacy_final',1.2,final,True,True),('legacy_parent_changed',1.1,parent,False,True)]:
 dest=a.out/label;dest.mkdir();copy=dest/'resume.xlsm';shutil.copy2(base/'fresh_results.xlsm',copy)
 for dll in ['soilfem_native_x64.dll','soilfem_sparse_x64.dll']:shutil.copy2(base/dll,dest/dll)
 cp=dest/'checkpoint';shutil.copytree(frame,cp)
 if legacy:
  meta=(cp/'meta.txt').read_text(encoding='cp932');(cp/'meta.txt').write_text('\n'.join(s for s in meta.splitlines() if not s.startswith('SRM_REQUEST='))+'\n',encoding='cp932')
 if reject:(cp/'gauss.csv').write_text('INVALID_TEST_PAYLOAD\n',encoding='ascii')
 before={p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower()=='excel.exe'};app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before
 (dest/'excel_owner.json').write_text(json.dumps(dict(pid=pid,start=psutil.Process(pid).create_time(),preexisting_pids=list(before))));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None
 try:
  w=app.Workbooks.Open(str(copy),UpdateLinks=0);cm=w.VBProject.VBComponents.Add(1);cm.Name='CheckpointSrmRequestTest';cm.CodeModule.AddFromString(DRIVER);macro="'"+w.Name+"'!"
  control=app.VBE.CommandBars.FindControl(1,578)
  if control.Enabled:control.Execute()
  assert not app.VBE.CommandBars.FindControl(1,578).Enabled
  app.Run(macro+'FEMWriteNumericSetting','SRM_FIXED_FS',float(value));app.Run(macro+'FEMWriteTextSetting','EXPORT_MODE','OFF')
  v=list(app.Run(macro+'CSRResume',str(cp)));assert len(v)==10,v[:8]
  if reject:
   assert v[0]=='INPUT_ERROR' and 'SRM固定Fs・探索モード' in v[1],v[:8]
   assert all(float(x)==0 for x in v[2:7]),v[:8]
  else:
   assert v[0]=='PASS' and v[7]=='FIXED_FS_VERIFIED' and abs(v[2]-value)<1e-12,v[:8]
   expected=saved if label=='unchanged' else new
   np.testing.assert_allclose(np.asarray(v[8]),expected['stress'],atol=1e-8,rtol=1e-9);np.testing.assert_allclose(np.asarray(v[9]),expected['disp'],atol=1e-10,rtol=1e-9)
  records.append(dict(case=label,fixed_fs=value,legacy_request_missing=legacy,rejected_before_state_read=reject,status=v[0],message=v[1],fs=v[2],interpretation=v[7],actual_fem=True,passed=True));print(label,'PASS',flush=True)
 finally:
  if w is not None:w.Close(False)
  app.Quit()
assert hashlib.sha256(book.read_bytes()).hexdigest()==source_hash
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,source_unchanged=True,fresh_fixed_trial_logs_checked=[1.2,1.1],records=records),ensure_ascii=False,indent=2),encoding='utf8')
