"""Actual upper-reached roundtrips and explicit synthetic search responses."""
from pathlib import Path
import argparse,hashlib,json,re,shutil,subprocess
import numpy as np
import psutil,win32com.client,win32process
from check_exssas_srm_excel import fixture,ROOT
from workbook_xml import read

STUB='''Private Function P3TryStrengthFactor(ByVal strengthFactor As Double) As Boolean
 AUBValues(AUBCount)=strengthFactor:AUBCount=AUBCount+1
 P3SrmTrialCount=P3SrmTrialCount+1:P3SrmSnapReady=False
 If strengthFactor<=AUBThreshold+0.000000000001 Then
  P3SrmLower=strengthFactor:P3SrmTrialClassification="CONVERGED"
  ResultStatus=RESULT_PASS:P3TryStrengthFactor=True
 Else
  P3SrmTrialClassification="NONCONVERGENCE_BOUNDARY"
  ResultStatus=RESULT_NONCONVERGED:P3FailureKind="GLOBAL_ITERATION_LIMIT"
 End If
End Function'''
DRIVER='''
Public Function AUBRun(ByVal bound As Double,ByVal threshold As Double,ByVal reuseFailure As Boolean,ByVal intervalOn As Long) As Variant
 On Error GoTo Failed
 AUBThreshold=threshold:AUBReuse=reuseFailure:AUBCount=0:ReDim AUBValues(127)
 FEMWriteTextSetting "FLOW_POLICY","INCONSISTENT"
 FEMWriteNumericSetting "SRM_GLOBAL_DAVIS0_FS_UPPER",-1#
 FEMWriteNumericSetting "SRM_FMAX",3#
 FEMWriteNumericSetting "SRM_FIXED_FS",0#
 FEMWriteNumericSetting "SRM_GLOBAL_FS_UPPER",bound
 FEMWriteNumericSetting "SRM_ANALYTIC_UPPER_INTERVAL",intervalOn
 FEMWriteNumericSetting "SRM_TOL",0.005
 FEMWriteNumericSetting "SRM_SCAN_STEP",0.15
 FEMWriteNumericSetting "ACCEL_V3_COST_SEARCH",0#
 P3GravityReuseStatus="DEFER":P3CurrentStrengthFactor=1#
 P3UserCancel=False:P3SearchFatal=False:SuppressUserMessages=True
 AnalysisMessage="":ResultStatus="":P3FosInterpretation="UNDETERMINED"
 Dim ok As Boolean:ok=P3RunStrengthReduction()
 AUBRun=Array(ok,P3FosInterpretation,P3FosPass,P3FosFail,P3FosMid,P3FosWidth,P3FosBracket,AUBCount,AUBValues,ResultStatus,AnalysisMessage):Exit Function
Failed:
 AUBRun=Array("ERROR",Err.Source,Err.Description)
End Function
'''

ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);ap.add_argument('--control-flow-only',action='store_true');a=ap.parse_args();a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);book=a.book.resolve();original=hashlib.sha256(book.read_bytes()).hexdigest();records=[];base=book if a.control_flow_only else None
for bound in ([] if a.control_flow_only else [1.,1.-5e-13,1.+5e-13,1.004,1.155]):
 for reuse in [0,1]:
  f=fixture();label=f'b{bound:.13f}_r{reuse}';f['name']=label;f['settings'].update(SRM_FIXED_FS=0,SRM_GLOBAL_FS_UPPER=bound,SRM_ANALYTIC_UPPER_INTERVAL=1,SRM_REUSE_STATIC_FS1=reuse,SRM_SCAN_STEP=.15,SRM_TOL=.005,ACCEL_TRACE=1)
  path=a.out/(label+'.json');path.write_text(json.dumps(f),encoding='utf8');dest=a.out/label
  with (a.out/(label+'.log')).open('w',encoding='utf8') as log:
   subprocess.run(['pwsh','-NoProfile','-File',str(ROOT/'tests/run_groundwater_fixture.ps1'),'-Book',str(book),'-Fixture',str(path),'-Out',str(dest),'-Flow','INCONSISTENT','-Resume','-ReopenResume'],cwd=ROOT,stdout=log,stderr=subprocess.STDOUT,check=True)
  result=json.loads((dest/'result.json').read_text(encoding='utf-8-sig'));fos=result['fos'];reached=abs(bound-1)<1e-7;expected='FEM_ANALYTIC_UPPER_REACHED' if reached else 'FEM_ANALYTIC_UPPER_INTERVAL';assert result['status'].startswith('PASS|') and fos[0]==expected,(label,result['status'],fos)
  assert abs(fos[2]-bound)<1e-12
  if reached:assert fos[1]==fos[3]==1 and fos[4]==0
  else:assert 0<fos[4]<=.005+1e-12
  logs=[p for p in dest.rglob('run.log')];trials=[]
  for file in logs:
   text=file.read_text(encoding='cp932',errors='replace')
   assert 'FOS_UPPER_ROLE=ANALYTIC_SURFACE_BOUND' in text and 'FOS_FAIL=NA' in text
   for line in text.splitlines():
    if 'SRM試行' in line and ',TRY,' in line:
     match=re.search(r'Fs=([0-9.]+)',line)
     if match:trials.append(float(match[1]))
  assert all(v<=bound+1e-7 for v in trials),(label,trials)
  xml=read(dest/(label+'.xlsm'));assert any(expected in str(v) for v in xml['ステージ結果'].values()),label
  frames=[p for p in dest.rglob('meta.txt') if p.parent.name.endswith('_SRM')];assert frames and all(expected in p.read_text(encoding='cp932') for p in frames)
  records.append(dict(case=label,artificial_bound=True,actual_fem=True,passed=True,fos=fos[:5],reopened_resume=True,trial_factors=trials));print(label,expected,'PASS',flush=True)
  (a.out/'real_cases_partial.json').write_text(json.dumps(dict(passed_so_far=True,records=records),indent=2),encoding='utf8')
  if base is None:base=dest/'fresh_results.xlsm'

# These explicit response substitutions test control flow, not equilibrium or
# physical failure. No state or Fs from this section is saved as FEM evidence.
base_hash=hashlib.sha256(base.read_bytes()).hexdigest();copy=a.out/'synthetic_search.xlsm';shutil.copy2(base,copy)
for dll in ['soilfem_native_x64.dll','soilfem_sparse_x64.dll']:shutil.copy2(base.parent/dll,a.out/dll)
before={p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower()=='excel.exe'};win32com.client.gencache.GetClassForCLSID=lambda _:None;app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before
(a.out/'excel_owner.json').write_text(json.dumps(dict(pid=pid,start=psutil.Process(pid).create_time(),preexisting_pids=list(before))));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None
try:
 w=app.Workbooks.Open(str(copy),UpdateLinks=0)
 cm=w.VBProject.VBComponents('FEMEngine').CodeModule;s=cm.Lines(1,cm.CountOfLines).replace('\r\n','\n')
 def replace_function(name,body):
  global s
  pattern=rf'(?:Private|Public) Function {name}\([^\n]*\n.*?\nEnd Function';s,count=re.subn(pattern,lambda _:body,s,flags=re.S);assert count==1,name
 replace_function('P3TryStrengthFactor',STUB)
 replace_function('P3CanReuseStaticPrefixForFs1','Private Function P3CanReuseStaticPrefixForFs1() As Boolean\nEnd Function')
 replace_function('P3CanReuseGravityForFs1','Private Function P3CanReuseGravityForFs1() As Boolean\n P3CanReuseGravityForFs1=AUBReuse\nEnd Function')
 replace_function('P3IsFatalFailure','Private Function P3IsFatalFailure() As Boolean\nEnd Function')
 replace_function('P3SrmFailureClass','Public Function P3SrmFailureClass() As String\n P3SrmFailureClass="NONCONVERGENCE_BOUNDARY"\nEnd Function')
 s=s.replace('Option Explicit','Option Explicit\nPrivate AUBThreshold As Double,AUBReuse As Boolean,AUBCount As Long,AUBValues() As Double',1)+DRIVER;cm.DeleteLines(1,cm.CountOfLines);cm.AddFromString(s)
 # The synthetic search has no physical displacement arrays. Its reused-
 # failure performance formatter must not try to inspect those arrays.
 io=w.VBProject.VBComponents('FEMIo').CodeModule;t=io.Lines(1,io.CountOfLines).replace('\r\n','\n');t,count=re.subn(r'Public Sub P6PerfEmitReuse\([^\n]*\n.*?\nEnd Sub','Public Sub P6PerfEmitReuse(ByVal statusText As String)\nEnd Sub',t,flags=re.S);assert count==1;io.DeleteLines(1,io.CountOfLines);io.AddFromString(t)
 control=app.VBE.CommandBars.FindControl(1,578)
 if control.Enabled:control.Execute()
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled
 for bound,threshold,enabled,expected in [(.904,.9,1,'FEM_ANALYTIC_UPPER_INTERVAL'),(.924,.93,1,'FEM_ANALYTIC_UPPER_INTERVAL'),(.94,.93,1,'NUMERICAL_BRACKET'),(1.,.999,1,'NUMERICAL_BRACKET'),(.804,.8,1,'NUMERICAL_BRACKET'),(.904,.9,0,'NUMERICAL_BRACKET')]:
  for reuse in [False,True]:
   v=list(app.Run("'"+w.Name+"'!AUBRun",bound,threshold,reuse,enabled));assert len(v)==11 and v[0] is True and v[1]==expected,v;trials=list(v[8])[:int(v[7])]
   assert v[2]<=v[3] and v[5]<=.005+1e-12
   if enabled:assert all(x<=bound+1e-12 for x in trials if abs(x-1)>1e-12),trials
   if bound==.904 and enabled:np.testing.assert_allclose(v[2:6],[.9,.904,.902,.004],rtol=0,atol=1e-12)
   if bound==.94:assert v[3]<bound
   records.append(dict(artificial_trial_responses=True,physical_fem_result=False,bound=bound,passing_response_up_to=threshold,reuse_initial_failure=reuse,interval_enabled=enabled,interpretation=v[1],pass_factor=v[2],upper=v[3],trial_factors=trials,passed=True));print('synthetic',bound,reuse,expected,'PASS',flush=True)
 for bound,threshold,enabled,expected in [(.85,.22,1,'PASS'),(.85,.19,1,'NONCONVERGED'),(.2,.22,1,'PASS'),(.199,.22,1,'INPUT_ERROR'),(.85,.22,0,'PASS')]:
  for reuse in [False,True]:
   v=list(app.Run("'"+w.Name+"'!AUBRun",bound,threshold,reuse,enabled));assert len(v)==11,v;trials=list(v[8])[:int(v[7])]
   assert v[0] is (expected=='PASS'),v
   floor_trials=sum(abs(x-.2)<1e-12 for x in trials)
   if expected=='INPUT_ERROR':
    assert not trials and v[9]=='INPUT_ERROR' and '探索下限Fs=0.2未満' in v[10],v
   else:
    assert floor_trials==1,trials
    if enabled:assert all(x<=bound+1e-12 for x in trials if abs(x-1)>1e-12),trials
    if expected=='NONCONVERGED':assert v[9]=='NONCONVERGED' and 'Fs=0.2でも' in v[10],v
    else:assert v[2]>=.2 and v[5]<=.005+1e-12,v
   records.append(dict(descent_floor_regression=True,artificial_trial_responses=True,physical_fem_result=False,bound=bound,passing_response_up_to=threshold,reuse_initial_failure=reuse,interval_enabled=enabled,status=v[9],message=v[10],trial_factors=trials,floor_trials=floor_trials,passed=True));print('descent_floor',bound,threshold,reuse,expected,'PASS',flush=True)
finally:
 if w is not None:w.Close(False)
 app.Quit()
assert hashlib.sha256(book.read_bytes()).hexdigest()==original
assert hashlib.sha256(base.read_bytes()).hexdigest()==base_hash
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,source_unchanged=True,records=records),indent=2),encoding='utf8')
