"""Real Excel regression for issues80-82; never alter the supplied workbook."""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client

p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--expect-bugs',action='store_true');p.add_argument('--valid-checkpoint',type=Path);a=p.parse_args()
root=Path(__file__).resolve().parents[1];out=a.out.resolve();out.mkdir(parents=True,exist_ok=False)
source=a.book.resolve();book=out/'issues80_82_probe.xlsm';shutil.copyfile(source,book)
app=win32com.client.DispatchEx('Excel.Application');app.Visible=False;app.EnableEvents=False;app.DisplayAlerts=False;app.AutomationSecurity=1;w=None
report={'passed':False,'expect_bugs':a.expect_bugs,'source_sha256':hashlib.sha256(source.read_bytes()).hexdigest()}
try:
 w=app.Workbooks.Open(str(book),UpdateLinks=0);app.Calculation=-4135
 for ws in w.Worksheets:
  if ws.ProtectContents:ws.Protect(Password='',DrawingObjects=False,Contents=True,Scenarios=True,UserInterfaceOnly=True)
 mod=w.VBProject.VBComponents.Add(1);mod.Name='Issues8082QA'
 mod.CodeModule.AddFromString('''Option Explicit
Public Function Issue80Probe(ByVal folder As String, ByVal sentinel As String) As Variant
 Dim f As Integer, before As Integer, after As Integer, n As Integer, errCode As Long, state As String
 On Error GoTo Failed
 SuppressUserMessages=True
 f=FreeFile:Open sentinel For Output As #f
 Print #f,"before"
 before=FreeFile
 n=FEMIoTryResume(folder,True)
 after=FreeFile:errCode=AnalysisErrorNumber:state=ResultStatus
 If after<>before Then Close #before
 Print #f,"after":Close #f
 Issue80Probe=Array(before,after,errCode,state,n):Exit Function
Failed:
 Issue80Probe=Array("ERROR",Err.Number,Err.Description)
 On Error Resume Next
 If f>0 Then Close #f
End Function

Public Function Issue80Valid(ByVal folder As String) As Variant
 On Error GoTo Failed
 Dim before As Integer,after As Integer
 SuppressUserMessages=True:before=FreeFile
 P3LoadTimeFrame folder
 after=FreeFile
 FEMWriteTextSetting "EXPORT_LOAD",folder
 FEMWriteTextSetting "EXPORT_MODE","OFF"
 P0_RunAnalysis
 Issue80Valid=Array(ResultStatus,AnalysisErrorNumber,before,after,FSS,RelativeResidualFree,P6ReactionSumY):Exit Function
Failed:Issue80Valid=Array("ERROR",Err.Number,Err.Description)
End Function
Public Function QA82Run() As String
 On Error GoTo Failed
 SuppressUserMessages=True:MeshT6PatchCurrentSheet
 QA82Run="PASS|" & MeshT6PatchLastDetail:Exit Function
Failed:QA82Run="ERROR|" & Err.Number & "|" & Err.Description
End Function
''')
 w.VBProject.VBComponents('FEM').CodeModule.AddFromString('Public Function Issue81Probe() As String\n On Error GoTo Failed\n SuppressUserMessages=True:FEMInvalidateInputCache:P6LoadInputCache\n Issue81Probe="PASS":Exit Function\nFailed:Issue81Probe="ERROR|" & Err.Number & "|" & Err.Description\nEnd Function')
 patch=w.VBProject.VBComponents('MeshT6Patch').CodeModule
 patch.AddFromString('''
Public Function QA82Warm(ByVal patchScale As Double) As String
 On Error GoTo Failed
 Dim x() As Double,y() As Double,rs() As Variant,conditions As Variant
 ReDim x(1 To 6):ReDim y(1 To 6):ReDim rs(1 To 1,1 To 11):ReDim conditions(1 To 6,1 To 14)
 Dim moved As Long,j As Long,a As Long,b As Long
 x(2)=patchScale:x(3)=patchScale/2#:y(3)=patchScale*Sqr(3#)/2#
 For j=1 To 3
  a=j:b=j Mod 3+1:x(j+3)=(x(a)+x(b))/2#:y(j+3)=(y(a)+y(b))/2#
 Next j
 rs(1,1)=1:rs(1,2)=1:rs(1,3)=2:rs(1,4)=3:rs(1,5)=3
 rs(1,6)=4:rs(1,7)=5:rs(1,8)=3:rs(1,9)=6:rs(1,10)=1:rs(1,11)="T6"
 MeshT6PatchSmooth x,y,rs,conditions,moved
 QA82Warm="PASS":Exit Function
Failed:QA82Warm="ERROR|" & Err.Number & "|" & Err.Description
End Function
Public Sub QA82Reset()
 qLo=0#:qHi=0#:qAsp=0#:qJac=0#:tLo=0#:tHi=0#:tAsp=0#:scoreFloor=0#:crossFloor=0#
End Sub
''')
 ctl=app.VBE.CommandBars.FindControl(1,578)
 if ctl.Enabled:ctl.Execute()
 if app.VBE.CommandBars.FindControl(1,578).Enabled:
  pane=app.VBE.ActiveCodePane
  print('COMPILE_CONTEXT',pane.CodeModule.Parent.Name,pane.TopLine,pane.CodeModule.Lines(pane.TopLine,28),flush=True)
  print('SELECTION',win32com.client.gencache.EnsureDispatch(pane).GetSelection(),flush=True)
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled,'compile'
 prefix="'"+w.Name+"'!"
 def call(name,*args):return app.Run(prefix+name,*args)
 def setting(k,v):return call('FEMWriteTextSetting' if isinstance(v,str) else 'FEMWriteNumericSetting',k,v)
 #80: both invalid-ID exits, repeated in the same session, without closing other files.
 rows=[]
 for mode,content in [('duplicate','FOS_STAGE_ID=1\nFOS_STAGE_ID=2\n'),('nan','FOS_STAGE_ID=NaN\n'),('negative','FOS_STAGE_ID=-1\n')]:
  directory=out/mode;directory.mkdir();(directory/'meta.txt').write_bytes(content.encode('ascii'))
  for i in range(10):
   log=out/f'{mode}_{i}.sentinel.txt';r=list(call('Issue80Probe',str(directory),str(log)))
   assert r[2:]==[-2147218405,'INPUT_ERROR',0],r # vbObjectError+3099
   assert (r[1]>r[0]) if a.expect_bugs else (r[1]==r[0]),r
   assert log.read_text().splitlines()==['before','after'],'Unrelated open stream was closed'
   # Once the function returns, the same metadata can be exclusively opened.
   with (directory/'meta.txt').open('ab') as stream:stream.write(b'')
   rows.append(dict(case=mode,iteration=i,result=r))
 report['issue80']=rows;print('PASS issue80',flush=True)
 if a.valid_checkpoint:
  valid=list(call('Issue80Valid',str(a.valid_checkpoint.resolve())))
  assert valid[0]=='PASS' and valid[1]==0 and valid[2]==valid[3] and valid[5]<=1e-5,valid
  report['issue80_valid_resume_after_rejections']=valid

 def write_rows(sheet,data,cols):
  ws=w.Worksheets(sheet);last=max(1000,ws.Cells(ws.Rows.Count,1).End(-4162).Row);ws.Range(ws.Cells(2,1),ws.Cells(last,cols)).ClearContents()
  if data:ws.Range(ws.Cells(2,1),ws.Cells(len(data)+1,cols)).Value2=tuple(tuple(list(r)+[None]*(cols-len(r))) for r in data)
 def prepare(data):
  for sheet,key,cols in [('節点データ','nodes',14),('要素データ','elements',11),('材料データ','materials',14),('ステージ','stages',6),('載荷','loads',11),('接合','jointPairs',7),('壁面支持','faceSupports',7)]:write_rows(sheet,data.get(key,[]),cols)
  w.Worksheets('水条件').Range('B3').Value2='NONE';w.Worksheets('水条件').Range('M12:M211').ClearContents()
  try:w.Worksheets('要素セット').Range('A2:N1000').ClearContents()
  except Exception:pass
  setting('MESH_GEN_COMPARE',1);call('FEMInvalidateInputCache')
 #81: use raw cells, not a normalized fixture writer.
 data=json.loads((root/'tests/fixtures/face_support/static.json').read_bytes());prepare(data)
 cases=[]
 for name,alias in [('GRAVITY',False),('WEIGHT',True),('自重',True),('LOAD',False),('APPLY',False),('DISP',True),('載荷',True),('UNLOAD',False),('除荷',True),('SRM',False),('FS',True),('強度低減',True),('  自重  ',True),(' gravity ',False)]:
  write_rows('ステージ',[[1,name,'',1,1,'raw alias']],6);r=call('Issue81Probe')
  assert (r.startswith('ERROR|') if a.expect_bugs and alias else r=='PASS'),(name,r)
  cases.append(dict(kind=name,result=r))
 for kind in ['BIRTH','誕生','盛土','DEATH','死滅','掘削','KILL','RESET_U','変位リセット','RESET_STRESS','応力リセット','MATSET','材料変更']:
  write_rows('ステージ',[[1,kind,'',1,1,'unsupported']],6);r=call('Issue81Probe');assert r.startswith('ERROR|') and '壁面支持は静的' in r,(kind,r)
  cases.append(dict(kind=kind,result=r,expected_rejection=True))
 report['issue81']=cases;print('PASS issue81',flush=True)
 #82: real public sheet operation after different prior meshes; compare with fresh module state.
 mixed=json.loads((root/'tests/fixtures/mixed_t6/mixed_water.json').read_bytes())
 def mesh_setup(iterations=0,rebuild=1,scale=1.):
  d=json.loads(json.dumps(mixed))
  for row in d['nodes']:row[1]*=scale;row[2]*=scale
  prepare(d)
  for k,v in [('MESH_T6_PATCH_ENABLE',1),('MESH_T6_PATCH_ITERATIONS',iterations),('MESH_T6_PATCH_REBUILD',rebuild),('MESH_T6_MIN_ANGLE_DEG',50),('MESH_T6_MAX_ANGLE_DEG',100)]:setting(k,v)
 def snapshot():return dict(nodes=w.Worksheets('節点データ').Range('A2:N15').Value2,elements=w.Worksheets('要素データ').Range('A2:K4').Value2)
 cases=[]
 for scale in [1.,.001]:
  mesh_setup(scale=scale);call('QA82Reset');cold=call('QA82Run');base=snapshot();assert cold.startswith('PASS|'),cold
  for warm_scale in [1.,1e8]:
   mesh_setup(iterations=1,scale=scale);assert call('QA82Warm',warm_scale)=='PASS';setting('MESH_T6_PATCH_ITERATIONS',0)
   r=call('QA82Run')
   assert r.startswith('ERROR|') if a.expect_bugs else r.startswith('PASS|'),r
   if not a.expect_bugs:assert snapshot()==base,'Prior mesh changed geometry/conditions/rebuild decision'
   cases.append(dict(scale=scale,warm_scale=warm_scale,result=r,cold=cold,identical_to_cold=not a.expect_bugs))
 for iterations,rebuild in [(0,0),(1,0),(1,1)]:
  mesh_setup(iterations=iterations,rebuild=rebuild);call('QA82Reset')
  if iterations==0:
   w.Worksheets('節点データ').Range('B2').Formula='=0'
   before=w.Worksheets('節点データ').Range('A2:N15').Formula
  r=call('QA82Run');assert r.startswith('PASS|'),r
  if iterations==0:
   equal=w.Worksheets('節点データ').Range('A2:N15').Formula==before
   assert not equal if a.expect_bugs else equal,'Both OFF must preserve formulas and avoid sheet rewrite'
  cases.append(dict(iterations=iterations,rebuild=rebuild,result=r))
 report['issue82']=cases;report['passed']=True
 print('PASS: issues80-82 '+('before-fix bugs reproduced' if a.expect_bugs else 'regressions and controls'),flush=True)
finally:
 (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2,allow_nan=False).encode('utf8'))
 if w is not None:w.Close(False)
 app.Quit()
