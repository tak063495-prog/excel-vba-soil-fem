"""Execute PR68's actual legacy pressure-bound routine after real input loading.
This is PR-only metadata/lookup verification, not a full checkpoint/analysis test.
"""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
ROOT=Path(__file__).resolve().parents[1]
p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True,help='Compiled PR68 reference workbook, not the main delivery');p.add_argument('--out',type=Path,required=True);a=p.parse_args()
source=a.book.resolve();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False);target=out/'lookup.xlsm';shutil.copyfile(source,target)
d=json.loads((ROOT/'tests/fixtures/issue62_67/dry_fixed_fs.json').read_text(encoding='utf8'))
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
records=[]
try:
 w=app.Workbooks.Open(str(target),UpdateLinks=0)
 for ws in w.Worksheets:ws.Unprotect()
 def run(n,*args):return app.Run("'"+w.Name+"'!"+n,*args)
 def rows(sheet,r,c,data):
  if data:
   cols=max(map(len,data));w.Worksheets(sheet).Cells(r,c).GetResize(len(data),cols).Value=tuple(tuple(v+[None]*(cols-len(v))) for v in data)
 for sheet,key in [('節点データ','nodes'),('要素データ','elements'),('材料データ','materials'),('載荷','loads'),('接合','jointPairs')]:
  w.Worksheets(sheet).Range('A2:N60001').ClearContents();rows(sheet,2,1,d.get(key))
 w.Worksheets('壁面支持').Range('A2:G2000').ClearContents()
 w.Worksheets('ステージ').Range('A2:F2000').ClearContents();rows('ステージ',2,1,[[1,'GRAVITY','',1,1,'lookup fixture']])
 ws=w.Worksheets('水条件')
 for addr in ['A12:D211','F12:J211','L12:T211','V12:AB211','AC12:AL211','A216:F415','V216:AB415','V420:X2000']:ws.Range(addr).ClearContents()
 for addr,v in [('B3','HYDROSTATIC'),('B4',10),('B5','W'),('B6','AUTO')]:ws.Range(addr).Value2=v
 rows('水条件',12,1,[['W',-1,3,''],['W',3,3,''],['X',-1,3,''],['X',3,7,'']])
 rows('水条件',12,6,[[1,'EFFECTIVE',1e-5,'W','']])
 cm=w.VBProject.VBComponents('FEMWater').CodeModule
 cm.AddFromString('''
Public Function QA71Lookup(ByVal mode As Long) As Variant
 On Error GoTo Failed
 Dim value As Double,profile As String,points As Variant,one(0 To 1,0 To 0) As Double,px As Double,py As Double
 SuppressUserMessages=True:mOverrideProfile="":FEMInvalidateSettingCache:GWPreviewCompute
 If mode=1 Then GWStage "X":GWUseFinalPressure
 profile=mMatProfile(Elem(0).MatNo):If profile="*" Then profile=mProfile
 If mode=2 Then mProfileData.Remove profile
 If mode=3 Then mProfileData(profile)=one
 If mode=4 Then
  points=mProfileData(profile):FEMGaussPhysicalXY 0,0,px,py
  points(0,0)=px:mProfileData(profile)=points:mOutsideDry=True
 End If
 If mode=5 Then mMode="STEADY"
 If mode=6 Then Material(Elem(0).MatNo).kind="STRUCT"
 value=GWLegacyPressureRoundoff(0,0)
 QA71Lookup=Array("PASS",value,mMatProfile(Elem(0).MatNo),mProfile):Exit Function
Failed:QA71Lookup=Array("ERROR",Err.Description,"","")
End Function
''')
 ctl=app.VBE.CommandBars.FindControl(1,578)
 if ctl.Enabled:ctl.Execute()
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled
 baseline=None
 for raw in ['W','*',None]:
  for mode in [0,1]:
   ws.Range('I12').Value2=raw;r=list(run('QA71Lookup',mode))
   assert r[0]=='PASS' and r[1]>0,r
   if raw=='W' and mode==0:baseline=r[1]
   expected=baseline*(2 if raw!='W' and mode==1 else 1)
   assert abs(r[1]-expected)<1e-14,(raw,mode,r,expected)
   if raw is None:assert r[2]=='*'
   records.append(dict(raw_material_profile=raw,mode=mode,result=r,passed=True))
 for mode in [2,3,4,5,6]:
  ws.Range('I12').Value2='*';r=list(run('QA71Lookup',mode))
  if mode in [2,3]:assert r[0]=='ERROR' and '水位線' in r[1],r
  else:assert r[0]=='PASS' and r[1]==0,r
  records.append(dict(mode=mode,result=r,passed=True))
 report=dict(passed=True,reference_commit='0ee780a33db8bcc3c5e46152b33de3c8b0a27569',source_workbook_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),
   scope='PR68-only real input normalization and actual compatibility-bound lookup; no complete checkpoint/resume execution claimed',records=records)
 (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode('utf8'))
 print('PASS: PR68 issue71 lookup/input controls',len(records),flush=True)
finally:
 for wb in list(app.Workbooks):wb.Close(False)
 app.Quit()
