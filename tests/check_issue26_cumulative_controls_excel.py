"""Observer controls: dry zero updates skip stale values; pressure paths remain.
The initial physical hold fixture is solved; subsequent states are explicit
synthetic observer controls, not additional equilibrated constitutive solutions.
"""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
ap=argparse.ArgumentParser();ap.add_argument('--fixture-book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);a=ap.parse_args()
out=a.out.resolve();out.mkdir(parents=True,exist_ok=False);source=a.fixture_book.resolve();target=out/'controls.xlsm';shutil.copyfile(source,target)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
 w=app.Workbooks.Open(str(target),UpdateLinks=0);m=w.VBProject.VBComponents.Add(1);m.Name='CumulativeControlQA'
 m.CodeModule.AddFromString('''Option Explicit
Public Function QA26Control(ByVal mode As Long) As Variant
 Dim i As Long,g As Long,j As Long,oldGW As Boolean,oldFS As Boolean,oldUP As Boolean
 oldGW=GWActive:oldFS=FSActive:oldUP=P6MixedUP
 GWActive=(mode=2):FSActive=(mode=3):P6MixedUP=(mode=4)
 For i=0 To lastDof:P3CommittedDisp(i)=TDisp(i):Next i
 If mode=1 Then TDisp(Elem(0).elnode(0))=TDisp(Elem(0).elnode(0))+0.01
 For g=0 To 3
  For j=0 To 3:Elem(0).P2PlasticStrain(j,g)=0.1*(j+1):Next j
  Elem(0).P2PlasticMultiplier(g)=0.5
 Next g
 Call PlasticLogResetState
 Call PlasticLogAccepted
 QA26Control=Array(PlasticLogTotal(0,0,0),PlasticLogTotal(1,0,0),PlasticLogTotal(2,0,0),PlasticLogTotal(3,0,0),PlasticLogMultiplierTotal(0,0))
 GWActive=oldGW:FSActive=oldFS:P6MixedUP=oldUP
End Function
''')
 prefix="'"+w.Name+"'!"
 status=app.Run(prefix+'QARunIssue');assert status.startswith('PASS|'),status
 records=[]
 for mode in range(5):
  result=list(app.Run(prefix+'QA26Control',mode))
  expected=[0]*5 if mode==0 else [.1,.2,.3,.4,.5]
  assert max(abs(x-y) for x,y in zip(result,expected))<1e-14,result
  records.append(dict(mode=mode,result=result,passed=True))
 report=dict(passed=True,fixture_book_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),initial_physical_solve=status,
             control_scope='Synthetic observer-state transfer only; no physical solution claimed for the five assigned marker states',records=records)
 (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode('utf8'))
 print('PASS: cumulative observer5 controls',flush=True)
finally:
 for wb in list(app.Workbooks):wb.Close(False)
 app.Quit()
