"""Execute real private Fs-restore code with explicit synthetic stage histories.
This tests metadata dispatch, not physical SRM convergence. Use the separate
end-to-end fixture/checkpoint test for complete analysis and reopening.
"""
from pathlib import Path
import argparse, hashlib, json, shutil
import win32com.client

ap=argparse.ArgumentParser()
ap.add_argument('--book',type=Path,required=True)
ap.add_argument('--out',type=Path,required=True)
ap.add_argument('--expect-bug',action='store_true')
a=ap.parse_args();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False)
source=a.book.resolve();target=out/'provenance_probe.xlsm';shutil.copyfile(source,target)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
    w=app.Workbooks.Open(str(target),UpdateLinks=0)
    for ws in w.Worksheets:ws.Unprotect()
    cm=w.VBProject.VBComponents('FEMIo').CodeModule
    modern='femIoResumeHasFosStageId' in cm.Lines(1,cm.CountOfLines)
    assert modern != a.expect_bug
    setup='''
  femIoResumeHasFosStageId = (mode = 1 Or mode = 2 Or mode = 3 Or mode = 5 Or mode = 6 Or mode = 10)
  femIoResumeFosStageId = 20
  P3FosSourceStageId = 777
  If mode = 2 Then femIoResumeFosStageId = 30
  If mode = 3 Then femIoResumeFosStageId = 50
  If mode = 5 Then femIoResumeFosStageId = 999
  If mode = 6 Or mode = 10 Then femIoResumeFosStageId = 0
''' if modern else ''
    source_value='P3FosSourceStageId' if modern else '-1'
    cm.AddFromString('''
Public Function QA67Restore(ByVal mode As Long) As Variant
  Dim ws As Worksheet, i As Long, ok As Boolean
  SuppressUserMessages = True:GWActive=False:ResultStatus=RESULT_PASS:AnalysisErrorNumber=0
  P3FosPass=9#:P3FosFail=0#:P3FosMid=9#:P3FosWidth=0#:P3FosBracket=False
  P3FosInterpretation="NOT_EVALUATED":P3SrmTrialCount=0:FSS=1.2:P3SrmNote=""
  P3StageN=5:femIoResumeIndex=4:femIoResumeStage=40:femIoResumeKind="LOAD":femIoResumeFss=1.2
  ReDim P3StageId(1 To 5):ReDim P3StageKind(1 To 5):ReDim P3StageOn(1 To 5)
  For i=1 To 5:P3StageId(i)=10*i:P3StageOn(i)=True:Next i
  P3StageKind(1)="GRAVITY":P3StageKind(2)="SRM":P3StageKind(3)="SRM":P3StageKind(4)="LOAD":P3StageKind(5)="SRM"
  P3StageOn(3)=False
  femIoResumeFosText="1.2,0,1.2,0,0,FIXED_FS_VERIFIED,7"
  If mode=4 Then P3StageId(2)=90
  If mode=6 Then femIoResumeFosText="0,0,0,0,0,NOT_EVALUATED,0"
  If mode=10 Then femIoResumeFosText="0,0,0,0,0,LEGACY_SOURCE_UNAVAILABLE,0"
  If mode=7 Then femIoResumeFosText="":femIoResumeIndex=2:femIoResumeStage=P3StageId(2):femIoResumeKind="SRM"
  If mode=8 Then
    GWActive=True:femIoResumeFosText="":P3FosInterpretation="NUMERICAL_BRACKET"
    P3FosPass=1.1:P3FosFail=1.3:P3FosMid=1.2:P3FosWidth=0.2:P3FosBracket=True:P3SrmTrialCount=7
  End If
  If mode=9 Then P3StageOn(2)=False
  Set ws=ThisWorkbook.Worksheets("ステージ結果")
  ws.Range("A2:J20").ClearContents
  For i=1 To 4
    ws.Cells(i+1,1).Value2=P3StageId(i):ws.Cells(i+1,2).Value2=P3StageKind(i)
    ws.Cells(i+1,4).Value2="PASS":ws.Cells(i+1,5).Value2=1#:ws.Cells(i+1,9).Value2=0
  Next i
''' + setup + '''
  ok=FEMIoRestoreFos()
  QA67Restore=Array(ok,ResultStatus,AnalysisErrorNumber,''' + source_value + ''',ws.Cells(3,5).Value2,ws.Cells(4,5).Value2,ws.Cells(3,9).Value2,ws.Cells(4,9).Value2,P3FosInterpretation,P3FosPass,P3SrmNote,FSS)
End Function
''')
    ctl=app.VBE.CommandBars.FindControl(1,578)
    if ctl.Enabled:ctl.Execute()
    assert not app.VBE.CommandBars.FindControl(1,578).Enabled
    records=[]
    for mode in ([0] if a.expect_bug else range(11)):
        r=list(app.Run("'"+w.Name+"'!QA67Restore",mode))
        if a.expect_bug:
            assert r[0] and r[4:8]==[1,1.2,0,7],r
        elif mode in [2,3,5]:
            assert not r[0] and r[1]=='INPUT_ERROR' and r[3:8]==[777,1,1,0,0] and r[9]==9,r
        elif mode in [6,9,10]:
            assert r[0] and r[3:8]==[0,1,1,0,0],r
            if mode in [9,10]:assert '識別不能' in r[10] and r[8]=='LEGACY_SOURCE_UNAVAILABLE' and r[9]==0 and r[11]==1.2,r
        else:
            assert r[0] and r[3:8]==[90 if mode==4 else 20,1.2,1,0 if mode==7 else 7,0],r
        records.append(dict(mode=mode,result=r))
    report=dict(passed=True,expected_bug=a.expect_bug,source_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),
                scope='Actual VBA metadata restore; synthetic diagnostic/state transfer, not a physical SRM result',records=records)
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2,allow_nan=False).encode('utf8'))
    print('PASS: issue67 actual-VBA provenance dispatch',len(records),'cases',flush=True)
finally:
    for book in list(app.Workbooks):book.Close(False)
    app.Quit()
