"""Actual JOINT law: independent spring return, unloading, reversal and restart."""
from pathlib import Path
import argparse,copy,hashlib,json,math
import numpy as np
from check_deformation_priorities_excel import solve,read_csv

PROBE='''
Public Function JointHistoryPoint(ByVal slip As Double,ByVal gap As Double,ByVal accept As Boolean) As Variant
 Dim e As Long,a As Long,n As Long,tx As Double,ty As Double,l As Double
 For e=0 To NumberOfElement-1
 If Elem(e).IsJoint Then
  tx=Elem(e).x(1)-Elem(e).x(0):ty=Elem(e).y(1)-Elem(e).y(0):l=Sqr(tx*tx+ty*ty):tx=tx/l:ty=ty/l
  For a=0 To 2
   n=Elem(e).node(a):TDisp(2*n)=0:TDisp(2*n+1)=0
   n=Elem(e).node(a+3):TDisp(2*n)=slip*tx+gap*ty:TDisp(2*n+1)=slip*ty-gap*tx
  Next a
  P3JointEval e,False
  JointHistoryPoint=Array(Elem(e).Stmat(0,0),Elem(e).Stmat(1,0),Elem(e).Stmat(10,0),Elem(e).Stmat(12,0),Elem(e).JointContact(0))
  If accept Then P3CommitMaterialState
  Exit Function
 End If
 Next e
End Function
Public Sub JointHistoryClear()
 Dim e As Long,g As Long
 For e=0 To NumberOfElement-1
 If Elem(e).IsJoint Then
  For g=0 To 2:Elem(e).Stmat(12,g)=0:Elem(e).mStmat(12,g)=0:Next g
 End If
 Next e
End Sub
Public Function JointHistoryReadProbe(ByVal folder As String,ByVal stageId As Long) As Variant
 Dim before As Long,ok As Boolean
 before=FreeFile:ok=FEMJointHistoryRead(folder,stageId):JointHistoryReadProbe=Array(ok,before,FreeFile)
End Function
'''

def verify(app,w,run,folder,record):
    cm=w.VBProject.VBComponents('DeformationQA').CodeModule;cm.AddFromString(PROBE)
    active=bool(run('FEMReadSetting','JOINT_PLASTIC_HISTORY',0))
    # First check full global path, using saved physical traction/slip and a
    # separate scalar spring oracle. No solver state is changed for this check.
    rows=w.Worksheets('接合結果').Range('A2:Z'+str(w.Worksheets('接合結果').Cells(1048576,1).End(-4162).Row)).Value2
    history={};max_stress_error=0.;max_slip_error=0.
    for r in rows:
        if not isinstance(r[0],(float,int)):continue
        gp=int(r[3]);previous=history.get(gp,0.);total=r[9]
        cap=10.;trial=1e6*(total-previous if active else total)
        expected=max(-cap,min(cap,trial));plastic=total-expected/1e6 if active and abs(trial)>cap else previous
        max_stress_error=max(max_stress_error,abs(expected-r[7]))
        if active:max_slip_error=max(max_slip_error,abs(plastic-r[25]));history[gp]=plastic
    assert max_stress_error<1e-7,(max_stress_error,rows)
    assert max_slip_error<1e-12,max_slip_error
    by_stage={int(r[0]):r for r in rows if isinstance(r[0],(int,float)) and int(r[3])==1}
    assert abs(by_stage[4][9])<abs(by_stage[2][9])*.5,(by_stage[2],by_stage[4])
    assert abs(by_stage[5][9]-by_stage[2][9])<1e-7
    assert record['state'][5]<1e-8
    if not active:return dict(global_spring_stress_error_kPa=max_stress_error,legacy_total_slip=True)
    # Fresh workbook reopens from the state after positive sliding, then unloads
    # and reverses. A missing signed plastic-slip history changes the solution.
    before=np.array(record['nodes'],dtype=float)
    checkpoint=folder/'case_out/stg03_REFERENCE_U'
    accepted=(folder/'case_out/stg06_UNLOAD/joint_history.csv').read_bytes()
    w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    run('FEMWriteTextSetting','EXPORT_LOAD',str(checkpoint));result=list(run('DeformationRun'));assert result[0],result
    ws=w.Worksheets('結果節点');after=ws.Range('A2:J'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
    last=max(r[0] for r in after);after=np.array([r for r in after if r[0]==last],dtype=float)
    restart_error=float(np.max(abs(before-after)));assert restart_error<1e-8,restart_error
    current=(folder/'case_out/stg06_UNLOAD/joint_history.csv').read_bytes()
    aa=np.loadtxt(accepted.decode().splitlines()[2:],delimiter=',',ndmin=2);bb=np.loadtxt(current.decode().splitlines()[2:],delimiter=',',ndmin=2)
    restart_slip=float(np.max(abs(aa-bb)));assert restart_slip<1e-10,restart_slip
    # Standalone actual P3JointEval, with nonzero normal-friction coupling.
    # Keep the persisted complete result above; this probe uses disposable state.
    run('JointHistoryClear');w.Worksheets('材料データ').Cells(4,6).Value2=30
    # Set in-memory constants, independent of subsequent input parsing.
    cm=w.VBProject.VBComponents('DeformationQA').CodeModule
    cm.AddFromString('Public Sub JointProbeFriction()\n Material(2).fai=30\nEnd Sub')
    run('JointProbeFriction');previous=0.;checks=[]
    path=[(0.,-1e-6),(1e-4,-1e-6),(9.5e-5,-1e-6),(0.,-1e-6),(-1e-4,-1e-6),(-9.5e-5,-1e-6),(-9.5e-5,1e-5),(-9.5e-5,-1e-6)]
    for slip,gap in path:
        cap=10+100*math.tan(math.pi/6);trial=1e6*(slip-previous)
        if gap>0:stress=0.;plastic=previous;normal=0.
        else:
            stress=max(-cap,min(cap,trial));normal=100.
            plastic=slip-stress/1e6 if abs(trial)>cap else previous
        actual=list(run('JointHistoryPoint',slip,gap,True))
        assert abs(actual[0]-normal)<1e-8 and abs(actual[1]-stress)<1e-8 and abs(actual[3]-plastic)<1e-13,(actual,stress,plastic)
        previous=plastic;checks.append(actual)
    saved=folder/'probe_saved';saved.mkdir();assert run('FEMJointHistoryWrite',str(saved),6)
    payload=(saved/'joint_history.csv').read_bytes();lines=payload.decode().splitlines()
    run('JointHistoryPoint',.001,-1e-6,False);run('P3FixedStressRollback')
    rolled=folder/'probe_rollback';rolled.mkdir();assert run('FEMJointHistoryWrite',str(rolled),6)
    assert (rolled/'joint_history.csv').read_bytes()==payload
    bads={'missing':None,'truncated':lines[:-1],'duplicate':lines+[lines[-1]],'wrong_stage':[lines[0].replace(',6,',',5,')]+lines[1:],'bad_index':lines[:2]+['999,0,0']+lines[3:],'nonfinite':lines[:2]+[','.join(lines[2].split(',')[:2])+',1e999']+lines[3:]}
    for token in ['$1','&H10','1e+']:
        bads['invalid_number_'+str(len(bads))]=lines[:2]+[','.join(lines[2].split(',')[:2])+','+token]+lines[3:]
    for name,data in bads.items():
        bad=folder/('bad_'+name);bad.mkdir()
        if data:(bad/'joint_history.csv').write_bytes(('\r\n'.join(data)+'\r\n').encode())
        status=list(run('JointHistoryReadProbe',str(bad),6));assert not status[0] and status[1]==status[2],(name,status)
        out=folder/('after_'+name);out.mkdir();assert run('FEMJointHistoryWrite',str(out),6)
        assert (out/'joint_history.csv').read_bytes()==payload
    assert run('FEMJointHistoryRead',str(saved),6)
    # Reopen the accepted global result, so disposable material probes are not delivered.
    w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    return dict(global_spring_stress_error_kPa=max_stress_error,global_plastic_slip_error_m=max_slip_error,restart_node_table_error=restart_error,restart_slip_error_m=restart_slip,point_cycle=checks,rollback=True,corrupt_rejected=list(bads)),w

def fixture(wet=False,native='OFF',active=1):
    d=json.loads((Path(__file__).parent/'fixtures/joint_water_slip.json').read_text(encoding='utf-8-sig'))
    d['name']=f'joint_history_{"wet" if wet else "dry"}_{native}_{active}'
    d['materials'][2][5]=0;d['materials'][2][6]=10
    d['settings'].update(DEFORMATION_MODE=1,JOINT_PLASTIC_HISTORY=active,FLOW_POLICY='INCONSISTENT',NATIVE_DLL=native,NATIVE_STATE_COPY=1)
    if not wet:d['water']['mode']='NONE'
    # Column A is a MATERIAL selector, not an arbitrary load-set identifier.
    # Static cycles activate/deactivate material2's imposed displacement.
    d['stages']=[[1,'GRAVITY','',1,1,'self weight'],[2,'LOAD',2,1,1,'positive slip'],[3,'REFERENCE_U','',1,1,'after slip'],[4,'UNLOAD',2,1,1,'release imposed displacement'],[5,'LOAD',2,1,1,'reload'],[6,'UNLOAD',2,1,1,'release again']]
    d['loads']=[[2,'BOX','X','DISP',.0001,0,1,2,2,'assumed controlled displacement']]
    return d

def coupled_fixture():
    d=json.loads((Path(__file__).parent/'fixtures/fixed_stress/joint_transient.json').read_bytes())
    d['name']='joint_history_fixed_stress';d['settings'].update(DEFORMATION_MODE=1,JOINT_PLASTIC_HISTORY=1,FLOW_POLICY='INCONSISTENT',NATIVE_DLL='OFF')
    d['stages']=[[1,'GRAVITY','',1,1,'initial'],[2,'LOAD',2,1,1,'plastic slip'],[3,'REFERENCE_U','',1,1,'after slip'],[4,'LOAD',2,1,1,'unload to zero prescribed X'],[5,'LOAD',2,1,1,'reverse prescribed X'],[6,'LOAD',2,1,1,'elastic reloading'],[7,'WATER','W2',1,1,'coupled water'],[8,'WAIT','',1,1,'hold']]
    d['loads']=[[2,'BOX','X','DISP',.0001,0,1,2,2,'assumed sliding before transient water']]
    for row in d['water']['stagePlans']:row[0]+=5
    for row in d['water']['timeOptions']:row[0]+=5
    for stage,value,loadset in [(4,0.,'U'),(5,-.0001,'R'),(6,-.000095,'E')]:
        d['loads'].append([2,'BOX','X','DISP',value,0,1,2,2,'cyclic prescribed target',loadset])
        d['water']['stagePlans'].append([stage,'FIXED_STRESS','',0,0,'',200,1e-8,'instantaneous cycle'])
        d['water']['timeOptions'].append([stage,'S','HOLD','INSTANT',0,0,0,'',loadset,''])
    return d

def coupled_verify(app,w,run,folder,record):
    before=np.loadtxt((folder/'case_out/stg02_APPLY/joint_history.csv').read_text().splitlines()[2:],delimiter=',')
    reverse=np.loadtxt((folder/'case_out/stg05_APPLY/joint_history.csv').read_text().splitlines()[2:],delimiter=',')
    assert np.all(before[:,2]*reverse[:,2]<0),(before,reverse)
    final=(folder/'case_out/stg08_WAIT/joint_history.csv').read_bytes()
    assert max(abs(float(r.split(',')[2])) for r in final.decode().splitlines()[2:])>1e-5
    w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    run('FEMWriteTextSetting','EXPORT_LOAD',str(folder/'case_out/stg03_REFERENCE_U'))
    state=list(run('DeformationRun'));assert state[0],state
    ws=w.Worksheets('結果節点');rows=ws.Range('A2:J'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
    stage=max(r[0] for r in rows);actual=np.array([r for r in rows if r[0]==stage],dtype=float)
    error=float(np.max(abs(actual-np.array(record['nodes'],dtype=float))));assert error<1e-8,error
    resumed=(folder/'case_out/stg08_WAIT/joint_history.csv').read_bytes()
    a=np.loadtxt(final.decode().splitlines()[2:],delimiter=',');b=np.loadtxt(resumed.decode().splitlines()[2:],delimiter=',')
    slip=float(np.max(abs(a-b)));assert slip<1e-10,slip
    frames=sorted((folder/'case_out').glob('time_*/C*'));assert frames
    frame=frames[len(frames)//2];assert (frame/'joint_history.csv').exists()
    loaded=list(run('DeformationLoadFrame',str(frame)));assert loaded[0],loaded
    out=folder/'frame_history';out.mkdir()
    metadata=(frame/'joint_history.csv').read_text().splitlines()[0].split(',');assert run('FEMJointHistoryWrite',str(out),int(metadata[1]))
    a=np.loadtxt((frame/'joint_history.csv').read_text().splitlines()[2:],delimiter=',');b=np.loadtxt((out/'joint_history.csv').read_text().splitlines()[2:],delimiter=',')
    assert np.max(abs(a-b))<1e-10
    w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    return dict(coupled_restart_node_error=error,coupled_restart_plastic_slip_error=slip,time_frame_history=True,global_reverse_plastic_slip=True),w

def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--only',nargs='*');a=p.parse_args()
    out=a.out.resolve();out.mkdir(exist_ok=False);records=[]
    for wet,native,active in [(False,'OFF',1),(True,'OFF',1),(False,'AUTO',1),(False,'OFF',0)]:
        d=fixture(wet,native,active)
        if not a.only or d['name'] in a.only:records.append(solve(a.book.resolve(),out/d['name'],d,verify))
    d=coupled_fixture()
    if not a.only or d['name'] in a.only:records.append(solve(a.book.resolve(),out/d['name'],d,coupled_verify))
    for label,setting,mode in [('invalid',2,1),('mode0',1,0)]:
        if a.only and label not in a.only:continue
        d=fixture();d['name']=label;d['settings'].update(JOINT_PLASTIC_HISTORY=setting,DEFORMATION_MODE=mode)
        if mode==0:d['stages']=[r for r in d['stages'] if r[1]!='REFERENCE_U']
        d['expected_error']='JOINT_PLASTIC_HISTORY';records.append(solve(a.book.resolve(),out/label,d))
    report=dict(passed=True,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=records)
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print('PASS: JOINT plastic history, unloading, reversal, rollback and resume',flush=True)

if __name__=='__main__':main()
