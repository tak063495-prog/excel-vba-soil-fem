"""Optional nonlinear ground: independent ODE/compliance, tangent, history and restart."""
from pathlib import Path
import argparse,copy,csv,hashlib,json,math
import numpy as np
from deformation_ground_models import ground_column,column_oracle,point_oracle,modulus
from check_deformation_priorities_excel import solve,read_csv

PROBE='''
Public Function GroundPointProbe(ByVal sx As Double,ByVal sy As Double,ByVal t As Double,ByVal sz As Double,ByVal ex As Double,ByVal ey As Double,ByVal gxy As Double,ByVal peak As Double) As Variant
 Dim inp As P2_MaterialPointInput,out As P2_MaterialPointOutput,ok As Boolean
 inp.young=Material(0).young:inp.Poisson=Material(0).Poisson
 inp.cohesion=Material(0).cohesion:inp.frictionAngle=Material(0).fai:inp.dilationAngle=Material(0).psai
 inp.PreviousStress(0)=sx:inp.PreviousStress(1)=sy:inp.PreviousStress(2)=t:inp.PreviousStress(3)=sz
 inp.StrainIncrement(0)=ex:inp.StrainIncrement(1)=ey:inp.StrainIncrement(2)=gxy
 ok=FEMGroundPointUpdate(0,inp,out,peak)
 GroundPointProbe=Array(ok,out.Stress(0),out.Stress(1),out.Stress(2),out.Stress(3),peak, _
 out.tangent(0,0),out.tangent(0,1),out.tangent(0,2),out.tangent(1,0),out.tangent(1,1),out.tangent(1,2), _
 out.tangent(2,0),out.tangent(2,1),out.tangent(2,2),out.failureMessage,out.TangentCorrectionOnly,out.AlgorithmicTangentReady)
End Function
Public Function GroundReadProbe(ByVal folder As String,ByVal stageId As Long) As Variant
 Dim before As Long,ok As Boolean
 before=FreeFile:ok=FEMGroundRead(folder,stageId):GroundReadProbe=Array(ok,before,FreeFile)
End Function
Public Function GroundUncommittedTrial() As Boolean
 Dim inp As P2_MaterialPointInput,out As P2_MaterialPointOutput
 inp.young=Material(0).young:inp.Poisson=Material(0).Poisson
 inp.cohesion=Material(0).cohesion:inp.frictionAngle=Material(0).fai:inp.dilationAngle=Material(0).psai
 inp.PreviousStress(0)=Elem(0).mStmat(0,0):inp.PreviousStress(1)=Elem(0).mStmat(1,0)
 inp.PreviousStress(2)=Elem(0).mStmat(2,0):inp.PreviousStress(3)=Elem(0).mStmat(16,0)
 inp.StrainIncrement(1)=0.01
 GroundUncommittedTrial=FEMGroundEvaluate(0,0,0,inp,out)
End Function
Public Function GroundResultFlags() As Variant
 GroundResultFlags=Array(AnalysisOK,ResultRevision,P1ResultReady)
End Function
'''

def point_checks(app,w,run,folder,record):
    cm=w.VBProject.VBComponents('DeformationQA').CodeModule;cm.AddFromString(PROBE)
    assert run('P6NeedsFullNonsymmetric') and not run('FEMMatAvailable')
    def probe(stress,strain,peak):
        r=list(run('GroundPointProbe',*map(float,stress),*map(float,strain),float(peak)))
        assert r[0],r
        assert not r[16] and r[17],r
        return np.array(r[1:5]),float(r[5]),np.array(r[6:15]).reshape(3,3)
    comparisons=[]
    shear_regressions=[]
    for tiny_shear in [0.,6.9109424647102e-12]:
        stress=[.833333316532352,2.49999994959706,tiny_shear,.833333316532352]
        actual,qpeak,tangent=probe(stress,[0,0,0],0)
        expected_shear=modulus(stress,(100,.5,.8,3,.5,1,100),10000,100,30,True)/(2*1.25)
        relative=abs(tangent[2,2]-expected_shear)/expected_shear
        assert relative<1e-4,(tiny_shear,relative,tangent,expected_shear)
        assert np.array_equal(actual,stress)
        shear_regressions.append(dict(initial_shear_kPa=tiny_shear,analytic_shear_tangent_relative_error=relative))
    cases=[([100,130,5,90],[.001,.003,.0007],0.),
           ([100,130,5,90],[.004,.008,.002],55.),
           ([100,130,5,90],[-.0008,-.002,-.0003],55.)]
    for case_index,(stress,strain,peak) in enumerate(cases):
        actual,qpeak,tangent=probe(stress,strain,peak)
        expected,expected_peak=point_oracle(stress,strain,peak)
        error=float(np.max(abs(actual-expected)));assert error<1e-6,(error,actual,expected)
        assert abs(qpeak-expected_peak)<1e-6,(qpeak,expected_peak)
        relative=None
        if case_index!=1: # Compare smooth loading and unloading tangents separately.
            derivative=np.empty((3,3));h=1e-7
            for j in range(3):
                plus=np.array(strain,dtype=float);minus=plus.copy();plus[j]+=h;minus[j]-=h
                derivative[:,j]=(point_oracle(stress,plus,peak)[0][:3]-point_oracle(stress,minus,peak)[0][:3])/(2*h)
            relative=float(np.max(abs(tangent-derivative)/(1+abs(derivative))))
            assert relative<2e-4,(relative,tangent,derivative)
        subdivided=np.array(stress,dtype=float);subpeak=peak
        for _ in range(4):subdivided,subpeak,_=probe(subdivided,np.array(strain)/4,subpeak)
        split_error=float(np.max(abs(actual-subdivided)));assert split_error<1e-7,(split_error,actual,subdivided)
        comparisons.append(dict(stress_error_kPa=error,tangent_relative_error=relative,strain_partition_error_kPa=split_error))
    # These exercise a real peak increase, then restoration of the private trial
    # history, without changing the physical accepted stresses used by the fixture.
    saved=folder/'accepted_ground';saved.mkdir();assert run('FEMGroundWrite',str(saved),6)
    original=(saved/'ground_history.csv').read_bytes()
    assert run('GroundUncommittedTrial');run('FEMGroundCommit')
    advanced=folder/'advanced_ground';advanced.mkdir();assert run('FEMGroundWrite',str(advanced),6)
    assert (advanced/'ground_history.csv').read_bytes()!=original
    assert run('FEMGroundRead',str(saved),6)
    assert run('GroundUncommittedTrial');run('FEMGroundRestore');run('FEMGroundCommit')
    restored=folder/'restored_ground';restored.mkdir();assert run('FEMGroundWrite',str(restored),6)
    assert (restored/'ground_history.csv').read_bytes()==original
    lines=original.decode('ascii').splitlines()
    def changed(index,value):
        result=lines.copy();parts=result[2].split(',');parts[index]=value;result[2]=','.join(parts);return result
    corrupt={'missing':None,'truncated':lines[:-1],'duplicate':lines[:-1]+[lines[2]],
             'negative_peak':changed(2,'-1'),'nonfinite':changed(2,'1e999'),
             'currency':changed(2,'$999'),'hex':changed(2,'&H10'),'incomplete_exponent':changed(2,'1e+'),
             'below_current_q':changed(2,'0'),'wrong_stage':[lines[0].replace(',6,',',5,',1)]+lines[1:],
             'trailing':lines+[lines[-1]]}
    for name,data in corrupt.items():
        bad=folder/('bad_ground_'+name);bad.mkdir()
        if data is not None:(bad/'ground_history.csv').write_bytes(('\r\n'.join(data)+'\r\n').encode('ascii'))
        result=list(run('GroundReadProbe',str(bad),6));assert result[0] is False and result[1]==result[2],(name,result)
        check=folder/('after_ground_'+name);check.mkdir();assert run('FEMGroundWrite',str(check),6)
        assert (check/'ground_history.csv').read_bytes()==original
    signature=run('FEMGroundSignature');ws_ground=w.Worksheets('地盤剛性');old=ws_ground.Cells(4,5).Value2
    ws_ground.Cells(4,5).Value2=old+1
    assert run('FEMGroundSignature')!=signature
    changed=list(run('GroundReadProbe',str(saved),6));assert changed[0] is False and changed[1]==changed[2]
    ws_ground.Cells(4,5).Value2=old;assert run('FEMGroundSignature')==signature
    assert list(run('GroundResultFlags'))[0]
    old_note=ws_ground.Cells(4,9).Value2
    try:
        app.EnableEvents=True;ws_ground.Cells(4,9).Value2=str(old_note)+' QA edit'
    finally:app.EnableEvents=False
    flags=list(run('GroundResultFlags'));assert not flags[0] and flags[1]==0,flags
    ws_ground.Cells(4,9).Value2=old_note
    assert run('FEMGroundSignature')==signature # Notes are not physical parameters.
    checkpoint=folder/'case_out/stg04_REFERENCE_U'
    history_before=(folder/'case_out/stg06_APPLY/ground_history.csv').read_bytes()
    # The first line carries metadata; the remaining accepted history must be identical.
    assert (folder/'case_out/stg03_APPLY/ground_history.csv').read_bytes().split(b'\n',1)[1]==(checkpoint/'ground_history.csv').read_bytes().split(b'\n',1)[1]
    w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    run('FEMWriteTextSetting','EXPORT_LOAD',str(checkpoint));result=list(run('DeformationRun'));assert result[0] and result[1]=='PASS',result
    ws=w.Worksheets('結果節点');rows=ws.Range('A2:J'+str(ws.Cells(ws.Rows.Count,1).End(-4162).Row)).Value2
    latest=max(r[0] for r in rows);after=[list(r) for r in rows if r[0]==latest]
    resume_error=float(np.max(abs(np.array(after)-np.array(record['nodes']))));assert resume_error<1e-8,resume_error
    history_after=(folder/'case_out/stg06_APPLY/ground_history.csv').read_bytes()
    assert history_after.splitlines()[0]==history_before.splitlines()[0]
    before=np.loadtxt(history_before.decode('ascii').splitlines()[2:],delimiter=',',ndmin=2)
    after=np.loadtxt(history_after.decode('ascii').splitlines()[2:],delimiter=',',ndmin=2)
    assert np.array_equal(before[:,:2],after[:,:2])
    history_error=float(np.max(abs(before[:,2]-after[:,2])));assert history_error<1e-8,history_error
    return dict(independent_ode_and_tangent=comparisons,near_peak_pure_shear_regression=shear_regressions,history_rollback=True,corrupt_history_rejected=list(corrupt),changed_parameter_signature_rejected=True,sheet_edit_invalidates_results=True,restart_max_node_table_difference=resume_error,restart_q_peak_difference_kPa=history_error),w

def closed_point_check(app,w,run,folder,record):
    w.VBProject.VBComponents('DeformationQA').CodeModule.AddFromString(PROBE)
    assert run('P6NeedsFullNonsymmetric')
    values=list(run('GroundPointProbe',0.,0.,0.,0.,0.,.001,0.,0.))
    assert values[0] and not values[16] and values[17],values
    m=12000.;b=.8*(1-1/3)/(2*100);stress=m*.001/(1+b*m*.001);derivative=m/(1+b*m*.001)**2
    error=abs(values[2]-stress);relative=abs(values[10]-derivative)/derivative
    assert error<1e-8 and relative<1e-6,(values,error,relative)
    return dict(independent_closed_point_stress_error_kPa=error,independent_closed_tangent_relative_error=relative,full_nonsymmetric_operator=True)

def apex_check(app,w,run,folder,record):
    w.VBProject.VBComponents('DeformationQA').CodeModule.AddFromString(PROBE)
    values=list(run('GroundPointProbe',0.,0.,0.,0.,0.,0.,0.,0.))
    assert values[0] and values[16] and not values[17],values
    assert values[1:6]==[0,0,0,0,0],values
    assert 'P2_CORRECTION_ONLY' in (folder/'case_out/solver_events.csv').read_text(encoding='cp932')
    return dict(cohesionless_apex_correction_explicitly_flagged=True,stress_unchanged=True)

def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    out=a.out.resolve();out.mkdir(exist_ok=False);records=[]
    for name,triangles,native,const in [('pressure_q8',False,'OFF',False),('pressure_t6',True,'OFF',False),('pressure_native',True,'AUTO',False),('hyperbola_closed_form',False,'OFF',True),('minimum_modulus',False,'OFF',False),('unloading_exponent',False,'OFF',False),('cohesionless_column',False,'OFF',False),('loading_modulus_floor',False,'OFF',True)]:
        d=ground_column(triangles,native,const);d['name']=name
        if name=='minimum_modulus':d['ground']['materials'][0][7]=5000
        if name=='unloading_exponent':d['ground']['materials'][0][5]=0
        if name=='loading_modulus_floor':d['ground']['materials'][0][7]=9500
        if name=='cohesionless_column':
            d['materials'][0][2]=.3;d['materials'][0][5]=35;d['materials'][0][6]=0;d['oracle']['poisson']=.3
        callback={'pressure_q8':point_checks,'hyperbola_closed_form':closed_point_check,'cohesionless_column':apex_check}.get(name)
        r=solve(a.book.resolve(),out/name,d,callback)
        theory=column_oracle(d);log=out/name/'case_out';errors={}
        for stage,key in [('stg03_APPLY','loaded'),('stg05_UNLOAD','unloaded'),('stg06_APPLY','reloaded')]:
            rows=read_csv(log/stage/'node.csv');top=[float(v['uy']) for v in rows if abs(float(v['y'])-2)<1e-10]
            error=max(abs(v-theory[key]) for v in top);assert error<1e-8,(name,stage,error,top,theory)
            errors[stage]=error
            with (log/stage/'plastic_cumulative.csv').open(encoding='cp932') as f:plastic=list(csv.DictReader(f))
            assert all(abs(float(row[k]))<1e-14 for row in plastic for k in ['ex_pl_cumulative','ey_pl_cumulative','gxy_pl_cumulative','ez_pl_cumulative','mult_cumulative'])
        if name=='hyperbola_closed_form':
            young=10000;nu=.25;m=young*(1-nu)/((1+nu)*(1-2*nu));b=.8*(1-nu/(1-nu))/(2*100)
            exact=-2*20/(m*(1-b*20));assert abs(theory['loaded']-exact)<1e-12
            r['independent_closed_form']=exact
        if name=='loading_modulus_floor':
            b=.8*(1-1/3)/(2*100);crossing=(1-math.sqrt(.95))/b
            exact=-2*(crossing/(12000*(1-b*crossing))+(20-crossing)/(1.2*9500))
            assert abs(theory['loaded']-exact)<1e-12,(theory,exact)
            r['independent_piecewise_minimum_e_closed_form']=exact
        r['independent_stress_controlled_compliance']=theory;r['displacement_errors']=errors;records.append(r)
    d=ground_column();d['name']='k0_seed';d['materials'][0][4]=20
    d['stages']=[[1,'K0_INIT','',.5,1,'assumed dry initial confinement'],[2,'REFERENCE_U','',1,1,'datum']];d['loads']=[]
    r=solve(a.book.resolve(),out/d['name'],d);log=out/d['name']/'case_out/stg02_REFERENCE_U'
    g=np.loadtxt(log/'gauss.csv',delimiter=',',skiprows=1);history=np.loadtxt(log/'ground_history.csv',delimiter=',',skiprows=2)
    expected=[]
    for row in g:
        sx,sy,txy,sz=row[2:6];e=np.linalg.eigvalsh([[sx,txy,0],[txy,sy,0],[0,0,sz]]);expected.append(e[-1]-e[0])
    error=float(np.max(abs(history[:,2]-expected)));assert error<1e-10 and max(expected)>0,error
    assert max(abs(n[4])+abs(n[5]) for n in r['nodes'])==0
    r['initial_stress_seeds_q_peak_error_kPa']=error;records.append(r)
    d=ground_column();d['name']='explicit_off';d['ground']['model']='OFF';d['ground']['materials'][0][3]=1
    r=solve(a.book.resolve(),out/d['name'],d);m=10000*.75/(1.25*.5)
    for stage,expected in [('stg03_APPLY',-40/m),('stg05_UNLOAD',0),('stg06_APPLY',-40/m)]:
        log=out/d['name']/'case_out'/stage
        assert not (log/'ground_history.csv').exists()
        assert max(abs(float(v['uy'])-expected) for v in read_csv(log/'node.csv') if abs(float(v['y'])-2)<1e-10)<1e-9
    r['off_keeps_original_constant_e']=True;records.append(r)
    invalid=[]
    def wet(d):
        d['water'].update(mode='HYDROSTATIC',defaultProfile='W',profiles=[['W',0,-1,''],['W',1,-1,'']],materials=[[1,'EFFECTIVE',1e-8,'W','']])
    for name,mutate,expected in [
        ('mode0',lambda d:d['settings'].update(DEFORMATION_MODE=0),'乾燥'),
        ('psi',lambda d:d['materials'][0].__setitem__(7,5),'膨張角0'),
        ('rf',lambda d:d['ground']['materials'][0].__setitem__(3,1),'パラメータ範囲'),
        ('duplicate',lambda d:d['ground']['materials'].append(d['ground']['materials'][0].copy()),'重複'),
        ('birth',lambda d:d['stages'].append([7,'BIRTH',1,1,1,'unsupported']),'検証範囲'),
        ('unknown',lambda d:d['ground'].update(model='UNKNOWN'),'OFFまたは'),
        ('water',wet,'乾燥'),
    ]:
        d=ground_column();d['name']='reject_'+name;mutate(d);d['expected_error']=expected
        invalid.append(solve(a.book.resolve(),out/d['name'],d))
    result=dict(passed=True,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=records,rejections=invalid,scope='Assumed dry pre-failure Duncan-Chang type constant-nu incremental law. Independent stress-controlled compliance, closed-form hyperbola and four-stress ODE; not HS/HSsmall, MC plasticity, coupled water or field calibration.')
    (out/'report.json').write_bytes(json.dumps(result,ensure_ascii=False,indent=2).encode())
    print('PASS: nonlinear ground independent response/tangent/history/restart and input guards',flush=True)

if __name__=='__main__':main()
