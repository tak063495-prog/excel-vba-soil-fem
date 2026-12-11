"""Verify stress-amplitude homogeneity of actual c=0, psi=0 VBA returns."""
from pathlib import Path
import argparse,hashlib,json,re,shutil
import numpy as np

def unscaled_material_code(code):
    """Test-only former update; production has no switch to disable scaling."""
    if 'Private Function P2MaterialPointUpdateUnscaled(' not in code:return code
    code,count=re.subn(r'Public Function P2MaterialPointUpdate\b.*?End Function','',code,flags=re.S)
    assert count==1
    code=re.sub(r'\bP2MaterialPointUpdateUnscaled\b','P2MaterialPointUpdate',code)
    return code.replace('Private Function P2MaterialPointUpdate(','Public Function P2MaterialPointUpdate(',1)

DRIVER = '''

Public Function CSProbe(ByVal s As Double,ByVal k As Long) As Variant
 Dim x As P2_MaterialPointInput,y As P2_MaterialPointOutput,ok As Boolean,i As Long
 x.young=10000#:x.Poisson=0.3:x.frictionAngle=30#:x.cohesion=0#:x.dilationAngle=0#
 x.CohesionlessTensionApex=True:x.tolerance=P2_DEFAULT_TOLERANCE:x.maxIterations=50:x.maxSubsteps=1:x.EnableSubstepping=False
 If k=1 Then
  x.PreviousStress(0)=10#:x.PreviousStress(1)=15#:x.PreviousStress(2)=2#:x.PreviousStress(3)=8#
  x.StrainIncrement(0)=0.0002:x.StrainIncrement(1)=0.001:x.StrainIncrement(2)=0.004
 ElseIf k=2 Then
  x.StrainIncrement(0)=-0.001:x.StrainIncrement(1)=-0.001:x.StrainIncrement(2)=0.001
 ElseIf k=3 Then
  x.PreviousStress(0)=20#:x.PreviousStress(1)=20#:x.PreviousStress(3)=20#
  x.StrainIncrement(0)=0.00001:x.StrainIncrement(1)=0.00002:x.StrainIncrement(2)=0.00001
 Else
  x.frictionAngle=28#:x.PreviousStress(0)=0.35:x.PreviousStress(1)=0.4:x.PreviousStress(2)=0.175:x.PreviousStress(3)=0.225
  x.StrainIncrement(0)=0.00014:x.StrainIncrement(1)=-0.0001789999997746066:x.StrainIncrement(2)=-0.0002
 End If
 For i=0 To 3:x.PreviousStress(i)=s*x.PreviousStress(i):Next i
 For i=0 To 2:x.StrainIncrement(i)=s*x.StrainIncrement(i):Next i
 ok=P2MaterialPointUpdate(x,y)
 CSProbe=Array(ok,y.converged,y.UsedSubsteps,y.Stress(0)/s,y.Stress(1)/s,y.Stress(2)/s,y.Stress(3)/s,y.PlasticStrain(0)/s,y.PlasticStrain(1)/s,y.PlasticStrain(2)/s,y.PlasticStrain(3)/s,y.PlasticMultiplier/s,y.tangent(0,0),y.tangent(0,1),y.tangent(0,2),y.tangent(1,0),y.tangent(1,1),y.tangent(1,2),y.tangent(2,0),y.tangent(2,1),y.tangent(2,2))
End Function
'''

def main():
    import psutil,win32com.client,win32process
    ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);a=ap.parse_args()
    out=a.out.resolve();out.mkdir(parents=True,exist_ok=False);src=a.book.resolve();target=out/'cohesionless_scaling.xlsm';shutil.copy2(src,target);sha=hashlib.sha256(src.read_bytes()).hexdigest()
    before={q.pid for q in psutil.process_iter(['name']) if (q.info['name'] or '').lower()=='excel.exe'}
    win32com.client.gencache.GetClassForCLSID=lambda _:None;app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before
    (out/'excel_owner.json').write_text(json.dumps(dict(pid=pid,start=psutil.Process(pid).create_time(),preexisting_pids=list(before))))
    app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None;records={}
    try:
        w=app.Workbooks.Open(str(target),UpdateLinks=0);cm=w.VBProject.VBComponents('FEMEngine').CodeModule;code=(Path(__file__).resolve().parents[1]/'src/vba/FEMEngine.bas').read_text(encoding='utf-8-sig')
        E=10000.;nu=.3;mu=E/(2*(1+nu));la=E*nu/((1+nu)*(1-2*nu));C=np.array([[la+2*mu,la,0,la],[la,la+2*mu,0,la],[0,0,mu,0],[la,la,0,la+2*mu]])
        prior=[np.array(v) for v in [[10,15,2,8],[0,0,0,0],[20,20,0,20],[.35,.4,.175,.225]]]
        strains=[np.array(v) for v in [[.0002,.001,.004,0],[-.001,-.001,.001,0],[.00001,.00002,.00001,0],[.00014,-.0001789999997746066,-.0002,0]]]
        for label,text in [('legacy',unscaled_material_code(code)),('normalized',code)]:
            cm.DeleteLines(1,cm.CountOfLines);cm.AddFromString(text);cm.AddFromString(DRIVER);control=app.VBE.CommandBars.FindControl(1,578)
            if control.Enabled:control.Execute()
            assert not app.VBE.CommandBars.FindControl(1,578).Enabled
            rows=[]
            for case in range(1,5):
                base=np.array(app.Run("'"+w.Name+"'!CSProbe",1.,case),float);assert base[0]
                for scale in [1e-12,1e-10,1e-8,1e-4,1.,1e4]:
                    r=np.array(app.Run("'"+w.Name+"'!CSProbe",scale,case),float);err=float(np.max(abs(r[3:12]-base[3:12])));te=float(np.linalg.norm(r[12:]-base[12:])/max(1.,np.linalg.norm(base[12:])))
                    row=dict(case=case,scale=scale,accepted=bool(r[0]),normalized_state_max_error=err,tangent_relative_error=te);rows.append(row)
                    if label=='normalized':
                        assert r[0] and r[1] and err<1e-8 and te<1e-5,row
                        stress=r[3:7];ep=r[7:11];np.testing.assert_allclose(stress,prior[case-1]+C@(strains[case-1]-ep),rtol=0,atol=1e-10)
                        eig=np.linalg.eigvalsh([[stress[0],stress[2],0],[stress[2],stress[1],0],[0,0,stress[3]]]);sp=np.sin(np.deg2rad(28. if case==4 else 30.))
                        assert (1-sp)*eig[-1]-(1+sp)*eig[0]<1e-10 and eig[0]>-1e-10 and r[11]>=0
                        volume=ep[[0,1,3]].sum()
                        assert volume<=1e-12 if case==2 else abs(volume)<1e-12
            records[label]=rows
        assert any(v['normalized_state_max_error']>.01 for v in records['legacy'])
        assert app.Run("'"+w.Name+"'!P2RunMaterialPointSelfTest")
        assert app.Run("'"+w.Name+"'!P2RunEdgeReturnSelfTest")
    finally:
        if w is not None:w.Close(False)
        app.Quit();assert hashlib.sha256(src.read_bytes()).hexdigest()==sha
    (out/'verification.json').write_text(json.dumps(dict(passed=True,records=records,independent_stress_reconstruction=True,three_dimensional_yield=True,plastic_volume_checked=True,existing_self_tests=True),indent=2))
    print('PASS: c=0 psi=0 stress-amplitude homogeneity and independent material checks')

if __name__=='__main__':main()
