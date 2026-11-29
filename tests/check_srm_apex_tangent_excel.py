"""Check an associated apex boundary against its interior limiting derivative.

The stress map is nonsmooth at this boundary. Central differences across return
regions need not be one generalized Jacobian. Approach through the apex interior
instead; its constant stress and zero tangent provide an independent limit.
"""
from pathlib import Path
import argparse,hashlib,json,math,shutil
import win32com.client

ap=argparse.ArgumentParser();ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);ap.add_argument('--expect-bug',action='store_true');a=ap.parse_args()
source=a.book.resolve();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False)
digest=hashlib.sha256(source.read_bytes()).hexdigest();target=out/'apex_probe.xlsm';shutil.copyfile(source,target)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
records=[]
try:
    w=app.Workbooks.Open(str(target),UpdateLinks=0)
    module=w.VBProject.VBComponents.Add(1);module.Name='ApexTangentRegression'
    module.CodeModule.AddFromString('''Option Explicit
Public Function ApexPoint(ByVal phi As Double,ByVal ex As Double,ByVal ey As Double,ByVal gamma As Double) As Variant
 Dim x As P2_MaterialPointInput,y As P2_MaterialPointOutput,ok As Boolean,i As Long,j As Long,n As Long
 Dim result(0 To 15) As Variant
 x.young=14000#:x.Poisson=0.3:x.frictionAngle=phi:x.dilationAngle=phi:x.cohesion=0#
 x.tolerance=P2_DEFAULT_TOLERANCE:x.maxIterations=P2_DEFAULT_MAX_ITERATIONS:x.maxSubsteps=P2_DEFAULT_MAX_SUBSTEPS:x.EnableSubstepping=True:x.PreferredSubsteps=1
 x.StrainIncrement(0)=ex:x.StrainIncrement(1)=ey:x.StrainIncrement(2)=gamma
 ok=P2MaterialPointUpdate(x,y)
 result(0)=ok:result(1)=y.failureCode:result(2)=y.AlgorithmicTangentReady
 For i=0 To 3:result(3+i)=y.Stress(i):Next i
 n=7
 For i=0 To 2:For j=0 To 2:result(n)=y.tangent(i,j):n=n+1:Next j:Next i
 ApexPoint=result
End Function
''')
    ctl=app.VBE.CommandBars.FindControl(1,578)
    if ctl.Enabled:ctl.Execute()
    assert not app.VBE.CommandBars.FindControl(1,578).Enabled
    def call(phi,strain):return list(app.Run("'"+w.Name+"'!ApexPoint",phi,*strain))
    for phi in [12.4,25.,30.,35.]:
        sp=math.sin(phi*3.14159265358979/180)
        for multiplier in [1e-5,.01,1.,1000.]:
            for angle in [0.,.2,.7]:
                c,s=math.cos(angle),math.sin(angle);first=(1-sp)*multiplier;last=-(1+sp)*multiplier
                strain=[c*c*first+s*s*last,s*s*first+c*c*last,2*c*s*(first-last)]
                boundary=call(phi,strain)
                if a.expect_bug:
                    assert (boundary[0] and boundary[1]==4105) or (not boundary[0] and boundary[1]==4103),boundary
                else:
                    assert boundary[0] and boundary[1]==4105,boundary
                assert max(abs(v) for v in boundary[3:7])==0,boundary
                tangent=[boundary[7+i*3:10+i*3] for i in range(3)]
                norm=max(abs(v) for row in tangent for v in row);gap=max(abs(tangent[i][j]-tangent[j][i]) for i in range(3) for j in range(3))
                interior=[]
                for fraction in [1e-3,1e-4,1e-5]:
                    delta=fraction*sum(map(abs,strain));inside=strain.copy();inside[0]-=delta;inside[1]-=delta
                    result=call(phi,inside)
                    assert result[0] and result[2] and max(abs(v) for v in result[3:16])==0,result
                    interior.append(dict(fraction=fraction,result=result))
                records.append(dict(phi=phi,multiplier=multiplier,angle=angle,strain=strain,boundary=boundary,relative_asymmetry=gap/max(1,norm),interior_limits=interior))
                if not a.expect_bug:
                    assert boundary[2] and norm==0,'Boundary tangent differs from its apex-interior limit'
    old_bad=sum(d['relative_asymmetry']>1e-7 for d in records)
    failed=sum(not d['boundary'][0] for d in records)
    if a.expect_bug:assert old_bad+failed>0,'Old defect did not reproduce'
    report=dict(passed=True,expected_old_bug=a.expect_bug,boundary_points=len(records),interior_limit_points=len(records)*3,asymmetric_boundary_points=old_bad,failed_boundary_points=failed,source_sha256=digest,records=records)
    (out/'report.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8')
    print('APEX_TANGENT_PASS',len(records),'boundary points',len(records)*3,'interior limits; old asymmetric count',old_bad,flush=True)
finally:
    for w in list(app.Workbooks):w.Close(False)
    app.Quit()
assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
