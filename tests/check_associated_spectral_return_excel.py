"""Actual rejected native inputs, checked by independent convex-cone KKT.

An associated perfect-plastic return is an elastic-metric projection. Its
feasibility, polar normal and complementarity suffice for optimality. Checking
the cone's six extreme rays avoids duplicating the implementation's active sets.
"""
from pathlib import Path
import argparse,hashlib,json,math,shutil
import numpy as np
import win32com.client

ap=argparse.ArgumentParser();ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);a=ap.parse_args()
source=a.book.resolve();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False)
digest=hashlib.sha256(source.read_bytes()).hexdigest();target=out/'spectral_probe.xlsm';shutil.copyfile(source,target)
cases=json.loads((Path(__file__).resolve().parent/'fixtures/associated_near_apex_rejects.json').read_text(encoding='utf8'))
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
 w=app.Workbooks.Open(str(target),UpdateLinks=0)
 w.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString('''
Public Function QASpectralPoint(ByVal v As Variant) As Variant
 Dim x As P2_MaterialPointInput,y As P2_MaterialPointOutput,i As Long,j As Long,k As Long,z(0 To 16) As Variant
 x.young=v(0):x.Poisson=v(1):x.frictionAngle=v(2):x.cohesion=v(3):x.dilationAngle=v(4):x.PreferredSubsteps=v(5)
 For i=0 To 3:x.PreviousStress(i)=v(6+i):Next i
 For i=0 To 2:x.StrainIncrement(i)=v(10+i):Next i
 x.tolerance=P2_DEFAULT_TOLERANCE:x.maxIterations=P2_DEFAULT_MAX_ITERATIONS:x.maxSubsteps=P2_DEFAULT_MAX_SUBSTEPS:x.EnableSubstepping=True
 z(0)=P2MaterialPointUpdate(x,y):z(1)=y.AlgorithmicTangentReady:z(2)=y.TangentCorrectionOnly:z(3)=y.YieldFunction
 For i=0 To 3:z(4+i)=y.Stress(i):Next i
 k=8:For i=0 To 2:For j=0 To 2:z(k)=y.tangent(i,j):k=k+1:Next j:Next i
 QASpectralPoint=z
End Function
''')
 ctl=app.VBE.CommandBars.FindControl(1,578)
 if ctl.Enabled:ctl.Execute()
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled
 checks=[]
 for case in cases:
  x=case['input'];z=list(app.Run("'"+w.Name+"'!QASpectralPoint",tuple(x)))
  assert z[0] and z[1] and not z[2],(case['id'],z)
  e,nu,phi,c,psi=x[:5];assert c==0 and phi==psi
  g=e/(2*(1+nu));lame=e*nu/((1+nu)*(1-2*nu));elastic=np.full((3,3),lame);np.fill_diagonal(elastic,lame+2*g)
  ex,ey,gamma=x[10:13];prev=x[6:10]
  trial=np.array([[prev[0]+elastic[0,0]*ex+lame*ey,prev[2]+g*gamma,0],[prev[2]+g*gamma,prev[1]+lame*ex+elastic[1,1]*ey,0],[0,0,prev[3]+lame*(ex+ey)]])
  returned=np.array([[z[4],z[6],0],[z[6],z[5],0],[0,0,z[7]]])
  eigen,basis=np.linalg.eigh(trial);rot=basis.T@returned@basis;sigma=np.diag(rot);gradient=np.linalg.solve(elastic,sigma-eigen)
  sp=math.sin(phi*3.14159265358979/180);final=np.linalg.eigvalsh(returned)
  yield_value=max(final)-min(final)-sp*(max(final)+min(final))
  stress_tol=1e-10*10*(abs(min(eigen))+abs(max(eigen))+1)
  gradient_norm=max(1,float(np.linalg.norm(gradient)));polar=[]
  for i in range(3):
   for base,special in [(1-sp,1+sp),(1+sp,1-sp)]:
    ray=np.full(3,base);ray[i]=special;polar.append(float(gradient@ray)/(gradient_norm*float(np.linalg.norm(ray))))
  complement=abs(float(gradient@sigma))/gradient_norm
  coaxial=float(np.max(np.abs(rot-np.diag(sigma))))
  tangent=np.array(z[8:17]).reshape(3,3);asymmetry=float(np.max(np.abs(tangent-tangent.T)))/max(1,float(np.max(np.abs(tangent))))
  assert yield_value<=stress_tol and min(polar)>=-1e-10 and complement<=stress_tol and coaxial<=stress_tol,case['id']
  assert asymmetry<=1e-7,case['id']
  checks.append(dict(id=case['id'],stress=z[4:8],yield_function=yield_value,original_stress_tolerance=stress_tol,polar_min=min(polar),complementarity_stress_error=complement,coaxial_stress_error=coaxial,tangent_relative_asymmetry=asymmetry))
 (out/'report.json').write_text(json.dumps(dict(passed=True,cases=len(checks),source_sha256=digest,oracle='Convex cone KKT using all six extreme rays; strict material API without elastic correction opt-in.',checks=checks),indent=2),encoding='utf8')
 print('SPECTRAL_RETURN_KKT_PASS',len(checks),'actual rejected inputs; strict stress return and analytical tangent',flush=True)
finally:
 for w in list(app.Workbooks):w.Close(False)
 app.Quit()
assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
