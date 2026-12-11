"""Independently audit opt-in composite apex flow in the compiled VBA workbook."""
import argparse
import hashlib
import itertools
import json
from pathlib import Path
import shutil
import numpy as np
from scipy.optimize import nnls

DRIVER='''Option Explicit
Public Function TAProbe(ByVal young As Double, ByVal nu As Double, ByVal phi As Double, ByVal cohesion As Double, ByVal psi As Double, ByVal enabled As Boolean, ByVal ex As Double, ByVal ey As Double, ByVal gxy As Double, ByVal sx As Double, ByVal sy As Double, ByVal txy As Double, ByVal sz As Double) As Variant
 Dim x As P2_MaterialPointInput, y As P2_MaterialPointOutput, ok As Boolean
 x.young = young: x.Poisson = nu: x.frictionAngle = phi: x.cohesion = cohesion: x.dilationAngle = psi
 x.CohesionlessTensionApex = enabled: x.tolerance = 0.0000000001: x.maxIterations = 50: x.maxSubsteps = 1
 x.StrainIncrement(0) = ex: x.StrainIncrement(1) = ey: x.StrainIncrement(2) = gxy
 x.PreviousStress(0) = sx: x.PreviousStress(1) = sy: x.PreviousStress(2) = txy: x.PreviousStress(3) = sz
 ok = P2MaterialPointUpdate(x, y)
 TAProbe = Array(ok, y.failureCode, y.AlgorithmicTangentReady, y.Stress(0), y.Stress(1), y.Stress(2), y.Stress(3), y.PlasticStrain(0), y.PlasticStrain(1), y.PlasticStrain(2), y.PlasticStrain(3), y.tangent(0, 0), y.tangent(0, 1), y.tangent(0, 2), y.tangent(1, 0), y.tangent(1, 1), y.tangent(1, 2), y.tangent(2, 0), y.tangent(2, 1), y.tangent(2, 2), y.YieldFunction, y.PlasticMultiplier)
End Function
'''


def main():
    import win32com.client
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True)
    a=p.parse_args();a.out.mkdir(parents=True,exist_ok=False)
    before=hashlib.sha256(a.book.read_bytes()).hexdigest();target=a.out/'material_test.xlsm';shutil.copy2(a.book,target)
    win32com.client.gencache.GetClassForCLSID=lambda _:None
    app=win32com.client.DispatchEx('Excel.Application');app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
    checks=[]
    try:
        w=app.Workbooks.Open(str(target.resolve()),UpdateLinks=0)
        c=w.VBProject.VBComponents.Add(1);c.Name='TensionApexTest';c.CodeModule.AddFromString(DRIVER)
        control=app.VBE.CommandBars.FindControl(1,578)
        if control.Enabled:control.Execute()
        assert not app.VBE.CommandBars.FindControl(1,578).Enabled
        def probe(strain,*,enabled=True,young=10000,nu=.3,phi=35,cohesion=0,psi=0,previous=(0,0,0,0)):
            return list(app.Run("'"+w.Name+"'!TAProbe",young,nu,phi,cohesion,psi,enabled,*map(float,strain),*map(float,previous)))
        strain=np.array([-4.20965192296725e-5,4.20887083429684e-5,7.81625953595283e-6])
        assert not probe(strain,enabled=False)[0]
        assert not probe([-.1,0,0],cohesion=1)[0]
        checks.append('legacy psi0 rejection retained; cohesive tensile extrapolation rejected')
        for young,nu in [(5000,.3),(10000,.2),(10000,.3),(10000,.4),(20000,.3)]:
            value=probe(strain,young=young,nu=nu)
            assert value[0] and value[2];np.testing.assert_allclose(value[3:7],0,atol=1e-12)
            ep=np.array([[value[7],value[9]/2,0],[value[9]/2,value[8],0],[0,0,value[10]]])
            principal=np.linalg.eigvalsh(ep)
            # Independent nonnegative cone decomposition, including tension
            # normals, and full 3D elastic reconstruction of all four stresses.
            rays=np.array([*set(itertools.permutations((1.,0.,-1.))),*(-np.eye(3))]).T
            _,residual=nnls(rays,principal);assert residual<1e-12
            mu=young/(2*(1+nu));lam=young*nu/((1+nu)*(1-2*nu))
            elastic=np.array([[strain[0],strain[2]/2,0],[strain[2]/2,strain[1],0],[0,0,0]])-ep
            np.testing.assert_allclose(2*mu*elastic+lam*np.trace(elastic)*np.eye(3),0,atol=1e-11)
            assert np.trace(ep)<0
            tangent=np.array(value[11:20]).reshape(3,3)
            for col in range(3):
                step=np.eye(3)[col]*1e-10
                plus=probe(strain+step,young=young,nu=nu);minus=probe(strain-step,young=young,nu=nu)
                assert plus[0] and minus[0]
                np.testing.assert_allclose((np.array(plus[3:6])-minus[3:6])/2e-10,tangent[:,col],atol=1e-6)
            checks.append(dict(E_kPa=young,nu=nu,composite_cone_residual=residual,tangent_checked=True))
        for strain2,previous,psi in [([.001,.0002,.0001],[100,100,0,100],0),([-.01,.01,.01],[0,0,0,0],0),([-.01,-.01,0],[0,0,0,0],5)]:
            off=probe(strain2,enabled=False,previous=previous,psi=psi);on=probe(strain2,previous=previous,psi=psi)
            assert off[0]==on[0]
            # At exactly zero mean the newly added tensile branch changes
            # the neighboring directional derivative. Stress/strain remains
            # unchanged; compare tangents only away from that branch boundary.
            np.testing.assert_allclose(on[3:11],off[3:11],atol=1e-10)
            if previous[0]!=0 or psi!=0:np.testing.assert_allclose(on[11:22],off[11:22],atol=1e-10)
        checks.append('regular compression, traceless shear and nonzero-dilation returns unchanged')
        boundary=np.array([-.01,.01,.01])
        value=probe(boundary)
        assert value[0] and value[2],value
        np.testing.assert_allclose(value[3:7],0,atol=1e-12)
        np.testing.assert_array_equal(np.array(value[11:20]),0)
        # The zero tangent is a limiting Jacobian of the full-dimensional
        # tensile region, not the central directional derivative at its kink.
        for h in [1e-6,1e-8,1e-10]:
            interior=probe(boundary-np.array([h,h,0]))
            assert interior[0] and interior[2],interior
            np.testing.assert_allclose(interior[3:7],0,atol=1e-12)
            np.testing.assert_array_equal(np.array(interior[11:20]),0)
        checks.append('zero-dilation composite apex boundary uses a consistent limiting tangent from its tensile interior')
        assert app.Run("'"+w.Name+"'!P2RunMaterialPointSelfTest")
        assert app.Run("'"+w.Name+"'!P2RunEdgeReturnSelfTest")
        checks.append('existing material-point and edge-return self-tests passed')
        w.Close(False)
    finally:
        for w in list(app.Workbooks):w.Close(False)
        app.Quit()
    assert hashlib.sha256(a.book.read_bytes()).hexdigest()==before
    (a.out/'result.json').write_text(json.dumps(dict(passed=True,book_sha256=before,checks=checks),indent=2)+'\n',encoding='utf8')
    print('PASS: compiled VBA, legacy rejection, independent flow cone, stress reconstruction and exact tangent')


if __name__=='__main__':main()
