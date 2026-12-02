"""Clearly assumed dry Duncan-Chang columns and an independent stress-controlled oracle."""
import math
from scipy.integrate import quad,solve_ivp
import numpy as np
from deformation_models import column

def ground_column(triangles=False,native='OFF',constant_pressure_factor=False):
    d=column(nx=1,ny=2,height=2,width=1,triangles=triangles,young=10000,poisson=.25,cohesion=100)
    d['materials'][0][4]=0
    if constant_pressure_factor:d['materials'][0][5]=0
    d['settings']['NATIVE_DLL']=native
    for r in d['loads']:r[4]*=2
    d['stages'] += [[4,'REFERENCE_U','',1,1,'after assumed nonlinear loading'],[5,'UNLOAD',1,1,1,'unload q20'],[6,'LOAD',1,1,1,'reload q20']]
    n=0. if constant_pressure_factor else .5
    d['ground']=dict(model='DUNCAN_CHANG',materials=[[1,100,n,.8,3,n,1,100,'Assumed parameters; no test calibration']])
    d['oracle'].update(q=20,gamma=0)
    d['assumptions']='Hypothetical dry pre-failure incremental model, constant nu; no MC plastic return, dilatancy, SRM or measured-data calibration.'
    return d

def modulus(stress,profile,young,cohesion,phi,loading):
    sx,sy,txy,sz=stress
    eigen=np.linalg.eigvalsh([[sx,txy,0],[txy,sy,0],[0,0,sz]])
    pref,n,rf,ur,m,pmin,emin=profile
    pressure=max(float(eigen[0]),pmin)
    if loading:
        sine=math.sin(math.radians(phi));cosine=math.cos(math.radians(phi))
        ratio=rf*(1-sine)*(eigen[-1]-eigen[0])/(2*cohesion*cosine+2*pressure*sine)
        value=young*(pressure/pref)**n*(1-ratio)**2
    else:value=young*ur*(pressure/pref)**m
    return max(emin,value)

def column_oracle(d):
    material=d['materials'][0];young,nu=material[1:3];cohesion=material[6];phi=material[5]
    profile=d['ground']['materials'][0][1:8];height=d['oracle']['height'];q=d['oracle']['q']
    factor=(1-nu)/((1+nu)*(1-2*nu));lateral=nu/(1-nu)
    def compliance(sv,loading):return 1/(factor*modulus([lateral*sv,sv,0,lateral*sv],profile,young,cohesion,phi,loading))
    # Stress is the integration variable here; no strain-to-stress root or VBA tangent.
    points=[min(q,profile[5]/lateral)]
    if profile[1]==0 and phi==0 and 0<profile[6]<young:
        b=profile[2]*(1-lateral)/(2*cohesion);crossing=(1-math.sqrt(profile[6]/young))/b
        if 0<crossing<q:points.append(crossing)
    loaded=quad(lambda s:compliance(s,True),0,q,points=points,epsabs=1e-13,epsrel=1e-12)[0]
    unloaded=loaded-quad(lambda s:compliance(s,False),0,q,points=[min(q,profile[5]/lateral)],epsabs=1e-13,epsrel=1e-12)[0]
    return dict(loaded=-height*loaded,unloaded=-height*unloaded,reloaded=-height*loaded)

def point_oracle(stress,strain,peak,profile=(100,.5,.8,3,.5,1,100),young=10000,nu=.25,cohesion=100,phi=30):
    """Independent 4-stress ODE, DOP853 in strain fraction, with a q-peak event."""
    stress=np.array(stress,dtype=float);strain=np.array(strain,dtype=float)
    base=1/((1+nu)*(1-2*nu))
    direction=np.array([base*((1-nu)*strain[0]+nu*strain[1]),base*(nu*strain[0]+(1-nu)*strain[1]),strain[2]/(2*(1+nu)),0.])
    direction[3]=nu*(direction[0]+direction[1])
    def q(s):
        sx,sy,t,sz=s;e=np.linalg.eigvalsh([[sx,t,0],[t,sy,0],[0,0,sz]])
        return float(e[-1]-e[0])
    peak=max(peak,q(stress))
    def rhs(t,s):
        current=q(s);ahead=q(s+1e-7*direction)
        loading=current>peak+1e-11 or (abs(current-peak)<=1e-11 and ahead>current)
        return direction*modulus(s,profile,young,cohesion,phi,loading)
    answer=solve_ivp(rhs,(0,1),stress,method='DOP853',rtol=2e-12,atol=2e-12,max_step=.002)
    assert answer.success,answer.message
    end=answer.y[:,-1]
    return end,max(peak,q(end))
