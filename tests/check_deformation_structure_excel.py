"""Independent plane-strain pure-bending patch for the existing STRUCT_ELASTIC law."""
from pathlib import Path
import argparse,hashlib,json,math
from deformation_models import column
from check_deformation_priorities_excel import solve,read_csv
from check_deformation_staging_excel import gauss_y

def bending(triangles=False,cohesion=6000,native='OFF'):
    d=column(nx=5,ny=2,width=10,height=2,triangles=triangles,young=25000000,poisson=.2,cohesion=cohesion)
    d['materials'][0][4]=0;d['materials'][0][8]=0;d['materials'][0][10]='STRUCT_ELASTIC'
    d['settings']['NATIVE_DLL']=native
    young=25000000.;nu=.2;slope=1000.;curvature=slope*(1-nu**2)/young
    d['loads']=[];node_by_xy={}
    for row in d['nodes']:
        n,x,y=row[:3];row[3]=row[4]=int(abs(x)<1e-12);node_by_xy[(round(x,12),round(y,12))]=n
        if row[4]:d['loads'].append([1,str(n),'Y','DISP',.5*nu/(1-nu)*curvature*(y-1)**2,None,None,None,None,'Exact pure-bending left-edge warping'])
    for j in range(2):
        y0,y1=float(j),float(j+1);ym=(y0+y1)/2;values=[0.,0.,0.]
        for xi in [-1/math.sqrt(3),1/math.sqrt(3)]:
            shape=[.5*xi*(xi-1),.5*xi*(xi+1),1-xi*xi];traction=-slope*(ym+xi*(y1-y0)/2-1)
            for i in range(3):values[i]+=(y1-y0)/2*shape[i]*traction
        for y,force in zip([y0,y1,ym],values):
            d['loads'].append([1,str(node_by_xy[(10.,y)]),'X','FORCE',force,None,None,None,None,'Consistent linear pure-bending end traction'])
    d['oracle']=dict(young=young,poisson=nu,curvature=curvature,slope=slope,height=2,width=10,gamma=0,q=0)
    d['assumptions']='Hypothetical small-strain plane-strain pure bending; prescribed exact left-edge warping, linear end traction. No cracking, creep or field calibration.'
    return d

def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    out=a.out.resolve();out.mkdir(exist_ok=False);records=[]
    for name,triangles,cohesion,native in [('q8_c6000',False,6000,'OFF'),('t6_c6000',True,6000,'OFF'),('t6_c0',True,0,'OFF'),('t6_native',True,6000,'AUTO')]:
        d=bending(triangles,cohesion,native);d['name']=name;r=solve(a.book.resolve(),out/name,d)
        o=d['oracle'];k=o['curvature'];nu=o['poisson'];error=0.
        for row in r['nodes']:
            x,y=row[2:4];y-=1
            ux=-k*x*y;uy=.5*k*(x*x+nu/(1-nu)*y*y)
            error=max(error,abs(row[4]-ux),abs(row[5]-uy))
        assert error<1e-8,(name,error)
        gauss=read_csv(out/name/'case_out/stg03_APPLY/gauss.csv')
        assert all(int(g['yielded'])==0 for g in gauss)
        assert max(abs(float(g['sy'])) for g in gauss)<1e-4
        assert max(abs(float(g['txy'])) for g in gauss)<1e-4
        stress_error=0.
        for g in gauss:
            y=gauss_y(d,d['elements'][int(g['elem'])-1],int(g['gp']))
            sx=o['slope']*(y-1)
            stress_error=max(stress_error,abs(float(g['sx'])-sx),abs(float(g['sz'])-nu*sx))
        assert stress_error<1e-4,(name,stress_error)
        r['independent_bending_displacement_error_m']=error
        r['independent_bending_stress_error_kPa']=stress_error
        records.append(r)
    for check in records[2:]:
        assert len(check['nodes'])==len(records[1]['nodes'])
        error=max(abs(float(x)-float(y)) for ar,br in zip(records[1]['nodes'],check['nodes']) for x,y in zip(ar,br))
        assert error<1e-7,(check['case'],error)
        check['same_elastic_law_node_table_difference']=error
    (out/'report.json').write_bytes(json.dumps(dict(passed=True,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=records,scope='Assumed E25GPa nu0.2, plane-strain pure bending; Q8/T6, c independence and native comparison. Not concrete damage/creep calibration.'),ensure_ascii=False,indent=2).encode())
    print('PASS: independent structural bending Q8/T6, c independence and native comparison',flush=True)

if __name__=='__main__':main()
