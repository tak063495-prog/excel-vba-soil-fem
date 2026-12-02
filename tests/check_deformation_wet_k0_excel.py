"""Hydrostatic K0: independent effective/total stresses and construction oracle."""
from pathlib import Path
import argparse,copy,hashlib,json,math
import numpy as np
from deformation_models import column
from check_deformation_staging_excel import layered,gauss_y
from check_deformation_priorities_excel import solve,read_csv

def water(d,head):
    width=d['oracle']['width']
    d['water'].update(mode='HYDROSTATIC',gamma=10,defaultProfile='W',auto='OFF',profiles=[['W',0,head,'assumed flat water'],['W',width,head,'']],materials=[[m[0],'EFFECTIVE',1e-8,'W',''] for m in d['materials']])
    d['stages'][0]=[1,'K0_INIT','',.5,1,'assumed effective-stress K0']
    return d

def restart(app,w,run,folder,record):
    w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    run('FEMWriteTextSetting','EXPORT_LOAD',str(folder/'case_out/stg02_REFERENCE_U'))
    status=list(run('DeformationRun'));assert status[0],status
    ws=w.Worksheets('結果節点');rows=ws.Range('A2:J'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
    latest=max(r[0] for r in rows);last=np.array([r for r in rows if r[0]==latest],dtype=float)
    difference=float(np.max(abs(last-np.array(record['nodes'],dtype=float))));assert difference<1e-8,difference
    return dict(restart_node_table_error=difference),w

def initial_check(d,folder,record,head,layered_case=False):
    cp=folder/'case_out/stg01_K0_INIT';nodes=read_csv(cp/'node.csv')
    assert max(abs(float(v['ux']))+abs(float(v['uy'])) for v in nodes)<1e-12
    elements={e[0]:e for e in d['elements']};error=0
    h=d['oracle']['height']
    for row in read_csv(cp/'gauss.csv'):
        e=elements[int(row['elem'])];y=gauss_y(d,e,int(row['gp']))
        if layered_case:
            # Top gamma=18 dry, 21 saturated; bottom gamma=20 dry, 23 saturated.
            total=18*max(0,4-max(y,2))+20*max(0,2-y)
            total+=3*max(0,min(head,4)-max(y,2))+3*max(0,min(head,2)-max(y,0))
        else:
            gamma=d['materials'][0][4];sat=d['materials'][0][13] if len(d['materials'][0])>13 else gamma
            total=gamma*(h-y)+(sat-gamma)*max(0,min(head,h)-y)
        p=10*max(head-y,0);effective=total-p;lateral=.5*effective+p
        error=max(error,abs(float(row['sy'])-total),abs(float(row['sx'])-lateral),abs(float(row['sz'])-lateral))
    assert error<1e-7,error
    # Saved nodal forces/reactions are independently summed, including moments.
    rows=np.array(record['nodes'],dtype=float);positions={n[0]:n for n in d['nodes']}
    rx=np.array([r[8] if positions[int(r[1])][3] else 0 for r in rows]);ry=np.array([r[9] if positions[int(r[1])][4] else 0 for r in rows])
    force=np.array([sum(rows[:,6]+rx),sum(rows[:,7]+ry)])
    moment=sum(rows[:,2]*(rows[:,7]+ry)-rows[:,3]*(rows[:,6]+rx))
    scale=max(sum(abs(rows[:,7])),1);assert max(abs(force))/scale<1e-8 and abs(moment)/scale<1e-8,(force,moment)
    displacement=-10*2/(10000*.75/(1.25*.5))
    if layered_case:displacement-=10*2/(5000*.75/(1.25*.5))
    top=[r[8] for r in record['construction'] if abs(r[4]-h)<1e-9]
    assert max(abs(v-displacement) for v in top)<1e-8,(top,displacement)
    return dict(independent_initial_stress_error_kPa=error,initial_displacement_zero=True,force_balance_relative=float(max(abs(force))/scale),moment_balance_over_force=float(abs(moment)/scale),independent_construction_displacement_m=displacement)

def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args();root=Path(__file__).resolve().parents[1]
    out=a.out.resolve();out.mkdir(exist_ok=False);records=[]
    for name,tri,head,sat,native in [('wet_k0_q8',False,2,None,'OFF'),('wet_k0_t6',True,2,None,'OFF'),('wet_k0_fitted',True,1,23,'OFF'),('wet_k0_native',True,2,23,'AUTO'),('wet_k0_layers',True,2,23,'OFF')]:
        d=layered(triangles=True) if name=='wet_k0_layers' else column(ny=2,triangles=tri)
        if name=='wet_k0_layers':d['materials'][0].append(23);d['materials'][1].append(21)
        elif sat:d['materials'][0].append(sat)
        d=water(d,head);d['name']=name;d['settings']['NATIVE_DLL']=native
        r=solve(a.book.resolve(),out/name,d,restart);r['independent']=initial_check(d,out/name,r,head,name=='wet_k0_layers');records.append(r)
    # Existing transient saturated small-strain consolidation, initialized at K0.
    for alpha in [1.,.6]:
        d=json.loads((root/'tests/fixtures/fixed_stress/column_smoke.json').read_bytes())
        d['name']='wet_k0_consolidation_'+str(alpha);d.setdefault('settings',{}).update(DEFORMATION_MODE=1,FLOW_POLICY='INCONSISTENT',NATIVE_DLL='OFF',OUTPUT_STAGE_MODE='ALL')
        d['water']['coupledMaterials'][0][1]=alpha
        d['stages'][0]=[1,'K0_INIT','',.5,1,'initial effective K0 before consolidation']
        d['stages'].insert(1,[100,'REFERENCE_U','',1,1,'before coupled loading'])
        r=solve(a.book.resolve(),out/d['name'],d)
        errors=[];elements={e[0]:e for e in d['elements']}
        for row in read_csv(out/d['name']/'case_out/stg01_K0_INIT/gauss.csv'):
            e=elements[int(row['elem'])];y=gauss_y(d,e,int(row['gp']));total=d['materials'][0][4]*(2-y)
            p=alpha*d['water']['gamma']*(2-y);lateral=.5*(total-p)+p
            errors.extend([abs(float(row['sy'])-total),abs(float(row['sx'])-lateral),abs(float(row['sz'])-lateral)])
        assert max(errors)<1e-7,(alpha,max(errors))
        r['independent_initial_stress_error_kPa']=max(errors);r['Biot_alpha']=alpha;records.append(r)
    for name,modify,message in [
        ('ponded',lambda d:[p.__setitem__(2,3) for p in d['water']['profiles']],'湛水'),
        ('sloping',lambda d:d['water']['profiles'][1].__setitem__(2,1.8),'水平'),
        ('unfitted',lambda d:[p.__setitem__(2,.7) for p in d['water']['profiles']],'要素境界'),
        ('total_basis',lambda d:d['water']['materials'][0].__setitem__(1,'TOTAL'),'EFFECTIVE'),
        ('effective_yield',lambda d:(d['materials'][0].__setitem__(6,0),d['stages'][0].__setitem__(3,0)),'降伏'),
    ]:
        d=water(column(ny=2),2);modify(d);d['name']='reject_'+name;d['expected_error']=message
        records.append(solve(a.book.resolve(),out/d['name'],d))
    report=dict(passed=True,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=records,scope='Assumed flat hydrostatic fitted-mesh effective K0; total weight/pore pressure separated. No ponding, seepage, slopes, OCR or field calibration.')
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print('PASS: hydrostatic effective K0, construction, restart and consolidation',flush=True)

if __name__=='__main__':main()
