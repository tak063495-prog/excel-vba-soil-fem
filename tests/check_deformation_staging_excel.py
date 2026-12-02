"""K0, staged fill/removal, coupled reference, and 2D independent patch tests."""
from pathlib import Path
import argparse,copy,hashlib,json,math
from deformation_models import column,without_reference
from check_deformation_priorities_excel import solve,read_csv
from check_deformation_regressions_excel import same_rows


def coupled_checks(app,w,run,folder,record):
    result={}
    run('FEMWriteNumericSetting','VIEW_DEFORMATION_REFERENCE',1)
    svg=run('DeformationPlot');assert svg and not svg.startswith('ERROR|'),svg
    result['nonmonotonic_stage_ids_plot']=True
    w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    run('FEMWriteNumericSetting','VIEW_DEFORMATION_REFERENCE',0)
    run('FEMWriteTextSetting','EXPORT_LOAD','stg101_REFERENCE_U')
    state=list(run('DeformationRun'));assert state[0] and state[4]==101,state
    def table(name,columns):
        ws=w.Worksheets(name);return [list(r) for r in ws.Range('A2:'+columns+str(ws.Cells(ws.Rows.Count,1).End(-4162).Row)).Value2]
    rows=table('結果節点','J');latest=rows[-1][0]
    result['coupled_resume_nodes_error']=same_rows(record['nodes'],[r for r in rows if r[0]==latest],1e-8)
    rows=table('施工変位','J');result['coupled_resume_reference_error']=same_rows(record['construction'],[r for r in rows if r[0]==latest],1e-8)
    frames=sorted((folder/'case_out').glob('time_*/C*'))
    frame=next(p for p in frames if read_csv(p/'displacement_reference.csv')[0]['stage']=='101')
    for repeat in range(2):
        loaded=list(run('DeformationLoadFrame',str(frame)));assert loaded[0] and loaded[1]==101,loaded
        run('FEMWriteNumericSetting','VIEW_DEFORMATION_REFERENCE',1)
        svg=run('DeformationPlot');assert svg and not svg.startswith('ERROR|'),svg
        rows=table('施工変位','K');assert len(rows)==len(record['nodes'])
        assert len(set((r[0],r[2]) for r in rows))==len(rows)
    result['time_frame_repeated_load_plot_without_duplicates']=True
    return result,w



def layered(triangles=False,birth=False):
    d=column(ny=2,height=4,triangles=triangles)
    positions={r[0]:r[2] for r in d['nodes']}
    for e in d['elements']:
        if min(positions[n] for n in e[1:9])>=2-1e-10:e[9]=2
    d['materials'].append([2,5000,.25,1,18,30,1000,0,1,'OFF' if birth else 'ON','SOIL',0,0])
    for r in d['loads']:r[0]=2
    if birth:
        d['stages']=[[1,'GRAVITY','',1,1,'existing ground'],[2,'REFERENCE_U','',1,1,'construction datum'],[3,'BIRTH',2,1,1,'fill2m'],[4,'DEATH',2,1,1,'remove fill']]
    else:
        d['stages'][0]=[1,'K0_INIT','',.5,1,'explicit assumed K0']
        d['stages'][-1][2]=2
    return d


def gauss_y(d,e,g):
    nodes={r[0]:(r[1],r[2]) for r in d['nodes']}
    xi=[-1,1,1,-1][g]/math.sqrt(3);eta=[-1,-1,1,1][g]/math.sqrt(3)
    if e[-1]=='T6':
        r=(1+xi)*(1-eta)/4;s=(1+eta)/2
        return (1-r-s)*nodes[e[1]][1]+r*nodes[e[2]][1]+s*nodes[e[3]][1]
    return min(nodes[n][1] for n in e[1:9])+(1+eta)/2*(max(nodes[n][1] for n in e[1:9])-min(nodes[n][1] for n in e[1:9]))


def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--only',nargs='*');a=p.parse_args()
    source=a.book.resolve();root=Path(__file__).resolve().parents[1];out=a.out.resolve();out.mkdir(exist_ok=False);records=[]
    def execute(name,d,check=None):
        if a.only and name not in a.only:return None
        d=copy.deepcopy(d);d['name']=name;r=solve(source,out/name,d,check);records.append(r);return r
    for name,d in [('k0_q8',column()),('k0_t6',column(triangles=True)),('k0_japanese',column()),('k0_layers',layered())]:
        d['stages'][0]=[1,'K0_INIT','',.5,1,'assumed K0']
        if name=='k0_japanese':d['stages'][0][1]='初期応力K0';d['stages'][1][1]='変位基準設定'
        r=execute(name,d)
        if not r:continue
        log=out/name/'case_out';nodes=read_csv(log/'stg01_K0_INIT/node.csv');assert max(abs(float(v['ux']))+abs(float(v['uy'])) for v in nodes)<1e-12
        gauss=read_csv(log/'stg01_K0_INIT/gauss.csv');elements={v[0]:v for v in d['elements']};stress_error=0
        for v in gauss:
            e=elements[int(v['elem'])];yy=gauss_y(d,e,int(v['gp']))
            expected=20*(2-yy) if name!='k0_layers' else 18*max(0,4-max(yy,2))+20*max(0,2-yy)
            stress_error=max(stress_error,abs(float(v['sy'])-expected),abs(float(v['sx'])-.5*expected),abs(float(v['sz'])-.5*expected))
        assert stress_error<1e-8,stress_error
        m1=10000*.75/(1.25*.5);delta=-10*2/m1
        if name=='k0_layers':delta-=10*2/(5000*.75/(1.25*.5))
        h=d['oracle']['height'];assert max(abs(v[8]-delta) for v in r['construction'] if abs(v[4]-h)<1e-9)<1e-9
        r['independent_initial_stress_error']=stress_error;r['independent_loaded_displacement']=delta
    for name,d in [('birth_death_q8',layered(birth=True)),('birth_death_t6',layered(triangles=True,birth=True))]:
        r=execute(name,d)
        if not r:continue
        log=out/name/'case_out';born=read_csv(log/'stg03_BIRTH/node.csv');removed=read_csv(log/'stg04_DEATH/node.csv')
        expected=-(18*2*2/(10000*.75/(1.25*.5))+18*2**2/(2*(5000*.75/(1.25*.5))))
        assert max(abs(float(v['uy'])-expected) for v in born if abs(float(v['y'])-4)<1e-9)<1e-8,(name,born,expected)
        initial={v['node']:v for v in read_csv(log/'stg01_GRAVITY/node.csv')}
        error=max(abs(float(v['uy'])-float(initial[v['node']]['uy'])) for v in removed if float(v['y'])<=2+1e-9)
        assert error<1e-8,error
        flags=dict(r['active_connection'])
        assert all(flags[int(v['node'])]==int(float(v['y'])<=2+1e-9) for v in removed)
        r['active_node_flags_checked']=True
        r['independent_fill_settlement']=expected;r['removal_returns_ground_to_initial']=error
    for width in [1.,4.]:
        d=column(nx=2,ny=2,width=width);d['materials'][0][4]=0
        for n in d['nodes']:n[3]=int(abs(n[1])+abs(n[2])<1e-12)
        r=execute('two_dimensional_width_'+str(int(width)),d)
        if not r:continue
        nu=.25;e=10000.;error=0
        for n in r['nodes']:
            error=max(error,abs(n[4]-10*nu*(1+nu)*n[2]/e),abs(n[5]+10*(1-nu**2)*n[3]/e))
        assert error<1e-9,error
        r['independent_2d_plane_strain_patch_error']=error
    for name,modify,error in [
        ('reject_k0_sloping',lambda d:[n.__setitem__(2,n[2]+.2*n[1]*n[2]/2) for n in d['nodes']],'水平成層'),
        ('reject_k0_free_side',lambda d:d['nodes'][3].__setitem__(3,0),'側面'),
        ('reject_k0_yield',lambda d:d['materials'][0].__setitem__(6,0),'降伏'),
        ('reject_k0_late',lambda d:d['stages'].insert(0,[9,'GRAVITY','',1,1,'already balanced']),'最初'),
    ]:
        d=column();d['stages'][0]=[1,'K0_INIT','',0 if name=='reject_k0_yield' else .5,1,'initial'];modify(d);d['expected_error']=error
        execute(name,d)
    for name,plan,detail in [
        ('reject_reference_duration',[2,'INHERIT','',1,0,'',0,0,''],None),
        ('reject_reference_drain',[2,'INHERIT','',0,0,'D',0,0,''],None),
        ('reject_reference_mode',[2,'FIXED_STRESS','',0,0,'',0,0,''],None),
        ('reject_reference_detail',None,[2,'秒','HOLD','LINEAR',0,0,0,'','','']),
    ]:
        d=column();d['expected_error']='REFERENCE_U'
        d['water'].update(mode='HYDROSTATIC',defaultProfile='W',profiles=[['W',0,0,''],['W',1,0,'']],materials=[[1,'EFFECTIVE',1e-8,'W','']],coupledMaterials=[[1,1,1e-6,1e-8,1e-8,'']])
        if plan:d['water']['stagePlans']=[plan]
        if detail:d['water']['timeOptions']=[detail]
        execute(name,d)
    water=json.loads((root/'tests/fixtures/fixed_stress/column_smoke.json').read_bytes())
    water.setdefault('settings',{}).update(DEFORMATION_MODE=1,FLOW_POLICY='INCONSISTENT',NATIVE_DLL='OFF',OUTPUT_STAGE_MODE='ALL')
    # Both measurement origins are time-free operations, before and after the
    # first accepted coupled construction stage. Neither changes its pore state.
    with_ref=copy.deepcopy(water);with_ref['stages'].insert(1,[100,'REFERENCE_U','',1,1,'before construction']);with_ref['stages'].insert(3,[101,'REFERENCE_U','',1,1,'after instantaneous load'])
    coupled=execute('coupled_reference',with_ref,coupled_checks);control=execute('coupled_control',water)
    if coupled and control:
        same_rows(coupled['nodes'],control['nodes'],1e-8)
        log=out/'coupled_reference/case_out'
        a1=read_csv(log/'stg02_APPLY/gauss.csv');a2=read_csv(log/'stg101_REFERENCE_U/gauss.csv');assert a1==a2
        assert (log/'stg02_APPLY/fixed_stress.csv').read_bytes()==(log/'stg101_REFERENCE_U/fixed_stress.csv').read_bytes()
        coupled['reference_preserves_coupled_state']=True
    result=dict(passed=True,source_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),records=records,
                scope='Hypothetical dry horizontal K0; fill/removal; independent 2D plane-strain fields; coupled reference/control. No field calibration.')
    (out/'report.json').write_bytes(json.dumps(result,ensure_ascii=False,indent=2).encode())
    print('PASS: deformation staging and independent-field regressions',flush=True)


if __name__=='__main__':main()
