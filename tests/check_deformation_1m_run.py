"""Independent all-node/all-Gauss restart and global force/moment checks."""
from pathlib import Path
import argparse,csv,hashlib,json,math,re,struct
import numpy as np
from workbook_audit import input_cells,modules

def load(path):
    return np.loadtxt(path,delimiter=',',skiprows=1,ndmin=2)

def main():
    p=argparse.ArgumentParser();p.add_argument('folder',type=Path);p.add_argument('--expected-build',default='20261202_DEFORMATION_RESTART_02');a=p.parse_args();root=a.folder.resolve()
    state=json.loads((root/'state.json').read_bytes());assumptions=json.loads((root/'assumptions.json').read_bytes())
    assert state['status'] in ['completed_pending_independent_verification','completed_verified'],state['status']
    assert [r['name'] for r in state['runs']]==['continuous','restart']
    assert all(r['status']=='passed' and r['criteria']==[a.expected_build,1e-5,1e-4,1e-8,50,4] for r in state['runs'])
    assert hashlib.sha256(Path(state['source']).read_bytes()).hexdigest()==state['source_sha256']
    original=input_cells(Path(state['source']).read_bytes());expected_code=modules(Path(state['source']).read_bytes());summary={}
    for name in ['continuous','restart']:
        folder=root/name;nodes=load(folder/'nodes.csv');construction=load(folder/'construction.csv'); stages={}
        assert np.isfinite(nodes).all() and np.isfinite(construction).all()
        prepared=input_cells((folder/'prepared_input.xlsm').read_bytes())
        for sheet in ['形状入力','図形定義','節点データ','要素データ','材料データ','接合','水条件','SRM準備メッシュ','メッシュ設定']:
            expected=original[sheet].copy()
            if sheet=='材料データ' and state.get('material_scenario','baseline')!='baseline':
                for mid in [11,12]:
                    for col,value in [('I','0'),('K','STRUCT_ELASTIC')]:expected[col+str(mid+1)]=(value,None)
                    if state['material_scenario']=='structure_concrete_e':
                        expected['B'+str(mid+1)]=('25000000',None);expected['C'+str(mid+1)]=('0.2',None)
            assert prepared[sheet]==expected,(name,sheet)
        code=modules((folder/'result.xlsm').read_bytes());assert all(code[k]==v for k,v in expected_code.items()) and 'Construction1mQA.bas' not in code
        assert all(re.fullmatch(r'Sheet\d+\.cls',k) and not code[k] for k in code.keys()-expected_code.keys())
        for stage in sorted(set(nodes[:,0].astype(int))):
            rows=nodes[nodes[:,0]==stage];assert len(rows)==24568 and len(set(rows[:,1]))==24568
            connections={int(r[0]):r for r in load(folder/'construction_1m_out'/('stg%02d_'%stage+{1:'GRAVITY',2:'REFERENCE_U',3:'APPLY'}[stage])/'node.csv')}
            condx=np.array([connections[int(r[1])][5]!=0 for r in rows]);condy=np.array([connections[int(r[1])][6]!=0 for r in rows])
            # Raw result columns: stage,node,x,y,ux,uy,fx,fy,rx,ry. Only constrained
            # reaction components are support forces; free components are residuals.
            rx=np.where(condx,rows[:,8],0);ry=np.where(condy,rows[:,9],0)
            fx=float(rows[:,6].sum());fy=float(rows[:,7].sum());supportx=float(rx.sum());supporty=float(ry.sum())
            moment=float((rows[:,2]*(rows[:,7]+ry)-rows[:,3]*(rows[:,6]+rx)).sum())
            scale=assumptions['weight']+(-assumptions['total_load_y'] if stage==3 else 0)
            expected_y=-scale;expected_m=assumptions['weight_moment_z']+(assumptions['load_moment_z'] if stage==3 else 0)
            actual_m=float((rows[:,2]*rows[:,7]-rows[:,3]*rows[:,6]).sum())
            assert abs(fy-expected_y)/scale<1e-8,(name,stage,fy,expected_y)
            assert abs(actual_m-expected_m)/max(abs(expected_m),1)<1e-8,(name,stage,actual_m,expected_m)
            imbalance=max(abs(fx+supportx),abs(fy+supporty))/scale
            moment_error=abs(moment)/(scale*max(np.ptp(rows[:,2]),np.ptp(rows[:,3]),1))
            assert imbalance<1e-5 and moment_error<1e-5,(name,stage,imbalance,moment_error)
            free=np.r_[rows[~condx,8],rows[~condy,9]];free_force=np.r_[rows[~condx,6],rows[~condy,7]]
            residual=float(np.linalg.norm(free)/max(np.linalg.norm(free_force),1e-30))
            assert residual<1e-5,(name,stage,residual)
            stages[str(stage)]=dict(external_x=fx,external_y=fy,reaction_x=supportx,reaction_y=supporty,independent_weight=assumptions['weight'],force_imbalance_relative=imbalance,moment_imbalance_relative=moment_error,free_relative_residual=residual,max_displacement=float(np.max(np.linalg.norm(rows[:,4:6],axis=1))))
        summary[name]=dict(stages=stages,nodes=nodes[nodes[:,0]==3],construction=construction[construction[:,0]==3])
    reference=root/'continuous/construction_1m_out'
    assert (reference/'stg01_GRAVITY/gauss.csv').read_bytes()==(reference/'stg02_REFERENCE_U/gauss.csv').read_bytes()
    assert (reference/'stg01_GRAVITY/plastic_cumulative.csv').read_bytes()==(reference/'stg02_REFERENCE_U/plastic_cumulative.csv').read_bytes()
    tangent1=(reference/'stg01_GRAVITY/constitutive_tangent.bin').read_bytes()
    tangent2=(reference/'stg02_REFERENCE_U/constitutive_tangent.bin').read_bytes()
    assert struct.unpack('<6i',tangent1[:24])==(0x44464331,1,12117,1,24568,60)
    assert struct.unpack('<6i',tangent2[:24])==(0x44464331,1,12117,2,24568,60)
    assert len(tangent1)==23264664 and tangent1[24:]==tangent2[24:]
    n1,n2=summary['continuous']['nodes'],summary['restart']['nodes'];assert np.array_equal(n1[:,:2],n2[:,:2]) and np.max(abs(n1[:,2:4]-n2[:,2:4]))<1e-10
    du=float(np.max(abs(n1[:,4:6]-n2[:,4:6])));assert du<1e-8,du
    reaction_delta=float(np.max(abs(n1[:,8:10]-n2[:,8:10])))
    r1,r2=summary['continuous']['construction'],summary['restart']['construction'];assert np.array_equal(r1[:,:3],r2[:,:3]) and np.max(abs(r1[:,3:5]-r2[:,3:5]))<1e-10 and np.array_equal(r1[:,10],r2[:,10])
    dr=float(np.max(abs(r1[:,7:10]-r2[:,7:10])));assert dr<1e-8,dr
    g1=load(root/'continuous/construction_1m_out/stg03_APPLY/gauss.csv');g2=load(root/'restart/construction_1m_out/stg03_APPLY/gauss.csv');assert np.array_equal(g1[:,:2],g2[:,:2])
    stress_error=float(np.max(abs(g1[:,2:6]-g2[:,2:6])));stress_relative=float(np.max(abs(g1[:,2:6]-g2[:,2:6])/(1+abs(g1[:,2:6]))))
    assert stress_relative<1e-6,stress_relative
    # gauss.csv plastic fields are the LAST local increment, not accumulated
    # constitutive history. Compare the complete cumulative sidecar instead.
    plastic_error=float(np.max(abs(g1[:,6:11]-g2[:,6:11])))
    def cumulative(name):
        path=root/name/'construction_1m_out/stg03_APPLY/plastic_cumulative.csv'
        with path.open(encoding='cp932') as f:rows=list(csv.DictReader(f))
        assert len(rows)==48468 and all(r['coverage']=='FROM_ZERO_STATE' for r in rows)
        return np.array([[float(r[k]) for k in ['ex_pl_cumulative','ey_pl_cumulative','gxy_pl_cumulative','ez_pl_cumulative','mult_cumulative']] for r in rows])
    cumulative_error=float(np.max(abs(cumulative('continuous')-cumulative('restart'))));assert cumulative_error<1e-8,cumulative_error
    for v in summary.values():v.pop('nodes');v.pop('construction')
    report=dict(passed=True,main_commit=state['main_commit'],source_sha256=state['source_sha256'],scope='Hypothetical original1m Fs1 gravity/reference/q10kPa construction; all24568 nodes and48468 Gauss points, fresh Excel restart, independent weight/force/moment balance; no field calibration',runs=summary,restart=dict(max_displacement_difference_m=du,max_construction_difference_m=dr,max_reaction_component_difference_kN=reaction_delta,max_stress_difference_kPa=stress_error,max_stress_relative_difference=stress_relative,max_last_increment_plastic_difference=plastic_error,max_cumulative_plastic_difference=cumulative_error),reference_preserves_stress_and_plastic_history=True)
    (root/'verification.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8')
    state['status']='completed_verified'
    tmp=root/'state.verified.tmp';tmp.write_text(json.dumps(state,ensure_ascii=False,indent=2,allow_nan=False),encoding='utf8');tmp.replace(root/'state.json')
    print(json.dumps(report),flush=True)

if __name__=='__main__':main()
