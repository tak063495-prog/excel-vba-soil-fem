"""Compare separately verified 1m baseline/classification/assumed-concrete cases."""
from pathlib import Path
import argparse,csv,json
import numpy as np
from workbook_audit import input_cells
from run_deformation_1m_excel import table

def load(p):return np.loadtxt(p,delimiter=',',skiprows=1,ndmin=2)

def main():
    p=argparse.ArgumentParser();p.add_argument('--artifacts',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args();root=a.artifacts.resolve()
    names={'original':'main_1m_v2','structure_same_e':'material_same_e_1m_v2','structure_concrete_e':'material_concrete_e_1m_v2'}
    results={};raw={}
    for name,folder in names.items():
        f=root/folder;s=json.loads((f/'state.json').read_bytes());v=json.loads((f/'verification.json').read_bytes())
        assert s['status']=='completed_verified' and v['passed'] and v['reference_preserves_stress_and_plastic_history']
        n=load(f/'continuous/nodes.csv');c=load(f/'continuous/construction.csv');g=load(f/'continuous/construction_1m_out/stg03_APPLY/gauss.csv')
        raw[name]=(n,c,g);final=n[n[:,0]==3];delta=c[c[:,0]==3];peak=delta[np.argmax(delta[:,9])]
        results[name]=dict(max_total_m=float(np.max(np.linalg.norm(final[:,4:6],axis=1))),max_construction_m=float(np.max(delta[:,9])),construction_peak_node=int(peak[2]),construction_peak_xy_m=peak[3:5].tolist(),construction_peak_components_m=peak[7:9].tolist(),restart=v['restart'],criteria=s['runs'][0]['criteria'])
    base,classified,concrete=raw.values()
    assert np.array_equal(base[0][:,:4],classified[0][:,:4])
    displacement_error=float(np.max(abs(base[0][:,4:6]-classified[0][:,4:6])))
    construction_error=float(np.max(abs(base[1][:,7:10]-classified[1][:,7:10])))
    stress_error=float(np.max(abs(base[2][:,2:6]-classified[2][:,2:6])))
    assert displacement_error<1e-8 and construction_error<1e-8 and stress_error<1e-6
    source=Path(json.loads((root/'main_1m_v2/state.json').read_bytes())['source'])
    elements=table(input_cells(source.read_bytes())['要素データ'],'ABCDEFGHIJK')
    selected=np.isin(np.repeat([int(r[9]) for r in elements],4),[11,12]);assert int(selected.sum())==3932
    with (root/'main_1m_v2/continuous/construction_1m_out/stg03_APPLY/plastic_cumulative.csv').open(encoding='cp932') as f:plastic=list(csv.DictReader(f))
    max_multiplier=max(float(row['mult_cumulative']) for row,flag in zip(plastic,selected) if flag)
    assert max_multiplier==0 and np.max(base[2][selected,12])==0
    balances={}
    for name in ['independent_gravity.json','independent_loaded.json','independent_restart.json']:
        record=json.loads((root/'material_concrete_e_1m_v2'/name).read_bytes());assert record['passed'];balances[name]=record
    # The full model's ground remains constant E; no concrete damage or field fit
    # follows merely from changing the structural E and nu in this comparison.
    report=dict(passed=True,results=results,classification_only=dict(max_displacement_difference_m=displacement_error,max_construction_difference_m=construction_error,max_stress_difference_kPa=stress_error,selected_gauss_points=int(selected.sum()),baseline_max_accumulated_plastic_multiplier=max_multiplier),independent_concrete_case_balance=balances,
        assumptions='Separate controlled 1m Fs1 q10kPa cases. Materials11/12 c6000 and original density retained; SOIL E14MPa nu0.3 baseline; STRUCT_ELASTIC same E/nu classification control; STRUCT_ELASTIC E25GPa nu0.2 assumed stiffness case. No cracking/damage/creep or field calibration; original SRM input untouched.')
    a.out.write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print(json.dumps(report,ensure_ascii=True),flush=True)

if __name__=='__main__':main()
