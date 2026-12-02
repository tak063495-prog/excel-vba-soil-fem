"""Independent series-column oracle for optional ground plus elastic structure."""
from pathlib import Path
import argparse,copy,hashlib,json
import numpy as np
from deformation_ground_models import ground_column,column_oracle
from check_deformation_priorities_excel import solve,read_csv

def fixture(triangles=False):
    d=ground_column(triangles,'AUTO' if triangles else 'OFF')
    d['name']='ground_structure_'+('t6' if triangles else 'q8')
    positions={n[0]:n[2] for n in d['nodes']}
    for e in d['elements']:
        if min(positions[n] for n in e[1:9])>=1-1e-10:e[9]=2
    d['materials'].append([2,25000000,.2,1,0,0,0,0,0,'ON','STRUCT_ELASTIC',0,0])
    for row in d['loads']:row[0]=2
    for row in d['stages']:
        if row[1] in ['LOAD','UNLOAD']:row[2]=2
    d['assumptions']='Lower1m assumed pre-failure ground; upper1m assumed E25GPa nu0.2 elastic structure, zero gravity. Same vertical stress q20kPa, constrained lateral strain. No field calibration.'
    return d

def verify(app,w,run,folder,record):
    # All upper-structure q_peak rows must remain zero, and the reader must
    # reject a finite, positive history assigned to an unselected material.
    payload=(folder/'case_out/stg06_APPLY/ground_history.csv').read_bytes()
    data=json.loads((folder/'fixture_input.json').read_bytes())
    upper=next(e[0] for e in data['elements'] if e[9]==2)
    lines=payload.decode('ascii').splitlines();index=2+4*(upper-1)
    assert all(float(line.split(',')[2])==0 for line in lines[index:index+4])
    pieces=lines[index].split(',');pieces[2]='1';lines[index]=','.join(pieces)
    bad=folder/'bad_unselected';bad.mkdir();(bad/'ground_history.csv').write_bytes(('\r\n'.join(lines)+'\r\n').encode())
    assert not run('FEMGroundRead',str(bad),6)
    after=folder/'after_rejection';after.mkdir();assert run('FEMGroundWrite',str(after),6)
    assert (after/'ground_history.csv').read_bytes()==payload
    w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    run('FEMWriteTextSetting','EXPORT_LOAD',str(folder/'case_out/stg04_REFERENCE_U'))
    state=list(run('DeformationRun'));assert state[0],state
    ws=w.Worksheets('結果節点');rows=ws.Range('A2:J'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
    last=max(r[0] for r in rows);actual=np.array([r for r in rows if r[0]==last],dtype=float)
    error=float(np.max(abs(actual-np.array(record['nodes'],dtype=float))));assert error<1e-8,error
    result=(folder/'case_out/stg06_APPLY/ground_history.csv').read_bytes()
    old=np.loadtxt(payload.decode().splitlines()[2:],delimiter=',');new=np.loadtxt(result.decode().splitlines()[2:],delimiter=',')
    peak_error=float(np.max(abs(old-new)));assert peak_error<1e-8,peak_error
    return dict(unselected_material_history_zero=True,unselected_corrupt_history_rejected_without_mutation=True,restart_node_table_difference=error,restart_q_peak_difference_kPa=peak_error),w

def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args();out=a.out.resolve();out.mkdir(exist_ok=False);records=[]
    for triangles in [False,True]:
        d=fixture(triangles);folder=out/d['name']
        def callback(app,w,run,folder,record):
            (folder/'fixture_input.json').write_bytes(json.dumps(d,ensure_ascii=False,indent=2).encode())
            return verify(app,w,run,folder,record)
        record=solve(a.book.resolve(),folder,d,callback)
        ground=copy.deepcopy(d);ground['oracle']['height']=1
        expected=column_oracle(ground);m=25000000*.8/(1.2*.6);errors={}
        for stage,kind,q in [('stg03_APPLY','loaded',20),('stg05_UNLOAD','unloaded',0),('stg06_APPLY','reloaded',20)]:
            rows=read_csv(folder/'case_out'/stage/'node.csv');top=[float(r['uy']) for r in rows if abs(float(r['y'])-2)<1e-10]
            predicted=expected[kind]-q/m;error=max(abs(v-predicted) for v in top);assert error<1e-8,(d['name'],stage,error,predicted,top)
            errors[stage]=error
            for row in read_csv(folder/'case_out'/stage/'gauss.csv'):
                if any(int(row['elem'])==e[0] and e[9]==2 for e in d['elements']):
                    assert max(abs(float(row['sy'])-q),abs(float(row['sx'])-.25*q),abs(float(row['sz'])-.25*q))<1e-7,row
        record['independent_series_column_error_m']=errors;records.append(record)
    report=dict(passed=True,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=records,scope='Assumed mixed lower nonlinear ground / upper linear elastic structure, Q8/T6, independent series compliance, loading/unloading/reloading, unselected history guards and restart. No field calibration.')
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print('PASS: mixed ground/structure independent compliance and restart',flush=True)

if __name__=='__main__':main()
