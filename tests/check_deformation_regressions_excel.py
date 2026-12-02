"""Reference/physical-law regressions and independent elastic/plastic columns."""
from pathlib import Path
import argparse,copy,csv,hashlib,json,math,shutil
from deformation_models import column,without_reference
from check_deformation_priorities_excel import solve,read_csv


def same_rows(a,b,tolerance=1e-9):
    assert len(a)==len(b)
    error=max((abs(float(x)-float(y)) for ra,rb in zip(a,b) for x,y in zip(ra,rb)),default=0)
    assert error<tolerance,error
    return error


def reference_checks(app,w,run,folder,record):
    result={};logs=folder/'case_out'
    a=read_csv(logs/'stg01_GRAVITY/gauss.csv');b=read_csv(logs/'stg02_REFERENCE_U/gauss.csv')
    assert a==b
    assert (logs/'stg01_GRAVITY/plastic_cumulative.csv').read_bytes()==(logs/'stg02_REFERENCE_U/plastic_cumulative.csv').read_bytes()
    result['reference_preserves_stress_and_plastic_history']=True
    original=(logs/'stg02_REFERENCE_U/displacement_reference.csv').read_text(encoding='cp932').splitlines()
    invalid={
      'duplicate':original[:-1]+[original[1]],'missing':original[:-1],
      'nonfinite':[original[0]]+[original[1].replace(original[1].split(',')[1],'1e999',1)]+original[2:],
      'wrong_stage':[original[0]]+[','.join(line.split(',')[:3]+['99']) for line in original[1:]],
      'header':['wrong,header']+original[1:]}
    rejected=[]
    for name,lines in invalid.items():
        bad=folder/('bad_'+name);bad.mkdir();(bad/'displacement_reference.csv').write_text('\n'.join(lines)+'\n',encoding='cp932')
        v=list(run('DeformationReadReference',str(bad),2));assert v[0] is False and v[1]==v[2] and v[3]==2,(name,v)
        rejected.append(name)
    result['corrupt_reference_rejected_without_handle_leak']=rejected
    verify=folder/'reference_after_rejections';verify.mkdir();assert run('FEMReferenceWrite',str(verify))
    assert read_csv(verify/'displacement_reference.csv')==read_csv(logs/'stg02_REFERENCE_U/displacement_reference.csv')
    run('FEMWriteNumericSetting','VIEW_DEFORMATION_REFERENCE',1)
    before=w.Worksheets('結果節点').Range('A1:J'+str(w.Worksheets('結果節点').Cells(w.Worksheets('結果節点').Rows.Count,1).End(-4162).Row)).Value2
    svg=run('DeformationPlot');assert svg and not svg.startswith('ERROR|'),svg
    after=w.Worksheets('結果節点').Range('A1:J'+str(w.Worksheets('結果節点').Cells(w.Worksheets('結果節点').Rows.Count,1).End(-4162).Row)).Value2
    assert before==after
    result['construction_plot_preserves_raw_results']=True
    w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    run('FEMWriteNumericSetting','VIEW_DEFORMATION_REFERENCE',0)
    run('FEMWriteTextSetting','EXPORT_LOAD','stg02_REFERENCE_U')
    state=list(run('DeformationRun'));assert state[0] and state[4]==2,state
    ws=w.Worksheets('結果節点');rows=ws.Range('A2:J'+str(ws.Cells(ws.Rows.Count,1).End(-4162).Row)).Value2
    latest=max(r[0] for r in rows);nodes=[list(r) for r in rows if r[0]==latest]
    result['resume_max_node_difference']=same_rows(record['nodes'],nodes)
    ws=w.Worksheets('施工変位');rows=ws.Range('A2:J'+str(ws.Cells(ws.Rows.Count,1).End(-4162).Row)).Value2
    result['resume_max_reference_difference']=same_rows(record['construction'],[list(r) for r in rows if r[0]==latest])
    return result,w


def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--baseline-book',type=Path);a=p.parse_args()
    source=a.book.resolve();out=a.out.resolve();out.mkdir(exist_ok=False);digest=hashlib.sha256(source.read_bytes()).hexdigest();records=[]
    def execute(name,d,check=None):
        d=copy.deepcopy(d);d['name']=name;r=solve(source,out/name,d,check);records.append(r);return r
    model=column();first=execute('elastic_reference_resume',model,reference_checks)
    reference=execute('elastic_without_reference',without_reference(model))
    same_rows(first['nodes'],reference['nodes'])
    assert first['state'][6:]==[30,0,1000],first['state']
    for name,d in [('elastic_refined',column(2,4)),('elastic_t6',column(2,4,triangles=True)),('elastic_concrete',column(young=25000000,poisson=.2))]:
        if name=='elastic_concrete':d['materials'][0][10]='STRUCT_ELASTIC';d['materials'][0][8]=0
        r=execute(name,d);o=d['oracle'];m=o['young']*(1-o['poisson'])/((1+o['poisson'])*(1-2*o['poisson']))
        total=-(o['gamma']*o['height']**2/2+o['q']*o['height'])/m;delta=-o['q']*o['height']/m
        assert max(abs(row[5]-total) for row in r['nodes'] if abs(row[3]-o['height'])<1e-10)<1e-9
        assert max(abs(row[8]-delta) for row in r['construction'] if abs(row[4]-o['height'])<1e-10)<1e-9
        r['independent_oracle']=dict(total=total,construction=delta)
    rcm=copy.deepcopy(model);rcm['settings']['RCM_POLICY']='OFF';r=execute('elastic_rcm_off',rcm);same_rows(first['nodes'],r['nodes'])
    native=copy.deepcopy(model);native['settings']['NATIVE_DLL']='AUTO';r=execute('elastic_native',native);same_rows(first['nodes'],r['nodes'])
    plastic=column(cohesion=5);plastic['materials'][0][4]=0;plastic['materials'][0][5]=0
    for row in plastic['loads']:row[4]*=3
    plastic['stages'] += [[4,'REFERENCE_U','',1,1,'after plastic loading'],[5,'UNLOAD',1,1,1,'unload'],[6,'LOAD',1,1,1,'reload']]
    r=execute('plastic_cycle',plastic);control=execute('plastic_cycle_control',without_reference(plastic));same_rows(r['nodes'],control['nodes'])
    log=out/'plastic_cycle/case_out'
    assert read_csv(log/'stg03_APPLY/gauss.csv')==read_csv(log/'stg04_REFERENCE_U/gauss.csv')
    assert (log/'stg03_APPLY/plastic_cumulative.csv').read_bytes()==(log/'stg04_REFERENCE_U/plastic_cumulative.csv').read_bytes()
    # Independent constrained Tresca solution: sigma_v-sigma_h=2c,
    # zero plastic volume, epsilon_v=(sigma_v-4c/3)/K after yield.
    o=plastic['oracle'];bulk=o['young']/(3*(1-2*o['poisson']));m=o['young']*(1-o['poisson'])/((1+o['poisson'])*(1-2*o['poisson']))
    loaded=-o['height']*(30-4*5/3)/bulk;unloaded=loaded+30*o['height']/m
    for stage,expected in [('stg03_APPLY',loaded),('stg05_UNLOAD',unloaded),('stg06_APPLY',loaded)]:
        rows=read_csv(log/stage/'node.csv');top=[row for row in rows if abs(float(row['y'])-o['height'])<1e-10]
        assert max(abs(float(row['uy'])-expected) for row in top)<1e-8,(stage,top,expected)
    r['independent_oracle']=dict(loaded=loaded,residual_after_unload=unloaded)
    for initial_steps in [1,20]:
        d=copy.deepcopy(plastic);d['settings']['STATIC_INITIAL_STEPS']=initial_steps
        check=execute('plastic_steps_'+str(initial_steps),d)
        same_rows(r['nodes'],check['nodes'],1e-8)
        check['independent_oracle']=dict(loaded=loaded,residual_after_unload=unloaded)
    for name,key,value,error in [('reject_davis','FLOW_POLICY','DAVIS','INCONSISTENT'),('reject_fixed_fs','SRM_FIXED_FS',1.2,'固定Fs')]:
        d=copy.deepcopy(model);d['settings'][key]=value;d['expected_error']=error;execute(name,d)
    for name,kind,error in [('reject_srm','SRM','SRM工程'),('reject_reset','RESET_U','REFERENCE_U')]:
        d=copy.deepcopy(model);d['stages'][1][1]=kind;d['expected_error']=error;execute(name,d)
    if a.baseline_book:
        d=column();d['stages']=[[1,'GRAVITY','',1,1,'initial'],[2,'SRM','',1,1,'fixedFs']];d['materials'][0][6]=1000
        d['settings'].update(DEFORMATION_MODE=0,FLOW_POLICY='DAVIS',SRM_FIXED_FS=1.2)
        new=execute('legacy_srm_new',d)
        old=solve(a.baseline_book.resolve(),out/'legacy_srm_old',dict(d,name='legacy_srm_old'))
        same_rows(old['nodes'],new['nodes']);records.append(old)
    assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
    (out/'report.json').write_bytes(json.dumps(dict(passed=True,source_sha256=digest,records=records,scope='Actual Excel; output reference, restart, invalid checkpoint guards, material preservation, independent elastic and constrained plastic theory; legacy SRM comparison when baseline supplied'),ensure_ascii=False,indent=2).encode())
    print('PASS: deformation reference/physical-law/independent elastic and plastic regression',flush=True)


if __name__=='__main__':main()
