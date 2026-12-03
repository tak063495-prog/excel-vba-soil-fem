"""Plastic dry restart: accepted tangent, full cumulative history and corruption guards."""
from pathlib import Path
import argparse,copy,hashlib,json,struct
import numpy as np
from deformation_models import column
from check_deformation_priorities_excel import solve,read_csv

PROBE='''
Public Function RestartNumericsProbe(ByVal folder As String,ByVal stageId As Long) As Variant
 Dim handleBefore As Long,ok As Boolean
 handleBefore=FreeFile:ok=FEMRestartNumericsRead(folder,stageId)
 RestartNumericsProbe=Array(ok,handleBefore,FreeFile)
End Function
Public Function RestartPlasticProbe(ByVal folder As String) As Variant
 Dim handleBefore As Long,ok As Boolean
 handleBefore=FreeFile:ok=PlasticLogRead(folder)
 RestartPlasticProbe=Array(ok,handleBefore,FreeFile)
End Function
'''

def check(app,w,run,folder,record):
    result={};source=folder/'case_out'
    assert (source/'stg03_APPLY/constitutive_tangent.bin').read_bytes()==(source/'stg04_REFERENCE_U/constitutive_tangent.bin').read_bytes()[:12]+struct.pack('<i',3)+(source/'stg04_REFERENCE_U/constitutive_tangent.bin').read_bytes()[16:]
    numerical=(source/'stg06_APPLY/constitutive_tangent.bin').read_bytes();header=struct.unpack('<6i',numerical[:24]);assert header==(0x44464331,1,1,6,8,60),header
    assert len(numerical)==24+4*60*8
    cm=w.VBProject.VBComponents('DeformationQA').CodeModule;cm.AddFromString(PROBE)
    original=folder/'original_numerics';original.mkdir();assert run('FEMRestartNumericsWrite',str(original),6)
    corrupt={
        'missing':None,'truncated':numerical[:-1],'trailing':numerical+b'x',
        'wrong_stage':numerical[:12]+struct.pack('<i',5)+numerical[16:],
        'nonfinite':numerical[:24]+struct.pack('<d',float('nan'))+numerical[32:],
        'bad_valid':numerical[:24+57*8]+struct.pack('<d',2)+numerical[24+58*8:],
        'bad_hint':numerical[:24+58*8]+struct.pack('<d',0)+numerical[24+59*8:]}
    for name,data in corrupt.items():
        target=folder/('bad_'+name);target.mkdir()
        if data is not None:(target/'constitutive_tangent.bin').write_bytes(data)
        v=list(run('RestartNumericsProbe',str(target),6));assert v[0] is False and v[1]==v[2],(name,v)
        after=folder/('after_'+name);after.mkdir();assert run('FEMRestartNumericsWrite',str(after),6)
        assert (after/'constitutive_tangent.bin').read_bytes()==(original/'constitutive_tangent.bin').read_bytes()
        if data is None:assert not (target/'constitutive_tangent.bin').exists()
    result['corrupt_numerics_rejected_without_mutation_or_handle_leak']=list(corrupt)
    # Dry deformation now requires the complete saved diagnostic accumulation.
    # Rejected reads must preserve it, including coverage and increment count.
    assert run('PlasticLogWrite',str(original))
    saved=(original/'plastic_cumulative.csv').read_bytes()
    lines=saved.decode('ascii').splitlines()
    bad_plastic={
        'missing':None,'truncated':'\n'.join(lines[:-1])+'\n',
        'duplicate':'\n'.join(lines[:-1]+[lines[1]])+'\n',
        'nonfinite':'\n'.join([lines[0],','.join(lines[1].split(',')[:2]+['1e999']+lines[1].split(',')[3:])]+lines[2:])+'\n',
        'coverage':'\n'.join([lines[0],lines[1].replace('FROM_ZERO_STATE','UNKNOWN')]+lines[2:])+'\n',
        'trailing':'\n'.join(lines+[lines[-1]])+'\n'}
    for name,data in bad_plastic.items():
        target=folder/('bad_plastic_'+name);target.mkdir()
        if data is not None:(target/'plastic_cumulative.csv').write_bytes(data.encode('ascii'))
        v=list(run('RestartPlasticProbe',str(target)));assert v[0] is False and v[1]==v[2],(name,v)
        after=folder/('after_plastic_'+name);after.mkdir();assert run('PlasticLogWrite',str(after))
        assert (after/'plastic_cumulative.csv').read_bytes()==saved
    result['corrupt_cumulative_history_rejected_without_mutation_or_handle_leak']=list(bad_plastic)
    w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
    run('FEMWriteTextSetting','EXPORT_LOAD','stg04_REFERENCE_U');state=list(run('DeformationRun'));assert state[0] and state[1]=='PASS',state
    assert run('PlasticLogIsComplete')
    ws=w.Worksheets('結果節点');rows=ws.Range('A2:J'+str(ws.Cells(ws.Rows.Count,1).End(-4162).Row)).Value2;rows=[list(r) for r in rows if r[0]==6]
    error=float(np.max(abs(np.array(rows)-np.array(record['nodes']))));assert error<1e-8,error
    result['restart_max_node_table_difference']=error
    a=read_csv(source/'stg06_APPLY/plastic_cumulative.csv')
    assert all(r['coverage']=='FROM_ZERO_STATE' for r in a)
    # The resumed stage replaces its checkpoint; compare the accepted accumulation
    # saved before replay, including the original construction history.
    result['restored_complete_history']=True
    totals=np.array([[float(r[k]) for k in ['ex_pl_cumulative','ey_pl_cumulative','gxy_pl_cumulative','ez_pl_cumulative','mult_cumulative']] for r in a])
    result['cumulative_difference']=float(np.max(abs(totals-check.before)))
    assert result['cumulative_difference']<1e-8,result
    return result,w

def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--native',choices=['AUTO','OFF'],default='OFF');a=p.parse_args()
    out=a.out.resolve();out.mkdir(exist_ok=False)
    model=column(cohesion=5);model['name']='plastic_restart';model['materials'][0][4]=0;model['materials'][0][5]=0
    model['settings']['NATIVE_DLL']=a.native
    for r in model['loads']:r[4]*=3
    model['stages'] += [[4,'REFERENCE_U','',1,1,'after plastic loading'],[5,'UNLOAD',1,1,1,'unload'],[6,'LOAD',1,1,1,'reload']]
    def before(app,w,run,folder,record):
        rows=read_csv(folder/'case_out/stg06_APPLY/plastic_cumulative.csv')
        check.before=np.array([[float(r[k]) for k in ['ex_pl_cumulative','ey_pl_cumulative','gxy_pl_cumulative','ez_pl_cumulative','mult_cumulative']] for r in rows])
        return check(app,w,run,folder,record)
    record=solve(a.book.resolve(),out/'plastic',model,before)
    (out/'report.json').write_text(json.dumps(dict(passed=True,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=[record]),ensure_ascii=False,indent=2),encoding='utf8')
    print('PASS: plastic restart, complete accumulation and tangent corruption guards',flush=True)

if __name__=='__main__':main()
