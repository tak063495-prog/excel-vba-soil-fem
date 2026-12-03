"""Finite joint-history corruption must not silently change a resumed solution."""
from pathlib import Path
import argparse, hashlib, json, shutil
import numpy as np
from check_deformation_priorities_excel import solve
from check_deformation_joint_history_excel import fixture, PROBE


def check(expect_bug):
    def verify(app, w, run, folder, record):
        checkpoint = folder/'case_out/stg03_REFERENCE_U'
        bad = folder/'bad_finite_slip'
        shutil.copytree(checkpoint, bad)
        lines = (bad/'joint_history.csv').read_text(encoding='ascii').splitlines()
        for i in range(2, len(lines)):
            parts = lines[i].split(',')
            parts[2] = format(float(parts[2])-1e-6, '.17e')
            lines[i] = ','.join(parts)
        (bad/'joint_history.csv').write_text('\n'.join(lines)+'\n', encoding='ascii')
        w.Save(); w.Close(False)
        w = app.Workbooks.Open(str(folder/'case.xlsm'), UpdateLinks=0)
        run('FEMWriteTextSetting', 'EXPORT_LOAD', str(bad))
        state = list(run('DeformationRun'))
        if expect_bug:
            assert state[0], state
            ws = w.Worksheets('結果節点')
            rows = ws.Range('A2:J'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
            actual = np.array([r for r in rows if r[0]==4], dtype=float)
            error = float(np.max(abs(actual[:,4:6]-np.array(record['nodes'])[:,4:6])))
            force_error = float(np.max(abs(actual[:,8:10]-np.array(record['nodes'])[:,8:10])))
            assert force_error > 1e-4 or error > 1e-8, (error,force_error)
            return dict(bug_reproduced=True, finite_change_accepted=True, displacement_bias_m=error,reaction_bias_kN=force_error), w
        assert not state[0] and state[1]=='INPUT_ERROR' and '塑性すべり' in state[2], state
        w.Close(False)
        w = app.Workbooks.Open(str(folder/'case.xlsm'), UpdateLinks=0)
        run('FEMWriteTextSetting', 'EXPORT_LOAD', str(checkpoint))
        state = list(run('DeformationRun')); assert state[0], state
        ws = w.Worksheets('結果節点')
        rows = ws.Range('A2:J'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
        actual = np.array([r for r in rows if r[0]==4], dtype=float)
        error = float(np.max(abs(actual-np.array(record['nodes'])))); assert error < 1e-8, error
        w.Save()
        w.VBProject.VBComponents('DeformationQA').CodeModule.AddFromString(PROBE)
        w.VBProject.VBComponents('DeformationQA').CodeModule.AddFromString('''Public Function JointConsistencyReadProbe(ByVal folder As String,ByVal stageId As Long) As Variant
 Dim before As Long,ok As Boolean
 before=FreeFile:ok=FEMJointHistoryRead(folder,stageId,True):JointConsistencyReadProbe=Array(ok,before,FreeFile)
End Function''')
        final=folder/'case_out/stg04_APPLY'
        loaded=list(run('DeformationLoadFrame',str(final))); assert loaded[0],loaded
        saved=folder/'before_atomic';saved.mkdir();assert run('FEMJointHistoryWrite',str(saved),4)
        payload=(saved/'joint_history.csv').read_bytes()
        rejected=[]
        for sign in [-1,1]:
            dest=folder/('atomic_'+str(sign));dest.mkdir()
            lines=payload.decode('ascii').splitlines()
            for i in range(2,len(lines)):
                parts=lines[i].split(',');parts[2]=format(float(parts[2])+sign*1e-6,'.17e');lines[i]=','.join(parts)
            (dest/'joint_history.csv').write_bytes(('\r\n'.join(lines)+'\r\n').encode())
            values=list(run('JointConsistencyReadProbe',str(dest),4))
            assert not values[0] and values[1]==values[2],values
            assert '要素ID=3' in run('FEMJointHistoryReadFailure')
            after=folder/('after_atomic_'+str(sign));after.mkdir();assert run('FEMJointHistoryWrite',str(after),4)
            assert (after/'joint_history.csv').read_bytes()==payload
            rejected.append(sign)
        assert run('JointConsistencyReadProbe',str(saved),4)[0]
        # Opening freezes a nonzero history; zero traction does not determine it.
        opened=list(run('JointHistoryPoint',0.,1e-5,True));assert opened[4]==1 and abs(opened[3])>1e-6,opened
        opened_folder=folder/'open_history';opened_folder.mkdir();assert run('FEMJointHistoryWrite',str(opened_folder),4)
        open_payload=(opened_folder/'joint_history.csv').read_bytes()
        assert run('JointConsistencyReadProbe',str(opened_folder),4)[0]
        after_open=folder/'after_open';after_open.mkdir();assert run('FEMJointHistoryWrite',str(after_open),4)
        assert (after_open/'joint_history.csv').read_bytes()==open_payload
        w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
        return dict(finite_change_rejected=True, valid_restart_error=error,finite_signs_rejected_without_mutation=rejected,handles_closed=True,valid_open_nonzero_history=True), w
    return verify


def main():
    p=argparse.ArgumentParser(); p.add_argument('--book',type=Path,required=True)
    p.add_argument('--out',type=Path,required=True); p.add_argument('--expect-bug',action='store_true')
    a=p.parse_args(); out=a.out.resolve(); out.mkdir(exist_ok=False)
    records=[]
    for rcm in (['ON'] if a.expect_bug else ['ON','OFF']):
        d=fixture(); d['stages']=d['stages'][:4]; d['name']='joint_history_finite_corruption_'+rcm
        d['stages'][3]=[4,'LOAD',2,.95,1,'small elastic unloading after plastic slip']
        d['settings']['RCM_POLICY']=rcm
        records.append(solve(a.book.resolve(),out/rcm,d,check(a.expect_bug)))
    report=dict(passed=True,bug_reproduction=a.expect_bug,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=records)
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode())
    print('PASS: '+('finite-slip bug reproduced' if a.expect_bug else 'joint checkpoint consistency'),flush=True)


if __name__=='__main__': main()
