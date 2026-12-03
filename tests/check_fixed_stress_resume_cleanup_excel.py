"""Real Excel: interrupted/malformed coupled reads and blank history resume.

Faults are injected into isolated workbook copies, immediately after Open.
The source candidate and original checkpoint bytes are never modified.
"""
from pathlib import Path
import argparse, hashlib, json, shutil
import numpy as np
from check_deformation_priorities_excel import solve

PROBE = '''
Public Function ReviewWetState() As Variant
 Dim v() As Double,e As Long,g As Long,j As Long,n As Long
 ReDim v(0 To NumberOfElement*4*5+3)
 v(0)=FSTime:v(1)=FSAccepted:v(2)=P6ReactionSumX:v(3)=P6ReactionSumY:n=4
 For e=0 To NumberOfElement-1:For g=0 To 3
  v(n)=GWNewPressure(e,g):n=n+1
  For j=0 To 2:v(n)=Elem(e).Stmat(j,g):n=n+1:Next j
  v(n)=Elem(e).Stmat(16,g):n=n+1
 Next g,e
 ReviewWetState=v
End Function
Public Sub ReviewReadFault()
 Dim code As Long
 code=ThisWorkbook.Worksheets("時間履歴").Cells(1,25).Value2
 If code<>0 Then Err.Raise code,"ReviewReadFault","controlled read fault"
End Sub
Public Function ReviewReadProbe(ByVal folder As String,ByVal ledger As Boolean) As Variant
 Dim before As Long,after As Long,code As Long,detail As String
 before=FreeFile:P3UserCancel=False:P3SearchFatal=False
 On Error GoTo Failed
 If ledger Then FSLedgerRead folder Else FSReadCheckpoint folder
Finish:
 after=FreeFile
 ReviewReadProbe=Array(code,detail,before,after,P3UserCancel,P3SearchFatal)
 ' Test-only cleanup of the known handle leaked by the old reader.
 ' Never close unrelated application handles.
 If after<>before Then Close #before
 Exit Function
Failed:
 code=Err.Number:detail=Err.Description
 Resume Finish
End Function
'''


def checks(expect_bug):
    def check(app, w, run, folder, record):
        cm = w.VBProject.VBComponents('DeformationQA').CodeModule
        cm.AddFromString(PROBE)
        expected_wet = np.array(run('ReviewWetState'), dtype=float)
        checkpoint = folder / 'case_out/stg70_APPLY'
        assert (checkpoint / 'fixed_stress.csv').exists(), checkpoint
        # Add no public variables; retain accepted state after instrumentation.
        originals = {}
        for module, filename in [('FEMFixedStress', 'fixed_stress.csv'),
                                 ('FEMFixedStressLedger', 'fixed_stress_volume.csv')]:
            cm = w.VBProject.VBComponents(module).CodeModule
            code = cm.Lines(1, cm.CountOfLines)
            originals[module] = code
            anchor = 'Open folder & Application.PathSeparator & "' + filename + '" For Input As #f'
            assert code.count(anchor) == 1
            cm.DeleteLines(1, cm.CountOfLines)
            cm.AddFromString(code.replace(anchor, anchor + '\n  ReviewReadFault'))
        w.Save(); w.Close(False)
        probes = []
        for ledger, filename in [(False, 'fixed_stress.csv'), (True, 'fixed_stress_volume.csv')]:
            lines = (checkpoint / filename).read_text(encoding='cp932').splitlines()
            bad_number = lines.copy()
            parts = bad_number[1].split(',')
            parts[2 if ledger else 1] = 'not_a_number'
            bad_number[1] = ','.join(parts)
            for label, payload, fault in [
                ('valid', None, 0), ('empty', '', 0),
                ('truncated', lines[0] + '\r\n', 0),
                ('nonnumeric', '\r\n'.join(bad_number) + '\r\n', 0),
                ('ordinary_error', None, 5), ('cancel', None, 18),
            ]:
                bad = folder / (('ledger_' if ledger else 'state_') + label)
                shutil.copytree(checkpoint, bad)
                if payload is not None:
                    (bad / filename).write_bytes(payload.encode('cp932'))
                w = app.Workbooks.Open(str(folder / 'case.xlsm'), UpdateLinks=0)
                loaded = list(run('DeformationLoadFrame', str(checkpoint)))
                assert loaded[0], loaded
                w.Worksheets('時間履歴').Cells(1, 25).Value2 = fault
                result = list(run('ReviewReadProbe', str(bad), ledger))
                assert (result[0] == 0) == (label == 'valid'), result
                old_leak = label in ['empty', 'nonnumeric', 'ordinary_error', 'cancel'] or (label == 'truncated' and not ledger)
                if expect_bug and old_leak:
                    assert result[2] != result[3], (filename, label, result)
                else:
                    assert result[2] == result[3], (filename, label, result)
                    if label == 'cancel':
                        assert result[0] == 18 and result[4:] == [True, True], result
                probes.append(dict(reader=filename, case=label, fault=fault, result=result))
                (folder / 'probes.json').write_bytes(json.dumps(probes, ensure_ascii=False, indent=2).encode())
                print(filename, label, 'error=', result[0], 'handles=', result[2:4], flush=True)
                w.Close(False)
        # Restore actual candidate code before end-to-end continuation tests.
        w = app.Workbooks.Open(str(folder / 'case.xlsm'), UpdateLinks=0)
        for module, code in originals.items():
            cm = w.VBProject.VBComponents(module).CodeModule
            cm.DeleteLines(1, cm.CountOfLines); cm.AddFromString(code)
        w.Save(); w.Close(False)
        resumed = []
        for label in ['normal', 'blank_row', 'cleared_id']:
            w = app.Workbooks.Open(str(folder / 'case.xlsm'), UpdateLinks=0)
            ws = w.Worksheets('時間履歴')
            assert ws.Cells(1048576, 1).End(-4162).Row > 4
            if label == 'blank_row': ws.Rows(3).Insert()
            if label == 'cleared_id': ws.Cells(3, 1).ClearContents()
            run('FEMWriteTextSetting', 'EXPORT_LOAD', str(checkpoint))
            state = list(run('DeformationRun'))
            if expect_bug and label != 'normal':
                assert not state[0] and 'インデックス' in state[2], state
                resumed.append(dict(case=label, state=state, bug_reproduced=True))
            else:
                assert state[0] and state[1] == 'PASS', state
                actual = w.Worksheets('結果節点')
                rows = actual.Range('A2:J' + str(actual.Cells(1048576, 1).End(-4162).Row)).Value2
                final = np.array([r for r in rows if r[0] == 20], dtype=float)
                du = float(np.max(abs(final - np.array(record['nodes'], dtype=float))))
                wet = np.array(run('ReviewWetState'), dtype=float)
                dw = float(np.max(abs(wet - expected_wet)))
                assert du < 1e-8 and dw < 1e-7, (du, dw)
                history = w.Worksheets('時間履歴')
                ids = history.Range('A2:A' + str(history.Cells(1048576, 1).End(-4162).Row)).Value2
                assert all(row[0] for row in ids), ids
                resumed.append(dict(case=label, state=state, max_node_table_difference=du,
                                    max_water_stress_reaction_time_difference=dw))
            w.Close(False)
            print('resume', label, state[:2], flush=True)
        w = app.Workbooks.Open(str(folder / 'case.xlsm'), UpdateLinks=0)
        return dict(probes=probes, resumed=resumed), w
    return check


def main():
    p = argparse.ArgumentParser()
    p.add_argument('--book', type=Path, required=True)
    p.add_argument('--out', type=Path, required=True)
    p.add_argument('--expect-bug', action='store_true')
    a = p.parse_args(); out = a.out.resolve(); out.mkdir(exist_ok=False)
    d = json.loads((Path(__file__).parent / 'fixtures/fixed_stress/column_smoke.json').read_bytes())
    d['name'] = 'coupled_resume_cleanup'
    # Intentionally nonmonotonic IDs: resume must use execution order.
    for row, stage in zip(d['stages'], [10, 70, 20]): row[0] = stage
    for row, stage in zip(d['water']['stagePlans'], [70, 20]): row[0] = stage
    d['settings'] = dict(NATIVE_DLL='OFF', RCM_POLICY='ON')
    records = [solve(a.book.resolve(), out / d['name'], d, checks(a.expect_bug))]
    report = dict(passed=True, bug_reproduction=a.expect_bug,
                  source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(), records=records)
    (out / 'report.json').write_bytes(json.dumps(report, ensure_ascii=False, indent=2).encode())
    print('PASS: coupled read cleanup and history continuation', flush=True)


if __name__ == '__main__': main()
