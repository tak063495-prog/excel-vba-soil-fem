"""Issue89: reopen real Excel, evaluate both validation lists, solve raw K0 plan."""
from pathlib import Path
import argparse,hashlib,json
from deformation_models import column
from check_deformation_priorities_excel import solve,read_csv

PROBE='''Public Function StageChoicesProbe() As Variant
 Dim original As Worksheet,front As Worksheet
 FEMEnsureStageSheets:FEM24Install
 Set original=ThisWorkbook.Worksheets("ステージ"):Set front=ThisWorkbook.Worksheets("施工工程")
 front.Unprotect:front.Range("C4").Value2="工程の編集":FEM24Refresh front
 StageChoicesProbe=Array(original.Range("B2").Validation.Formula1,front.Range("B8").Validation.Formula1, _
 original.Range("B2").Validation.Value,original.Range("B3").Validation.Value,original.Range("B4").Validation.Value, _
 front.Range("B8").Validation.Value,front.Range("B9").Validation.Value, _
 original.Range("B2").Validation.AlertStyle,original.Range("B2").Validation.ShowError,original.Range("D2").Value2)
End Function'''

def checks(expect_bug):
    def check(app,w,run,folder,record):
        w.VBProject.VBComponents('DeformationQA').CodeModule.AddFromString(PROBE)
        w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
        saved=w.Worksheets('ステージ').Range('B2').Validation.Formula1
        assert ('K0_INIT' in saved and 'REFERENCE_U' in saved)==(not expect_bug),saved
        values=list(run('StageChoicesProbe'));english=set(values[0].replace(';',',').split(','));japanese=set(values[1].replace(';',',').split(','))
        assert {'初期応力K0','変位基準設定'}<=japanese and all(values[5:7]) and values[7:]==[1,True,.5],values
        if expect_bug:assert not values[2] and not values[3] and values[4],values
        else:
            assert {'K0_INIT','REFERENCE_U','WAIT'}<=english and len(english)==len(japanese)==13 and all(values[2:7]),values
            # Re-run through the reopened workbook, preserving the raw table's
            # K0 parameter. The solver receives K0_INIT/REFERENCE_U/LOAD.
            state=list(run('DeformationRun'));assert state[0] and state[4]==2,state
        reference=read_csv(folder/'case_out/stg02_REFERENCE_U/displacement_reference.csv')
        assert max(abs(float(r['ux_reference']))+abs(float(r['uy_reference'])) for r in reference)==0
        return dict(saved_validation_before_refresh=saved,english_choices=sorted(english),japanese_choices=sorted(japanese),excel_validation_values=values[2:7],stop_alert=True,k0_parameter=values[9],reference_zero=True,bug_reproduced=expect_bug),w
    return check

def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--expect-bug',action='store_true');a=p.parse_args();out=a.out.resolve();out.mkdir(exist_ok=False)
    d=column();d['name']='raw_stage_choices';d['stages'][0]=[1,'K0_INIT','',.5,1,'explicit K0 from original stage table']
    r=solve(a.book.resolve(),out/d['name'],d,checks(a.expect_bug))
    report=dict(passed=True,issue=89,bug_reproduction=a.expect_bug,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=[r],scope='Actual Excel validation Value and Stop policy after reopen plus raw K0/REFERENCE/LOAD calculation; not a simulated manual keystroke test.')
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print('PASS: issue89 '+('old rules reject new tokens' if a.expect_bug else 'both input routes validate and solve'),flush=True)

if __name__=='__main__':main()
