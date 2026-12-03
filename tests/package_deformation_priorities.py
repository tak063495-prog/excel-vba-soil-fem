"""Package audited opt-in workbook and clearly hypothetical validation examples."""
from pathlib import Path
import argparse,hashlib,json,shutil,zipfile
import win32com.client
from workbook_audit import modules
from check_embedded_sources import normalize
from deformation_delivery_contract import EXPECTED_DLLS, check_review_evidence
p=argparse.ArgumentParser();p.add_argument('--build',type=Path,required=True);p.add_argument('--core',type=Path,required=True);p.add_argument('--staging',type=Path,required=True);p.add_argument('--audit',type=Path,required=True);p.add_argument('--initialization',type=Path,required=True);p.add_argument('--ui',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--issues',type=Path);p.add_argument('--review',type=Path);p.add_argument('--release-note');a=p.parse_args()
root=Path(__file__).resolve().parents[1];out=a.out.resolve();out.mkdir(exist_ok=False)
for key in ['build','core','staging','audit','initialization','ui']:setattr(a,key,getattr(a,key).resolve())
for report in [a.build/'build.json',a.core/'report.json',a.staging/'report.json',a.audit,a.initialization/'report.json',a.ui/'report.json']:assert json.loads(report.read_bytes())['passed'],report
base_embedded=modules((a.build/'candidate.xlsm').read_bytes())
build_record=json.loads((a.build/'build.json').read_bytes());assert build_record['dll_sha256']==EXPECTED_DLLS
for name,digest in EXPECTED_DLLS.items():assert hashlib.sha256((a.build/name).read_bytes()).hexdigest()==digest,name
catalog=json.loads((root/'src/vba/modules.json').read_bytes());expected={v['file']:normalize((root/'src/vba'/v['file']).read_text(encoding='utf-8-sig')) for v in catalog}
product=out/'2DSoilFEM_1m_deformation_ready_c6000.xlsm';shutil.copy2(a.build/'candidate.xlsm',product)
for name in EXPECTED_DLLS:shutil.copy2(a.build/name,out/name)
evidence=out/'evidence';evidence.mkdir()
for name,origin in [('build.json',a.build/'build.json'),('core.json',a.core/'report.json'),('staging.json',a.staging/'report.json'),('compatibility.json',a.audit),('1m_initialization.json',a.initialization/'report.json'),('ui.json',a.ui/'report.json')]:shutil.copy2(origin,evidence/name)
if a.issues:
    for name in ['reference_integrity','stage_options','1m_full','1m_independent_loaded']:
        origin=a.issues.resolve()/(name+'.json');assert json.loads(origin.read_bytes())['passed'];shutil.copy2(origin,evidence/(name+'.json'))
if 'femjointhistoryreadfailure' in expected.get('FEMJointHistory.bas',''):
    assert a.review,'Reviewed history build requires --review evidence'
if a.review:
    for name in ['history_cancel','joint_consistency','rcm_policy','joint_matset']:
        origin=a.review.resolve()/(name+'.json');record=json.loads(origin.read_bytes())
        check_review_evidence(record,name,build_record['workbook_sha256'])
        shutil.copy2(origin,evidence/(name+'.json'))
examples=out/'examples';examples.mkdir();fixtures=out/'fixtures';fixtures.mkdir()
cases=[('k0_layers',a.staging),('birth_death_q8',a.staging),('plastic_cycle',a.core),('elastic_concrete',a.core)]
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
    for name,parent in cases:
        target=examples/(name+'.xlsm');shutil.copy2(parent/name/'case.xlsm',target)
        for dll in EXPECTED_DLLS:
            if not (examples/dll).exists():shutil.copy2(a.build/dll,examples/dll)
        fixture=json.loads((parent/name/'fixture.json').read_bytes());shutil.copy2(parent/name/'fixture.json',fixtures/(name+'.json'))
        w=app.Workbooks.Open(str(target),UpdateLinks=0)
        qa=w.VBProject.VBComponents('DeformationQA');w.VBProject.VBComponents.Remove(qa)
        # These examples use explicit node/element inputs. Remove unrelated 1m
        # generator geometry from the copied UI instead of presenting it as real.
        for sheet in ['形状入力','図形定義','SRM準備メッシュ']:
            ws=w.Worksheets(sheet);ws.Unprotect();ws.Cells.ClearContents()
            ws.Range('A1').Value2='仮定検証モデル：節点データ・要素データの直接入力。再メッシュしない。'
        ws=w.Worksheets.Add(Before=w.Worksheets(1));ws.Name='検証条件'
        notes=[['仮定検証モデル（実地盤ではない）',name],['較正状況','未較正・実測比較未実施。解析式との数値照合のみ。'],['変形理論','微小変形・平面ひずみ・定数E。大変形は含まない。'],['入力','節点データ・要素データ・材料データ・ステージを参照。元1mの地形とは別。'],['形状入力','直接入力の検証メッシュ。再メッシュしない。'],['物性','検証用仮定値。設計用の推奨値ではない。'],['全変位と基準差分','結果節点=全変位、施工変位=REFERENCE_Uからの差分。有効接続0の節点は除外。'],['強度・流れ則','DEFORMATION_MODE=1、FLOW_POLICY=INCONSISTENT。Fs=1。SRMは別実行。'],['仮定の詳細',json.dumps(fixture.get('oracle',{}),ensure_ascii=False)]]
        ws.Range('A1').GetResize(len(notes),2).Value2=tuple(map(tuple,notes));ws.Columns('A').ColumnWidth=30;ws.Columns('B').ColumnWidth=100;ws.Range('A1:B'+str(len(notes))).WrapText=True;ws.Range('A1:B'+str(len(notes))).Rows.AutoFit();ws.Range('A1:B1').Font.Bold=True
        app.Run("'"+w.Name+"'!FEMViewerMarkClean")
        ctl=app.VBE.CommandBars.FindControl(1,578)
        if ctl.Enabled:ctl.Execute()
        assert not app.VBE.CommandBars.FindControl(1,578).Enabled
        w.Save();w.Close(False)
        embedded=modules(target.read_bytes());assert all(embedded[k]==v for k,v in base_embedded.items()),name
        extras=set(embedded)-set(base_embedded)
        assert all(k.startswith('Sheet') and k.endswith('.cls') and embedded[k].strip() in {'','option explicit'} for k in extras),(name,extras)
        assert 'DeformationQA.bas' not in embedded
finally:
    for w in list(app.Workbooks):w.Close(False)
    app.Quit()
# Include evidence and source tools, not the large disposable Excel test folders.
shutil.copytree(root/'src',out/'src');shutil.copytree(root/'tests',out/'tests',ignore=shutil.ignore_patterns('__pycache__','tmp','results'))
shutil.copytree(root/'docs',out/'docs')
guide=(root/'docs/DEFORMATION_PRIORITIES_20261202.md').read_text(encoding='utf8').replace('verification/deformation_20261202/','evidence/').replace('initialization_1m.json','1m_initialization.json')
if a.issues:
    note=a.release_note or 'ISSUES87_89_20261203.md'
    assert Path(note).name==note and (root/'docs'/note).is_file()
    guide=f'# 修正内容と検証範囲\n\n[修正と最終版の検証](docs/{note})を参照してください。\n\n既定は従来のSRM経路（DEFORMATION_MODE=0）。元1mのc=6000kPaと物性・メッシュ・収束判定を保持します。examplesは仮定検証用です。\n'
(out/'説明と検証範囲.md').write_text(guide,encoding='utf8')
shutil.copy2(root/'LICENSE',out/'LICENSE')
(out/'README.txt').write_text('修正版1m.xlsmは再解析用入力です。この新ビルドでの1mフルSRM結果ではありません。材料11・12はSOIL・c=6000kPaを保持。既定DEFORMATION_MODE=0。\nexamplesは仮定した小モデルであり、実地盤の変位予測・物性較正ではありません。検証条件シート（Excelのシート再表示で開く）と説明文を参照してください。例の再解析はEXPORT_LOADを空欄に戻してください。\n',encoding='utf8')
files={v.relative_to(out).as_posix():hashlib.sha256(v.read_bytes()).hexdigest() for v in out.rglob('*') if v.is_file()}
(out/'checksums.json').write_text(json.dumps(files,ensure_ascii=False,indent=2),encoding='utf8')
archive=out.with_suffix('.zip')
with zipfile.ZipFile(archive,'x',zipfile.ZIP_DEFLATED,compresslevel=9) as z:
    for v in out.rglob('*'):
        if v.is_file():z.write(v,v.relative_to(out).as_posix())
print('PACKAGED',archive,hashlib.sha256(archive.read_bytes()).hexdigest(),flush=True)
