"""Package only verified phase-B 1m workbooks, sources and auditable evidence."""
from pathlib import Path
import argparse,hashlib,json,re,shutil,zipfile
from workbook_audit import modules
from check_embedded_sources import normalize

def digest(path):return hashlib.sha256(path.read_bytes()).hexdigest()

def manifest(folder):
    values={str(p.relative_to(folder)).replace('\\','/'):dict(bytes=p.stat().st_size,sha256=digest(p)) for p in sorted(folder.rglob('*')) if p.is_file() and p!=folder/'manifest.json'}
    (folder/'manifest.json').write_bytes(json.dumps(values,ensure_ascii=False,indent=2).encode())
    return values

def zip_verified(folder,target):
    files=manifest(folder)
    with zipfile.ZipFile(target,'w',zipfile.ZIP_DEFLATED,compresslevel=6) as archive:
        for p in sorted(folder.rglob('*')):
            if p.is_file():archive.write(p,p.relative_to(folder))
    with zipfile.ZipFile(target) as archive:
        assert archive.testzip() is None
        for name,meta in files.items():
            data=archive.read(name);assert len(data)==meta['bytes'] and hashlib.sha256(data).hexdigest()==meta['sha256'],name
    return dict(file=target.name,bytes=target.stat().st_size,sha256=digest(target),files=len(files)+1)

def main():
    p=argparse.ArgumentParser();p.add_argument('--artifacts',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    root=Path(__file__).resolve().parents[1];art=a.artifacts.resolve();out=a.out.resolve()
    build=json.loads((art/'final_build_v4/build.json').read_bytes());state=json.loads((art/'final_1m_v4/state.json').read_bytes())
    assert json.loads((art/'final_pipeline.json').read_text(encoding='utf-8-sig'))['status']=='completed_verified'
    assert state['status']=='completed_verified' and state['source_sha256']==build['workbook_sha256']
    reports={'1m':art/'final_1m_v4/verification.json','default_comparison':art/'final_1m_v4/default_comparison.json','compatibility':art/'final_build_v4/compatibility.json'}
    for name in ['ground','ground_mixed','core','staging','structure','joint','wet_k0']:reports[name]=art/('final_'+name+'_v4/report.json')
    for name in ['gravity','loaded','restart']:reports['independent_'+name]=art/('final_1m_v4/independent_'+name+'.json')
    assert all(json.loads(path.read_bytes())['passed'] for path in reports.values())
    expected=modules((art/'final_build_v4/candidate.xlsm').read_bytes());catalog=json.loads((root/'src/vba/modules.json').read_bytes())
    assert len(catalog)==build['registered_modules']
    for item in catalog:assert expected[item['file']]==normalize((root/'src/vba'/item['file']).read_text(encoding='utf-8-sig')),item
    for path in [art/'final_1m_v4/continuous/prepared_input.xlsm',art/'final_1m_v4/continuous/result.xlsm',art/'final_1m_v4/restart/result.xlsm']:
        code=modules(path.read_bytes());assert all(code[k]==v for k,v in expected.items()) and 'Construction1mQA.bas' not in code
        assert all(re.fullmatch(r'Sheet\d+\.cls',k) and not code[k] for k in code.keys()-expected.keys())
    out.mkdir(exist_ok=False);excel=out/'Excel';evidence=out/'Evidence';excel.mkdir();evidence.mkdir()
    shutil.copy2(art/'final_1m_v4/continuous/prepared_input.xlsm',excel/'2DSoilFEM_1m_Fs1_施工入力_20261203.xlsm')
    shutil.copy2(art/'final_1m_v4/continuous/result.xlsm',excel/'2DSoilFEM_1m_Fs1_施工結果_20261203.xlsm')
    for dll in (art/'final_build_v4').glob('*.dll'):
        assert digest(dll)==build['dll_sha256'][dll.name];shutil.copy2(dll,excel/dll.name)
    excel_note='''1m・Fs=1施工変形解析（2026-12-03）

施工入力と施工結果のExcel、3DLLを同じフォルダに置いて使用してください。
材料11・12 c=6000kPa、元の物性・メッシュ・拘束・収束判定を保持しました。
仮定施工：自重→変位基準→材料12上面90mへ10kPa（900kN/m）載荷。
「結果節点」は自重を含む全変位です。施工変形は「施工変位」の基準からの差分を参照してください。
図の施工変位表示はVIEW_DEFORMATION_REFERENCE=1で選択します。
地盤剛性・接合履歴の新しい選択肢はこの1mケースではOFFです。
構造弾性化とE=25GPaのケースは別の仮定比較で、元入力へ自動適用していません。
実施工・試験・観測データによる較正は未実施。小変形の解析です。
使い方・適用範囲・検証記録はEvidenceのdocsとreportsを参照してください。
'''
    (excel/'README.txt').write_text(excel_note,encoding='utf-8-sig')
    for name,path in reports.items():
        target=evidence/'reports'/(name+'.json');target.parent.mkdir(exist_ok=True);shutil.copy2(path,target)
    for relative in ['src','tests','docs']:
        source=root/relative;target=evidence/relative
        for path in source.rglob('*'):
            if path.is_file() and '__pycache__' not in path.parts and path.suffix.lower() not in ['.xlsm','.xlsx','.zip','.dll','.pyc'] and not any(x in path.relative_to(source).parts for x in ['tmp','results']):
                dest=target/path.relative_to(source);dest.parent.mkdir(parents=True,exist_ok=True);shutil.copy2(path,dest)
    for name in ['LICENSE','NOTICE','README.md']:
        if (root/name).exists():shutil.copy2(root/name,evidence/name)
    # Preserve the exact compiled source for provenance; production input is above.
    source=evidence/'source';source.mkdir();shutil.copy2(art/'final_build_v4/candidate.xlsm',source/'compiled_source_audit.xlsm');shutil.copy2(art/'final_build_v4/build.json',source/'build.json')
    for relative in ['final_1m_v4','final_ground_v4','final_ground_mixed_v4','final_core_v4','final_staging_v4','final_structure_v4','final_joint_v4','final_wet_k0_v4']:
        source=art/relative;target=evidence/'runs'/relative
        for path in source.rglob('*'):
            if path.is_file() and path.suffix.lower() not in ['.xlsm','.xlsx','.dll','.pyc']:
                dest=target/path.relative_to(source);dest.parent.mkdir(parents=True,exist_ok=True);shutil.copy2(path,dest)
    material=evidence/'material_comparison';material.mkdir()
    shutil.copy2(art/'material_comparison_verified.json',material/'comparison.json')
    for relative in ['material_same_e_1m_v2','material_concrete_e_1m_v2']:
        for name in ['assumptions.json','verification.json','state.json','independent_gravity.json','independent_loaded.json','independent_restart.json']:
            path=art/relative/name
            if path.exists():dest=material/relative/name;dest.parent.mkdir(exist_ok=True);shutil.copy2(path,dest)
    (evidence/'README.txt').write_text(excel_note+'\nsource/compiled_source_audit.xlsm はVBAビルド照合用です。施工解析はExcel配下の施工入力を使用してください。\n各SHA・元入力・仮定・連続計算と再開の全節点/積分点の照合はreports/runsを参照。\n',encoding='utf-8-sig')
    report=dict(passed=True,build_sha256=build['workbook_sha256'],archives=[zip_verified(excel,out/'2DSoilFEM_1m_Fs1_Excel_20261203.zip'),zip_verified(evidence,out/'2DSoilFEM_StageB_Evidence_20261203.zip')])
    (out/'delivery.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print(json.dumps(report),flush=True)

if __name__=='__main__':main()
