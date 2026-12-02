"""Package audited Excel results separately from raw checkpoints and regression evidence."""
from pathlib import Path
import argparse,hashlib,json,re,shutil,zipfile
from workbook_audit import modules
from check_embedded_sources import normalize

def digest(data):return hashlib.sha256(data).hexdigest()

def archive(folder,target):
    entries={p.relative_to(folder).as_posix():p for p in folder.rglob('*') if p.is_file()}
    manifest={name:dict(bytes=p.stat().st_size,sha256=digest(p.read_bytes())) for name,p in entries.items()}
    (folder/'manifest.json').write_bytes(json.dumps(manifest,ensure_ascii=False,indent=2).encode())
    entries['manifest.json']=folder/'manifest.json'
    with zipfile.ZipFile(target,'w',zipfile.ZIP_DEFLATED,compresslevel=6) as z:
        for name,p in sorted(entries.items()):z.write(p,name)
    with zipfile.ZipFile(target) as z:
        assert z.testzip() is None
        assert set(z.namelist())==set(entries)
        for name,record in manifest.items():assert digest(z.read(name))==record['sha256'],name
    return dict(path=str(target),bytes=target.stat().st_size,sha256=digest(target.read_bytes()))

def main():
    p=argparse.ArgumentParser();p.add_argument('--artifacts',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    root=Path(__file__).resolve().parents[1];art=a.artifacts.resolve();out=a.out.resolve()
    run=art/'main_1m_v2';build=art/'restart_build_v2'
    reports={
        'build.json':build/'build.json','compatibility.json':build/'compatibility.json',
        'verification.json':run/'verification.json',
        **{n:run/n for n in ['independent_gravity.json','independent_loaded.json','independent_restart.json']},
        'small_vba.json':art/'restart_small_v2/report.json','small_native.json':art/'restart_small_native_v2/report.json',
        'core.json':art/'core_v1/report.json','staging.json':art/'staging_v1/report.json'}
    for name,path in reports.items():assert json.loads(path.read_bytes())['passed'],name
    expected=modules((build/'candidate.xlsm').read_bytes())
    for item in json.loads((root/'src/vba/modules.json').read_bytes()):
        assert normalize((root/'src/vba'/item['file']).read_text(encoding='utf-8-sig'))==expected[item['file']],item['file']
    for path in [run/'continuous/prepared_input.xlsm',run/'continuous/result.xlsm',run/'restart/result.xlsm']:
        actual=modules(path.read_bytes())
        assert all(actual.get(k)==v for k,v in expected.items()),path
        # Creating result worksheets adds empty Excel document modules.
        assert all(re.fullmatch(r'Sheet\d+\.cls',k) and not actual[k] for k in actual.keys()-expected.keys()),path
        assert 'Construction1mQA.bas' not in actual,path
    out.mkdir(exist_ok=False);books=out/'Excel';books.mkdir();evidence=out/'Evidence';evidence.mkdir()
    shutil.copy2(run/'continuous/prepared_input.xlsm',books/'2DSoilFEM_1m_Fs1_construction_input.xlsm')
    shutil.copy2(run/'continuous/result.xlsm',books/'2DSoilFEM_1m_Fs1_construction_result.xlsm')
    for dll in build.glob('*.dll'):shutil.copy2(dll,books/dll.name)
    text='''1m・Fs=1施工変形検証（2026-12-02）
材料11・12のc=6000kPaと元のメッシュ・境界条件・収束判定を保持。
自重→変位基準→材料12最上面90mへの仮定q=10kPa載荷。
inputは再実行用、resultは全工程の保存結果。3DLLはブックと同じフォルダーに置く。
元SRM結果は変更していない。実施工履歴・実測変位による較正は未実施。
保存再開比較はEvidence ZIPのverification.jsonと独立釣合い記録を参照。
チェックポイント利用時はEvidence ZIPを展開し、入力ブックのEXPORT_LOADを
checkpoints/continuous/stg02_REFERENCE_Uの絶対パスへ設定して再開する。
旧形式で接線ファイルを持たない変形チェックポイントは再開できない。
'''
    (books/'README.txt').write_bytes(text.encode('utf-8-sig'))
    for name,path in reports.items():shutil.copy2(path,evidence/name)
    for name in ['state.json','assumptions.json']:shutil.copy2(run/name,evidence/name)
    (evidence/'DETAILS.md').write_bytes((root/'docs/DEFORMATION_1M_RESTART_20261202.md').read_bytes().replace(b'verification/deformation_1m_20261202/',b''))
    shutil.copytree(root/'src/vba',evidence/'src/vba')
    for name in ['continuous','restart']:
        shutil.copytree(run/name/'construction_1m_out',evidence/'checkpoints'/name)
        for file in ['nodes.csv','construction.csv','stages.csv']:
            shutil.copy2(run/name/file,evidence/'checkpoints'/name/file)
    packages=[archive(books,out/'2DSoilFEM_1m_Fs1_Excel_20261202.zip'),archive(evidence,out/'2DSoilFEM_1m_Fs1_Evidence_20261202.zip')]
    result=dict(passed=True,build='20261202_DEFORMATION_RESTART_02',base_main_commit='8dc51c01ac62da82093f49e550d275453e94fbbe',packages=packages)
    (out/'delivery.json').write_bytes(json.dumps(result,ensure_ascii=False,indent=2).encode())
    print(json.dumps(result,ensure_ascii=True),flush=True)

if __name__=='__main__':main()
