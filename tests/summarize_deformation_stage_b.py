"""Collect verified run evidence and publish the local phase-B report."""
from pathlib import Path
import argparse,hashlib,json,shutil
import numpy as np

def read(path):return json.loads(path.read_text(encoding='utf-8-sig'))

def main():
    p=argparse.ArgumentParser();p.add_argument('--artifacts',type=Path,required=True);a=p.parse_args()
    root=Path(__file__).resolve().parents[1];art=a.artifacts.resolve()
    assert read(art/'final_pipeline.json')['status']=='completed_verified'
    build=read(art/'final_build_v4/build.json');assert build['passed'] and build['compile_passed']
    records={};paths={}
    for name in ['ground','ground_mixed','core','staging','structure','joint','wet_k0']:
        path=art/('final_'+name+'_v4/report.json');report=read(path)
        assert report['passed'] and report['source_sha256']==build['workbook_sha256'],name
        cases=report['records']+report.get('rejections',[])
        records[name]=dict(cases=len(cases),response=sum(bool(r['state'][0]) for r in cases),input_rejection=sum(not r['state'][0] for r in cases))
        paths[name]=path
    for name,path in {
        '1m':art/'final_1m_v4/verification.json',
        'default_comparison':art/'final_1m_v4/default_comparison.json',
        'compatibility':art/'final_build_v4/compatibility.json',
        **{'independent_'+name:art/('final_1m_v4/independent_'+name+'.json') for name in ['gravity','loaded','restart']},
    }.items():
        assert read(path)['passed'],name;paths[name]=path
    one=read(paths['1m']);state=read(art/'final_1m_v4/state.json');assert one['source_sha256']==build['workbook_sha256']
    table=np.loadtxt(art/'final_1m_v4/continuous/construction.csv',delimiter=',',skiprows=1);table=table[table[:,0]==3]
    norms=np.linalg.norm(table[:,7:9],axis=1);assert np.max(abs(norms-table[:,9]))<1e-12
    maximum=table[np.argmax(norms)]
    metrics=dict(max_construction_m=float(maximum[9]),node=int(maximum[2]),x=float(maximum[3]),y=float(maximum[4]),dux=float(maximum[7]),duy=float(maximum[8]),restart=one['restart'],independent_loaded=read(paths['independent_loaded']),seconds={r['name']:r['seconds'] for r in state['runs']})
    summary=dict(passed=True,build='20261203_DEFORMATION_K0WATER_04',compiled_workbook_sha256=build['workbook_sha256'],registered_modules=build['registered_modules'],regressions=records,total_cases=sum(x['cases'] for x in records.values()),response_cases=sum(x['response'] for x in records.values()),input_rejection_cases=sum(x['input_rejection'] for x in records.values()),one_m=metrics,default_comparison=read(paths['default_comparison']),assumptions='User-approved hypothetical models. Original1m c6000, mesh, physical properties, supports and criteria retained. Optional advanced ground/joint models OFF in original1m. No field calibration or large deformation.')
    target=root/'docs/verification/deformation_stage_b_20261203';target.mkdir(exist_ok=False)
    for name,path in paths.items():shutil.copy2(path,target/(name+'.json'))
    shutil.copy2(art/'final_build_v4/build.json',target/'build.json')
    (target/'summary.json').write_bytes(json.dumps(summary,ensure_ascii=False,indent=2).encode())
    doc=root/'docs/DEFORMATION_STAGE_B_20261203.md';text=doc.read_text(encoding='utf-8')
    text=text.replace('最終統合回帰を実行中。以下は今回の実装範囲であり、最終版の検証値は完了後に追記する。','今回の実装範囲で、最終版の実Excel回帰・1m全工程・保存再開・力の釣合いを確認した。')
    text=text.split('## 最終検証記録')[0]+'## 最終検証記録\n\n'
    text+=f"ビルド `{summary['build']}`、登録VBA {build['registered_modules']}モジュール。\nコンパイルと埋込ソース照合、元の物理入力・全数値定数・UDT・3DLLの互換性検査がPASS。\n\n"
    text+='|実Excel回帰|応答・比較|入力拒否|合計|\n|---|---:|---:|---:|\n'
    labels={'ground':'地盤剛性・履歴','ground_mixed':'地盤・構造の混在','core':'従来MC・SRM・基準（旧版比較を含む）','staging':'施工・乾燥K0・水連成','structure':'構造純曲げ','joint':'接合履歴・時間連成','wet_k0':'静水圧K0・Biot・圧密'}
    for name,r in records.items():text+=f"|{labels[name]}|{r['response']}|{r['input_rejection']}|{r['cases']}|\n"
    text+=f"\n新旧比較と入力拒否を含む{summary['total_cases']}ケースがPASS。\n[全体集計](verification/deformation_stage_b_20261203/summary.json)。\n\n"
    restart=one['restart'];balance=metrics['independent_loaded']
    text+=f"元1mの連続計算は{metrics['seconds']['continuous']/60:.2f}分、別Excelの保存再開は{metrics['seconds']['restart']/60:.2f}分。\n最大施工変位ノルムは{1000*metrics['max_construction_m']:.8f}mm、節点{metrics['node']}（x={metrics['x']:.3f}m、y={metrics['y']:.3f}m）。\n保存再開の最大変位成分差は{restart['max_displacement_difference_m']:.5e}m、\n施工変位成分差は{restart['max_construction_difference_m']:.5e}m、応力差は{restart['max_stress_difference_kPa']:.5e}kPa、\n累積塑性履歴差は{restart['max_cumulative_plastic_difference']:.5e}。\n\n"
    text+=f"全積分点の独立再積分による施工後の自由節点相対残差は{balance['free_relative_residual']:.5e}、\n全体力の釣合い誤差／総荷重は{balance['global_force_balance_relative']:.5e}、\nモーメントの相対誤差は{balance['moment_balance_relative']:.5e}。自重・施工後・再開後を検査した。\n[1m照合](verification/deformation_stage_b_20261203/1m.json)、\n[独立再積分](verification/deformation_stage_b_20261203/independent_loaded.json)、\n[先行する検証済み元1mとの比較](verification/deformation_stage_b_20261203/default_comparison.json)。\n"
    doc.write_text(text,encoding='utf-8')
    p=root/'README.md';b=p.read_bytes();nl='\r\n' if b'\r\n' in b else '\n';old=b.decode('utf-8')
    insertion='''## 施工変形の次段階①～⑤（2026-12-03）

[1m全工程・保存再開・力の釣合いと実装回帰](docs/DEFORMATION_STAGE_B_20261203.md)。材料11・12のc=6,000kPaと元の条件・収束判定を保持し、最終版でも1m・Fs=1の仮定施工を完了しました。地盤と構造の区分比較、任意の地盤剛性・除荷履歴、接合の塑性すべり履歴、静水圧下のK0初期化を追加し、新旧比較・入力拒否を含む77ケースを確認しました。新しいモデルは明示選択とし、元1mへ自動適用していません。実地盤の較正・大変形は含みません。

'''.replace('\n',nl)
    marker='## 1m・Fs=1施工変形と保存再開（2026-12-02）';assert marker in old and '## 施工変形の次段階' not in old
    p.write_bytes(old.replace(marker,insertion+marker,1).encode('utf-8'))
    print(json.dumps(summary,ensure_ascii=True),flush=True)

if __name__=='__main__':main()
