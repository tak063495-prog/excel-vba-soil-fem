"""Audit opt-in build against untouched 1m input and git baseline; no solve."""
from pathlib import Path
import argparse,json,re,subprocess
from workbook_audit import input_cells,constants,sha
p=argparse.ArgumentParser();p.add_argument('--original',type=Path,required=True);p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--baseline',default='d6f4011e351c53e0aeefd0b882d0395e54817e51');a=p.parse_args()
root=Path(__file__).resolve().parents[1]
a1,b1=input_cells(a.original.read_bytes()),input_cells(a.book.read_bytes());changes={}
for sheet in a1:
    delta={k:(a1[sheet].get(k),b1[sheet].get(k)) for k in set(a1[sheet])|set(b1[sheet]) if a1[sheet].get(k)!=b1[sheet].get(k)}
    if delta:changes[sheet]=delta
base_catalog=json.loads(subprocess.check_output(['git','show',a.baseline+':src/vba/modules.json'],cwd=root))
baseline={v['file']:subprocess.check_output(['git','show',a.baseline+':src/vba/'+v['file']],cwd=root).decode('utf-8-sig').replace('\r\n','\n') for v in base_catalog if v['file'].endswith('.bas')}
current={v.name:v.read_text(encoding='utf-8-sig') for v in (root/'src/vba').glob('*.bas')}
assert constants(baseline)==constants(current)
pattern=r'(?ims)^\s*(?:public |private )?type\s+.*?^\s*end type\s*$'
for name,code in baseline.items():assert re.findall(pattern,code)==re.findall(pattern,current[name]),name
physical=['形状入力','図形定義','節点データ','要素データ','材料データ','載荷','ステージ','接合','水条件','メッシュ設定','SRM準備メッシュ']
for name in physical:
    delta=changes.get(name,{})
    if name=='材料データ':
        assert set(delta)<=set(['N1','O8','P8','P4']),delta
    elif name=='メッシュ設定':
        assert all((k=='E29') or (k not in a1[name] and re.fullmatch(r'[BCEFG](5[0-9]|6[01])',k)) for k in delta),delta
    else:assert not delta,(name,delta)
assert set(changes)<=set(['材料データ','メッシュ設定','設定','解析設定','出力・表示','高速化設定','詳細設定'])
assert sha(a.original.read_bytes())=='7b1edad680132e603b0075258e393efe41fb7ccb2547d3d519dd6076383c5973'
expected={'soilfem_band_fast_x64.dll':'5608e5b3c895162fbbb57b5ed4722e17e8c936a28d70679f02526658720d151f','soilfem_native_x64.dll':'e4d1fcfd8329523c0504b477db6893b70d03dbd6075d88ac3e5052f87d2c3050','soilfem_sparse_x64.dll':'41188a4f7718abb45a173d20d2f658625059652427c2f8b6b0f271226527cc25'}
dlls={v.name:sha(v.read_bytes()) for v in a.book.parent.glob('*.dll')};assert dlls==expected,dlls
report=dict(passed=True,baseline_commit=a.baseline,original_sha256=sha(a.original.read_bytes()),workbook_sha256=sha(a.book.read_bytes()),physical_data_preserved=True,physical_sheets_checked=physical,allowed_ui_migration="material header/help labels only; mesh option cells appended plus E29 help label",existing_numerical_constants_unchanged=True,existing_udt_layouts_unchanged=True,settings_sheet_changes=changes,dlls=dlls)
a.out.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8')
print('PASS: physical input sheets, existing numerical constants, UDT layouts, and 3DLLs preserved; option-sheet changes:',list(changes))
