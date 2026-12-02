"""Verify the frozen issues80-82 delivery without running Excel or a full1m solve."""
from pathlib import Path
import hashlib,json,re,zipfile
from workbook_audit import modules,input_cells
from check_embedded_sources import normalize
ROOT=Path(__file__).resolve().parents[1]
sha=lambda b:hashlib.sha256(b).hexdigest()
e=json.loads((ROOT/'docs/verification/issues80_82_20261130.json').read_bytes());archive=ROOT/e['archive']
assert archive.stat().st_size==e['archive_bytes'] and sha(archive.read_bytes())==e['archive_sha256']
with zipfile.ZipFile(archive) as z:
 assert z.testzip() is None
 read=lambda n:z.read(e['archive_root']+'/'+n)
 obj=lambda n:json.loads(read(n))
 for n,d in obj('file_hashes.json').items():assert sha(read(n))==d,n
 book=read('2DSoilFEM_1m_issues80_82_c6000.xlsm');assert sha(book)==e['workbook_sha256']
 code=modules(book);assert len(code)==108
 # Frozen release: the full ZIP hash was checked above. Compare archived sources,
 # rather than requiring later feature additions to match this historical build.
 catalog=json.loads(read('src/vba/modules.json'));assert len(catalog)==60
 for item in catalog:
  name=item['file'];b=read('src/vba/'+name)
  assert normalize(b.decode('utf-8-sig'))==code[name],name
 assert not any(re.search(r'(?mi)^\s*(public |private )?(sub|function) (qa\w*|issue80probe|issue81probe)',v) for v in code.values())
 assert '20261130_ISSUES80_82_FIX_01' in code['FEMCore.bas']
 for n,d in e['dll_sha256'].items():assert sha(read(n))==d
 for n,d in e['reports'].items():
  b=read('verification/'+n);assert sha(b)==d and b==(ROOT/'docs/verification/issues80_82_20261130'/n).read_bytes()
 build=obj('verification/build.json');assert build['passed'] and build['compile_passed'] and build['input_cells_identical']==710691 and build['existing_nonversion_constants_identical']
 before=obj('verification/before.json');after=obj('verification/after.json');assert before['passed'] and before['expect_bugs'] and after['passed'] and not after['expect_bugs']
 assert len(after['issue80'])==30 and all(r['result'][0]==r['result'][1] and r['result'][2]==-2147218405 for r in after['issue80'])
 assert all(r['result'][1]>r['result'][0] for r in before['issue80'])
 assert after['issue80_valid_resume_after_rejections'][:4]==['PASS',0,1,1]
 assert len(after['issue81'])==27 and len(after['issue82'])==7
 assert all(r['identical_to_cold'] for r in after['issue82'] if 'warm_scale' in r)
 alias=obj('verification/alias_comparison.json');assert alias['passed'] and len(alias['records'])==4
 assert all(r['passed'] and r['displacement_difference']==0 and r['stress_difference']==0 for r in alias['records'])
 regressions=obj('verification/regressions.json');assert regressions['passed'] and len(regressions['records'])==11 and all(r['passed'] for r in regressions['records'])
 for n in ['protected_ui','input1m','initialize1m']:assert obj('verification/'+n+'.json')['passed']
 assert obj('verification/mesh_quality.json')['large_delaunay']=='PASS|nodes=2501|triangles=4800|area=600'
 assert not e['full_1m_srm_rerun']
 with zipfile.ZipFile(ROOT/'delivery/2DSoilFEM_1m_PR68_integrated_c6000_20261130.zip') as old:
  name=next(n for n in old.namelist() if n.endswith('/2DSoilFEM_1m_PR68_integrated_c6000.xlsm'));previous=old.read(name)
 assert sha(previous)==build['source_sha256']=='055d72c60d4bfe2e994dd0fb496d9cd41196dad1c92f03d5657b68aace217d6e'
 assert input_cells(previous)==input_cells(book)
 for name,source in modules(previous).items():
  for line in source.splitlines():
   if re.match(r'\s*(public |private )?const ',line,re.I) and 'fem_build_stamp' not in line.lower():assert line in code[name].splitlines(),(name,line)
print('PASS: issues80-82 before/after regressions; archived60 sources;108 embedded;710691 input cells/constants preserved; unchanged DLLs; no full1m SRM claimed')
