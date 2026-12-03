"""Issue87: mutate real ZIP bytes and rebuild its internal checksums."""
from pathlib import Path
import argparse,hashlib,json,os,subprocess,sys,zipfile
from deformation_delivery_contract import EXPECTED_DLLS,REQUIRED_EXAMPLES

def main():
    p=argparse.ArgumentParser();p.add_argument('--archive',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--old-checker',type=Path);a=p.parse_args()
    root=Path(__file__).resolve().parents[1];out=a.out.resolve();out.mkdir(exist_ok=False)
    with zipfile.ZipFile(a.archive) as z:original={n:z.read(n) for n in z.namelist() if n!='checksums.json'}
    sha=lambda b:hashlib.sha256(b).hexdigest();before=sha(a.archive.read_bytes());records=[]
    def execute(name,data,should_pass,old_accepts=None):
        path=out/(name+'.zip');manifest={k:sha(v) for k,v in data.items()}
        with zipfile.ZipFile(path,'x',zipfile.ZIP_DEFLATED,compresslevel=1) as z:
            for key,value in data.items():z.writestr(key,value)
            z.writestr('checksums.json',json.dumps(manifest).encode())
        env=dict(os.environ,PYTHONPATH=str(root/'tests'),PYTHONIOENCODING='utf-8')
        def run(checker,label):
            r=subprocess.run([sys.executable,str(checker),str(path),'--out',str(out/(name+'_'+label+'.json'))],env=env,capture_output=True,text=True,encoding='utf-8')
            (out/(name+'_'+label+'.log')).write_text(r.stdout+r.stderr,encoding='utf-8');return r.returncode==0
        accepted=run(root/'tests/check_deformation_delivery.py','fixed');assert accepted==should_pass,(name,accepted)
        previous=None
        if a.old_checker and old_accepts is not None:
            previous=run(a.old_checker.resolve(),'old');assert previous==old_accepts,(name,previous,old_accepts)
        records.append(dict(case=name,fixed_accepted=accepted,expected_acceptance=should_pass,old_accepted=previous));print(name,'PASS' if accepted else 'REJECTED',flush=True)
    execute('normal',original,True,True)
    dllpaths={prefix+n for n in EXPECTED_DLLS for prefix in ['', 'examples/']}
    data={k:v for k,v in original.items() if k not in dllpaths};build=json.loads(data['evidence/build.json']);build['dll_sha256']={};data['evidence/build.json']=json.dumps(build).encode();execute('missing_all_dlls_and_record',data,False,True)
    data=original.copy();build=json.loads(data['evidence/build.json'])
    for name in EXPECTED_DLLS:
        replacement=('different operator '+name).encode()
        for prefix in ['', 'examples/']:data[prefix+name]=replacement
        build['dll_sha256'][name]=sha(replacement)
    data['evidence/build.json']=json.dumps(build).encode();execute('replaced_dlls_and_record',data,False,True)
    execute('missing_all_examples',{k:v for k,v in original.items() if k not in REQUIRED_EXAMPLES},False,True)
    first=next(iter(EXPECTED_DLLS))
    execute('missing_root_dll',{k:v for k,v in original.items() if k!=first},False,False)
    execute('missing_example_dll',{k:v for k,v in original.items() if k!='examples/'+first},False,False)
    data={k:v for k,v in original.items() if k not in {first,'examples/'+first}};build=json.loads(data['evidence/build.json']);del build['dll_sha256'][first];data['evidence/build.json']=json.dumps(build).encode();execute('missing_pair_and_record',data,False,True)
    data=original.copy();data[first]=b'changed bytes with original build record';execute('changed_bytes_only',data,False,False)
    review=['history_cancel','joint_consistency','rcm_policy','joint_matset']
    review_paths={'evidence/'+label+'.json' for label in review}
    if review_paths<=set(original):
        execute('missing_review_evidence',{k:v for k,v in original.items() if k not in review_paths},False)
        for label in review:
            data=original.copy();key='evidence/'+label+'.json';record=json.loads(data[key]);record['records']=[]
            data[key]=json.dumps(record).encode();execute('empty_review_'+label,data,False)
    assert sha(a.archive.read_bytes())==before
    report=dict(passed=True,issue=87,source_archive_sha256=before,records=records,scope='Actual full checker processes; internally self-consistent corrupt ZIPs; no Excel rerun or solver-parameter changes.')
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode())

if __name__=='__main__':main()
