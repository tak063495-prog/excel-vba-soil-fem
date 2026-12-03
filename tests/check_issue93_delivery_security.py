"""Real archive mutations, fresh checksums, full old/new checker processes."""
from pathlib import Path
import argparse, copy, hashlib, json, os, subprocess, sys, zipfile
from workbook_audit import modules


def main():
    p=argparse.ArgumentParser()
    p.add_argument('--archive',type=Path,required=True)
    p.add_argument('--out',type=Path,required=True)
    p.add_argument('--old-checker',type=Path)
    p.add_argument('--legacy64',type=Path)
    p.add_argument('--legacy61',type=Path)
    p.add_argument('--old-legacy-checker',type=Path)
    a=p.parse_args();root=Path(__file__).resolve().parents[1]
    out=a.out.resolve();out.mkdir(exist_ok=False)
    digest=lambda data:hashlib.sha256(data).hexdigest()
    original_digest=digest(a.archive.read_bytes())
    def load(path):
        with zipfile.ZipFile(path) as z:return {n:z.read(n) for n in z.namelist() if n!='checksums.json'}
    records=[]
    def execute(name,payload,expected,old_expected=None,legacy=False):
        path=out/(name+'.zip')
        with zipfile.ZipFile(path,'x',zipfile.ZIP_DEFLATED,compresslevel=1) as z:
            for n,data in payload.items():z.writestr(n,data)
            z.writestr('checksums.json',json.dumps({n:digest(data) for n,data in payload.items()}).encode())
        def run(checker,label):
            result=subprocess.run([sys.executable,str(checker),str(path)],
                env=dict(os.environ,PYTHONPATH=str(root/'tests'),PYTHONIOENCODING='utf-8'),
                capture_output=True,text=True,encoding='utf-8') if not legacy else subprocess.run(
                    [sys.executable,str(checker),str(path),'--out',str(out/(name+'_'+label+'.json'))],
                    env=dict(os.environ,PYTHONPATH=str(root/'tests'),PYTHONIOENCODING='utf-8'),
                    capture_output=True,text=True,encoding='utf-8')
            (out/(name+'_'+label+'.log')).write_text(result.stdout+result.stderr,encoding='utf-8')
            return result.returncode==0
        checker=root/'tests'/('check_deformation_delivery.py' if legacy else 'check_resume_cleanup_delivery.py')
        accepted=run(checker,'fixed');assert accepted is expected,(name,accepted)
        old=a.old_legacy_checker if legacy else a.old_checker
        old_accepted=None
        if old and old_expected is not None:
            old_accepted=run(old.resolve(),'old');assert old_accepted is old_expected,(name,old_accepted,old_expected)
        records.append(dict(case=name,fixed_accepted=accepted,expected=expected,old_accepted=old_accepted,legacy=legacy))
        print(name,'ACCEPTED' if accepted else 'REJECTED',flush=True)
    def catalog(payload):return json.loads(payload['src/vba/modules.json'])
    def store(payload,rows):payload['src/vba/modules.json']=json.dumps(rows).encode()
    target='FEMFixedStressResults.bas';other='FEMFixedStress.bas'
    def duplicate(payload,field=None):
        rows=catalog(payload);i=next(i for i,r in enumerate(rows) if r['file']==target)
        replacement=next(r for r in rows if r['file']==other)
        if field:rows[i][field]=replacement[field]
        else:rows[i]=replacement.copy()
        if field!='name':payload.pop('src/vba/'+target)
        store(payload,rows)
    def substitute(payload,book):
        rows=catalog(payload);expected={r['file'] for r in rows};embedded=modules(payload[book])
        source=next(n for n in sorted(embedded) if n.endswith('.cls') and n not in expected)
        i=next(i for i,r in enumerate(rows) if r['file']==target)
        rows[i]=dict(name=Path(source).stem,file=source,type=100)
        payload.pop('src/vba/'+target);payload['src/vba/'+source]=embedded[source].encode()
        store(payload,rows)
    def mutate_report(payload,label,modify):
        key='evidence/'+label+'.json';data=json.loads(payload[key]);modify(data);payload[key]=json.dumps(data).encode()
    original=load(a.archive)
    execute('normal',original,True,True)
    rows=catalog(original)
    data=original.copy();store(data,list(reversed(rows)));execute('catalog_reordered',data,True,True)
    data=original.copy();rows2=copy.deepcopy(rows)
    for r in rows2:r.setdefault('type',1)
    store(data,rows2);execute('explicit_standard_module_type',data,True,True)
    for name,field in [('issue93_duplicate_row',None),('duplicate_file','file'),('duplicate_name','name')]:
        data=original.copy();duplicate(data,field);execute(name,data,False,True)
    data=original.copy();substitute(data,'修正版1m.xlsm');execute('unique_unregistered_substitution',data,False,True)
    data=original.copy();rows2=copy.deepcopy(rows);rows2[1]['type']=100;store(data,rows2);execute('registration_type_changed',data,False,True)
    data=original.copy();data['src/vba/Unexpected.bas']=b'Option Explicit\r\n';execute('unregistered_extra_source',data,False,True)
    data=original.copy();data.pop('src/vba/'+target);execute('source_missing_honest_catalog',data,False,False)
    for label in ['core','staging','wet_k0']:
        data=original.copy();mutate_report(data,label,lambda d:d.__setitem__('records',[d['records'][0]]*len(d['records'])))
        execute('duplicated_cases_'+label,data,False,True)
    def falsify_rejection(d):
        row=next(r for r in d['records'] if r['case'].startswith('reject_'))
        row['state'][0:2]=[True,'PASS']
    data=original.copy();mutate_report(data,'wet_k0',falsify_rejection);execute('rejection_falsely_passed',data,False,True)
    for count,path in [(64,a.legacy64),(61,a.legacy61)]:
        if not path:continue
        payload=load(path);execute('legacy'+str(count)+'_normal',payload,True,True,True)
        data=payload.copy();substitute(data,'2DSoilFEM_1m_deformation_ready_c6000.xlsm')
        execute('legacy'+str(count)+'_unique_substitution',data,False,True,True)
    assert digest(a.archive.read_bytes())==original_digest
    report=dict(passed=True,issue=93,source_archive_sha256=original_digest,records=records,
                scope='Full offline checkers against actual ZIP bytes; refreshed internal checksums; original XLSM, DLLs and physical/solver settings untouched; no Excel reanalysis.')
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode())


if __name__=='__main__':main()
