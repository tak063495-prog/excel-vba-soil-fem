"""Reviewed requirements outside the archive under audit (issues #87/#85)."""
import hashlib,json

# Frozen native operators used by the independently verified c6000 baseline.
# Changes require an explicit new binary review and numerical regression.
EXPECTED_DLLS={
    'soilfem_band_fast_x64.dll':'5608e5b3c895162fbbb57b5ed4722e17e8c936a28d70679f02526658720d151f',
    'soilfem_native_x64.dll':'e4d1fcfd8329523c0504b477db6893b70d03dbd6075d88ac3e5052f87d2c3050',
    'soilfem_sparse_x64.dll':'41188a4f7718abb45a173d20d2f658625059652427c2f8b6b0f271226527cc25',
}
REQUIRED_EXAMPLES=tuple('examples/'+s+'.xlsm' for s in ['k0_layers','birth_death_q8','plastic_cycle','elastic_concrete'])

# Canonical (name, file, type) registrations from the reviewed 61/64-module
# releases. Keep this authority outside the archive being checked. Missing
# type means standard module (1), as in the original FEMRestartNumerics row.
EXPECTED_CATALOGS={
    61:'326c3ef298a8a838600840b0f011d3728b8ca2606db1eb3e549940826fbb6a16',
    64:'1cd58e484ff0ac5d6d032d69bfb4a47ea1aa0531e5226fc2b0c1b9b0dbd7217b',
}

def check_source_catalog(z, allowed_counts=(61,64)):
    catalog=json.loads(z.read('src/vba/modules.json'))
    assert isinstance(catalog,list) and len(catalog) in allowed_counts,'Unsupported VBA catalog'
    rows=[]
    for item in catalog:
        assert isinstance(item,dict) and set(item) in ({'name','file'},{'name','file','type'}),'Invalid VBA catalog row'
        name,file,kind=item['name'],item['file'],item.get('type',1)
        assert isinstance(name,str) and isinstance(file,str) and type(kind) is int,'Invalid VBA registration types'
        rows.append((name,file,kind))
    assert len({r[0] for r in rows})==len(rows),'Duplicate VBA module name'
    assert len({r[1] for r in rows})==len(rows),'Duplicate VBA source file'
    digest=hashlib.sha256(json.dumps(sorted(rows),separators=(',',':')).encode()).hexdigest()
    assert digest==EXPECTED_CATALOGS[len(rows)],'VBA catalog differs from reviewed registrations'
    expected={'src/vba/'+r[1] for r in rows}|{'src/vba/modules.json'}
    actual={n for n in z.namelist() if n.startswith('src/vba/')}
    assert actual==expected,'Missing or unexpected VBA source payload'
    return catalog

def check_required_payload(z):
    names=set(z.namelist())
    assert set(REQUIRED_EXAMPLES)<=names,'Missing required validation examples'
    build=json.loads(z.read('evidence/build.json'))
    assert build.get('dll_sha256')==EXPECTED_DLLS,'DLL record differs from pinned baseline'
    for name,expected in EXPECTED_DLLS.items():
        for prefix in ['', 'examples/']:
            path=prefix+name
            assert path in names,'Missing required DLL: '+path
            assert hashlib.sha256(z.read(path)).hexdigest()==expected,'DLL bytes differ from pinned baseline: '+path


def check_review_evidence(record, label, source_sha256):
    """Require the actual normal/abnormal controls, not an empty PASS record."""
    assert record['passed'] and not record.get('bug_reproduction')
    assert record['source_sha256']==source_sha256
    rows=record['records']
    assert rows and all(r['state'][0] and r['state'][1]=='PASS' for r in rows)
    if label=='history_cancel':
        assert len(rows)==1
        data=rows[0]['in_app'];probes=data['probes']
        hooks={'REFERENCE_WRITE','REFERENCE_READ','NUMERICS_WRITE','NUMERICS_READ','PARSE'}
        assert len(probes)==15 and {(p['hook'],p['error']) for p in probes}=={(h,n) for h in hooks for n in [0,5,18]}
        for p in probes:
            v=p['result'];assert len(v)==7 and v[4]==v[5]
            if p['error']==18:assert v[0] is False and v[1:4]==[18,True,True]
            elif p['error']==5:assert v[0] is False and v[1:4]==[0,False,False]
            else:
                assert v[0] is True and v[1:4]==[0,False,False]
                if p['hook']=='PARSE':assert v[6]==1.25e-4
        ends=data['end_to_end'];assert len(ends)==2 and {p['hook'] for p in ends}=={'REFERENCE_WRITE','NUMERICS_WRITE'}
        for p in ends:assert p['state'][0] is False and p['state'][1]=='NONCONVERGED' and p['temporary_folder_removed']
    elif label=='joint_consistency':
        assert len(rows)==2 and {r['case'].rsplit('_',1)[-1] for r in rows}=={'ON','OFF'}
        for r in rows:
            v=r['in_app'];assert v['finite_change_rejected'] and v['handles_closed'] and v['valid_open_nonzero_history']
            assert v['finite_signs_rejected_without_mutation']==[-1,1] and 0<=v['valid_restart_error']<1e-8
    elif label=='joint_matset':
        assert not record.get('expected_rejection') and len(rows)==2
        assert {r['case'].rsplit('_',1)[-1] for r in rows}=={'OFF','AUTO'}
        for r in rows:
            v=r['in_app'];assert v['matset_resume_valid'] and 0<=v['valid_resume_error']<1e-8
    elif label=='rcm_policy':
        assert len(rows)==3 and {r['in_app']['policy'] for r in rows}=={'ON','AUTO','OFF'}
        for r in rows:
            v=r['in_app'];before=v['before'];after=v['after'];on=v['policy']=='ON'
            assert before[0]==8 and before[1] is on and before[2]==before[3] and after[:5]==before[:5]
            assert (before[4]!=','.join(map(str,range(8)))+',')==on and 0<=v['valid_resume_error']<1e-8
    else:raise AssertionError(label)
