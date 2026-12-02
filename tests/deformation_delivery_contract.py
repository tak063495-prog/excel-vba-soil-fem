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
