import sys
from pathlib import Path
import pytest

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
from exssas_ground import mesh_ground,read_ground
from exssas_soil import soil_fixture
from check_exssas_result import qualify
from test_exssas_ground import source


def test_consistent_t6_load_and_assumptions(source):
    path,_,_=source;g=read_ground(path);mesh=mesh_ground(g,.4,split_water=False)
    f=soil_fixture(g,mesh,young=10000,poisson=.3,dilation=0)
    assert sum(r[4] for r in f['loads'])==pytest.approx(-20)
    coords={n[0]:n[1:3] for n in f['nodes']}
    assert sum(r[4]*coords[r[1]][0] for r in f['loads'])==pytest.approx(-60)
    assert f['water']['gamma']==10 and f['settings']['GW_PROFILE_OUTSIDE']=='DRY'
    assert f['materials'][0][4]==18 and f['materials'][0][13]==20
    assert f['provenance']['assumptions']['E_kPa']==10000
    assert f['settings']['MC_ZERO_PSI_C0_TENSION_APEX']==0
    assert f['settings']['DEFORMATION_MODE']==0
    assert [s[1] for s in f['stages']]==['GRAVITY','LOAD','SRM']
    for e in f['elements']:
        assert e[3]==e[4]==e[7] and e[10]=='T6'
    enabled=soil_fixture(g,mesh,young=10000,poisson=.3,dilation=0,tension_apex=True)
    assert enabled['settings']['MC_ZERO_PSI_C0_TENSION_APEX']==1
    assert enabled['materials']==f['materials']
    with pytest.raises(ValueError,match='explicit psi=0'):
        soil_fixture(g,mesh,young=10000,poisson=.3,dilation=None,associated=True,tension_apex=True)


@pytest.mark.parametrize('young,nu,psi',[(0,.3,0),(10000,.5,0),(10000,.3,1)])
def test_invalid_mechanics_rejected(source,young,nu,psi):
    path,_,_=source;g=read_ground(path);mesh=mesh_ground(g,1,split_water=False)
    with pytest.raises(ValueError):soil_fixture(g,mesh,young=young,poisson=nu,dilation=psi)


def test_converged_mesh_cannot_override_a_surface_mechanism():
    f={'provenance':{'assumptions':{'psi_deg':0},'global_free_face_bounds':[{'davis_zero_psi_fs_upper_limit':1.0,'static_fs_upper_limit':1.05}]}}
    r={'status':'PASS|converged','metrics':[0,0,0,0,1.1,1.1,1.2,.1]}
    assert qualify(f,r,'DAVIS')['status']=='REJECTED_SURFACE_BOUND'
    assert qualify(f,r,'INCONSISTENT')['status']=='REJECTED_SURFACE_BOUND'
    assert not qualify(f,{'status':'GLOBAL_SINGULAR|pivot'},'DAVIS')['qualified']


def test_surface_band_changes_mesh_without_adding_materials(source):
    path,_,_=source;g=read_ground(path)
    mesh=mesh_ground(g,.4,split_water=False,surface_band=dict(layers=[1],depth=.1,area=.005))
    f=soil_fixture(g,mesh,young=10000,poisson=.3,dilation=None,associated=True)
    assert len(f['materials'])==len(g['layers'])
    assert {e[9] for e in f['elements']}=={1,2}
    assert mesh['area']==pytest.approx(6)
    assert all(m[5]==m[7] for m in f['materials'])
