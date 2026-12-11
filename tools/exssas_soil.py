"""Create a native SoilFEM T6/SRM fixture from a read-only EXSSAS model."""
import argparse
from collections import defaultdict
import json
import math
from pathlib import Path

from shapely.geometry import LineString
from exssas_ground import free_face_bounds,mesh_ground, number, read_ground, write_json


def exterior_water_resultant(ground):
    """Exact resultant on the supplied ground polyline, in its left-to-right order.

    Integrate the linear pressure and its quadratic moment analytically.
    Profile ends use the original half-open interval; vertical wet faces
    need explicit EXPOSED rows because native AUTO selects upward faces.
    """
    fx=fy=moment=0.
    water=ground['water']
    if not water:return dict(fx_kN=0.,fy_kN=0.,moment_kNm=0.)
    for a,b in zip(ground['ground'],ground['ground'][1:]):
        dx=b[0]-a[0];dy=b[1]-a[1];marks=[0.,1.]
        if dx:
            marks+= [(x-a[0])/dx for x,y in water if 0<(x-a[0])/dx<1]
        marks=sorted(set(marks))
        for lo,hi in zip(marks,marks[1:]):
            x=a[0]+(lo+hi)*dx/2
            segment=next(((u,v) for u,v in zip(water,water[1:]) if u[0]<=x<v[0]),None)
            if segment is None:continue
            u,v=segment;slope=(v[1]-u[1])/(v[0]-u[0])
            da=u[1]+slope*(a[0]-u[0])-a[1];db=slope*dx-dy
            left=da+db*lo;right=da+db*hi
            if max(left,right)<=0:continue
            if min(left,right)<0:
                root=-da/db
                if left<0:lo=root
                else:hi=root
            dt=hi-lo;dt2=hi*hi-lo*lo;dt3=hi**3-lo**3
            pressure_integral=ground['gamma_water']*(da*dt+db*dt2/2)
            fx+=dy*pressure_integral;fy-=dx*pressure_integral
            ca=a[0]*dx+a[1]*dy;cb=dx*dx+dy*dy
            moment-=ground['gamma_water']*(da*ca*dt+(da*cb+db*ca)*dt2/2+db*cb*dt3/3)
    return dict(fx_kN=fx,fy_kN=fy,moment_kNm=moment)


def soil_fixture(ground, mesh, *, young, poisson, dilation, fixed_fs=0,associated=False,tension_apex=False,sparse_lu=False,apex_correction=False,native_water_tangent=False,global_interval=False):
    number(young, 'assumed E', minimum=1e-12)
    number(poisson, 'assumed nu', minimum=0)
    number(fixed_fs,'fixed Fs',minimum=0)
    if not associated:number(dilation, 'assumed psi', minimum=0)
    if poisson >= .5 or (not associated and dilation > min(s['phi'] for s in ground['layers'])):
        raise ValueError('Require nu<0.5 and 0<=psi<=every material phi')
    if tension_apex and (associated or dilation!=0):raise ValueError('Composite c=0 tension apex requires explicit psi=0')
    if global_interval and fixed_fs>0:raise ValueError('Global interval search cannot be combined with a fixed Fs trial')
    if ground['kh'] != 0:
        raise ValueError('This adapter currently supports static loading only; seismic loads are not discarded')
    xy = [list(p) for p in mesh['vertices']]
    mids, owners, elements = {}, defaultdict(list), []
    layer = {p['id']: p['layer'] for p in mesh['parts']}
    node_material = {}

    def mid(a, b):
        key = tuple(sorted((a, b)))
        if key not in mids:
            mids[key] = len(xy)
            xy.append([(v + w) / 2 for v, w in zip(xy[a], xy[b])])
        return mids[key]

    for tid, (tri, attr) in enumerate(zip(mesh['triangles'], mesh['attributes'])):
        a, b, c = tri
        # T6's degenerate Q8 storage: c is repeated in corner 4 and midside 7.
        nodes = [a, b, c, c, mid(a, b), mid(b, c), c, mid(c, a)]
        mat = layer[attr]
        elements.append([tid + 1, *[v + 1 for v in nodes], mat, 'T6'])
        for v in nodes:
            node_material[v] = mat
        for u, v in [(a, b), (b, c), (c, a)]:
            owners[tuple(sorted((u, v)))].append(tid)
    forces = defaultdict(float)
    water_boundaries=[]
    surface = LineString(ground['ground'])
    # Three-point quadrature integrates a clipped quadratic edge load exactly.
    gauss = [(-math.sqrt(3/5), 5/9), (0, 8/9), (math.sqrt(3/5), 5/9)]
    for (a, b), adjacent in owners.items():
        if len(adjacent) != 1:
            continue
        edge = LineString([xy[a], xy[b]])
        if edge.difference(surface.buffer(1e-7)).length > 1e-6:
            continue
        dx = xy[b][0] - xy[a][0]
        tid=adjacent[0];tri=mesh['triangles'][tid]
        u,v,side=next((u,v,s) for u,v,s in [(tri[0],tri[1],1),(tri[1],tri[2],2),(tri[2],tri[0],4)]
                      if {u,v}=={a,b})
        # Match GWIsAutoExposedEdge's oriented x(b)<x(a)-1e-9 exactly.
        # The analytic resultant also clips the half-open water interval.
        if not xy[v][0] < xy[u][0] - 1e-9:
            edge_water=exterior_water_resultant(dict(ground,ground=[xy[a],xy[b]]))
            if abs(edge_water['fx_kN'])+abs(edge_water['fy_kN'])>0:
                water_boundaries.append([tid+1,side,'EXPOSED','EXSSAS',None,'Bounded water on ground face excluded by AUTO'])
        if dx == 0:
            continue
        for load in ground['loads']:
            if not load['active']:
                continue
            t1, t2 = sorted([(load['x1'] - xy[a][0]) / dx, (load['x2'] - xy[a][0]) / dx])
            lo, hi = max(0.0, t1), min(1.0, t2)
            if hi <= lo:
                continue
            for g, weight in gauss:
                t = (lo + hi) / 2 + (hi - lo) * g / 2
                force = -load['q'] * abs(dx) * (hi - lo) * weight / 2
                for n, shape in zip([a, b, mid(a, b)], [(1-t)*(1-2*t), t*(2*t-1), 4*t*(1-t)]):
                    forces[n] += force * shape
    xmin, ymin, xmax, _ = ground['audit']['bounds']
    nodes = [[i + 1, x, y, int(abs(y-ymin) < 1e-8 or abs(x-xmin) < 1e-8 or abs(x-xmax) < 1e-8),
              int(abs(y-ymin) < 1e-8), 0, 0, 0, 0] for i, (x, y) in enumerate(xy)]
    materials = [[s['id'], young, poisson, 1, s['gamma_t'], s['phi'], s['cohesion'], s['phi'] if associated else dilation,
                  1, 1, 'SOIL', 0, 0, s['gamma_sat']] for s in ground['layers']]
    loads = [[node_material[n], n + 1, 'Y', 'FORCE', value, None, None, None, None, 'EXSSAS q dx']
             for n, value in sorted(forces.items()) if abs(value) > 1e-12]
    stages = [[1, 'GRAVITY', '', 1, 1, 'Imported total unit weights and prescribed pressure']]
    if loads:
        stages.append([2, 'LOAD', '', 1, 1, 'All imported surface loads'])
    stages.append([len(stages)+1, 'SRM', '', 1, 1, 'Global strength reduction; EXSSAS arc restrictions do not apply'])
    bounds=free_face_bounds(ground)
    if len(water_boundaries)>200:raise ValueError('Vertical EXPOSED faces exceed the native 200-row water-boundary capacity')
    static_upper=min((b['static_fs_upper_limit'] for b in bounds),default=0)
    if global_interval and static_upper<=0:raise ValueError('Global interval search needs an eligible dry free-face upper bound')
    davis_upper=min((b['davis_zero_psi_fs_upper_limit'] for b in bounds),default=-1) if not associated and dilation==0 else -1
    return dict(name='EXSSAS_ground_SRM', nodes=nodes, elements=elements, materials=materials,
                stages=stages, loads=loads,
                water=dict(mode='HYDROSTATIC', gamma=ground['gamma_water'], defaultProfile='EXSSAS', auto='AUTO',
                           profiles=[['EXSSAS', x, y, 'bounded source waterline'] for x, y in ground['water']],
                           materials=[[s['id'], 'EFFECTIVE', 0, 'EXSSAS', ''] for s in ground['layers']], boundaries=water_boundaries),
                settings=dict(GW_PROFILE_OUTSIDE='DRY', DEFORMATION_MODE=0, SRM_FMAX=3, SRM_TOL=.005 if global_interval else .025, SRM_FIXED_FS=fixed_fs,
                              EXPORT_MODE='OFF', NONSYM_SOLVER='GMRES', NATIVE_SPARSE_DIRECT=1,NATIVE_WATER_TANGENT=int(native_water_tangent),
                              NEWTON_PROGRESS_CONTINUE=1,NEWTON_PROGRESS_WINDOW=20,STATIC_KEEP_ACCEPTED_STEP=1,STATIC_INITIAL_STEPS=0,
                              SRM_REUSE_STATIC_FS1=1,SRM_ANALYTIC_UPPER_INTERVAL=int(global_interval),
                              **(dict(SRM_SCAN_STEP=.15) if global_interval else {}),
                              NONSYM_ELASTIC_START_DOF=0 if sparse_lu else 2000,
                              MC_APEX_CORRECTION=int(apex_correction),
                              MC_ZERO_PSI_C0_TENSION_APEX=int(tension_apex),NATIVE_SPARSE_LU=int(sparse_lu),
                              SRM_GLOBAL_FS_UPPER=static_upper,SRM_GLOBAL_DAVIS0_FS_UPPER=davis_upper),
                provenance=dict(source=ground['source'], search=ground['search'], mesh_area=mesh['max_area'],
                                mesh_quality=dict(requested_minimum_angle=mesh['requested_minimum_angle'],
                                                  measured_minimum_angle=mesh['measured_minimum_angle'],
                                                  below_minimum_angle_count=mesh['below_minimum_angle_count']),
                                global_free_face_bounds=bounds,
                                assumptions=dict(E_kPa=young, nu=poisson, psi_deg='phi (associated)' if associated else dilation, thickness_m=1,
                                    kinematics='small strain, plane strain; DEFORMATION_MODE=0',
                                    c0_tension_apex='associated zero-tension apex flow added to zero-dilation shear' if tension_apex else 'legacy pure Mohr-Coulomb flow',
                                    supports='base XY, left/right X; introduced domain truncation assumption',
                                    external_water='AUTO plus explicit EXPOSED on wetted vertical ground faces; bounded source profile'),
                                exterior_water_resultant=exterior_water_resultant(ground),
                                active_vertical_load_kN=sum(forces.values()),
                                active_load_moment_kNm=sum(forces[n]*xy[n][0] for n in forces),
                                result_method='FEM Mohr-Coulomb strength reduction; independent of EXSSAS LEM search'))


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('workbook', type=Path)
    p.add_argument('--out', required=True, type=Path)
    p.add_argument('--mesh-area', type=float, default=12)
    p.add_argument('--young', required=True, type=float, help='Explicit assumed E in kPa; absent in EXSSAS')
    p.add_argument('--poisson', required=True, type=float)
    p.add_argument('--dilation', type=float)
    p.add_argument('--associated',action='store_true',help='Explicit sensitivity assumption: psi equals phi separately in every layer')
    p.add_argument('--fixed-fs', default=0, type=float)
    p.add_argument('--global-interval',action='store_true',help='Estimate a global SRM interval using a converged FEM trial and the eligible surface upper bound; mesh validation is still required')
    p.add_argument('--cohesionless-tension-apex',action='store_true',help='Explicit c=0, psi=0 composite zero-tension apex flow')
    p.add_argument('--sparse-lu',action='store_true',help='Use optional general CSR LU extension; legacy fallback retained')
    p.add_argument('--apex-correction',action='store_true',help='Regularize the Newton correction matrix without changing the material law')
    p.add_argument('--native-water-tangent',action='store_true',help='Integrate the VBA material tangent using the existing native kernel')
    p.add_argument('--surface-layer',nargs='+',type=int,help='Physical material IDs receiving a conforming surface band')
    p.add_argument('--surface-depth',type=float,default=.1)
    p.add_argument('--surface-area',type=float,default=.005)
    p.add_argument('--mesh-min-angle',type=float,default=15,
                   help='Requested minimum angle; 0 explicitly disables angle refinement for thin bands')
    a = p.parse_args()
    if a.associated==(a.dilation is not None):p.error('Choose exactly one of --dilation and --associated')
    ground = read_ground(a.workbook)
    # Native FEM evaluates prescribed water pressure and density at Gauss points.
    # Do not force sub-mm water/material slivers into mechanical elements.
    band=dict(layers=a.surface_layer,depth=a.surface_depth,area=a.surface_area) if a.surface_layer else None
    if band and any(i<1 or i>len(ground['layers']) for i in a.surface_layer):p.error('Unknown surface layer ID')
    mesh = mesh_ground(ground, a.mesh_area, split_water=False,surface_band=band,quality_angle=a.mesh_min_angle)
    fixture = soil_fixture(ground, mesh, young=a.young, poisson=a.poisson, dilation=a.dilation, fixed_fs=a.fixed_fs,associated=a.associated,tension_apex=a.cohesionless_tension_apex,sparse_lu=a.sparse_lu,apex_correction=a.apex_correction,native_water_tangent=a.native_water_tangent,global_interval=a.global_interval)
    if a.global_interval:fixture['settings']['SRM_TOL']=.005
    fixture['provenance']['surface_band']=band
    fixture['provenance']['mesh_refinement']=dict(requested_minimum_angle=mesh['requested_minimum_angle'],
                                              added_vertices=mesh['added_vertices'], max_steiner=mesh['max_steiner'])
    write_json(a.out, fixture)
    print(json.dumps(dict(nodes=len(fixture['nodes']), elements=len(fixture['elements']),
                          load_kN=fixture['provenance']['active_vertical_load_kN'])))


if __name__ == '__main__':
    main()
