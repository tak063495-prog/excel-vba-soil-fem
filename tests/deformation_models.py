"""Explicit hypothetical plane-strain columns for deformation verification."""
import copy


def column(nx=1, ny=1, height=2., width=1., triangles=False, young=10000., poisson=.25, cohesion=1000.):
    nodes, elements, ids = [], [], {}
    def node(x, y):
        key = (round(x, 12), round(y, 12))
        if key not in ids:
            ids[key] = len(nodes) + 1
            nodes.append([ids[key], x, y, 1, int(abs(y) < 1e-12), 0, 0, 0, 0])
        return ids[key]
    for j in range(ny):
        for i in range(nx):
            x0, x1 = width*i/nx, width*(i+1)/nx
            y0, y1 = height*j/ny, height*(j+1)/ny
            a,b,c,d = node(x0,y0),node(x1,y0),node(x1,y1),node(x0,y1)
            ab,bc,cd,da = node((x0+x1)/2,y0),node(x1,(y0+y1)/2),node((x0+x1)/2,y1),node(x0,(y0+y1)/2)
            if triangles:
                ac=node((x0+x1)/2,(y0+y1)/2)
                elements += [[len(elements)+1,a,b,c,c,ab,bc,c,ac,1,'T6'],
                             [len(elements)+2,a,c,d,d,ac,cd,d,da,1,'T6']]
            else: elements.append([len(elements)+1,a,b,c,d,ab,bc,cd,da,1,'Q8'])
    loads=[]
    for i in range(nx):
        x0,x1=width*i/nx,width*(i+1)/nx
        for x, weight in [(x0,1/6),((x0+x1)/2,2/3),(x1,1/6)]:
            loads.append([1,str(node(x,height)),'Y','FORCE',-10*(x1-x0)*weight,None,None,None,None,''])
    return dict(name='deformation_column',nodes=nodes,elements=elements,
        materials=[[1,young,poisson,1,20,30,cohesion,0,1,'ON','SOIL',0,0]],
        stages=[[1,'GRAVITY','',1,1,'initial equilibrium'],[2,'REFERENCE_U','',1,1,'measurement origin'],[3,'LOAD',1,1,1,'q10kPa']],
        loads=loads,water=dict(mode='NONE',gamma=10,defaultProfile='',auto='OFF',profiles=[],materials=[],boundaries=[]),
        settings=dict(DEFORMATION_MODE=1,FLOW_POLICY='INCONSISTENT',OUTPUT_STAGE_MODE='ALL',EXPORT_MODE='STAGE',NATIVE_DLL='OFF',MESH_GEN_COMPARE=1,RCM_POLICY='ON'),
        assumptions='Hypothetical constant-E plane-strain constrained column; no field calibration.',
        oracle=dict(height=height,width=width,young=young,poisson=poisson,gamma=20,q=10))


def without_reference(model):
    d=copy.deepcopy(model);d['stages']=[r for r in d['stages'] if r[1]!='REFERENCE_U'];return d
