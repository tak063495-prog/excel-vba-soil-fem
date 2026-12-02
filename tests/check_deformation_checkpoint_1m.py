"""Independently integrate saved T6 stresses to nodal forces (no VBA matrices)."""
from pathlib import Path
import argparse,csv,json,math
import numpy as np
from run_deformation_1m_excel import model,table

def verify(source,checkpoint,loaded=False):
    data,nodes,mats,assumption=model(source)
    n=len(nodes);internal=np.zeros((n,2));external=np.zeros((n,2))
    gauss=np.loadtxt(checkpoint/'gauss.csv',delimiter=',',skiprows=1,ndmin=2)
    assert gauss.shape==(48468,13) and np.isfinite(gauss).all()
    points=[(-1,-1),(1,-1),(1,1),(-1,1)]
    natural=[]
    for xi,eta in points:
        xi/=math.sqrt(3);eta/=math.sqrt(3);r=(1+xi)*(1-eta)/4;s=(1+eta)/2
        l=np.array([1-r-s,r,s]);d=np.array([[-1.,-1.],[1.,0.],[0.,1.]])
        shape=np.r_[l*(2*l-1),4*l[0]*l[1],4*l[1]*l[2],4*l[2]*l[0]]
        derivative=np.vstack([(4*l-1)[:,None]*d,4*(l[0]*d[1]+l[1]*d[0]),4*(l[1]*d[2]+l[2]*d[1]),4*(l[2]*d[0]+l[0]*d[2])])
        natural.append((shape,derivative,(1-eta)/8))
    for i,row in enumerate(table(data['要素データ'],'ABCDEFGHIJK')):
        assert int(row[0])==i+1 and row[-1]=='T6'
        ids=np.array([int(row[j]) for j in [1,2,3,5,6,8]])-1;xy=np.array([nodes[int(v)+1][:2] for v in ids]);mat=mats[int(row[9])]
        for g,(shape,d,w) in enumerate(natural):
            stress=gauss[4*i+g];assert stress[0]==i+1 and stress[1]==g
            jac=xy.T@d;volume=float(np.linalg.det(jac))*w*mat[2];assert volume>0
            grad=d@np.linalg.inv(jac);sx,sy,txy=stress[2:5]
            internal[ids,0]-=volume*(grad[:,0]*sx+grad[:,1]*txy)
            internal[ids,1]-=volume*(grad[:,1]*sy+grad[:,0]*txy)
            external[ids,1]-=volume*mat[3]*shape
    if loaded:
        for row in assumption['nodal_loads']:external[int(row[1])-1,1]+=row[4]
    residual=internal-external;conditions=np.array([nodes[i][2:] for i in range(1,n+1)],dtype=bool)
    reactions=np.where(conditions,residual,0);free=residual[~conditions];free_force=external[~conditions]
    balance=(external+reactions).sum(axis=0);xy=np.array([nodes[i][:2] for i in range(1,n+1)])
    force_scale=assumption['weight']+(-assumption['total_load_y'] if loaded else 0)
    moment=float(np.sum(xy[:,0]*(external[:,1]+reactions[:,1])-xy[:,1]*(external[:,0]+reactions[:,0])))
    relative=float(np.linalg.norm(free)/np.linalg.norm(free_force));global_balance=float(np.max(abs(balance))/force_scale)
    moment_relative=abs(moment)/(force_scale*max(float(np.ptp(xy[:,0])),float(np.ptp(xy[:,1]))))
    assert relative<1e-5 and global_balance<1e-5 and moment_relative<1e-5,(relative,global_balance,moment_relative)
    return dict(passed=True,checkpoint=str(checkpoint),loaded=loaded,method='Independent quadratic T6 shape derivatives and Duffy quadrature; compression-positive saved total stresses; no VBA stiffness/force arrays',nodes=n,gauss_points=len(gauss),external=external.sum(axis=0).tolist(),support_reaction=reactions.sum(axis=0).tolist(),free_relative_residual=relative,global_force_balance=balance.tolist(),global_force_balance_relative=global_balance,moment_balance=moment,moment_balance_relative=moment_relative)

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--source',type=Path,required=True);p.add_argument('--checkpoint',type=Path,required=True);p.add_argument('--loaded',action='store_true');p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    result=verify(a.source,a.checkpoint,a.loaded);a.out.write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf8');print(json.dumps(result),flush=True)
