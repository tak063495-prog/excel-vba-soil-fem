"""Immutable-source 1m Fs1 construction benchmark, then fresh-Excel restart.

The baseline retains materials, mesh, supports, criteria and DLLs. Explicit
material scenarios are separate hypothetical comparisons. A consistent 10kPa
load is added on the exposed highest horizontal material12 face.
"""
from pathlib import Path
from datetime import datetime, timezone, timedelta
import argparse, csv, hashlib, json, math, os, shutil, time, traceback
import win32com.client, win32process
from workbook_audit import input_cells, modules
from check_embedded_sources import normalize

JST = timezone(timedelta(hours=9))
def now(): return datetime.now(JST).isoformat(timespec='seconds')

DRIVER = '''Option Explicit
Public Function Construction1mRun() As Variant
 On Error GoTo Failed
 SuppressUserMessages=True
 P0_RunAnalysis
 Construction1mRun=Array(AnalysisOK,ResultStatus,AnalysisMessage,FSS,P3LastCompletedStage, _
 RelativeResidualFree,ResidualNormFree,ForceNormFree,P6ReactionSumX,P6ReactionSumY, _
 TotalSelfWeight,TotalAppliedLoadX,TotalAppliedLoadY,P3SuccessfulIncrementCount,P3GlobalIterationCount, _
 NumberOfFreeNode,NumberOfElement,lastDof+1,P3FailureKind,P3FailureResidual)
 Exit Function
Failed:Construction1mRun=Array(False,"ERROR",Err.Description)
End Function
Public Function Construction1mCriteria() As Variant
 Construction1mCriteria=Array(FEM_BUILD_STAMP,P3_ENGINEERING_RESIDUAL,P3_ENGINEERING_CORRECTION, _
 P3_RESIDUAL_TOLERANCE,P3_MAX_GLOBAL_ITERATIONS,P3_LINESEARCH_MAX)
End Function
Public Function Construction1mMaterials() As Variant
 Dim r() As Variant,i As Long
 ReDim r(0 To NumberOfMaterial-1,0 To 6)
 For i=0 To NumberOfMaterial-1
  r(i,0)=Material(i).young:r(i,1)=Material(i).Poisson:r(i,2)=Material(i).weight
  r(i,3)=Material(i).cohesion:r(i,4)=Material(i).fai:r(i,5)=Material(i).psai:r(i,6)=Material(i).kind
 Next i
 Construction1mMaterials=r
End Function
'''

def table(cells, cols, first=2):
    rows = sorted({int(k[1:]) for k in cells if k.startswith('A') and k[1:].isdigit() and int(k[1:]) >= first})
    return [[cells.get(c+str(r), ('',None))[0] for c in cols] for r in rows]

def model(source):
    data = input_cells(source.read_bytes())
    nodes = {int(r[0]): (float(r[1]),float(r[2]),int(float(r[3])),int(float(r[4]))) for r in table(data['節点データ'],'ABCDE')}
    mats = {int(r[0]): [float(x or 0) for x in r[1:9]]+[r[9],r[10]] for r in table(data['材料データ'],'ABCDEFGHIJK')}
    edges = {}; weight=0.; weight_moment=0.
    for r in table(data['要素データ'],'ABCDEFGHIJK'):
        ids=list(map(int,r[1:9])); mat=int(r[9]); kind=r[10]
        assert kind=='T6',kind
        p=[nodes[v][:2] for v in ids[:3]]
        area=abs(sum(p[i][0]*p[(i+1)%3][1]-p[(i+1)%3][0]*p[i][1] for i in range(3)))/2
        w=area*mats[mat][2]*mats[mat][3];weight+=w;weight_moment-=w*sum(v[0] for v in p)/3
        for a,b,m in [(ids[0],ids[1],ids[4]),(ids[1],ids[2],ids[5]),(ids[2],ids[0],ids[7])]:
            edges.setdefault(tuple(sorted((a,b))),[]).append((a,b,m,mat))
    ymax=max(p[1] for p in nodes.values()); loads={}; length=0.; moment=0.; selected=[]
    for values in edges.values():
        if len(values)!=1:continue
        a,b,m,mat=values[0]
        if mat!=12 or any(abs(nodes[v][1]-ymax)>1e-9 for v in [a,b,m]):continue
        dx=abs(nodes[b][0]-nodes[a][0]);assert dx>0
        length+=dx;moment-=10*dx*(nodes[a][0]+nodes[b][0])/2;selected.append([a,b,m])
        for n,factor in [(a,1/6),(b,1/6),(m,2/3)]:loads[n]=loads.get(n,0.)-10*dx*factor*mats[12][2]
    assert len(nodes)==24568 and len(table(data['要素データ'],'A'))==12117
    assert mats[11][5]==mats[12][5]==6000 and length>0
    assert abs(sum(loads.values())+10*length*mats[12][2])<1e-8
    return data,nodes,mats,dict(q_kPa=10.,surface_y=ymax,loaded_length_m=length,total_load_y=sum(loads.values()),
        load_moment_z=moment,weight=weight,weight_moment_z=weight_moment,edges=selected,
        nodal_loads=[[12,str(n),'Y','FORCE',v,None,None,None,None,'Hypothetical q=10kPa, consistent T6 edge load'] for n,v in sorted(loads.items())])

def export_sheet(w,name,path,header,width):
    ws=w.Worksheets(name);last=ws.Cells(ws.Rows.Count,1).End(-4162).Row
    data=ws.Cells(2,1).GetResize(last-1,width).Value2 if last>1 else []
    with path.open('w',newline='',encoding='utf8') as f:
        writer=csv.writer(f);writer.writerow(header);writer.writerows(data)
    return data

def main():
    p=argparse.ArgumentParser();p.add_argument('--source',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--expected-build',default='20261202_DEFORMATION_01');p.add_argument('--material-scenario',choices=['baseline','structure_same_e','structure_concrete_e'],default='baseline');a=p.parse_args()
    source=a.source.resolve();out=a.out.resolve();out.mkdir(exist_ok=False);digest=hashlib.sha256(source.read_bytes()).hexdigest()
    original,nodes,mats,assumption=model(source)
    if a.material_scenario!='baseline':
        for m in [11,12]:
            mats[m][7]=0.;mats[m][9]='STRUCT_ELASTIC'
            if a.material_scenario=='structure_concrete_e':mats[m][0]=25000000.;mats[m][1]=.2
    assumption['material_scenario']=a.material_scenario
    assumption['material_note']='Hypothetical controlled comparison; original density and c6000 retained. STRUCT_ELASTIC uses E/nu, not c, for its stress law.'
    assumption['expected_materials']=mats
    (out/'assumptions.json').write_text(json.dumps(assumption,ensure_ascii=False,indent=2),encoding='utf8')
    state=dict(status='preparing',main_commit='8dc51c01ac62da82093f49e550d275453e94fbbe' if a.expected_build=='20261202_DEFORMATION_01' else None,base_main_commit='8dc51c01ac62da82093f49e550d275453e94fbbe',started_jst=now(),worker_pid=os.getpid(),source=str(source),source_sha256=digest,material_scenario=a.material_scenario,runs=[])
    def save():
        tmp=out/'state.tmp';tmp.write_text(json.dumps(state,ensure_ascii=False,indent=2,allow_nan=False),encoding='utf8');tmp.replace(out/'state.json')
    save()
    expected_code=modules(source.read_bytes()); catalog=json.loads((Path(__file__).resolve().parents[1]/'src/vba/modules.json').read_bytes())
    for v in catalog:assert expected_code[v['file']]==normalize((Path(__file__).resolve().parents[1]/'src/vba'/v['file']).read_text(encoding='utf-8-sig'))
    try:
        for name in ['continuous','restart']:
            folder=out/name;folder.mkdir();target=folder/'construction_1m.xlsm';shutil.copy2(source,target)
            for dll in source.parent.glob('*.dll'):shutil.copy2(dll,folder/dll.name)
            app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
            app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
            run_record=dict(name=name,status='preparing',excel_pid=win32process.GetWindowThreadProcessId(app.Hwnd)[1]);state['runs'].append(run_record);state['status']=name;save()
            try:
                w=app.Workbooks.Open(str(target),UpdateLinks=0);prefix="'"+w.Name+"'!";run=lambda n,*args:app.Run(prefix+n,*args)
                for ws in w.Worksheets:ws.Unprotect()
                if a.material_scenario!='baseline':
                    ws=w.Worksheets('材料データ')
                    for mid in [11,12]:
                        ws.Cells(mid+1,2).Value2=mats[mid][0];ws.Cells(mid+1,3).Value2=mats[mid][1]
                        ws.Cells(mid+1,9).Value2=0;ws.Cells(mid+1,11).Value2='STRUCT_ELASTIC'
                ws=w.Worksheets('ステージ');ws.Range('A2:F2000').ClearContents()
                ws.Range('A2:F4').Value2=((1,'GRAVITY','',1,1,'Original1m self weight'),(2,'REFERENCE_U','',1,1,'Construction displacement datum'),(3,'LOAD',12,1,1,'Hypothetical q=10kPa on highest exposed horizontal surface'))
                ws=w.Worksheets('載荷');ws.Range('A2:K2000').ClearContents();rows=assumption['nodal_loads'];ws.Range('A2').GetResize(len(rows),10).Value2=tuple(map(tuple,rows))
                options=dict(DEFORMATION_MODE=1,FLOW_POLICY='INCONSISTENT',SRM_FIXED_FS=0,EXPORT_MODE='STAGE',OUTPUT_STAGE_MODE='ALL',VIEW_DEFORMATION_REFERENCE=0,
                    EXPORT_LOAD='' if name=='continuous' else str(out/'continuous/construction_1m_out/stg02_REFERENCE_U'))
                for k,v in options.items():run('FEMWriteTextSetting' if isinstance(v,str) else 'FEMWriteNumericSetting',k,v)
                w.SaveCopyAs(str(folder/'prepared_input.xlsm'))
                cm=w.VBProject.VBComponents.Add(1);cm.Name='Construction1mQA';cm.CodeModule.AddFromString(DRIVER)
                criteria=list(run('Construction1mCriteria'));assert criteria==[a.expected_build,1e-5,1e-4,1e-8,50,4],criteria
                run_record.update(status='running',criteria=criteria,started_jst=now());save();print('START',name,run_record['excel_pid'],flush=True)
                start=time.monotonic();values=list(run('Construction1mRun'));run_record.update(seconds=time.monotonic()-start,result=values,finished_jst=now())
                print('FINISH',name,json.dumps(values,ensure_ascii=True),flush=True)
                if not values[0] or values[1]!='PASS':
                    run_record['status']='analysis_failed';w.VBProject.VBComponents.Remove(cm);w.Save();state['status']='analysis_failed';save();return
                assert values[3:5]==[1,3] and values[15:18]==[24568,12117,49136],values
                actual=list(map(list,run('Construction1mMaterials')))
                expected=[[m[0],m[1],m[3],m[5],m[4],m[6],m[9]] for m in mats.values()]
                assert actual==expected,(actual,expected)
                run_record['materials']=actual
                export_sheet(w,'結果節点',folder/'nodes.csv',['stage','node','x','y','ux','uy','fx','fy','rx','ry'],10)
                export_sheet(w,'施工変位',folder/'construction.csv',['stage','reference','node','x','y','ux','uy','dux','duy','norm','connected'],11)
                export_sheet(w,'ステージ結果',folder/'stages.csv',['stage','kind','group','status','Fs','max_displacement','reaction_x','reaction_y','srm_trials','note'],10)
                w.VBProject.VBComponents.Remove(cm)
                ctl=app.VBE.CommandBars.FindControl(1,578)
                if ctl.Enabled:ctl.Execute()
                assert not app.VBE.CommandBars.FindControl(1,578).Enabled,'Clean production VBA failed to compile'
                run_record['clean_compile_passed']=True
                w.SaveCopyAs(str(folder/'result.xlsm'));w.Close(False)
                run_record['status']='passed';save()
            finally:
                for wb in list(app.Workbooks):wb.Close(False)
                app.Quit()
        assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
        state['status']='completed_pending_independent_verification';save()
    except BaseException as e:
        state.update(status='error',error=str(e),traceback=traceback.format_exc());save();raise

if __name__=='__main__':main()
