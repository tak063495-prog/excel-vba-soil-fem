"""Run from repository root with two xlsm paths. Uses disposable Excel copies."""
import os, hashlib, json, pathlib, shutil, sys, tempfile
import win32com.client as com
import win32com
win32com.__gen_path__ = tempfile.mkdtemp()
win32com.gen_py.__path__ = [win32com.__gen_path__]
bench = """
Public Function BandTrial(ByVal width As Long) As Variant
 Dim a() As Double, off() As Long, u() As Double, v() As Double
 Dim i As Long, j As Long, t As Double, n As Long, bw As Long
 n = 2000: bw = 128
 ReDim a(0 To n*(bw+1)-1): ReDim off(0 To n-1)
 ReDim u(0 To bw): ReDim v(0 To bw)
 For i=0 To n-1
  off(i)=i*(bw+1): a(off(i))=200#
  For j=1 To width
   If i+j<n Then a(off(i)+j)=((i*3+j*7) Mod 13-6)/7#
  Next j
 Next i
 t=Timer
 If Not P6BandFactor1D(a,off,u,v,n,bw,0.000000000000001) Then Err.Raise 5
 BandTrial=Array(Timer-t,a)
End Function
"""
import struct
mesh = pathlib.Path('tests/run_mesh_benchmark.ps1').read_text(encoding='utf-8-sig').split("AddFromString(@'")[1].split("'@)")[0]
def digest(data):
    return hashlib.sha256(data).hexdigest()
seen = {}
def check(key, value):
    if seen.setdefault(key, value) != value:
        raise ValueError(f"Different result for {key}")

def run(book):
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as d:
        path = shutil.copy(book, d)
        xl = com.DispatchEx('Excel.Application')
        xl.EnableEvents = True
        xl.DisplayAlerts = False
        try:
            w = xl.Workbooks.Open(path,0,False)
            xl.EnableEvents = False
            prefix = "'" + w.Name + "'!"
            cs = w.VBProject.VBComponents
            cm = cs.Item('FEMSolver').CodeModule
            cm.InsertLines(cm.CountOfLines+1, bench)
            cs.Add(1).CodeModule.AddFromString(mesh)
            for width in (128,48):
                for _ in range(3):
                    t,a = xl.Run(prefix+'BandTrial',width)
                    check(width, struct.pack("<%sd"%len(a), *a))
                    print(book,width,t,digest(struct.pack('<%sd'%len(a),*a)),flush=True)
            for h in (2.,1.,2.) * int(os.getenv("MESH_REPEATS","1")):
                status = xl.Run(prefix+'BenchMesh',h,2,False,0)
                print(book,h,status,flush=True)
                print("shape type", w.Worksheets("図").Shapes("P1Agg_ViewSVG").Type, flush=True)
                assert status.startswith('PASS')
                for name,cols in [('節点データ',14),('要素データ',11)]:
                    s=w.Worksheets(name)
                    n=s.Cells(s.Rows.Count,1).End(-4162).Row
                    rows=s.Range(s.Cells(2,1),s.Cells(n,cols)).Value2
                    check((h,name), rows)
                    print(name,n-1,digest(json.dumps(rows).encode()),flush=True)
            cs.Add(1).CodeModule.AddFromString(pathlib.Path('tests/mixed_t6_mesh_driver.bas').read_text(encoding='utf-8-sig'))
            for method in (2,1):
                result = xl.Run(prefix+'M6Generate',1,False,method)
                print(book,method,result,flush=True)
                assert result == 'PASS', result
            w.Close(False)
        finally:
            xl.Quit()
for book in sys.argv[1:]:
    run(book)
