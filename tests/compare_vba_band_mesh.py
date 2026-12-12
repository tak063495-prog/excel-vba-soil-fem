"""Compare two pinned builds on disposable copies in separate Excel instances."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import shutil
import struct
import tempfile
from zipfile import BadZipFile

from benchmark_pair import DEFAULT, check_pair, identity

HERE = Path(__file__).parent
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
mesh = (HERE / "run_mesh_benchmark.ps1").read_text(encoding="utf-8-sig").split("AddFromString(@'")[1].split("'@)")[0]


def plan(repeats):
    for width in (128, 48):
        for i in range(1, 4):
            yield "band", width, i
    for i, h in enumerate((2., 1., 2.) * repeats, 1):
        yield "mesh", h, i
    for method in (2, 1):
        yield "mixed", method, 1


def mesh_hashes(w):
    values = {}
    for name, cols in [("節点データ", 14), ("要素データ", 11)]:
        s = w.Worksheets(name)
        n = s.Cells(s.Rows.Count, 1).End(-4162).Row
        if n < 2:
            raise ValueError(f"Empty table: {name}")
        rows = s.Range(s.Cells(2, 1), s.Cells(n, cols)).Value2
        values[name] = [n - 1, hashlib.sha256(json.dumps(rows).encode()).hexdigest()]
    return values


def sample(xl, w, kind, param):
    prefix = "'" + w.Name + "'!"
    if kind == "band":
        elapsed, a = xl.Run(prefix + "BandTrial", param)
        raw = struct.pack(f"<{len(a)}d", *a)
        return hashlib.sha256(raw).hexdigest(), elapsed
    if kind == "mesh":
        status = xl.Run(prefix + "BenchMesh", param, 2, False, 0)
        if not status.startswith("PASS"):
            raise ValueError(status)
        shape = w.Worksheets("図").Shapes("P1Agg_ViewSVG").Type
        return mesh_hashes(w), [status, shape]
    status = xl.Run(prefix + "M6Generate", 1, False, param)
    if status != "PASS":
        raise ValueError(status)
    return mesh_hashes(w), status


def run(role, book, pinned, trials, dispatch):
    results = {}
    errors = []
    seen = {}
    record = dict(role=role, book=str(book), identity=pinned, samples=results, errors=errors)
    stage = "startup"
    xl = w = None
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as d:
        try:
            path = Path(shutil.copy(book, d))
            if identity(path, "vba") != pinned:
                raise ValueError("Input changed after validation")
            xl = dispatch("Excel.Application")
            xl.DisplayAlerts = False
            xl.EnableEvents = True
            w = xl.Workbooks.Open(str(path), 0, False)
            xl.EnableEvents = False
            cs = w.VBProject.VBComponents
            cm = cs.Item("FEMSolver").CodeModule
            cm.InsertLines(cm.CountOfLines + 1, bench)
            cs.Add(1).CodeModule.AddFromString(mesh)
            cs.Add(1).CodeModule.AddFromString((HERE / "mixed_t6_mesh_driver.bas").read_text(encoding="utf-8-sig"))
            for kind, param, i in trials:
                stage = f"{kind}/{param}/{i}"
                value, detail = sample(xl, w, kind, param)
                results[stage] = dict(value=value, detail=detail)
                print(role, stage, detail, flush=True)
                if seen.setdefault((kind, param), value) != value:
                    raise ValueError(f"Different result for {param} within {role}")
        except Exception as exc:
            errors.append(dict(stage=stage, error=repr(exc)))
        finally:
            for obj, action, args in [(w, "Close", (False,)), (xl, "Quit", ())]:
                if obj is not None:
                    try:
                        getattr(obj, action)(*args)
                    except Exception as exc:
                        errors.append(dict(stage=action, error=repr(exc)))
    return record


def compare(books, pins, repeats, dispatch):
    trials = list(plan(repeats))
    a, b = [run(role, book, pin, trials, dispatch)
            for role, book, pin in zip(("baseline", "candidate"), books, pins)]
    left, right = a["samples"], b["samples"]
    common = [key for key in left if key in right]
    differences = [key for key in common if left[key]["value"] != right[key]["value"]]
    complete = len(common) == len(trials) and not a["errors"] and not b["errors"]
    return dict(status="INCOMPLETE" if not complete else "DIFFERENT" if differences else "PASS",
                baseline=a, candidate=b, compared=common, differences=differences,
                baseline_only=sorted(left.keys() - right.keys()), candidate_only=sorted(right.keys() - left.keys()))


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("baseline", type=Path)
    parser.add_argument("candidate", type=Path)
    parser.add_argument("--manifest", type=Path, default=DEFAULT)
    parser.add_argument("--report", type=Path, default=HERE / "tmp/band_mesh.json")
    args = parser.parse_args(argv)
    books = [args.baseline, args.candidate]
    try:
        repeats = int(os.getenv("MESH_REPEATS", "1"))
        if repeats < 1:
            raise ValueError("MESH_REPEATS must be positive")
        pins = check_pair(*books, "vba", args.manifest)
    except (ValueError, KeyError, OSError, BadZipFile) as exc:
        parser.error(str(exc))

    import win32com.client
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as cache:
        win32com.__gen_path__ = cache
        win32com.gen_py.__path__ = [cache]
        report = compare(books, pins, repeats, win32com.client.DispatchEx)
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    for role in ("baseline", "candidate"):
        print(role, len(report[role]["samples"]), report[role]["errors"])
    print(report["status"], "compared", len(report["compared"]), "different", report["differences"], args.report)
    return int(report["status"] != "PASS")


if __name__ == "__main__":
    raise SystemExit(main())
