"""Compare the two VBA kernels in one empty Excel instance, including failed pivots."""
import argparse
import hashlib
from pathlib import Path
from statistics import median
import struct
import subprocess
import tempfile
import win32com.client

DRIVER = """
Public Function Trial(ByVal n As Long, ByVal bw As Long, ByVal width As Long, ByVal kind As Long) As Variant
  Dim a() As Double, off() As Long, u() As Double, v() As Double
  Dim i As Long, j As Long, t As Double, ok As Boolean
  ReDim a(0 To n*(bw+1)-1): ReDim off(0 To n-1)
  ReDim u(0 To bw): ReDim v(0 To bw)
  For i = 0 To n-1
    off(i) = i*(bw+1): a(off(i)) = 200#
    For j = 1 To width
      If i+j < n Then
        If kind <> 1 Or ((i*53 + j*127) Mod 7 = 0 And j <= 1 + (i*43 Mod bw)) Then
          a(off(i)+j) = ((i*3+j*7) Mod 13-6)/7#
        End If
      End If
    Next j
  Next i
  If kind = 2 Then a(off(1)) = 0#: a(1) = 0#
  If kind = 3 Then a(off(0)) = 0#
  If kind = 4 Then
    For j = 1 To bw
      a(off(1)+j) = 0#
    Next j
    a(1) = 0#
  End If
  If kind = 5 Or kind = 6 Then
    ' Force a zero third or fourth pivot after the two-row prefix.
    i = kind - 3
    For j = 0 To i
      a(off(j)+i-j) = 0#
    Next j
  End If
  If kind = 7 Or kind = 8 Then
    ' Shorten just the third or fourth row, leaving its diagonal intact.
    i = kind - 5
    For j = 0 To i-1
      a(off(j)+i-j) = 0#
    Next j
    For j = 1 To bw
      a(off(i)+j) = 0#
    Next j
  End If
  If kind = 9 Then
    For i = 0 To n-1
      For j = 1 To width
        If ((i*17+j*13) Mod 11) < 4 Then a(off(i)+j) = 0#
      Next j
    Next i
  End If
  t = Timer
  ok = P6BandFactor1D(a,off,u,v,n,bw,0.000000000000001)
  Trial = Array(Timer-t,ok,P6BandFactorFailK,a)
End Function
"""


def kernel(module):
    text = module.split("Private Function P6BandFactor1D(")[1].split("End Function")[0]
    return ("Option Explicit\nPrivate P6BandFactorFailK As Long\n"
            "Private Function P6BandFactor1D(" + text + "End Function\n" + DRIVER)


def run(ref):
    path = "src/vba/FEMSolver.bas"
    baseline = subprocess.check_output(["git", "show", ref + ":" + path]).decode("utf8")
    candidate = Path(path).read_text(encoding="utf8")
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.EnableEvents = False
    xl.DisplayAlerts = False
    try:
        w = xl.Workbooks.Add()
        for i, module in enumerate((baseline, candidate)):
            code = kernel(module).replace("Trial", f"Trial{i}").replace("P6BandFactor1D", f"Band{i}")
            w.VBProject.VBComponents.Add(1).CodeModule.AddFromString(code)
        cases = [(131, bw, bw, mode) for bw in (1, 31, 32, 33, 64, 95) for mode in range(5)]
        cases += [(171, bw, width, kind) for bw, width in
                  [(64, 64), (65, 65), (128, 63), (128, 64), (128, 65), (128, 128)]
                  for kind in range(5, 10)]
        timings_cases = [(2000, 128, 128, 0), (2000, 128, 48, 0), (720, 531, 531, 0)]
        for case in cases + timings_cases:
            timings = [[], []]
            seen = None
            for i in ([0, 1, 1, 0]*3 if case in timings_cases else [0, 1]):
                sec, ok, fail, a = xl.Run(f"Trial{i}", *case)
                result = ok, fail, hashlib.sha256(struct.pack(f"<{len(a)}d", *a)).hexdigest()
                if seen is not None:
                    assert seen == result, (case, seen, result)
                seen = result
                timings[i].append(sec)
            if case in timings_cases:
                print(case, [median(t) for t in timings], seen, timings, flush=True)
        print(len(cases)+len(timings_cases), "cases matched")
        w.Close(False)
    finally:
        xl.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("baseline", help="baseline Git revision")
    args = parser.parse_args()
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as cache:
        win32com.__gen_path__ = cache
        win32com.gen_py.__path__ = [cache]
        run(args.baseline)
