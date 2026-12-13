"""Run the accepted-load progress observer in a disposable Excel module.

The production declarations and functions are extracted from FEMEngine.bas.  The
test supplies only the solver callbacks used by that small, side-effect-free
observer, so this test does not run a FEM analysis.
"""
import argparse
import csv
import math
from collections import defaultdict
from pathlib import Path

import win32com.client


VBA = Path(__file__).resolve().parents[1] / "src/vba"
ENGINE = (VBA / "FEMEngine.bas").read_text(encoding="utf-8-sig")


def marked(name: str) -> str:
    begin = ENGINE.index("' BEGIN_" + name)
    end = ENGINE.index("' END_" + name, begin)
    return ENGINE[begin:end].replace("' BEGIN_" + name, "").lstrip("\r\n")


STUB = r'''
Private mEvents As String
Public Const P3_ENGINEERING_RESIDUAL As Double = 0.00001

Private Function P2IsFinite(ByVal value As Double) As Boolean
  P2IsFinite = (value = value And Abs(value) < 1E+300)
End Function

Public Sub P6SolverEvent(ByVal eventName As String, ByVal detailText As String)
  If Len(mEvents) > 0 Then mEvents = mEvents & "|"
  mEvents = mEvents & eventName & ":" & detailText
End Sub

Public Sub ClearEvents()
  mEvents = ""
End Sub

Public Function Events() As String
  Events = mEvents
End Function

Public Function Feed(ByVal mode As String, ByVal stepNo As Long, _
                     ByVal totalNewton As Long, ByVal lambdaNow As Double, _
                     ByVal residual As Double) As Boolean
  If stepNo = 1 Then P7ProgressReset mode, totalNewton
  Feed = P7ProgressAccept(lambdaNow, totalNewton, residual)
End Function

Public Function Sequence(ByVal mode As String, ByVal recovered As Boolean) As Boolean
  Dim i As Long, total As Long, lambdaNow As Double, h As Double
  P7ProgressReset mode, 0
  h = 0.0004
  For i = 1 To 25
    If i = 1 Then
      lambdaNow = h
    ElseIf recovered And i > 17 Then
      lambdaNow = h + (i - 1) * 0.0002
    Else
      lambdaNow = h + (i - 1) * 0.00001
    End If
    total = total + 20
    If P7ProgressAccept(lambdaNow, total, 0.000006) Then Sequence = True
  Next i
End Function
'''


def replay_archive(folder, feed, events, clear):
    """Compare real accepted increments to the frozen offline reference windows."""
    def rows(filename):
        with (folder / filename).open(encoding="utf-8-sig", newline="") as stream:
            yield from csv.DictReader(stream)

    attempts = defaultdict(list)
    expected = defaultdict(list)
    for row in rows("attempts.csv"):
        attempts[row["case"]].append(row)
    for row in rows("windows.csv"):
        if row["gain"]:
            expected[row["case"]].append(row)
    cases = list(rows("results.csv"))
    assert cases and {r["case"] for r in cases} == set(attempts)
    checked = 0
    observed_stops = 0
    for result in cases:
        name = result["case"]
        total = 0
        accepted = 0
        stops = []
        clear()
        for a in attempts[name]:
            total += int(a["newton"])
            if a["accepted"] != "True":
                continue
            accepted += 1
            if feed(accepted, float(a["lambda_target"]), total, float(a["relative_residual"])):
                stops.append(accepted)
        assert accepted == int(result["accepted"])
        assert stops == ([int(result["WOULD_STOP"])] if result["WOULD_STOP"] else []), name
        assert not (result["verdict"] == "PASS" and stops), name
        observed_stops += len(stops)
        details = [dict(field.split("=", 1) for field in item.split(":", 1)[1].split(";"))
                   for item in events().split("|") if item]
        assert len(details) == len(expected[name]), name
        for log, ref in zip(details, expected[name]):
            assert log["event"] == ref["event"], (name, log, ref)
            for k, field in (("last", "k"), ("near", "near"), ("newton", "newton"),
                             ("streak", "hit_streak"), ("recent_newton", "recent_hit_newton")):
                assert int(log[k]) == int(ref[field]), (name, k, log, ref)
            for k in ("gain", "step_ratio", "per_newton"):
                if log[k] == "NA":
                    assert k == "per_newton" and not int(ref["newton"])
                else:
                    got = float(log[k].replace(",", "."))
                    assert math.isclose(got, float(ref[k]), rel_tol=1e-10, abs_tol=1e-13), (name, k, got, ref[k])
            checked += 1
    assert checked > 0
    print("ARCHIVE_PASS", len(cases), "histories", checked, "windows", observed_stops, "candidates", flush=True)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--replay", type=Path, help="Folder with attempts.csv, windows.csv and results.csv")
    args = parser.parse_args()
    src = "\n".join([
        "Option Explicit",
        marked("P7_PROGRESS_DECLARATIONS"),
        STUB,
        marked("P7_PROGRESS_FUNCTIONS"),
    ])
    app = win32com.client.DispatchEx("Excel.Application")
    app.DisplayAlerts = False
    book = None
    try:
        book = app.Workbooks.Add()
        module = book.VBProject.VBComponents.Add(1)
        module.CodeModule.AddFromString(src)
        prefix = "'" + book.Name + "'!"

        def feed(k, load, total, residual=6e-6, mode="STOP"):
            return app.Run(prefix + "Feed", mode, k, total, load, residual)

        def events():
            return app.Run(prefix + "Events")

        def clear():
            app.Run(prefix + "ClearEvents")

        for key in ("OFF", "UNKNOWN"):
            assert app.Run(prefix + "Sequence", key, False) is False
            assert events() == ""
        for key in ("STOP", " observe "):
            clear()
            assert app.Run(prefix + "Sequence", key, False) is (key == "STOP")
            text = events()
            assert text.count("P7_PROGRESS_WINDOW") == 3
            assert all(("event=" + event) in text for event in ("WATCH", "CONFIRM", "WOULD_STOP"))
        clear()
        assert app.Run(prefix + "Sequence", "STOP", True) is False
        assert "event=CLEAR" in events() and "event=WOULD_STOP" not in events()
        for first, event in ((.1,"SIGNAL_ONLY"), (.0004,"WOULD_STOP")):
            clear()
            for k in range(1,26):
                # Cumulative counters include 60 iterations of retry work.
                total = 500 + (k-1)*2 + (60 if k >= 19 else 0)
                assert feed(k, first+(k-1)*1e-5, total) is (k == 25 and first < .01)
            assert "event="+event in events() and "recent_newton=108" in events()
        for work, residual in ((0,6e-6), (3,6e-6), (20,1e-6)):
            clear()
            for k in range(1,26):
                assert not feed(k,.0004+(k-1)*1e-5,500+work*k,residual)
            assert "WOULD_STOP" not in events()
        # Rolling costs of 99, 99 and 100. Only the newest three windows count.
        clear()
        total = 500
        assert not feed(1, .0004, total)
        for index, cost in enumerate((40, 25, 34, 40, 26)):
            for offset in range(8):
                k = 2 + index * 8 + offset
                total += cost // 8 + int(offset < cost % 8)
                assert feed(k, .0004 + (k - 1) * 1e-5, total) is (k == 41)
        assert events().count("recent_newton=99") == 2
        assert "recent_newton=100" in events() and "last=41;" in events()
        # One alert per trial even after a clear and a second period of low progress.
        clear()
        for k in range(1, 58):
            residual = 1e-7 if k in (32, 33) else 6e-6
            assert not feed(k, .0004 + (k - 1) * 1e-5, k * 10, residual, "OBSERVE")
        assert events().count("event=WOULD_STOP") == events().count("event=PERSIST") == 1
        assert "event=CLEAR" in events() and events().count("event=WATCH") == 2
        # At exactly 1% load STOP is permitted. Any higher load is diagnostic only.
        for last, expected in ((.01, True), (.0100001, False)):
            clear()
            for k in range(1, 26):
                assert feed(k, last - (25 - k) * 1e-5, k * 10) is (k == 25 and expected)
            assert ("event=WOULD_STOP" if expected else "event=SIGNAL_ONLY") in events()
        for final in (.99, 1.0):
            clear()
            for k in range(1,26):
                assert not feed(k,final if k==25 else .0004+(k-1)*1e-5,k*10)
            assert "WOULD_STOP" not in events()
        for load, work, residual in ((.0003,2,1e-6),(.0005,0,1e-6),(.0005,2,-1.),(.0005,2,1e301)):
            clear()
            assert not feed(1,.0004,1)
            assert not feed(2,load,work,residual)
            assert not feed(3,.0003,0)
            assert events().count("event=INVALID")==1
        clear()
        for k in range(1,34):
            assert not feed(k, .0004+(k-1)*1e-5, k*10, 1e-7 if k in (24,25) else 6e-6)
        assert "event=CLEAR" in events() and events().count("event=WATCH")==2
        if args.replay:
            replay_archive(args.replay, feed, events, clear)
        print("PASS: progress observer, stop, resets, work, recovery and guard cases", flush=True)
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    main()
