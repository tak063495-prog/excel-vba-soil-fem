"""View a genuine V2 coupled search branch with the old and current Excel books.

Run run_groundwater_fixture.ps1 without -Resume on the same saturated_slope_srm
fixture with both builds. Pass the two output directories, oldest first.
"""
import argparse
import hashlib
from pathlib import Path
import shutil
import tempfile

import win32com.client

DRIVER = """
Public Function ViewSaved(ByVal id As String) As String
  On Error GoTo Failed
  SuppressUserMessages = True
  With ThisWorkbook.Worksheets("結果")
    .Unprotect
    .Range("C4").Value2 = "時刻別の図"
    FEM24Refresh ThisWorkbook.Worksheets("結果")
    .Unprotect
    .Range("B8").Value2 = id
  End With
  FSShowTimeFrame
  If Len(FEM24Error) > 0 Then ViewSaved = FEM24Error: Exit Function
  ViewSaved = "PASS"
  Exit Function
Failed:
  ViewSaved = Err.Description
End Function
Public Function FrameFields() As Variant
  Dim p() As Double, e As Long, g As Long
  ReDim p(0 To NumberOfElement * 4 - 1)
  For e = 0 To NumberOfElement - 1
    For g = 0 To 3
      p(4 * e + g) = GWNewPressure(e, g)
    Next g
  Next e
  FrameFields = Array(P3LastCompletedStage, FSTime, FSS, WFDisplacements(), WFStress(), p)
End Function
Public Function TryFrame(ByVal folder As String) As String
  On Error GoTo Failed
  P3LoadTimeFrame folder
  TryFrame = "PASS"
  Exit Function
Failed:
  TryFrame = Err.Description
End Function
"""


def branch(source, version):
    marker, = source.glob("*_out/time_*/S*/branch_only.txt")
    folder = marker.parent
    meta = (folder / "meta.txt").read_text(encoding="cp932")
    assert f"SRM_REQUEST=SRM_REQUEST_V{version};fixed_fs=0." in meta and ";tol=" in meta
    return folder


def hashes(folder):
    return {p.name: hashlib.sha256(p.read_bytes()).digest() for p in folder.iterdir() if p.is_file()}


def inspect(app, source, temp, old, mode, expected=None):
    temp.mkdir()
    book = temp / "saturated_slope_srm.xlsm"
    shutil.copy2(source / book.name, book)
    for dll in source.glob("*.dll"):
        shutil.copy2(dll, temp / dll.name)
    print("Opening", mode, flush=True)
    w = app.Workbooks.Open(str(book), 0, False)
    try:
        w.VBProject.VBComponents.Add(1).CodeModule.AddFromString(DRIVER)

        def call(name, *args):
            return app.Run("'" + w.Name + "'!" + name, *args)

        history = w.Worksheets("時間履歴")
        row, = [i for i in range(2, history.Cells(history.Rows.Count, 1).End(-4162).Row + 1)
                if history.Cells(i, 1).Value2 == old.name]
        history.Unprotect()
        info = history.Range(f"A{row}:M{row}").Value2[0]
        assert info[9] == "SRM_BRANCH"
        reference = (info[1], info[2], info[12])

        def show(folder):
            history.Cells(row, 11).Value2 = str(folder)
            status = call("ViewSaved", old.name)
            print(mode, folder.name, status, flush=True)
            if mode == "before":
                assert "SRM固定Fs・探索モード" in status, status
                return
            assert status == "PASS", status
            result = w.Worksheets("結果")
            caption = result.Range("A8").Value2
            print(caption, flush=True)
            assert result.Shapes("UI24Plot").Width > 0
            assert caption == call("FSStoredCaption") and "SRM_BRANCH" in caption
            if mode == "current":
                assert "保存済み結果" in caption and "再照査なし" in caption
            fields = call("FrameFields")
            assert tuple(fields[:3]) == reference, fields[:3]
            assert all(len(x) > 0 for x in fields[3:]) and any(fields[5])
            if expected is not None:
                assert fields == expected, "Saved time / stage / Fs / displacement / stress / pressure changed"
            return fields

        saved = show(old)
        if mode != "current":
            return saved
        current = branch(source, 3)
        show(current)
        for key, value in [("SRM_TOL", .001), ("SRM_PSI_POLICY", "KEEP"), ("SRM_FIXED_FS", 1.5)]:
            numeric = not isinstance(value, str)
            writer = "FEMWriteNumericSetting" if numeric else "FEMWriteTextSetting"
            reader = "P6ReadSetting" if numeric else "P6ReadTextSetting"
            previous = call(reader, key, value)
            call(writer, key, value)
            assert "SRM固定Fs・探索モード" in call("TryFrame", str(old)), key
            call(writer, key, previous)
        call("FEMWriteNumericSetting", "SRM_FMAX", 2.)
        assert "SRM固定Fs・探索モード" in call("TryFrame", str(current))
        show(old)
        plain = temp / "not_a_branch"
        shutil.copytree(old, plain)
        (plain / "branch_only.txt").unlink()
        assert "SRM固定Fs・探索モード" in call("TryFrame", str(plain))
        for folder in (old, current, plain):
            call("FEMWriteTextSetting", "EXPORT_LOAD", str(folder))
            status = call("WFRun")
            print("resume", status, flush=True)
            assert status.startswith("INPUT_ERROR|")
            assert ("SRM固定Fs・探索モード" if folder == plain else "SRM照査枝") in status
    finally:
        w.Close(False)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("legacy", type=Path)
    parser.add_argument("current", type=Path)
    parser.add_argument("--before", type=Path, help="also reproduce on the original V3 release")
    args = parser.parse_args()
    old = branch(args.legacy.resolve(), 2)
    original = hashes(old)
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as d:
        win32com.__gen_path__ = d
        win32com.gen_py.__path__ = [d]
        app = win32com.client.DispatchEx("Excel.Application")
        app.DisplayAlerts = False
        app.EnableEvents = False
        try:
            expected = inspect(app, args.legacy, Path(d) / "old", old, "legacy")
            if args.before:
                inspect(app, args.before, Path(d) / "before", old, "before")
            inspect(app, args.current.resolve(), Path(d) / "new", old, "current", expected)
        finally:
            app.Quit()
    assert hashes(old) == original
    print("PASS: identical saved fields, unchanged files, strict restart protection")


if __name__ == "__main__":
    main()
