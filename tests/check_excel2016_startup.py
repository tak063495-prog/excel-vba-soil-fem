"""Compare the first EXSSAS solve on disposable Windows Excel copies only.

The baseline uses P0_RunAnalysis. The candidate forces the pre-SVG display
branch twice, checks a low-memory refusal, then uses the preview start button.
A test-only cancellation after the first band solve bounds the run.
"""
import argparse
import hashlib
import json
from pathlib import Path
import re
import shutil
import struct
import uuid
import zipfile

import psutil
import win32api
import win32com.client
import win32con
import win32job
import win32process

STOP = """
  Dim testFile As Integer
  testFile = FreeFile
  Open ThisWorkbook.Path & "\\first.bin" For Binary As #testFile
  Put #testFile, , x
  Close #testFile
  P6RaiseUserCancel
"""
DRIVER = """
Public Function CheckStart(ByVal mode As Long) As String
  SuppressUserMessages = True
  FEM24Error = ""
  If mode = 0 Then
    FEM24Preview
    CheckStart = FEM24Error & "|" & FEMUiMeshPreviewError & "|" & CStr(FEMViewerElementCount)
  Else
    If mode = 1 Then FEM24Run Else P0_RunAnalysis
    CheckStart = ResultStatus & "|" & AnalysisMessage
  End If
End Function
"""


def patch(book, name, marker, replacement):
    cm = book.VBProject.VBComponents(name).CodeModule
    src = cm.Lines(1, cm.CountOfLines)
    assert src.lower().count(marker.lower()) == 1, marker
    i = src.lower().index(marker.lower())
    cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(src[:i] + replacement + src[i + len(marker):])


def polygon_count(data):
    offset = count = 0
    while offset < len(data):
        record, size = struct.unpack_from("<II", data, offset)
        assert 8 <= size <= len(data) - offset
        if record in (3, 86):  # EMR_POLYGON or EMR_POLYGON16
            count += 1
        offset += size
    return count


def use_win32_branches(book):
    """Exercise VBA conditional branches only. Pointers and Excel stay native."""
    modules = []
    for component in book.VBProject.VBComponents:
        cm = component.CodeModule
        if not cm.CountOfLines:
            continue
        src = cm.Lines(1, cm.CountOfLines)
        src, count = re.subn(r"#If Win64 Then", "#If False Then", src, flags=re.I)
        if count:
            cm.DeleteLines(1, cm.CountOfLines)
            cm.AddFromString(src)
            modules.append(component.Name)
    assert "FEMSolver" in modules
    return modules


def check(source, folder, candidate, simulate_win32=False, gravity=None):
    folder.mkdir()
    path = folder / "case.xlsm"
    shutil.copyfile(source, path)
    app = win32com.client.DispatchEx("Excel.Application")
    book = None
    try:
        pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
        proc = psutil.Process(pid)
        job = win32job.CreateJobObject(None, str(uuid.uuid4()))
        kind = win32job.JobObjectExtendedLimitInformation
        info = win32job.QueryInformationJobObject(job, kind)
        info["BasicLimitInformation"]["LimitFlags"] |= win32job.JOB_OBJECT_LIMIT_PROCESS_MEMORY
        limit = 1280 if simulate_win32 else 2048
        info["ProcessMemoryLimit"] = limit * 1024**2
        win32job.SetInformationJobObject(job, kind, info)
        handle = win32api.OpenProcess(win32con.PROCESS_SET_QUOTA | win32con.PROCESS_TERMINATE, False, pid)
        win32job.AssignProcessToJobObject(job, handle)
        handle.Close()
        app.DisplayAlerts = False
        app.EnableEvents = True
        book = app.Workbooks.Open(str(path), 0, False)
        settings = {r[4]: r[2] for r in book.Worksheets("設定").Range("A1:E1000").Value2}
        assert settings["NATIVE_DLL"] == "OFF" and settings["SRM_CACHE_MIB"] == 512
        assert all(settings["P8_" + k] == 1 for k in
                   ("COMPACT_CACHE", "INHERIT", "PREDICT", "SPARSE_COMPARE", "BAND_LU"))
        result = {"build": app.Build, "limit_MiB": limit, "workbook_sha256": hashlib.sha256(source.read_bytes()).hexdigest()}
        stop = STOP
        if simulate_win32:
            result["simulated_win32_modules"] = use_win32_branches(book)
            stop = ('  If P6BandArrayReady(P6FactoredBand) Or Not P8DirectBand32() Then Err.Raise 5\n'
                    '  If Not P6BandArrayReady(OriginalMat) Then Err.Raise 5\n' + stop)
        patch(book, "FEMSolver", "  P6BandSolve1D = True", stop + "  P6BandSolve1D = True")
        book.VBProject.VBComponents.Add(1).CodeModule.AddFromString(DRIVER)
        run = lambda mode: app.Run("'case.xlsm'!CheckStart", mode)
        if gravity:
            app.Run("'case.xlsm'!FEMWriteTextSetting", "EXPORT_LOAD", str(gravity))
            app.Run("'case.xlsm'!FEMWriteTextSetting", "EXPORT_MODE", "STAGE")
            app.Run("'case.xlsm'!FEMInvalidateInputCache")
        elif candidate:
            patch(book, "FEMViewer", "If Val(Application.Build) < 10000 Then Exit Function", "Exit Function")
            patch(book, "FEMSolver", "  P8Available = True",
                  '  If ThisWorkbook.Worksheets("設定").Range("Z1").Value2 = "low" Then freeMB = 300#\n  P8Available = True')
            for attempt in range(2):
                status = run(0)
                print("preview", status, flush=True)
                assert status == "||12117", status
                for page, picture in [("図", "P1Agg_ViewSVG"), ("結果", "UI24Plot")]:
                    assert book.Worksheets(page).Shapes(picture).Type == 13
                if attempt == 0:
                    book.SaveCopyAs(str(folder / "preview.xlsm"))
                    with zipfile.ZipFile(folder / "preview.xlsm") as z:
                        counts = [polygon_count(z.read(n)) for n in z.namelist() if n.endswith(".emf")]
                        assert counts and all(n == 12117 for n in counts), counts
                        result["emf_polygon_counts"] = counts
                    result["preview_peak_MiB"] = proc.memory_info().peak_pagefile / 1024**2
                    app.EnableEvents = False
                    book.Worksheets("設定").Range("Z1").Value2 = "low"
                    status = run(2)
                    print("low", status, flush=True)
                    expected = "帯行列2配列" if simulate_win32 else "帯行列3配列"
                    assert expected in status and not (folder / "first.bin").exists(), status
                    book.Worksheets("設定").Range("Z1").ClearContents()
                    app.EnableEvents = True
                    result["low_memory_refusal"] = True
        status = run(1 if candidate and not gravity else 2)
        print("stop", status, flush=True)
        assert "中断" in status, status
        assert app.EnableEvents
        if simulate_win32:
            log = (folder / "case.xlsm.startup.log").read_bytes()
            assert b"bits=32 BAND n=49136 bw=531 arrays=2" in log and b"BAND32_READY" in log
            result["direct_band_arrays"] = 2
        if gravity:
            log = (folder / "case_out/run.log").read_text(encoding="cp932")
            assert ",2,SRM,1.000," in log and ",LOAD," in log
            trials = [row for row in log.splitlines() if ",TRY,Fs=" in row]
            assert len(trials) == 1 and ",TRY,Fs=1.000" in trials[0], trials
            result["gravity_meta_sha256"] = hashlib.sha256((gravity / "meta.txt").read_bytes()).hexdigest()
            result["srm_fs"] = 1.0
        elif candidate:
            for page, picture in [("図", "P1Agg_ViewSVG"), ("結果", "UI24Plot")]:
                assert all(s.Name != picture for s in book.Worksheets(page).Shapes)
        first = (folder / "first.bin").read_bytes()
        assert len(first) == 49136 * 8 and any(first)
        result.update(first_solve_sha256=hashlib.sha256(first).hexdigest(),
                      peak_MiB=proc.memory_info().peak_pagefile / 1024**2)
        print(result, flush=True)
        return result
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--book", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--simulate-win32", action="store_true", help="Force Win64=False on candidate under 1280 MiB")
    parser.add_argument("--gravity", type=Path, help="Start from a matching stg01_GRAVITY and compare the first SRM solve")
    args = parser.parse_args()
    out = args.out.resolve()
    out.mkdir(parents=True, exist_ok=False)
    with zipfile.ZipFile(Path(__file__).resolve().parents[1] / "delivery/EXSSAS_1m_Phase8_SRM_VBA.zip") as z:
        original = Path(z.extract("P8_VBA.xlsm", out))
    gravity = args.gravity.resolve() if args.gravity else None
    base = check(original, out / "base", False, gravity=gravity)
    candidate = check(args.book.resolve(), out / "candidate", True, args.simulate_win32, gravity)
    assert (out / "base/first.bin").read_bytes() == (out / "candidate/first.bin").read_bytes()
    (out / "report.json").write_text(json.dumps(dict(base=base, candidate=candidate), indent=2))
    print("PASS 49136 doubles")
