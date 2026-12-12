"""Excel regression on the saved_120 directory made by check_checkpoint_srm_request_excel."""
from pathlib import Path
import argparse
import shutil
import tempfile
import numpy as np
import win32com.client

DRIVER = """
Public Function CheckRequest(ByVal folder As String, ByVal fixed As Double, ByVal psi As String, ByVal tol As Double, ByVal bound As Double) As Variant
  SuppressUserMessages = True
  FEMWriteTextSetting "EXPORT_LOAD", folder
  FEMWriteTextSetting "EXPORT_MODE", IIf(Len(folder) = 0, "STAGE", "OFF")
  FEMWriteNumericSetting "SRM_FIXED_FS", fixed
  FEMWriteTextSetting "SRM_PSI_POLICY", psi
  FEMWriteNumericSetting "SRM_TOL", tol
  FEMWriteNumericSetting "SRM_GLOBAL_FS_UPPER", bound
  FEMWriteNumericSetting "SRM_ANALYTIC_UPPER_INTERVAL", IIf(bound > 0, 1, 0)
  FEMInvalidateInputCache
  P0_RunAnalysis
  CheckRequest = Array(ResultStatus, AnalysisMessage, FSS, P3FosWidth, P3FosInterpretation, P3SuccessfulIncrementCount)
End Function
"""


def run(source, dest):
    dest.mkdir(parents=True, exist_ok=False)
    book = dest / "verify.xlsm"
    shutil.copy2(source / "fresh_results.xlsm", book)
    for dll in source.glob("*.dll"):
        shutil.copy2(dll, dest / dll.name)
    original = next(source.glob("*_out/stg03_SRM"))
    parent = original.parent / "stg02_APPLY"
    app = win32com.client.DispatchEx("Excel.Application")
    app.EnableEvents = False
    app.DisplayAlerts = False
    w = None
    try:
        w = app.Workbooks.Open(str(book), 0, False)
        w.VBProject.VBComponents.Add(1).CodeModule.AddFromString(DRIVER)
        prefix = "'" + w.Name + "'!"
        def call(name, *args):
            return app.Run(prefix + name, *args)

        def check(label, frame=None, fs=1.2, psi="CAP", tol=.025, bound=0, reject=False):
            folder = ""
            if frame:
                cp = dest / label
                shutil.copytree(frame, cp)
                if reject:
                    (cp / "gauss.csv").write_text("UNREADABLE_TEST_PAYLOAD\n", encoding="ascii")
                folder = str(cp)
            result = list(call("CheckRequest", folder, float(fs), psi, tol, float(bound)))
            print(label, result, flush=True)
            if reject:
                assert result[0] == "INPUT_ERROR" and "SRM固定Fs・探索モード" in result[1]
                assert result[2] == result[3] == result[5] == 0
            else:
                assert result[0] == "PASS", result
                if fs:
                    assert result[4] == "FIXED_FS_VERIFIED" and abs(result[2]-fs) < 1e-12
            return result

        check("same", original)
        legacy = dest / "legacy"
        shutil.copytree(original, legacy)
        meta = legacy / "meta.txt"
        meta.write_text(meta.read_text(encoding="cp932").replace("SRM_REQUEST_V2", "SRM_REQUEST_V1").replace(";psi=CAP", ""), encoding="cp932")
        check("legacy_v1", legacy, reject=True)
        check("fixed_unused_tol", original, tol=.001)
        check("changed_policy", original, psi="REDUCE", reject=True)
        check("keep", original, psi="KEEP", reject=True)
        check("changed_fixed", original, fs=1.1, reject=True)
        check("fixed_to_search", original, fs=0, reject=True)
        check("parent_new_policy", parent, psi="REDUCE")
        check("search", fs=0, tol=.005, bound=1.004)
        search = dest / "search_saved"
        shutil.copytree(dest / "verify_out/stg03_SRM", search)
        meta = (search / "meta.txt").read_text(encoding="cp932")
        assert "SRM_REQUEST_V2;" in meta and ";psi=CAP;tol=" in meta
        same = check("search_same", search, fs=0, tol=.005, bound=1.004)
        assert abs(same[3]-.004) < 1e-12
        check("search_tighter", search, fs=0, tol=.001, bound=1.004, reject=True)
        check("search_changed_policy", search, fs=0, psi="REDUCE", tol=.005, bound=1.004, reject=True)

        # Issue 148. The fixture uses conventional loads with no set ID.
        m, loads = w.Worksheets("材料データ"), w.Worksheets("載荷")
        for sheet in (m, loads):
            sheet.Unprotect()
        material = m.Range("A2:M2").Value2
        load = loads.Range("A2:J2").Value2
        m.Range("N2").ClearContents()
        assert call("WFPreview") == "PASS"
        check("clean_optional_fields")
        disp, stress = call("WFDisplacements"), call("WFStress")
        m.Range("N2").Value2 = 20
        loads.Range("K2").Value2 = "M000"
        m.Range("A2:N2").ClearContents()
        loads.Range("A2:K2").ClearContents()
        m.Range("A2:M2").Value2 = material
        loads.Range("A2:J2").Value2 = load
        assert m.Range("N2").Value2 is None and loads.Range("K2").Value2 is None
        assert call("WFPreview") == "PASS"
        check("cleared_optional_fields")
        np.testing.assert_allclose(call("WFDisplacements"), disp, atol=1e-10, rtol=1e-9)
        np.testing.assert_allclose(call("WFStress"), stress, atol=1e-8, rtol=1e-9)
        water = w.Worksheets("水条件")
        water.Unprotect()
        water.Range("B3").Value2 = "NONE"
        m.Range("F2:H2").Value2 = ((35., 5., 25.),)
        loads.Range("E4").Value2 = -20.
        assert call("WFPreview") == "PASS"
        check("dry", fs=1.5)
        dry = dest / "verify_out/stg03_SRM"
        plastic = (dry / "plastic_cumulative.csv").read_text().splitlines()[1:]
        assert any(float(r.split(",")[6]) > 0 for r in plastic)
        check("dry_reduce", dry, fs=1.5, psi="REDUCE", reject=True)
        print("PASS", flush=True)
    finally:
        if w is not None:
            w.Close(False)
        app.Quit()


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("source", type=Path)
    p.add_argument("out", type=Path)
    args = p.parse_args()
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as cache:
        win32com.__gen_path__ = cache
        win32com.gen_py.__path__ = [cache]
        run(args.source.resolve(), args.out.resolve())
