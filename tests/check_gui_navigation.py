"""Compare home -> inputs -> results -> home in disposable desktop Excel copies.

python tests/check_gui_navigation.py BASE.xlsm workbook/2DSoilFEM_GUI_20261212.xlsm
Requires Windows Excel, pywin32 and VBA project access for the test probes.
"""
from pathlib import Path
import shutil
import statistics
import sys
import tempfile
import time

import win32com
import win32com.client

PAGES = ["ホーム", "モデル", "材料・接合", "境界・水条件", "施工工程", "解析・保存", "結果"]
ACTIONS = ["Model", "Materials", "Water", "Stages", "Analysis", "Results", "Home"]
PROBE = """
Public Sub GUIQuiet()
  SuppressUserMessages = True
End Sub
Public Function GUIError() As String
  GUIError = FEM24Error
End Function
"""
JUMP_PROBE = """
Public Sub GUIJump(ByVal key As String)
  OpenShortcut key
End Sub
"""


def check(book, revised):
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as folder:
        path = shutil.copy2(book, folder)
        app = win32com.client.DispatchEx("Excel.Application")
        app.DisplayAlerts = False
        app.EnableEvents = True
        try:
            wb = app.Workbooks.Open(path, 0, False)
            assert wb.ActiveSheet.Name == "ホーム"
            prefix = "'" + wb.Name.replace("'", "''") + "'!"

            def run(name, *args):
                return app.Run(prefix + name, *args)

            components = wb.VBProject.VBComponents
            ui = components("FEMStageUi").CodeModule
            ui.InsertLines(ui.CountOfLines + 1, PROBE + (JUMP_PROBE if revised else ""))
            run("GUIQuiet")
            run("FEM24Install")
            run("FEM24Home")
            timings = []
            for _ in range(4):
                start = time.perf_counter()
                for action in ACTIONS:
                    run("FEM24" + action)
                timings.append(time.perf_counter() - start)
                assert not run("GUIError") and app.EnableEvents
            print(book, "seconds", timings, "median after warmup", statistics.median(timings[1:]), flush=True)
            if not revised:
                return
            home = wb.Worksheets("ホーム")
            assert "24,568" in home.Range("A3").Value2 and "12,117" in home.Range("E3").Value2
            start = time.perf_counter()
            run("FEM24Preview")
            assert not run("GUIError"), run("GUIError")
            results = wb.Worksheets("結果")
            assert wb.ActiveSheet.Name == "結果" and "確認済み" in results.Range("A8").Value2
            assert results.ProtectContents and app.EnableEvents
            detail_type = wb.Worksheets("図").Shapes("P1Agg_ViewSVG").Type
            front_type = results.Shapes("UI24Plot").Type
            print("preview seconds", time.perf_counter() - start, "detail/front", detail_type, front_type, flush=True)
            if detail_type == 28:
                assert front_type == 28
            run("FEM24Home")
            for i, page in enumerate(PAGES[1:]):
                for j in (1, 2):
                    key = f"UI24_Jump{i}{j}"
                    shape = home.Shapes(key)
                    assert shape.OnAction.endswith("FEM24Shortcut")
                    run("GUIJump", key)
                    ws = wb.ActiveSheet
                    assert ws.Name == page and ws.Range("C4").Value2 in shape.TextFrame2.TextRange.Text
                    assert not run("GUIError"), run("GUIError")
                    run("FEM24Home")
            for action, page in zip(ACTIONS, PAGES[1:]):
                run("FEM24" + action)
                ws = wb.ActiveSheet
                assert ws.Name == page
                options = ws.Range("C4").Validation.Formula1.replace(";", ",").split(",")
                start = options.index(ws.Range("C4").Value2)
                for i in range(1, len(options) + 1):
                    run("FEM24Next")
                    assert ws.Range("C4").Value2 == options[(start+i) % len(options)]
                    assert ws.ProtectContents and not run("GUIError"), (page, i, run("GUIError"))
                run("FEM24Previous")
                assert ws.Range("C4").Value2 == options[start-1]
                print(page, len(options), "sections PASS", flush=True)
            ws.Range("L4").Value2 = 2
            ws.Range("C4").Value2 = "節点結果"
            assert ws.Range("L4").Value2 == 1
            run("GUIJump", "UI24_Jump11")
            mat = wb.Worksheets("材料データ")
            display = wb.Worksheets("材料・接合")
            value = mat.Range("B2").Value2
            display.Range("B8").Value2 = value + 1
            assert mat.Range("B2").Value2 == value + 1
            run("FEM24Home")
            run("FEM24Materials")
            run("FEM24Home")
            mat.Range("B2").Value2 = value
            run("FEM24Materials")
            assert display.Range("B8").Value2 == value and app.EnableEvents
            run("GUIJump", "UI24_Jump31")
            run("FEM24StageAdd")
            assert wb.Worksheets("ステージ").Range("B4").Value2 == "GRAVITY"
            run("FEM24StageUndo")
            assert wb.Worksheets("ステージ").Range("B4").Value2 is None
            print("PASS shortcuts, paging, write-through, stale refresh, add and undo")
        finally:
            app.EnableEvents = False
            if app.Workbooks.Count:
                app.Workbooks(1).Close(False)
            app.Quit()


if __name__ == "__main__":
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as cache:
        win32com.__gen_path__ = cache
        win32com.gen_py.__path__ = [cache]
        check(Path(sys.argv[1]), False)
        check(Path(sys.argv[2]), True)
