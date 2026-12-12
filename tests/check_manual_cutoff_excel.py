"""Check the actual buttons in the legacy example on a disposable Excel copy."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import win32com.client

ROOT = Path(__file__).resolve().parents[1]


def run(folder):
    book = folder / "groundwater_cutoff.xlsm"
    with ZipFile(ROOT / "docs/manuals/examples/groundwater_examples.zip") as src:
        book.write_bytes(src.read(book.name))
    app = win32com.client.DispatchEx("Excel.Application")
    app.EnableEvents = False
    app.DisplayAlerts = False
    w = None
    try:
        w = app.Workbooks.Open(str(book), 0, False)
        w.VBProject.VBComponents.Add(1).CodeModule.AddFromString("""
Public Sub QuietCutoff()
  SuppressUserMessages = True
End Sub
Public Function CutoffStatus() As String
  CutoffStatus = ResultStatus & "|" & AnalysisMessage
End Function
""")
        prefix = "'" + w.Name + "'!"
        app.Run(prefix + "QuietCutoff")
        for sheet, caption, target in [
            ("水条件", "水圧プレビュー", "水圧確認"),
            ("操作パネル", "解析前：メッシュを確認", "図"),
            ("図", "このメッシュで解析を開始", None),
        ]:
            ws = w.Worksheets(sheet)
            ws.Activate()
            actions = []
            for shape in ws.Shapes:
                if shape.OnAction and shape.TextFrame2.HasText and shape.TextFrame2.TextRange.Text == caption:
                    actions.append(shape.OnAction)
            assert len(actions) == 1, (sheet, caption, actions)
            print(sheet, caption, actions, flush=True)
            app.Run(prefix + actions[0].split("!")[-1])
            if target:
                assert w.ActiveSheet.Name == target, w.ActiveSheet.Name
        status = app.Run(prefix + "CutoffStatus")
        print(status, flush=True)
        assert status.startswith("PASS|"), status
    finally:
        if w is not None:
            w.Close(False)
        app.Quit()


if __name__ == "__main__":
    with TemporaryDirectory(ignore_cleanup_errors=True) as temp:
        win32com.__gen_path__ = temp
        win32com.gen_py.__path__ = [temp]
        run(Path(temp))
