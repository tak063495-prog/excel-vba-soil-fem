"""Exercise the actual private CSV routing gate in an owned Excel workbook copy."""
import argparse
import json
from pathlib import Path

import pythoncom
from win32com.client import dynamic

from check_issue104_tangent_reuse_excel import prepare_workspace


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--book', type=Path, required=True)
    ap.add_argument('--out', type=Path, required=True)
    args = ap.parse_args()
    book = prepare_workspace(args.book, args.out)
    app = dynamic.Dispatch(pythoncom.CoCreateInstance('Excel.Application', None, pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch))
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.AutomationSecurity = 1
    records = []
    try:
        wb = app.Workbooks.Open(str(book), UpdateLinks=0)
        for ws in wb.Worksheets:
            ws.Unprotect()
        wb.VBProject.VBComponents('FEMNative').CodeModule.AddFromString('''
Public Function Issue107IoReady(ByVal exportName As String) As Boolean
 Issue107IoReady = FEMNativeIoReady(exportName)
End Function
''')
        macro = "'" + wb.Name + "'!"
        exports = ['node', 'gauss', 'dof', 'plastic']
        for mode, fast, expected in [('BAND', 1, False), ('AUTO', 1, True), ('AUTO', 0, False), ('OFF', 1, False), ('MAT', 1, False)]:
            app.Run(macro + 'FEMNativeSetMode', mode)
            app.Run(macro + 'FEMWriteNumericSetting', 'IO_FAST_PATH', fast)
            ready = [bool(app.Run(macro + 'Issue107IoReady', f'sfn_io_write_{name}_csv')) for name in exports]
            assert ready == [expected] * 4, (mode, fast, ready)
            band_available = bool(app.Run(macro + 'FEMNativeAvailable'))
            if mode == 'BAND':
                assert band_available, 'BAND must still load the band solver DLL'
            records.append(dict(mode=mode, io_fast_path=fast, csv_native_ready=ready, band_available=band_available))
        wb.Close(False)
    finally:
        for wb in list(app.Workbooks):
            wb.Close(False)
        app.Quit()
    report = dict(status='PASS', cases=records)
    (args.out / 'routing.json').write_text(json.dumps(report, indent=2) + '\n')
    print(json.dumps(report, indent=2))


if __name__ == '__main__':
    main()
