"""Execute the production save-boundary calculation with exact binary64 inputs."""
from pathlib import Path
import re

import win32com.client


def main():
    source = (Path(__file__).resolve().parents[1] / 'src/vba/FEMFixedStress.bas').read_text(encoding='utf-8-sig')
    helper = re.search(r'^Private Function FSNextSaveTarget\b.*?^End Function', source, re.M | re.S).group()
    assert source.count('saveTarget = FSNextSaveTarget(elapsed, saveEvery, duration)') == 2
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx('Excel.Application')
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    cases = [(0., .1, 1.2, .1), (.6, .1, 1.2, .7), (.6000000000000001, .1, 1.2, .7),
             (.599999998, .1, 1.2, .6), (.5999999995, .1, 1.2, .7),
             (.75, .125, 1.5, .875), (.6, 0., 1.2, 1.2)]
    try:
        wb = app.Workbooks.Add()
        comp = wb.VBProject.VBComponents.Add(1)
        comp.Name = 'Issue109BoundaryQA'
        comp.CodeModule.AddFromString(helper.replace('Private Function', 'Public Function', 1))
        for elapsed, interval, duration, expected in cases:
            target = app.Run("'" + wb.Name + "'!FSNextSaveTarget", elapsed, interval, duration)
            assert abs(target - expected) < 1e-14, (elapsed, interval, target, expected)
        wb.Close(False)
    finally:
        app.Quit()
    print(f'PASS: {len(cases)} production VBA save-boundary cases, including exact 0.6/0.1')


if __name__ == '__main__':
    main()
