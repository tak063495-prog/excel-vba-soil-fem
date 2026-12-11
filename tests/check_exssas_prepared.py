"""Read-only audit: a prepared workbook contains the fixture and no old Fs."""
import argparse
import hashlib
import json
from pathlib import Path
import openpyxl
from workbook_audit import modules
from check_embedded_sources import normalize


def main():
    p=argparse.ArgumentParser();p.add_argument('--book',required=True,type=Path);p.add_argument('--fixture',required=True,type=Path);a=p.parse_args()
    before=hashlib.sha256(a.book.read_bytes()).hexdigest()
    f=json.loads(a.fixture.read_text(encoding='utf8'))
    wb=openpyxl.load_workbook(a.book,read_only=True,data_only=False,keep_links=False)
    try:
        for sheet,key in [('節点データ','nodes'),('要素データ','elements'),('材料データ','materials'),('ステージ','stages'),('載荷','loads')]:
            expected=f[key]
            rows=list(wb[sheet].iter_rows(min_row=2,max_row=len(expected)+1,max_col=max(map(len,expected)),values_only=True))
            for index,(actual,wanted) in enumerate(zip(rows,expected)):
                for col,value in enumerate(wanted):
                    assert actual[col]==value or actual[col] is None and value=='',(sheet,index,col,actual[col],value)
        assert wb['水条件']['B4'].value==f['water']['gamma']
        for key,row,col,width in [('profiles',12,1,4),('materials',12,6,5),('boundaries',216,1,6)]:
            expected=f['water'][key]
            for index,wanted in enumerate(expected):
                actual=next(wb['水条件'].iter_rows(min_row=row+index,max_row=row+index,min_col=col,max_col=col+width-1,values_only=True))
                for j,value in enumerate(wanted):
                    assert actual[j]==value or actual[j] is None and value=='',('water',key,index,j,actual[j],value)
            assert wb['水条件'].cell(row+len(expected),col).value is None,('stale water rows',key)
        assert wb['結果節点']['A2'].value is None and wb['ステージ結果']['A2'].value is None
        assert '再解析' in str(wb['結果']['A5'].value)
    finally:wb.close()
    embedded=modules(a.book.read_bytes());root=Path(__file__).resolve().parents[1]
    catalog=json.loads((root/'src/vba/modules.json').read_bytes())
    assert 'WaterFixtureDriver.bas' not in embedded
    for entry in catalog:
        assert embedded[entry['file']]==normalize((root/'src/vba'/entry['file']).read_text(encoding='utf-8-sig')),entry['file']
    assert before==hashlib.sha256(a.book.read_bytes()).hexdigest()
    print(json.dumps(dict(status='PASS',registered_modules=len(catalog),nodes=len(f['nodes']),elements=len(f['elements']),workbook_sha256=before)))


if __name__=='__main__':main()
