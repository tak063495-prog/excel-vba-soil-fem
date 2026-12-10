"""Never delete existing evidence or input through the Issue #95 test CLI."""
from pathlib import Path
import subprocess
import sys

import pytest


@pytest.mark.parametrize('output_kind', ['existing', 'input_parent', 'missing_input'])
def test_output_guard_preserves_files(tmp_path, output_kind):
    book = tmp_path / 'input.xlsm'
    book.write_bytes(b'preserved workbook')
    out = tmp_path if output_kind == 'input_parent' else tmp_path / 'existing'
    out.mkdir(exist_ok=True)
    marker = out / 'keep.txt'
    marker.write_bytes(b'preserved evidence')
    source = tmp_path / 'missing.xlsm' if output_kind == 'missing_input' else book
    result = subprocess.run([sys.executable, str(Path(__file__).with_name('check_issue95_loading_node_excel.py')),
                             '--book', str(source), '--out', str(out)], capture_output=True)
    assert result.returncode != 0
    assert b'FileNotFoundError' in result.stderr if output_kind == 'missing_input' else b'FileExistsError' in result.stderr
    assert book.read_bytes() == b'preserved workbook'
    assert marker.read_bytes() == b'preserved evidence'
