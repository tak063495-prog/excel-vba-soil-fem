"""Unit tests for check_perf_phase1_excel.py verification guards (Issue #97)."""
from pathlib import Path
import tempfile
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
import check_perf_phase1_excel as mod


def make_dir(root: Path, name: str, book_bytes: bytes, dll_overrides: dict[str, bytes] | None = None) -> Path:
    d = root / name
    d.mkdir()
    b = d / 'book.xlsm'
    b.write_bytes(book_bytes)
    for dll in mod.REQUIRED_DLLS:
        payload = (dll_overrides or {}).get(dll, f'default-{dll}'.encode())
        (d / dll).write_bytes(payload)
    return b


def expect_error(fn, substr: str):
    try:
        fn()
    except ValueError as e:
        assert substr in str(e), f'Expected {substr!r} in {str(e)!r}'
        return
    raise AssertionError(f'Expected ValueError containing {substr!r}')


def main():
    with tempfile.TemporaryDirectory() as td:
        root = Path(td)
        base_book = make_dir(root, 'base', b'BASE_BOOK_BYTES')
        cand_book = make_dir(root, 'cand', b'CAND_BOOK_BYTES')
        same_copy = make_dir(root, 'same', b'CAND_BOOK_BYTES')
        diff_dll = make_dir(root, 'diff_dll', b'CAND_BOOK_BYTES', {'soilfem_native_x64.dll': b'CHANGED_DLL'})

        # Valid pair passes input validation
        mod.validate_inputs(base_book, cand_book)

        # Duplicate path or byte-identical workbook rejected
        expect_error(lambda: mod.validate_inputs(cand_book, cand_book), 'same workbook')
        expect_error(lambda: mod.validate_inputs(cand_book, same_copy), 'byte-identical')

        # DLL mismatch rejected
        expect_error(lambda: mod.validate_inputs(base_book, diff_dll), 'soilfem_native_x64.dll')

        rec_base = dict(build='20261202_MAIN', solver_mode='SPARSE_LDLT', sparse_factors=47, sparse_solves=66, sparse_reason='OK')
        rec_cand = dict(build='20261206_PERF_PHASE1_01', solver_mode='SPARSE_LDLT', sparse_factors=47, sparse_solves=66, sparse_reason='OK')

        # Valid A/B records pass
        mod.validate_ab_records(rec_base, rec_cand, 24568, 24568, 48468, 48468, use_sparse=1)

        # Same build rejected
        expect_error(lambda: mod.validate_ab_records(rec_cand, rec_cand, 24568, 24568, 48468, 48468, use_sparse=1), 'identical build')

        # Swapped baseline/candidate rejected
        expect_error(lambda: mod.validate_ab_records(rec_cand, rec_base, 24568, 24568, 48468, 48468, use_sparse=1), 'Candidate build stamp mismatch')

        # Sparse not used when requested rejected
        rec_band = dict(rec_cand, solver_mode='BAND_LU', sparse_factors=0, sparse_solves=0, sparse_reason='FALLBACK')
        expect_error(lambda: mod.validate_ab_records(rec_base, rec_band, 24568, 24568, 48468, 48468, use_sparse=1), 'SPARSE_LDLT')

        # Wrong 1m row counts rejected
        expect_error(lambda: mod.validate_ab_records(rec_base, rec_cand, 100, 100, 48468, 48468, use_sparse=1), 'Unexpected node row count')

    print('PASS: Issue #97 check_perf_phase1_excel guards verified')


if __name__ == '__main__':
    main()
