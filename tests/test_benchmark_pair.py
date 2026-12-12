"""Run with pytest. No Excel installation required."""
import json
import shutil
from unittest.mock import MagicMock
from zipfile import ZipFile

import pytest

import benchmark_pair as pair
import check_perf_phase5_excel as dll
import compare_vba_band_mesh as vba


@pytest.fixture
def inputs(tmp_path):
    books = []
    for role in ("baseline", "candidate"):
        book = tmp_path / role / "model.xlsm"
        book.parent.mkdir()
        with ZipFile(book, "w") as z:
            z.writestr("xl/vbaProject.bin", role)
        for name in pair.DLLS:
            # The sparse build can be shared in a single-thread exact comparison.
            (book.parent / name).write_text("shared" if "sparse" in name else role)
        books.append(book)
    manifest = tmp_path / "versions.json"
    manifest.write_text(json.dumps({
        mode: {book.parent.name: pair.identity(book, mode) for book in books}
        for mode in ("vba", "dll")
    }))
    return books, manifest


@pytest.mark.parametrize("module", [vba, dll])
def test_cli_rejects_invalid_pairs_before_excel(inputs, module, tmp_path):
    (a, b), manifest = inputs
    copy = tmp_path / "copy.xlsm"
    shutil.copy(a, copy)
    for args in ([], [a], [a, b, b], [a, a], [a, copy], [b, a]):
        tail = [str(tmp_path / "out")] if module is dll else []
        with pytest.raises(SystemExit) as error:
            module.main([*map(str, args), *tail, "--manifest", str(manifest)])
        assert error.value.code == 2
    assert not (tmp_path / "out").exists()


def test_wrong_build_and_dll(inputs):
    (a, b), manifest = inputs
    pair.check_pair(a, b, "dll", manifest)
    shutil.copy(a.parent / pair.DLLS[0], b.parent)
    with pytest.raises(ValueError, match="candidate"):
        pair.check_pair(a, b, "dll", manifest)
    with ZipFile(b, "w") as z:
        z.writestr("xl/vbaProject.bin", "third build")
    with pytest.raises(ValueError, match="candidate"):
        pair.check_pair(a, b, "vba", manifest)
    shutil.copy(a, b)
    with ZipFile(b, "a") as z:
        z.writestr("extra", "different container")
    with pytest.raises(ValueError, match="Identical VBA"):
        pair.check_pair(a, b, "vba", manifest)


@pytest.mark.parametrize("case", ["pass", "disconnect", "different"])
def test_comparison(inputs, monkeypatch, case):
    books, manifest = inputs
    pins = pair.check_pair(*books, "vba", manifest)
    old, new = MagicMock(), MagicMock()
    dispatch = MagicMock(side_effect=[old, new])
    counts = [0, 0]

    def simulate(xl, w, kind, param):
        index = int(xl is new)
        if kind == "mesh":
            counts[index] += 1
            if case == "disconnect" and not index and counts[index] == 3:
                raise ConnectionError("COM disconnected")
        if case == "different" and index and param == 128:
            return "changed factors", 0
        return "same output", index

    if case == "disconnect":
        old.Quit.side_effect = RuntimeError("cannot quit")
    monkeypatch.setattr(vba, "sample", simulate)
    result = vba.compare(books, pins, 4, dispatch)
    assert dispatch.call_count == 2 and counts[1] == 12
    if case == "disconnect":
        assert result["status"] == "INCOMPLETE" and counts[0] == 3
        errors = result["baseline"]["errors"]
        assert errors[0]["stage"] == "mesh/2.0/3" and "COM disconnected" in errors[0]["error"]
        assert errors[1]["stage"] == "Quit"
        assert len(result["compared"]) == 8 and len(result["candidate_only"]) == 12
    elif case == "different":
        assert result["status"] == "DIFFERENT"
        assert result["differences"] == [f"band/128/{i}" for i in (1, 2, 3)]
    else:
        assert result["status"] == "PASS" and len(result["compared"]) == 20
