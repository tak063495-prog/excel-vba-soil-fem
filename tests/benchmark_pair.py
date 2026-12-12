"""Pin baseline/candidate roles independently of filenames and Excel build stamps."""
import argparse
import hashlib
import json
from pathlib import Path
from zipfile import ZipFile

DEFAULT = Path(__file__).with_name("fixtures") / "benchmark_pairs.json"
DLLS = ("soilfem_native_x64.dll", "soilfem_sparse_x64.dll", "soilfem_band_fast_x64.dll")


def digest(path):
    with path.open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()


def identity(book, mode):
    with ZipFile(book) as z:
        project = hashlib.sha256(z.read("xl/vbaProject.bin")).hexdigest()
    libraries = {}
    if mode == "dll":
        libraries = {name: digest(book.parent / name) for name in DLLS}
    return dict(book_sha256=digest(book), vba_sha256=project, dll_sha256=libraries)


def check_pair(baseline, candidate, mode, manifest=DEFAULT):
    books = [Path(p).resolve(strict=True) for p in (baseline, candidate)]
    if books[0].samefile(books[1]):
        raise ValueError("Baseline and candidate refer to the same file")
    actual = [identity(book, mode) for book in books]
    a, b = actual
    if a["book_sha256"] == b["book_sha256"]:
        raise ValueError("Identical workbook contents")
    if a["vba_sha256"] == b["vba_sha256"] and a["dll_sha256"] == b["dll_sha256"]:
        raise ValueError("Identical VBA project and libraries")
    expected = json.loads(Path(manifest).read_text(encoding="utf-8-sig"))[mode]
    for role, record in zip(("baseline", "candidate"), actual):
        if expected[role] != record:
            raise ValueError(f"{role} does not match the pinned {mode} workbook/VBA/DLL hashes")
    return actual


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Print one trusted reference fingerprint for a manifest")
    parser.add_argument("mode", choices=["vba", "dll"])
    parser.add_argument("book", type=Path)
    args = parser.parse_args()
    print(json.dumps(identity(args.book.resolve(strict=True), args.mode), indent=2))
