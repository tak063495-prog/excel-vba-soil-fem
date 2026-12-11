"""Compare optional native LM corrections with independent dense equations."""
import argparse
import ctypes
import hashlib
import json
from pathlib import Path

import numpy as np


def csr(matrix):
    rows, columns, values = [0], [], []
    for row in matrix:
        indices = np.flatnonzero(row)
        columns.extend(indices.tolist())
        values.extend(row[indices].tolist())
        rows.append(len(columns))
    return np.array(rows, np.int32), np.array(columns, np.int32), np.array(values, np.float64)


def check(dll_path):
    library = ctypes.CDLL(str(dll_path.resolve()))
    function = library.sfslu_regularized_csr
    ip, dp = ctypes.POINTER(ctypes.c_int), ctypes.POINTER(ctypes.c_double)
    function.argtypes = [ctypes.c_int, ctypes.c_int, ip, ip, dp, ip, dp,
                         ctypes.c_double, ctypes.c_double, ctypes.c_double, dp, dp]
    function.restype = ctypes.c_int

    def call(matrix, force, locked, damping, tolerance=1e-9, limit=536870912, corrupt=None):
        rows, columns, values = csr(matrix)
        if corrupt == 'columns':
            columns[0] = -1
        elif corrupt == 'values':
            values[0] = np.nan
        output = np.full(len(matrix), -98765., np.float64)
        metrics = np.zeros(8, np.float64)
        code = function(len(matrix), len(values), rows.ctypes.data_as(ip),
                        columns.ctypes.data_as(ip), values.ctypes.data_as(dp),
                        locked.ctypes.data_as(ip), force.ctypes.data_as(dp),
                        damping, tolerance, limit, output.ctypes.data_as(dp),
                        metrics.ctypes.data_as(dp))
        return code, output, metrics

    rng = np.random.default_rng(20261211)
    records = []
    for n in [12, 37, 96]:
        original = rng.normal(size=(n, n))
        original[rng.random((n, n)) > .23] = 0
        original += np.eye(n)*2
        original[:, -1] = original[:, 0]  # Rank-deficient nonsymmetric operator.
        for spread in [0, 9]:
            matrix = original*np.logspace(-spread, spread, n)
            force = rng.normal(size=n)
            locked = (rng.random(n) < .2).astype(np.int32)
            locked[0] = 0
            for damping in [1e-8, 1e-4, .1, 100.]:
                a = matrix.copy()
                a[locked != 0, :] = 0
                a[:, locked != 0] = 0
                scale = np.sqrt(np.sum(a*a, axis=0))
                scale[scale < 1e-30] = 1
                normalized = a/scale
                b = np.where(locked != 0, 0, force)
                rhs = normalized.T@b
                normal = normalized.T@normalized + np.diag(np.where(locked != 0, 1, damping))
                expected = np.linalg.solve(normal, rhs)
                code, displacement, metrics = call(matrix, force, locked, damping)
                assert code == 0, (n, spread, damping, code, metrics)
                actual = displacement*scale
                error = float(np.linalg.norm(actual-expected)/max(1., np.linalg.norm(expected)))
                residual = float(np.linalg.norm(rhs-normal@actual)/np.linalg.norm(rhs))
                assert error < 5e-7 and residual < 1e-9, (error, residual, metrics)
                assert np.all(displacement[locked != 0] == 0)
                assert metrics[0] <= 1e-9 and metrics[1] == 1
                records.append(dict(n=n, column_scale_decades=spread, damping=damping,
                                    scaled_solution_difference=error,
                                    independent_normal_residual=residual,
                                    native_normal_residual=float(metrics[0])))
    matrix = np.array([[2., 1., 0.], [-1., 3., 2.], [1., 0., 4.]])
    force, locked = np.ones(3), np.zeros(3, np.int32)
    failures = []
    for label, options in [('memory', dict(limit=1)), ('column', dict(corrupt='columns')),
                           ('nan', dict(corrupt='values')), ('damping', dict(damping=0)),
                           ('tolerance', dict(tolerance=0))]:
        arguments = dict(damping=1e-8)
        arguments.update(options)
        code, output, _ = call(matrix, force, locked, **arguments)
        assert code != 0 and np.all(output == -98765), (label, code, output)
        failures.append(dict(case=label, code=code, output_untouched=True))
    code, output, _ = call(matrix, np.zeros(3), locked, 1e-8)
    assert code != 0 and np.all(output == -98765)
    failures.append(dict(case='zero_normal_rhs', code=code, output_untouched=True))
    return dict(passed=True, dll_sha256=hashlib.sha256(dll_path.read_bytes()).hexdigest(),
                cases=records, rejection_checks=failures,
                max_scaled_solution_difference=max(r['scaled_solution_difference'] for r in records),
                max_independent_normal_residual=max(r['independent_normal_residual'] for r in records))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--dll', type=Path, required=True)
    parser.add_argument('--out', type=Path, required=True)
    args = parser.parse_args()
    result = check(args.dll)
    args.out.write_text(json.dumps(result, indent=2), encoding='utf8')
    print(json.dumps({k:v for k,v in result.items() if k not in ['cases', 'rejection_checks']}))
