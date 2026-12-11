# Nonassociated residual recovery

For a nonassociated SRM trial, the matrix used to propose a Newton correction
can contain an elastic apex correction. That correction is absent from the
constitutive stress and internal force. Consequently, it is not part of the
derivative of the nonlinear force residual.

Residual recovery now assembles a separate CSR matrix `J = integral(B' Dalg B)`
from the current material tangents. Its Levenberg–Marquardt equations use
`J'J` and `J'r`, rather than the elastically corrected Newton matrix. This
applies to the native sparse solver and the VBA fallback. The original CSR
matrix, committed displacement, plastic history, stress law, strength, and
nonlinear acceptance criteria are retained. An identically zero material
derivative is valid; it must not acquire a fictitious residual gradient from
an elastic correction.

The separate assembly is limited to nonassociated SRM with an apex or elastic
correction. Coupled flow, mixed displacement/pressure, joints, face supports,
and specialized ground constitutive models retain their existing recovery
path. The extra CSR values are included in the memory guard. Allocation failure
declines the optional assembly, while cancellation propagates normally.

With the explicitly enabled `MC_ZERO_PSI_C0_TENSION_APEX=1`, the c=0, psi=0
composite shear/zero-tension return has a constant zero-stress region. At its
zero-volume boundary, the zero Jacobian is taken as the limiting tangent from
that region. This prevents roundoff in plastic volume from switching to a
columnwise central difference that mixes return regions. The actual stress
return and its flow-cone decomposition are unchanged. The default cap-off
model and the Davis model are unaffected by this tangent selection.

## Verification

Run on Windows with Excel, Python/NumPy/SciPy/pywin32 and the native DLLs next
to a compiled workbook containing the current VBA:

```powershell
python -B tests/check_material_residual_jacobian_excel.py --book <book.xlsm> --out <new-folder>
python -B tests/check_tension_apex_excel.py --book <book.xlsm> --out <another-new-folder>
```

The first check uses synthetic T6 and Q8 patches with a fixed committed state.
It compares the force derivative against independent central differences,
checks native/VBA correction directions, tests a zero-derivative tensile apex,
and checks that assembly leaves the correction matrix and committed history
unchanged. These are regression tests, not slope safety-factor results.

For an actual slope, a completed strength-reduction trial still requires the
original nonlinear force and correction criteria. A numerical stall or an
interrupted trial is not a physical failure bound. One accepted trial does
not establish a critical factor, mesh convergence, or a continuum stability
certificate. Report any analytical upper estimate separately from a failed
nonlinear trial and do not present an unsolved interval midpoint as a solved
state.
