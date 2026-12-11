# Cohesionless zero-dilation stress scaling

For `c=0`, `psi=0`, scaling the previous effective stress and strain increment
by a positive amplitude must scale the returned stress and plastic increment by
that amplitude. The algorithmic tangent must stay unchanged. Previously, fixed
absolute floors in yield, edge and vertex tolerances broke this property. For
example, a plastic or tensile-apex return could become elastic after scaling its
inputs by `1e-12`.

The public material update now evaluates this homogeneous case at a normalized
stress amplitude, using the maximum of the previous stress components and
`E*abs(strain_increment)`. It rescales stresses, plastic strains, multipliers and
yield functions afterwards. The tangent is unchanged by the chain rule. The
material parameters and the existing opt-in zero-tension composite apex are
unchanged. Zero input amplitude, nonzero cohesion, nonzero dilation, and explicit
linear-elastic updates keep the existing update path.

The x87 native material implementation applies the same normalization. Its API
remains version 4, with the optional `sfm_c0_normalization` export identifying
the corrected kernel. Older API 4 DLLs use the corrected VBA material update for
this case; their assembly, tangent and solver kernels remain available. Rebuild
with `native/build_combined.cmd` to retain native material acceleration.

## Verification

`tests/check_cohesionless_scaling_excel.py` runs the actual VBA update over four
synthetic material states and amplitudes from `1e-12` to `1e4`. It reproduces the
former discrepancy, checks the corrected scaling of stress and plastic history,
and independently checks stress reconstruction, three-dimensional yield,
nonnegative multipliers and plastic volume. Existing material self-tests also
run. Evidence is in
`docs/verification/cohesionless_scaling_20261212.json`.

The derivative-substep regression disables normalization only in its isolated
test copy, alongside its existing former near-edge gate. This keeps its original
derivative-retry trigger exercised. Production has no switch disabling scaling.

Native/VBA T6 and Q8 synthetic stage histories, and the residual-Jacobian
regressions, are checked separately. These checks establish material-update
consistency; they do not establish a limiting safety factor for a real slope.

```powershell
python tests/check_cohesionless_scaling_excel.py --book template.xlsm --out scaling-evidence
python tests/check_material_derivative_substeps_excel.py --book template.xlsm --out substep-evidence
```
