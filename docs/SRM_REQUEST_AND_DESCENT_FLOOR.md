# SRM request compatibility and the descending-search floor

An enabled analytic upper interval can shift the descending search away from
the usual 0.1 grid. Both the fresh-failure and reused-gravity-failure branches
now call the same descending search. The last candidate is clamped to 0.2,
which is tried once before reporting nonconvergence at that floor. An analytic
upper bound below 0.2 rejects search mode with an explicit range error. Fixed-Fs
verification remains available independently of this search-range check.

Fixed verification keeps `SRM_REQUEST_V2;fixed_fs=...;psi=...`. It does not
use the search tolerance or ceiling. Search requests use
`SRM_REQUEST_V3;fixed_fs=...;psi=...;tol=...;fmax=...` with a zero fixed
factor. Both the solver and the request use CAP, KEEP or REDUCE, a minimum
tolerance of 0.001 and an effective SRM_FMAX of 3 for values at or below 1.

Before reading any mechanical state, resume checks this request whenever the
executed, enabled stage prefix contains an SRM. A missing request, a V1 request
or a V2 search result cannot establish all required settings. Recalculate
from a compatible pre-SRM parent or from the start. A V2 fixed result with
matching fixed factor and policy remains usable.

For display only, a coupled SRM branch with the branch marker and a matching
V2 search request can be opened without a recorded ceiling. All other
request fields and the normal model, plan and state validations still apply.
A V3 request with a changed ceiling still fails. The figure identifies a
saved branch, which cannot be used to resume construction.

The request is deliberately separate from the mechanical model signature:
changing a future SRM request must not invalidate a compatible static parent.
Existing model, material-policy, stage-plan and hydraulic checks still apply.
Old completed-SRM checkpoints without the request need recalculation or a
compatible pre-SRM parent. They cannot silently restore their old Fs.

## Verification

`tests/check_srm_upper_boundary_excel.py` exercises actual Excel upper-interval
roundtrips and separately labelled synthetic trial responses. The floor cases
cover upper=0.85 with passing threshold 0.22, all trials failing through 0.2,
upper=0.2, upper<0.2, and interval OFF, for both initial-failure branches. These
response substitutions test search control flow, not physical safety factors.

`tests/check_checkpoint_srm_request_excel.py` uses a manufactured hydrostatic rectangle
and actual FEM calculations. It compares saved 1.20 to fresh 1.10, rejects
completed-result reuse after fixed-factor or search-mode changes, verifies
unchanged resume, and compares parent-resumed 1.10 stresses/displacements to a
fresh 1.10 calculation. Missing-request legacy frames are tested separately.
Damaged mechanical payloads in rejection cases establish that the request check
runs before state loading. Original source workbooks remain unchanged.

Run both scripts with `--book <compiled.xlsm> --out <new-folder>`. Use
`--control-flow-only` on the first script to run only response substitutions.
For the additional Excel cases run
`python tests/check_completed_srm_excel.py <new-folder>/saved_120 <second-new-folder>`.
This checks a dry plastic rectangle at Fs 1.50, a 0.004 search interval,
a pre-SRM parent, legacy requests and the manual's load/material reset steps.
For the ceiling regression (#154), the model reaches a lower bound of 1.50
without an analytic upper bound. Identical requests restore that result.
Changing only SRM_FMAX to 1.20 or 2.00 requires a new search. The test
compares each search from the pre-SRM parent with its fresh counterpart,
including displacements, stresses, the reported factor and interpretation.
It also checks normalization of 1 to 3 and fixed-factor compatibility.
The hydrostatic resume uses the existing solver residual limit and also
requires the change in residual to be at most 1e-9.

### Viewing a V2 coupled SRM branch (#156)

Use the DLL ZIP from `9d7b191` for the V2 writer and the updated release
for the V3 writer. For the optional pre-fix control use the DLL ZIP from
`529b9b5`. Extract each into a separate directory. Make a copy of
`tests/fixtures/fixed_stress/saturated_slope_srm.json`. In its settings,
keep SRM_FIXED_FS at 0, set SRM_FMAX to 1.5, SRM_PSI_POLICY to CAP and
SRM_TOL to 0.025. Set SRM_GLOBAL_FS_UPPER and SRM_ANALYTIC_UPPER_INTERVAL
to 0 and SRM_GLOBAL_DAVIS0_FS_UPPER to -1.

Run `tests/run_groundwater_fixture.ps1` once per book with the same
`-Fixture`, `-Flow INCONSISTENT` and separate new output directories.
Omit `-Resume`. From the repository root, run

```powershell
python tests/check_srm_frame_view_excel.py old_output current_output --before pre_fix_output
```

The test opens copies, plots the same saved S frame through the B8 selection,
compares the restored fields and figure caption, and checks that neither
branch can resume construction. It checks the V2 request fields and V3
ceiling independently, then verifies the old frame files remain unchanged.
