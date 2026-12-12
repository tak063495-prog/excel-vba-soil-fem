# SRM request compatibility and the descending-search floor

An enabled analytic upper interval can shift the descending search away from
the usual 0.1 grid. Both the fresh-failure and reused-gravity-failure branches
now call the same descending search. The last candidate is clamped to 0.2,
which is tried once before reporting nonconvergence at that floor. An analytic
upper bound below 0.2 rejects search mode with an explicit range error. Fixed-Fs
verification remains available independently of this search-range check.

Checkpoints record `SRM_REQUEST=SRM_REQUEST_V2;fixed_fs=...;psi=...`.
The saved policy is the effective CAP, KEEP or REDUCE value. Search mode
also records `;tol=...` with the same 0.001 minimum as the solver.
Fixed verification ignores the unused search tolerance. Nonpositive
fixed-Fs values normalize to search mode, zero. Before reading any mechanical
state, resume checks this request whenever the executed, enabled stage prefix
contains an SRM. Changed, missing or V1 requests invalidate the completed result.
Recalculate from a compatible pre-SRM parent or from the start.
An unchanged completed SRM remains resumable. A pre-SRM parent remains compatible
with a changed fixed factor and runs the newly requested verification.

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
a pre-SRM parent, a V1 result and the manual's load/material reset steps.
The hydrostatic resume uses the existing solver residual limit and also
requires the change in residual to be at most 1e-9.
