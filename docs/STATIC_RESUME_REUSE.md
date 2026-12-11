# Fs=1 reuse after a static checkpoint resume

With `SRM_REUSE_STATIC_FS1=1`, a fresh analysis can reuse its converged
GRAVITY plus APPLY/LOAD prefix for the Fs=1 trial. Previously, restoring the
same accepted prefix left the fresh-run gravity diagnostic at `NONE`, so
SRM unnecessarily replayed the prefix from zero.

The restored state now becomes a reuse candidate after `FEMIoFinishResume`
successfully validates and restores the native checkpoint. Eligibility is
limited to GRAVITY/APPLY/LOAD, committed gravity and a finite current
strength factor of 1. The candidate flag resets at each analysis start.
No `PASS` diagnostic is assigned to the restored gravity stage.

At the actual reuse point, `P3PrepareOutputResidual` reconstructs the target
from accepted locked loads and recomputes the residual of the restored
internal force. The existing residual tolerance, prescribed-displacement
check, supported full static-prefix check, last-completed-stage check,
Fs=1 check, and coupled/mixed/consolidation exclusions all remain in force.
The opt-in setting is still required. General SRM and fixed Fs=1 both use
the accepted prefix only after those checks pass.
The reused SRM stage also obtains its maximum-displacement diagnostic from
the captured displacement field rather than the reset run counter.

The constitutive law, strengths, stiffness, accepted stress/plastic history,
and convergence tolerance are unchanged. A candidate that fails a guard
uses the existing independent replay path. This change does not turn a
failed nonlinear solve into a strength-reduction bound.

Ordinary small-strain MC resumes now also read `plastic_cumulative.csv`
when present. Previously only fixed-stress/deformation modes restored it,
so ordinary MC lost its prior diagnostic accumulation. The reader retains
the saved completeness flag and rejects a malformed present file. Legacy
ordinary checkpoints without the file still report partial/unknown history.
This diagnostic accumulation never enters the constitutive force law.

Run the actual Excel regression on Windows with VBA project access enabled:

```powershell
python -B tests/check_static_resume_reuse_excel.py --book template.xlsm --out results
```

The test uses the public synthetic face-support fixture. It checks fresh,
GRAVITY-resumed and APPLY-resumed fixed Fs=1 calculations, the opt-out cold
replay, general SRM, and a checkpoint with deliberately unbalanced stress.
The unbalanced state must either be rejected by the reader or decline
reuse and converge through an independent replay. The test compares the
actual displacement and stress fields and checks native reuse counters.

For a before-change control, the same script supports
`--expected-restored-reuse 0 --baseline-only` with an old workbook.

`tests/check_static_resume_history_excel.py` additionally applies prescribed
shear to the public synthetic mesh, producing nonzero MC plastic strain.
It checks continuity of the actual cumulative tensor and multiplier after
resume, rejection of a truncated present file, and truthful partial coverage
for a legacy checkpoint without that file. A pre-fix control supports
`--expected-complete 0`.
