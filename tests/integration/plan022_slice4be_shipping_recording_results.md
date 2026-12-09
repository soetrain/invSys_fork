# Plan 022 Slice 4be.4 Shipping recording evidence

## Required endpoint button removed from a published guide

The native packaged regression in `Slice4beManualHowTo.ps1` publishes the Shipping route with its Close button present. A disposable form probe removes the actual runtime button before replay. The test enumerates the displayed form to establish absence, inspects the runner status immediately after Start and after Verify, and reads the sealed evaluation for the exact guide and step. Cleanup reloads the ordinary Shipping form. The same published guide must then reach its endpoint. On the preceding package the removal and restoration checks passed, but the immediate message, Verify explanation and stored failure reason failed (44 pass, three fail). The corrected package passed all 47 checks unattended. Start displayed “Failed at step 8. The Close button is missing from Shipping Shipments / Shell.” Verify saved CONTROL_MISSING at step 8, and the restored form passed using the same publication. Both runs closed Excel, restored the local settings and preserved all five original package hashes.

The isolated test controller used the following worker invocation. It captured station settings before launch, then waited for Excel to close and restored those settings after the worker exited.

```powershell
.\tests\tooling\Test-Slice4beConfigCommands.ps1 -DeployRoot 'deploy/validation-manual-guide-route-missingbutton01' -Phase GREEN -ManualHowToOnly -VisibleExcelForTest -CheckViewerPublishedRead -CompileEvaluationProbesForTest -ViewerStartupPackageStateForTest SavedCopies -WaitForExcelReadyForTest -ExcelReadyReadLimitForTest 40
```

## Manual route and automatic verification, December 8, 2026

The packaged Viewer started a recording, the Operations ribbon opened Shipping, and the author attached a note, edited Ref and selected a local Carrier. Native Tab reached Box and Enter reached Alternative. The initial keyboard test lost both read-only visits and reopening the note erased unattached text. After the fix, the native authoring, publication, automatic Training replay, saved result, renamed Ref and cross-warehouse guide transfer checks passed 28/28. The source field values were excluded from the journal. A fresh run checked in Step through mode could not pass.

An older saved policy omitted Shipping navigation while allowing the rest of the capture. The prior package passed 53 existing checks and failed the new route-completeness assertion. The fixed package passed 54/54. Its stopped close preserves the omission marker. The user can save the permitted portion of that recording.

The guide transfer receipt passed 89/89 on the isolated receipt build. The successful Export handler reports the absolute path it committed. The native manual workflow also checked the displayed path and imported the resulting file into a second warehouse. Original notes and route were retained and the import had no destination run or evaluation.

The automated comparison covered a displayed caption change through the real Shipping form. Independent in-memory variants of the sealed reference and fresh run checked location, type, name, control ID, interaction kind, tab order, missing and extra steps. The destination-binding tests initially failed for Ref and Carrier. The final replay05 package passed 42/42 checks, including an edited local profile value reaching the Shipping form, the local Carrier selection, default verification without an authored conclusion and the button descriptions. All five add-ins compiled. The worker closed Excel, restored settings and verified all five hashes. Coverage of other operator controls and shipment/hold multi-selection remains open.

## Recurrent Shipping launcher disconnect, December 8, 2026

The operator reported HRESULT 80010007 during Start Recording → Shipping. After the dialog closed, the running add-in could read both tables on ShippingBackend. A pristine cold lookup on a read-only copy also succeeded. The exact COM object that disconnected in the live click was unavailable for inspection.

Packaged tests exercised the generated Operations ribbon with a real active recording. A native title-bar close and reopen passed on the predecessor. A disconnected optional sheet code-name read and a disconnected cached form each reproduced the reported surface-stage error (9 PASS / 2 FAIL). Correcting those paths exposed a third failure when the launcher searched unrelated table collections despite the required tables being available on ShippingBackend (13 PASS / 1 FAIL). The corrected lookup starts on the owning backend sheet and retains the legacy fallback. Form replacement rechecks the captured session and workbook.

The final candidate is `deploy/validation-shipping-surface-03`. All five pristine add-ins compiled and Operations passed a cold start. The focused packaged callback and surface run passed 16/16, including refusal with one required table missing and compatibility with a renamed staging tab identified by its VBA code name. The packaged recording regression passed 53/53, including a persistent required-read disconnect, session change, review/save/resume/discard and Shipping observation through reopen. Both runs finished unattended, closed Excel, restored settings and preserved the five package hashes. The static launcher contracts passed 24/24. The refreshed maintenance inventory counts 10 literal and 45 unresolved dynamic calls. Duplicate body candidates fell from 193 to 192 and the largest Shipping module held at 22,379 lines.

## Prior Shipping recording qualification

Last verified 2026-09-14: **40/40 recording checks pass** on the unchanged
candidate. The complete standard-order route reports **1009 PASS / seven existing
D8-A FAIL**, with no harness exception or duplicate check identity. All 1016
checks and 1008 passes from the preceding calibrated run are retained. All 963
comparable passes from the earlier 974-check prepared-fixture route remain;
its four ordering-specific preparation checks are not executed by this route.
The seven unavailable-Auth recreation findings remain unapproved and unresolved.

All five instrumented projects compile before fixtures; Excel closes normally.
Static regeneration preserves all runtime metrics and component line counts,
including all 28 module limits. Final verification preserves 325 package pins,
protected runtime sources and both unrelated user documents; three scripts parse
and 84 local links resolve. No Excel Application Error 1000 is recorded in either
completed calibrated run window. Earlier setup failures below remain evidence;
this is not a general native repair or full Shipping/Release 1 acceptance.
No new build, deployment, full Release 1 chain or human acceptance is claimed.

This test advances D18's comprehensive recorded-control coverage. It adds no
runtime behavior or architecture decision. The frozen runtime is source
`5e2c45a`, candidate `deploy/validation-recording-notice`; no XLAM is rebuilt.
Missing recording evidence would be behavioral RED, but a passing existing
implementation does not require a manufactured failure.

The generated Shipping fixture enables capture through the actual Admin policy
editor before signing in as its Shipping actor. Actual Viewer Start/Stop controls
surround Add, Update Row, Send Hold, Return, Remove, a second Add, To Shipments and
Shipments Sent. The existing Shipping form handlers, independent submission
observer, staging/source checks, captured-workbook checks, unknown-column checks
and unrelated-workbook preservation remain in the same run.

The added assertions require one attempt/result pair per action, a single sequence
with ordinals 1-8, eight distinct ActivityIds, sixteen exact ordered observations,
all four independently observed submitted event IDs and an eighteen-version
integrity-linked journal. Stopped remains a capture lifecycle with no invented
expected conclusion. Earlier activity bytes must remain unchanged. Test output
contains fixed check names and booleans; fixture payloads are not committed.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests/tooling/Test-Slice4beConfigCommands.ps1 `
  -RepoRoot . -DeployRoot deploy/validation-recording-notice -Phase GREEN `
  -CheckActivityEvidence -CheckActivityFoundation -CheckShippingActivity -CheckShippingRecording
```

This standalone Shipping recording does not prove one sequence spanning Admin,
Receiving, Production and Boxing. Those combined role bindings and comprehensive
missing control coverage remain required, as do guide authoring, How-To,
Diagnostic/Compare, import/export and human acceptance. The prior 374-check
recording/evaluation gate retains its independent scope. Pending D8-A findings
remain separate from this evidence addition.

The first standard-order run stops at **283 PASS / one harness failure** in
`ActivityShippingCreateBox`, before Start Recording. The RPC failure is not
behavioral recording RED. A surviving child of the test Excel process has a
verified empty workbook collection and three recognized add-in projects; normal
Quit closes it without forced termination or recovery-file deletion. The verified
Application Error 1000 query finds no events in this run window, so a native
crash cause is not established.

The unchanged retry uses the existing complete Shipping-first route with fixtures
prepared before Shipping probes (`-ShippingBeforeSharedFormsForTest
-PrepareShippingFixturesBeforeProbesForTest`). This ordering previously completed
the expanded Shipping suite. Its diagnostic filename identifies that ordering;
it does not erase the failed standard-order run or substitute for full acceptance.

That retry stops at **6 PASS / one harness failure** during Seed, also before
recording. Its window contains an Excel `ntdll.dll / c0000028` Application Error
1000. The WER-linked recovery instance has no open workbooks; normal Quit reaches
the recovery prompt. **Yes, I want to view these files later** is selected and
visually verified before confirmation. Excel closes and recovered files remain.

The next harness calibration installs Shipping and recording probes once before
fixture/form activity, then explicitly compiles all five instrumented candidate
projects using the existing compile verifier. The existing Shipping route reuses
those installed probes; business owners and on-disk XLAMs are unchanged. All five
compile checks and the no-loaded-forms check pass. This is not a native-crash
repair claim. The first calibrated run completes 1008 PASS / eight FAIL, including
39/40 recording passes. Its only new failed assertion compares the storage hash
with the observation body. The correction excludes only that outer metadata field;
all sixteen complete bodies must match in order and journal integrity remains
independently checked. The repeated complete route supplies the result above.

Ignored evidence under `reports/runtime/` includes the four
`shipping-recording*-green.log` files, compiled/verified summaries, native-window
verification, final package/source/link verification and the regenerated
`shipping-recording-verified-static/` reports. Exact completed result files are:

- `slice4be-shipping-activity/c7f86c3644df40edb5167d95ee820076/shipping-recording-green.json`
  (1008/8, initial body-comparison assertion).
- `slice4be-shipping-activity/28ec64b86c9446e1aaa3ec838553a667/shipping-recording-green.json`
  (1009/7, all 40 recording checks pass).

The full objective remains active. Next protect actual Boxing Make/Unbox activity,
captured-context and exact source references, followed by the combined cross-role
recording; do not substitute this standalone Shipping result for those obligations.
