# Verification record

## What was tested

The installed WaterAI 1.0 candidate ran in desktop Excel on one Windows PC. The six workbooks had distinct run IDs. The checks used both Save As and a second Save, then closed and reopened the files in fresh Excel processes. Test automation checked map coverage, event navigation, node and link selection, the selected value and the presence of a trend line. It also checked restoration of the pinned final link and final event with exclusive locks on the installed WebAssembly solver and all three input files.

The native reference was EPyT 2.3.5.0 with EPANET engine version 20305. The audit reran EPyT and compared the model hash, asset IDs, units, hydraulic event times and every saved pressure and signed flow. Both implementations use EPANET. Agreement measures implementation consistency and does not independently validate the physical assumptions.

## Acceptance limits

Absolute pressure differences had to be at most 0.0001 in the input pressure unit. Absolute flow differences had to be at most 0.001 in the input flow unit. No compared values exceeded those limits. Per run, opposite signs occurred for 3 Net3 measurements and 962 L-TOWN measurements near zero. The largest corresponding magnitudes were 0.00006170 US gpm and 0.00016098 m³/h respectively. Avoid interpreting direction near zero from these comparisons.

A modified Net1 test copy was rejected on each drive. The restore check normalizes results to float32 for a checksum. It can detect accidental changes, but it is not a digital signature.

## Deployment limits

Use a folder that allows creating, renaming and replacing files. A restricted second-drive folder prevented Excel from completing saves. A new folder with Modify permission for the current user passed the full suite. Both drives share the same Windows and Office installation.

The Windows installer passed install, repeat install, removal and reinstall checks on the development system. Independent clean-machine testing, trusted publisher signing and organization-specific deployment approval are outstanding. There is no claim of Microsoft endorsement or AppSource publication.

## Full Windows reboot

On December 29, 2026, Excel blocked the first restart attempt. After Excel closed, the second attempt completed. Windows booted at 14:20:56 UTC. The host started at 14:22:27 UTC after sign-in. The one-time test waited for the host without starting it, checked the listener and executable, and opened each original workbook read-only in desktop Excel. No manual add-in launch or hydraulic rerun was required.

| Model | Saved duration | Events | Nodes / links | Selected link | Previous flow | Final flow | Return to final |
|---|---:|---:|---:|---|---:|---:|---:|
| Net1 | 24 h | 27 | 11 / 13 | 9 | 1,909.425 | 1,892.243 | 1,892.243 US gpm |
| Net3 | 24 h | 27 | 97 / 119 | 335 | 13,205.643 | 13,087.224 | 13,087.224 US gpm |
| L-TOWN | 168 h | 2,031 | 785 / 909 | PRV-3 | 7.949 | 7.846 | 7.846 m³/h |

The previous events were at 23 h for Net1 and Net3 and 167 h 55 min for L-TOWN. Each row uses the unit shown in its last column. The test checked the saved workbook hashes, pinned selection, pressure row count, rendered node and link counts, map clicks, event navigation and trend display. The six flow readings matched the worksheet values to three decimal places. Temporary test instrumentation was removed and the original add-in file hash verified.

[Full reboot record](reboot-evidence.json) includes all three model reports, start and finish times, run IDs, host process, exact worksheet flows and displayed values. The user-specific path is generalized. Workbook hashes, link IDs, units and elapsed seconds come from the saved workbook checks. This test covers restoration. The EPyT comparison is a separate test.

### Installer integration

The full reboot used the per-user Startup shortcut before it was integrated into setup. The updated installer was then applied to the existing installation and its shortcut target, working directory and serve argument were verified. An isolated test build redirected installation, registry and shortcut paths and skipped stopping the live host. Installation, repeat installation and shortcut removal passed. Setup preserves an unrelated shortcut at the same location. The integrated installer has not undergone another reboot or an independent clean-machine test. The unsigned installer is withheld.
