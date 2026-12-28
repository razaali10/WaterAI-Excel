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
