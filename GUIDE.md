# WaterAI • Native model inputs | development build 1.4

## Operating the add-in
Open WaterAI in desktop Excel and expand **Model inputs**. Select a trusted INP file with automatic generation enabled, or select a benchmark and choose **Generate Model Worksheets**. Check the displayed sheet names. New sets use unique names when needed. Existing sheets remain available. Only the latest active set supplies the model.

1. Check README, Run, Options and Times for source, units and settings. Blue tables contain model inputs. Run sheets with identifiers, Pressure and Flow contain saved outputs.
2. Edit existing numeric cells in model units. Keep IDs and references as text. For a junction with demand categories, edit Demands instead of the junction base demand. Keep repeated records (curves, demands, vertices and ordered statements) in source order. Filtering is safe. Reordering repeated rows may be interpreted as value edits.
3. Click **Validate Model Worksheets** and review every proposed change. **Apply Worksheet Changes to Model** authorizes that preview. Validation runs again before the commit. Earlier output remains historical. Select **Committed worksheets** and run again. Review the new run ID and model hash. Save as a new workbook to retain inputs, history and interactive views.
4. Refresh creates another set from committed data. Resolve pending changes first. Restore reloads the embedded committed snapshot without simulation. It does not commit outstanding edits. Preserve hidden WI_ sheets and WaterAI settings.
5. Export the committed INP for complete source data. Export Model Input Workbook creates an ordinary input-only XLSX. Keep the full engineering workbook for maps, embedded model and results.

## Integration and limits
build.py assembles the existing add-in and worker from the .base files and worksheet modules. model.js maps source tokens. office.js manages Excel tables and snapshots. panel.js and bridge.js connect manual and live Excel workflows. export.js writes XLSX. mcp.js, read14.py and preview14.py extend the existing server. No solver changes.

Use waterai_preview on registered originals for a dry run. Request only explicitly authorized changes with waterai_edit_excel. Pipe-only scenarios stage edits in live Excel and check the resulting INP digest. Other supported edits use the existing scenario editor before table generation. waterai_live_excel generates a fresh workbook. Poll waterai_status with the job ID. waterai_worksheets accepts job, model and action list, validate, object (section and exact id), inp, xlsx or restore. Restore reads a verified snapshot. It does not open arbitrary files or grant live workbook control. Changed files fail the recorded digest check. Object requests return up to 100 rows. Use exports for longer series. Keep model access local and authorize new scenarios explicitly.

Only existing supported numeric tokens can be edited. Structural changes, references, options, control text and unsupported fields require editing and reimporting the INP. Full source is retained separately. EPANET performs final parsing and hydraulic calculations. Some parser failures have only engine diagnostics. Check model units before editing. Unsupported encodings, uncommon option syntax, numeric GPV curve references and very large or unusual models need further qualification. Excel numeric precision applies. Do not rely on a visible historical map as proof of a fresh simulation.


## Developer layout

The checked-in addin/ui.mjs and mcp/server.mjs are generated files. Run python build.py from source with Python 3.12 and compare ui.mjs, server.mjs and live_worker.py to their deployed counterparts. The host expects the existing epanet-js 0.9.0 runtime, EPANET 2.3.5 WebAssembly and WaterAI.xlsx. Microsoft Office.js loads from Microsoft's CDN. Setup.cs is provided for review only. No installer payload is included.

The Windows integration tests depend on registered desktop Excel, EPyT 2.3.5.2, pywin32, NumPy, openpyxl, XlsxWriter and local model files. The tests are recorded development fixtures with machine-specific paths and run IDs. Review them before use. Run node tests/cases.mjs for the self-contained parser checks. To reproduce live tests in a private lab, stage tests, source modules and MCP helpers in a scratch directory. Generate fresh jobs with trial.py all and trial.py edit, then run node verify.mjs all edit and python independent.py. Adjust job paths and workbook IDs to match the new results. statuscheck.py temporarily instruments the installed task pane and requires an isolated development installation. The test scripts do not reboot Windows.
