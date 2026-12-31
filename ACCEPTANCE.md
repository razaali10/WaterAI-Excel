# WaterAI 1.4 acceptance record

Windows desktop Excel 16.0, EPANET 2.3.5 WebAssembly and native EPyT 2.3.5.2 on one development PC. Paths in public records are redacted. Run IDs distinguish the scenarios. Earlier 1.0 evidence remains in VERIFICATION.md.

| Scenario | Hours | Events | Compared | Maximum pressure difference | Maximum flow difference | Outside |
|---|---:|---:|---:|---:|---:|---:|
| Net1 |24|27|648|7.4165e-6 psi|0.000060694 GPM|0|
| Net3 |24|27|5,832|7.1121e-6 psi|0.00049190 GPM|0|
| L-TOWN |168|2,031|3,440,514|6.3313e-6 m|0.00021394 m³/h|0|
| L-TOWN p426 intervention |168|2,031|3,440,514|5.9872e-6 m|0.00021394 m³/h|0|

Absolute limits were 0.0001 pressure units and 0.001 flow units. Maxima above are rounded upward. See [full precision, counts, hashes and restoration records](evidence/results14.json).

* **Import and round trip.** Each benchmark generated 29 tables. [Independent checks](evidence/independent.json) covered 17 sections. The remaining table comparisons used the import parser. Unchanged exports were byte-identical and WASM hydraulic rows matched exactly. [Input-only workbook checks](evidence/standalone.json).
* **Agent intervention.** The user requested a change to p426 from 200 mm and C 140 to 10 mm and C 120. Two filename-resolution attempts stalled. After the registered benchmark fix, one prompt in AnythingLLM with Ollama gpt-oss:20b completed run 8698808. The request authorized the scenario. The worker checked original values and the staged digest. [Tool records](evidence/agent-calls.json), [job](evidence/agent14.json), [direct MCP checks](evidence/mcp14.json).
* **Desktop controls.** Net1 blocked Apply before validation, blocked pending export and rejected a 22-inch preview after a change to 20 inches. Fresh authorization committed 20 inches. Both exports opened successfully or matched the committed bytes. All 648 numerical comparisons passed. [Button and export evidence](evidence/buttons.json).
* **Persistence.** [Separate process](evidence/cold.json), [before restart](evidence/before.json), [rehearsal](evidence/rehearsal.json), [actual reboot](evidence/reboot-result.json). After Windows sign-in the host was ready before Excel opened read-only copies with a restore marker. Net1, Net3 and both L-TOWN views, model hashes and result samples passed.
* **Follow-up status fix.** In live Excel, an instrumented task pane clicked Apply, Validate, Apply and Run on a Net1 copy. [Both text fields after each action](evidence/status-test.json) show the old rejection cleared on validation and the historical warning cleared on completion. The new run was 51bb906. The reboot and hydraulic campaign preceded this display-only change. No clean-machine, signing or production qualification is claimed.
