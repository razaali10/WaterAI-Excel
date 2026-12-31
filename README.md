# WaterAI for Excel

**1.4 engineering preview Â· Windows desktop Excel**

Explore how pressure changes across a water distribution network over a day or a week. Select a junction to see its pressure history, switch to a pipe to inspect signed flow, or jump from the network map to the corresponding Excel cell.

WaterAI runs EPANET 2.3.5 compiled to WebAssembly in an Excel task pane. EPyT provides a separate native reference for testing. The add-in runs without a local Python or Node.js installation.

**Release status** â€” The current build is unsigned. A separate clean Windows installation with licensed desktop Excel remains unverified. This preview contains no installer.

## Native Excel inputs and local AI

Import a trusted INP, inspect native tables and review changes by object ID. WaterAI keeps the committed model separate from pending cells and saved hydraulic results. Optional AnythingLLM integration uses MCP to coordinate Excel. EPANET performs the calculations.

[Worksheet and agent guide](GUIDE.md) · [1.4 acceptance results](ACCEPTANCE.md) · [Add-in](addin) · [MCP](mcp) · [Source modules](source)

Version 1.4 describes the worksheet and MCP update. The Windows host and manifest retain the 1.0 identity. This source preview excludes the installer, compiled engines, workbook template and private machine configuration. It requires an existing developer environment. The MCP workflow additionally requires Node.js and local Python.

## Opening a saved workbook after a restart

The updated Windows installer registers a shortcut for the current account. At sign-in it runs `WaterAI.exe serve` on the loopback interface at port 41990. For the first session after installation, open WaterAI from Start. At later sign-ins, allow the host to start and then open the saved workbook directly. The shortcut does not launch Excel or open any models by itself.

After a full Windows restart on the development PC, an unattended check opened Net1, Net3 and L-TOWN in Excel. All three restored their maps, selected links and results. [See the reboot test](VERIFICATION.md#full-windows-reboot) and [inspect the recorded results](reboot-evidence.json).

## When did the pump stop?

In the Net1 example, pump 9 stopped 12 hours, 32 minutes and 34 seconds into the simulation. It restarted at 22 hours, 41 minutes and 30 seconds. At the last event before restart, junction 10 pressure was 108.90 psi. At restart it was 124.48 psi. Both switch events fell between hourly readings.

![Net1 chart showing pump 9 at zero flow for about ten hours as pressure at junction 10 declines](net1.png)

[Inspect the 27 event readings](net1-events.csv)

## What happens when you reopen the file?

WaterAI writes pressure and flow tables, timestamps and map geometry into the workbook. Pin an asset and event before saving. The task pane can then rebuild the view from saved results without the original INP or a new simulation. Keep the original INP for new scenarios.

The workbook retains network locations, IDs and results. Treat it as project data. The interactive view requires the installed local host, WebView2 and access to Microsoft Office.js. The current pilot uses per-user developer registration and a local HTTP service on port 41990.

## Hydraulic comparison

| Network | Duration | Nodes / links | Events | Maximum pressure difference | Maximum flow difference |
|---|---:|---:|---:|---:|---:|
| Net1 | 24 h | 11 / 13 | 27 | 0.00000742 psi | 0.00006070 US gpm |
| Net3 | 24 h | 97 / 119 | 27 | 0.00000712 psi | 0.00049190 US gpm |
| L-TOWN v1.2 | 168 h | 785 / 909 | 2,031 | 0.00000634 m | 0.00021394 mÂ³/h |

The table rounds absolute differences upward. The [machine-readable comparison](benchmarks.csv) gives full precision.

On one Windows PC, each network ran separately on two drives in live Excel. Across the six runs, 6,893,988 pressure and flow values matched native EPyT within the stated tolerances. All six workbooks restored their pinned views with solver and input access blocked. [Read the verification method and limitations](VERIFICATION.md).

## Scope and feedback

The checks cover pressure, flow, event times and saved views. They do not establish design compliance, water-quality accuracy or suitability for a specific utility. For feedback, describe the network size, units, Excel version, expected behavior and observed behavior. Please omit confidential models and infrastructure coordinates.

Built with [OWA EPANET](https://github.com/OpenWaterAnalytics/EPANET) and [epanet-js](https://github.com/modelcreate/epanet-js). Reference checks use [EPyT](https://github.com/OpenWaterAnalytics/EPyT). L-TOWN was developed by KIOS for BattLeDIM 2020.
