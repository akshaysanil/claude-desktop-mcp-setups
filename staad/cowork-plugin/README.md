# STAAD Team plugin for Claude Cowork (in testing)

A Cowork plugin that gives Claude four STAAD.Pro agents for the model open in STAAD.Pro on the user's PC:

| Agent | What it does | Changes the model? |
|---|---|---|
| `model-checker` | Checks geometry, properties, materials, supports, loads, design codes and analysis messages against the company standard, and lists findings | No. It only reads, and never saves |
| `modeler` | Builds or changes geometry, properties, materials, supports, loads and combinations from one clear list | Yes |
| `analysis-designer` | Runs the analysis and steel design (CHECK CODE), then reads reactions, displacements and design ratios and checks them against the limits | Saves the model, as STAAD.Pro needs before an analysis. It changes sizes only if SELECT is asked for by name |
| `report-writer` | Writes the findings or results to an Excel register or workbook, and a Word report | No. It has no STAAD tools |

It also has two commands: `/staad-team:check-model` and `/staad-team:design-check`. It carries the company standard skill `staad-company-standard` from [`../skill/`](../skill/).

**Read-only is a rule, not a lock.** Bentley's server does everything through one tool, `execute_code`, which runs the script Claude writes. So the checker gets the same tool as the modeler, and its read-only limit comes from its instructions. Claude Desktop asks before each STAAD script runs. Read the script before you click Allow, especially the first few times.

The agents run one at a time. The STAAD server runs one script at a time, so agents working in parallel would only wait in a queue.

## What the PC needs

- **The STAAD MCP**, set up as in the [STAAD setup guide](../STAAD_MCP_Setup_Guide.pdf): Windows 11, STAAD.Pro 2025 or newer (R&D has 26.00.02), and Bentley's OpenSTAAD MCP Server extension installed and enabled, with the drives added as Allowed Directories. The plugin has no STAAD server of its own: its agents use the extension's tools. Do the guide's Test 1 in normal chat first.
- **Claude Desktop**, updated, signed in on **Pro, Max, Team or Enterprise**. Cowork and agents aren't on the Free plan. Free users can use the [skill](../skill/) in normal chat instead.
- **STAAD.Pro started normally**, not with "Run as administrator".

## Build the zip

On your PC, from this folder:

```
python3 build_plugin.py
```

This checks the plugin, copies in the skill from `../skill/`, runs `claude plugin validate` (if Claude Code is installed), and writes `STAAD-Team-Plugin.zip`. To set the company rules, fill in the TO FILL rules in `../skill/staad-company-standard/SKILL.md` first.

## Install and test

Use a **copy** of a model, never a live project file.

1. **Check the STAAD MCP.** In normal chat, do Test 1 of the setup guide (the 6 m beam). Keep that model open in STAAD.Pro for the tests below.
2. **Upload the plugin.** In Claude, click **Plugins** in the sidebar, then **Add > Upload plugin**, and choose `STAAD-Team-Plugin.zip`. In older versions of Claude: **Customize > Plugins > Add > Upload plugin**.
3. **Check the tools in Cowork.** Start a new Cowork task that runs **on this computer**, not in the cloud, and type: `Check the STAAD.Pro connection and tell me the model file and its units.` Check that:
   - Claude names the model and its units.
   - The STAAD tools appear only once.
   - Claude asks before it runs a script. Note it if it doesn't.
4. **Test the checker.** Note the time the model file was last saved, then type `/staad-team:check-model`. You should get findings for the beam model, and Claude shouldn't change or save anything: the file's save time stays the same. If the agent says it has no STAAD tools while step 3 worked, note it. That would mean Cowork doesn't pass the extension's tools to agents.
5. **Test the modeler.** Type: `Use the modeler agent to add a primary load case called CLAUDE TEST with no loads.` Allow the script. CLAUDE TEST should appear in STAAD.Pro's load list.
6. **Test the analysis-designer.** Type `/staad-team:design-check reactions and bending moment only`. When asked, let Claude run the analysis. The answer should be 30 kN at each support and 45 kNm at midspan, and Claude should say it saved the model.
7. **Test the report writer.** Ask for the results as an Excel workbook in Documents, and open the file.
8. **Usage.** Open **Settings > Usage** and note how much one check and one design check used.
9. **Show the user:**
   - Call an agent by name ("use the model-checker agent to..."), or type a command.
   - Read each script before clicking Allow.
   - Save in STAAD.Pro yourself when you're happy with a change. Ctrl+Z may not undo every change Claude makes.

For each test PC, note: the Claude Desktop version, the plan, the STAAD.Pro and Windows versions, whether steps 3 and 4 found the STAAD tools, whether Claude asked before each script, and the exact text of any error.

## Troubleshooting

- **The STAAD tools don't appear in Cowork:** the Cowork task must run on this computer. Check that the OpenSTAAD MCP Server extension is enabled (Settings > Extensions), then quit Claude from the tray and reopen it. If they still don't appear, tell the developer: the next version would need its own copy of the server.
- **An agent says it has no STAAD tools, but the main task has them:** tell the developer, with the Claude Desktop version.
- **"Code execution timed out":** STAAD.Pro may still be working, often on an analysis. Wait until STAAD.Pro is idle and close any box it shows, then ask Claude to check the status. For large models, run the analysis in STAAD.Pro yourself, then ask for the results.
- **"Executor busy":** switch the OpenSTAAD MCP Server extension off and on (Settings > Extensions), or quit Claude from the tray and reopen it.
- **No STAAD.Pro instance found:** open STAAD.Pro normally (not as administrator), with the model loaded, then ask again.
- **A path "outside the allowed directories":** add that drive in the extension's settings (see the setup guide).
- **No agents in normal chat:** that's expected. Agents only run in Cowork and Claude Code. In normal chat, upload the [skill](../skill/) and use the extension directly.

## Update or remove

- **Update:** raise the version in `staad-team/.claude-plugin/plugin.json`, rebuild, and upload again. If Claude doesn't offer to replace the old version, remove it first.
- **Remove:** remove the plugin under Plugins (or Customize > Plugins). The STAAD MCP extension stays.

## How it's built

- `staad-team/`: the plugin source (manifest, four agents, two commands). The build adds `skills/staad-company-standard/` from `../skill/`, so the plugin and the uploadable skill always have the same rules.
- **No `.mcp.json`.** The agents use the tools of Bentley's extension, installed by `../setup-staad-mcp.ps1`. A server in the plugin would give Claude every STAAD tool twice. Those tools may be named differently in Cowork and in Claude Code, so the three STAAD agents have no `tools` list and inherit the main task's tools. Only `report-writer` has a list, of built-in file tools (Read, Write, Edit, Bash, Glob, Grep, Skill), so it can't reach STAAD.
- `build_plugin.py` refuses:
  - a `.mcp.json`, a `bin/` folder, or a `skills/` folder in the source
  - a `tools` list on a STAAD agent, or any `mcp__` tool name
  - a STAAD tool in the report writer's list
  - a command that hands work to an agent that doesn't exist

**Tested so far, on Linux:**
- The build checks pass.
- `claude plugin validate` passes, with one warning: no author is set.
- Claude Code loads the 4 agents, both commands and the skill. The three STAAD agents get all tools, and the report writer gets only its 7 file tools.

**Not tested yet:** anything on Windows or in Cowork, including whether Cowork gives the extension's tools to agents, and any run against STAAD.Pro.
