# Revit Team plugin for Claude Cowork (in testing)

A Cowork plugin that gives Claude three Revit agents for the model open in Revit on the client's PC:

| Agent | What it does | Revit tools it gets |
|---|---|---|
| `model-auditor` | Checks the model against the company standard and lists findings | The 10 read tools only |
| `modeler` | Places families, colours views by a parameter, runs short scripts | The read tools and `place_family`, `color_splash`, `clear_colors`, `execute_revit_code` |
| `report-writer` | Writes the findings to an Excel register or Word report | None |

It also has a `company-standards` skill (the rules the auditor checks) and a `/revit-team:audit-model` command.

Every change to the model opens a **Revit MCP request review** window in Revit, and nothing changes until the user clicks Yes. The plugin can't start Revit, or open, close, save or synchronise models: the user does those in Revit, so changes stay unsaved until the user saves.

## What the client PC needs

- Windows, with Revit set up as in the [Revit setup guide](../Revit-Claude-MCP-Setup-Guide.docx): pyRevit, the `mcp-server-for-revit-python` extension (Step 1), Routes on (Step 2), MCP > Bridge > Connect done (Step 3), and uv installed (Step 5). Steps 4 and 6 (the server on the Desktop and the config entry) are only for using Revit in normal chat. The plugin brings its own copy of the server.
- Claude Desktop, updated, signed in on **Pro, Max, Team or Enterprise**. Cowork and agents aren't on the Free plan.
- Internet the first time the server starts: it downloads Python 3.12 and the server's packages, about 50 MB.

## Build the zip

On your PC, from this folder:

```
python3 build_plugin.py
```

This checks the plugin and writes `Revit-Team-Plugin.zip`. If you have the client's Revit standard, fill in the TO FILL rules in `revit-team/skills/company-standards/SKILL.md` first. Without them, the auditor uses general rules and says the company rules aren't set.

## Install over AnyDesk

Before you connect, get the client's OK to work on their PC, and ask them for a **copy** of a project to test on, never the live central model.

1. **Claude and the plan.** Update Claude Desktop. Check that the account is Pro or higher and that Cowork is in the sidebar.
2. **Revit.** Open the test copy. In pyRevit > Settings > Routes, the orange bar should say the Routes server is listening on `http://127.0.0.1:48884`. On the MCP tab, click Bridge > Connect if it isn't paired.
3. **uv.** In PowerShell, run `uv --version`. If it isn't found, install it as in Step 5 of the setup guide.
4. **Copy the zip.** Send `Revit-Team-Plugin.zip` with AnyDesk's file transfer to `C:\Setup Files`, and extract a copy to `C:\Setup Files\Revit-Team-Plugin`.
5. **First start by hand.** This installs Python and the packages and shows any error. In PowerShell:

   ```
   & "C:\Setup Files\Revit-Team-Plugin\server\start.cmd"
   ```

   It prints `revit-team: first start...`, then `install finished.`, then waits with no prompt. That means it works. Press Ctrl+C, then Y. Later starts skip the install.
6. **Upload the plugin.** In Claude, open Customize > Plugins > Add > Upload plugin, and choose `C:\Setup Files\Revit-Team-Plugin.zip`.
7. **Check the connection.** Start a new Cowork task that runs on this computer, not in the cloud, and type: `List the levels in my current Revit model.` Check that:
   - Claude lists the levels.
   - The Revit tools appear only once. If they also appear as `revit-connector`, Cowork is loading the setup guide's server as well. It still works, but note it.
   - There's no 401 or pairing error.
8. **Test the auditor.** Type `/revit-team:audit-model`. You should get a summary of findings, and no review window should appear in Revit.
9. **Test the modeler.** Type: `Use the modeler agent to colour the walls in the active view by Type Name.` Revit shows a review window. Click Yes and the walls are coloured. Then type `Clear the wall colours`, and click Yes again. Ctrl+Z in Revit should undo a change.
10. **Test the report writer.** Ask for the findings as an Excel register in Documents, and open the file.
11. **Usage.** Open Settings > Usage and note how much one audit used, so you can tell the client what to expect.
12. **Show the client:**
    - Call an agent by name ("use the model-auditor agent to..."), or type `/revit-team:audit-model`.
    - Click Yes or No in each Revit review window.
    - Save in Revit themselves when they're happy with a change.
13. **Finish.** Close AnyDesk, and make sure unattended access isn't left on.

For each test PC, note: the Claude Desktop version, the plan, the Revit version, whether step 7 showed the tools once or twice, how long step 5 took, and the exact text of any error.

## Troubleshooting

- **The Revit tools don't appear in Cowork:** the Cowork task must run on this computer. Run step 5 again to see whether the server starts. Look in Claude's logs folder for a log whose name mentions revit.
- **"uv was not found":** install uv (setup guide, Step 5), then quit Claude from the tray and reopen it.
- **"Use Revit's MCP > Bridge > Connect button to consent and pair this Windows user":** click MCP > Bridge > Connect in Revit, signed in as the same Windows user who uses Claude.
- **Error 401, or Revit can't be reached:** Revit is closed, no model is open, or Routes is off (setup guide, Step 2).
- **A change "timed out":** the user didn't click Yes or No in Revit within about 30 seconds (60 for colours and code). The change can still happen after they click, so check the model before asking again.
- **"The user declined the request in Revit":** the user clicked No in the review window.
- **No agents in normal chat:** that's expected. Agents only run in Cowork and Claude Code. In normal chat the skill and the command still load, but the plugin's server doesn't, so chat uses `revit-connector` from the setup guide.
- **The server won't start, and the Windows user name has brackets in it, such as `Ravi (Office)`:** cmd.exe may misread the plugin's folder path. Note the user name and tell the developer.

## Update or remove

- **Update:** raise the version in `revit-team/.claude-plugin/plugin.json` and in `revit-team/server/start.cmd` (the two must match, and the build checks this). Rebuild and upload again. If Claude doesn't offer to replace the old version, remove it first. The new version installs a fresh Python environment on its first start.
- **Remove:** remove the plugin in Customize > Plugins, then delete `%LOCALAPPDATA%\Programs\RevitTeamMcp`.

## How it's built

- `revit-team/server/upstream/`: unchanged files of [mcp-server-for-revit-python](https://github.com/mcp-servers-for-revit/mcp-server-for-revit-python) (MIT), pinned to commit `6ca46b3`. `build_plugin.py --vendor` downloads that commit and checks its SHA-256. Every build checks each file against `FILES.sha256`.
- `revit-team/server/revit_team_mcp.py`: runs that server unchanged except for three things. It leaves out `launch_revit`, `list_revit_installations`, `open_document`, `close_document`, `save_document` and `sync_with_central`. It adds instructions for Claude: what must be on in Revit, and that each change waits for the user's Yes. And it always uses stdio. The server only connects to `127.0.0.1` and ignores proxy settings.
- `revit-team/server/start.cmd`: started by `.mcp.json` through `cmd.exe`. On first start it finds uv (on PATH, in `%USERPROFILE%\.local\bin`, or from another MCP setup in `%LOCALAPPDATA%\Programs\*Mcp\uv`). It then installs Python 3.12 and the packages in `requirements.txt`, each pinned and checked by SHA-256, into `%LOCALAPPDATA%\Programs\RevitTeamMcp\venv-<version>`.
- The agents limit tools by their full names, `mcp__plugin_revit-team_revit__<tool>`. These depend on the plugin name `revit-team` and the server name `revit`, so the build refuses other names.

**Tested so far, on Linux:**
- The server starts with the pinned packages and serves 14 tools, without the six removed ones.
- `claude plugin validate` passes.
- Claude Code loads the 3 agents, the skill, the command and the server.
- In Claude Code, the auditor gets exactly the 10 read tools and the report writer gets no Revit tools.

**Not tested yet:** anything on Windows, and anything in Cowork, including `start.cmd`, the `cmd.exe` start, and whether Cowork also loads the setup guide's `revit-connector`.
