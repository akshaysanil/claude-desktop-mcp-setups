"""Launcher for the Revit MCP server of the revit-team plugin (Claude Cowork and Claude Code).

The server is mcp-server-for-revit-python by Juan Rodriguez and contributors (MIT licence), commit
6ca46b3 of https://github.com/mcp-servers-for-revit/mcp-server-for-revit-python. Its files in
upstream/ are unchanged copies; build_plugin.py checks them against upstream/FILES.sha256.

Before the server starts, this launcher:
1. leaves out the tools that start Revit, open, close, save or synchronise models, and the list of
   Revit installations (only used to start Revit). The user does those in Revit, so changes stay
   unsaved until the user saves, and Claude never syncs a shared model with central.
2. gives Claude server instructions: what must be on in Revit, and that each change waits for the
   user to click Yes in Revit's review window.
3. always runs over stdio (upstream can also open a local HTTP port when asked to).

The tools that change the model (place_family, color_splash, clear_colors, execute_revit_code) stay.
The pyRevit side of the bridge asks the user to review and allow each of those calls in Revit.

Run by start.cmd as:  python.exe -I revit_team_mcp.py
"""

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
UPSTREAM = os.path.join(HERE, "upstream")

REMOVED_TOOLS = frozenset({
    "launch_revit",
    "list_revit_installations",
    "open_document",
    "close_document",
    "save_document",
    "sync_with_central",
})

INSTRUCTIONS = """\
Revit on this Windows PC, through the pyRevit MCP bridge on 127.0.0.1:48884.

Before the tools work, the user must have Revit open with a model, pyRevit's Routes Server on \
(pyRevit > Settings > Routes), and have clicked MCP > Bridge > Connect once. If a tool says pairing \
is needed, Revit can't be reached, or no document is open, tell the user which of these to do \
instead of retrying.

Every change (place_family, color_splash, clear_colors, execute_revit_code) opens a "Revit MCP \
request review" window in Revit and waits for the user. Before calling one of these, tell the user \
to switch to Revit and click Yes (or No to refuse). If the user doesn't answer within about 30 \
seconds (60 for colours and code), the tool reports a timeout, but the change can still happen when \
they click: check with a read tool before trying again, so nothing is done twice.

These tools can't start Revit, open, close, save or synchronise models: ask the user to do that in \
Revit. Changes stay unsaved until the user saves (Ctrl+S) or synchronises. Remind them to check the \
result first; Ctrl+Z in Revit undoes a change.

execute_revit_code is not sandboxed. Use it only for what the other tools can't do: keep the \
script short, put every change in one named DB.Transaction, print what changed with element IDs, \
and don't read or write files, use the network, or delete elements the user didn't name.
"""


def leave_out_removed_tools():
    """Upstream registers every tool through tools.registration.ReviewedTools while main.py is
    imported. Before that happens, make it skip REMOVED_TOOLS."""
    from tools import registration

    original = registration.ReviewedTools.tool

    def tool(self, **kwargs):
        register = original(self, **kwargs)

        def decorator(function):
            if function.__name__ in REMOVED_TOOLS:
                return function
            return register(function)

        return decorator

    registration.ReviewedTools.tool = tool


def run():
    sys.path.insert(0, UPSTREAM)
    leave_out_removed_tools()
    import main as upstream  # creates the server and registers its tools

    served = {tool.name for tool in upstream.mcp._tool_manager.list_tools()}
    if served & REMOVED_TOOLS:
        sys.exit("revit-team: a removed Revit tool is still registered: "
                 + ", ".join(sorted(served & REMOVED_TOOLS)))
    upstream.mcp._mcp_server.instructions = INSTRUCTIONS
    upstream.mcp.run(transport="stdio")


if __name__ == "__main__":
    run()
