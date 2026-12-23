---
description: Audit the Revit model open now against the company standard, then offer an Excel findings register
argument-hint: "[what to focus on, for example: levels and views only]"
---

Audit the Revit model that is open in Revit on this PC. Focus: $ARGUMENTS (if that is empty, do a full audit).

1. Load the company-standards skill.
2. Hand the audit to the model-auditor agent. In its task, include the focus and the rules from the company-standards skill that apply, word for word, with the grading rules.
3. Show the user the summary: the count of findings by severity, the High findings, and what wasn't checked.
4. Ask whether they want the findings as an Excel register, and also as a Word report. If yes, ask which folder to save in, then hand the full findings, the model name and the folder to the report-writer agent.
5. Don't change the model. If the user asks for fixes, list the fixes and ask which ones to make. Before handing those to the modeler agent, tell the user that Revit will show a review window for each change and that they need to click Yes in Revit.
