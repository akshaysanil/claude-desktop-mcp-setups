---
description: Check the STAAD.Pro model open now against the company standard, then offer an Excel findings register
argument-hint: "[what to focus on, for example: loads and combinations only]"
---

Check the STAAD.Pro model that is open in STAAD.Pro on this PC. Focus: $ARGUMENTS (if that is empty, do the full model check).

1. Load the staad-company-standard skill.
2. Hand the check to the model-checker agent. In its task, include the focus and, word for word, the skill's Working rules, the sections that apply to the focus (for a full check: Units, Materials, Design codes, Load cases, Load combinations, Checking limits, Model checks), Grading findings and Report format.
3. Show the user the summary: the model, the count of findings by severity, the High findings, and what wasn't checked.
4. Ask whether they want the findings as an Excel register, and also as a Word report. If yes, ask which folder to save in, then hand the full findings, the model name and the folder to the report-writer agent.
5. Don't change the model. If the user asks for fixes, list the fixes and ask which to make. Hand those to the modeler agent, and tell the user that Claude will ask before each script runs, so they should read it and click Allow.
6. Run one STAAD agent at a time, never two at once: the STAAD server runs one script at a time.
