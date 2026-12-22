---
description: Run (or read) the analysis and steel design check of the STAAD.Pro model open now, then report reactions, displacements and design ratios against the company limits
argument-hint: "[members, groups or results to focus on, for example: columns only, or reactions only]"
---

Run, or read, the analysis and steel design check of the STAAD.Pro model that is open on this PC. Focus: $ARGUMENTS (if that is empty: support reactions, largest displacements and drift, and steel design ratios for all members).

1. Load the staad-company-standard skill.
2. Before handing anything over, ask the user, in one message:
   - Should Claude run the analysis, or only read the results already in the model? Running it saves the model first, so they should be working on a copy. For a large model, or one that takes more than about a minute to analyse, recommend that they run it in STAAD.Pro themselves.
   - Which steel design code to check to, if the standard's Steel rule says TO FILL and the model has no design brief.
   - The per-project values the run needs, if it adds seismic or wind loads. Never use values from another project.
3. Hand the work to the analysis-designer agent. In its task, include the user's answers, the focus and, word for word, the skill's Working rules, Design codes, Checking limits and Grading findings.
4. Show the user the summary: what was run, whether the model was saved, the solver's warnings and errors, the largest reaction and displacement, the largest design ratio, and every member above 1.0.
5. Ask whether they want the results as an Excel workbook, and also as a Word report. If yes, ask which folder to save in, then hand the results, the model name and the folder to the report-writer agent.
6. Don't change member sizes. If the user wants members resized, list the changes, ask which to make, and hand them to the modeler agent. Run one STAAD agent at a time, never two at once.
