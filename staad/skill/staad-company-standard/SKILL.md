---
name: staad-company-standard
description: The company's STAAD.Pro standard and the working rules for Claude with the OpenSTAAD MCP server - units, materials (C40/32 concrete, FY460 and FY420 rebar), design codes (ACI 318-11 for concrete), load cases and combinations, checking limits, model-health checks, grading findings, and safe working (one script at a time, the 2-minute limit, when to save). Use it whenever you read, build, change, analyse, design or check a STAAD.Pro model, when you hand STAAD work to an agent, or when the user asks what the standard says.
---

# Company STAAD.Pro standard

Each rule has a **Company rule** and a **General rule**. Where the company rule says TO FILL, use the general rule and say in your answer that the company rule isn't set. Values marked **per project** change from project to project: ask the user for them on every model, and never reuse values from another model or from an example.

When you hand STAAD work to an agent, copy the rules that apply into its task, with the Working rules and the grading rules, word for word. The agent can't read this skill itself.

To set this up for a company, replace each TO FILL with the company's rule, rebuild the skill (and the plugin, if it's used), and upload it again.

## Before any STAAD work

1. Call `get_status`. If STAAD.Pro isn't connected, stop and tell the user: open STAAD.Pro normally (not with "Run as administrator"), open the model, wait until it has fully loaded, close any message box STAAD.Pro shows, then ask again. If the version is below 25.0.1 (STAAD.Pro 2025), warn that Bentley says some results may be inaccurate on older versions.
2. If `list_instances` shows more than one STAAD.Pro, ask which model to use, and pass its alias as `instance` in every `execute_code` call. Never guess.
3. Call `discover_api`, then `read_skills` with `staad-core` and the Bentley skills the task needs: `staad-geometry`, `staad-properties`, `staad-supports`, `staad-loading`, `staad-analysis`, `staad-results`, `staad-steel-design`, `staad-reports`, `staad-view`, `staad-errors`. Follow their rules. Where this standard is stricter, follow this standard.
4. Name the model you're working on (the file name from `get_status`). Before the first change, remind the user to work on a copy, not the live project file.

## Working rules

- **One STAAD request at a time.** The server runs one script at a time. Never run two scripts, or two agents, against STAAD.Pro at the same time.
- **The 2-minute limit.** The server stops waiting for an `execute_code` call after 120 seconds. Keep each script short. Don't loop over nodes × elements. Keep one script to a few thousand OpenSTAAD calls, and read a large model in parts (for example by member number range) over several calls.
- **"Code execution timed out":** STAAD.Pro may still be working. Don't send the script again. Ask the user to wait until STAAD.Pro is idle and to close any box it shows, then check with `get_status` and read what happened before you go on.
- **"Executor busy":** the server is stuck on an earlier script, and you can't fix that. Ask the user to switch the OpenSTAAD MCP Server extension off and on (Settings > Extensions), or to quit Claude from the system tray and open it again, then start a new request.
- **Long analyses.** If an analysis may take more than about a minute (a large model, P-Delta, response spectrum or time history, many combinations, or the user says it's slow), don't run it yourself. Ask the user to run it in STAAD.Pro and tell you when it has finished, then read the results.
- **Units.** Read `GetInputUnitForLength` and `GetInputUnitForForce` before you enter any value, and convert the user's values into those units. Don't call `SetInputUnits` unless the user asks to change the model's units. Follow staad-core's unit rules exactly: some geometry calls (`AddNode`, `GetNodeCoordinates`) use STAAD's base units (inches) whatever the input units are. After you add geometry, check one length you know and tell the user what you found.
- **Saving.** Save only when the user asks, right before an analysis, or after adding geometry when the next step needs it on disk (supports, loads). Never save during a check. Tell the user each time you saved.
- **Other files.** Open, create or close STAAD files only when the user asks. Write tables to Excel or CSV with `execute_code`'s `output_data_path`, in the folder the user names, with headers like `Fx [kN]`. Leave `overwrite` off unless the user asks to replace that file.
- **Facts only.** Report only values you read from STAAD.Pro, with their units and load case. Copy node, member and load case numbers and names exactly. Never say something was changed unless the script result shows it.

## Units

- **Company rule:** TO FILL. Example: model input in metres and kN; results in kN, kNm, mm and MPa.
- **General rule:** keep the units the model already has. Report forces in kN, moments in kNm, displacements in mm and stresses in MPa. If the model's output units differ, convert the values, and say so.

## Materials

### Concrete C40/32 (company standard)

From the company's ETABS settings. Use the same values in STAAD.Pro unless the user says otherwise.

| Property | Value | Entered with metre and kN input units |
|---|---|---|
| Strength | C40/32: 40 MPa cube, f'c = 32 MPa cylinder | f'c 32,000 kN/m² |
| Modulus of elasticity E | 26,587.2 MPa | 2.65872E7 kN/m² |
| Poisson's ratio | 0.2 | 0.2 |
| Shear modulus G | 11,078 MPa | 1.1078E7 kN/m² |
| Unit weight | 25 kN/m³ | 25 kN/m³ |
| Thermal expansion | 9.9E-6 per °C | 9.9E-6 per °C |
| Damping ratio | TO FILL (STAAD.Pro's default for concrete is 0.05) | |

- **Material name - company rule:** TO FILL. **General rule:** `C40_32` (letters, numbers and underscores only).
- `CreateIsotropicMaterialProperties` takes the values in the current input units (see staad-properties). After you create or change a material, read it back with `GetMaterialPropertyEx` and compare it with this table. An E 1000 times too small or too large means a unit mistake.

### Reinforcement (company standard)

| Grade | Fy | Fu | Expected Fy | Expected Fu |
|---|---|---|---|---|
| FY460 | 460 MPa | 610 MPa | 506 MPa | 670 MPa |
| FY420 | 420 MPa | 558 MPa | 462 MPa | 614 MPa |

Both grades: E 199,948 MPa, unit weight 78.5 kN/m³. In STAAD.Pro concrete design they are the main-bar and secondary-bar yield strengths (FYMAIN and FYSEC). **Which grade is for main bars and which for ties - company rule:** TO FILL. Until it is set, ask the user.

### Structural steel

- **Company rule:** TO FILL (grade, Fy, Fu).
- **General rule:** use the steel material the model already has, report its name and values, and ask before a design that depends on Fy.

## Design codes

- **Concrete - company rule: ACI 318-11.** Bentley's STAAD instructions don't list STAAD.Pro's concrete design code numbers, so never guess one. If the model has a concrete design brief, read its code number with `GetDesignBriefCode`, report it, and ask the user to confirm in STAAD.Pro that it is ACI 318-11. For a new concrete design, ask the user to choose ACI 318-11 in STAAD.Pro, or to give you the code number.
- **Steel - company rule:** TO FILL. **General rule:** use the code of the model's existing design brief and report it. If there is none, ask. The code numbers are in Bentley's staad-steel-design skill, for example 1067 AISC 360-16, 1061 AISC 360-10, 1220 BS EN 1993-1-1, 1032 IS 800:2007 LSD.
- **Steel design command:** use CHECK CODE. Use SELECT (which changes member sizes) only when the user asks for it by name.
- **Seismic (per project):** the seismic design category, Ω0, ρ, SDS, SD1 and the rest change from project to project. Ask for them on every model.
- **Wind (per project):** ask for the code and parameters on every model.

## Load cases

- **Company rule:** TO FILL (numbers and titles). Example: 1 DEAD, 2 SUPERIMPOSED DEAD, 3 LIVE, 4 ROOF LIVE, 5 to 8 WIND +X, -X, +Z, -Z, 9 and 10 SEISMIC X and Z.
- **General rule:**
  - Each primary load case has a clear title and the right load type (Dead, Live, Roof Live, Wind, Seismic...).
  - Self-weight is applied once, in a dead load case, with factor -1 in the gravity direction. That is Y in a STAAD.Pro model unless the model was set up Z-up: check the model's vertical axis as staad-core describes.
  - A primary load case with no loads is a finding, unless it is clearly a placeholder the user made.

## Load combinations

- **Company rule:** TO FILL (the company's combination set, or the code that defines it).
- **General rule:** never make up factors. Before you create combinations, list them for the user (number, title, load cases and factors), and wait for their OK.
- **Reference: ACI 318-11 strength combinations (§9.2.1, Eq. 9-1 to 9-7).** Confirm with the engineer before using them.
  - 1.4D
  - 1.2D + 1.6L + 0.5(Lr or S or R)
  - 1.2D + 1.6(Lr or S or R) + (1.0L or 0.5W)
  - 1.2D + 1.0W + 1.0L + 0.5(Lr or S or R)
  - 1.2D + 1.0E + 1.0L + 0.2S
  - 0.9D + 1.0W
  - 0.9D + 1.0E

  W and E act in each direction and with each sign. The factor on L in the third to fifth combinations may be 0.5, except in garages, places of public assembly, and where L is more than 4.8 kN/m² (§9.2.1(a)). The F, H and T terms are left out here: add them where the project has them.
- **Service combinations for deflection and drift - company rule:** TO FILL. Until they are set, ask the engineer.

## Checking limits

- **Steel utilisation - company rule:** TO FILL. **General rule:** a design ratio up to 1.0 passes, and above 1.0 fails. List the members between 0.9 and 1.0 as close to the limit.
- **Deflection - company rule:** TO FILL. **General rule:** ask the engineer. Common references: ACI 318-11 Table 9.5(b) gives L/180 for flat roofs and L/360 for floors (immediate deflection from live load, where no nonstructural elements that large deflections could damage are attached). For steel beams, L/360 for live load and L/240 for total load are common. For a cantilever, use twice its length as L.
- **Storey drift - company rule:** TO FILL. **General rule:** ask the engineer. For wind, h/400 to h/500 is common practice. For seismic drift, use the limit of the project's seismic code.

## Model checks

In a full model check, check all of these. List each one you couldn't do under Not checked, with the reason.

- **Model:** file name, STAAD.Pro version, input units, vertical axis.
- **Nodes:** duplicate nodes (same coordinates to 1 mm), and nodes that no member, plate or solid uses.
- **Members:** zero length, duplicates (same two nodes), no section property, no material.
- **Plates:** no thickness, no material.
- **Supports:** no supports, or supports at only part of the base. List the support nodes and their types.
- **Materials:** compare with the Materials section.
- **Loads:** compare the load cases and combinations with the sections above. Self-weight missing or applied twice.
- **Design:** the design briefs and their code numbers, compared with Design codes. Members that are in no design brief when the model uses design.
- **Analysis:** analysis status, and the messages from `GetAnalysisWarningMessages` and `GetAnalysisErrorMessages`. Whether results are available. If the model was changed after the last analysis, say the results may be out of date.
- **Results (only if available):** largest support reaction, largest node displacement, and the largest steel design ratio with the members that fail, each with its load case.

## Grading findings

- **High:** the results can be wrong or unsafe. Examples: analysis errors or instability, members or plates without a property or material, no supports, a design ratio above 1.0, deflection or drift above the limit, a design code other than the company's, material values or units that don't match the standard.
- **Medium:** against the standard, but not wrong results on its own. Examples: a combination from the company set missing, self-weight missing or applied twice, names or numbering not to the standard, empty load cases.
- **Low:** tidiness, or worth a look. Examples: unused properties or materials, empty groups, duplicate titles, design ratios between 0.9 and 1.0.

## Report format

- Findings table: No. | Area | Finding | Evidence (node, member and load case numbers, values with units) | Severity | Suggested fix
- The count of findings by severity, and the totals you read (nodes, members, plates, supports, load cases, combinations).
- **Not checked:** each check you couldn't do, and why.
