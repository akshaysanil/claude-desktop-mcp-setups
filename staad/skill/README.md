# STAAD company standard skill (in testing)

A Claude skill that holds the company's STAAD.Pro standard and the rules for working safely with Bentley's OpenSTAAD MCP Server. With it, Claude checks, builds and designs models the company's way: units, materials, design codes, load cases and combinations, checking limits, model checks and how to grade findings.

It works in **normal chat on every plan, Free included**, alongside the STAAD MCP from the [STAAD setup](../). Cowork users get the same skill inside the [STAAD Team plugin](../cowork-plugin/), so they don't need to upload it separately.

## What's in the standard

**Already set, from R&D's ETABS settings:**
- Concrete C40/32: f'c 32 MPa, E 26,587.2 MPa, ν 0.2, G 11,078 MPa, 25 kN/m³, α 9.9E-6 per °C. Values are also given in kN/m², because STAAD takes them in the model's input units.
- Rebar FY460 and FY420.
- Concrete design to ACI 318-11.
- Seismic and wind values are asked for on every project, never assumed.

**Still TO FILL (Claude uses a general rule and says the company rule isn't set):**
- Units, material names and concrete damping
- Which rebar grade is for main bars and which for ties
- Structural steel grade and the steel design code
- Load case numbering and titles, the combination set, and service combinations
- Utilisation, deflection and drift limits

Until the combination set is filled in, Claude lists the ACI 318-11 §9.2.1 combinations for the engineer to confirm, and never creates combinations without the user's OK.

**Working rules, always on:**
- Check the connection first, and ask which model to use when several STAAD.Pro windows are open.
- Read Bentley's own STAAD instructions before writing a script.
- Run one script at a time, and keep each one under the server's 2-minute limit.
- For a long analysis, ask the user to run it in STAAD.Pro.
- Follow the unit rules, so a model can't come out 1000 times too big or small.
- Save only when needed, and never overwrite a file unless asked.

## Install

On the PC where the STAAD MCP is set up:

1. In Claude, open **Settings > Capabilities** and turn on **Code execution and file creation**. It's called **Create and edit files** in the newer layout. Skills need it, on every plan.
2. Click **Plugins** in the sidebar (or go to claude.ai/plugins), click **Add**, then **Upload plugin**, and choose `STAAD-Company-Standard-Skill.zip`. In older versions of Claude: **Customize > Skills > + > Create skill > Upload a skill**.
3. Check that `staad-company-standard` is listed and switched on.

## Use

Open the model in STAAD.Pro, start a new chat, and name the skill in the first request:

- `Use the STAAD company standard to check the model open in STAAD.Pro.`
- `Using the STAAD company standard, add the C40/32 concrete material and assign it to members 1 to 20.`
- `Using the STAAD company standard, list the load combinations you would create for this model. Don't create them yet.`

Claude still asks before each STAAD script runs, as it does without the skill.

On the Free plan, usage limits are small. Each new chat first reads Bentley's STAAD instructions and then this skill, so expect only a few requests per session. Note how far a Free account gets in testing before promising Free users anything.

## Update the standard

1. Replace each TO FILL in `staad-company-standard/SKILL.md` with the company's rule.
2. On your PC, from this folder, run `python3 build_skill.py`. It checks the skill, writes `STAAD-Company-Standard-Skill.zip`, and says how many TO FILL rules are left.
3. Upload the new zip. If Claude doesn't offer to replace the old one, remove the old one first.
4. If the Cowork plugin is used, rebuild it too (`python3 ../cowork-plugin/build_plugin.py`), because it carries the same file.

## Tested so far

On Linux, the build check passes, and Claude Code loads the skill from the plugin. Not tested yet: uploading it in Claude, and any use with STAAD.Pro.
