---
name: company-standards
description: The company's Revit (BIM) standard - naming of levels, views, sheets and families, required parameters, model-health limits, and how to grade findings. Use it when auditing, checking or changing a Revit model, when handing Revit work to the model-auditor or modeler agent, or when the user asks what the standard says.
---

# Company Revit standard

Each rule has a **Company rule** and a **General rule**. Where the company rule still says TO FILL, use the general rule and say in the result that the company rule isn't set. When you hand Revit work to an agent, copy the rules that apply into its task: the agent can't read this skill itself.

To set this up for a company, replace each TO FILL with its rule, rebuild the plugin, and upload it again.

## Levels

- **Company rule:** TO FILL. Example: `L00 Ground Floor`, `L01 First Floor`, `RF Roof`, `B01 Basement 1`.
- **General rule:** every level has a unique, meaningful name. Revit's default names (`Level 1`, `Level 2`) or copies (`Level 1(1)`) are findings. Two levels at the same elevation are a finding. Levels in order of elevation should also be in order of name.

## Views

- **Company rule:** TO FILL. Example: `<discipline>-<type>-<level>-<description>`, such as `AR-FP-L01-General`.
- **General rule:** names left as `Copy of ...`, `... Copy 1`, or ending in `(1)`, `(2)` are findings. So are views named only with Revit's defaults, such as `Section 1` or `3D View 1`.

## Sheets

- **Company rule:** TO FILL. Example: number `A-101`, `S-201`; name in capitals.
- **General rule:** report the sheet count. The read tools give only the count, not sheet numbers or names, so list sheet numbering under Not checked.

## Families

- **Company rule:** TO FILL. Example: `<Category>_<Description>_<Size>`, such as `Door_Single-Flush_900x2100`.
- **General rule:** type names like `Type 1`, `Default`, or copies ending in a number in brackets are findings.

## Required parameters

- **Company rule:** TO FILL. For each category, list the parameters that must have a value. Example: Doors - `Fire Rating`, `Mark`; Rooms - `Name`, `Number`, `Department`.
- **General rule:** Rooms have a Name and a Number. Check a parameter's sample values with list_category_parameters and report empty ones.

## Model health

- **Warnings - company rule:** TO FILL (the most warnings a model may have). **General rule:** report the total and the critical count. More than 500 warnings, or any critical warning, is a High finding; more than 100 is Medium. The read tools don't give warning types, so list those under Not checked.
- **Linked models - company rule:** TO FILL. **General rule:** list each linked model. A link that isn't loaded is a High finding; one that isn't pinned is Medium.
- **Rooms - general rule:** report rooms that aren't placed, and rooms with an area of 0 or Unknown (usually not enclosed).

## Grading findings

- **High:** breaks coordination or documentation. Examples: duplicate level names or elevations, a linked model not loaded, warnings over the limit, rooms not placed.
- **Medium:** against the company standard but not breaking anything. Examples: names not to the standard, required parameters empty.
- **Low:** tidiness. Examples: leftover copies of views, unused-looking names.
