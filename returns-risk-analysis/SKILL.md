---
name: returns-risk-analysis
description: Builds a returns (IQ) vs sales risk analysis per product family from an Export sheet, scoring and tiering families as Critical/High/Watch/Medium/Low. Use when the user wants to know which product families are critical, risky or worsening on returns, IQ, IQM or impact data.
metadata:
  shortDescription: "Score product-family return risk from IQ vs sales"
  visibility: public
---

# Returns Risk Analysis

## Purpose & Scope
Turns a system export (one row per product family, last row = Total) into a transparent, formula-driven risk ranking. It answers "which families are critical?" by separating real return/quality problems from ratio effects caused by falling sales. Works for any new export with the same column layout.

## Data definitions (the Export sheet)
- Columns in order: Family Name, Total Impact, IQM Impact, Sales Impact, IQ TY, IQ LY, Sales TY, Sales LY, IQM TY, IQM LY, IQM Development, IQ Share TY, IQ Share LY, Sales Share TY, Sales Share LY.
- Total Impact = IQM Impact + Sales Impact. Positive impact and positive IQM Development = worse.
- IQ = returns, Sales = sales value, IQM = IQ / Sales (return ratio), TY = this year, LY = last year.
- Blank LY = new item; blank TY = phased out. The last row labelled Total is excluded from the analysis and used only for a tie-out.

## Variable Inputs
- `export_sheet` - sheet holding the export. Default: `Export`. If it is missing or headers differ, ask the user to point to the data.
- Assumptions (editable cells on the summary sheet, defaults below; apply defaults if the user is silent, and apply any values the user states):
  - Sales-drop threshold: -10% sales change.
  - Masked-risk threshold: IQM Impact >= 0.25%.
  - Tier cut-offs: Critical >= 50, High >= 35, Medium >= 20.
  - Weights (sum 100): IQM Impact 35, IQ growth 25, IQ share 20, IQM deterioration 20, Sales Impact 0.
  - Full-score caps: IQM Impact 2%, IQ growth 50%, IQ share 5%, IQM development 100%, Sales Impact 2%.
  - Sales-drop discount: 30%.

## Core Methodology
1. **Run the bundled `scripts/build.js` as the AUTHORITATIVE implementation** on the open workbook. Do not hand-write an alternative. If the user gave non-default assumptions, run it first and then edit the assumption cells (they drive every formula). If the export sheet name differs, change the single `EXPORT` constant at the top of the script.
2. **Business logic the script implements (explain it to the user):**
   - Return-driven risk is the real quality risk: IQM Impact, absolute IQ growth, IQ share of total returns, IQM deterioration.
   - A sales drop is NOT extra risk. It inflates IQM mechanically and customers may return earlier sales, so when sales fall by the threshold or more the score is discounted, never increased.
   - Sales Impact is shown for context but carries weight 0 by default.
   - Masked risk: IQM Impact is material but a negative Sales Impact offsets it in Total Impact (these get a Watch tier if not already High or Critical).
   - New items (no LY sales) and phased-out items (no TY sales) are labelled, shown as n/a for changes and never scored as drops.
   - Small volumes are protected by the IQ share weight, so huge percentages on a handful of units do not become critical.
   - Score = sum of component points x (1 - discount when sales dropped). Tier is Critical / High / Watch (masked) / Medium / Low.
3. **Verify** the workbook against the Skill Output checklist below. Fix only genuine gaps, taking style values from `STYLE_BY_SHEET` in `build.js`. Confirm the tier table total ties to the Export Total row and the weights check shows 100.
4. **Report in chat:** name the Critical families and why (real quality signals vs sales-drop effects), the masked-risk watch list, the high-ratio low-volume items that are not critical, and data caveats such as new items without a baseline. Lead with findings, then a small tier table.

## User Preferences
- Visual register: professional, navy headers, tier colour coding. Default unless the user asks otherwise.
- Do not freeze panes unless asked. Do not edit the Export sheet.
- If the user questions a ranking, explain which component drove it and offer to adjust weights, thresholds or the discount instead of overriding the model.

## Skill Output
Sheets in order: `Risk Summary`, `Risk Scoring`, then the user's `Export` (source, untouched). All derived values are live formulas (INDEX/MATCH, COUNTIF, SUMIFS, RANK.EQ, FILTER, IF/MIN/MAX); no pasted numbers.

**Risk Summary**
- Title and one-line subtitle.
- Tier table: Risk Tier, # Families, Total Impact (sum), Share of IQ TY; rows Critical, High, Watch (masked), Medium, Low, Total, plus a tie-out row to the Export Total row.
- Top 10 table: Rank, Family, Risk Tier, Score, Total Impact, IQM Development, Sales Change %, Risk Pattern.
- Bar chart (clustered bar) of the Top 10 scores: title, axis titles (Product family / Risk score 0-100), no legend, data labels, alt text.
- Masked-risk watch list (FILTER-based): Family, IQM Impact, Sales Impact, Total Impact, IQM Development, Sales Change %, IQ Share TY.
- Assumptions block (blue inputs on yellow), weights check cell, "How to read" notes.

**Risk Scoring** (one row per family from Export, header on row 4)
- Family, Risk Tier, Risk Score (0-100), Rank, Risk Pattern (plain-words label), Total Impact, IQM Impact, Sales Impact, IQ TY, IQ LY, IQ Change %, Sales TY, Sales LY, Sales Change %, IQM TY, IQM LY, IQM Development, IQ Share TY, Sales Status, Sales Drop?, IQ Up?, Sales Drop + IQ Up?, Masked Risk?, then points columns (IQM Impact, IQ Growth, Return Materiality, IQM Deterioration, Sales Impact) and Raw Score.
- Conditional formatting: tier colours (Critical red, High orange, Watch yellow, Medium light blue), data bar on score, highlight on the two flag columns.

## Trigger Behavior
- If the export sheet or its headers cannot be found, ask the user where the data is. If the user skips optional assumptions, use the defaults above.

## Skill Iteration
- After running, if the user refines weights, thresholds, the sales-drop logic or the layout, ask whether to update this skill so future runs reflect it.

## General Attributes
- name: `returns-risk-analysis`; version: `1.0.0`.
