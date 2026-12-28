[Audit.Bot](../README.md) / Evidence

# What the saved files can establish

## Repeat the handoff check

I added a [read-only comparison](../verify_handoff.py) during this retrospective. With Python 3 and openpyxl installed, run `python verify_handoff.py` from the repository root. It reads cached values, compares PRECOMBINE A, B and AK–AM against DATA2 C–G in order and prints aggregate counts. It neither executes VBA nor recalculates formulas. The check is specific to this saved sample.

## Where implementation and recollection differ

I maintained StaffKey and handled corrections. The exported VBA also contains a pending-name handoff to a manager. Its presence documents a capability, not a routine assignment for the nurse manager. The archived demonstration also leaves some sheet protection disabled.

The original SAP/SQL acquisition query, invitation installer, live link manager, reporting dashboard and pharmacy runtime are absent from this sample. I recall the pharmacy workflow comparing administrations with the conditions in force and presenting order comments for review. I can't reconstruct that branch from these files.

The time estimates describe my experience. Neither the sample nor the comparison measures runtime, staff fairness or the clinical accuracy of a flag.

## Another event, review item 10

This is a different event from [review item 16](case.md). Here **57 is the calculation worksheet row**.


You can inspect the example without running macros. Open the workbooks with macros disabled and use the saved values and formulas.

1. In the [calculation workbook](../Sample_Pain_Audit_Calculation_Workbook_UNLOCKED.xlsm), open `PRECOMBINE` row **57**. Inspect `AA57` and `AG57`. The first rule questions the age of the prior assessment. The second questions the change in pain score.
2. Read `AL57` and `AM57` for the two messages prepared for the reviewer. `AN57` selects the row once.
3. In the [review workbook](../Sample_Audit_Review_File_UNLOCKED.xlsm), find row **18** on `REVIEW`. The timing and effectiveness messages appear side by side in columns F and G. The hidden `DATA2` sheet holds the imported values at the same addresses.

### What reconciled in the demonstration data

| Stage | Saved result |
| --- | ---: |
| As-needed medication records in the raw export | 108 |
| Medication records after 15 staff exemptions | 93 |
| Scored assessments assembled from 2,469 documentation rows | 641 |
| Infusion markers selected from 103 observations | 28 |
| Combined timeline rows | 762 |
| Distinct rows sent for review | 114 |

The 114 rows contained **2 completion, 101 timing and 37 effectiveness messages** when counted by populated category cell. Twenty-six rows had two categories. All 114 rows matched the review import across the five transferred fields after normalizing empty values and trimming surrounding spaces.

That comparison checks the handoff between workbooks. It does not establish the clinical accuracy of every rule.

## What retrospective review uncovered

Reconstructing the workflow exposed several places where the intended behavior and the surviving artifacts diverge.

- **Assessment completeness.** Two rules, `IRF3` and `PRF3`, look for `PARTIAL` in column 21 of the scores table. That column holds the numeric score. Status is in column 22. The same rules read a single component letter where the accumulated string appears to be intended. A separate comparison found 21 rows outside the saved queue linked to a partial prior assessment. They are not confirmed clinical misses.
- **Measurement.** The sample uses 103 infusion observations as a denominator while 28 infusion markers enter the timeline. The appropriate denominator depends on which events create an assessment obligation. That definition needs to be settled before interpreting the ratio.
- **Review history.** The bulk review control clears individual override timestamps. A revised version should preserve those decisions and record subsequent changes separately.
- **Version differences.** The medication identifier formula in the exported VBA differs from the saved workbook formula. The available files document the design but cannot reproduce the original production run end to end.

My first step in rebuilding this application would be to create synthetic encounters with expected results agreed on by a clinical reviewer. I would start with missing components, tied timestamps, transfers, repeated infusions and events at the exact timing boundaries.

## Repository guide

| File | What to inspect |
| --- | --- |
| [Audit_Logic.vba](../Audit_Logic.vba) | The main orchestration routine, formula construction, file handling and Outlook handoffs |
| [Sample raw EMR data](../Sample_Raw_EMR_Data.xlsx) | The layout of the separate source tables and the test marker |
| [Calculation workbook](../Sample_Pain_Audit_Calculation_Workbook_UNLOCKED.xlsm) | Event construction, code mapping, chronological ordering and individual rule formulas |
| [Audit review workbook](../Sample_Audit_Review_File_UNLOCKED.xlsm) | The manager’s interface, original findings, action history and embedded workflow procedures |
| [Legacy audit instructions](../Pain_Management_Audit_Instructions.md) | Patient selection, historical assessment requirements, manual chart comparison and reporting |

This repository documents a historical implementation. The surviving files are intended for technical inspection and demonstration. They have not been validated for current clinical use.
