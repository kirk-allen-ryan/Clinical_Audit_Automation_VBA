[Audit.Bot](../README.md) / Engineering

# When does a collection of rows become an assessment?

The hospital stored pieces of a single observation as separate events. The first challenge was deciding which pieces belonged together. The next was letting one assessment serve two purposes without counting it twice.


The export contained separate records for pain scores, locations, interventions and other documentation. An encounter identifier identified the hospital visit, but it could not say which entries belonged to the same assessment.

On the calculation workbook’s `SCORES` sheet, the script built that relationship a column at a time.

| Columns | Decision |
| --- | --- |
| `Q` | Anchor a group to its opening timestamp. Keep entries from the same encounter within five rounded minutes of that opening. |
| `R:S` | Translate clinical codes into letters and accumulate the letters observed in the group. |
| `T:U` | Extract a numeric score from a supported scale and retain it at a qualifying group boundary. |
| `V` | Treat zero as complete. For a positive score, check location, laterality, quality, pharmacological and non-pharmacological interventions, and negative impact. |
| `X` | Number scored assessments within the encounter so later rules can retrieve the preceding or following score. |

Anchoring the group matters. Imagine entries at 08:00, 08:04 and 08:08. Each adjacent pair is only four minutes apart. Comparing each entry with the opening time starts a new group at 08:08 and prevents a long chain of entries from becoming one assessment.

## Give each event its clinical context

Consider this illustrative sequence within one encounter.

| Time | Record | How the audit uses it |
| --- | --- | --- |
| 08:00 | Complete assessment, pain score 7 | Baseline for the IV dose |
| 08:10 | IV medication | Starts a follow-up window |
| 08:18 | Infusion record | Adds a separate event to the same timeline |
| 08:30 | Complete assessment, pain score 4 | Follow-up for the IV dose and baseline for the oral dose |
| 08:40 | Oral medication | Starts a different follow-up window |
| 09:25 | Assessment, pain score 2 | Follow-up for the oral dose |

The 08:30 assessment does two jobs. A design that consumed it after the first match would lose the baseline for the second dose. Looking one row ahead would also fail because an infusion record intervenes.

The calculation workbook assigns separate sequences to medications, scores and infusion markers. On `PRECOMBINE`, it sorts by encounter, timestamp and event code. Columns `S:U` carry the latest identifier of each kind forward until the encounter changes. A medication rule can then retrieve the current score and construct the next score’s identifier, however many unrelated rows intervene.

## Fit the calculation to the available machine

I had **no budget for additional software**, a Dell business-class i5 and 32-bit Microsoft Office. Excel supplied the calculation engine and review interface. Outlook handled attachments and delegated tasks.

I split the logic into intermediate columns so each stage could use results from the previous one. The VBA repeatedly calculates a column and writes its results back as values. That reduces the number of live formula dependencies Excel has to maintain. The trade-off is that a saved value no longer explains its own derivation. The unlocked calculation sample retains formulas that make the stages easier to inspect.

| `PRECOMBINE` columns | Purpose |
| --- | --- |
| `P:R` | Identify the event on the current row |
| `S:U` | Carry forward medication, assessment and infusion context |
| `V:Z` | Check assessments around infusion changes and discontinuation |
| `AA:AG` | Check medication baselines, follow-up timing and change in score |
| `AH:AJ` | Look for long intervals between assessments during infusions and across shifts |
| `AK:AM` | Combine messages into completion, timing and effectiveness categories |
| `AN` | Select rows with at least one message for review |

The distinction between policy and screening thresholds matters. For example, the original instructions specify IV follow-up within 30 minutes. The saved rule flags delays above 45 minutes and describes the extra 15 minutes as a grace period.

The configurable CodeKey let us change which components were required. Order mattered. The string could contain extra observations, but a qualifying score had to close the sequence. The [retrospective review](evidence.md) explains why I would retest the downstream lookup of that status.

[Follow one medication through the decision columns](case.md) · [Inspect the original VBA](../Audit_Logic.vba)
