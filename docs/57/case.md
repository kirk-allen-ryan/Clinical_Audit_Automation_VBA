[Audit.Bot](../../README.md) / Sample case

# Seven minutes before discharge

The manager had two questions about one dose. Was the assessment current when the medication was given? What happened afterward?

![The prior score exceeded the 45-minute screening threshold. The next score was absent. Both messages travel together to one review item.](one-dose-two-flags.svg)

## Find it without running a macro

The numbers refer to different things. **57 is the review item**, 65 is its worksheet row and 291 is the combined event row.

| Evidence | Where to look | What to check |
| --- | --- | --- |
| Prior assessment | SCORES row 2404 | 13:19, score zero |
| Medication | PRN row 94 | 14:38, oral dose |
| Context | PRECOMBINE row 291, S–U | Dose B1, prior assessment D6, no infusion in context |
| Before | AA291 → AL291 | 79 minutes exceeds the local 45-minute screening threshold |
| After | AF291 → AK291 | No subsequent D7 found. Discharge at 14:45 provides context. |
| Selection | AN291 | One event enters the queue |
| Review | DATA2 and REVIEW row 65 | E contains completion, F timing, G no effectiveness flag |

[Calculation workbook](../../Sample_Pain_Audit_Calculation_Workbook_UNLOCKED.xlsm) · [Review workbook](../../Sample_Audit_Review_File_UNLOCKED.xlsm)

The historical screening rule allowed 75 minutes for this follow-up. Discharge occurred well before that interval ended. The extract alone cannot tell us what the reviewer should conclude. No final decision is recorded in this example.

<details>
<summary>Inspect the individual decision columns, S through AN</summary>

![Detailed route through the context, infusion, medication, gap and output columns](column-trace.svg)

</details>

[See how a manager handled exceptions](../partnership.md) · [Check a second example](../evidence.md)
