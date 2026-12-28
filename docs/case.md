[Audit.Bot](../README.md) / Review item 16

# One dose. Two findings. Can we trust both?

At 07:30 the recorded pain score was 3. Oral oxycodone was charted 21 minutes later. The next recorded score was 5, more than three hours after the dose.

The workbook called the reassessment late and the medication ineffective. **The first conclusion follows from the timestamps. The second asks more of the data.** The patient could have experienced relief and then a return of pain before the next score. The record shown here cannot resolve that question.

[Follow the timing flag through all 22 columns](timing.md) · [Read both original messages](column-trace.svg)

![Two rules generate separate findings for the same dose](one-dose-two-flags.svg)

## Why the reviewer could act on each finding separately

A nurse manager could uphold the schedule flag and question the effectiveness finding without discarding the event. That is an example of how the controls could be used. It is not a claim about a decision made in this sample.

![Original review text and the rules that returned it](column-trace.svg)

## Find the evidence with macros disabled

**16 is the review item**, 24 is its row in the review workbook and 87 is the combined timeline row.

| Evidence | Worksheet location | Saved result |
| --- | --- | --- |
| Prior score | SCORES row 1002 → PRECOMBINE row 86 | D3, 07:30, score 3 |
| Medication | PRN row 24 → PRECOMBINE row 87 | B1, 07:51, oral dose |
| Next score | SCORES row 1013 → PRECOMBINE row 88 | D4, 10:52, score 5 |
| Schedule | AE87 → AL87 → review F24 | 181 minutes elapsed, 106 minutes late |
| Effectiveness | AG87 → AM87 → review G24 | 3 − 5 = −2, below the one-point improvement threshold |
| Selection | AN87 | 1, one row with two findings |

A third question surfaced during reconstruction. Why is the completion box empty when the earlier assessment is marked PARTIAL? [The timing walkthrough also explains the AC lookup defect](timing.md#all-22-columns-in-worksheet-order).

[Calculation workbook](../Sample_Pain_Audit_Calculation_Workbook_UNLOCKED.xlsm) · [Review workbook](../Sample_Audit_Review_File_UNLOCKED.xlsm) · [Compare item 57, discharge seven minutes after a dose](57/case.md)
