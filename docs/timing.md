[Audit.Bot](../README.md) / [Item 16](case.md) / Schedule flag

# How did the audit get 106 minutes?

![Timing decisions, alternative exits and all 22 column outputs](timing-flow.svg)

## Read the saved calculation

The dose was charted at 07:51. The next recorded score was at 10:52. The archived screening rule adds 15 minutes of grace to the 60-minute policy interval. That puts the cutoff at 09:06. The message reports minutes past that cutoff, not minutes since the dose.

1. **Identify the event.** P87 contains the encounter-specific B1 dose identifier. E87 supplies the time. S87 also carries B1, but AE87 tests P87 directly.
2. **Find the next observation.** T87 carries D3 from T86. AE87 increments its numeric suffix and combines D4 with the encounter key from B87. An exact lookup in the scores table retrieves field 6, the time on SCORES row 1013. A lookup error yields blank in AE. AF independently checks for a missing follow-up.
3. **Test elapsed time.** Excel stores the time difference in days. AE multiplies by 1,440 and tests whether the result is strictly greater than 75. For this event, 181 exceeds 75. The formula rounds the excess to whole minutes for display.
4. **Deliver the message.** AL joins timing messages. Only AE supplies text here. AN tests all three category lengths and selects the event once. The review template imports the timing text in DATA2!F24 and displays it in REVIEW!F24.

## All 22 columns in worksheet order

This is a dependency trace of the archived formulas and cached outputs. A Yes or No answers the question shown. N/A means the event does not meet the rule’s prerequisites. It does not imply that Excel skipped evaluation of every subexpression.

| Column | Question | Result | Output or reason |
| --- | --- | --- | --- |
| S | Is there a new PRN dose in P87? | YES | B1 replaces any earlier dose ID. |
| T | Is there a new score in Q87? | NO | Same encounter. Carry D3 from T86. |
| U | Is there a current or prior infusion ID? | NO | R87 and U86 are blank. Return blank. |
| V | Infusion change or stop with prior score >45 min old? | N/A | No infusion event. Blank. |
| W | Missing score before an infusion change or stop? | N/A | No infusion event. Blank. |
| X | Partial baseline at infusion change or stop? | N/A | No infusion event. Blank. |
| Y | Infusion follow-up more than 75 minutes later? | N/A | No infusion event. Blank. |
| Z | Missing follow-up for a qualifying infusion event? | N/A | No infusion event. Blank. |
| AA | Is the prior score more than 45 minutes old? | NO | 07:30 to 07:51 = 21 minutes. Blank. |
| AB | Missing baseline for an IV dose? | N/A | Oral dose. D3 also exists. Blank. |
| AC | Does the lookup return PARTIAL? | NO* | Reads 3 from field 21. Returns blank. |
| AD | IV follow-up more than 45 minutes later? | N/A | B1 is non-IV. Blank. |
| AE | Non-IV follow-up more than 75 minutes later? | YES | 181 − 75 = 106 min late. Emit message. |
| AF | Is the follow-up missing? | NO | D4 exists at 10:52. Blank. |
| AG | Is the score improvement below one point? | YES | 3 − 5 = −2. Separate message to AM. |
| AH | Score gap >135 min during first 24 h of infusion? | N/A | No score or infusion on this row. Blank. |
| AI | Score gap >255 min after 24 h of infusion? | N/A | No score or infusion on this row. Blank. |
| AJ | Does this score end a gap over 735 minutes? | N/A | Q87 is blank. No score event. Blank. |
| AK | Any completion text in W, X, Z, AB, AC or AF? | NO | All six blank. E24 stays empty. |
| AL | Timing text in V, Y, AA, AD, AE, AH, AI or AJ? | YES | Only AE. Pass its message to F24. |
| AM | Does AG supply an effectiveness message? | YES | Copy AG to G24 independently. |
| AN | Does any category contain more than one character? | YES | AL and AM qualify. Return 1. Keep once. |

**AC caveat.** D3 is tagged PARTIAL in SCORES!V1002. The archived lookup compares U1002, the numeric 3, to the word PARTIAL. AC returns blank. This is a separate issue from the timing calculation. Both D3 and D4 have recorded scores and partial assessment status.

[Inspect the workbook](../Sample_Pain_Audit_Calculation_Workbook_UNLOCKED.xlsm) · [See both messages](column-trace.svg)
