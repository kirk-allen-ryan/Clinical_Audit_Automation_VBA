[Audit.Bot](../README.md) / Working with the nurse manager

# Keep the covers on the gears

My first report made the nurse manager scroll up and down, then sideways. She might have the medication record open beside it. I wanted her eyes to have one place to go.

We settled on a fixed panel. Previous, Next and Next Pending brought the next event to her. If she scrolled the table below, the row in focus stayed highlighted. She could disagree with one flag and leave another intact. She also trained the other nurses who joined us.

## What each person had to do

| Stage | Administrator | Nurse manager | What the application kept |
| --- | --- | --- | --- |
| Invite | Issue invitation and check in the reply | Accept once | Installation path, invitation ID and desktop link manager |
| Dispatch | Resolve eligibility and select a partner | Open the attachment and choose Receive | Series ID, original file and receipt time |
| Review | Handle eligibility corrections | Investigate, comment, override or save | Separate work in progress and original findings |
| Approve | Receive the returned package | Finish pending rows and approve | Completed copy, scores and return time |
| Check in | File the approved report | Retrieve supporting documents for committee meetings | Final link and reporting measures |

The nurse manager sat on the pain committee. In my experience, the link manager gave her a way to find her working documents again. Administrative check-in fed a separate longitudinal dashboard for leadership. These installation, training and meeting details come from my recollection.

## What survives in the review workbook

The review workbook separates the original message, the reviewer’s actions and the current display.

- **`DATA2`** holds the imported findings. Each row has a name, encounter identifier and up to three categories of messages.
- **`DATA`** holds comments, category-specific overrides and review timestamps.
- **`REVIEW`** presents the selected event. The manager can move through filtered rows, jump to the next pending item, comment on a finding or override one category while leaving the others intact.

For example, a manager could determine from the chart that a transfer explained an apparent follow-up delay. Overriding the timing flag would replace its displayed message with a dated notice. The original wording would remain in `DATA2`, and an effectiveness finding on the same row would remain available for review.

The hidden COVERSHEET carries the document state. B7 moves from `IP_REVTEMP_SEND` to `IP_REVTEMP_REC` to `IP_REVTEMP_RET`. B1, B4 and B9 hold dispatch, receipt and return timestamps. Work in progress has a separate saved copy. The four UpdateCellValue routines check B9 before changing review state.

In production I hid supporting sheets and protected the interface against accidental changes. Those measures helped a small, trained group. They did not authenticate the reviewer or guarantee an immutable history. Test mode routed the exercise back to the administrator.

In the demonstration workbook, **Receive, Save, Create Score & Approve, and Check-in** are deliberately disabled. Their underlying VBA procedures remain available for inspection.

## From approval to reporting

In the [review workbook](../Sample_Audit_Review_File_UNLOCKED.xlsm), `Return_revTEMP` checks receipt, prior return and outstanding reviews, builds staff and missing-element scores, stamps the return in COVERSHEET!B9 and emails the workbook to the administrator.

## What CHECK-IN actually did

`CheckIn_revBook_Final` turns a returned review into reporting records. The administrative routine reads the return marker and compares the current Windows username with the configured administrator. These are workflow checks. They do not independently verify every review decision.

| Where to look | What the routine does |
| --- | --- |
| COVERSHEET!B5, B6, B9–B11 | Reads series ID, report label, return marker, base path and administrator |
| FINAL folder | Saves the reviewed workbook under its series ID |
| AuditBot.xlsm → IP_HIST → ip_hx | Matches the series in column 2 and replaces the link in column 6 with the final report |
| REVIEW!S3:S6 | Appends infusion and PRN compliance ratios and narcotic and non-narcotic effectiveness ratios |
| REVIEW!U2:V2 | Appends the two PRN counts |
| Staff and assessment detail | Adds staff completion and schedule results and available counts of missing documentation elements |

The destination is the `compiled` table in IP_COMPILED.xlsm. The series ID connects summary measures to a particular review. That distinction mattered to me. A manager could handle one exception at a time while the organization retained results across reporting periods.

**Limits of this reconstruction.** The demonstration buttons for receipt, saving, approval and check-in point to a disabled-feature message. The underlying routines survive. This walkthrough comes from reading them. The production mail and reporting environment was unavailable. The final routine can proceed to compilation without a history match, and I found no explicit duplicate-series check before appending. A rebuild should require a unique match and make a repeated check-in safe.

