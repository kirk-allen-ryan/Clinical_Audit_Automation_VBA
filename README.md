# Audit.Bot | Inpatient Pain Documentation

### Expanding clinical oversight while reducing administrative burden

A nursing manager asked me to replace a labor-intensive, sampling-based audit with a review of every eligible record.

My first solution gave her a much bigger table to scroll through.

**I'd moved the work. I hadn't finished the job.**

We redesigned the review experience around one clinical event at a time. I developed the application using 32-bit Microsoft Excel, VBA and Outlook, with software the hospital already owned.

## The Results

| Monthly Audit | Original Process | Automated Process |
|---|---|---|
| Coverage | Two patients per day | Entire eligible population in the available extract |
| Manual audit workload | Approximately 40 hours | Automated exception detection |
| Processing time | Included in manual review | Approximately 60 seconds |
| Management review | Included in manual review | Less than one hour |
| Additional software expenditure | — | $0 |

*These figures reflect my observations during operation. Automated processing time excludes data acquisition and subsequent human review.*

## One Dose. Two Findings. Can We Trust Both?

[![Clinical audit example](docs/case.svg)](docs/case.md)

The next recorded pain score was **106 minutes late**. It was also higher.

The application flagged both findings.

But could a pain assessment recorded three hours after medication administration establish whether the patient experienced relief in the intervening period?

That distinction illustrates why preserving independent clinical judgment was a fundamental design requirement.

The reviewing manager could investigate, comment on or override either finding independently.

**[Explore the clinical case](docs/case.md)** · **[Follow the 106 minutes](docs/timing.md)** · **[Watch the demonstration](https://youtu.be/sbzO43XegmI)**

---

## The Engineering Problem

Clinical observations recorded in an electronic medical record frequently lack the explicit relationships necessary to evaluate compliance retrospectively.

A single pain assessment might consist of numerous independently documented observations. That same assessment might satisfy a follow-up obligation for one medication administration while establishing the baseline for another.

The application had to reconstruct those relationships, establish temporal context, evaluate conditional documentation requirements and identify exceptions across multiple concurrent clinical workflows.

And it had to accomplish this within the memory and computational constraints of 32-bit Microsoft Office.

[Explore the analytical engine and engineering decisions](docs/engineering.md)

## The Customer Problem

Expanding surveillance creates its own administrative obligations.

More records. More findings. More investigations. More correspondence. More files. More opportunities for error.

My customer was a nursing manager with responsibilities extending well beyond quality assurance. Every unnecessary interaction with my application represented time and attention unavailable for something else.

I expanded the scope of the project to encompass the entire audit lifecycle.

- Partner registration and automated onboarding
- Data preparation and eligibility management
- Clinical event reconstruction
- Automated exception detection
- Interactive supervisory review
- Independent overrides and commentary
- Work-in-progress preservation
- Document distribution and tracking
- Approval, archival and longitudinal reporting

The objective became simple enough to articulate.

**Expand the scrutiny. Reduce the burden. Preserve clinical judgment.**

[Compare the original and automated workflows](docs/workflows.md)

[Explore the distributed application and customer experience](docs/partnership.md)

---

## Under the Covers

The surviving demonstration workbooks provide an opportunity to examine the implementation in considerable detail.

| Sample Data | Records |
|---|---:|
| Raw assessment documentation | 2,469 |
| Reconstructed scored assessments | 641 |
| Eligible PRN medication administrations | 93 |
| Selected infusion markers | 28 |
| Combined clinical timeline | 762 |
| Distinct events selected for review | 114 |
| Individual exception categories populated | 140 |

Twenty-six events generated findings in two categories.

A retrospective reconciliation confirmed that all 114 selected events matched the corresponding review workbook records across five transferred fields.

[Examine the calculation trace](docs/column-trace.svg)

[Follow a single timing exception through all 22 decision columns](docs/timing-flow.svg)

[Review the evidence, limitations and retrospective findings](docs/evidence.md)

---

## Technology

- Microsoft Excel — 32-bit
- Visual Basic for Applications (VBA)
- Microsoft Outlook automation
- SAP / SQL data acquisition
- Electronic health record data modeling
- Temporal event reconstruction
- Conditional rules and exception processing
- Distributed document and workflow management

## Original Artifacts

| Artifact | Description |
|---|---|
| [Audit Logic](Audit_Logic.vba) | Principal VBA orchestration and calculation logic |
| [Sample EMR Extract](Sample_Raw_EMR_Data.xlsx) | Demonstration source data |
| [Calculation Workbook](Sample_Pain_Audit_Calculation_Workbook_UNLOCKED.xlsm) | Intermediate transformations, formulas and decision logic |
| [Review Application](Sample_Audit_Review_File_UNLOCKED.xlsm) | Supervisory interface and embedded workflow procedures |
| [Original Audit Instructions](Pain_Management_Audit_Instructions.md) | Historical manual audit requirements |

## About This Repository

This repository is a retrospective engineering case study documenting a clinical workflow automation application that I developed and implemented during my tenure in clinical informatics.

The surviving artifacts represent portions of the original implementation. Some production components are unavailable, and selected functions have been disabled in the demonstration workbooks.

The accompanying documentation distinguishes observable implementation details from historical recollections and identifies opportunities for improvement discovered during retrospective examination.

These materials are provided for professional and technical evaluation. They have not been validated for contemporary clinical use.

---

*Part of The Capable Lieutenant — a collection of engineering decisions, customer problems and practical solutions from a career in healthcare.*

**[Watch quick demo on YouTube](https://youtu.be/sbzO43XegmI)** 


