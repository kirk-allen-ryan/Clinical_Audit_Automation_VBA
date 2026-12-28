[Audit.Bot](../README.md) / Process comparison

# Where the work went

The old process required a reviewer to search even the charts where everything was in order. And a list of misses by nurse said little about how often each nurse had been sampled.

## Before | Reconstruct the chart by hand

The reviewer matched records across screens and checked each shift, even when no medication was given. [Original audit instructions](../Pain_Management_Audit_Instructions.md)

![Daily sampling, medication and shift checks, exceptions, reconciliation and distribution](01-legacy.svg)

## After | Reconstruct the timeline once

I maintained the eligibility list. Removing exempt records early conserved memory and kept irrelevant cases off the manager’s desk. If an ineligible name slipped through, she could send the report back to me.

![Eligibility, three event streams, decision rules, review, return and administrative check-in](02-automated.svg)

Screening the extract removed the daily draw. Staff comparisons still depend on coverage, correct eligibility and an appropriate count of opportunities. The saved code includes a separate pending-name route described in the [evidence notes](evidence.md).

[Explore the calculations](engineering.md) · [Follow the documents](partnership.md)
