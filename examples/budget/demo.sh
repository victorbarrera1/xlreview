#!/bin/sh
# Review the agent's edit of the example budget.
cd "$(dirname "$0")"
xlreview diff budget_before.xlsx budget_after.xlsx "$@"
