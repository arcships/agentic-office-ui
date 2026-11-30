# Select study — automated comparison

Generated 2026-11-30T01:53:26.690Z. Source: `capture-log.json`.

RMSE is computed only when both captures have the same pixel dimensions.
A missing RMSE means the popup/trigger changed the capture size: that is a
layout divergence, not an anti-aliasing difference.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px (1% fuzz) |
|---|---:|---:|---:|---:|
| trigger-default | 6 | 4/6 | 7.92% | 0.91% |
| trigger-hover | 6 | 4/6 | 8.13% | 1.14% |
| trigger-pressed | 6 | 0/6 | — | — |
| trigger-focus | 6 | 4/6 | 7.92% | 0.91% |
| trigger-disabled | 6 | 4/6 | 5.10% | 0.58% |
| trigger-invalid | 6 | 4/6 | 7.92% | 0.91% |
| trigger-placeholder | 6 | 4/6 | 4.07% | 0.37% |
| trigger-sm | 6 | 4/6 | 9.60% | 1.29% |
| trigger-lg | 6 | 4/6 | 7.86% | 0.86% |
| open | 6 | 0/6 | — | — |
| highlighted | 6 | 0/6 | — | — |
| checked | 6 | 0/6 | — | — |
| disabled-item | 6 | 0/6 | — | — |
| scroll | 6 | 0/6 | — | — |
| scroll-bottom | 6 | 0/6 | — | — |
| keyboard | 6 | 0/6 | — | — |
| typeahead | 6 | 0/6 | — | — |
| grouped | 6 | 0/6 | — | — |
| popper | 6 | 0/6 | — | — |
| placeholder-open | 6 | 0/6 | — | — |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px (1% fuzz) |
|---|---:|---:|---:|---:|
| trigger-default | 6 | 6/6 | 0.73% | 0.01% |
| trigger-hover | 6 | 6/6 | 0.73% | 0.01% |
| trigger-pressed | 6 | 6/6 | 3.17% | 0.41% |
| trigger-focus | 6 | 6/6 | 0.73% | 0.01% |
| trigger-disabled | 6 | 6/6 | 0.51% | 0.03% |
| trigger-invalid | 6 | 6/6 | 0.73% | 0.01% |
| trigger-placeholder | 6 | 6/6 | 0.73% | 0.01% |
| trigger-sm | 6 | 6/6 | 0.80% | 0.01% |
| trigger-lg | 6 | 6/6 | 0.42% | 0.00% |
| open | 6 | 6/6 | 0.90% | 0.01% |
| highlighted | 6 | 6/6 | 0.94% | 0.01% |
| checked | 6 | 6/6 | 0.94% | 0.01% |
| disabled-item | 6 | 6/6 | 0.90% | 0.01% |
| scroll | 6 | 6/6 | 2.48% | 0.11% |
| scroll-bottom | 6 | 6/6 | 1.86% | 0.06% |
| keyboard | 6 | 6/6 | 0.94% | 0.01% |
| typeahead | 6 | 6/6 | 0.94% | 0.01% |
| grouped | 6 | 6/6 | 0.91% | 0.01% |
| popper | 6 | 6/6 | 0.90% | 0.01% |
| placeholder-open | 6 | 6/6 | 0.36% | 0.01% |
| select-button | 6 | 6/6 | 0.73% | 0.01% |

