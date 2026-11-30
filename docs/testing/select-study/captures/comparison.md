# Select study — automated comparison

Generated 2026-11-30T03:34:13.355Z. Source: `capture-log.json`.

RMSE is computed only when both captures have the same pixel dimensions.
A missing RMSE means the popup/trigger changed the capture size: that is a
layout divergence, not an anti-aliasing difference.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px (1% fuzz) |
|---|---:|---:|---:|---:|
| trigger-default | 6 | 6/6 | 0.66% | 0.01% |
| trigger-hover | 6 | 6/6 | 0.66% | 0.01% |
| trigger-pressed | 6 | 6/6 | 0.41% | 0.01% |
| trigger-focus | 6 | 6/6 | 0.66% | 0.01% |
| trigger-disabled | 6 | 6/6 | 0.42% | 0.01% |
| trigger-invalid | 6 | 6/6 | 0.66% | 0.01% |
| trigger-placeholder | 6 | 6/6 | 0.66% | 0.01% |
| trigger-sm | 6 | 6/6 | 0.73% | 0.01% |
| trigger-lg | 6 | 6/6 | 0.00% | 0.00% |
| open | 6 | 6/6 | 0.95% | 0.02% |
| highlighted | 6 | 6/6 | 0.99% | 0.02% |
| checked | 6 | 6/6 | 0.99% | 0.02% |
| disabled-item | 6 | 6/6 | 0.95% | 0.02% |
| scroll | 6 | 6/6 | 0.52% | 0.01% |
| scroll-bottom | 6 | 6/6 | 0.41% | 0.01% |
| keyboard | 6 | 6/6 | 0.99% | 0.02% |
| typeahead | 6 | 6/6 | 0.99% | 0.02% |
| grouped | 6 | 6/6 | 0.96% | 0.02% |
| popper | 6 | 6/6 | 0.95% | 0.02% |
| placeholder-open | 6 | 6/6 | 0.35% | 0.01% |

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

