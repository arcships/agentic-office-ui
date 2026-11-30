# PPTX viewer chrome — automated comparison

Generated 2026-11-30T17:25:38.947Z. Source: `capture-log.json`.

RMSE/changed pixels are computed only when captures have identical dimensions.
Subject-only notes/sorter/present have no reference pair; reference-only open states are paired where the subject has a page-rendered equivalent.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 7.24% | 0.79% | 128, 210 | 128, 210 |
| focus | 6 | 6/6 | 10.21% | 1.61% | 128, 210 | 128, 210 |
| zoom-open | 6 | 6/6 | 10.08% | 1.28% | 864, 1052 | 864, 1052 |
| actions-open | 6 | 6/6 | 8.95% | 1.30% | 248, 348 | 248, 348 |
| sidebar-open | 6 | 6/6 | 13.38% | 2.55% | 1448 | 1448 |
| slide-edit | 6 | 6/6 | 10.32% | 1.69% | 128, 210 | 128, 210 |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 9.96% | 1.44% | 128, 210 | 128, 210 |
| focus | 6 | 6/6 | 12.79% | 2.56% | 128, 210 | 128, 210 |

