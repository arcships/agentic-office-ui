# PPTX viewer chrome — automated comparison

Generated 2026-11-30T16:17:50.504Z. Source: `capture-log.json`.

RMSE/changed pixels are computed only when captures have identical dimensions.
Subject-only notes/sorter/present have no reference pair; reference-only open states are paired where the subject has a page-rendered equivalent.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 4/6 | 7.64% | 0.88% | 128, 210, 258 | 128, 210 |
| focus | 6 | 4/6 | 10.16% | 1.60% | 128, 210, 258 | 128, 210 |
| zoom-open | 6 | 4/6 | 10.11% | 1.30% | 864, 1052, 1112 | 864, 1052 |
| actions-open | 6 | 0/6 | — | — | 508, 592, 640 | 248, 348 |
| sidebar-open | 6 | 6/6 | 17.01% | 4.33% | 1448 | 1448 |
| slide-edit | 6 | 4/6 | 10.35% | 1.71% | 128, 210, 258 | 128, 210 |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 9.96% | 1.44% | 128, 210 | 128, 210 |
| focus | 6 | 6/6 | 12.79% | 2.56% | 128, 210 | 128, 210 |

