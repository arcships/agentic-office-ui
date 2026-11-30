# PPTX viewer chrome — automated comparison

Generated 2026-11-30T18:06:30.463Z. Source: `capture-log.json`.

RMSE/changed pixels are computed only when captures have identical dimensions.
Subject-only notes/sorter/present have no reference pair; reference-only open states are paired where the subject has a page-rendered equivalent.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 0.71% | 0.01% | 128, 210 | 128, 210 |
| focus | 6 | 6/6 | 8.24% | 1.09% | 128, 210 | 128, 210 |
| zoom-open | 6 | 6/6 | 9.91% | 1.23% | 864, 1052 | 864, 1052 |
| actions-open | 6 | 6/6 | 7.09% | 0.85% | 248, 348 | 248, 348 |
| sidebar-open | 6 | 6/6 | 13.09% | 2.43% | 1448 | 1448 |
| slide-edit | 6 | 6/6 | 5.05% | 0.58% | 128, 210 | 128, 210 |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 9.96% | 1.44% | 128, 210 | 128, 210 |
| focus | 6 | 6/6 | 12.79% | 2.56% | 128, 210 | 128, 210 |

