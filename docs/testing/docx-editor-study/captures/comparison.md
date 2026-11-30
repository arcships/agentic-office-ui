# DOCX editor chrome — automated comparison

Generated 2026-11-30T12:24:43.344Z. Source: `capture-log.json`.

RMSE/changed pixels are computed only when the captures have identical dimensions.
Subject-only states (`page-setup-dialog`, `find-open`) and reference-only open menus have no pair.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 2/6 | 10.48% | 2.22% | 282, 700, 916 | 282, 698 |
| focus | 6 | 2/6 | 10.82% | 2.37% | 282, 700, 916 | 282, 698 |
| style-preview | 6 | 0/6 | — | — | 912, 982, 1054 | 1656, 1768 |
| read-only | 6 | 2/6 | 8.46% | 1.70% | 282, 700, 916 | 282, 698 |
| comments | 6 | 2/6 | 10.55% | 2.25% | 282, 700, 916 | 282, 698 |
| tracked | 6 | 2/6 | 9.69% | 2.08% | 282, 700, 916 | 282, 698 |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 9.23% | 1.51% | 282, 698 | 282, 698 |
| focus | 6 | 6/6 | 9.49% | 1.62% | 282, 698 | 282, 698 |
| read-only | 6 | 6/6 | 7.90% | 1.31% | 282, 698 | 282, 698 |

