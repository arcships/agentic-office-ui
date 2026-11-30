# DOCX editor chrome — automated comparison

Generated 2026-11-30T14:51:44.573Z. Source: `capture-log.json`.

RMSE/changed pixels are computed only when the captures have identical dimensions.
Subject-only states (`page-setup-dialog`, `find-open`) and reference-only open menus have no pair.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 6.00% | 0.78% | 282, 698 | 282, 698 |
| focus | 6 | 6/6 | 6.30% | 0.84% | 282, 698 | 282, 698 |
| style-open | 6 | 6/6 | 12.22% | 3.43% | 1656, 1768 | 1656, 1768 |
| style-preview | 6 | 6/6 | 12.26% | 3.84% | 1656, 1768 | 1656, 1768 |
| font-open | 6 | 6/6 | 8.46% | 1.21% | 572, 704 | 572, 704 |
| size-open | 6 | 6/6 | 13.00% | 4.98% | 1004, 1204 | 1004, 1204 |
| spacing-open | 6 | 6/6 | 8.13% | 2.27% | 612, 836 | 612, 836 |
| zoom-open | 6 | 6/6 | 13.65% | 5.52% | 796, 1284 | 796, 1284 |
| highlight-open | 6 | 6/6 | 11.94% | 3.41% | 630, 1014 | 630, 1014 |
| border-open | 6 | 6/6 | 16.20% | 5.28% | 1114, 1654 | 1114, 1654 |
| text-color-open | 6 | 6/6 | 6.71% | 1.07% | 692, 1020 | 692, 1020 |
| read-only | 6 | 6/6 | 6.53% | 0.93% | 282, 698 | 282, 698 |
| comments | 6 | 6/6 | 6.03% | 0.79% | 282, 698 | 282, 698 |
| tracked | 6 | 6/6 | 6.38% | 1.04% | 282, 698 | 282, 698 |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|

