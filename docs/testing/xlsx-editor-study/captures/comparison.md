# XLSX editor chrome — automated comparison

Generated 2026-11-30T05:20:39.169Z. Source: `capture-log.json`.

RMSE/changed pixels are only computed when the captures have identical
pixel dimensions; a missing value is a layout divergence.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px | Subject heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 0/6 | — | — | 342, 674, 700 | 336, 668 |
| no-selection | 6 | 0/6 | — | — | 342, 674, 700 | 336, 668 |
| empty-cell | 6 | 0/6 | — | — | 342, 674, 700 | 336, 668 |
| merge-pressed | 6 | 0/6 | — | — | 342, 674, 700 | 336, 668 |
| appbar-menu | 6 | 0/6 | — | — | 1656, 1768 | 368, 700 |
| font-family-open | 6 | 0/6 | — | — | 500, 706, 732 | 512, 700 |
| font-size-open | 6 | 4/6 | 13.60% | 4.01% | 1004, 1124, 1126 | 1004, 1124 |
| number-format-open | 6 | 4/6 | 16.60% | 4.41% | 500, 788, 790 | 500, 788 |
| number-format-custom-open | 6 | 0/6 | — | — | 500, 788, 790 | 556, 852 |
| sheet-select-open | 6 | 0/6 | — | — | 462, 740, 742 | 388, 700 |
| merge-menu-open | 6 | 0/6 | — | — | 600, 802, 900 | 536, 738 |
| border-menu-open | 6 | 0/6 | — | — | 780, 1024, 1026 | 704, 1064 |
| border-color-open | 6 | 0/6 | — | — | 1086, 1362, 1460 | 1130, 1562 |
| alignment-menu-open | 6 | 0/6 | — | — | 436, 706, 732 | 388, 700 |
| formula-focus | 6 | 0/6 | — | — | 342, 674, 700 | 336, 668 |
| formula-escape | 6 | 0/6 | — | — | 342, 674, 700 | 336, 668 |
| name-box-focus | 6 | 0/6 | — | — | 342, 674, 700 | 336, 668 |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px | Subject heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 9.71% | 1.42% | 336, 668 | 336, 668 |
| no-selection | 6 | 6/6 | 6.91% | 1.14% | 336, 668 | 336, 668 |
| empty-cell | 6 | 6/6 | 8.70% | 1.29% | 336, 668 | 336, 668 |

