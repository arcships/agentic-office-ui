# XLSX editor chrome — automated comparison

Generated 2026-11-30T07:17:48.608Z. Source: `capture-log.json`.

RMSE/changed pixels are only computed when the captures have identical
pixel dimensions; a missing value is a layout divergence.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px | Subject heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 6.90% | 0.80% | 336, 668 | 336, 668 |
| no-selection | 6 | 6/6 | 3.48% | 0.42% | 336, 668 | 336, 668 |
| empty-cell | 6 | 6/6 | 4.12% | 0.50% | 336, 668 | 336, 668 |
| merge-pressed | 6 | 6/6 | 4.50% | 0.41% | 336, 668 | 336, 668 |
| pivot-fields-pressed | 6 | 6/6 | 6.90% | 0.80% | 336, 668 | 336, 668 |
| appbar-menu | 6 | 6/6 | 6.58% | 0.90% | 368, 700 | 368, 700 |
| font-family-open | 6 | 6/6 | 7.16% | 0.94% | 512, 700 | 512, 700 |
| font-size-open | 6 | 6/6 | 10.58% | 2.60% | 1004, 1124 | 1004, 1124 |
| number-format-open | 6 | 6/6 | 13.63% | 2.81% | 500, 788 | 500, 788 |
| number-format-custom-open | 6 | 6/6 | 13.29% | 2.79% | 556, 852 | 556, 852 |
| sheet-select-open | 6 | 6/6 | 6.34% | 0.87% | 388, 700 | 388, 700 |
| merge-menu-open | 6 | 6/6 | 6.60% | 0.92% | 536, 738 | 536, 738 |
| border-menu-open | 6 | 6/6 | 10.47% | 1.97% | 704, 1064 | 704, 1064 |
| border-color-open | 6 | 6/6 | 8.89% | 1.44% | 1130, 1562 | 1130, 1562 |
| alignment-menu-open | 6 | 6/6 | 6.58% | 0.97% | 388, 700 | 388, 700 |
| formula-focus | 6 | 6/6 | 7.16% | 1.03% | 336, 668 | 336, 668 |
| formula-escape | 6 | 6/6 | 6.60% | 0.91% | 336, 668 | 336, 668 |
| name-box-focus | 6 | 6/6 | 7.11% | 0.98% | 336, 668 | 336, 668 |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px | Subject heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 9.71% | 1.42% | 336, 668 | 336, 668 |
| no-selection | 6 | 6/6 | 6.91% | 1.14% | 336, 668 | 336, 668 |
| empty-cell | 6 | 6/6 | 8.70% | 1.29% | 336, 668 | 336, 668 |

