# PDF editor chrome — automated comparison

Generated 2026-11-30T21:34:02.905Z. Source: `capture-log.json`.

RMSE/changed pixels are computed only when captures have identical dimensions.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 0.02% | 0.00% | 218, 324 | 218, 324 |
| focus | 6 | 6/6 | 5.27% | 0.43% | 218, 324 | 218, 324 |
| left-open | 6 | 6/6 | 4.84% | 0.84% | 1180, 1286 | 1180, 1286 |
| right-open | 6 | 6/6 | 4.84% | 0.55% | 1180, 1286 | 1180, 1286 |
| search-open | 6 | 6/6 | 16.43% | 5.61% | 236, 252 | 236, 252 |
| more-open | 6 | 6/6 | 17.27% | 4.59% | 1020, 1228 | 1020, 1228 |
| zoom-open | 6 | 6/6 | 19.31% | 5.27% | 780, 884 | 780, 884 |
| page-edit | 6 | 6/6 | 4.22% | 0.39% | 218, 324 | 218, 324 |
| properties-dialog | 6 | 6/6 | 17.35% | 4.68% | 1430, 1564 | 1430, 1564 |
| shortcuts-dialog | 6 | 6/6 | 19.09% | 5.17% | 1370, 1372 | 1370, 1372 |
| mode-view | 6 | 6/6 | 0.83% | 0.09% | 218, 324 | 218, 324 |
| mode-sign | 6 | 6/6 | 5.33% | 0.65% | 1180, 1286 | 1180, 1286 |
| mode-forms | 6 | 6/6 | 9.90% | 1.93% | 1180, 1286 | 1180, 1286 |
| mode-redact | 6 | 6/6 | 5.22% | 0.63% | 1180, 1286 | 1180, 1286 |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 10.71% | 2.46% | 218, 324 | 218, 324 |
| focus | 6 | 6/6 | 12.85% | 3.09% | 218, 324 | 218, 324 |
| mode-view | 6 | 6/6 | 10.60% | 2.52% | 218, 324 | 218, 324 |

