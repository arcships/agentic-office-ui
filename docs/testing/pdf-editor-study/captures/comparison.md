# PDF editor chrome — automated comparison

Generated 2026-11-30T19:56:48.711Z. Source: `capture-log.json`.

RMSE/changed pixels are computed only when captures have identical dimensions.

## Reference vs subject

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 0.02% | 0.00% | 218, 324 | 218, 324 |
| focus | 6 | 6/6 | 4.79% | 0.39% | 218, 324 | 218, 324 |
| left-open | 6 | 6/6 | 26.73% | 12.39% | 1180, 1286 | 1180, 1286 |
| right-open | 6 | 2/6 | 12.49% | 2.34% | 1180, 1286 | 1180, 1286 |
| search-open | 6 | 0/6 | — | — | 196, 204 | 236, 252 |
| more-open | 6 | 0/6 | — | — | 592 | 1020, 1228 |
| page-edit | 6 | 6/6 | 8.03% | 0.92% | 218, 324 | 218, 324 |
| properties-dialog | 6 | 0/6 | — | — | 436, 444 | 1430, 1564 |
| shortcuts-dialog | 6 | 0/6 | — | — | 504, 512 | 1370, 1372 |
| mode-view | 6 | 6/6 | 0.83% | 0.09% | 218, 324 | 218, 324 |
| mode-sign | 6 | 2/6 | 19.53% | 4.77% | 1180, 1286 | 1180, 1286 |
| mode-forms | 6 | 2/6 | 11.90% | 2.22% | 1180, 1286 | 1180, 1286 |
| mode-redact | 6 | 2/6 | 10.82% | 1.75% | 1180, 1286 | 1180, 1286 |

## Reference vs simplified spec

| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |
|---|---:|---:|---:|---:|---|---|
| default | 6 | 6/6 | 10.71% | 2.46% | 218, 324 | 218, 324 |
| focus | 6 | 6/6 | 12.85% | 3.09% | 218, 324 | 218, 324 |
| mode-view | 6 | 6/6 | 10.60% | 2.52% | 218, 324 | 218, 324 |

