# DOCX 保真基线（自动生成）

生成时间：2026-12-17T11:36:07.936Z　语料：fidelity-corpus/word-oracle.json（2026-12-09）　视口：1440×900，DSF=1，zh-CN

判定口径：硬门槛 = 页数差、非空段数差、页命中率、配对覆盖率；`dy/dx` 分位数目前只报告，不阻断（M1）。

| case | 页数（Word/我们） | 页命中 | 配对覆盖 | 未锚定/缺失 | dy P50 | dy P95 | 上游 dy P95 | 像素 mismatch | 硬门槛 |
|---|---|---:|---:|---:|---:|---:|---:|---:|---|
| `nthu_article` | 1 | 24.4% | 75.0% | 51/5 | 50.24 | 638.03 | — | — | pages 1; paragraphs 5; pageHit 24.4%; coverage 75.0% |
| `issue26050501` | -1 | 53.8% | 100.0% | 0/0 | 93.47 | 442.21 | — | — | pages -1; paragraphs 4; pageHit 53.8% |
| `issue202605` | -1 | 58.5% | 100.0% | 0/0 | 144.76 | 776.45 | — | — | pages -1; pageHit 58.5% |
| `TestIssue91` | 同 | 82.7% | 96.3% | 1/1 | 147.74 | 673.44 | — | — | paragraphs 1; pageHit 82.7% |
| `SA8000 ch sample` | 同 | 82.8% | 100.0% | 0/0 | 4.47 | 499.54 | — | — | pageHit 82.8% |
| `13_IEEE_Style_Paper` | 同 | 87.9% | 100.0% | 0/0 | 58.47 | 776.72 | — | — | pageHit 87.9% |
| `20260318_issue` | 同 | 89.1% | 82.1% | 12/0 | 23 | 691.73 | — | — | paragraphs 1; pageHit 89.1%; coverage 82.1% |
| `table-structures` | 同 | 93.8% | 99.2% | 3/0 | 16 | 707 | 577.01 | — | paragraphs 16; pageHit 93.8% |
| `Confirmatory_Affidavit` | 同 | 94.1% | 100.0% | 0/0 | 77.53 | 250.62 | — | — | pageHit 94.1% |
| `issues66` | -1 | 95.1% | 100.0% | 0/0 | 70 | 142 | — | — | pages -1; pageHit 95.1% |
| `Cooperation Agreement Template` | 同 | 97.4% | 100.0% | 0/0 | 11 | 65.12 | — | — | pageHit 97.4% |
| `page-sizes` | 同 | 98.4% | 100.0% | 0/0 | 10.53 | 73.95 | 727.69 | — | PASS |
| `sections-columns` | 同 | 100.0% | 100.0% | 0/0 | 6.9 | 571.68 | — | — | PASS |
| `Issue159_PageLayoutOptions` | 同 | 100.0% | 100.0% | 0/0 | 224 | 425.82 | — | — | PASS |
| `MODERN LIVING` | 同 | 100.0% | 100.0% | 0/0 | 167.5 | 336.78 | — | — | PASS |
| `CCU_article` | 同 | 100.0% | 70.5% | 57/4 | 12.03 | 298.38 | — | — | paragraphs 1; coverage 70.5% |
| `Invoice` | 同 | 100.0% | 100.0% | 0/0 | 95.53 | 277 | — | — | PASS |
| `Class News` | -2 | 100.0% | 100.0% | 0/0 | 80.96 | 253.68 | — | — | pages -2 |
| `TestIssue93` | 同 | 100.0% | 100.0% | 0/0 | 191.47 | 241.47 | — | — | PASS |
| `TestIssue78` | 同 | 100.0% | 100.0% | 0/0 | 115.5 | 218.58 | — | — | PASS |
| `docx-merged-table` | 同 | 100.0% | 100.0% | 0/0 | 103 | 193.31 | — | — | PASS |
| `docx-two-columns` | 同 | 100.0% | 100.0% | 0/0 | 95.27 | 184.04 | — | — | PASS |
| `OSCAR WARD` | 同 | 100.0% | 91.7% | 1/0 | 154.47 | 178.97 | — | — | paragraphs 1 |
| `TestIssue61` | 同 | 100.0% | 57.1% | 6/0 | 0 | 152.84 | — | — | paragraphs -5; coverage 57.1% |
| `Template for MSc Thesis` | 同 | 100.0% | 78.6% | 21/1 | 7.47 | 124 | — | — | paragraphs 1; coverage 78.6% |
| `Fabrikam` | 同 | 100.0% | 100.0% | 0/0 | 47.27 | 100.33 | — | — | PASS |
| `TestIssue90` | 同 | 100.0% | 86.7% | 1/1 | 23.02 | 97.71 | — | — | paragraphs 1; coverage 86.7% |
| `14_Thesis_Chapter` | 同 | 100.0% | 100.0% | 0/0 | 29 | 47.55 | — | — | PASS |
| `invoice-table` | 同 | 100.0% | 100.0% | 0/0 | 20.67 | 44.21 | 106.53 | — | PASS |
| `20260317_sample_CN` | 同 | 100.0% | 100.0% | 0/0 | 14 | 33 | — | — | PASS |
| `Issue79_FilledContract` | 同 | 100.0% | 100.0% | 0/0 | 7.53 | 20.53 | — | — | PASS |
| `Issue79_TemplateContract` | 同 | 100.0% | 100.0% | 0/0 | 7.53 | 20.53 | — | — | PASS |
| `Support_Letter` | 同 | 100.0% | 100.0% | 0/0 | 12 | 19.67 | — | — | PASS |
| `chinese-mixed` | 同 | 100.0% | 100.0% | 0/0 | 10.94 | 13.02 | 75.81 | — | PASS |
| `review-comments` | 同 | 100.0% | 50.0% | 1/1 | 6.82 | 12.96 | — | — | paragraphs 2; coverage 50.0% |
| `docx-fields-controls` | 同 | 100.0% | 63.2% | 2/5 | 4.33 | 8.98 | — | — | paragraphs 2; coverage 63.2% |
| `review-threads` | 同 | 100.0% | 90.5% | 2/0 | 7.98 | 8.98 | — | — | paragraphs 4 |
| `report-with-image` | 同 | 100.0% | 100.0% | 0/0 | 4.56 | 6.31 | — | — | PASS |
| `docx-svg-pictures` | 同 | 100.0% | 100.0% | 0/0 | 0 | 0 | — | — | paragraphs 2 |
| `Issue83_Output` | 同 | 100.0% | 100.0% | 0/0 | 0 | 0 | — | — | PASS |

## 偏差排行榜（最差在前）

1. `nthu_article`：页命中 24.4%，dyP95 638.03px，段缺口 5
2. `issue26050501`：页命中 53.8%，dyP95 442.21px，段缺口 4
3. `issue202605`：页命中 58.5%，dyP95 776.45px，段缺口 0
4. `TestIssue91`：页命中 82.7%，dyP95 673.44px，段缺口 1
5. `SA8000 ch sample`：页命中 82.8%，dyP95 499.54px，段缺口 0
6. `13_IEEE_Style_Paper`：页命中 87.9%，dyP95 776.72px，段缺口 0
7. `20260318_issue`：页命中 89.1%，dyP95 691.73px，段缺口 1
8. `table-structures`：页命中 93.8%，dyP95 707px，段缺口 16
9. `Confirmatory_Affidavit`：页命中 94.1%，dyP95 250.62px，段缺口 0
10. `issues66`：页命中 95.1%，dyP95 142px，段缺口 0

---

手工补充的结论与已知误差请写在本节之后，重新生成时会保留本节。













