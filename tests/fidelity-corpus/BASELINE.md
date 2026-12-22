# DOCX 保真基线（自动生成）

生成时间：2026-12-22T01:14:35.828Z　语料：fidelity-corpus/word-oracle.json（2026-12-09）　视口：1440×900，DSF=1，zh-CN

判定口径：硬门槛 = 页数差、非空段数差、页命中率、配对覆盖率；`dy/dx` 分位数目前只报告，不阻断（M1）。

| case | 页数（Word/我们） | 页命中 | 配对覆盖 | 未锚定/缺失 | dy P50 | dy P95 | 上游 dy P95 | 像素 mismatch | 硬门槛 |
|---|---|---:|---:|---:|---:|---:|---:|---:|---|
| `nthu_article` | 1 | 29.5% | 100.0% | 0/0 | 37.47 | 640.03 | — | — | pages 1; pageHit 29.5% |
| `issue26050501` | -1 | 53.8% | 100.0% | 0/0 | 93.47 | 442.21 | — | — | pages -1; paragraphs 4; pageHit 53.8% |
| `issue202605` | -1 | 58.5% | 100.0% | 0/0 | 148 | 768.45 | — | — | pages -1; pageHit 58.5% |
| `20260318_issue` | 同 | 87.3% | 82.1% | 12/0 | 25.81 | 676.48 | — | — | paragraphs 1; pageHit 87.3%; coverage 82.1% |
| `table-structures` | 同 | 93.8% | 99.2% | 3/0 | 16 | 707 | 577.01 | — | paragraphs 16; pageHit 93.8% |
| `14_Thesis_Chapter` | -1 | 94.7% | 100.0% | 0/0 | 31.41 | 170.57 | — | — | pages -1; pageHit 94.7% |
| `issues66` | -1 | 95.1% | 100.0% | 0/0 | 51.23 | 122.44 | — | — | pages -1; pageHit 95.1% |
| `TestIssue91` | 同 | 98.1% | 96.3% | 1/1 | 87.57 | 156.77 | — | — | paragraphs 1 |
| `Cooperation Agreement Template` | 同 | 98.7% | 100.0% | 0/0 | 9.77 | 105.65 | — | — | PASS |
| `Template for MSc Thesis` | 同 | 99.0% | 100.0% | 0/0 | 7 | 161.59 | — | — | PASS |
| `sections-columns` | 同 | 100.0% | 100.0% | 0/0 | 2.66 | 573.11 | — | — | PASS |
| `Issue159_PageLayoutOptions` | 同 | 100.0% | 100.0% | 0/0 | 224 | 425.82 | — | — | PASS |
| `MODERN LIVING` | 同 | 100.0% | 100.0% | 0/0 | 173.5 | 331.58 | — | — | PASS |
| `CCU_article` | 同 | 100.0% | 70.5% | 57/4 | 11.11 | 298.2 | — | — | paragraphs 1; coverage 70.5% |
| `Invoice` | 同 | 100.0% | 100.0% | 0/0 | 95.53 | 274 | — | — | PASS |
| `TestIssue93` | 同 | 100.0% | 100.0% | 0/0 | 190.47 | 240.47 | — | — | PASS |
| `Class News` | -2 | 100.0% | 100.0% | 0/0 | 82.49 | 234.72 | — | — | pages -2 |
| `TestIssue78` | 同 | 100.0% | 100.0% | 0/0 | 108.49 | 201.71 | — | — | PASS |
| `docx-merged-table` | 同 | 100.0% | 100.0% | 0/0 | 103 | 193.31 | — | — | PASS |
| `docx-two-columns` | 同 | 100.0% | 100.0% | 0/0 | 95.27 | 184.04 | — | — | PASS |
| `TestIssue61` | 同 | 100.0% | 57.1% | 6/0 | 0 | 152.84 | — | — | paragraphs -5; coverage 57.1% |
| `Fabrikam` | 同 | 100.0% | 100.0% | 0/0 | 47.27 | 100.33 | — | — | PASS |
| `TestIssue90` | 同 | 100.0% | 86.7% | 1/1 | 23.02 | 83.06 | — | — | paragraphs 1; coverage 86.7% |
| `13_IEEE_Style_Paper` | 同 | 100.0% | 100.0% | 0/0 | 49.69 | 61.93 | — | — | PASS |
| `invoice-table` | 同 | 100.0% | 100.0% | 0/0 | 21.53 | 45.06 | 106.53 | — | PASS |
| `OSCAR WARD` | 同 | 100.0% | 100.0% | 0/0 | 5.97 | 43.54 | — | — | PASS |
| `SA8000 ch sample` | 同 | 100.0% | 100.0% | 0/0 | 0.65 | 38.93 | — | — | PASS |
| `20260317_sample_CN` | 同 | 100.0% | 100.0% | 0/0 | 14.41 | 30.98 | — | — | PASS |
| `page-sizes` | 同 | 100.0% | 100.0% | 0/0 | 4 | 29.96 | 727.69 | — | PASS |
| `Issue79_FilledContract` | 同 | 100.0% | 100.0% | 0/0 | 8.55 | 21.14 | — | — | PASS |
| `Issue79_TemplateContract` | 同 | 100.0% | 100.0% | 0/0 | 8.55 | 21.14 | — | — | PASS |
| `Support_Letter` | 同 | 100.0% | 100.0% | 0/0 | 12.45 | 19.72 | — | — | PASS |
| `Confirmatory_Affidavit` | 同 | 100.0% | 100.0% | 0/0 | 7 | 19.21 | — | — | PASS |
| `chinese-mixed` | 同 | 100.0% | 100.0% | 0/0 | 13.21 | 14.81 | 75.81 | — | PASS |
| `review-comments` | 同 | 100.0% | 50.0% | 1/1 | 5.39 | 10.24 | — | — | paragraphs 2; coverage 50.0% |
| `report-with-image` | 同 | 100.0% | 100.0% | 0/0 | 4.11 | 5.69 | — | — | PASS |
| `review-threads` | 同 | 100.0% | 90.5% | 2/0 | 4.28 | 5.09 | — | — | paragraphs 4 |
| `docx-fields-controls` | 同 | 100.0% | 63.2% | 2/5 | 0.97 | 4.88 | — | — | paragraphs 2; coverage 63.2% |
| `docx-svg-pictures` | 同 | 100.0% | 100.0% | 0/0 | 0 | 0 | — | — | PASS |
| `Issue83_Output` | 同 | 100.0% | 100.0% | 0/0 | 0 | 0 | — | — | PASS |

## 偏差排行榜（最差在前）

1. `nthu_article`：页命中 29.5%，dyP95 640.03px，段缺口 0
2. `issue26050501`：页命中 53.8%，dyP95 442.21px，段缺口 4
3. `issue202605`：页命中 58.5%，dyP95 768.45px，段缺口 0
4. `20260318_issue`：页命中 87.3%，dyP95 676.48px，段缺口 1
5. `table-structures`：页命中 93.8%，dyP95 707px，段缺口 16
6. `14_Thesis_Chapter`：页命中 94.7%，dyP95 170.57px，段缺口 0
7. `issues66`：页命中 95.1%，dyP95 122.44px，段缺口 0
8. `TestIssue91`：页命中 98.1%，dyP95 156.77px，段缺口 1
9. `Cooperation Agreement Template`：页命中 98.7%，dyP95 105.65px，段缺口 0
10. `Template for MSc Thesis`：页命中 99.0%，dyP95 161.59px，段缺口 0

---

手工补充的结论与已知误差请写在本节之后，重新生成时会保留本节。





















