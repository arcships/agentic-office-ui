# DOCX 保真基线（自动生成）

生成时间：2026-12-14T00:13:27.896Z　语料：fidelity-corpus/word-oracle.json（2026-12-09）　视口：1440×900，DSF=1，zh-CN

判定口径：硬门槛 = 页数差、非空段数差、页命中率、配对覆盖率；`dy/dx` 分位数目前只报告，不阻断（M1）。

| case | 页数（Word/我们） | 页命中 | 配对覆盖 | 未锚定/缺失 | dy P50 | dy P95 | 上游 dy P95 | 像素 mismatch | 硬门槛 |
|---|---|---:|---:|---:|---:|---:|---:|---:|---|
| `CCU_article` | 4 | 15.1% | 70.5% | 57/4 | 32.5 | 461.38 | — | — | pages 4; paragraphs 2; pageHit 15.1%; coverage 70.5% |
| `nthu_article` | 1 | 24.4% | 75.0% | 51/5 | 50.24 | 643.23 | — | — | pages 1; paragraphs 5; pageHit 24.4%; coverage 75.0% |
| `Template for MSc Thesis` | 1 | 35.9% | 100.0% | 0/0 | 9.53 | 95.23 | — | — | pages 1; pageHit 35.9% |
| `issue26050501` | -1 | 53.8% | 100.0% | 0/0 | 93.47 | 442.21 | — | — | pages -1; paragraphs 4; pageHit 53.8% |
| `issue202605` | -1 | 58.5% | 100.0% | 0/0 | 151 | 746.45 | — | — | pages -1; pageHit 58.5% |
| `Confirmatory_Affidavit` | 同 | 76.5% | 100.0% | 0/0 | 215 | 689 | — | — | pageHit 76.5% |
| `Invoice` | 1 | 78.6% | 100.0% | 0/0 | 221.47 | 593.33 | — | — | pages 1; pageHit 78.6% |
| `SA8000 ch sample` | -1 | 81.6% | 100.0% | 0/0 | 4.47 | 480.43 | — | — | pages -1; pageHit 81.6% |
| `TestIssue91` | 同 | 82.7% | 96.3% | 1/1 | 142.74 | 673.44 | — | — | paragraphs 1; pageHit 82.7% |
| `Cooperation Agreement Template` | 同 | 84.2% | 100.0% | 0/0 | 138.76 | 713.6 | — | — | pageHit 84.2% |
| `13_IEEE_Style_Paper` | 同 | 87.9% | 100.0% | 0/0 | 58.47 | 776.72 | — | — | pageHit 87.9% |
| `20260318_issue` | 同 | 92.7% | 82.1% | 12/0 | 27.34 | 687.16 | — | — | paragraphs 1; pageHit 92.7%; coverage 82.1% |
| `table-structures` | 同 | 93.8% | 99.2% | 3/0 | 16 | 707 | 577.01 | — | paragraphs 16; pageHit 93.8% |
| `issues66` | -1 | 95.1% | 100.0% | 0/0 | 70 | 142 | — | — | pages -1; pageHit 95.1% |
| `page-sizes` | 同 | 98.4% | 100.0% | 0/0 | 10.53 | 73.95 | 727.69 | — | PASS |
| `sections-columns` | 同 | 100.0% | 100.0% | 0/0 | 6.9 | 571.68 | — | — | PASS |
| `Issue159_PageLayoutOptions` | 同 | 100.0% | 100.0% | 0/0 | 224 | 425.82 | — | — | PASS |
| `MODERN LIVING` | 同 | 100.0% | 100.0% | 0/0 | 165.5 | 338.78 | — | — | PASS |
| `Class News` | -2 | 100.0% | 100.0% | 0/0 | 82.41 | 255.68 | — | — | pages -2 |
| `TestIssue78` | 同 | 100.0% | 100.0% | 0/0 | 135.5 | 244.58 | — | — | PASS |
| `TestIssue93` | 同 | 100.0% | 100.0% | 0/0 | 191.47 | 241.47 | — | — | PASS |
| `docx-merged-table` | 同 | 100.0% | 100.0% | 0/0 | 103 | 193.31 | — | — | PASS |
| `docx-two-columns` | 同 | 100.0% | 100.0% | 0/0 | 95.27 | 184.04 | — | — | PASS |
| `TestIssue61` | 同 | 100.0% | 57.1% | 6/0 | 0 | 152.84 | — | — | paragraphs -5; coverage 57.1% |
| `OSCAR WARD` | 同 | 100.0% | 91.7% | 1/0 | 100.47 | 124.97 | — | — | paragraphs 1 |
| `Fabrikam` | 同 | 100.0% | 100.0% | 0/0 | 48.27 | 103.33 | — | — | PASS |
| `TestIssue90` | 同 | 100.0% | 86.7% | 1/1 | 23.02 | 97.71 | — | — | paragraphs 1; coverage 86.7% |
| `Issue79_FilledContract` | 同 | 100.0% | 100.0% | 0/0 | 27.53 | 63.93 | — | — | PASS |
| `Issue79_TemplateContract` | 同 | 100.0% | 100.0% | 0/0 | 27.53 | 63.93 | — | — | PASS |
| `14_Thesis_Chapter` | 同 | 100.0% | 100.0% | 0/0 | 29 | 47.55 | — | — | PASS |
| `invoice-table` | 同 | 100.0% | 100.0% | 0/0 | 20.67 | 44.21 | 106.53 | — | PASS |
| `20260317_sample_CN` | 同 | 100.0% | 100.0% | 0/0 | 17 | 20.75 | — | — | PASS |
| `Support_Letter` | 同 | 100.0% | 100.0% | 0/0 | 8 | 18.62 | — | — | PASS |
| `chinese-mixed` | 同 | 100.0% | 100.0% | 0/0 | 10.94 | 13.02 | 75.81 | — | PASS |
| `review-comments` | 同 | 100.0% | 50.0% | 1/1 | 6.82 | 12.96 | — | — | paragraphs 2; coverage 50.0% |
| `docx-fields-controls` | 同 | 100.0% | 63.2% | 2/5 | 4.33 | 8.98 | — | — | paragraphs 2; coverage 63.2% |
| `review-threads` | 同 | 100.0% | 90.5% | 2/0 | 7.98 | 8.98 | — | — | paragraphs 4 |
| `report-with-image` | 同 | 100.0% | 100.0% | 0/0 | 4.56 | 6.31 | — | — | PASS |
| `docx-svg-pictures` | 同 | 100.0% | 100.0% | 0/0 | 0 | 0 | — | — | paragraphs 2 |
| `Issue83_Output` | 同 | 100.0% | 100.0% | 0/0 | 0 | 0 | — | — | PASS |

## 偏差排行榜（最差在前）

1. `CCU_article`：页命中 15.1%，dyP95 461.38px，段缺口 2
2. `nthu_article`：页命中 24.4%，dyP95 643.23px，段缺口 5
3. `Template for MSc Thesis`：页命中 35.9%，dyP95 95.23px，段缺口 0
4. `issue26050501`：页命中 53.8%，dyP95 442.21px，段缺口 4
5. `issue202605`：页命中 58.5%，dyP95 746.45px，段缺口 0
6. `Confirmatory_Affidavit`：页命中 76.5%，dyP95 689px，段缺口 0
7. `Invoice`：页命中 78.6%，dyP95 593.33px，段缺口 0
8. `SA8000 ch sample`：页命中 81.6%，dyP95 480.43px，段缺口 0
9. `TestIssue91`：页命中 82.7%，dyP95 673.44px，段缺口 1
10. `Cooperation Agreement Template`：页命中 84.2%，dyP95 713.6px，段缺口 0

---

手工补充的结论与已知误差请写在本节之后，重新生成时会保留本节。










