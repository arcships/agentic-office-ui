# DOCX 保真基线（自动生成）

生成时间：2026-12-18T14:03:27.194Z　语料：fidelity-corpus/word-oracle.json（2026-12-09）　视口：1440×900，DSF=1，zh-CN

判定口径：硬门槛 = 页数差、非空段数差、页命中率、配对覆盖率；`dy/dx` 分位数目前只报告，不阻断（M1）。

| case | 页数（Word/我们） | 页命中 | 配对覆盖 | 未锚定/缺失 | dy P50 | dy P95 | 上游 dy P95 | 像素 mismatch | 硬门槛 |
|---|---|---:|---:|---:|---:|---:|---:|---:|---|
| `nthu_article` | 1 | 24.4% | 75.0% | 51/5 | 49.74 | 638.03 | — | — | pages 1; paragraphs 5; pageHit 24.4%; coverage 75.0% |
| `issue26050501` | -1 | 53.8% | 100.0% | 0/0 | 93.47 | 442.21 | — | — | pages -1; paragraphs 4; pageHit 53.8% |
| `issue202605` | -1 | 58.5% | 100.0% | 0/0 | 148 | 768.45 | — | — | pages -1; pageHit 58.5% |
| `TestIssue91` | 同 | 82.7% | 96.3% | 1/1 | 147.74 | 673.44 | — | — | paragraphs 1; pageHit 82.7% |
| `20260318_issue` | 同 | 87.3% | 82.1% | 12/0 | 25.81 | 676.48 | — | — | paragraphs 1; pageHit 87.3%; coverage 82.1% |
| `13_IEEE_Style_Paper` | 同 | 87.9% | 100.0% | 0/0 | 58.47 | 776.72 | — | — | pageHit 87.9% |
| `table-structures` | 同 | 93.8% | 99.2% | 3/0 | 16 | 707 | 577.01 | — | paragraphs 16; pageHit 93.8% |
| `Confirmatory_Affidavit` | 同 | 94.1% | 100.0% | 0/0 | 61 | 234.42 | — | — | pageHit 94.1% |
| `issues66` | -1 | 95.1% | 100.0% | 0/0 | 51.23 | 122.44 | — | — | pages -1; pageHit 95.1% |
| `Cooperation Agreement Template` | 同 | 97.4% | 100.0% | 0/0 | 11 | 65.12 | — | — | pageHit 97.4% |
| `page-sizes` | 同 | 98.4% | 100.0% | 0/0 | 10.53 | 73.95 | 727.69 | — | PASS |
| `SA8000 ch sample` | 同 | 98.9% | 100.0% | 0/0 | 0.65 | 45.99 | — | — | PASS |
| `sections-columns` | 同 | 100.0% | 100.0% | 0/0 | 6.9 | 571.68 | — | — | PASS |
| `Issue159_PageLayoutOptions` | 同 | 100.0% | 100.0% | 0/0 | 224 | 425.82 | — | — | PASS |
| `MODERN LIVING` | 同 | 100.0% | 100.0% | 0/0 | 173.5 | 331.58 | — | — | PASS |
| `CCU_article` | 同 | 100.0% | 70.5% | 57/4 | 13.5 | 297.57 | — | — | paragraphs 1; coverage 70.5% |
| `Invoice` | 同 | 100.0% | 100.0% | 0/0 | 95.53 | 274 | — | — | PASS |
| `TestIssue93` | 同 | 100.0% | 100.0% | 0/0 | 190.47 | 240.47 | — | — | PASS |
| `Class News` | -2 | 100.0% | 100.0% | 0/0 | 82.49 | 234.72 | — | — | pages -2 |
| `TestIssue78` | 同 | 100.0% | 100.0% | 0/0 | 108.49 | 200.29 | — | — | PASS |
| `docx-merged-table` | 同 | 100.0% | 100.0% | 0/0 | 103 | 193.31 | — | — | PASS |
| `docx-two-columns` | 同 | 100.0% | 100.0% | 0/0 | 95.27 | 184.04 | — | — | PASS |
| `TestIssue61` | 同 | 100.0% | 57.1% | 6/0 | 0 | 152.84 | — | — | paragraphs -5; coverage 57.1% |
| `Template for MSc Thesis` | 同 | 100.0% | 78.6% | 21/1 | 7.47 | 124 | — | — | paragraphs 1; coverage 78.6% |
| `Fabrikam` | 同 | 100.0% | 100.0% | 0/0 | 47.27 | 100.33 | — | — | PASS |
| `TestIssue90` | 同 | 100.0% | 86.7% | 1/1 | 23.02 | 97.71 | — | — | paragraphs 1; coverage 86.7% |
| `14_Thesis_Chapter` | 同 | 100.0% | 100.0% | 0/0 | 28 | 44.55 | — | — | PASS |
| `invoice-table` | 同 | 100.0% | 100.0% | 0/0 | 20.67 | 44.21 | 106.53 | — | PASS |
| `20260317_sample_CN` | 同 | 100.0% | 100.0% | 0/0 | 14.41 | 30.98 | — | — | PASS |
| `Issue79_FilledContract` | 同 | 100.0% | 100.0% | 0/0 | 8.55 | 21.14 | — | — | PASS |
| `Issue79_TemplateContract` | 同 | 100.0% | 100.0% | 0/0 | 8.55 | 21.14 | — | — | PASS |
| `Support_Letter` | 同 | 100.0% | 100.0% | 0/0 | 11 | 18.67 | — | — | PASS |
| `OSCAR WARD` | 同 | 100.0% | 100.0% | 0/0 | 5.5 | 13.16 | — | — | PASS |
| `chinese-mixed` | 同 | 100.0% | 100.0% | 0/0 | 10.94 | 13.02 | 75.81 | — | PASS |
| `review-comments` | 同 | 100.0% | 50.0% | 1/1 | 6.82 | 12.96 | — | — | paragraphs 2; coverage 50.0% |
| `docx-fields-controls` | 同 | 100.0% | 63.2% | 2/5 | 4.33 | 8.98 | — | — | paragraphs 2; coverage 63.2% |
| `review-threads` | 同 | 100.0% | 90.5% | 2/0 | 7.98 | 8.98 | — | — | paragraphs 4 |
| `report-with-image` | 同 | 100.0% | 100.0% | 0/0 | 4.76 | 6.31 | — | — | PASS |
| `docx-svg-pictures` | 同 | 100.0% | 100.0% | 0/0 | 0 | 0 | — | — | PASS |
| `Issue83_Output` | 同 | 100.0% | 100.0% | 0/0 | 0 | 0 | — | — | PASS |

## 偏差排行榜（最差在前）

1. `nthu_article`：页命中 24.4%，dyP95 638.03px，段缺口 5
2. `issue26050501`：页命中 53.8%，dyP95 442.21px，段缺口 4
3. `issue202605`：页命中 58.5%，dyP95 768.45px，段缺口 0
4. `TestIssue91`：页命中 82.7%，dyP95 673.44px，段缺口 1
5. `20260318_issue`：页命中 87.3%，dyP95 676.48px，段缺口 1
6. `13_IEEE_Style_Paper`：页命中 87.9%，dyP95 776.72px，段缺口 0
7. `table-structures`：页命中 93.8%，dyP95 707px，段缺口 16
8. `Confirmatory_Affidavit`：页命中 94.1%，dyP95 234.42px，段缺口 0
9. `issues66`：页命中 95.1%，dyP95 122.44px，段缺口 0
10. `Cooperation Agreement Template`：页命中 97.4%，dyP95 65.12px，段缺口 0

---

手工补充的结论与已知误差请写在本节之后，重新生成时会保留本节。
















