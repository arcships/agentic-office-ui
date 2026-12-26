# 全景 Office / WPS / OFD 冻结评测语料库（34 份真实二进制样本）

本目录存放用于验收 [wps-and-ofd-support-plan.md](../../docs/plan/wps-and-ofd-support-plan.md)（v2.0）及 [office-full-format-review-pack.md](../../docs/plan/office-full-format-review-pack.md) 的冻结评测数据集。所有样本均由确定性脚本生成（`containsSensitiveData: false`），并附带 **34 份**机器可读 Ground-Truth Oracle。

量化验收标准见：[wps-ofd-evaluation-spec.md](../../docs/testing/wps-ofd-evaluation-spec.md)（`G0`–`G5`）。

## 目录结构

```text
tests/wps-ofd-corpus/
├── README.md                 # 本说明文档
├── manifest.json             # 34 份样本清单、SHA-256、预期路由与门禁标签
├── files/                    # 34 份真实二进制评测文档
└── oracles/                  # 34 份逐例 Ground-Truth Oracle JSON（含 Office 16.0 COM 实测真值）
```

## 样本分类总览（共 34 份：30 正面/伪装 + 4 负面安全边界）

| 类别 | 数量 | 文件列表 |
| :--- | :---: | :--- |
| **A. 国标 `.ofd`** | 4 | `ofd-einvoice-vat.ofd`、`ofd-gov-redheader-sealed.ofd`、`ofd-multipage-editable.ofd`、`ofd-ctm-transform-stress.ofd` |
| **B. WPS 现代 OOXML** | 4 | `wps-xlsx-dispimg-catalog.xlsx`、`wps-docx-gov-official.docx`、`wps-docx-shapes-group.docx`、`wps-pptx-kso-smartlayout.pptx` |
| **C. 老格式 `.et/.ett`** | 2 | `legacy-wps-finance.et`、`legacy-wps-template.ett` |
| **D. 老格式 `.wps/.wpt`** | 2 | `legacy-wps-notice.wps`、`legacy-wps-letterhead.wpt` |
| **E. 老格式 `.dps/.dpt`** | 2 | `legacy-wps-roadmap.dps`、`legacy-wps-pitch.dpt` |
| **F. 伪装容器与负面安全** | 6 | `disguised-ooxml-as-wps.wps`、`disguised-ooxml-as-et.et`、`disguised-ole2-as-xlsx.xlsx`、`negative-wps-cloud-pointer.kdoc`、`negative-ole2-encrypted.wps`、`negative-cfb-fat-loop.et` |
| **G. 微软 97–2003、RTF、ERP 伪装、ODF、TSV 与 iWork** | 14 | `legacy-ms-word97.doc`、`legacy-ms-powerpoint97.ppt`、`office-rtf-contract.rtf`、`disguised-rtf-as-doc.doc`、`disguised-html-table-as-xls.xls`、`disguised-mhtml-as-doc.doc`、`disguised-word2003xml-as-doc.doc`、`disguised-excel2003xml-as-xls.xls`、`odf-text-editable.odt`、`odf-spreadsheet-budget.ods`、`odf-presentation-deck.odp`、`tabular-metrics-export.tsv`、`iwork-pages-with-preview.pages`、`negative-iwork-no-preview.numbers` |

## 重新生成与校验命令

```powershell
# 1. 重新生成全部 34 份真实样本与 Office 16.0 COM Oracle
& "C:\Users\eric8810\AppData\Local\Programs\Python\Python314\python.exe" scripts/fixtures/generate-wps-ofd-corpus.py

# 2. 独立校验清单哈希、OFD/SESeal/子OFD、DISPIMG、OLE2/FAT环路、RTF/HTML/MHTML/2003XML/ODF/TSV/iWork
node scripts/fixtures/verify-wps-ofd-corpus.mjs
```
