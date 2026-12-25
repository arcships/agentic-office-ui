# 语料来源与许可（NOTICE）

本目录下的 DOCX 只用于渲染保真测试，不代表对原文内容的任何主张。

## sources/（仓库自有样本）

来自本仓库的 demo 与测试数据：`apps/demo/public/samples/`、`test-data/corpus/`，随本仓库许可证（见仓库根 `LICENSE`）。

## sources/external/（外部语料）

来源：[Office Render Corpus](https://huggingface.co/datasets/happendev/office-render-corpus)，子集 `documents/docx/minipdf/docx`。

- 上游项目：[mini-software/MiniPdf](https://github.com/mini-software/MiniPdf)（Apache-2.0）。
- 数据集对输入保持原样，未做修改；本目录只取 DOCX，未取该数据集生成的 PDF 与页面图。
- 该子集在数据集 README 中标注为 **Apache-2.0**；使用时保留本 NOTICE 与出处链接。
- 数据集整体采用混合许可（另有 NapierOne 子集为 ENU + OGL v3），如后续引入 NapierOne 子集，须按其 NOTICE 单独署名。

## 不要做的事

- 不要把带有版权风险的语料（例如 Common Crawl 抓取的文档）纳入版本库或对外分发。
- 不要提交 Office 原字体文件（Calibri/宋体等），只使用 OFL 同度量替代字体。
