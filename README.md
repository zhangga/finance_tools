# 财务表校验工具

本地浏览器向导，用于校验财务结算 Excel：

- 支持上传多个本地 `.xlsx/.xls/.xlsm` 文件。
- 支持将明细截图、收入明细、广告金/买量成本、最终结算单、服务器费用映射到不同文件和 sheet。
- `.xlsx` 内嵌图片会在后台提取，用于本地浏览器 OCR 和人工确认。
- 金额按“分”整数重算，默认 0 元容忍差异。
- 校验后可导出 Excel 审计报告。

## 使用

```bash
npm install
npm run dev
```

打开 `http://127.0.0.1:5173/`。

相关文档：

- [需求文档](docs/需求文档.md)
- [使用手册](docs/使用手册.md)
- [代理协作说明](AGENTS.md)

## 常用命令

```bash
npm run lint
npm run test:unit
npm run test:e2e
npm run build
npm run serve
```

## 口径

- 腾讯文档 v1 先下载为 Excel 后导入。
- OCR 结果必须人工确认后才参与截图源数据校验。
- 买量成本按映射项选择的符号模式汇总。
- 分成金额按 Excel `ROUND(净利润 * 分成比例, 2)` 口径计算。
- `.xls` 可读取结构化表格；如需读取内嵌截图，请先转存为 `.xlsx`。
