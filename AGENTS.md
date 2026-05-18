# AGENTS.md

## Project

This project is a local browser-based finance reconciliation tool for Excel settlement workbooks. The main user flow is:

1. Upload one or more local Excel files.
2. Map workbook sheets to data roles.
3. Review OCR/manual source rows from screenshots.
4. Run validation.
5. Export an Excel audit report.

Primary UI and logic live under `src/`. Documentation lives under `docs/`.

## Commands

Run commands from `/Users/jossyzhang/work/project-jossy/ideas/finance-validator`.

```bash
npm install
npm run dev
npm run lint
npm run test:unit
npm run test:e2e
npm run build
npm run serve
```

Use `npm run dev -- --host 127.0.0.1` for local browser testing.

## Architecture

- `src/App.tsx`: single-page workflow UI.
- `src/App.css`: app styling.
- `src/lib/workbook.ts`: workbook parsing, lazy row hydration, `.xlsx` image extraction.
- `src/lib/normalizer.ts`: field-mapping based normalization.
- `src/lib/validator.ts`: reconciliation and issue generation.
- `src/lib/money.ts`: exact cent conversion and Excel-style rounding.
- `src/lib/date.ts`: month normalization.
- `src/lib/ocr.ts`: browser OCR and OCR draft-row conversion.
- `src/lib/report.ts`: Excel audit report export.
- `tests/e2e/wizard.spec.ts`: Playwright upload smoke test.

## Domain Rules

- Tencent Docs are not read online in v1. Users download them as Excel first.
- Amounts must be converted to integer cents before comparison.
- Default tolerance is `0` yuan; one-cent differences are real differences.
- OCR rows do not participate in validation unless the user confirms them.
- Cost sign handling is controlled by the mapping item:
  - `as_is`
  - `invert`
  - `positive_cost`
- Share amount follows Excel behavior: `ROUND(netProfit * shareRatio, 2)`.
- `.xls` support is limited to structured cell data. Embedded screenshot handling requires `.xlsx`.

## Implementation Guidelines

- Keep raw source data separate from normalized data.
- Do not mutate uploaded files.
- Preserve the single-page workflow unless a larger redesign is explicitly requested.
- Prefer adding focused tests for finance/date/money behavior before changing validator logic.
- Keep report output auditable: include mapping, OCR confirmed rows, issues, month summaries, and notes.
- Avoid adding cloud OCR or online document integrations unless explicitly requested.

## Verification

For code changes, run:

```bash
npm run lint
npm run test:unit
npm run build
npm run test:e2e
```

For documentation-only changes, at least inspect the touched files and ensure Markdown links are valid relative paths.

## Documentation

- Requirements: `docs/需求文档.md`
- User manual: `docs/使用手册.md`
- Project quick start: `README.md`
