import { expect, test } from '@playwright/test'
import path from 'node:path'

test('uploads a workbook and exposes mapping/OCR/validation workflow', async ({ page }) => {
  await page.goto('/')

  await expect(page.getByRole('heading', { name: '财务表校验工具' })).toBeVisible()
  await page
    .locator('input[type="file"]')
    .setInputFiles(path.resolve('..', '米娅&爱谱雷《豪宅修复日记》分成结算单（2026年3月）.xlsx'))

  await expect(page.locator('.file-row strong').filter({ hasText: '豪宅修复日记' })).toBeVisible()
  await expect(page.getByRole('button', { name: '明细截图' })).toBeVisible()
  await expect(page.getByRole('heading', { name: 'OCR复核' })).toBeVisible()
  await expect(page.getByRole('button', { name: /运行校验/ })).toBeVisible()
})
