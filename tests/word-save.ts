import { expect, type Page } from '@playwright/test';

// Word is the user-facing file. Inspect exact editor-only attributes through
// recovery, since importing the saved DOCX normalizes units and defaults.
export async function saveWordAndReadModel(page: Page) {
  const pending = page.waitForEvent('download');
  await page.keyboard.press('ControlOrMeta+s');
  const file = await pending;
  expect(file.suggestedFilename()).toMatch(/\.docx$/i);
  expect(await file.failure()).toBeNull();
  await expect(page.getByText('이 PC에 저장됨', { exact: true })).toBeVisible();
  return page.evaluate(async () => {
    const { readHistory } = await import('/src/recovery.ts');
    return readHistory()[0];
  });
}
