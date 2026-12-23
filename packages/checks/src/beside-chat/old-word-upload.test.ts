import { Buffer } from 'node:buffer'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { oldReport } from '../documents/old-report.ts'
import { Site } from './site.ts'

it('F01 U10 uploads a Word 97 file in the browser, says what was left out and opens it for editing [cap:DO-68]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      { page, problems } = await site.as(boss, `/files/${shared}`),
      old = oldReport({}, [{ name: 'Macros', bytes: Buffer.alloc(0) }])
    await page.getByRole('button', { name: 'New', exact: true }).first().click()
    const [chooser] = await Promise.all([
      page.waitForEvent('filechooser'),
      page.getByRole('menuitem', { name: 'Upload files' }).click(),
    ])
    await chooser.setFiles([{ name: 'Old report.doc', mimeType: 'application/msword', buffer: Buffer.from(old) }])
    await expect.poll(() => page.getByText(/^Old report\.doc: .*macros/).count(), { timeout: 20_000 }).toBe(1)
    await page.getByRole('button', { name: 'Old report', description: 'Rename', exact: true }).waitFor()
    await page.getByText('Open the books').first().waitFor()
    await page.getByText('Closing words').first().click()
    await page.keyboard.press('End')
    await page.keyboard.type(' for today')
    await page.getByText('Closing words for today').first().waitFor()
    await page.getByRole('button', { name: 'Download', exact: true }).click()
    const [download] = await Promise.all([
      page.waitForEvent('download'),
      page.getByRole('menuitem', { name: 'The file as it was uploaded' }).click(),
    ])
    expect(download.suggestedFilename()).toBe('Old report.doc')
    expect(Buffer.compare(await readFile(await download.path()), Buffer.from(old))).toBe(0)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
