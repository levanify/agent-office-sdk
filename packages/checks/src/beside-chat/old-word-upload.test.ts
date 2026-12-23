import { Buffer } from 'node:buffer'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { oldReport } from '../documents/old-report.ts'
import { textsOf } from '../server/changed-in-office.ts'
import { Site } from './site.ts'

const pictures = process.env['PICTURES']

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
    const field = page.getByRole('textbox', { name: 'Document', exact: true }),
      id = new URL(page.url()).pathname.split('/').at(-1) ?? ''
    await field.waitFor()
    expect((await textsOf(boss, id)).filter((text) => /^Clos|^Open/.test(text))).toEqual([
      'Open the books',
      'Close the books',
      'Closing words',
    ])
    await field.focus()
    await field.press('ControlOrMeta+End')
    await expect.poll(() => field.inputValue()).toBe('Closing words')
    if (pictures !== undefined) await page.screenshot({ path: join(pictures, 'old-word-upload.png') })
    await page.keyboard.type(' for today')
    await expect.poll(() => textsOf(boss, id), { timeout: 20_000 }).toContain('Closing words for today')
    await page.getByRole('button', { name: 'Download', exact: true }).click()
    await page.getByRole('menuitem', { name: 'The file as it was uploaded' }).click()
    await expect.poll(() => page.getByText('without what was changed here since').count(), { timeout: 20_000 }).toBe(1)
    const [download] = await Promise.all([
      page.waitForEvent('download'),
      page.getByRole('button', { name: 'Download it anyway' }).click(),
    ])
    expect(download.suggestedFilename()).toBe('Old report.doc')
    expect(Buffer.compare(await readFile(await download.path()), Buffer.from(old))).toBe(0)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
