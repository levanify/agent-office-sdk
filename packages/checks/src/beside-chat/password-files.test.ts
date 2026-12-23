import { readFile } from 'node:fs/promises'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { compoundParts } from '../engines/compound-bytes.ts'
import { unlockedFile } from '../engines/office-lock.ts'
import { cellsIn, given, sheetWith } from '../server/changed-in-office.ts'
import { locked, password } from '../server/locked-files.ts'
import { joins } from '../server/test-office.ts'
import { Site } from './site.ts'

const inside = (bytes: Uint8Array): OfficePackage =>
  OfficePackage.open(unlockedFile(new Map(compoundParts(bytes).map((part) => [part.path, part.bytes])), password))

it('U10 T14 F04 asks for the password of a locked upload, keeps it for another try and opens it [cap:SH-72]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      buffer = Buffer.from(locked(await given(boss, await sheetWith(boss, 'Prices', [[5, 7, '=A1*B1']], shared)))),
      { page, context, problems } = await site.as(boss, `/files/${shared}`),
      send = async (name: string) => {
        await page.getByRole('button', { name: 'New', exact: true }).click()
        const [chooser] = await Promise.all([
          page.waitForEvent('filechooser'),
          page.getByRole('menuitem', { name: 'Upload files', exact: true }).click(),
        ])
        await chooser.setFiles({ name, mimeType: 'application/octet-stream', buffer })
      },
      dialog = page.getByRole('dialog', { name: 'This file is locked with a password' })
    await send('Left alone.xlsx')
    await page.getByText('Left alone.xlsx').first().waitFor()
    await expect.poll(() => dialog.count(), { timeout: 45_000 }).toBe(1)
    await dialog.getByRole('button', { name: 'Cancel' }).click()
    await dialog.waitFor({ state: 'detached' })
    await page.getByRole('list', { name: 'Files being sent' }).waitFor({ state: 'detached' })
    await send('Budget.xlsx')
    const field = dialog.getByLabel('Password'),
      open = dialog.getByRole('button', { name: 'Open' })
    expect(await field.getAttribute('type')).toBe('password')
    await field.fill('wrong staple')
    await open.click()
    await dialog.getByText('This password does not open the file').waitFor()
    await field.fill(password)
    await open.click()
    await page.waitForURL(/\/files\/a_/)
    const id = new URL(page.url()).pathname.split('/').at(-1) ?? ''
    expect(await cellsIn(boss, id, 'Sheet1!A1:C1')).toEqual([[5, 7, 35]])
    expect(problems.filter((problem) => !/status of (403|422)/.test(problem))).toEqual([])
    await context.close()
  } finally {
    await site.close()
  }
}, 240_000)
it('U10 T14 F04 downloads a locked copy with a password entered twice, also for a viewer [cap:SH-72][cap:DO-65]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      id = await sheetWith(boss, 'Prices', [[5, 7, '=A1*B1']], shared)
    for (const who of [boss, await joins(site.office, site.acme, 'vic', 'viewer')]) {
      const { page, context } = await site.as(who, `/files/${id}`)
      await page.getByRole('button', { name: 'Download', exact: true }).click()
      await page.getByRole('menuitem', { name: 'PDF', exact: true }).waitFor()
      const item = page.getByRole('menuitem', { name: 'Excel file with a password', exact: true })
      expect(await item.count()).toBe(1)
      await item.click()
      const dialog = page.getByRole('dialog', { name: 'Lock this copy with a password' }),
        first = dialog.getByLabel('Password', { exact: true }),
        again = dialog.getByLabel('The same password again'),
        take = dialog.getByRole('button', { name: 'Download' })
      await first.fill(password)
      await again.fill('typo')
      expect(await take.isDisabled()).toBe(true)
      await dialog.getByText('The two passwords are not the same').waitFor()
      await again.fill(password)
      const [download] = await Promise.all([page.waitForEvent('download'), take.click()])
      expect(download.suggestedFilename()).toBe('Prices.xlsx')
      const pack = inside(new Uint8Array(await readFile(await download.path())))
      expect(pack.text('xl/worksheets/sheet1.xml')).toContain('<v>35</v>')
      await dialog.waitFor({ state: 'detached' })
      await context.close()
    }
  } finally {
    await site.close()
  }
}, 240_000)
