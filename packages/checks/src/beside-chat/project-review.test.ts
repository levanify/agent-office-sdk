import { readFile } from 'node:fs/promises'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { sent, sheetWith } from '../server/changed-in-office.ts'
import { idIn, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U10 F05 reviews the intact project once before saving the workbook and supports cancellation [cap:SH-77] [cap:SH-73]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const source = await sheetWith(boss, 'Projects', [[12, '=A1+3']], shared)
    const reply = await boss.do('download', { id: source, format: 'office' })
    const body = await fetch(idIn(reply, 'url'))
    expect(body.ok).toBe(true)
    const pack = OfficePackage.open(new Uint8Array(await body.arrayBuffer()))
    const main = 'xl/workbook.xml'
    const path = 'xl/vbaProject.bin'
    const data = Uint8Array.of(42, 9, 0, 5)
    const contents = pack.bytes(main)
    if (!contents) throw Error('Missing workbook')
    pack.setBytes(main, contents, 'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
    pack.setBytes(path, data, 'application/vnd.ms-office.vbaProject')
    pack.relate(main, 'http://schemas.microsoft.com/office/2006/relationships/vbaProject', path)
    const from = await sent(boss, 'Review.xlsm', pack.save())
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Review', in: shared, from, asNew: true }))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!C1', values: [[22]] }])
    const revision = numberIn(await boss.read(id))
    const { page } = await site.as(boss, '/files/' + id, { width: 1360, height: 880 })
    await page.getByRole('grid').waitFor()
    let downloads = 0
    page.on('download', () => {
      downloads++
    })
    const question = page.getByRole('dialog', { name: 'Before you download' })
    async function ask() {
      await page.getByRole('button', { name: 'Download', exact: true }).click()
      await page.getByRole('menuitem', { name: 'Excel file', exact: true }).click()
      await question.waitFor()
      expect(await question.locator('p').allTextContents()).toEqual([
        'VBA project 1 and its linked parts were preserved byte for byte. No macros were run.',
      ])
    }
    await ask()
    await question.getByRole('button', { name: 'Cancel' }).click()
    await question.waitFor({ state: 'hidden' })
    await ask()
    expect(downloads).toBe(0)
    const [saved] = await Promise.all([
      page.waitForEvent('download'),
      question.getByRole('button', { name: 'Download it anyway' }).click(),
    ])
    expect(downloads).toBe(1)
    expect(saved.suggestedFilename()).toMatch(/\.xlsm$/)
    const reopened = OfficePackage.open(await readFile(await saved.path()))
    expect(reopened.bytes(path)).toEqual(data)
    expect(reopened.text('xl/worksheets/sheet1.xml')).toContain('>22<')
    expect(numberIn(await boss.read(id))).toBe(revision)
  } finally {
    await site.close()
  }
}, 120000)
