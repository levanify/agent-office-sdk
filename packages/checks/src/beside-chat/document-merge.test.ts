import { readFile } from 'node:fs/promises'
import { unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W01 merges pasted recipients in the document editor, names the refused rows and downloads the files [cap:DO-55]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Letter' }))
    const texts = ['Dear {{client}},', 'Pay {{total:number:0.00}}. {{note?}}', '{{#items}}', '{{name}}', '{{/items}}']
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: texts.map((paragraph) => ({ paragraph })) }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    await page.getByRole('button', { name: 'Insert', exact: true }).click()
    await page.getByRole('menu', { name: 'Insert' }).waitFor()
    const entry = page.getByRole('menuitem', { name: 'Merge recipients', exact: true })
    expect(await entry.count()).toBe(1)
    await entry.click()
    const dialog = page.getByRole('dialog', { name: 'Merge recipients', exact: true })
    await dialog.waitFor()
    const button = (name: string) => dialog.getByRole('button', { name, exact: true })
    expect(await button('Make files').isDisabled()).toBe(true)
    const paste = dialog.getByLabel('Recipients', { exact: true })
    await paste.fill('client\ttotals\nAda\t12.5')
    expect(await dialog.innerText()).toContain('no slot "totals"')
    expect(await button('Make files').isDisabled()).toBe(true)
    const lines = [
      'client\ttotal\tnote\titems.name',
      'Ada\t12.5\t\tDesk',
      '\t\t\tLamp',
      'Ben\tabout 3\tSoon\tChair',
      'Cleo\t7\t\tBook',
    ]
    await paste.fill(lines.join('\n'))
    await dialog.getByRole('combobox', { name: 'File names from', exact: true }).selectOption('client')
    expect(await dialog.innerText()).toContain('3 recipients')
    await button('Make files').click()
    const ready = dialog.getByRole('link', { name: 'Download 2 files', exact: true })
    await ready.waitFor()
    expect(await dialog.innerText()).toMatch(/Row 2 \(Ben\).*total/)
    const [download] = await Promise.all([page.waitForEvent('download'), ready.click()])
    expect(download.suggestedFilename()).toBe('Letter.zip')
    const packed = unpackFiles(new Uint8Array(await readFile(await download.path())))
    expect([...packed.keys()]).toEqual(['Ada.docx', 'Cleo.docx'])
    await until(() => textsOf(boss, id), texts)
    await dialog.getByRole('button', { name: 'Close', exact: true }).click()
    await dialog.waitFor({ state: 'hidden' })
  } finally {
    await site.close()
  }
}, 180_000)
