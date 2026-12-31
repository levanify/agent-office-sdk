import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'
it('W03 converts selected paragraphs with a semicolon, reopens the table and restores its text [cap:DO-36]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Text to grid' }))
    const source = 'North;"A;B";'
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: source }, { paragraph: 'South;C;' }] },
    ])
    const agent = await agentOf(boss)
    const read = async (place: string) =>
      Schema.decodeUnknownSync(Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ text: Schema.String })]) }))(
        await agent.read(id, { what: 'object', place }),
      ).objects[0].text
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const choose = async () => {
      await page.getByRole('button', { name: 'Insert', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Table', exact: true }).click({ timeout: 8000 })
      const dialog = page.getByRole('dialog', { name: 'Add a table' })
      await dialog.getByLabel('Rows', { exact: true }).waitFor({ timeout: 8000 })
      return dialog
    }
    await page.getByRole('textbox', { name: 'Document' }).focus()
    await page.keyboard.press('ControlOrMeta+a')
    const first = await choose()
    const convert = first.getByRole('button', { name: 'Convert text to table', exact: true })
    expect(await convert.count()).toBe(1)
    await first.getByLabel('Delimiter').selectOption('semicolon')
    await convert.click()
    await until(async () => JSON.stringify(await boss.read(id)), expect.stringContaining('A;B'), 8)
    await page.getByRole('button', { name: 'Table', exact: true }).waitFor({ timeout: 8000 })
    expect(await read('table 1 B1')).toBe('A;B')
    expect(await read('table 1 C2')).toBe('')
    await page.reload()
    const next = await choose()
    await next.getByLabel('Delimiter').selectOption('semicolon')
    await next.getByRole('button', { name: 'Convert table to text', exact: true }).click()
    await until(async () => read('paragraph 1'), source, 8)
    expect(await read('paragraph 2')).toBe('South;C;')
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(async () => read('table 1 B2'), 'C', 8)
  } finally {
    await site.close()
  }
}, 180_000)
