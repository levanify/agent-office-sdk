import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W03 enters a live total, follows a newly inserted data row and keeps the result as text [cap:DO-35]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Live totals' }))
    await boss.edit(id, [
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: true,
        content: [
          ['Team', 'Count'],
          ['North', '2'],
          ['South', '3'],
          ['Total', ''],
        ],
      },
    ])
    const agent = await agentOf(boss)
    const read = async (cell: string) =>
      Schema.decodeUnknownSync(
        Schema.Struct({
          objects: Schema.Tuple([
            Schema.Struct({
              id: Schema.String,
              text: Schema.String,
              documentCell: Schema.optional(Schema.Struct({ expression: Schema.optional(Schema.String) })),
            }),
          ]),
        }),
      )(await agent.read(id, { what: 'object', place: 'table 1 ' + cell })).objects[0]
    const paragraph = await read('B4 paragraph 1'),
      target = await read('B4')
    const { page } = await site.as(boss, '/files/' + id + '?place=' + paragraph.id, { width: 1600, height: 900 })
    const open = async () => {
      await page.getByRole('button', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await page.getByRole('button', { name: 'Move rows up', exact: true }).waitFor({ timeout: 8000 })
    }
    await open()
    const editor = page.getByLabel('Table formula', { exact: true })
    expect(await editor.count()).toBe(1)
    await editor.fill('=SUM(ABOVE)')
    await page.getByRole('button', { name: 'Apply formula', exact: true }).click()
    await until(async () => (await read('B4')).text, '5')
    await boss.edit(id, [{ edit: 'insertTableRows', table: 'table 1', before: 4, content: [['East', '7']] }])
    await until(async () => (await read('B5')).text, '12')
    await page.getByRole('region', { name: 'Cell B5', exact: true }).waitFor({ timeout: 8000 })
    expect((await read('B5')).id).toBe(target.id)
    await page.reload()
    await open()
    expect(await editor.inputValue()).toBe('=SUM(ABOVE)')
    await page.getByRole('button', { name: 'Keep result as text', exact: true }).click()
    await until(async () => (await read('B5')).documentCell?.expression, undefined)
    expect((await read('B5')).text).toBe('12')
  } finally {
    await site.close()
  }
}, 180_000)
