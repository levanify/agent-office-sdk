import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W03 splits a full vertical and horizontal span in the table panel and restores it on undo [cap:DO-30]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Span' }))
    const table = 'table 1'
    await boss.edit(id, [
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: false,
        content: [
          ['Head', 'Type', 'Value'],
          ['A', 'B', 'C'],
          ['D', 'E', 'F'],
          ['G', 'H', 'I'],
        ],
      },
      { edit: 'mergeTableCells', table, cells: 'A2:B3', merge: true },
    ])
    const agent = await agentOf(boss)
    const read = async (place: string) =>
      Schema.decodeUnknownSync(
        Schema.Struct({ objects: Schema.Array(Schema.Struct({ id: Schema.String, text: Schema.String })) }),
      )(await agent.read(id, { what: 'object', place: table + ' ' + place })).objects[0]
    const paragraph = await read('A2 paragraph 1')
    if (!paragraph) throw Error('Missing paragraph')
    const { page } = await site.as(boss, '/files/' + id + '?place=' + paragraph.id, { width: 1600, height: 900 })
    const open = async () => {
      await page.getByRole('button', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Table', exact: true }).click({ timeout: 8000 })
    }
    const selected = (name: string) => page.getByRole('region', { name: 'Cell ' + name, exact: true })
    const split = page.getByRole('button', { name: 'Split merged cell', exact: true })
    await open()
    await page.getByRole('button', { name: 'Move rows down', exact: true }).waitFor({ timeout: 8000 })
    expect(await selected('A2:B3').count()).toBe(1)
    await split.click({ timeout: 8000 })
    await selected('A2').waitFor({ timeout: 8000 })
    await until(async () => (await read('B3'))?.text, '')
    expect((await read('A2'))?.text).toEqual('A\nB\nD\nE')
    expect(await read('A2 paragraph 1')).toEqual(paragraph)
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await selected('A2:B3').waitFor({ timeout: 8000 })
    await until(async () => (await read('A2'))?.text, 'A\nB\nD\nE')
    await page.reload()
    await open()
    await selected('A2:B3').waitFor({ timeout: 8000 })
    expect(await split.isEnabled()).toBe(true)
  } finally {
    await site.close()
  }
}, 180_000)
