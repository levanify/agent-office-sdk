import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W03 sorts by the selected decimal column, follows the moved cell and reloads the order [cap:DO-34]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Regional sales' }))
    await boss.edit(id, [
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: false,
        content: [
          ['Area', 'Revenue'],
          ['East', '2,5'],
          ['West', '10'],
          ['South', '1,3'],
        ],
      },
    ])
    const agent = await agentOf(boss)
    const read = async (cell: string) =>
      Schema.decodeUnknownSync(
        Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String, text: Schema.String })]) }),
      )(await agent.read(id, { what: 'object', place: 'table 1 ' + cell })).objects[0]
    const target = await read('B2'),
      paragraph = await read('B2 paragraph 1')
    const { page } = await site.as(boss, '/files/' + id + '?place=' + paragraph.id, { width: 1600, height: 900 })
    const open = async () => {
      await page.getByRole('button', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await page.getByRole('button', { name: 'Move rows up', exact: true }).waitFor({ timeout: 8000 })
    }
    await open()
    const sort = page.getByRole('region', { name: 'Sort rows', exact: true })
    expect(await sort.count()).toBe(1)
    await sort.getByLabel('Number format').selectOption('de-DE')
    await sort.getByRole('button', { name: 'Sort ascending', exact: true }).click()
    await until(() => read('B3'), target)
    await page.getByRole('region', { name: 'Cell B3', exact: true }).waitFor({ timeout: 8000 })
    expect((await read('A1')).text).toBe('Area')
    expect((await read('A2')).text).toBe('South')
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(() => read('B2'), target)
    await sort.getByRole('button', { name: 'Sort descending', exact: true }).click()
    await until(async () => (await read('A2')).text, 'West')
    await page.reload()
    await open()
    await page.getByRole('region', { name: 'Cell B3', exact: true }).waitFor({ timeout: 8000 })
    expect(await read('B3 paragraph 1')).toEqual(paragraph)
  } finally {
    await site.close()
  }
}, 180_000)
