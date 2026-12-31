import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const info = Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String, text: Schema.String })]) })
it('W03 follows the selected cell as its row and column move in the table panel [cap:DO-29]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Items' }))
    await boss.edit(id, [
      {
        edit: 'addTable',
        where: 'end',
        content: [
          ['Name', 'Sales', 'Costs'],
          ['North', 'Red', 'Low'],
          ['South', 'Blue', 'High'],
        ],
        headingRows: 1,
        totalRow: false,
      },
    ])
    const agent = await agentOf(boss)
    const read = async (place: string) =>
      Schema.decodeUnknownSync(info)(await agent.read(id, { what: 'object', place })).objects[0]
    const target = await read('table 1 B3')
    const paragraph = await read('table 1 B3 paragraph 1')
    const { page } = await site.as(boss, '/files/' + id + '?place=' + paragraph.id, { width: 1600, height: 900 })
    const open = async () => {
      await page.getByRole('button', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Table', exact: true }).click({ timeout: 8000 })
    }
    const selected = async (cell: string) =>
      page.getByRole('region', { name: 'Cell ' + cell, exact: true }).waitFor({ timeout: 8000 })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await open()
    await selected('B3')
    expect(await button('Move rows down').isDisabled()).toBe(true)
    await button('Move rows up').click()
    await selected('B2')
    await until(() => read('table 1 B2'), target)
    await button('Move columns left').click()
    await selected('A2')
    await until(() => read('table 1 A2'), target)
    expect(await button('Move columns left').isDisabled()).toBe(true)
    expect(await read('table 1 A2 paragraph 1')).toEqual(paragraph)
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(() => read('table 1 B2'), target)
    await selected('B2')
    const destination = () => Promise.resolve(new URL(page.url()).searchParams.get('place'))
    await until(destination, 'table 1 B2', 5)
    await page.reload()
    await open()
    await selected('B2')
    expect(await read('table 1 B2 paragraph 1')).toEqual(paragraph)
    await until(destination, 'table 1 B2', 5)
  } finally {
    await site.close()
  }
}, 180_000)
