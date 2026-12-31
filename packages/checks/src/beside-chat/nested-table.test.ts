import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W03 adds a child table, shifts its selected cell and reloads the inner selection [cap:DO-33]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Breakdown' }))
    await boss.edit(id, [
      {
        edit: 'addTable',
        where: 'end',
        content: [
          ['Area', 'Sales'],
          ['North', 'Detail'],
        ],
        headingRows: 1,
        totalRow: false,
      },
    ])
    const agent = await agentOf(boss),
      parent = 'table 1 B2',
      inner = parent + ' table 1'
    const read = async (place: string) =>
      Schema.decodeUnknownSync(
        Schema.Struct({
          objects: Schema.Array(Schema.Struct({ id: Schema.String, text: Schema.String, place: Schema.String })),
        }),
      )(await agent.read(id, { what: 'object', place })).objects[0]
    const before = await read(parent + ' paragraph 1')
    if (before === undefined) throw Error('Missing original paragraph')
    const { page } = await site.as(boss, '/files/' + id + '?place=' + before.id, { width: 1600, height: 900 })
    const choose = async (menu: string, name: string) => {
      await page.getByRole('button', { name: menu, exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name, exact: true }).click({ timeout: 8000 })
    }
    await choose('Insert', 'Table')
    const dialog = page.getByRole('dialog', { name: 'Add a table' })
    await dialog.getByLabel('Rows').fill('2', { timeout: 8000 })
    await dialog.getByLabel('Columns').fill('2', { timeout: 8000 })
    await dialog.getByRole('button', { name: 'Add', exact: true }).click()
    const destination = () => Promise.resolve(new URL(page.url()).searchParams.get('place'))
    await until(destination, inner + ' A1 paragraph 1', 8)
    await page.keyboard.type('West')
    await until(async () => (await read(inner + ' A1'))?.text, 'West')
    const target = await read(inner + ' A1')
    await choose('Table', 'Insert columns left')
    await until(destination, inner + ' B1 paragraph 1', 8)
    await until(async () => (await read(inner + ' B1'))?.id, target?.id)
    expect((await read('table 1 A2'))?.text).toBe('North')
    expect((await read(parent + ' paragraph 1'))?.id).toBe(before.id)
    await page.reload()
    await choose('Table', 'Table')
    await page.getByRole('region', { name: 'Cell B1', exact: true }).waitFor({ timeout: 8000 })
    expect(await read(inner + ' B1')).toMatchObject({ id: target?.id, text: 'West', place: inner + ' B1' })
  } finally {
    await site.close()
  }
}, 180_000)
