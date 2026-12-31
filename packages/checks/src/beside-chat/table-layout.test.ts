import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W03 changes width, colour, alignment and repeated rows in the table panel [cap:DO-31] [cap:DO-32]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Table design' }))
    const table = 'table 1'
    await boss.edit(id, [
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 0,
        totalRow: false,
        columnWidths: [120, 120],
        content: [
          ['Key', 'Place'],
          ['First', 'North'],
          ['Second', 'South'],
        ],
      },
    ])
    const agent = await agentOf(boss)
    const read = (address: string) => agent.read(id, { what: 'object', place: table + ' ' + address })
    const info = Schema.Struct({
      objects: Schema.Tuple([
        Schema.Struct({
          documentCell: Schema.Struct({
            format: Schema.Struct({
              width: Schema.Finite,
              vertical: Schema.String,
              fill: Schema.NullOr(Schema.String),
              borders: Schema.Struct({ right: Schema.NullOr(Schema.Struct({ width: Schema.Finite })) }),
            }),
            flow: Schema.Struct({ headingRows: Schema.Finite, rowsMayBreak: Schema.Boolean }),
          }),
        }),
      ]),
    })
    const current = async () => Schema.decodeUnknownSync(info)(await read('A2')).objects[0].documentCell
    const paragraph = Schema.decodeUnknownSync(
      Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String })]) }),
    )(await read('A2 paragraph 1')).objects[0]
    const { page } = await site.as(boss, '/files/' + id + '?place=' + paragraph.id, { width: 1600, height: 900 })
    const open = async () => {
      await page.getByRole('button', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await page.getByRole('region', { name: 'Cell A2', exact: true }).waitFor({ timeout: 8000 })
    }
    const set = async (name: string, value: string) => {
      const field = page.getByRole('textbox', { name })
      await field.fill(value, { timeout: 6000 })
      await field.press('Enter')
    }
    await open()
    await set('Column width', '102')
    await until(async () => (await current()).format.width, 102, 8)
    await page.getByRole('combobox', { name: 'Text stands' }).selectOption('middle')
    await until(async () => (await current()).format.vertical, 'middle', 8)
    await page.getByRole('button', { name: 'Background of the cells' }).click({ timeout: 6000 })
    await page.getByRole('button', { name: '#b42318', exact: true }).last().click({ timeout: 6000 })
    await until(async () => (await current()).format.fill, '#B42318', 8)
    await page
      .getByRole('region', { name: 'Cell A2', exact: true })
      .getByRole('button', { name: 'Right', exact: true })
      .click({ timeout: 6000 })
    await until(async () => (await current()).format.borders.right?.width, 0.5, 8)
    await set('Rows repeated on every page', '1')
    await until(async () => (await current()).flow.headingRows, 1, 8)
    const split = page.getByRole('checkbox', { name: 'A row may go on over two pages' })
    expect(await split.isChecked()).toBe(false)
    await split.click()
    await until(async () => (await current()).flow.rowsMayBreak, true, 8)
    const before = await current()
    await page.reload()
    await open()
    expect(await split.isChecked()).toBe(true)
    expect(await current()).toEqual(before)
    await split.click()
    await until(async () => (await current()).flow.rowsMayBreak, false, 8)
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(current, before, 8)
  } finally {
    await site.close()
  }
}, 180_000)
