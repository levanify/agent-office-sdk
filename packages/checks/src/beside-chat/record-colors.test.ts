import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('U02 R01 prioritizes conditional colors without editing stored records or another view [cap:RT-34]', async () => {
  const current = await ownList()
  const site = await Site.open({
    contactTables: true,
    scalarFields: true,
    announced: {
      ...current,
      announced: {
        ...current.announced,
        'edit records createTable': '2026-12-21',
        'edit records addRecord': '2026-12-21',
        'edit records setField': '2026-12-21',
      },
    },
  })
  try {
    const company = await site.found(),
      boss = company.boss
    const id = idIn(await boss.do('create', { type: 'records', in: company.shared, title: 'Queue' }))
    await boss.edit(id, [
      {
        edit: 'createTable',
        label: 'Queue',
        fields: [
          { id: 'f_1', label: 'Name', kind: 'text', required: true },
          { id: 'f_2', label: 'Paid', kind: 'flag', required: false },
        ],
      },
    ])
    const header = await boss.read(id, { what: 'object' })
    const [schema] = z.tuple([z.object({ id: z.string() })]).parse(header['objects'])
    const table = schema.id
    const add = (name: string, display: string | null) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: name },
        { field: 'f_2', display },
      ],
    })
    await boss.edit(id, [add('East', 'false'), add('East', 'true'), add('West', 'false'), add('West', null)])
    const reader = await joins(site.office, company, 'reader', 'viewer')
    const first = await site.as(reader, '/files/' + id)
    const second = await site.as(boss, '/files/' + id)
    const editor = first.page.getByRole('region', { name: 'Contact tables' })
    const grid = editor.getByRole('table', { name: 'Queue' })
    const button = (name: string) => editor.getByRole('button', { name, exact: true })
    const select = (name: string, label: string) => editor.getByLabel(name, { exact: true }).selectOption({ label })
    await grid.waitFor()
    await second.page.getByRole('table', { name: 'Queue' }).waitFor()
    const color = async (n: number, value: string) => editor.getByLabel('Color ' + n, { exact: true }).fill(value)
    const rule = (n: number, value: string) => grid.getByRole('img', { name: 'Rule ' + n + ' · ' + value, exact: true })
    const original = await boss.read(id, { what: 'object', place: table })
    await button('Colors').click()
    await button('Add rule').click()
    await select('Filter field 1', 'Paid')
    await select('Filter value 1', 'No')
    await button('Use conditions').click()
    await color(1, '#aa3300')
    await button('Add rule').click()
    await select('Filter field 1', 'Name')
    await select('Filter value 1', 'East')
    await button('Use conditions').click()
    await color(2, '#2266ff')
    await button('Apply colors').click()
    expect(await rule(1, '#aa3300').count()).toBe(2)
    expect(await rule(2, '#2266ff').count()).toBe(1)
    expect(
      await rule(1, '#aa3300')
        .first()
        .evaluate((item) => getComputedStyle(item).backgroundColor),
    ).toBe('rgb(170, 51, 0)')
    expect(await second.page.getByRole('img', { name: /Rule \d/ }).count()).toBe(0)
    await button('Colors').click()
    await button('Move rule 2 up').click()
    await button('Apply colors').click()
    expect(await rule(1, '#2266ff').count()).toBe(2)
    expect(await rule(2, '#aa3300').count()).toBe(1)
    await button('Columns').click()
    await button('New view').click()
    await button('Done').click()
    await button('Colors').click()
    await button('Remove rule 1').click()
    await button('Apply colors').click()
    expect(await rule(1, '#aa3300').count()).toBe(2)
    await select('Grid view', 'View 1')
    expect(await rule(1, '#2266ff').count()).toBe(2)
    const before = await boss.read(id, { what: 'object', place: table })
    expect(before['revision']).toEqual(original['revision'])
    expect(before['objects']).toEqual(original['objects'])
    const records = z.array(z.object({ id: z.string(), text: z.string() })).parse(before['objects'])
    const row = records.find((item) => item.text === 'West\tfalse')
    if (row === undefined) throw Error('Missing unpaid row')
    const changed = await boss.edit(id, [{ edit: 'setField', table, record: row.id, field: 'f_2', display: 'true' }])
    await until(() => rule(2, '#aa3300').count(), 0)
    await boss.do('undo', { of: [idIn(changed, 'change')] })
    await until(() => rule(2, '#aa3300').count(), 1)
    await button('Columns').click()
    await editor.getByLabel('Show Name', { exact: true }).uncheck()
    await button('Done').click()
    expect(await rule(1, '#aa3300').count()).toBe(2)
    await button('Colors').click()
    await button('Edit rule 1').click()
    await select('Filter value 1', 'Yes')
    await button('Use conditions').click()
    await button('Apply colors').click()
    expect(await rule(1, '#aa3300').count()).toBe(1)
    await first.page.reload()
    await grid.waitFor()
    expect(await grid.getByRole('img', { name: /Rule \d/ }).count()).toBe(0)
    expect([...first.problems, ...second.problems].filter((msg) => !msg.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
