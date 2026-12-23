import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U02 T01 filters by a Boolean and a name without changing a second viewer or the stored table [cap:RT-31]', async () => {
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
    const rows = () => grid.locator('tbody tr[aria-rowindex]').allTextContents()
    const before = await rows()
    expect(before).toHaveLength(4)
    await button('Filter').click()
    await select('Filter field 1', 'Paid')
    await select('Filter value 1', 'No')
    await button('Add condition').click()
    await select('Filter field 2', 'Name')
    await select('Filter value 2', 'East')
    await button('Apply filters').click()
    expect(await rows()).toHaveLength(1)
    expect(await grid.locator('tbody tr[aria-rowindex] td:nth-child(2)').innerText()).toBe('East')
    expect(await grid.locator('tbody tr[aria-rowindex] td:nth-child(3) span').innerText()).toBe('false')
    expect(await second.page.getByRole('table', { name: 'Queue' }).locator('tbody tr[aria-rowindex]').count()).toBe(4)
    await button('Filter').click()
    await select('Match conditions', 'Any')
    await button('Apply filters').click()
    expect(await rows()).toHaveLength(3)
    await button('Filter').click()
    await button('Remove condition 2').click()
    await select('Filter value 1', 'Unset')
    await button('Apply filters').click()
    expect(await rows()).toHaveLength(1)
    expect(await grid.locator('tbody tr[aria-rowindex] td:nth-child(2)').innerText()).toBe('West')
    expect(await grid.locator('tbody tr[aria-rowindex] td:nth-child(3) span').innerText()).toBe('—')
    await button('Clear filters').click()
    expect(await rows()).toEqual(before)
    expect(await boss.read(id, { what: 'object', place: table })).toHaveProperty('revision', 2)
    expect([...first.problems, ...second.problems]).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
