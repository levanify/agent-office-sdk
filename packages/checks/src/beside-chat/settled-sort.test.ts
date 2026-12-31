import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W03 changes the settled B2 address at first display of B3 on a local sort [cap:DO-34]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'With a settled address' }))
    await boss.edit(id, [
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: false,
        content: [
          ['Team', 'Sales'],
          ['East', '2,5'],
          ['West', '10'],
          ['South', '1,3'],
        ],
      },
    ])
    const agent = await agentOf(boss)
    const [target] = Schema.decodeUnknownSync(
      Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String })]) }),
    )(await agent.read(id, { what: 'object', place: 'table 1 B2 paragraph 1' })).objects
    const { page } = await site.as(boss, '/files/' + id + '?place=' + target.id, { width: 1600, height: 900 })
    await page.getByRole('button', { name: 'Table', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: 'Table', exact: true }).click({ timeout: 8000 })
    const sort = page.getByRole('region', { name: 'Sort rows', exact: true })
    await sort.getByLabel('Number format').selectOption('de-DE')
    const current = () => new URL(page.url()).searchParams.get('place')?.split(' ')[2]
    await until(async () => current(), 'B2', 8)
    await sort.getByRole('button', { name: 'Sort ascending', exact: true }).click()
    await page.getByRole('region', { name: 'Cell B3', exact: true }).waitFor({ timeout: 8000 })
    const moved = current()
    await until(async () => current(), 'B3', 8)
    expect(moved).toBe('B3')
    const [after] = Schema.decodeUnknownSync(
      Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String })]) }),
    )(await agent.read(id, { what: 'object', place: 'table 1 B3 paragraph 1' })).objects
    expect(after.id).toBe(target.id)
  } finally {
    await site.close()
  }
}, 180_000)
