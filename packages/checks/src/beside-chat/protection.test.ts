import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('S18 applies workbook rules from the editor to HTTP and MCP and keeps mixed edits atomic', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet protectWorkbook': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20' },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Plan', in: shared }))
    const at = 'Sheet1!A1',
      ask = { id, place: at, what: 'object' },
      rename = { edit: 'renameSheet', sheet: 'Sheet1', name: 'Sales' }
    await mcp.edit(id, [{ edit: 'setCells', at, values: [[12]] }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
    const open = async (): Promise<void> => {
      await page.getByRole('button', { name: 'Data', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Workbook structure' }).click({ timeout: 8000 })
    }
    const response = Schema.Struct({
      objects: Schema.Array(
        Schema.Struct({
          cell: Schema.Struct({ structure: Schema.optional(Schema.Struct({ allowed: Schema.Array(Schema.String) })) }),
        }),
      ),
    })
    const policy = async () =>
      Schema.decodeUnknownSync(response)(await http.do('fetch', ask)).objects[0]?.cell.structure?.allowed.join() ??
      'off'
    await open()
    await page.getByText('Reorder sheets', { exact: true }).click()
    await page.getByRole('button', { name: 'Lock structure' }).click()
    await until(policy, 'move', 10)
    for (const client of [http, mcp]) {
      expect(await client.tryEdit(id, [{ edit: 'setCells', at, values: [[99]] }, rename])).toHaveProperty(
        'refused',
        'not_allowed',
      )
      expect(await client.do('fetch', ask)).toMatchObject({
        objects: [{ cell: { value: 12, structure: { allowed: ['move'], managed: false } } }],
      })
    }
    await page.reload()
    await page.getByRole('grid').waitFor()
    await open()
    await page.getByRole('button', { name: 'Unlock', exact: true }).click()
    await until(policy, 'off', 10)
    await mcp.edit(id, [rename])
    expect(await http.do('fetch', { ...ask, place: 'Sales!A1' })).toMatchObject({ objects: [{ cell: { value: 12 } }] })
  } finally {
    await site.close()
  }
}, 90_000)
