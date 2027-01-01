import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S28 creates, changes and removes a sparkline alongside an agent on a server announcing the edit', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setSparkline': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20' },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Trends', in: shared }))
    const target = 'Sheet1!E2',
      source = 'Sheet1!A2:D2',
      ask = { id, place: target, what: 'object' }
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[-3, 4, null, 6]] }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
    const open = async (): Promise<void> => {
      await toCell(page, 'E2')
      await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Sparklines' }).click({ timeout: 8000 })
    }
    const response = Schema.Struct({
      objects: Schema.Array(
        Schema.Struct({ cell: Schema.Struct({ sparkline: Schema.optional(Schema.Struct({ kind: Schema.String })) }) }),
      ),
    })
    const kind = async () =>
      Schema.decodeUnknownSync(response)(await http.do('fetch', ask)).objects[0]?.cell.sparkline?.kind ?? 'none'
    await open()
    await page.getByRole('textbox', { name: 'Source data' }).fill('A2:D2')
    await page.getByRole('combobox', { name: 'Empty cells' }).selectOption('span')
    await page.getByRole('button', { name: 'Apply sparklines' }).click()
    await until(kind, 'line', 10)
    expect(await mcp.do('fetch', ask)).toMatchObject({
      objects: [{ cell: { sparkline: { kind: 'line', source, empty: 'span' } } }],
    })
    await mcp.edit(id, [{ edit: 'setSparkline', target, source, kind: 'column', axis: true }])
    await until(kind, 'column', 10)
    await page.reload()
    await page.getByRole('grid').waitFor()
    await open()
    expect(await page.getByRole('combobox', { name: 'Trend' }).inputValue()).toBe('column')
    await page.getByRole('dialog').getByRole('button', { name: 'Remove', exact: true }).click()
    await until(kind, 'none', 10)
  } finally {
    await site.close()
  }
}, 90_000)

it('S28 takes back a win and loss trend of the author alone, after an agent changed one of its numbers [cap:SH-59]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setSparkline': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20' },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found(),
      mcp = overMcp(await agentOf(boss), site.address),
      id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Trends', in: shared }))
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[-3, 4, null, 6]] }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
    await toCell(page, 'E2')
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: 'Sparklines' }).click({ timeout: 8000 })
    await page.getByRole('textbox', { name: 'Source data' }).fill('A2:D2')
    await page.getByRole('combobox', { name: 'Trend' }).selectOption('winLoss')
    await page.getByRole('button', { name: 'Apply sparklines' }).click()
    const at = async (place: string) => JSON.stringify(await mcp.do('fetch', { id, place, what: 'object' }))
    await until(async () => (await at('Sheet1!E2')).includes('"kind":"winLoss"'), true, 10)
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[-8]] }])
    await toCell(page, 'B2')
    await page.getByRole('gridcell', { selected: true, name: '-8' }).waitFor()
    await page.keyboard.press('ControlOrMeta+z')
    await until(async () => (await at('Sheet1!E2')).includes('sparkline'), false, 10)
    expect(await at('Sheet1!B2')).toContain('-8')
  } finally {
    await site.close()
  }
}, 90_000)
