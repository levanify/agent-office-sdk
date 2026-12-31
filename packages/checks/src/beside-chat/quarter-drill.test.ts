import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S11 L05 drills from the selected quarter subtotal to its two stable source rows [cap:SH-50]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet setTable': '2026-12-20',
        'edit spreadsheet setPivot': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller
    const mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Revenue', in: shared }))
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Team', 'Date', 'Sales'],
          ['A', 45292, 5],
          ['Z', 45383, 7],
          ['Z', 45412, 9],
        ],
      },
      { edit: 'setTable', range: 'Sheet1!A1:C4', name: 'Orders' },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click()
    await page.getByRole('menuitem', { name: /^Table/ }).click()
    const panel = page.getByRole('region', { name: 'Pivot tables' })
    const form = panel.getByRole('group', { name: 'New pivot', exact: true })
    await form.getByRole('combobox', { name: 'Group column dates' }).selectOption({ label: 'Quarter' })
    await form.getByRole('combobox', { name: 'Order rows by' }).selectOption({ label: 'Largest subtotal first' })
    await form.getByRole('textbox', { name: 'Top left cell' }).fill('F2')
    await form.getByRole('button', { name: 'Create pivot' }).click()
    await until(
      () => cellsOf(mcp, id, 'Sheet1!F3:I5'),
      [
        ['Team', '2024 Q1', '2024 Q2', 'Grand Total'],
        ['Z', null, 16, 16],
        ['A', 5, null, 5],
      ],
      12,
    )
    await toCell(page, 'H4')
    const trace = panel.getByRole('button', { name: 'Trace selected result' })
    expect(await trace.count()).toBe(1)
    await trace.press('Enter')
    expect(await panel.getByRole('textbox', { name: 'Trace pivot result' }).inputValue()).toBe('Sheet1!H4')
    const { sources } = Schema.decodeUnknownSync(
      Schema.Struct({
        sources: Schema.Array(Schema.Struct({ place: Schema.String, pivotRow: Schema.optional(Schema.String) })),
      }),
    )(await http.read(id, { what: 'trace', place: 'Sheet1!H4' }))
    const rows = sources.slice(1)
    expect(rows.map((step) => step.place)).toEqual(['Sheet1!C3', 'Sheet1!C4'])
    for (const step of rows) {
      const row = Schema.decodeUnknownSync(Schema.String.check(Schema.isMinLength(1)))(step.pivotRow)
      const link = panel.getByRole('button').filter({ hasText: step.place })
      expect(await link.innerText()).toContain(row)
    }
    await panel.getByRole('button').filter({ hasText: 'Sheet1!C4' }).press('Enter')
    await until(() => page.getByLabel('Go to a cell or a name').inputValue(), 'C4', 10)
  } finally {
    await site.close()
  }
}, 120_000)
