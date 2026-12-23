import type { Page } from 'playwright-core'
import { expect } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

export async function marginReport() {
  const site = await Site.open()
  try {
    const acme = await site.found(),
      { boss } = acme,
      agent = await agentOf(boss),
      http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address),
      id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Margin', in: acme.shared }))
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1200, 800],
          ['North', '=2+3'],
        ],
      },
      { edit: 'addSheet', name: 'Report' },
      {
        edit: 'setCells',
        at: 'Report!A1',
        values: [['=Sheet1!A1-Sheet1!B1', '=A1/Sheet1!A1', '=Sheet1!A2&" region"']],
      },
      { edit: 'setStyle', range: 'Report!B1', numberFormat: '0%' },
      { edit: 'setName', name: 'Revenue', means: 'Sheet1!A1' },
      { edit: 'setName', name: 'Cost', means: 'Sheet1!B1' },
      { edit: 'setName', name: 'Region', means: 'Sheet1!A2' },
      { edit: 'setName', name: 'Margin', means: 'Report!A1' },
      { edit: 'setName', name: 'Share', means: 'Report!B1' },
      { edit: 'setName', name: 'Heading', means: 'Report!C1' },
      { edit: 'setName', name: 'Block', means: 'Sheet1!A1:B2' },
      {
        edit: 'setInputRule',
        range: 'Sheet1!A1',
        rule: { allow: 'number', is: 'greaterThanOrEqual', value: 0 },
        whenWrong: { do: 'stop', text: 'Revenue is never negative' },
      },
    ])
    return { site, acme, boss, id, http, mcp }
  } catch (error) {
    await site.close()
    throw error
  }
}
export async function openReport(page: Page) {
  await page.getByRole('grid').waitFor()
  await saved(page)
  await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
  await until(
    () => page.getByRole('menuitem').allInnerTexts(),
    expect.arrayContaining([expect.stringMatching(/^Run a report/)]),
    8,
  )
  await page.getByRole('menuitem', { name: /^Run a report/ }).click({ timeout: 8000 })
  const dialog = page.getByRole('dialog', { name: 'Run a report' })
  await dialog.waitFor({ timeout: 8000 })
  return {
    dialog,
    check: dialog.getByRole('button', { name: 'Check results' }),
    run: dialog.getByRole('button', { name: 'Run report' }),
    results: () =>
      dialog
        .getByRole('table', { name: 'Report results' })
        .getByRole('row')
        .evaluateAll((rows) => rows.slice(1).map((row) => [...row.children].map((cell) => cell.textContent))),
  }
}
