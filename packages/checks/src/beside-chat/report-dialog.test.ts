import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { cellsIn, given, sent } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

async function setup() {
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
async function openReport(page: Page) {
  await page.getByRole('grid').waitFor()
  await saved(page)
  await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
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
it('T12 checks a report from named cells without a change, then runs it once with one undo and redo [cap:SH-83]', async () => {
  const { site, acme, boss, id, http, mcp } = await setup()
  try {
    const { page, problems } = await site.as(boss, '/files/' + id)
    const { dialog, check, run, results } = await openReport(page)
    expect(await dialog.getByRole('textbox').evaluateAll((all) => all.length)).toBe(3)
    expect(await results()).toEqual([
      ['Margin', '400', 'Not checked'],
      ['Share', '33%', 'Not checked'],
      ['Heading', 'North region', 'Not checked'],
    ])
    expect([await check.isDisabled(), await run.isDisabled()]).toEqual([true, true])
    const before = (await mcp.read(id))['revision']
    await dialog.getByLabel('Revenue').fill('1,600')
    await dialog.getByLabel('Region').fill('=South')
    await check.click({ timeout: 8000 })
    await until(results, [
      ['Margin', '400', '800'],
      ['Share', '33%', '50%'],
      ['Heading', 'North region', '=South region'],
    ])
    expect((await mcp.read(id))['revision']).toBe(before)
    expect(await cellsIn(http, id, 'Report!A1:C1')).toEqual([[400, expect.closeTo(1 / 3, 9), 'North region']])

    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[1000]] }])
    await until(results, [
      ['Margin', '200', 'Not checked'],
      ['Share', '17%', 'Not checked'],
      ['Heading', 'North region', 'Not checked'],
    ])
    await check.click({ timeout: 8000 })
    await until(async () => (await results())[0], ['Margin', '200', '600'])
    const edited = Number((await mcp.read(id))['revision'])
    await run.click({ timeout: 8000 })
    await dialog.waitFor({ state: 'detached' })
    const ran = [[600, 0.375, '=South region']]
    await until(() => cellsIn(http, id, 'Report!A1:C1'), ran)
    expect(await cellsIn(mcp, id, 'Sheet1!A1:B2')).toEqual([
      [1600, 1000],
      ['=South', 5],
    ])
    expect((await mcp.read(id))['revision']).toBe(edited + 1)
    await saved(page)
    await page.keyboard.press('ControlOrMeta+z')
    await until(
      () => cellsIn(http, id, 'Sheet1!A1:B2'),
      [
        [1200, 1000],
        ['North', 5],
      ],
    )
    await saved(page)
    await page.keyboard.press('ControlOrMeta+Shift+z')
    await until(() => cellsIn(mcp, id, 'Report!A1:C1'), ran)

    const viewer = await site.as(await joins(site.office, acme, 'reader', 'viewer'), '/files/' + id)
    await viewer.page.getByRole('grid').waitFor()
    expect(await viewer.page.getByRole('menuitem', { name: /^Run a report/ }).count()).toBe(0)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
it('T12 runs the same report on a downloaded and uploaded copy, stops a refused input and explains missing names [cap:SH-83]', async () => {
  const { site, acme, boss, id, http, mcp } = await setup()
  try {
    const bytes = await given(boss, id),
      copy = idIn(
        await boss.do('create', {
          type: 'spreadsheet',
          title: 'Margin copy',
          in: acme.shared,
          from: await sent(boss, 'Margin copy.xlsx', bytes),
          asNew: true,
          changeId: boss.changeId(),
        }),
      )
    const { page, problems } = await site.as(boss, '/files/' + copy)
    const { dialog, check, run, results } = await openReport(page)
    const before = (await mcp.read(copy))['revision']
    await dialog.getByLabel('Revenue').fill('-5')
    await dialog.getByRole('alert').getByText('Revenue is never negative').waitFor({ timeout: 8000 })
    expect([await check.isDisabled(), await run.isDisabled()]).toEqual([true, true])
    await dialog.getByLabel('Revenue').fill('2000')
    await check.click({ timeout: 8000 })
    await until(async () => (await results()).map((row) => row[2]), ['1,200', '60%', 'North region'])
    await dialog.getByRole('button', { name: 'Cancel' }).click()
    expect((await mcp.read(copy))['revision']).toBe(before)

    const again = await openReport(page)
    await again.dialog.getByLabel('Revenue').fill('1000')
    await again.run.click({ timeout: 8000 })
    await until(() => cellsIn(http, copy, 'Report!A1:C1'), [[200, 0.2, 'North region']])
    expect(await cellsIn(http, id, 'Report!A1')).toEqual([[400]])

    const plain = idIn(await http.do('create', { type: 'spreadsheet', title: 'Plain', in: acme.shared })),
      other = await site.as(boss, '/files/' + plain),
      empty = await openReport(other.page)
    expect(await empty.dialog.getByText(/^Name the input cells of this workbook first/).count()).toBe(1)
    expect([await empty.check.isDisabled(), await empty.run.isDisabled()]).toEqual([true, true])
    expect([...problems, ...other.problems]).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
