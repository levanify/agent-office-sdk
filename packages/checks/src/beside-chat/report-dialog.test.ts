import { expect, it } from 'vitest'
import { cellsIn, given, sent } from '../server/changed-in-office.ts'
import { idIn, joins } from '../server/test-office.ts'
import { saved, until } from './hands.ts'
import { marginReport, openReport } from './report-form.ts'

it('T12 checks a report from named cells without a change, then runs it once with one undo and redo [cap:SH-83]', async () => {
  const { site, acme, boss, id, http, mcp } = await marginReport()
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
  const { site, acme, boss, id, http, mcp } = await marginReport()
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
    await until(async () => (await results()).map((row) => row[2]), ['1200', '60%', 'North region'])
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
