import { expect, it } from 'vitest'
import { given, importCopy, sent } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, numberIn, company, joins } from '../server/test-office.ts'
import { withWhatOnlyExcelKnows } from '../server/uploaded-for-examples.ts'
import { WorkingAgent } from '../server/working-agent.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S22 L04 A07 follows a mapped workbook only on request and pauses after undo [cap:SH-47]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setOutsideLinks': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet updateLinks': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const acme = await site.found(),
      { boss, shared } = acme,
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const agent = new WorkingAgent(auth),
      source = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Revised budget', in: shared }))
    await http.edit(source, [{ edit: 'setCells', at: 'Sheet1!C6', values: [[57]] }])
    const seed = await agent.makes('spreadsheet', 'Plan', [
      { edit: 'setCells', at: 'Sheet1!B3', values: [[6], ['=B3*2', '=B4+1']] },
    ])
    const book = withWhatOnlyExcelKnows(
      await agent.bytesOf(await agent.does('download', { id: seed, format: 'office' })),
      'direct',
    )
    const from = await sent(boss, 'Plan.xlsx', book)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Forecast', in: shared, asNew: true, from }))

    const place = 'Sheet1!B4:C4'
    expect(await cellsOf(http, id, place)).toEqual([[12, 13]])
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const outside = overHttp(await agentOf((await company(site.office, 'elsewhere')).boss), site.address).caller
    const mapping = {
      edit: 'setOutsideLinks',
      workbook: 'Budget.xlsx',
      become: { artifact: source, rangeMap: [{ from: 'Plan!A1', to: 'Sheet1!C6' }] },
    }
    expect(await viewer.tryEdit(id, [mapping])).toHaveProperty('refused', 'not_allowed')
    await mcp.edit(id, [mapping])
    const state = (client: typeof mcp) => client.read(id, { what: 'trace', only: 'linked' })
    const change = (value: number) => http.edit(source, [{ edit: 'setCells', at: 'Sheet1!C6', values: [[value]] }])
    expect(await cellsOf(http, id, place)).toEqual([[57, 58]])
    expect(await state(mcp)).toMatchObject({ sources: [{ state: 'current' }] })
    await change(81)
    const before = await state(http)
    expect(before).toMatchObject({ sources: [{ state: 'changed' }] })
    expect(await outside.send('fetch', { id, what: 'trace', only: 'linked' })).toHaveProperty('refused', 'not_found')
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Data').click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Links and sources/ }).click({ timeout: 8000 })
    await button('Update one number').waitFor({ timeout: 8000 })
    expect(await cellsOf(viewer, id, place)).toEqual([[57, 58]])
    const follow = button('Update linked cells automatically')
    expect(await follow.count()).toBe(1)
    await follow.click({ timeout: 8000 })
    await until(() => cellsOf(mcp, id, place), [[81, 82]], 12)
    await saved(page)
    expect(numberIn(await state(http))).toBe(numberIn(before) + 1)
    await change(92)
    await until(() => cellsOf(http, id, place), [[92, 93]], 35)
    await saved(page)
    expect(numberIn(await state(mcp))).toBe(numberIn(before) + 2)
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(() => cellsOf(mcp, id, place), [[81, 82]], 15)
    await until(() => follow.count(), 1, 10)
    expect(await state(http)).toMatchObject({ sources: [{ state: 'changed' }] })
    const seen = await http.read(id, { place })
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: http.changeId(),
      edits: [{ edit: 'updateLinks', links: 'all' }],
    }
    expect(await viewer.tryEdit(id, request.edits)).toHaveProperty('refused', 'not_allowed')
    const [first, replay] = await Promise.all([mcp.do('edit', request), http.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(first, 'change'), revision: numberIn(seen) + 1 })
    expect(await cellsOf(viewer, id, place)).toEqual([[92, 93]])
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), shared)
    expect(await cellsOf(mcp, copy, place)).toEqual([[92, 93]])
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
