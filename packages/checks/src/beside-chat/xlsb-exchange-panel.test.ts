import { readFile } from 'node:fs/promises'
import { fileKindForName, isRefusal } from '@office/core'
import { binaryResults } from '../engines/binary-results.ts'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { cellsIn, given, sent, sheetWith } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { askMcp, overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { WorkingAgent } from '../server/working-agent.ts'
import { Site } from './site.ts'

const Tools = Schema.Struct({
  result: Schema.Struct({
    tools: Schema.Array(
      Schema.Struct({
        name: Schema.String,
        inputSchema: Schema.Struct({
          properties: Schema.Struct({
            format: Schema.optional(Schema.Struct({ enum: Schema.optional(Schema.Array(Schema.String)) })),
          }),
        }),
      }),
    ),
  }),
})
const cached = (bytes: Uint8Array) => binaryResults(bytes).values[2]
it('T14 F01 U10 exchanges an XLSB workbook with selection, replay and historical access over HTTP and MCP [cap:SH-78]', async () => {
  const site = await Site.open()
  try {
    const acme = await site.found(),
      { boss, shared } = acme,
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = await sheetWith(boss, 'Invoice', [[5, 6, '=A1*B1']], shared)
    const revision = numberIn(await boss.read(id)),
      request = { id, format: 'xlsb' }
    const tools = Schema.decodeUnknownSync(Tools)((await askMcp(site.address, auth.key, 'tools/list')).json).result
      .tools
    expect(tools.find((t) => t.name === 'download')?.inputSchema.properties.format?.enum).toContain('xlsb')
    expect(fileKindForName('Example.XLSB')).toBe('spreadsheet')
    const result = await http.send('download', request)
    expect(result).toMatchObject({
      status: 'ready',
      revision,
    })
    expect(result).toHaveProperty('notes', expect.arrayContaining([expect.stringMatching(/XLSB/)]))
    if (isRefusal(result)) throw Error(result.message)
    const response = await fetch(idIn(result, 'url'))
    expect(response.headers.get('content-type')).toMatch(
      /^application\/vnd\.ms-excel\.sheet\.binary\.macroEnabled\.12/i,
    )
    const bytes = new Uint8Array(await response.arrayBuffer())
    expect(cached(bytes)).toBe(30)
    expect(await given(mcp, id, { format: 'xlsb', place: 'Sheet1' })).toEqual(bytes)
    const agent = new WorkingAgent(mcp)
    expect(await agent.bytesOf(await agent.does('download', request))).toEqual(bytes)
    expect(binaryResults(await given(mcp, id, { format: 'xlsb', numbersOnly: true })).formulas).toBe(0)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const foreign = overHttp(await agentOf((await company(site.office, 'outside')).boss), site.address).caller
    expect(await given(viewer, id, { format: 'xlsb' })).toEqual(bytes)
    expect(await foreign.send('download', request)).toHaveProperty('refused', 'not_found')
    expect(await mcp.send('download', { ...request, place: 'Sheet1!A1' })).toHaveProperty('refused', 'invalid')
    const deck = idIn(await boss.do('create', { title: 'Slides', type: 'deck', in: shared }))
    expect(await http.send('download', { id: deck, format: 'xlsb' })).toHaveProperty('refused', 'invalid')
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[7]] }])
    expect(await given(mcp, id, { format: 'xlsb' })).not.toEqual(bytes)
    expect(await given(http, id, { format: 'xlsb', revision })).toEqual(bytes)
    expect(await viewer.send('download', { ...request, revision })).toHaveProperty('refused', 'not_allowed')
    const wrong = await sent(boss, 'Wrong.xlsb', await given(boss, id))
    expect(
      await mcp.send('create', {
        type: 'spreadsheet',
        title: 'Rejected',
        in: shared,
        from: wrong,
        asNew: true,
        changeId: boss.changeId(),
      }),
    ).toHaveProperty('refused', 'invalid')
    const from = await sent(boss, 'Invoice.xlsb', bytes)
    const create = { type: 'spreadsheet', title: 'Opened', in: shared, from, changeId: boss.changeId() }
    const fresh = idIn(await boss.do('create', create))
    expect(idIn(await boss.do('create', create))).toBe(fresh)
    expect(await cellsIn(http, fresh, 'Sheet1!A1:C1')).toEqual([[5, 6, 30]])
    await mcp.edit(fresh, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[9]] }])
    expect(await cellsIn(http, fresh, 'Sheet1!C1')).toEqual([[54]])
    expect(await given(boss, fresh, { format: 'original' })).toEqual(bytes)
    const modern = await given(boss, fresh)
    expect(Array.from(modern.subarray(0, 2))).toEqual([80, 75])
    await mcp.edit(fresh, [{ edit: 'addSheet', name: 'Details' }])
    const before = numberIn(await boss.read(fresh))
    const { page, problems } = await site.as(boss, '/files/' + fresh, { width: 1360, height: 880 })
    await page.getByRole('grid').waitFor()
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Download').click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: 'Excel binary workbook (XLSB)', exact: true }).click({ timeout: 8000 })
    await page.getByText(/XLSB conversion/).waitFor({ timeout: 8000 })
    const [download] = await Promise.all([page.waitForEvent('download'), button('Download it anyway').click()])
    expect(download.suggestedFilename()).toMatch(/\.xlsb$/)
    const downloaded = await readFile(await download.path())
    expect(cached(downloaded)).toBe(54)
    expect(binaryResults(downloaded).sheets).toEqual(['Sheet1', 'Details'])
    await button('Download').click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: 'This sheet as XLSB', exact: true }).click({ timeout: 8000 })
    await page.getByText(/XLSB conversion/).waitFor({ timeout: 8000 })
    const [selected] = await Promise.all([page.waitForEvent('download'), button('Download it anyway').click()])
    const one = await readFile(await selected.path())
    expect(binaryResults(one).sheets).toEqual(['Sheet1'])
    expect(cached(one)).toBe(54)
    expect(numberIn(await boss.read(fresh))).toBe(before)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
