import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { picturePainter, spreadsheets, type Office, type Reply } from '@office/server'
import { readWorkbook } from '@office/sheet'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from '../server/over-http.ts'
import { askMcp, overMcp } from '../server/over-mcp.ts'
import {
  agentOf,
  company,
  good,
  holding,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from '../server/test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  Any = Schema.Record(Schema.String, Schema.Unknown)
describe('a spreadsheet on the real server', () => {
  let place: Place, office: Office, acme: Company, origin: string
  beforeAll(async () => {
    place = await makePlace()
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))),
      first = openOffice(place),
      { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { types: [spreadsheets(fonts)], painter: await picturePainter(fontFolder), origin })
    await office.listen({ port })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  const budget = async (who: Caller, title: string): Promise<string> => {
    const id = idIn(await who.do('create', { type: 'spreadsheet', title, in: acme.shared }))
    await who.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Region', 'FY26'],
          ['EMEA', 100],
          ['AMER', 250],
          ['Total', '=SUM(B2:B3)'],
        ],
      },
    ])
    return id
  }
  const bytesAt = async (reply: Reply): Promise<Uint8Array> => {
    const path = idIn(reply, 'url'),
      answer = await fetch(path)
    expect(answer.status).toBe(200)
    return new Uint8Array(await answer.arrayBuffer())
  }
  const send = (
    who: Caller,
    id: string,
    look: Reply,
    edits: readonly object[],
    base = numberIn(look),
  ): Promise<Reply | Refusal> =>
    who.send('edit', {
      id,
      changeId: who.changeId(),
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      reliedOn: [idIn(look, 'seen')],
      baseRevision: base,
      edits,
    })

  it('U01 exposes file capabilities alongside edit schemas to a read-only agent', async () => {
    const id = await budget(acme.boss, 'Discover'),
      agent = await agentOf(acme.boss, true)
    const found = await agent.do('fetch', { id, what: 'edits', place: 'setCells' })
    expect(found['capabilities']).toEqual({
      office: true,
      pages: true,
      view: true,
      links: true,
      citations: true,
      values: true,
      endings: ['xlsx', 'xlsm', 'xltx', 'csv', 'tsv', 'ods', 'xls', 'xlsb'],
    })
    expect(found['edits']).toMatchObject([{ name: 'setCells' }])
    expect(await agent.send('fetch', { id, what: 'edits', place: 'unregistered' })).toMatchObject({
      refused: 'invalid',
    })
  })
  it('S11 E03 discovers, creates, retries, protects and undoes a pivot over HTTP and MCP', async () => {
    const agent = await agentOf(acme.boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const viewer = await agentOf(acme.boss, true)
    for (const [who, other] of [
      [http, mcp],
      [mcp, http],
    ] as const) {
      const id = idIn(await who.do('create', { type: 'spreadsheet', title: 'Quarterly' }))
      await who.edit(id, [
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Region', 'Quarter', 'Sales'],
            ['East', 'Q1', 10],
            ['East', 'Q2', 11],
            ['West', 'Q2', 20],
          ],
        },
      ])
      await who.edit(id, [{ edit: 'setTable', name: 'Deals', range: 'Sheet1!A1:C4' }])
      const look = await who.do('fetch', { id, what: 'edits', place: 'setPivot' })
      expect(look['edits']).toMatchObject([{ name: 'setPivot' }])
      expect(look['capabilities']).toMatchObject({ office: true, pages: true })
      const edits = [
        { edit: 'setPivot', source: 'Deals', at: 'Sheet1!F1', rows: 'Region', columns: 'Quarter', values: 'Sales' },
      ]
      expect(await overHttp(viewer, origin).caller.tryEdit(id, edits)).toMatchObject({ refused: 'not_allowed' })
      const input = {
        id,
        changeId: who.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        baseRevision: numberIn(look),
        edits,
      }
      const denied = await askMcp(origin, viewer.key, 'tools/call', { name: 'edit', arguments: input })
      expect(denied.json).toMatchObject({ error: { code: -32602, message: saying('There is no tool called edit') } })
      const made = good(await who.send('edit', input))
      expect(good(await other.send('edit', input))['change']).toBe(idIn(made, 'change'))
      const total = async () => listIn(await other.read(id, { place: 'Sheet1!I5' }), 'cells', Schema.Array(Any))[0]?.[0]
      expect(await total()).toMatchObject({ value: 41 })
      expect(await other.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!I5', values: [[0]] }])).toMatchObject({
        refused: 'pivot',
      })
      const stateOf = async (caller: Caller) =>
        listIn(await caller.read(id, { what: 'outline' }), 'outline', Any).find(
          (entry) => entry['place'] === 'Sheet1!F1',
        )?.['title']
      expect(await stateOf(other)).toBe('Pivot · current · Deals · sum of Sales by Region and Quarter')
      const trace = { what: 'trace', place: 'Sheet1!I5', limit: 2 }
      const first = await other.read(id, trace)
      expect(listIn(first, 'sources', Any).map((item) => item['place'])).toEqual(['Sheet1!I5', 'Sheet1!C2'])
      const rest = await other.read(id, { ...trace, after: idIn(first, 'next') })
      expect(listIn(rest, 'sources', Any).map((item) => item['place'])).toEqual(['Sheet1!C3', 'Sheet1!C4'])
      const changed = await who.edit(id, [{ edit: 'setCells', at: 'Sheet1!C2', values: [[16]] }])
      expect(await stateOf(other)).toContain('Pivot · stale')
      expect(listIn(await other.read(id, trace), 'sources', Any).map((item) => item['place'])).toEqual(['Sheet1!I5'])
      expect(await other.send('download', { id, format: 'office' })).toMatchObject({ refused: 'unconfirmed' })
      await other.do('undo', { of: [idIn(changed, 'change')] })
      expect(await stateOf(who)).toContain('Pivot · current')
      await other.do('undo', { of: [idIn(made, 'change')] })
      expect(await total()).toMatchObject({ state: 'empty' })
      await who.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[45292], [45383], [45412]] }])
      await other.edit(id, [{ ...edits[0], edit: 'setPivot', columnDates: 'quarter', rowOrder: 'largest' }])
      expect(await stateOf(who)).toContain('columns by quarter · largest first')
      const header = listIn(await who.read(id, { place: 'Sheet1!G2:H2' }), 'cells', Schema.Array(Any))[0]
      expect(header?.map((cell) => cell['value'])).toEqual(['2024 Q1', '2024 Q2'])
      expect(await total()).toMatchObject({ value: 41 })
      const change = {
        edit: 'setPivot',
        at: 'Sheet1!F1',
        showAs: 'shareOfRow',
        dateWindow: { field: 'Quarter', from: '2024-01-01', through: '2024-04-01' },
      }
      const analysis = await who.edit(id, [change])
      expect(await stateOf(other)).toContain('shareOfRow · Quarter 2024-01-01 to 2024-04-01')
      expect(await total()).toMatchObject({ state: 'empty' })
      expect(listIn(await who.read(id, { place: 'Sheet1!I4' }), 'cells', Schema.Array(Any))[0]?.[0]).toMatchObject({
        value: 1,
      })
      await other.do('undo', { of: [idIn(analysis, 'change')] })
      expect(await total()).toMatchObject({ value: 41 })
      await other.edit(id, [
        { ...change, dateWindow: null, showAs: 'runningTotal', filter: { field: 'Region', members: ['East'] } },
      ])
      expect(listIn(await who.read(id, { place: 'Sheet1!H3' }), 'cells', Schema.Array(Any))[0]?.[0]).toMatchObject({
        value: 21,
      })
      expect(await stateOf(who)).toContain('Region in ["East"]')
      const linked = {
        ...edits[0],
        edit: 'setPivot',
        at: 'Sheet1!K1',
        filtersFrom: 'Sheet1!F1',
        aggregate: 'count',
        columnDates: 'quarter',
      }
      await who.edit(id, [linked])
      const count = async (place: string) => listIn(await other.read(id, { place }), 'cells', Schema.Array(Any))[0]?.[0]
      expect(await count('Sheet1!N4')).toMatchObject({ value: 2 })
      const cleared = await other.edit(id, [{ edit: 'setPivot', at: 'Sheet1!F1', filter: null }])
      expect(await count('Sheet1!N5')).toMatchObject({ value: 3 })
      expect(await total()).toMatchObject({ value: 41 })
      await who.do('undo', { of: [idIn(cleared, 'change')] })
      expect(await count('Sheet1!N4')).toMatchObject({ value: 2 })
      expect(await stateOf(who)).toContain('Region in ["East"]')
      const calculated = {
        ...change,
        dateWindow: null,
        showAs: 'value',
        expression: { name: 'Half', scope: 'group', formula: '[Sales]/2' },
      }
      const done = await who.edit(id, [calculated])
      expect(await count('Sheet1!I4')).toMatchObject({ value: 10.5 })
      expect(await stateOf(other)).toContain('Half (group) ([Sales]/2)')
      expect(
        await other.tryEdit(id, [{ ...calculated, expression: { ...calculated.expression, formula: '[Half]+1' } }]),
      ).toMatchObject({ refused: 'invalid' })
      await other.do('undo', { of: [idIn(done, 'change')] })
      expect(await count('Sheet1!I4')).toMatchObject({ value: 21 })
      await who.edit(id, [
        { edit: 'addChart', name: 'Trend', on: 'Sheet1!F9', kind: 'column', data: { range: 'Sheet1!F2:H3' } },
      ])
      await other.edit(id, [{ edit: 'setPivot', at: 'Sheet1!F1', chart: 'Sheet1!Trend' }])
      expect(await stateOf(who)).toContain('chart Sheet1!Trend')
      const chart = async () =>
        listIn(await who.read(id, { what: 'outline', place: 'Sheet1!Trend' }), 'outline', Any)[0]?.['title']
      expect(await chart()).not.toContain('West')
      const expanded = await who.edit(id, [{ edit: 'setPivot', at: 'Sheet1!F1', filter: null }])
      expect(await chart()).toContain('West')
      expect(await chart()).not.toContain('Grand Total')
      await other.do('undo', { of: [idIn(expanded, 'change')] })
      expect(await chart()).not.toContain('West')
    }
  })
  it('N05 E03 recalculates dynamic array dependencies through HTTP and MCP and restores them together', async () => {
    const agent = await agentOf(acme.boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Array report' }))
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 2],
          [3, 4],
          [5, 6],
        ],
      },
    ])
    const formula = '=EXPAND(CHOOSEROWS(CHOOSECOLS(A1:B3,-1,1),-1,1),3,2,0)'
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!D1', values: [[formula]] }])
    const read = async (caller: Caller) =>
      listIn(await caller.read(id, { place: 'Sheet1!D1:E3' }), 'cells', Schema.Array(Any)).map((line) =>
        line.map((cell) => cell['value']),
      )
    expect(await read(http)).toEqual([
      [6, 5],
      [2, 1],
      [0, 0],
    ])
    const change = await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[20]] }])
    expect(await read(mcp)).toEqual([
      [20, 5],
      [2, 1],
      [0, 0],
    ])
    await mcp.do('undo', { of: [idIn(change, 'change')] })
    expect(await read(http)).toEqual([
      [6, 5],
      [2, 1],
      [0, 0],
    ])
  })
  it('N12 E03 recovers sorted distinct results and both spill dimensions after a blocked expansion and undo', async () => {
    const agent = await agentOf(acme.boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Spill recovery' }))
    await http.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[9], [1], [9], [3], [5]] },
      { edit: 'setCells', at: 'Sheet1!C3', values: [['reserved']] },
    ])
    await mcp.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!C1',
        values: [['=SORT(UNIQUE(FILTER(A1:A5,A1:A5>1)))', '=ROWS(C1#)', '=COLUMNS(C1#)', '=SUM(C1#)']],
      },
    ])
    const values = async (who: Caller) =>
      listIn(await who.read(id, { place: 'Sheet1!C1:F3' }), 'cells', Schema.Array(Any)).map((line) =>
        line.map((c) => c['value'] ?? c['error'] ?? null),
      )
    expect((await values(http))[0]?.[0]).toBe('#SPILL!')
    const clear = await http.edit(id, [{ edit: 'clearCells', range: 'Sheet1!C3' }])
    const full = [
      [3, 3, 1, 17],
      [5, null, null, null],
      [9, null, null, null],
    ]
    expect(await values(mcp)).toEqual(full)
    const resize = await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!A5', values: [[3]] }])
    expect(await values(http)).toEqual([
      [3, 2, 1, 12],
      [9, null, null, null],
      [null, null, null, null],
    ])
    await http.do('undo', { of: [idIn(resize, 'change')] })
    expect(await values(mcp)).toEqual(full)
    await mcp.do('undo', { of: [idIn(clear, 'change')] })
    expect((await values(http))[0]?.[0]).toBe('#SPILL!')
  })
  it('N05 E03 restores a replaced formula and its calculated value in the same undo', async () => {
    const agent = await agentOf(acme.boss),
      http = overHttp(agent, origin).caller
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Restore' }))
    const write = (formula: string) => http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[formula]] }])
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [['=A1+1']] }])
    await write('=2*7')
    const changed = await write('=3*9')
    await http.do('undo', { of: [idIn(changed, 'change')] })
    expect((await http.read(id, { place: 'Sheet1!A1:B1' }))['cells']).toEqual([
      [
        { state: 'calculated', formula: '=2*7', value: 14 },
        { state: 'calculated', formula: '=A1+1', value: 15 },
      ],
    ])
  })
  it('N05 S10 replaces a fixed matrix over MCP, refuses edits to one result and undoes the change through HTTP', async () => {
    const agent = await agentOf(acme.boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Matrix' }))
    const fixed = { edit: 'setArrayFormula', range: 'Sheet1!C1:D2', formula: '=A1:B2*2' }
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 2],
          [3, 4],
        ],
      },
      fixed,
    ])
    const read = async (caller: Caller) =>
      listIn(await caller.read(id, { place: fixed.range }), 'cells', Schema.Array(Any))
        .flat()
        .map((c) => c['value'])
    expect(await read(mcp)).toEqual([2, 4, 6, 8])
    const viewer = await agentOf(acme.boss, true)
    const look = await mcp.do('fetch', { id, what: 'edits', place: 'setArrayFormula' })
    expect(look['edits']).toMatchObject([{ name: 'setArrayFormula' }])
    expect(await overHttp(viewer, origin).caller.tryEdit(id, [fixed])).toMatchObject({ refused: 'not_allowed' })
    const input = {
      id,
      changeId: mcp.changeId(),
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      baseRevision: numberIn(look),
      edits: [{ ...fixed, formula: '=A1:B2*3' }],
    }
    const denied = await askMcp(origin, viewer.key, 'tools/call', { name: 'edit', arguments: input })
    expect(denied.json).toMatchObject({ error: { code: -32602, message: saying('There is no tool called edit') } })
    expect(await http.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!D1', values: [[0]] }])).toMatchObject({
      refused: 'part_of_array',
    })
    const changed = good(await mcp.send('edit', input))
    expect(good(await http.send('edit', input))['change']).toBe(idIn(changed, 'change'))
    expect(await read(http)).toEqual([3, 6, 9, 12])
    await http.do('undo', { of: [idIn(changed, 'change')] })
    expect(await read(mcp)).toEqual([2, 4, 6, 8])
  })
  it('N05 E03 redraws a generated matrix over MCP and reproduces the original seed over HTTP', async () => {
    const agent = await agentOf(acme.boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Seeded inputs' }))
    const seed = { edit: 'setCalculation', seed: 19 }
    await http.edit(id, [seed, { edit: 'setCells', at: 'Sheet1!A1', values: [['=RANDARRAY(2,3)']] }])
    const read = async (caller: Caller) =>
      listIn(await caller.read(id, { place: 'Sheet1!A1:C2' }), 'cells', Schema.Array(Any))
        .flat()
        .map((c) => c['value'])
    const before = await read(mcp)
    expect(before).toHaveLength(6)
    expect(before.every((n) => typeof n === 'number' && n >= 0 && n < 1)).toBe(true)
    await mcp.edit(id, [{ edit: 'recalculate', random: true }])
    expect(await read(http)).not.toEqual(before)
    await http.edit(id, [seed])
    expect(await read(mcp)).toEqual(before)
  })
  it('N12 E03 finds the same principal for a monthly payment over HTTP and MCP, refuses an impossible target and undoes only the accepted solve', async () => {
    const agent = await agentOf(acme.boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Payments' }))
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1200, '=PMT(0,12,-A1)']] }])
    const seek = {
      edit: 'goalSeek',
      input: 'Sheet1!A1',
      result: 'Sheet1!B1',
      wanted: 175,
      from: 0,
      to: 3000,
      close: 1e-9,
      tries: 80,
    }
    const values = async (caller: Caller) =>
      listIn(await caller.read(id, { place: 'Sheet1!A1:B1' }), 'cells', Schema.Array(Any))[0]?.map(
        (cell) => cell['value'],
      )
    const solved = []
    for (const [send, read] of [
      [http, mcp],
      [mcp, http],
    ] as const) {
      const done = await send.edit(id, [seek]),
        answer = await values(read)
      expect(answer).toEqual([expect.closeTo(2100, 6), expect.closeTo(175, 8)])
      solved.push(answer)
      expect(await send.tryEdit(id, [{ ...seek, wanted: 300 }])).toMatchObject({ refused: 'not_found' })
      expect(await values(read)).toEqual(answer)
      await read.do('undo', { of: [idIn(done, 'change')] })
      expect(await values(send)).toEqual([1200, 100])
    }
    expect(solved[0]).toEqual(solved[1])
  })
  it('S15 E03 shares a named scenario between HTTP and MCP and protects its stored inputs', async () => {
    const agent = await agentOf(acme.boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Plan' }))
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[10, 3, '=A1*B1']] }])
    const target = { edit: 'setScenario', sheet: 'Sheet1', name: 'Base' }
    await mcp.edit(id, [{ ...target, action: 'capture', inputs: ['Sheet1!A1', 'Sheet1!B1'] }])
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[20, 5]] }])
    const outline = listIn(await mcp.read(id, { what: 'outline' }), 'outline', Any)
    expect(outline.map((item) => item['title'])).toContain('Scenario · Base · changed · saved 10 · now 20')
    const total = async () =>
      listIn(await http.read(id, { place: 'Sheet1!C1' }), 'cells', Schema.Array(Any))[0]?.[0]?.['value']
    const restore = { ...target, action: 'restore' }
    const viewer = await agentOf(acme.boss, true)
    expect(await overHttp(viewer, origin).caller.tryEdit(id, [restore])).toMatchObject({ refused: 'not_allowed' })
    const done = await mcp.edit(id, [restore])
    expect(await total()).toBe(30)
    await http.do('undo', { of: [idIn(done, 'change')] })
    expect(await total()).toBe(100)
    await http.edit(id, [{ edit: 'protectSheet', sheet: 'Sheet1', on: true }])
    expect(await mcp.tryEdit(id, [restore])).toMatchObject({ refused: 'not_allowed' })
    expect(await total()).toBe(100)
  })
  it('S01 makes a spreadsheet, edits it and reads each value with its state', async () => {
    const id = await budget(acme.boss, 'Budget'),
      read = await acme.boss.read(id, { place: 'Sheet1!A1:B4' })
    expect(read['range']).toBe('Sheet1!A1:B4')
    expect(listIn(read, 'cells', Schema.Array(Any)).map((row) => row[1])).toEqual([
      { state: 'typed', value: 'FY26' },
      { state: 'typed', value: 100 },
      { state: 'typed', value: 250 },
      { state: 'calculated', value: 350, formula: '=SUM(B2:B3)' },
    ])
  })
  it('S06 says after an edit which other numbers moved', async () => {
    const id = await budget(acme.boss, 'Moves'),
      done = await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[150]] }])
    expect(done).toMatchObject({ status: 'done', moved: 1, errors: [] })
    expect(done['changes']).toEqual([
      { place: 'Sheet1!B4', was: '350', now: { state: 'calculated', value: 400 } },
      { place: 'Sheet1!B2', now: { state: 'typed', value: 150 }, wrote: true },
    ])
  })
  it('E03 joins a new row and a new number from one base, and refuses two numbers for one cell', async () => {
    const id = await budget(acme.boss, 'Both'),
      ben = await joins(office, acme, 'ben', 'editor'),
      mine = await acme.boss.read(id),
      his = await ben.read(id, { place: 'Sheet1!B3' }),
      also = await ben.read(id, { place: 'Sheet1!B2' })
    expect(
      await send(acme.boss, id, mine, [
        { edit: 'insertRows', before: 'Sheet1!2', values: [['APAC', 10]] },
        { edit: 'setCells', at: 'Sheet1!B2', values: [[101]] },
      ]),
    ).toMatchObject({ status: 'done' })
    expect(await send(ben, id, his, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[300]] }])).toMatchObject({
      status: 'done',
    })
    expect(await send(ben, id, also, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[7]] }])).toMatchObject({
      refused: 'changed_since',
    })
    expect(
      listIn(await ben.read(id, { place: 'Sheet1!B2:B5' }), 'cells', Schema.Array(Any)).map(
        ([cell]) => cell?.['value'],
      ),
    ).toEqual([10, 101, 300, 401])
  })
  it('E08 undoes a change and leaves what others did after it', async () => {
    const id = await budget(acme.boss, 'Undone'),
      first = await acme.boss.edit(id, [{ edit: 'deleteRows', rows: 'Sheet1!2' }])
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!E20', values: [['kept']] }])
    const look = await acme.boss.read(id)
    expect(
      await acme.boss.send('undo', {
        of: [idIn(first, 'change')],
        changeId: acme.boss.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
      }),
    ).toMatchObject({ status: 'done' })
    expect(
      listIn(await acme.boss.read(id, { place: 'Sheet1!A2:D4' }), 'cells', Schema.Array(Any)).map(
        (row) => row[1]?.['value'],
      ),
    ).toEqual([100, 250, 350])
    expect(listIn(await acme.boss.read(id, { place: 'Sheet1!E21' }), 'cells', Schema.Array(Any))[0]?.[0]).toMatchObject(
      {
        value: 'kept',
      },
    )
  })
  it('T14 downloads an Excel file that holds the edits, and reads the same file back from an upload', async () => {
    const id = await budget(acme.boss, 'Out and in'),
      bytes = await bytesAt(await acme.boss.do('download', { id, format: 'office' })),
      { book } = readWorkbook(bytes, { title: 'x', zone: 'UTC' })
    expect(book.sheets.map((s) => s.used)).toEqual([{ rows: 4, columns: 2 }])
    const sent = await acme.boss.do('upload', { name: 'Arrived.xlsx', size: bytes.length }),
      arrived = await fetch(idIn(sent, 'url'), {
        method: 'PUT',
        body: new Uint8Array(bytes),
        headers: { 'content-type': 'application/octet-stream' },
      })
    expect(arrived.status).toBe(200)
    const again = idIn(
      await acme.boss.do('create', {
        type: 'spreadsheet',
        title: 'Arrived',
        from: idIn(sent, 'uploadId'),
        in: acme.shared,
      }),
    )
    expect(listIn(await acme.boss.read(again, { place: 'Sheet1!B4' }), 'cells', Schema.Array(Any))).toEqual([
      [{ state: 'calculated', value: 350, formula: '=SUM(B2:B3)' }],
    ])
  })
  it('F04 refuses a damaged Excel file with words that a person understands', async () => {
    const bytes = new TextEncoder().encode('not a workbook'),
      sent = await acme.boss.do('upload', { name: 'Broken.xlsx', size: bytes.length })
    await fetch(idIn(sent, 'url'), {
      method: 'PUT',
      body: bytes,
      headers: { 'content-type': 'application/octet-stream' },
    })
    expect(
      await acme.boss.send('create', {
        type: 'spreadsheet',
        title: 'Broken',
        from: idIn(sent, 'uploadId'),
        in: acme.shared,
        changeId: acme.boss.changeId(),
      }),
    ).toMatchObject({ refused: 'invalid' })
  })
  it('T14 gives a sheet as a csv file, and a picture of it', async () => {
    const id = await budget(acme.boss, 'As text'),
      csv = new TextDecoder().decode(await bytesAt(await acme.boss.do('download', { id, format: 'csv' })))
    expect(csv).toBe('Region,FY26\r\nEMEA,100\r\nAMER,250\r\nTotal,350\r\n')
    expect(
      (await bytesAt(await acme.boss.do('download', { id, format: 'png', place: 'Sheet1!A1:B2' }))).slice(1, 4),
    ).toEqual(new TextEncoder().encode('PNG'))
    expect((await bytesAt(await acme.boss.do('download', { id, format: 'pdf' }))).slice(0, 4)).toEqual(
      new TextEncoder().encode('%PDF'),
    )
    const seen = await acme.boss.do('fetch', { id, what: 'picture', place: 'Sheet1' })
    expect(idIn(seen, 'picture').length).toBeGreaterThan(1_000)
  })
  it('L01 links a number from another file, says when it is old, and takes the new one', async () => {
    const source = await budget(acme.boss, 'Source'),
      to = await budget(acme.boss, 'Report'),
      look = await acme.boss.read(to)
    good(await send(acme.boss, to, look, [{ edit: 'linkTo', at: 'Sheet1!D2', artifact: source, address: 'Sheet1!B4' }]))
    expect(listIn(await acme.boss.read(to, { place: 'Sheet1!D2' }), 'cells', Schema.Array(Any))).toEqual([
      [expect.objectContaining({ state: 'typed', value: 350 })],
    ])
    await acme.boss.edit(source, [{ edit: 'insertRows', before: 'Sheet1!3', values: [['APAC', 50]] }])
    const trace = async (): Promise<unknown> =>
      (await acme.boss.do('fetch', { id: to, what: 'trace', place: 'Sheet1!D2' }))['sources']
    await expect.poll(trace, { timeout: 10_000 }).toEqual([
      {
        place: 'Sheet1!D2',
        depth: 0,
        id: source,
        link: saying('l_'),
        value: '350',
        now: '400',
        state: 'changed',
        from: saying('in "Source"'),
      },
    ])
    await acme.boss.edit(to, [{ edit: 'updateLinks', links: ['Sheet1!D2'] }])
    expect(listIn(await acme.boss.read(to, { place: 'Sheet1!D2' }), 'cells', Schema.Array(Any))[0]?.[0]).toMatchObject({
      value: 400,
    })
    expect(await trace()).toEqual(holding({ id: source, state: 'current', from: saying('Sheet1!B5') }))
  })
  it('T10 finds a word in a cell, and names the place', async () => {
    const id = await budget(acme.boss, 'Searched')
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A9', values: [['Wintergreen forecast']] }])
    expect((await acme.boss.do('search', { query: 'Wintergreen' }))['results']).toEqual(
      holding({ id, place: 'Sheet1!A9' }),
    )
  })
  it('P05 keeps comments and notes from a viewer, and shows comments to a commenter', async () => {
    const id = await budget(acme.boss, 'Shown'),
      vic = await joins(office, acme, 'vic', 'viewer'),
      com = await joins(office, acme, 'com', 'commenter')
    await acme.boss.edit(id, [{ edit: 'setNote', cell: 'Sheet1!B2', text: 'secret note' }])
    await com.edit(id, [{ edit: 'addComment', at: 'Sheet1!B3', text: 'Why?' }])
    expect((await com.do('fetch', { id, what: 'comments' }))['comments']).toEqual(
      holding({ text: 'Why?', by: 'com', place: 'Sheet1!B3' }),
    )
    expect(await vic.send('fetch', { id, what: 'comments' })).toMatchObject({ refused: 'not_allowed' })
    expect(await com.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[1]] }])).toMatchObject({
      refused: 'not_allowed',
    })
    const agent = await agentOf(vic, true)
    expect(JSON.stringify(await agent.read(id))).not.toContain('secret')
    expect(
      isRefusal(await vic.send('search', { query: 'secret' }))
        ? []
        : (await vic.do('search', { query: 'secret' }))['results'],
    ).toEqual([])
  })
  it('S26 says why a cell cannot hold a note and a comment, and what to do instead', async () => {
    const id = await budget(acme.boss, 'Either one')
    await acme.boss.edit(id, [{ edit: 'setNote', cell: 'Sheet1!B2', text: 'From the filing' }])
    expect(await acme.boss.tryEdit(id, [{ edit: 'addComment', at: 'Sheet1!B2', text: 'Why?' }])).toMatchObject({
      refused: 'in_the_way',
      message: saying('either a note or a comment'),
    })
    await acme.boss.edit(id, [{ edit: 'addComment', at: 'Sheet1!B3', text: 'Why?' }])
    expect(await acme.boss.tryEdit(id, [{ edit: 'setNote', cell: 'Sheet1!B3', text: 'Me too' }])).toMatchObject({
      refused: 'in_the_way',
      message: saying('replyToComment'),
    })
  })
})
