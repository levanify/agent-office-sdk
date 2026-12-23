import { isRefusal } from '@office/core'
import { readDeck, valueAt } from '@office/deck'
import { chartSays, openChart } from '@office/draw'
import { expect, it } from 'vitest'
import { given, openFiles, sheetWith } from './changed-in-office.ts'
import { agentOf, idIn, numberIn } from './test-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

const table = 'Slide 1/Results',
  chart = 'Slide 1/Trend'
const range = 'Sheet1!A1:B2'
const grid = {
  edit: 'addTable',
  name: 'Results',
  slide: 'Slide 1',
  rows: 2,
  columns: 2,
  position: { x: 20, y: 20, width: 220 },
}
const link = (artifact: string) => ({ edit: 'setTableCells', table, cells: 'all', source: { artifact, range } })
const update = (sourceRevisions: readonly { readonly artifact: string; readonly revision: number }[]) => ({
  edit: 'updateLinks',
  links: [table, chart],
  sourceRevisions,
})
it('L04 L07 refreshes a reviewed two-source slide exactly once and restores its earlier bindings on undo [cap:SL-33] [cap:CMD-DECK-UPDATE-LINKS]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, origin } = files,
      author = await agentOf(boss),
      http = overHttp(author, origin).caller,
      mcp = overMcp(author, origin)
    const source = (title: string, n: number) =>
      sheetWith(
        boss,
        title,
        [
          ['Period', 'Value'],
          ['Q1', n],
        ],
        acme.shared,
      )
    const ledger = await source('Ledger', 17),
      scenario = await source('Scenario', 22)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Quarter', in: acme.shared }))
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await http.edit(id, [grid])
    await http.edit(id, [link(ledger)])
    await mcp.edit(id, [
      {
        edit: 'addChart',
        name: 'Trend',
        on: 'Slide 1',
        kind: 'column',
        data: { artifact: scenario, range, seriesIn: 'columns' },
      },
    ])
    const saved = async () => {
      const { deck } = readDeck(await given(boss, id))
      const key = deck.charts.find(chart)
      if (isRefusal(key)) throw new Error(key.message)
      const native = deck.charts.files(key)
      if (native === undefined) throw new Error('Missing exported chart')
      const opened = openChart(native)
      if (opened.kind === 'kept') throw new Error(opened.why)
      return {
        amount: valueAt(deck, table + '/B2')?.shown[0]?.[0],
        trend: chartSays(opened.chart).rows[0]?.[1],
        table: deck.margin.links.filter((l) => l.artifact === ledger).map((l) => l.revision),
        chart: deck.margin.links.filter((l) => l.artifact === scenario).map((l) => l.revision),
      }
    }
    const before = await saved()
    expect(before).toMatchObject({ amount: '17', trend: '22' })
    const change = async (artifact: string, n: number) => ({
      artifact,
      revision: numberIn(await http.edit(artifact, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[n]] }])),
    })
    const first = await change(ledger, 41),
      old = await change(scenario, 46),
      second = await change(scenario, 47)
    const preview = await http.do('fetch', { id, what: 'outline' })
    const stale = await mcp.tryEdit(id, [update([first, old])])
    expect(stale).toHaveProperty('message', expect.stringContaining('revision changed'))
    for (const invalid of [
      update([first]),
      update([first, first, second]),
      update([first, second, { artifact: id, revision: 1 }]),
      { ...update([first, second]), links: 'all' },
    ]) {
      expect(await http.tryEdit(id, [invalid])).toHaveProperty('refused', 'invalid')
    }
    expect(await saved()).toEqual(before)
    const request = {
      id,
      changeId: http.changeId(),
      baseRevision: numberIn(preview),
      request: idIn(preview, 'request'),
      seen: [idIn(preview, 'seen')],
      edits: [update([first, second])],
    }
    const done = await mcp.do('edit', request)
    const after = await saved()
    expect(after).toEqual({
      amount: '41',
      trend: '47',
      table: Array.from({ length: 4 }, () => first.revision),
      chart: [second.revision],
    })
    const newer = await change(ledger, 52)
    expect(idIn(await http.do('edit', request), 'change')).toBe(idIn(done, 'change'))
    expect(await saved()).toEqual(after)
    await http.do('undo', { of: [idIn(done, 'change')] })
    expect(await saved()).toEqual(before)
    expect(numberIn(await mcp.read(ledger, { place: 'Sheet1!B2' }))).toBe(newer.revision)
  } finally {
    await files.close()
  }
}, 120000)
it('L04 keeps spreadsheet revisions private from a deck editor without source access [cap:SL-33]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, mia, origin } = files
    const model = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Internal figures' }))
    const current = numberIn(
      await boss.edit(model, [
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Period', 'Value'],
            ['First', 22],
          ],
        },
      ]),
    )
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Shared projections', in: acme.shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await boss.edit(id, [grid])
    await boss.edit(id, [link(model)])
    const editor = overMcp(await agentOf(mia), origin)
    const revision = numberIn(await boss.read(id))
    const tryAt = async (n: number) => {
      const reply = await editor.tryEdit(id, [
        { edit: 'updateLinks', links: [table], sourceRevisions: [{ artifact: model, revision: n }] },
      ])
      if (!isRefusal(reply)) throw new Error('Inaccessible spreadsheet was refreshed')
      return reply.message
    }
    const a = await tryAt(current)
    expect(a).not.toMatch(/revision changed|Internal figures|sourceRevisions/)
    expect(await tryAt(current + 1)).toBe(a)
    expect(numberIn(await boss.read(id))).toBe(revision)
  } finally {
    await files.close()
  }
}, 120000)
