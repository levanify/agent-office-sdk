import { isRefusal } from '@office/core'
import { readDeck, valueAt } from '@office/deck'
import { chartSays, openChart } from '@office/draw'
import { expect, it } from 'vitest'
import { given, openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { agentOf, good, idIn, joins } from './test-office.ts'

const range = 'Sheet1!A1:B2'
const table = 'Slide 1/Results',
  chart = 'Slide 1/Trend'
it('L01 L04 T13 reviews, creates and refreshes a live slide table and chart through an installed client [cap:SL-33] [cap:SL-34]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, mia, office } = files
    const agent = await agentOf(mia)
    const reader = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const model = await sheetWith(
      boss,
      'Model',
      [
        ['Period', 'Value'],
        ['Quarter', '=C2*3'],
      ],
      acme.shared,
    )
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!C2', values: [[7]] }])
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Review', in: acme.shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await withInstalledClient(async (connect) => {
      const client = connect(agent),
        viewer = connect(reader)
      const outline = async () => good(await client.act('fetch', { id, what: 'outline' }))
      const modelData = async () => good(await client.act('fetch', { id: model, what: 'content', place: range }))
      const before = await outline()
      const basis = (current: typeof before) => ({
        id,
        baseRevision: current.revision,
        request: current.request,
        seen: [current.seen],
        changeId: agent.changeId(),
        exactRevision: true,
      })
      for (const [edit, field] of [
        ['addTable', 'source'],
        ['setTableCells', 'source'],
        ['updateLinks', 'sourceRevisions'],
      ] as const) {
        const detail = { id, what: 'capabilities', place: 'deck.' + edit } as const
        const operation = good(await client.act('fetch', detail)).operations?.[0]
        expect(operation?.permission).toBe('allowed')
        expect(operation?.schema).toHaveProperty('properties.' + field)
        expect(good(await viewer.act('fetch', detail)).operations?.[0]?.permission).toBe('denied')
      }
      const first = await modelData()
      expect(first.cells?.[1]?.[1]?.value).toBe(21)
      const source = { artifact: model, range, sourceRevision: first.revision }
      const frame = {
        edit: 'addTable',
        slide: 'Slide 1',
        name: 'Results',
        position: { x: 20, y: 20, width: 220 },
        source,
      }
      const bars = {
        edit: 'addChart',
        name: 'Trend',
        on: 'Slide 1',
        kind: 'column',
        data: { ...source, seriesIn: 'columns' },
      }
      const start = good(client.prepare('edit', { ...basis(before), edits: [frame, bars] }))
      const created = good(await start.send())
      expect(created.revision).toBe(before.revision + 1)
      expect(good(await start.send()).change).toBe(created.change)
      const saved = async () => {
        const { deck } = readDeck(await given(boss, id))
        const at = deck.charts.find(chart)
        if (isRefusal(at)) throw new Error(at.message)
        const files = deck.charts.files(at)
        if (files === undefined) throw new Error('Chart missing')
        const opened = openChart(files)
        if (opened.kind === 'kept') throw new Error(opened.why)
        return {
          table: valueAt(deck, table + '/B2')?.shown[0]?.[0],
          chart: chartSays(opened.chart).rows[0]?.[1],
          revisions: deck.margin.links.map((l) => l.revision),
        }
      }
      const prior = await saved()
      expect(prior).toEqual({ table: '21', chart: '21', revisions: Array.from({ length: 5 }, () => first.revision) })
      const review = await outline()
      const write = good(
        await client.act('edit', {
          ...basis(first),
          id: model,
          edits: [{ edit: 'setCells', at: 'Sheet1!C2', values: [[14]] }],
        }),
      )
      const next = await modelData()
      expect(next.cells?.[1]?.[1]?.value).toBe(42)
      expect(next.revision).toBe(write.revision)
      const trace = good(await client.act('fetch', { id, what: 'trace', only: 'linked' }))
      expect(trace.sources?.filter((entry) => entry.state === 'changed' && entry.id === model)).toHaveLength(2)
      const update = (revision: number) => ({
        edit: 'updateLinks',
        links: [table, chart],
        sourceRevisions: [{ artifact: model, revision }],
      })
      const bind = { edit: 'setTableCells', table, cells: 'all', source }
      for (const edit of [bind, update(first.revision)]) {
        const stale = await client.act('edit', { ...basis(review), edits: [edit] })
        expect(isRefusal(stale) && stale.refused).toBe('invalid')
      }
      expect(await saved()).toEqual(prior)
      const change = good(client.prepare('edit', { ...basis(review), edits: [update(next.revision)] }))
      const accepted = good(await change.send())
      expect(good(await change.send()).change).toBe(accepted.change)
      expect(accepted.revision).toBe(review.revision + 1)
      expect(await saved()).toEqual({
        table: '42',
        chart: '42',
        revisions: Array.from({ length: 5 }, () => next.revision),
      })
      good(await client.act('undo', { of: [idIn(accepted, 'change')], changeId: agent.changeId() }))
      expect(await saved()).toEqual(prior)
      expect((await modelData()).revision).toBe(next.revision)
      const mapped = good(
        await client.act('edit', {
          ...basis(await outline()),
          edits: [{ ...bind, source: { ...source, sourceRevision: next.revision } }],
        }),
      )
      expect(await saved()).toMatchObject({ table: '42', chart: '21' })
      good(await client.act('undo', { of: [idIn(mapped, 'change')], changeId: agent.changeId() }))
      expect(await saved()).toEqual(prior)
    })
  } finally {
    await files.close()
  }
}, 120000)
